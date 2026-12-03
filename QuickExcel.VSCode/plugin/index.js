'use strict';
const path = require('node:path');

// The CLI supplies the first two main arguments even in unannotated JS.
// Only the language-service snapshot gets the comment. Never edit the file.
function jsEntry(ts, file, text) {
  const source = ts.createSourceFile(file, text, ts.ScriptTarget.Latest, true, ts.ScriptKind.JS);
  const main = source.statements.find(s => ts.isFunctionDeclaration(s) && s.name?.text === 'main' &&
    s.modifiers?.some(m => m.kind === ts.SyntaxKind.ExportKeyword));
  if (!main || main.jsDoc?.length) return;
  const types = ['QuickExcel.Workbook | null', 'QuickExcel.Host'];
  const params = main.parameters.slice(0, 2).map((p, i) => ts.isIdentifier(p.name) && !p.dotDotDotToken ?
    '@param {' + types[i] + '} ' + p.name.text : '').filter(Boolean);
  if (!params.length) return;
  const comment = '/** ' + params.join(' ') + ' */ ';
  const at = main.getStart(source);
  const toSource = pos => pos < at ? pos : Math.max(at, pos - comment.length);
  function span(value) {
    const start = toSource(value.start);
    return { start, length: toSource(value.start + value.length) - start };
  }
  function restore(result) {
    if (!result) return result;
    if (Array.isArray(result)) return result.map(restore);
    if (result.fileName && result.fileName !== file) return result;
    const mapped = { ...result };
    for (const key of ['textSpan', 'contextSpan', 'applicableSpan', 'replacementSpan', 'optionalReplacementSpan']) {
      if (result[key]) mapped[key] = span(result[key]);
    }
    if (result.file?.fileName === file && result.start !== undefined)
      Object.assign(mapped, span(result), { file: source });
    for (const key of ['entries', 'definitions', 'relatedInformation']) {
      if (result[key]) mapped[key] = result[key].map(restore);
    }
    return mapped;
  }
  return {
    snapshot: ts.ScriptSnapshot.fromString(text.slice(0, at) + comment + text.slice(at)),
    position: pos => pos < at ? pos : pos + comment.length, restore
  };
}

// Each CLI invocation compiles one module. Use a separate service so the
// ambient Workbook, console and fetch types never enter the user's project.
module.exports = ({ typescript: ts }) => ({
  create(info) {
    const original = info.languageService;
    const host = info.languageServiceHost;
    const declarations = path.join(__dirname, 'quickexcel.d.ts').replace(/\\/g, '/');
    const options = {
      target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.ESNext,
      moduleResolution: ts.ModuleResolutionKind.Bundler, moduleDetection: ts.ModuleDetectionKind.Force,
      strict: true, isolatedModules: true, verbatimModuleSyntax: true,
      lib: ['lib.es2022.d.ts'], types: [], allowJs: true, noEmit: true
    };
    let current, service;
    const root = path.dirname(declarations).replace(/\\/g, '/');
    const libraries = () => require('./libraries.json');
    const builtin = file => file.startsWith(root + '/builtin/');
    const libraryHost = {
      fileExists: file => builtin(file) && Object.hasOwn(libraries().files, file.slice(root.length)),
      readFile: file => builtin(file) ? libraries().files[file.slice(root.length)] : undefined
    };
    const snapshots = new Map();
    function snapshot(file) {
      if (file === current.file) return current.snapshot;
      if (!snapshots.has(file)) {
        const text = builtin(file) ? libraryHost.readFile(file) : ts.sys.readFile(file);
        if (text === undefined) return undefined;
        snapshots.set(file, ts.ScriptSnapshot.fromString(text));
      }
      return snapshots.get(file);
    }
    function select(file) {
      if (!/\.(ts|js)$/i.test(file) || /\.d\.ts$/i.test(file)) return false;
      const version = host.getScriptVersion(file);
      if (current?.file === file && current.version === version) return true;
      const source = host.getScriptSnapshot(file);
      if (!source || source.getLength() > 1024 * 1024) return false;
      const text = source.getText(0, source.getLength());
      if (!/\.quickxl\.(ts|js)$/i.test(file) && !/^\s*\/\/\s*@quickexcel\b/m.test(text) &&
          !(/\bexport\s+(?:async\s+)?function\s+main\s*\(/.test(text) &&
            /\bQuickExcel\.|\bhost\.(fs|createWorkbook)\b|\bnew\s+Workbook\s*\(/.test(text))) return false;
      const imports = ts.preProcessFile(text).importedFiles.some(i => Object.hasOwn(libraries().paths, i.fileName));
      const entry = /\.js$/i.test(file) ? jsEntry(ts, file, text) : undefined;
      current = { file, version, snapshot: entry?.snapshot || source, imports, entry };
      service ??= ts.createLanguageService({
        getCompilationSettings: () => options,
        getCurrentDirectory: () => host.getCurrentDirectory(),
        getDefaultLibFileName: opts => ts.getDefaultLibFilePath(opts),
        getScriptFileNames: () => [current.file, declarations, ...(current.imports ? libraries().roots.map(f => root + f) : [])],
        getScriptVersion: name => name === current.file ? current.version : '0',
        getScriptSnapshot: snapshot,
        fileExists: ts.sys.fileExists, readFile: ts.sys.readFile,
        // The CLI never resolves relative files or project node_modules.
        resolveModuleNames: (names, from) => names.map(name => {
          if (Object.hasOwn(libraries().paths, name))
            return { resolvedFileName: root + libraries().paths[name], extension: ts.Extension.Dts };
          if (builtin(from)) return ts.resolveModuleName(name, from, options, libraryHost).resolvedModule;
        })
      });
      return true;
    }
    const proxy = Object.create(original);
    for (const method of ['getCompletionsAtPosition', 'getCompletionEntryDetails',
      'getQuickInfoAtPosition', 'getSignatureHelpItems', 'getSemanticDiagnostics',
      'getSuggestionDiagnostics', 'getDefinitionAtPosition', 'getDefinitionAndBoundSpan',
      'getTypeDefinitionAtPosition']) {
      proxy[method] = (file, ...args) => {
        if (!select(file)) return original[method](file, ...args);
        const entry = current.entry;
        if (entry && typeof args[0] === 'number') args[0] = entry.position(args[0]);
        const result = service[method](file, ...args);
        return entry ? entry.restore(result) : result;
      };
    }
    proxy.dispose = () => { service?.dispose(); snapshots.clear(); original.dispose(); };
    return proxy;
  }
});
