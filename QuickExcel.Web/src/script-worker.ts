import { initialize, ts as services, TypeScriptWorker } from 'monaco-editor/language/typescript/ts.worker';

// Parse the exact committed text. Monaco's model can normalize mixed line endings.
const ts = services.typescript;
class ScriptWorker extends TypeScriptWorker {
  getModuleReferences(source: string, isTypeScript: boolean, id: string): number[] {
    const file = ts.createSourceFile(isTypeScript ? 'source.ts' : 'source.js', source, ts.ScriptTarget.Latest, false);
    const offsets: number[] = [];
    function visit(node) {
      let specifier;
      if (ts.isImportDeclaration(node) || ts.isExportDeclaration(node) || ts.isJSDocImportTag(node))
        specifier = node.moduleSpecifier;
      else if (ts.isImportTypeNode(node) && ts.isLiteralTypeNode(node.argument))
        specifier = node.argument.literal;
      else if (ts.isModuleDeclaration(node) && ts.isStringLiteral(node.name))
        specifier = node.name; // TypeScript module augmentation.
      if (specifier && ts.isStringLiteralLike(specifier) && !specifier.isUnterminated && specifier.text === id) {
        const start = specifier.getStart(file);
        offsets.push(start, specifier.end - start);
      }
      ts.forEachChild(node, visit);
      node.jsDoc?.forEach(visit);
    }
    visit(file);
    return offsets;
  }
}

self.onmessage = () => initialize((context, data) => new ScriptWorker(context, data));
