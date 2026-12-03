// Run in a disposable VS Code extension host via scripts/test-vscode.ps1.
const vscode = require('vscode');
const assert = require('node:assert/strict');
const path = require('node:path');
const fs = require('node:fs');
const delay = ms => new Promise(resolve => setTimeout(resolve, ms));

exports.run = async () => {
  const dir = vscode.workspace.workspaceFolders[0].uri.fsPath;
  async function open(name, text) {
    const file = path.join(dir, name);
    fs.writeFileSync(file, text, { flag: 'wx' });
    return (await vscode.window.showTextDocument(vscode.Uri.file(file))).document;
  }
  async function completion(doc, marker, member) {
    const pos = doc.positionAt(doc.getText().indexOf(marker) + marker.length);
    for (let i = 0; i < 30; ++i) {
      const result = await vscode.commands.executeCommand('vscode.executeCompletionItemProvider', doc.uri, pos);
      if (result?.items.some(item => (item.label.label || item.label) === member)) return;
      await delay(300);
    }
    throw Error('Missing completion ' + member + ' in ' + doc.fileName);
  }
  const ts = await open('普通名称.ts',
    'export async function main(w: QuickExcel.Workbook | null, host: QuickExcel.Host) {\n' +
    'const d = await host.fs.getScopeDirectory(); await d.mkdir("a/b"); d.badMethod(); }');
  await completion(ts, 'await d.', 'getDirectory');
  const hover = await vscode.commands.executeCommand('vscode.executeHoverProvider', ts.uri,
    ts.positionAt(ts.getText().indexOf('mkdir') + 1));
  assert.match(hover.flatMap(h => h.contents.map(c => c.value || c)).join(' '), /DirectoryHandle/);
  for (let i = 0; i < 30 && !vscode.languages.getDiagnostics(ts.uri).length; ++i) await delay(300);
  const errors = vscode.languages.getDiagnostics(ts.uri).filter(d => d.severity === vscode.DiagnosticSeverity.Error);
  assert.equal(errors.length, 1, JSON.stringify(errors));
  assert.match(errors[0].message, /badMethod/);
  const js = await open('main.quickxl.js',
    '/** @param {QuickExcel.Host} h */\nexport function main(w,h) { h.createWorkbook(); }');
  await completion(js, '{ h.', 'fs');
  const plain = await open('demo.js', 'export async function main(w, host) { const dir = await host.fs.getScopeDirectory(); await dir.mkdir("a"); }');
  await completion(plain, 'await dir.', 'createFile');
  const position = plain.positionAt(plain.getText().indexOf('mkdir') + 2);
  const hints = await vscode.commands.executeCommand('vscode.executeHoverProvider', plain.uri, position);
  assert(hints.some(h => h.range?.contains(position) && h.contents.some(c => c.value?.includes('DirectoryHandle'))));
  const builtin = await open('lib.quickxl.ts', 'import dayjs from "dayjs"; dayjs().format();');
  await completion(builtin, 'dayjs().', 'add');
  const ordinary = await open('web.ts', 'document.title;');
  await completion(ordinary, 'document.', 'body');
  await vscode.workspace.getConfiguration('quickexcel').update('cliPath', process.env.QE_TEST_CLI, vscode.ConfigurationTarget.Global);
  const run = await open('脚本 & test.quickxl.ts',
    'export async function main() { const wb = new Workbook(); console.log("成功"); await wb.saveAs("done.xlsx"); }');
  const ended = new Promise(resolve => {
    const listener = vscode.tasks.onDidEndTaskProcess(e => {
      if (e.execution.task.definition.script !== run.fileName) return;
      listener.dispose(); resolve(e.exitCode);
    });
  });
  await vscode.commands.executeCommand('quickexcel.run');
  assert.equal(await Promise.race([ended, delay(30000)]), 0);
  assert(fs.existsSync(path.join(dir, 'done.xlsx')));
  fs.writeFileSync(path.join(dir, 'passed'), 'ok');
};
