'use strict';
const vscode = require('vscode');
const path = require('node:path');
const fs = require('node:fs');

const window = vscode.window;
const xlsx = { Excel: ['xlsx'] };
const picker = async options => (await window.showOpenDialog({ canSelectMany: false, ...options }))?.[0];

async function executable() {
  const settings = vscode.workspace.getConfiguration('quickexcel');
  const configured = settings.get('cliPath');
  const dirs = (process.env.PATH || '').split(path.delimiter);
  if (process.env.LOCALAPPDATA) dirs.push(path.join(process.env.LOCALAPPDATA, 'Programs', 'QuickExcel', 'bin'));
  const candidates = configured ? [configured] : dirs.filter(d => path.isAbsolute(d)).map(d => path.join(d, 'quickxl-cli.exe'));
  const valid = file => path.isAbsolute(file) && path.basename(file).toLowerCase() === 'quickxl-cli.exe' &&
    fs.statSync(file, { throwIfNoEntry: false })?.isFile();
  const found = candidates.find(valid);
  if (found) return found;
  const uri = await picker({ title: '选择 quickxl-cli.exe，保存为当前用户设置', filters: { CLI: ['exe'] } });
  if (!uri) return;
  if (!valid(uri.fsPath)) throw Error('请选择 quickxl-cli.exe。');
  await settings.update('cliPath', uri.fsPath, vscode.ConfigurationTarget.Global);
  return uri.fsPath;
}

async function newScript() {
  const lang = await window.showQuickPick(['TypeScript', 'JavaScript'], { title: '新建 QuickExcel 脚本' });
  if (!lang) return;
  const ts = lang === 'TypeScript';
  const uri = await window.showSaveDialog({
    defaultUri: vscode.Uri.file(path.join(vscode.workspace.workspaceFolders?.[0]?.uri.fsPath || require('node:os').homedir(),
      ts ? 'main.quickxl.ts' : 'main.quickxl.js')),
    filters: { [lang]: [ts ? 'ts' : 'js'] }
  });
  if (!uri) return;
  const signature = ts ? 'export async function main(workbook: QuickExcel.Workbook | null, host: QuickExcel.Host)' :
    '/**\n * @param {QuickExcel.Workbook | null} workbook\n * @param {QuickExcel.Host} host\n */\nexport async function main(workbook, host)';
  const content = signature + ' {\n  const book = workbook ?? host.createWorkbook();\n' +
    '  console.log(book.getActiveWorksheet().getName());\n  return book;\n}\n';
  await fs.promises.writeFile(uri.fsPath, content, { flag: 'wx' });
  await window.showTextDocument(uri);
}

async function options(args) {
  const flags = await window.showQuickPick([
    { label: '输入工作簿', flag: '--input' }, { label: '输出工作簿（新文件）', flag: '--out' },
    { label: '授权读写目录', flag: '--safe-scope' }, { label: '授权网络主机', flag: '--allow-host' },
    { label: '执行报告（新文件）', flag: '--report' }
  ], { canPickMany: true, title: '选择本次运行参数' });
  if (!flags) return false;
  for (const { label: title, flag } of flags) {
    if (flag === '--allow-host') {
      const hosts = await window.showInputBox({ title, prompt: '输入精确主机名，多个名称用逗号分隔' });
      if (!hosts?.trim()) return false;
      for (const host of hosts.split(',').map(s => s.trim()).filter(Boolean)) args.push(flag, host);
      continue;
    }
    const uri = flag === '--safe-scope' ? await picker({ title, canSelectFolders: true, canSelectFiles: false }) :
      flag === '--input' ? await picker({ title, filters: xlsx }) :
        await window.showSaveDialog({ title, filters: flag === '--out' ? xlsx : { JSONL: ['jsonl'] } });
    if (!uri) return false;
    args.push(flag, uri.fsPath);
  }
  return true;
}

async function run(withOptions) {
  const document = window.activeTextEditor?.document;
  if (!document || document.uri.scheme !== 'file' || !/\.(js|ts)$/i.test(document.fileName) ||
      /\.d\.ts$/i.test(document.fileName)) throw Error('请先打开本地 .js 或 .ts 脚本。');
  if (process.platform !== 'win32') throw Error('运行脚本需要 Windows 版 quickxl-cli.exe。');
  const cli = await executable();
  if (!cli) return;
  const args = ['run', document.fileName];
  if (withOptions && !await options(args)) return;
  if (document.isClosed || (document.isDirty && !await document.save())) return;
  const task = new vscode.Task({ type: 'quickexcel', script: document.fileName, args },
    vscode.workspace.getWorkspaceFolder(document.uri) || vscode.TaskScope.Global,
    path.basename(document.fileName), 'QuickExcel',
    new vscode.ProcessExecution(cli, args, { cwd: path.dirname(document.fileName) }), ['$tsc']);
  task.presentationOptions = { reveal: vscode.TaskRevealKind.Always, panel: vscode.TaskPanelKind.Dedicated };
  return vscode.tasks.executeTask(task);
}

exports.activate = context => {
  for (const [name, handler] of Object.entries({ new: newScript, run: () => run(false), options: () => run(true) })) {
    context.subscriptions.push(vscode.commands.registerCommand('quickexcel.' + name, async () => {
      if (!vscode.workspace.isTrusted) return;
      try { return await handler(); }
      catch (err) { window.showErrorMessage('QuickExcel — ' + err.message); }
    }));
  }
};
