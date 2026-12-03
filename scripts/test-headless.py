"""Exercise the Windows console apphost, isolated Action worker, XLSX writer and JSONL contract."""
import argparse
import _winapi
import json
import os
from pathlib import Path
import msvcrt
import signal
import subprocess
import sys
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from tempfile import mkdtemp
from zipfile import ZipFile, ZIP_DEFLATED


def workbook(path):
    sheet_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    with ZipFile(path, "w", ZIP_DEFLATED) as book:
        book.writestr("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
            <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            </Types>""")
        for part, kind, target in [("_rels/.rels", "officeDocument", "xl/workbook.xml"),
                                   ("xl/_rels/workbook.xml.rels", "worksheet", "worksheets/sheet1.xml")]:
            book.writestr(part, f'<Relationships xmlns="{package_ns}"><Relationship Id="rId1" Type="{rel_ns}/{kind}" Target="{target}"/></Relationships>')
        book.writestr("xl/workbook.xml", f'<workbook xmlns="{sheet_ns}" xmlns:r="{rel_ns}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>')
        book.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{sheet_ns}"><sheetData><row r="1"><c r="A1"><v>3</v></c></row></sheetData></worksheet>')


def sheet_bytes(path):
    with ZipFile(path) as result:
        assert not any(p.startswith("scripts/") for p in result.namelist())
        return result.read("xl/worksheets/sheet1.xml")


def test_create_workbook(run, root, script, book):
    cwd = root / "working directory"
    cwd.mkdir()
    args = ["run", script]
    report = cwd / "no-output.jsonl"
    script.write_text("export function main(w) { if (w !== null) throw Error('expected null'); }", encoding="utf-8")
    run(0, *args, "--report", report, cwd=cwd)
    row = json.loads(report.read_text("utf-8"))
    assert row["status"] == "ok" and row["input"] is None and row["output"] is None and not row["workbookPublished"], row
    failed = cwd / "failed.xlsx"
    run(1, *args, "--out", failed, cwd=cwd)
    run(2, "batch", book.parent, "--script", script, "--out-dir", cwd)
    run(2, *args, "--pattern", "*.xlsx")
    run(2, *args, "--out-dir", cwd)

    target = cwd / "created.xlsx"
    report = cwd / "created.jsonl"
    script.write_text("""export function main(w, host) {
        if (w !== null) throw Error('expected null');
        const sheet = host.createWorkbook().getActiveWorksheet();
        sheet.getRange('A1').setValue(160);
        sheet.getRange('B1').setFormula('=A1*2');
    }""", encoding="utf-8")
    run(0, "run", "--out", target, "--script", script, "--report", report, cwd=cwd)
    row = json.loads(report.read_text("utf-8"))
    assert row["input"] is None and row["output"] == str(target) and row["workbookPublished"], row
    sheet = sheet_bytes(target)
    assert b">160<" in sheet and b">320<" in sheet
    run(0, *args, cwd=cwd)

    script.write_text("""export async function main(w, host) {
        const dir = await host.fs.getScopeDirectory();
        const input = await (await dir.getFile('01.xlsx', {fileAccess:'r'})).openWorkbook(true);
        const created = await host.createWorkbook();
        const cell = created.getActiveCell();
        cell.setValue(input.workbook.getActiveWorksheet().getRange('A1').getValue() + 160);
        await input.close();
        await created.saveAs('新建.xlsx');
        cell.setValue(164);
    }""", encoding="utf-8")
    named_args = [*args, "--safe-scope", book.parent]
    run(0, *named_args, cwd=cwd)
    named = cwd / "新建.xlsx"
    assert b">163<" in sheet_bytes(named)
    saved = named.read_bytes()
    run(1, *named_args, cwd=cwd)
    assert named.read_bytes() == saved

    setup = """export async function main(w, host) {
        const first = new Workbook(), second = host.createWorkbook();
        const a = first.createWorksheet('sheet1').getCell('A1');
        const b = second.createWorksheet('sheet1').getCell('A1');
        a.setValue(165);
        b.setValue(166);
        if (w !== null) {
            if (w.getActiveCell().getValue() !== 3) throw Error('changed input');
            w.getActiveCell().setValue(167);
        }
        if (a.getValue() !== 165 || b.getValue() !== 166) throw Error('shared state');
    """
    script.write_text(setup + "}", encoding="utf-8")
    run(1, *args, "--out", failed, cwd=cwd)
    fallback = cwd / "fallback.xlsx"
    run(0, *args, "--input", book, "--out", fallback, cwd=cwd)
    assert b">167<" in sheet_bytes(fallback)
    script.write_text(setup + "return first; }", encoding="utf-8")
    selected = cwd / "returned.xlsx"
    run(0, *args, "--input", book, "--out", selected, cwd=cwd)
    assert b">165<" in sheet_bytes(selected)
    script.write_text(setup + "return second; }", encoding="utf-8")
    selected2 = cwd / "returned2.xlsx"
    run(0, *args, "--out", selected2, cwd=cwd)
    assert b">166<" in sheet_bytes(selected2)
    for body in ['await b.saveAs("../escape.xlsx");', 'await b.saveAs("rollback.xlsx"); throw Error("fail");']:
        script.write_text("export async function main(w,h) {const b=h.createWorkbook();" + body + "}", encoding="utf-8")
        run(1, *args, cwd=cwd)
    assert set(cwd.glob("*.xlsx")) == {named, target, fallback, selected, selected2}
    assert not (root / "escape.xlsx").exists()


def test_scoped_creation(run, root, script):
    scope = root / "scope"
    scope.mkdir()
    args = ["run", script.name, "--safe-scope", "./scope"]
    report = root / "scoped.jsonl"
    script.write_text("""export async function main(w, host) {
        if (w !== null) throw Error('expected null');
        const dir = await host.fs.getScopeDirectory();
        const dest = await dir.mkdir('result');
        const file = await dest.createFile('demo.xlsx');
        const wb = new Workbook();
        wb.createWorksheet('sheet1').getCell('A1').setValue('123');
        await wb.saveAs(file);
    }""", encoding="utf-8")
    run(0, *args, "--report", report, cwd=root)
    row = json.loads(report.read_text("utf-8"))
    assert row["fileEffects"] == "published" and not row["workbookPublished"] and row["output"] is None, row
    target = scope / "result" / "demo.xlsx"
    with ZipFile(target) as result:
        assert b'name="sheet1"' in result.read("xl/workbook.xml")
        strings = result.read("xl/sharedStrings.xml") if "xl/sharedStrings.xml" in result.namelist() else b""
        assert b">123<" in sheet_bytes(target) + strings
    saved = target.read_bytes()
    for name in ["demo.xlsx", "../escape.xlsx"]:
        script.write_text("""export async function main(w, host) {
            const dest = await (await host.fs.getScopeDirectory()).getDirectory('result');
            await dest.createFile(""" + json.dumps(name) + """);
        }""", encoding="utf-8")
        run(1, *args, cwd=root)
    assert target.read_bytes() == saved and not (scope / "escape.xlsx").exists()

    script.write_text("""export async function main(w, host) {
        const dir = await (await host.fs.getScopeDirectory()).mkdir('result');
        await dir.createFile('unused.xlsx');
        const first = new Workbook(), second = host.createWorkbook();
        first.createWorksheet('One').getCell('A1').setValue(101);
        first.createWorksheet('Two').getCell('A1').setValue(102);
        second.getActiveCell().setValue(103);
        const left = await dir.createFile('first.xlsx');
        const stale = await dir.createFile('first.xlsx');
        await first.saveAs(left);
        await second.saveAs(await dir.createFile('second.xlsx'));
        await second.saveAs(stale);
    }""", encoding="utf-8")
    # Both successful copies survive the subsequent conflict. A grant alone creates no file.
    run(1, *args, cwd=root)
    assert not (target.parent / "unused.xlsx").exists()
    assert b">101<" in sheet_bytes(target.parent / "first.xlsx")
    with ZipFile(target.parent / "first.xlsx") as result:
        assert b">102<" in result.read("xl/worksheets/sheet2.xml")
    assert b">103<" in sheet_bytes(target.parent / "second.xlsx")

    script.write_text("""export async function main(w, host) {
        const dir = await host.fs.getScopeDirectory();
        const wb = host.createWorkbook();
        await wb.saveAs(await dir.createFile('reserved.xlsx'));
    }""", encoding="utf-8")
    run(1, *args, "--out", scope / "reserved.xlsx", cwd=root)
    assert not (scope / "reserved.xlsx").exists()


def test_typescript(run, root, book):
    script = root / "typed action.ts"
    script.write_text("""export function main(input: QuickExcel.Workbook | null, host: QuickExcel.Host) {
        if (input === null) {
            const created: QuickExcel.MemoryWorkbook = new Workbook();
            created.createWorksheet("Data").getCell("A1").setValue(171);
            return created;
        }
        const cell = input.getActiveCell();
        cell.setValue(Number(cell.getValue()) + 171);
        return input;
    }""", encoding="utf-8")
    original = book.read_bytes()
    for name, args, expected in [
        ("typed-new", [script], b">171<"),
        ("typed-input", [script, "--input", book], b">174<"),
        ("typed-legacy", [book, "--script", script], b">174<"),
    ]:
        target = root / (name + ".xlsx")
        run(0, "run", *args, "--out", target)
        assert expected in sheet_bytes(target)

    for suffix in [".tsx", ".d.ts"]:
        unsupported = script.with_suffix(suffix)
        unsupported.write_bytes(script.read_bytes())
        run(2, "run", unsupported, "--input", book)
        run(2, "run", book, "--script", unsupported)

    script.write_text("""export async function main(w: QuickExcel.Workbook, host: QuickExcel.Host) {
        await (await host.fs.getScopeDirectory()).mkdir("must-not-run");
        const invalid: number = "text";
        w.getActiveCell().setValue(invalid);
    }""", encoding="utf-8")
    report = root / "type-error.jsonl"
    target = root / "type-error.xlsx"
    result = run(1, "run", script, "--input", book, "--out", target, "--safe-scope", root, "--report", report)
    assert (script.name + "(3,15): TS2322:").encode() in result.stderr, result.stderr
    row = json.loads(report.read_text("utf-8"))
    assert row["status"] == "failed" and row["errorCode"] == "CompilationFailed", row
    assert not row["workbookPublished"] and row["fileEffects"] == "none", row
    assert not target.exists() and not (root / "must-not-run").exists()
    assert book.read_bytes() == original


def test_console(cli, root):
    script = root / "console.js"
    script.write_text("""
console.info("loaded");
export function main() {
  console.log("中文", { value: 42 });
  console.debug("debug");
  console.warn("warning");
  console.error("fault");
  throw Error("failed after logging");
}
""", encoding="utf-8")
    p = subprocess.run([cli, "run", script], capture_output=True, encoding="utf-8", timeout=15)
    assert p.returncode == 1 and "failed after logging" in p.stderr, p
    assert p.stdout.splitlines()[:-1] == ["[info] loaded", "中文 {value: 42}", "[debug] debug"], p
    assert p.stderr.splitlines()[:2] == ["[warn] warning", "[error] fault"], p
    script.write_text(r"""
export function main() {
  console.log("\x1b" + "中".repeat(3000));
  for (let i = 1; i <= 105; ++i) console.log(i);
}
""", encoding="utf-8")
    p = subprocess.run([cli, "run", script], capture_output=True, timeout=15)
    assert p.returncode == 0 and len(p.stdout.splitlines()) == 101, p
    assert b"\x1b" not in p.stdout and len(p.stdout.splitlines()[0]) <= 4000
    # A watchdog interruption discards the worker and its buffered logs.
    script.write_text('export function main() { console.log("before timeout"); while(true) {} }', encoding="utf-8")
    p = subprocess.run([cli, "run", script], capture_output=True, timeout=15)
    assert p.returncode == 1 and p.stdout.splitlines()[0] == b"before timeout", p


def test(cli, root, offline):
    test_console(cli, root)
    def run(code, *args, env=None, cwd=None):
        result = subprocess.run([cli, *args], capture_output=True, timeout=90, env=env, cwd=cwd)
        assert result.returncode == code, (args, result.returncode, result.stdout, result.stderr)
        return result

    source = root / "incoming files"
    output = root / "output files"
    source.mkdir()
    output.mkdir()
    book = source / "01.xlsx"
    workbook(book)
    original = book.read_bytes()
    script = root / "action rules.js"
    test_create_workbook(run, root, script, book)
    test_scoped_creation(run, root, script)
    test_typescript(run, root, book)
    script.write_text("export function main(w) {w.getActiveCell().setValue(157);}", encoding="utf-8")
    target = output / "single.xlsx"
    report = root / "single.jsonl"
    single = ["run", book, "--script", script, "--out", target]
    run(0, *single, "--report", report)
    assert json.loads(report.read_text("utf-8"))["workbookPublished"]
    with ZipFile(target) as result:
        assert b">157<" in result.read("xl/worksheets/sheet1.xml")
    assert book.read_bytes() == original
    saved = target.read_bytes()
    run(1, *single)
    run(2, *single, "--report", report)
    assert target.read_bytes() == saved
    named = root / "script named outputs"
    named.mkdir()
    named_input = named / "template.xlsx"
    named_input.write_bytes(original)
    named_args = ["run", named_input, "--script", script]
    script.write_text("""export async function main(w) {
        const cell = w.getActiveCell();
        cell.setValue(157);
        const save = w.saveAs("项目 42.xlsx");
        cell.setValue(158);
        await save;
        return "ignored.xlsx";
    }""", encoding="utf-8")
    named_report = named / "named.jsonl"
    run(0, *named_args, "--report", named_report)
    named_output = named / "项目 42.xlsx"
    named_receipt = json.loads(named_report.read_text("utf-8"))
    assert named_receipt["output"] == str(named_output) and named_receipt["workbookPublished"]
    assert named_receipt["fileEffects"] == "none"
    with ZipFile(named_output) as result:
        assert b">157<" in result.read("xl/worksheets/sheet1.xml")
    named_bytes = named_output.read_bytes()
    run(1, *named_args)
    assert named_output.read_bytes() == named_bytes
    override = output / "override.xlsx"
    run(0, *named_args, "--out", override)
    with ZipFile(override) as result:
        assert b">157<" in result.read("xl/worksheets/sheet1.xml")
    for value in [None, 42, "../outside.xlsx", "CON.xlsx", "template.xlsx", "wrong.csv"]:
        script.write_text("export async function main(w) {await w.saveAs(" + json.dumps(value) + ");}", encoding="utf-8")
        run(1, *named_args)
    script.write_text('export function main(w) { w.getActiveCell().setValue(1); return "ignored.xlsx"; }', encoding="utf-8")
    run(0, *named_args)
    for body in ['await w.saveAs("rollback.xlsx"); throw Error("fail");',
                 'await w.saveAs("one.xlsx"); await w.saveAs("two.xlsx");',
                 'w.files.writeText("//xlsq/data.txt","keep"); await w.saveAs("incompatible.xlsx");']:
        script.write_text("export async function main(w) {" + body + "}", encoding="utf-8")
        run(1, *named_args)
    assert named_input.read_bytes() == original
    assert list(sorted(p.name for p in named.glob("*.xlsx"))) == ["template.xlsx", "项目 42.xlsx"]
    script.write_text("""export async function main(w, h) {
        await w.saveAs("latest.xlsx");
        const dir = await h.fs.getScopeDirectory();
        const target = await dir.getFile("latest.xlsx", {fileMode:"create", fileAccess:"w"});
        try { await target.open(); throw Error("unprotected output"); }
        catch (e) { if (e.code !== "PermissionDenied") throw e; }
        w.getActiveCell().setValue(159);
        await w.saveAs("latest.xlsx");
    }""", encoding="utf-8")
    run(0, *named_args, "--permissions", "fs", "--safe-scope", named)
    with ZipFile(named / "latest.xlsx") as result:
        assert b">159<" in result.read("xl/worksheets/sheet1.xml")
    for options in [["--permissions", "network"], ["--permissions", "fs", "--safe-scope", root.anchor],
                    ["--allow-host", "example.com"], ["--permissions", "network,", "--allow-host", "example.com"],
                    ["--permissions", "network", "--allow-host", "https://example.com"]]:
        run(2, *single, *options)
    run(2, *single, env=dict(os.environ, QUICKEXCEL_NO_SCRIPTS="1"))
    script.write_text("""export async function main(w,h) {
          await Promise.resolve();
          try { await h.fs.getScopeDirectory(); throw Error('unexpected scope'); }
          catch(e) { if(e.code!=='PermissionDenied') throw e; }
          w.getActiveCell().setValue(158);
        }""", encoding="utf-8")
    broken = source / "02.xlsx"
    broken.write_bytes(b"broken")
    for path, code in [(book, 0), (broken, 1)]:
        receipt = root / (path.stem + ".jsonl")
        dest = output / path.name
        run(code, "run", script, "--input", path, "--out", dest, "--report", receipt)
        row = json.loads(receipt.read_text("utf-8"))
        assert row["input"] == str(path) and row["status"] == ("ok" if code == 0 else "failed"), row
        assert row["workbookPublished"] == dest.exists() == (code == 0), row
    script.write_text("export function main(w){ w.files.writeText('//xlsq/scripts/external.js','export function main() {}'); }", encoding="utf-8")
    rewritten = output / "modules.xlsx"
    run(1, "run", book, "--out", rewritten, "--script", script)
    assert not rewritten.exists()
    if offline:
        return
    (root / "lookup.txt").write_text("old", "utf-8")
    selected = root / "selected.xlsx"
    selected.write_bytes(original)
    os.link(book, root / "input-alias.xlsx")
    _winapi.CreateJunction(str(source), str(root / "linked-directory"))
    waiting = threading.Event()
    resume = threading.Event()
    class Server(BaseHTTPRequestHandler):
        def do_GET(self):
            if self.path == "/replace":
                selected.rename(root / "original-selected.xlsx")
                selected.write_bytes(b"replacement")
            if self.path == "/wait":
                waiting.set()
                resume.wait(30)
            self.send_response(302 if self.path == "/redirect" else 200)
            if self.path == "/redirect":
                self.send_header("Location", f"http://localhost:{self.server.server_port}/denied")
            self.end_headers()
            try:
                self.wfile.write(b"received")
            except ConnectionError:
                pass

        def log_message(self, *_):
            pass

    with ThreadingHTTPServer(("127.0.0.1", 0), Server) as server:
        threading.Thread(target=server.serve_forever, daemon=True).start()
        url = f"http://127.0.0.1:{server.server_port}"
        script.write_text(f"""export async function main(w,h) {{
            const dir=await h.fs.getScopeDirectory();
            const f=await dir.getFile('selected.xlsx',{{fileAccess:'r'}});
            const copy=await f.openWorkbook(true);
            await fetch('{url}/replace');
            const cell=copy.workbook.getActiveWorksheet().getRange('A1');
            if (cell.getValue() !== 3) throw Error('detached snapshot changed');
            await copy.close();
        }}""", encoding="utf-8")
        run(0, "run", script, "--input", book, "--out", output / "snapshot.xlsx",
            "--safe-scope", ".", "--allow-host", "127.0.0.1", cwd=root)
        assert selected.read_bytes() == b"replacement"
        for mode in ["fs", "network", "network,fs"]:
            operations = []
            options = ["--permissions", mode]
            if "fs" in mode:
                options.extend(["--safe-scope", root])
                operations.append("""
                    const d=await h.fs.getScopeDirectory();
                    const aux=await (await d.getFile('lookup.txt',{fileMode:'create'})).open();
                    await aux.writeText('updated'); await aux.close();
                    try { await h.fs.getUserSelectedDirectory(); throw Error('unexpected picker'); }
                    catch(e) { if(e.code!=='UnsupportedApi') throw e; }
                    try { await d.getDirectory('linked-directory'); throw Error('reparse directory granted'); }
                    catch(e) { if(e.code!=='UnsupportedApi') throw e; }
                    try { await (await d.getFile('input-alias.xlsx')).open(); throw Error('alias writable'); }
                    catch(e) { if(e.code!=='PermissionDenied') throw e; }
                    const sub=await d.getDirectory('effects',{create:true});
                    const f=await sub.getFile('receipt',{fileMode:'create'});
                    const s=await f.open(); await s.writeText('applied'); await s.close();
                    const input=await d.getDirectory('incoming files');
                    let denied=false;
                    try {await (await input.getFile('01.xlsx')).open();} catch(e) {denied=e.code==='PermissionDenied';}
                    if(!denied) throw Error('managed input writable');
                """)
            if "network" in mode:
                options.extend(["--allow-host", "127.0.0.1"])
                operations.append(f"""
                    if((await (await fetch('{url}/ok')).text()!=='received')) throw Error('response');
                    let blocked=false; try {{await fetch('{url}/redirect');}} catch {{blocked=true;}}
                    if(!blocked) throw Error('redirect');
                """)
            # A late XLSQ-only edit must preserve the auxiliary side effects in the receipt.
            operations.append("w.getActiveCell().setValue(159);")
            if "," in mode:
                operations.append("localStorage.set('key','value');")
            script.write_text("export async function main(w,h) {" + "\n".join(operations) + "}", encoding="utf-8")
            receipt = root / f"{mode}.jsonl"
            out = output / f"{mode}.xlsx"
            run(1 if "," in mode else 0, "run", book, "--out", out, "--script", script, *options, "--report", receipt)
            record = json.loads(receipt.read_text("utf-8"))
            assert record["fileEffects"] == ("published" if "fs" in mode else "none"), record
            assert record["httpEffects"] == ("possiblySent" if "network" in mode else "none"), record
            if "," in mode:
                assert record["errorCode"] == "SaveFailed" and not out.exists(), record
        script.write_text(f"""export async function main(w) {{
            await fetch('{url}/ok');
            while (true) {{ }}
        }}""", encoding="utf-8")
        receipt = root / "timeout.jsonl"
        timed_out = output / "timeout.xlsx"
        run(1, "run", book, "--out", timed_out, "--script", script, "--permissions", "network",
            "--allow-host", "127.0.0.1", "--report", receipt)
        row = json.loads(receipt.read_text("utf-8"))
        assert row["httpEffects"] == "possiblySent" and not row["workbookPublished"] and not timed_out.exists(), row
        for case in ["conflict", "report-fault", "cancel"]:
            waiting.clear()
            resume.clear()
            script.write_text(f"export async function main(w) {{await fetch('{url}/wait');w.getActiveCell().setValue(160);}}", encoding="utf-8")
            receipt = root / f"{case}.jsonl"
            dest = root / case
            dest.mkdir()
            proc = subprocess.Popen([cli, "run", script, "--input", book,
                "--out", dest / "01.xlsx", "--allow-host", "127.0.0.1",
                "--report", receipt], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                creationflags=subprocess.CREATE_NEW_PROCESS_GROUP)
            try:
                assert waiting.wait(20), (case, proc.poll())
                if case == "conflict":
                    (dest / "01.xlsx").write_bytes(b"competing creator")
                elif case == "cancel":
                    proc.send_signal(signal.CTRL_BREAK_EVENT)
                if case == "report-fault":
                    # Windows byte-range locks apply to other handles that already have the file open.
                    with receipt.open("rb") as guard:
                        msvcrt.locking(guard.fileno(), msvcrt.LK_NBLCK, 65536)
                        resume.set()
                        stdout, stderr = proc.communicate(timeout=30)
                else:
                    if case != "cancel":
                        resume.set()
                    stdout, stderr = proc.communicate(timeout=30)
                expected = {"report-fault": 2, "conflict": 1, "cancel": 3}[case]
                assert proc.returncode == expected, (case, proc.returncode, stdout, stderr)
                rows = [json.loads(line) for line in receipt.read_text("utf-8").splitlines()]
                if case == "conflict":
                    assert (dest / "01.xlsx").read_bytes() == b"competing creator"
                    assert len(rows) == 1 and rows[0]["errorCode"] == "OutputConflict" and not rows[0]["workbookPublished"]
                elif case == "cancel":
                    assert len(rows) == 1 and rows[0]["status"] == "cancelled" and not list(dest.iterdir())
                    assert rows[0]["httpEffects"] == "possiblySent"
                else:
                    assert b">160<" in sheet_bytes(dest / "01.xlsx")
            finally:
                resume.set()
                if proc.poll() is None:
                    proc.kill()
                    proc.wait()
        server.shutdown()
    assert (root / "effects/receipt").read_bytes() == b"applied"
    assert (root / "lookup.txt").read_bytes() == b"updated"
    assert book.read_bytes() == original


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("cli", type=Path)
    parser.add_argument("--offline", action="store_true")
    args = parser.parse_args()
    if not args.offline and os.environ.get("QUICKEXCEL_TEST_CONSOLE") != "1":
        # Supply a private, hidden Windows console for a real targeted Ctrl+Break event.
        startup = subprocess.STARTUPINFO()
        startup.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        startup.wShowWindow = 0
        child = subprocess.run([sys.executable, __file__, *sys.argv[1:]], env=dict(os.environ, QUICKEXCEL_TEST_CONSOLE="1"),
                               creationflags=subprocess.CREATE_NEW_CONSOLE, startupinfo=startup, capture_output=True)
        sys.stdout.buffer.write(child.stdout)
        sys.stderr.buffer.write(child.stderr)
        sys.exit(child.returncode)
    folder = Path(mkdtemp(prefix="headless-", dir=Path(__file__).resolve().parents[1] / "artifacts"))
    test(args.cli.resolve(), folder, args.offline)
    print(f"PASS: console integration, evidence {folder}")
