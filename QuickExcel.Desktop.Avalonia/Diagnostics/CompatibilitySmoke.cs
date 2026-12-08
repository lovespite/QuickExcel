using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Threading;
using Avalonia.VisualTree;
using QuickExcel.Domain;
using QuickExcel.Presentation;
using QuickExcel.Storage;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private sealed class CompatibilitySmokeFiles : ILocalFileDialogs
    {
        public string? NextSave;
        public int SaveCalls;
        public FileDialogRequest? LastSave;
        public Task<LocalFileSelection?> OpenAsync(FileDialogRequest request) => Task.FromResult<LocalFileSelection?>(null);
        public Task<LocalFileSelection?> SaveAsync(FileDialogRequest request)
        {
            SaveCalls++; LastSave = request;
            return Task.FromResult(NextSave is null ? null : new LocalFileSelection(NextSave));
        }
    }

    private async Task RunCompatibilitySmokeAsync(string directory)
    {
        Directory.CreateDirectory(directory); var checks = new List<string>(); Exception? failure = null;
        void Check(bool value, string label) { if (!value) throw new InvalidOperationException(label); checks.Add(label); }
        static Task Layout() => Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background).GetTask();
        static void Click(Window window, string caption) => window.GetVisualDescendants().OfType<Button>()
            .Single(button => button.Content as string == caption).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        void AcceptReport() => _dialogDriver = async window => { await Layout(); Click(window, "另存受支持副本"); };
        try
        {
            var files = new CompatibilitySmokeFiles(); _files = files; _clipboard = new MemoryClipboard();
            var source = Path.Combine(directory, "compatibility-source.xlsx");
            var sheet = new WorksheetSnapshot(SheetId.New(), "兼容性示例", [
                new(new(0, 0), new(CellContent.FromLiteral(CellValue.FromText("原始值")))),
                new(new(1, 1), new(CellContent.FromFormula("=UNKNOWN_FN(1)"), new(CellValue.FromNumber(7), CalculationState.Stale, 0, 0, 0))),
                new(new(2, 2), new(CellContent.FromRichText(new([new TextRun("保留富文本")]))))]);
            new TypedWorkbookStorage().Save(source, new WorkbookSnapshot(Guid.NewGuid(), 0, ExcelDateSystem.Windows1900, [sheet]));
            using (var zip = ZipFile.Open(source, ZipArchiveMode.Update))
            {
                const string part = "xl/worksheets/sheet1.xml";
                XDocument xml; using (var input = zip.GetEntry(part)!.Open()) xml = XDocument.Load(input);
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                foreach (var row in xml.Root!.Element(ns + "sheetData")!.Elements(ns + "row"))
                    row.SetAttributeValue("futureRowLayout", "row-" + (string?)row.Attribute("r"));
                xml.Root!.Add(new XElement(ns + "customSheetViews", new XElement(ns + "customSheetView",
                    new XAttribute("guid", "{86A0202C-6747-4F98-BA3B-B964C0800EA5}"), new XAttribute("view", "normal"))));
                zip.GetEntry(part)!.Delete(); using var output = zip.CreateEntry(part).Open(); xml.Save(output);
            }
            var original = await File.ReadAllBytesAsync(source);
            await OpenPathAsync(source); await Layout();
            Check(Document.Snapshot.FileState!.CompatibilityIssues.Length > 0, "Fixture contains unsupported worksheet views");
            Check(await SaveAsync(false) && files.SaveCalls == 0, "Unchanged source saves without a compatibility prompt or picker");
            Check(original.SequenceEqual(File.ReadAllBytes(source)), "Unchanged save preserves original package bytes");
            _grid.Select(new(0, 0)); _grid.BeginEdit(); _grid.CellEditor.Text = "修改后值";
            var beforeReport = Document.Snapshot.Revision;
            _dialogDriver = async window =>
            {
                await Layout();
                Check(window.Name == "CompatibilityReportDialog" && window.Title == "保存兼容性报告", "Save opens the detailed compatibility report");
                var overwrite = window.GetVisualDescendants().OfType<Button>().Single(button => button.Content as string == "覆盖");
                Check(overwrite.IsEnabled && !overwrite.IsDefault &&
                    (overwrite.Background as ISolidColorBrush)?.Color == Color.Parse("#FDE7E7") &&
                    (overwrite.Foreground as ISolidColorBrush)?.Color == Color.Parse("#C62828"), "Overwrite button uses a pale red background and red text without becoming the default action");
                Check(window.GetVisualDescendants().OfType<TextBlock>().Any(text => text.Text?.Contains("覆盖会直接替换当前文件") == true), "Save report explains that overwrite replaces the current file");
                var groups = window.GetVisualDescendants().OfType<Expander>().ToArray();
                var loss = groups.Single(group => group.Header!.ToString()!.StartsWith("潜在损失"));
                Check(loss.IsExpanded && groups.Length >= 3, "Save report expands losses and separates calculation and preservation notices");
                var rows = ((StackPanel)loss.Content!).Children.OfType<ListBox>().Single().Items.Cast<CompatibilityIssueView>().ToArray();
                Check(rows.Any(row => row.Feature.Contains("customSheetViews") && row.Location.Contains("兼容性示例") && row.Location.Contains("xl/worksheets/sheet1.xml") && row.Impact.Contains("不会写入受支持副本")), "Loss rows include feature, worksheet, package location and save impact");
                var repeated = rows.Where(row => row.Feature == "row/@futureRowLayout").ToArray();
                Check(repeated.Length == 1 && repeated[0].Count == 1 && repeated[0].AffectedRowCount == 3,
                    "Three occurrences of the same row attribute form one feature type with three affected rows");
                Check(loss.Header!.ToString()!.Contains("（2 类）") && loss.Header.ToString()!.Contains("受影响 3 行"),
                    "Actual report header separates feature-type count from affected-row count");
                Check(((StackPanel)loss.Content!).GetVisualDescendants().OfType<TextBlock>().Any(text =>
                        text.Text?.Contains("row/@futureRowLayout") == true && text.Text.Contains("受影响 3 行")),
                    "Actual report item renders the affected-row count for the repeated row attribute");
                Check(Document.GetCellInput(0, 0, 0) == "修改后值" && !_grid.IsEditing, "Save report inspects the committed cell draft");
                beforeReport = Document.Snapshot.Revision;
                Click(window, "复制报告"); await Layout();
                var copied = ((MemoryClipboard)_clipboard).Value.Text!;
                Check(copied.Contains("customSheetViews") && copied.Contains("兼容性示例") && copied.Contains("UNKNOWN_FN") && copied.Contains("富文本"), "Copy includes the full loss, calculation and preserved-content report");
                Check(copied.Contains("【潜在损失】2 类") && copied.Contains("受影响 3 行"),
                    "Copied report uses semantic type totals and distinct affected-row totals");
                using var bitmap = new RenderTargetBitmap(new PixelSize((int)window.Bounds.Width, (int)window.Bounds.Height), new Vector(96, 96));
                bitmap.Render(window); bitmap.Save(Path.Combine(directory, "save-compatibility-report.png"), PngBitmapEncoderOptions.Default);
                Click(window, "取消");
            };
            Check(!await SaveAsync(false) && Document.IsDirty && files.SaveCalls == 0, "Cancel retains edits without opening the save picker");
            Check(Document.Snapshot.Revision == beforeReport && !Document.ScriptsEnabled, "Viewing and copying the report does not mutate content or enable scripts");
            _dialogDriver = async window => { await Layout(); window.Close(); };
            Check(!await SaveAsync(true) && Document.IsDirty && files.SaveCalls == 0, "Closing the report cancels Save As without discarding edits");
            AcceptReport();
            Check(!await SaveAsync(false) && Document.IsDirty && files.SaveCalls == 1, "Canceling the picker after report confirmation retains edits");
            Check(files.LastSave!.SuggestedName!.Contains("受支持副本"), "Save picker suggests an explicit supported-copy filename");
            files.NextSave = source; AcceptReport();
            Check(!await SaveAsync(false) && Document.IsDirty, "Confirmed lossy save still rejects overwriting the original file");
            Check(original.SequenceEqual(File.ReadAllBytes(source)), "Canceled and rejected saves leave original bytes intact");
            files.NextSave = Path.Combine(directory, "supported-copy.xlsq"); AcceptReport();
            var sessionId = Document.Session.SessionId;
            Check(await SaveAsync(false) && !Document.IsDirty && _workspace.FilePath == files.NextSave, "Explicit report confirmation saves and binds the supported copy");
            var copy = _services.Storage.Open(files.NextSave);
            Check(copy.Sheets[0].GetCell(0, 0)!.Content.LiteralValue.TextValue == "修改后值" && copy.FileState!.CompatibilityIssues.IsEmpty, "Supported copy contains the edits and removes only unsupported content");
            Check(copy.Sheets[0].GetCell(2, 2)!.Content.RichText?.Text == "保留富文本", "Supported copy retains modeled rich text");
            Check(original.SequenceEqual(File.ReadAllBytes(source)), "Successful copy also preserves the original file");
            var pickerCalls = files.SaveCalls;
            Check(Document.Session.SessionId == sessionId && Document.CanUndo && Document.Snapshot.FileState!.SourcePath == files.NextSave &&
                Document.Snapshot.FileState.CompatibilityIssues.IsEmpty, "Saved XLSQ adopts the supported package provenance without replacing the session or history");
            _dialogDriver = async window => { await Layout(); Click(window, "取消"); };
            Check(await SaveAsync(false) && files.SaveCalls == pickerCalls, "Supported XLSQ saves again without reopening or repeating the loss prompt");
            _workspace.Editor.SetCell(0, 0, 0, "副本新修改"); Synchronize();
            Check(await SaveAsync(false) && files.SaveCalls == pickerCalls, "Further edits to the supported XLSQ save without a loss prompt");
            await History(false);
            Check(Document.GetCellInput(0, 0, 0) == "修改后值" && await SaveAsync(false) && files.SaveCalls == pickerCalls,
                "Undo retains the supported package provenance and saves without a loss prompt");
            Check(original.SequenceEqual(File.ReadAllBytes(source)), "Repeated supported-copy saves and undo leave the XLSX source intact");
            _dialogDriver = async window =>
            {
                await Layout();
                Check(window.Name == "CompatibilityReportDialog" && window.Title == "兼容性报告" &&
                    !window.GetVisualDescendants().OfType<Button>().Any(button => button.Content as string is "另存受支持副本" or "覆盖"), "Menu report shares the detailed view without save actions");
                Click(window, "关闭");
            };
            await CompatibilityAsync();
            await OpenPathAsync(source); _workspace.Editor.SetCell(0, 0, 0, "覆盖后的值"); Synchronize();
            var openedVersion = _workspace.Version;
            _dialogDriver = async window =>
            {
                await Layout(); await File.AppendAllTextAsync(source, "external change"); Click(window, "覆盖");
            };
            Check(!await SaveAsync(false) && Document.IsDirty && files.SaveCalls == pickerCalls,
                "Overwrite detects changes made while the report is open and retains edits without a picker");
            Check(File.ReadAllText(source).EndsWith("external change") && _workspace.Version == openedVersion,
                "Rejected overwrite keeps externally modified bytes and the opened version");
            await File.WriteAllBytesAsync(source, original); await OpenPathAsync(source);
            _workspace.Editor.SetCell(0, 0, 0, "覆盖后的值"); Synchronize();
            _dialogDriver = async window => { await Layout(); Click(window, "覆盖"); };
            Check(await SaveAsync(true) && !Document.IsDirty && _workspace.FilePath == source && files.SaveCalls == pickerCalls,
                "Overwrite from Save As directly saves the opened file without a picker");
            var overwritten = new TypedWorkbookStorage().Open(source);
            Check(overwritten.Sheets[0].GetCell(0, 0)!.Value.TextValue == "覆盖后的值" && overwritten.FileState!.CompatibilityIssues.IsEmpty,
                "Overwrite replaces original bytes with current edits and removes reported unsupported content");
            Check(overwritten.Sheets[0].GetCell(2, 2)!.Content.RichText?.Text == "保留富文本" && _workspace.Version == FileVersions.Read(source),
                "Overwrite preserves rich text and updates the checked file fingerprint");
            _dialogDriver = async window => { await Layout(); Click(window, "取消"); };
            Check(await SaveAsync(false) && files.SaveCalls == pickerCalls, "Confirmed overwrite also saves again without repeating the loss prompt");

            var encrypted = Path.Combine(directory, "password-agile.xlsx");
            var protectedVersion = FileVersions.Read(encrypted);
            var priorDocument = Document;
            _dialogDriver = async window =>
            {
                await Layout();
                Check(window.GetVisualDescendants().OfType<TextBox>().Single().PasswordChar != '\0', "The workbook password field is masked");
                Click(window, "取消");
            };
            await OpenPathAsync(encrypted);
            Check(Document == priorDocument && _workspace.FilePath == source, "Cancelling the password prompt keeps the current workbook");
            _dialogDriver = async window =>
            {
                await Layout();
                window.GetVisualDescendants().OfType<TextBox>().Single().Text = "wrong";
                _dialogDriver = async retry =>
                {
                    await Layout();
                    Check(retry.GetVisualDescendants().OfType<TextBlock>().Any(t => t.Text?.Contains("密码不正确") == true),
                        "A wrong opening password prompts for a retry");
                    retry.GetVisualDescendants().OfType<TextBox>().Single().Text = "口令42!";
                    Click(retry, "确定");
                };
                Click(window, "确定");
            };
            await OpenPathAsync(encrypted);
            Check(!Document.IsReadOnly && Document.GetCellInput(0, 0, 0) == "Password fixture", "The opening password alone enables editing");
            _workspace.Editor.SetCell(0, 2, 0, "encrypted edit");
            if (TypedWorkbookStorage.SaveIssues(Document.Snapshot).Count != 0)
                _dialogDriver = async w => { await Layout(); Click(w, "覆盖"); };
            Check(await SaveAsync(false) && FileVersions.Read(encrypted) != protectedVersion &&
                new TypedWorkbookStorage().Open(encrypted, default, "口令42!").Sheets[0].GetCell(2, 0)!.Value.TextValue == "encrypted edit",
                "Save writes edits directly to the encrypted source");
            files.NextSave = Path.Combine(directory, "encrypted-copy.xlsx");
            Check(await SaveAsync(true) && files.LastSave!.Title == "保存密码保护的工作簿" &&
                new TypedWorkbookStorage().Open(files.NextSave, default, "口令42!").FileState!.IsPasswordEncrypted, "Save As retains the opening password");

            var recommended = Path.Combine(directory, "password-recommended.xlsx");
            _dialogDriver = async w => { await Layout(); Click(w, "只读打开"); };
            await OpenPathAsync(recommended);
            Check(Document.IsReadOnly, "The recommendation offers a read-only button");
            _dialogDriver = async w => { await Layout(); Click(w, "编辑打开"); };
            await OpenPathAsync(recommended);
            _workspace.Editor.SetCell(0, 2, 0, "recommended edit");
            if (TypedWorkbookStorage.SaveIssues(Document.Snapshot).Count != 0)
                _dialogDriver = async w => { await Layout(); Click(w, "覆盖"); };
            Check(await SaveAsync(false) && _services.Storage.Open(recommended).FileState!.FileSharing!.ReadOnlyRecommended,
                "Editing a read-only recommendation preserves it on save");

            var combined = Path.Combine(directory, "password-combined.xlsx");
            void OpenCombined(Func<Window, Task> access)
            {
                _dialogDriver = async w =>
                {
                    await Layout();
                    w.GetVisualDescendants().OfType<TextBox>().Single().Text = "Open42!";
                    _dialogDriver = access; Click(w, "确定");
                };
            }
            OpenCombined(async w => { await Layout(); Click(w, "只读打开"); });
            await OpenPathAsync(combined);
            Check(Document.IsReadOnly, "Combined protection permits read-only access after the opening password");
            OpenCombined(async w =>
            {
                await Layout();
                var input = w.GetVisualDescendants().OfType<TextBox>().Single();
                input.Text = "Open42!"; Click(w, "编辑打开");
                var edit = w.GetVisualDescendants().OfType<Button>().Single(b => Equals(b.Content, "编辑打开"));
                for (int i = 0; !edit.IsEnabled && i < 200; i++) await Task.Delay(10);
                Check(w.IsVisible && w.GetVisualDescendants().OfType<TextBlock>().Any(t => t.Text?.Contains("修改密码不正确") == true),
                    "An incorrect modification password stays in the mode dialog");
                input.Text = "Edit42!"; Click(w, "编辑打开");
            });
            await OpenPathAsync(combined);
            _workspace.Editor.SetCell(0, 2, 0, "combined edit");
            if (TypedWorkbookStorage.SaveIssues(Document.Snapshot).Count != 0)
                _dialogDriver = async w => { await Layout(); Click(w, "覆盖"); };
            Check(!Document.IsReadOnly && await SaveAsync(false), "Both passwords allow editing and saving a combined-protection workbook");

            var standard = Path.Combine(directory, "password-standard.xlsx");
            _dialogDriver = async w =>
            {
                await Layout(); w.GetVisualDescendants().OfType<TextBox>().Single().Text = "口令42!"; Click(w, "确定");
            };
            await OpenPathAsync(standard);
            _workspace.Editor.SetCell(0, 2, 0, "standard edit");
            if (TypedWorkbookStorage.SaveIssues(Document.Snapshot).Count != 0)
                _dialogDriver = async w => { await Layout(); Click(w, "覆盖"); };
            Check(await SaveAsync(false) && new TypedWorkbookStorage().Open(standard, default, "口令42!").Sheets[0].GetCell(2, 0)!.Value.TextValue == "standard edit",
                "Standard AES also saves the edits in place with the original password");
        }
        catch (Exception ex) { failure = ex; }
        finally { _dialogDriver = null; }
        await File.WriteAllTextAsync(Path.Combine(directory, "result.json"), JsonSerializer.Serialize(new { passed = failure is null, checks, error = failure?.ToString() }, new JsonSerializerOptions { WriteIndented = true }));
        _allowClose = true; (Application.Current!.ApplicationLifetime as IClassicDesktopStyleApplicationLifetime)!.Shutdown(failure is null ? 0 : 1);
    }
}
