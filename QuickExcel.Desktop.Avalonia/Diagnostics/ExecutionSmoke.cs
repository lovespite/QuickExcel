using System.Text.Json;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media.Imaging;
using Avalonia.Threading;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private async Task RunExecutionSmokeAsync(string directory)
    {
        Directory.CreateDirectory(directory);
        var checks = new List<string>(); Exception? failure = null; Window? secondary = null;
        void Check(bool value, string label) { if (!value) throw new InvalidOperationException(label); checks.Add(label); }
        static Task Layout() => Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background).GetTask();
        async Task Visible()
        {
            for (var i = 0; i < 100 && !_execution.IsOverlayVisible; i++) await Task.Delay(10);
            await Layout();
            Check(_execution.IsOverlayVisible, "Work lasting over 100 ms displays the overlay");
        }
        void Restored() => Check(!_execution.IsRunning && !_execution.IsOverlayVisible && _execution.Children[0].IsHitTestVisible &&
            _book.IsEffectivelyEnabled && _ribbon.IsEffectivelyEnabled && _menu.IsEffectivelyEnabled,
            "Completion restores input without changing enabled styles or leaving an overlay");
        try
        {
            _eventTimer.Stop(); _workspace.New(); ShowBook(); await Layout();
            var footer = (DockPanel)_status.Parent!; var footerHeight = footer.Bounds.Height;
            Check(!footer.Children.OfType<Button>().Any(), "The status bar contains no stop button");

            using (_execution.BeginOpening(Path.Combine(directory, "large.xlsx")))
            {
                Check(!_execution.IsOverlayVisible && !_execution.Children[0].IsHitTestVisible, "Opening guards input before showing feedback");
                await Visible();
                Check(_execution.FileName.IsVisible && _execution.FileName.Text == "large.xlsx" && !_execution.Cancel.IsVisible,
                    "Opening shows the file without offering cancellation");
            }
            Restored();
            var message = string.Join("\n", Enumerable.Repeat("Detailed error", 80));
            Error(new IOException(message)); await Layout();
            Check(_errorBanner.IsVisible && _errorBanner.Bounds.Height is > 0 and < 130 && _errorBanner.Message == message,
                "Long errors retain all lines in a bounded banner");
            _errorBanner.Dismiss.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Check(!_errorBanner.IsVisible && _status.Text == message, "Dismissing an error preserves the status text");
            var file = Path.Combine(directory, "feedback.csv");
            await File.WriteAllLinesAsync(file, Enumerable.Repeat("A,B,C,D", 50_000));
            Error(new IOException(message));
            var opening = OpenPathAsync(file);
            while (!opening.IsCompleted && !_execution.IsOverlayVisible) await Task.Delay(10);
            if (_execution.IsOverlayVisible)
                Check(_execution.FileName.Text == Path.GetFileName(file), "Large CSV displays its name while reading");
            await opening;
            Check(Document.GetCellInput(0, 49_999, 3) == "D", "Large CSV loads through the last row");
            Check(!_errorBanner.IsVisible && _book.IsVisible, "Opening a workbook clears the previous error");
            Restored();
            _workspace.New(); ShowBook(); await Layout();

            var fastVisible = false;
            for (var i = 0; i < 5; i++)
                await ScriptWorkAsync(async _ =>
                {
                    Check(_book.IsEffectivelyEnabled && _ribbon.IsEffectivelyEnabled && _menu.IsEffectivelyEnabled && _automationLoad!.IsEnabled,
                        "Short code execution preserves the workbook and button appearance");
                    await Task.Yield(); fastVisible |= _execution.IsOverlayVisible;
                });
            await Task.Delay(140); Restored();
            Check(!fastVisible, "Consecutive fast operations never display a stale delayed overlay");

            _workspace.Editor.Execute(new SetCellsCommand([new(new(Document.Snapshot.ActiveSheetId, 0, 0), CellInput.Parse("=1+2"))]));
            var enabledDuringCalculation = false;
            void OnBusy()
            {
                if (_workspace.IsBusy) enabledDuringCalculation = _execution.IsRunning && _book.IsEffectivelyEnabled && _ribbon.IsEffectivelyEnabled && _menu.IsEffectivelyEnabled;
            }
            _workspace.Changed += OnBusy;
            try { await CalculateAsync(); } finally { _workspace.Changed -= OnBusy; }
            Check(enabledDuringCalculation && Document.GetCellValue(0, 0, 0) == "3", "Real recalculation preserves enabled styles and publishes the calculated value");
            Restored();

            Check(await CommitCellAsync(0, new(0, 0), "=B1+1"), "Commit an automatic formula");
            _automaticCalculation = CalculateInBackgroundAsync();
            Check(!_execution.IsRunning && !_workspace.IsBusy && await CommitCellAsync(0, new(0, 1), "8"),
                "Automatic recalculation leaves the next cell editable");
            await _automaticCalculation;
            for (var i = 0; i < 200 && _calculationPending; i++)
            {
                await Task.Delay(10);
                if (_execution.IsRunning || _workspace.IsBusy) throw new InvalidOperationException("Automatic calculation blocked input");
            }
            Check(!_calculationPending && Document.GetCellValue(0, 0, 0) == "9",
                "Automatic recalculation publishes the latest edit without an overlay");
            Check(await CommitCellAsync(0, new(0, 1), "10"), "Edit before saving");
            _automaticCalculation = CalculateInBackgroundAsync();
            Check(await FlushEditsAsync() && !_calculationPending && Document.GetCellValue(0, 0, 0) == "11",
                "The pre-save flush waits for the latest background result");
            Restored();

            var gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var running = ScriptWorkAsync(token => gate.Task.WaitAsync(token));
            try
            {
                Check(!_execution.IsOverlayVisible, "The loading overlay is initially hidden");
                var duplicates = 0; await PerformAsync(() => { duplicates++; return Task.CompletedTask; });
                Check(duplicates == 0 && !await CommitCellAsync(0, new(0, 0), "99"), "The delay does not admit duplicate commands or concurrent cell commits");
                await Visible();
                Check(_execution.Cancel.IsVisible && _execution.Cancel.IsEffectivelyEnabled, "The overlay offers cancellation");
                var panel = (StackPanel)_execution.FileName.Parent!;
                Check(panel.Children.OfType<TextBlock>().Count() == 2, "The overlay has only title and file name labels");
                var rotation = panel.Children.Select(child => child.RenderTransform).OfType<global::Avalonia.Media.RotateTransform>().Single();
                var angle = rotation.Angle; await Task.Delay(80);
                Check(rotation.Angle != angle, "The spinner continues rotating during execution");
                Check(Math.Abs(footer.Bounds.Height - footerHeight) < .1, "Long execution does not resize the status bar");
                using var bitmap = new RenderTargetBitmap(new PixelSize((int)Math.Ceiling(Bounds.Width), (int)Math.Ceiling(Bounds.Height)), new Vector(96, 96));
                bitmap.Render(this); bitmap.Save(Path.Combine(directory, "execution-overlay.png"), PngBitmapEncoderOptions.Default);
            }
            finally { gate.TrySetResult(); await running; }
            Restored();

            running = ScriptWorkAsync(token => Task.Delay(Timeout.Infinite, token));
            RaiseEvent(new KeyEventArgs { RoutedEvent = KeyDownEvent, Key = Key.Escape });
            try { await running; Check(false, "Escape must cancel"); } catch (OperationCanceledException) { }
            Check(!_execution.IsOverlayVisible, "Escape cancels even before the overlay delay expires"); Restored();

            running = ScriptWorkAsync(token => Task.Delay(Timeout.Infinite, token));
            await Visible(); _execution.Cancel.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            try { await running; Check(false, "The cancel button must cancel"); } catch (OperationCanceledException) { }
            Restored();

            var fail = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            running = ScriptWorkAsync(_ => fail.Task); await Visible(); fail.SetException(new InvalidOperationException("expected execution failure"));
            try { await running; } catch (InvalidOperationException error) when (error.Message == "expected execution failure") { }
            Restored();

            // Exercise the second window with native-surface visibility hooks, without starting a browser or worker.
            secondary = new Window { Width = 600, Height = 400 };
            var input = new TextBox { Text = "preserved draft" }; var surface = new ContentControl();
            var content = new StackPanel(); content.Children.Add(input); content.Children.Add(surface);
            var composing = false;
            var scriptFeedback = _scriptExecution = new ExecutionOverlay(secondary, content, () => composing, visible => surface.IsVisible = !visible);
            secondary.Content = scriptFeedback; secondary.Show(this); await Layout(); input.Focus();
            running = ScriptWorkAsync(token => Task.Delay(Timeout.Infinite, token));
            Check(surface.IsVisible && !scriptFeedback.IsOverlayVisible && input.IsEffectivelyEnabled, "The script window stays visually unchanged before the delay");
            await Visible();
            for (var i = 0; i < 100 && !scriptFeedback.IsOverlayVisible; i++) await Task.Delay(10);
            Check(scriptFeedback.IsOverlayVisible && !surface.IsVisible, "The script overlay covers the native editor surface after the delay");
            composing = true; secondary.RaiseEvent(new KeyEventArgs { RoutedEvent = KeyDownEvent, Key = Key.Escape });
            Check(!_scriptCancellation!.IsCancellationRequested, "Composition Escape is not treated as execution cancellation");
            composing = false; secondary.RaiseEvent(new KeyEventArgs { RoutedEvent = KeyDownEvent, Key = Key.Escape });
            try { await running; Check(false, "Script-window Escape must cancel"); } catch (OperationCanceledException) { }
            Check(!scriptFeedback.IsOverlayVisible && surface.IsVisible && content.IsHitTestVisible && input.Text == "preserved draft", "Script cancellation restores the editor surface and its draft");
            Restored();

            var target = Path.Combine(directory, "保存.xlsq");
            using (BeginSaving(target))
                Check(!_execution.IsOverlayVisible && !scriptFeedback.IsOverlayVisible && !_execution.Children[0].IsHitTestVisible,
                    "A short save guards input without displaying feedback");
            await Task.Delay(140); Restored();
            using (BeginSaving(target))
            {
                await Visible();
                for (var i = 0; i < 100 && !scriptFeedback.IsOverlayVisible; i++) await Task.Delay(10);
                Check(scriptFeedback.IsOverlayVisible && !surface.IsVisible, "A long save covers the script editor too");
                var panel = (StackPanel)_execution.FileName.Parent!;
                Check(panel.Children.OfType<TextBlock>().Any(label => label.Text == UiText.Get("正在保存工作簿…")) &&
                    _execution.FileName.IsVisible && _execution.FileName.Text == Path.GetFileName(target) &&
                    !_execution.Cancel.IsVisible && !scriptFeedback.Cancel.IsVisible, "Saving shows the destination without offering cancellation");
            }
            Restored();

            var files = new SmokeFiles { NextSave = target }; _files = files;
            var guardedSave = false;
            void ObserveSave()
            {
                if (_workspace.IsBusy)
                    guardedSave = _execution.IsRunning && scriptFeedback.IsRunning &&
                        _execution.FileName.Text == Path.GetFileName(target) && _book.IsEffectivelyEnabled;
            }
            _workspace.Changed += ObserveSave;
            try
            {
                Check(await SaveAsync(true) && guardedSave && File.Exists(target), "Save As guards both windows while writing the selected file");
                guardedSave = false;
                Check(await SaveAsync(false) && guardedSave, "Saving the current file uses the same feedback");
            }
            finally { _workspace.Changed -= ObserveSave; }
            Restored();
            files.NextSave = Directory.CreateDirectory(Path.Combine(directory, "occupied.xlsq")).FullName;
            Check(!await SaveAsync(true) && _workspace.FilePath == target && !scriptFeedback.IsRunning && surface.IsVisible && content.IsHitTestVisible,
                "Failed save retains the current file and releases the script editor");
            Restored();
        }
        catch (Exception error) { failure = error; }
        finally { _scriptCancellation?.Cancel(); _scriptExecution = null; secondary?.Close(); }
        await File.WriteAllTextAsync(Path.Combine(directory, "result.json"), JsonSerializer.Serialize(new { passed = failure is null, checks, error = failure?.ToString() }, new JsonSerializerOptions { WriteIndented = true }));
        _allowClose = true; (Application.Current!.ApplicationLifetime as IClassicDesktopStyleApplicationLifetime)!.Shutdown(failure is null ? 0 : 1);
    }
}
