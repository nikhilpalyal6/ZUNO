using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using SmartShift.App.Ui;
using SmartShift.Core.Actions;
using SmartShift.Core.Classification;
using SmartShift.Core.History;
using SmartShift.Core.IO;
using SmartShift.Processing;
using SmartShift.Processing.Documents;
using SmartShift.Processing.PresentationStudio.Models;
using SmartShift.Windows.Shell;

namespace SmartShift.App;

public partial class MainWindow : Window
{
    private DocxPreviewViewModel? _docxPreviewModel;
    private string _selectedDocxTab = "pdf";
    private CancellationTokenSource? _docxActionCts;
    private bool _isDocxBusy = false;
    private string? _lastDocxOutputPath;

    public async Task LoadDocxWorkspaceAsync(ClassifiedFile file)
    {
        if (file.Format != DetectedFormat.Docx) return;

        DocxHeaderFileName.Text = Path.GetFileName(file.Path);
        DocxHeaderFileSize.Text = FileSizeFormatter.Format(file.LengthBytes);
        DocxHeaderStatus.Text = "Reading document structure…";
        var baseName = Path.GetFileNameWithoutExtension(file.Path);
        DocxPdfOutputNameBox.Text = $"{baseName}.pdf";
        DocxPptxOutputNameBox.Text = $"{baseName}.pptx";
        DocxTxtOutputNameBox.Text = $"{baseName}.txt";
        DocxHtmlOutputNameBox.Text = $"{baseName}.html";
        DocxCompressOutputNameBox.Text = $"{baseName}_compressed.docx";
        DocxResultCard.Visibility = Visibility.Collapsed;

        // Populate info panel
        DocxInfoPath.Text = file.Path;
        DocxInfoSize.Text = $"File Size: {FileSizeFormatter.Format(file.LengthBytes)} ({file.LengthBytes:N0} bytes)";

        SelectDocxTab("pdf");

        try
        {
            var content = await App.Services.PresentationStudio.ImportDocumentAsync(file.Path, CancellationToken.None).ConfigureAwait(true);
            _docxPreviewModel = new DocxPreviewViewModel(content);

            DocxPreviewTitle.Text = _docxPreviewModel.DocumentTitle;
            DocxStatWords.Text = _docxPreviewModel.TotalWords.ToString("N0");
            DocxStatChars.Text = _docxPreviewModel.TotalCharacters.ToString("N0");
            DocxStatHeadings.Text = _docxPreviewModel.TotalHeadings.ToString();
            DocxStatSections.Text = _docxPreviewModel.TotalSections.ToString();

            DocxSectionsControl.ItemsSource = _docxPreviewModel.Sections;
            DocxEmptyPreviewHint.Visibility = _docxPreviewModel.Sections.Count == 0 ? Visibility.Visible : Visibility.Collapsed;

            DocxInfoStats.Text = $"Words: {_docxPreviewModel.TotalWords:N0} · Characters: {_docxPreviewModel.TotalCharacters:N0} · Headings: {_docxPreviewModel.TotalHeadings} · Sections: {_docxPreviewModel.TotalSections}";
            DocxHeaderStatus.Text = "Document workspace ready";
        }
        catch (Exception ex)
        {
            DocxHeaderStatus.Text = $"Preview limited: {ex.Message}";
            DocxPreviewTitle.Text = Path.GetFileName(file.Path);
            DocxEmptyPreviewHint.Text = $"Structured preview could not be loaded: {ex.Message}";
            DocxEmptyPreviewHint.Visibility = Visibility.Visible;
            DocxSectionsControl.ItemsSource = null;
        }
    }

    private void DocxHeroPdf_Click(object sender, RoutedEventArgs e)
    {
        SelectDocxTab("pdf");
        DocxRunAction_Click(sender, e);
    }

    private void DocxHeroPptx_Click(object sender, RoutedEventArgs e)
    {
        SelectDocxTab("pptx");
        DocxRunAction_Click(sender, e);
    }

    private void DocxHeroCompress_Click(object sender, RoutedEventArgs e)
    {
        SelectDocxTab("compress");
        DocxRunAction_Click(sender, e);
    }

    private void DocxTabPdf_Click(object sender, RoutedEventArgs e) => SelectDocxTab("pdf");
    private void DocxTabPptx_Click(object sender, RoutedEventArgs e) => SelectDocxTab("pptx");
    private void DocxTabTxt_Click(object sender, RoutedEventArgs e) => SelectDocxTab("txt");
    private void DocxTabHtml_Click(object sender, RoutedEventArgs e) => SelectDocxTab("html");
    private void DocxTabCompress_Click(object sender, RoutedEventArgs e) => SelectDocxTab("compress");
    private void DocxTabPresentation_Click(object sender, RoutedEventArgs e)
    {
        if (_selectedFileItem is not null && File.Exists(_selectedFileItem.File.Path))
        {
            OpenPresentationStudio(_selectedFileItem.File);
        }
    }
    private void DocxTabInfo_Click(object sender, RoutedEventArgs e) => SelectDocxTab("info");

    private void DocxOpenRadial_Click(object sender, RoutedEventArgs e) => SwitchDocxToRadialWorkspace();

    private void SelectDocxTab(string tab)
    {
        _selectedDocxTab = tab;

        // Reset button styles
        SetTabActive(DocxTabPdfBtn, tab == "pdf");
        SetTabActive(DocxTabPptxBtn, tab == "pptx");
        SetTabActive(DocxTabTxtBtn, tab == "txt");
        SetTabActive(DocxTabHtmlBtn, tab == "html");
        SetTabActive(DocxTabCompressBtn, tab == "compress");
        SetTabActive(DocxTabPresentationBtn, tab == "presentation");
        SetTabActive(DocxTabInfoBtn, tab == "info");

        SetTabActive(DocxHeroPdfBtn, tab == "pdf");
        SetTabActive(DocxHeroPptxBtn, tab == "pptx");
        SetTabActive(DocxHeroCompressBtn, tab == "compress");

        DocxPdfSettingsPanel.Visibility = tab == "pdf" ? Visibility.Visible : Visibility.Collapsed;
        DocxPptxSettingsPanel.Visibility = tab == "pptx" ? Visibility.Visible : Visibility.Collapsed;
        DocxTxtSettingsPanel.Visibility = tab == "txt" ? Visibility.Visible : Visibility.Collapsed;
        DocxHtmlSettingsPanel.Visibility = tab == "html" ? Visibility.Visible : Visibility.Collapsed;
        DocxCompressSettingsPanel.Visibility = tab == "compress" ? Visibility.Visible : Visibility.Collapsed;
        DocxInfoSettingsPanel.Visibility = tab == "info" ? Visibility.Visible : Visibility.Collapsed;

        DocxRunActionBtn.Visibility = tab == "info" ? Visibility.Collapsed : Visibility.Visible;
        DocxRunActionBtnText.Text = tab switch
        {
            "pdf" => "Convert to PDF",
            "pptx" => "Convert to PowerPoint",
            "txt" => "Convert to Plain Text",
            "html" => "Convert to HTML5",
            "compress" => "Compress Document",
            _ => "Run Operation"
        };
    }

    private void SetTabActive(Button btn, bool active)
    {
        btn.Style = (Style)FindResource(active ? "PrimaryButton" : "SecondaryButton");
    }

    private async void DocxRunAction_Click(object sender, RoutedEventArgs e)
    {
        if (_selectedFileItem is null || !File.Exists(_selectedFileItem.File.Path))
        {
            ShowBanner("No Word document selected.", error: true);
            return;
        }

        if (_isDocxBusy) return;

        var sourcePath = _selectedFileItem.File.Path;
        _isDocxBusy = true;
        _docxActionCts = new CancellationTokenSource();
        DocxProgressHost.Visibility = Visibility.Visible;
        DocxProgressBar.IsIndeterminate = false;
        DocxProgressBar.Value = 0;
        DocxResultCard.Visibility = Visibility.Collapsed;
        DocxRunActionBtn.IsEnabled = false;

        var startedAt = DateTimeOffset.UtcNow;
        var sw = Stopwatch.StartNew();

        var progress = new Progress<ProcessingProgress>(p =>
        {
            DocxProgressBar.Value = p.Percent;
            DocxProgressText.Text = p.Message;
        });

        string actionId = _selectedDocxTab switch
        {
            "pdf" => ActionIds.ConvertDocxToPdf,
            "pptx" => ActionIds.ConvertDocxToPptx,
            "txt" => ActionIds.ConvertDocxToTxt,
            "html" => ActionIds.ConvertDocxToHtml,
            "compress" => ActionIds.CompressDocx,
            _ => ActionIds.ConvertDocxToPdf
        };

        string actionName = _selectedDocxTab switch
        {
            "pdf" => "Convert Word to PDF",
            "pptx" => "Convert Word to PowerPoint",
            "txt" => "Convert Word to Plain Text",
            "html" => "Convert Word to HTML5",
            "compress" => "Compress Word Document",
            _ => "Word Document Operation"
        };

        try
        {
            App.Services.Outputs.EnsureRoot();

            if (_selectedDocxTab == "pdf")
            {
                var desiredName = !string.IsNullOrWhiteSpace(DocxPdfOutputNameBox.Text)
                    ? DocxPdfOutputNameBox.Text.Trim()
                    : $"{Path.GetFileNameWithoutExtension(sourcePath)}.pdf";

                if (!desiredName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                {
                    desiredName += ".pdf";
                }

                var finalPath = App.Services.Outputs.Allocate(sourcePath, desiredName);
                var preferWord = DocxPreferWordAppBox.IsChecked != false;

                var options = new DocxPdfConversionOptions(PreferLocalWordEngine: preferWord);
                var result = await Task.Run(
                    () => DocxToPdfConverter.ConvertWithReport(sourcePath, finalPath, options, progress, _docxActionCts.Token),
                    _docxActionCts.Token).ConfigureAwait(true);

                ShowDocxOutputSuccess(
                    sourcePath,
                    result.OutputPath,
                    actionId,
                    actionName,
                    "PDF Conversion Completed",
                    $"{result.SummaryNote} ({FileSizeFormatter.Format(new FileInfo(result.OutputPath).Length)})",
                    startedAt,
                    sw.Elapsed);
            }
            else if (_selectedDocxTab == "pptx")
            {
                var desiredName = !string.IsNullOrWhiteSpace(DocxPptxOutputNameBox.Text)
                    ? DocxPptxOutputNameBox.Text.Trim()
                    : $"{Path.GetFileNameWithoutExtension(sourcePath)}.pptx";

                if (!desiredName.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase))
                {
                    desiredName += ".pptx";
                }

                var finalPath = App.Services.Outputs.Allocate(sourcePath, desiredName);
                var theme = DocxPptxThemeBox.SelectedIndex switch
                {
                    1 => PresentationTheme.ClassicNavy,
                    2 => PresentationTheme.ModernMinimal,
                    _ => PresentationTheme.DarkSlate
                };
                var aspect = DocxPptxAspectBox.SelectedIndex == 1 ? SlideAspectRatio.Standard4x3 : SlideAspectRatio.Widescreen16x9;
                var titleSlide = DocxPptxTitleSlideBox.IsChecked == true;

                var options = new DocxPptxConversionOptions(
                    Theme: theme,
                    AspectRatio: aspect,
                    GenerateTitleSlide: titleSlide);

                var generated = await DocxToPptxConverter.ConvertAsync(
                    sourcePath,
                    finalPath,
                    options,
                    progress,
                    _docxActionCts.Token).ConfigureAwait(true);

                ShowDocxOutputSuccess(
                    sourcePath,
                    generated,
                    actionId,
                    actionName,
                    "PowerPoint Conversion Completed",
                    $"Generated editable PPTX ({FileSizeFormatter.Format(new FileInfo(generated).Length)}) at: {Path.GetFileName(generated)}",
                    startedAt,
                    sw.Elapsed);
            }
            else if (_selectedDocxTab == "txt")
            {
                var desiredName = !string.IsNullOrWhiteSpace(DocxTxtOutputNameBox.Text)
                    ? DocxTxtOutputNameBox.Text.Trim()
                    : $"{Path.GetFileNameWithoutExtension(sourcePath)}.txt";

                if (!desiredName.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
                {
                    desiredName += ".txt";
                }

                var finalPath = App.Services.Outputs.Allocate(sourcePath, desiredName);
                var textResult = await App.Services.OfficeConversion.ExtractDocxTextAsync(
                    sourcePath,
                    finalPath,
                    progress,
                    _docxActionCts.Token).ConfigureAwait(true);

                ShowDocxOutputSuccess(
                    sourcePath,
                    textResult.OutputPath,
                    actionId,
                    actionName,
                    "Plain Text Extraction Completed",
                    $"{textResult.SummaryNote} ({FileSizeFormatter.Format(new FileInfo(textResult.OutputPath).Length)})",
                    startedAt,
                    sw.Elapsed);
            }
            else if (_selectedDocxTab == "html")
            {
                var desiredName = !string.IsNullOrWhiteSpace(DocxHtmlOutputNameBox.Text)
                    ? DocxHtmlOutputNameBox.Text.Trim()
                    : $"{Path.GetFileNameWithoutExtension(sourcePath)}.html";

                if (!desiredName.EndsWith(".html", StringComparison.OrdinalIgnoreCase) &&
                    !desiredName.EndsWith(".htm", StringComparison.OrdinalIgnoreCase))
                {
                    desiredName += ".html";
                }

                var finalPath = App.Services.Outputs.Allocate(sourcePath, desiredName);
                var htmlResult = await App.Services.OfficeConversion.ConvertDocxToHtmlAsync(
                    sourcePath,
                    finalPath,
                    progress,
                    _docxActionCts.Token).ConfigureAwait(true);

                ShowDocxOutputSuccess(
                    sourcePath,
                    htmlResult.OutputPath,
                    actionId,
                    actionName,
                    "HTML5 Conversion Completed",
                    $"{htmlResult.SummaryNote} ({FileSizeFormatter.Format(new FileInfo(htmlResult.OutputPath).Length)})",
                    startedAt,
                    sw.Elapsed);
            }
            else if (_selectedDocxTab == "compress")
            {
                var desiredName = !string.IsNullOrWhiteSpace(DocxCompressOutputNameBox.Text)
                    ? DocxCompressOutputNameBox.Text.Trim()
                    : $"{Path.GetFileNameWithoutExtension(sourcePath)}_compressed.docx";

                if (!desiredName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
                {
                    desiredName += ".docx";
                }

                var finalPath = App.Services.Outputs.Allocate(sourcePath, desiredName);
                var report = await Task.Run(
                    () => DocxCompressor.Compress(sourcePath, finalPath, progress, _docxActionCts.Token),
                    _docxActionCts.Token).ConfigureAwait(true);

                ShowDocxOutputSuccess(
                    sourcePath,
                    report.OutputPath,
                    actionId,
                    actionName,
                    report.IsReduction ? "Document Compression Succeeded" : "Document Compression Completed",
                    report.SummaryMessage,
                    startedAt,
                    sw.Elapsed,
                    bannerWarning: !report.IsReduction && report.BytesSaved < 0);
            }
        }
        catch (OperationCanceledException)
        {
            sw.Stop();
            App.Services.HistoryStore.Record(new OperationRecord(
                Id: Guid.NewGuid().ToString("N"),
                ActionId: actionId,
                ActionName: actionName,
                Category: OperationCategory.Document,
                InputPaths: [sourcePath],
                OutputPaths: [],
                StartedAtUtc: startedAt,
                CompletedAtUtc: DateTimeOffset.UtcNow,
                Duration: sw.Elapsed,
                Status: OperationStatus.Cancelled,
                Options: new Dictionary<string, string>(),
                PresetName: null,
                FailureReason: "Cancelled by user.",
                RetryOfOperationId: null));

            ShowBanner("Document operation was cancelled. Original file was not changed.", error: false);
        }
        catch (Exception ex)
        {
            sw.Stop();
            App.Services.HistoryStore.Record(new OperationRecord(
                Id: Guid.NewGuid().ToString("N"),
                ActionId: actionId,
                ActionName: actionName,
                Category: OperationCategory.Document,
                InputPaths: [sourcePath],
                OutputPaths: [],
                StartedAtUtc: startedAt,
                CompletedAtUtc: DateTimeOffset.UtcNow,
                Duration: sw.Elapsed,
                Status: OperationStatus.Failed,
                Options: new Dictionary<string, string>(),
                PresetName: null,
                FailureReason: ex.Message,
                RetryOfOperationId: null));

            ShowBanner($"Operation failed: {ex.Message}", error: true);
        }
        finally
        {
            _isDocxBusy = false;
            DocxProgressHost.Visibility = Visibility.Collapsed;
            DocxRunActionBtn.IsEnabled = true;
            _docxActionCts?.Dispose();
            _docxActionCts = null;
        }
    }

    private void ShowDocxOutputSuccess(
        string sourcePath,
        string outputPath,
        string actionId,
        string actionName,
        string title,
        string detail,
        DateTimeOffset startedAt,
        TimeSpan elapsed,
        bool bannerWarning = false)
    {
        _lastDocxOutputPath = outputPath;
        _lastOutputPath = outputPath;

        if (File.Exists(outputPath))
        {
            RecentFileNameText.Text = Path.GetFileName(outputPath);
            RecentFilePathText.Text = outputPath;
            RecentOpenBtn.IsEnabled = true;
            RecentFolderBtn.IsEnabled = true;
            RevealResultButton.Visibility = Visibility.Visible;
        }

        App.Services.HistoryStore.Record(new OperationRecord(
            Id: Guid.NewGuid().ToString("N"),
            ActionId: actionId,
            ActionName: actionName,
            Category: OperationCategory.Document,
            InputPaths: [sourcePath],
            OutputPaths: File.Exists(outputPath) ? [outputPath] : [],
            StartedAtUtc: startedAt,
            CompletedAtUtc: DateTimeOffset.UtcNow,
            Duration: elapsed,
            Status: OperationStatus.Completed,
            Options: new Dictionary<string, string>(),
            PresetName: null,
            FailureReason: null,
            RetryOfOperationId: null));

        DocxResultTitle.Text = title;
        DocxResultDetail.Text = detail;
        DocxResultCard.Visibility = Visibility.Visible;
        DocxResultCard.BringIntoView();
        ShowBanner($"{title}: {Path.GetFileName(outputPath)}", error: false, warning: bannerWarning);
    }

    private void DocxCancel_Click(object sender, RoutedEventArgs e)
    {
        _docxActionCts?.Cancel();
    }

    private void DocxOpenResult_Click(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrWhiteSpace(_lastDocxOutputPath) && File.Exists(_lastDocxOutputPath))
        {
            try
            {
                ShellFolders.OpenFile(_lastDocxOutputPath);
            }
            catch (Exception ex)
            {
                ShowBanner($"Could not open file: {ex.Message}", error: true);
            }
        }
    }

    private void DocxRevealResult_Click(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrWhiteSpace(_lastDocxOutputPath) && File.Exists(_lastDocxOutputPath))
        {
            try
            {
                ShellFolders.RevealInExplorer(_lastDocxOutputPath);
            }
            catch (Exception ex)
            {
                ShowBanner($"Could not reveal file: {ex.Message}", error: true);
            }
        }
    }

    private async void DocxAddResultToQueue_Click(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrWhiteSpace(_lastDocxOutputPath) && File.Exists(_lastDocxOutputPath))
        {
            await IngestAsync([_lastDocxOutputPath]).ConfigureAwait(true);
        }
    }
}
