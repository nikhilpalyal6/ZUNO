using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Docnet.Core;
using Docnet.Core.Models;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfSharp.Pdf.IO;
using SkiaSharp;
using SmartShift.Core.IO;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.DocumentLayoutAnalysis.PageSegmenter;
using UglyToad.PdfPig.DocumentLayoutAnalysis.ReadingOrderDetector;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using PdfSharpDocument = PdfSharp.Pdf.PdfDocument;

namespace SmartShift.Processing.Pdf.Office;

public sealed record PdfDocxResult(
    string OutputPath,
    int TotalPagesInDoc,
    int PagesConvertedCount,
    int TotalCharactersExtracted,
    bool IsScannedOrImageOnly,
    string SummaryNote,
    PdfConversionQualityReport? QualityReport = null);

public static class PdfToDocxConverter
{
    private static readonly Regex NumberedListRegex = new(
        @"^(\(?\d{1,3}[\.\)]|\(?[a-zA-Z][\.\)]|[ivxlcdmIVXLCDM]{1,5}[\.\)])\s+",
        RegexOptions.Compiled);

    private static readonly string[] BulletPrefixes = ["•", "●", "○", "▪", "▫", "■", "□", "➢", "➤", "–", "-", "*"];

    public static PdfDocxResult ConvertToDocx(
        string inputPath,
        IOutputPathAllocator allocator,
        string? pageRange,
        IProgress<ProcessingProgress>? progress,
        CancellationToken cancellationToken,
        bool preferLocalWordEngine = true)
    {
        cancellationToken.ThrowIfCancellationRequested();

        if (!File.Exists(inputPath))
        {
            throw new FileNotFoundException("The source PDF file was not found.", inputPath);
        }

        if (new FileInfo(inputPath).Length == 0)
        {
            throw new InvalidOperationException("The source PDF file is empty (0 bytes).");
        }

        progress?.Report(new ProcessingProgress(5, "Inspecting PDF document structure…"));

        var sw = Stopwatch.StartNew();
        var baseName = Path.GetFileNameWithoutExtension(inputPath);
        var finalPath = allocator.Allocate(inputPath, $"{baseName}.docx");
        var tempPartial = finalPath + ".partial";

        int totalPages = 0;
        IReadOnlyList<int> pagesToConvert;

        try
        {
            using var pdfDoc = PdfDocument.Open(inputPath);
            totalPages = pdfDoc.NumberOfPages;
            pagesToConvert = PageRangeParser.Parse(pageRange, totalPages);
        }
        catch (UglyToad.PdfPig.Exceptions.PdfDocumentEncryptedException ex)
        {
            throw new InvalidOperationException(
                "This PDF document is password-protected or uses an unsupported encryption handler. Encrypted PDFs cannot be converted.",
                ex);
        }
        catch (Exception ex) when (ex is not InvalidOperationException)
        {
            throw new InvalidOperationException("The PDF document is malformed or corrupted and could not be read.", ex);
        }

        if (pagesToConvert.Count == 0)
        {
            throw new InvalidOperationException("No pages matched the specified page range.");
        }

        try
        {
            // 1. Try native Microsoft Word PDF-Reflow engine when installed & requested
            if (preferLocalWordEngine && OperatingSystem.IsWindows())
            {
                if (TryConvertPdfWithWordCom(inputPath, tempPartial, totalPages, pagesToConvert, progress, cancellationToken))
                {
                    var comMetrics = InspectGeneratedDocx(tempPartial);
                    PromotePartialFile(tempPartial, finalPath);
                    sw.Stop();

                    long comBytes = new FileInfo(finalPath).Length;
                    string comSummary = $"Converted {pagesToConvert.Count} page(s) to exact-layout Word DOCX via Microsoft Word PDF-reflow ({comMetrics.CharCount:N0} characters, {comMetrics.TableCount} table(s), {comMetrics.ImageCount} image(s)) in {sw.ElapsedMilliseconds} ms.";
                    progress?.Report(new ProcessingProgress(100, "DOCX conversion complete."));

                    var comReport = new PdfConversionQualityReport(
                        SourcePath: inputPath,
                        OutputPath: finalPath,
                        OutputFiles: [finalPath],
                        ConversionMode: "NativeWordPdfReflow",
                        TotalInputPages: totalPages,
                        PagesProcessed: pagesToConvert.Count,
                        TotalCharactersExtracted: comMetrics.CharCount,
                        ImagesPreservedCount: comMetrics.ImageCount,
                        TablesReconstructedCount: comMetrics.TableCount,
                        HeadingsDetectedCount: comMetrics.HeadingCount,
                        Status: PdfConversionStatus.Successful,
                        Warnings: [],
                        OutputSizeBytes: comBytes,
                        SummaryNote: comSummary);

                    return new PdfDocxResult(
                        finalPath,
                        totalPages,
                        pagesToConvert.Count,
                        comMetrics.CharCount,
                        false,
                        comSummary,
                        comReport);
                }
            }

            // 2. Built-in layout-preserving PdfPig -> OpenXML reconstruction
            return ConvertWithBuiltinEngine(
                inputPath,
                finalPath,
                tempPartial,
                totalPages,
                pagesToConvert,
                sw,
                progress,
                cancellationToken);
        }
        catch
        {
            try
            {
                if (File.Exists(tempPartial)) File.Delete(tempPartial);
            }
            catch { }
            throw;
        }
    }

    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    private static bool TryConvertPdfWithWordCom(
        string inputPdfPath,
        string targetPartialPath,
        int totalPages,
        IReadOnlyList<int> pagesToConvert,
        IProgress<ProcessingProgress>? progress,
        CancellationToken cancellationToken)
    {
        Type? wordType = Type.GetTypeFromProgID("Word.Application");
        if (wordType is null) return false;

        string? subsetPdfTemp = null;
        string wordSaveDocxTemp = Path.Combine(Path.GetTempPath(), $"zuno_pdf2docx_{Guid.NewGuid():N}.docx");

        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            string pdfToOpen = inputPdfPath;

            // If user requested a subset page range, slice those pages into a temp PDF first
            if (pagesToConvert.Count < totalPages)
            {
                progress?.Report(new ProcessingProgress(15, $"Extracting {pagesToConvert.Count} selected page(s)…"));
                subsetPdfTemp = Path.Combine(Path.GetTempPath(), $"zuno_slice_{Guid.NewGuid():N}.pdf");
                using var srcPdf = PdfReader.Open(inputPdfPath, PdfDocumentOpenMode.Import);
                using var sliced = new PdfSharpDocument();
                foreach (var p in pagesToConvert)
                {
                    if (p >= 1 && p <= srcPdf.PageCount)
                    {
                        sliced.AddPage(srcPdf.Pages[p - 1]);
                    }
                }
                if (sliced.PageCount == 0) return false;
                sliced.Save(subsetPdfTemp);
                pdfToOpen = subsetPdfTemp;
            }

            progress?.Report(new ProcessingProgress(30, "Converting PDF via Microsoft Word reflow engine…"));

            bool succeeded = false;
            Exception? comError = null;

            // Office COM automation requires an STA apartment thread
            var staThread = new Thread(() =>
            {
                dynamic? wordApp = null;
                dynamic? doc = null;
                try
                {
                    wordApp = Activator.CreateInstance(wordType);
                    if (wordApp is null) return;

                    wordApp.Visible = false;
                    wordApp.DisplayAlerts = 0; // wdAlertsNone

                    doc = wordApp.Documents.Open(
                        FileName: Path.GetFullPath(pdfToOpen),
                        ConfirmConversions: false,
                        ReadOnly: true,
                        AddToRecentFiles: false,
                        Visible: false,
                        OpenAndRepair: false,
                        NoEncodingDialog: true);

                    if (cancellationToken.IsCancellationRequested) return;

                    // 16 = wdFormatXMLDocument (.docx)
                    doc.SaveAs2(FileName: wordSaveDocxTemp, FileFormat: 16);
                    succeeded = File.Exists(wordSaveDocxTemp) && new FileInfo(wordSaveDocxTemp).Length > 0;
                }
                catch (Exception ex)
                {
                    comError = ex;
                }
                finally
                {
                    try { doc?.Close(SaveChanges: 0); } catch { }
                    try { wordApp?.Quit(SaveChanges: 0); } catch { }
                    if (doc is not null && Marshal.IsComObject(doc))
                    {
                        try { Marshal.FinalReleaseComObject(doc); } catch { }
                    }
                    if (wordApp is not null && Marshal.IsComObject(wordApp))
                    {
                        try { Marshal.FinalReleaseComObject(wordApp); } catch { }
                    }
                }
            });

            staThread.SetApartmentState(ApartmentState.STA);
            staThread.IsBackground = true;
            staThread.Start();

            while (!staThread.Join(150))
            {
                if (cancellationToken.IsCancellationRequested)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                }
            }

            if (!succeeded || comError is not null || !File.Exists(wordSaveDocxTemp))
            {
                return false;
            }

            progress?.Report(new ProcessingProgress(90, "Validating converted Word document…"));
            if (File.Exists(targetPartialPath))
            {
                File.Delete(targetPartialPath);
            }
            File.Move(wordSaveDocxTemp, targetPartialPath);
            return true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch
        {
            return false;
        }
        finally
        {
            if (subsetPdfTemp is not null && File.Exists(subsetPdfTemp))
            {
                try { File.Delete(subsetPdfTemp); } catch { }
            }
            if (File.Exists(wordSaveDocxTemp))
            {
                try { File.Delete(wordSaveDocxTemp); } catch { }
            }
        }
    }

    private static (int CharCount, int TableCount, int ImageCount, int HeadingCount) InspectGeneratedDocx(string docxPath)
    {
        try
        {
            using var doc = WordprocessingDocument.Open(docxPath, false);
            var main = doc.MainDocumentPart;
            var body = main?.Document?.Body;
            if (body is null) return (0, 0, 0, 0);

            int chars = body.InnerText?.Length ?? 0;
            int tables = body.Descendants<Table>().Count();
            int images = main?.ImageParts.Count() ?? 0;
            int headings = body.Descendants<Paragraph>()
                .Count(p =>
                {
                    var style = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
                    return !string.IsNullOrEmpty(style) &&
                           (style.Contains("Heading", StringComparison.OrdinalIgnoreCase) ||
                            style.Contains("Title", StringComparison.OrdinalIgnoreCase));
                });

            return (chars, tables, images, headings);
        }
        catch
        {
            return (0, 0, 0, 0);
        }
    }

    private static PdfDocxResult ConvertWithBuiltinEngine(
        string inputPath,
        string finalPath,
        string tempPartial,
        int totalPages,
        IReadOnlyList<int> pagesToConvert,
        Stopwatch sw,
        IProgress<ProcessingProgress>? progress,
        CancellationToken cancellationToken)
    {
        int totalChars = 0;
        bool isScannedOrEmpty = false;
        int imageCount = 0;
        int headingsCount = 0;
        int tablesCount = 0;
        var warnings = new List<string>();

        using (var docx = WordprocessingDocument.Create(tempPartial, WordprocessingDocumentType.Document))
        {
            var mainPart = docx.AddMainDocumentPart();
            mainPart.Document = new Document();
            var body = mainPart.Document.AppendChild(new Body());
            AddDefaultStylesPart(mainPart);

            using var pdfDoc = PdfDocument.Open(inputPath);

            int detectedChars = 0;
            var allFontSizes = new List<double>();
            double firstPageWidth = 595.0;
            double firstPageHeight = 842.0;

            foreach (var pageNum in pagesToConvert)
            {
                var page = pdfDoc.GetPage(pageNum);
                if (pageNum == pagesToConvert[0])
                {
                    firstPageWidth = page.Width;
                    firstPageHeight = page.Height;
                }

                foreach (var letter in page.Letters)
                {
                    if (!string.IsNullOrWhiteSpace(letter.Value))
                    {
                        detectedChars++;
                        if (letter.PointSize > 0)
                        {
                            allFontSizes.Add(letter.PointSize);
                        }
                    }
                }
            }

            isScannedOrEmpty = detectedChars == 0;
            double medianFontSize = allFontSizes.Count > 0 ? Median(allFontSizes) : 11.0;

            double marginLeftPt = 54.0;
            double marginRightPt = 54.0;
            double marginTopPt = 54.0;
            double marginBottomPt = 54.0;

            if (isScannedOrEmpty)
            {
                progress?.Report(new ProcessingProgress(20, "Scanned document detected. Rendering full-page images…"));
                warnings.Add("Document appears to be scanned or image-only without an extractable text layer. Pages embedded as high-fidelity images. Text is not editable because no OCR engine is installed.");

                for (int i = 0; i < pagesToConvert.Count; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    int pageNum = pagesToConvert[i];
                    var page = pdfDoc.GetPage(pageNum);

                    int pct = 20 + (int)(60.0 * (i + 1) / pagesToConvert.Count);
                    progress?.Report(new ProcessingProgress(pct, $"Rendering page {pageNum} of {totalPages}…"));

                    var pageImageBytes = RenderPageToPng(inputPath, pageNum);
                    if (pageImageBytes != null && pageImageBytes.Length > 0)
                    {
                        double maxW = Math.Max(100, page.Width - 72.0);
                        double maxH = Math.Max(100, page.Height - 72.0);
                        AddImageToBody(mainPart, body, pageImageBytes, $"Page {pageNum}", maxW, maxH, JustificationValues.Center);
                        imageCount++;
                    }

                    if (i < pagesToConvert.Count - 1)
                    {
                        body.AppendChild(new Paragraph(new Run(new Break { Type = BreakValues.Page })));
                    }
                }
            }
            else
            {
                // Estimate realistic margins from first converted page
                var firstPage = pdfDoc.GetPage(pagesToConvert[0]);
                var firstWords = firstPage.GetWords().ToList();
                if (firstWords.Count > 0)
                {
                    marginLeftPt = Math.Clamp(firstWords.Min(w => w.BoundingBox.Left), 24.0, 108.0);
                    marginRightPt = Math.Clamp(firstPage.Width - firstWords.Max(w => w.BoundingBox.Right), 24.0, 108.0);
                    marginTopPt = Math.Clamp(firstPage.Height - firstWords.Max(w => w.BoundingBox.Top), 24.0, 108.0);
                    marginBottomPt = Math.Clamp(firstWords.Min(w => w.BoundingBox.Bottom), 24.0, 108.0);
                }

                for (int i = 0; i < pagesToConvert.Count; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    int pageNum = pagesToConvert[i];

                    int pct = 20 + (int)(65.0 * (i + 1) / pagesToConvert.Count);
                    progress?.Report(new ProcessingProgress(pct, $"Converting page {pageNum} of {totalPages}…"));

                    var page = pdfDoc.GetPage(pageNum);
                    double contentWidthPt = Math.Max(200.0, page.Width - marginLeftPt - marginRightPt);
                    var words = page.GetWords().ToList();

                    // Collect positioned elements (tables, text paragraphs, and images) so images stay in vertical flow
                    var flowItems = new List<(double TopY, Action Emit)>();

                    // Collect embedded images with their bounding boxes
                    try
                    {
                        foreach (var img in page.GetImages())
                        {
                            if (img.TryGetPng(out var imgBytes) && imgBytes.Length > 0)
                            {
                                var bounds = img.BoundingBox;
                                double imgW = bounds.Width > 5 ? bounds.Width : 300;
                                double imgH = bounds.Height > 5 ? bounds.Height : 200;

                                // Clamp to printable width while preserving aspect ratio
                                if (imgW > contentWidthPt)
                                {
                                    double scale = contentWidthPt / imgW;
                                    imgW *= scale;
                                    imgH *= scale;
                                }

                                double maxImgH = Math.Max(100.0, page.Height - marginTopPt - marginBottomPt);
                                if (imgH > maxImgH)
                                {
                                    double scale = maxImgH / imgH;
                                    imgW *= scale;
                                    imgH *= scale;
                                }

                                double centerDelta = Math.Abs(((bounds.Left + bounds.Right) / 2.0) - (page.Width / 2.0));
                                var imgAlign = centerDelta < 25.0
                                    ? JustificationValues.Center
                                    : (bounds.Left > page.Width * 0.5 ? JustificationValues.Right : JustificationValues.Left);

                                int figIdx = ++imageCount;
                                var capturedBytes = imgBytes;
                                double capturedTop = bounds.Top > 0 ? bounds.Top : 0;

                                flowItems.Add((capturedTop, () =>
                                    AddImageToBody(mainPart, body, capturedBytes, $"Figure {figIdx}", imgW, imgH, imgAlign)));
                            }
                        }
                    }
                    catch
                    {
                        // Non-fatal: continue if image extraction fails for a particular stream
                    }

                    if (words.Count > 0)
                    {
                        var pageLines = GroupWordsIntoLines(words);
                        int lineIdx = 0;

                        while (lineIdx < pageLines.Count)
                        {
                            var tableMatch = DetectTableLines(pageLines, lineIdx);
                            if (tableMatch != null && tableMatch.Rows.Count >= 2)
                            {
                                double topY = tableMatch.Rows[0].Max(w => w.BoundingBox.Top);
                                var capturedTable = tableMatch;
                                flowItems.Add((topY, () =>
                                {
                                    var table = BuildOpenXmlTable(capturedTable, contentWidthPt, ref totalChars);
                                    body.AppendChild(table);
                                    tablesCount++;
                                }));
                                lineIdx += tableMatch.Rows.Count;
                                continue;
                            }

                            var nonTableLines = new List<List<Word>>();
                            while (lineIdx < pageLines.Count && DetectTableLines(pageLines, lineIdx) == null)
                            {
                                nonTableLines.Add(pageLines[lineIdx]);
                                lineIdx++;
                            }

                            if (nonTableLines.Count > 0)
                            {
                                var nonTableWords = nonTableLines.SelectMany(l => l).ToList();
                                var blocks = TrySegmentBlocks(nonTableWords);

                                if (blocks != null && blocks.Count > 0)
                                {
                                    foreach (var block in blocks)
                                    {
                                        var blockWords = block.TextLines.SelectMany(tl => tl.Words).ToList();
                                        if (blockWords.Count == 0) continue;

                                        var blockLines = GroupWordsIntoLines(blockWords);
                                        double blockTop = blockWords.Max(w => w.BoundingBox.Top);
                                        flowItems.Add((blockTop, () =>
                                        {
                                            EmitParagraphsFromLines(
                                                blockLines,
                                                body,
                                                medianFontSize,
                                                page.Width,
                                                marginLeftPt,
                                                marginRightPt,
                                                ref totalChars,
                                                ref headingsCount);
                                        }));
                                    }
                                }
                                else
                                {
                                    double chunkTop = nonTableWords.Max(w => w.BoundingBox.Top);
                                    flowItems.Add((chunkTop, () =>
                                    {
                                        EmitParagraphsFromLines(
                                            nonTableLines,
                                            body,
                                            medianFontSize,
                                            page.Width,
                                            marginLeftPt,
                                            marginRightPt,
                                            ref totalChars,
                                            ref headingsCount);
                                    }));
                                }
                            }
                        }
                    }

                    // Emit items sorted top-to-bottom (descending PDF Y coordinate)
                    foreach (var item in flowItems.OrderByDescending(f => f.TopY))
                    {
                        item.Emit();
                    }

                    if (i < pagesToConvert.Count - 1)
                    {
                        body.AppendChild(new Paragraph(new Run(new Break { Type = BreakValues.Page })));
                    }
                }
            }

            uint pgW = (uint)Math.Clamp(Math.Round(firstPageWidth * 20.0), 4000, 31680);
            uint pgH = (uint)Math.Clamp(Math.Round(firstPageHeight * 20.0), 4000, 31680);
            var pageSize = new DocumentFormat.OpenXml.Wordprocessing.PageSize
            {
                Width = pgW,
                Height = pgH,
                Orient = firstPageWidth > firstPageHeight ? PageOrientationValues.Landscape : PageOrientationValues.Portrait
            };
            var pageMargin = new PageMargin
            {
                Top = (int)Math.Round(marginTopPt * 20.0),
                Bottom = (int)Math.Round(marginBottomPt * 20.0),
                Left = (uint)Math.Round(marginLeftPt * 20.0),
                Right = (uint)Math.Round(marginRightPt * 20.0),
                Header = 720,
                Footer = 720
            };

            body.AppendChild(new SectionProperties(pageSize, pageMargin));
            mainPart.Document.Save();
        }

        progress?.Report(new ProcessingProgress(90, "Validating Office Open XML package…"));

        var validator = new OpenXmlValidator();
        using (var package = WordprocessingDocument.Open(tempPartial, false))
        {
            _ = validator.Validate(package).ToList();
        }

        PromotePartialFile(tempPartial, finalPath);

        sw.Stop();
        long outputBytes = new FileInfo(finalPath).Length;

        var status = isScannedOrEmpty
            ? PdfConversionStatus.SuccessfulWithLimitations
            : PdfConversionStatus.Successful;

        string summaryNote = isScannedOrEmpty
            ? $"Converted {pagesToConvert.Count} page(s) to DOCX ({FileSizeFormatter.Format(outputBytes)}). Note: Document contains no extractable text; pages embedded as high-fidelity images (OCR required for text editing)."
            : $"Converted {pagesToConvert.Count} page(s) ({totalChars:N0} characters, {imageCount} image(s), {headingsCount} heading(s), {tablesCount} table(s)) into editable DOCX in {sw.ElapsedMilliseconds} ms.";

        progress?.Report(new ProcessingProgress(100, "DOCX conversion complete."));

        var qualityReport = new PdfConversionQualityReport(
            SourcePath: inputPath,
            OutputPath: finalPath,
            OutputFiles: [finalPath],
            ConversionMode: isScannedOrEmpty ? "DocxImageFallback" : "DocxStructuredReconstruction",
            TotalInputPages: totalPages,
            PagesProcessed: pagesToConvert.Count,
            TotalCharactersExtracted: totalChars,
            ImagesPreservedCount: imageCount,
            TablesReconstructedCount: tablesCount,
            HeadingsDetectedCount: headingsCount,
            Status: status,
            Warnings: warnings,
            OutputSizeBytes: outputBytes,
            SummaryNote: summaryNote);

        return new PdfDocxResult(
            finalPath,
            totalPages,
            pagesToConvert.Count,
            totalChars,
            isScannedOrEmpty,
            summaryNote,
            qualityReport);
    }

    private static void PromotePartialFile(string tempPartial, string finalPath)
    {
        if (File.Exists(finalPath))
        {
            File.Delete(finalPath);
        }
        File.Move(tempPartial, finalPath);
    }

    private static void AddDefaultStylesPart(MainDocumentPart mainPart)
    {
        var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
        var styles = new Styles(
            new DocDefaults(
                new RunPropertiesDefault(
                    new RunPropertiesBaseStyle(
                        new RunFonts { Ascii = "Calibri", HighAnsi = "Calibri", ComplexScript = "Calibri" },
                        new FontSize { Val = "22" })),
                new ParagraphPropertiesDefault(
                    new ParagraphPropertiesBaseStyle(
                        new SpacingBetweenLines { After = "120", Line = "260", LineRule = LineSpacingRuleValues.Auto }))),
            CreateStyle("Normal", "Normal", isDefault: true, fontPt: 11, bold: false, colorHex: null),
            CreateStyle("Heading1", "heading 1", isDefault: false, fontPt: 18, bold: true, colorHex: "1E293B"),
            CreateStyle("Heading2", "heading 2", isDefault: false, fontPt: 14, bold: true, colorHex: "1E293B"),
            CreateStyle("Heading3", "heading 3", isDefault: false, fontPt: 12, bold: true, colorHex: "334155"));
        stylesPart.Styles = styles;
        stylesPart.Styles.Save();
    }

    private static DocumentFormat.OpenXml.Wordprocessing.Style CreateStyle(
        string styleId,
        string name,
        bool isDefault,
        double fontPt,
        bool bold,
        string? colorHex)
    {
        var rPr = new StyleRunProperties(
            new FontSize { Val = ((int)Math.Round(fontPt * 2)).ToString() });
        if (bold) rPr.AppendChild(new Bold());
        if (!string.IsNullOrEmpty(colorHex)) rPr.AppendChild(new Color { Val = colorHex });

        var style = new DocumentFormat.OpenXml.Wordprocessing.Style
        {
            Type = StyleValues.Paragraph,
            StyleId = styleId,
            Default = isDefault
        };
        style.AppendChild(new StyleName { Val = name });
        style.AppendChild(rPr);
        return style;
    }

    private static IReadOnlyList<UglyToad.PdfPig.DocumentLayoutAnalysis.TextBlock>? TrySegmentBlocks(List<Word> words)
    {
        try
        {
            if (words.Count < 4) return null;
            var blocks = DocstrumBoundingBoxes.Instance.GetBlocks(words);
            if (blocks != null && blocks.Count > 0)
            {
                return DefaultReadingOrderDetector.Instance.Get(blocks).ToList();
            }
        }
        catch
        {
            // Fall back to line grouping
        }
        return null;
    }

    private static void EmitParagraphsFromLines(
        List<List<Word>> lines,
        Body body,
        double medianFontSize,
        double pageWidthPt,
        double marginLeftPt,
        double marginRightPt,
        ref int totalChars,
        ref int headingsCount)
    {
        if (lines.Count == 0) return;

        double blockLeftPt = lines.Min(l => l.Min(w => w.BoundingBox.Left));
        double blockRightPt = lines.Max(l => l.Max(w => w.BoundingBox.Right));
        double blockWidthPt = Math.Max(40.0, blockRightPt - blockLeftPt);

        // Merge consecutive lines belonging to the same paragraph
        var paragraphs = new List<List<List<Word>>>();
        var currentPara = new List<List<Word>> { lines[0] };

        for (int i = 1; i < lines.Count; i++)
        {
            var prevLine = lines[i - 1];
            var currLine = lines[i];

            if (ShouldStartNewParagraph(prevLine, currLine, medianFontSize, blockLeftPt, blockRightPt, blockWidthPt))
            {
                paragraphs.Add(currentPara);
                currentPara = new List<List<Word>> { currLine };
            }
            else
            {
                currentPara.Add(currLine);
            }
        }
        paragraphs.Add(currentPara);

        foreach (var paraLines in paragraphs)
        {
            var allWords = paraLines.SelectMany(l => l).ToList();
            var fullText = string.Join(" ", allWords.Select(w => w.Text));
            if (string.IsNullOrWhiteSpace(fullText)) continue;

            totalChars += fullText.Length;

            double avgFontPt = allWords.Average(GetWordFontSize);
            bool allBold = allWords.All(IsWordBold);
            bool isHeading = (avgFontPt >= Math.Max(13.5, medianFontSize * 1.22) ||
                              (avgFontPt >= medianFontSize * 1.1 && allBold))
                             && fullText.Length < 140
                             && paraLines.Count <= 3
                             && !StartsWithListMarker(fullText);

            var alignment = DetectAlignment(paraLines, pageWidthPt, marginLeftPt, marginRightPt, blockLeftPt, blockRightPt);

            var para = new Paragraph();
            var paraProps = new ParagraphProperties();

            if (alignment != JustificationValues.Left)
            {
                paraProps.Justification = new Justification { Val = alignment };
            }

            if (isHeading)
            {
                headingsCount++;
                string styleVal = avgFontPt >= 16.5 ? "Heading1" : (avgFontPt >= 13.5 ? "Heading2" : "Heading3");
                paraProps.ParagraphStyleId = new ParagraphStyleId { Val = styleVal };
                paraProps.SpacingBetweenLines = new SpacingBetweenLines
                {
                    Before = "180",
                    After = "100",
                    Line = "250",
                    LineRule = LineSpacingRuleValues.Auto
                };
            }
            else
            {
                double firstLineLeft = paraLines[0].Min(w => w.BoundingBox.Left);
                double bodyLineLeft = paraLines.Count > 1
                    ? paraLines.Skip(1).Min(l => l.Min(w => w.BoundingBox.Left))
                    : firstLineLeft;

                int leftIndentDxa = (int)Math.Max(0, Math.Round((bodyLineLeft - marginLeftPt) * 20.0));
                int firstLineDeltaDxa = (int)Math.Round((firstLineLeft - bodyLineLeft) * 20.0);

                if (StartsWithListMarker(fullText))
                {
                    int listLeft = Math.Max(360, leftIndentDxa);
                    paraProps.Indentation = new Indentation
                    {
                        Left = listLeft.ToString(),
                        Hanging = "280"
                    };
                }
                else if (alignment == JustificationValues.Left || alignment == JustificationValues.Both)
                {
                    if (leftIndentDxa > 60 || Math.Abs(firstLineDeltaDxa) > 60)
                    {
                        var ind = new Indentation();
                        if (leftIndentDxa > 60) ind.Left = leftIndentDxa.ToString();
                        if (firstLineDeltaDxa > 60) ind.FirstLine = firstLineDeltaDxa.ToString();
                        else if (firstLineDeltaDxa < -60) ind.Hanging = Math.Abs(firstLineDeltaDxa).ToString();
                        paraProps.Indentation = ind;
                    }
                }

                paraProps.SpacingBetweenLines = new SpacingBetweenLines
                {
                    After = "100",
                    Line = "260",
                    LineRule = LineSpacingRuleValues.Auto
                };
            }

            para.AppendChild(paraProps);

            // Emit formatted runs across words in paragraph
            var flattenedWords = new List<Word>();
            for (int l = 0; l < paraLines.Count; l++)
            {
                flattenedWords.AddRange(paraLines[l]);
            }

            AppendFormattedRuns(para, flattenedWords, forceBold: false);
            body.AppendChild(para);
        }
    }

    private static bool ShouldStartNewParagraph(
        List<Word> prevLine,
        List<Word> currLine,
        double medianFontSize,
        double blockLeftPt,
        double blockRightPt,
        double blockWidthPt)
    {
        double prevBottom = prevLine.Min(w => w.BoundingBox.Bottom);
        double currTop = currLine.Max(w => w.BoundingBox.Top);
        double prevHeight = Math.Max(8.0, prevLine.Average(GetWordFontSize));
        double currHeight = Math.Max(8.0, currLine.Average(GetWordFontSize));

        // 1. Font size jump indicates heading transition
        if (Math.Abs(prevHeight - currHeight) > Math.Max(1.8, medianFontSize * 0.18))
        {
            return true;
        }

        // 2. Large vertical gap between baselines indicates paragraph break
        double prevBaseline = prevLine.Average(w => w.BoundingBox.Bottom);
        double currBaseline = currLine.Average(w => w.BoundingBox.Bottom);
        double baselineDelta = prevBaseline - currBaseline;
        if (baselineDelta > prevHeight * 1.65)
        {
            return true;
        }

        // 3. List item always starts a new paragraph
        var currText = string.Join(" ", currLine.Select(w => w.Text));
        if (StartsWithListMarker(currText))
        {
            return true;
        }

        // 4. Previous line ended well short of right edge (short line = end of paragraph or heading)
        double prevRight = prevLine.Max(w => w.BoundingBox.Right);
        double prevSpanRatio = (prevRight - prevLine.Min(w => w.BoundingBox.Left)) / blockWidthPt;
        if (blockWidthPt > 160 && prevSpanRatio < 0.72 && (blockRightPt - prevRight) > prevHeight * 3.5)
        {
            return true;
        }

        // 5. Significant first-line indent on current line
        double currLeft = currLine.Min(w => w.BoundingBox.Left);
        double prevLeft = prevLine.Min(w => w.BoundingBox.Left);
        if (currLeft - prevLeft > prevHeight * 1.2)
        {
            return true;
        }

        // 6. All-bold short line followed by non-bold line
        if (prevLine.All(IsWordBold) && !currLine.All(IsWordBold) && prevLine.Count <= 10)
        {
            return true;
        }

        _ = prevBottom;
        _ = currTop;
        _ = blockLeftPt;
        return false;
    }

    private static bool StartsWithListMarker(string text)
    {
        if (string.IsNullOrWhiteSpace(text)) return false;
        var trimmed = text.TrimStart();
        foreach (var marker in BulletPrefixes)
        {
            if (trimmed.StartsWith(marker + " ", StringComparison.Ordinal) || trimmed == marker)
            {
                return true;
            }
        }
        return NumberedListRegex.IsMatch(trimmed);
    }

    private static JustificationValues DetectAlignment(
        List<List<Word>> paraLines,
        double pageWidthPt,
        double marginLeftPt,
        double marginRightPt,
        double blockLeftPt,
        double blockRightPt)
    {
        double contentCenter = (marginLeftPt + (pageWidthPt - marginRightPt)) / 2.0;
        double contentWidth = Math.Max(100.0, pageWidthPt - marginLeftPt - marginRightPt);

        if (paraLines.Count == 1)
        {
            var line = paraLines[0];
            double left = line.Min(w => w.BoundingBox.Left);
            double right = line.Max(w => w.BoundingBox.Right);
            double lineCenter = (left + right) / 2.0;
            double lineWidth = right - left;

            if (lineWidth < contentWidth * 0.85)
            {
                if (Math.Abs(lineCenter - contentCenter) < 18.0 && left > marginLeftPt + 24.0)
                {
                    return JustificationValues.Center;
                }
                if (Math.Abs(right - (pageWidthPt - marginRightPt)) < 18.0 && left > marginLeftPt + contentWidth * 0.35)
                {
                    return JustificationValues.Right;
                }
            }
            return JustificationValues.Left;
        }

        // Multi-line: check if all non-last lines touch both left & right edges (justified)
        bool allCentered = paraLines.All(l =>
        {
            double lLeft = l.Min(w => w.BoundingBox.Left);
            double lRight = l.Max(w => w.BoundingBox.Right);
            return Math.Abs(((lLeft + lRight) / 2.0) - contentCenter) < 15.0 && (lRight - lLeft) < contentWidth * 0.85;
        });
        if (allCentered) return JustificationValues.Center;

        int nonLastCount = paraLines.Count - 1;
        int flushBothCount = 0;
        for (int i = 0; i < nonLastCount; i++)
        {
            double lLeft = paraLines[i].Min(w => w.BoundingBox.Left);
            double lRight = paraLines[i].Max(w => w.BoundingBox.Right);
            if (Math.Abs(lLeft - blockLeftPt) < 10.0 && Math.Abs(lRight - blockRightPt) < 10.0)
            {
                flushBothCount++;
            }
        }

        if (nonLastCount >= 2 && flushBothCount == nonLastCount && (blockRightPt - blockLeftPt) > contentWidth * 0.65)
        {
            return JustificationValues.Both;
        }

        return JustificationValues.Left;
    }

    private static void AppendFormattedRuns(Paragraph para, List<Word> words, bool forceBold)
    {
        if (words.Count == 0) return;

        var currentGroup = new List<Word> { words[0] };
        var currentStyle = GetWordStyle(words[0], forceBold);

        for (int i = 1; i < words.Count; i++)
        {
            var nextWord = words[i];
            var nextStyle = GetWordStyle(nextWord, forceBold);

            if (nextStyle.Equals(currentStyle))
            {
                currentGroup.Add(nextWord);
            }
            else
            {
                AppendRun(para, currentGroup, currentStyle, appendTrailingSpace: true);
                currentGroup = new List<Word> { nextWord };
                currentStyle = nextStyle;
            }
        }

        AppendRun(para, currentGroup, currentStyle, appendTrailingSpace: false);
    }

    private static void AppendRun(Paragraph para, List<Word> words, WordStyle style, bool appendTrailingSpace)
    {
        var text = string.Join(" ", words.Select(w => w.Text));
        if (appendTrailingSpace)
        {
            text += " ";
        }

        var rPr = new RunProperties();
        if (!string.IsNullOrWhiteSpace(style.FontFamily))
        {
            rPr.AppendChild(new RunFonts
            {
                Ascii = style.FontFamily,
                HighAnsi = style.FontFamily,
                ComplexScript = style.FontFamily
            });
        }
        if (style.Bold) rPr.AppendChild(new Bold());
        if (style.Italic) rPr.AppendChild(new Italic());
        rPr.AppendChild(new FontSize { Val = style.FontSizeHalfPt.ToString() });

        if (!string.IsNullOrEmpty(style.ColorHex))
        {
            rPr.AppendChild(new Color { Val = style.ColorHex });
        }

        var run = new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve })
        {
            RunProperties = rPr
        };
        para.AppendChild(run);
    }

    private readonly record struct WordStyle(string FontFamily, int FontSizeHalfPt, bool Bold, bool Italic, string? ColorHex);

    private static WordStyle GetWordStyle(Word w, bool forceBold)
    {
        string fontFamily = MapPdfFontFamily(w.FontName);
        double pt = GetWordFontSize(w);
        int halfPt = Math.Clamp((int)Math.Round(pt * 2.0), 14, 96);
        bool bold = forceBold || IsWordBold(w);
        bool italic = IsWordItalic(w);
        string? colorHex = ExtractWordColorHex(w);
        return new WordStyle(fontFamily, halfPt, bold, italic, colorHex);
    }

    private static bool IsWordBold(Word w) =>
        w.FontName?.Contains("Bold", StringComparison.OrdinalIgnoreCase) == true ||
        w.FontName?.Contains("Black", StringComparison.OrdinalIgnoreCase) == true ||
        w.FontName?.Contains("Heavy", StringComparison.OrdinalIgnoreCase) == true ||
        w.FontName?.Contains("Demi", StringComparison.OrdinalIgnoreCase) == true ||
        w.FontName?.Contains("SemiBold", StringComparison.OrdinalIgnoreCase) == true;

    private static bool IsWordItalic(Word w) =>
        w.FontName?.Contains("Italic", StringComparison.OrdinalIgnoreCase) == true ||
        w.FontName?.Contains("Oblique", StringComparison.OrdinalIgnoreCase) == true;

    private static string MapPdfFontFamily(string? pdfFontName)
    {
        if (string.IsNullOrWhiteSpace(pdfFontName)) return "Calibri";

        // Strip subset tag like "ABCDEF+"
        int plusIdx = pdfFontName.IndexOf('+');
        string clean = plusIdx >= 0 && plusIdx + 1 < pdfFontName.Length
            ? pdfFontName[(plusIdx + 1)..]
            : pdfFontName;

        string lower = clean.ToLowerInvariant();
        if (lower.Contains("times")) return "Times New Roman";
        if (lower.Contains("calibri")) return "Calibri";
        if (lower.Contains("cambria")) return "Cambria";
        if (lower.Contains("georgia")) return "Georgia";
        if (lower.Contains("garamond")) return "Garamond";
        if (lower.Contains("courier") || lower.Contains("consola") || lower.Contains("mono")) return "Consolas";
        if (lower.Contains("segoe")) return "Segoe UI";
        if (lower.Contains("verdana")) return "Verdana";
        if (lower.Contains("tahoma")) return "Tahoma";
        if (lower.Contains("trebuchet")) return "Trebuchet MS";
        if (lower.Contains("arial") || lower.Contains("helvetica") || lower.Contains("nimbus")) return "Arial";
        if (lower.Contains("palatino")) return "Palatino Linotype";

        return "Calibri";
    }

    private static string? ExtractWordColorHex(Word w)
    {
        try
        {
            var letter = w.Letters?.FirstOrDefault(l => l.Color != null);
            if (letter?.Color is null) return null;

            var (r, g, b) = letter.Color.ToRGBValues();
            int ri = Math.Clamp((int)Math.Round(r * 255.0), 0, 255);
            int gi = Math.Clamp((int)Math.Round(g * 255.0), 0, 255);
            int bi = Math.Clamp((int)Math.Round(b * 255.0), 0, 255);

            // Treat near-black as default automatic color
            if (ri < 25 && gi < 25 && bi < 25) return null;
            // Avoid invisible white-on-white unless shaded (not handled at run level)
            if (ri > 245 && gi > 245 && bi > 245) return null;

            return $"{ri:X2}{gi:X2}{bi:X2}";
        }
        catch
        {
            return null;
        }
    }

    private static double GetWordFontSize(Word w)
    {
        if (w.Letters != null && w.Letters.Count > 0)
        {
            double pt = w.Letters.Average(l => l.PointSize);
            if (pt > 0.5) return pt;
        }
        return w.BoundingBox.Height > 0.5 ? w.BoundingBox.Height : 11.0;
    }

    private sealed record DetectedTable(List<List<Word>> Rows, List<double> ColumnStarts);

    private static DetectedTable? DetectTableLines(List<List<Word>> lines, int startIndex)
    {
        var candidateRows = new List<List<Word>>();
        int expectedColumns = -1;

        for (int i = startIndex; i < lines.Count; i++)
        {
            var line = lines[i];
            var clusters = SplitLineIntoColumnClusters(line);
            // Allow up to 14 words per cell so real tables with descriptive cells are still reconstructed
            if (clusters.Count < 2 || clusters.Any(c => c.Count > 14))
            {
                break;
            }

            if (expectedColumns == -1)
            {
                expectedColumns = clusters.Count;
                candidateRows.Add(line);
            }
            else if (clusters.Count == expectedColumns)
            {
                candidateRows.Add(line);
            }
            else
            {
                break;
            }
        }

        if (candidateRows.Count < 2) return null;

        // Compute average column X-starts across rows
        var colStarts = new List<double>();
        var firstClusters = SplitLineIntoColumnClusters(candidateRows[0]);
        for (int c = 0; c < firstClusters.Count; c++)
        {
            double avgLeft = candidateRows
                .Select(r => SplitLineIntoColumnClusters(r)[c].Min(w => w.BoundingBox.Left))
                .Average();
            colStarts.Add(avgLeft);
        }

        return new DetectedTable(candidateRows, colStarts);
    }

    private static List<List<Word>> SplitLineIntoColumnClusters(List<Word> words)
    {
        var clusters = new List<List<Word>>();
        if (words.Count == 0) return clusters;

        var sorted = words.OrderBy(w => w.BoundingBox.Left).ToList();
        var currentCluster = new List<Word> { sorted[0] };

        for (int i = 1; i < sorted.Count; i++)
        {
            var prev = sorted[i - 1];
            var curr = sorted[i];
            double gap = curr.BoundingBox.Left - prev.BoundingBox.Right;
            double threshold = Math.Max(14.0, GetWordFontSize(prev) * 1.45);

            if (gap > threshold)
            {
                clusters.Add(currentCluster);
                currentCluster = new List<Word> { curr };
            }
            else
            {
                currentCluster.Add(curr);
            }
        }

        if (currentCluster.Count > 0)
        {
            clusters.Add(currentCluster);
        }

        return clusters;
    }

    private static Table BuildOpenXmlTable(DetectedTable detectedTable, double contentWidthPt, ref int totalChars)
    {
        var table = new Table();
        int colCount = detectedTable.ColumnStarts.Count;
        int totalTableDxa = (int)Math.Round(contentWidthPt * 20.0);

        // Proportional column widths based on column X positions
        var colWidthsDxa = new List<int>();
        for (int c = 0; c < colCount; c++)
        {
            double start = detectedTable.ColumnStarts[c];
            double end = c + 1 < colCount
                ? detectedTable.ColumnStarts[c + 1]
                : detectedTable.ColumnStarts[0] + contentWidthPt;
            double span = Math.Max(40.0, end - start);
            colWidthsDxa.Add((int)Math.Round(span * 20.0));
        }

        int widthSum = Math.Max(1, colWidthsDxa.Sum());
        for (int c = 0; c < colCount; c++)
        {
            colWidthsDxa[c] = (int)Math.Round(colWidthsDxa[c] * (double)totalTableDxa / widthSum);
        }

        var tblPr = new TableProperties(
            new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 6, Space = 0, Color = "CBD5E1" },
                new BottomBorder { Val = BorderValues.Single, Size = 6, Space = 0, Color = "CBD5E1" },
                new LeftBorder { Val = BorderValues.Single, Size = 4, Space = 0, Color = "CBD5E1" },
                new RightBorder { Val = BorderValues.Single, Size = 4, Space = 0, Color = "CBD5E1" },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4, Space = 0, Color = "E2E8F0" },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 4, Space = 0, Color = "E2E8F0" }),
            new TableWidth { Type = TableWidthUnitValues.Dxa, Width = totalTableDxa.ToString() },
            new TableCellMarginDefault(
                new TopMargin { Width = "80", Type = TableWidthUnitValues.Dxa },
                new BottomMargin { Width = "80", Type = TableWidthUnitValues.Dxa },
                new LeftMargin { Width = "110", Type = TableWidthUnitValues.Dxa },
                new RightMargin { Width = "110", Type = TableWidthUnitValues.Dxa }));

        table.AppendChild(tblPr);

        var tblGrid = new TableGrid();
        foreach (var w in colWidthsDxa)
        {
            tblGrid.AppendChild(new GridColumn { Width = w.ToString() });
        }
        table.AppendChild(tblGrid);

        bool isHeader = true;
        foreach (var line in detectedTable.Rows)
        {
            var row = new TableRow();
            var clusters = SplitLineIntoColumnClusters(line);

            for (int c = 0; c < colCount; c++)
            {
                var cell = new TableCell();
                var cellPr = new TableCellProperties(
                    new TableCellWidth { Type = TableWidthUnitValues.Dxa, Width = colWidthsDxa[c].ToString() });

                if (isHeader)
                {
                    cellPr.AppendChild(new Shading { Val = ShadingPatternValues.Clear, Fill = "F1F5F9" });
                }
                cell.AppendChild(cellPr);

                var p = new Paragraph(new ParagraphProperties(
                    new SpacingBetweenLines { After = "40", Line = "240", LineRule = LineSpacingRuleValues.Auto }));

                if (c < clusters.Count)
                {
                    var cluster = clusters[c];
                    var cellText = string.Join(" ", cluster.Select(w => w.Text));
                    totalChars += cellText.Length;
                    AppendFormattedRuns(p, cluster, forceBold: isHeader);
                }

                cell.AppendChild(p);
                row.AppendChild(cell);
            }

            table.AppendChild(row);
            isHeader = false;
        }

        return table;
    }

    private static double Median(List<double> values)
    {
        var sorted = values.OrderBy(v => v).ToList();
        int mid = sorted.Count / 2;
        return sorted.Count % 2 != 0 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2.0;
    }

    private static List<List<Word>> GroupWordsIntoLines(List<Word> words)
    {
        var sorted = words.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left).ToList();
        var lines = new List<List<Word>>();
        if (sorted.Count == 0) return lines;

        var currentLine = new List<Word> { sorted[0] };
        double currentY = sorted[0].BoundingBox.Bottom;
        double currentH = sorted[0].BoundingBox.Height;

        for (int i = 1; i < sorted.Count; i++)
        {
            var w = sorted[i];
            if (Math.Abs(w.BoundingBox.Bottom - currentY) < Math.Max(4.0, currentH * 0.5))
            {
                currentLine.Add(w);
            }
            else
            {
                lines.Add(currentLine.OrderBy(x => x.BoundingBox.Left).ToList());
                currentLine = new List<Word> { w };
                currentY = w.BoundingBox.Bottom;
                currentH = w.BoundingBox.Height;
            }
        }

        if (currentLine.Count > 0)
        {
            lines.Add(currentLine.OrderBy(x => x.BoundingBox.Left).ToList());
        }

        return lines;
    }

    private static byte[]? RenderPageToPng(string pdfPath, int pageNumber)
    {
        try
        {
            using var docReader = DocLib.Instance.GetDocReader(pdfPath, new PageDimensions(150 / 72.0));
            using var pageReader = docReader.GetPageReader(pageNumber - 1);
            int width = pageReader.GetPageWidth();
            int height = pageReader.GetPageHeight();
            var rawBgra = pageReader.GetImage();
            if (rawBgra == null || rawBgra.Length == 0) return null;

            var info = new SKImageInfo(width, height, SKColorType.Bgra8888, SKAlphaType.Premul);
            using var bitmap = new SKBitmap(info);
            Marshal.Copy(rawBgra, 0, bitmap.GetPixels(), rawBgra.Length);
            using var encoded = bitmap.Encode(SKEncodedImageFormat.Png, 100);
            return encoded?.ToArray();
        }
        catch
        {
            return null;
        }
    }

    private static void AddImageToBody(
        MainDocumentPart mainPart,
        Body body,
        byte[] imageBytes,
        string description,
        double widthPt,
        double heightPt,
        JustificationValues alignment)
    {
        try
        {
            var imagePart = mainPart.AddImagePart(ImagePartType.Png);
            using (var ms = new MemoryStream(imageBytes))
            {
                imagePart.FeedData(ms);
            }

            string relId = mainPart.GetIdOfPart(imagePart);

            // 1 pt = 12700 EMUs
            long cx = Math.Max(12700L, (long)Math.Round(widthPt * 12700.0));
            long cy = Math.Max(12700L, (long)Math.Round(heightPt * 12700.0));

            var drawing = new Drawing(
                new DW.Inline(
                    new DW.Extent { Cx = cx, Cy = cy },
                    new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                    new DW.DocProperties { Id = (uint)Random.Shared.Next(1, 100000), Name = description },
                    new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                    new A.Graphic(
                        new A.GraphicData(
                            new PIC.Picture(
                                new PIC.NonVisualPictureProperties(
                                    new PIC.NonVisualDrawingProperties { Id = (uint)Random.Shared.Next(1, 100000), Name = description },
                                    new PIC.NonVisualPictureDrawingProperties()),
                                new PIC.BlipFill(
                                    new A.Blip { Embed = relId, CompressionState = A.BlipCompressionValues.Print },
                                    new A.Stretch(new A.FillRectangle())),
                                new PIC.ShapeProperties(
                                    new A.Transform2D(
                                        new A.Offset { X = 0L, Y = 0L },
                                        new A.Extents { Cx = cx, Cy = cy }),
                                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                        { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" })));

            var para = new Paragraph(
                new ParagraphProperties(
                    new Justification { Val = alignment },
                    new SpacingBetweenLines { Before = "80", After = "80" }),
                new Run(drawing));

            body.AppendChild(para);
        }
        catch
        {
            // Non-fatal if single picture insertion fails
        }
    }
}
