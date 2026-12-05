using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfSharp.Drawing;
using PdfSharp.Fonts;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using SmartShift.Core.IO;
using SmartShift.Processing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace SmartShift.Processing.Documents;

public sealed record DocxPdfConversionOptions(
    bool PreferLocalWordEngine = true,
    string PageSize = "A4",
    double MarginPoints = 54.0,
    bool IncludePageNumbers = true);

public static class DocxToPdfConverter
{
    private static readonly object FontResolverLock = new();
    private static bool _fontResolverInitialized;

    public static string Convert(
        string sourceDocxPath,
        string outputPath,
        DocxPdfConversionOptions? options = null,
        IProgress<ProcessingProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        return ConvertWithReport(sourceDocxPath, outputPath, options, progress, cancellationToken).OutputPath;
    }

    public static OfficeConversionResult ConvertWithReport(
        string sourceDocxPath,
        string outputPath,
        DocxPdfConversionOptions? options = null,
        IProgress<ProcessingProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();

        if (string.IsNullOrWhiteSpace(sourceDocxPath) || !File.Exists(sourceDocxPath))
        {
            throw new FileNotFoundException("Source Word document does not exist.", sourceDocxPath);
        }

        var sourceInfo = new FileInfo(sourceDocxPath);
        if (sourceInfo.Length == 0)
        {
            throw new InvalidOperationException("Source Word document is empty (0 bytes).");
        }

        var sw = Stopwatch.StartNew();
        options ??= new DocxPdfConversionOptions();

        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
        {
            Directory.CreateDirectory(dir);
        }

        var tempPartial = outputPath + ".partial";
        if (File.Exists(tempPartial))
        {
            try { File.Delete(tempPartial); } catch { }
        }

        int pagesPreserved = 0;
        int headingsDetected = 0;
        int tablesReconstructed = 0;
        int imagesPreserved = 0;
        long totalChars = 0;
        var limitations = new List<string>();
        var warnings = new List<string>();

        // 1. Prefer native Microsoft Word engine when installed for exact 1:1 layout
        if (options.PreferLocalWordEngine && OperatingSystem.IsWindows())
        {
            try
            {
                if (TryConvertWithWordCom(sourceDocxPath, tempPartial, progress, cancellationToken))
                {
                    int pageCount = FinalizeAndValidate(tempPartial, outputPath, progress);
                    sw.Stop();
                    var comReport = new OfficeConversionQualityReport(
                        Status: OfficeConversionStatus.Successful,
                        ConversionMode: "NativeWordComEngine",
                        PagesOrSlidesCount: pageCount,
                        HeadingsDetectedCount: 0,
                        TablesReconstructedCount: 0,
                        ImagesPreservedCount: 0,
                        ShapesPreservedCount: 0,
                        CharacterCount: sourceInfo.Length,
                        Limitations: limitations,
                        Warnings: warnings,
                        ValidationPassed: true,
                        Duration: sw.Elapsed);

                    return new OfficeConversionResult(outputPath, comReport, $"Converted to exact-layout PDF ({pageCount} page(s)) via Microsoft Word.");
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch
            {
                // Fall back cleanly to built-in OpenXML renderer
            }
        }

        // 2. Built-in layout-preserving OpenXML -> PDF renderer
        EnsureFontResolver();

        ConvertWithBuiltinEngine(sourceDocxPath, tempPartial, options, progress, cancellationToken,
            ref pagesPreserved, ref headingsDetected, ref tablesReconstructed, ref imagesPreserved, ref totalChars, limitations, warnings);

        int validatedPages = FinalizeAndValidate(tempPartial, outputPath, progress);
        if (validatedPages > 0) pagesPreserved = validatedPages;
        sw.Stop();

        var status = limitations.Count > 0 ? OfficeConversionStatus.SuccessfulWithLimitations : OfficeConversionStatus.Successful;
        var report = new OfficeConversionQualityReport(
            Status: status,
            ConversionMode: "DocxToPdfConversion",
            PagesOrSlidesCount: pagesPreserved,
            HeadingsDetectedCount: headingsDetected,
            TablesReconstructedCount: tablesReconstructed,
            ImagesPreservedCount: imagesPreserved,
            ShapesPreservedCount: 0,
            CharacterCount: totalChars,
            Limitations: limitations,
            Warnings: warnings,
            ValidationPassed: true,
            Duration: sw.Elapsed);

        return new OfficeConversionResult(
            outputPath,
            report,
            $"Converted Word document to PDF ({pagesPreserved} page(s), {headingsDetected} heading(s), {tablesReconstructed} table(s), {imagesPreserved} image(s)).");
    }

    private static void EnsureFontResolver()
    {
        if (!OperatingSystem.IsWindows()) return;
        lock (FontResolverLock)
        {
            if (_fontResolverInitialized) return;
            _fontResolverInitialized = true;
            if (GlobalFontSettings.FontResolver is null)
            {
                GlobalFontSettings.FontResolver = new WindowsSystemFontResolver();
            }
        }
    }

    private static int FinalizeAndValidate(string tempPartial, string outputPath, IProgress<ProcessingProgress>? progress)
    {
        progress?.Report(new ProcessingProgress(95, "Validating output PDF integrity…"));
        if (!File.Exists(tempPartial) || new FileInfo(tempPartial).Length == 0)
        {
            throw new InvalidOperationException("Output PDF document could not be generated.");
        }

        int pageCount;
        using (var verifyStream = new FileStream(tempPartial, FileMode.Open, FileAccess.Read, FileShare.Read))
        using (var verifyDoc = PdfReader.Open(verifyStream, PdfDocumentOpenMode.Import))
        {
            if (verifyDoc.PageCount <= 0)
            {
                throw new InvalidOperationException("Generated PDF contains no pages.");
            }
            pageCount = verifyDoc.PageCount;
        }

        if (File.Exists(outputPath))
        {
            File.Delete(outputPath);
        }
        File.Move(tempPartial, outputPath);
        progress?.Report(new ProcessingProgress(100, "DOCX to PDF conversion completed."));
        return pageCount;
    }

    private static bool TryConvertWithWordCom(
        string sourceDocxPath,
        string targetPdfPath,
        IProgress<ProcessingProgress>? progress,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (!OperatingSystem.IsWindows()) return false;
        Type? wordType = Type.GetTypeFromProgID("Word.Application");
        if (wordType is null) return false;

        progress?.Report(new ProcessingProgress(25, "Converting via local Microsoft Word engine…"));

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
                    FileName: Path.GetFullPath(sourceDocxPath),
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    Visible: false,
                    OpenAndRepair: false,
                    NoEncodingDialog: true);

                if (cancellationToken.IsCancellationRequested) return;

                // 17 = wdExportFormatPDF, 0 = wdExportOptimizeForPrint
                doc.ExportAsFixedFormat(
                    OutputFileName: Path.GetFullPath(targetPdfPath),
                    ExportFormat: 17,
                    OpenAfterExport: false,
                    OptimizeFor: 0);

                succeeded = File.Exists(targetPdfPath) && new FileInfo(targetPdfPath).Length > 0;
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

        return succeeded && comError is null;
    }

    private static void ConvertWithBuiltinEngine(
        string sourceDocxPath,
        string tempPartial,
        DocxPdfConversionOptions options,
        IProgress<ProcessingProgress>? progress,
        CancellationToken cancellationToken,
        ref int pagesPreserved,
        ref int headingsDetected,
        ref int tablesReconstructed,
        ref int imagesPreserved,
        ref long totalChars,
        List<string> limitations,
        List<string> warnings)
    {
        cancellationToken.ThrowIfCancellationRequested();
        progress?.Report(new ProcessingProgress(15, "Reading Word document styles and layout…"));

        using var wordDoc = WordprocessingDocument.Open(sourceDocxPath, false);
        var mainPart = wordDoc.MainDocumentPart;
        var body = mainPart?.Document?.Body;
        if (mainPart is null || body is null)
        {
            throw new InvalidOperationException("The Word document does not contain a valid document body.");
        }

        if (body.Descendants().Any(e => e.LocalName == "oMath"))
        {
            limitations.Add("Mathematical equations (oMath) rendered as plain text when Microsoft Word is unavailable.");
        }
        if (body.Descendants().Any(e => e.LocalName == "chart"))
        {
            limitations.Add("Embedded Office charts skipped or rendered as outline placeholders.");
        }

        var styleResolver = new DocxStyleResolver(mainPart);
        var numberingTracker = new DocxNumberingTracker(mainPart);

        // Section Properties inspection
        var sectPr = body.Elements<SectionProperties>().LastOrDefault() ?? body.Descendants<SectionProperties>().FirstOrDefault();
        double pageWidth = 595.28; // A4 pt
        double pageHeight = 841.89;
        double marginLeft = options.MarginPoints;
        double marginRight = options.MarginPoints;
        double marginTop = options.MarginPoints;
        double marginBottom = options.MarginPoints;

        if (sectPr != null)
        {
            var pgSz = sectPr.GetFirstChild<PageSize>();
            if (pgSz?.Width?.Value != null && pgSz.Height?.Value != null)
            {
                double w = pgSz.Width.Value / 20.0;
                double h = pgSz.Height.Value / 20.0;
                if (pgSz.Orient?.Value == PageOrientationValues.Landscape)
                {
                    pageWidth = Math.Max(w, h);
                    pageHeight = Math.Min(w, h);
                }
                else
                {
                    pageWidth = Math.Min(w, h);
                    pageHeight = Math.Max(w, h);
                }
            }

            var pgMar = sectPr.GetFirstChild<PageMargin>();
            if (pgMar != null)
            {
                if (pgMar.Left?.Value != null) marginLeft = Math.Max(18.0, pgMar.Left.Value / 20.0);
                if (pgMar.Right?.Value != null) marginRight = Math.Max(18.0, pgMar.Right.Value / 20.0);
                if (pgMar.Top?.Value != null) marginTop = Math.Max(18.0, pgMar.Top.Value / 20.0);
                if (pgMar.Bottom?.Value != null) marginBottom = Math.Max(18.0, pgMar.Bottom.Value / 20.0);
            }
        }

        string? headerText = null;
        string? footerText = null;
        if (sectPr != null)
        {
            var headerRef = sectPr.Elements<HeaderReference>().FirstOrDefault();
            if (headerRef?.Id?.Value != null && mainPart.TryGetPartById(headerRef.Id.Value, out var hPart) && hPart is HeaderPart headerPart)
            {
                headerText = headerPart.Header?.InnerText?.Trim();
            }

            var footerRef = sectPr.Elements<FooterReference>().FirstOrDefault();
            if (footerRef?.Id?.Value != null && mainPart.TryGetPartById(footerRef.Id.Value, out var fPart) && fPart is FooterPart footerPart)
            {
                footerText = footerPart.Footer?.InnerText?.Trim();
            }
        }

        using var pdf = new PdfDocument();
        pdf.Info.Title = Path.GetFileNameWithoutExtension(sourceDocxPath);
        pdf.Info.Creator = "ZUNO Document Engine (OpenXML to PDF)";
        pdf.Options.CompressContentStreams = true;

        double printableWidth = Math.Max(100.0, pageWidth - (marginLeft + marginRight));
        double printableHeight = Math.Max(100.0, pageHeight - (marginTop + marginBottom));

        var fontCaption = CreateSafeFont(styleResolver.DefaultFontFamily, 8.5, XFontStyleEx.Regular);
        var brushDefault = new XSolidBrush(XColor.FromArgb(20, 25, 35));
        var brushSubtext = new XSolidBrush(XColor.FromArgb(100, 116, 139));
        var penBorder = new XPen(XColor.FromArgb(203, 213, 225), 0.75);

        var pages = new List<PdfPage>();
        var gfxList = new List<XGraphics>();

        PdfPage CurrentPage()
        {
            if (pages.Count == 0)
            {
                var p = pdf.AddPage();
                p.Width = XUnit.FromPoint(pageWidth);
                p.Height = XUnit.FromPoint(pageHeight);
                pages.Add(p);
                gfxList.Add(XGraphics.FromPdfPage(p));
            }
            return pages[^1];
        }

        XGraphics CurrentGfx()
        {
            CurrentPage();
            return gfxList[^1];
        }

        double cursorY = marginTop;

        void AdvanceNewPage()
        {
            var newPage = pdf.AddPage();
            newPage.Width = XUnit.FromPoint(pageWidth);
            newPage.Height = XUnit.FromPoint(pageHeight);
            pages.Add(newPage);
            gfxList.Add(XGraphics.FromPdfPage(newPage));
            cursorY = marginTop;
        }

        void CheckNewPage(double neededHeight)
        {
            if (cursorY + neededHeight > pageHeight - marginBottom - 10)
            {
                AdvanceNewPage();
            }
        }

        var elements = body.ChildElements.ToList();
        int totalElements = elements.Count;

        for (int elemIdx = 0; elemIdx < totalElements; elemIdx++)
        {
            if (elemIdx % 10 == 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int pct = 20 + (int)(65.0 * elemIdx / Math.Max(1, totalElements));
                progress?.Report(new ProcessingProgress(pct, $"Rendering document elements ({elemIdx + 1}/{totalElements})…"));
            }

            var element = elements[elemIdx];

            if (element is Paragraph para)
            {
                bool isPageBreak = para.Descendants<Break>().Any(b => b.Type?.Value == BreakValues.Page) ||
                                   para.Descendants<LastRenderedPageBreak>().Any();
                if (isPageBreak && pages.Count > 0)
                {
                    AdvanceNewPage();
                }

                var pFmt = styleResolver.ResolveParagraphFormat(para);
                if (pFmt.IsHeading) headingsDetected++;

                // Render inline/anchored images inside paragraph at accurate extent size & alignment
                var drawings = para.Descendants<Drawing>().ToList();
                foreach (var drawing in drawings)
                {
                    var blip = drawing.Descendants<A.Blip>().FirstOrDefault();
                    var embedId = blip?.Embed?.Value;
                    if (string.IsNullOrEmpty(embedId) || !mainPart.TryGetPartById(embedId, out var part) || part is not ImagePart imgPart)
                    {
                        continue;
                    }

                    try
                    {
                        using var imgStream = imgPart.GetStream(FileMode.Open, FileAccess.Read);
                        using var memStream = new MemoryStream();
                        imgStream.CopyTo(memStream);
                        memStream.Position = 0;

                        using var xImg = XImage.FromStream(memStream);

                        // Prefer OpenXML extent in EMUs (1 pt = 12700 EMUs)
                        var extent = drawing.Descendants<DW.Extent>().FirstOrDefault();
                        double drawWidth = extent?.Cx?.Value is long cx && cx > 0
                            ? cx / 12700.0
                            : xImg.PixelWidth * 0.75;
                        double drawHeight = extent?.Cy?.Value is long cy && cy > 0
                            ? cy / 12700.0
                            : xImg.PixelHeight * 0.75;

                        double maxW = Math.Max(40.0, printableWidth - pFmt.LeftIndentPt - pFmt.RightIndentPt);
                        if (drawWidth > maxW)
                        {
                            double scale = maxW / drawWidth;
                            drawWidth *= scale;
                            drawHeight *= scale;
                        }
                        if (drawHeight > printableHeight * 0.85)
                        {
                            double scale = (printableHeight * 0.85) / drawHeight;
                            drawWidth *= scale;
                            drawHeight *= scale;
                        }

                        CheckNewPage(drawHeight + 10);
                        var gfx = CurrentGfx();

                        double areaLeft = marginLeft + pFmt.LeftIndentPt;
                        double areaW = Math.Max(40.0, printableWidth - pFmt.LeftIndentPt - pFmt.RightIndentPt);
                        double imgX = pFmt.Alignment switch
                        {
                            ParagraphAlign.Center => areaLeft + ((areaW - drawWidth) / 2.0),
                            ParagraphAlign.Right => areaLeft + (areaW - drawWidth),
                            _ => areaLeft
                        };

                        gfx.DrawImage(xImg, imgX, cursorY, drawWidth, drawHeight);
                        cursorY += drawHeight + Math.Max(6.0, pFmt.SpaceAfterPt);
                        imagesPreserved++;
                    }
                    catch
                    {
                        warnings.Add("An embedded image could not be decoded or rendered.");
                    }
                }

                // Extract styled inline spans from paragraph runs
                var spans = styleResolver.ExtractStyledSpans(para);
                var plainText = string.Concat(spans.Select(s => s.Text));
                if (string.IsNullOrWhiteSpace(plainText))
                {
                    if (drawings.Count == 0)
                    {
                        cursorY += Math.Max(4.0, pFmt.DefaultFontSizePt * 0.65);
                    }
                    continue;
                }

                totalChars += plainText.Trim().Length;

                // List marker (bullet or numbered)
                string? listMarker = numberingTracker.GetMarker(para);
                double leftIndent = pFmt.LeftIndentPt;
                double firstLineExtra = pFmt.FirstLineIndentPt;
                double hangingOffset = pFmt.HangingIndentPt;

                if (listMarker is not null)
                {
                    if (leftIndent < 12.0) leftIndent = 18.0;
                    if (hangingOffset < 8.0) hangingOffset = 14.0;
                }

                cursorY += pFmt.SpaceBeforePt;

                double baseAvailWidth = Math.Max(40.0, printableWidth - leftIndent - pFmt.RightIndentPt);
                var wrappedLines = WrapStyledSpans(CurrentGfx(), spans, baseAvailWidth, firstLineExtra);

                double blockHeight = wrappedLines.Sum(l => l.LineHeight);
                if (pFmt.IsHeading || wrappedLines.Count <= 2)
                {
                    CheckNewPage(Math.Min(blockHeight, printableHeight * 0.5));
                }

                // Optional paragraph background shading
                if (pFmt.ShadingColor is XColor bgColor)
                {
                    var bgGfx = CurrentGfx();
                    double bgH = wrappedLines.Sum(l => l.LineHeight) + 4;
                    bgGfx.DrawRectangle(new XSolidBrush(bgColor), marginLeft + leftIndent - 3, cursorY - 2, baseAvailWidth + 6, bgH);
                }

                for (int l = 0; l < wrappedLines.Count; l++)
                {
                    var line = wrappedLines[l];
                    CheckNewPage(line.LineHeight);
                    var activeGfx = CurrentGfx();

                    double lineStartOffset = l == 0
                        ? (listMarker is not null ? 0.0 : firstLineExtra)
                        : 0.0;

                    double lineX = marginLeft + leftIndent + lineStartOffset;
                    double lineMaxW = Math.Max(40.0, baseAvailWidth - lineStartOffset);

                    if (l == 0 && listMarker is not null)
                    {
                        var markerFont = CreateSafeFont(pFmt.DefaultFontFamily, pFmt.DefaultFontSizePt, XFontStyleEx.Regular);
                        double markerX = Math.Max(marginLeft, lineX - hangingOffset);
                        double baselineY = cursorY + (line.LineHeight * 0.78);
                        activeGfx.DrawString(listMarker, markerFont, brushDefault, markerX, baselineY);
                    }

                    DrawStyledLine(activeGfx, line, lineX, cursorY, lineMaxW, pFmt.Alignment, isLastLine: l == wrappedLines.Count - 1);
                    cursorY += line.LineHeight;
                }

                // Optional bottom border on paragraph (e.g. horizontal divider or underlined heading)
                if (pFmt.HasBottomBorder)
                {
                    var bGfx = CurrentGfx();
                    bGfx.DrawLine(penBorder, marginLeft + leftIndent, cursorY + 2, pageWidth - marginRight - pFmt.RightIndentPt, cursorY + 2);
                    cursorY += 5;
                }

                cursorY += pFmt.SpaceAfterPt;
            }
            else if (element is Table table)
            {
                var rows = table.Elements<TableRow>().ToList();
                if (rows.Count == 0) continue;

                tablesReconstructed++;
                var colWidths = ResolveTableColumnWidths(table, rows, printableWidth);
                int colCount = colWidths.Count;
                if (colCount == 0) continue;

                var tableBorders = table.GetFirstChild<TableProperties>()?.GetFirstChild<TableBorders>();
                bool drawBorders = HasVisibleTableBorders(tableBorders);
                var tablePen = new XPen(XColor.FromArgb(203, 213, 225), 0.6);

                cursorY += 6;

                bool isFirstRow = true;
                foreach (var row in rows)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var cells = row.Elements<TableCell>().ToList();

                    // Pre-layout every cell to determine row height
                    var cellLayouts = new List<(double CellX, double CellW, List<RenderedCellParagraph> Paras, XColor? BgColor, bool HasBorders)>();
                    double xAccum = marginLeft;
                    int gridColIdx = 0;
                    double maxRowHeight = 20.0;

                    for (int cIdx = 0; cIdx < cells.Count && gridColIdx < colCount; cIdx++)
                    {
                        var cell = cells[cIdx];
                        var tcPr = cell.GetFirstChild<TableCellProperties>();
                        int span = Math.Clamp((int)(tcPr?.GetFirstChild<GridSpan>()?.Val?.Value ?? 1), 1, colCount - gridColIdx);

                        double cellW = 0;
                        for (int s = 0; s < span && (gridColIdx + s) < colCount; s++)
                        {
                            cellW += colWidths[gridColIdx + s];
                        }
                        if (cellW < 10.0) cellW = printableWidth / colCount;

                        var bgColor = ParseHexColor(tcPr?.GetFirstChild<Shading>()?.Fill?.Value);
                        if (bgColor is null && isFirstRow)
                        {
                            bgColor = XColor.FromArgb(241, 245, 249);
                        }

                        var cellParas = new List<RenderedCellParagraph>();
                        double cellHeight = 8.0; // top + bottom cell padding

                        foreach (var cp in cell.Elements<Paragraph>())
                        {
                            var cpFmt = styleResolver.ResolveParagraphFormat(cp);
                            var cpSpans = styleResolver.ExtractStyledSpans(cp, forceBold: isFirstRow && cpFmt.DefaultBold);
                            var cpText = string.Concat(cpSpans.Select(s => s.Text));
                            totalChars += cpText.Trim().Length;

                            var wrapped = string.IsNullOrWhiteSpace(cpText)
                                ? new List<StyledLine>()
                                : WrapStyledSpans(CurrentGfx(), cpSpans, Math.Max(16.0, cellW - 10.0), 0);

                            double pH = wrapped.Count > 0 ? wrapped.Sum(l => l.LineHeight) : (cpFmt.DefaultFontSizePt * 1.15);
                            cellHeight += pH + 2.0;
                            cellParas.Add(new RenderedCellParagraph(wrapped, cpFmt.Alignment, cpFmt.DefaultFontSizePt));
                        }

                        if (cellHeight > maxRowHeight) maxRowHeight = cellHeight;

                        cellLayouts.Add((xAccum, cellW, cellParas, bgColor, drawBorders));
                        xAccum += cellW;
                        gridColIdx += span;
                    }

                    CheckNewPage(maxRowHeight);
                    var gfx = CurrentGfx();

                    foreach (var cl in cellLayouts)
                    {
                        var cellRect = new XRect(cl.CellX, cursorY, cl.CellW, maxRowHeight);
                        if (cl.BgColor is XColor fill)
                        {
                            gfx.DrawRectangle(new XSolidBrush(fill), cellRect);
                        }
                        if (cl.HasBorders)
                        {
                            gfx.DrawRectangle(tablePen, cellRect);
                        }

                        double textY = cursorY + 4.0;
                        foreach (var cp in cl.Paras)
                        {
                            if (cp.Lines.Count == 0)
                            {
                                textY += cp.FallbackPt * 1.15;
                                continue;
                            }

                            for (int li = 0; li < cp.Lines.Count; li++)
                            {
                                DrawStyledLine(gfx, cp.Lines[li], cl.CellX + 5.0, textY, Math.Max(16.0, cl.CellW - 10.0), cp.Alignment, li == cp.Lines.Count - 1);
                                textY += cp.Lines[li].LineHeight;
                            }
                            textY += 2.0;
                        }
                    }

                    cursorY += maxRowHeight;
                    isFirstRow = false;
                }

                cursorY += 8;
            }
        }

        // Draw headers, footers, and page numbers across all pages
        if (pages.Count > 0)
        {
            for (int p = 0; p < pages.Count; p++)
            {
                var gfx = gfxList[p];

                if (!string.IsNullOrWhiteSpace(headerText))
                {
                    gfx.DrawString(headerText, fontCaption, brushSubtext,
                        new XRect(marginLeft, Math.Max(12, marginTop - 20), printableWidth, 12),
                        XStringFormats.TopLeft);
                    gfx.DrawLine(penBorder, marginLeft, Math.Max(26, marginTop - 6), pageWidth - marginRight, Math.Max(26, marginTop - 6));
                }

                if (!string.IsNullOrWhiteSpace(footerText) || options.IncludePageNumbers)
                {
                    double footerLineY = Math.Min(pageHeight - 24, pageHeight - marginBottom + 8);
                    string displayFooter = !string.IsNullOrWhiteSpace(footerText)
                        ? $"{footerText} — Page {p + 1} of {pages.Count}"
                        : $"Page {p + 1} of {pages.Count}";

                    gfx.DrawLine(penBorder, marginLeft, footerLineY, pageWidth - marginRight, footerLineY);
                    gfx.DrawString(displayFooter, fontCaption, brushSubtext,
                        new XRect(marginLeft, footerLineY + 3, printableWidth, 14),
                        XStringFormats.Center);
                }
            }
        }

        if (pages.Count == 0)
        {
            var p = pdf.AddPage();
            p.Width = XUnit.FromPoint(pageWidth);
            p.Height = XUnit.FromPoint(pageHeight);
            using var gfx = XGraphics.FromPdfPage(p);
            gfx.DrawString("(Empty Document)", CreateSafeFont(styleResolver.DefaultFontFamily, 11, XFontStyleEx.Regular), brushSubtext, marginLeft, marginTop + 20);
            pages.Add(p);
        }

        pagesPreserved = pages.Count;

        foreach (var gfx in gfxList)
        {
            gfx.Dispose();
        }

        progress?.Report(new ProcessingProgress(90, "Writing PDF document stream…"));
        pdf.Save(tempPartial);
    }

    private static List<double> ResolveTableColumnWidths(Table table, List<TableRow> rows, double printableWidth)
    {
        var gridCols = table.GetFirstChild<TableGrid>()?.Elements<GridColumn>()
            .Select(gc => gc.Width?.Value is string w && double.TryParse(w, NumberStyles.Float, CultureInfo.InvariantCulture, out var dxa) ? dxa / 20.0 : 0.0)
            .Where(w => w > 0)
            .ToList();

        if (gridCols != null && gridCols.Count > 0)
        {
            double sum = gridCols.Sum();
            if (sum > 0)
            {
                double scale = sum > printableWidth ? printableWidth / sum : 1.0;
                return gridCols.Select(w => w * scale).ToList();
            }
        }

        int colCount = rows.Max(r => r.Elements<TableCell>().Sum(c => Math.Max(1, (int)(c.TableCellProperties?.GridSpan?.Val?.Value ?? 1))));
        if (colCount <= 0) colCount = 1;
        double equalW = printableWidth / colCount;
        return Enumerable.Repeat(equalW, colCount).ToList();
    }

    private static bool HasVisibleTableBorders(TableBorders? borders)
    {
        if (borders is null) return true; // clean default borders unless explicitly none
        bool allNone =
            borders.TopBorder?.Val?.Value == BorderValues.None &&
            borders.BottomBorder?.Val?.Value == BorderValues.None &&
            borders.LeftBorder?.Val?.Value == BorderValues.None &&
            borders.RightBorder?.Val?.Value == BorderValues.None &&
            borders.InsideHorizontalBorder?.Val?.Value == BorderValues.None &&
            borders.InsideVerticalBorder?.Val?.Value == BorderValues.None;
        return !allNone;
    }

    private enum ParagraphAlign { Left, Center, Right, Justify }

    private sealed record ParagraphFormat(
        bool IsHeading,
        int HeadingLevel,
        ParagraphAlign Alignment,
        double LeftIndentPt,
        double RightIndentPt,
        double FirstLineIndentPt,
        double HangingIndentPt,
        double SpaceBeforePt,
        double SpaceAfterPt,
        double LineSpacingMultiplier,
        string DefaultFontFamily,
        double DefaultFontSizePt,
        bool DefaultBold,
        XColor? ShadingColor,
        bool HasBottomBorder);

    private sealed record StyledSpan(
        string Text,
        string FontFamily,
        double FontSizePt,
        bool Bold,
        bool Italic,
        bool Underline,
        bool Strike,
        bool IsSuperscript,
        bool IsSubscript,
        XColor Color,
        double LineMultiplier);

    private sealed record StyledToken(
        string Text,
        bool IsWhitespace,
        XFont Font,
        XColor Color,
        bool Underline,
        bool Strike,
        bool IsSuperscript,
        bool IsSubscript,
        double Width,
        double LineHeight);

    private sealed record StyledLine(List<StyledToken> Tokens, double TotalWidth, double LineHeight);

    private sealed record RenderedCellParagraph(List<StyledLine> Lines, ParagraphAlign Alignment, double FallbackPt);

    private static List<StyledLine> WrapStyledSpans(XGraphics gfx, List<StyledSpan> spans, double maxWidth, double firstLineExtra)
    {
        var tokens = new List<StyledToken>();
        foreach (var span in spans)
        {
            var style = XFontStyleEx.Regular;
            if (span.Bold && span.Italic) style = XFontStyleEx.BoldItalic;
            else if (span.Bold) style = XFontStyleEx.Bold;
            else if (span.Italic) style = XFontStyleEx.Italic;

            double effectivePt = (span.IsSuperscript || span.IsSubscript)
                ? Math.Max(6.5, span.FontSizePt * 0.68)
                : span.FontSizePt;

            var font = CreateSafeFont(span.FontFamily, effectivePt, style);
            double lineHeight = Math.Max(11.0, span.FontSizePt * span.LineMultiplier);

            // Split into word + whitespace tokens preserving spaces
            int idx = 0;
            while (idx < span.Text.Length)
            {
                bool ws = char.IsWhiteSpace(span.Text[idx]);
                int start = idx;
                while (idx < span.Text.Length && char.IsWhiteSpace(span.Text[idx]) == ws)
                {
                    idx++;
                }

                string part = span.Text[start..idx];
                if (part.Contains('\r') || part.Contains('\n'))
                {
                    part = part.Replace("\r", "").Replace("\n", " ");
                }

                double width = gfx.MeasureString(part, font).Width;
                tokens.Add(new StyledToken(
                    part,
                    ws,
                    font,
                    span.Color,
                    span.Underline,
                    span.Strike,
                    span.IsSuperscript,
                    span.IsSubscript,
                    width,
                    lineHeight));
            }
        }

        var lines = new List<StyledLine>();
        var currentTokens = new List<StyledToken>();
        double currentWidth = 0;
        double currentLineHeight = 13.5;

        double CurrentLimit() => lines.Count == 0 ? Math.Max(30.0, maxWidth - firstLineExtra) : maxWidth;

        void FlushLine()
        {
            // Trim trailing whitespace tokens on wrapped line
            while (currentTokens.Count > 0 && currentTokens[^1].IsWhitespace)
            {
                currentWidth -= currentTokens[^1].Width;
                currentTokens.RemoveAt(currentTokens.Count - 1);
            }
            if (currentTokens.Count > 0)
            {
                lines.Add(new StyledLine(currentTokens.ToList(), Math.Max(0, currentWidth), currentLineHeight));
            }
            currentTokens.Clear();
            currentWidth = 0;
            currentLineHeight = 13.5;
        }

        foreach (var tok in tokens)
        {
            if (currentTokens.Count == 0 && tok.IsWhitespace)
            {
                continue; // skip leading whitespace at start of wrapped line
            }

            double limit = CurrentLimit();
            if (currentTokens.Count > 0 && !tok.IsWhitespace && (currentWidth + tok.Width) > limit)
            {
                FlushLine();
            }

            if (currentTokens.Count == 0 && tok.IsWhitespace)
            {
                continue;
            }

            currentTokens.Add(tok);
            currentWidth += tok.Width;
            if (tok.LineHeight > currentLineHeight)
            {
                currentLineHeight = tok.LineHeight;
            }
        }

        FlushLine();
        return lines;
    }

    private static void DrawStyledLine(
        XGraphics gfx,
        StyledLine line,
        double startX,
        double topY,
        double maxWidth,
        ParagraphAlign alignment,
        bool isLastLine)
    {
        if (line.Tokens.Count == 0) return;

        double x = startX;
        double extraSpacePerGap = 0;

        if (alignment == ParagraphAlign.Center)
        {
            x = startX + Math.Max(0, (maxWidth - line.TotalWidth) / 2.0);
        }
        else if (alignment == ParagraphAlign.Right)
        {
            x = startX + Math.Max(0, maxWidth - line.TotalWidth);
        }
        else if (alignment == ParagraphAlign.Justify && !isLastLine)
        {
            int wsCount = line.Tokens.Count(t => t.IsWhitespace);
            double leftover = maxWidth - line.TotalWidth;
            if (wsCount > 0 && leftover > 0 && leftover < maxWidth * 0.35)
            {
                extraSpacePerGap = leftover / wsCount;
            }
        }

        double baselineY = topY + (line.LineHeight * 0.78);

        foreach (var tok in line.Tokens)
        {
            if (tok.IsWhitespace)
            {
                x += tok.Width + extraSpacePerGap;
                continue;
            }

            double y = baselineY;
            if (tok.IsSuperscript) y -= tok.Font.Size * 0.38;
            else if (tok.IsSubscript) y += tok.Font.Size * 0.22;

            var brush = new XSolidBrush(tok.Color);
            gfx.DrawString(tok.Text, tok.Font, brush, x, y);

            if (tok.Underline)
            {
                gfx.DrawLine(new XPen(tok.Color, 0.7), x, y + 1.5, x + tok.Width, y + 1.5);
            }
            if (tok.Strike)
            {
                gfx.DrawLine(new XPen(tok.Color, 0.7), x, y - (tok.Font.Size * 0.3), x + tok.Width, y - (tok.Font.Size * 0.3));
            }

            x += tok.Width;
        }
    }

    private static XFont CreateSafeFont(string family, double sizePt, XFontStyleEx style)
    {
        double clampedSize = Math.Clamp(sizePt, 6.0, 72.0);
        try
        {
            return new XFont(family, clampedSize, style);
        }
        catch
        {
            try
            {
                return new XFont("Arial", clampedSize, style);
            }
            catch
            {
                return new XFont("Arial", clampedSize, XFontStyleEx.Regular);
            }
        }
    }

    private static XColor? ParseHexColor(string? hex)
    {
        if (string.IsNullOrWhiteSpace(hex) || string.Equals(hex, "auto", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var clean = hex.Trim().TrimStart('#');
        if (clean.Length == 6 &&
            byte.TryParse(clean[0..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var r) &&
            byte.TryParse(clean[2..4], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var g) &&
            byte.TryParse(clean[4..6], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var b))
        {
            return XColor.FromArgb(r, g, b);
        }
        return null;
    }

    private sealed class DocxStyleResolver
    {
        private readonly Dictionary<string, Style> _styles = new(StringComparer.OrdinalIgnoreCase);
        public string DefaultFontFamily { get; } = "Calibri";
        private readonly double _docDefaultFontPt = 11.0;
        private readonly double _docDefaultAfterPt = 6.0;
        private readonly double _docDefaultLineMult = 1.22;

        public DocxStyleResolver(MainDocumentPart mainPart)
        {
            var stylesPart = mainPart.StyleDefinitionsPart;
            if (stylesPart?.Styles is null) return;

            foreach (var s in stylesPart.Styles.Elements<Style>())
            {
                if (!string.IsNullOrWhiteSpace(s.StyleId?.Value))
                {
                    _styles[s.StyleId.Value] = s;
                }
            }

            var docDefaults = stylesPart.Styles.GetFirstChild<DocDefaults>();
            var rDef = docDefaults?.GetFirstChild<RunPropertiesDefault>()?.GetFirstChild<RunPropertiesBaseStyle>();
            if (rDef?.RunFonts?.Ascii?.Value is string df && !string.IsNullOrWhiteSpace(df))
            {
                DefaultFontFamily = df;
            }
            if (rDef?.FontSize?.Val?.Value is string dsz && double.TryParse(dsz, NumberStyles.Float, CultureInfo.InvariantCulture, out var hp) && hp > 0)
            {
                _docDefaultFontPt = hp / 2.0;
            }

            var pDef = docDefaults?.GetFirstChild<ParagraphPropertiesDefault>()?.GetFirstChild<ParagraphPropertiesBaseStyle>();
            var spDef = pDef?.GetFirstChild<SpacingBetweenLines>();
            if (spDef?.After?.Value is string aft && double.TryParse(aft, NumberStyles.Float, CultureInfo.InvariantCulture, out var aftDxa))
            {
                _docDefaultAfterPt = aftDxa / 20.0;
            }
            if (spDef?.Line?.Value is string ln && double.TryParse(ln, NumberStyles.Float, CultureInfo.InvariantCulture, out var lnVal) &&
                spDef.LineRule?.Value != LineSpacingRuleValues.Exact)
            {
                _docDefaultLineMult = Math.Clamp(lnVal / 240.0, 1.0, 2.2);
            }
        }

        public ParagraphFormat ResolveParagraphFormat(Paragraph para)
        {
            var pPr = para.ParagraphProperties;
            var styleId = pPr?.ParagraphStyleId?.Val?.Value;
            var chain = GetStyleChain(styleId);

            var (isHeading, headingLevel) = DetermineHeading(styleId, chain);

            string fontFamily = DefaultFontFamily;
            double fontSizePt = _docDefaultFontPt;
            bool bold = false;
            ParagraphAlign align = ParagraphAlign.Left;
            double leftPt = 0, rightPt = 0, firstPt = 0, hangPt = 0;
            double beforePt = isHeading ? 10.0 : 0.0;
            double afterPt = _docDefaultAfterPt;
            double lineMult = _docDefaultLineMult;
            XColor? shading = null;
            bool bottomBorder = false;

            if (isHeading)
            {
                bold = true;
                fontSizePt = headingLevel switch { 1 => 18.0, 2 => 14.5, 3 => 12.5, _ => 11.5 };
            }

            void ApplyPPr(ParagraphProperties? props)
            {
                if (props is null) return;
                if (props.Justification?.Val?.Value is JustificationValues jv)
                {
                    if (jv == JustificationValues.Center) align = ParagraphAlign.Center;
                    else if (jv == JustificationValues.Right) align = ParagraphAlign.Right;
                    else if (jv == JustificationValues.Both) align = ParagraphAlign.Justify;
                    else if (jv == JustificationValues.Left) align = ParagraphAlign.Left;
                }

                var ind = props.Indentation;
                if (ind != null)
                {
                    if (TryParseDxa(ind.Left?.Value, out var l)) leftPt = l;
                    if (TryParseDxa(ind.Right?.Value, out var r)) rightPt = r;
                    if (TryParseDxa(ind.FirstLine?.Value, out var f)) firstPt = f;
                    if (TryParseDxa(ind.Hanging?.Value, out var h)) hangPt = h;
                }

                var sp = props.SpacingBetweenLines;
                if (sp != null)
                {
                    if (TryParseDxa(sp.Before?.Value, out var b)) beforePt = b;
                    if (TryParseDxa(sp.After?.Value, out var a)) afterPt = a;
                    if (sp.Line?.Value is string ln && double.TryParse(ln, NumberStyles.Float, CultureInfo.InvariantCulture, out var lv) &&
                        sp.LineRule?.Value != LineSpacingRuleValues.Exact)
                    {
                        lineMult = Math.Clamp(lv / 240.0, 1.0, 2.2);
                    }
                }

                var shd = ParseHexColor(props.Shading?.Fill?.Value);
                if (shd != null) shading = shd;

                if (props.ParagraphBorders?.BottomBorder?.Val?.Value is BorderValues bv && bv != BorderValues.None)
                {
                    bottomBorder = true;
                }
            }

            void ApplyStyleRPr(StyleRunProperties? rPr)
            {
                if (rPr is null) return;
                if (rPr.RunFonts?.Ascii?.Value is string rf && !string.IsNullOrWhiteSpace(rf)) fontFamily = rf;
                if (rPr.FontSize?.Val?.Value is string sz && double.TryParse(sz, NumberStyles.Float, CultureInfo.InvariantCulture, out var hp) && hp > 0) fontSizePt = hp / 2.0;
                if (rPr.Bold != null) bold = rPr.Bold.Val?.Value != false;
            }

            foreach (var style in chain)
            {
                var spPr = style.StyleParagraphProperties;
                if (spPr != null)
                {
                    if (spPr.Justification?.Val?.Value is JustificationValues jv)
                    {
                        if (jv == JustificationValues.Center) align = ParagraphAlign.Center;
                        else if (jv == JustificationValues.Right) align = ParagraphAlign.Right;
                        else if (jv == JustificationValues.Both) align = ParagraphAlign.Justify;
                        else if (jv == JustificationValues.Left) align = ParagraphAlign.Left;
                    }
                    if (spPr.Indentation != null)
                    {
                        if (TryParseDxa(spPr.Indentation.Left?.Value, out var l)) leftPt = l;
                        if (TryParseDxa(spPr.Indentation.Right?.Value, out var r)) rightPt = r;
                        if (TryParseDxa(spPr.Indentation.FirstLine?.Value, out var f)) firstPt = f;
                        if (TryParseDxa(spPr.Indentation.Hanging?.Value, out var h)) hangPt = h;
                    }
                    if (spPr.SpacingBetweenLines != null)
                    {
                        if (TryParseDxa(spPr.SpacingBetweenLines.Before?.Value, out var b)) beforePt = b;
                        if (TryParseDxa(spPr.SpacingBetweenLines.After?.Value, out var a)) afterPt = a;
                    }
                }
                ApplyStyleRPr(style.StyleRunProperties);
            }

            ApplyPPr(pPr);

            return new ParagraphFormat(
                isHeading,
                headingLevel,
                align,
                leftPt,
                rightPt,
                firstPt,
                hangPt,
                beforePt,
                afterPt,
                lineMult,
                fontFamily,
                fontSizePt,
                bold,
                shading,
                bottomBorder);
        }

        public List<StyledSpan> ExtractStyledSpans(Paragraph para, bool forceBold = false)
        {
            var pFmt = ResolveParagraphFormat(para);
            var styleId = para.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
            var chain = GetStyleChain(styleId);

            // Base style color and italic from style chain
            XColor baseColor = XColor.FromArgb(20, 25, 35);
            bool baseItalic = false;
            foreach (var st in chain)
            {
                var c = ParseHexColor(st.StyleRunProperties?.Color?.Val?.Value);
                if (c != null) baseColor = c.Value;
                if (st.StyleRunProperties?.Italic != null) baseItalic = st.StyleRunProperties.Italic.Val?.Value != false;
            }

            // Also check paragraph mark rPr defaults
            var pMarkRPr = para.ParagraphProperties?.ParagraphMarkRunProperties;
            string pFontFamily = pMarkRPr?.GetFirstChild<RunFonts>()?.Ascii?.Value ?? pFmt.DefaultFontFamily;
            double pFontSize = pMarkRPr?.GetFirstChild<FontSize>()?.Val?.Value is string psz &&
                               double.TryParse(psz, NumberStyles.Float, CultureInfo.InvariantCulture, out var php) && php > 0
                ? php / 2.0
                : pFmt.DefaultFontSizePt;

            var spans = new List<StyledSpan>();

            IEnumerable<Run> EnumerateRuns(DocumentFormat.OpenXml.OpenXmlElement parent)
            {
                foreach (var child in parent.ChildElements)
                {
                    if (child is Run r) yield return r;
                    else if (child is Hyperlink || child is InsertedRun || child is SdtRun)
                    {
                        foreach (var nested in EnumerateRuns(child))
                        {
                            yield return nested;
                        }
                    }
                }
            }

            foreach (var run in EnumerateRuns(para))
            {
                // Skip non-text drawing runs without text
                string runText = string.Concat(run.ChildElements.Select(c => c switch
                {
                    Text t => t.Text,
                    TabChar => "    ",
                    Break br when br.Type?.Value != BreakValues.Page => " ",
                    _ => ""
                }));

                if (string.IsNullOrEmpty(runText)) continue;

                var rPr = run.RunProperties;
                string fontFamily = rPr?.RunFonts?.Ascii?.Value
                                    ?? rPr?.RunFonts?.HighAnsi?.Value
                                    ?? pFontFamily;

                double fontSizePt = pFontSize;
                if (rPr?.FontSize?.Val?.Value is string sz &&
                    double.TryParse(sz, NumberStyles.Float, CultureInfo.InvariantCulture, out var hp) && hp > 0)
                {
                    fontSizePt = hp / 2.0;
                }

                bool bold = forceBold || (rPr?.Bold != null ? rPr.Bold.Val?.Value != false : pFmt.DefaultBold);
                bool italic = rPr?.Italic != null ? rPr.Italic.Val?.Value != false : baseItalic;
                bool underline = rPr?.Underline != null && rPr.Underline.Val?.Value != UnderlineValues.None;
                bool strike = rPr?.Strike != null && rPr.Strike.Val?.Value != false;
                bool isSup = rPr?.VerticalTextAlignment?.Val?.Value == VerticalPositionValues.Superscript;
                bool isSub = rPr?.VerticalTextAlignment?.Val?.Value == VerticalPositionValues.Subscript;
                var color = ParseHexColor(rPr?.Color?.Val?.Value) ?? baseColor;

                spans.Add(new StyledSpan(
                    runText,
                    fontFamily,
                    fontSizePt,
                    bold,
                    italic,
                    underline,
                    strike,
                    isSup,
                    isSub,
                    color,
                    pFmt.LineSpacingMultiplier));
            }

            return spans;
        }

        private List<Style> GetStyleChain(string? styleId)
        {
            var chain = new List<Style>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var currId = styleId;

            while (!string.IsNullOrWhiteSpace(currId) && visited.Add(currId) && _styles.TryGetValue(currId, out var style))
            {
                chain.Add(style);
                currId = style.BasedOn?.Val?.Value;
            }

            chain.Reverse(); // base style first, derived style last
            return chain;
        }

        private static bool TryParseDxa(string? raw, out double pts)
        {
            if (!string.IsNullOrWhiteSpace(raw) &&
                double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var dxa))
            {
                pts = dxa / 20.0;
                return true;
            }
            pts = 0;
            return false;
        }

        private static (bool IsHeading, int Level) DetermineHeading(string? styleId, List<Style> chain)
        {
            var candidates = new List<string?> { styleId };
            candidates.AddRange(chain.Select(s => s.StyleName?.Val?.Value));
            candidates.AddRange(chain.Select(s => s.StyleId?.Value));

            foreach (var raw in candidates)
            {
                if (string.IsNullOrWhiteSpace(raw)) continue;
                var norm = raw.Replace(" ", "").ToLowerInvariant();
                if (norm.Contains("title") && !norm.Contains("sub")) return (true, 1);
                if (norm.Contains("subtitle")) return (true, 2);
                if (norm.StartsWith("heading") || norm.StartsWith("head"))
                {
                    for (int i = 1; i <= 6; i++)
                    {
                        if (norm.Contains(i.ToString())) return (true, i);
                    }
                    return (true, 2);
                }
            }
            return (false, 0);
        }
    }

    private sealed class DocxNumberingTracker
    {
        private readonly Dictionary<int, int> _numToAbstract = new();
        private readonly Dictionary<(int AbstractId, int Level), NumberFormatValues> _formats = new();
        private readonly Dictionary<(int NumId, int Level), int> _counters = new();

        public DocxNumberingTracker(MainDocumentPart mainPart)
        {
            var numPart = mainPart.NumberingDefinitionsPart;
            if (numPart?.Numbering is null) return;

            foreach (var abs in numPart.Numbering.Elements<AbstractNum>())
            {
                if (abs.AbstractNumberId?.Value is not int absId) continue;
                foreach (var lvl in abs.Elements<Level>())
                {
                    int lvlIdx = (int)(lvl.LevelIndex?.Value ?? 0);
                    var fmt = lvl.NumberingFormat?.Val?.Value ?? NumberFormatValues.Bullet;
                    _formats[(absId, lvlIdx)] = fmt;
                }
            }

            foreach (var inst in numPart.Numbering.Elements<NumberingInstance>())
            {
                if (inst.NumberID?.Value is int numId && inst.AbstractNumId?.Val?.Value is int absId)
                {
                    _numToAbstract[numId] = absId;
                }
            }
        }

        public string? GetMarker(Paragraph para)
        {
            var numPr = para.ParagraphProperties?.NumberingProperties;
            if (numPr is null) return null;

            int numId = (int)(numPr.NumberingId?.Val?.Value ?? 0);
            int ilvl = (int)(numPr.NumberingLevelReference?.Val?.Value ?? 0);
            if (numId == 0) return null;

            var fmt = NumberFormatValues.Bullet;
            if (_numToAbstract.TryGetValue(numId, out var absId) &&
                _formats.TryGetValue((absId, ilvl), out var resolvedFmt))
            {
                fmt = resolvedFmt;
            }

            if (fmt == NumberFormatValues.Bullet)
            {
                return ilvl switch
                {
                    1 => "○",
                    2 => "▪",
                    _ => "•"
                };
            }

            var key = (numId, ilvl);
            _counters[key] = _counters.TryGetValue(key, out var prev) ? prev + 1 : 1;
            int n = _counters[key];

            if (fmt == NumberFormatValues.LowerLetter)
            {
                char ch = (char)('a' + ((n - 1) % 26));
                return $"{ch}.";
            }
            if (fmt == NumberFormatValues.UpperLetter)
            {
                char ch = (char)('A' + ((n - 1) % 26));
                return $"{ch}.";
            }
            return $"{n}.";
        }
    }

    private sealed class WindowsSystemFontResolver : IFontResolver
    {
        private static readonly string FontsDir = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);

        private static readonly Dictionary<string, (string Regular, string Bold, string Italic, string BoldItalic)> FamilyFiles =
            new(StringComparer.OrdinalIgnoreCase)
            {
                ["arial"] = ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
                ["helvetica"] = ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
                ["calibri"] = ("calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"),
                ["times new roman"] = ("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"),
                ["times"] = ("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"),
                ["cambria"] = ("cambria.ttc", "cambriab.ttf", "cambriai.ttf", "cambriaz.ttf"),
                ["georgia"] = ("georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf"),
                ["verdana"] = ("verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf"),
                ["tahoma"] = ("tahoma.ttf", "tahomabd.ttf", "tahoma.ttf", "tahomabd.ttf"),
                ["trebuchet ms"] = ("trebuc.ttf", "trebucbd.ttf", "trebucit.ttf", "trebucbi.ttf"),
                ["segoe ui"] = ("segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf"),
                ["consolas"] = ("consola.ttf", "consolab.ttf", "consolai.ttf", "consolaz.ttf"),
                ["courier new"] = ("cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf"),
                ["palatino linotype"] = ("pala.ttf", "palab.ttf", "palai.ttf", "palabi.ttf"),
                ["garamond"] = ("GARA.TTF", "GARABD.TTF", "GARAIT.TTF", "GARABD.TTF")
            };

        public FontResolverInfo? ResolveTypeface(string familyName, bool isBold, bool isItalic)
        {
            string norm = familyName.Trim().ToLowerInvariant();
            if (!FamilyFiles.TryGetValue(norm, out var entry))
            {
                entry = FamilyFiles["arial"];
            }

            string fileName = (isBold, isItalic) switch
            {
                (true, true) => entry.BoldItalic,
                (true, false) => entry.Bold,
                (false, true) => entry.Italic,
                _ => entry.Regular
            };

            string path = Path.Combine(FontsDir, fileName);
            if (!File.Exists(path))
            {
                // Try fallback to regular in same family, then Arial
                string regPath = Path.Combine(FontsDir, entry.Regular);
                path = File.Exists(regPath) ? regPath : Path.Combine(FontsDir, "arial.ttf");
            }

            return new FontResolverInfo(path);
        }

        public byte[]? GetFont(string faceName)
        {
            if (File.Exists(faceName))
            {
                return File.ReadAllBytes(faceName);
            }
            string fallback = Path.Combine(FontsDir, "arial.ttf");
            return File.Exists(fallback) ? File.ReadAllBytes(fallback) : null;
        }
    }
}
