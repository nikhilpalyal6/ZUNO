using SmartShift.Core.Actions;
using SmartShift.Core.Classification;
using SmartShift.Core.IO;
using SmartShift.Processing.Pdf.Office;

namespace SmartShift.Processing.Pdf;

public sealed class PdfDocxProcessor : IFileProcessor
{
    private readonly IOutputPathAllocator _allocator;
    private readonly FileClassifier _classifier;

    public PdfDocxProcessor(IOutputPathAllocator allocator, FileClassifier classifier)
    {
        _allocator = allocator;
        _classifier = classifier;
    }

    public string ActionId => ActionIds.ConvertPdfToDocx;

    public bool IsAvailable => true;

    public async Task<ProcessingResult> ProcessAsync(
        ProcessingRequest request,
        IProgress<ProcessingProgress>? progress,
        CancellationToken cancellationToken)
    {
        if (cancellationToken.IsCancellationRequested)
        {
            return ProcessingResult.Cancelled();
        }

        try
        {
            return await Task.Run(() => Process(request, progress, cancellationToken), cancellationToken)
                .ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            return ProcessingResult.Cancelled();
        }
        catch (Exception ex)
        {
            return ProcessingResult.Fail(ex.Message, [ex.Message]);
        }
    }

    private ProcessingResult Process(
        ProcessingRequest request,
        IProgress<ProcessingProgress>? progress,
        CancellationToken cancellationToken)
    {
        if (request.Input.Format != DetectedFormat.Pdf || !request.Input.IsSupportedCategory)
        {
            throw new InvalidOperationException("Only recognized PDF files can be converted to Word (DOCX).");
        }

        if (!File.Exists(request.Input.Path))
        {
            throw new FileNotFoundException("The original PDF file is no longer available.", request.Input.Path);
        }

        var validationErrors = ActionOptionValidator.Validate(request.ActionId, request.Options.Values);
        if (validationErrors.Count > 0)
        {
            throw new InvalidOperationException(string.Join(" ", validationErrors));
        }

        request.Options.Values.TryGetValue("pageRange", out var pageRange);
        bool preferLocalWord = !request.Options.Values.TryGetValue("preferWord", out var pw)
            || (!string.Equals(pw, "false", StringComparison.OrdinalIgnoreCase) && !string.Equals(pw, "0", StringComparison.OrdinalIgnoreCase));

        var originalHash = FileHasher.Sha256Hex(request.Input.Path);
        var inputLength = new FileInfo(request.Input.Path).Length;
        if (inputLength == 0)
        {
            throw new InvalidOperationException("The source PDF file is empty (0 bytes).");
        }

        _allocator.EnsureRoot();
        if (!string.Equals(
            Path.GetFullPath(_allocator.RootDirectory),
            Path.GetFullPath(request.OutputDirectory),
            StringComparison.OrdinalIgnoreCase))
        {
            return ProcessingResult.Fail("The output directory does not match the SmartShift output policy.");
        }

        var result = PdfToDocxConverter.ConvertToDocx(
            request.Input.Path,
            _allocator,
            pageRange,
            progress,
            cancellationToken,
            preferLocalWord);

        // Strict source immutability verification
        var afterHash = FileHasher.Sha256Hex(request.Input.Path);
        if (!string.Equals(originalHash, afterHash, StringComparison.Ordinal))
        {
            try { File.Delete(result.OutputPath); } catch { }
            return ProcessingResult.Fail("The original file changed during processing. The operation was aborted.");
        }

        long outputBytes = new FileInfo(result.OutputPath).Length;

        var qr = result.QualityReport;
        var details = new Dictionary<string, string>
        {
            ["actionId"] = ActionIds.ConvertPdfToDocx,
            ["outputPath"] = result.OutputPath,
            ["originalBytes"] = inputLength.ToString(),
            ["originalSize"] = FileSizeFormatter.Format(inputLength),
            ["outputBytes"] = outputBytes.ToString(),
            ["outputSize"] = FileSizeFormatter.Format(outputBytes),
            ["outputFormat"] = "DOCX",
            ["extractedChars"] = result.TotalCharactersExtracted.ToString(),
            ["totalPages"] = result.TotalPagesInDoc.ToString(),
            ["pagesConverted"] = result.PagesConvertedCount.ToString(),
            ["isScanned"] = result.IsScannedOrImageOnly ? "true" : "false",
            ["tablesReconstructed"] = (qr?.TablesReconstructedCount ?? 0).ToString(),
            ["headingsDetected"] = (qr?.HeadingsDetectedCount ?? 0).ToString(),
            ["imagesPreserved"] = (qr?.ImagesPreservedCount ?? 0).ToString(),
            ["qualityStatus"] = (qr?.Status ?? (result.IsScannedOrImageOnly ? PdfConversionStatus.SuccessfulWithLimitations : PdfConversionStatus.Successful)).ToString(),
            ["warnings"] = string.Join("; ", qr?.Warnings ?? []),
            ["summaryNote"] = result.SummaryNote,
            ["originalUnchanged"] = "true"
        };

        string statusMsg = $"Completed. {result.SummaryNote} Original file was not modified.";
        return ProcessingResult.Success(statusMsg, result.OutputPath, details);
    }
}
