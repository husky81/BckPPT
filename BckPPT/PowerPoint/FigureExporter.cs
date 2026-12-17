using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Cryptography;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using BckPPT.Models;
using BckPPT.Services;

namespace BckPPT.PowerPoint;

/// <summary>떼어 낸 결과가 원래 쪽과 달라 멈췄다. 파일은 남기지 않았다.</summary>
public sealed class FigureRefusedException(string message, IReadOnlyList<FigureFontUse> missingFonts, IReadOnlyList<RenderDifference> differences)
    : Exception(message)
{
    public IReadOnlyList<FigureFontUse> MissingFonts { get; } = missingFonts;
    public IReadOnlyList<RenderDifference> Differences { get; } = differences;
}

/// <summary>
/// 한 쪽을 PPTX·PNG·PDF·json 한 벌로 떼어 낸다. 임시 폴더에서 다 만들어 확인한 뒤 한꺼번에 옮기므로,
/// 멈추거나 실패하면 내보낼 폴더에는 아무것도 남지 않는다.
/// </summary>
public sealed class FigureExporter(IPptComService ppt, Func<string, bool>? isFontAvailable = null)
{
    public const int MinLongEdge = 200, MaxLongEdge = 8000;   // 더 크면 PowerPoint가 거절한다

    /// <summary>네 파일을 담은 묶음의 확장자. 셀독스가 이 파일 하나만 골라도 받는다.</summary>
    public const string BundleExtension = ".figure.zip";

    private const string WorkPrefix = "bckppt-figure-";
    private static readonly TimeSpan StaleAfter = TimeSpan.FromDays(1);
    private static readonly JsonSerializerOptions JsonFormat = new() { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
    private readonly Func<string, bool> _isFontAvailable = isFontAvailable ?? FontAvailability.IsAvailable;

    public FigureExportResult Export(FigureExportOptions options, CancellationToken cancellationToken = default)
    {
        if (options.Slides.Count != 1) throw new ArgumentException("한 번에 한 쪽만 떼어 낼 수 있습니다.");
        if (options.LongEdgePx is < MinLongEdge or > MaxLongEdge)
            throw new ArgumentException($"long_edge_px는 {MinLongEdge}~{MaxLongEdge}이어야 합니다.");
        string name = ValidName(options.Name);
        string directory = Path.GetFullPath(options.OutputDirectory);
        string Target(string extension) => Path.Combine(directory, name + extension);
        string pptx = Target(".pptx"), png = Target(".png"), pdf = Target(".pdf"), json = Target(".json"), bundle = Target(BundleExtension);
        bool keepFiles = options.Output != FigureOutput.BundleOnly, keepBundle = options.Output != FigureOutput.Files;
        string[] targets = [.. keepFiles ? new[] { pptx, png, pdf, json } : [], .. keepBundle ? new[] { bundle } : []];

        // overwrite여도 원래 문서는 덮어쓰지 않는다.
        if (targets.Contains(options.PresentationPath, StringComparer.OrdinalIgnoreCase))
            throw new ArgumentException($"원래 문서와 같은 자리입니다: {options.PresentationPath}. name이나 output_dir을 바꾸세요.");
        var existing = targets.Where(File.Exists).ToList();
        if (existing.Count > 0 && !options.Overwrite)
            throw new IOException($"같은 이름의 파일이 이미 있습니다: {string.Join(", ", existing.Select(Path.GetFileName))} ({directory}). " +
                                  "덮어쓰려면 overwrite=true, 아니면 name을 바꾸세요.");

        var watch = Stopwatch.StartNew();
        SweepStaleWork(Path.GetTempPath(), DateTime.UtcNow - StaleAfter);
        string work = Directory.CreateTempSubdirectory(WorkPrefix).FullName;
        using var stop = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        try
        {
            var made = ppt.ExtractFigure(new FigureExtractRequest(options.PresentationPath, options.Slides, work, options.LongEdgePx, targets, SlideId: options.SlideId), stop.Token);

            var embedded = FigurePackage.ReadEmbeddedFonts(made.PptxPath).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var missing = made.Fonts.Concat(FigurePackage.ReadChartFonts(made.PptxPath))
                .DistinctBy(f => f.FontName, StringComparer.OrdinalIgnoreCase)
                .Where(f => !embedded.Contains(f.FontName) && !_isFontAvailable(f.FontName)).ToList();
            var differences = made.Pages.Select(p => RenderComparer.Compare(p.SourcePng, p.FigurePng, made.SlideWidth, made.SlideHeight)).ToList();
            Refuse(options, made, missing, differences);

            IReadOnlyList<FigureLeftover> leftovers = [.. made.SlideLinks, .. FigurePackage.ReadLeftovers(made.PptxPath)];
            Size size;
            using (var image = Image.FromFile(made.Pages[0].FigurePng)) size = image.Size;
            string manifest = Path.Combine(work, "manifest.json");
            File.WriteAllText(manifest, Manifest(options.PresentationPath, name, made, missing, differences, leftovers, size).ToJsonString(JsonFormat));

            stop.Token.ThrowIfCancellationRequested();
            var files = new List<(string Source, string Target)> { (made.PptxPath, pptx), (made.Pages[0].FigurePng, png), (made.PdfPath, pdf), (manifest, json) };
            if (keepBundle)
            {
                string packed = Path.Combine(work, "bundle.zip");
                WriteBundle(packed, files);
                if (!keepFiles) files.Clear();
                files.Add((packed, bundle));
                stop.Token.ThrowIfCancellationRequested();
            }
            FilePublisher.Publish(files, options.Overwrite);
            return new(keepFiles ? pptx : null, keepFiles ? png : null, keepFiles ? pdf : null, keepFiles ? json : null,
                size.Width, size.Height, made, missing, differences, leftovers, watch.Elapsed)
            {
                BundlePath = keepBundle ? bundle : null,
                OldBundlePath = !keepBundle && File.Exists(bundle) ? bundle : null,
            };
        }
        catch (PptComTimeoutException)
        {
            stop.Cancel();   // PowerPoint 쪽 작업은 아직 돌고 있다. 다음 단계에서 멈추고 임시 폴더를 지운다.
            throw;
        }
        finally { DeleteWork(work); }
    }

    /// <summary>
    /// 전에 못 지운 작업 폴더를 지운다. PowerPoint가 사본을 놓지 않았거나 BckPPT가 도중에 꺼지면 문서 사본이 임시 폴더에 남는다.
    /// 다른 BckPPT가 지금 쓰는 폴더를 건드리지 않게 오래된 것만 지운다.
    /// </summary>
    public static void SweepStaleWork(string root, DateTime olderThanUtc)
    {
        try
        {
            foreach (var directory in Directory.GetDirectories(root, WorkPrefix + "*"))
                if (Directory.GetLastWriteTimeUtc(directory) < olderThanUtc) DeleteWork(directory);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
    }

    internal static void DeleteWork(string work)
    {
        try { if (Directory.Exists(work)) Directory.Delete(work, recursive: true); }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            PptDiagnosticLog.Event("figure-work-left", new { work, error = ex.Message });
        }
    }

    private static void Refuse(FigureExportOptions options, FigureExtraction made, IReadOnlyList<FigureFontUse> missing, IReadOnlyList<RenderDifference?> differences)
    {
        var reasons = new List<string>();
        if (missing.Count > 0 && !options.AllowMissingFonts)
            reasons.Add($"이 PC에 없는 글꼴이 있어 다른 글꼴로 그려집니다: {string.Join(", ", missing.Select(f => $"{f.FontName}({f.Where})"))}. " +
                        "글꼴을 설치한 PC에서 하거나, 사용자가 괜찮다고 하면 allow_missing_fonts=true로 다시 부르세요.");
        for (int i = 0; i < differences.Count; i++)
        {
            if (differences[i] is not { } d || options.AllowRenderDiff) continue;
            string cause = FigurePackage.HasSlideNumber(made.PptxPath)
                ? " 쪽 번호 자리표시자가 있습니다 — 번호가 원래와 다르게 찍혔을 수 있습니다." : "";
            reasons.Add($"떼어 낸 쪽의 모양이 원래 {made.Pages[i].OriginSlide}쪽과 다릅니다: 왼쪽 {d.Left}·위 {d.Top}에서 {d.Width}×{d.Height}pt 안, " +
                        $"픽셀 {d.DifferentPixels:N0}개({d.Ratio:P3}).{cause} 사용자가 괜찮다고 하면 allow_render_diff=true로 다시 부르세요.");
        }
        if (reasons.Count > 0)
            throw new FigureRefusedException(string.Join("\n", reasons), options.AllowMissingFonts ? [] : missing,
                options.AllowRenderDiff ? [] : differences.OfType<RenderDifference>().ToList());
    }

    /// <summary>
    /// 한 벌의 기록. kind부터 origin까지는 셀독스 figure_source와 이름이 같아 그대로 옮겨 담는다
    /// (cellbox-editor docs/plan-ppt-source-figure.md §3.1 — 바꿀 때 함께 맞춘다).
    /// 쪽마다 다른 것은 slides 배열에 둔다. 쪽 범위를 받게 되면 항목만 늘고, 한 쪽일 때의 값인 png_sha256·origin.slide만 빠진다.
    /// 파일과 함께 남에게 갈 수 있으므로 경로와 문서 속성 값은 적지 않는다.
    /// </summary>
    private static JsonObject Manifest(string source, string name, FigureExtraction made, IReadOnlyList<FigureFontUse> missing,
        IReadOnlyList<RenderDifference?> differences, IReadOnlyList<FigureLeftover> leftovers, Size png)
    {
        var slides = new JsonArray();
        for (int i = 0; i < made.Pages.Count; i++)
        {
            var image = FileEntry(made.Pages[i].FigurePng, name + ".png");
            image["width"] = png.Width;
            image["height"] = png.Height;
            slides.Add(new JsonObject
            {
                ["slide"] = i + 1,
                ["origin_slide"] = made.Pages[i].OriginSlide,
                ["png"] = image,
                ["render_diff"] = differences[i] is { } d
                    ? new JsonObject
                    {
                        ["different_pixels"] = d.DifferentPixels,
                        ["ratio"] = Math.Round(d.Ratio, 6),
                        ["box_pt"] = new JsonObject { ["left"] = d.Left, ["top"] = d.Top, ["width"] = d.Width, ["height"] = d.Height },
                    }
                    : null,
            });
        }
        return new JsonObject
        {
            ["kind"] = "pptx-figure",
            ["v"] = 1,
            ["pptx_sha256"] = Sha256(made.PptxPath),
            ["pdf_sha256"] = Sha256(made.PdfPath),
            ["png_sha256"] = slides[0]!["png"]!["sha256"]!.GetValue<string>(),
            ["slide_size_pt"] = new JsonArray(Math.Round(made.SlideWidth, 2), Math.Round(made.SlideHeight, 2)),
            ["fonts_missing"] = new JsonArray(missing.Select(f => (JsonNode)f.FontName).ToArray()),
            ["fonts_removed"] = new JsonArray(made.RemovedFonts.Select(f => (JsonNode)f).ToArray()),
            ["renderer"] = $"powerpoint/{made.PowerPointVersion} bckppt/{ProductVersion()}",
            ["rendered_at"] = DateTimeOffset.Now.ToString("yyyy-MM-ddTHH:mm:sszzz", CultureInfo.InvariantCulture),
            ["origin"] = new JsonObject
            {
                ["file_name"] = made.SourceName,
                ["slide"] = made.Pages[0].OriginSlide,
                ["sha256"] = File.Exists(source) ? Sha256(source) : null,
                ["slide_count"] = made.SourceSlideCount,
                // true면 sha256은 디스크에 저장된 판의 것이고, 떼어 낸 쪽에는 그 뒤의 고침이 들어 있을 수 있다.
                ["unsaved_changes"] = made.HadUnsavedChanges,
            },
            ["slides"] = slides,
            ["leftovers"] = new JsonArray(leftovers.Select(l => (JsonNode)new JsonObject
            {
                ["kind"] = l.Kind, ["slide"] = l.Slide, ["name"] = l.Name, ["detail"] = l.ManifestDetail,
            }).ToArray()),
        };
    }

    /// <summary>
    /// 네 파일을 바이트 그대로 맨 위에 담는다. 셀독스는 파일이 넷이 아니거나 폴더가 있으면 거절하므로 다른 것을 넣지 않는다.
    /// 이미 압축된 형식이라 다시 압축하지 않는다.
    /// </summary>
    private static void WriteBundle(string path, IReadOnlyList<(string Source, string Target)> files)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        foreach (var (source, target) in files)
        {
            using var from = OpenShared(source);
            using var to = zip.CreateEntry(Path.GetFileName(target), CompressionLevel.NoCompression).Open();
            from.CopyTo(to);
        }
    }

    private static JsonObject FileEntry(string path, string publishedName) => new()
    {
        ["file"] = publishedName, ["sha256"] = Sha256(path), ["bytes"] = new FileInfo(path).Length,
    };

    private static string Sha256(string path)
    {
        using var stream = OpenShared(path);
        return Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
    }

    /// <summary>PowerPoint가 연 파일도 읽기는 된다.</summary>
    private static FileStream OpenShared(string path) =>
        new(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);

    private static string ProductVersion() =>
        typeof(FigureExporter).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "0.0.0";

    private static string ValidName(string name)
    {
        name = name.Trim();
        if (name.Length == 0 || name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || name.EndsWith('.'))
            throw new ArgumentException($"name은 폴더·확장자 없는 파일 이름이어야 합니다: '{name}'");
        return name;
    }
}
