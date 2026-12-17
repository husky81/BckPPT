using System.IO;
using BckPPT.Models;
using BckPPT.PowerPoint;
using BckPPT.Services;

namespace BckPPT.Application;

/// <summary>내보내는 동안 사용자에게 묻는 것. 시험에서는 창 대신 답을 넣는다.</summary>
public interface IFigureBundleDialogs
{
    /// <summary>저장할 자리. 그만두면 null.</summary>
    string? AskPath(string title, string folder, string fileName);
    bool Confirm(string message);
    void Tell(string message);
}

/// <param name="Path">만든 묶음. 만들지 않았으면 null.</param>
public sealed record FigureBundleOutcome(string Message, string? Path = null);

/// <summary>
/// 「이 쪽을 셀독스 그림으로 내보내기」: 보고 있는 쪽을 묶음 파일 하나로 만든다(export_figure와 같은 일을 사람이 직접).
/// 어느 쪽인지는 누른 순간에 정한다. 저장할 곳을 고르는 사이 다른 쪽으로 넘겨도 바뀌지 않고, 쪽의 순서가 바뀌었으면 멈춘다.
/// </summary>
public sealed class FigureBundleExport(IPptComService ppt, IFigureBundleDialogs dialogs, Func<string, bool>? isFontAvailable = null)
{
    private const string NothingMade = "파일은 만들지 않았습니다.";

    /// <summary>저장할 곳까지 정해져 만들기 시작할 때.</summary>
    public Action<int>? Started { get; init; }

    /// <param name="pinnedPath">고정한 문서. 있으면 보고 있는 문서가 그것일 때만 내보낸다.</param>
    /// <param name="lastFolder">지난번에 고른 폴더.</param>
    /// <returns>알릴 것이 없으면(저장할 곳을 고르다 그만둠) null.</returns>
    public async Task<FigureBundleOutcome?> RunAsync(string? pinnedPath, string? lastFolder, CancellationToken ct = default)
    {
        var active = await Task.Run(ppt.GetActivePresentation, CancellationToken.None);
        if (active is not { CurrentSlide: int slide })
            return new("PowerPoint에서 보고 있는 쪽을 알 수 없습니다. 내보낼 쪽을 화면에 띄운 뒤 다시 눌러 주세요.");
        if (pinnedPath is not null && !string.Equals(pinnedPath, active.Path, StringComparison.OrdinalIgnoreCase))
            return new("PowerPoint에서 고정한 문서가 아닌 다른 문서를 보고 있어 내보내지 않았습니다. 고정한 문서의 쪽을 띄우거나 고정을 푼 뒤 다시 눌러 주세요.");

        string suggested = $"{Path.GetFileNameWithoutExtension(active.Name)}_p{slide}{FigureExporter.BundleExtension}";
        if (AskTarget($"{slide}쪽을 셀독스 그림으로 내보내기", StartFolder(lastFolder, active.Path), suggested) is not { } target) return null;

        Started?.Invoke(slide);
        string fileName = Path.GetFileName(target);
        var options = new FigureExportOptions(active.Path, [slide], Path.GetDirectoryName(target)!, fileName[..^FigureExporter.BundleExtension.Length],
            Overwrite: File.Exists(target), Output: FigureOutput.BundleOnly, SlideId: active.CurrentSlideId);
        while (true)
        {
            try
            {
                var made = await Task.Run(() => new FigureExporter(ppt, isFontAvailable).Export(options, ct), CancellationToken.None);
                return new(Describe(active.Name, slide, fileName, made), target);
            }
            catch (FigureRefusedException ex)
            {
                if (!dialogs.Confirm(Describe(slide, ex))) return new($"{slide}쪽을 내보내지 않았습니다. {NothingMade}");
                options = options with
                {
                    AllowMissingFonts = options.AllowMissingFonts || ex.MissingFonts.Count > 0,
                    AllowRenderDiff = options.AllowRenderDiff || ex.Differences.Count > 0,
                };
            }
            catch (OperationCanceledException) { return new($"내보내기를 멈췄습니다. {NothingMade}"); }
            catch (PptComTimeoutException ex) { return new($"{ex.Message} {NothingMade}"); }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                return new($"PowerPoint가 쪽을 떼어 내지 못했습니다: {ex.GetBaseException().Message} {NothingMade}\n" +
                           "PowerPoint에 대화상자가 떠 있거나 글을 고치는 중이면 마친 뒤 다시 눌러 주세요.");
            }
            catch (Exception ex) { return new($"내보내지 못했습니다: {ex.GetBaseException().Message} {NothingMade}"); }
        }
    }

    private string? AskTarget(string title, string folder, string fileName)
    {
        while (true)
        {
            if (dialogs.AskPath(title, folder, fileName) is not { } picked) return null;
            string target = WithBundleExtension(picked);
            (folder, fileName) = (Path.GetDirectoryName(target)!, Path.GetFileName(target));
            if (fileName.Length == FigureExporter.BundleExtension.Length) dialogs.Tell("파일 이름을 적어 주세요.");
            else if (Directory.Exists(target)) dialogs.Tell($"같은 이름의 폴더가 있습니다: {fileName}\n다른 이름으로 저장해 주세요.");
            else if (WriteProblem(folder) is { } problem) dialogs.Tell($"이 폴더에는 저장할 수 없습니다: {folder}\n{problem}\n다른 폴더를 골라 주세요.");
            else if (!File.Exists(target) || dialogs.Confirm($"같은 이름의 파일이 있습니다: {fileName}\n새로 만든 것으로 바꿀까요?")) return target;
        }
    }

    private static string WithBundleExtension(string path)
    {
        foreach (var ending in new[] { FigureExporter.BundleExtension, ".figure", ".zip" })
            if (path.EndsWith(ending, StringComparison.OrdinalIgnoreCase)) { path = path[..^ending.Length]; break; }
        return path.TrimEnd('.', ' ') + FigureExporter.BundleExtension;
    }

    private static string StartFolder(string? lastFolder, string documentPath)
    {
        if (Directory.Exists(lastFolder)) return lastFolder;
        string? beside = Path.IsPathFullyQualified(documentPath) ? Path.GetDirectoryName(documentPath) : null;   // 새 문서나 OneDrive 주소면 폴더가 없다
        return Directory.Exists(beside) ? beside : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
    }

    /// <summary>쪽을 떼어 내는 데 몇 초 걸리므로 쓸 수 없는 폴더는 먼저 알아낸다.</summary>
    private static string? WriteProblem(string folder)
    {
        try
        {
            using var probe = new FileStream(Path.Combine(folder, $".bckppt-{Guid.NewGuid():N}.tmp"), FileMode.CreateNew, FileAccess.Write,
                FileShare.None, 1, FileOptions.DeleteOnClose);
            return null;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return ex is UnauthorizedAccessException ? "쓰기 권한이 없습니다." : ex.Message; }
    }

    private static string Describe(int slide, FigureRefusedException refused)
    {
        var lines = new List<string>();
        if (refused.MissingFonts.Count > 0)
            lines.Add($"이 PC에 없는 글꼴이 있어 다른 글꼴로 그려집니다: {string.Join(", ", refused.MissingFonts.Select(f => $"{f.FontName}({f.Where})"))}");
        foreach (var d in refused.Differences)
            lines.Add($"떼어 낸 쪽의 모양이 원래 {slide}쪽과 다릅니다: 왼쪽 {d.Left}·위 {d.Top}에서 {d.Width}×{d.Height}pt 안.");
        return string.Join("\n\n", lines) + "\n\n그래도 내보낼까요?";
    }

    private static string Describe(string document, int slide, string fileName, FigureExportResult made)
    {
        var lines = new List<string>
        {
            $"{document} {slide}쪽을 셀독스 그림으로 내보냈습니다: {fileName}",
            "셀독스 그림 메뉴의 「PPT 원본으로 교체…」에서 이 파일을 고르세요.",
        };
        if (made.Extraction.HadUnsavedChanges) lines.Add("저장하지 않은 고침까지 담았습니다. 원래 문서는 저장하지 않았습니다.");
        if (made.MissingFonts.Count > 0) lines.Add($"없는 글꼴이 다른 글꼴로 그려졌습니다: {string.Join(", ", made.MissingFonts.Select(f => f.FontName))}");
        if (made.Differences.Any(d => d is not null)) lines.Add("원래 쪽과 모양이 다른 곳이 있습니다.");
        lines.AddRange(made.Extraction.Notes);
        if (made.Leftovers.Any(l => l.Kind == "animation"))
            lines.Add("애니메이션이 있는 쪽이라 차례로 나타나는 개체가 그림 한 장에 겹쳐 그려질 수 있습니다. 결과 그림을 확인하세요.");
        if (made.Leftovers.Count > 0)
        {
            lines.Add("");
            lines.Add("파일에 남아 있는 정보 — 남에게 주기 전에 확인하세요.");
            lines.AddRange(made.Leftovers.Select(l => $"· {l.Name}: {l.Detail}"));
        }
        return string.Join("\n", lines);
    }
}
