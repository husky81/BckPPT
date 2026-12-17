using BckPPT.Llm;
using BckPPT.Models;
using BckPPT.Services;

namespace BckPPT.Tests;

/// <summary>녹화한 응답을 순서대로 돌려주는 LLM. 받은 요청도 남겨 검증에 쓴다.</summary>
public sealed class FakeLlmClient(params object[] script) : ILlmClient
{
    // LlmCompletion은 응답으로, Exception은 그 차례에 던진다.
    private readonly Queue<object> _script = new(script);
    public List<LlmRequest> Requests { get; } = new();

    public static LlmCompletion Calls(params (string Name, string Args)[] calls) =>
        new("", calls.Select((c, i) => new LlmToolCall($"call_{Guid.NewGuid():N}"[..12] + i, c.Name, c.Args)).ToList(),
            "tool_calls", new LlmUsage(100, 20));

    public static LlmCompletion Text(string content) => new(content, [], "stop", new LlmUsage(100, 20));

    public Task<LlmCompletion> CompleteAsync(LlmRequest request, CancellationToken cancellationToken = default)
    {
        // 나중에 대화가 바뀌어도 당시 요청을 볼 수 있게 메시지 목록을 복사해 둔다.
        Requests.Add(request with { Messages = request.Messages.ToList() });
        if (_script.Count == 0) throw new InvalidOperationException("대본이 끝났습니다.");
        return _script.Dequeue() switch
        {
            Exception ex => Task.FromException<LlmCompletion>(ex),
            var c => Task.FromResult((LlmCompletion)c)
        };
    }

    public IAsyncEnumerable<LlmStreamEvent> StreamAsync(LlmRequest request, CancellationToken cancellationToken = default) =>
        throw new NotSupportedException();

    public Task TestConnectionAsync(CancellationToken cancellationToken = default) => Task.CompletedTask;
}

public sealed class FakeShape(string name, float left, float top, float width, float height, int charsPerLine, params string[] paragraphs)
{
    private static int _nextId = 100;
    public int Id { get; private init; } = Interlocked.Increment(ref _nextId);
    public string Name { get; set; } = name;
    public bool Is(string address) => Name == address || address == $"@{Id}" || (Group != "" && address == $"{Group}/{Name}");
    public float Left { get; set; } = left;
    public float Top { get; set; } = top;
    public float Width { get; set; } = width;
    public float Height { get; set; } = height;
    public int CharsPerLine { get; } = charsPerLine;
    public List<string> Paragraphs { get; } = paragraphs.ToList();
    public TextFormatInfo Format { get; set; } = new("맑은 고딕", 12f, 0f, false, "#000000");
    /// <summary>속한 그룹 이름(최상위면 빈 값).</summary>
    public string Group { get; set; } = "";
    /// <summary>추가할 때 받은 요청(TextShapeRequest·LineRequest·TableRequest).</summary>
    public object? Spec { get; set; }
    /// <summary>그림이면 원본 기준 자른 비율(그림이 아니면 null).</summary>
    public CropFractions? PictureCrop { get; set; }
    /// <summary>BckPPT가 넣을 때 자리·자르기(태그 흉내).</summary>
    public PlacedState? Placed { get; set; }

    public FakeShape Clone() => new(Name, Left, Top, Width, Height, CharsPerLine, Paragraphs.ToArray())
        { Format = Format, Id = Id, Group = Group, Spec = Spec, PictureCrop = PictureCrop, Placed = Placed };

    /// <summary>글자 수로 자동 줄바꿈을 흉내 낸다. \v는 Shift+Enter, 문단 끝은 Enter.</summary>
    public IReadOnlyList<TextLineInfo> Lines()
    {
        if (Paragraphs.All(p => p.Length == 0)) return [];
        var lines = new List<TextLineInfo>();
        for (int p = 0; p < Paragraphs.Count; p++)
        {
            var segments = Paragraphs[p].Split('\v');
            for (int s = 0; s < segments.Length; s++)
            {
                var chunks = segments[s].Chunk(CharsPerLine).Select(c => new string(c)).DefaultIfEmpty("").ToList();
                for (int c = 0; c < chunks.Count; c++)
                {
                    var type = c < chunks.Count - 1 ? LineBreakType.AutoWrap
                        : s < segments.Length - 1 ? LineBreakType.ShiftEnter
                        : p < Paragraphs.Count - 1 ? LineBreakType.Enter
                        : LineBreakType.None;
                    lines.Add(new TextLineInfo(lines.Count + 1, chunks[c], type, FontSize: Format.Size));
                }
            }
        }
        return lines;
    }
}

/// <summary>메모리 안의 슬라이드로 IPptComService 중 에이전트 도구가 쓰는 부분만 흉내 낸다.</summary>
public sealed class FakePptComService : IPptComService
{
    public List<List<FakeShape>> Slides { get; } = new();
    public List<string> Calls { get; } = new();

    private List<FakeShape> Slide(int index) => Slides[index - 1];

    /// <summary>원본 파일(판정 기준)로 읽힐 상태. 작업 사본과 다른 경로로 읽으면 이 상태를 돌려준다.</summary>
    public string? OriginalPath { get; private set; }
    private List<List<FakeShape>>? _original;

    public void SnapshotOriginal(string path)
    {
        OriginalPath = path;
        _original = Slides.Select(s => s.Select(x => x.Clone()).ToList()).ToList();
    }

    private List<FakeShape> Read(string path, int index) =>
        _original is not null && path == OriginalPath ? _original[index - 1] : Slides[index - 1];
    private FakeShape Shape(int slide, string address) =>
        Slide(slide).FirstOrDefault(s => s.Is(address))
        ?? throw new InvalidOperationException($"{slide}쪽에서 도형 '{address}'를 찾지 못했습니다.");

    public bool IsPowerPointRunning => true;

    public PresentationAnalysis AnalyzePresentation(string presentationPath,
        IProgress<SlideAnalysisProgress>? slideProgress = null, CancellationToken cancellationToken = default) =>
        new(Slides.Select((s, i) => new SlideListItem(i + 1, s.FirstOrDefault()?.Paragraphs.FirstOrDefault() ?? "", s.Count, 0)).ToList(), [], []);

    public int DuplicateSlide(string presentationPath, int sourceSlideIndex, int insertAfterSlideIndex)
    {
        ThrowIfEditing();
        Calls.Add($"duplicate {sourceSlideIndex} after {insertAfterSlideIndex}");
        Slides.Insert(insertAfterSlideIndex, Slide(sourceSlideIndex).Select(s => s.Clone()).ToList());
        return insertAfterSlideIndex + 1;
    }

    public ParagraphEditResult SetParagraphTexts(string presentationPath, IReadOnlyList<ParagraphEdit> edits, bool markRed)
    {
        ThrowIfEditing();
        // 실제 구현과 같은 순서: 교체는 앞에서부터, 삭제·삽입은 큰 인덱스부터(같은 인덱스는 나열 순서).
        var ordered = edits.Where(e => e.Kind == ParagraphEditKind.Replace).OrderBy(e => e.ParagraphIndex)
            .Concat(edits.Where(e => e.Kind != ParagraphEditKind.Replace).OrderByDescending(e => e.ParagraphIndex));
        foreach (var edit in ordered)
        {
            Calls.Add($"{edit.Kind} {edit.SlideIndex}/{edit.ShapeName}/{edit.ParagraphIndex}");
            var paragraphs = Shape(edit.SlideIndex, edit.ShapeName).Paragraphs;
            switch (edit.Kind)
            {
                case ParagraphEditKind.Replace: paragraphs[edit.ParagraphIndex - 1] = edit.NewText; break;
                case ParagraphEditKind.Delete: paragraphs.RemoveAt(edit.ParagraphIndex - 1); break;
                case ParagraphEditKind.Insert: paragraphs.Insert(edit.ParagraphIndex, edit.NewText); break;
            }
        }
        return new ParagraphEditResult([], []);
    }

    public PptSlideInfo? GetShapeInfo(string presentationPath, int slideIndex, string shapeName)
    {
        var shape = Read(presentationPath, slideIndex).FirstOrDefault(s => s.Is(shapeName));
        if (shape is null) return null;
        var lines = shape.Lines();
        float bound = lines.Count * 10f;
        return new PptSlideInfo(slideIndex, shapeName, string.Join("\r", shape.Paragraphs), "", bound, shape.Height,
            lines.Count, bound > shape.Height + 1f, shape.Format.Size);
    }

    public IReadOnlyList<TextLineInfo> GetTextLineBreaks(string presentationPath, int slideIndex, string shapeName) =>
        Read(presentationPath, slideIndex).FirstOrDefault(s => s.Is(shapeName))?.Lines() ?? [];

    public IReadOnlyList<ShapeEntry> ListShapes(string presentationPath, int slideIndex) =>
        Read(presentationPath, slideIndex).Select(s => new ShapeEntry(s.Group == "" ? s.Name : $"{s.Group}/{s.Name}", s.Name, s.Group, s.PictureCrop is null ? 1 : 13, s.Left, s.Top, s.Width, s.Height,
            s.Paragraphs.Any(p => p.Length > 0), string.Join(" ", s.Paragraphs), s.Id,
            Picture: s.PictureCrop is { } c ? FakePicture(s, c) : null)).ToList();

    /// <summary>그림 도형 정보. 원본은 400×300(4:3)으로 보고 지금 배율의 전체 크기를 자른 비율에서 되짚는다.</summary>
    private static PictureInfo FakePicture(FakeShape s, CropFractions c) =>
        new(c, s.Width / (1 - c.Left - c.Right), s.Height / (1 - c.Top - c.Bottom), 400, 300, (s.Spec as PictureRequest)?.ImagePath)
        {
            Placed = s.Placed, Credit = (s.Spec as PictureRequest)?.Credit, License = (s.Spec as PictureRequest)?.License,
        };

    public TextFormatInfo GetTextFormat(string presentationPath, int slideIndex, string address) =>
        Read(presentationPath, slideIndex).First(s => s.Is(address)).Format;

    public int ReplaceTextInShape(string presentationPath, int slideIndex, string address, string find, string replace)
    {
        var paragraphs = Shape(slideIndex, address).Paragraphs;
        int count = paragraphs.Sum(p => (p.Length - p.Replace(find, "").Length) / Math.Max(find.Length, 1));
        for (int i = 0; i < paragraphs.Count; i++) paragraphs[i] = paragraphs[i].Replace(find, replace);
        return count;
    }

    public void RenameShape(string presentationPath, int slideIndex, string address, string newName) => Shape(slideIndex, address).Name = newName;

    public void DeleteShape(string presentationPath, int slideIndex, string address)
    {
        // 그룹 이름이면 그룹 통째로 지운다.
        if (!Slide(slideIndex).Any(s => s.Is(address)) && Slide(slideIndex).Any(s => s.Group == address))
        {
            Slide(slideIndex).RemoveAll(s => s.Group == address);
            return;
        }
        Slide(slideIndex).Remove(Shape(slideIndex, address));
    }

    public IReadOnlyList<string> AddTextShapes(string presentationPath, int slideIndex, IReadOnlyList<TextShapeRequest> requests) =>
        requests.Select(r => AddTextShape(presentationPath, slideIndex, r)).ToList();

    public string AddLine(string presentationPath, int slideIndex, LineRequest request)
    {
        var name = request.Name ?? $"Line {Slide(slideIndex).Count + 1}";
        Slide(slideIndex).Add(new FakeShape(name, Math.Min(request.X1, request.X2), Math.Min(request.Y1, request.Y2),
            Math.Abs(request.X2 - request.X1), Math.Abs(request.Y2 - request.Y1), 100) { Spec = request });
        return name;
    }

    public TableLayout AddTable(string presentationPath, int slideIndex, TableRequest request)
    {
        var name = request.Name ?? $"Table {Slide(slideIndex).Count + 1}";
        int cols = request.Cells.Max(r => r.Count);
        var heights = Enumerable.Range(0, request.Cells.Count)
            .Select(r => request.RowHeights is { } h && r < h.Count ? h[r] : request.RowHeight).ToList();
        var widths = Enumerable.Range(0, cols)
            .Select(c => request.ColumnWidths is { } w && c < w.Count ? w[c] : request.Width / cols).ToList();
        Slide(slideIndex).Add(new FakeShape(name, request.Left, request.Top, widths.Sum(), heights.Sum(), 100,
            request.Cells.Select(r => string.Join("|", r)).ToArray()) { Spec = request });
        var tops = heights.Select((_, i) => request.Top + heights.Take(i).Sum()).ToList();
        var lefts = widths.Select((_, i) => request.Left + widths.Take(i).Sum()).ToList();
        return new TableLayout(name, tops, heights, lefts, widths);
    }

    public string GroupShapes(string presentationPath, int slideIndex, IReadOnlyList<string> addresses, string? name)
    {
        name ??= $"Group {Slide(slideIndex).Count + 1}";
        foreach (var address in addresses) Shape(slideIndex, address).Group = name;
        return name;
    }

    public IReadOnlyList<string> UngroupShape(string presentationPath, int slideIndex, string address)
    {
        var members = Slide(slideIndex).Where(s => s.Group == address).ToList();
        foreach (var s in members) s.Group = "";
        return members.Select(s => s.Name).ToList();
    }

    public int ClearSlide(string presentationPath, int slideIndex, IReadOnlyCollection<string> keep) =>
        Slide(slideIndex).RemoveAll(s => !keep.Any(k => s.Is(k)) && !(s.Group != "" && keep.Contains(s.Group)));

    public void SetShapeGeometry(string presentationPath, int slideIndex, string address, ShapeGeometry geometry)
    {
        var shape = Shape(slideIndex, address);
        shape.Left = geometry.Left ?? shape.Left;
        shape.Top = geometry.Top ?? shape.Top;
        shape.Width = geometry.Width ?? shape.Width;
        shape.Height = geometry.Height ?? shape.Height;
    }

    public string AddTextShape(string presentationPath, int slideIndex, TextShapeRequest request)
    {
        var name = request.Name ?? $"TextBox {Slide(slideIndex).Count + 1}";
        Slide(slideIndex).Add(new FakeShape(name, request.Left, request.Top, request.Width, request.Height, 100, request.Text) { Spec = request });
        return name;
    }

    /// <summary>true면 렌더가 쪽마다 회색 PNG를 만든다(축소판 시험용).</summary>
    public bool RenderPng { get; set; }
    public Task<string?> GetSlideThumbnailAsync(string presentationPath, int slideIndex) =>
        Task.FromResult<string?>(RenderPng ? WritePng(960, 540) : null);

    private static string WritePng(int w, int h)
    {
        var file = Path.Combine(Path.GetTempPath(), $"bckppt-fake-{Guid.NewGuid():N}.png");
        using var bmp = new System.Drawing.Bitmap(w, h);
        using (var g = System.Drawing.Graphics.FromImage(bmp)) g.Clear(System.Drawing.Color.Gray);
        bmp.Save(file, System.Drawing.Imaging.ImageFormat.Png);
        return file;
    }

    /// <summary>쪽 크기 720×405pt로 보고 pt당 픽셀만큼 렌더한다.</summary>
    public Task<RenderedSlide?> RenderSlideAsync(string presentationPath, int slideIndex, float pixelsPerPoint) =>
        Task.FromResult<RenderedSlide?>(new RenderedSlide(WritePng((int)(720 * pixelsPerPoint), (int)(405 * pixelsPerPoint)), 720, 405));

    public Dictionary<int, List<string>> Notes { get; } = new();
    public void SetNotesParagraph(string presentationPath, int slideIndex, string marker, string text)
    {
        ThrowIfEditing();
        var list = Notes.TryGetValue(slideIndex, out var l) ? l : Notes[slideIndex] = new();
        int at = list.FindIndex(p => p.StartsWith(marker, StringComparison.Ordinal));
        if (text.Length == 0) { if (at >= 0) list.RemoveAt(at); }
        else if (at >= 0) list[at] = text;
        else list.Add(text);
    }

    public List<OpenPresentationInfo> Windowless { get; } = new();
    public IReadOnlyList<OpenPresentationInfo> ListWindowlessPresentations() => Windowless;

    public List<string> Orphans { get; } = new();
    public IReadOnlyList<string> CloseOrphanedPresentations(string workDirectory, IEnumerable<string> alsoPaths)
    {
        Calls.Add($"close_orphans {workDirectory}");
        var closed = Orphans.ToList(); Orphans.Clear(); return closed;
    }

    // ── 에이전트 도구가 쓰지 않는 멤버 ──
    public IReadOnlyList<PptPresentation> GetOpenPresentations() => [];
    public MarkdownExportResult ExportMarkdown(string presentationPath, string outputPath, CancellationToken cancellationToken = default) => throw new NotSupportedException();
    public PdfExportRequest? LastPdfRequest;
    public Func<PdfExportRequest, PdfExportResult>? OnExportPdf;
    public PdfExportResult ExportPdf(PdfExportRequest request) { LastPdfRequest = request; return OnExportPdf?.Invoke(request) ?? throw new NotSupportedException(); }
    public FigureExtractRequest? LastFigureRequest;
    public Func<FigureExtractRequest, FigureExtraction>? OnExtractFigure;
    public FigureExtraction ExtractFigure(FigureExtractRequest request, CancellationToken cancellationToken = default)
    {
        LastFigureRequest = request;
        return OnExtractFigure?.Invoke(request) ?? throw new NotSupportedException();
    }
    public Task<AutoFitResult> AutoFitAsync(string presentationPath, IProgress<string>? progress = null) => throw new NotSupportedException();
    public Task FixShapeAsync(string presentationPath, int slideIndex, string shapeName, IProgress<string>? progress = null) => throw new NotSupportedException();
    public Task NavigateToShapeAsync(string presentationPath, int slideIndex, string shapeName) => throw new NotSupportedException();
    public void NavigateToSlide(string presentationPath, int slideIndex) => throw new NotSupportedException();
    public void OpenPptxInPowerPoint(string filePath) => throw new NotSupportedException();

    /// <summary>OpenAndWait가 돌려줄 상태와 받은 호출.</summary>
    public OpenedState OpenState { get; set; } = OpenedState.Editable;
    public bool DownloadMark { get; set; }
    public OpenPresentationResult OpenAndWait(string filePath, bool unblock, TimeSpan timeout, CancellationToken cancellationToken = default)
    {
        Calls.Add($"open {Path.GetFileName(filePath)} unblock={unblock}");
        if (Windowless.FirstOrDefault(w => string.Equals(w.Path, filePath, StringComparison.OrdinalIgnoreCase)) is { } hidden)
        {
            Windowless.Remove(hidden);
            OpenWindows.Add(hidden);
            OpenInWindow = true;
            return new OpenPresentationResult(OpenedState.Editable, false, false, TimeSpan.Zero, hidden.SlideCount);
        }
        bool unblocked = unblock && DownloadMark;
        if (unblock) { DownloadMark = false; ProtectedViews.RemoveAll(v => v.Path == filePath); if (OpenState == OpenedState.ProtectedView) OpenState = OpenedState.Editable; }
        return new OpenPresentationResult(OpenState, DownloadMark || unblocked, unblocked, TimeSpan.FromSeconds(1), Slides.Count);
    }
    public List<ProtectedViewInfo> ProtectedViews { get; } = new();
    public IReadOnlyList<ProtectedViewInfo> ListProtectedViews() => ProtectedViews;

    /// <summary>그림 도형: 넣은 요청을 Spec에 두고 Picture 정보를 붙인다(원본 4:3 가정).</summary>
    public IReadOnlyList<PlacedPicture> PlacePictures(string presentationPath, int slideIndex, IReadOnlyList<PictureRequest> requests,
        string? replaceAddress = null, bool keepReplacedName = false, IReadOnlyCollection<string>? deleteAlso = null)
    {
        ThrowIfEditing();
        var list = Slide(slideIndex);
        int at = list.Count;
        string oldName = "";
        if (replaceAddress is not null)
        {
            var old = Shape(slideIndex, replaceAddress);
            at = list.IndexOf(old);
            oldName = old.Name;
            list.Remove(old);
        }
        foreach (var a in deleteAlso ?? [])
        {
            var x = Shape(slideIndex, a);
            if (list.IndexOf(x) < at) at--;
            list.Remove(x);
        }
        var placed = new List<PlacedPicture>();
        foreach (var r in requests)
        {
            var (box, crop) = PictureFitter.Place(r, 400, 300);
            string name = r.Name ?? (keepReplacedName && requests.Count == 1 && oldName.Length > 0 ? oldName : $"Picture {list.Count + 1}");
            var shape = new FakeShape(name, box.Left, box.Top, box.Width, box.Height, 100) { Spec = r, PictureCrop = crop, Placed = new PlacedState(box, crop) };
            list.Insert(at++, shape);
            Calls.Add($"picture {Path.GetFileName(r.ImagePath)} {box.Left:0.##},{box.Top:0.##} {box.Width:0.##}x{box.Height:0.##}");
            placed.Add(new PlacedPicture(name, name, box.Left, box.Top, box.Width, box.Height, crop, 400, 300));
        }
        return placed;
    }
    public PlacedPicture SetPictureCrop(string presentationPath, int slideIndex, string address, PictureCropRequest request)
    {
        ThrowIfEditing();
        var s = Shape(slideIndex, address);
        var info = FakePicture(s, s.PictureCrop ?? throw new InvalidOperationException("그림이 아닙니다."));
        var (box, crop) = PictureFitter.Recrop(new BoxF(s.Left, s.Top, s.Width, s.Height), info.FullWidth, info.FullHeight, info.Crop, request);
        (s.Left, s.Top, s.Width, s.Height, s.PictureCrop) = (box.Left, box.Top, box.Width, box.Height, crop);
        s.Placed = new PlacedState(box, crop);
        Calls.Add($"crop {s.Name} {crop}");
        return new PlacedPicture(s.Name, s.Name, box.Left, box.Top, box.Width, box.Height, crop);
    }

    public PictureSource GetPictureSource(string presentationPath, int slideIndex, string address)
    {
        var s = Shape(slideIndex, address);
        var info = FakePicture(s, s.PictureCrop ?? throw new InvalidOperationException("그림이 아닙니다."));
        using var bmp = new System.Drawing.Bitmap(400, 300);
        // 잡음 그림: 실제 사진처럼 PNG가 커서 줄이기(compress_pictures) 시험이 된다.
        var random = new Random(7);
        for (int y = 0; y < 300; y++)
            for (int x = 0; x < 400; x++)
                bmp.SetPixel(x, y, System.Drawing.Color.FromArgb(random.Next(256), random.Next(256), random.Next(256)));
        using var ms = new MemoryStream();
        bmp.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
        return new PictureSource(ms.ToArray(), "원본 파일", info.SourcePath, info, new BoxF(s.Left, s.Top, s.Width, s.Height));
    }

    public IDisposable KeepOpen(string presentationPath, bool readOnly) => new MemoryStream();

    /// <summary>대상 문서가 PowerPoint 창에 열려 있는 것으로 볼지.</summary>
    public bool OpenInWindow { get; set; }
    /// <summary>true면 쓰기 도구가 사용자 조작으로 멈춘다.</summary>
    public bool UserIsEditing { get; set; }
    public bool IsOpenInWindow(string presentationPath) => OpenInWindow;
    public IDisposable WatchUserActivity(string presentationPath)
    {
        Calls.Add($"watch {Path.GetFileName(presentationPath)}");
        return new MemoryStream();
    }
    private void ThrowIfEditing() { if (UserIsEditing) throw new PptUserInterventionException(); }
    public void ClearSelection(string presentationPath) { Calls.Add("clear_selection"); UserIsEditing = false; }
    public ActivePresentationInfo? Active { get; set; }
    public ActivePresentationInfo? GetActivePresentation() => Active;
    public void GoToSlide(string presentationPath, int slideIndex) => Calls.Add($"goto {slideIndex}");
    public List<OpenPresentationInfo> OpenWindows { get; } = new();
    public IReadOnlyList<OpenPresentationInfo> ListOpenWindows() => OpenWindows;
    public void ActivatePresentation(string presentationPath) => Calls.Add($"activate {Path.GetFileName(presentationPath)}");
    public IReadOnlyList<PptFontInfo> ListSlideFonts(string presentationPath, int slideIndex) =>
        Slide(slideIndex).Select(s => new PptFontInfo(slideIndex, s.Name, s.Paragraphs.FirstOrDefault() ?? "",
            s.Format.FontName, s.Format.Size, s.Format.Bold, true)).ToList();
    public IReadOnlyList<(int Index, string Title)> ListSlides(string presentationPath) =>
        OtherFiles.GetValueOrDefault(presentationPath, Slides).Select((s, i) => (i + 1, s.FirstOrDefault()?.Paragraphs.FirstOrDefault() ?? "")).ToList();
    public int ReplaceText(string presentationPath, string find, string replace, IReadOnlyList<(int slideIndex, string shapeName)>? targets = null) => throw new NotSupportedException();
    public int NormalizeFonts(string presentationPath) => throw new NotSupportedException();
    public void ReplaceImage(string presentationPath, int slideIndex, float targetLeft, float targetTop, string newImagePath) => throw new NotSupportedException();
    public void SetShapeText(string presentationPath, int slideIndex, string shapeName, string newText) => throw new NotSupportedException();
    public int ImportSlide(string sourcePath, int sourceSlideIndex, string targetPath, int insertAfterSlideIndex) => throw new NotSupportedException();

    /// <summary>import_slides가 읽을 다른 파일의 쪽(경로 → 쪽 목록).</summary>
    public Dictionary<string, List<List<FakeShape>>> OtherFiles { get; } = new(StringComparer.OrdinalIgnoreCase);
    public (int First, int Count) ImportSlides(string sourcePath, int fromSlide, int toSlide, string targetPath, int insertAfterSlideIndex)
    {
        ThrowIfEditing();
        Calls.Add($"import {Path.GetFileName(sourcePath)} {fromSlide}-{toSlide} after {insertAfterSlideIndex}");
        var pages = OtherFiles[sourcePath].Skip(fromSlide - 1).Take(toSlide - fromSlide + 1).Select(p => p.Select(x => x.Clone()).ToList()).ToList();
        Slides.InsertRange(insertAfterSlideIndex, pages);
        return (insertAfterSlideIndex + 1, pages.Count);
    }
    public IReadOnlyList<(int Index, string Title)> DeleteSlides(string presentationPath, IReadOnlyCollection<int> slideIndexes)
    {
        ThrowIfEditing();
        var deleted = slideIndexes.Distinct().Order().Select(i => (i, Slides[i - 1].FirstOrDefault()?.Paragraphs.FirstOrDefault() ?? "")).ToList();
        foreach (var (i, _) in deleted.AsEnumerable().Reverse()) Slides.RemoveAt(i - 1);
        Calls.Add($"delete {string.Join(",", deleted.Select(d => d.i))}");
        return deleted;
    }
    public void MoveSlide(string presentationPath, int slideIndex, int newIndex)
    {
        ThrowIfEditing();
        var slide = Slides[slideIndex - 1];
        Slides.RemoveAt(slideIndex - 1);
        Slides.Insert(newIndex - 1, slide);
    }
    /// <summary>표 칸 글. 표 도형의 문단 하나가 한 행이고 칸은 '|'로 나눈다(AddTable과 같은 규약).</summary>
    public string DescribeState() => $"fake {Slides.Count}쪽";
    public IReadOnlyList<IReadOnlyList<string>> ReadTable(string presentationPath, int slideIndex, string address) =>
        Shape(slideIndex, address).Paragraphs.Select(r => (IReadOnlyList<string>)r.Split('|')).ToList();
    public IReadOnlyList<(int SlideIndex, string ShapeName, string OldText, string NewText)> ApplyRules(string presentationPath, IReadOnlyList<ReplaceRule> rules) => throw new NotSupportedException();
    public void RestoreParagraphColors(string presentationPath, IReadOnlyList<ParagraphColorSnapshot> snapshots) => throw new NotSupportedException();
    public SlideLayout GetSlideLayout(string presentationPath, int slideIndex) => throw new NotSupportedException();
    public IReadOnlyList<RecentPptxFile> GetRecentFiles() => [];
    public int SetTextColor(string presentationPath, int slideIndex, string address, string find, string color) => throw new NotSupportedException();
    public void SetTextFormat(string presentationPath, int slideIndex, string address, TextFormatPatch patch) => throw new NotSupportedException();
}
