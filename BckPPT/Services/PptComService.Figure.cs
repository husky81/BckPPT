using System.IO;
using System.Runtime.InteropServices;
using BckPPT.Models;
using BckPPT.PowerPoint;

namespace BckPPT.Services;

// 한 쪽을 1쪽 PPTX·PNG·PDF로 떼어 내기(export_figure). 원래 문서에는 SaveCopyAs와 쪽 렌더(Slide.Export), 값 읽기만 부른다.
// 고치는 것은 모두 임시 폴더의 사본이다. 저장 표시가 그래도 바뀌는지는 단계마다 보고 알린다(WatchSaved).
public partial class PptComService
{
    private const int PpSaveAsOpenXmlPresentation = 24;

    public FigureExtraction ExtractFigure(FigureExtractRequest request, CancellationToken cancellationToken = default)
        => ExtractFigureWith(TryGetActiveInstance, () =>
        {
            var type = Type.GetTypeFromProgID("PowerPoint.Application")
                ?? throw new InvalidOperationException("PowerPoint가 설치되어 있지 않습니다.");
            return Activator.CreateInstance(type)!;   // 보이지 않게 띄우고 끝에 끈다(ExportPdf와 같다)
        }, request, cancellationToken);

    private static FigureExtraction ExtractFigureWith(Func<object?> findRunning, Func<object> start, FigureExtractRequest request, CancellationToken cancellationToken)
        => RunOnStaLong(() =>
        {
            try
            {
                cancellationToken.ThrowIfCancellationRequested();
                return OnThreadThatCanEnd(findRunning() is null, () => ExtractFigureOnSta(findRunning, start, request, cancellationToken));
            }
            finally
            {
                // 시간 초과로 부른 쪽이 이미 돌아갔으면 여기서 치운다.
                if (cancellationToken.IsCancellationRequested) FigureExporter.DeleteWork(request.WorkDirectory);
            }
        }, request.Timeout ?? DefaultPdfTimeout, nameof(ExtractFigure));

    private static FigureExtraction ExtractFigureOnSta(Func<object?> findRunning, Func<object> start, FigureExtractRequest request, CancellationToken ct)
    {
        dynamic? app = findRunning();
        bool started = app is null;
        if (app is null)
        {
            app = start();
            PptDiagnosticLog.Event("figure-started-powerpoint", new { request.PresentationPath });
        }
        try
        {
            FigureExtraction result = ExtractFigureCore(app, request, ct);
            if (!started) return result;
            started = false;
            (bool Quit, string? Note) quit = QuitStartedPowerPoint(app);
            return quit.Note is { } note ? result with { Notes = [.. result.Notes, note] } : result;
        }
        finally { if (started) { try { QuitStartedPowerPoint(app); } catch { } } }
    }

    private static FigureExtraction ExtractFigureCore(dynamic app, FigureExtractRequest request, CancellationToken ct)
    {
        foreach (var target in request.Targets)
            if (FindOpenPresentation(app, target) is not null)
                throw new IOException($"만들 파일이 PowerPoint에 열려 있습니다: {target}. 닫거나 name을 바꾸세요.");

        var notes = new List<string>();
        string copy = Path.Combine(request.WorkDirectory, "figure.pptx");
        string pdf = Path.Combine(request.WorkDirectory, "figure.pdf");
        var pages = new List<(int Origin, int Id, string SourcePng, bool Hidden)>();

        // 1. 원래 문서: 사본 저장과 비교용 렌더만.
        dynamic? source = FindOpenPresentation(app, request.PresentationPath);
        bool fromOpen = source is not null, openedHere = !fromOpen, unsaved = false;
        if (openedHere)
        {
            // 암호 걸린 파일을 열면 사용자의 PowerPoint에 암호 창이 떠 멈춘다.
            if (FigurePackage.ProtectionReason(request.PresentationPath) is { } reason) throw new InvalidOperationException(reason);
            source = OpenOwned(app, request.PresentationPath, MsoTrue, MsoFalse, MsoFalse);
            // 같은 파일이 다른 이름(OneDrive 주소 등)으로 열려 있으면 PowerPoint가 사용자의 문서를 그대로 돌려준다.
            fromOpen = (int)source.Windows.Count > 0;
        }
        float width, height;
        int total, pixelWidth, pixelHeight;
        string sourceName;
        int firstNumber = 1;
        try
        {
            if (fromOpen) unsaved = (int)source!.Saved != MsoTrue;
            bool watching = fromOpen && !unsaved;
            sourceName = (string)source!.Name;
            total = (int)source.Slides.Count;
            foreach (int slide in request.Slides)
                if (slide < 1 || slide > total) throw new ArgumentException($"없는 쪽 번호입니다: {slide} (문서는 {total}쪽).");
            if (request.SlideId is int id && (int)source.Slides[request.Slides[0]].SlideID != id)
                throw new InvalidOperationException($"그사이 쪽의 순서가 바뀌어 {request.Slides[0]}쪽이 처음 고른 쪽이 아닙니다. 쪽을 다시 고르세요.");
            width = (float)source.PageSetup.SlideWidth;
            height = (float)source.PageSetup.SlideHeight;
            float scale = request.LongEdgePx / Math.Max(width, height);
            pixelWidth = Math.Max(1, (int)Math.Round(width * scale));
            pixelHeight = Math.Max(1, (int)Math.Round(height * scale));

            source.SaveCopyAs(copy, PpSaveAsOpenXmlPresentation);
            unsaved |= WatchSaved("사본 저장");   // 사본을 뜨는 사이 사용자가 고쳤다면 그 고침이 들어 있을 수 있다
            foreach (int slide in request.Slides)
            {
                ct.ThrowIfCancellationRequested();
                dynamic page = source.Slides[slide];
                if (pages.Count == 0) firstNumber = (int)page.SlideNumber;   // 화면에 찍히는 번호(문서의 시작 번호가 1이 아닐 수 있다)
                string png = Path.Combine(request.WorkDirectory, $"source-{slide}.png");
                page.Export(png, "PNG", pixelWidth, pixelHeight);
                pages.Add((slide, (int)page.SlideID, png, (int)page.SlideShowTransition.Hidden == MsoTrue));
                WatchSaved("쪽 그리기");
            }

            // 저장됨이던 문서가 저장 안 됨으로 바뀌었는지. 그사이 사용자가 고친 것일 수도 있어 표시를 되돌리지 않는다 —
            // 되돌리면 PowerPoint가 닫을 때 묻지 않아 사용자의 고침을 잃는다.
            bool WatchSaved(string stage)
            {
                if (!watching || (int)source!.Saved == MsoTrue) return false;
                watching = false;
                PptDiagnosticLog.Event("figure-source-saved-changed", new { stage, request.PresentationPath });
                notes.Add($"열린 문서의 저장 표시가 「저장 안 됨」으로 바뀌었습니다({stage} 뒤). 이 도구는 문서를 고치지 않았습니다. " +
                          "그사이 사용자가 고쳤을 수 있어 표시를 되돌리지 않았습니다.");
                return true;
            }
        }
        finally { if (openedHere) SafeClose(source); }   // 창이 있는 사용자의 문서면 닫지 않고 손을 뗀다

        // 쓰기 암호도 본다: 사본을 고치려고 열 때 사용자의 PowerPoint에 암호 창이 뜬다.
        if (FigurePackage.ProtectionReason(copy) is { } blocked) throw new InvalidOperationException(blocked);
        ct.ThrowIfCancellationRequested();

        // 2. 사본에서 나머지를 지운다. 편집을 막는 내장 글꼴이 있으면 사본이 읽기 전용으로 열려 지울 수 없다.
        var removedFonts = RestrictedFontRemover.Remove(copy).Select(f => f.Typeface).Distinct().ToList();
        foreach (var font in removedFonts)
            notes.Add($"편집을 막는 내장 글꼴을 뺐습니다: {font}");
        var slideLinks = FigurePackage.ReadSlideLinks(copy, pages.Select(p => p.Id).ToList());
        WithScratch(app, copy, false, (Action<dynamic>)(prs =>
        {
            KeepOnly(prs, pages.Select(p => p.Id).ToHashSet());
            // 한 쪽만 남으면 자동 쪽 번호가 1이 된다. 원래 번호에서 시작하게 한다. 못 맞추면 뒤의 렌더 비교가 멈춘다.
            if ((int)prs.PageSetup.FirstSlideNumber != firstNumber) prs.PageSetup.FirstSlideNumber = firstNumber;
            prs.Save();
        }));
        FigurePackage.Clean(copy);
        ct.ThrowIfCancellationRequested();

        // 3. 다 된 PPTX를 다시 열어 굽는다. 세 파일이 같은 내용이 된다.
        var fonts = new List<FigureFontUse>();
        var rendered = new List<FigurePage>();
        WithScratch(app, copy, true, (Action<dynamic>)(prs =>
        {
            int count = (int)prs.Slides.Count;
            if (count != pages.Count) throw new InvalidOperationException($"떼어 낸 문서가 {count}쪽입니다({pages.Count}쪽이어야 함).");
            for (int i = 0; i < pages.Count; i++)
            {
                dynamic slide = prs.Slides[i + 1];
                string png = Path.Combine(request.WorkDirectory, $"figure-{i + 1}.png");
                slide.Export(png, "PNG", pixelWidth, pixelHeight);
                rendered.Add(new FigurePage(pages[i].Origin, pages[i].SourcePng, png, pages[i].Hidden));
                CollectFonts(slide, fonts);
            }
            ct.ThrowIfCancellationRequested();
            // PDF는 셀독스에서 그림으로만 쓴다. 작성자 이름이 따라가지 않게 문서 속성을 넣지 않는다(PPTX에 남는 것은 leftovers로 알린다).
            ExportFixedFormat(prs, pdf, true, null, PpPrintAll, documentProperties: false);
            int designs = (int)prs.Designs.Count, layouts = 0;
            for (int d = 1; d <= designs; d++) layouts += (int)prs.Designs[d].SlideMaster.CustomLayouts.Count;
            if (designs > pages.Count || layouts > pages.Count)
                notes.Add($"쓰지 않는 마스터·레이아웃을 다 지우지 못했습니다(마스터 {designs}, 레이아웃 {layouts}).");
        }));
        if (!File.Exists(pdf)) throw new IOException("PowerPoint가 PDF를 만들지 않았습니다.");

        return new FigureExtraction(copy, pdf, rendered, width, height, total, fonts,
            $"{(string)app.Version}.{Convert.ToString(app.Build)}", sourceName, fromOpen, unsaved, notes) { RemovedFonts = removedFonts, SlideLinks = slideLinks };
    }

    /// <summary>임시 사본을 창 없이 열어 일하고 닫는다. 사본이라 닫을 때 고침을 버려도 된다.</summary>
    private static void WithScratch(dynamic app, string path, bool readOnly, Action<dynamic> work)
    {
        dynamic prs = OpenOwned(app, path, readOnly ? MsoTrue : MsoFalse, MsoFalse, MsoFalse);
        try
        {
            if (!readOnly && (int)prs.ReadOnly == MsoTrue)
                throw new InvalidOperationException("사본이 읽기 전용으로 열려 나머지 쪽을 지울 수 없습니다.");
            work(prs);
        }
        finally
        {
            try { prs.Saved = MsoTrue; } catch { }   // 아니면 SafeClose가 사용자 고침으로 보고 남겨 둔다
            SafeClose(prs);
        }
    }

    /// <summary>고른 쪽(SlideID)만 남기고 나머지 쪽·구역·쇼·댓글·쓰지 않는 마스터와 레이아웃을 지운다.</summary>
    private static void KeepOnly(dynamic prs, HashSet<int> slideIds)
    {
        try { if ((bool)prs.Final) prs.Final = false; } catch { }   // 「최종본」 표시가 있으면 고칠 수 없다
        for (int i = (int)prs.Slides.Count; i >= 1; i--)
            if (!slideIds.Contains((int)prs.Slides[i].SlideID)) prs.Slides[i].Delete();

        // 구역과 재구성한 쇼의 이름에는 지운 쪽 내용이 드러날 수 있다.
        for (int i = (int)prs.SectionProperties.Count; i >= 1; i--) prs.SectionProperties.Delete(i, MsoFalse);
        for (int i = (int)prs.SlideShowSettings.NamedSlideShows.Count; i >= 1; i--) prs.SlideShowSettings.NamedSlideShows[i].Delete();

        var used = new HashSet<(int Design, int Layout)>();
        for (int i = 1; i <= (int)prs.Slides.Count; i++)
        {
            dynamic slide = prs.Slides[i];
            slide.SlideShowTransition.Hidden = MsoFalse;   // 한 쪽뿐인데 숨겨 있으면 쇼·인쇄가 빈다
            for (int c = (int)slide.Comments.Count; c >= 1; c--) slide.Comments[c].Delete();
            used.Add(((int)slide.Design.Index, (int)slide.CustomLayout.Index));
        }
        for (int d = (int)prs.Designs.Count; d >= 1; d--)
        {
            // 지우지 못한 것은 뒤에서 세어 알린다. 모양에는 영향이 없다.
            try
            {
                if (used.All(u => u.Design != d)) { prs.Designs[d].Delete(); continue; }
                dynamic layouts = prs.Designs[d].SlideMaster.CustomLayouts;
                for (int l = (int)layouts.Count; l >= 1; l--)
                    if (!used.Contains((d, l))) try { layouts[l].Delete(); } catch (COMException) { }
            }
            catch (COMException) { }
        }
    }

    // ── 보이는 글의 글꼴 ──────────────────────────────────────

    private static void CollectFonts(dynamic slide, List<FigureFontUse> fonts)
    {
        CollectShapeFonts(slide.Shapes, "", false, fonts);
        // 레이아웃·마스터의 글은 자리표시자가 아닌 것만 쪽에 보인다.
        if ((int)slide.DisplayMasterShapes != MsoTrue) return;
        dynamic layout = slide.CustomLayout;
        CollectShapeFonts(layout.Shapes, "레이아웃/", true, fonts);
        if ((int)layout.DisplayMasterShapes == MsoTrue) CollectShapeFonts(slide.Master.Shapes, "마스터/", true, fonts);
    }

    private static void CollectShapeFonts(dynamic shapes, string prefix, bool skipPlaceholders, List<FigureFontUse> fonts)
    {
        IEnumerable<dynamic> flat = FlattenShapes(shapes);
        foreach (dynamic shape in flat)
        {
            if ((int)shape.Visible != MsoTrue || skipPlaceholders && (int)shape.Type == MsoPlaceholder) continue;
            string where = prefix + (string)shape.Name;
            if ((int)shape.HasTable == MsoTrue)
            {
                dynamic table = shape.Table;
                for (int r = 1; r <= (int)table.Rows.Count; r++)
                    for (int c = 1; c <= (int)table.Columns.Count; c++)
                        CollectTextFonts(table.Cell(r, c).Shape.TextFrame2.TextRange, $"{where} [R{r}C{c}]", fonts);
            }
            else if ((int)shape.HasSmartArt == MsoTrue)
            {
                foreach (dynamic node in shape.SmartArt.AllNodes) CollectTextFonts(node.TextFrame2.TextRange, where, fonts);
            }
            else if ((int)shape.HasTextFrame == MsoTrue) CollectTextFonts(shape.TextFrame2.TextRange, where, fonts);
        }
    }

    private static void CollectTextFonts(dynamic range, string where, List<FigureFontUse> fonts)
    {
        for (int i = 1; i <= (int)range.Runs.Count; i++)
        {
            dynamic run = range.Runs[i];
            (bool latin, bool eastAsian) = ScriptsIn((string)run.Text);
            if (latin) Add((string)run.Font.NameAscii);
            if (eastAsian) Add((string)run.Font.NameFarEast);
        }
        for (int i = 1; i <= (int)range.Paragraphs.Count; i++)
        {
            dynamic paragraph = range.Paragraphs[i];
            if (string.IsNullOrWhiteSpace((string)paragraph.Text)) continue;
            dynamic bullet = paragraph.ParagraphFormat.Bullet;
            if ((int)bullet.Visible == MsoTrue && (int)bullet.Type == 1 && (int)bullet.UseTextFont != MsoTrue) Add((string)bullet.Font.Name);
        }

        void Add(string name)
        {
            // "+mn-ea": 테마가 글꼴을 정하지 않아 PowerPoint가 있는 글꼴에서 고른다.
            if (string.IsNullOrWhiteSpace(name) || name[0] == '+') return;
            if (fonts.All(f => !string.Equals(f.FontName, name, StringComparison.OrdinalIgnoreCase))) fonts.Add(new FigureFontUse(name, where));
        }
    }

    /// <summary>글에 라틴 글꼴과 동아시아 글꼴 중 무엇이 쓰이는지. 화살표·원문자처럼 둘 다 될 수 있는 글자는 둘 다로 본다.</summary>
    public static (bool Latin, bool EastAsian) ScriptsIn(string text)
    {
        bool latin = false, eastAsian = false;
        foreach (char c in text)
        {
            if (char.IsWhiteSpace(c) || char.IsControl(c)) continue;
            if (c < 0x0250) latin = true;
            else if (c is >= '\u1100' and <= '\u11FF' or >= '\u2E80' and <= '\uD7FF' or >= '\uF900' and <= '\uFAFF' or >= '\uFF00' and <= '\uFFEF') eastAsian = true;
            else latin = eastAsian = true;
        }
        return (latin, eastAsian);
    }
}
