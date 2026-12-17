#nullable enable
using System.Collections;
using System.IO.Compression;
using System.Reflection;
using BckPPT.Models;
using BckPPT.PowerPoint;
using BckPPT.Services;

namespace BckPPT.Tests;

/// <summary>
/// 쪽을 떼어 내는 COM 쪽 일을 가짜 PowerPoint로 본다: 사용자 문서를 건드리지 않는지, 실패·시간 초과 뒤 무엇이 남는지.
/// 가짜 문서에는 여기서 쓰는 것만 있다 — 창·선택·클립보드를 건드리면 없는 멤버라 실패한다.
/// </summary>
[Collection("PptDiagnosticLog")]
public sealed class ExportFigureComTests : IDisposable
{
    private static readonly Type Service = typeof(PptComService);
    private static IList Owned => (IList)Service.GetField("Owned", BindingFlags.NonPublic | BindingFlags.Static)!.GetValue(null)!;
    private static string Fixture => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "Assets", "icon.pptx"));

    private readonly string _dir = Directory.CreateTempSubdirectory("bckppt-figure-tests-").FullName;
    private readonly string _deck, _work;
    private readonly FakeApp _app = new();

    static ExportFigureComTests() => PptDiagnosticLog.Directory = Path.Combine(Path.GetTempPath(), "bckppt-tests-logs");

    public ExportFigureComTests()
    {
        _deck = Path.Combine(_dir, "deck.pptx");
        _work = Path.Combine(_dir, "work");
        File.Copy(Fixture, _deck);
        Directory.CreateDirectory(_work);
    }

    public void Dispose() { Owned.Clear(); Directory.Delete(_dir, recursive: true); }

    private FigureExtraction Extract(bool running = true, TimeSpan? timeout = null, CancellationToken ct = default, int? slideId = null)
    {
        Func<object?> find = () => running ? _app : null;
        Func<object> start = () => _app;
        var request = new FigureExtractRequest(_deck, [2], _work, 400, [], timeout, slideId);
        try
        {
            return (FigureExtraction)Service.GetMethod("ExtractFigureWith", BindingFlags.NonPublic | BindingFlags.Static)!
                .Invoke(null, [find, start, request, ct])!;
        }
        catch (TargetInvocationException ex) { System.Runtime.ExceptionServices.ExceptionDispatchInfo.Throw(ex.InnerException!); throw; }
    }

    private FakePresentation OpenByUser(int saved = -1)
    {
        var user = _app.Presentations.Open(_deck, 0, 0, -1);
        user.Saved = saved;
        user.Changes.Clear();
        return user;
    }

    private void AssertOnlyUserDocumentOpen(FakePresentation user)
    {
        Assert.Same(user, Assert.Single(_app.Presentations));
        Assert.Empty(user.Changes);
        Assert.Equal(3, user.Slides.Count);
        Assert.Empty(Owned);
    }

    // ── 사용자 문서 ───────────────────────────────────────────

    [Fact]
    public void 고른_뒤에_쪽의_순서가_바뀌었으면_다른_쪽을_떼어_내지_않는다()
    {
        var user = OpenByUser();
        int id = user.Slides.Items[1].SlideID;
        Assert.NotNull(Extract(slideId: id));
        File.Delete(Path.Combine(_work, "figure.pptx"));
        Assert.Contains("순서가 바뀌어", Assert.Throws<InvalidOperationException>(() => Extract(slideId: id + 1000)).Message);
        AssertOnlyUserDocumentOpen(user);
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(0)]
    public void 열린_문서는_고치지도_닫지도_않고_저장_표시를_그대로_둔다(int saved)
    {
        var user = OpenByUser(saved);
        var made = Extract();

        Assert.True(made.FromOpenDocument);
        Assert.Equal(saved == 0, made.HadUnsavedChanges);
        Assert.Empty(made.Notes);
        Assert.Equal(saved, user.Saved);
        AssertOnlyUserDocumentOpen(user);
        Assert.Equal(0, _app.QuitCalls);
    }

    [Theory]
    [InlineData(1, 2)]
    [InlineData(11, 12)]   // 문서의 시작 번호가 1이 아닐 때
    [InlineData(0, 1)]
    public void 떼어_낸_쪽의_번호를_원래_찍히던_번호로_맞추고_원래_문서의_시작_번호는_둔다(int first, int expected)
    {
        var user = OpenByUser();
        user.PageSetup.FirstSlideNumber = first;
        Extract();
        Assert.Equal(expected, _app.FirstNumbers[Path.Combine(_work, "figure.pptx")]);
        Assert.Equal(first, user.PageSetup.FirstSlideNumber);
        AssertOnlyUserDocumentOpen(user);
    }

    [Theory]
    [InlineData("SaveCopyAs", "사본 저장", true)]
    [InlineData("Export", "쪽 그리기", false)]
    public void 저장_표시가_바뀌면_어느_단계인지_알리고_되돌리지_않는다(string call, string stage, bool inCopy)
    {
        var user = OpenByUser();
        _app.On = (name, prs) => { if (name == call && prs == user) user.SetSavedQuietly(0); };   // PowerPoint나 사용자가 바꿈
        var made = Extract();

        Assert.Contains(stage, Assert.Single(made.Notes));
        Assert.Equal(inCopy, made.HadUnsavedChanges);
        Assert.Equal(0, user.Saved);   // 되돌리면 사용자의 고침을 묻지 않고 버릴 수 있다
        AssertOnlyUserDocumentOpen(user);
    }

    [Fact]
    public void 다른_이름으로_열린_사용자_문서를_돌려받아도_닫지_않는다()
    {
        var user = OpenByUser(saved: 0);
        user.FullName = "https://example.com/deck.pptx";
        _app.ReturnInsteadOfOpening = user;
        var made = Extract();

        Assert.True(made.FromOpenDocument);
        Assert.True(made.HadUnsavedChanges);
        AssertOnlyUserDocumentOpen(user);
    }

    [Fact]
    public void 창_없이_연_원래_문서는_그리다_저장_안_됨이_돼도_닫는다()
    {
        _app.On = (name, prs) => { if (name == "Export" && prs!.FullName == _deck) prs.SetSavedQuietly(0); };
        byte[] before = File.ReadAllBytes(_deck);
        Assert.False(Extract().FromOpenDocument);
        Assert.Empty(_app.Presentations);
        Assert.Empty(Owned);
        Assert.Equal(before, File.ReadAllBytes(_deck));
    }

    [Theory]
    [InlineData("SaveCopyAs")]
    [InlineData("Export")]
    [InlineData("Delete")]
    [InlineData("Save")]
    [InlineData("ExportAsFixedFormat")]
    public void 어느_단계에서_실패해도_사본을_닫고_사용자_문서를_둔다(string call)
    {
        var user = OpenByUser();
        _app.On = (name, _) => { if (name == call) throw new IOException("가짜 실패"); };
        Assert.Throws<IOException>(() => Extract());
        AssertOnlyUserDocumentOpen(user);
    }

    // ── 새로 띄운 PowerPoint ──────────────────────────────────

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void 새로_띄운_PowerPoint는_성공해도_실패해도_끈다(bool fail)
    {
        if (fail) _app.On = (name, _) => { if (name == "Save") throw new IOException("가짜 실패"); };
        if (fail) Assert.Throws<IOException>(() => Extract(running: false)); else Assert.Empty(Extract(running: false).Notes);
        Assert.Empty(_app.Presentations);
        Assert.Equal(1, _app.QuitCalls);
    }

    [Theory]
    [InlineData("문서")]
    [InlineData("빈 창")]
    [InlineData("응답 없음")]
    public void 사용자가_쓰기_시작했거나_알_수_없으면_끄지_않는다(string state)
    {
        _app.On = (name, _) =>
        {
            if (name != "ExportAsFixedFormat") return;
            if (state == "문서") _app.Presentations.Open(Path.Combine(_dir, "user.pptx"), 0, 0, -1);
            if (state == "빈 창") _app.Visible = -1;
            if (state == "응답 없음") _app.Presentations.CountFails = true;
        };
        Assert.Contains("끄지 않", Assert.Single(Extract(running: false).Notes));
        Assert.Equal(0, _app.QuitCalls);
    }

    [Fact]
    public void 끄지_못해도_만든_결과는_돌려준다()
    {
        _app.QuitFails = true;
        Assert.Contains("끄지 못했습니다", Assert.Single(Extract(running: false).Notes));
    }

    // ── 시간 초과·취소 ────────────────────────────────────────

    [Fact]
    public void 시간이_지나면_멈춘_호출이_끝난_뒤_사본과_폴더와_PowerPoint를_치운다()
    {
        using var stuck = new ManualResetEventSlim();
        using var stop = new CancellationTokenSource();
        _app.On = (name, _) => { if (name == "SaveCopyAs") stuck.Wait(TimeSpan.FromSeconds(30)); };
        try
        {
            Assert.Throws<PptComTimeoutException>(() => Extract(running: false, timeout: TimeSpan.FromMilliseconds(200), ct: stop.Token));
            Assert.Throws<PptComUnavailableException>(() => Extract());   // 멈춘 동안에는 새 작업을 받지 않는다
            stop.Cancel();   // FigureExporter가 시간 초과 때 하는 일
        }
        finally { stuck.Set(); }
        Assert.True(SpinWait.SpinUntil(() => StaDispatcher.Instance.IsHealthy, TimeSpan.FromSeconds(10)));

        Assert.DoesNotContain("Export", _app.Calls);   // 다음 단계로 가지 않는다
        Assert.Empty(_app.Presentations);
        Assert.Equal(1, _app.QuitCalls);
        Assert.Empty(Owned);
        Assert.False(Directory.Exists(_work));
    }

    [Fact]
    public void 전에_못_지운_폴더는_오래된_것만_지운다()
    {
        string old = Directory.CreateDirectory(Path.Combine(_dir, "bckppt-figure-old")).FullName, recent = Directory.CreateDirectory(Path.Combine(_dir, "bckppt-figure-new")).FullName;
        File.WriteAllText(Path.Combine(old, "figure.pptx"), "");
        Directory.SetLastWriteTimeUtc(old, DateTime.UtcNow.AddDays(-2));
        Directory.SetLastWriteTimeUtc(_work, DateTime.UtcNow.AddDays(-2));
        FigureExporter.SweepStaleWork(_dir, DateTime.UtcNow.AddDays(-1));
        Assert.False(Directory.Exists(old));
        Assert.True(Directory.Exists(recent));
        Assert.True(Directory.Exists(_work));   // 이름이 다르면 건드리지 않는다
    }

    // ── 암호·권한·옛 형식 ─────────────────────────────────────

    private static readonly byte[] Ole = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    /// <summary>복합 문서 머리 뒤 아무 데나 CurrentUserAtom을 둔다. 읽는 단위(1MB)의 경계에 걸리는 자리도 시험한다.</summary>
    private static byte[] Binary(bool encrypted, int at)
    {
        var bytes = new byte[at + 4096];
        Ole.CopyTo(bytes, 0);
        byte[] atom = [0, 0, 0xF6, 0x0F, 0x2C, 0, 0, 0, 0x14, 0, 0, 0, .. encrypted ? new byte[] { 0xDF, 0xC4, 0xD1, 0xF3 } : [0x5F, 0xC0, 0x91, 0xE3]];
        atom.CopyTo(bytes, at);
        return bytes;
    }

    private static void AddWritePassword(string path)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        var entry = zip.GetEntry("ppt/presentation.xml")!;
        string xml;
        using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
        entry.Delete();
        using var writer = new StreamWriter(zip.CreateEntry("ppt/presentation.xml").Open());
        writer.Write(xml.Replace("</p:presentation>", "<p:modifyVerifier/></p:presentation>"));
    }

    [Theory]
    [InlineData(".pptx")]
    [InlineData(".pptm")]
    [InlineData(".ppt")]
    [InlineData("쓰기 암호")]
    public void 암호가_걸린_파일은_PowerPoint로_열기_전에_멈춘다(string kind)
    {
        string path = Path.Combine(_dir, "locked" + (kind[0] == '.' ? kind : ".pptx"));
        if (kind == "쓰기 암호") { File.Copy(Fixture, path); AddWritePassword(path); }
        else File.WriteAllBytes(path, kind == ".ppt" ? Binary(true, 1536) : Ole);
        Func<object?> find = () => _app;
        var ex = Assert.Throws<TargetInvocationException>(() => Service.GetMethod("ExtractFigureWith", BindingFlags.NonPublic | BindingFlags.Static)!
            .Invoke(null, [find, (Func<object>)(() => _app), new FigureExtractRequest(path, [1], _work, 400, []), CancellationToken.None]));
        Assert.Contains("암호", Assert.IsType<InvalidOperationException>(ex.InnerException).Message);
        Assert.DoesNotContain("Open", _app.Calls);
    }

    [Theory]
    [InlineData("권한")]
    [InlineData("쓰기 암호")]
    public void 열린_문서의_사본에_암호나_권한이_있으면_사본을_열지_않는다(string kind)
    {
        var user = OpenByUser();
        _app.Calls.Clear();
        _app.AfterCopy = copy => { if (kind == "권한") File.WriteAllBytes(copy, Ole); else AddWritePassword(copy); };
        Assert.Contains("암호", Assert.Throws<InvalidOperationException>(() => Extract()).Message);
        Assert.DoesNotContain("Open", _app.Calls);
        AssertOnlyUserDocumentOpen(user);
    }

    [Theory]
    [InlineData(1536)]
    [InlineData((1 << 20) - 7)]
    public void 옛_형식은_암호가_있는_것만_가른다(int at)
    {
        string path = Path.Combine(_dir, "old.ppt");
        File.WriteAllBytes(path, Binary(false, at));
        Assert.Null(FigurePackage.ProtectionReason(path));
        File.WriteAllBytes(path, Binary(true, at));
        Assert.Contains("암호", FigurePackage.ProtectionReason(path));
    }

    [Fact]
    public void 보통_문서는_막지_않고_매크로_문서는_pptx로_사본을_뜬다()
    {
        Assert.Null(FigurePackage.ProtectionReason(_deck));
        Extract();
        Assert.Equal(24, _app.CopyFormat);   // ppSaveAsOpenXMLPresentation: 매크로를 담지 않는 형식
    }

    [Fact]
    public void OLE_개체와_잇는_파일을_경로_없이_알린다()
    {
        const string ns = "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
        using (var document = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(_deck, true))
        {
            var slide = document.PresentationPart!.SlideParts.First();
            slide.Slide.CommonSlideData!.ShapeTree!.AppendChild(new DocumentFormat.OpenXml.Presentation.GraphicFrame(
                $"<p:graphicFrame {ns}><p:nvGraphicFramePr><p:cNvPr id=\"901\" name=\"엑셀 표\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm/>" +
                "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/presentationml/2006/ole\"><p:oleObj progId=\"Excel.Sheet.12\"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>"));
            slide.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject", new Uri("file:///C:/secret/link.xlsx"));
        }
        var left = FigurePackage.ReadLeftovers(_deck);
        Assert.Contains(left, l => l.Kind == "ole_object" && l.Name == "엑셀 표" && l.Detail.Contains("Excel.Sheet.12"));
        Assert.Contains(left, l => l.Kind == "external_link" && l.Name == "link.xlsx" && !l.ManifestDetail.Contains("secret"));
    }

    // ── 가짜 PowerPoint ───────────────────────────────────────

    public sealed class FakeApp
    {
        public FakePresentations Presentations { get; }
        public FakeApp() => Presentations = new(this);
        public string Version => "16.0";
        public int Build => 1;
        public int Visible { get; set; }
        public int QuitCalls, CopyFormat;
        public bool QuitFails;
        public List<string> Calls { get; } = [];
        public Action<string, FakePresentation?>? On;
        public Action<string>? AfterCopy;
        public FakePresentation? ReturnInsteadOfOpening;
        public Dictionary<string, List<int>> Saved { get; } = new(StringComparer.OrdinalIgnoreCase);   // 저장된 사본의 SlideID
        public Dictionary<string, int> FirstNumbers { get; } = new(StringComparer.OrdinalIgnoreCase);
        public void Called(string name, FakePresentation? prs) { Calls.Add(name); On?.Invoke(name, prs); }
        public void Quit() { if (QuitFails) throw new IOException("가짜 실패"); QuitCalls++; }
    }

    public sealed class FakePresentations(FakeApp app) : IEnumerable<FakePresentation>
    {
        private readonly List<FakePresentation> _items = [];
        public bool CountFails;
        public int Count => CountFails ? throw new IOException("응답 없음") : _items.Count;
        public IEnumerator<FakePresentation> GetEnumerator() => _items.ToList().GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
        public void Remove(FakePresentation prs) => _items.Remove(prs);
        public FakePresentation Open(string path, int readOnly, int untitled, int window)
        {
            app.Called("Open", null);
            if (app.ReturnInsteadOfOpening is { } user) { app.ReturnInsteadOfOpening = null; return user; }
            var prs = new FakePresentation(app, path, readOnly, window, app.Saved.GetValueOrDefault(path) ?? [256, 257, 258]);
            _items.Add(prs);
            return prs;
        }
    }

    public sealed class FakePresentation
    {
        private readonly FakeApp _app;
        private int _saved = -1;
        public FakePresentation(FakeApp app, string path, int readOnly, int window, IEnumerable<int> ids)
        {
            _app = app; FullName = path; ReadOnly = readOnly; Windows = new(window != 0 ? 1 : 0);
            Slides = new(ids.Select(id => new FakeSlide(this, id)));
            PageSetup.FirstSlideNumber = app.FirstNumbers.GetValueOrDefault(path, 1);
        }
        public List<string> Changes { get; } = [];   // 문서를 바꾸거나 닫는 일
        public FakeApp Application => _app;
        public string FullName { get; set; }
        public string Name => Path.GetFileName(FullName);
        public int ReadOnly { get; }
        public bool Final => false;
        public int Saved { get => _saved; set { Changes.Add("Saved="); _saved = value; } }
        public void SetSavedQuietly(int value) => _saved = value;
        public FakeCount Windows { get; }
        public FakeList<FakeSlide> Slides { get; }
        public FakePageSetup PageSetup { get; } = new();
        public FakeCount SectionProperties { get; } = new(0);
        public FakeShow SlideShowSettings { get; } = new();
        public FakeList<FakeDesign> Designs { get; } = new([new FakeDesign()]);
        public void SaveCopyAs(string path, int format)
        {
            _app.Called("SaveCopyAs", this);
            _app.CopyFormat = format;
            File.Copy(Fixture, path);
            _app.Saved[path] = Slides.Items.Select(s => s.SlideID).ToList();
            _app.FirstNumbers[path] = PageSetup.FirstSlideNumber;
            _app.AfterCopy?.Invoke(path);
        }
        public void Save() { Changes.Add("Save"); Call("Save"); _app.FirstNumbers[FullName] = PageSetup.FirstSlideNumber; _app.Saved[FullName] = Slides.Items.Select(s => s.SlideID).ToList(); _saved = -1; }
        public void Close() { Changes.Add("Close"); _app.Presentations.Remove(this); }
        public void Call(string name) => _app.Called(name, this);
        public void ExportAsFixedFormat(string path, int type, int intent, int frame, int order, int output, int hidden, object range, int rangeType,
            string show, bool properties, bool irm, bool tags, bool bitmap, bool iso) { Assert.False(properties); Call("ExportAsFixedFormat"); File.WriteAllText(path, "%PDF-"); }   // 작성자 이름을 PDF에 넣지 않는다
    }

    public sealed class FakeSlide(FakePresentation owner, int id)
    {
        public int SlideID => id;
        public int SlideNumber => owner.PageSetup.FirstSlideNumber + owner.Slides.Items.IndexOf(this);
        public FakeTransition SlideShowTransition { get; } = new(owner);
        public FakeCount Comments { get; } = new(0);
        public FakeIndex Design { get; } = new();
        public FakeIndex CustomLayout { get; } = new();
        public int DisplayMasterShapes => 0;
        public List<object> Shapes { get; } = [];
        public void Export(string path, string filter, int width, int height) { owner.Call("Export"); File.WriteAllText(path, "png"); }
        public void Delete() { owner.Changes.Add("Delete"); owner.Call("Delete"); owner.Slides.Items.Remove(this); owner.SetSavedQuietly(0); }
    }

    public sealed class FakeTransition(FakePresentation owner)
    {
        private int _hidden;
        public int Hidden { get => _hidden; set { owner.Changes.Add("Hidden="); _hidden = value; } }
    }

    public sealed class FakeList<T>(IEnumerable<T> items)
    {
        public List<T> Items { get; } = items.ToList();
        public int Count => Items.Count;
        public T this[int index] => Items[index - 1];
    }
    public sealed class FakeCount(int count) { public int Count => count; }
    public sealed class FakeIndex { public int Index => 1; }
    public sealed class FakePageSetup { public float SlideWidth => 960; public float SlideHeight => 540; public int FirstSlideNumber { get; set; } = 1; }
    public sealed class FakeShow { public FakeCount NamedSlideShows { get; } = new(0); }
    public sealed class FakeDesign { public FakeMaster SlideMaster { get; } = new(); }
    public sealed class FakeMaster { public FakeCount CustomLayouts { get; } = new(1); }
}
