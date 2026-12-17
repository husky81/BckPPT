#nullable enable
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO.Compression;
using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text.Json.Nodes;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Threading;
using BckPPT.Agent;
using BckPPT.Application;
using BckPPT.Infrastructure;
using BckPPT.Models;
using BckPPT.PowerPoint;
using BckPPT.Rag;
using BckPPT.Services;
using BckPPT.Views;

namespace BckPPT.Tests;

/// <summary>「이 쪽을 셀독스 그림으로 내보내기」 단추. 저장할 곳을 묻는 창 대신 정해 둔 답을 넣는다.</summary>
[Collection("PptDiagnosticLog")]
public sealed class FigureBundleExportTests : IDisposable
{
    private sealed class Dialogs : IFigureBundleDialogs
    {
        public Queue<string?> Paths { get; } = new();
        public Queue<bool> Answers { get; } = new();
        public readonly List<string> Asked = new(), Told = new(), Suggested = new();
        public Action? WhileChoosing;

        public string? AskPath(string title, string folder, string fileName)
        {
            Suggested.Add(Path.Combine(folder, fileName));
            WhileChoosing?.Invoke();
            return Paths.Dequeue();
        }
        public bool Confirm(string message) { Asked.Add(message); return Answers.Dequeue(); }
        public void Tell(string message) => Told.Add(message);
    }

    private readonly string _dir = Directory.CreateTempSubdirectory("bckppt-bundle-tests-").FullName;
    private readonly FakePptComService _ppt = new();
    private readonly Dialogs _dialogs = new();
    private string Deck => Path.Combine(_dir, "발표.pptx");
    private string Target => Path.Combine(_dir, "발표_p3.figure.zip");
    private static string Fixture => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "Assets", "icon.pptx"));

    static FigureBundleExportTests() => PptDiagnosticLog.Directory = Path.Combine(Path.GetTempPath(), "bckppt-tests-logs");

    public FigureBundleExportTests()
    {
        File.Copy(Fixture, Deck);
        _ppt.Active = new("발표.pptx", Deck, 12, 3, 258);
        _ppt.OnExtractFigure = r => Extract(r);
    }

    public void Dispose()
    {
        Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();   // 닫은 DB 파일을 쥐고 있어 폴더를 지우지 못한다
        Directory.Delete(_dir, recursive: true);
    }

    private static FigureExtraction Extract(FigureExtractRequest r, bool dot = false, string font = "맑은 고딕")
    {
        string At(string file) => Path.Combine(r.WorkDirectory, file);
        File.Copy(Fixture, At("figure.pptx"));
        File.WriteAllText(At("figure.pdf"), "%PDF-");
        foreach (var (file, mark) in new[] { ("source.png", false), ("figure.png", dot) })
        {
            using var image = new Bitmap(96, 54);
            using (var g = Graphics.FromImage(image)) g.Clear(Color.White);
            if (mark) image.SetPixel(48, 27, Color.Black);
            image.Save(At(file), ImageFormat.Png);
        }
        return new(At("figure.pptx"), At("figure.pdf"), [new(r.Slides[0], At("source.png"), At("figure.png"), false)],
            960, 540, 12, [new(font, "상자 1")], "16.0.1", "발표.pptx", true, true, []);
    }

    private Task<FigureBundleOutcome?> Run(string? pinned = null, string? lastFolder = null, CancellationToken ct = default) =>
        new FigureBundleExport(_ppt, _dialogs, f => f != "없는 글꼴").RunAsync(pinned, lastFolder, ct);

    private string[] Files => Directory.GetFileSystemEntries(_dir).Select(f => Path.GetFileName(f)!).Order(StringComparer.Ordinal).ToArray();

    internal static void AssertBundle(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        string name = Path.GetFileName(path)[..^".figure.zip".Length];
        Assert.Equal(new[] { ".json", ".pdf", ".png", ".pptx" }.Select(e => name + e), zip.Entries.Select(e => e.FullName).Order());
        byte[] Read(string extension)
        {
            using var stream = zip.GetEntry(name + extension)!.Open();
            using var bytes = new MemoryStream();
            stream.CopyTo(bytes);
            return bytes.ToArray();
        }
        var json = JsonNode.Parse(Read(".json"))!;
        foreach (var kind in new[] { "pptx", "png", "pdf" })
            Assert.Equal(Convert.ToHexString(SHA256.HashData(Read("." + kind))).ToLowerInvariant(), json[kind + "_sha256"]!.GetValue<string>());
    }

    [Fact]
    public async Task 묶음_하나만_만들고_남은_정보를_알린다()
    {
        _dialogs.Paths.Enqueue(Target);
        var made = await Run();

        Assert.Equal(Target, made!.Path);
        Assert.Equal(Target, Assert.Single(_dialogs.Suggested));        // 문서 옆, 문서이름_p3
        Assert.Equal(["발표.pptx", "발표_p3.figure.zip"], Files);
        AssertBundle(Target);
        Assert.Contains("발표.pptx 3쪽", made.Message);
        Assert.Contains("저장하지 않은 고침까지", made.Message);
        Assert.Equal(258, _ppt.LastFigureRequest!.SlideId);
        Assert.False(Directory.Exists(_ppt.LastFigureRequest.WorkDirectory));
    }

    [Fact]
    public async Task 저장할_곳을_고르다_그만두면_아무_일도_없다()
    {
        _dialogs.Paths.Enqueue(null);
        Assert.Null(await Run());
        Assert.Null(_ppt.LastFigureRequest);
        Assert.Equal(["발표.pptx"], Files);
    }

    [Fact]
    public async Task 같은_이름이_있으면_묻고_바꾸지_않겠다면_다시_고르게_한다()
    {
        File.WriteAllText(Target, "옛 묶음");
        _dialogs.Paths.Enqueue(Target);
        _dialogs.Answers.Enqueue(false);
        _dialogs.Paths.Enqueue(null);
        Assert.Null(await Run());
        Assert.Contains("같은 이름의 파일", Assert.Single(_dialogs.Asked));
        Assert.Equal("옛 묶음", File.ReadAllText(Target));

        _dialogs.Paths.Enqueue(Target);
        _dialogs.Answers.Enqueue(true);
        Assert.Equal(Target, (await Run())!.Path);
        AssertBundle(Target);
        Assert.Equal(["발표.pptx", "발표_p3.figure.zip"], Files);
    }

    [Theory]
    [InlineData("그림")]
    [InlineData("그림.zip")]
    [InlineData("그림.figure")]
    [InlineData("그림.FIGURE.ZIP")]
    public async Task 이름을_어떻게_적어도_확장자는_하나다(string typed)
    {
        _dialogs.Paths.Enqueue(Path.Combine(_dir, typed));
        Assert.Equal(Path.Combine(_dir, "그림.figure.zip"), (await Run())!.Path);
        AssertBundle(Path.Combine(_dir, "그림.figure.zip"));
    }

    [Fact]
    public async Task 쓸_수_없는_폴더는_PowerPoint를_부르기_전에_알리고_다시_고르게_한다()
    {
        var blocked = Directory.CreateDirectory(Path.Combine(_dir, "막힌 폴더"));
        var rule = new FileSystemAccessRule(WindowsIdentity.GetCurrent().User!, FileSystemRights.CreateFiles, AccessControlType.Deny);
        var security = blocked.GetAccessControl();
        security.AddAccessRule(rule);
        blocked.SetAccessControl(security);
        try
        {
            _dialogs.Paths.Enqueue(Path.Combine(blocked.FullName, "그림.figure.zip"));
            _dialogs.Paths.Enqueue(Path.Combine(_dir, "없는 폴더", "그림.figure.zip"));
            _dialogs.Paths.Enqueue(null);
            Assert.Null(await Run());
        }
        finally { security.RemoveAccessRule(rule); blocked.SetAccessControl(security); }
        Assert.Equal(2, _dialogs.Told.Count);
        Assert.Contains("쓰기 권한이 없습니다", _dialogs.Told[0]);
        Assert.All(_dialogs.Told, t => Assert.Contains("저장할 수 없습니다", t));
        Assert.Null(_ppt.LastFigureRequest);
        Assert.Empty(blocked.GetFileSystemInfos());
    }

    [Fact]
    public async Task 고르는_사이_다른_쪽이나_문서를_봐도_누를_때_보던_쪽을_내보낸다()
    {
        _dialogs.Paths.Enqueue(Target);
        _dialogs.WhileChoosing = () => _ppt.Active = new("다른 문서.pptx", Path.Combine(_dir, "다른 문서.pptx"), 5, 1, 900);
        Assert.Equal(Target, (await Run())!.Path);
        Assert.Equal((Deck, 3, 258), (_ppt.LastFigureRequest!.PresentationPath, _ppt.LastFigureRequest.Slides[0], _ppt.LastFigureRequest.SlideId!.Value));
    }

    [Fact]
    public async Task 보고_있는_쪽을_모르거나_고정한_문서가_아니면_묻지_않고_알린다()
    {
        Assert.Contains("고정한 문서", (await Run(pinned: Path.Combine(_dir, "고정.pptx")))!.Message);
        _ppt.Active = new("발표.pptx", Deck, 12, null);
        Assert.Contains("보고 있는 쪽을 알 수 없습니다", (await Run())!.Message);
        _ppt.Active = null;
        Assert.Null((await Run())!.Path);
        Assert.Empty(_dialogs.Suggested);
    }

    [Fact]
    public async Task 글꼴이_없거나_모양이_다르면_까닭을_보이고_묻는다()
    {
        _ppt.OnExtractFigure = r => Extract(r, dot: true, font: "없는 글꼴");
        _dialogs.Paths.Enqueue(Target);
        _dialogs.Answers.Enqueue(false);
        var stopped = await Run();
        Assert.Null(stopped!.Path);
        Assert.Contains("없는 글꼴(상자 1)", _dialogs.Asked[0]);
        Assert.Contains("원래 3쪽과 다릅니다", _dialogs.Asked[0]);
        Assert.DoesNotContain("allow_", _dialogs.Asked[0]);
        Assert.Equal(["발표.pptx"], Files);

        _dialogs.Paths.Enqueue(Target);
        _dialogs.Answers.Enqueue(true);
        Assert.Equal(Target, (await Run())!.Path);
        Assert.Equal(2, _dialogs.Asked.Count);   // 두 까닭을 한 번에 묻는다
    }

    [Fact]
    public async Task PowerPoint가_실패하거나_멈추면_파일을_남기지_않고_옛_파일도_그대로다()
    {
        File.WriteAllText(Target, "옛 묶음");
        foreach (var error in new Exception[] { new PptComTimeoutException(TimeSpan.FromSeconds(1)), new InvalidOperationException("순서가 바뀌어"), new OperationCanceledException() })
        {
            _ppt.OnExtractFigure = _ => throw error;
            _dialogs.Paths.Enqueue(Target);
            _dialogs.Answers.Enqueue(true);
            var failed = await Run();
            Assert.Null(failed!.Path);
            Assert.Contains("파일은 만들지 않았습니다", failed.Message);
        }
        Assert.Equal("옛 묶음", File.ReadAllText(Target));
        Assert.Equal(2, Files.Length);
    }

    [Fact]
    public async Task 지난번_폴더에서_시작하고_없어졌으면_문서_옆에서_시작한다()
    {
        string last = Directory.CreateDirectory(Path.Combine(_dir, "지난번")).FullName;
        foreach (var (folder, start) in new[] { (last, last), (Path.Combine(_dir, "지운 폴더"), _dir) })
        {
            _dialogs.Paths.Enqueue(null);
            await Run(lastFolder: folder);
            Assert.Equal(start, Path.GetDirectoryName(_dialogs.Suggested[^1]));
        }
        _ppt.Active = new("프레젠테이션1", "프레젠테이션1", 12, 3, 258);   // 저장한 적 없는 문서
        _dialogs.Paths.Enqueue(null);
        await Run();
        Assert.Equal(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "프레젠테이션1_p3.figure.zip"), _dialogs.Suggested[^1]);
    }

    /// <summary>
    /// 채팅창 ⋯ 메뉴의 단추를 눌러 본다. 창은 화면에 띄우지 않는다.
    /// BCKPPT_LIVE_BUNDLE=폴더면 그 안의 figure-deck.pptx 2쪽을 실제 PowerPoint로 내보낸다(창 없음, PowerPoint가 꺼져 있을 때만).
    /// 「보고 있는 쪽」은 창이 있어야 알 수 있어 이때도 정해 준다.
    /// </summary>
    [Fact]
    public void 메뉴_단추를_누르면_묶음이_나온다()
    {
        string? live = Environment.GetEnvironmentVariable("BCKPPT_LIVE_BUNDLE");
        string target = Target;
        if (!string.IsNullOrEmpty(live))
        {
            Assert.Empty(Process.GetProcessesByName("POWERPNT"));
            string deck = Path.Combine(live, "figure-deck.pptx");
            target = Path.Combine(live, $"단추로 만든 그림_{DateTime.Now:HHmmss}.figure.zip");
            _ppt.Active = new("figure-deck.pptx", deck, 6, 2, null);
            _ppt.OnExtractFigure = r => new PptComService().ExtractFigure(r);
        }
        OnUiThread(() =>
        {
            // BckPptApp을 만들면 시작 절차가 돌아 사용자가 켜 둔 BckPPT를 부르거나 새로 띄운다. 화면 자원만 빌린다.
            _ = new System.Windows.Application { Resources = AppResources() };
            using var artifacts = new TemporaryArtifactStore();
            var repository = new TemplateRepository(Path.Combine(_dir, "templates.db"));
            var renderer = new RenderValidator(_ppt, artifacts);
            var llm = new FakeLlmClient();
            using var workflow = new AgentWorkflow(llm, null, _ppt, renderer, new SourceLibrary(Path.Combine(_dir, "sources.db")));
            using var updates = new UpdateService();
            var session = new DocumentSession();
            string? saved = null;
            var window = new AgentChatWindow(session, _ppt, llm,
                new ApprovalWorkflow(_ppt, renderer, new LayoutDecisionRouter(_ppt, new TemplateRetriever(repository))),
                workflow, new PptIndexer(repository), new ExternalJobRegistry(), updates, () => { })
            {
                FigureDialogs = _dialogs, FigureFolder = () => null, SaveFigureFolder = f => saved = f,
            };
            var button = (Button)window.FindName("ExportFigureButton");
            Assert.Equal("이 쪽을 셀독스 그림으로 내보내기…", button.Content);
            Assert.False(window.CanExportFigure);   // 아직 보고 있는 쪽을 모른다

            _dialogs.Paths.Enqueue(target);
            button.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
            Assert.True(window.IsRequesting);
            WaitUntil(() => !window.IsRequesting);

            var note = Assert.IsType<NoteEntry>(Assert.Single(Assert.Single(window.Turns).Outcome));
            Assert.True(note.HasFile, note.Text);
            Assert.Equal((target, Path.GetDirectoryName(target)), (note.FilePath, saved));
            if (!string.IsNullOrEmpty(live)) File.WriteAllText(Path.ChangeExtension(target, ".txt"), note.Text);

            _dialogs.Paths.Enqueue(null);   // 그만두면 알림도 남지 않는다
            button.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
            WaitUntil(() => !window.IsRequesting);
            Assert.Single(window.Turns);
            SaveShot(window, note);
        });
        AssertBundle(target);
        if (string.IsNullOrEmpty(live)) return;
        using (var zip = ZipFile.OpenRead(target))
        using (var bytes = new MemoryStream())
        {
            using (var stream = zip.Entries.Single(e => e.Name.EndsWith(".pdf")).Open()) stream.CopyTo(bytes);
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes.ToArray());
            Assert.Equal(1, pdf.NumberOfPages);
            Assert.True(string.IsNullOrEmpty(pdf.Information.Author), pdf.Information.Author);
            Assert.DoesNotContain("합성 작성자", System.Text.Encoding.UTF8.GetString(bytes.ToArray()));
        }
        var watch = Stopwatch.StartNew();
        while (Process.GetProcessesByName("POWERPNT").Length > 0 && watch.Elapsed < TimeSpan.FromSeconds(20)) Thread.Sleep(200);
        Assert.Empty(Process.GetProcessesByName("POWERPNT"));
    }

    /// <summary>BCKPPT_SHOT=폴더면 메뉴와 결과 알림의 모양을 그림으로 남긴다.</summary>
    private static void SaveShot(AgentChatWindow window, NoteEntry note)
    {
        if (Environment.GetEnvironmentVariable("BCKPPT_SHOT") is not { Length: > 0 } folder) return;
        var popup = (Popup)window.FindName("MenuPopup");
        var menu = (FrameworkElement)popup.Child;
        popup.Child = null;
        menu.DataContext = window;
        var result = new ContentPresenter { Content = note, ContentTemplate = (DataTemplate)window.FindResource(new DataTemplateKey(typeof(NoteEntry))), Width = 420 };
        foreach (var (element, file) in new[] { (menu, "menu.png"), ((FrameworkElement)result, "note.png") })
        {
            var host = new Border { Child = element, Background = window.Background, Padding = new Thickness(12), Resources = window.Resources };
            host.Measure(new System.Windows.Size(600, 2000));
            host.Arrange(new Rect(host.DesiredSize));
            host.UpdateLayout();
            WaitUntil(() => true);
            var image = new System.Windows.Media.Imaging.RenderTargetBitmap((int)host.ActualWidth * 2, (int)host.ActualHeight * 2, 192, 192, System.Windows.Media.PixelFormats.Pbgra32);
            image.Render(host);
            var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
            encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(image));
            using var stream = File.Create(Path.Combine(folder, file));
            encoder.Save(stream);
        }
    }

    private static ResourceDictionary AppResources()
    {
        string xaml = File.ReadAllText(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "App.xaml")));
        int from = xaml.IndexOf("<ResourceDictionary>"), to = xaml.LastIndexOf("</ResourceDictionary>");
        return (ResourceDictionary)System.Windows.Markup.XamlReader.Parse(
            "<ResourceDictionary xmlns=\"http://schemas.microsoft.com/winfx/2006/xaml/presentation\" xmlns:x=\"http://schemas.microsoft.com/winfx/2006/xaml\">" +
            xaml[(from + "<ResourceDictionary>".Length)..to] + "</ResourceDictionary>");
    }

    private static void WaitUntil(Func<bool> done)
    {
        var watch = Stopwatch.StartNew();
        do
        {
            Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
            if (done()) return;
            Thread.Sleep(20);
        } while (watch.Elapsed < TimeSpan.FromMinutes(2));
        throw new TimeoutException();
    }

    private static void OnUiThread(Action action)
    {
        System.Runtime.ExceptionServices.ExceptionDispatchInfo? error = null;
        var thread = new Thread(() =>
        {
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try { action(); }
            catch (Exception ex) { error = System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(ex); }
            finally { Dispatcher.CurrentDispatcher.InvokeShutdown(); }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        error?.Throw();
    }
}
