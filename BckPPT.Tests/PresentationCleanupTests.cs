using System.Collections;
using System.Reflection;
using BckPPT.Services;

namespace BckPPT.Tests;

[Collection("PptDiagnosticLog")]   // 같은 COM 스레드·소유 목록을 쓰는 시험과 겹치지 않게
public sealed class PresentationCleanupTests : IDisposable
{
    private static readonly Type Service = typeof(PptComService);
    private static object Call(string name, params object[] args) => Service.GetMethod(name, BindingFlags.NonPublic | BindingFlags.Static)!.Invoke(null, args)!;
    private static IList Owned => (IList)Service.GetField("Owned", BindingFlags.NonPublic | BindingFlags.Static)!.GetValue(null)!;
    private readonly string path = Path.Combine(Path.GetTempPath(), $"bckppt_로그_{Guid.NewGuid():N}.tmp");
    public PresentationCleanupTests() { File.WriteAllText(path, ""); }
    public void Dispose() { Owned.Clear(); File.Delete(path); }
    private FakePresentation Open(FakeApp app, bool readOnly = false) => (FakePresentation)Call("OpenOwned", app, path, readOnly ? -1 : 0, 0, 0);

    [Fact]
    public void ExistingHiddenUserDocumentIsNeverClosed()
    {
        var app = new FakeApp();
        var user = app.Presentations.Open(path, 0, 0, 0);
        Assert.Same(user, Open(app));
        Call("SafeClose", user);
        Assert.Equal(0, user.CloseCalls);
        Assert.Empty(Owned);
    }

    [Fact]
    public void TransientFailureIsRetriedAndOwnershipRemovedAfterClose()
    {
        var app = new FakeApp();
        var prs = Open(app);
        prs.Failures = 1;
        Call("SafeClose", prs);
        Assert.Equal(2, prs.CloseCalls);
        Assert.Empty(Owned);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void VisibleOrUnsavedDocumentsArePreserved(bool visible)
    {
        var prs = Open(new FakeApp());
        if (visible) prs.Windows.Count = 1; else prs.Saved = 0;
        Call("SafeClose", prs);
        Assert.Equal(0, prs.CloseCalls);
        Assert.Equal(0, prs.SaveCalls);
    }

    [Fact]
    public void FailedCloseRetainsOwnershipForLaterRetry()
    {
        var prs = Open(new FakeApp());
        prs.Failures = 3;
        Call("SafeClose", prs);
        Assert.Single(Owned);
        Call("RetryPendingCloses");
        Assert.Empty(Owned);
        Assert.Equal(4, prs.CloseCalls);
    }

    [Fact]
    public void SaveFailurePreservesDirtyDocumentAndCanRecover()
    {
        var prs = Open(new FakeApp());
        Owned[0]!.GetType().GetField("DeferredSave")!.SetValue(Owned[0], true);
        prs.Saved = 0;
        prs.SaveFails = true;
        Call("SafeClose", prs);
        Assert.Equal(0, prs.CloseCalls);
        Assert.Single(Owned);
        prs.SaveFails = false;
        Call("RetryPendingCloses");
        Assert.Empty(Owned);
        Assert.Equal(1, prs.CloseCalls);
    }

    [Fact]
    public void NestedHandlesCloseOnlyAfterLastDisposeAndDisposeIsIdempotent()
    {
        var prs = Open(new FakeApp());
        var owned = Owned[0]!;
        owned.GetType().GetField("Leases")!.SetValue(owned, 2);
        IDisposable Handle()
        {
            var type = Service.GetNestedType("OpenHandle", BindingFlags.NonPublic)!;
            var handle = (IDisposable)Activator.CreateInstance(type, nonPublic: true)!;
            type.GetField("Owned")!.SetValue(handle, owned);
            return handle;
        }
        var first = Handle();
        var second = Handle();
        first.Dispose();
        first.Dispose();
        Assert.Equal(0, prs.CloseCalls);
        second.Dispose();
        Assert.Equal(1, prs.CloseCalls);
        Assert.Empty(Owned);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExceptionAndCancellationStillCloseOwnedDocument(bool cancelled)
    {
        var prs = Open(new FakeApp());
        prs.Failures = 3;
        Call("SafeClose", prs);
        Assert.Single(Owned);
        var run = Service.GetMethods(BindingFlags.NonPublic | BindingFlags.Static)
            .Single(m => m.Name == "RunOnSta" && !m.IsGenericMethod);
        Action operation = () =>
        {
            if (cancelled) throw new OperationCanceledException();
            throw new InvalidOperationException("operation failed");
        };
        Assert.Throws<TargetInvocationException>(() => run.Invoke(null, new object[] { operation, "test" }));
        Assert.Equal(4, prs.CloseCalls);
        Assert.Empty(Owned);
    }

    [Fact]
    public void LifecycleLogsCorrelateDocumentAndRecordSaveFailureStage()
    {
        var prs = Open(new FakeApp());
        var owned = Owned[0]!;
        string id = (string)owned.GetType().GetField("Id")!.GetValue(owned)!;
        owned.GetType().GetField("DeferredSave")!.SetValue(owned, true);
        prs.Saved = 0;
        prs.SaveFails = true;
        Call("SafeClose", prs);
        prs.SaveFails = false;
        Call("RetryPendingCloses");
        string logPath = Path.Combine(PptDiagnosticLog.Directory, $"com-{DateTime.Now:yyyyMMdd}.log");
        using var stream = new FileStream(logPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = new StreamReader(stream);
        var lines = reader.ReadToEnd().Split('\n').Where(line => line.Contains(id)).ToArray();
        Assert.Contains(lines, line => line.Contains("[opened-owned]"));
        Assert.Contains(lines, line => line.Contains("[close-failed]") && line.Contains("stage=save"));
        Assert.Contains(lines, line => line.Contains("[close-pending-retry]"));
        Assert.Contains(lines, line => line.Contains("[close-complete]"));
        Assert.Contains(lines, line => line.Contains("[file-release-verified]"));
        Assert.All(lines, line => Assert.Contains($"host={Environment.ProcessId}", line));
        Assert.Contains(lines, line => line.Contains(Path.GetFileName(path))); // Korean filenames remain searchable.
    }

    [Fact]
    public void DiagnosticLinesIncludeRunIdentityAndFlattenMultilineErrors()
    {
        var method = typeof(PptDiagnosticLog).GetMethod("FormatLine", BindingFlags.NonPublic | BindingFlags.Static)!;
        string line = (string)method.Invoke(null, new object[] { "test", "first\r\nsecond", DateTimeOffset.Parse("2026-11-09T15:00:00+09:00") })!;
        Assert.StartsWith("2026-11-09T15:00:00.000+09:00 [test]", line);
        Assert.Contains("run=", line);
        Assert.Contains("seq=", line);
        Assert.Contains("thread=", line);
        Assert.Contains("first ⏎ second", line);
        Assert.DoesNotContain("\n", line.TrimEnd('\r', '\n'));
    }

    [Fact]
    public void RestartManagerIdentifiesOurTemporaryFileHandleWithoutClosingIt()
    {
        using var held = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite);
        var type = Service.Assembly.GetType("BckPPT.Services.PptFileLockDiagnostics")!;
        var snapshot = type.GetMethod("ReadOwners", BindingFlags.NonPublic | BindingFlags.Static)!.Invoke(null, new object[] { path })!;
        Assert.Equal(0, (int)snapshot.GetType().GetProperty("Error")!.GetValue(snapshot)!);
        var owners = (IEnumerable)snapshot.GetType().GetProperty("Owners")!.GetValue(snapshot)!;
        Assert.Contains(owners.Cast<object>(), owner => (int)owner.GetType().GetProperty("Pid")!.GetValue(owner)! == Environment.ProcessId);
        Assert.True(held.CanRead);
    }

    [Theory]
    [InlineData("비어 있음", 1)]
    [InlineData("문서", 0)]
    [InlineData("빈 창", 0)]
    [InlineData("응답 없음", 0)]   // 문서 수를 0으로 보고 껐다
    public void 새로_띄운_PowerPoint는_사용자가_안_쓰는_것이_확실할_때만_끈다(string state, int quits)
    {
        var app = new FakeApp { NotResponding = state == "응답 없음" };
        if (state == "문서") app.Presentations.Open(path, 0, 0, 0);
        if (state == "빈 창") app.Visible = -1;
        var (quit, note) = ((bool, string))Call("QuitStartedPowerPoint", app);
        Assert.Equal(quits, app.QuitCalls);
        Assert.Equal(quits == 1, quit);
        Assert.Equal(quits == 1, note is null);
    }

    [Theory]
    [InlineData(-1, false, -1)]
    [InlineData(0, false, 0)]
    [InlineData(-1, true, 0)]   // 저장됨으로 되돌려, 닫을 때 묻지 않고 고침을 버렸다
    public void 일부_쪽_PDF는_내보내는_동안_사용자가_고친_표시를_지우지_않는다(int before, bool edited, int after)
    {
        string pdf = path + ".pdf";
        var prs = new FakePrintable { Saved = before };
        prs.OnExport = () => { if (edited && prs.Exports == 1) prs.Saved = 0; };   // 첫 묶음을 내보내는 동안
        prs.PrintOptions.Ranges.Add(2, 3);
        prs.Saved = before;
        try
        {
            Call("ExportPdfRuns", prs, pdf, new List<int> { 1, 3 }, false);
            Assert.Equal(2, prs.Exports);
            Assert.Equal(after, prs.Saved);
            Assert.Equal((2, 3), Assert.Single(prs.PrintOptions.Ranges.Items));
        }
        finally { File.Delete(pdf); }
    }

    /// <summary>실제와 같이 인쇄 범위를 바꾸면 저장 안 됨이 된다.</summary>
    public sealed class FakePrintable
    {
        public int Saved { get; set; } = -1;
        public int Exports;
        public Action OnExport;
        public FakePrintOptions PrintOptions { get; }
        public FakePrintable() => PrintOptions = new(this);
        public void ExportAsFixedFormat(string path, int type, int intent, int frame, int order, int output, int hidden, object range, int rangeType,
            string show, bool properties, bool irm, bool tags, bool bitmap, bool iso)
        {
            Exports++;
            OnExport();
            var builder = new UglyToad.PdfPig.Writer.PdfDocumentBuilder();
            builder.AddPage(100, 100);
            File.WriteAllBytes(path, builder.Build());
        }
    }
    public sealed class FakePrintOptions(FakePrintable owner) { public int RangeType { get; set; } = 1; public FakeRanges Ranges { get; } = new(owner); }
    public sealed record FakeRange(int Start, int End);
    public sealed class FakeRanges(FakePrintable owner)
    {
        public List<(int, int)> Items { get; } = [];
        public int Count => Items.Count;
        public FakeRange Item(int i) => new(Items[i - 1].Item1, Items[i - 1].Item2);
        public void ClearAll() { Items.Clear(); owner.Saved = 0; }
        public FakeRange Add(int from, int to) { Items.Add((from, to)); owner.Saved = 0; return new(from, to); }
    }

    [Fact]
    public void 읽기_전용으로_창_없이_연_문서는_저장_안_됨이_돼도_저장하지_않고_닫는다()
    {
        var prs = Open(new FakeApp(), readOnly: true);
        prs.Saved = 0;
        Call("SafeClose", prs);
        Assert.Equal(1, prs.CloseCalls);
        Assert.Equal(0, prs.SaveCalls);
        Assert.Empty(Owned);
    }

    [Fact]
    public void 읽기_전용으로_연_문서도_사용자가_창을_열었으면_두고_표시도_바꾸지_않는다()
    {
        var prs = Open(new FakeApp(), readOnly: true);
        prs.Saved = 0;
        prs.Windows.Count = 1;
        Call("SafeClose", prs);
        Assert.Equal(0, prs.CloseCalls);
        Assert.Equal(0, prs.Saved);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void 새로_띄울_일은_끝나는_STA_스레드에서_하고_오류를_그대로_전한다(bool fail)
    {
        Thread used = null;
        Func<int> work = () =>
        {
            used = Thread.CurrentThread;
            Assert.Equal(ApartmentState.STA, used.GetApartmentState());
            Open(new FakeApp()).Failures = 99;   // 닫지 못한 문서
            return fail ? throw new InvalidOperationException("까닭") : 7;
        };
        var run = Service.GetMethod("OnThreadThatCanEnd", BindingFlags.NonPublic | BindingFlags.Static)!.MakeGenericMethod(typeof(int));
        if (fail) Assert.Equal("까닭", Assert.Throws<TargetInvocationException>(() => run.Invoke(null, [true, work])).InnerException!.Message);
        else Assert.Equal(7, run.Invoke(null, [true, work]));
        Assert.False(used.IsAlive);
        Assert.Empty(Owned);
    }

    public sealed class FakeApp
    {
        private int _visible;
        public bool NotResponding;
        public int QuitCalls;
        public int Visible { get => NotResponding ? throw new IOException("busy") : _visible; set => _visible = value; }
        public void Quit() => QuitCalls++;
        public FakeCollection Presentations { get; }
        public FakeApp() { Presentations = new(this); }
    }
    public sealed class FakeCollection(FakeApp app) : List<FakePresentation>
    {
        public FakePresentation Open(string path, int ro, int untitled, int window)
        {
            var prs = new FakePresentation { FullName = path, Application = app };
            Add(prs);
            return prs;
        }
    }
    public sealed class FakeWindows { public int Count { get; set; } }
    public sealed class FakePresentation
    {
        public string FullName { get; set; } = "";
        public FakeApp Application { get; set; } = null!;
        public FakeWindows Windows { get; } = new();
        public int Saved { get; set; } = -1;
        public int CloseCalls, SaveCalls, Failures;
        public bool SaveFails;
        public void Save() { SaveCalls++; if (SaveFails) throw new IOException("save failure"); Saved = -1; }
        public void Close() { CloseCalls++; if (Failures-- > 0) throw new IOException("busy"); Application.Presentations.Remove(this); }
    }
}
