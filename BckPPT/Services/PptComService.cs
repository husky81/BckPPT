using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using BckPPT.Models;
using Microsoft.Win32;

namespace BckPPT.Services;

public partial class PptComService : IPptComService
{
    private const int MsoTrue  = -1;
    private const int MsoFalse =  0;

    // ── Marshal.GetActiveObject (.NET 5+ P/Invoke) ───────────────

    [DllImport("ole32.dll")]
    private static extern int CLSIDFromProgID(
        [MarshalAs(UnmanagedType.LPWStr)] string lpszProgID, out Guid pclsid);

    [DllImport("oleaut32.dll")]
    private static extern int GetActiveObject(
        ref Guid rclsid, IntPtr pvReserved,
        [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    private static object OleGetActiveObject(string progId)
    {
        int hr = CLSIDFromProgID(progId, out var clsid);
        if (hr < 0) Marshal.ThrowExceptionForHR(hr);
        hr = GetActiveObject(ref clsid, IntPtr.Zero, out var obj);
        if (hr < 0) Marshal.ThrowExceptionForHR(hr);
        return obj;
    }

    // ── COM 안전 해제 헬퍼 ────────────────────────────────────────

    // STA only. Keep the exact RCW: a path can later refer to a different user document.
    private sealed class OwnedPresentation(object presentation, string path)
    {
        public readonly string Id = Guid.NewGuid().ToString("N");
        public readonly DateTimeOffset OpenedAt = DateTimeOffset.Now;
        public readonly string? OpenOperation = CurrentOperation;
        public readonly string? OpenCaller = CurrentCaller;
        public int PowerPointPid;
        public string? PowerPointStartedAt;
        public int CloseAttempts;
        public bool LockProbeRequested;
        public object Presentation = presentation;
        public string Path = path;
        public int Leases;
        public bool DeferredSave;
        public bool OpenedReadOnly;
        public bool Pending;
    }

    private static readonly List<OwnedPresentation> Owned = new();
    [ThreadStatic] private static string? CurrentOperation;
    [ThreadStatic] private static string? CurrentCaller;

    private static void LogOwned(string kind, OwnedPresentation owned, string detail = "")
        => PptDiagnosticLog.Event(kind, new
        {
            document = owned.Id, path = owned.Path, operation = CurrentOperation, caller = CurrentCaller,
            openedBy = owned.OpenOperation, openedByCaller = owned.OpenCaller,
            openedAt = owned.OpenedAt, ageMs = (long)(DateTimeOffset.Now - owned.OpenedAt).TotalMilliseconds,
            powerpoint = owned.PowerPointPid, powerpointStartedAt = owned.PowerPointStartedAt,
            leases = owned.Leases, deferredSave = owned.DeferredSave, pending = owned.Pending,
            totalCloseAttempts = owned.CloseAttempts, detail
        });

    private static dynamic OpenOwned(dynamic app, string path, int readOnly, int untitled, int withWindow)
    {
        // Never claim a document that was already open, including invisible user documents.
        if (FindOpenPresentation(app, path) is { } existing)
        {
            object instance = existing;
            var tracked = Owned.Find(x => ReferenceEquals(x.Presentation, instance));
            if (tracked is not null) LogOwned("open-reused-owned", tracked);
            else PptDiagnosticLog.Event("open-reused-unowned", new { path, operation = CurrentOperation, caller = CurrentCaller });
            return existing;
        }
        var watch = Stopwatch.StartNew();
        PptDiagnosticLog.Event("open-start", new { path, readOnly, withWindow, operation = CurrentOperation, caller = CurrentCaller });
        object prs;
        try { prs = app.Presentations.Open(path, readOnly, untitled, withWindow); }
        catch (Exception ex)
        {
            PptDiagnosticLog.Event("open-failed", new { path, operation = CurrentOperation, caller = CurrentCaller, elapsedMs = watch.ElapsedMilliseconds, error = ex.ToString() });
            throw;
        }
        var owned = new OwnedPresentation(prs, Path.GetFullPath(path)) { OpenedReadOnly = readOnly == MsoTrue };
        Owned.Add(owned);
        try
        {
            GetWindowThreadProcessId(new IntPtr((int)app.HWND), out owned.PowerPointPid);
            if (owned.PowerPointPid > 0)
            {
                using var process = Process.GetProcessById(owned.PowerPointPid);
                owned.PowerPointStartedAt = process.StartTime.ToUniversalTime().ToString("O");
            }
        }
        catch (Exception ex) { LogOwned("powerpoint-identity-unavailable", owned, ex.GetBaseException().Message); }
        LogOwned("opened-owned", owned, $"readOnly={readOnly} withWindow={withWindow} elapsedMs={watch.ElapsedMilliseconds}");
        return prs;
    }

    private static void SafeClose(dynamic? prs)
    {
        if (prs is null) return;
        object instance = prs;
        var owned = Owned.Find(x => ReferenceEquals(x.Presentation, instance));
        if (owned is null)
        {
            PptDiagnosticLog.Event("close-skipped-unowned", new { operation = CurrentOperation, caller = CurrentCaller });
            return;
        }
        if (owned.Leases > 0) { LogOwned("close-skipped-leased", owned); return; }
        owned.Pending = true;
        CloseOwned(owned);
    }

    private static bool CloseOwned(OwnedPresentation owned)
    {
        dynamic prs = owned.Presentation;
        var watch = Stopwatch.StartNew();
        string stage = "inspect";
        for (int attempt = 1; attempt <= 3; attempt++)
        {
            owned.CloseAttempts++;
            stage = "inspect";
            LogOwned("close-attempt", owned, $"attempt={attempt}/3");
            try
            {
                // Do not save or close after the user has made the document visible.
                int windows = (int)prs.Windows.Count;
                if (windows > 0)
                {
                    LogOwned("close-preserved-visible", owned, $"windows={windows}");
                    Owned.Remove(owned);
                    return false;
                }
                if (owned.DeferredSave && (int)prs.Saved != MsoTrue)
                {
                    stage = "save";
                    LogOwned("deferred-save-start", owned);
                    prs.Save();
                    LogOwned("deferred-save-complete", owned);
                }
                stage = "check-saved";
                // 읽기만 하려고 창 없이 연 문서도 쪽을 그리거나 도형을 읽는 것만으로 저장 안 됨이 된다(2026-11-20 ExportMarkdown).
                // 사용자가 고칠 수 없었던 문서라 버려도 된다. 그대로 두면 창 없이 남아 파일을 잡는다.
                if (owned.OpenedReadOnly && !owned.DeferredSave && (int)prs.Saved != MsoTrue)
                {
                    LogOwned("close-discard-readonly", owned);
                    prs.Saved = MsoTrue;
                }
                bool saved = (int)prs.Saved == MsoTrue;
                LogOwned("close-inspected", owned, $"windows={windows} saved={saved}");
                if (!saved)
                {
                    LogOwned("close-preserved-unsaved", owned);
                    return false;
                }
                // Hold the owning application across Close to verify collection membership.
                dynamic app = prs.Application;
                stage = "close";
                prs.Close();
                stage = "verify-collection";
                bool remains = FindOpenPresentation(app, owned.Path) is not null;
                if (remains) throw new IOException("Presentation remains in the owning PowerPoint instance after Close.");
                Owned.Remove(owned);
                try { if (Marshal.IsComObject(owned.Presentation)) Marshal.ReleaseComObject(owned.Presentation); }
                catch (Exception ex) { LogOwned("release-failed", owned, ex.ToString()); }
                LogOwned("close-complete", owned, $"elapsedMs={watch.ElapsedMilliseconds} collectionAbsent=true");
                VerifyFileReleased(owned);
                return true;
            }
            catch (Exception ex)
            {
                LogOwned("close-failed", owned, $"stage={stage} attempt={attempt}/3 elapsedMs={watch.ElapsedMilliseconds} hr=0x{ex.HResult:X8} {ex}");
                if (attempt < 3) Thread.Sleep(100 * attempt);
            }
        }
        LogOwned("close-pending-retry", owned, $"stage={stage} elapsedMs={watch.ElapsedMilliseconds}");
        if (!owned.LockProbeRequested)
        {
            owned.LockProbeRequested = true;
            PptFileLockDiagnostics.LogOwners(owned.Path, owned.Id);
        }
        return false; // Retain ownership and the RCW for subsequent cleanup attempts.
    }

    private static void VerifyFileReleased(OwnedPresentation owned)
    {
        string path = owned.Path;
        for (int attempt = 1; attempt <= 3; attempt++)
        {
            try
            {
                using var probe = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None);
                LogOwned("file-release-verified", owned, $"attempt={attempt}/3");
                return;
            }
            catch (IOException ex)
            {
                if (attempt == 3)
                {
                    LogOwned("file-release-unverified", owned, $"attempt={attempt}/3 hr=0x{ex.HResult:X8} {ex}");
                    PptFileLockDiagnostics.LogOwners(path, owned.Id);
                }
                else Thread.Sleep(100 * attempt);
            }
            catch (Exception ex) { LogOwned("file-release-unverified", owned, ex.ToString()); return; }
        }
    }

    private static void RetryPendingCloses()
    {
        foreach (var owned in Owned.Where(x => x.Pending && x.Leases == 0).ToArray())
        {
            LogOwned("close-retry-pending", owned);
            CloseOwned(owned);
        }
    }

    // ── STA 스레드 래퍼 (StaDispatcher 싱글턴 사용) ─────────────

    private static T RunOnSta<T>(Func<T> func, [System.Runtime.CompilerServices.CallerMemberName] string caller = "")
    {
        var watch = Stopwatch.StartNew();
        string operation = Guid.NewGuid().ToString("N");
        PptDiagnosticLog.Event("com-dispatch", new { operation, caller, healthy = StaDispatcher.Instance.IsHealthy });
        try { return StaDispatcher.Instance.Invoke(() => ExecuteLogged(func, operation, caller)); }
        catch (Exception ex)
        {
            PptDiagnosticLog.Event("com-wait-failed", new { operation, caller, elapsedMs = watch.ElapsedMilliseconds, error = ex.ToString() });
            if (ex is COMException com && IsBusyRejection(com)) throw new PptUserInterventionException();
            throw;
        }
        finally { ReportIfSlow(caller, watch.Elapsed); }
    }

    /// <summary>RunOnSta와 같되 시간 제한을 따로 준다(45초를 넘는 것이 정상인 긴 작업).</summary>
    private static T RunOnStaLong<T>(Func<T> func, TimeSpan timeout, [System.Runtime.CompilerServices.CallerMemberName] string caller = "")
    {
        var watch = Stopwatch.StartNew();
        string operation = Guid.NewGuid().ToString("N");
        PptDiagnosticLog.Event("com-dispatch", new { operation, caller, healthy = StaDispatcher.Instance.IsHealthy, timeoutSeconds = timeout.TotalSeconds });
        try { return StaDispatcher.Instance.Invoke(() => ExecuteLogged(func, operation, caller), timeout); }
        catch (Exception ex)
        {
            PptDiagnosticLog.Event("com-wait-failed", new { operation, caller, elapsedMs = watch.ElapsedMilliseconds, error = ex.ToString() });
            throw;
        }
        finally { ReportIfSlow(caller, watch.Elapsed); }
    }

    private static void RunOnSta(Action action, [System.Runtime.CompilerServices.CallerMemberName] string caller = "")
        => RunOnSta(() => { action(); return true; }, caller);

    private static T ExecuteLogged<T>(Func<T> func, string operation, string caller)
    {
        var previousOperation = CurrentOperation;
        var previousCaller = CurrentCaller;
        CurrentOperation = operation;
        CurrentCaller = caller;
        var watch = Stopwatch.StartNew();
        string outcome = "completed";
        PptDiagnosticLog.Event("com-start", new { operation, caller });
        try { return func(); }
        catch (Exception ex)
        {
            outcome = ex is OperationCanceledException ? "cancelled" : "failed";
            PptDiagnosticLog.Event("com-operation-failed", new { operation, caller, outcome, error = ex.ToString() });
            throw;
        }
        finally
        {
            try
            {
                RetryPendingCloses();
                foreach (var owned in Owned.Where(x => x.Pending)) LogOwned("com-pending-document", owned);
                PptDiagnosticLog.Event("com-end", new { operation, caller, outcome, elapsedMs = watch.ElapsedMilliseconds, owned = Owned.Count, pending = Owned.Count(x => x.Pending) });
            }
            finally { CurrentOperation = previousOperation; CurrentCaller = previousCaller; }
        }
    }

    /// <summary>사용자가 글을 고치는 중이면 PowerPoint가 호출을 거절한다(RPC_E_CALL_REJECTED·SERVERCALL_RETRYLATER).</summary>
    private static bool IsBusyRejection(COMException ex)
    {
        lock (Watched) if (Watched.Count == 0) return false;
        return (uint)ex.HResult is 0x80010001 or 0x8001010A;
    }

    /// <summary>
    /// 오래 걸린 COM 호출(3초 이상). 세션 로그에 남겨 어느 작업이 45초 제한에 가까운지 본다.
    /// 첫 일정표만 12~85초 더 걸리는데 어디서인지 알 수 없었다(2026-10-07).
    /// </summary>
    public static event Action<string, TimeSpan>? SlowCall;
    public static TimeSpan SlowCallThreshold { get; set; } = TimeSpan.FromSeconds(3);

    private static void ReportIfSlow(string caller, TimeSpan elapsed)
    {
        if (elapsed < SlowCallThreshold) return;
        try { SlowCall?.Invoke(caller, elapsed); } catch { }
    }

    // ── 분석 헬퍼 ─────────────────────────────────────────────────

    /// <summary>FullText에서 줄별 반각 HW를 계산하여 최대값 반환.</summary>
    private static int CalcMaxLineHw(string fullText)
    {
        if (string.IsNullOrEmpty(fullText)) return 0;
        int max = 0;
        foreach (var line in fullText.Split('\r'))
        {
            int hw = PptSlideInfo.CalcHalfWidth(line.TrimEnd('\n', '\v'));
            if (hw > max) max = hw;
        }
        return max;
    }

    /// <summary>
    /// slide.Shapes 또는 group.GroupItems를 재귀적으로 평탄화하여 개별 shape를 반환.
    /// msoGroup(6) shape는 직접 반환하지 않고 GroupItems를 재귀 탐색.
    /// </summary>
    private static IEnumerable<dynamic> FlattenShapes(dynamic shapeCollection)
    {
        foreach (dynamic shape in shapeCollection)
        {
            int t = 0;
            try { t = (int)shape.Type; } catch { }
            if (t == 6) // msoGroup
            {
                IEnumerable<dynamic> children;
                try { children = FlattenShapes(shape.GroupItems); }
                catch { continue; }
                foreach (var child in children)
                    yield return child;
            }
            else
            {
                yield return shape;
            }
        }
    }

    /// <summary>FlattenShapes와 같은 순서로 펼치되 각 도형의 조상 그룹 이름을 함께 돌려준다.</summary>
    private static List<(dynamic Shape, IReadOnlyList<string> Path)> FlattenShapesWithPath(
        dynamic shapeCollection, IReadOnlyList<string>? parent = null)
    {
        parent ??= Array.Empty<string>();
        var result = new List<(dynamic, IReadOnlyList<string>)>();
        foreach (dynamic shape in shapeCollection)
        {
            int t = 0;
            try { t = (int)shape.Type; } catch { }
            if (t == 6) // msoGroup
            {
                var path = parent.Append((string)shape.Name).ToArray();
                try { result.AddRange(FlattenShapesWithPath(shape.GroupItems, path)); }
                catch { }
            }
            else
            {
                result.Add((shape, parent));
            }
        }
        return result;
    }

    /// <summary><see cref="ShapeAddress"/> 규약으로 도형을 찾는다. 그룹 안 도형과 겹치는 이름도 구분한다.</summary>
    private static dynamic? ResolveShape(dynamic slide, ShapeAddress address)
    {
        List<(dynamic Shape, IReadOnlyList<string> Path)> shapes = FlattenShapesWithPath(slide.Shapes);
        if (address.Id is int id)
        {
            foreach (var (shape, _) in shapes)
            {
                try { if ((int)shape.Id == id) return shape; } catch { }
            }
            List<(dynamic Shape, IReadOnlyList<string> Path)> idGroups = GroupsWithPath(slide.Shapes);
            foreach (var entry in idGroups)
            {
                try { if ((int)entry.Shape.Id == id) return entry.Shape; } catch { }
            }
            return null;
        }
        var candidates = shapes
            .Select(s => (s.Path, (string)s.Shape.Name))
            .ToList();
        int index = address.Select(candidates);
        if (index >= 0) return shapes[index].Shape;

        // 그룹 자체. 펼친 목록에는 그룹이 없어 그룹 이름으로 지우려 하면 "찾지 못함"이 났다(2026-10-07 일정표 작업).
        List<(dynamic Shape, IReadOnlyList<string> Path)> groups = GroupsWithPath(slide.Shapes);
        if (address.Id is null)
        {
            int g = address.Select(groups.Select(x => (x.Path, (string)x.Shape.Name)).ToList());
            if (g >= 0) return groups[g].Shape;
        }
        return null;
    }

    private static List<(dynamic Shape, IReadOnlyList<string> Path)> GroupsWithPath(
        dynamic shapeCollection, IReadOnlyList<string>? parent = null)
    {
        parent ??= Array.Empty<string>();
        var result = new List<(dynamic, IReadOnlyList<string>)>();
        foreach (dynamic shape in shapeCollection)
        {
            int t = 0;
            try { t = (int)shape.Type; } catch { }
            if (t != 6) continue;
            result.Add((shape, parent));
            try { result.AddRange(GroupsWithPath(shape.GroupItems, parent.Append((string)shape.Name).ToArray())); }
            catch { }
        }
        return result;
    }

    private static dynamic RequireShape(dynamic slide, int slideIndex, string address)
        => ResolveShape(slide, ShapeAddress.Parse(address))
           ?? throw new InvalidOperationException($"{slideIndex}쪽에서 도형 '{address}'를 찾지 못했습니다.");

    /// <summary>
    /// 주소(<see cref="ShapeAddress"/>)에 맞는 도형을 0개 또는 1개 담아 돌려준다.
    /// 기존 foreach/break 흐름에 그대로 끼워 그룹 안 도형과 겹치는 이름을 지원하기 위한 것.
    /// </summary>
    private static IEnumerable<dynamic> MatchingShape(dynamic slide, string address)
    {
        dynamic? shape = ResolveShape(slide, ShapeAddress.Parse(address));
        return shape is null ? Array.Empty<object>() : new object[] { shape };
    }

    /// <summary>TextFrame2의 첫 5문단 중 불릿이 하나라도 있으면 true.</summary>
    private static bool ReadHasBullet(dynamic tf)
    {
        try
        {
            dynamic paras = tf.TextRange.Paragraphs;
            int count = Math.Min((int)paras.Count, 5);
            for (int i = 1; i <= count; i++)
            {
                if ((int)paras(i).ParagraphFormat.Bullet.Visible == MsoTrue)
                    return true;
            }
        }
        catch { }
        return false;
    }

    // ── 공개 API ──────────────────────────────────────────────────

    public bool IsPowerPointRunning
    {
        get
        {
            try { OleGetActiveObject("PowerPoint.Application"); return true; }
            catch (COMException) { return false; }
        }
    }

    public ActivePresentationInfo? GetActivePresentation()
        => RunOnSta(() =>
        {
            if (TryGetActiveInstance() is not { } app) return null;
            try
            {
                if ((int)app.Windows.Count == 0) return null;
                dynamic window = app.ActiveWindow;
                dynamic prs = window.Presentation;
                int? current = null, id = null;
                try { if (window.View.Slide is { } shown) (current, id) = ((int)shown.SlideIndex, (int)shown.SlideID); } catch { }   // 축소판 창이 활성이면 없다
                // 축소판 창에 포커스가 있으면 View.Slide가 없다. 선택된 쪽에서 읽는다.
                if (current is null) try { dynamic picked = window.Selection.SlideRange[1]; (current, id) = ((int)picked.SlideIndex, (int)picked.SlideID); } catch { }
                return new ActivePresentationInfo((string)prs.Name, (string)prs.FullName, (int)prs.Slides.Count, current, id);
            }
            catch { return null; }
        });

    public void GoToSlide(string presentationPath, int slideIndex)
        => RunOnSta(() =>
        {
            if (TryGetActiveInstance() is not { } app || FindOpenPresentation(app, presentationPath) is not { } prs) return;
            try { if ((int)prs.Windows.Count > 0) { prs.Windows[1].Activate(); prs.Windows[1].View.GotoSlide(slideIndex); } } catch { }
        });

    public IReadOnlyList<OpenPresentationInfo> ListOpenWindows()
        => RunOnSta(() =>
        {
            var list = new List<OpenPresentationInfo>();
            if (TryGetActiveInstance() is not { } app) return (IReadOnlyList<OpenPresentationInfo>)list;
            string active = "";
            try { if ((int)app.Windows.Count > 0) active = (string)app.ActiveWindow.Presentation.FullName; } catch { }
            foreach (dynamic prs in app.Presentations)
            {
                try
                {
                    if ((int)prs.Windows.Count == 0) continue;   // 숨은 창(기준본·작업 사본)은 목록에 두지 않는다
                    string full = (string)prs.FullName;
                    bool saved = ((string)prs.Path).Length > 0;
                    bool readOnly = false;
                    try { readOnly = (int)prs.ReadOnly == MsoTrue; } catch { }
                    list.Add(new OpenPresentationInfo((string)prs.Name, full, (int)prs.Slides.Count,
                        string.Equals(full, active, StringComparison.OrdinalIgnoreCase), saved, readOnly));
                }
                catch { }
            }
            return (IReadOnlyList<OpenPresentationInfo>)list;
        });

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int processId);

    [DllImport("user32.dll")]
    private static extern bool AllowSetForegroundWindow(int processId);

    public void ActivatePresentation(string presentationPath)
    {
        // 앞에 있는 BckPPT가 포커스를 넘겨준다. 안 그러면 Windows가 막아 작업표시줄만 깜빡인다.
        AllowSetForegroundWindow(-1);   // ASFW_ANY
        RunOnSta(() =>
        {
            if (TryGetActiveInstance() is not { } app || FindOpenPresentation(app, presentationPath) is not { } prs) return;
            try { if ((int)prs.Windows.Count > 0) prs.Windows[1].Activate(); } catch { }
        });
    }

    public IReadOnlyList<PptPresentation> GetOpenPresentations()
        => RunOnSta(() =>
        {
            dynamic? pptApp = TryGetActiveInstance();
            if (pptApp is null) return Array.Empty<PptPresentation>();

            var list = new List<PptPresentation>();
            foreach (dynamic prs in pptApp.Presentations)
            {
                try { list.Add(new PptPresentation((string)prs.Name, (string)prs.FullName, (int)prs.Slides.Count)); }
                catch { }
            }
            return (IReadOnlyList<PptPresentation>)list;
        });

    // ── 분석 ──────────────────────────────────────────────────────

    public PresentationAnalysis AnalyzePresentation(
        string presentationPath,
        IProgress<SlideAnalysisProgress>? slideProgress = null,
        CancellationToken cancellationToken = default)
        => RunOnSta(() =>
        {
            var rules  = PptRules.Current;
            dynamic pptApp = GetOrCreateInstance();

            // 이미 열려 있으면 그 인스턴스 사용 (미저장 변경 반영)
            // 열려 있지 않으면 읽기 전용으로 새로 열기
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing
                ?? OpenOwned(pptApp, presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                var slides = new List<SlideListItem>();
                var shapes = new List<PptSlideInfo>();
                var fonts  = new List<PptFontInfo>();

                int totalSlides = (int)prs.Slides.Count;

                // ── Throttle 도구 (STA 스레드 전용) ──────────────────
                var batchShapes = new List<PptSlideInfo>(20);
                var batchFonts  = new List<PptFontInfo>(20);
                var sw = Stopwatch.StartNew();

                void FlushBatch(int slideIdx)
                {
                    if (batchShapes.Count == 0 && batchFonts.Count == 0) return;
                    slideProgress?.Report(new SlideAnalysisProgress(
                        AnalysisProgressKind.ShapeBatch, slideIdx, totalSlides,
                        ShapeBatch: batchShapes.ToList(),
                        FontBatch:  batchFonts.ToList()));
                    batchShapes.Clear();
                    batchFonts.Clear();
                    sw.Restart();
                }

                foreach (dynamic slide in prs.Slides)
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    int    slideIdx      = (int)slide.SlideIndex;
                    string slideTitle    = "";
                    int    overflowCount = 0;
                    int    shapeCount    = 0;

                    // ★ Skeleton: 슬라이드 진입 즉시 보고
                    slideProgress?.Report(new SlideAnalysisProgress(
                        AnalysisProgressKind.SlideStart, slideIdx, totalSlides));

                    foreach (dynamic shape in FlattenShapes(slide.Shapes))
                    {
                        cancellationToken.ThrowIfCancellationRequested();

                        // ── 표(Table) 처리 ──
                        try
                        {
                            if ((int)shape.HasTable == MsoTrue)
                            {
                                string tableName = (string)shape.Name;
                                dynamic table = shape.Table;
                                int rows = (int)table.Rows.Count;
                                int cols = (int)table.Columns.Count;

                                for (int r = 1; r <= rows; r++)
                                for (int c = 1; c <= cols; c++)
                                {
                                    try
                                    {
                                        dynamic cell  = table.Cell(r, c);
                                        dynamic ctf   = cell.Shape.TextFrame2;
                                        string  ctext = (string)ctf.TextRange.Text;
                                        string  cellName = $"{tableName} [R{r}C{c}]";

                                        PptFontInfo? cellFont = null;
                                        try
                                        {
                                            string cfn = (string)ctf.TextRange.Font.Name;
                                            float  csz = (float)ctf.TextRange.Font.Size;
                                            bool   cb  = (int)ctf.TextRange.Font.Bold == MsoTrue;
                                            string cp  = string.IsNullOrWhiteSpace(ctext) ? "(빈 셀)"
                                                : ctext[..Math.Min(40, ctext.Length)].Replace('\r', ' ').Replace('\n', ' ');
                                            cellFont = new PptFontInfo(slideIdx, cellName, cp,
                                                cfn, (float)Math.Round(csz, 1), cb,
                                                rules.AllowedFontsSet.Contains(cfn));
                                            fonts.Add(cellFont);
                                            batchFonts.Add(cellFont);
                                        }
                                        catch { }

                                        if (string.IsNullOrWhiteSpace(ctext))
                                        {
                                            var emptyCell = new PptSlideInfo(slideIdx, cellName, "", "(빈 셀)",
                                                0f, 0f, 0, false) { IsEmpty = true };
                                            shapes.Add(emptyCell);
                                            batchShapes.Add(emptyCell);
                                            continue;
                                        }

                                        float cbH = 0f, ccH = 0f; int cln = 0; float cfs = 0f;
                                        try { cbH = (float)Math.Round((float)ctf.TextRange.BoundHeight, 1); } catch { }
                                        try { ccH = (float)Math.Round((float)cell.Shape.Height, 1); }         catch { }
                                        try { cln = (int)ctf.TextRange.Lines.Count; }                         catch { }
                                        try { cfs = (float)Math.Round((float)ctf.TextRange.Font.Size, 1); }   catch { }

                                        bool cov = cbH > ccH + rules.OverflowTolerance;
                                        if (cov) overflowCount++;

                                        string cprev = ctext[..Math.Min(60, ctext.Length)]
                                            .Replace('\r', ' ').Replace('\n', ' ');
                                        var cellShape = new PptSlideInfo(slideIdx, cellName, ctext, cprev,
                                            cbH, ccH, cln, cov, cfs)
                                        {
                                            MaxLineHw = CalcMaxLineHw(ctext),
                                            HasBullet = ReadHasBullet(ctf),
                                        };
                                        shapes.Add(cellShape);
                                        batchShapes.Add(cellShape);
                                        shapeCount++;
                                    }
                                    catch { }

                                    // ★ Throttle 체크 (표 셀 루프 내)
                                    if (batchShapes.Count >= 20 || sw.ElapsedMilliseconds >= 33)
                                        FlushBatch(slideIdx);
                                }
                                continue;
                            }
                        }
                        catch { }

                        // ── 이미지 shape 처리 ──
                        int shapeType = 0;
                        try { shapeType = (int)shape.Type; } catch { }
                        if ((int)shape.HasTextFrame != MsoTrue)
                        {
                            // 이미지 shape 수집 (msoLinkedPicture=11, msoPicture=13)
                            if (shapeType == 13 || shapeType == 11)
                            {
                                string imgName = (string)shape.Name;
                                float imgH = 0f;
                                try { imgH = (float)Math.Round((float)shape.Height, 1); } catch { }
                                var imgShape = new PptSlideInfo(slideIdx, imgName, "", "(이미지)",
                                    imgH, imgH, 0, false) { IsImage = true };
                                shapes.Add(imgShape);
                                batchShapes.Add(imgShape);
                            }
                            continue;
                        }

                        // ── 일반 텍스트 shape 처리 ──

                        var    tf        = shape.TextFrame2;
                        string text      = (string)tf.TextRange.Text;
                        string shapeName = (string)shape.Name;
                        bool   isEmpty   = string.IsNullOrWhiteSpace(text);

                        try
                        {
                            string fontName = (string)tf.TextRange.Font.Name;
                            float  fontSz   = (float)tf.TextRange.Font.Size;
                            bool   isBold   = (int)tf.TextRange.Font.Bold == MsoTrue;
                            bool   allowed  = rules.AllowedFontsSet.Contains(fontName);
                            string fprev    = isEmpty ? "(빈 상자)"
                                : text[..Math.Min(40, text.Length)].Replace('\r', ' ').Replace('\n', ' ');
                            var fontInfo = new PptFontInfo(slideIdx, shapeName, fprev,
                                fontName, (float)Math.Round(fontSz, 1), isBold, allowed);
                            fonts.Add(fontInfo);
                            batchFonts.Add(fontInfo);
                        }
                        catch { }

                        if (isEmpty)
                        {
                            var emptyShape = new PptSlideInfo(slideIdx, shapeName, "", "(빈 상자)",
                                0f, (float)Math.Round((float)shape.Height, 1),
                                0, false) { IsEmpty = true };
                            shapes.Add(emptyShape);
                            batchShapes.Add(emptyShape);
                            continue;
                        }

                        shapeCount++;

                        if (string.IsNullOrEmpty(slideTitle))
                        {
                            if (shapeName.Contains("Title", StringComparison.OrdinalIgnoreCase) ||
                                shapeName.Contains("제목", StringComparison.Ordinal))
                                slideTitle = text.Split('\r', '\n')[0];
                        }
                        if (string.IsNullOrEmpty(slideTitle))
                            slideTitle = text.Split('\r', '\n')[0];

                        float boundH    = (float)tf.TextRange.BoundHeight;
                        float boxH      = (float)shape.Height;
                        int   lineCount = (int)tf.TextRange.Lines.Count;
                        bool  overflow  = boundH > boxH + rules.OverflowTolerance;
                        if (overflow) overflowCount++;

                        float fontSize = 0f;
                        try { fontSize = (float)Math.Round((float)tf.TextRange.Font.Size, 1); } catch { }

                        string preview = text[..Math.Min(60, text.Length)]
                            .Replace('\r', ' ').Replace('\n', ' ');

                        var shapeInfo = new PptSlideInfo(slideIdx, shapeName, text, preview,
                            (float)Math.Round(boundH, 1), (float)Math.Round(boxH, 1),
                            lineCount, overflow, fontSize)
                        {
                            MaxLineHw = CalcMaxLineHw(text),
                            HasBullet = ReadHasBullet(tf),
                        };
                        shapes.Add(shapeInfo);
                        batchShapes.Add(shapeInfo);

                        // ★ Throttle 체크 (shape 루프)
                        if (batchShapes.Count >= 20 || sw.ElapsedMilliseconds >= 33)
                            FlushBatch(slideIdx);
                    }

                    // ★ 슬라이드 마지막 batch flush
                    FlushBatch(slideIdx);

                    if (slideTitle.Length > 30)
                        slideTitle = slideTitle[..27] + "...";

                    var slideItem = new SlideListItem(slideIdx, slideTitle, shapeCount, overflowCount);
                    slides.Add(slideItem);

                    // ★ SlideCompleted: skeleton → 실제 항목
                    slideProgress?.Report(new SlideAnalysisProgress(
                        AnalysisProgressKind.SlideCompleted, slideIdx, totalSlides,
                        Slide: slideItem));
                }

                return new PresentationAnalysis(slides, shapes, fonts);
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    // ── Markdown 내보내기 ────────────────────────────────────────

    private sealed record MarkdownParagraph(string Text, int Indent, bool HasBullet);
    private sealed record MarkdownPart(
        string Name, float Top, float Left,
        IReadOnlyList<MarkdownParagraph>? Paragraphs = null,
        IReadOnlyList<IReadOnlyList<string>>? Table = null);

    /// <summary>
    /// 그룹 도형을 반드시 재귀적으로 순회한다. 이 순서는 PowerPoint의 그룹 항목 순서를
    /// 보존하므로 카드형 슬라이드의 제목·문제점·성과물이 뒤섞이지 않는다.
    /// </summary>
    public MarkdownExportResult ExportMarkdown(string presentationPath, string outputPath,
        CancellationToken cancellationToken = default)
        => RunOnSta(() =>
        {
            if (string.IsNullOrWhiteSpace(outputPath))
                throw new ArgumentException("Markdown 출력 경로가 없습니다.", nameof(outputPath));

            outputPath = Path.GetFullPath(outputPath);
            Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);

            var assetDirectoryName = Path.GetFileNameWithoutExtension(outputPath) + "_assets";
            var assetDirectory = Path.Combine(Path.GetDirectoryName(outputPath)!, assetDirectoryName);
            Directory.CreateDirectory(assetDirectory);

            dynamic pptApp = GetOrCreateInstance();
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing ?? OpenOwned(pptApp, presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                var markdown = new StringBuilder();
                var warnings = new List<string>();
                markdown.AppendLine($"# {Path.GetFileNameWithoutExtension(presentationPath)}");
                markdown.AppendLine();
                markdown.AppendLine($"- 원본: `{Path.GetFileName(presentationPath)}`");
                markdown.AppendLine($"- 슬라이드 수: {(int)prs.Slides.Count}");
                markdown.AppendLine("- 생성: BckPPT PowerPoint 구조 추출");

                for (int slideIndex = 1; slideIndex <= (int)prs.Slides.Count; slideIndex++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    dynamic slide = prs.Slides[slideIndex];
                    var parts = new List<MarkdownPart>();
                    CollectMarkdownParts(slide.Shapes, parts, warnings, slideIndex, cancellationToken);
                    var title = FindMarkdownTitle(parts, slideIndex);

                    markdown.AppendLine();
                    markdown.AppendLine("---");
                    markdown.AppendLine();
                    markdown.AppendLine($"## 슬라이드 {slideIndex:00}. {EscapeMarkdown(title)}");
                    markdown.AppendLine();

                    string imageName = $"slide-{slideIndex:00}.png";
                    string imagePath = Path.Combine(assetDirectory, imageName);
                    try
                    {
                        slide.Export(imagePath, "PNG", 1920, 1080);
                        markdown.AppendLine($"![슬라이드 {slideIndex:00} 미리보기](<{assetDirectoryName}/{imageName}>)");
                        markdown.AppendLine();
                    }
                    catch (Exception ex)
                    {
                        warnings.Add($"슬라이드 {slideIndex:00}: 렌더 이미지 생성 실패 ({ex.Message})");
                    }

                    AppendMarkdownParts(markdown, parts, title);
                }

                if (warnings.Count > 0)
                {
                    markdown.AppendLine();
                    markdown.AppendLine("---");
                    markdown.AppendLine();
                    markdown.AppendLine("## 추출 경고");
                    markdown.AppendLine();
                    foreach (var warning in warnings.Distinct())
                        markdown.AppendLine($"- {EscapeMarkdown(warning)}");
                }

                File.WriteAllText(outputPath, markdown.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
                return new MarkdownExportResult(outputPath, (int)prs.Slides.Count, warnings.Count);
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    private static void CollectMarkdownParts(dynamic shapes, List<MarkdownPart> parts,
        List<string> warnings, int slideIndex, CancellationToken cancellationToken)
    {
        foreach (dynamic shape in shapes)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int shapeType = 0;
            try { shapeType = (int)shape.Type; } catch { }
            if (shapeType == 6) // msoGroup
            {
                try { CollectMarkdownParts(shape.GroupItems, parts, warnings, slideIndex, cancellationToken); }
                catch { warnings.Add($"슬라이드 {slideIndex:00}: 그룹 도형을 읽지 못했습니다."); }
                continue;
            }

            string name = "도형";
            float top = 0, left = 0;
            try { name = (string)shape.Name; } catch { }
            try { top = (float)shape.Top; left = (float)shape.Left; } catch { }

            try
            {
                if ((int)shape.HasTable == MsoTrue)
                {
                    dynamic table = shape.Table;
                    var rows = new List<IReadOnlyList<string>>();
                    for (int r = 1; r <= (int)table.Rows.Count; r++)
                    {
                        var row = new List<string>();
                        for (int c = 1; c <= (int)table.Columns.Count; c++)
                        {
                            string value = "";
                            try { value = ((string)table.Cell(r, c).Shape.TextFrame2.TextRange.Text).Trim(); } catch { }
                            row.Add(value.Replace('\r', ' ').Replace('\n', ' ').Replace("|", "\\|"));
                        }
                        rows.Add(row);
                    }
                    parts.Add(new MarkdownPart(name, top, left, Table: rows));
                    continue;
                }
            }
            catch { warnings.Add($"슬라이드 {slideIndex:00}: 표 '{name}'을 읽지 못했습니다."); }

            bool hasText = false;
            try { hasText = (int)shape.HasTextFrame == MsoTrue; } catch { }
            if (hasText)
            {
                var paragraphs = ReadMarkdownParagraphs(shape);
                if (paragraphs.Count > 0)
                    parts.Add(new MarkdownPart(name, top, left, paragraphs));
                continue;
            }

            // 그림·차트·SmartArt는 슬라이드 PNG가 보존한다. Markdown에는 명시적으로 경고를 남긴다.
            bool isVisual = shapeType is 11 or 13;
            try { isVisual |= (int)shape.HasChart == MsoTrue; } catch { }
            if (isVisual)
                warnings.Add($"슬라이드 {slideIndex:00}: '{name}'의 시각 요소는 슬라이드 미리보기 PNG에 보존했습니다.");
        }
    }

    private static List<MarkdownParagraph> ReadMarkdownParagraphs(dynamic shape)
    {
        var result = new List<MarkdownParagraph>();
        try
        {
            dynamic tf = shape.TextFrame2;
            int count = (int)tf.TextRange.Paragraphs.Count;
            for (int index = 1; index <= count; index++)
            {
                dynamic paragraph = tf.TextRange.Paragraphs(index, 1);
                string text = ((string)paragraph.Text).Trim('\r', '\n', '\v', ' ');
                if (string.IsNullOrWhiteSpace(text)) continue;
                int indent = 0;
                bool bullet = false;
                try { indent = Math.Max(0, (int)paragraph.ParagraphFormat.IndentLevel - 1); } catch { }
                try { bullet = (int)paragraph.ParagraphFormat.Bullet.Visible == MsoTrue; } catch { }
                result.Add(new MarkdownParagraph(text, indent, bullet));
            }
        }
        catch { }
        return result;
    }

    private static string FindMarkdownTitle(IReadOnlyList<MarkdownPart> parts, int slideIndex)
    {
        var candidate = parts
            .Where(p => p.Paragraphs is { Count: > 0 })
            .OrderBy(p => p.Top).ThenBy(p => p.Left)
            .SelectMany(p => p.Paragraphs!)
            .Select(p => p.Text)
            .FirstOrDefault(text => text.Length > 2 && !Regex.IsMatch(text, @"^(No\.\s*\d+|\d+)$", RegexOptions.IgnoreCase));
        return candidate ?? $"슬라이드 {slideIndex}";
    }

    private static void AppendMarkdownParts(StringBuilder markdown, IReadOnlyList<MarkdownPart> parts, string title)
    {
        string? pendingNumber = null;
        var pendingHeading = new List<string>();
        bool skippedTitle = false;

        void FlushHeading()
        {
            if (pendingNumber is null) return;
            var heading = string.Join(" ", pendingHeading).Trim();
            markdown.AppendLine(string.IsNullOrWhiteSpace(heading)
                ? $"### {EscapeMarkdown(pendingNumber)}"
                : $"### {EscapeMarkdown(pendingNumber)}. {EscapeMarkdown(heading)}");
            markdown.AppendLine();
            pendingNumber = null;
            pendingHeading.Clear();
        }

        foreach (var part in parts)
        {
            if (part.Table is { Count: > 0 } table)
            {
                FlushHeading();
                int columns = table.Max(row => row.Count);
                var normalized = table.Select(row => row.Concat(Enumerable.Repeat("", columns - row.Count)).ToList()).ToList();
                markdown.AppendLine("| " + string.Join(" | ", normalized[0]) + " |");
                markdown.AppendLine("| " + string.Join(" | ", Enumerable.Repeat("---", columns)) + " |");
                foreach (var row in normalized.Skip(1)) markdown.AppendLine("| " + string.Join(" | ", row) + " |");
                markdown.AppendLine();
                continue;
            }
            if (part.Paragraphs is null) continue;
            foreach (var paragraph in part.Paragraphs)
            {
                var text = paragraph.Text;
                if (!skippedTitle && string.Equals(text, title, StringComparison.Ordinal))
                {
                    skippedTitle = true;
                    continue;
                }
                if (Regex.IsMatch(text, @"^No\.\s*\d+", RegexOptions.IgnoreCase))
                {
                    FlushHeading();
                    pendingNumber = text;
                    continue;
                }
                if (pendingNumber is not null && !IsCardSectionLabel(text))
                {
                    pendingHeading.Add(text);
                    continue;
                }
                FlushHeading();
                // 카드 순번은 No. 표기와 중복되므로 본문에서는 생략한다.
                if (Regex.IsMatch(text, @"^\d{1,2}$")) continue;
                string indentation = new(' ', paragraph.Indent * 2);
                markdown.AppendLine($"{indentation}- {EscapeMarkdown(text)}");
            }
            markdown.AppendLine();
        }
        FlushHeading();
    }

    private static bool IsCardSectionLabel(string text)
        => text.Trim() is "문제점" or "도출 성과물" or "추진 내용" or "핵심 내용" or "기대효과" or "기대 효과";

    private static string EscapeMarkdown(string value)
        => value.Replace("\\", "\\\\").Replace("*", "\\*").Replace("_", "\\_").Replace("[", "\\[").Replace("]", "\\]");

    // ── PDF 내보내기 ──────────────────────────────────────────────

    private const int PpFixedFormatTypePdf = 2;
    private const int PpFixedFormatIntentPrint = 2;
    private const int PpPrintOutputSlides = 1;
    private const int PpPrintAll = 1;
    private const int PpPrintSlideRange = 4;

    public static TimeSpan DefaultPdfTimeout { get; set; } = TimeSpan.FromMinutes(10);

    /// <summary>
    /// ExportAsFixedFormat(PDF·인쇄 품질)으로 내보낸다. SaveAs(…, 32)는 쪽 범위·숨긴 쪽을 고를 수 없고 품질(화면/인쇄)도
    /// 마지막 설정을 따라가서 쓰지 않는다. 이미 열린 문서(창 없이 남은 것 포함)는 그대로 내보내 저장 안 된 고침도 들어간다.
    /// 쪽을 고르면 PrintOptions.Ranges를 잠깐 바꾸고 되돌린다(그 문서의 저장 표시도 원래대로).
    /// </summary>
    public PdfExportResult ExportPdf(PdfExportRequest request)
    {
        string source = Path.GetFullPath(request.PresentationPath);
        string output = Path.GetFullPath(request.OutputPath);
        if (!string.Equals(Path.GetExtension(output), ".pdf", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("PDF 경로는 .pdf로 끝나야 합니다.");
        if (File.Exists(output) && !request.Overwrite)
            throw new IOException($"같은 이름의 PDF가 이미 있습니다: {output}. 덮어쓰려면 overwrite=true를 주세요.");
        Directory.CreateDirectory(Path.GetDirectoryName(output)!);

        return RunOnStaLong(() => OnThreadThatCanEnd(TryGetActiveInstance() is null, () =>
        {
            var watch = Stopwatch.StartNew();
            dynamic? app = TryGetActiveInstance();
            bool started = false;
            if (app is null)
            {
                var pptType = Type.GetTypeFromProgID("PowerPoint.Application")
                    ?? throw new InvalidOperationException("PowerPoint가 설치되어 있지 않습니다.");
                // 보이지 않게 띄운다. 끝에 끄므로 사용자 문서가 이 숨은 PowerPoint에 열려 갇히지 않는다.
                app = Activator.CreateInstance(pptType)!;
                started = true;
                PptDiagnosticLog.Event("pdf-started-powerpoint", new { source });
            }

            bool quit = false;
            string? note = null;
            dynamic? prs = null;
            bool ownedByUs = false;
            try
            {
                dynamic? existing = FindOpenPresentation(app, source);
                int windows = 0;
                bool unsaved = false;
                if (existing is not null)
                {
                    prs = existing;
                    try { windows = (int)existing.Windows.Count; } catch { }
                    try { unsaved = (int)existing.Saved != MsoTrue; } catch { }
                }
                else
                {
                    prs = OpenOwned(app, source, MsoTrue, MsoFalse, MsoFalse);
                    ownedByUs = true;
                }

                int total = (int)prs.Slides.Count;
                var chosen = request.Slides is { Count: > 0 }
                    ? request.Slides.Distinct().OrderBy(i => i).ToList()
                    : Enumerable.Range(1, total).ToList();
                var outOfRange = chosen.Where(i => i < 1 || i > total).ToList();
                if (outOfRange.Count > 0)
                    throw new ArgumentException($"없는 쪽 번호입니다: {string.Join(", ", outOfRange)} (문서는 {total}쪽).");
                var visible = chosen;
                if (!request.IncludeHidden)
                    visible = chosen.Where(i =>
                    {
                        try { return (int)prs.Slides[i].SlideShowTransition.Hidden != MsoTrue; } catch { return true; }
                    }).ToList();
                int hidden = chosen.Count - visible.Count;
                int pages = visible.Count;
                if (pages == 0)
                    throw new ArgumentException("고른 쪽이 모두 숨긴 쪽입니다. include_hidden=true로 다시 부르세요.");

                bool all = request.Slides is not { Count: > 0 } || chosen.Count == total;
                if (all)
                {
                    ExportFixedFormat(prs, output, request.IncludeHidden, null, PpPrintAll);
                }
                else
                {
                    ExportPdfRuns(prs, output, visible, request.IncludeHidden);
                }

                var info = new FileInfo(output);
                if (!info.Exists) throw new IOException("PowerPoint가 PDF를 만들지 않았습니다.");

                if (ownedByUs)
                {
                    SafeClose(prs);
                    prs = null;
                    if (!started && FindOpenPresentation(app, source) is not null)
                        note = "PowerPoint가 내보내려고 연 문서를 아직 닫지 않았습니다(창 없이 남음). 다음 bckppt 작업 때 다시 닫습니다.";
                }
                if (started) { (bool Quit, string? Note) q = QuitStartedPowerPoint(app); quit = q.Quit; note = q.Note; }

                return new PdfExportResult(output, pages, total, hidden, info.Length, watch.Elapsed,
                    FromOpenDocument: !ownedByUs, OpenWindows: windows, HadUnsavedChanges: unsaved,
                    StartedPowerPoint: started, QuitPowerPoint: quit, Note: note);
            }
            catch
            {
                if (ownedByUs && prs is not null) { try { SafeClose(prs); } catch { } }
                if (started) { try { QuitStartedPowerPoint(app); } catch { } }
                throw;
            }
        }), request.Timeout ?? DefaultPdfTimeout);
    }

    /// <summary>
    /// PowerPoint를 새로 띄울 일은 따로 만든 STA 스레드에서 하고 그 스레드를 끝낸다. COM 스레드(StaDispatcher)는 앱이 켜진 동안 끝나지 않아,
    /// 거기 남은 문서·도형 참조가 Quit 뒤에도 PowerPoint 프로세스를 붙잡는다(2026-12-17 실측: GC로도 다 놓지 못했고 3분 뒤에도 남았다).
    /// 스레드가 끝나면 참조가 모두 풀린다. 기다리는 동안 COM 스레드가 막혀 있으므로 작업 순서는 그대로다.
    /// </summary>
    private static T OnThreadThatCanEnd<T>(bool separate, Func<T> work)
    {
        if (!separate) return work();
        T result = default!;
        System.Runtime.ExceptionServices.ExceptionDispatchInfo? error = null;
        var (operation, caller, before) = (CurrentOperation, CurrentCaller, Owned.ToArray());
        var thread = new Thread(() =>
        {
            (CurrentOperation, CurrentCaller) = (operation, caller);
            try { result = work(); }
            catch (Exception ex) { error = System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(ex); }
        }) { Name = "COM-STA-once", IsBackground = true };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        // 끝내 닫지 못한 문서는 참조가 끊겨 다시 닫을 수 없다. 목록에 두면 작업마다 헛되이 다시 시도한다.
        foreach (var owned in Owned.Except(before).ToArray()) { LogOwned("close-abandoned", owned); Owned.Remove(owned); }
        error?.Throw();
        return result;
    }

    /// <summary>
    /// 고른 쪽만 내보낸다(slides는 숨긴 쪽을 이미 뺀 목록). PowerPoint는 PrintOptions.Ranges에 범위를 여럿 넣어도
    /// 첫 범위만 내보내므로(2026-11-19 확인), 이어진 쪽 묶음마다 따로 내보내 PdfPig로 합친다.
    /// 문서를 고치지 않는다 — 범위를 넣었던 PrintOptions는 되돌린다. 저장 표시는 범위를 바꾼 그 자리에서만 되돌린다:
    /// 내보내는 동안(길면 몇 분) 사용자가 고쳤는데 끝에 「저장됨」으로 바꾸면, 닫을 때 묻지 않아 고침을 잃는다.
    /// </summary>
    private static void ExportPdfRuns(dynamic prs, string output, IReadOnlyList<int> slides, bool includeHidden)
    {
        var runs = new List<(int From, int To)>();
        foreach (int i in slides)
        {
            if (runs.Count > 0 && runs[^1].To == i - 1) runs[^1] = (runs[^1].From, i);
            else runs.Add((i, i));
        }

        dynamic options = prs.PrintOptions;
        var oldRanges = new List<(int, int)>();
        int oldRangeType = PpPrintAll;
        try
        {
            oldRangeType = (int)options.RangeType;
            dynamic ranges = options.Ranges;
            for (int r = 1; r <= (int)ranges.Count; r++) oldRanges.Add(((int)ranges.Item(r).Start, (int)ranges.Item(r).End));
        }
        catch { }
        var parts = new List<string>();
        try
        {
            foreach (var (from, to) in runs)
            {
                string target = runs.Count == 1 ? output
                    : Path.Combine(Path.GetTempPath(), $"bckppt-pdf-{Guid.NewGuid():N}.pdf");
                if (runs.Count > 1) parts.Add(target);
                dynamic? range = null;
                KeepSavedFlag(prs, (Action)(() =>
                {
                    options.Ranges.ClearAll();
                    range = options.Ranges.Add(from, to);
                }));
                ExportFixedFormat(prs, target, includeHidden, range, PpPrintSlideRange);
            }
            if (runs.Count > 1)
                File.WriteAllBytes(output, UglyToad.PdfPig.Writer.PdfMerger.Merge(parts.ToArray()));
        }
        finally
        {
            foreach (var part in parts) { try { File.Delete(part); } catch { } }
            try
            {
                KeepSavedFlag(prs, (Action)(() =>
                {
                    options.Ranges.ClearAll();
                    foreach (var (from, to) in oldRanges) options.Ranges.Add(from, to);
                    options.RangeType = oldRangeType;
                }));
            }
            catch (Exception ex) { PptDiagnosticLog.Event("pdf-restore-ranges-failed", new { error = ex.GetBaseException().Message }); }
        }
    }

    /// <summary>문서 내용이 아닌 설정을 잠깐 바꾸는 일. 바로 앞에서 저장됨이 확실했을 때만 저장됨으로 되돌린다.</summary>
    private static void KeepSavedFlag(dynamic prs, Action change)
    {
        bool saved = false;
        try { saved = (int)prs.Saved == MsoTrue; } catch { }
        try { change(); }
        finally { if (saved) { try { prs.Saved = MsoTrue; } catch { } } }
    }

    /// <summary>
    /// ExportAsFixedFormat을 인자를 모두 채워 부른다. 이름 붙인 인자로 일부만 주면 늦은 바인딩이 형 변환에 실패한다
    /// ("Could not convert argument 4").
    /// </summary>
    private static void ExportFixedFormat(dynamic prs, string output, bool includeHidden, object? printRange, int rangeType, bool documentProperties = true)
    {
        prs.ExportAsFixedFormat(output, PpFixedFormatTypePdf, PpFixedFormatIntentPrint,
            MsoFalse,                // FrameSlides
            1,                       // HandoutOrder: ppPrintHandoutVerticalFirst
            PpPrintOutputSlides,
            includeHidden ? MsoTrue : MsoFalse,
            printRange ?? new DispatchWrapper(null), // PrintRange: 이어진 한 묶음일 때만(null은 형 변환 실패라 빈 IDispatch로)
            rangeType,
            "",                      // SlideShowName
            documentProperties,      // IncludeDocProperties: 작성자·제목
            true,                    // KeepIRMSettings
            true,                    // DocStructureTags
            true,                    // BitmapMissingFonts
            false);                  // UseISO19005_1
    }

    /// <summary>
    /// BckPPT가 새로 띄운 PowerPoint를 끈다. PowerPoint는 한 프로세스라 그 사이 사용자가 열면 같은 것을 쓴다 —
    /// 문서가 있거나 창이 보이거나, 문서 수를 읽지 못해 알 수 없으면 끄지 않는다.
    /// </summary>
    private static (bool Quit, string? Note) QuitStartedPowerPoint(dynamic app)
    {
        RetryPendingCloses();   // 우리가 닫지 못한 문서를 사용자 문서로 세지 않게
        int count;
        bool visible;
        try { count = (int)app.Presentations.Count; visible = (int)app.Visible == MsoTrue; }
        catch (Exception ex)
        {
            PptDiagnosticLog.Event("pdf-powerpoint-kept", new { error = ex.GetBaseException().Message });
            return (false, "PowerPoint가 응답하지 않아 사용자 문서가 있는지 알 수 없어 끄지 않았습니다. 창 없이 남아 있을 수 있습니다.");
        }
        if (count == 0 && visible)
        {
            PptDiagnosticLog.Event("pdf-powerpoint-kept", new { presentations = 0, visible });
            return (false, "PowerPoint 창이 열려 있어 끄지 않았습니다.");
        }
        if (count > 0)
        {
            try { app.Visible = MsoTrue; } catch { }
            PptDiagnosticLog.Event("pdf-powerpoint-kept", new { presentations = count });
            return (false, $"내보내는 동안 PowerPoint에 다른 문서 {count}개가 열려 PowerPoint를 끄지 않고 창을 보이게 했습니다.");
        }
        try { app.Quit(); }
        catch (Exception ex)
        {
            PptDiagnosticLog.Event("pdf-powerpoint-kept", new { error = ex.GetBaseException().Message });
            return (false, "새로 띄운 PowerPoint를 끄지 못했습니다. 창 없이 남아 있을 수 있습니다.");
        }
        PptDiagnosticLog.Event("pdf-powerpoint-quit", new { });
        return (true, null);
    }

    // ── AutoFit (상세 결과 반환) ──────────────────────────────────

    public Task<AutoFitResult> AutoFitAsync(string presentationPath,
        IProgress<string>? progress = null)
        => Task.Run(() => RunOnSta(() =>
        {
            var rules  = PptRules.Current;
            dynamic pptApp = GetOrCreateInstance();
            dynamic prs = OpenOwned(pptApp,
                presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                var details = new List<AutoFitDetail>();
                foreach (dynamic slide in prs.Slides)
                {
                    int slideIdx = (int)slide.SlideIndex;
                    foreach (dynamic shape in slide.Shapes)
                    {
                        if ((int)shape.HasTextFrame != MsoTrue) continue;
                        if (!IsOverflowing(shape, rules)) continue;

                        string shapeName = (string)shape.Name;
                        float  origSize  = 0f;
                        try { origSize = GetFontSize(shape); } catch { }

                        progress?.Report($"슬라이드 {slideIdx} · {shapeName}");
                        bool trimmed = ApplyAutoFit(shape, rules);
                        float finalSize = 0f;
                        try { finalSize = GetFontSize(shape); } catch { }

                        details.Add(new AutoFitDetail(slideIdx, shapeName,
                            (float)Math.Round(origSize, 1),
                            (float)Math.Round(finalSize, 1),
                            trimmed));
                    }
                }
                SaveUnlessKept(prs);
                return new AutoFitResult(details.Count, details);
            }
            finally { SafeClose(prs); }
        }));

    public Task FixShapeAsync(string presentationPath, int slideIndex, string shapeName,
        IProgress<string>? progress = null)
        => Task.Run(() => RunOnSta(() =>
        {
            var rules  = PptRules.Current;
            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs   = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs)
                prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                dynamic slide = prs!.Slides[slideIndex];
                foreach (dynamic shape in slide.Shapes)
                {
                    if ((string)shape.Name != shapeName) continue;
                    if (!IsOverflowing(shape, rules)) break;
                    progress?.Report($"슬라이드 {slideIndex} · {shapeName} 수정 중...");
                    ApplyAutoFit(shape, rules);
                    break;
                }
                SaveUnlessKept(prs);
            }
            finally { if (ownedByUs) SafeClose(prs); }
        }));

    // ── Navigate ──────────────────────────────────────────────────

    public Task NavigateToShapeAsync(string presentationPath, int slideIndex, string shapeName)
        => Task.Run(async () =>
        {
            bool success = RunOnSta(() => TryNavigate(presentationPath, slideIndex, shapeName));
            if (success) return;
            OpenPptxInPowerPoint(presentationPath);
            await Task.Delay(2500);
            RunOnSta(() => TryNavigate(presentationPath, slideIndex, shapeName));
        });

    public void NavigateToSlide(string presentationPath, int slideIndex)
        => RunOnSta(() =>
        {
            dynamic? pptApp = TryGetActiveInstance();
            if (pptApp is null) return;
            foreach (dynamic win in pptApp.Windows)
            {
                string winPath;
                try { winPath = (string)win.Presentation.FullName; } catch { continue; }
                if (!string.Equals(winPath, presentationPath, StringComparison.OrdinalIgnoreCase)) continue;
                pptApp.Activate();
                win.Activate();
                win.View.GotoSlide(slideIndex);
                return;
            }
        });

    public void OpenPptxInPowerPoint(string filePath)
    {
        // 세션이 창 없이 열어 둔 문서면 창만 띄운다. 파일을 다시 열면 읽기 전용 사본이 생긴다.
        bool shown = RunOnSta(() =>
        {
            if (TryGetActiveInstance() is not { } app || FindOpenPresentation(app, filePath) is not { } prs) return false;
            if ((int)prs.Windows.Count == 0) prs.NewWindow();
            else prs.Windows[1].Activate();
            return true;
        });
        if (!shown) Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true });
    }

    /// <summary>
    /// 슬라이드 번호와 제목만 빠르게 읽는다. AnalyzePresentation은 모든 도형을 측정해
    /// 31MB·38장 착수보고 PPT에서 45초 제한을 넘겼다(2026-10-06 실측).
    /// 제목 개체가 없으면 위쪽(상단 80pt 안)에서 가장 위에 있는 텍스트를 제목으로 본다.
    /// </summary>
    public IReadOnlyList<PptFontInfo> ListSlideFonts(string presentationPath, int slideIndex)
        => RunOnSta(() =>
        {
            var allowed = PptRules.Current.AllowedFontsSet;
            dynamic pptApp = GetOrCreateInstance();
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing ?? OpenOwned(pptApp, presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                var result = new List<PptFontInfo>();
                // 글자 묶음(run)마다 글꼴을 본다. 상자 전체 글꼴은 섞여 있으면 빈 값이라 찾기에서 빠진다.
                void Collect(dynamic textRange, string name)
                {
                    var seen = new HashSet<(string, float, bool)>();
                    int runCount = (int)textRange.Runs.Count;
                    for (int ri = 1; ri <= runCount; ri++)
                    {
                        try
                        {
                            dynamic run = textRange.Runs[ri];
                            string text = (string)run.Text;
                            if (string.IsNullOrWhiteSpace(text)) continue;
                            string font = (string)run.Font.Name;
                            float size = (float)Math.Round((float)run.Font.Size, 1);
                            bool bold = (int)run.Font.Bold == MsoTrue;
                            if (!seen.Add((font, size, bold))) continue;
                            string preview = text.Trim().Replace('\r', ' ').Replace('\n', ' ');
                            result.Add(new PptFontInfo(slideIndex, name, preview[..Math.Min(40, preview.Length)],
                                font, size, bold, allowed.Contains(font)));
                        }
                        catch { }
                    }
                }

                List<(dynamic Shape, IReadOnlyList<string> Path)> entries = FlattenShapesWithPath(prs.Slides[slideIndex].Shapes);
                foreach (var (shape, path) in entries)
                {
                    try
                    {
                        string name = string.Join("/", path.Append((string)shape.Name));
                        if ((int)shape.HasTable == MsoTrue)
                        {
                            dynamic table = shape.Table;
                            for (int r = 1; r <= (int)table.Rows.Count; r++)
                            for (int c = 1; c <= (int)table.Columns.Count; c++)
                                try { Collect(table.Cell(r, c).Shape.TextFrame2.TextRange, $"{name} [R{r}C{c}]"); } catch { }
                        }
                        else if ((int)shape.HasTextFrame == MsoTrue)
                            Collect(shape.TextFrame2.TextRange, name);
                    }
                    catch { }
                }
                return (IReadOnlyList<PptFontInfo>)result;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    public IReadOnlyList<(int Index, string Title)> ListSlides(string presentationPath)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing ?? OpenOwned(pptApp, presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                var result = new List<(int, string)>();
                foreach (dynamic slide in prs.Slides)
                    result.Add(((int)slide.SlideIndex, SlideTitle(slide)));
                return (IReadOnlyList<(int, string)>)result;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    /// <summary>제목 개체의 글. 없으면 위쪽(상단 80pt 안)에서 가장 위에 있는 글. 80자까지.</summary>
    private static string SlideTitle(dynamic slide)
    {
        string title = "";
        try
        {
            if ((int)slide.Shapes.HasTitle == MsoTrue)
                title = (string)slide.Shapes.Title.TextFrame2.TextRange.Text;
        }
        catch { }
        if (string.IsNullOrWhiteSpace(title))
        {
            float best = 80f;
            foreach (dynamic shape in slide.Shapes)
            {
                try
                {
                    if ((int)shape.HasTextFrame != MsoTrue || (float)shape.Top >= best) continue;
                    string text = (string)shape.TextFrame2.TextRange.Text;
                    if (string.IsNullOrWhiteSpace(text)) continue;
                    (best, title) = ((float)shape.Top, text);
                }
                catch { }
            }
        }
        title = title.Replace('\r', ' ').Replace('\v', ' ').Trim();
        return title.Length <= 80 ? title : title[..80];
    }

    /// <summary>
    /// 문서를 창 없이 열어 두고, 돌려받은 핸들을 해제할 때 닫는다. 이미 열려 있던 문서는 건드리지 않는다.
    /// 다른 API는 열린 문서를 찾아 재사용하므로, 큰 파일에서 호출마다 열고 닫는 비용이 사라진다.
    /// </summary>
    public IDisposable KeepOpen(string presentationPath, bool readOnly)
    {
        var handle = new OpenHandle();
        try
        {
            RunOnSta(() =>
            {
                dynamic app = GetOrCreateInstance();
                object prs = OpenOwned(app, Path.GetFullPath(presentationPath), readOnly ? MsoTrue : MsoFalse, MsoFalse, MsoFalse);
                var owned = Owned.Find(x => ReferenceEquals(x.Presentation, prs));
                if (owned is null) return;
                owned.Leases++;
                owned.Pending = false;
                owned.DeferredSave |= !readOnly;
                handle.Owned = owned;
                LogOwned("lease-acquired", owned, $"handle={handle.Id} readOnly={readOnly}");
                lock (HeldOpen) HeldOpen.Add(owned.Path);
                if (!readOnly) lock (KeptOpen) KeptOpen.Add(owned.Path);
            });
            return handle;
        }
        catch { handle.Dispose(); throw; } // Queued cleanup also covers a late Open after timeout.
    }

    /// <summary>열린 창에서 바로 작업 중인 문서. 저장하지 않고, 쓰기 전마다 사용자 조작을 확인한다.</summary>
    private static readonly HashSet<string> Watched = new(StringComparer.OrdinalIgnoreCase);

    private static bool IsWatched(dynamic prs)
    {
        string path = "";
        try { path = (string)prs.FullName; } catch { }
        lock (Watched) return Watched.Contains(path);
    }

    /// <summary>
    /// 사용자가 도형·글을 선택했으면 멈춘다. 쪽 이동(축소판 선택)은 괜찮다.
    /// 작업은 선택을 바꾸지 않으므로(도형 추가·복제는 선택하지 않는다) 선택이 생겼다면 사용자가 한 것이다.
    /// </summary>
    private static void CheckUserActivity(dynamic prs)
    {
        if (!IsWatched(prs)) return;
        int type = 0;
        try { if ((int)prs.Windows.Count > 0) type = (int)prs.Windows[1].Selection.Type; } catch { return; }
        if (type is 2 or 3) throw new PptUserInterventionException();   // ppSelectionShapes, ppSelectionText
    }

    public bool IsOpenInWindow(string presentationPath)
        => RunOnSta(() =>
        {
            if (TryGetActiveInstance() is not { } app || FindOpenPresentation(app, presentationPath) is not { } prs) return false;
            return (int)prs.Windows.Count > 0;
        });

    public IDisposable WatchUserActivity(string presentationPath)
    {
        string path = Path.GetFullPath(presentationPath);
        // 시작할 때 남아 있던 선택은 사용자가 이번 작업 중에 한 것이 아니므로 풀어 둔다.
        ClearSelection(path);
        lock (Watched) Watched.Add(path);
        return new WatchHandle(path);
    }

    public void ClearSelection(string presentationPath)
        => RunOnSta(() =>
        {
            // 도형·글 선택만 푼다. 쪽 선택(축소판)까지 풀면 지금 보고 있는 쪽을 읽을 수 없게 된다.
            if (TryGetActiveInstance() is { } app && FindOpenPresentation(app, presentationPath) is { } prs && (int)prs.Windows.Count > 0)
                try
                {
                    dynamic selection = prs.Windows[1].Selection;
                    if ((int)selection.Type is 2 or 3) selection.Unselect();
                }
                catch { }
        });

    private sealed class WatchHandle(string path) : IDisposable
    {
        private string? _path = path;
        public void Dispose()
        {
            if (Interlocked.Exchange(ref _path, null) is { } p) lock (Watched) Watched.Remove(p);
        }
    }

    /// <summary>바로 작업 중이면 새로 만든 쪽을 화면에 띄워 개체가 추가되는 것을 보게 한다.</summary>
    private static void ShowIfWatched(dynamic prs, int slideIndex)
    {
        if (!IsWatched(prs)) return;
        try { if ((int)prs.Windows.Count > 0) prs.Windows[1].View.GotoSlide(slideIndex); } catch { }
    }

    /// <summary>이 프로세스가 KeepOpen으로 열어 둔 문서(읽기 전용 포함). 정리할 때 건드리지 않는다.</summary>
    private static readonly HashSet<string> HeldOpen = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// 소유권이 기록된 작업 폴더·alsoPaths 문서만 재시도한다.
    /// 활성 핸들·사용자 창·미저장 변경을 보호한다. 다른 실행이 남긴 숨은 문서는 소유권을 입증할 수 없어 닫지 않는다.
    /// </summary>
    public IReadOnlyList<string> CloseOrphanedPresentations(string workDirectory, IEnumerable<string> alsoPaths)
    {
        var extra = new HashSet<string>(alsoPaths.Select(Path.GetFullPath), StringComparer.OrdinalIgnoreCase);
        string work = Path.TrimEndingDirectorySeparator(Path.GetFullPath(workDirectory)) + Path.DirectorySeparatorChar;
        return RunOnSta(() =>
        {
            var closed = new List<string>();
            foreach (var owned in Owned.ToArray())
            {
                if (owned.Leases > 0) continue;
                if (!owned.Path.StartsWith(work, StringComparison.OrdinalIgnoreCase) && !extra.Contains(owned.Path)) continue;
                owned.Pending = true;
                if (CloseOwned(owned)) closed.Add(Path.GetFileName(owned.Path));
            }
            // A hidden window or matching path alone is never proof of BckPPT ownership.
            return (IReadOnlyList<string>)closed;
        });
    }

    /// <summary>
    /// 세션이 열어 둔 쓰기용 문서. 편집마다 저장하지 않고 핸들을 놓을 때 한 번 저장한다.
    /// 27MB 착수보고 PPT를 카드 하나 채울 때마다 저장하니 한 번이 45초 COM 제한을 넘겼다(2026-10-06 실행 12).
    /// </summary>
    private static readonly HashSet<string> KeptOpen = new(StringComparer.OrdinalIgnoreCase);

    private static void SaveUnlessKept(dynamic prs)
    {
        // 바로 작업 중인 문서는 저장하지 않는다(저장은 사용자가 한다). 작업 뒤에도 사용자 조작을 확인한다.
        if (IsWatched(prs)) { CheckUserActivity(prs); return; }
        string path = "";
        try { path = (string)prs.FullName; } catch { }
        lock (KeptOpen) if (KeptOpen.Contains(path)) return;
        prs.Save();
    }

    private sealed class OpenHandle : IDisposable
    {
        public readonly string Id = Guid.NewGuid().ToString("N");
        public OwnedPresentation? Owned;
        private int _disposed;
        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
            void Close()
            {
                var owned = Owned;
                if (owned is null) return;
                Owned = null;
                owned.Leases--;
                LogOwned("lease-released", owned, $"handle={Id}");
                if (owned.Leases > 0) return;
                lock (KeptOpen) KeptOpen.Remove(owned.Path);
                lock (HeldOpen) HeldOpen.Remove(owned.Path);
                owned.Pending = true;
                CloseOwned(owned);
            }
            if (!StaDispatcher.Instance.IsHealthy)
            {
                PptDiagnosticLog.Event("close-queued", new { reason = "sta-unhealthy", handle = Id, document = Owned?.Id });
                StaDispatcher.Instance.Post(() => ExecuteLogged(() => { Close(); return true; }, Guid.NewGuid().ToString("N"), "OpenHandle.QueuedDispose"));
                return;
            }
            try { RunOnSta(Close); }
            catch (Exception ex)
            {
                PptDiagnosticLog.Event("close-queued", new { reason = "dispose-failed", handle = Id, document = Owned?.Id, error = ex.ToString() });
                StaDispatcher.Instance.Post(() => ExecuteLogged(() => { Close(); return true; }, Guid.NewGuid().ToString("N"), "OpenHandle.QueuedDispose"));
            }
        }
    }

    // ── 텍스트 치환 ───────────────────────────────────────────────

    public int ReplaceText(string presentationPath, string find, string replace,
        IReadOnlyList<(int slideIndex, string shapeName)>? targets = null)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs   = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs)
                prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                int count = 0;
                foreach (dynamic slide in prs!.Slides)
                    foreach (dynamic shape in slide.Shapes)
                    {
                        if ((int)shape.HasTextFrame != MsoTrue) continue;
                        int    si = (int)slide.SlideIndex;
                        string sn = (string)shape.Name;
                        if (targets is not null &&
                            !targets.Any(t => t.slideIndex == si && t.shapeName == sn)) continue;

                        string text = (string)shape.TextFrame2.TextRange.Text;
                        if (!text.Contains(find, StringComparison.OrdinalIgnoreCase)) continue;

                        foreach (dynamic para in shape.TextFrame2.TextRange.Paragraphs)
                        {
                            try
                            {
                                int runCount = (int)para.Runs.Count;
                                for (int ri = 1; ri <= runCount; ri++)
                                {
                                    dynamic run = para.Runs[ri];
                                    string rt = (string)run.Text;
                                    if (rt.Contains(find, StringComparison.OrdinalIgnoreCase))
                                    {
                                        run.Text = rt.Replace(find, replace, StringComparison.OrdinalIgnoreCase);
                                        count++;
                                    }
                                }
                            }
                            catch { }
                        }
                    }
                SaveUnlessKept(prs);
                return count;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    // ── 규칙 일괄 치환 ────────────────────────────────────────────

    public IReadOnlyList<(int SlideIndex, string ShapeName, string OldText, string NewText)>
        ApplyRules(string presentationPath, IReadOnlyList<ReplaceRule> rules)
        => RunOnSta(() =>
        {
            if (rules.Count == 0) return Array.Empty<(int, string, string, string)>();

            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs   = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs)
                prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                var changed = new List<(int, string, string, string)>();
                foreach (dynamic slide in prs!.Slides)
                {
                    int slideIdx = (int)slide.SlideIndex;
                    foreach (dynamic shape in slide.Shapes)
                    {
                        if ((int)shape.HasTextFrame != MsoTrue) continue;
                        string shapeName = (string)shape.Name;
                        string oldText   = (string)shape.TextFrame2.TextRange.Text;
                        string newText   = oldText;

                        foreach (var rule in rules)
                        {
                            if (string.IsNullOrEmpty(rule.Find)) continue;
                            var cmp = rule.CaseSensitive
                                ? StringComparison.Ordinal
                                : StringComparison.OrdinalIgnoreCase;
                            if (!newText.Contains(rule.Find, cmp)) continue;

                            // run 단위 치환 (서식 보존)
                            foreach (dynamic para in shape.TextFrame2.TextRange.Paragraphs)
                            {
                                try
                                {
                                    int runCount = (int)para.Runs.Count;
                                    for (int ri = 1; ri <= runCount; ri++)
                                    {
                                        dynamic run = para.Runs[ri];
                                        string rt = (string)run.Text;
                                        if (rt.Contains(rule.Find, cmp))
                                            run.Text = rt.Replace(rule.Find, rule.Replace, cmp);
                                    }
                                }
                                catch { }
                            }
                            newText = newText.Replace(rule.Find, rule.Replace, cmp);
                        }

                        if (newText != oldText)
                            changed.Add((slideIdx, shapeName, oldText, newText));
                    }
                }
                if (changed.Count > 0) SaveUnlessKept(prs);
                return (IReadOnlyList<(int, string, string, string)>)changed;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    // ── 글꼴 정규화 ───────────────────────────────────────────────

    public int NormalizeFonts(string presentationPath)
        => RunOnSta(() =>
        {
            var rules  = PptRules.Current;
            dynamic pptApp = GetOrCreateInstance();
            dynamic prs = OpenOwned(pptApp,
                presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                int count = 0;
                foreach (dynamic slide in prs.Slides)
                    foreach (dynamic shape in slide.Shapes)
                    {
                        if ((int)shape.HasTextFrame != MsoTrue) continue;
                        foreach (dynamic para in shape.TextFrame2.TextRange.Paragraphs)
                        {
                            try
                            {
                                int runCount = (int)para.Runs.Count;
                                for (int ri = 1; ri <= runCount; ri++)
                                {
                                    dynamic run      = para.Runs[ri];
                                    string  fontName = (string)run.Font.Name;
                                    if (!rules.AllowedFontsSet.Contains(fontName))
                                    {
                                        run.Font.Name = rules.FallbackMapCI
                                            .GetValueOrDefault(fontName, rules.DefaultFontFallback);
                                        count++;
                                    }
                                }
                            }
                            catch { }
                        }
                    }
                SaveUnlessKept(prs);
                return count;
            }
            finally { SafeClose(prs); }
        });

    // ── 이미지 조회 ─────────────────────────────────────────────

    public record ImageShapeInfo(string Name, int ZOrder, float Width, float Height, float Left, float Top);

    public IReadOnlyList<ImageShapeInfo> GetImageShapes(string presentationPath, int slideIndex)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing
                ?? OpenOwned(pptApp, presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                dynamic slide = prs.Slides[slideIndex];
                var result = new List<ImageShapeInfo>();
                foreach (dynamic shape in slide.Shapes)
                {
                    int sType = (int)shape.Type;
                    if (sType == 13 || sType == 11) // msoPicture, msoLinkedPicture
                    {
                        result.Add(new ImageShapeInfo(
                            (string)shape.Name,
                            (int)shape.ZOrderPosition,
                            (float)Math.Round((float)shape.Width, 1),
                            (float)Math.Round((float)shape.Height, 1),
                            (float)Math.Round((float)shape.Left, 1),
                            (float)Math.Round((float)shape.Top, 1)));
                    }
                }
                return (IReadOnlyList<ImageShapeInfo>)result;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    // ── 이미지 교체 ─────────────────────────────────────────────

    /// <summary>위치(left, top)로 이미지 shape을 찾아 교체. zOrder 변동에 안전.</summary>
    public void ReplaceImage(string presentationPath, int slideIndex,
        float targetLeft, float targetTop, string newImagePath)
        => RunOnSta(() =>
        {
            newImagePath = Path.GetFullPath(newImagePath);
            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs)
                prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                dynamic slide = prs!.Slides[slideIndex];

                // 위치 기반으로 이미지 shape 찾기 (±2pt 허용)
                dynamic? target = null;
                foreach (dynamic shape in slide.Shapes)
                {
                    int sType = (int)shape.Type;
                    if (sType != 13 && sType != 11) continue;
                    float l = (float)shape.Left, t = (float)shape.Top;
                    if (Math.Abs(l - targetLeft) < 2f && Math.Abs(t - targetTop) < 2f)
                    {
                        target = shape;
                        break;
                    }
                }
                if (target is null) return;

                float left   = (float)target.Left;
                float top    = (float)target.Top;
                float width  = (float)target.Width;
                float height = (float)target.Height;

                target.Delete();

                dynamic newShape = slide.Shapes.AddPicture(
                    newImagePath, MsoFalse, MsoTrue, left, top, width, height);

                SaveUnlessKept(prs);
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    // ── Shape 텍스트 전체 교체 ────────────────────────────────────

    public void SetShapeText(string presentationPath, int slideIndex, string shapeName, string newText)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs   = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs)
                prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                dynamic slide = prs!.Slides[slideIndex];

                // 테이블 셀 이름 파싱: "Table 1 [R2C3]"
                var cellMatch = Regex.Match(shapeName, @"^(.+)\s+\[R(\d+)C(\d+)\]$");
                if (cellMatch.Success)
                {
                    string tableName = cellMatch.Groups[1].Value;
                    int    row       = int.Parse(cellMatch.Groups[2].Value);
                    int    col       = int.Parse(cellMatch.Groups[3].Value);
                    foreach (dynamic shape in MatchingShape(slide, shapeName))
                    {
                        if ((int)shape.HasTable != MsoTrue) break;
                        shape.Table.Cell(row, col).Shape.TextFrame2.TextRange.Text = newText;
                        break;
                    }
                }
                else
                {
                    foreach (dynamic shape in MatchingShape(slide, shapeName))
                    {
                        if ((int)shape.HasTextFrame != MsoTrue) break;

                        var    tf        = shape.TextFrame2;
                        var    tr        = tf.TextRange;
                        string origText  = (string)tr.Text;
                        var    newParas  = newText.Split('\r');
                        int    pCount    = (int)tr.Paragraphs.Count;

                        // ★ \v 포함 or 문단 수 불일치 → 전체 교체 fallback
                        if (origText.Contains('\v') || newParas.Length != pCount)
                        {
                            tr.Text = newText;
                            break;
                        }

                        for (int i = 0; i < pCount; i++)
                        {
                            dynamic para = tr.Paragraphs(i + 1, 1);

                            // 변경 없으면 COM 호출 생략
                            if ((string)para.Text == newParas[i]) continue;

                            // ── 백업 ──────────────────────────────────────────
                            var bulletVisible = para.ParagraphFormat.Bullet.Visible;
                            var bulletChar    = para.ParagraphFormat.Bullet.Character;
                            var indentLevel   = para.ParagraphFormat.IndentLevel;
                            var fontName      = para.Font.Name;
                            var fontSize      = para.Font.Size;

                            // ── 텍스트 교체 (순수 텍스트, \r 없음) ───────────
                            para.Text = newParas[i];

                            // ── 복원: Bullet 먼저, 다음 Indent (순서 필수) ───
                            para.ParagraphFormat.Bullet.Visible = bulletVisible;
                            if ((int)bulletVisible == MsoTrue)
                            {
                                try { para.ParagraphFormat.Bullet.Character = bulletChar; } catch { }
                            }
                            para.ParagraphFormat.IndentLevel = indentLevel;

                            // ── Font 최소 복원 (혼합 서식 초기화 방어) ────────
                            try { para.Font.Name = fontName; } catch { }
                            try { para.Font.Size = fontSize; } catch { }
                        }
                        break;
                    }
                }
                SaveUnlessKept(prs);
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    // ── 문단 단위 치환 ───────────────────────────────────────────

    /// <summary>
    /// 도형 이름으로 TextFrame2를 찾는다. 테이블 셀 이름("Table 1 [R2C3]")도 처리.
    /// SetShapeText·GetTextLineBreaks와 같은 규약을 쓴다.
    /// </summary>
    private static dynamic? ResolveTextFrame(dynamic slide, string shapeName)
    {
        var cellMatch = Regex.Match(shapeName, @"^(.+)\s+\[R(\d+)C(\d+)\]$");
        if (cellMatch.Success)
        {
            string tableName = cellMatch.Groups[1].Value;
            int    row       = int.Parse(cellMatch.Groups[2].Value);
            int    col       = int.Parse(cellMatch.Groups[3].Value);
            foreach (dynamic shape in MatchingShape(slide, shapeName))
            {
                if ((int)shape.HasTable != MsoTrue) break;
                return shape.Table.Cell(row, col).Shape.TextFrame2;
            }
            return null;
        }

        foreach (dynamic shape in MatchingShape(slide, shapeName))
        {
            if ((int)shape.HasTextFrame != MsoTrue) break;
            return shape.TextFrame2;
        }
        return null;
    }

    /// <summary>문단의 현재 글자색을 읽는다. 테마색이 걸려 있으면 함께 보관한다.</summary>
    private static ParagraphColorSnapshot ReadColor(
        dynamic para, int slideIndex, string shapeName, int paragraphIndex)
    {
        int rgb = 0, theme = 0;
        try { rgb   = (int)para.Font.Fill.ForeColor.RGB; }              catch { }
        try { theme = (int)para.Font.Fill.ForeColor.ObjectThemeColor; } catch { }
        return new ParagraphColorSnapshot(slideIndex, shapeName, paragraphIndex, rgb, theme);
    }

    public ParagraphEditResult SetParagraphTexts(
        string presentationPath,
        IReadOnlyList<ParagraphEdit> edits,
        bool markRed)
        => RunOnSta(() =>
        {
            var snapshots = new List<ParagraphColorSnapshot>();
            var failures  = new List<string>();

            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs   = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs)
                prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                CheckUserActivity(prs!);
                // 도형 단위로 묶어 Presentations.Open/Save를 한 번만 타게 한다.
                foreach (var group in edits.GroupBy(e => (e.SlideIndex, e.ShapeName)))
                {
                    dynamic slide = prs!.Slides[group.Key.SlideIndex];
                    dynamic? tf   = ResolveTextFrame(slide, group.Key.ShapeName);
                    if (tf is null)
                    {
                        failures.Add($"{group.Key.SlideIndex}쪽 [{group.Key.ShapeName}] — 도형을 찾지 못함");
                        continue;
                    }

                    dynamic tr = tf.TextRange;

                    // 적용 순서가 곧 인덱스 정합성이다.
                    //   1) 교체 — 문단 수를 바꾸지 않으므로 앞에서부터 해도 안전하다.
                    //   2) 삭제·삽입 — 뒤에서부터 한 번에 처리한다.
                    // 삭제와 삽입을 따로 돌리면 "p2 삭제 + p3 뒤 삽입"처럼 섞였을 때
                    // 뒤 작업이 밀린 인덱스를 보게 된다. 큰 인덱스부터 내려오면
                    // 아직 처리하지 않은 작업의 위치는 항상 그대로다.
                    var ordered = group
                        .Where(e => e.Kind == ParagraphEditKind.Replace)
                        .OrderBy(e => e.ParagraphIndex)
                        .Concat(group.Where(e => e.Kind != ParagraphEditKind.Replace)
                                     .OrderByDescending(e => e.ParagraphIndex));

                    foreach (var edit in ordered)
                    {
                        int paraNum = (int)tr.Paragraphs.Count;

                        // 빈 상자·빈 표 칸은 문단을 0개로 센다. 첫 문단 쓰기는 글 전체를 넣는 것으로 한다
                        // (전에는 "문단 수(0)와 어긋남"으로 빈 칸을 채우지 못했다, 2026-11-03).
                        if (paraNum == 0 && edit.Kind != ParagraphEditKind.Delete && edit.ParagraphIndex <= 1)
                        {
                            tr.Text = edit.NewText;
                            continue;
                        }

                        // 삽입의 인덱스 0은 "맨 앞에 넣기"를 뜻한다.
                        int lowest = edit.Kind == ParagraphEditKind.Insert ? 0 : 1;
                        if (edit.ParagraphIndex < lowest || edit.ParagraphIndex > paraNum)
                        {
                            failures.Add($"{edit.SlideIndex}쪽 [{edit.ShapeName}] " +
                                         $"문단 {edit.ParagraphIndex} — 문단 수({paraNum})와 어긋남");
                            continue;
                        }
                        try
                        {
                            switch (edit.Kind)
                            {
                                case ParagraphEditKind.Delete:
                                    tr.Paragraphs(edit.ParagraphIndex, 1).Delete();
                                    break;
                                case ParagraphEditKind.Insert:
                                    InsertParagraphAfter(tr, edit, markRed, snapshots);
                                    break;
                                default:
                                    ReplaceParagraph(tr, edit, markRed, snapshots);
                                    break;
                            }
                        }
                        catch (Exception ex)
                        {
                            failures.Add($"{edit.SlideIndex}쪽 [{edit.ShapeName}] " +
                                         $"문단 {edit.ParagraphIndex} — {ex.Message}");
                        }
                    }
                    TrimTrailingParagraphMarks(tr);
                }
                SaveUnlessKept(prs!);
            }
            finally { if (ownedByUs) SafeClose(prs); }

            return new ParagraphEditResult(snapshots, failures);
        });

    /// <summary>
    /// 상자 끝의 Enter(빈 마지막 문단)를 뗀다. COM의 Paragraphs.Count는 이 빈 문단을 세지 않아 지울 대상에서 빠지고,
    /// 남으면 세로 가운데 정렬 상자에서 글이 위로 올라간다(2026-10-07 착수보고 카드 제목: 템플릿 제목 끝에 Enter가 있었다).
    /// </summary>
    private static void TrimTrailingParagraphMarks(dynamic tr)
    {
        try
        {
            string text = (string)tr.Text;
            int keep = text.TrimEnd('\r').Length;
            if (keep == text.Length || keep == 0) return;
            tr.Characters(keep + 1, text.Length - keep).Delete();
        }
        catch { /* 못 떼도 내용은 맞다 */ }
    }

    /// <summary>기존 문단의 텍스트만 교체. Bullet → Indent → Font 순서 복원은 필수다.</summary>
    private static void ReplaceParagraph(
        dynamic tr, ParagraphEdit edit, bool markRed, List<ParagraphColorSnapshot> snapshots)
    {
        dynamic para = tr.Paragraphs(edit.ParagraphIndex, 1);

        // 문단 범위에는 끝의 \r이 포함되므로 비교 시 떼어낸다.
        string current = ((string)para.Text).TrimEnd('\r');
        if (current == edit.NewText && !markRed) return;

        var snap = ReadColor(para, edit.SlideIndex, edit.ShapeName, edit.ParagraphIndex);

        var bulletVisible = para.ParagraphFormat.Bullet.Visible;
        var bulletChar    = para.ParagraphFormat.Bullet.Character;
        var indentLevel   = para.ParagraphFormat.IndentLevel;
        var fontName      = para.Font.Name;
        var fontSize      = para.Font.Size;

        para.Text = edit.NewText;

        // 복원 순서를 바꾸면 불릿이 되살아나지 않는다.
        para.ParagraphFormat.Bullet.Visible = bulletVisible;
        if ((int)bulletVisible == MsoTrue)
        {
            try { para.ParagraphFormat.Bullet.Character = bulletChar; } catch { }
        }
        para.ParagraphFormat.IndentLevel = indentLevel;
        try { para.Font.Name = fontName; } catch { }
        try { para.Font.Size = fontSize; } catch { }

        if (markRed)
        {
            snapshots.Add(snap);
            // PowerPoint COM의 RGB는 BGR 순서다. 빨강은 0xFF0000이 아니라 255.
            try { tr.Paragraphs(edit.ParagraphIndex, 1).Font.Fill.ForeColor.RGB = 255; } catch { }
        }
    }

    /// <summary>
    /// 기준 문단 뒤에 새 문단을 삽입한다. InsertAfter/InsertBefore가 이웃 텍스트의 서식을
    /// 물려받으므로 정렬·글꼴·크기가 자동으로 보존된다.
    /// ParagraphIndex가 0이면 맨 앞에 넣는다 (지웠던 첫 문단을 되살릴 때).
    /// </summary>
    private static void InsertParagraphAfter(
        dynamic tr, ParagraphEdit edit, bool markRed, List<ParagraphColorSnapshot> snapshots)
    {
        dynamic inserted;
        dynamic neighbor;
        int     newIndex;

        if (edit.ParagraphIndex == 0)
        {
            neighbor = tr.Paragraphs(1, 1);
            inserted = neighbor.InsertBefore(edit.NewText + "\r");
            newIndex = 1;
        }
        else
        {
            neighbor = tr.Paragraphs(edit.ParagraphIndex, 1);
            // 마지막 문단은 끝에 \r이 없으므로 앞에 붙여야 한 문단이 더 생긴다.
            inserted = ((string)neighbor.Text).EndsWith('\r')
                ? neighbor.InsertAfter(edit.NewText + "\r")
                : neighbor.InsertAfter("\r" + edit.NewText);
            newIndex = edit.ParagraphIndex + 1;
        }

        if (!markRed) return;

        var neighborColor = ReadColor(neighbor, edit.SlideIndex, edit.ShapeName, newIndex);
        snapshots.Add(neighborColor);
        try { inserted.Font.Fill.ForeColor.RGB = 255; } catch { }
    }

    public void RestoreParagraphColors(
        string presentationPath, IReadOnlyList<ParagraphColorSnapshot> snapshots)
        => RunOnSta(() =>
        {
            if (snapshots.Count == 0) return;

            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs   = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs)
                prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                foreach (var group in snapshots.GroupBy(s => (s.SlideIndex, s.ShapeName)))
                {
                    dynamic slide = prs!.Slides[group.Key.SlideIndex];
                    dynamic? tf   = ResolveTextFrame(slide, group.Key.ShapeName);
                    if (tf is null) continue;

                    dynamic tr      = tf.TextRange;
                    int     paraNum = (int)tr.Paragraphs.Count;
                    foreach (var snap in group)
                    {
                        if (snap.ParagraphIndex < 1 || snap.ParagraphIndex > paraNum) continue;
                        try
                        {
                            dynamic fore = tr.Paragraphs(snap.ParagraphIndex, 1).Font.Fill.ForeColor;
                            // 테마색이 걸려 있던 문단은 RGB만 되돌리면 테마 연결이 끊긴다.
                            if (snap.ObjectThemeColor > 0) fore.ObjectThemeColor = snap.ObjectThemeColor;
                            else                           fore.RGB             = snap.Rgb;
                        }
                        catch { }
                    }
                }
                SaveUnlessKept(prs!);
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    public int DuplicateSlide(string presentationPath, int sourceSlideIndex, int insertAfterSlideIndex)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs) prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                int slideCount = (int)prs!.Slides.Count;
                if (sourceSlideIndex < 1 || sourceSlideIndex > slideCount)
                    throw new ArgumentOutOfRangeException(nameof(sourceSlideIndex));
                if (insertAfterSlideIndex < 0 || insertAfterSlideIndex > slideCount)
                    throw new ArgumentOutOfRangeException(nameof(insertAfterSlideIndex));
                CheckUserActivity(prs);
                dynamic duplicated = prs.Slides[sourceSlideIndex].Duplicate();
                int targetIndex = insertAfterSlideIndex + 1;
                duplicated.MoveTo(targetIndex);
                ShowIfWatched(prs, targetIndex);
                SaveUnlessKept(prs);
                return targetIndex;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    public int ImportSlide(string sourcePath, int sourceSlideIndex, string targetPath, int insertAfterSlideIndex)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? source = FindOpenPresentation(pptApp, sourcePath);
            dynamic? target = FindOpenPresentation(pptApp, targetPath);
            bool ownsSource = source is null;
            bool ownsTarget = target is null;
            if (ownsSource) source = OpenOwned(pptApp, sourcePath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                if (ownsTarget) target = OpenOwned(pptApp, targetPath, MsoFalse, MsoFalse, MsoFalse);
                if (sourceSlideIndex < 1 || sourceSlideIndex > (int)source!.Slides.Count)
                    throw new ArgumentOutOfRangeException(nameof(sourceSlideIndex));
                if (insertAfterSlideIndex < 0 || insertAfterSlideIndex > (int)target!.Slides.Count)
                    throw new ArgumentOutOfRangeException(nameof(insertAfterSlideIndex));
                source.Slides[sourceSlideIndex].Copy();
                dynamic pasted = target.Slides.Paste();
                var targetIndex = insertAfterSlideIndex + 1;
                pasted.MoveTo(targetIndex);
                SaveUnlessKept(target);
                return targetIndex;
            }
            finally
            {
                if (ownsTarget) SafeClose(target);
                if (ownsSource) SafeClose(source);
            }
        });

    /// <summary>
    /// 다른 파일의 쪽을 붙인다. 클립보드를 쓰지 않는다(InsertFromFile). 붙인 쪽은 대상 문서의 디자인을 따른다.
    /// 원본 파일이 창에 열려 있어도 디스크에 저장된 판을 읽는다.
    /// </summary>
    public (int First, int Count) ImportSlides(string sourcePath, int fromSlide, int toSlide, string targetPath, int insertAfterSlideIndex)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? target = FindOpenPresentation(pptApp, targetPath);
            bool ownsTarget = target is null;
            if (ownsTarget) target = OpenOwned(pptApp, targetPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                if (insertAfterSlideIndex < 0 || insertAfterSlideIndex > (int)target!.Slides.Count)
                    throw new ArgumentOutOfRangeException(nameof(insertAfterSlideIndex), $"after는 0~{(int)target!.Slides.Count} 사이여야 합니다.");
                CheckUserActivity(target);
                int count = (int)target.Slides.InsertFromFile(sourcePath, insertAfterSlideIndex, fromSlide, toSlide);
                ShowIfWatched(target, insertAfterSlideIndex + 1);
                SaveUnlessKept(target);
                return (insertAfterSlideIndex + 1, count);
            }
            finally { if (ownsTarget) SafeClose(target); }
        });

    /// <summary>쪽들을 지우고 지운 쪽의 (번호, 제목)을 돌려준다. 번호는 지우기 전 기준.</summary>
    public IReadOnlyList<(int Index, string Title)> DeleteSlides(string presentationPath, IReadOnlyCollection<int> slideIndexes)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs) prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                int slideCount = (int)prs!.Slides.Count;
                var targets = slideIndexes.Distinct().OrderByDescending(i => i).ToList();
                if (targets.Count == 0 || targets.Any(i => i < 1 || i > slideCount))
                    throw new ArgumentOutOfRangeException(nameof(slideIndexes), $"쪽 번호는 1~{slideCount} 사이여야 합니다.");
                if (targets.Count >= slideCount) throw new InvalidOperationException("모든 쪽을 지울 수는 없습니다.");
                CheckUserActivity(prs);
                var deleted = new List<(int, string)>();
                foreach (int index in targets)
                {
                    dynamic slide = prs.Slides[index];
                    deleted.Add((index, SlideTitle(slide)));
                    slide.Delete();
                }
                SaveUnlessKept(prs);
                deleted.Reverse();
                return (IReadOnlyList<(int, string)>)deleted;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    /// <summary>쪽을 newIndex 자리로 옮긴다(옮긴 뒤 그 쪽의 번호가 newIndex).</summary>
    public void MoveSlide(string presentationPath, int slideIndex, int newIndex)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs) prs = OpenOwned(pptApp, presentationPath, MsoFalse, MsoFalse, MsoFalse);
            try
            {
                int slideCount = (int)prs!.Slides.Count;
                if (slideIndex < 1 || slideIndex > slideCount || newIndex < 1 || newIndex > slideCount)
                    throw new ArgumentOutOfRangeException(nameof(newIndex), $"쪽 번호는 1~{slideCount} 사이여야 합니다.");
                CheckUserActivity(prs);
                prs.Slides[slideIndex].MoveTo(newIndex);
                ShowIfWatched(prs, newIndex);
                SaveUnlessKept(prs);
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    // ── 도형 목록·배치·서식 ──────────────────────────────────────
    // 주소는 모두 ShapeAddress 규약("이름", "이름#2", "그룹/이름")을 따른다.

    /// <summary>표의 칸 글(행마다 칸 배열). 병합된 칸은 합쳐진 칸마다 같은 글이 나온다.</summary>
    public IReadOnlyList<IReadOnlyList<string>> ReadTable(string presentationPath, int slideIndex, string address)
        => OnSlide(presentationPath, slideIndex, save: false, slide =>
        {
            dynamic shape = RequireShape(slide, slideIndex, address);
            if ((int)shape.HasTable != MsoTrue) throw new InvalidOperationException($"{slideIndex}쪽 '{address}'는 표가 아닙니다.");
            dynamic table = shape.Table;
            var rows = new List<IReadOnlyList<string>>();
            for (int r = 1; r <= (int)table.Rows.Count; r++)
            {
                var row = new List<string>();
                for (int c = 1; c <= (int)table.Columns.Count; c++)
                {
                    string text = "";
                    try { text = (string)table.Cell(r, c).Shape.TextFrame2.TextRange.Text; } catch { }
                    row.Add(text);
                }
                rows.Add(row);
            }
            return (IReadOnlyList<IReadOnlyList<string>>)rows;
        });

    /// <summary>슬라이드 하나의 작업을 열린 문서(없으면 직접 연 문서)에서 수행한다.</summary>
    private static T OnSlide<T>(string presentationPath, int slideIndex, bool save, Func<dynamic, T> work,
        [System.Runtime.CompilerServices.CallerMemberName] string caller = "")
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? prs   = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = prs is null;
            if (ownedByUs)
                prs = OpenOwned(pptApp, presentationPath, save ? MsoFalse : MsoTrue, MsoFalse, MsoFalse);
            try
            {
                if (save) CheckUserActivity(prs!);
                T result = work(prs!.Slides[slideIndex]);
                if (save) SaveUnlessKept(prs);
                return result;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        }, caller);

    /// <summary>그룹 안까지 펼친 도형 목록. 이름이 겹치면 주소에 "#n"을 붙여 구분한다.</summary>
    public IReadOnlyList<ShapeEntry> ListShapes(string presentationPath, int slideIndex)
    {
        var (entries, slideId) = OnSlide(presentationPath, slideIndex, save: false, slide =>
        {
            int slideId = 0;
            try { slideId = (int)slide.SlideID; } catch { }
            List<(dynamic Shape, IReadOnlyList<string> Path)> shapes = FlattenShapesWithPath(slide.Shapes);
            List<string> names = shapes.Select(s => (string)s.Shape.Name).ToList();
            var seen   = new Dictionary<string, int>();
            var result = new List<ShapeEntry>(shapes.Count);
            for (int i = 0; i < shapes.Count; i++)
            {
                dynamic shape = shapes[i].Shape;
                string  name  = names[i];
                seen[name] = seen.GetValueOrDefault(name) + 1;

                bool   hasText = false;
                string preview = "";
                try
                {
                    if ((int)shape.HasTextFrame == MsoTrue)
                    {
                        string text = (string)shape.TextFrame2.TextRange.Text;
                        hasText = text.Length > 0;
                        // 문단 경계를 남겨야 미리보기를 원문으로 착각하지 않는다(¶ 문단, ↵ Shift+Enter).
                        preview = text[..Math.Min(60, text.Length)].Replace("\r", " ¶ ").Replace("\v", " ↵ ");
                    }
                }
                catch { }

                int type = 0, id = 0, rows = 0, columns = 0;
                try { type = (int)shape.Type; } catch { }
                try { id = (int)shape.Id; } catch { }
                try
                {
                    if ((int)shape.HasTable == MsoTrue)
                        (rows, columns) = ((int)shape.Table.Rows.Count, (int)shape.Table.Columns.Count);
                }
                catch { }
                // 겹치는 이름은 "#n" 대신 Id 주소를 준다. "#n"은 다른 도형 이름을 바꾸면 밀려
                // 모델이 엉뚱한 상자를 고쳤다(2026-10-06 실측).
                int sameName = names.Count(n => n == name);
                string address = id > 0 ? ShapeAddress.FormatStable(name, sameName, id) : ShapeAddress.Format(name, seen[name], sameName);
                PictureInfo? picture = ReadPictureInfo(shape);
                result.Add(new ShapeEntry(
                    address, name, string.Join("/", shapes[i].Path), type,
                    (float)shape.Left, (float)shape.Top, (float)shape.Width, (float)shape.Height,
                    hasText, preview, id, rows, columns, picture));
            }
            return ((IReadOnlyList<ShapeEntry>)result, slideId);
        });
        // 원본 픽셀은 COM이 알려 주지 않는다. 디스크에 저장된 판에서 같은 쪽(SlideID)·도형(Id)을 찾아 읽는다.
        var pictureIds = entries.Where(e => e.Picture is not null && e.Id > 0).Select(e => e.Id).ToList();
        if (pictureIds.Count == 0 || slideId == 0) return entries;
        var pixels = PptxPictureReader.ReadPixelSizes(presentationPath, slideId, pictureIds);
        if (pixels.Count == 0) return entries;
        return entries.Select(e => e.Picture is { } p && pixels.TryGetValue(e.Id, out var px)
            ? e with { Picture = p with { PixelWidth = px.Width, PixelHeight = px.Height } } : e).ToList();
    }

    public void RenameShape(string presentationPath, int slideIndex, string address, string newName)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            RequireShape(slide, slideIndex, address).Name = newName;
            return true;
        });

    public void SetShapeGeometry(string presentationPath, int slideIndex, string address, ShapeGeometry geometry)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            dynamic shape = RequireShape(slide, slideIndex, address);
            // 좌우 반전된 도형은 너비를 바꾸면 Left가 밀리므로 크기를 먼저 바꾸고 위치를 다시 맞춘다.
            float left = (float)shape.Left, top = (float)shape.Top;
            if (geometry.Width  is float w) shape.Width  = w;
            if (geometry.Height is float h) shape.Height = h;
            shape.Left = geometry.Left ?? left;
            shape.Top  = geometry.Top  ?? top;
            return true;
        });

    public void DeleteShape(string presentationPath, int slideIndex, string address)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            RequireShape(slide, slideIndex, address).Delete();
            return true;
        });

    // ── 그림 ─────────────────────────────────────────────────────

    private const int MsoPicture = 13, MsoLinkedPicture = 11, MsoPlaceholder = 14;
    /// <summary>BckPPT가 넣은 그림의 원본 파일 경로를 적는 태그.</summary>
    private const string SourceTag = "BCKPPT_SOURCE";
    /// <summary>BckPPT가 마지막으로 정한 자리·자르기(「l,t,w,h;L,T,R,B」). 지금 값과 다르면 사용자가 손댄 그림이다.</summary>
    private const string PlacedTag = "BCKPPT_PLACED";
    private const string CreditTag = "BCKPPT_CREDIT", LicenseTag = "BCKPPT_LICENSE";

    private static void RecordPlaced(dynamic pic)
    {
        try
        {
            PictureInfo? info = ReadPictureInfo(pic);
            var state = new PlacedState(new BoxF((float)pic.Left, (float)pic.Top, (float)pic.Width, (float)pic.Height), info?.Crop ?? CropFractions.None);
            pic.Tags.Add(PlacedTag, state.Format());
        }
        catch { }
    }

    /// <summary>테두리·그림자를 옮긴다.</summary>
    private static void CopyLook(dynamic from, dynamic to)
    {
        try
        {
            if ((int)from.Line.Visible == MsoTrue)
            {
                to.Line.Visible = MsoTrue;
                to.Line.ForeColor.RGB = (int)from.Line.ForeColor.RGB;
                to.Line.Weight = (float)from.Line.Weight;
            }
        }
        catch { }
        try
        {
            if ((int)from.Shadow.Visible == MsoTrue)
            {
                dynamic a = from.Shadow, b = to.Shadow;
                b.Visible = MsoTrue;
                try { b.Style = (int)a.Style; } catch { }
                b.ForeColor.RGB = (int)a.ForeColor.RGB;
                b.Transparency = (float)a.Transparency;
                b.Blur = (float)a.Blur;
                b.OffsetX = (float)a.OffsetX;
                b.OffsetY = (float)a.OffsetY;
            }
        }
        catch { }
    }

    public IReadOnlyList<OpenPresentationInfo> ListWindowlessPresentations()
        => RunOnSta(() =>
        {
            var list = new List<OpenPresentationInfo>();
            if (TryGetActiveInstance() is not { } app) return (IReadOnlyList<OpenPresentationInfo>)list;
            foreach (dynamic prs in app.Presentations)
            {
                try
                {
                    if ((int)prs.Windows.Count > 0) continue;
                    object instance = prs;
                    if (Owned.Exists(x => ReferenceEquals(x.Presentation, instance))) continue;   // BckPPT가 작업용으로 연 것
                    string full = (string)prs.FullName;
                    if (((string)prs.Path).Length == 0) continue;
                    bool readOnly = false;
                    try { readOnly = (int)prs.ReadOnly == MsoTrue; } catch { }
                    list.Add(new OpenPresentationInfo((string)prs.Name, full, (int)prs.Slides.Count, false, true, readOnly));
                }
                catch { }
            }
            return (IReadOnlyList<OpenPresentationInfo>)list;
        });

    public Task<RenderedSlide?> RenderSlideAsync(string presentationPath, int slideIndex, float pixelsPerPoint)
        => Task.Run(() => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing ?? OpenOwned(pptApp, presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                float w = (float)prs.PageSetup.SlideWidth, h = (float)prs.PageSetup.SlideHeight;
                string file = Path.Combine(Path.GetTempPath(), $"bckppt_region_{slideIndex}_{Guid.NewGuid():N}.png");
                // 너무 크면 PowerPoint가 거절한다. 긴 변 8000px까지.
                float k = Math.Min(pixelsPerPoint, 8000f / Math.Max(w, h));
                prs.Slides[slideIndex].Export(file, "PNG", (int)Math.Round(w * k), (int)Math.Round(h * k));
                return (RenderedSlide?)new RenderedSlide(file, w, h);
            }
            catch { return (RenderedSlide?)null; }
            finally { if (ownedByUs) SafeClose(prs); }
        }));

    public void SetNotesParagraph(string presentationPath, int slideIndex, string marker, string text)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            dynamic? body = null;
            foreach (dynamic sh in slide.NotesPage.Shapes)
            {
                try { if ((int)sh.PlaceholderFormat.Type == 2) { body = sh; break; } } catch { }   // ppPlaceholderBody
            }
            if (body is null) throw new InvalidOperationException($"{slideIndex}쪽에 발표자 메모 칸이 없습니다.");
            dynamic tr = body.TextFrame.TextRange;
            string all = (string)tr.Text;
            var paragraphs = all.Length == 0 ? new List<string>() : all.Split('\r').ToList();
            int at = paragraphs.FindIndex(p => p.StartsWith(marker, StringComparison.Ordinal));
            if (text.Length == 0) { if (at >= 0) paragraphs.RemoveAt(at); }
            else if (at >= 0) paragraphs[at] = text;
            else paragraphs.Add(text);
            string next = string.Join("\r", paragraphs.Where((p, i) => p.Length > 0 || i < paragraphs.Count - 1));
            if (next != all) tr.Text = next;
            return true;
        });

    /// <summary>작은 그림을 큰 그림 위에 올릴 때 떠 보이게 하는 바깥 그림자.</summary>
    private static void ApplyShadow(dynamic pic)
    {
        dynamic sh = pic.Shadow;
        sh.Visible = MsoTrue;
        try { sh.Style = 2; } catch { }   // msoShadowStyleOuterShadow
        sh.ForeColor.RGB = 0;
        sh.Transparency = 0.6f;
        sh.Blur = 4f;
        sh.OffsetX = 1.5f;
        sh.OffsetY = 1.5f;
    }

    public PlacedPicture SetPictureCrop(string presentationPath, int slideIndex, string address, PictureCropRequest request)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            dynamic pic = RequireShape(slide, slideIndex, address);
            PictureInfo? read = ReadPictureInfo(pic);
            PictureInfo info = read ?? throw new InvalidOperationException($"「{address}」는 그림이 아닙니다.");
            var frame = new BoxF((float)pic.Left, (float)pic.Top, (float)pic.Width, (float)pic.Height);
            var (box, crop) = PictureFitter.Recrop(frame, info.FullWidth, info.FullHeight, info.Crop, request);
            int lockAspect = MsoTrue;
            try { lockAspect = (int)pic.LockAspectRatio; } catch { }
            pic.LockAspectRatio = MsoFalse;
            ApplyCrop(pic, box, crop);
            pic.LockAspectRatio = lockAspect;
            RecordPlaced(pic);
            string name = (string)pic.Name;
            int id = (int)pic.Id;
            List<(dynamic Shape, IReadOnlyList<string> Path)> flat = FlattenShapesWithPath(slide.Shapes);
            int same = flat.Count(s => (string)s.Shape.Name == name);
            PictureInfo? after = ReadPictureInfo(pic);
            return new PlacedPicture(name, ShapeAddress.FormatStable(name, same, id),
                (float)pic.Left, (float)pic.Top, (float)pic.Width, (float)pic.Height, after?.Crop ?? crop);
        });

    public PictureSource GetPictureSource(string presentationPath, int slideIndex, string address)
    {
        var (info, frame, slideId, shapeId) = OnSlide(presentationPath, slideIndex, save: false, slide =>
        {
            dynamic pic = RequireShape(slide, slideIndex, address);
            PictureInfo? read = ReadPictureInfo(pic);
            PictureInfo info = read ?? throw new InvalidOperationException($"「{address}」는 그림이 아닙니다.");
            int slideId = 0;
            try { slideId = (int)slide.SlideID; } catch { }
            BoxF frame = new((float)pic.Left, (float)pic.Top, (float)pic.Width, (float)pic.Height);
            int shapeId = (int)pic.Id;
            return (info, frame, slideId, shapeId);
        });
        float ratio = info.FullWidth / info.FullHeight;
        bool SameShape((int W, int H)? px) => px is { } p && p.H > 0 && Math.Abs((float)p.W / p.H / ratio - 1) < 0.03f;

        // ① 넣을 때 적어 둔 원본 파일. 비율이 다르면(파일이 바뀌었으면) 쓰지 않는다.
        if (info.SourcePath is { } src && Path.IsPathFullyQualified(src) && File.Exists(src))
        {
            var bytes = File.ReadAllBytes(src);
            using var ms = new MemoryStream(bytes);
            if (SameShape(PptxPictureReader.ReadImageSize(ms)))
                return new PictureSource(bytes, "원본 파일", src, info, frame);
        }
        // ② 디스크에 저장된 판의 그림. 저장 뒤 그림을 바꿨으면 비율로 거른다.
        if (slideId > 0 && PptxPictureReader.ReadImageBytes(presentationPath, slideId, shapeId) is { } saved)
        {
            using var ms = new MemoryStream(saved);
            if (SameShape(PptxPictureReader.ReadImageSize(ms)))
                return new PictureSource(saved, "저장된 문서의 그림", info.SourcePath, info, frame);
        }
        // ③ 복제본의 자르기를 풀어 PowerPoint로 뽑는다. 문서에 잠깐 도형이 생겼다 지워진다.
        string png = Path.Combine(Path.GetTempPath(), $"bckppt-picture-{Guid.NewGuid():N}.png");
        try
        {
            OnSlide(presentationPath, slideIndex, save: false, slide =>
            {
                dynamic pic = RequireShape(slide, slideIndex, address);
                dynamic dup = pic.Duplicate().Item(1);
                try
                {
                    dup.LockAspectRatio = MsoFalse;
                    // 긴 변 1200px(96dpi에서 900pt) 정도로 뽑는다.
                    float scale = 900f / Math.Max(info.FullWidth, info.FullHeight);
                    ApplyCrop(dup, new BoxF(0, 0, info.FullWidth * scale, info.FullHeight * scale), CropFractions.None);
                    dup.Export(png, 2);   // ppShapeFormatPNG
                }
                finally { dup.Delete(); }
                return true;
            });
            return new PictureSource(File.ReadAllBytes(png), "PowerPoint에서 뽑은 그림", info.SourcePath, info, frame);
        }
        finally { try { File.Delete(png); } catch { } }
    }

    public IReadOnlyList<PlacedPicture> PlacePictures(string presentationPath, int slideIndex, IReadOnlyList<PictureRequest> requests,
        string? replaceAddress = null, bool keepReplacedName = false, IReadOnlyCollection<string>? deleteAlso = null)
    {
        // 파일 확인과 픽셀 읽기는 COM 밖에서 한다.
        var files = requests.Select(r =>
        {
            string full = Path.GetFullPath(r.ImagePath);
            if (!File.Exists(full)) throw new FileNotFoundException($"그림 파일이 없습니다: {full}");
            (int Width, int Height)? px = null;
            try { using var s = File.OpenRead(full); px = PptxPictureReader.ReadImageSize(s); } catch (IOException) { }
            return (Full: full, Pixels: px);
        }).ToList();

        return OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            dynamic? old = replaceAddress is null ? null : RequireShape(slide, slideIndex, replaceAddress);
            string oldName = old is null ? "" : (string)old.Name;
            // 같이 지울 도형은 넣기 전에 모두 찾아 둔다(주소가 이름이면 새 그림과 헷갈릴 수 있다).
            var extra = new List<dynamic>();
            foreach (var a in deleteAlso ?? []) if (a != replaceAddress) extra.Add(RequireShape(slide, slideIndex, a));
            // 그룹 안 도형이면 그룹 자리(최상위 Z순서)에 넣는다.
            dynamic? anchor = old;
            if (old is not null) try { anchor = old.ParentGroup; } catch { }

            var added = new List<dynamic>();
            var crops = new List<CropFractions>();
            for (int i = 0; i < requests.Count; i++)
            {
                var r = requests[i];
                // 원래 크기로 넣고(-1) 그 비율로 맞춘다. 큰 그림은 PowerPoint가 쪽 크기로 줄여 넣지만 비율은 같다.
                dynamic pic = slide.Shapes.AddPicture(files[i].Full, MsoFalse, MsoTrue, r.Left, r.Top, -1f, -1f);
                added.Add(pic);
                float w0 = (float)pic.Width, h0 = (float)pic.Height;
                var (box, crop) = PictureFitter.Place(r, w0, h0);
                pic.LockAspectRatio = MsoFalse;
                ApplyCrop(pic, box, crop);
                pic.LockAspectRatio = MsoTrue;
                string? name = r.Name ?? (keepReplacedName && requests.Count == 1 && oldName.Length > 0 ? oldName : null);
                if (name is not null) pic.Name = name;
                // 원본 파일·넣은 자리·출처를 적어 둔다. list_shapes·picture_preview가 읽는다(보이지 않는 태그).
                try { pic.Tags.Add(SourceTag, r.RecordedSource ?? files[i].Full); } catch { }
                RecordPlaced(pic);
                if (!string.IsNullOrWhiteSpace(r.Credit)) try { pic.Tags.Add(CreditTag, r.Credit!.Trim()); } catch { }
                if (!string.IsNullOrWhiteSpace(r.License)) try { pic.Tags.Add(LicenseTag, r.License!.Trim()); } catch { }
                // 한 장을 바꿔 넣을 때는 원래 그림의 테두리·그림자를 이어받는다(inset을 바꿔도 모양이 남게).
                if (old is not null && requests.Count == 1 && r.Border is null && !r.Shadow) CopyLook(old, pic);
                if (r.Border is { } border)
                {
                    pic.Line.Visible = MsoTrue;
                    pic.Line.ForeColor.RGB = OleColor.FromHex(border.Color);
                    pic.Line.Weight = border.Width;
                }
                if (r.Shadow) ApplyShadow(pic);
                crops.Add(crop);
            }

            if (anchor is not null)
            {
                // 새 그림은 맨 위에 생긴다. 지울 도형 바로 위까지 내린다(순서대로).
                int baseZ = (int)anchor.ZOrderPosition;
                for (int i = 0; i < added.Count; i++)
                {
                    int guard = 0;
                    while ((int)added[i].ZOrderPosition > baseZ + 1 + i && guard++ < 1000) added[i].ZOrder(3);   // msoSendBackward
                }
                old!.Delete();
            }
            foreach (var x in extra) x.Delete();
            foreach (var (pic, r) in added.Zip(requests))
            {
                if (r.Z == PictureZ.Front) pic.ZOrder(0);        // msoBringToFront
                else if (r.Z == PictureZ.Back) pic.ZOrder(1);    // msoSendToBack
            }

            List<(dynamic Shape, IReadOnlyList<string> Path)> flat = FlattenShapesWithPath(slide.Shapes);
            List<string> names = flat.Select(s => (string)s.Shape.Name).ToList();
            var result = new List<PlacedPicture>();
            for (int i = 0; i < added.Count; i++)
            {
                dynamic pic = added[i];
                string name = (string)pic.Name;
                int id = (int)pic.Id;
                PictureInfo? info = ReadPictureInfo(pic);
                result.Add(new PlacedPicture(name, ShapeAddress.FormatStable(name, names.Count(n => n == name), id),
                    (float)pic.Left, (float)pic.Top, (float)pic.Width, (float)pic.Height,
                    info?.Crop ?? crops[i], files[i].Pixels?.Width, files[i].Pixels?.Height));
            }
            return (IReadOnlyList<PlacedPicture>)result;
        });
    }

    /// <summary>
    /// Crop 개체로 도형 자리와 자를 부분을 한 번에 정한다. 옛 CropLeft 등은 「원래 크기」 기준이라
    /// PowerPoint가 큰 그림을 줄여 넣으면 단위가 어긋난다(4032px 사진이 720pt로 들어왔다, 2026-11-17 실측).
    /// </summary>
    private static void ApplyCrop(dynamic pic, BoxF box, CropFractions crop)
    {
        var (pw, ph, ox, oy) = PictureFitter.ToCropObject(box, crop);
        dynamic c = pic.PictureFormat.Crop;
        c.PictureWidth = pw;
        c.PictureHeight = ph;
        c.ShapeWidth = box.Width;
        c.ShapeHeight = box.Height;
        c.ShapeLeft = box.Left;
        c.ShapeTop = box.Top;
        c.PictureOffsetX = ox;
        c.PictureOffsetY = oy;
    }

    /// <summary>그림 도형(그림·연결된 그림·그림이 든 개체 틀)이면 자른 비율과 전체 그림 크기. 아니면 null.</summary>
    private static PictureInfo? ReadPictureInfo(dynamic shape)
    {
        try
        {
            int type = (int)shape.Type;
            bool picture = type is MsoPicture or MsoLinkedPicture;
            if (!picture && type == MsoPlaceholder)
                try { picture = (int)shape.PlaceholderFormat.ContainedType == MsoPicture; } catch { }
            if (!picture) return null;
            dynamic c = shape.PictureFormat.Crop;
            float pw = (float)c.PictureWidth, ph = (float)c.PictureHeight;
            var crop = PictureFitter.FromCropObject(pw, ph, (float)c.PictureOffsetX, (float)c.PictureOffsetY, (float)c.ShapeWidth, (float)c.ShapeHeight);
            string? source = null;
            try { if ((string)shape.Tags.Item(SourceTag) is { Length: > 0 } tag) source = tag; } catch { }
            if (source is null)
            {
                // PowerPoint로 넣은 그림은 대체 텍스트에 파일 이름이 남기도 한다.
                try
                {
                    string alt = ((string)shape.AlternativeText).Trim();
                    if (alt.Length is > 0 and < 260 && alt.IndexOfAny(['\r', '\n']) < 0 &&
                        Path.GetExtension(alt).ToLowerInvariant() is ".png" or ".jpg" or ".jpeg" or ".gif" or ".bmp" or ".tif" or ".tiff" or ".emf" or ".wmf" or ".svg")
                        source = alt;
                }
                catch { }
            }
            string? Tag(string name) { try { return (string)shape.Tags.Item(name) is { Length: > 0 } v ? v : null; } catch { return null; } }
            return new PictureInfo(crop, pw, ph, SourcePath: source)
            {
                Placed = PlacedState.Parse(Tag(PlacedTag)), Credit = Tag(CreditTag), License = Tag(LicenseTag),
            };
        }
        catch { return null; }
    }

    // ── 열기·제한된 보기 ─────────────────────────────────────────

    /// <summary>인터넷·메일에서 받은 파일 표시(NTFS 대체 스트림 Zone.Identifier)가 있는지.</summary>
    public static bool HasDownloadMark(string path)
    {
        try { return File.Exists(path + ":Zone.Identifier"); } catch { return false; }
    }

    public IReadOnlyList<ProtectedViewInfo> ListProtectedViews()
        => RunOnSta(() =>
        {
            var list = new List<ProtectedViewInfo>();
            if (TryGetActiveInstance() is not { } app) return (IReadOnlyList<ProtectedViewInfo>)list;
            try
            {
                foreach (dynamic pvw in app.ProtectedViewWindows)
                {
                    try
                    {
                        dynamic prs = pvw.Presentation;
                        list.Add(new ProtectedViewInfo((string)prs.Name, (string)prs.FullName));
                    }
                    catch
                    {
                        try { list.Add(new ProtectedViewInfo((string)pvw.Caption, "")); } catch { }
                    }
                }
            }
            catch { }
            return (IReadOnlyList<ProtectedViewInfo>)list;
        });

    private static void CloseProtectedView(string path)
        => RunOnSta(() =>
        {
            if (TryGetActiveInstance() is not { } app) return;
            var matches = new List<dynamic>();
            try
            {
                foreach (dynamic pvw in app.ProtectedViewWindows)
                    try { if (string.Equals((string)pvw.Presentation.FullName, path, StringComparison.OrdinalIgnoreCase)) matches.Add(pvw); } catch { }
            }
            catch { }
            foreach (var pvw in matches) try { pvw.Close(); } catch { }
        });

    /// <summary>문서가 지금 어떤 상태로 올라와 있는지. 아직이면 null. PowerPoint가 파일을 읽는 중이면 호출이 거절될 수 있어 실패는 null로 본다.</summary>
    private static (OpenedState State, int Slides)? ProbeOpened(string path)
    {
        try
        {
            return RunOnSta(() =>
            {
                if (TryGetActiveInstance() is not { } app) return ((OpenedState, int)?)null;
                if (FindOpenPresentation(app, path) is { } prs && (int)prs.Windows.Count > 0)
                {
                    bool readOnly = false;
                    try { readOnly = (int)prs.ReadOnly == MsoTrue; } catch { }
                    return (readOnly ? OpenedState.ReadOnly : OpenedState.Editable, (int)prs.Slides.Count);
                }
                try
                {
                    foreach (dynamic pvw in app.ProtectedViewWindows)
                        try { if (string.Equals((string)pvw.Presentation.FullName, path, StringComparison.OrdinalIgnoreCase)) return (OpenedState.ProtectedView, 0); } catch { }
                }
                catch { }
                return null;
            });
        }
        catch (Exception ex) when (ex is not OperationCanceledException) { return null; }
    }

    public OpenPresentationResult OpenAndWait(string filePath, bool unblock, TimeSpan timeout, CancellationToken cancellationToken = default)
    {
        var watch = Stopwatch.StartNew();
        string path = Path.GetFullPath(filePath);
        bool hadMark = HasDownloadMark(path), unblocked = false;
        if (unblock)
        {
            CloseProtectedView(path);
            if (hadMark)
            {
                File.Delete(path + ":Zone.Identifier");
                unblocked = !HasDownloadMark(path);
            }
        }

        var now = ProbeOpened(path);
        if (now is { State: not OpenedState.ProtectedView } opened)
        {
            ActivatePresentation(path);
            return new OpenPresentationResult(opened.State, hadMark, unblocked, watch.Elapsed, opened.Slides);
        }
        if (now is { State: OpenedState.ProtectedView })
            return new OpenPresentationResult(OpenedState.ProtectedView, hadMark, unblocked, watch.Elapsed);

        PptDiagnosticLog.Event("open-and-wait", new { path, hadMark, unblocked });
        OpenPptxInPowerPoint(path);
        while (watch.Elapsed < timeout)
        {
            if (cancellationToken.WaitHandle.WaitOne(500)) cancellationToken.ThrowIfCancellationRequested();
            if (ProbeOpened(path) is { } state)
                return new OpenPresentationResult(state.State, hadMark, unblocked, watch.Elapsed, state.Slides);
        }
        return new OpenPresentationResult(OpenedState.NotYet, hadMark, unblocked, watch.Elapsed);
    }

    public string AddTextShape(string presentationPath, int slideIndex, TextShapeRequest request)
        => OnSlide(presentationPath, slideIndex, save: true, slide => AddTextShapeOn(slide, request));

    /// <summary>몇 개씩 나눠 부른다. 도형 하나에 COM 호출이 스무 번 남짓이라 한 번에 많이 그리면 45초를 넘는다.</summary>
    public IReadOnlyList<string> AddTextShapes(string presentationPath, int slideIndex, IReadOnlyList<TextShapeRequest> requests)
    {
        var names = new List<string>(requests.Count);
        foreach (var chunk in requests.Chunk(20))
            names.AddRange(OnSlide(presentationPath, slideIndex, save: true, slide =>
                chunk.Select(r => (string)AddTextShapeOn(slide, r)).ToList()));
        return names;
    }

    private static int AutoShapeType(TextShapeKind kind) => kind switch
    {
        TextShapeKind.RoundedRectangle => 5,   // msoShapeRoundedRectangle
        TextShapeKind.Diamond          => 4,
        TextShapeKind.Ellipse          => 9,
        TextShapeKind.Triangle         => 7,   // 이등변 삼각형
        TextShapeKind.Chevron          => 52,
        TextShapeKind.Pentagon         => 51,  // 오각형 화살표(홈 플레이트)
        TextShapeKind.RightArrow       => 33,
        _                              => 1,
    };

    private static int AlignmentOf(TextAlign align) => align switch
    {
        TextAlign.Center => 2, TextAlign.Right => 3, _ => 1   // msoAlignCenter / Right / Left
    };

    /// <summary>텍스트(빈 값 가능)를 담은 도형을 추가하고 최종 이름을 돌려준다.</summary>
    private static string AddTextShapeOn(dynamic slide, TextShapeRequest request)
    {
        dynamic shape = slide.Shapes.AddShape(AutoShapeType(request.Kind), request.Left, request.Top, request.Width, request.Height);
        if (!string.IsNullOrEmpty(request.Name)) shape.Name = request.Name;
        if (request.Kind == TextShapeKind.RoundedRectangle)
            try { shape.Adjustments[1] = 0.5f; } catch { }

        if (request.FillColor is null) shape.Fill.Visible = MsoFalse;
        else { shape.Fill.Visible = MsoTrue; shape.Fill.Solid(); shape.Fill.ForeColor.RGB = OleColor.FromHex(request.FillColor); }
        if (request.LineColor is null) shape.Line.Visible = MsoFalse;
        else
        {
            shape.Line.Visible = MsoTrue;
            shape.Line.ForeColor.RGB = OleColor.FromHex(request.LineColor);
            shape.Line.Weight = request.LineWidth;
        }
        try { shape.Shadow.Visible = MsoFalse; } catch { }

        dynamic tf = shape.TextFrame2;
        tf.MarginLeft = request.Padding; tf.MarginRight = request.Padding;
        tf.MarginTop  = 0f;              tf.MarginBottom = 0f;
        tf.VerticalAnchor = 3; // msoAnchorMiddle
        tf.WordWrap = request.AutoWidth ? MsoFalse : MsoTrue;

        dynamic tr = tf.TextRange;
        tr.Text = request.Text;
        tr.ParagraphFormat.Alignment = AlignmentOf(request.Align);
        if (!string.IsNullOrEmpty(request.FontName))
        {
            tr.Font.Name = request.FontName;
            tr.Font.NameFarEast = request.FontName;
        }
        tr.Font.Size = request.FontSize;
        tr.Font.Bold = request.Bold ? MsoTrue : MsoFalse;
        tr.Font.Fill.ForeColor.RGB = OleColor.FromHex(request.FontColor);

        if (request.AutoWidth)
        {
            // 글자 폭에 맞춰 늘린 뒤 높이는 요청값으로 되돌린다(자동 맞춤은 높이도 줄인다).
            tf.AutoSize = 1; // msoAutoSizeShapeToFitText
            tf.AutoSize = 0;
            shape.Height = request.Height;
        }
        shape.Top  = request.Top;
        shape.Left = request.RightEdge is float right ? right - (float)shape.Width : request.Left;
        return (string)shape.Name;
    }

    public string AddLine(string presentationPath, int slideIndex, LineRequest request)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            dynamic line = slide.Shapes.AddLine(request.X1, request.Y1, request.X2, request.Y2);
            if (!string.IsNullOrEmpty(request.Name)) line.Name = request.Name;
            line.Line.ForeColor.RGB = OleColor.FromHex(request.Color);
            line.Line.Weight = request.Width;
            if (request.Dashed) line.Line.DashStyle = 4; // msoLineDash
            const int triangle = 2; // msoArrowheadTriangle
            if (request.Arrows is ArrowHeads.End or ArrowHeads.Both) line.Line.EndArrowheadStyle = triangle;
            if (request.Arrows is ArrowHeads.Start or ArrowHeads.Both) line.Line.BeginArrowheadStyle = triangle;
            return (string)line.Name;
        });

    /// <summary>
    /// 표를 만든다. 칸마다 COM 호출이 여러 번 들어 17×23 표를 한 번에 칠하면 45초 제한을 넘었다(2026-10-07).
    /// 만들기·병합 → 몇 행씩 칠하기 → 높이 맞추고 읽기로 나눠 부른다.
    /// </summary>
    public TableLayout AddTable(string presentationPath, int slideIndex, TableRequest request)
    {
        int rows = request.Cells.Count, cols = request.Cells.Count == 0 ? 0 : request.Cells.Max(r => r.Count);
        if (rows == 0 || cols == 0) throw new ArgumentException("표에 칸이 없습니다.");

        // 병합으로 가려진 칸 → 병합 칸(왼쪽 위). 가려진 칸도 병합 칸의 색으로 칠해야 띠 색이 병합 칸을 덮지 않는다.
        var anchorOf = new Dictionary<(int, int), (int Row, int Column)>();
        foreach (var m in request.Merges ?? [])
            for (int r = m.Row; r <= m.Row2; r++)
                for (int c = m.Column; c <= m.Column2; c++)
                    if (r != m.Row || c != m.Column) anchorOf[(r, c)] = (m.Row, m.Column);

        string address = OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            float height = request.RowHeights?.Sum() ?? rows * request.RowHeight;
            dynamic shape = slide.Shapes.AddTable(rows, cols, request.Left, request.Top, request.Width, height);
            if (!string.IsNullOrEmpty(request.Name)) shape.Name = request.Name;
            dynamic table = shape.Table;
            // 테마 표 스타일(띠·머리 행 색)을 끄고 직접 칠한다. "스타일 없음, 눈금 없음".
            try { table.ApplyStyle("{2D5ABB26-0587-4C30-8999-92F81FD0307C}", false); } catch { }
            try { table.FirstRow = false; table.HorizBanding = false; } catch { }
            for (int c = 1; c <= cols; c++)
                table.Columns(c).Width = request.ColumnWidths is { } widths && c <= widths.Count ? widths[c - 1] : request.Width / cols;
            foreach (var m in request.Merges ?? [])
                if (m.Row2 > m.Row || m.Column2 > m.Column)
                    table.Cell(m.Row, m.Column).Merge(table.Cell(m.Row2, m.Column2));
            if ((int)table.Rows.Count != rows || (int)table.Columns.Count != cols)
                throw new InvalidOperationException(
                    $"병합 뒤 표가 {rows}×{cols}에서 {(int)table.Rows.Count}×{(int)table.Columns.Count}로 줄었습니다. " +
                    "한 행(열)의 칸이 모두 병합되면 PowerPoint가 그 행(열)을 없앱니다.");
            return $"@{(int)shape.Id}";
        });

        var styles = (request.CellStyles ?? []).GroupBy(s => (s.Row, s.Column)).ToDictionary(g => g.Key, g => g.Last());
        int border = request.BorderColor is null ? 0 : OleColor.FromHex(request.BorderColor);
        // 칸 하나의 속성 하나가 COM 왕복 한 번(3~60ms)이다. 실측(17×23 표): 테두리 26초, 여백 19초, 채우기 12초, 글자 서식 8초.
        // 병합으로 가려진 칸은 건너뛰고(병합 칸을 덮어 칠한다), 채울 색이 있는 칸만 칠하고, 글자가 있는 칸만 여백·서식을 준다.
        // 테두리는 행·열 단위로 줘도 내부에서 칸마다 처리돼 빠르지 않다. 큰 표는 BorderColor를 비우고 선을 따로 그린다.
        const int rowsPerCall = 6;
        for (int from = 1; from <= rows; from += rowsPerCall)
        {
            int start = from;
            OnSlide(presentationPath, slideIndex, save: true, slide =>
            {
                dynamic table = RequireShape(slide, slideIndex, address).Table;
                for (int r = start; r < start + rowsPerCall && r <= rows; r++)
                {
                    bool header = r <= request.HeaderRows;
                    for (int c = 1; c <= cols; c++)
                    {
                        if (anchorOf.ContainsKey((r, c))) continue;
                        dynamic cell = table.Cell(r, c);
                        styles.TryGetValue((r, c), out var style);
                        string? fill = style?.Fill ?? (header ? request.HeaderFill
                            : request.BandFill is not null && (r - request.HeaderRows) % 2 == 0 ? request.BandFill : request.BodyFill);
                        dynamic cs = cell.Shape;
                        if (fill is not null) { dynamic f = cs.Fill; f.Visible = MsoTrue; f.Solid(); f.ForeColor.RGB = OleColor.FromHex(fill); }
                        if (request.BorderColor is not null)
                            foreach (int b in r == 1 && c == 1 ? [1, 2, 3, 4] : r == 1 ? [1, 3, 4] : c == 1 ? [2, 3, 4] : new[] { 3, 4 })
                            {
                                dynamic line = cell.Borders(b);   // 1 위, 2 왼쪽, 3 아래, 4 오른쪽
                                line.Visible = MsoTrue; line.ForeColor.RGB = border; line.Weight = request.BorderWidth;
                            }

                        string text = c <= request.Cells[r - 1].Count ? request.Cells[r - 1][c - 1] : "";
                        if (text.Length == 0) continue;
                        dynamic tf = cs.TextFrame2;
                        tf.MarginLeft = request.CellPadding; tf.MarginRight = request.CellPadding;
                        tf.MarginTop = 1f; tf.MarginBottom = 1f;
                        tf.VerticalAnchor = 3;
                        dynamic tr = tf.TextRange;
                        tr.Text = text;
                        var align = style?.Align ?? (header ? TextAlign.Center
                            : request.ColumnAligns is { } aligns && c <= aligns.Count ? aligns[c - 1] : TextAlign.Left);
                        if (align != TextAlign.Left) tr.ParagraphFormat.Alignment = AlignmentOf(align);
                        dynamic font = tr.Font;
                        if (!string.IsNullOrEmpty(request.FontName)) { font.Name = request.FontName; font.NameFarEast = request.FontName; }
                        font.Size = style?.FontSize ?? request.FontSize;
                        if (style?.Bold ?? header) font.Bold = MsoTrue;
                        font.Fill.ForeColor.RGB = OleColor.FromHex(style?.FontColor ?? (header ? request.HeaderFontColor : request.FontColor));
                    }
                }
                return true;
            });
        }

        return OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            dynamic shape = RequireShape(slide, slideIndex, address);
            dynamic table = shape.Table;
            for (int r = 1; r <= rows; r++)
                table.Rows(r).Height = request.RowHeights is { } heights && r <= heights.Count ? heights[r - 1] : request.RowHeight;
            // 글자에 맞춰 늘어난 실제 높이를 읽어 돌려준다(막대를 표 줄에 맞춰 그릴 때 쓴다).
            var tops = new List<float>(); var hs = new List<float>();
            float y = (float)shape.Top;
            for (int r = 1; r <= rows; r++) { float h = (float)table.Rows(r).Height; tops.Add(y); hs.Add(h); y += h; }
            var lefts = new List<float>(); var ws = new List<float>();
            float x = (float)shape.Left;
            for (int c = 1; c <= cols; c++) { float w = (float)table.Columns(c).Width; lefts.Add(x); ws.Add(w); x += w; }
            return new TableLayout((string)shape.Name, tops, hs, lefts, ws);
        });
    }

    public string GroupShapes(string presentationPath, int slideIndex, IReadOnlyList<string> addresses, string? name)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            if (addresses.Count < 2) throw new ArgumentException("묶을 도형이 두 개 이상이어야 합니다.");
            // 최상위 순번으로 묶는다. 이름은 겹칠 수 있어 Range(이름)으로는 엉뚱한 도형이 잡힌다.
            // 주소마다 RequireShape로 찾으면 매번 슬라이드 전체를 훑어 도형 100개 묶기에 5초가 걸렸다. 최상위 목록을 한 번만 읽는다.
            int count = (int)slide.Shapes.Count;
            var top = new List<(int Index, int Id, string Name)>(count);
            for (int i = 1; i <= count; i++) { dynamic s = slide.Shapes.Item(i); top.Add((i, (int)s.Id, (string)s.Name)); }
            var ids = new HashSet<int>();
            var empty = (IReadOnlyList<string>)Array.Empty<string>();
            foreach (var address in addresses)
            {
                var parsed = ShapeAddress.Parse(address);
                int found = parsed.Id is int id ? top.FindIndex(t => t.Id == id)
                    : parsed.Select(top.Select(t => (empty, t.Name)).ToList());
                if (found < 0) ids.Add((int)RequireShape(slide, slideIndex, address).Id);   // 그룹 안 도형 등은 기존 방식으로
                else ids.Add(top[found].Id);
            }
            var indices = top.Where(t => ids.Contains(t.Id)).Select(t => t.Index).ToList();
            if (indices.Count != ids.Count)
                throw new InvalidOperationException("그룹 안에 든 도형은 묶을 수 없습니다. 그룹 이름으로 가리키세요.");
            dynamic group = slide.Shapes.Range(indices.ToArray()).Group();
            if (!string.IsNullOrEmpty(name)) group.Name = name;
            return (string)group.Name;
        });

    public IReadOnlyList<string> UngroupShape(string presentationPath, int slideIndex, string address)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            dynamic shape = RequireShape(slide, slideIndex, address);
            if ((int)shape.Type != 6) throw new InvalidOperationException($"'{address}'는 그룹이 아닙니다.");
            dynamic range = shape.Ungroup();
            var names = new List<string>();
            foreach (dynamic s in range) names.Add((string)s.Name);
            return (IReadOnlyList<string>)names;
        });

    public int ClearSlide(string presentationPath, int slideIndex, IReadOnlyCollection<string> keep)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            var keepIds = new HashSet<int>();
            foreach (var address in keep)
                if (ResolveShape(slide, ShapeAddress.Parse(address)) is { } kept) keepIds.Add((int)kept.Id);
            int deleted = 0;
            for (int i = (int)slide.Shapes.Count; i >= 1; i--)
            {
                dynamic shape = slide.Shapes.Item(i);
                if (keepIds.Contains((int)shape.Id)) continue;
                // 남길 도형이 그룹 안에 있으면 그 그룹은 둔다.
                if ((int)shape.Type == 6 && ContainsAny(shape, keepIds)) continue;
                shape.Delete();
                deleted++;
            }
            return deleted;
        });

    private static bool ContainsAny(dynamic group, HashSet<int> ids)
    {
        foreach (dynamic child in group.GroupItems)
            if (ids.Contains((int)child.Id)) return true;
        return false;
    }

    /// <summary>도형 텍스트에서 <paramref name="find"/>가 나오는 곳마다 글자색을 바꾼다. 바꾼 횟수를 돌려준다.</summary>
    public int SetTextColor(string presentationPath, int slideIndex, string address, string find, string color)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            if (string.IsNullOrEmpty(find)) return 0;
            dynamic tr   = RequireShape(slide, slideIndex, address).TextFrame2.TextRange;
            string  text = (string)tr.Text;
            int     ole  = OleColor.FromHex(color);
            int     count = 0;
            for (int i = text.IndexOf(find, StringComparison.Ordinal); i >= 0;
                 i = text.IndexOf(find, i + find.Length, StringComparison.Ordinal))
            {
                tr.Characters(i + 1, find.Length).Font.Fill.ForeColor.RGB = ole;
                count++;
            }
            return count;
        });

    public void SetTextFormat(string presentationPath, int slideIndex, string address, TextFormatPatch patch)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            dynamic font = RequireShape(slide, slideIndex, address).TextFrame2.TextRange.Font;
            if (patch.Size    is float size)    font.Size    = size;
            if (patch.Bold    is bool  bold)    font.Bold    = bold ? MsoTrue : MsoFalse;
            if (patch.Spacing is float spacing) font.Spacing = spacing;
            if (patch.Color   is string color)  font.Fill.ForeColor.RGB = OleColor.FromHex(color);
            if (!string.IsNullOrEmpty(patch.FontName))
            {
                font.Name = patch.FontName;
                font.NameFarEast = patch.FontName;
            }
            return true;
        });

    /// <summary>
    /// 한 도형 안에서만 치환한다. TextRange2.Replace는 바뀐 자리 첫 글자의 서식을 이어받으므로
    /// 글자 크기가 섞인 제목도 서식을 지킨다. 런 경계에 걸친 문자열도 찾는다.
    /// </summary>
    public int ReplaceTextInShape(string presentationPath, int slideIndex, string address, string find, string replace)
        => OnSlide(presentationPath, slideIndex, save: true, slide =>
        {
            if (string.IsNullOrEmpty(find)) return 0;
            dynamic tr = RequireShape(slide, slideIndex, address).TextFrame2.TextRange;
            int count = 0, after = 0;
            while (count < 1000)
            {
                dynamic? hit = tr.Replace(find, replace, after, MsoTrue, MsoFalse);
                if (hit is null) break;
                count++;
                // 바꾼 글자 뒤부터 다시 찾는다. replace에 find가 들어 있어도 끝나도록.
                after = (int)hit.Start - 1 + (int)hit.Length;
            }
            return count;
        });

    /// <summary>첫 런의 서식. 한 상자 안에서 섞인 서식은 LayoutLint가 첫 런 기준으로 비교한다.</summary>
    public TextFormatInfo GetTextFormat(string presentationPath, int slideIndex, string address)
        => OnSlide(presentationPath, slideIndex, save: false, slide =>
        {
            dynamic range = RequireShape(slide, slideIndex, address).TextFrame2.TextRange;
            dynamic font  = (int)range.Runs.Count > 0 ? range.Runs(1, 1).Font : range.Font;
            string name = "";
            try { name = (string)font.NameFarEast; } catch { }
            if (string.IsNullOrEmpty(name)) try { name = (string)font.Name; } catch { }
            float size = 0f, spacing = 0f;
            bool  bold = false;
            string color = "";
            try { size    = (float)Math.Round((float)font.Size, 1); }    catch { }
            try { spacing = (float)Math.Round((float)font.Spacing, 1); } catch { }
            try { bold    = (int)font.Bold == MsoTrue; }                  catch { }
            try { color   = OleColor.ToHex((int)font.Fill.ForeColor.RGB); } catch { }
            return new TextFormatInfo(name, size, spacing, bold, color);
        });

    // ── 단일 Shape 정보 읽기 ─────────────────────────────────────

    public PptSlideInfo? GetShapeInfo(string presentationPath, int slideIndex, string shapeName)
        => RunOnSta(() =>
        {
            var rules  = PptRules.Current;
            dynamic pptApp = GetOrCreateInstance();
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing
                ?? OpenOwned(pptApp, presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                dynamic slide = prs.Slides[slideIndex];

                // 테이블 셀 이름 파싱: "Table 1 [R2C3]"
                var cellMatch = Regex.Match(shapeName, @"^(.+)\s+\[R(\d+)C(\d+)\]$");
                if (cellMatch.Success)
                {
                    string tableName = cellMatch.Groups[1].Value;
                    int    row       = int.Parse(cellMatch.Groups[2].Value);
                    int    col       = int.Parse(cellMatch.Groups[3].Value);
                    foreach (dynamic shape in MatchingShape(slide, shapeName))
                    {
                        if ((int)shape.HasTable != MsoTrue) break;
                        try
                        {
                            dynamic cell  = shape.Table.Cell(row, col);
                            dynamic ctf   = cell.Shape.TextFrame2;
                            string  text  = (string)ctf.TextRange.Text;
                            if (string.IsNullOrWhiteSpace(text))
                                return new PptSlideInfo(slideIndex, shapeName, "", "(빈 셀)",
                                    0f, 0f, 0, false) { IsEmpty = true };

                            float cbH = 0f, ccH = 0f; int cln = 0; float cfs = 0f;
                            try { cbH = (float)Math.Round((float)ctf.TextRange.BoundHeight, 1); } catch { }
                            try { ccH = (float)Math.Round((float)cell.Shape.Height, 1); }         catch { }
                            try { cln = (int)ctf.TextRange.Lines.Count; }                         catch { }
                            try { cfs = (float)Math.Round((float)ctf.TextRange.Font.Size, 1); }   catch { }
                            bool cov = cbH > ccH + rules.OverflowTolerance;
                            string cprev = text[..Math.Min(60, text.Length)]
                                .Replace('\r', ' ').Replace('\n', ' ');
                            return new PptSlideInfo(slideIndex, shapeName, text, cprev,
                                cbH, ccH, cln, cov, cfs)
                            {
                                MaxLineHw = CalcMaxLineHw(text),
                                HasBullet = ReadHasBullet(ctf),
                            };
                        }
                        catch { break; }
                    }
                    return null;
                }

                // 일반 텍스트 shape
                foreach (dynamic shape in MatchingShape(slide, shapeName))
                {
                    if ((int)shape.HasTextFrame != MsoTrue) return null;
                    try
                    {
                        var    tf   = shape.TextFrame2;
                        string text = (string)tf.TextRange.Text;
                        if (string.IsNullOrWhiteSpace(text))
                            return new PptSlideInfo(slideIndex, shapeName, "", "(빈 상자)",
                                0f, (float)Math.Round((float)shape.Height, 1), 0, false) { IsEmpty = true };

                        float boundH    = (float)Math.Round((float)tf.TextRange.BoundHeight, 1);
                        float boxH      = (float)Math.Round((float)shape.Height, 1);
                        int   lineCount = 0;
                        float fontSize  = 0f;
                        try { lineCount = (int)tf.TextRange.Lines.Count; }                      catch { }
                        try { fontSize  = (float)Math.Round((float)tf.TextRange.Font.Size, 1); } catch { }
                        bool overflow   = boundH > boxH + rules.OverflowTolerance;
                        string preview  = text[..Math.Min(60, text.Length)]
                            .Replace('\r', ' ').Replace('\n', ' ');
                        return new PptSlideInfo(slideIndex, shapeName, text, preview,
                            boundH, boxH, lineCount, overflow, fontSize)
                        {
                            MaxLineHw = CalcMaxLineHw(text),
                            HasBullet = ReadHasBullet(tf),
                        };
                    }
                    catch { return null; }
                }
                return null;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    // ── 슬라이드 레이아웃 + 썸네일 ───────────────────────────────

    public SlideLayout GetSlideLayout(string presentationPath, int slideIndex)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing
                ?? OpenOwned(pptApp, presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                float slideW = (float)prs.PageSetup.SlideWidth;
                float slideH = (float)prs.PageSetup.SlideHeight;
                var   shapes = new List<ShapeLayoutInfo>();
                dynamic slide = prs.Slides[slideIndex];

                foreach (dynamic shape in FlattenShapes(slide.Shapes))
                {
                    float  left   = (float)shape.Left;
                    float  top    = (float)shape.Top;
                    float  width  = (float)shape.Width;
                    float  height = (float)shape.Height;
                    string name   = (string)shape.Name;
                    int    sType  = (int)shape.Type;

                    ShapeCategory cat;
                    IReadOnlyList<TextLineLayout>? textLines = null;
                    float boundH = 0f;

                    if (sType == 13 || sType == 11)
                    {
                        cat = ShapeCategory.Image;
                    }
                    else if ((int)shape.HasTextFrame == MsoTrue)
                    {
                        string text = "";
                        try { text = (string)shape.TextFrame2.TextRange.Text; } catch { }
                        cat = string.IsNullOrWhiteSpace(text) ? ShapeCategory.Other : ShapeCategory.Text;

                        // 텍스트 shape: 줄별 폭 비율 + 정렬 수집
                        if (cat == ShapeCategory.Text)
                        {
                            try
                            {
                                var tf = shape.TextFrame2;
                                float marginL = 0f, marginR = 0f;
                                try { marginL = (float)tf.MarginLeft; } catch { }
                                try { marginR = (float)tf.MarginRight; } catch { }
                                float innerW = width - marginL - marginR;
                                if (innerW < 1f) innerW = width;

                                // 문단별 불릿 유무 수집
                                int paraCount = (int)tf.TextRange.Paragraphs.Count;
                                var paraBullets = new List<bool>(paraCount);
                                for (int p = 1; p <= paraCount; p++)
                                {
                                    bool hasBullet = false;
                                    try
                                    {
                                        int bt = (int)tf.TextRange.Paragraphs(p, 1).ParagraphFormat.Bullet.Type;
                                        hasBullet = bt >= 1; // 1=Unnumbered, 2=Numbered, 3=Picture
                                    }
                                    catch { }
                                    paraBullets.Add(hasBullet);
                                }

                                int lineCount = (int)tf.TextRange.Lines.Count;
                                var lines = new List<TextLineLayout>(lineCount);
                                int paraIdx = 0;
                                bool isFirstLineOfPara = true;
                                for (int i = 1; i <= lineCount; i++)
                                {
                                    dynamic lineRange = tf.TextRange.Lines(i, 1);
                                    float boundW = 0f;
                                    int align = 1; // ppAlignLeft
                                    float fontSize = 12f;
                                    try { boundW = (float)lineRange.BoundWidth; } catch { }
                                    try { align = (int)lineRange.ParagraphFormat.Alignment; } catch { }
                                    try { fontSize = (float)lineRange.Font.Size; } catch { }
                                    float ratio = innerW > 0 ? Math.Clamp(boundW / innerW, 0f, 1f) : 1f;

                                    // 줄넘김 유형: 0=None, 1=AutoWrap, 2=Enter, 3=ShiftEnter
                                    string lt = (string)lineRange.Text;
                                    int breakType = 0; // None (last line)
                                    if (i < lineCount && lt.Length > 0)
                                    {
                                        char last = lt[^1];
                                        breakType = last == '\r' ? 2 : last == '\v' ? 3 : 1;
                                    }

                                    bool bullet = isFirstLineOfPara && paraIdx < paraBullets.Count && paraBullets[paraIdx];
                                    lines.Add(new TextLineLayout(ratio, align, bullet, fontSize, breakType));

                                    // Enter(\r)로 끝나면 다음 문단
                                    if (breakType == 2)
                                    {
                                        paraIdx++;
                                        isFirstLineOfPara = true;
                                    }
                                    else
                                    {
                                        isFirstLineOfPara = false;
                                    }
                                }
                                textLines = lines;
                                try { boundH = (float)tf.TextRange.BoundHeight; } catch { }
                            }
                            catch { }
                        }
                    }
                    else
                    {
                        cat = ShapeCategory.Other;
                    }

                    if (cat != ShapeCategory.Image && sType == 14)
                    {
                        try { if ((int)shape.Fill.Type == 6) cat = ShapeCategory.Image; } catch { }
                    }

                    float rotation = 0f;
                    try { rotation = (float)shape.Rotation; } catch { }

                    shapes.Add(new ShapeLayoutInfo(left, top, width, height, cat, name, textLines, boundH, rotation));
                }

                return new SlideLayout(slideW, slideH, shapes);
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    public Task<string?> GetSlideThumbnailAsync(string presentationPath, int slideIndex)
        => Task.Run(() => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing ?? OpenOwned(pptApp,
                presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                string tempFile = Path.Combine(
                    Path.GetTempPath(),
                    $"bckppt_thumb_{Path.GetFileNameWithoutExtension(presentationPath)}_{slideIndex}_{Guid.NewGuid():N}.png");
                // Export(path, filterName, scaleWidth, scaleHeight)
                prs.Slides[slideIndex].Export(tempFile, "PNG", 960, 540);
                return (string?)tempFile;
            }
            catch { return (string?)null; }
            finally { if (ownedByUs) SafeClose(prs); }
        }));

    // ── 최근 파일 목록 ────────────────────────────────────────────

    public IReadOnlyList<RecentPptxFile> GetRecentFiles()
    {
        var result = new List<RecentPptxFile>();
        try
        {
            // PowerPoint MRU: HKCU\Software\Microsoft\Office\{ver}\PowerPoint\File MRU
            using var officeKey = Registry.CurrentUser
                .OpenSubKey(@"Software\Microsoft\Office");
            if (officeKey is null) return result;

            foreach (var verName in officeKey.GetSubKeyNames())
            {
                if (!float.TryParse(verName, NumberStyles.Float,
                    CultureInfo.InvariantCulture, out _)) continue;
                using var mruKey = officeKey
                    .OpenSubKey($@"{verName}\PowerPoint\File MRU");
                if (mruKey is null) continue;

                foreach (var valueName in mruKey.GetValueNames())
                {
                    if (mruKey.GetValue(valueName) is not string raw) continue;
                    // 형식: "[F00000000][T…][O…]*path" 또는 단순 path
                    var path = ExtractPath(raw);
                    if (string.IsNullOrEmpty(path)) continue;
                    if (!File.Exists(path)) continue;
                    var info = new FileInfo(path);
                    result.Add(new RecentPptxFile(info.Name, info.FullName,
                        info.LastWriteTime, info.Length));
                }
                break;
            }
        }
        catch { }

        return result
            .GroupBy(f => f.FullPath, StringComparer.OrdinalIgnoreCase)
            .Select(g => g.First())
            .OrderByDescending(f => f.ModifiedAt)
            .Take(20)
            .ToList();
    }

    private static string ExtractPath(string raw)
    {
        int star = raw.LastIndexOf('*');
        return star >= 0 ? raw[(star + 1)..] : raw;
    }

    // ── 텍스트 줄넘김 분석 ──────────────────────────────────────────

    public IReadOnlyList<TextLineInfo> GetTextLineBreaks(string presentationPath, int slideIndex, string shapeName)
        => RunOnSta(() =>
        {
            dynamic pptApp = GetOrCreateInstance();
            dynamic? existing = FindOpenPresentation(pptApp, presentationPath);
            bool ownedByUs = existing is null;
            dynamic prs = existing
                ?? OpenOwned(pptApp, presentationPath, MsoTrue, MsoFalse, MsoFalse);
            try
            {
                dynamic slide = prs.Slides[slideIndex];
                dynamic? tf = null;

                // 테이블 셀 파싱
                var cellMatch = Regex.Match(shapeName, @"^(.+)\s+\[R(\d+)C(\d+)\]$");
                if (cellMatch.Success)
                {
                    string tableName = cellMatch.Groups[1].Value;
                    int row = int.Parse(cellMatch.Groups[2].Value);
                    int col = int.Parse(cellMatch.Groups[3].Value);
                    foreach (dynamic shape in MatchingShape(slide, shapeName))
                    {
                        if ((int)shape.HasTable != MsoTrue) break;
                        tf = shape.Table.Cell(row, col).Shape.TextFrame2;
                        break;
                    }
                }
                else
                {
                    foreach (dynamic shape in MatchingShape(slide, shapeName))
                    {
                        if ((int)shape.HasTextFrame != MsoTrue) break;
                        tf = shape.TextFrame2;
                        break;
                    }
                }

                if (tf is null) return Array.Empty<TextLineInfo>();

                int lineCount = (int)tf.TextRange.Lines.Count;
                if (lineCount == 0) return Array.Empty<TextLineInfo>();

                // ── 문단별 불릿/들여쓰기/fontSize 수집 ──
                var paraBullets = new List<(string bullet, int indent, float fontSize)>();
                int paraCount = (int)tf.TextRange.Paragraphs.Count;
                for (int p = 1; p <= paraCount; p++)
                {
                    string bullet = "";
                    int indent = 1;
                    float fontSize = 12f;
                    try
                    {
                        dynamic para = tf.TextRange.Paragraphs(p, 1);
                        try { indent = (int)para.ParagraphFormat.IndentLevel; } catch { }
                        try
                        {
                            float fs = (float)para.Font.Size;
                            if (fs > 0) fontSize = fs;
                        }
                        catch { }
                        int bulletType = (int)para.ParagraphFormat.Bullet.Type;
                        // ppBulletUnnumbered = 1
                        if (bulletType == 1)
                        {
                            try
                            {
                                int charCode = (int)para.ParagraphFormat.Bullet.Character;
                                bullet = charCode > 0 ? ((char)charCode).ToString() : "\u2022";
                            }
                            catch { bullet = "\u2022"; }
                        }
                        // ppBulletNumbered = 2
                        else if (bulletType == 2)
                        {
                            try
                            {
                                int num = (int)para.ParagraphFormat.Bullet.Number;
                                bullet = $"{num}.";
                            }
                            catch { bullet = "#."; }
                        }
                        // ppBulletPicture = 3
                        else if (bulletType == 3)
                        {
                            bullet = "\u25A0"; // ■ picture bullet placeholder
                        }
                    }
                    catch { }
                    paraBullets.Add((bullet, indent, fontSize));
                }

                // ── 시각적 줄 순회 + 문단 매핑 ──
                int paraIdx = 0;
                bool isFirstLineOfPara = true;
                var result = new List<TextLineInfo>(lineCount);

                for (int i = 1; i <= lineCount; i++)
                {
                    dynamic lineRange = tf.TextRange.Lines(i, 1);
                    string lineText = (string)lineRange.Text;

                    LineBreakType breakType = LineBreakType.None;
                    string displayText = lineText;

                    if (i < lineCount && lineText.Length > 0)
                    {
                        char last = lineText[^1];
                        if (last == '\r')
                        {
                            breakType = LineBreakType.Enter;
                            displayText = lineText[..^1];
                        }
                        else if (last == '\v')
                        {
                            breakType = LineBreakType.ShiftEnter;
                            displayText = lineText[..^1];
                        }
                        else
                        {
                            breakType = LineBreakType.AutoWrap;
                        }
                    }
                    else
                    {
                        // 마지막 줄: trailing \r 제거
                        displayText = lineText.TrimEnd('\r');
                    }

                    // 문단 첫 줄이면 불릿 정보 부여
                    string bulletText = "";
                    int indentLevel = 1;
                    float lineFs = 12f;
                    if (paraIdx < paraBullets.Count)
                    {
                        indentLevel = paraBullets[paraIdx].indent;
                        lineFs      = paraBullets[paraIdx].fontSize;
                        if (isFirstLineOfPara)
                            bulletText = paraBullets[paraIdx].bullet;
                    }

                    result.Add(new TextLineInfo(i, displayText, breakType, bulletText, indentLevel, lineFs));

                    // Enter → 다음 문단으로 이동
                    if (breakType == LineBreakType.Enter)
                    {
                        paraIdx++;
                        isFirstLineOfPara = true;
                    }
                    else
                    {
                        isFirstLineOfPara = false;
                    }
                }
                return (IReadOnlyList<TextLineInfo>)result;
            }
            finally { if (ownedByUs) SafeClose(prs); }
        });

    // ── AutoFit 내부 로직 ─────────────────────────────────────────

    private static bool IsOverflowing(dynamic shape, PptRules rules)
        => (float)shape.TextFrame2.TextRange.BoundHeight
           > (float)shape.Height + rules.OverflowTolerance;

    private static float GetFontSize(dynamic shape)
        => (float)shape.TextFrame2.TextRange.Font.Size;

    /// <returns>true if text was forcibly trimmed</returns>
    private static bool ApplyAutoFit(dynamic shape, PptRules rules)
    {
        while (IsOverflowing(shape, rules) && GetFontSize(shape) > rules.MinFontSize)
            shape.TextFrame2.TextRange.Font.Size = GetFontSize(shape) - 1f;

        if (IsOverflowing(shape, rules)) AdjustSpacing(shape, rules);
        if (IsOverflowing(shape, rules)) return ForceTrim(shape, rules);
        return false;
    }

    private static void AdjustSpacing(dynamic shape, PptRules rules)
    {
        foreach (dynamic para in shape.TextFrame2.TextRange.Paragraphs)
        {
            try
            {
                float spacing = (float)para.Font.Spacing;
                para.Font.Spacing = Math.Max(spacing - rules.SpacingStep, rules.SpacingMinimum);
                float spaceAfter = (float)para.ParagraphFormat.SpaceAfter;
                para.ParagraphFormat.SpaceAfter = Math.Max(spaceAfter - rules.SpaceAfterStep, rules.SpaceAfterMinimum);
            }
            catch { }
        }
    }

    private static bool ForceTrim(dynamic shape, PptRules rules)
    {
        dynamic paras = shape.TextFrame2.TextRange.Paragraphs;
        while (IsOverflowing(shape, rules) && (int)paras.Count > 1)
            paras[(int)paras.Count].Delete();

        if (IsOverflowing(shape, rules) && (int)paras.Count >= 1)
        {
            dynamic lastPara = paras[(int)paras.Count];
            string text = ((string)lastPara.Text).TrimEnd('\r', '\n', ' ');
            while (IsOverflowing(shape, rules) && text.Length > 5)
            {
                text = text[..^2] + "\u2026";
                if ((int)lastPara.Runs.Count > 0)
                    lastPara.Runs[1].Text = text;
            }
            return true;
        }
        return false;
    }

    // ── Navigate 헬퍼 ─────────────────────────────────────────────

    private static bool TryNavigate(string path, int slideIndex, string shapeName)
    {
        dynamic? pptApp = TryGetActiveInstance();
        if (pptApp is null) return false;
        foreach (dynamic win in pptApp.Windows)
        {
            string winPath;
            try { winPath = (string)win.Presentation.FullName; } catch { continue; }
            if (!string.Equals(winPath, path, StringComparison.OrdinalIgnoreCase)) continue;
            pptApp.Activate();
            win.Activate();
            win.View.GotoSlide(slideIndex);

            // 표 셀 여부 확인: "TableName [R2C3]" 형식
            var cellMatch = Regex.Match(shapeName, @"^(.+)\s+\[R(\d+)C(\d+)\]$");
            if (cellMatch.Success)
            {
                string tableName = cellMatch.Groups[1].Value;
                int    row       = int.Parse(cellMatch.Groups[2].Value);
                int    col       = int.Parse(cellMatch.Groups[3].Value);
                foreach (dynamic shape in win.Presentation.Slides[slideIndex].Shapes)
                {
                    if ((string)shape.Name != tableName) continue;
                    if ((int)shape.HasTable != MsoTrue) break;
                    try
                    {
                        shape.Select(MsoTrue);
                        shape.Table.Cell(row, col).Shape.TextFrame.TextRange.Select();
                    }
                    catch { shape.Select(MsoTrue); }
                    break;
                }
            }
            else
            {
                foreach (dynamic shape in win.Presentation.Slides[slideIndex].Shapes)
                {
                    if ((string)shape.Name == shapeName) { shape.Select(MsoTrue); break; }
                }
            }
            return true;
        }
        return false;
    }

    private static dynamic? FindOpenPresentation(dynamic pptApp, string path)
    {
        foreach (dynamic prs in pptApp.Presentations)
        {
            try
            {
                if (string.Equals((string)prs.FullName, path, StringComparison.OrdinalIgnoreCase))
                    return prs;
            }
            catch { }
        }
        return null;
    }

    // ── COM 연결 ──────────────────────────────────────────────────

    private static dynamic? TryGetActiveInstance()
    {
        try { return (dynamic)OleGetActiveObject("PowerPoint.Application"); }
        catch (COMException) { return null; }
    }

    private static dynamic GetOrCreateInstance()
    {
        try { return (dynamic)OleGetActiveObject("PowerPoint.Application"); }
        catch (COMException)
        {
            var pptType = Type.GetTypeFromProgID("PowerPoint.Application")
                ?? throw new InvalidOperationException("PowerPoint가 설치되어 있지 않습니다.");
            dynamic app = Activator.CreateInstance(pptType)!;
            app.Visible = MsoTrue;
            // 사용자가 PowerPoint를 닫은 뒤 호출이 오면 BckPPT가 새로 띄우고 끄지 않는다. 빈 PowerPoint의 후보라 남긴다.
            PptDiagnosticLog.Write("started-powerpoint", Environment.StackTrace.Split('\n').Skip(2).Take(4)
                .Select(l => l.Trim()).Aggregate((a, b) => a + " ← " + b));
            return app;
        }
    }

    /// <summary>
    /// 진단용 PowerPoint 상태 한 줄. PowerPoint를 새로 띄우지 않는다.
    /// 문서마다 창 수·읽기 전용·저장 여부와, BckPPT가 창 없이 열어 둔 것(held)인지 적는다.
    /// 창 없는 문서의 소유권을 알 수 없으면 "hidden-unowned"로 표시한다.
    /// </summary>
    public string DescribeState()
        => RunOnSta(() =>
        {
            var processDetails = new List<string>();
            foreach (var process in Process.GetProcessesByName("POWERPNT"))
            {
                using (process)
                {
                    try { processDetails.Add($"pid={process.Id},started={process.StartTime.ToUniversalTime():O},hwnd={process.MainWindowHandle}"); }
                    catch (Exception ex) { processDetails.Add($"pid={process.Id},error={ex.GetBaseException().Message}"); }
                }
            }
            int processes = processDetails.Count;
            string processState = $"프로세스={processes} [{string.Join("; ", processDetails)}]";
            if (TryGetActiveInstance() is not { } app) return $"ROT PowerPoint 없음 {processState}";
            var parts = new List<string> { processState };
            try
            {
                GetWindowThreadProcessId(new IntPtr((int)app.HWND), out int activePid);
                parts.Add($"rotPid={activePid} visible={(int)app.Visible == MsoTrue}");
            }
            catch (Exception ex) { parts.Add($"rotIdentityError={ex.GetBaseException().Message}"); }
            try
            {
                foreach (dynamic prs in app.Presentations)
                {
                    try
                    {
                        string path = (string)prs.FullName;
                        int windows = (int)prs.Windows.Count;
                        bool held;
                        lock (HeldOpen) held = HeldOpen.Contains(path);
                        parts.Add($"{path} 창={windows} ro={(int)prs.ReadOnly == MsoTrue} saved={(int)prs.Saved == MsoTrue}" +
                                  (windows == 0 ? held ? " held" : Owned.Any(x => ReferenceEquals(x.Presentation, (object)prs)) ? " owned-pending" : " hidden-unowned" : ""));
                    }
                    catch (Exception ex) { parts.Add($"(문서 읽기 실패: {ex.GetBaseException().Message})"); }
                }
            }
            catch (Exception ex) { parts.Add($"(목록 실패: {ex.GetBaseException().Message})"); }
            return string.Join(" | ", parts);
        });
}
