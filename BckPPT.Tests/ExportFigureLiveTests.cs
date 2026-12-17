using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using BckPPT.Mcp;
using BckPPT.PowerPoint;
using BckPPT.Services;
using UglyToad.PdfPig;

namespace BckPPT.Tests;

/// <summary>
/// 실제 PowerPoint로 export_figure를 돌려 본다. 먼저 합성 문서를 만든다:
/// <c>python BckPPT.Tests/make_export_figure_deck.py 폴더</c>. 그 폴더를 BCKPPT_LIVE_FIGURE에 주면 돈다.
/// 준비할 때 합성 문서의 창이 잠깐 뜨고, 시험은 창 없이 열고 닫는다. PowerPoint에 열려 있던 사용자 문서는 상태만 읽어 전후가 같은지 본다.
/// BCKPPT_LIVE_FIGURE_WINDOW=1이면 합성 문서를 창에 열어 보고 있던 쪽이 그대로인지도 본다(창이 잠깐 뜬다).
/// </summary>
[Collection("PptDiagnosticLog")]
public sealed class ExportFigureLiveTests
{
    private readonly StringBuilder _log = new();
    private McpServer _server = null!;

    private async Task<(bool Ok, string Text)> Call(JsonObject args)
    {
        var body = new JsonObject
        {
            ["jsonrpc"] = "2.0", ["id"] = 1, ["method"] = "tools/call",
            ["params"] = new JsonObject { ["name"] = "export_figure", ["arguments"] = args },
        };
        _log.AppendLine($"## {args.ToJsonString()}");
        var result = (await _server.HandleBodyAsync(body.ToJsonString(), CancellationToken.None))!["result"]!;
        string text = result["content"]![0]!["text"]!.GetValue<string>();
        bool ok = !result["isError"]!.GetValue<bool>();
        _log.AppendLine(text).AppendLine($"isError={!ok}").AppendLine();
        return (ok, text);
    }

    [Fact]
    public async Task ExportFigure_OnRealPowerPoint()
    {
        var dir = Environment.GetEnvironmentVariable("BCKPPT_LIVE_FIGURE");
        if (string.IsNullOrEmpty(dir)) return;
        PptDiagnosticLog.Directory = Path.Combine(dir, "logs");
        string run = Path.Combine(dir, $"run-{DateTime.Now:HHmmss}");
        Directory.CreateDirectory(run);
        string deck = Path.Combine(run, "합성 문서.pptx"), output = Path.Combine(run, "out");
        File.Copy(Path.Combine(dir, "figure-deck.pptx"), deck);
        _server = new McpServer(new McpToolCatalog(new PptComService()));
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application")!)!;
        JsonObject Args(int slide, string name, string? file = null) =>
            new() { ["file"] = file ?? deck, ["slide"] = slide, ["output_dir"] = output, ["name"] = name };
        string Out(string file) => Path.Combine(output, file);

        try
        {
            app.Visible = -1;
            Prepare(app, deck);
            string before = Describe(app);
            byte[] original = File.ReadAllBytes(deck);

            // 닫힌 파일의 가운데 쪽: 노트·댓글·다른 쪽의 흔적 없이 떼어 낸다.
            var middle = await Call(Args(2, "구성도"));
            Assert.True(middle.Ok, middle.Text);
            Assert.Contains("렌더가 같습니다", middle.Text);
            Assert.Equal(4, Directory.GetFiles(output).Length);
            Assert.DoesNotContain("다 지우지 못했습니다", middle.Text);
            AssertNoTrace(Out("구성도.pptx"), "SECRET");
            var json = JsonNode.Parse(File.ReadAllText(Out("구성도.json")))!;
            Assert.Equal(2, json["slides"]![0]!["origin_slide"]!.GetValue<int>());
            Assert.Equal(4000, json["slides"]![0]!["png"]!["width"]!.GetValue<int>());
            using (var pdf = PdfDocument.Open(Out("구성도.pdf")))
            {
                Assert.Equal(1, pdf.NumberOfPages);
                Assert.Equal(960, pdf.GetPage(1).Width, 1d);
                Assert.Contains("Server", pdf.GetPage(1).Text);
                _log.AppendLine($"PDF 글꼴: {string.Join(", ", pdf.GetPage(1).Letters.Select(l => l.FontName).Distinct())} · 작성자={pdf.Information.Author} · 제목={pdf.Information.Title}");
                Assert.All(pdf.GetPage(1).Letters, l => Assert.Matches(@"^[A-Z]{6}\+", l.FontName));   // 글꼴 일부를 파일에 넣은 표시
            }

            // 쪽 번호가 1로 바뀌는 쪽, 없는 글꼴을 쓰는 쪽은 멈추고, 허락하면 진행한다.
            foreach (var (slide, name, reason, allow) in new[] { (3, "번호", "쪽 번호", "allow_render_diff"), (4, "글꼴", "BckPPT 없는 글꼴", "allow_missing_fonts") })
            {
                var refused = await Call(Args(slide, name));
                Assert.False(refused.Ok);
                Assert.Contains(reason, refused.Text);
                Assert.Contains(allow, refused.Text);
                Assert.Empty(Directory.GetFiles(output, name + "*"));
                var args = Args(slide, name);
                args[allow] = true;
                var allowed = await Call(args);
                Assert.True(allowed.Ok, allowed.Text);
            }
            Assert.NotNull(JsonNode.Parse(File.ReadAllText(Out("번호.json")))!["slides"]![0]!["render_diff"]);

            var extras = await Call(Args(5, "남는정보"));
            Assert.True(extras.Ok, extras.Text);
            foreach (var expected in new[] { "엑셀 전체 자료", "왼쪽 25%", "원본자료.xlsx", "숨긴 상자", "합성 작성자" }) Assert.Contains(expected, extras.Text);
            string manifest = File.ReadAllText(Out("남는정보.json"));
            Assert.DoesNotContain("secret-folder", manifest);
            Assert.DoesNotContain("합성 작성자", manifest);

            var hidden = await Call(Args(6, "숨긴쪽"));
            Assert.True(hidden.Ok, hidden.Text);
            Assert.Contains("숨김을 풀었습니다", hidden.Text);
            using (var pdf = PdfDocument.Open(Out("숨긴쪽.pdf"))) Assert.Equal(1, pdf.NumberOfPages);

            Assert.False((await Call(Args(99, "없는쪽"))).Ok);
            Assert.Equal(original, File.ReadAllBytes(deck));
            Assert.Equal(before, Describe(app));

            // 이미 열려 있고 저장 안 한 고침이 있는 문서.
            bool window = Environment.GetEnvironmentVariable("BCKPPT_LIVE_FIGURE_WINDOW") == "1";
            string opened = Path.Combine(run, "열린 문서.pptx");
            File.Copy(deck, opened);
            string beside = Path.Combine(run, "옆 문서.pptx");   // 도구의 대상이 아닌데 열려 있는 문서
            File.Copy(deck, beside);
            dynamic other = app.Presentations.Open(beside, 0, 0, window ? -1 : 0);
            dynamic prs = app.Presentations.Open(opened, 0, 0, window ? -1 : 0);
            if (window)
            {
                prs.Windows[1].View.GotoSlide(5);
                prs.Slides[5].Shapes[1].Select();
            }
            uint clipboard = GetClipboardSequenceNumber();
            try
            {
                // 저장됨이던 문서는 저장됨으로 남아야 한다. 고친 뒤에만 보면 표시가 바뀌어도 알 수 없다.
                Assert.Equal((-1, -1), ((int)prs.Saved, (int)other.Saved));
                string clean = Describe(app);
                foreach (int slide in new[] { 2, 5 })
                {
                    var kept = await Call(Args(slide, $"저장됨{slide}", opened));
                    Assert.True(kept.Ok, kept.Text);
                    Assert.DoesNotContain("저장 표시가", kept.Text);
                    Assert.Equal(clean, Describe(app));
                }

                prs.Slides[2].Shapes[1].TextFrame.TextRange.Text = "UNSAVED EDIT";
                string open = Describe(app);
                var dirty = await Call(Args(2, "고침", opened));
                Assert.True(dirty.Ok, dirty.Text);
                Assert.Contains("저장 안 한 고침", dirty.Text);
                using (var pdf = PdfDocument.Open(Out("고침.pdf"))) Assert.Contains("UNSAVED", pdf.GetPage(1).Text);
                Assert.Equal(open, Describe(app));
                Assert.Equal(original, File.ReadAllBytes(opened));
                Assert.Equal(clipboard, GetClipboardSequenceNumber());
            }
            finally { foreach (dynamic p in new[] { prs, other }) { p.Saved = -1; p.Close(); } }
            Assert.Equal(before, Describe(app));
        }
        finally
        {
            await File.WriteAllTextAsync(Path.Combine(dir, "figure-live.log"), _log.ToString());
            QuitIfEmpty(app);
        }
    }

    /// <summary>PowerPoint가 꺼져 있을 때: 띄워서 만들고, 끝나면 프로세스가 남지 않는다. BCKPPT_LIVE_FIGURE_COLD=1이고 PowerPoint가 없을 때만 돈다.</summary>
    [Fact]
    public async Task ExportFigure_StartsAndQuitsPowerPoint()
    {
        var dir = Environment.GetEnvironmentVariable("BCKPPT_LIVE_FIGURE");
        if (string.IsNullOrEmpty(dir) || Environment.GetEnvironmentVariable("BCKPPT_LIVE_FIGURE_COLD") != "1") return;
        Assert.Empty(Process.GetProcessesByName("POWERPNT"));
        PptDiagnosticLog.Directory = Path.Combine(dir, "logs");
        _server = new McpServer(new McpToolCatalog(new PptComService()));
        string output = Path.Combine(dir, $"cold-{DateTime.Now:HHmmss}");
        foreach (var (slide, ok) in new[] { (2, true), (99, false) })   // 성공할 때와 실패할 때
        {
            var made = await Call(new() { ["file"] = Path.Combine(dir, "figure-deck.pptx"), ["slide"] = slide, ["output_dir"] = output, ["name"] = $"꺼짐{slide}" });
            Assert.True(made.Ok == ok, made.Text);
            Assert.DoesNotContain("끄지", made.Text);
            var watch = Stopwatch.StartNew();
            while (Process.GetProcessesByName("POWERPNT").Length > 0 && watch.Elapsed < TimeSpan.FromSeconds(20)) await Task.Delay(200);
            Assert.Empty(Process.GetProcessesByName("POWERPNT"));
            _log.AppendLine($"PowerPoint 끝남: {watch.ElapsedMilliseconds}ms");
        }
        Assert.Equal(4, Directory.GetFiles(output).Length);
        await File.WriteAllTextAsync(Path.Combine(dir, "figure-cold.log"), _log.ToString());
    }

    /// <summary>PowerPoint가 만든 암호·쓰기 암호·옛 형식·매크로 형식·OLE 문서. 암호 창이 뜨면 시간 안에 끝나지 않는다.</summary>
    [Fact]
    public async Task ExportFigure_ProtectedAndOtherFormats()
    {
        var dir = Environment.GetEnvironmentVariable("BCKPPT_LIVE_FIGURE");
        if (string.IsNullOrEmpty(dir)) return;
        PptDiagnosticLog.Directory = Path.Combine(dir, "logs");
        string run = Directory.CreateDirectory(Path.Combine(dir, $"formats-{DateTime.Now:HHmmss}")).FullName, output = Path.Combine(run, "out");
        _server = new McpServer(new McpToolCatalog(new PptComService()));
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application")!)!;
        async Task<(bool Ok, string Text)> Export(string file, string name)
        {
            var watch = Stopwatch.StartNew();
            var result = await Call(new() { ["file"] = file, ["slide"] = 2, ["output_dir"] = output, ["name"] = name, ["allow_render_diff"] = false });
            _log.AppendLine($"{name}: {watch.ElapsedMilliseconds}ms");
            return result;
        }
        try
        {
            string before = Describe(app);
            foreach (var (name, extension, format, password, write) in new[]
            {
                ("암호", ".pptx", 24, "pw", ""), ("쓰기암호", ".pptx", 24, "", "pw"), ("옛암호", ".ppt", 1, "pw", ""),
                ("옛형식", ".ppt", 1, "", ""), ("매크로형식", ".pptm", 25, "", ""), ("OLE", ".pptx", 24, "", ""),
            })
            {
                string file = Path.Combine(run, name + extension);
                bool locked = password + write != "";
                dynamic prs = app.Presentations.Open(Path.Combine(dir, "figure-deck.pptx"), -1, -1, 0);
                try
                {
                    if (name == "OLE")
                    {
                        string attached = Path.Combine(run, "붙인 글.txt");
                        File.WriteAllText(attached, "합성");
                        prs.Slides[2].Shapes.AddOLEObject(60, 340, 100, 60, "", attached, 0, "", 0, "", 0);
                    }
                    if (password != "") prs.Password = password;
                    if (write != "") prs.WritePassword = write;
                    prs.SaveAs(file, format);
                    if (locked && extension == ".pptx")   // 열려 있는 암호 문서: 사본에 암호가 남아 멈춘다
                    {
                        var opened = await Export(file, name + "열림");
                        Assert.False(opened.Ok);
                        Assert.Contains("암호", opened.Text);
                    }
                }
                finally { prs.Saved = -1; prs.Close(); }

                var made = await Export(file, name);
                Assert.True(made.Ok == !locked, $"{name}: {made.Text}");
                if (locked) Assert.Contains("암호", made.Text);
                if (name == "OLE") Assert.Contains("OLE 개체", made.Text);
                Assert.Equal(before, Describe(app));
            }
            foreach (var pptx in Directory.GetFiles(output, "*.pptx"))
                using (var zip = ZipFile.OpenRead(pptx)) Assert.DoesNotContain(zip.Entries, e => e.FullName.Contains("vba"));
        }
        finally
        {
            await File.WriteAllTextAsync(Path.Combine(dir, "figure-formats.log"), _log.ToString());
            QuitIfEmpty(app);
        }
    }

    /// <summary>시험이 띄운 PowerPoint를 끈다. 사용자 문서가 하나라도 있으면 둔다.</summary>
    private static void QuitIfEmpty(dynamic app)
    {
        try { if ((int)app.Presentations.Count == 0 && (int)app.Windows.Count == 0) app.Quit(); } catch { }
    }

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern uint GetClipboardSequenceNumber();

    /// <summary>
    /// python-pptx로 만들 수 없는 것을 더한다. 2쪽은 둘째 마스터(테마 글꼴·바탕색·마스터 글)를 쓰고 표와 SmartArt가 있다 —
    /// 원래 마스터와 나머지 레이아웃이 지워져도 모양이 같아야 한다.
    /// </summary>
    private static void Prepare(dynamic app, string deck)
    {
        dynamic prs = app.Presentations.Open(deck, 0, 0, -1);   // 창이 있어야 SmartArt 목록이 생긴다
        try
        {
            prs.Designs[1].Name = "SECRET-MASTER";
            dynamic design = prs.Designs.Add("둘째 마스터");
            dynamic master = design.SlideMaster;
            string themeFont = FontAvailability.IsAvailable("HY헤드라인M") ? "HY헤드라인M" : "궁서";
            foreach (int script in new[] { 1, 3 })   // msoThemeLatin, msoThemeEastAsian
                master.Theme.ThemeFontScheme.MinorFont.Item(script).Name = themeFont;
            master.Background.Fill.ForeColor.RGB = 0xF0F8E8;
            master.Shapes.AddTextbox(1, 40, 500, 300, 24).TextFrame.TextRange.Text = "마스터 글";
            dynamic layout = master.CustomLayouts.Add(1);
            master.CustomLayouts.Add(2).Name = "SECRET-LAYOUT";
            dynamic figure = prs.Slides[2];
            figure.CustomLayout = layout;
            dynamic table = figure.Shapes.AddTable(2, 2, 60, 340, 300, 60);
            table.Table.Cell(1, 1).Shape.TextFrame.TextRange.Text = "표 칸 Cell";
            figure.Shapes.AddSmartArt(app.SmartArtLayouts[1], 500, 330, 300, 150);
            prs.SectionProperties.AddBeforeSlide(1, "SECRET-SECTION");
            prs.SectionProperties.AddBeforeSlide(2, "둘째 구역");
            prs.Slides[2].Comments.Add(10, 10, "SECRET-REVIEWER", "가", "SECRET-COMMENT");
            prs.Save();
        }
        finally { prs.Saved = -1; prs.Close(); }
    }

    /// <summary>열린 문서마다 쪽 수·저장 표시·창 수·보고 있는 쪽·선택한 도형과 활성 창. 읽기만 한다.</summary>
    private static string Describe(dynamic app)
    {
        var lines = new List<string>();
        foreach (dynamic prs in app.Presentations)
        {
            string shown = "";
            try { if ((int)prs.Windows.Count > 0) shown = Convert.ToString(prs.Windows[1].View.Slide.SlideIndex); } catch { shown = "?"; }
            try { if ((int)prs.Windows.Count > 0 && (int)prs.Windows[1].Selection.Type == 2) shown += "|" + (string)prs.Windows[1].Selection.ShapeRange[1].Name; } catch { }
            lines.Add($"{(string)prs.FullName}|{(int)prs.Slides.Count}|{(int)prs.Saved}|{(int)prs.Windows.Count}|{shown}");
        }
        try { if ((int)app.Windows.Count > 0) lines.Add("활성 창: " + (string)app.ActiveWindow.Caption); } catch { }
        return string.Join("\n", lines);
    }

    private static void AssertNoTrace(string pptx, string word)
    {
        using var zip = ZipFile.OpenRead(pptx);
        Assert.DoesNotContain(zip.Entries, e => Regex.IsMatch(e.FullName, "notesSlide|comment|authors|thumbnail|slide2|slideMaster2|slideLayout2"));
        foreach (var entry in zip.Entries.Where(e => e.FullName.EndsWith(".xml") || e.FullName.EndsWith(".rels")))
        {
            using var reader = new StreamReader(entry.Open());
            Assert.False(reader.ReadToEnd().Contains(word), $"{entry.FullName}에 {word}가 남았습니다.");
        }
    }
}
