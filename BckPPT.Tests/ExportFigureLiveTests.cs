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
/// 문서는 모두 창 없이 열고 닫는다. PowerPoint에 열려 있던 사용자 문서는 상태만 읽어 전후가 같은지 본다.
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
            dynamic prs = app.Presentations.Open(opened, 0, 0, window ? -1 : 0);
            try
            {
                prs.Slides[2].Shapes[1].TextFrame.TextRange.Text = "UNSAVED EDIT";
                if (window) prs.Windows[1].View.GotoSlide(5);
                string open = Describe(app);
                var dirty = await Call(Args(2, "고침", opened));
                Assert.True(dirty.Ok, dirty.Text);
                Assert.Contains("저장 안 한 고침", dirty.Text);
                using (var pdf = PdfDocument.Open(Out("고침.pdf"))) Assert.Contains("UNSAVED", pdf.GetPage(1).Text);
                Assert.Equal(open, Describe(app));
                Assert.Equal(original, File.ReadAllBytes(opened));
            }
            finally { prs.Saved = -1; prs.Close(); }
            Assert.Equal(before, Describe(app));
        }
        finally { await File.WriteAllTextAsync(Path.Combine(dir, "figure-live.log"), _log.ToString()); }
    }

    /// <summary>
    /// python-pptx로 만들 수 없는 것을 더한다. 2쪽은 둘째 마스터(테마 글꼴·바탕색·마스터 글)를 쓰고 표와 SmartArt가 있다 —
    /// 원래 마스터와 나머지 레이아웃이 지워져도 모양이 같아야 한다.
    /// </summary>
    private static void Prepare(dynamic app, string deck)
    {
        dynamic prs = app.Presentations.Open(deck, 0, 0, 0);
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

    /// <summary>열린 문서마다 쪽 수·저장 표시·창 수·보고 있는 쪽. 읽기만 한다.</summary>
    private static string Describe(dynamic app)
    {
        var lines = new List<string>();
        foreach (dynamic prs in app.Presentations)
        {
            string shown = "";
            try { if ((int)prs.Windows.Count > 0) shown = Convert.ToString(prs.Windows[1].View.Slide.SlideIndex); } catch { shown = "?"; }
            lines.Add($"{(string)prs.FullName}|{(int)prs.Slides.Count}|{(int)prs.Saved}|{(int)prs.Windows.Count}|{shown}");
        }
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
