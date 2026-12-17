using System.Drawing;
using System.Drawing.Imaging;
using System.IO.Compression;
using System.Text.Json.Nodes;
using BckPPT.Mcp;
using BckPPT.Models;
using BckPPT.PowerPoint;
using BckPPT.Services;
using DocumentFormat.OpenXml.Packaging;

namespace BckPPT.Tests;

[Collection("PptDiagnosticLog")]
public sealed class ExportFigureTests : IDisposable
{
    private readonly string _dir = Directory.CreateTempSubdirectory("bckppt-figure-tests-").FullName;
    private readonly FakePptComService _ppt = new();
    private string Out => Path.Combine(_dir, "out");
    private string Deck => Path.Combine(_dir, "원래 문서.pptx");

    static ExportFigureTests() => PptDiagnosticLog.Directory = Path.Combine(Path.GetTempPath(), "bckppt-tests-logs");

    public ExportFigureTests()
    {
        File.Copy(Fixture, Deck);
        _ppt.OnExtractFigure = r => Extract(r);
    }

    public void Dispose() => Directory.Delete(_dir, recursive: true);

    private static string Fixture => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "Assets", "icon.pptx"));

    /// <summary>PowerPoint 대신 픽스처 PPTX와 그림을 작업 폴더에 둔다. dot이면 떼어 낸 그림에 점 하나를 더 찍는다.</summary>
    private static FigureExtraction Extract(FigureExtractRequest r, bool dot = false, string font = "맑은 고딕", bool unsaved = false)
    {
        string At(string file) => Path.Combine(r.WorkDirectory, file);
        File.Copy(Fixture, At("figure.pptx"));
        File.WriteAllText(At("figure.pdf"), "%PDF-");
        Png(At("source.png"), false);
        Png(At("figure.png"), dot);
        return new(At("figure.pptx"), At("figure.pdf"), [new(r.Slides[0], At("source.png"), At("figure.png"), false)],
            960, 540, 5, [new(font, "상자 1")], "16.0.1", "원래 문서.pptx", true, unsaved, []);

        static void Png(string path, bool dot)
        {
            using var image = new Bitmap(96, 54);
            using (var g = Graphics.FromImage(image)) g.Clear(Color.White);
            if (dot) image.SetPixel(48, 27, Color.Black);
            image.Save(path, ImageFormat.Png);
        }
    }

    private FigureExportOptions Options(bool fonts = false, bool diff = false, bool overwrite = false, string name = "그림", bool bundle = false) =>
        new(Deck, [2], Out, name, AllowMissingFonts: fonts, AllowRenderDiff: diff, Overwrite: overwrite, Output: bundle ? FigureOutput.FilesAndBundle : FigureOutput.Files);

    private FigureExportResult Export(FigureExportOptions options) => new FigureExporter(_ppt, f => f != "없는 글꼴").Export(options);

    private void AssertNothingLeft()
    {
        Assert.False(Directory.Exists(Out));
        Assert.False(Directory.Exists(_ppt.LastFigureRequest!.WorkDirectory));
    }

    [Fact]
    public void 네_파일을_만들고_json에_쪽을_배열로_적는다()
    {
        _ppt.OnExtractFigure = r => Extract(r, unsaved: true);
        var result = Export(Options());

        Assert.Equal(["그림.json", "그림.pdf", "그림.png", "그림.pptx"], Directory.GetFiles(Out).Select(Path.GetFileName).Order());
        var text = File.ReadAllText(result.JsonPath);
        var json = JsonNode.Parse(text)!;
        Assert.Equal(Sha(result.PptxPath), json["pptx_sha256"]!.GetValue<string>());
        Assert.Equal(Sha(result.PdfPath), json["pdf_sha256"]!.GetValue<string>());
        Assert.Equal(Sha(result.PngPath), json["png_sha256"]!.GetValue<string>());
        // 셀독스 figure_source(계획 §3.1)와 같은 이름들. 바꾸면 그쪽도 함께 고친다.
        Assert.Equal("pptx-figure", json["kind"]!.GetValue<string>());
        foreach (var key in new[] { "v", "renderer", "rendered_at", "slide_size_pt", "fonts_missing" }) Assert.NotNull(json[key]);
        Assert.Equal("원래 문서.pptx", json["origin"]!["file_name"]!.GetValue<string>());
        Assert.Equal(2, json["origin"]!["slide"]!.GetValue<int>());
        var slide = Assert.Single(json["slides"]!.AsArray())!;
        Assert.Equal(2, slide["origin_slide"]!.GetValue<int>());
        Assert.Equal(Sha(result.PngPath), slide["png"]!["sha256"]!.GetValue<string>());
        Assert.Equal(96, slide["png"]!["width"]!.GetValue<int>());
        Assert.Null(slide["render_diff"]);
        Assert.Equal(Sha(Deck), json["origin"]!["sha256"]!.GetValue<string>());
        Assert.True(json["origin"]!["unsaved_changes"]!.GetValue<bool>());
        Assert.DoesNotContain(Path.GetFileName(_dir), text);   // 경로는 싣지 않는다
        Assert.False(Directory.Exists(_ppt.LastFigureRequest!.WorkDirectory));
    }

    [Fact]
    public void 없는_글꼴이면_이름을_알리고_멈추며_허락하면_json에_적는다()
    {
        _ppt.OnExtractFigure = r => Extract(r, font: "없는 글꼴");
        var refused = Assert.Throws<FigureRefusedException>(() => Export(Options()));
        Assert.Contains("없는 글꼴(상자 1)", refused.Message);
        AssertNothingLeft();

        var json = JsonNode.Parse(File.ReadAllText(Export(Options(fonts: true)).JsonPath))!;
        Assert.Equal("없는 글꼴", Assert.Single(json["fonts_missing"]!.AsArray())!.GetValue<string>());
    }

    [Fact]
    public void 렌더가_다르면_자리를_알리고_멈추며_허락하면_json에_적는다()
    {
        _ppt.OnExtractFigure = r => Extract(r, dot: true);
        var refused = Assert.Throws<FigureRefusedException>(() => Export(Options(fonts: true)));
        Assert.Contains("왼쪽 480·위 270에서 10×10pt", refused.Message);
        AssertNothingLeft();

        var json = JsonNode.Parse(File.ReadAllText(Export(Options(diff: true)).JsonPath))!;
        Assert.Equal(1, json["slides"]![0]!["render_diff"]!["different_pixels"]!.GetValue<int>());
    }

    [Fact]
    public void PowerPoint가_실패하거나_시간이_지나면_아무것도_남기지_않는다()
    {
        _ppt.OnExtractFigure = r => { Extract(r); throw new PptComTimeoutException(TimeSpan.FromSeconds(1)); };
        Assert.Throws<PptComTimeoutException>(() => Export(Options()));
        AssertNothingLeft();
    }

    [Fact]
    public void 이미_있는_파일은_overwrite일_때만_바꾸고_원래_문서는_바꾸지_않는다()
    {
        Directory.CreateDirectory(Out);
        string png = Path.Combine(Out, "그림.png");
        File.WriteAllText(png, "옛 그림");
        Assert.Throws<IOException>(() => Export(Options()));
        Assert.Null(_ppt.LastFigureRequest);               // PowerPoint를 부르기 전에 멈춘다
        Assert.Equal("옛 그림", File.ReadAllText(png));
        Assert.Single(Directory.GetFiles(Out));

        Export(Options(overwrite: true));
        Assert.Equal(4, Directory.GetFiles(Out).Length);
        Assert.NotEqual("옛 그림"u8.ToArray(), File.ReadAllBytes(png));

        Assert.Throws<ArgumentException>(() => Export(new(Deck, [2], _dir, "원래 문서", Overwrite: true)));
    }

    [Theory]
    [InlineData("")]
    [InlineData("a/b")]
    [InlineData(@"..\a")]
    [InlineData("a.")]
    public void 이름에_폴더를_받지_않는다(string name) => Assert.Throws<ArgumentException>(() => Export(Options(name: name)));

    [Fact]
    public void 묶음은_네_파일을_압축하지_않고_그대로_담는다()
    {
        var result = Export(Options(bundle: true));

        Assert.Equal(Path.Combine(Out, "그림.figure.zip"), result.BundlePath);
        Assert.Equal(5, Directory.GetFiles(Out).Length);
        using (var zip = ZipFile.OpenRead(result.BundlePath!))
        {
            // 셀독스는 맨 위에 네 파일만 있어야 받는다.
            Assert.Equal(["그림.json", "그림.pdf", "그림.png", "그림.pptx"], zip.Entries.Select(e => e.FullName).Order());
            foreach (var entry in zip.Entries)
            {
                using var stream = entry.Open();
                using var bytes = new MemoryStream();
                stream.CopyTo(bytes);
                Assert.Equal(File.ReadAllBytes(Path.Combine(Out, entry.Name)), bytes.ToArray());
            }
        }
        var header = File.ReadAllBytes(result.BundlePath!);
        Assert.Equal(0, BitConverter.ToUInt16(header, 8));                        // STORE
        Assert.Equal(0x800, BitConverter.ToUInt16(header, 6) & 0x801);            // 이름은 UTF-8, 암호 없음
        Assert.False(Directory.Exists(_ppt.LastFigureRequest!.WorkDirectory));
        Assert.Contains(result.BundlePath!, _ppt.LastFigureRequest.Targets);
    }

    [Fact]
    public void 전의_묶음은_overwrite일_때만_바꾸고_묶음_없이_내보내면_남은_것을_알린다()
    {
        Directory.CreateDirectory(Out);
        string old = Path.Combine(Out, "그림.figure.zip");
        File.WriteAllText(old, "옛 묶음");
        Assert.Throws<IOException>(() => Export(Options(bundle: true)));
        Assert.Null(_ppt.LastFigureRequest);
        Assert.Single(Directory.GetFiles(Out));

        var without = Export(Options());
        Assert.Null(without.BundlePath);
        Assert.Equal(old, without.OldBundlePath);
        Assert.Equal("옛 묶음", File.ReadAllText(old));

        var with = Export(Options(overwrite: true, bundle: true));
        Assert.Null(with.OldBundlePath);
        using var zip = ZipFile.OpenRead(old);
        Assert.Equal(4, zip.Entries.Count);
    }

    [Fact]
    public void 묶음을_놓지_못하면_네_파일도_남기지_않는다()
    {
        Directory.CreateDirectory(Path.Combine(Out, "그림.figure.zip"));   // 같은 이름의 폴더가 자리를 막고 있다
        Assert.ThrowsAny<Exception>(() => Export(Options(bundle: true)));
        Assert.Empty(Directory.GetFiles(Out));
        Assert.False(Directory.Exists(_ppt.LastFigureRequest!.WorkDirectory));
    }

    [Fact]
    public void 옮기다_실패하면_옛_파일을_되돌린다()
    {
        string Make(string name, string text) { var p = Path.Combine(_dir, name); File.WriteAllText(p, text); return p; }
        string a = Make("a.new", "새 a"), b = Make("b.new", "새 b"), oldA = Make("a", "옛 a"), oldB = Make("b", "옛 b");
        string[] before = Directory.GetFiles(_dir);
        using (new FileStream(oldB, FileMode.Open, FileAccess.Read, FileShare.Read))   // 다른 프로그램이 쥔 파일
            Assert.ThrowsAny<IOException>(() => FilePublisher.Publish([(a, oldA), (b, oldB)], overwrite: true));
        Assert.Equal("옛 a", File.ReadAllText(oldA));
        Assert.Equal("옛 b", File.ReadAllText(oldB));
        Assert.Equal(before, Directory.GetFiles(_dir));
    }

    [Fact]
    public void 노트와_미리보기_그림을_빼고_남는_정보를_알린다()
    {
        string path = Path.Combine(_dir, "clean.pptx");
        File.Copy(Fixture, path);
        const string ns = "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
        using (var document = PresentationDocument.Open(path, true))
        {
            var slide = document.PresentationPart!.SlideParts.First();
            Feed(slide.AddNewPart<NotesSlidePart>(), $"<p:notes {ns}><p:cSld><p:spTree/></p:cSld></p:notes>");
            if (document.ThumbnailPart is null) document.AddThumbnailPart(ThumbnailPartType.Jpeg).FeedData(new MemoryStream([1, 2, 3]));
            Feed(slide.AddNewPart<UserDefinedTagsPart>(), $"<p:tagLst {ns}><p:tag name=\"BCKPPT_SOURCE\" val=\"C:\\secret\\a.png\"/></p:tagLst>");
            slide.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject", new Uri("file:///C:/secret/표.xlsx"));
            var tree = slide.Slide.CommonSlideData!.ShapeTree!;
            tree.AppendChild(new DocumentFormat.OpenXml.Presentation.Picture(
                $"<p:pic {ns}><p:nvPicPr><p:cNvPr id=\"900\" name=\"잘린 그림\" descr=\"C:\\secret\\원본.png\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>" +
                "<p:blipFill><a:blip/><a:srcRect l=\"25000\" r=\"-5000\"/><a:stretch/></p:blipFill><p:spPr/></p:pic>"));
            document.PackageProperties.Creator = "홍길동";
        }

        FigurePackage.Clean(path);

        using (var document = PresentationDocument.Open(path, false))
        {
            Assert.Null(document.ThumbnailPart);
            Assert.Null(document.PresentationPart!.SlideParts.First().NotesSlidePart);
        }
        var left = FigurePackage.ReadLeftovers(path);
        Assert.Contains(left, l => l.Kind == "cropped_picture" && l.Name == "잘린 그림" && l.Detail.Contains("왼쪽 25%") && !l.Detail.Contains("오른쪽"));
        Assert.Contains(left, l => l.Kind == "external_link" && l.Name == "표.xlsx" && l.Detail.Contains("secret"));
        Assert.Contains(left, l => l.Kind == "tag" && l.Name == "BCKPPT_SOURCE");
        Assert.Contains(left, l => l.Kind == "path_text");
        Assert.Contains(left, l => l.Kind == "document_property" && l.Detail == "홍길동");
        Assert.DoesNotContain(left, l => l.Name.Contains("secret") || l.ManifestDetail.Contains("secret") || l.ManifestDetail.Contains("홍길동"));

        static void Feed(OpenXmlPart part, string xml) => part.FeedData(new MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml)));
    }

    [Fact]
    public void 동영상과_소리와_애니메이션과_쪽_사이_링크를_알린다()
    {
        string path = Path.Combine(_dir, "media.pptx");
        File.Copy(Fixture, path);
        const string ns = "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        static string Shape(int id, string name, string link) =>
            $"<p:sp {ns}><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"{name}\">{link}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>";
        static string Target(string element, int id) => $"<p:{element}><p:cBhvr><p:cTn/><p:tgtEl><p:spTgt spid=\"{id}\"/></p:tgtEl></p:cBhvr></p:{element}>";
        using (var document = PresentationDocument.Open(path, true))
        {
            var slide = document.PresentationPart!.SlideParts.First();
            var video = document.CreateMediaDataPart("video/mp4", ".mp4");
            video.FeedData(new MemoryStream(new byte[3 << 20]));
            slide.AddVideoReferenceRelationship(video, "rVideo");
            slide.AddMediaReferenceRelationship(video, "rMedia");
            var sound = document.CreateMediaDataPart("audio/wav", ".wav");
            sound.FeedData(new MemoryStream(new byte[2048]));
            slide.AddAudioReferenceRelationship(sound, "rSound");
            var tree = slide.Slide.CommonSlideData!.ShapeTree!;
            tree.AppendChild(new DocumentFormat.OpenXml.Presentation.Picture(
                $"<p:pic {ns}><p:nvPicPr><p:cNvPr id=\"910\" name=\"시연 영상\"/><p:cNvPicPr/><p:nvPr><a:videoFile r:link=\"rVideo\"/></p:nvPr></p:nvPicPr><p:blipFill/><p:spPr/></p:pic>"));
            foreach (var xml in new[]
            {
                Shape(911, "목차로", "<a:hlinkClick r:id=\"\" action=\"ppaction://hlinksldjump\"/>"),
                Shape(912, "다음", "<a:hlinkClick r:id=\"\" action=\"ppaction://hlinkshowjump?jump=nextslide\"/>"),
                Shape(913, "끝내기", "<a:hlinkClick r:id=\"\" action=\"ppaction://hlinkshowjump?jump=endshow\"/>"),
            }) tree.AppendChild(new DocumentFormat.OpenXml.Presentation.Shape(xml));
            slide.Slide.Transition = new DocumentFormat.OpenXml.Presentation.Transition(
                $"<p:transition {ns}><p:sndAc><p:stSnd><p:snd r:embed=\"rSound\" name=\"박수.wav\"/></p:stSnd></p:sndAc></p:transition>");
            slide.Slide.Timing = new DocumentFormat.OpenXml.Presentation.Timing(
                $"<p:timing {ns}><p:tnLst><p:par><p:cTn><p:childTnLst>{Target("set", 911)}{Target("animEffect", 911)}{Target("set", 912)}{Target("cmd", 910)}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>");
        }

        var left = FigurePackage.ReadLeftovers(path);
        Assert.Equal(("시연 영상", "동영상 3.0MB"), Only("embedded_video"));   // 관계가 둘이어도 한 번
        Assert.Equal(("박수.wav", "소리 2KB"), Only("embedded_audio"));
        Assert.Equal(("애니메이션", "애니메이션 개체 2개"), Only("animation"));   // 동영상 재생은 세지 않는다
        int first;
        using (var document = PresentationDocument.Open(path, false))
        {
            var presentation = document.PresentationPart!;
            string part = presentation.GetIdOfPart(presentation.SlideParts.First());
            first = (int)presentation.Presentation.SlideIdList!.Elements<DocumentFormat.OpenXml.Presentation.SlideId>().Single(s => s.RelationshipId == part).Id!.Value;
        }
        Assert.Equal(["목차로", "다음"], FigurePackage.ReadSlideLinks(path, [first]).Select(l => l.Name));

        (string, string) Only(string kind) { var l = Assert.Single(left, l => l.Kind == kind); return (l.Name, l.ManifestDetail); }
    }

    [Fact]
    public void 동영상만_있는_쪽은_애니메이션으로_알리지_않는다()
    {
        string path = Path.Combine(_dir, "play.pptx");
        File.Copy(Fixture, path);
        using (var document = PresentationDocument.Open(path, true))
            document.PresentationPart!.SlideParts.First().Slide.Timing = new DocumentFormat.OpenXml.Presentation.Timing(
                "<p:timing xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"><p:tnLst><p:video><p:cMediaNode><p:cTn/><p:tgtEl><p:spTgt spid=\"4\"/></p:tgtEl></p:cMediaNode></p:video></p:tnLst></p:timing>");
        Assert.DoesNotContain(FigurePackage.ReadLeftovers(path), l => l.Kind == "animation");
    }

    [Fact]
    public void 뺀_내장_글꼴과_끊긴_링크를_json에_적는다()
    {
        _ppt.OnExtractFigure = r => Extract(r) with { RemovedFonts = ["사내 글꼴"], SlideLinks = [new("slide_link", 1, "목차로", "설명", "다른 쪽으로 가는 링크")] };
        var json = JsonNode.Parse(File.ReadAllText(Export(Options()).JsonPath))!;
        Assert.Equal("사내 글꼴", Assert.Single(json["fonts_removed"]!.AsArray())!.GetValue<string>());
        Assert.Equal("목차로", Assert.Single(json["leftovers"]!.AsArray(), l => l!["kind"]!.GetValue<string>() == "slide_link")!["name"]!.GetValue<string>());
    }

    [Theory]
    [InlineData("Server 1", true, false)]
    [InlineData("서버", false, true)]
    [InlineData("서버 API", true, true)]
    [InlineData("→", true, true)]     // 어느 글꼴로 그려질지 알 수 없는 글자
    [InlineData(" \r", false, false)]
    public void 글에_쓰이는_글꼴_종류를_가른다(string text, bool latin, bool eastAsian) =>
        Assert.Equal((latin, eastAsian), PptComService.ScriptsIn(text));

    [Fact]
    public void 설치된_글꼴은_두_이름_모두_있고_레지스트리_대체는_없는_글꼴이다()
    {
        Assert.True(FontAvailability.IsAvailable("Arial"));
        Assert.True(FontAvailability.IsAvailable("Malgun Gothic"));
        Assert.True(FontAvailability.IsAvailable("맑은 고딕"));
        Assert.False(FontAvailability.IsAvailable("BckPPT 없는 글꼴"));
        Assert.False(FontAvailability.IsAvailable("Helvetica"));   // Windows가 Arial로 바꿔 잡는다
    }

    [Fact]
    public async Task Mcp_도구가_이유를_오류로_돌려주고_기본_이름을_쓴다()
    {
        _ppt.OnExtractFigure = r => Extract(r, dot: true);
        var server = new McpServer(new McpToolCatalog(_ppt));
        async Task<(bool Error, string Text)> Call(bool allow, bool bundle = false)
        {
            var body = new JsonObject
            {
                ["jsonrpc"] = "2.0", ["id"] = 1, ["method"] = "tools/call",
                ["params"] = new JsonObject
                {
                    ["name"] = "export_figure",
                    ["arguments"] = new JsonObject { ["file"] = Deck, ["slide"] = 2, ["output_dir"] = Out, ["allow_render_diff"] = allow, ["bundle"] = bundle, ["overwrite"] = allow },
                },
            };
            var result = (await server.HandleBodyAsync(body.ToJsonString(), CancellationToken.None))!["result"]!;
            return (result["isError"]!.GetValue<bool>(), result["content"]![0]!["text"]!.GetValue<string>());
        }

        var refused = await Call(false);
        Assert.True(refused.Error);
        Assert.Contains("allow_render_diff", refused.Text);
        Assert.Equal(4000, _ppt.LastFigureRequest!.LongEdgePx);
        AssertNothingLeft();

        var made = await Call(true);
        Assert.False(made.Error, made.Text);
        Assert.Contains("허락을 받아", made.Text);
        Assert.True(File.Exists(Path.Combine(Out, "원래 문서_p2.json")));
        Assert.DoesNotContain("묶음", made.Text);

        var bundled = await Call(true, bundle: true);
        Assert.False(bundled.Error, bundled.Text);
        Assert.Contains("원래 문서_p2.figure.zip", bundled.Text);
        Assert.Contains("전에 만든 묶음", (await Call(true)).Text);
    }

    private static string Sha(string path) =>
        Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant();
}
