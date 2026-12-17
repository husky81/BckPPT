using System.IO;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using BckPPT.Models;
using DocumentFormat.OpenXml.Packaging;

namespace BckPPT.PowerPoint;

/// <summary>
/// 떼어 낸 PPTX의 파일 안쪽 일. PowerPoint로 나머지 쪽을 지워도 파일에는 노트 쪽·댓글 작성자 목록·
/// 원래 문서 첫 쪽의 미리보기 그림·편집 기록이 남는다. 그것을 빼고, 남겨 두는 정보는 목록으로 알린다.
/// </summary>
public static partial class FigurePackage
{
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>zip으로 된 PPTX인지. 암호나 권한(IRM)이 걸린 문서는 pptx라도 zip이 아니다.</summary>
    public static bool IsZip(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        Span<byte> head = stackalloc byte[2];
        return stream.ReadAtLeast(head, 2, throwOnEndOfStream: false) == 2 && head.SequenceEqual("PK"u8);
    }

    /// <summary>노트·댓글과, 지운 쪽의 흔적(미리보기 그림·편집 기록)을 뺀다.</summary>
    public static void Clean(string pptxPath)
    {
        using var document = PresentationDocument.Open(pptxPath, true);
        if (document.ThumbnailPart is { } thumbnail) document.DeletePart(thumbnail);
        var presentation = document.PresentationPart ?? throw new InvalidDataException("프레젠테이션이 없는 PPTX입니다.");
        DeleteParts(presentation, "/commentAuthors", "/authors", "/changesInfo", "/revisionInfo");
        foreach (var slide in presentation.SlideParts)
        {
            var removed = DeleteParts(slide, "/notesSlide", "/comments");
            if (removed.Count == 0) continue;
            // 새 댓글은 쪽 XML의 확장(commentRel)도 그 파일을 가리킨다. 남으면 PowerPoint가 파일을 복구하려 한다.
            foreach (var reference in slide.Slide.Descendants()
                         .Where(e => e.LocalName == "commentRel" && e.GetAttributes().Any(a => removed.Contains(a.Value ?? ""))).ToList())
                (reference.Parent ?? reference).Remove();
        }
    }

    private static HashSet<string> DeleteParts(OpenXmlPartContainer container, params string[] relationshipEndings)
    {
        var ids = new HashSet<string>(StringComparer.Ordinal);
        foreach (var part in container.Parts.ToList())
            if (relationshipEndings.Any(e => part.OpenXmlPart.RelationshipType.EndsWith(e, StringComparison.OrdinalIgnoreCase)))
                ids.Add(part.RelationshipId);
        foreach (var id in ids) container.DeletePart(id);
        return ids;
    }

    /// <summary>문서에 들어 있는 글꼴 이름(이 PC에 없어도 PowerPoint가 쓴다).</summary>
    public static IReadOnlyList<string> ReadEmbeddedFonts(string pptxPath)
    {
        using var document = PresentationDocument.Open(pptxPath, false);
        return Load(document.PresentationPart!).Descendants(P + "embeddedFont")
            .Select(f => (string?)f.Element(P + "font")?.Attribute("typeface")).OfType<string>().ToList();
    }

    /// <summary>쪽 번호 자리표시자가 쪽·레이아웃·마스터에 있는지(렌더가 다를 때 까닭을 알리는 데 쓴다).</summary>
    public static bool HasSlideNumber(string pptxPath)
    {
        using var document = PresentationDocument.Open(pptxPath, false);
        return document.PresentationPart!.SlideParts.SelectMany(Reachable).Where(IsDrawingXml).Any(p =>
            Load(p).Descendants(A + "fld").Any(f => (string?)f.Attribute("type") == "slidenum"));
    }

    /// <summary>
    /// 차트 글이 쓰는 글꼴. 차트 글은 PowerPoint의 글상자로 읽히지 않아 파일에서 읽는다.
    /// 글꼴을 정하지 않은 차트는 테마 본문 글꼴을 쓴다.
    /// </summary>
    public static IReadOnlyList<FigureFontUse> ReadChartFonts(string pptxPath)
    {
        using var document = PresentationDocument.Open(pptxPath, false);
        var result = new List<FigureFontUse>();
        foreach (var slide in document.PresentationPart!.SlideParts)
        {
            var theme = slide.SlideLayoutPart?.SlideMasterPart?.ThemePart is { } t ? Load(t) : null;
            foreach (var chart in Reachable(slide).Where(p => p.ContentType.Contains("chart+xml", StringComparison.Ordinal) ||
                                                              p.ContentType.Contains("chartex+xml", StringComparison.Ordinal)))
            {
                var explicitFonts = Load(chart).Descendants().Where(e => e.Name == A + "latin" || e.Name == A + "ea")
                    .Select(e => (string?)e.Attribute("typeface") ?? "").ToList();
                var names = explicitFonts.Where(n => n.Length > 0 && n[0] != '+').ToList();
                if (explicitFonts.Count == 0 || explicitFonts.Any(n => n.StartsWith('+')))
                    foreach (var tag in new[] { "latin", "ea" })
                        if ((string?)theme?.Descendants(A + "minorFont").FirstOrDefault()?.Element(A + tag)?.Attribute("typeface") is { Length: > 0 } minor)
                            names.Add(minor);
                result.AddRange(names.Distinct().Select(n => new FigureFontUse(n, "차트")));
            }
        }
        return result;
    }

    // ── 남는 정보 ─────────────────────────────────────────────

    public static IReadOnlyList<FigureLeftover> ReadLeftovers(string pptxPath)
    {
        using var document = PresentationDocument.Open(pptxPath, false);
        var presentation = document.PresentationPart!;
        var found = new List<FigureLeftover>();

        var slideIds = Load(presentation).Descendants(P + "sldId").Select(e => (string?)e.Attribute(R + "id")).OfType<string>().ToList();
        for (int i = 0; i < slideIds.Count; i++)
        {
            int number = i + 1;
            foreach (var part in Reachable(presentation.GetPartById(slideIds[i])))
                ReadPart(part, number, found);
        }

        foreach (var _ in presentation.CustomXmlParts)
            found.Add(new("custom_xml", null, "사용자 XML", "문서에 딸린 사용자 XML 데이터", "사용자 XML 데이터"));
        ReadProperties(document, found);
        return found.Distinct().ToList();
    }

    private static void ReadPart(OpenXmlPart part, int slide, List<FigureLeftover> found)
    {
        bool isChart = part is ChartPart or ExtendedChartPart;
        foreach (var child in part.Parts)
        {
            if (child.OpenXmlPart is not (EmbeddedPackagePart or EmbeddedObjectPart)) continue;
            if (isChart)
            {
                string size = FormatSize(child.OpenXmlPart);
                found.Add(new("chart_data", slide, "차트", $"차트에 든 엑셀 전체 자료({size})", $"엑셀 자료 {size}"));
            }
        }
        foreach (var link in part.ExternalRelationships) AddLink(link.Uri, link.RelationshipType);
        foreach (var link in part.HyperlinkRelationships.Where(l => l.IsExternal)) AddLink(link.Uri, "hyperlink");

        if (part is UserDefinedTagsPart)
        {
            foreach (var tag in Load(part).Descendants(P + "tag"))
            {
                string name = (string?)tag.Attribute("name") ?? "", value = (string?)tag.Attribute("val") ?? "";
                found.Add(new("tag", slide, name, $"도형 태그 = {value}", "도형 태그"));
            }
            return;
        }
        if (!IsDrawingXml(part)) return;

        var xml = Load(part);
        foreach (var source in xml.Descendants(A + "srcRect"))
        {
            var cut = new (string Name, string Label)[] { ("l", "왼쪽"), ("t", "위"), ("r", "오른쪽"), ("b", "아래") }
                .Select(s => (s.Label, Percent: int.TryParse((string?)source.Attribute(s.Name), out int v) ? v / 1000.0 : 0))
                .Where(s => s.Percent > 0.5).ToList(); // 크기 맞춤 끝자리는 자른 것이 아니다. 음수는 여백이다.
            if (cut.Count == 0) continue;
            string text = "가려진 부분이 파일에 있음: " + string.Join(", ", cut.Select(c => $"{c.Label} {c.Percent:0.#}%"));
            found.Add(new("cropped_picture", slide, ShapeName(source), text, text));
        }
        foreach (var ole in xml.Descendants(P + "oleObj"))
        {
            string program = (string?)ole.Attribute("progId") ?? "알 수 없는 형식";
            found.Add(new("ole_object", slide, ShapeName(ole), $"OLE 개체({program})", $"OLE 개체({program})"));
        }
        foreach (var properties in xml.Descendants(P + "cNvPr"))
        {
            string name = (string?)properties.Attribute("name") ?? "";
            if ((string?)properties.Attribute("hidden") is "1" or "true")
                found.Add(new("hidden_shape", slide, name, "숨겨서 안 보이는 도형", "숨긴 도형"));
            foreach (var text in new[] { (string?)properties.Attribute("descr"), (string?)properties.Attribute("title") })
                if (text is not null && LocalPath().IsMatch(text))
                    found.Add(new("path_text", slide, name, $"대체 글에 파일 경로: {text}", "대체 글에 파일 경로"));
        }

        void AddLink(Uri uri, string relationshipType)
        {
            string target = Uri.UnescapeDataString(uri.OriginalString);
            string kind = relationshipType.Split('/')[^1];
            bool web = uri.IsAbsoluteUri && uri.Scheme is "http" or "https" or "mailto";
            string shown = web ? uri.Scheme is "mailto" ? "메일 주소" : uri.Host : Path.GetFileName(target.TrimEnd('/', '\\'));
            found.Add(new("external_link", slide, shown, $"{kind} → {target}", kind));
        }
    }

    private static void ReadProperties(PresentationDocument document, List<FigureLeftover> found)
    {
        var core = document.PackageProperties;
        Add("작성자", core.Creator);
        Add("마지막으로 고친 사람", core.LastModifiedBy);
        Add("제목", core.Title);
        Add("주제", core.Subject);
        Add("키워드", core.Keywords);
        Add("설명", core.Description);
        Add("범주", core.Category);
        if (document.ExtendedFilePropertiesPart?.Properties is { } app)
        {
            Add("회사", app.Company?.Text);
            Add("관리자", app.Manager?.Text);
            Add("하이퍼링크 기준", app.HyperlinkBase?.Text);
        }
        if (document.CustomFilePropertiesPart is { } custom)
            foreach (var property in Load(custom).Root!.Elements())
                Add((string?)property.Attribute("name") ?? "사용자 속성", property.Value);

        void Add(string name, string? value)
        {
            if (!string.IsNullOrWhiteSpace(value)) found.Add(new("document_property", null, name, value.Trim(), "값 있음"));
        }
    }

    /// <summary>쪽에서 닿는 모든 조각(레이아웃·마스터·차트 등). 노트 마스터처럼 쪽에 안 보이는 것은 쪽에서 닿지 않는다.</summary>
    private static IReadOnlyList<OpenXmlPart> Reachable(OpenXmlPart start)
    {
        var seen = new List<OpenXmlPart>();
        var queue = new Queue<OpenXmlPart>([start]);
        while (queue.TryDequeue(out var part))
        {
            if (seen.Contains(part)) continue;
            seen.Add(part);
            foreach (var child in part.Parts) queue.Enqueue(child.OpenXmlPart);
        }
        return seen;
    }

    private static bool IsDrawingXml(OpenXmlPart part) =>
        part is SlidePart or SlideLayoutPart or SlideMasterPart or ChartDrawingPart or DiagramPersistLayoutPart;

    private static XDocument Load(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        return XDocument.Load(stream);
    }

    /// <summary>그 요소를 담은 가장 가까운 도형 이름.</summary>
    private static string ShapeName(XElement element) =>
        element.Ancestors().Select(a => a.Elements().FirstOrDefault(e => e.Name.Namespace == P && e.Name.LocalName.StartsWith("nv", StringComparison.Ordinal))
            ?.Element(P + "cNvPr")).FirstOrDefault(e => e is not null)?.Attribute("name")?.Value ?? "배경";

    private static string FormatSize(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        return $"{Math.Max(1, stream.Length / 1024)}KB";
    }

    [GeneratedRegex(@"(^|[^A-Za-z])[A-Za-z]:\\|\\\\[^\\\s]+\\|file:///", RegexOptions.IgnoreCase)]
    private static partial Regex LocalPath();
}
