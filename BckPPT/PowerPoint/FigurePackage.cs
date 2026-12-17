using System.IO;
using System.IO.Compression;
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

    /// <summary>PowerPoint가 암호를 묻거나 쪽을 떼어 낼 수 없는 문서면 그 이유. 열어 보지 않고 파일만 읽는다. 아니면 null.</summary>
    public static string? ProtectionReason(string path)
    {
        const string retry = " 암호를 푼 사본으로 다시 해 주세요.";
        if (IsZip(path))
        {
            try
            {
                using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                using var zip = new ZipArchive(stream, ZipArchiveMode.Read);
                if (zip.GetEntry("ppt/presentation.xml") is not { } entry) return null;
                using var xml = entry.Open();
                return XDocument.Load(xml).Root?.Element(P + "modifyVerifier") is null ? null : "쓰기 암호가 걸린 문서입니다." + retry;
            }
            catch (Exception ex) when (ex is InvalidDataException or System.Xml.XmlException) { return null; }   // 망가진 파일은 PowerPoint가 알린다
        }
        return Path.GetExtension(path).ToLowerInvariant() is ".ppt" or ".pps" or ".pot"
            ? IsEncryptedBinary(path) ? "암호가 걸린 문서입니다." + retry : null
            : "암호나 권한이 걸린 문서입니다." + retry;
    }

    /// <summary>
    /// 옛 형식(.ppt)에 열기 암호가 있는지. CurrentUserAtom(형식 0x0FF6, 크기 0x14)의 headerToken이 0xF3D1C4DF면 암호화된 파일이다([MS-PPT] 2.3.2).
    /// 이 값들은 첫 64바이트 조각 안에 이어져 있어 복합 문서를 풀지 않고 찾을 수 있다.
    /// </summary>
    private static bool IsEncryptedBinary(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        const int length = 16;
        var buffer = new byte[1 << 20];
        int kept = 0, read;
        while ((read = stream.Read(buffer, kept, buffer.Length - kept)) > 0)
        {
            int end = kept + read;
            for (int i = 0; i + length <= end; i++)
            {
                int hit = buffer.AsSpan(i, end - i).IndexOf((ReadOnlySpan<byte>)[0x00, 0x00, 0xF6, 0x0F]);
                if (hit < 0 || (i += hit) + length > end) break;
                if (buffer.AsSpan(i + 8, 8).SequenceEqual((ReadOnlySpan<byte>)[0x14, 0, 0, 0, 0xDF, 0xC4, 0xD1, 0xF3])) return true;
            }
            kept = Math.Min(length - 1, end);
            buffer.AsSpan(end - kept, kept).CopyTo(buffer);
        }
        return false;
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

    /// <summary>
    /// 고른 쪽(SlideID)에서 다른 쪽으로 가는 링크. 쪽을 지우기 전의 사본에서 읽는다 —
    /// 가리키던 쪽을 지우면 PowerPoint가 「동작 없음」으로 바꿔 나중에는 링크였는지 알 수 없다(2026-12-17 실측).
    /// </summary>
    public static IReadOnlyList<FigureLeftover> ReadSlideLinks(string pptxPath, IReadOnlyList<int> slideIds)
    {
        using var document = PresentationDocument.Open(pptxPath, false);
        var presentation = document.PresentationPart!;
        var relationships = Load(presentation).Descendants(P + "sldId").ToDictionary(e => (int)e.Attribute("id")!, e => (string)e.Attribute(R + "id")!);
        var found = new List<FigureLeftover>();
        for (int i = 0; i < slideIds.Count; i++)
        {
            if (!relationships.TryGetValue(slideIds[i], out var relationship)) continue;
            foreach (var part in Reachable(presentation.GetPartById(relationship)).Where(IsDrawingXml))
                foreach (var link in Load(part).Descendants().Where(e => e.Name.Namespace == A && e.Name.LocalName is "hlinkClick" or "hlinkHover" or "hlinkMouseOver"))
                    if (SlideJump().IsMatch((string?)link.Attribute("action") ?? ""))
                        found.Add(new("slide_link", i + 1, ShapeName(link), "다른 쪽으로 가는 링크(한 쪽만 남아 동작하지 않음)", "다른 쪽으로 가는 링크"));
        }
        return found.Distinct().ToList();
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
                using var data = child.OpenXmlPart.GetStream(FileMode.Open, FileAccess.Read);
                string size = FormatSize(data);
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
        ReadMedia(part, slide, xml, found);
        // 동영상·소리만 있어도 재생 시간표(p:timing)는 생긴다. 개체를 나타내거나 움직이는 것만 센다.
        int animated = xml.Descendants(P + "timing").Descendants()
            .Where(e => e.Name.Namespace == P && e.Name.LocalName is "set" or "anim" or "animClr" or "animEffect" or "animMotion" or "animRot" or "animScale")
            .SelectMany(e => e.Descendants(P + "spTgt")).Select(t => (string?)t.Attribute("spid")).Distinct().Count();
        if (animated > 0)
            found.Add(new("animation", slide, "애니메이션", $"움직이거나 나타나고 사라지는 개체 {animated}개", $"애니메이션 개체 {animated}개"));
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

    /// <summary>파일에 든 동영상·소리. 잘라 보여도 원래 길이 전체가 들어 있다. 바깥 파일로 이은 것은 external_link로 나온다.</summary>
    private static void ReadMedia(OpenXmlPart part, int slide, XDocument xml, List<FigureLeftover> found)
    {
        // 동영상 하나를 video와 media 두 관계가 함께 가리킨다.
        foreach (var media in part.DataPartReferenceRelationships.GroupBy(r => r.DataPart.Uri))
        {
            var data = media.First().DataPart;
            bool audio = data.ContentType.StartsWith("audio/", StringComparison.OrdinalIgnoreCase) || media.Any(r => r is AudioReferenceRelationship);
            string label = audio ? "소리" : "동영상";
            var ids = media.Select(r => r.Id).ToHashSet(StringComparer.Ordinal);
            var user = xml.Descendants().FirstOrDefault(e => e.Attributes().Any(a => a.Name.Namespace == R && ids.Contains(a.Value)));
            string name = user is null ? label
                : (string?)user.Attribute("name") ?? (user.Ancestors().Any(a => a.Name == P + "cSld") ? ShapeName(user) : label);
            using var stream = data.GetStream(FileMode.Open, FileAccess.Read);
            string size = FormatSize(stream);
            found.Add(new(audio ? "embedded_audio" : "embedded_video", slide, name, $"파일에 든 {label} 전체({size})", $"{label} {size}"));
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
            foreach (var child in part.Parts)
                if (child.OpenXmlPart is not SlidePart) queue.Enqueue(child.OpenXmlPart);   // 다른 쪽으로 가는 링크를 따라가지 않는다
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

    private static string FormatSize(Stream stream) => stream.Length >= 1 << 20
        ? $"{stream.Length / 1048576.0:0.0}MB" : $"{Math.Max(1, stream.Length / 1024)}KB";

    [GeneratedRegex(@"^ppaction://(hlinksldjump|customshow|hlinkshowjump\?jump=(?!endshow))", RegexOptions.IgnoreCase)]
    private static partial Regex SlideJump();

    [GeneratedRegex(@"(^|[^A-Za-z])[A-Za-z]:\\|\\\\[^\\\s]+\\|file:///", RegexOptions.IgnoreCase)]
    private static partial Regex LocalPath();
}
