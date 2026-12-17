namespace BckPPT.Models;

/// <summary>
/// 쪽을 떼어 낼 요청. 지금은 한 쪽만 받지만 목록으로 둔다 — 나중에 쪽 범위를 받아도 결과 모양이 바뀌지 않는다.
/// </summary>
/// <param name="PresentationPath">원래 문서. 저장한 적 없는 열린 문서면 PowerPoint가 보이는 이름.</param>
/// <param name="WorkDirectory">만든 파일을 두는 임시 폴더(부르는 쪽이 만들고 지운다).</param>
/// <param name="Targets">마지막에 파일을 둘 자리. PowerPoint에 열린 문서면 멈춘다.</param>
/// <param name="SlideId">고른 쪽의 SlideID. 그사이 쪽이 끼거나 빠져 번호가 다른 쪽을 가리키면 멈춘다.</param>
public sealed record FigureExtractRequest(
    string PresentationPath,
    IReadOnlyList<int> Slides,
    string WorkDirectory,
    int LongEdgePx,
    IReadOnlyList<string> Targets,
    TimeSpan? Timeout = null,
    int? SlideId = null);

/// <summary>떼어 낸 쪽 하나. SourcePng는 원래 문서에서, FigurePng는 떼어 낸 PPTX에서 같은 크기로 구운 것.</summary>
public sealed record FigurePage(int OriginSlide, string SourcePng, string FigurePng, bool WasHidden);

/// <summary>떼어 낸 쪽에 보이는 글이 쓰는 글꼴과 처음 나온 자리.</summary>
public sealed record FigureFontUse(string FontName, string Where);

public sealed record FigureExtraction(
    string PptxPath,
    string PdfPath,
    IReadOnlyList<FigurePage> Pages,
    float SlideWidth,
    float SlideHeight,
    int SourceSlideCount,
    IReadOnlyList<FigureFontUse> Fonts,
    string PowerPointVersion,
    string SourceName,
    bool FromOpenDocument,
    bool HadUnsavedChanges,
    IReadOnlyList<string> Notes)
{
    /// <summary>편집을 막아 사본에서 뺀 내장 글꼴 이름.</summary>
    public IReadOnlyList<string> RemovedFonts { get; init; } = [];

    /// <summary>다른 쪽으로 가던 링크. 쪽을 지우기 전에 읽은 것.</summary>
    public IReadOnlyList<FigureLeftover> SlideLinks { get; init; } = [];
}

/// <summary>두 렌더의 차이. 영역은 쪽 좌표(pt).</summary>
public sealed record RenderDifference(long DifferentPixels, double Ratio, double Left, double Top, double Width, double Height);

/// <summary>떼어 낸 PPTX에 남아 있는, 화면에는 안 보이는 정보.</summary>
/// <param name="Kind">chart_data · cropped_picture · external_link · ole_object · hidden_shape · tag · path_text · custom_xml · document_property ·
/// embedded_video · embedded_audio · animation · slide_link</param>
/// <param name="Slide">떼어 낸 PPTX 안의 쪽 번호. 문서 전체에 딸린 것이면 null.</param>
/// <param name="Name">도형·속성 이름.</param>
/// <param name="Detail">사용자에게 보일 설명(경로·값 포함).</param>
/// <param name="ManifestDetail">json에 적을 설명. 파일과 함께 남에게 갈 수 있어 경로와 속성 값은 빼고 적는다.</param>
public sealed record FigureLeftover(string Kind, int? Slide, string Name, string Detail, string ManifestDetail);

/// <summary>무엇을 남길지. 묶음은 네 파일을 그대로 담은 ZIP이다.</summary>
public enum FigureOutput { Files, FilesAndBundle, BundleOnly }

public sealed record FigureExportOptions(
    string PresentationPath,
    IReadOnlyList<int> Slides,
    string OutputDirectory,
    string Name,
    int LongEdgePx = 4000,
    bool AllowMissingFonts = false,
    bool AllowRenderDiff = false,
    bool Overwrite = false,
    FigureOutput Output = FigureOutput.Files,
    int? SlideId = null);

/// <summary>만든 것. 묶음만 남겼으면 네 파일의 경로는 null이다.</summary>
public sealed record FigureExportResult(
    string? PptxPath,
    string? PngPath,
    string? PdfPath,
    string? JsonPath,
    int PngWidth,
    int PngHeight,
    FigureExtraction Extraction,
    IReadOnlyList<FigureFontUse> MissingFonts,
    IReadOnlyList<RenderDifference?> Differences,
    IReadOnlyList<FigureLeftover> Leftovers,
    TimeSpan Elapsed)
{
    /// <summary>네 파일을 담은 ZIP. 만들지 않았으면 null.</summary>
    public string? BundlePath { get; init; }

    /// <summary>묶음 없이 내보냈는데 같은 이름으로 남아 있는 전의 묶음. 새 네 파일과 내용이 다를 수 있다.</summary>
    public string? OldBundlePath { get; init; }
}
