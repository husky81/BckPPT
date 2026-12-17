using BckPPT.Models;

namespace BckPPT.Services;

public interface IPptComService
{
    bool IsPowerPointRunning { get; }

    IReadOnlyList<PptPresentation> GetOpenPresentations();
    /// <summary>PowerPoint 활성 창의 문서와 보고 있는 쪽. PowerPoint가 없거나 창이 없으면 null(새로 띄우지 않는다).</summary>
    ActivePresentationInfo? GetActivePresentation();
    /// <summary>문서 창을 그 쪽으로 옮긴다(창이 있을 때만).</summary>
    void GoToSlide(string presentationPath, int slideIndex);
    /// <summary>창이 있는 문서 목록(BckPPT가 숨은 창으로 연 기준본 등은 빠진다). PowerPoint가 없으면 빈 목록.</summary>
    IReadOnlyList<OpenPresentationInfo> ListOpenWindows();
    /// <summary>그 문서의 창을 PowerPoint 앞으로 가져온다.</summary>
    void ActivatePresentation(string presentationPath);
    PresentationAnalysis AnalyzePresentation(
        string presentationPath,
        IProgress<SlideAnalysisProgress>? slideProgress = null,
        CancellationToken cancellationToken = default);

    /// <summary>
    /// PowerPoint가 해석한 도형 계층을 슬라이드별 Markdown으로 내보낸다.
    /// 각 슬라이드는 PNG 미리보기와 함께 저장하여 이미지·차트 등 비텍스트 요소도 보존한다.
    /// </summary>
    MarkdownExportResult ExportMarkdown(string presentationPath, string outputPath,
        CancellationToken cancellationToken = default);

    /// <summary>
    /// PowerPoint로 PDF를 만든다(ExportAsFixedFormat, 인쇄 품질). 이미 열린 문서는 그대로(저장 안 된 고침 포함) 내보내고,
    /// 아니면 읽기 전용·창 없이 열었다 닫는다. PowerPoint를 새로 띄웠으면 끝에 끈다.
    /// </summary>
    PdfExportResult ExportPdf(PdfExportRequest request);
    /// <summary>
    /// 고른 쪽만 남긴 PPTX 사본과, 그 사본에서 구운 PNG·PDF를 WorkDirectory에 만든다. 원래 문서는 고치거나 저장하지 않는다
    /// (열린 문서면 저장 안 한 고침까지 담는다). 취소되면 다음 단계에서 멈추고 WorkDirectory를 지운다.
    /// </summary>
    FigureExtraction ExtractFigure(FigureExtractRequest request, CancellationToken cancellationToken = default);

    Task<AutoFitResult> AutoFitAsync(string presentationPath, IProgress<string>? progress = null);
    Task FixShapeAsync(string presentationPath, int slideIndex, string shapeName,
        IProgress<string>? progress = null);

    Task NavigateToShapeAsync(string presentationPath, int slideIndex, string shapeName);
    void NavigateToSlide(string presentationPath, int slideIndex);
    void OpenPptxInPowerPoint(string filePath);
    /// <summary>
    /// 파일을 PowerPoint 창에 열고 문서가 Presentations(편집) 또는 「제한된 보기」 창에 올라올 때까지 기다린다.
    /// unblock이면 인터넷에서 받은 파일 표시(Zone.Identifier)를 지우고, 이미 제한된 보기로 열려 있으면 닫고 다시 연다.
    /// </summary>
    OpenPresentationResult OpenAndWait(string filePath, bool unblock, TimeSpan timeout, CancellationToken cancellationToken = default);
    /// <summary>「제한된 보기」로 열린 창들. PowerPoint가 없으면 빈 목록.</summary>
    IReadOnlyList<ProtectedViewInfo> ListProtectedViews();

    /// <summary>문서를 창 없이 열어 두고 핸들을 해제하면 닫는다. 이미 열린 문서는 그대로 둔다.</summary>
    IDisposable KeepOpen(string presentationPath, bool readOnly);
    /// <summary>문서가 PowerPoint 창에 열려 있는지(사용자가 보고 있는 문서인지).</summary>
    bool IsOpenInWindow(string presentationPath);
    /// <summary>
    /// 열린 창에서 바로 작업한다. 핸들을 쥐고 있는 동안 이 문서는 저장하지 않고(저장은 사용자가 한다),
    /// 쓰기 전마다 사용자가 도형·글을 선택했는지 보고 그랬으면 <see cref="PptUserInterventionException"/>으로 멈춘다.
    /// 새로 만든 쪽은 화면에 띄운다.
    /// </summary>
    IDisposable WatchUserActivity(string presentationPath);
    /// <summary>창의 선택을 푼다. 바로 작업에서 요청을 시작할 때, 앞서 멈춘 뒤 남은 선택으로 다시 멈추지 않게 한다.</summary>
    void ClearSelection(string presentationPath);
    /// <summary>소유권이 확인된 숨은 문서 중 사용 중이 아닌 작업 폴더·alsoPaths 대상을 정리한다. 미저장 변경은 보존하며 닫은 파일 이름을 돌려준다.</summary>
    IReadOnlyList<string> CloseOrphanedPresentations(string workDirectory, IEnumerable<string> alsoPaths);

    /// <summary>한 쪽의 글꼴을 글자 묶음(run) 단위로 읽는다(도형 측정 없음). 쪽마다 따로 불러 COM 시간 제한을 넘지 않게 한다.</summary>
    IReadOnlyList<PptFontInfo> ListSlideFonts(string presentationPath, int slideIndex);

    /// <summary>슬라이드 번호와 제목만 빠르게 읽는다(도형 측정 없음).</summary>
    IReadOnlyList<(int Index, string Title)> ListSlides(string presentationPath);

    int  ReplaceText(string presentationPath, string find, string replace,
        IReadOnlyList<(int slideIndex, string shapeName)>? targets = null);
    int  NormalizeFonts(string presentationPath);
    void ReplaceImage(string presentationPath, int slideIndex, float targetLeft, float targetTop, string newImagePath);
    void SetShapeText(string presentationPath, int slideIndex, string shapeName, string newText);
    int DuplicateSlide(string presentationPath, int sourceSlideIndex, int insertAfterSlideIndex);
    int ImportSlide(string sourcePath, int sourceSlideIndex, string targetPath, int insertAfterSlideIndex);
    /// <summary>다른 파일의 from~to 쪽을 after 뒤에 붙인다(클립보드 안 씀, 대상 디자인). 붙인 첫 쪽 번호와 쪽 수.</summary>
    (int First, int Count) ImportSlides(string sourcePath, int fromSlide, int toSlide, string targetPath, int insertAfterSlideIndex);
    /// <summary>쪽들을 지우고 지운 쪽의 (지우기 전 번호, 제목)을 돌려준다.</summary>
    IReadOnlyList<(int Index, string Title)> DeleteSlides(string presentationPath, IReadOnlyCollection<int> slideIndexes);
    /// <summary>쪽을 newIndex 자리로 옮긴다.</summary>
    void MoveSlide(string presentationPath, int slideIndex, int newIndex);
    /// <summary>진단 로그용 PowerPoint 상태 한 줄(문서마다 창 수·읽기 전용·창 없이 남은 것). PowerPoint를 새로 띄우지 않는다.</summary>
    string DescribeState();
    /// <summary>표의 칸 글(행마다 칸 배열).</summary>
    IReadOnlyList<IReadOnlyList<string>> ReadTable(string presentationPath, int slideIndex, string address);

    /// <summary>설정된 ReplaceRules를 프레젠테이션 전체에 일괄 적용. 변경된 항목 목록 반환.</summary>
    IReadOnlyList<(int SlideIndex, string ShapeName, string OldText, string NewText)>
        ApplyRules(string presentationPath, IReadOnlyList<ReplaceRule> rules);

    /// <summary>
    /// 문단 단위로 텍스트를 교체·삽입한다. markRed가 켜지면 손댄 문단만 빨간색으로 표시하고
    /// 원래 색을 스냅샷으로 돌려준다.
    /// </summary>
    ParagraphEditResult SetParagraphTexts(
        string presentationPath, IReadOnlyList<ParagraphEdit> edits, bool markRed);

    /// <summary>빨간색 표시를 스냅샷의 원래 글자색으로 되돌린다.</summary>
    void RestoreParagraphColors(
        string presentationPath, IReadOnlyList<ParagraphColorSnapshot> snapshots);

    /// <summary>단일 shape의 현재 텍스트·메트릭을 읽어 PptSlideInfo로 반환. 찾지 못하면 null.</summary>
    PptSlideInfo? GetShapeInfo(string presentationPath, int slideIndex, string shapeName);

    SlideLayout GetSlideLayout(string presentationPath, int slideIndex);

    /// <summary>슬라이드를 PNG 썸네일로 내보내고 임시 파일 경로를 반환. 실패 시 null.</summary>
    Task<string?> GetSlideThumbnailAsync(string presentationPath, int slideIndex);

    IReadOnlyList<RecentPptxFile> GetRecentFiles();

    /// <summary>텍스트 상자의 각 시각적 줄과 줄넘김 유형(자동/Enter/Shift+Enter)을 분석.</summary>
    IReadOnlyList<TextLineInfo> GetTextLineBreaks(string presentationPath, int slideIndex, string shapeName);

    // 아래 도형 API의 address는 ShapeAddress 규약("이름", "이름#2", "그룹/이름")을 따른다.
    // 그룹 이름도 받는다(그룹 통째로 지우기·옮기기). 같은 이름의 그룹 안 도형이 있으면 그 도형이 먼저다.
    // 위의 shapeName 인자들도 같은 규약을 받으며 그룹 안 도형까지 찾는다.

    /// <summary>그룹 안까지 펼친 도형 목록. 겹치는 이름은 주소에 "#n"이 붙는다.</summary>
    IReadOnlyList<ShapeEntry> ListShapes(string presentationPath, int slideIndex);
    void   RenameShape(string presentationPath, int slideIndex, string address, string newName);
    void   SetShapeGeometry(string presentationPath, int slideIndex, string address, ShapeGeometry geometry);
    void   DeleteShape(string presentationPath, int slideIndex, string address);
    string AddTextShape(string presentationPath, int slideIndex, TextShapeRequest request);
    /// <summary>여러 도형을 한 번에 추가한다(문서 열기·저장 한 번). 만든 이름을 순서대로 돌려준다.</summary>
    IReadOnlyList<string> AddTextShapes(string presentationPath, int slideIndex, IReadOnlyList<TextShapeRequest> requests);
    string AddLine(string presentationPath, int slideIndex, LineRequest request);
    TableLayout AddTable(string presentationPath, int slideIndex, TableRequest request);
    /// <summary>최상위 도형들을 그룹으로 묶고 그룹 이름을 돌려준다. 그룹 안 도형은 묶을 수 없다.</summary>
    string GroupShapes(string presentationPath, int slideIndex, IReadOnlyList<string> addresses, string? name);
    /// <summary>그룹을 풀고 풀린 도형 이름을 돌려준다.</summary>
    IReadOnlyList<string> UngroupShape(string presentationPath, int slideIndex, string address);
    /// <summary>keep에 든 도형(이름·주소)만 남기고 최상위 도형을 모두 지운다. 지운 수를 돌려준다.</summary>
    int ClearSlide(string presentationPath, int slideIndex, IReadOnlyCollection<string> keep);
    int    SetTextColor(string presentationPath, int slideIndex, string address, string find, string color);
    void   SetTextFormat(string presentationPath, int slideIndex, string address, TextFormatPatch patch);
    TextFormatInfo GetTextFormat(string presentationPath, int slideIndex, string address);
    /// <summary>
    /// 그림들을 넣는다(문서에 포함, 링크 아님). replaceAddress를 주면 그 도형의 Z순서 자리에 넣고 그 도형을 지운다.
    /// keepReplacedName이면 한 장일 때 지운 도형 이름을 이어받는다.
    /// </summary>
    IReadOnlyList<PlacedPicture> PlacePictures(string presentationPath, int slideIndex, IReadOnlyList<PictureRequest> requests,
        string? replaceAddress = null, bool keepReplacedName = false, IReadOnlyCollection<string>? deleteAlso = null);
    /// <summary>PowerPoint에 올라와 있지만 창이 없는 문서(창을 닫았는데 메모리에 남은 것). BckPPT가 작업용으로 연 문서는 빠진다.</summary>
    IReadOnlyList<OpenPresentationInfo> ListWindowlessPresentations();
    /// <summary>쪽을 pt당 pixelsPerPoint 픽셀로 PNG 렌더한다. 쪽 크기(pt)도 돌려준다. 실패하면 null.</summary>
    Task<RenderedSlide?> RenderSlideAsync(string presentationPath, int slideIndex, float pixelsPerPoint);
    /// <summary>발표자 메모에서 marker로 시작하는 문단을 text로 바꾼다(없으면 끝에 더한다). text가 비면 그 문단을 지운다.</summary>
    void SetNotesParagraph(string presentationPath, int slideIndex, string marker, string text);
    /// <summary>넣은 그림의 자른 영역을 바꾼다. 결과는 바꾼 뒤의 도형 자리·자른 비율.</summary>
    PlacedPicture SetPictureCrop(string presentationPath, int slideIndex, string address, PictureCropRequest request);
    /// <summary>
    /// 그림의 자르기 전 원본. BckPPT가 넣을 때 적어 둔 원본 파일 → 저장된 pptx 안의 그림 → PowerPoint에서 뽑은 PNG(복제본을 잠깐 만들었다 지운다) 순으로 찾는다.
    /// </summary>
    PictureSource GetPictureSource(string presentationPath, int slideIndex, string address);
    int    ReplaceTextInShape(string presentationPath, int slideIndex, string address, string find, string replace);
}
