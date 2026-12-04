#pragma once

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>

#include <array>
#include <atomic>
#include <cstdint>
#include <filesystem>
#include <memory>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#pragma warning(push)
#pragma warning(disable : 4625 4626 5026 5027 4820 28182) // WIL: deleted copy/move operators and padding
#include <wil/com.h>
#include <wil/resource.h>
#include <wil/win32_helpers.h>
#pragma warning(pop)

#include "EmbeddedViewerBase.h"
#include "Helpers.h"
#include "LocalFileTransaction.h"
#include "PlugInterfaces/FileSystem.h"
#include "PlugInterfaces/Host.h"
#include "PlugInterfaces/Informations.h"
#include "PlugInterfaces/Viewer.h"
#include "ViewerMenuHost.h"
#include <DxUi/DxUi.h>
#include <DxUi/NativeMenuInterop.h>

struct ID2D1Factory;
struct ID2D1HwndRenderTarget;
struct ID2D1SolidColorBrush;
struct IDWriteFactory;
struct IDWriteTextFormat;
struct ParsedDiffDocument;
struct DiffReferenceCache;

[[nodiscard]] const char* GetViewerTextStaticConfigurationSchema() noexcept;

class ViewerText final : public EmbeddedViewerBase<ViewerText>, public IInformations
{
public:
    static constexpr size_t kHexBytesPerLine = 16;

    enum class HexByteColorMode : uint8_t
    {
        Off,
        LeadingNibble,
    };

    enum class DiffDefaultLayout : uint8_t
    {
        SideBySide,
        Inline,
    };

    enum class DiffContextMode : uint8_t
    {
        HunksOnly,
        FullFileWhenAvailable,
    };

    enum class DiffAutoOpenMode : uint8_t
    {
        Parsed,
        RawText,
    };

    ViewerText();
    ~ViewerText();

    void SetHost(IHost* host) noexcept;

    ViewerText(const ViewerText&)            = delete;
    ViewerText(ViewerText&&)                 = delete;
    ViewerText& operator=(const ViewerText&) = delete;
    ViewerText& operator=(ViewerText&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override;
    ULONG STDMETHODCALLTYPE AddRef() noexcept override;
    ULONG STDMETHODCALLTYPE Release() noexcept override;

    HRESULT STDMETHODCALLTYPE GetMetaData(const PluginMetaData** metaData) noexcept override;
    HRESULT STDMETHODCALLTYPE GetConfigurationSchema(const char** schemaJsonUtf8) noexcept override;
    HRESULT STDMETHODCALLTYPE SetConfiguration(const char* configurationJsonUtf8) noexcept override;
    HRESULT STDMETHODCALLTYPE GetConfiguration(const char** configurationJsonUtf8) noexcept override;
    HRESULT STDMETHODCALLTYPE SomethingToSave(BOOL* pSomethingToSave) noexcept override;

    HRESULT STDMETHODCALLTYPE Open(const ViewerOpenContext* context) noexcept override;
    HRESULT STDMETHODCALLTYPE Close() noexcept override;
    HRESULT STDMETHODCALLTYPE SetTheme(const ViewerTheme* theme) noexcept override;
    LRESULT HandleFileComboHostMessage(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, bool& handled) noexcept;
    void FocusMainSurfaceFromFileCombo(HWND hwnd) noexcept;

private:
    struct ViewerTextConfig
    {
        uint32_t textBufferMiB              = 16;
        uint32_t hexBufferMiB               = 8;
        bool showLineNumbers                = false;
        bool wrapText                       = true;
        HexByteColorMode hexByteColorMode   = HexByteColorMode::LeadingNibble;
        DiffDefaultLayout diffDefaultLayout = DiffDefaultLayout::SideBySide;
        DiffContextMode diffContextMode     = DiffContextMode::HunksOnly;
        DiffAutoOpenMode diffAutoOpenMode   = DiffAutoOpenMode::Parsed;
    };

    struct ByteSpan
    {
        size_t start        = 0u;
        size_t length       = 0u;
        size_t columnStart  = 0u;
        size_t columnLength = 0u;
    };

    struct SaveAsResult
    {
        std::filesystem::path path;
        std::optional<Common::Files::LocalFileVersion> acceptedVersion;
        UINT encodingSelection = 0;
    };

    enum class SaveAsFault : uint8_t
    {
        None,
        SourceOpen,
        SourceRead,
        Encode,
        Write,
        Flush,
        Commit,
    };

    enum class AsyncOpenFault : uint8_t
    {
        None,
        FileSystemIo,
        OpenReader,
        GetSize,
        InitialSeek,
        InitialRead,
        DataSeek,
        DataRead,
        Decode,
        PayloadPost,
        Submit,
    };

    enum class AsyncTextStreamFault : uint8_t
    {
        None,
        Allocation,
        Submit,
        Worker,
        PayloadPost,
    };

    enum class ViewMode : uint8_t
    {
        Text,
        Hex,
    };

    enum class DocumentKind : uint8_t
    {
        PlainText,
        Diff,
    };

    enum class DiffPresentationMode : uint8_t
    {
        RawText,
        Inline,
        SideBySide,
    };

public:
    enum class FileEncoding : uint8_t
    {
        Utf8,
        Utf16LE,
        Utf16BE,
        Utf32LE,
        Utf32BE,
        Unknown,
    };

public:
    struct DiffTextVariant
    {
        enum class PlaceholderBandPlacement : uint8_t
        {
            FullRow,
            LeftPane,
            RightPane,
        };

        enum class SemanticRowKind : uint8_t
        {
            None,
            Context,
            Added,
            Removed,
            FileHeader,
            HunkHeader,
            HiddenContextBanner,
            Placeholder,
        };

        struct SectionNavigationEntry
        {
            std::wstring label;
            uint32_t startLogicalLine = 0u;
        };

        struct HunkNavigationEntry
        {
            std::wstring label;
            uint32_t startLogicalLine = 0u;
            size_t sectionIndex       = 0u;
        };

        struct PlaceholderBandEntry
        {
            uint32_t logicalLine               = 0u;
            PlaceholderBandPlacement placement = PlaceholderBandPlacement::FullRow;
        };

        struct LogicalRowStyleEntry
        {
            SemanticRowKind fullRow   = SemanticRowKind::None;
            SemanticRowKind leftPane  = SemanticRowKind::None;
            SemanticRowKind rightPane = SemanticRowKind::None;
        };

        struct LogicalRowRenderEntry
        {
            uint32_t fullMarkerIndex  = std::numeric_limits<uint32_t>::max();
            uint32_t leftMarkerIndex  = std::numeric_limits<uint32_t>::max();
            uint32_t rightMarkerIndex = std::numeric_limits<uint32_t>::max();
            bool leftPaneAbsent       = false;
            bool rightPaneAbsent      = false;
            bool clickableBanner      = false;
        };

        struct SideBySidePaneLayoutEntry
        {
            bool splitRow             = false;
            uint32_t leftTextColumns  = 0u;
            uint32_t separatorColumns = 0u;
            uint32_t rightTextColumns = 0u;
        };

        std::wstring text;
        bool hasExpandedContext                  = false;
        bool hasPlaceholderRows                  = false;
        bool referencedFilesResolved             = false;
        size_t fileSectionCount                  = 0u;
        size_t styledRowCount                    = 0u;
        size_t contextRowCount                   = 0u;
        size_t addedRowCount                     = 0u;
        size_t removedRowCount                   = 0u;
        size_t headerRowCount                    = 0u;
        size_t bannerRowCount                    = 0u;
        size_t placeholderRowCount               = 0u;
        size_t placeholderBandCount              = 0u;
        size_t deferredContextRowCount           = 0u;
        uint32_t hydratedLogicalLineStart        = 0u;
        uint32_t hydratedLogicalLineEndExclusive = 0u;
        uint32_t builtLogicalLineCount           = 0u;
        bool hasExpandableTail                   = false;
        std::vector<SectionNavigationEntry> sectionNavigation;
        std::vector<HunkNavigationEntry> hunkNavigation;
        std::vector<PlaceholderBandEntry> placeholderBands;
        std::vector<LogicalRowStyleEntry> logicalRowStyles;
        std::vector<LogicalRowRenderEntry> logicalRowRenderInfo;
        std::vector<SideBySidePaneLayoutEntry> logicalRowPaneLayouts;
    };

    struct StreamedDiffSectionEntry
    {
        std::wstring label;
        uint64_t startOffset = 0u;
    };

private:
    struct TextVisualLineLayoutEntry;

    struct AsyncOpenResult
    {
        ViewerText* viewer = nullptr;
        uint64_t requestId = 0;
        HRESULT hr         = E_FAIL;
        std::filesystem::path path;
        bool updateOtherFiles = false;
        ViewMode viewMode     = ViewMode::Text;
        std::wstring title;

        wil::com_ptr<IFileReader> fileReader;
        uint64_t fileSize     = 0;
        FileEncoding encoding = FileEncoding::Unknown;
        uint64_t bomBytes     = 0;

        UINT displayEncodingMenuSelection = 0;
        uint32_t detectedCodePage         = 0;
        bool detectedCodePageValid        = false;
        bool detectedCodePageIsGuess      = false;

        std::wstring statusMessage;

        DocumentKind documentKind            = DocumentKind::PlainText;
        bool diffParsedAvailable             = false;
        DiffPresentationMode initialDiffMode = DiffPresentationMode::RawText;
        std::shared_ptr<ParsedDiffDocument> parsedDiffDocument;
        DiffTextVariant diffInlineHunksOnly;
        DiffTextVariant diffInlineExpanded;
        DiffTextVariant diffSideBySideHunksOnly;
        DiffTextVariant diffSideBySideExpanded;
        std::vector<StreamedDiffSectionEntry> streamedDiffSections;
#ifdef ENABLE_TESTS
        uint64_t diffParseCount = 0u;
#endif

        uint64_t textStreamSkipBytes   = 0;
        uint64_t textStreamStartOffset = 0;
        uint64_t textStreamEndOffset   = 0;
        bool textStreamActive          = false;

        std::wstring textBuffer;
        std::vector<uint32_t> textLineStarts;
        std::vector<uint32_t> textLineEnds;
        uint32_t textMaxLineLength = 0;

        std::vector<uint8_t> hexBytes;
        bool hasHexCache = false;
        std::vector<uint8_t> hexCache;
        uint64_t hexCacheOffset = 0;
        size_t hexCacheValid    = 0;
    };

    struct AsyncTextStreamResult
    {
        ViewerText* viewer      = nullptr;
        uint64_t requestId      = 0u;
        uint64_t windowIdentity = 0u;
        HRESULT hr              = E_FAIL;
        uint64_t startOffset    = 0u;
        uint64_t endOffset      = 0u;
        bool scrollToEnd        = false;
        bool streamActive       = false;
        uint64_t elapsedUs      = 0u;
        std::wstring textBuffer;
        std::vector<uint32_t> textLineStarts;
        std::vector<uint32_t> textLineEnds;
        uint32_t textMaxLineLength = 0u;
    };

    enum class HexColumnMode : uint8_t
    {
        Byte,
        Word,
        Dword,
        Qword,
    };

    enum class HexOffsetMode : uint8_t
    {
        Hex,
        Decimal,
    };

    enum class HexTextMode : uint8_t
    {
        Ansi,
        Utf8,
        Utf16,
    };

    enum class HexHeaderHit : uint8_t
    {
        None,
        Offset,
        Data,
        Text,
    };

    static ATOM RegisterWndClass(HINSTANCE instance) noexcept;
    static constexpr wchar_t kClassName[] = L"RedSalamander.ViewerText";

    static LRESULT CALLBACK WndProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept;
    LRESULT WndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept;

    static ATOM RegisterTextViewClass(HINSTANCE instance) noexcept;
    static constexpr wchar_t kTextViewClassName[] = L"RedSalamander.ViewerText.TextView";
    static LRESULT CALLBACK TextViewProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept;
    LRESULT TextViewProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept;

    static ATOM RegisterHexViewClass(HINSTANCE instance) noexcept;
    static constexpr wchar_t kHexViewClassName[] = L"RedSalamander.ViewerText.HexView";
    static LRESULT CALLBACK HexViewProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept;
    LRESULT HexViewProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept;

    void OnCreate(HWND hwnd);
    void OnDestroy();
    void OnTimer(UINT_PTR timerId) noexcept;
    void OnAsyncOpenComplete(std::unique_ptr<AsyncOpenResult> result) noexcept;
    void OnAsyncOpenFailure(uint64_t requestId, HRESULT hr) noexcept;
    void OnAsyncTextStreamComplete(std::unique_ptr<AsyncTextStreamResult> result) noexcept;
    void OnAsyncTextStreamFailure(uint64_t requestId, uint64_t windowIdentity, HRESULT hr) noexcept;
    void OnSize(UINT width, UINT height);
    void OnDpiChanged(HWND hwnd, UINT newDpi, const RECT* suggested) noexcept;
    void OnPaint();
    LRESULT OnTextViewPaint(HWND hwnd) noexcept;
    LRESULT OnTextViewSize(HWND hwnd, UINT32 width, UINT32 height) noexcept;
    LRESULT OnTextViewVScroll(HWND hwnd, UINT scrollCode) noexcept;
    LRESULT OnTextViewHScroll(HWND hwnd, UINT scrollCode) noexcept;
    LRESULT OnTextViewMouseWheel(HWND hwnd, int delta) noexcept;
    LRESULT OnTextViewLButtonDown(HWND hwnd, POINT pt) noexcept;
    LRESULT OnTextViewMouseMove(HWND hwnd, POINT pt, WPARAM keyState) noexcept;
    LRESULT OnTextViewLButtonUp(HWND hwnd) noexcept;
    LRESULT OnTextViewSetCursor(HWND hwnd, LPARAM lParam) noexcept;
    LRESULT OnTextViewKeyDown(HWND hwnd, WPARAM vk, LPARAM lParam) noexcept;
    LRESULT OnTextViewSetFocus(HWND hwnd) noexcept;
    LRESULT OnTextViewKillFocus(HWND hwnd) noexcept;
    LRESULT OnHexViewPaint(HWND hwnd) noexcept;
    LRESULT OnHexViewSize(HWND hwnd, UINT32 width, UINT32 height) noexcept;
    LRESULT OnHexViewVScroll(HWND hwnd, UINT scrollCode) noexcept;
    LRESULT OnHexViewMouseWheel(HWND hwnd, int delta) noexcept;
    LRESULT OnHexViewMouseMove(HWND hwnd, POINT pt) noexcept;
    LRESULT OnHexViewMouseLeave(HWND hwnd) noexcept;
    LRESULT OnHexViewSetCursor(HWND hwnd, LPARAM lParam) noexcept;
    LRESULT OnHexViewLButtonDown(HWND hwnd, POINT pt) noexcept;
    LRESULT OnHexViewKeyDown(HWND hwnd, WPARAM vk, LPARAM lParam) noexcept;
    LRESULT OnHexViewSetFocus(HWND hwnd) noexcept;
    LRESULT OnHexViewKillFocus(HWND hwnd) noexcept;
    void OnCommand(HWND hwnd, UINT commandId, UINT notifyCode, HWND control) noexcept;
    void OnContextMenu(HWND hwnd, POINT screenPt) noexcept;
    LRESULT OnNotify(const NMHDR* header);
    LRESULT OnCtlColor(UINT msg, HDC hdc, HWND control) noexcept;
    void OnMouseMove(int x, int y) noexcept;
    void OnMouseLeave() noexcept;
    void OnLButtonDown(int x, int y) noexcept;
    void OnLButtonUp(int x, int y) noexcept;
    bool OnSetCursor(HWND hwnd, LPARAM lParam) noexcept;
    void OnNcActivate(bool windowActive) noexcept;
    LRESULT OnNcDestroy(HWND hwnd, WPARAM wp, LPARAM lp) noexcept;
    void Layout(HWND hwnd) noexcept;
    void RefreshFileCombo(HWND hwnd) noexcept;
    void SyncFileComboSelection() noexcept;
    void UpdateMenuChecks(HWND hwnd, bool syncDxMenuBar = true) noexcept;
    void ApplyTheme(HWND hwnd) noexcept;
    void ApplyTitleBarTheme(bool windowActive) noexcept;
    void UpdateStatusText(HWND hwnd) noexcept;
    void RefreshConfigurationJson() noexcept;

    void SetViewMode(HWND hwnd, ViewMode mode) noexcept;
    void SetWrap(HWND hwnd, bool wrap) noexcept;
    void SetShowLineNumbers(HWND hwnd, bool showLineNumbers) noexcept;
    void SetHexByteColorMode(HWND hwnd, HexByteColorMode mode) noexcept;
    void SetDiffPresentation(HWND hwnd, DiffPresentationMode mode) noexcept;
    void SetDiffContextMode(HWND hwnd, DiffContextMode mode) noexcept;
    void ResetDiffState() noexcept;
    [[nodiscard]] bool EnsureDiffVariantBuilt(DiffPresentationMode presentation, DiffContextMode contextMode) noexcept;
    [[nodiscard]] bool EnsureCurrentDiffVariantBuilt() noexcept;
    void ApplyCurrentTextPresentation(HWND hwnd, bool preserveViewport = false) noexcept;
    [[nodiscard]] const DiffTextVariant* CurrentDiffVariant() const noexcept;
    [[nodiscard]] bool UseDiffSectionFileCombo() const noexcept;
    [[nodiscard]] size_t ActiveFileComboEntryCount() const noexcept;
    [[nodiscard]] size_t CurrentDiffSectionIndex() noexcept;
    [[nodiscard]] size_t CurrentDiffHunkIndex() noexcept;
    [[nodiscard]] std::optional<std::pair<uint32_t, uint32_t>> ComputeVisibleDiffHydrationLogicalRange(HWND hwnd) const noexcept;
    [[nodiscard]] bool EnsureVisibleDiffViewportHydrated(HWND hwnd) noexcept;
    void ScrollTextViewportToLogicalLine(HWND hwnd, uint32_t targetLogicalLine) noexcept;
    void ScrollToDiffSection(HWND hwnd, size_t sectionIndex) noexcept;
    void ScrollToDiffHunk(HWND hwnd, size_t hunkIndex) noexcept;
    [[nodiscard]] bool NavigateDiffHunk(HWND hwnd, bool previous) noexcept;
    [[nodiscard]] bool ShowTextLineNumbersInCurrentPresentation() const noexcept;
    [[nodiscard]] bool HasParsedDiffPresentation() const noexcept;
    [[nodiscard]] bool HasPaneLocalSideBySideVisualLayout() const noexcept;
    [[nodiscard]] DiffPresentationMode PreferredParsedDiffPresentation() const noexcept;

    void CommandOpen(HWND hwnd);
    void CommandSaveAs(HWND hwnd);
    [[nodiscard]] HRESULT SaveAsToPath(const std::filesystem::path& destinationPath,
                                       UINT encodingSelection,
                                       const std::optional<Common::Files::LocalFileVersion>& acceptedVersion,
                                       SaveAsFault injectedFault                = SaveAsFault::None,
                                       std::filesystem::path* outRetainedBackup = nullptr) noexcept;
    void CommandRefresh(HWND hwnd);
    void CommandExit(HWND hwnd) noexcept;

    void CommandOtherNext(HWND hwnd);
    void CommandOtherPrevious(HWND hwnd);
    void CommandOtherFirst(HWND hwnd);
    void CommandOtherLast(HWND hwnd);

    void CommandFind(HWND hwnd);
    void CommandFindNext(HWND hwnd, bool backward);
    void CommandFindNextHex(HWND hwnd, bool backward);
    void UpdateSearchHighlights() noexcept;
    void CommandGoToOffset(HWND hwnd);
    void CommandGoToTop(HWND hwnd, bool extendSelection) noexcept;
    void CommandGoToBottom(HWND hwnd, bool extendSelection) noexcept;
    void CommandGoToOffsetValue(HWND hwnd, uint64_t offset);

    HRESULT OpenPath(HWND hwnd, const std::filesystem::path& path, bool updateOtherFiles) noexcept;
    void StartAsyncOpen(HWND hwnd,
                        const std::filesystem::path& path,
                        bool updateOtherFiles,
                        UINT displayEncodingMenuSelection,
                        AsyncOpenFault injectedFault = AsyncOpenFault::None) noexcept;
    void BeginLoadingUi() noexcept;
    void EndLoadingUi() noexcept;
    void UpdateLoadingSpinner() noexcept;
    void DrawLoadingOverlay(ID2D1HwndRenderTarget* target, ID2D1SolidColorBrush* brush, float widthDip, float heightDip) noexcept;

    enum class InlineAlertSeverity : uint8_t
    {
        Error,
        Warning,
        Info,
    };

    void ShowInlineAlert(InlineAlertSeverity severity, UINT titleId, UINT messageId) noexcept;
    void ShowInlineAlert(InlineAlertSeverity severity, UINT titleId, UINT messageId, std::wstring_view detail) noexcept;
    void ClearInlineAlert() noexcept;

    std::optional<std::filesystem::path> ShowOpenDialog(HWND hwnd) noexcept;
    std::optional<SaveAsResult> ShowSaveAsDialog(HWND hwnd) noexcept;

    std::wstring EncodingLabel() const;

    HRESULT LoadTextToEdit(HWND hwnd, uint64_t startOffset, bool scrollToEnd) noexcept;
    bool StartAsyncTextStreamLoad(HWND hwnd, uint64_t startOffset, bool scrollToEnd) noexcept;
    void UpdateTextStreamTotalLineCountAfterLoad() noexcept;
    void RebuildTextLineIndex() noexcept;
    void RebuildTextVisualLines(HWND hwnd) noexcept;
    void RefreshTextHorizontalViewport(HWND hwnd) noexcept;
    void UpdateTextViewScrollBars(HWND hwnd) noexcept;
    [[nodiscard]] bool FindTextVisualLineForIndex(size_t index, uint32_t& visualLineOut) const noexcept;
    [[nodiscard]] uint64_t TextVisualLineCount() const noexcept;
    [[nodiscard]] bool TryGetTextVisualLineLayout(uint64_t visualLine, TextVisualLineLayoutEntry& layoutOut) noexcept;
    [[nodiscard]] bool FindFirstTextVisualLineForLogical(uint32_t logicalLine, uint32_t& visualLineOut) const noexcept;
    [[nodiscard]] bool GetTextVisualLineSegment(
        uint32_t visualLine, uint32_t& logicalLineOut, uint32_t& segmentStartOut, uint32_t& segmentEndOut, bool preferRightPane) noexcept;
    bool TryNavigateTextStream(HWND hwnd, bool backward) noexcept;
    uint64_t TextStreamChunkBytes() const noexcept;
    uint64_t AlignTextStreamOffset(uint64_t offset) const noexcept;
    HRESULT LoadHexData(HWND hwnd) noexcept;
    void UpdateHexViewScrollBars(HWND hwnd) noexcept;
    void ResetHexState() noexcept;

    void UpdateHexColumns(HWND hwnd) noexcept;
    void UpdateHexItemCount(HWND hwnd) noexcept;
    void FormatHexLine(uint64_t offset,
                       std::wstring& outOffset,
                       std::wstring& outHex,
                       std::wstring& outAscii,
                       std::array<ByteSpan, kHexBytesPerLine>& hexSpans,
                       std::array<ByteSpan, kHexBytesPerLine>& textSpans,
                       size_t& validBytes,
                       std::array<uint8_t, kHexBytesPerLine>* outByteValues = nullptr) noexcept;
    void EnsureHexLineCache(int item) noexcept;
    size_t ReadHexBytes(uint64_t offset, uint8_t* dest, size_t destSize) noexcept;
    HRESULT RefillHexCache(uint64_t offset) noexcept;
    std::wstring FormatFileOffset(uint64_t offset) const;
    std::wstring BuildStatusText();
    void UpdateHexTextColumnHeader() noexcept;
    void UpdateHexColumnHeader() noexcept;
    size_t HexGroupSize() const noexcept;
    void CycleHexColumnMode() noexcept;
    void CycleHexOffsetMode() noexcept;
    void CycleHexTextMode() noexcept;
    bool HexBigEndian() const noexcept;
    void OnHexMouseDown(HWND hwnd, int x, int y) noexcept;
    void OnHexMouseMove(HWND hwnd, int x, int y) noexcept;
    void OnHexMouseUp(HWND hwnd) noexcept;
    void CopyHexCsvToClipboard(HWND hwnd) noexcept;

    void SetDisplayEncodingMenuSelection(HWND hwnd, UINT commandId, bool reload) noexcept;
    void SetSaveEncodingMenuSelection(HWND hwnd, UINT commandId) noexcept;
    void CommandCycleDisplayEncoding(HWND hwnd, bool backward) noexcept;
    void CommandChooseDisplayEncoding(HWND hwnd) noexcept;
    bool IsEncodingMenuSelectionValid(UINT commandId) const noexcept;
    bool IsSaveEncodingMenuSelectionValid(UINT commandId) const noexcept;
    UINT EffectiveDisplayEncodingMenuSelection() const noexcept;
    UINT EffectiveSaveEncodingMenuSelection() const noexcept;
    uint64_t BytesToSkipForDisplayEncoding() const noexcept;
    bool DisplayEncodingUsesUnicodeStream() const noexcept;
    FileEncoding DisplayEncodingFileEncoding() const noexcept;
    UINT DisplayEncodingCodePage() const noexcept;
    UINT CodePageForMenuSelection(UINT commandId) const noexcept;
    static FileEncoding DisplayEncodingFileEncodingForSelection(UINT selection) noexcept;
    static UINT CodePageForDisplayEncodingSelection(UINT selection) noexcept;
    static uint64_t BytesToSkipForDisplayEncodingSelection(UINT selection, FileEncoding encoding, uint64_t bomBytes) noexcept;

    bool HandleShortcutKey(HWND hwnd, WPARAM vk) noexcept;
    bool EnsureDirect2D(HWND hwnd) noexcept;
    void DiscardDirect2D() noexcept;
    void ApplyMenuTheme(HWND hwnd) noexcept;

    bool EnsureTextViewDirect2D(HWND hwnd) noexcept;
    void DiscardTextViewDirect2D() noexcept;
    bool EnsureHexViewDirect2D(HWND hwnd) noexcept;
    void DiscardHexViewDirect2D() noexcept;

private:
    static constexpr UINT_PTR kLoadingDelayTimerId = 3;
    static constexpr UINT_PTR kLoadingAnimTimerId  = 4;

    std::atomic_ulong _refCount{1};

    PluginMetaData _metaData{};
    std::wstring _metaId;
    std::wstring _metaShortId;
    std::wstring _metaName;
    std::wstring _metaDescription;

    std::string _configurationJson;
    ViewerTextConfig _config;

    bool _allowEraseBkgnd         = true;
    bool _allowEraseBkgndTextView = true;
    bool _allowEraseBkgndHexView  = true;

    wil::unique_hmenu _menuHandle;
    RedSalamander::ViewerMenuHost::AttachResult _menuAttachResult;
    DxUi::NativeMenuBarHost _menuBarHost;
    wil::unique_hwnd _hEdit;
    wil::unique_hwnd _hHex;
    wil::unique_hwnd _hFileComboHost;
    DxUi::WindowHost _fileComboHost;
    DxUi::ComboBox* _fileComboControl = nullptr;
    bool _fileComboHostPreExpandPopup = false;

    wil::unique_hicon _windowIconSmall;
    wil::unique_hicon _windowIconBig;

    wil::unique_hbrush _backgroundBrush;
    wil::unique_hbrush _headerBrush;
    wil::unique_hbrush _statusBrush;

    wil::com_ptr<ID2D1Factory> _d2dFactory;
    wil::com_ptr<IDWriteFactory> _dwriteFactory;
    wil::com_ptr<ID2D1HwndRenderTarget> _d2dTarget;
    wil::com_ptr<IDWriteTextFormat> _headerFormat;
    wil::com_ptr<IDWriteTextFormat> _headerFormatRight;
    wil::com_ptr<IDWriteTextFormat> _modeButtonFormat;
    wil::com_ptr<IDWriteTextFormat> _statusFormat;
    wil::com_ptr<IDWriteTextFormat> _watermarkFormat;
    wil::com_ptr<IDWriteTextFormat> _loadingOverlayFormat;
    wil::com_ptr<ID2D1SolidColorBrush> _d2dBrush;

    wil::com_ptr<ID2D1HwndRenderTarget> _textViewTarget;
    wil::com_ptr<ID2D1SolidColorBrush> _textViewBrush;
    wil::com_ptr<IDWriteTextFormat> _textViewFormat;
    wil::com_ptr<IDWriteTextFormat> _textViewFormatRight;
    float _textCharWidthDip  = 0.0f;
    float _textLineHeightDip = 0.0f;

    wil::com_ptr<ID2D1HwndRenderTarget> _hexViewTarget;
    wil::com_ptr<ID2D1SolidColorBrush> _hexViewBrush;
    wil::com_ptr<IDWriteTextFormat> _hexViewFormat;
    wil::com_ptr<IDWriteTextFormat> _hexViewFormatRight;
    float _hexCharWidthDip  = 0.0f;
    float _hexLineHeightDip = 0.0f;

    COLORREF _uiBackground = RGB(255, 255, 255);
    COLORREF _uiText       = RGB(0, 0, 0);
    COLORREF _uiHeaderBg   = RGB(255, 255, 255);
    COLORREF _uiStatusBg   = RGB(255, 255, 255);

    RECT _modeButtonRect{};
    bool _modeButtonHot      = false;
    bool _modeButtonPressed  = false;
    bool _trackingMouseLeave = false;

    RECT _headerRect{};
    RECT _contentRect{};
    RECT _statusRect{};

    ViewMode _viewMode                               = ViewMode::Text;
    DocumentKind _documentKind                       = DocumentKind::PlainText;
    DiffPresentationMode _diffPresentation           = DiffPresentationMode::RawText;
    DiffPresentationMode _lastParsedDiffPresentation = DiffPresentationMode::SideBySide;
    bool _wrap                                       = true;
    HexColumnMode _hexColumnMode                     = HexColumnMode::Byte;
    HexOffsetMode _hexOffsetMode                     = HexOffsetMode::Hex;
    HexTextMode _hexTextMode                         = HexTextMode::Ansi;

    std::filesystem::path _currentPath;
    uint64_t _fileSize     = 0;
    FileEncoding _encoding = FileEncoding::Unknown;
    uint64_t _bomBytes     = 0;

    wil::com_ptr<IFileSystem> _fileSystem;
    std::wstring _fileSystemName;
    wil::com_ptr<IFileReader> _fileReader;

    std::vector<std::filesystem::path> _otherFiles;
    size_t _otherIndex     = 0;
    bool _syncingFileCombo = false;
    std::optional<size_t> _lastSyncedFileComboIndex;
    bool _lastSyncedFileComboUsesDiffSections = false;
    std::vector<std::filesystem::path> _selection;
    std::wstring _searchQuery;
    std::vector<size_t> _searchMatchStarts;
    std::vector<uint8_t> _hexSearchNeedle;
    bool _hexSearchNeedleValid = false;
    std::wstring _statusMessage;

    std::atomic_uint64_t _asyncOpenRequestId{0};
    uint64_t _activeAsyncOpenRequestId  = 0;
    bool _isLoading                     = false;
    bool _showLoadingOverlay            = false;
    float _loadingSpinnerAngleDeg       = 0.0f;
    ULONGLONG _loadingSpinnerLastTickMs = 0;

    wil::com_ptr<IHostAlerts> _hostAlerts;

    std::wstring _textBuffer;
    std::wstring _diffRawTextBuffer;
    struct TextViewHitTestResult
    {
        size_t bufferIndex   = 0u;
        uint32_t logicalLine = 0u;
    };
    struct TextVisualLineLayoutEntry
    {
        uint32_t logicalLine         = 0u;
        uint32_t segmentStartIndex   = 0u;
        uint32_t segmentEndIndex     = 0u;
        bool splitPanes              = false;
        uint32_t leftStartIndex      = 0u;
        uint32_t leftEndIndex        = 0u;
        uint32_t rightStartIndex     = 0u;
        uint32_t rightEndIndex       = 0u;
        uint32_t separatorStartIndex = 0u;
        uint32_t separatorEndIndex   = 0u;
        uint32_t leftPaneColumns     = 0u;
        uint32_t rightPaneColumns    = 0u;
        uint32_t separatorColumns    = 0u;
    };
    struct SparseTextVisualLineSummary
    {
        uint32_t logicalLine         = 0u;
        uint32_t lineStartIndex      = 0u;
        uint32_t lineEndIndex        = 0u;
        uint64_t firstVisualLine     = 0u;
        uint32_t visualLineCount     = 1u;
        bool splitPanes              = false;
        uint32_t leftStartIndex      = 0u;
        uint32_t leftEndIndex        = 0u;
        uint32_t rightStartIndex     = 0u;
        uint32_t rightEndIndex       = 0u;
        uint32_t separatorStartIndex = 0u;
        uint32_t separatorEndIndex   = 0u;
        uint32_t leftPaneColumns     = 0u;
        uint32_t rightPaneColumns    = 0u;
        uint32_t separatorColumns    = 0u;
    };
    struct SparseTextViewportCheckpoint
    {
        uint64_t visualLine  = 0u;
        size_t summaryIndex  = 0u;
        uint64_t rowOrdinal  = 0u;
        uint32_t plainCursor = 0u;
        uint32_t leftCursor  = 0u;
        uint32_t rightCursor = 0u;
    };
    struct TextVerticalCaretHistoryEntry
    {
        size_t fromCaret = 0u;
        size_t toCaret   = 0u;
        bool pageMove    = false;
        bool movingDown  = false;
    };
    struct TextLayoutCacheEntry
    {
        uint32_t startIndex    = 0u;
        uint32_t endIndex      = 0u;
        uint32_t widthMilliDip = 0u;
        uint64_t generation    = 0u;
        uint64_t lastUse       = 0u;
        size_t estimatedBytes  = 0u;
        wil::com_ptr<IDWriteTextLayout> layout;
    };
    std::vector<uint32_t> _textLineStarts;
    std::vector<uint32_t> _textLineEnds;
    std::vector<uint32_t> _textVisualLineStarts;
    std::vector<uint32_t> _textVisualLineLogical;
    std::vector<TextVisualLineLayoutEntry> _textVisualLineLayouts;
    std::vector<SparseTextVisualLineSummary> _textSparseVisualLines;
    std::vector<TextVisualLineLayoutEntry> _textSparseViewportLayouts;
    std::vector<uint64_t> _textSparseViewportAnchors;
    std::vector<SparseTextViewportCheckpoint> _textSparseViewportCheckpoints;
    std::vector<SparseTextViewportCheckpoint> _textSparseCheckpointCache;
    std::vector<uint32_t> _textSparseTopHistory;
    uint64_t _textSparseVisualLineCount     = 0u;
    bool _textSparseWrapActive              = false;
    uint64_t _textSparseViewportTop         = 0u;
    size_t _textSparseViewportRequestedRows = 0u;
    bool _textSparseViewportComplete        = false;
    std::vector<TextLayoutCacheEntry> _textLayoutCache;
    wil::com_ptr<IDWriteTextLayout> _textUncachedLayout;
    size_t _textLayoutCacheBytes       = 0u;
    size_t _textLayoutCacheMaxBytes    = 2u * 1024u * 1024u;
    size_t _textLayoutCacheMaxEntries  = 64u;
    uint64_t _textLayoutGeneration     = 1u;
    uint64_t _textLayoutUseCounter     = 0u;
    uint64_t _textLayoutCacheEvictions = 0u;
    [[nodiscard]] IDWriteTextLayout* GetTextSegmentLayout(size_t startIndex, size_t endIndex, float widthDip) noexcept;
    [[nodiscard]] size_t NormalizeTextSegmentStart(size_t index) const noexcept;
    [[nodiscard]] size_t FindTextSegmentEnd(size_t startIndex, size_t lineEndIndex, float widthDip) noexcept;
    void RebuildSparseTextViewportLayouts(HWND hwnd, size_t minimumRows) noexcept;
    void ClearTextLayoutCache() noexcept;
    [[nodiscard]] size_t NormalizeTextPosition(size_t index) const noexcept;
    [[nodiscard]] size_t PreviousTextPosition(size_t index) const noexcept;
    [[nodiscard]] size_t NextTextPosition(size_t index) const noexcept;
    [[nodiscard]] std::optional<TextViewHitTestResult> HitTestTextView(HWND hwnd, POINT pt) noexcept;
    [[nodiscard]] bool IsClickableHiddenDiffBannerLogicalLine(uint32_t logicalLine) const noexcept;
    [[nodiscard]] bool DebugClickTextLogicalLine(HWND hwnd, uint32_t logicalLine) noexcept;
    uint32_t _textTopVisualLine              = 0;
    uint32_t _textLeftColumn                 = 0;
    uint32_t _textMaxLineLength              = 0;
    uint32_t _textWrapColumns                = 0;
    float _textWrapWidthDip                  = 0.0f;
    uint32_t _textSideBySideLeftPaneColumns  = 0u;
    uint32_t _textSideBySideRightPaneColumns = 0u;
    uint32_t _textSideBySideSeparatorColumns = 0u;
    size_t _textCaretIndex                   = 0;
    size_t _textSelAnchor                    = 0;
    size_t _textSelActive                    = 0;
    size_t _textPreferredColumn              = 0;
    float _textPreferredXDip                 = 0.0f;
    bool _textPreferredXValid                = false;
    std::vector<TextVerticalCaretHistoryEntry> _textVerticalCaretHistory;
    bool _textSelecting = false;

    bool _textStreamActive          = false;
    uint64_t _textStreamSkipBytes   = 0;
    uint64_t _textStreamStartOffset = 0;
    uint64_t _textStreamEndOffset   = 0;
    std::optional<uint64_t> _textTotalLineCount;
    uint64_t _textStreamLineCountedEndOffset = 0;
    uint64_t _textStreamLineCountedNewlines  = 0;
    bool _textStreamLineCountLastWasCR       = false;
    std::atomic_uint64_t _asyncTextStreamRequestId{0u};
    uint64_t _activeAsyncTextStreamRequestId = 0u;
    uint64_t _pendingTextStreamStartOffset   = 0u;
    bool _textStreamLoadPending              = false;
    std::atomic_uint64_t _windowIdentity{0u};
    inline static std::atomic_uint64_t s_nextWindowIdentity{0u};

    UINT _displayEncodingMenuSelection = 0;
    UINT _saveEncodingMenuSelection    = 0;
    UINT _detectedCodePage             = 0;
    bool _detectedCodePageValid        = false;
    bool _detectedCodePageIsGuess      = false;

    std::vector<uint8_t> _hexBytes;
    std::optional<uint64_t> _hexSelectionAnchorOffset;
    std::optional<uint64_t> _hexSelectedOffset;
    uint64_t _hexTopLine        = 0;
    bool _hexSelecting          = false;
    HexHeaderHit _hexHeaderHot  = HexHeaderHit::None;
    bool _hexTrackingMouseLeave = false;

    std::vector<uint8_t> _hexCache;
    uint64_t _hexCacheOffset       = 0;
    size_t _hexCacheValid          = 0;
    int _hexLineCacheItem          = -1;
    size_t _hexLineCacheValidBytes = 0;
    std::wstring _hexLineCacheOffsetText;
    std::wstring _hexLineCacheHexText;
    std::wstring _hexLineCacheAsciiText;
    std::array<ByteSpan, kHexBytesPerLine> _hexLineCacheHexSpans{};
    std::array<ByteSpan, kHexBytesPerLine> _hexLineCacheTextSpans{};

    DiffTextVariant _diffInlineHunksOnly;
    DiffTextVariant _diffInlineExpanded;
    DiffTextVariant _diffSideBySideHunksOnly;
    DiffTextVariant _diffSideBySideExpanded;
    std::shared_ptr<ParsedDiffDocument> _parsedDiffDocument;
    std::shared_ptr<DiffReferenceCache> _diffReferenceCache;
    std::vector<StreamedDiffSectionEntry> _diffStreamSections;
    std::optional<size_t> _diffExpandedSectionIndex;
    bool _diffInlineExpandedBuilt     = false;
    bool _diffSideBySideExpandedBuilt = false;
    bool _diffParsedAvailable         = false;

#ifdef ENABLE_TESTS
    uint64_t _debugTextRenderCount           = 0u;
    uint64_t _debugTextLastPaintUs           = 0u;
    size_t _debugTextVisibleRowCount         = 0u;
    size_t _debugTextVisibleStyledRowCount   = 0u;
    size_t _debugTextVisibleContextRowCount  = 0u;
    size_t _debugTextVisibleAddedRowCount    = 0u;
    size_t _debugTextVisibleRemovedRowCount  = 0u;
    size_t _debugTextVisibleHeaderRowCount   = 0u;
    size_t _debugTextVisibleBannerRowCount   = 0u;
    size_t _debugTextVisibleGapHatchCount    = 0u;
    size_t _debugTextVisibleSplitRowCount    = 0u;
    uint64_t _debugTextLayoutCacheHits       = 0u;
    uint64_t _debugTextLayoutCacheMisses     = 0u;
    uint64_t _debugTextStreamAcceptedCount   = 0u;
    uint64_t _debugTextStreamRejectedCount   = 0u;
    uint64_t _debugTextStreamStaleCount      = 0u;
    uint64_t _debugTextStreamTerminalCount   = 0u;
    HRESULT _debugTextStreamLastTerminalHr   = E_PENDING;
    uint64_t _debugTextStreamLastElapsedUs   = 0u;
    uint64_t _debugTextStreamLastUiApplyUs   = 0u;
    uint32_t _debugDiffMarkerArgb            = 0u;
    uint32_t _debugDiffGapHatchArgb          = 0u;
    bool _debugDiffContextUsesBaseBackground = false;
    uint64_t _debugHexRenderCount            = 0u;
    size_t _debugHexVisibleRowCount          = 0u;
    size_t _debugHexVisibleByteCount         = 0u;
    size_t _debugHexColorizedByteCount       = 0u;
    size_t _debugHexUniqueColorBucketCount   = 0u;
    bool _debugHexHighContrastFallback       = false;
    uint64_t _debugDiffParseCount            = 0u;
#if defined(ENABLE_TESTS)
    AsyncTextStreamFault _debugNextAsyncTextStreamFault = AsyncTextStreamFault::None;
    bool _debugHasLastContextMenuScreenPoint            = false;
    POINT _debugLastContextMenuScreenPoint{};
    bool _debugHasLastTextViewMouseMoveClientPoint = false;
    POINT _debugLastTextViewMouseMoveClientPoint{};
    bool _debugLastTextViewMouseMoveHit           = false;
    size_t _debugLastTextViewMouseMoveLogicalLine = static_cast<size_t>(-1);
    uint64_t _debugAsyncOpenTerminalCount         = 0u;
    HRESULT _debugAsyncOpenLastTerminalHr         = E_PENDING;
#endif
#endif
};
