#pragma once

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX

#include <atomic>
#include <condition_variable>
#include <cstdint>
#include <deque>
#include <filesystem>
#include <functional>
#include <memory>
#include <mutex>
#include <optional>
#include <stop_token>
#include <string>
#include <string_view>
#include <thread>
#include <unordered_map>
#include <vector>

#include "AppTheme.h"
#include "PlugInterfaces/NavigationMenu.h"
#include <DxUi/PointerInput.h>

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <Windows.h>

#include <d2d1_1.h>
#include <d3d11.h>
#include <dwrite.h>

#pragma warning(push)
// WIL: C4625 (copy ctor deleted), C4626 (copy assign deleted), C5026 (move ctor deleted), C5027
// (move assign deleted), C4820 (padding)
#pragma warning(disable : 4625 4626 5026 5027 4820 28182)
#include <d2d1.h>
#include <dcommon.h>
#include <dxgi1_2.h>
#include <wil/com.h>
#include <wil/resource.h>
#pragma warning(pop)

struct IFileSystem;
struct IFileSystemIO;
struct IDriveInfo;
struct NavigationDxTextHost;

namespace Common::Settings
{
struct Settings;
}

#ifdef ENABLE_TESTS
enum class NavigationViewDebugFocusTarget : uint8_t
{
    None,
    MenuRegion,
    PathRegion,
    HistoryRegion,
    DiskInfoRegion,
    HistoryDropdown,
    PathEdit,
    FullPathPopupEdit,
};

enum class NavigationViewDebugDropdownKind : uint8_t
{
    None,
    Menu,
    Drive,
    History,
    DiskInfo,
    Siblings,
};

struct NavigationViewDebugSnapshot
{
    NavigationViewDebugFocusTarget focusTarget    = NavigationViewDebugFocusTarget::None;
    NavigationViewDebugDropdownKind dropdownKind  = NavigationViewDebugDropdownKind::None;
    UINT dpi                                      = USER_DEFAULT_SCREEN_DPI;
    bool editMode                                 = false;
    bool embeddedDestinationMode                  = false;
    bool historyDropdownVisible                   = false;
    uint64_t historyDropdownOpenCount             = 0;
    bool editSuggestPopupVisible                  = false;
    bool fullPathPopupVisible                     = false;
    bool fullPathPopupEditMode                    = false;
    bool pathEllipsisVisible                      = false;
    bool showMenuSection                          = false;
    bool showDiskInfoSection                      = false;
    bool menuButtonHovered                        = false;
    bool historyButtonHovered                     = false;
    bool diskInfoHovered                          = false;
    int hoveredSegmentIndex                       = -1;
    int hoveredSeparatorIndex                     = -1;
    bool menuIconBitmapLoaded                     = false;
    wchar_t menuFallbackGlyph                     = L'\0';
    size_t visibleChildWindowCount                = 0u;
    size_t historyCount                           = 0u;
    size_t historyDropdownItemCount               = 0u;
    size_t editSuggestItemCount                   = 0u;
    int historyDropdownSelectedIndex              = -1;
    int editSuggestSelectedIndex                  = -1;
    int editSuggestHoveredIndex                   = -1;
    HWND editSuggestPopupHwnd                     = nullptr;
    SIZE editSuggestPopupClientSize               = {};
    SIZE fullPathPopupClientSize                  = {};
    RECT menuRegionRect                           = {};
    RECT pathRegionRect                           = {};
    RECT historyRegionRect                        = {};
    RECT diskInfoRegionRect                       = {};
    RECT pathEllipsisRect                         = {};
    RECT pathCurrentSegmentRect                   = {};
    bool pathCurrentSegmentVisible                = false;
    RECT pathLastSegmentRect                      = {};
    bool pathLastSegmentVisible                   = false;
    RECT pathAncestorSegmentRect                  = {};
    bool pathAncestorSegmentVisible               = false;
    RECT fullPathPopupAncestorSegmentRect         = {};
    bool fullPathPopupAncestorSegmentVisible      = false;
    HWND currentEditHostHwnd                      = nullptr;
    HWND currentEditInputHwnd                     = nullptr;
    bool currentEditUsesNativeTextInput           = false;
    bool currentEditCaretScreenRectValid          = false;
    RECT currentEditCaretScreenRect               = {};
    bool currentEditValidationPopupVisible        = false;
    HWND currentEditValidationPopupHwnd           = nullptr;
    RECT currentEditValidationPopupScreenRect     = {};
    bool currentEditValidationPopupRoundedRegion  = false;
    bool currentEditValidationPopupUsesFluentIcon = false;
    wchar_t currentEditValidationPopupIconGlyph   = L'\0';
    bool currentEditHasActiveComposition          = false;
    size_t currentEditCompositionStart            = 0u;
    size_t currentEditCompositionEnd              = 0u;
    size_t currentEditSelectionStart              = 0u;
    size_t currentEditSelectionEnd                = 0u;
    bool currentEditHasSelection                  = false;
    std::wstring currentPathText;
    std::wstring pathAncestorTargetText;
    std::wstring fullPathPopupAncestorTargetText;
    std::wstring currentEditText;
    std::wstring currentEditHelpText;
    uint64_t debugEnterEditAttemptCount        = 0;
    uint64_t debugEnterEditSuccessCount        = 0;
    uint64_t debugEnterEditAbortCount          = 0;
    uint64_t debugExitEditCount                = 0;
    uint64_t debugDoubleClickActivateCount     = 0;
    uint64_t debugKeyboardActivateCount        = 0;
    bool debugLastDoubleClickOnLastSegment     = false;
    bool debugLastDoubleClickInWhitespace      = false;
    POINT debugLastDoubleClickPoint            = {};
    float debugLastDoubleClickLocalX           = 0.0f;
    float debugLastDoubleClickLocalY           = 0.0f;
    bool debugLastExitEditAccepted             = false;
    bool hasD2DTarget                          = false;
    bool hasSwapChain                          = false;
    uint64_t deviceLossRecoveryCount           = 0;
    uint64_t deviceLossDiscardedResourcesCount = 0;
    std::wstring debugLastEnterEditAbortReason;
    std::wstring debugLastExitEditReason;
};

#endif

class NavigationView : public INavigationMenuCallback
{
public:
    NavigationView();
    virtual ~NavigationView();

    // Disable copy and move
    NavigationView(const NavigationView&)            = delete;
    NavigationView& operator=(const NavigationView&) = delete;
    NavigationView(NavigationView&&)                 = delete;
    NavigationView& operator=(NavigationView&&)      = delete;

    // Window lifecycle
    static ATOM RegisterWndClass(HINSTANCE instance);
    HWND Create(HWND parent, int x, int y, int width, int height);
    void Destroy();
    [[maybe_unused]] HWND GetHwnd() const
    {
        return _hWnd.get();
    }

    void OnDpiChanged(float newDpi);

    // Startup warmup
    static void WarmSharedDeviceResources() noexcept;

    // Path management
    void SetPath(const std::optional<std::filesystem::path>& path);
    [[maybe_unused]] std::optional<std::filesystem::path> GetPath() const
    {
        return _currentPath;
    }

    enum class FocusRegion : uint8_t
    {
        Menu,
        Path,
        History,
        DiskInfo,
    };

    void SetFocusRegion(FocusRegion region);
    void FocusAddressBar();
    void OpenChangeDirectoryFromCommand();
    [[nodiscard]] bool TryHandleEditClipboardCommand(UINT commandId) noexcept;
    void OpenHistoryDropdownFromKeyboard();
    void OpenDriveMenuFromCommand();

    void SetTheme(const AppTheme& theme);
    void SetPaneFocused(bool focused) noexcept;
    void SetEmbeddedDestinationMode(bool embedded) noexcept;

    HRESULT STDMETHODCALLTYPE NavigationMenuRequestNavigate(const wchar_t* path, void* cookie) noexcept override;

    // Callbacks
    using PathChangedCallback = std::function<void(const std::optional<std::filesystem::path>&)>;
    void SetPathChangedCallback(PathChangedCallback callback);

    using RequestFolderViewFocusCallback = std::function<void()>;
    void SetRequestFolderViewFocusCallback(RequestFolderViewFocusCallback callback);

    // History (most recent first)
    std::vector<std::filesystem::path> GetHistory() const;
    void SetHistory(const std::vector<std::filesystem::path>& history);

    void SetFileSystem(const wil::com_ptr<IFileSystem>& fileSystem);
    void SetSettings(Common::Settings::Settings* settings) noexcept;

    // Constants (public for layout calculations)
    static constexpr int kHeight = 24; // DIP at 96 DPI

#ifdef ENABLE_TESTS
    enum class DebugRenderFailurePoint : uint8_t
    {
        EndDraw = 1,
        Present = 2,
    };

    [[nodiscard]] bool DebugGetSnapshot(NavigationViewDebugSnapshot& out) const noexcept;
    void DebugForceNextRenderFailure(DebugRenderFailurePoint point, HRESULT hr) noexcept;
    [[nodiscard]] bool DebugWarmRendering() noexcept;
    [[nodiscard]] bool DebugFocusRegion(FocusRegion region) noexcept;
    [[nodiscard]] bool DebugPostCurrentEditSuggestResultForSelfTest();
    [[nodiscard]] static bool DebugSortEditSuggestNamesForSelfTest(std::vector<std::wstring>& names);
    // Exercise the shared cached sibling query without creating windows or changing provider menu callbacks.
    [[nodiscard]] static bool DebugGetSiblingFoldersForSelfTest(IFileSystem* fileSystem,
                                                                const std::filesystem::path& parentPath,
                                                                const std::filesystem::path& preferredPath,
                                                                std::vector<std::filesystem::path>& siblings,
                                                                bool& truncated);
    void DebugSetFullPathPopupDestroyProbe(std::function<void()> probe)
    {
        _debugFullPathPopupDestroyProbe = std::move(probe);
    }
#endif

private:
    static constexpr wchar_t kClassName[]                = L"RedSalamander.NavigationView";
    static constexpr wchar_t kDxHostClassName[]          = L"RedSalamander.NavigationView.DxHost";
    static constexpr wchar_t kFullPathPopupClassName[]   = L"RedSalamander.FullPathPopup";
    static constexpr wchar_t kSuggestPopupClassName[]    = L"RedSalamander.SuggestPopup";
    static constexpr wchar_t kValidationPopupClassName[] = L"RedSalamander.NavigationValidationPopup";
    static constexpr int kDriveSectionWidth              = 28; // Menu button
    static constexpr int kDiskInfoSectionWidth           = 70; // Disk info
    static constexpr int kHistoryButtonWidth             = 24; // History dropdown

    void RequestPathChange(const std::filesystem::path& path);
    void RequestOwnerPaneFocus() const noexcept;
    std::filesystem::path ToPluginPath(const std::filesystem::path& displayPath) const;

    enum class RenderMode : uint8_t
    {
        Breadcrumb, // Default: clickable path segments
        FullPath,   // Hover: show complete path
        Edit        // Edit mode: Win32 Edit control
    };

    struct PathSegment
    {
        std::wstring text;
        D2D1_RECT_F bounds = {};
        std::filesystem::path fullPath;
        bool isEllipsis = false;
        wil::com_ptr<IDWriteTextLayout> layout;
    };

    struct BreadcrumbSeparator
    {
        D2D1_RECT_F bounds       = {};
        size_t leftSegmentIndex  = 0;
        size_t rightSegmentIndex = 0;
    };

    struct EditSuggestResultsPayload
    {
        uint64_t requestId         = 0;
        uint64_t editSessionId     = 0;
        bool hasMore               = false;
        wchar_t directorySeparator = L'\\';
        std::wstring queryText;
        std::wstring highlightText;
        std::vector<std::wstring> displayItems;
        std::vector<std::wstring> insertItems;
    };

    static LRESULT CALLBACK WndProcThunk(HWND hWindow, UINT msg, WPARAM wp, LPARAM lp);
    LRESULT WndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);
    [[nodiscard]] bool ShouldAcceptPointerEvent(const DxUi::PointerInputEvent& event) const noexcept;
    static ATOM RegisterDxHostWndClass(HINSTANCE instance);
    static LRESULT CALLBACK DxHostWndProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);

    static ATOM RegisterFullPathPopupWndClass(HINSTANCE instance);
    static LRESULT CALLBACK FullPathPopupWndProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);
    LRESULT FullPathPopupWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);

    static ATOM RegisterEditSuggestPopupWndClass(HINSTANCE instance);
    static LRESULT CALLBACK EditSuggestPopupWndProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);
    LRESULT EditSuggestPopupWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);

    static ATOM RegisterEditValidationPopupWndClass(HINSTANCE instance);
    static LRESULT CALLBACK EditValidationPopupWndProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);
    LRESULT EditValidationPopupWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);

    // Message handlers
    void OnCreate(HWND hwnd);
    void OnDeferredInit();
    void OnDestroy();
    void OnPaint();
    void OnSize(UINT width, UINT height);
    void OnCommand(UINT id, HWND hwndCtl, UINT codeNotify);
    LRESULT OnCtlColorEdit(HDC hdc, HWND hwndControl);
    void OnLButtonDown(const DxUi::PointerInputEvent& event);
    void OnLButtonDblClk(const DxUi::PointerInputEvent& event);
    void OnMouseMove(const DxUi::PointerInputEvent& event);
    void OnLButtonDown(POINT pt);
    void OnLButtonDblClk(POINT pt);
    void OnMouseMove(POINT pt);
    void OnMouseLeave();
    void OnSetCursor(HWND hwnd, UINT hitTest, UINT mouseMsg);
    void OnTimer(UINT_PTR timerId);
    void OnEnterMenuLoop(bool isTrackPopupMenu);
    void OnExitMenuLoop(bool isTrackPopupMenu);
    void OnSetFocus();
    void OnKillFocus(HWND newFocus);
    LRESULT OnEditSuggestResults(std::unique_ptr<EditSuggestResultsPayload> payload);
    LRESULT OnNavigationMenuRequestPath(std::unique_ptr<std::wstring> text);
    bool OnKeyDown(WPARAM key);
    void MoveFocus(bool forward);
    void ActivateFocusedRegion();
    void NormalizeFocusRegion();

    // Popup message handlers
    LRESULT OnFullPathPopupCreate(HWND hwnd);
    LRESULT OnFullPathPopupNcDestroy(HWND hwnd);
    LRESULT OnFullPathPopupTimer(HWND hwnd, UINT_PTR timerId);
    LRESULT OnFullPathPopupSize(HWND hwnd, UINT width, UINT height);
    LRESULT OnFullPathPopupMouseMove(HWND hwnd, POINT pt);
    LRESULT OnFullPathPopupMouseLeave(HWND hwnd);
    LRESULT OnFullPathPopupLButtonDown(HWND hwnd, POINT pt);
    LRESULT OnFullPathPopupLButtonDblClk(HWND hwnd, POINT pt);
    LRESULT OnFullPathPopupActivate(WORD state, HWND activatingWindow);
    LRESULT OnFullPathPopupKeyDown(WPARAM key);
    LRESULT OnFullPathPopupSysKeyDown(HWND hwnd, WPARAM key, LPARAM lParam);
    LRESULT OnFullPathPopupSysChar(HWND hwnd, WPARAM key, LPARAM lParam);
    LRESULT OnFullPathPopupMouseWheel(HWND hwnd, int delta);
    LRESULT OnFullPathPopupCtlColorEdit(HWND hwnd, HDC hdc, HWND hwndControl);
    LRESULT OnFullPathPopupCommand(HWND hwnd, UINT id, UINT codeNotify, HWND hwndCtl);
    LRESULT OnShowFullPathPopupSiblingsDropdown(HWND popupHwnd, size_t separatorIndex);

    LRESULT OnEditSuggestPopupCreate();
    LRESULT OnEditSuggestPopupNcDestroy();
    LRESULT OnEditSuggestPopupSize(HWND hwnd, UINT width, UINT height);
    LRESULT OnEditSuggestPopupMouseMove(HWND hwnd, POINT pt);
    LRESULT OnEditSuggestPopupMouseLeave(HWND hwnd);
    LRESULT OnEditSuggestPopupLButtonDown(HWND hwnd, POINT pt);

    // Layout
    RECT _sectionDriveRect    = {}; // Menu button
    RECT _sectionPathRect     = {}; // Path display
    RECT _sectionHistoryRect  = {}; // History dropdown button
    RECT _sectionDiskInfoRect = {}; // Disk info

    std::unique_ptr<NavigationDxTextHost> _pathEdit;
    uint64_t _pathEditBlurSuppressUntilTickMs = 0;

    // Direct2D rendering for all sections
    [[nodiscard]] static bool IsDeviceLossHResult(HRESULT hr) noexcept;
    void EnsureD2DResources();
    void DiscardD2DResources();
    void HandleSwapChainDeviceLoss(std::wstring_view operation, HRESULT failureHr) noexcept;
    void RenderDriveSection();    // Render menu button
    void RenderPathSection();     // Render Breadcrumb
    void RenderHistorySection();  // Render History button
    void RenderDiskInfoSection(); // Render disk info
    void Present(std::optional<RECT*> dirtyRect);

    void UpdateBreadcrumbLayout(); // Build segments/separators when path changes
    void UpdateMenuIconBitmap();   // Convert menu icon HICON to D2D bitmap
    void RenderBreadcrumbs();      // Render segments/separators from cached layout
    std::vector<PathSegment> SplitPathComponents(const std::filesystem::path& path);
    void InvalidateBreadcrumbLayoutCache() noexcept;
    void EnsureBreadcrumbTextLayoutCache(float height) noexcept;
    void GetBreadcrumbTextLayoutAndWidth(std::wstring_view text, float height, wil::com_ptr<IDWriteTextLayout>& layout, float& width) noexcept;

    // Menus
    void ShowMenuDropdown(bool ignoreInitialLeftButtonUp = false, bool focusFirstNavigableItem = false);
    void ShowFileSystemDriveMenuDropdown(bool ignoreInitialLeftButtonUp = false);
    void ShowHistoryDropdown(bool ignoreInitialLeftButtonUp = false, bool focusFirstNavigableItem = false);
    void ShowDiskInfoDropdown(bool ignoreInitialLeftButtonUp = false, bool focusFirstNavigableItem = false);
    void ShowSiblingsDropdown(size_t segmentIndex);
    void RestoreFolderViewFocusAfterDropdown() noexcept;
    void RequestFullPathPopup(const D2D1_RECT_F& anchorBounds);
    void ShowFullPathPopup();
    void UpdateFullPathPopupWindow();
    void ShowFullPathPopupSiblingsDropdown(HWND popupHwnd, size_t separatorIndex);
    void CloseFullPathPopup();
    void EnsureFullPathPopupD2DResources();
    void DiscardFullPathPopupD2DResources();
    void BuildFullPathPopupLayout(float clientWidth);
    void RenderFullPathPopup();
    bool TryGetSiblingFolders(const std::filesystem::path& parentPath,
                              const std::filesystem::path& preferredPath,
                              std::vector<std::filesystem::path>& siblings,
                              bool& truncated);

    void EnsureSiblingPrefetchWorker();
    void QueueSiblingPrefetchForPath(const std::filesystem::path& displayPath);
    void QueueSiblingPrefetchForParent(const std::filesystem::path& parentPath);
    void SiblingPrefetchWorker(std::stop_token stopToken);

    // Path editing
    void EnterEditMode();
    void ExitEditMode(bool accept, std::wstring_view reason = L"unspecified");
    void EnterFullPathPopupEditMode();
    void ExitFullPathPopupEditMode(bool accept);
    void UpdatePathEditHostLayout() noexcept;
    void UpdateFullPathPopupEditHostLayout() noexcept;
    void ApplyDxEditHostThemes() noexcept;
    bool ValidatePath(const std::wstring& pathStr);
    static LRESULT CALLBACK EditWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);

    // Edit autosuggest
    [[nodiscard]] NavigationDxTextHost* ResolveEditTextHost(HWND hwnd) noexcept;
    [[nodiscard]] const NavigationDxTextHost* ResolveEditTextHost(HWND hwnd) const noexcept;
    void InstallEditHostHook(NavigationDxTextHost& textHost) noexcept;
    [[nodiscard]] bool IsEditTextHostPointerInputActive(HWND hwnd) const noexcept;
    [[nodiscard]] bool TryRetireInactiveEditTextHostForPointer(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, LRESULT& result) noexcept;
    [[nodiscard]] LRESULT ForwardEditTextHostPointerMessage(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept;
    [[nodiscard]] LRESULT ForwardEditTextHostPointerMessageFromScreen(UINT msg, WPARAM wp, LPARAM screenPointLParam) noexcept;
    void ReplaceEditTextSelection(NavigationDxTextHost& textHost, std::wstring_view replacement) noexcept;
    void ShowEditValidationError(NavigationDxTextHost& textHost, const std::wstring& message) noexcept;
    void ClearEditValidationError(NavigationDxTextHost& textHost) noexcept;
    void RefreshActiveEditHostAfterParentPaint() noexcept;
    void UpdateEditValidationPopupWindow(NavigationDxTextHost& textHost) noexcept;
    void CloseEditValidationPopup() noexcept;
    [[nodiscard]] bool IsEditValidationPopupWindow(HWND hwnd) const noexcept;
    void PaintEditValidationPopup(HWND hwnd) noexcept;
    [[nodiscard]] LRESULT HandleEditSubclassGetTextLength(HWND editHwnd) const noexcept;
    [[nodiscard]] LRESULT HandleEditSubclassGetText(HWND editHwnd, WPARAM maxChars, LPARAM buffer) const noexcept;
    [[nodiscard]] LRESULT HandleEditSubclassSetText(HWND editHwnd, LPARAM text) noexcept;
    [[nodiscard]] LRESULT HandleEditSubclassGetSelection(HWND editHwnd, WPARAM selectionStart, LPARAM selectionEnd) const noexcept;
    [[nodiscard]] LRESULT HandleEditSubclassSetSelection(HWND editHwnd, WPARAM selectionStart, LPARAM selectionEnd) noexcept;
    [[nodiscard]] LRESULT HandleEditSubclassReplaceSelection(HWND editHwnd, LPARAM replacement) noexcept;
    void UpdateEditSuggest();
    void UpdateEditSuggestPopupWindow();
    void CloseEditSuggestPopup();
    void EnsureEditSuggestPopupD2DResources();
    void DiscardEditSuggestPopupD2DResources();
    void RenderEditSuggestPopup();
    void ApplyEditSuggestIndex(size_t index);

    void EnsureEditSuggestWorker();
    void EditSuggestWorker(std::stop_token stopToken);
    void PostEditSuggestResults(uint64_t requestId,
                                uint64_t editSessionId,
                                bool hasMore,
                                wchar_t directorySeparator,
                                std::wstring&& queryText,
                                std::wstring&& highlightText,
                                std::vector<std::wstring>&& displayItems,
                                std::vector<std::wstring>&& insertItems);

    // Disk info
    struct DriveInfoQuery;
    struct DriveInfoResultPayload;
    void ResetDiskInfoState() noexcept;
    void UpdateDiskInfo(bool resetState = true);
    void EnsureDriveInfoWorker();
    void StopDriveInfoWorker();
    void DriveInfoWorker(std::stop_token stopToken);
    LRESULT OnDriveInfoLoaded(std::unique_ptr<DriveInfoResultPayload> payload) noexcept;

    // Animation Helpers
    void StartSeparatorAnimation(size_t separatorIndex, float targetAngle);
    static bool SeparatorAnimationTickThunk(void* context, uint64_t nowTickMs) noexcept;
    bool UpdateSeparatorAnimations(uint64_t nowTickMs) noexcept;
    void StopSeparatorAnimation() noexcept;
    void OnFullPathPopupExitMenuLoop(HWND popupHwnd, bool isShortcut);
    void UpdateHoverTimerState() noexcept;
    void ClearHoverState(std::wstring_view source, bool renderChanges) noexcept;
    void TraceNavigationInputState(std::wstring_view eventName, std::optional<POINT> clientPoint = std::nullopt) const noexcept;

    // State
    wil::unique_hwnd _hWnd;
    HINSTANCE _hInstance                 = nullptr;
    UINT _dpi                            = USER_DEFAULT_SCREEN_DPI;
    SIZE _clientSize                     = {0, 0};
    RenderMode _renderMode               = RenderMode::Breadcrumb;
    bool _editMode                       = false;
    bool _redrawSuspended                = false;
    uint64_t _redrawSuspendedUntilTickMs = 0;
    bool _pathEditBlurSuppressActive     = false;
    bool _trackingMouse                  = false;
    bool _inMenuLoop                     = false;
    bool _menuButtonPressed              = false; // Track if menu is open
    bool _menuButtonHovered              = false; // Track if Section 1 is hovered
    bool _historyButtonHovered           = false; // Track if history button is hovered
    bool _diskInfoHovered                = false; // Track if Section 3 is hovered
    int _hoveredSegmentIndex             = -1;    // Track which segment is hovered (-1 = none)
    int _hoveredSeparatorIndex           = -1;    // Track which separator is hovered (-1 = none)

    struct EditSuggestItem
    {
        std::wstring display;
        std::wstring insertText;
        bool enabled               = true;
        wchar_t directorySeparator = L'\\';
    };

    wil::unique_hwnd _editSuggestPopup;
    wil::unique_hwnd _editValidationPopup;
    std::wstring _editValidationMessage;
    RECT _editValidationPopupScreenRect     = {};
    bool _editValidationPopupRoundedRegion  = false;
    bool _editValidationPopupIconUsesFluent = false;
    wchar_t _editValidationPopupIconGlyph   = L'\0';
    SIZE _editSuggestPopupClientSize        = {0, 0};
    int _editSuggestPopupRowHeightPx        = 0;
    std::vector<EditSuggestItem> _editSuggestItems;
    uint64_t _editSuggestAdditionalRequestId = 0;
    std::vector<EditSuggestItem> _editSuggestAdditionalItems;
    int _editSuggestHoveredIndex  = -1;
    int _editSuggestSelectedIndex = -1;
    std::wstring _editSuggestHighlightText;

    wil::com_ptr<ID2D1HwndRenderTarget> _editSuggestPopupTarget;
    wil::com_ptr<ID2D1SolidColorBrush> _editSuggestPopupTextBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _editSuggestPopupDisabledTextBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _editSuggestPopupHighlightBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _editSuggestPopupHoverBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _editSuggestPopupBackgroundBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _editSuggestPopupBorderBrush;

    struct EditSuggestFileSystemInstance
    {
        EditSuggestFileSystemInstance() = default;

        EditSuggestFileSystemInstance(EditSuggestFileSystemInstance&)            = delete;
        EditSuggestFileSystemInstance& operator=(EditSuggestFileSystemInstance&) = delete;

        wil::unique_hmodule module;
        wil::com_ptr<IFileSystem> fileSystem;
        std::wstring pluginShortId;
        std::wstring instanceContext;
    };

    struct EditSuggestQuery
    {
        uint64_t requestId     = 0;
        uint64_t editSessionId = 0;
        wil::com_ptr<IFileSystem> fileSystem;
        std::filesystem::path displayFolder;
        std::filesystem::path pluginFolder;
        std::wstring queryText;
        std::wstring prefix;
        wchar_t directorySeparator = L'\\';
        std::shared_ptr<EditSuggestFileSystemInstance> keepAlive;
    };

    std::shared_ptr<EditSuggestFileSystemInstance> _editSuggestMountedInstance;

    std::mutex _editSuggestMutex;
    std::condition_variable _editSuggestCv;
    std::optional<EditSuggestQuery> _editSuggestPendingQuery;
    std::jthread _editSuggestThread;
    std::atomic<uint64_t> _editSuggestRequestId = 0;
    uint64_t _editSuggestEditSessionId          = 0;

    struct SiblingPrefetchQuery
    {
        uint64_t requestId = 0;
        wil::com_ptr<IFileSystem> fileSystem;
        std::vector<std::filesystem::path> folders;
    };

    std::mutex _siblingPrefetchMutex;
    std::condition_variable _siblingPrefetchCv;
    std::optional<SiblingPrefetchQuery> _siblingPrefetchPendingQuery;
    std::jthread _siblingPrefetchThread;
    std::atomic<uint64_t> _siblingPrefetchRequestId = 0;

    struct DriveInfoQuery
    {
        uint64_t requestId = 0;
        wil::com_ptr<IDriveInfo> driveInfo;
        std::wstring pathText;
    };

    struct DriveInfoResultPayload
    {
        uint64_t requestId = 0;
        HRESULT hr         = S_FALSE;
        std::wstring pathText;
        std::wstring driveDisplayName;
        std::wstring volumeLabel;
        std::wstring fileSystem;
        uint64_t freeBytes  = 0;
        uint64_t totalBytes = 0;
        uint64_t usedBytes  = 0;
        bool hasDisplayName = false;
        bool hasVolumeLabel = false;
        bool hasFileSystem  = false;
        bool hasTotalBytes  = false;
        bool hasFreeBytes   = false;
        bool hasUsedBytes   = false;
    };

    std::mutex _driveInfoMutex;
    std::condition_variable _driveInfoCv;
    std::optional<DriveInfoQuery> _driveInfoPendingQuery;
    std::jthread _driveInfoThread;
    std::atomic<uint64_t> _driveInfoRequestId = 0;

    int _activeSeparatorIndex            = -1; // Track which separator has menu open
    int _menuOpenForSeparator            = -1; // Track which separator's menu is currently displayed
    int _pendingSeparatorMenuSwitchIndex = -1; // Deferred separator menu switch target (-1 = none)
    bool _pendingFullPathPopup           = false;
    POINT _pendingFullPathPopupAnchor    = {};

    wil::unique_hwnd _fullPathPopup;
    std::unique_ptr<NavigationDxTextHost> _fullPathPopupEdit;
    bool _fullPathPopupEditMode                         = false;
    bool _restoreFolderViewFocusAfterFullPathPopupClose = false;
    bool _fullPathPopupTrackingMouse                    = false;
    int _fullPathPopupActiveSeparatorIndex              = -1;
    int _fullPathPopupMenuOpenForSeparator              = -1;
    int _fullPathPopupPendingSeparatorMenuSwitchIndex   = -1;
    int _fullPathPopupHoveredSegmentIndex               = -1;
    int _fullPathPopupHoveredSeparatorIndex             = -1;
    float _fullPathPopupScrollY                         = 0.0f;
    float _fullPathPopupContentHeight                   = 0.0f;
    SIZE _fullPathPopupClientSize                       = {0, 0};
    std::vector<PathSegment> _fullPathPopupSegments;
    std::vector<BreadcrumbSeparator> _fullPathPopupSeparators;
    UINT_PTR _fullPathPopupHoverTimer = 0;

    wil::com_ptr<ID2D1HwndRenderTarget> _fullPathPopupTarget;
    wil::com_ptr<ID2D1SolidColorBrush> _fullPathPopupTextBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _fullPathPopupSeparatorBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _fullPathPopupHoverBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _fullPathPopupPressedBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _fullPathPopupAccentBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _fullPathPopupBackgroundBrush;

    // Separator rotation animation
    std::vector<float> _separatorRotationAngles; // Current rotation angle for each separator (0-90 degrees)
    std::vector<float> _separatorTargetAngles;   // Target rotation angle for each separator
    uint64_t _separatorAnimationSubscriptionId = 0;
    uint64_t _separatorAnimationLastTickMs     = 0;
    UINT_PTR _hoverTimer                       = 0; // Timer ID for hover tracking
    static constexpr UINT_PTR HOVER_TIMER_ID   = 2;
    static constexpr UINT HOVER_CHECK_FPS      = 30;
    static constexpr float ROTATION_SPEED      = 600.0f; // Degrees per second (90° in 150ms)

    struct WStringViewHash
    {
        using is_transparent = void;

        size_t operator()(std::wstring_view value) const noexcept
        {
            return std::hash<std::wstring_view>{}(value);
        }

        size_t operator()(const std::wstring& value) const noexcept
        {
            return std::hash<std::wstring_view>{}(value);
        }
    };

    struct WStringViewEq
    {
        using is_transparent = void;

        bool operator()(std::wstring_view left, std::wstring_view right) const noexcept
        {
            return left == right;
        }
    };

    struct BreadcrumbTextLayoutCacheEntry
    {
        wil::com_ptr<IDWriteTextLayout> layout;
        float width = 0.0f;
    };

    static constexpr size_t kMaxBreadcrumbTextLayoutCacheEntries = 256u;

    std::unordered_map<std::wstring, BreadcrumbTextLayoutCacheEntry, WStringViewHash, WStringViewEq> _breadcrumbTextLayoutCache;
    IDWriteFactory* _breadcrumbTextLayoutCacheFactory   = nullptr;
    IDWriteTextFormat* _breadcrumbTextLayoutCacheFormat = nullptr;
    float _breadcrumbTextLayoutCacheHeight              = 0.0f;

    bool _breadcrumbLayoutCacheValid = false;
    std::filesystem::path _breadcrumbLayoutCachePath;
    UINT _breadcrumbLayoutCacheDpi                           = USER_DEFAULT_SCREEN_DPI;
    float _breadcrumbLayoutCacheAvailableWidth               = 0.0f;
    float _breadcrumbLayoutCacheSectionHeight                = 0.0f;
    IDWriteFactory* _breadcrumbLayoutCacheFactory            = nullptr;
    IDWriteTextFormat* _breadcrumbLayoutCachePathFormat      = nullptr;
    IDWriteTextFormat* _breadcrumbLayoutCacheSeparatorFormat = nullptr;

    // Path data
    std::optional<std::filesystem::path> _currentPath;
    std::optional<std::filesystem::path> _currentPluginPath;
    std::optional<std::filesystem::path> _currentEditPath;
    std::wstring _currentInstanceContext;
    wil::com_ptr<IFileSystem> _fileSystemPlugin;
    wil::com_ptr<IFileSystemIO> _fileSystemIo;
    wil::com_ptr<INavigationMenu> _navigationMenu;
    wil::com_ptr<IDriveInfo> _driveInfo;
    std::wstring _pluginShortId;
    std::vector<PathSegment> _segments;
    std::vector<BreadcrumbSeparator> _separators;
    std::deque<std::filesystem::path> _pathHistory; // Max 20 items

    Common::Settings::Settings* _settings = nullptr;

    PathChangedCallback _pathChangedCallback;
    RequestFolderViewFocusCallback _requestFolderViewFocusCallback;
    FocusRegion _focusedRegion = FocusRegion::Path;

#ifdef ENABLE_TESTS
    std::function<void()> _debugFullPathPopupDestroyProbe;
    uint64_t _debugEnterEditAttemptCount    = 0;
    uint64_t _debugEnterEditSuccessCount    = 0;
    uint64_t _debugEnterEditAbortCount      = 0;
    uint64_t _debugExitEditCount            = 0;
    uint64_t _debugDoubleClickActivateCount = 0;
    uint64_t _debugKeyboardActivateCount    = 0;
    uint64_t _debugHistoryDropdownOpenCount = 0;
    bool _debugLastDoubleClickOnLastSegment = false;
    bool _debugLastDoubleClickInWhitespace  = false;
    POINT _debugLastDoubleClickPoint        = {};
    float _debugLastDoubleClickLocalX       = 0.0f;
    float _debugLastDoubleClickLocalY       = 0.0f;
    bool _debugLastExitEditAccepted         = false;
    std::wstring _debugLastEnterEditAbortReason;
    std::wstring _debugLastExitEditReason;

    struct DebugRenderFailure final
    {
        DebugRenderFailurePoint point = DebugRenderFailurePoint::EndDraw;
        HRESULT hr                    = S_OK;
    };

    std::optional<DebugRenderFailure> _debugNextRenderFailure;
    uint64_t _debugDeviceLossRecoveryCount           = 0;
    uint64_t _debugDeviceLossDiscardedResourcesCount = 0;
    [[nodiscard]] std::optional<HRESULT> DebugConsumeNextRenderFailure(DebugRenderFailurePoint point) noexcept;
#endif

    // Disk data
    std::wstring _diskSpaceText;
    uint64_t _freeBytes  = 0;
    uint64_t _totalBytes = 0;
    uint64_t _usedBytes  = 0;
    bool _hasTotalBytes  = false;
    bool _hasFreeBytes   = false;
    bool _hasUsedBytes   = false;
    std::wstring _volumeLabel;
    std::wstring _fileSystem;
    std::wstring _driveDisplayName;

    // Menu icons - managed with WIL
    std::vector<wil::unique_hbitmap> _menuBitmaps;
    int _menuIconSize         = 0;
    bool _showMenuSection     = false;
    bool _showDiskInfoSection = false;

    enum class MenuActionType : uint8_t
    {
        NavigatePath,
        Command,
        WindowCommand,
    };

    struct MenuAction
    {
        UINT menuId         = 0;
        MenuActionType type = MenuActionType::NavigatePath;
        std::wstring path;
        unsigned int commandId = 0;
    };

    std::vector<MenuAction> _navigationMenuActions;
    std::vector<MenuAction> _driveMenuActions;

    bool ExecuteNavigationMenuAction(UINT menuId);
    bool ExecuteDriveMenuAction(UINT menuId);

    // Native brush still backs the HWND paint background until the remaining view chrome is fully DxUi owned.
    wil::unique_hbrush _backgroundBrush;

    void UpdateEffectiveTheme() noexcept;

    NavigationViewTheme _baseTheme;
    NavigationViewTheme _theme;
    AppTheme _appTheme;

    enum class ModernDropdownKind : uint8_t
    {
        None,
        Menu,
        Drive,
        History,
        DiskInfo,
        Siblings,
    };

    ModernDropdownKind _navDropdownKind = ModernDropdownKind::None;
    std::vector<std::filesystem::path> _navDropdownPaths;
    int _navDropdownSelectedIndex = -1;

    bool _paneFocused             = false;
    bool _embeddedDestinationMode = false;

    // Direct2D resources (Section 2)
    wil::com_ptr<ID2D1Factory1> _d2dFactory;
    wil::com_ptr<ID3D11Device> _d3dDevice;
    wil::com_ptr<ID3D11DeviceContext> _d3dContext;
    wil::com_ptr<ID2D1Device> _d2dDevice;
    wil::com_ptr<ID2D1DeviceContext> _d2dContext;
    wil::com_ptr<IDXGISwapChain1> _swapChain;
    wil::com_ptr<ID2D1Bitmap1> _d2dTarget;

    wil::com_ptr<IDWriteFactory> _dwriteFactory;
    wil::com_ptr<IDWriteTextFormat> _pathFormat;      // 12pt Segoe UI
    wil::com_ptr<IDWriteTextFormat> _separatorFormat; // For › symbol

    wchar_t _breadcrumbSeparatorGlyph = L'\u203A'; // › (fallback when Segoe Fluent Icons isn't available)
    wchar_t _historyChevronGlyph      = L'\u25BE'; // ▾ (fallback when Segoe Fluent Icons isn't available)
    wchar_t _menuFallbackGlyph        = L'\u2630'; // ☰ (fallback until the icon font is resolved)
    bool _dwriteFluentIconsValid      = false;

    wil::com_ptr<ID2D1SolidColorBrush> _textBrush;      // RGB(32,32,32)
    wil::com_ptr<ID2D1SolidColorBrush> _separatorBrush; // RGB(120,120,120)
    wil::com_ptr<ID2D1SolidColorBrush> _hoverBrush;     // RGB(243,243,243)
    wil::com_ptr<ID2D1SolidColorBrush> _pressedBrush;
    wil::com_ptr<ID2D1SolidColorBrush> _accentBrush;        // System accent color
    wil::com_ptr<ID2D1SolidColorBrush> _rainbowBrush;       // Per-item rainbow accent (Rainbow theme)
    wil::com_ptr<ID2D1SolidColorBrush> _backgroundBrushD2D; // RGB(250,250,250)

    // Section 1 (menu button) Direct2D resources
    wil::com_ptr<ID2D1Bitmap1> _menuIconBitmapD2D; // D2D version of menu icon

    bool _hasPresented       = false; // Track if initial Present has been called
    bool _deferredInitPosted = false;
    bool _deferPresent       = false;
    bool _queuedPresentFull  = false;
    std::optional<RECT> _queuedPresentDirtyRect;

    // Command IDs
    enum
    {
        ID_MENU_BUTTON = 100,
        ID_PATH_EDIT,
        ID_HISTORY_BUTTON,
        ID_DISK_STATIC,

        ID_NAV_MENU_BASE = 200,
        ID_NAV_MENU_MAX  = 399,

        ID_DRIVE_MENU_BASE = 500,
        ID_DRIVE_MENU_MAX  = 599,

        ID_SIBLING_BASE   = 600, // 600-698 for the bounded sibling list
        ID_SIBLING_SEARCH = 699,
        ID_HISTORY_BASE   = 700, // 700-799 for history dropdown entries
        ID_HISTORY_MAX    = 799,
    };
};
