#pragma once
struct HostViewerActionRequest;
#include <array>
#include <chrono>
#include <condition_variable>
#include <cstdint>
#include <filesystem>
#include <functional>
#include <memory>
#include <mutex>
#include <optional>
#include <span>
#include <stop_token>
#include <string>
#include <string_view>
#include <thread>
#include <vector>

#include "AppTheme.h"
#include "FolderView.h"
#include "Framework.h"
#include "FunctionBar.h"
#include "NavigationView.h"
#include "PlugInterfaces/Terminal.h"
#include "PlugInterfaces/Viewer.h"
#include <DxUi/DxUi.h>

struct CommandRuntimeState;

namespace FileOperationArtifacts
{
struct TouchGuardReceipt;
}

namespace FileOperationsPopupInternal
{
class FileOperationsPopupState;
}

namespace FolderWindowFileOperationsStateInternal
{
struct CrossFileSystemBridge;
}

namespace FileOperations
{
struct ArchiveCleanupReceipt;

// Immutable admission identity for a card. These counts describe selected roots,
// never recursive discovery; retaining a subject does not retain a path list.
struct TaskSelectionSummary final
{
    std::wstring singleName;
    uint64_t itemCount   = 0u;
    uint64_t fileCount   = 0u;
    uint64_t folderCount = 0u;
    bool kindsKnown      = false;
};

enum class PublicationState : uint8_t
{
    NotAttempted,
    NotPublished,
    Published,
    Unknown,
};

enum class VerificationState : uint8_t
{
    NotRequested,
    NotApplicable,
    Verified,
    Failed,
    Unavailable,
    Canceled,
};

enum class SourceDisposition : uint8_t
{
    Removed,
    Retained,
    Unknown,
    Missing, // The source was positively absent at the host's pre-mutation guard; this operation did not remove it.
};

enum class ItemCompletion : uint8_t
{
    Completed,
    Skipped,
    Canceled,
    Failed,
    Indeterminate,
};

enum class OwnedStageDisposition : uint8_t
{
    NotApplicable,
    NotCreated,
    Owned,
    Removed,
    Published,
    Retained,
    Unknown,
    RetainedIncomplete,
};
} // namespace FileOperations

namespace Common::Settings
{
struct MakeFileListSettings;
struct Settings;
} // namespace Common::Settings

LRESULT CALLBACK FolderWindowDxHostWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept;

#ifdef ENABLE_TESTS
void DebugSetMakeFileListAutomation(const Common::Settings::MakeFileListSettings& options) noexcept;
void DebugSetNextMakeFileListOutputFile(const std::filesystem::path& outputFile) noexcept;
void DebugClearMakeFileListAutomation() noexcept;
void DebugSetMakeFileListWorkerDelay(uint32_t delayMs) noexcept;
[[nodiscard]] bool DebugIsMakeFileListWorkerActive() noexcept;

struct ChangeAttributesOptionsPromptDebugSnapshot
{
    bool usesDxUiHost                     = false;
    size_t visibleChildWindowCount        = 0u;
    size_t visibleNativeChildControlCount = 0u;
    std::wstring dialogClassName;
    uint8_t readOnly                  = 0u;
    uint8_t hidden                    = 0u;
    uint8_t system                    = 0u;
    uint8_t archive                   = 0u;
    bool dateTimeSectionVisible       = false;
    bool modifiedTimeVisible          = false;
    bool createdTimeVisible           = false;
    bool accessedTimeVisible          = false;
    bool includeSubdirectoriesVisible = false;
    bool includeSubdirectoriesEnabled = false;
    bool includeSubdirectoriesChecked = false;
    bool removeAlternateDataStreams   = false;
};

[[nodiscard]] HWND GetChangeAttributesOptionsPromptHandle() noexcept;
[[nodiscard]] bool DebugGetChangeAttributesOptionsPromptSnapshot(ChangeAttributesOptionsPromptDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugSetChangeAttributesOptionsPromptState(
    uint8_t readOnly, uint8_t hidden, uint8_t system, uint8_t archive, bool removeAlternateDataStreams) noexcept;
[[nodiscard]] bool DebugCycleChangeAttributesOptionsPromptArchive() noexcept;
[[nodiscard]] bool DebugConfirmChangeAttributesOptionsPrompt() noexcept;
[[nodiscard]] bool DebugCancelChangeAttributesOptionsPrompt() noexcept;

struct MakeFileListOptionsPromptDebugSnapshot
{
    bool usesDxUiHost                     = false;
    size_t visibleChildWindowCount        = 0u;
    size_t visibleNativeChildControlCount = 0u;
    std::wstring dialogClassName;
    uint8_t sourceMode   = 0u;
    bool recursive       = false;
    uint8_t format       = 0u;
    uint8_t outputTarget = 0u;
    std::wstring textMacro;
    std::wstring outputFileText;
    bool includeName            = false;
    bool includeFullPath        = false;
    bool includeSize            = false;
    bool includeModified        = false;
    bool includeAttributes      = false;
    bool includeDirectories     = false;
    bool outputFileFieldEnabled = false;
};

[[nodiscard]] HWND GetMakeFileListOptionsPromptHandle() noexcept;
[[nodiscard]] bool DebugGetMakeFileListOptionsPromptSnapshot(MakeFileListOptionsPromptDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugSetMakeFileListOptionsPromptState(uint8_t sourceMode,
                                                          bool recursive,
                                                          uint8_t format,
                                                          uint8_t outputTarget,
                                                          std::wstring_view textMacro,
                                                          std::wstring_view outputFile,
                                                          bool includeName,
                                                          bool includeFullPath,
                                                          bool includeSize,
                                                          bool includeModified,
                                                          bool includeAttributes,
                                                          bool includeDirectories) noexcept;
[[nodiscard]] bool DebugConfirmMakeFileListOptionsPrompt() noexcept;
[[nodiscard]] bool DebugCancelMakeFileListOptionsPrompt() noexcept;
enum class DocumentationUtilityOptions : uint8_t
{
    FileList,
    Pack,
    Unpack,
    CreateDirectory,
    NewFile,
    ChangeCase
};
// Actual option surfaces, UI thread only, with invented input and no provider/action admission.
[[nodiscard]] bool DebugShowDocumentationUtilityOptions(HWND owner, const AppTheme& theme, DocumentationUtilityOptions kind) noexcept;

struct ArchivePackPromptDebugSnapshot
{
    bool usesDxUiHost                     = false;
    size_t visibleChildWindowCount        = 0u;
    size_t visibleNativeChildControlCount = 0u;
    std::wstring dialogClassName;
    std::wstring archivePathText;
    std::wstring packerDisplayName;
    std::wstring packerExtension;
    size_t packerCount                  = 0u;
    size_t selectedPackerIndex          = 0u;
    bool deleteAfterPacking             = false;
    bool commandButtonsFitInClient      = false;
    bool commandButtonsUseStandardOrder = false;
};

[[nodiscard]] HWND GetArchivePackPromptHandle() noexcept;
[[nodiscard]] bool DebugGetArchivePackPromptSnapshot(ArchivePackPromptDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugSetArchivePackPromptPackerIndex(size_t index) noexcept;
[[nodiscard]] bool DebugSetArchivePackPromptArchivePath(std::wstring_view path) noexcept;
[[nodiscard]] bool DebugSetArchivePackPromptDeleteAfter(bool deleteAfterPacking) noexcept;
[[nodiscard]] bool DebugConfirmArchivePackPrompt() noexcept;
[[nodiscard]] bool DebugCancelArchivePackPrompt() noexcept;

struct ArchiveUnpackPromptDebugSnapshot
{
    bool usesDxUiHost                     = false;
    size_t visibleChildWindowCount        = 0u;
    size_t visibleNativeChildControlCount = 0u;
    std::wstring dialogClassName;
    std::wstring destinationPathText;
    std::wstring unpackerDisplayName;
    std::wstring unpackerExtension;
    size_t unpackerCount         = 0u;
    size_t selectedUnpackerIndex = 0u;
    size_t conflictPolicyIndex   = 0u;
    bool replaceExistingFiles    = false;
    bool deleteAfterUnpacking    = false;
    std::wstring maskText;
    bool maskHelpVisible                = false;
    bool commandButtonsFitInClient      = false;
    bool commandButtonsUseStandardOrder = false;
};

[[nodiscard]] HWND GetArchiveUnpackPromptHandle() noexcept;
[[nodiscard]] bool DebugGetArchiveUnpackPromptSnapshot(ArchiveUnpackPromptDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugSetArchiveUnpackPromptDestinationPath(std::wstring_view path) noexcept;
[[nodiscard]] bool DebugSetArchiveUnpackPromptMask(std::wstring_view mask) noexcept;
[[nodiscard]] bool DebugSetArchiveUnpackPromptReplaceExisting(bool replaceExisting) noexcept;
[[nodiscard]] bool DebugSetArchiveUnpackPromptDeleteAfter(bool deleteAfterUnpacking) noexcept;
[[nodiscard]] bool DebugConfirmArchiveUnpackPrompt() noexcept;
[[nodiscard]] bool DebugCancelArchiveUnpackPrompt() noexcept;
#endif

class ShortcutManager;

#ifdef ENABLE_TESTS
struct ItemPropertiesWindowDebugSnapshot
{
    bool usesDxUiHost                     = false;
    size_t visibleChildWindowCount        = 0u;
    size_t sectionCount                   = 0u;
    size_t fieldCount                     = 0u;
    size_t streamCount                    = 0u;
    size_t removableStreamCount           = 0u;
    size_t viewableStreamCount            = 0u;
    size_t bodyFirstVisibleLine           = 0u;
    size_t bodyVisibleLineCount           = 0u;
    size_t bodyTotalLineCount             = 0u;
    bool bodyCanScrollVertically          = false;
    bool loading                          = false;
    bool loadFailed                       = false;
    uint32_t artifactClassifierQueryCount = 0u;
    float layoutOverflowRightDip          = 0.0f;
    uint64_t renderCount                  = 0u;
    uint64_t resizeCount                  = 0u;
    uint64_t resizeFailureCount           = 0u;
    std::wstring contentText;
};

[[nodiscard]] HWND GetItemPropertiesWindowHandle() noexcept;
[[nodiscard]] bool DebugGetItemPropertiesWindowSnapshot(ItemPropertiesWindowDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugScrollItemPropertiesWindowByWheelDetents(int detents) noexcept;
[[nodiscard]] HRESULT DebugRemoveItemPropertiesStream(std::wstring_view streamName) noexcept;
[[nodiscard]] HRESULT DebugOpenItemPropertiesStream(std::wstring_view streamName) noexcept;
[[nodiscard]] std::wstring DebugBuildItemPropertiesContentTextFromJson(std::string_view jsonUtf8) noexcept;
void DebugSetNextItemPropertiesLoadDelayMs(uint32_t delayMs) noexcept;
void DebugSetNextItemPropertiesLoadFault(uint32_t fault) noexcept; // 1 = provider failure, 2 = malformed JSON

struct FolderViewPaneFilterPromptDebugSnapshot
{
    bool usesDxUiHost              = false;
    size_t visibleChildWindowCount = 0u;
    bool enabled                   = false;
    bool helpExpanded              = false;
    bool historyComboVisible       = false;
    bool historyButtonVisible      = false;
    bool commandButtonsFitInClient = false;
    float clientBottomDip          = 0.0f;
    float okButtonBottomDip        = 0.0f;
    float cancelButtonBottomDip    = 0.0f;
    size_t historyItemCount        = 0u;
    std::wstring text;
};

[[nodiscard]] HWND GetFolderViewPaneFilterPromptHandle() noexcept;
[[nodiscard]] bool DebugGetFolderViewPaneFilterPromptSnapshot(FolderViewPaneFilterPromptDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugSetFolderViewPaneFilterPromptEnabled(bool enabled) noexcept;
[[nodiscard]] bool DebugSetFolderViewPaneFilterPromptText(std::wstring_view text) noexcept;
[[nodiscard]] bool DebugSetFolderViewPaneFilterPromptTextAndNotify(std::wstring_view text) noexcept;
[[nodiscard]] bool DebugSetFolderViewPaneFilterPromptHelpExpanded(bool expanded) noexcept;
[[nodiscard]] bool DebugConfirmFolderViewPaneFilterPrompt() noexcept;
[[nodiscard]] bool DebugCancelFolderViewPaneFilterPrompt() noexcept;

struct FolderViewSelectionMaskPromptDebugSnapshot
{
    bool usesDxUiHost              = false;
    size_t visibleChildWindowCount = 0u;
    std::wstring title;
    std::wstring text;
};

[[nodiscard]] HWND GetFolderViewSelectionMaskPromptHandle() noexcept;
[[nodiscard]] bool DebugGetFolderViewSelectionMaskPromptSnapshot(FolderViewSelectionMaskPromptDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugSetFolderViewSelectionMaskPromptText(std::wstring_view text) noexcept;
[[nodiscard]] bool DebugConfirmFolderViewSelectionMaskPrompt() noexcept;
[[nodiscard]] bool DebugCancelFolderViewSelectionMaskPrompt() noexcept;

struct FolderViewCreateDirectoryPromptDebugSnapshot
{
    bool usesDxUiHost              = false;
    size_t visibleChildWindowCount = 0u;
    std::wstring createInPath;
    std::wstring text;
    std::wstring validationText;
    bool nameFieldFocused = false;
    size_t selectionStart = 0u;
    size_t selectionEnd   = 0u;
};

[[nodiscard]] HWND GetFolderViewCreateDirectoryPromptHandle() noexcept;
[[nodiscard]] bool DebugGetFolderViewCreateDirectoryPromptSnapshot(FolderViewCreateDirectoryPromptDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugSetFolderViewCreateDirectoryPromptText(std::wstring_view text) noexcept;
[[nodiscard]] bool DebugConfirmFolderViewCreateDirectoryPrompt() noexcept;
[[nodiscard]] bool DebugCancelFolderViewCreateDirectoryPrompt() noexcept;

struct FolderViewEditNewPromptDebugSnapshot
{
    bool usesDxUiHost              = false;
    size_t visibleChildWindowCount = 0u;
    std::wstring createInPath;
    std::wstring fileNameText;
    std::wstring validationText;
    bool nameFieldFocused   = false;
    size_t selectionStart   = 0u;
    size_t selectionEnd     = 0u;
    bool editorComboEnabled = false;
    std::wstring selectedEditorActionId;
    std::vector<std::wstring> editorActionIds;
    std::vector<std::wstring> editorDisplayNames;
};

[[nodiscard]] HWND GetFolderViewEditNewPromptHandle() noexcept;
[[nodiscard]] bool DebugGetFolderViewEditNewPromptSnapshot(FolderViewEditNewPromptDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugSetFolderViewEditNewPromptText(std::wstring_view text) noexcept;
[[nodiscard]] bool DebugSelectFolderViewEditNewPromptEditor(std::wstring_view actionId) noexcept;
[[nodiscard]] bool DebugConfirmFolderViewEditNewPrompt() noexcept;
[[nodiscard]] bool DebugCancelFolderViewEditNewPrompt() noexcept;

struct FolderViewChangeCasePromptDebugSnapshot
{
    bool usesDxUiHost              = false;
    size_t visibleChildWindowCount = 0u;
    bool includeSubdirsEnabled     = false;
    bool includeSubdirsChecked     = false;
    size_t styleIndex              = 0u;
    size_t targetIndex             = 0u;
    std::wstring exampleText;
};

[[nodiscard]] HWND GetFolderViewChangeCasePromptHandle() noexcept;
[[nodiscard]] bool DebugGetFolderViewChangeCasePromptSnapshot(FolderViewChangeCasePromptDebugSnapshot& out) noexcept;
[[nodiscard]] bool DebugSetFolderViewChangeCasePromptSelections(size_t styleIndex, size_t targetIndex, bool includeSubdirs) noexcept;
[[nodiscard]] bool DebugConfirmFolderViewChangeCasePrompt() noexcept;
[[nodiscard]] bool DebugCancelFolderViewChangeCasePrompt() noexcept;
#endif

// Owned members require ARM64 alignment padding. Preserve the existing class layout and ABI.
// Owner: RedSalamander maintainers; review: 2027-01-31.
#pragma warning(push)
#if defined(_M_ARM64)
#pragma warning(disable : 4324)
#endif
class FolderWindow : public ITerminalEventCallback
{
public:
    static constexpr UINT_PTR kFileOperationPresentationTimerId = 0x7251;

    FolderWindow();
    virtual ~FolderWindow();

    // Disable copy and move
    FolderWindow(const FolderWindow&)            = delete;
    FolderWindow& operator=(const FolderWindow&) = delete;
    FolderWindow(FolderWindow&&)                 = delete;
    FolderWindow& operator=(FolderWindow&&)      = delete;

    // Window management
    HWND Create(HWND parent, int x, int y, int width, int height);
    void Destroy();
    [[maybe_unused]] HWND GetHwnd() const noexcept
    {
        return _hWnd.get();
    }

    enum class Pane : uint8_t
    {
        Left,
        Right,
    };

    // Navigation
    void SetFolderPath(const std::filesystem::path& path);
    std::optional<std::filesystem::path> GetCurrentPath() const;
    std::optional<std::filesystem::path> GetCurrentPluginPath() const;
    std::vector<std::filesystem::path> GetFolderHistory() const;
    void SetFolderHistory(const std::vector<std::filesystem::path>& history);
    uint32_t GetFolderHistoryMax() const noexcept;
    void SetFolderHistoryMax(uint32_t maxItems);

    void SetActivePane(Pane pane) noexcept;
    [[maybe_unused]] Pane GetActivePane() const noexcept
    {
        return _activePane;
    }
    [[maybe_unused]] Pane GetFocusedPane() const noexcept;
    [[nodiscard]] HWND GetFocusedFolderViewHwnd() const noexcept;
    [[nodiscard]] HWND GetFolderViewHwnd(Pane pane) const noexcept;
    [[nodiscard]] bool IsFocusInNavigationView() const noexcept;
    [[nodiscard]] std::optional<std::filesystem::path> GetActiveTerminalLaunchPath() const;
    [[nodiscard]] bool IsTerminalInputTarget(HWND targetWindow) const noexcept;
    [[nodiscard]] HRESULT RouteTerminalShortcut(
        HWND targetWindow, std::wstring_view commandId, const MSG& message, uint32_t normalizedModifiers, TerminalShortcutRoute& route) noexcept;
    [[nodiscard]] bool ExecuteTerminalHostCommand(std::wstring_view commandId) noexcept;
    [[nodiscard]] bool QueryTerminalHostCommandState(HWND invocationOrigin, std::wstring_view commandId, CommandRuntimeState& state) noexcept;
    void STDMETHODCALLTYPE OnTerminalEvent(const TerminalEvent* event, void* cookie) noexcept override;
    void HandleTerminalSessionExited(const TerminalEvent& event) noexcept;
    [[nodiscard]] bool HandlePanePointerFocus(HWND targetWindow) noexcept;
    [[nodiscard]] bool TryRestoreActivePaneFolderViewFocus() noexcept;
    void RequestRestoreFolderViewFocus(HWND folderView) noexcept;

    enum class PanePaint : uint8_t
    {
        Immediate,
        Deferred
    };

    HRESULT ExecuteInActivePane(const std::filesystem::path& folderPath,
                                std::wstring_view focusItemDisplayName,
                                unsigned int folderViewCommandId,
                                bool activateWindow,
                                std::wstring_view navigateToPaintMetricName          = {},
                                std::chrono::steady_clock::time_point inputStartedAt = {}) noexcept;
    HRESULT ExecuteInPane(Pane pane,
                          const std::filesystem::path& folderPath,
                          std::wstring_view focusItemDisplayName,
                          unsigned int folderViewCommandId,
                          bool activateWindow,
                          std::wstring_view navigateToPaintMetricName          = {},
                          std::chrono::steady_clock::time_point inputStartedAt = {},
                          PanePaint paint                                      = PanePaint::Immediate) noexcept;
    HRESULT ExecuteInPaneLocation(Pane pane,
                                  std::wstring_view pluginId,
                                  std::wstring_view pluginShortId,
                                  std::wstring_view instanceContext,
                                  const std::filesystem::path& folderPath,
                                  std::wstring_view focusItemDisplayName,
                                  unsigned int folderViewCommandId,
                                  bool activateWindow,
                                  PanePaint paint = PanePaint::Immediate) noexcept;
    HRESULT OpenViewerWithPlugin(std::wstring_view pluginId,
                                 const ViewerOpenContext& context,
                                 std::wstring_view openedBy = {},
                                 Pane pane                  = Pane::Left) noexcept;

    void SetFolderPath(Pane pane, const std::filesystem::path& path);
    std::optional<std::filesystem::path> GetCurrentPath(Pane pane) const;
    std::optional<std::filesystem::path> GetCurrentPluginPath(Pane pane) const;
    [[nodiscard]] std::optional<std::filesystem::path> GetFocusedItemPath(Pane pane) const;
    [[nodiscard]] std::vector<std::filesystem::path> GetSelectedOrFocusedPaths(Pane pane) const;
    std::vector<std::filesystem::path> GetFolderHistory(Pane pane) const;
    void SetFolderHistory(Pane pane, const std::vector<std::filesystem::path>& history);

    void SetDisplayMode(Pane pane, FolderView::DisplayMode mode);
    FolderView::DisplayMode GetDisplayMode(Pane pane) const noexcept;

    void SetSort(Pane pane, FolderView::SortBy sortBy, FolderView::SortDirection direction);
    void CycleSortBy(Pane pane, FolderView::SortBy sortBy);
    FolderView::SortBy GetSortBy(Pane pane) const noexcept;
    FolderView::SortDirection GetSortDirection(Pane pane) const noexcept;

    void SetStatusBarVisible(Pane pane, bool visible);
    bool GetStatusBarVisible(Pane pane) const noexcept;
    void SetFileExtensionsVisible(Pane pane, bool visible);
    bool GetFileExtensionsVisible(Pane pane) const noexcept;
    void SetThumbnailsVisible(Pane pane, bool visible);
    bool GetThumbnailsVisible(Pane pane) const noexcept;
    void SetThumbnailSizeDip(Pane pane, uint32_t sizeDip);
    uint32_t GetThumbnailSizeDip(Pane pane) const noexcept;
    void SetNavigationBarVisible(Pane pane, bool visible);
    bool GetNavigationBarVisible(Pane pane) const noexcept;
    void SetFilterBarVisible(Pane pane, bool visible);
    bool GetFilterBarVisible(Pane pane) const noexcept;
    void SetNameFilterState(Pane pane, const FolderView::NameFilterState& state, bool refresh = true);
    void TogglePreviewPane(Pane sourcePane);
    [[nodiscard]] bool IsPreviewPaneOpenForSource(Pane sourcePane) const noexcept;

    void SetShowHiddenFiles(bool show);
    [[nodiscard]] bool GetShowHiddenFiles() const noexcept;
    void SetShowSystemFiles(bool show);
    [[nodiscard]] bool GetShowSystemFiles() const noexcept;

    void CommandRename(Pane pane);
    [[nodiscard]] bool CanScheduleRename(Pane pane) const noexcept;
    // `rootOverride` roots a folder-scope launch; `initialPathsOverride` seeds explicit targets when
    // no root override is given (empty = use the pane's current selection or focused item).
    void CommandBatchRename(Pane pane,
                            std::optional<std::filesystem::path> rootOverride       = std::nullopt,
                            std::vector<std::filesystem::path> initialPathsOverride = {});
    void CommandView(Pane pane);
    void CommandAlternateView(Pane pane);
    void CommandViewWith(Pane pane, std::wstring_view actionId);
    void CommandEdit(Pane pane);
    void CommandAlternateEdit(Pane pane);
    void CommandEditWith(Pane pane, std::wstring_view actionId);
    void CommandEditNew(Pane pane);
    struct UserMenuItem final
    {
        std::wstring id;
        std::wstring displayName;
        bool enabled           = false;
        HRESULT availabilityHr = S_OK;
    };
    [[nodiscard]] std::vector<UserMenuItem> CollectUserMenuItems(Pane pane) const;
    void CommandUserMenu(Pane pane, std::wstring_view actionId);
    void CommandNewFromShellTemplate(Pane pane, std::wstring_view templateId);
    void CommandContextMenuCurrentDirectory(Pane pane);
    void CommandOpenSecurity(Pane pane);
    void CommandGoToShortcutOrLinkTarget(Pane pane);

    enum class AttributeChangeState : uint8_t
    {
        LeaveUnchanged,
        Set,
        Clear,
    };

    struct ChangeAttributesOptions final
    {
        struct TimestampOption final
        {
            bool enabled  = false;
            int64_t value = 0;
        };

        AttributeChangeState readOnly = AttributeChangeState::LeaveUnchanged;
        AttributeChangeState hidden   = AttributeChangeState::LeaveUnchanged;
        AttributeChangeState system   = AttributeChangeState::LeaveUnchanged;
        AttributeChangeState archive  = AttributeChangeState::LeaveUnchanged;
        TimestampOption modifiedTime;
        TimestampOption createdTime;
        TimestampOption accessedTime;
        bool includeSubdirectories      = false;
        bool removeAlternateDataStreams = false;
    };

    struct ChangeAttributesReport final
    {
        uint64_t itemsProcessed    = 0u;
        uint64_t attributesChanged = 0u;
        uint64_t timesChanged      = 0u;
        uint64_t streamsRemoved    = 0u;
        std::filesystem::path firstReadOnlyRestoreFailure;
        uint64_t failures       = 0u;
        HRESULT firstFailure    = S_OK;
        uint64_t progressTaskId = 0u;
        std::wstring summary;
    };

    void CommandChangeAttributes(Pane pane);
    void CommandViewSpace(Pane pane);
    void CommandDelete(Pane pane);
    void CommandPermanentDelete(Pane pane);

    enum class ResolvedFileOperationItemKind : uint8_t
    {
        Normal,
        DirectoryShell,
    };

    struct ResolvedFileOperationItem
    {
        std::filesystem::path sourcePath;
        std::filesystem::path destinationPath;
        FileSystemFlags flags              = FILESYSTEM_FLAG_NONE;
        ResolvedFileOperationItemKind kind = ResolvedFileOperationItemKind::Normal;
    };

    HRESULT StartFileOperationForResolvedPaths(std::wstring_view sourcePluginId,
                                               std::wstring_view sourceInstanceContext,
                                               FileSystemOperation operation,
                                               std::vector<std::filesystem::path> sourcePaths,
                                               FileSystemFlags flags,
                                               bool requireConfirmation,
                                               uint64_t* taskIdOut = nullptr) noexcept;
    HRESULT ExecuteViewerAction(const HostViewerActionRequest& request, uint64_t* taskId) noexcept;
    HRESULT StartFileOperationForResolvedItemsToOtherPane(std::wstring_view sourcePluginId,
                                                          std::wstring_view sourceInstanceContext,
                                                          FileSystemOperation operation,
                                                          std::vector<ResolvedFileOperationItem> items,
                                                          std::optional<std::filesystem::path>* outDestinationFolder = nullptr,
                                                          uint64_t* taskIdOut                                        = nullptr,
                                                          std::wstring confirmationMessage                           = {}) noexcept;
    HRESULT StartFileOperationForResolvedPathsToOtherPane(std::wstring_view sourcePluginId,
                                                          std::wstring_view sourceInstanceContext,
                                                          FileSystemOperation operation,
                                                          std::vector<std::filesystem::path> sourcePaths,
                                                          FileSystemFlags flags,
                                                          std::optional<std::filesystem::path>* outDestinationFolder = nullptr,
                                                          uint64_t* taskIdOut                                        = nullptr) noexcept;
    HRESULT StartFileOperationForResolvedPathsToDestination(std::wstring_view sourcePluginId,
                                                            std::wstring_view sourceInstanceContext,
                                                            FileSystemOperation operation,
                                                            std::vector<std::filesystem::path> sourcePaths,
                                                            std::filesystem::path destinationFolder,
                                                            FileSystemFlags flags,
                                                            uint64_t* taskIdOut = nullptr) noexcept;
    [[nodiscard]] std::optional<std::filesystem::path> GetOtherPaneDestinationForResolvedPaths(
        std::wstring_view sourcePluginId, std::wstring_view sourceInstanceContext, const std::vector<std::filesystem::path>& sourcePaths) const noexcept;
    [[nodiscard]] bool TryLaunchResolvedFileAction(std::wstring_view sourcePluginId,
                                                   std::wstring_view sourceInstanceContext,
                                                   const std::filesystem::path& focusedPath,
                                                   std::vector<std::filesystem::path> selectedPaths,
                                                   std::vector<std::filesystem::path> displayedFilePaths,
                                                   unsigned int commandId,
                                                   HWND ownerWindow) noexcept;
    // anchorPane: the pane the request came from, when known (its guard prompt covers that pane, I35 R8.10).
    [[nodiscard]] HRESULT ConfirmExternalArtifactTouchForProvider(IFileSystem* fileSystem,
                                                                  std::wstring_view pluginId,
                                                                  std::wstring_view instanceContext,
                                                                  std::span<const std::filesystem::path> providerPaths,
                                                                  FileOperationArtifacts::TouchGuardReceipt* receiptOut = nullptr,
                                                                  std::optional<Pane> anchorPane                        = std::nullopt) noexcept;
    void CommandCopyToOtherPane(Pane sourcePane, bool withOptions = false);
    void CommandMoveToOtherPane(Pane sourcePane, bool withOptions = false);
    void CommandShowFileOperations();
    void CommandToggleFileOperationsIssuesPane();
    bool IsFileOperationsIssuesPaneVisible() noexcept;
    void CommandCreateDirectory(Pane pane);
    void CommandChangeDirectory(Pane pane);
    [[nodiscard]] bool TryHandleNavigationEditClipboardCommand(UINT commandId) noexcept;
    void CommandFocusAddressBar(Pane pane);
    void CommandOpenDriveMenu(Pane pane);
    void CommandShowFolderHistory(Pane pane);
    void CommandQuickSearch(Pane pane);
    void CommandBringCurrentDirToCommandLine(Pane pane);
    void CommandBringFilenameToCommandLine(Pane pane);
    void CommandInsertFocusedPathInTerminal(Pane pane, bool fullPath);
    void CommandMakeFileList(Pane pane);
    void CommandPack(Pane pane);
    void CommandUnpack(Pane pane);
    void CommandListOpenedFiles(Pane pane);
    // I35 R7.5: Clean Up Leftovers of Interrupted Operations (FolderWindow.LeftoverCleanup.cpp).
    void CommandCleanUpLeftovers(Pane pane);
    void CommandSharedDirectories(Pane pane);
    void CommandFilter(Pane pane);
    void CommandGoRootDirectory(Pane pane);
    void CommandSetPathFromOtherPane(Pane pane);
    void CommandHistoryBack(Pane pane);
    void CommandHistoryForward(Pane pane);
    void ResyncNavigationShellFromFolderView(Pane pane) noexcept;
    [[nodiscard]] bool CanHistoryBack(Pane pane) const noexcept;
    [[nodiscard]] bool CanHistoryForward(Pane pane) const noexcept;
    void CommandRefresh(Pane pane);

    enum class ShellNewTemplateKind : uint8_t
    {
        NullFile,
        Data,
        FileName,
    };

    struct ShellNewTemplateDefinition final
    {
        std::wstring id;
        std::wstring displayName;
        std::wstring extension;
        std::wstring defaultFileName;
        ShellNewTemplateKind kind = ShellNewTemplateKind::NullFile;
        std::vector<std::byte> data;
        std::filesystem::path templateFilePath;
    };

    struct ShellNewTemplateMenuItem final
    {
        std::wstring id;
        std::wstring displayName;
    };

    [[nodiscard]] std::vector<ShellNewTemplateMenuItem> CollectShellNewTemplateMenuItems(Pane pane) const;
    void CommandSelectionSelectDialog(Pane pane);
    void CommandSelectionUnselectDialog(Pane pane);
    void CommandSelectionInvert(Pane pane);
    void CommandSelectionSave(Pane pane);
    void CommandSelectionRestore(Pane pane);
    void CommandSelectionSelectSameName(Pane pane);
    void CommandSelectionUnselectSameName(Pane pane);
    void CommandSelectionSelectSameExtension(Pane pane);
    void CommandSelectionUnselectSameExtension(Pane pane);
    void CommandSelectionHideSelectedNames(Pane pane);
    void CommandSelectionHideUnselectedNames(Pane pane);
    void CommandSelectionShowHiddenNames(Pane pane);
    [[nodiscard]] bool CanShowHiddenNames(Pane pane) const noexcept;
    void CommandSelectionGoToPreviousSelectedName(Pane pane);
    void CommandSelectionGoToNextSelectedName(Pane pane);
    void CommandChangeCase(Pane pane);
    void CommandOpenCommandShell(Pane pane);
    void CommandCopyPathAndNameAsText(Pane pane);
    void CommandCopyNameAsText(Pane pane);
    void CommandCopyPathAsText(Pane pane);
    void CommandCopyUncPathAndNameAsText(Pane pane);
    void PrepareForNetworkDriveDisconnect(Pane pane);
    void SwapPanes();

    // Asks for the "Cancel all and exit" consent only while a task can still be canceled. A close
    // attempt while an accepted exit is pending never prompts again: it brings the File Operations
    // popup forward and keeps the pending exit. On the application FolderWindow the consent covers
    // its own engine and the engine of every linked secondary FolderWindow (Compare Directories); on
    // a secondary FolderWindow it covers only that window's engine and asks to close the window.
    bool ConfirmCancelAllFileOperations(HWND ownerWindow) noexcept;
    // The non-prompt half of the exit path: cancels every File Operations task the close covers and
    // reports whether the caller may close now. false means the close is deferred until every
    // covered engine has reaped its tasks, when WM_CLOSE is posted to closeTarget.
    bool CancelAllFileOperationsThenClose(HWND closeTarget) noexcept;
    // An admission refused because an accepted exit is pending returns this HRESULT.
    static constexpr HRESULT kFileOperationRefusedForPendingExit = HRESULT_FROM_WIN32(ERROR_SHUTDOWN_IS_SCHEDULED);
    // An admission refused by a prompt that already told the user it was not started (the
    // operation-artifact touch guard's blocked warning) returns this HRESULT; no pane alert follows.
    static constexpr HRESULT kFileOperationRefusedAlreadyReported = HRESULT_FROM_WIN32(ERROR_REQUEST_REFUSED);
    // True from an accepted "Cancel all and exit" until the resumed close's WM_CLOSE has been handled.
    // While it is pending every new file-operation admission is refused before any prompt or mutation. A
    // secondary FolderWindow (Compare Directories) also reports the application window's pending exit,
    // besides its own accepted window close.
    [[nodiscard]] bool IsFileOperationsExitPending() const noexcept;
    // While the exit is pending, names what holds back new work for a diagnostic: "this window's
    // accepted close" when only a secondary window's own close is pending, else "the application exit".
    [[nodiscard]] std::wstring_view FileOperationsExitPendingReason() const noexcept;
    // Links a secondary FolderWindow to the application FolderWindow whose accepted exit it must
    // honor, and adds its engine to the ones that application exit counts, cancels and waits for;
    // nullptr unlinks it (Destroy does too). The application FolderWindow must outlive the link.
    void SetApplicationExitFolderWindow(FolderWindow* applicationFolderWindow) noexcept;
    // While the exit is pending, shows in the pane why the operation was not started and returns
    // true; otherwise returns false and shows nothing.
    bool RefuseFileOperationForPendingExit(Pane pane, FileSystemOperation operation) noexcept;
    void CloseAllViewers() noexcept;

    using ShowSortMenuCallback = std::function<void(Pane pane, POINT screenPoint)>;
    void SetShowSortMenuCallback(ShowSortMenuCallback callback);

    float GetSplitRatio() const noexcept
    {
        return _splitRatio;
    }
    void SetSplitRatio(float ratio);
    void BeginViewWidthAdjust() noexcept;
    void CommitViewWidthAdjust() noexcept;
    void CancelViewWidthAdjust() noexcept;
    [[nodiscard]] bool IsViewWidthAdjustActive() const noexcept
    {
        return _viewWidthAdjustActive;
    }
    [[nodiscard]] bool HandleViewWidthAdjustKey(uint32_t vk) noexcept;

#ifdef ENABLE_TESTS
    [[nodiscard]] bool DebugIsViewWidthAdjustActive() const noexcept
    {
        return _viewWidthAdjustActive;
    }
#endif
    void ToggleZoomPanel(Pane pane);
    [[nodiscard]] std::optional<Pane> GetZoomedPane() const noexcept
    {
        return _zoomedPane;
    }
    [[nodiscard]] std::optional<float> GetZoomRestoreSplitRatio() const noexcept
    {
        return _zoomRestoreSplitRatio;
    }
    void SetZoomState(std::optional<Pane> zoomedPane, std::optional<float> restoreSplitRatio);

    void SetSettings(Common::Settings::Settings* settings) noexcept;
    void ApplyFileOperationSettings() noexcept;
    void SetShortcutManager(const ShortcutManager* shortcuts) noexcept;
    void SetFunctionBarModifiers(uint32_t modifiers) noexcept;
    void SetFunctionBarPressedKey(std::optional<uint32_t> vk) noexcept;
    void SetFunctionBarVisible(bool visible) noexcept;
    [[nodiscard]] bool GetFunctionBarVisible() const noexcept
    {
        return _functionBarVisible;
    }

    // Extension points (used by scoped folder windows like Compare).
    using PanePathChangedCallback = std::function<void(Pane pane, const std::optional<std::filesystem::path>& pluginPath)>;
    void SetPanePathChangedCallback(PanePathChangedCallback callback);
    void SetPaneEnumerationCompletedCallback(Pane pane, FolderView::EnumerationCompletedCallback callback);
#ifdef ENABLE_TESTS
    // Self-test interposer: runs before a pending conflict inspection's settlement listener.
    void SetPaneEnumerationSettledCallback(Pane pane, FolderView::EnumerationSettledCallback callback);
    // Drives the navigation view's "path cleared" notification for the pane.
    void DebugClearPanePathForSelfTest(Pane pane)
    {
        OnNavigationPathChanged(pane, std::nullopt);
    }
#endif
    void SetPaneDetailsTextProvider(Pane pane, FolderView::DetailsTextProvider provider);
    void SetPaneMetadataTextProvider(Pane pane, FolderView::MetadataTextProvider provider);
    void SetPaneEmptyStateMessage(Pane pane, std::wstring message);
    void SetPaneBackgroundWatermark(Pane pane, std::wstring message, bool animated);
    void RefreshPaneDetailsText(Pane pane);
    void SetPaneSelectionByDisplayNamePredicate(Pane pane,
                                                const std::function<bool(std::wstring_view)>& shouldSelect,
                                                bool clearExistingSelection = true) noexcept;
    void ClearPaneSelectionByDisplayNamePredicate(Pane pane, const std::function<bool(std::wstring_view)>& shouldUnselect) noexcept;

    [[nodiscard]] bool HasSavedSelection() const noexcept;

    struct FileOperationItemOutcome
    {
        size_t sourceIndex                                          = 0;
        FileOperations::PublicationState publication                = FileOperations::PublicationState::NotAttempted;
        FileOperations::VerificationState verification              = FileOperations::VerificationState::NotRequested;
        FileOperations::SourceDisposition sourceDisposition         = FileOperations::SourceDisposition::Retained;
        FileOperations::ItemCompletion completion                   = FileOperations::ItemCompletion::Failed;
        FileOperations::OwnedStageDisposition ownedStageDisposition = FileOperations::OwnedStageDisposition::NotApplicable;
        HRESULT status                                              = E_PENDING;
        std::filesystem::path finalSourcePath;
        std::filesystem::path finalDestinationPath;
    };

    struct FileOperationCompletedEvent
    {
        uint64_t taskId               = 0;
        FileSystemOperation operation = static_cast<FileSystemOperation>(0);
        Pane sourcePane               = Pane::Left;
        std::optional<Pane> destinationPane;
        std::vector<std::filesystem::path> sourcePaths;
        std::vector<std::filesystem::path> destinationPaths;
        // Sparse, per-source terminal results reported by the provider. Missing indices are
        // uncertain and consumers must preserve any source-derived UI state for them.
        std::vector<FileOperationItemOutcome> itemOutcomes;
        std::optional<std::filesystem::path> destinationFolder;
        HRESULT hr = S_OK;

        [[nodiscard]] const FileOperationItemOutcome* OutcomeForSource(size_t sourceIndex) const noexcept
        {
            if (sourceIndex >= _outcomePositions.size())
                return nullptr;
            const size_t position = _outcomePositions[sourceIndex];
            return position == 0u ? nullptr : &itemOutcomes[position - 1u];
        }

    private:
        friend class FolderWindow;
        std::vector<size_t> _outcomePositions; // One-based positions in itemOutcomes; zero means no terminal result.
    };
    using FileOperationCompletedCallback = std::function<void(const FileOperationCompletedEvent& e)>;
    // Multicast: several windows (Compare Directories, Find Files) observe completions
    // independently. Returns a token for RemoveFileOperationCompletedCallback.
    [[nodiscard]] uint64_t AddFileOperationCompletedCallback(FileOperationCompletedCallback callback, std::weak_ptr<void> lifetimeGuard = {});
    void RemoveFileOperationCompletedCallback(uint64_t token) noexcept;

    struct InformationalTaskUpdate final
    {
        static constexpr size_t kMaxContentInFlightFiles = 8u;

        enum class Kind : uint8_t
        {
            CompareDirectories,
            ChangeCase,
            ChangeAttributes,
            MakeFileList,
        };

        Kind kind       = Kind::CompareDirectories;
        uint64_t taskId = 0;
        std::wstring title;

        // Compare Directories payload (Kind::CompareDirectories)
        std::filesystem::path leftRoot;
        std::filesystem::path rightRoot;

        bool scanActive = false;
        std::filesystem::path scanCurrentRelative;
        uint64_t scanFolderCount         = 0;
        uint64_t scanEntryCount          = 0;
        uint64_t scanCandidateFileCount  = 0;
        uint64_t scanCandidateTotalBytes = 0;
        std::optional<uint64_t> scanElapsedSeconds;

        bool contentActive = false;
        std::filesystem::path contentCurrentRelative;
        uint64_t contentCurrentTotalBytes     = 0;
        uint64_t contentCurrentCompletedBytes = 0;
        uint64_t contentTotalBytes            = 0;
        uint64_t contentCompletedBytes        = 0;
        uint64_t contentPendingCount          = 0;
        uint64_t contentCompletedCount        = 0;
        std::optional<uint64_t> contentEtaSeconds;

        struct ContentInFlightFile final
        {
            std::filesystem::path relativePath;
            uint64_t totalBytes      = 0;
            uint64_t completedBytes  = 0;
            ULONGLONG lastUpdateTick = 0;
        };

        std::array<ContentInFlightFile, kMaxContentInFlightFiles> contentInFlight{};
        size_t contentInFlightCount = 0;

        // Change Case payload (Kind::ChangeCase)
        bool changeCaseEnumerating = false;
        bool changeCaseRenaming    = false;
        std::filesystem::path changeCaseCurrentPath;
        uint64_t changeCaseScannedFolders   = 0;
        uint64_t changeCaseScannedEntries   = 0;
        uint64_t changeCasePlannedRenames   = 0;
        uint64_t changeCaseCompletedRenames = 0;

        // Change Attributes payload (Kind::ChangeAttributes)
        std::shared_ptr<std::stop_source> changeAttributesStop;
        bool changeAttributesEnumerating = false;
        bool changeAttributesApplying    = false;
        std::filesystem::path changeAttributesCurrentPath;
        uint64_t changeAttributesScannedFolders = 0;
        uint64_t changeAttributesScannedEntries = 0;
        uint64_t changeAttributesPlannedItems   = 0;
        uint64_t changeAttributesCompletedItems = 0;

        // Make File List payload (Kind::MakeFileList)
        bool makeFileListCollecting = false;
        bool makeFileListRendering  = false;
        bool makeFileListWriting    = false;
        std::filesystem::path makeFileListCurrentPath;
        uint64_t makeFileListScannedFolders  = 0;
        uint64_t makeFileListScannedEntries  = 0;
        uint64_t makeFileListTotalEntries    = 0;
        uint64_t makeFileListRenderedEntries = 0;

        bool finished    = false;
        HRESULT resultHr = S_OK;
        std::wstring doneSummary;
    };

    // Background progress cards. A task may publish a stop source for its own Cancel button.
    [[nodiscard]] uint64_t CreateOrUpdateInformationalTask(const InformationalTaskUpdate& update) noexcept;
    void DismissInformationalTask(uint64_t taskId) noexcept;

    // DPI handling
    void OnDpiChanged(float newDpi);

    void ApplyTheme(const AppTheme& theme);
    [[maybe_unused]] const AppTheme& GetTheme() const noexcept
    {
        return _theme;
    }

    HRESULT ReloadFileSystemPlugins() noexcept;
    void ReleaseFileSystemPluginsForRefresh() noexcept;
    HRESULT SetFileSystemPluginForPane(Pane pane, std::wstring_view pluginId) noexcept;
    HRESULT SetFileSystemInstanceForPane(
        Pane pane, wil::com_ptr<IFileSystem> fileSystem, std::wstring pluginId, std::wstring pluginShortId, std::wstring instanceContext) noexcept;
    [[maybe_unused]] std::wstring_view GetFileSystemPluginId(Pane pane) const noexcept;
    [[maybe_unused]] std::wstring_view GetFileSystemPluginShortId(Pane pane) const noexcept;
    [[maybe_unused]] std::wstring_view GetFileSystemInstanceContext(Pane pane) const noexcept;
    [[nodiscard]] wil::com_ptr<IFileSystem> GetFileSystem(Pane pane) const noexcept;

    void DebugShowOverlaySample(Pane pane, FolderView::OverlaySeverity severity);
    void DebugShowOverlaySampleNonModal(Pane pane, FolderView::OverlaySeverity severity);
    void DebugShowOverlaySampleBusyWithCancel(Pane pane);
    void DebugShowOverlaySampleCanceled(Pane pane);
    void DebugHideOverlaySample(Pane pane);

    struct FileOperationState;

#ifdef ENABLE_TESTS
    struct FolderWindowPaneStatusBarDebugSnapshot
    {
        bool visible                      = false;
        bool usesNativeStatusBarClass     = false;
        bool usesDirectWriteTextRendering = false;
        bool hasNativeFont                = false;
        bool activePane                   = false;
        bool selectionTextDimmed          = false;
        float textSizeDip                 = 0.0f;
        std::wstring className;
        std::wstring selectionText;
        std::wstring securityText;
        std::wstring sortText;
        // I35 R8.9: the pending-decision segment, its painted part width and the window text UI
        // Automation names the status bar with.
        std::wstring decisionText;
        int decisionPartWidthPx = 0;
        std::wstring windowText;
    };

    struct FolderWindowFunctionBarDebugSnapshot
    {
        bool visible                    = false;
        bool windowVisible              = false;
        bool usesDirectWriteTextMetrics = false;
        RECT rect{};
    };

    struct FolderWindowSplitterDebugSnapshot
    {
        RECT splitterRect{};
        RECT leftArrowRect{};
        RECT rightArrowRect{};
        Pane leftArrowTargetPane  = Pane::Left;
        Pane rightArrowTargetPane = Pane::Right;
        wchar_t leftArrowGlyph    = L'<';
        wchar_t rightArrowGlyph   = L'>';
        COLORREF arrowColor       = 0;
        COLORREF gripColor        = 0;
        int arrowChevronSizePx    = 0;
        int gripDotSizePx         = 0;
        std::optional<Pane> hoveredArrowPane;
        bool leftArrowCursorHand  = false;
        bool rightArrowCursorHand = false;
    };

    struct PaneViewOptionsDebugSnapshot
    {
        bool fileExtensionsVisible                  = true;
        bool navigationBarVisible                   = true;
        bool navigationViewWindowVisible            = false;
        bool filterBarVisible                       = false;
        bool filterBarWindowVisible                 = false;
        bool filterBarUsesDxUiHost                  = false;
        bool filterBarLabelVisible                  = false;
        bool filterBarComboVisible                  = false;
        bool filterBarToggleVisible                 = false;
        bool filterBarToggleChecked                 = false;
        bool filterEnabled                          = false;
        bool thumbnailsVisible                      = false;
        float thumbnailTargetDip                    = 16.0f;
        uint64_t thumbnailQueuedCount               = 0;
        uint64_t thumbnailCompletedCount            = 0;
        uint64_t thumbnailFallbackCount             = 0;
        uint64_t thumbnailStaleDropCount            = 0;
        uint64_t thumbnailPendingCount              = 0;
        uint64_t thumbnailCacheHitCount             = 0;
        uint64_t thumbnailShellSuccessCount         = 0;
        uint64_t thumbnailShellCacheHitCount        = 0;
        uint64_t thumbnailShellCacheMissCount       = 0;
        uint64_t thumbnailShellProviderAllowedCount = 0;
        uint64_t thumbnailShellProviderTimeoutCount = 0;
        uint64_t thumbnailWicSuccessCount           = 0;
        uint64_t thumbnailWicFactoryCreateCount     = 0;
        uint64_t thumbnailDecodeFailureCount        = 0;
        uint64_t thumbnailVisibleApplyCount         = 0;
        uint64_t thumbnailVisibleItemCount          = 0;
        uint64_t thumbnailVisibleThumbnailCount     = 0;
        uint64_t thumbnailTotalThumbnailCount       = 0;
        uint64_t thumbnailCacheBytes                = 0;
        uint64_t thumbnailCacheEvictedCount         = 0;
        uint64_t thumbnailCancelCount               = 0;
        bool thumbnailLastDrawSawThumbnail          = false;
        uint32_t thumbnailLastDrawSourceWidthPx     = 0;
        uint32_t thumbnailLastDrawSourceHeightPx    = 0;
        D2D1_RECT_F thumbnailLastDrawSlotRectDip    = D2D1::RectF();
        D2D1_RECT_F thumbnailLastDrawRectDip        = D2D1::RectF();
        bool iconLastDrawSawIcon                    = false;
        uint32_t iconLastDrawSourceWidthPx          = 0;
        uint32_t iconLastDrawSourceHeightPx         = 0;
        D2D1_RECT_F iconLastDrawSlotRectDip         = D2D1::RectF();
        D2D1_RECT_F iconLastDrawRectDip             = D2D1::RectF();
        std::wstring filterText;
        std::wstring filterBarText;
        std::wstring filterBarFieldText;
        size_t filterBarHistoryItemCount = 0u;
        std::vector<std::wstring> filterBarHistoryItems;
        std::wstring focusedItemRealDisplayName;
        std::wstring focusedItemVisualDisplayName;
    };

    struct PreviewPaneDebugSnapshot
    {
        bool active                                    = false;
        Pane sourcePane                                = Pane::Left;
        Pane hostPane                                  = Pane::Right;
        bool tabsVisible                               = false;
        bool tabsUseDxUiHost                           = false;
        bool previewTabsHasHeaderDivider               = false;
        bool previewTabSelected                        = false;
        bool folderTabSelected                         = true;
        bool previewContentVisible                     = false;
        bool previewContentUsesDxUiHost                = false;
        bool previewUsesEmbeddedViewer                 = false;
        bool previewPropertiesCardMode                 = false;
        bool previewPropertiesUsesScrollPanel          = false;
        bool previewPropertiesCanScroll                = false;
        bool previewPropertiesUsesRainbow              = false;
        bool folderViewVisible                         = true;
        bool previewCloseButtonVisible                 = false;
        HWND previewTabsHwnd                           = nullptr;
        HWND previewContentHwnd                        = nullptr;
        HWND previewEmbeddedViewerHwnd                 = nullptr;
        uintptr_t previewViewerInstanceId              = 0;
        size_t previewDirectChildCount                 = 0u;
        size_t previewVisibleDirectChildCount          = 0u;
        size_t previewOwnVisibleDirectChildCount       = 0u;
        size_t previewLastOpenCreatedChildCount        = 0u;
        size_t previewLastOpenDetectedChildCount       = 0u;
        size_t previewLastOpenHiddenRejectedChildCount = 0u;
        bool previewLastOpenRejectedChildCardinality   = false;
        bool previewLastReopenRejectedChildSet         = false;
        RECT tabRect{};
        RECT folderTabClientRect{};
        RECT previewTabClientRect{};
        RECT previewCloseClientRect{};
        RECT contentRect{};
        RECT clientRect{};
        RECT functionBarRect{};
        std::filesystem::path previewedPath;
        std::wstring previewText;
        std::wstring previewViewerPluginId;
        std::wstring previewTabsTooltipText;
        std::wstring previewTabsPendingTooltipText;
        uint64_t previewBytes                = 0;
        size_t previewPropertiesSectionCount = 0u;
        size_t previewPropertiesFieldCount   = 0u;
        int previewPropertiesScrollOffsetPx  = 0;
        int previewPropertiesScrollMaxPx     = 0;
        std::wstring sourceFocusedDisplayName;
    };

    struct TerminalPaneDebugSnapshot
    {
        bool open                           = false;
        bool selected                       = false;
        Pane hostPane                       = Pane::Right;
        HWND childHwnd                      = nullptr;
        HWND parentHwnd                     = nullptr;
        TerminalLifecycleState lifecycle    = TerminalLifecycleState::Created;
        TerminalActivityTrust activityTrust = TerminalActivityTrust::Untrusted;
        TerminalFollowState followState     = TerminalFollowState::Disabled;
        TerminalInstanceId instanceId{};
        uint64_t sessionGeneration = 0u;
        uint64_t capabilityFlags   = TerminalCapabilityNone;
        bool exitCodePresent       = false;
        uint32_t exitCode          = 0u;
        bool finalSnapshotComplete = false;
        bool idleAtPrimaryPrompt   = false;
        size_t visibleTabCount     = 0u;
        bool previewTabVisible     = false;
        bool terminalTabVisible    = false;
        std::wstring status;
        TerminalLocationKind sourceLocationKind = TerminalLocationKind::Unsupported;
        std::wstring sourcePluginShortId;
        std::filesystem::path sourcePath;
        uint64_t sourceGeneration = 0u;
    };

    enum class PreviewEmbeddedChildFaultForTest : uint8_t
    {
        None,
        ReportNoNewChild,
        CreateAdditionalNewChild,
        CreateAdditionalNewChildOnReopen,
        ReplaceEmbeddedChildOnReopen,
    };

    struct OpenedFilesDebugRow
    {
        std::filesystem::path path;
        std::wstring file;
        std::wstring source;
        std::wstring openedBy;
        Pane pane      = Pane::Left;
        bool focusable = false;
    };

    struct LeftoverCleanupDebugSnapshot
    {
        struct Row
        {
            std::filesystem::path path;
            bool checked         = false;
            bool mayHoldOriginal = false;
        };
        bool open                    = false;
        bool includeSubfolders       = false;
        bool scanning                = false;
        bool deleteEnabled           = false;
        bool deleteSupported         = false;
        bool folderLimit             = false;
        bool rowLimit                = false;
        bool depthLimit              = false;
        size_t hiddenInUse           = 0u;
        size_t incompleteFolderCount = 0u;
        size_t invalidChildNameCount = 0u;
        HRESULT scanFirstError       = S_OK;
        std::wstring status;
        std::vector<Row> rows;
    };

    struct LeftoverScanDebugResult
    {
        std::vector<std::filesystem::path> rows;
        bool folderLimit             = false;
        bool rowLimit                = false;
        bool depthLimit              = false;
        bool canceled                = false;
        size_t incompleteFolderCount = 0u;
        size_t invalidChildNameCount = 0u;
        HRESULT firstError           = S_OK;
    };

    struct OpenedFilesDebugSnapshot
    {
        bool visible                          = false;
        bool usesDxUiHost                     = false;
        size_t visibleChildWindowCount        = 0u;
        size_t visibleNativeChildControlCount = 0u;
        COLORREF themeWindowBackground        = CLR_INVALID;
        COLORREF themeText                    = CLR_INVALID;
        std::wstring dialogClassName;
        bool emptyStateVisible = false;
        size_t selectedIndex   = static_cast<size_t>(-1);
        std::vector<OpenedFilesDebugRow> rows;
    };

    struct SharedDirectoryDebugRow
    {
        std::wstring name;
        std::wstring localPath;
        std::wstring type;
        std::wstring remark;
        bool openable = false;
    };

    struct SharedDirectoriesDebugSnapshot
    {
        HWND window                           = nullptr; // Non-owning, process-scoped capture target.
        bool visible                          = false;
        bool usesDxUiHost                     = false;
        size_t visibleChildWindowCount        = 0u;
        size_t visibleNativeChildControlCount = 0u;
        COLORREF themeWindowBackground        = CLR_INVALID;
        COLORREF themeText                    = CLR_INVALID;
        std::wstring dialogClassName;
        bool emptyStateVisible = false;
        size_t selectedIndex   = static_cast<size_t>(-1);
        HRESULT lastError      = S_OK;
        std::vector<SharedDirectoryDebugRow> rows;
    };

    struct SharedDirectoriesDebugProviderResult
    {
        HRESULT hr = S_OK;
        std::vector<SharedDirectoryDebugRow> rows;
    };

    struct ArchiveCommandDebugOptions
    {
        std::filesystem::path archivePath;
        std::filesystem::path destinationPath;
        bool overwrite   = true;
        bool deleteAfter = false;
        std::wstring packerExtension;
    };

    struct ArchiveCommandDebugResult
    {
        std::wstring operation;
        HRESULT hr = S_OK;
        std::filesystem::path archivePath;
        std::filesystem::path destinationPath;
        std::filesystem::path retainedBackupPath;
        bool retainedBackupPublished  = false;
        uint64_t entryCount           = 0u;
        uint64_t bytesProcessed       = 0u;
        uint64_t skippedConflictCount = 0u;
        std::vector<std::wstring> entries;
        bool stageRemovedByHandle = false;
    };

    // Debug/testing hook: access the file-operations state for automation/self-tests.
    // This will initialize file operations if they are not yet created.
    FileOperationState* DebugGetFileOperationState(bool initializeIfMissing = true) noexcept;
    [[nodiscard]] bool DebugWasFileOperationStateRetainedDuringNestedPromptShutdown() const noexcept;
    void DebugSetFileOperationRequestCallbackEnabled(Pane pane, bool enabled) noexcept;

    enum class DebugShellActionKind : uint8_t
    {
        ContextMenuCurrentDirectory,
        OpenSecurity,
    };

    struct DebugShellAction final
    {
        DebugShellActionKind kind = DebugShellActionKind::ContextMenuCurrentDirectory;
        Pane pane                 = Pane::Left;
        std::filesystem::path path;
        std::wstring propertyPage;
    };

    using DebugShellActionCallback = std::function<HRESULT(const DebugShellAction&)>;
    void DebugSetShellActionCallback(DebugShellActionCallback callback);
    void DebugSetNextChangeAttributesOptions(std::optional<ChangeAttributesOptions> options);
    [[nodiscard]] std::optional<ChangeAttributesReport> DebugGetLastChangeAttributesReport() const;

    using DebugShellNewTemplateKind       = ShellNewTemplateKind;
    using DebugShellNewTemplateDefinition = ShellNewTemplateDefinition;

    void DebugSetShellNewTemplatesForTest(std::optional<std::vector<DebugShellNewTemplateDefinition>> templates);
    void DebugSetNextShellNewFileNameForTest(std::optional<std::wstring> fileName);

    [[nodiscard]] size_t DebugGetViewerInstanceCount() const noexcept;
    [[nodiscard]] bool DebugHasViewerPluginId(std::wstring_view viewerPluginId) const noexcept;
    [[nodiscard]] uint64_t DebugGetForceRefreshCount(Pane pane) const noexcept;
    [[nodiscard]] bool DebugGetPaneStatusBarSnapshot(Pane pane, FolderWindowPaneStatusBarDebugSnapshot& out) const noexcept;
    [[nodiscard]] bool DebugClickPaneStatusBarSort(Pane pane) noexcept;
    // Posts a click on the pending-decision segment; false when the segment is not shown.
    [[nodiscard]] bool DebugClickPaneStatusBarDecision(Pane pane) noexcept;
    [[nodiscard]] bool DebugGetFunctionBarSnapshot(FolderWindowFunctionBarDebugSnapshot& out) const noexcept;
    [[nodiscard]] bool DebugGetSplitterSnapshot(FolderWindowSplitterDebugSnapshot& out) const noexcept;
    [[nodiscard]] bool DebugHoverSplitterArrow(Pane pane) noexcept;
    [[nodiscard]] bool DebugClickSplitterArrow(Pane pane) noexcept;
    [[nodiscard]] bool DebugGetPaneViewOptionsSnapshot(Pane pane, PaneViewOptionsDebugSnapshot& out) const;
    void DebugSetThumbnailProviderMode(Pane pane, FolderView::DebugThumbnailProviderMode mode) noexcept;
    [[nodiscard]] bool DebugSeedThumbnailPendingAndPostThumbnailBitmapMessagesForTest(
        Pane pane, uint64_t pendingCount, uint64_t staleBatchMessageCount, uint64_t staleGenerationMessageCount, uint64_t unaccountedCurrentMessageCount);
    [[nodiscard]] bool DebugGetPreviewPaneSnapshot(PreviewPaneDebugSnapshot& out) const noexcept;
    [[nodiscard]] bool DebugGetTerminalPaneSnapshot(Pane hostPane, TerminalPaneDebugSnapshot& out) const noexcept;
    // Opens the ordinary host route; documentation callers arm a shell-free plugin instance first.
    [[nodiscard]] HRESULT DebugOpenTerminalPaneForTests(Pane sourcePane, const std::filesystem::path& path) noexcept
    {
        return OpenTerminalPane(sourcePane, path, true);
    }
    [[nodiscard]] HRESULT DebugGetTerminalScreenText(Pane hostPane, std::wstring& text) const noexcept;
    [[nodiscard]] HRESULT DebugSetTerminalConfiguration(Pane hostPane, const char* configurationJsonUtf8) noexcept;
    [[nodiscard]] HRESULT DebugTerminateTerminalRootProcess(Pane hostPane, uint32_t exitCode) noexcept;
    void DebugCloseTerminalPane(Pane hostPane) noexcept;
    [[nodiscard]] bool DebugSetPaneContentTab(Pane hostPane, size_t tabIndex) noexcept;
    [[nodiscard]] size_t DebugGetPaneContentTab(Pane hostPane) const noexcept;
    void DebugSetNextPreviewEmbeddedChildFaultForTest(PreviewEmbeddedChildFaultForTest fault) noexcept;
    [[nodiscard]] bool DebugSetPreviewPaneTab(Pane hostPane, bool previewTab) noexcept;
    [[nodiscard]] bool DebugScrollPreviewPropertiesByWheelDetents(Pane hostPane, int detents) noexcept;
    [[nodiscard]] bool DebugAdvancePreviewTabsTooltipDelayForTest(Pane hostPane) noexcept;
    [[nodiscard]] bool DebugGetOpenedFilesDialogSnapshot(OpenedFilesDebugSnapshot& out) const noexcept;
    [[nodiscard]] bool DebugSelectOpenedFilesDialogRow(size_t rowIndex) noexcept;
    [[nodiscard]] bool DebugInvokeOpenedFilesDialogFocusItem() noexcept;
    void DebugCloseOpenedFilesDialogForTest() noexcept;
    [[nodiscard]] bool DebugGetLeftoverCleanupSnapshot(LeftoverCleanupDebugSnapshot& out) const noexcept;
    [[nodiscard]] bool DebugSetLeftoverCleanupIncludeSubfolders(bool include) noexcept;
    // Runs the listing's subfolder walk on the calling thread with these bounds; `cancelBeforeStart`
    // requests its stop before the first folder. A nonempty `failReadDirectoryForTest` injects one
    // deterministic provider read failure for partial-result coverage.
    [[nodiscard]] static HRESULT DebugScanLeftoversForSelfTest(IFileSystem* fileSystem,
                                                               const std::filesystem::path& folder,
                                                               size_t maxFolders,
                                                               size_t maxRows,
                                                               size_t maxDepth,
                                                               bool cancelBeforeStart,
                                                               LeftoverScanDebugResult& out,
                                                               const std::filesystem::path& failReadDirectoryForTest = {}) noexcept;
    // Starts a real background scan against a held provider read, requests final retirement, and
    // returns without waiting for that read. The caller releases the provider gate and observes reapedEvent.
    [[nodiscard]] static HRESULT DebugRetireLeftoverScanWorkerForSelfTest(IFileSystem* fileSystem,
                                                                          const std::filesystem::path& folder,
                                                                          HWND completionTarget,
                                                                          HANDLE providerEnteredEvent,
                                                                          HANDLE reapedEvent,
                                                                          DWORD& retirementElapsedMs) noexcept;
    // Posts the listing's Delete Selected (true) or Cancel (false), as its buttons do.
    [[nodiscard]] bool DebugAnswerLeftoverCleanup(bool confirm) noexcept;
    // Test runs delete the confirmed leftovers permanently (behind the card) instead of filling the Recycle Bin.
    void DebugSetLeftoverCleanupPermanentForSelfTest(bool permanent) noexcept;
    // The next listing treats its location as one that cannot delete (an MTP device's capabilities).
    void DebugSetLeftoverCleanupDeleteUnsupportedForSelfTest(bool unsupported) noexcept;
    [[nodiscard]] HWND DebugGetLeftoverCleanupWindowForSelfTest() const noexcept;
    // Toggles a listed row's check box as a click on it does.
    [[nodiscard]] bool DebugToggleLeftoverCleanupRow(const std::filesystem::path& path, bool checked) noexcept;
    [[nodiscard]] uint64_t DebugGetLeftoverCleanupLastTaskId() const noexcept;
    void DebugAddOpenedExternalEditorForTest(const std::filesystem::path& path, std::wstring_view openedBy, Pane pane, bool closed) noexcept;
    void DebugClearOpenedExternalEditorsForTest() noexcept;
    [[nodiscard]] bool DebugGetSharedDirectoriesDialogSnapshot(SharedDirectoriesDebugSnapshot& out) const noexcept;
    [[nodiscard]] bool DebugSelectSharedDirectoriesDialogRow(size_t rowIndex) noexcept;
    [[nodiscard]] bool DebugInvokeSharedDirectoriesDialogOpenPath() noexcept;
    void DebugCloseSharedDirectoriesDialogForTest() noexcept;
    void DebugSetSharedDirectoriesProviderResultForTest(SharedDirectoriesDebugProviderResult result) noexcept;
    void DebugClearSharedDirectoriesProviderForTest() noexcept;
    void DebugSetNextArchiveCommandOptionsForTest(ArchiveCommandDebugOptions options) noexcept;
    void DebugClearArchiveCommandOptionsForTest() noexcept;
    [[nodiscard]] std::optional<ArchiveCommandDebugResult> DebugGetLastArchiveCommandResultForTest() const noexcept;

    [[nodiscard]] std::wstring_view DebugGetFocusedItemDisplayName(Pane pane) const noexcept;
    [[nodiscard]] bool DebugHasItemDisplayName(Pane pane, std::wstring_view displayName) const noexcept;
    [[nodiscard]] size_t DebugGetItemCount(Pane pane) const noexcept;
    [[nodiscard]] size_t DebugGetPaneBitmapIconCount(Pane pane) const noexcept;
    [[nodiscard]] bool DebugIsItemSelected(Pane pane, std::wstring_view displayName) const noexcept;
    [[nodiscard]] size_t DebugGetSelectedCount(Pane pane) const noexcept;
    [[nodiscard]] FolderView::SelectionStats DebugGetCachedPaneSelectionStatsForSelfTest(Pane pane) const noexcept;
    [[nodiscard]] FolderView::DebugFocusSelectionStateSnapshot DebugGetFocusSelectionStateSnapshot(Pane pane) const noexcept;
    struct DebugSelectionSizeSnapshot
    {
        uint64_t generation              = 0u;
        uint64_t requestCount            = 0u;
        bool folderBytesPending          = false;
        bool folderBytesValid            = false;
        uint64_t folderBytes             = 0u;
        HRESULT lastCompletionStatus     = E_PENDING;
        bool workerRequestPending        = false;
        uint64_t workerRequestGeneration = 0u;
        std::vector<std::filesystem::path> lastRequestedSelectedPaths;
        std::vector<std::filesystem::path> lastRequestedFolderPaths;
    };
    [[nodiscard]] DebugSelectionSizeSnapshot DebugGetSelectionSizeSnapshot(Pane pane);
    [[nodiscard]] bool DebugPostSelectionSizeCompletionForSelfTest(Pane pane, uint64_t generation, uint64_t folderBytes, HRESULT status) noexcept;
    void DebugRememberPaneFocusedItemForFolder(Pane pane, const std::filesystem::path& folder, std::wstring_view itemDisplayName) noexcept;
    void DebugClearPaneFocusMemoryForSelfTest(Pane pane) noexcept;
    [[nodiscard]] bool DebugRememberPaneFocusMemoryEntryForSelfTest(Pane pane, const std::filesystem::path& folder, std::wstring_view itemDisplayName) noexcept;
    [[nodiscard]] std::wstring DebugLookupPaneFocusMemoryEntryForSelfTest(Pane pane, const std::filesystem::path& folder) noexcept;
    void DebugSetPaneFileSystemContextForSelfTest(Pane pane, std::wstring_view pluginId, std::wstring_view instanceContext) noexcept;
    void DebugSetPaneSuppressOleDragDropForSelfTest(Pane pane, bool suppress) noexcept;
    [[nodiscard]] std::vector<std::filesystem::path> DebugGetPaneCommandTargetPathsForSelfTest(Pane pane) const;
    [[nodiscard]] std::vector<std::filesystem::path> DebugGetPaneLastDragStartPathsForSelfTest(Pane pane) const;
    [[nodiscard]] uint64_t DebugGetPaneDragStartCountForSelfTest(Pane pane) const noexcept;
    void DebugClearPaneSelectionAnchorForSelfTest(Pane pane) noexcept;
    void DebugSendPaneKeyForSelfTest(Pane pane, WPARAM key, bool ctrl, bool shift);
    [[nodiscard]] std::optional<POINT> DebugGetPaneItemCenterClientPointForSelfTest(Pane pane, std::wstring_view displayName) const noexcept;
    [[nodiscard]] std::optional<POINT> DebugGetPaneEmptyBackgroundClientPointForSelfTest(Pane pane) const noexcept;
    [[nodiscard]] uint64_t DebugGetWarmPaneRenderingCallCount(Pane pane) const noexcept;
    [[nodiscard]] FolderView::DebugWarmPerfSnapshot DebugGetWarmPanePerfSnapshot(Pane pane) const noexcept;
    [[nodiscard]] bool DebugWarmPaneRendering(Pane pane) noexcept;
    [[nodiscard]] bool DebugGetPaneColumnLayoutSnapshot(Pane pane, FolderView::DebugColumnLayoutSnapshot& out) const;
    [[nodiscard]] bool DebugIsEmptyFolderStateActive(Pane pane) const noexcept;
    [[nodiscard]] std::wstring_view DebugGetPaneEmptyStateMessage(Pane pane) const noexcept;
    [[nodiscard]] std::wstring_view DebugGetEmptyFolderFunMessage(Pane pane) const noexcept;
    [[nodiscard]] FolderView::DebugEmptyFolderItemMetrics DebugGetEmptyFolderItemMetrics(Pane pane) const noexcept;
    [[nodiscard]] HWND DebugGetNavigationViewHwnd(Pane pane) const noexcept;
    [[nodiscard]] bool DebugGetNavigationViewSnapshot(Pane pane, NavigationViewDebugSnapshot& out) const noexcept;
    void DebugSetNavigationFullPathPopupDestroyProbe(Pane pane, std::function<void()> probe);
    [[nodiscard]] bool DebugFocusNavigationViewRegion(Pane pane, NavigationView::FocusRegion region) noexcept;
    [[nodiscard]] bool DebugPostCurrentNavigationEditSuggestResult(Pane pane);
    [[nodiscard]] bool DebugFocusItemByDisplayName(Pane pane, std::wstring_view displayName) noexcept;
    [[nodiscard]] bool DebugGetIncrementalSearchSnapshot(Pane pane, FolderView::IncrementalSearchDebugSnapshot& out) const noexcept;
    void DebugExitIncrementalSearch(Pane pane) noexcept;
    struct CommandShellLaunchDebugPlan
    {
        std::wstring executable;
        std::wstring parameters;
        std::wstring directory;
        std::wstring workingDirectory;
        bool usesWindowsTerminal = false;
    };
    using CommandShellLaunchCallback = std::function<HRESULT(const CommandShellLaunchDebugPlan& plan)>;
    void DebugSetCommandShellLaunchCallback(CommandShellLaunchCallback callback);
    void DebugSetCommandShellTerminalOverrideForTest(std::optional<std::wstring> executable);
    [[nodiscard]] FolderView::NameFilterState DebugGetNameFilterState(Pane pane) const;
    [[nodiscard]] bool DebugIsNameFilterActive(Pane pane) const noexcept;
    void DebugResetPaneVisibilityState(Pane pane) noexcept;
    [[nodiscard]] FolderView::FilterWatermarkVisualMode DebugGetFilterWatermarkVisualMode(Pane pane) const noexcept;
    [[nodiscard]] bool DebugGetPaneAlertSnapshot(Pane pane, FolderView::AlertOverlayDebugSnapshot& out) const noexcept;
    [[nodiscard]] FolderView::RenderingDebugSnapshot DebugGetPaneRenderingSnapshot(Pane pane) const noexcept;
    void DebugReportPaneRenderingFailureForSelfTest(Pane pane, HRESULT hr) const;
    void DebugAgePaneRenderingFailureForSelfTest(Pane pane, uint64_t ageMs) const noexcept;
    void DebugClearPaneRenderingFailureForSelfTest(Pane pane) const;
    void DebugForcePaneNextRenderFailure(Pane pane, FolderView::DebugRenderFailurePoint point, HRESULT hr) noexcept;
    void DebugForcePaneNavigationRenderFailure(Pane pane, NavigationView::DebugRenderFailurePoint point, HRESULT hr) noexcept;
    [[nodiscard]] bool DebugWarmPaneNavigationRendering(Pane pane) noexcept;
    [[nodiscard]] static bool DebugVerifyPackAncestorBindingMeasurementAndQuotaRefusal(const std::filesystem::path& tempRoot,
                                                                                       IFileSystem* fileSystem,
                                                                                       std::wstring& failure) noexcept;
    [[nodiscard]] bool DebugSetPaneHoveredItemByDisplayName(Pane pane, std::wstring_view displayName) noexcept;
    void DebugResetPaneDrawItemTransientBrushCreateCount(Pane pane) noexcept;
#endif

    void ShowPaneAlertOverlay(Pane pane,
                              FolderView::ErrorOverlayKind kind,
                              FolderView::OverlaySeverity severity,
                              std::wstring title,
                              std::wstring message,
                              HRESULT hr       = S_OK,
                              bool closable    = true,
                              bool blocksInput = true);

    void DismissPaneAlertOverlay(Pane pane);

    struct FileOperationStateDeleter
    {
        void operator()(FileOperationState* state) const noexcept;
    };

private:
    class FileOperationPromptDispatchScope final
    {
    public:
        explicit FileOperationPromptDispatchScope(FolderWindow& owner) noexcept;
        ~FileOperationPromptDispatchScope() noexcept;

        FileOperationPromptDispatchScope(const FileOperationPromptDispatchScope&)            = delete;
        FileOperationPromptDispatchScope& operator=(const FileOperationPromptDispatchScope&) = delete;

    private:
        FolderWindow& _owner;
    };

    enum class CopySelectionTextMode : uint8_t
    {
        PathAndName,
        Name,
        Path,
        UncPathAndName,
    };

    enum class SplitterArrowZone : uint8_t
    {
        None,
        Left,
        Right,
    };

    struct PaneState;

    // Class registration
    static ATOM RegisterWndClass(HINSTANCE instance);
    static constexpr PCWSTR kClassName = L"RedSalamander.FolderWindow";

    // `sourcePluginId`/`sourceInstanceContext` are the originating pane's identity captured when the
    // (modeless) Batch Rename window was opened; panes are matched against that captured identity so
    // the originating pane navigating elsewhere while the window is open does not skew the comparison.
    void RefreshPanesAfterBatchRename(std::wstring_view sourcePluginId,
                                      std::wstring_view sourceInstanceContext,
                                      std::span<const std::filesystem::path> sourcePaths,
                                      std::span<const std::filesystem::path> targetPaths) noexcept;
    [[nodiscard]] bool RevealBatchRenamePathInPane(Pane pane, const std::filesystem::path& path) noexcept;

    // Window procedure
    static LRESULT CALLBACK WndProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);
    LRESULT WndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp);

    // Message handlers
    bool OnCreate(HWND hwnd) noexcept;
    void OnDestroy();
    void OnSize(UINT width, UINT height);
    void OnSetFocus();
    void OnPaint();
    void OnLButtonDown(POINT pt);
    void OnLButtonDblClk(POINT pt);
    void OnLButtonUp();
    void OnMouseMove(POINT pt);
    void OnMouseLeave();
    void OnCaptureChanged();
    LRESULT OnDrawItem(DRAWITEMSTRUCT* dis);
    LRESULT OnNotify(LPARAM data);
    LRESULT OnSetCursor(HWND cursorWindow, UINT hitTest, UINT mouseMsg);
    bool OnSetCursor(POINT pt);
    LRESULT OnDeviceChange(UINT event, LPARAM data) noexcept;
    void OnNetworkConnectivityChanged() noexcept;
    void CopySelectionText(Pane pane, CopySelectionTextMode mode, UINT titleStringId);
    LRESULT OnPaneSelectionSizeComputed(LPARAM lp) noexcept;
    LRESULT OnPaneSelectionSizeProgress(LPARAM lp) noexcept;
    LRESULT OnFileOperationCompleted(WPARAM wp, LPARAM lp) noexcept;
    LRESULT OnFileOperationBatchRenameArtifactPrompt(WPARAM wp, LPARAM lp) noexcept;
    LRESULT OnFileOperationClipboardMoveReady(WPARAM wp, LPARAM lp) noexcept;
    void OnFileOperationPresentationChanged() noexcept;
    void ApplyFileOperationCompletion(uint64_t taskId, HRESULT hr, unsigned long warningCount, unsigned long errorCount, bool partialOutcome = false) noexcept;
    LRESULT OnChangeCaseTaskUpdate(LPARAM lp) noexcept;
    LRESULT OnChangeCaseCompleted(LPARAM lp) noexcept;
    LRESULT OnChangeAttributesTaskUpdate(LPARAM lp) noexcept;
    LRESULT OnChangeAttributesCompleted(LPARAM lp) noexcept;
    LRESULT OnMakeFileListTaskUpdate(LPARAM lp) noexcept;
    LRESULT OnMakeFileListCompleted(LPARAM lp) noexcept;
    void RequestMakeFileListCancellation(Pane pane) noexcept;
    // File operations (internal implementation in FolderWindow.FileOperations.cpp)
    void EnsureFileOperations();
    HRESULT StartFileOperationFromFolderView(Pane pane,
                                             FolderView::FileOperationRequest request,
                                             const FileOperations::ArchiveCleanupReceipt* archiveCleanup = nullptr) noexcept;
    // The pane already shows why an exit-pending request was refused, and a refusal the user was
    // already told about needs no second message, so FolderView receives either as "not started"
    // and does not add a generic failure.
    [[nodiscard]] static HRESULT FolderViewFileOperationRequestResult(HRESULT hr) noexcept
    {
        return hr == kFileOperationRefusedForPendingExit || hr == kFileOperationRefusedAlreadyReported ? S_FALSE : hr;
    }
    HRESULT ShowItemPropertiesFromFolderView(Pane pane, std::filesystem::path path) noexcept;
    void ShutdownFileOperations() noexcept;
    // I35 R8.7/R8.9: a pane's location or view visibility changed (the decision mirror re-evaluates), and
    // the pending-decision segment of both status bars.
    void NotifyFileOperationsPaneChanged() noexcept;
    void SetPaneStatusDecisionText(std::wstring_view text) noexcept;
    // The engines a close of this FolderWindow covers: its own and, on the application FolderWindow,
    // every linked secondary one.
    [[nodiscard]] bool HasActiveFileOperationsForClose() noexcept;
    [[nodiscard]] bool HasCancelableFileOperationsForClose() noexcept;
    // Brings forward the File Operations popup of a covered engine that still has work.
    void ShowFileOperationsPopupForClose() noexcept;
    [[nodiscard]] bool IsSecondaryFileOperationsWindow() const noexcept;
    void ResumeDeferredCloseIfFileOperationsQuiet() noexcept;
    void OnFileOperationsDeferredCloseSettled() noexcept;
    void ApplyFileOperationsTheme() noexcept;

    // Layout
    void CalculateLayout();
    void AdjustChildWindows();
    void UpdatePaneStatusBar(Pane pane);
    void UpdatePaneFilterBar(Pane pane);
    void RefreshFilterBarHistoryItems(Pane pane) noexcept;
    [[nodiscard]] bool ShowFilterBarHistoryMenu(Pane pane) noexcept;
    void OnFilterBarTextChanged(Pane pane, std::wstring_view text) noexcept;
    void OnFilterBarSubmitted(Pane pane) noexcept;
    void OnFilterBarToggled(Pane pane, bool checked) noexcept;
    [[nodiscard]] bool ApplyPaneFilterState(Pane pane, const FolderView::NameFilterState& state, bool addToHistory, bool beepOnInvalid);
    void UpdatePaneFocusStates() noexcept;
    void FocusPaneFolderView(Pane pane) noexcept;
    void FocusPanePreferredTarget(Pane pane) noexcept;
    [[nodiscard]] HWND GetPanePreferredFocusTarget(Pane pane) const noexcept;
    [[nodiscard]] RECT GetSplitterArrowRect(SplitterArrowZone zone) const noexcept;
    [[nodiscard]] Pane GetSplitterArrowTargetPane(SplitterArrowZone zone) const noexcept;
    [[nodiscard]] wchar_t GetSplitterArrowGlyph(SplitterArrowZone zone) const noexcept;
    [[nodiscard]] COLORREF GetSplitterGripColor() const noexcept;
    [[nodiscard]] COLORREF GetSplitterArrowColor() const noexcept;
    [[nodiscard]] int GetSplitterGripDotSizePx() const noexcept;
    [[nodiscard]] int GetSplitterArrowChevronSizePx() const noexcept;
    [[nodiscard]] SplitterArrowZone HitTestSplitterArrow(POINT pt) const noexcept;
    void SetHoveredSplitterArrowZone(SplitterArrowZone zone) noexcept;
    void TrackSplitterMouseLeave() noexcept;
    [[nodiscard]] std::optional<std::filesystem::path> ResolveCommandLineWorkingDirectory(Pane pane) const;
    [[nodiscard]] std::optional<std::filesystem::path> ResolveTerminalCommandWorkingDirectory(Pane pane) const;
    void StartSelectionSizeWorker(Pane pane) noexcept;
    void CancelSelectionSizeComputation(Pane pane) noexcept;
    void RequestSelectionSizeComputation(Pane pane);
    void SelectionSizeWorkerMain(Pane pane, std::stop_token stopToken) noexcept;

    // Path synchronization
    void OnNavigationPathChanged(Pane pane, const std::optional<std::filesystem::path>& path);
    void OnFolderViewPathChanged(Pane pane, const std::optional<std::filesystem::path>& path);
    void RecordNavigationHistory(PaneState& state, const std::filesystem::path& displayPath);
    void TrimNavigationHistory(PaneState& state);
    void OnFolderViewEnumerationCompleted(Pane pane, const std::filesystem::path& folder);
    void InstallFolderViewEnumerationCompletedCallback(Pane pane);
    // The pane's enumeration was canceled without a settlement (path cleared, drive disconnect):
    // end a pending conflict inspection of that pane as Stale instead of leaving it waiting.
    void EndPaneConflictInspection(Pane pane) noexcept;
    void OnFolderViewDirectoryImpact(Pane pane, const DirectoryInfoCache::DirectoryImpact& impact) noexcept;
    void OnFolderViewNavigateUpFromRoot(Pane pane) noexcept;
    [[nodiscard]] std::optional<Pane> ResolveSourcePaneForResolvedPaths(std::wstring_view sourcePluginId,
                                                                        std::wstring_view sourceInstanceContext,
                                                                        const std::vector<std::filesystem::path>& sourcePaths) const noexcept;
    HRESULT EnsurePaneFileSystem(Pane pane, std::wstring_view pluginId) noexcept;
    Pane GetPaneFromChild(HWND child) const noexcept;
    bool TryOpenFileAsVirtualFileSystem(Pane pane, const std::filesystem::path& path) noexcept;
    [[nodiscard]] HRESULT ConfirmExternalArtifactTouch(Pane pane,
                                                       std::span<const std::filesystem::path> providerPaths,
                                                       FileOperationArtifacts::TouchGuardReceipt* receiptOut = nullptr) noexcept;
    enum class FileActionFailureKind : uint8_t
    {
        LaunchFailed,
    };
    struct FileActionFailure final
    {
        FileActionFailureKind kind = FileActionFailureKind::LaunchFailed;
        bool viewerAction          = true;
        std::wstring actionId;
        std::filesystem::path targetPath;
        HRESULT hr = S_OK;
    };
    void ClearFileActionFailure() noexcept;
    void RecordFileActionLaunchFailure(bool viewerAction, std::wstring_view actionId, const std::filesystem::path& targetPath, HRESULT hr) noexcept;
    [[nodiscard]] std::optional<FileActionFailure> TakeFileActionFailure() noexcept;
    [[nodiscard]] bool ShowRecordedFileActionFailureOverlay(Pane pane) noexcept;
    [[nodiscard]] static Pane OppositePane(Pane pane) noexcept
    {
        return pane == Pane::Left ? Pane::Right : Pane::Left;
    }
    void SetPreviewPaneTab(Pane hostPane, bool previewTab) noexcept;
    void SetPaneContentTab(Pane hostPane, size_t tabIndex) noexcept;
    HRESULT OpenTerminalPane(Pane sourcePane, const std::filesystem::path& workingDirectory, bool documentationSource = false) noexcept;
    void PublishTerminalSourceLocation(Pane sourcePane, const std::optional<std::filesystem::path>& path) noexcept;
    void CloseTerminalPane(Pane hostPane) noexcept;
    void LayoutEmbeddedTerminal(Pane hostPane) noexcept;
    void ClosePreviewPane() noexcept;
    void RequestPreviewPaneRefresh() noexcept;
    void CancelPendingPreviewPaneRefresh() noexcept;
    void OnPreviewPaneRefreshTimer() noexcept;
    void RefreshPreviewPane() noexcept;
    void UpdatePreviewFolderTabTooltip(Pane hostPane) noexcept;
    void UpdatePreviewTabSelection(Pane hostPane) noexcept;
    void ClosePreviewViewer(Pane hostPane) noexcept;
    void ForwardPreviewViewerSettingChange(Pane hostPane, HWND container, WPARAM wp, LPARAM lp) noexcept;
    void LayoutEmbeddedPreviewViewer(Pane hostPane) noexcept;
    bool OpenPreviewFocusedPathWithViewer(Pane sourcePane, Pane hostPane) noexcept;
    void SetPreviewPlaceholder(Pane hostPane, std::wstring text) noexcept;
    void ClearPreviewProperties(Pane hostPane) noexcept;
    [[nodiscard]] bool ShowPreviewPropertiesForPath(Pane sourcePane, Pane hostPane, const std::filesystem::path& path, HRESULT& outHr) noexcept;
    void UpdatePreviewPropertiesTheme(Pane hostPane) noexcept;
    void LayoutPreviewProperties(Pane hostPane) noexcept;
    void UpdateFilterBarLayout(Pane pane) noexcept;
    void UpdatePreviewContentLayout(Pane pane) noexcept;
    LRESULT HandlePaneDxHostMessage(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, bool& handled) noexcept;
    [[nodiscard]] std::wstring BuildPreviewTextForPath(Pane sourcePane, const std::filesystem::path& path, uint64_t& outBytes) noexcept;
    [[nodiscard]] std::wstring BuildPreviewPropertiesTextForPath(Pane sourcePane, const std::filesystem::path& path, HRESULT& outHr) noexcept;
    bool TryViewFileWithViewer(Pane pane, const FolderView::ViewFileRequest& request) noexcept;
    bool TryEditFocusedFileWithEditor(Pane pane, std::wstring_view actionId, bool alternate) noexcept;
    bool TryEditFileWithEditor(Pane pane,
                               const std::filesystem::path& filePath,
                               const std::vector<std::filesystem::path>& selectedPaths,
                               std::wstring_view actionId,
                               bool alternate,
                               HWND ownerWindow = nullptr) noexcept;
    bool TryViewSpaceWithViewer(Pane pane, const std::filesystem::path& folderPath) noexcept;
    enum class OpenedFileSourceKind : uint8_t
    {
        Viewer,
        Editor,
        Preview,
    };
    struct ViewerInstance final
    {
        std::wstring viewerPluginId;
        std::wstring openedBy;
        OpenedFileSourceKind source = OpenedFileSourceKind::Viewer;
        Pane pane                   = Pane::Left;
        wil::com_ptr<IViewer> viewer;
        ViewerOpenContext openContext{.sizeBytes = sizeof(ViewerOpenContext)};
        bool hasInitialConfigurationJson = false;
        std::string initialConfigurationJson;
        wil::com_ptr<IFileSystem> fileSystem;
        std::wstring fileSystemName;
        std::wstring focusedPath;
        std::vector<std::wstring> selectionStorage;
        std::vector<const wchar_t*> selectionPointers;
        std::vector<std::wstring> otherFilesStorage;
        std::vector<const wchar_t*> otherFilePointers;
        HWND embeddedHwnd = nullptr;
    };

    [[nodiscard]] static bool IsOwnedPreviewEmbeddedHwnd(const PaneState& host, const ViewerInstance* instance, HWND hwnd) noexcept;
    [[nodiscard]] static bool TryBindPreviewEmbeddedHwnd(PaneState& host, ViewerInstance& instance, HWND hwnd) noexcept;
    static void HideAndClearPreviewEmbeddedHwnd(PaneState& host, ViewerInstance& instance) noexcept;

    HRESULT OpenViewerWithPluginInternal(std::wstring_view pluginId,
                                         const ViewerOpenContext& context,
                                         std::wstring_view openedBy,
                                         Pane pane,
                                         OpenedFileSourceKind source,
                                         ViewerInstance** outInstance) noexcept;
    void UpdateViewerInstanceContext(
        ViewerInstance& instance, const ViewerOpenContext& context, std::wstring_view openedBy, Pane pane, OpenedFileSourceKind source) noexcept;
    HRESULT ReopenViewerInstance(
        ViewerInstance& instance, const ViewerOpenContext& context, std::wstring_view openedBy, Pane pane, OpenedFileSourceKind source) noexcept;
    void PersistViewerConfiguration(ViewerInstance& instance) noexcept;

    struct ViewerCallbackState final : public IViewerCallback
    {
        FolderWindow* owner = nullptr;
        HRESULT STDMETHODCALLTYPE ViewerClosed(void* cookie) noexcept override;
    };

    void ShutdownViewers() noexcept;
    void ApplyViewerTheme() noexcept;
    ViewerTheme BuildViewerTheme() const noexcept;
    TerminalTheme BuildTerminalTheme() const noexcept;
    HRESULT OnViewerClosed(ViewerInstance* instance) noexcept;
    struct OpenedFileRow final
    {
        std::filesystem::path path;
        std::wstring file;
        std::wstring source;
        std::wstring openedBy;
        Pane pane      = Pane::Left;
        bool focusable = false;
    };
    struct OpenedExternalFileEntry final
    {
        OpenedExternalFileEntry()                                              = default;
        OpenedExternalFileEntry(const OpenedExternalFileEntry&)                = delete;
        OpenedExternalFileEntry& operator=(const OpenedExternalFileEntry&)     = delete;
        OpenedExternalFileEntry(OpenedExternalFileEntry&&) noexcept            = default;
        OpenedExternalFileEntry& operator=(OpenedExternalFileEntry&&) noexcept = default;

        uint64_t id                 = 0;
        OpenedFileSourceKind source = OpenedFileSourceKind::Editor;
        std::filesystem::path path;
        std::wstring openedBy;
        Pane pane       = Pane::Left;
        DWORD processId = 0;
        wil::unique_handle processHandle;
#ifdef ENABLE_TESTS
        bool debugClosed = false;
#endif
    };
    struct OpenedFilesDialogState;
    struct OpenedFilesDialogStateDeleter final
    {
        void operator()(OpenedFilesDialogState* state) const noexcept;
    };
    void RegisterOpenedExternalFile(OpenedFileSourceKind source,
                                    const std::filesystem::path& path,
                                    std::wstring_view openedBy,
                                    Pane pane,
                                    wil::unique_handle processHandle,
                                    DWORD processId) noexcept;
    void PruneClosedOpenedExternalFiles() noexcept;
    [[nodiscard]] std::vector<OpenedFileRow> CollectOpenedFileRows() noexcept;
    [[nodiscard]] std::wstring ResolveOpenedFilesViewerName(const ViewerInstance& instance) const;
    void RefreshOpenedFilesDialogRows() noexcept;
    void ApplyOpenedFilesDialogTheme() noexcept;
    void RequestCloseOpenedFilesDialog() noexcept;
    void CloseOpenedFilesDialog() noexcept;
    [[nodiscard]] bool FocusOpenedFilesDialogSelection() noexcept;
    [[nodiscard]] bool FocusOpenedFileRow(const OpenedFileRow& row) noexcept;

    struct LeftoverCleanupDialogState;
    struct LeftoverCleanupDialogStateDeleter final
    {
        void operator()(LeftoverCleanupDialogState* state) const noexcept;
    };
    void ConfirmLeftoverCleanupDialog() noexcept;
    // Submits the Delete to the provider the listing was opened on (captured with its plugin identity),
    // whatever the pane shows now.
    HRESULT StartLeftoverCleanupDelete(Pane pane,
                                       wil::com_ptr<IFileSystem> fileSystem,
                                       std::wstring pluginId,
                                       std::wstring pluginShortId,
                                       std::wstring instanceContext,
                                       std::vector<std::filesystem::path> paths) noexcept;
    // True while a live File Operations task of this window works in `folder` (on it, inside it, or on
    // one of its ancestors): its leftovers may be a running operation's own temporary files.
    [[nodiscard]] bool IsLeftoverFolderInUse(std::wstring_view pluginId, const std::filesystem::path& folder) noexcept;
    void ApplyLeftoverCleanupDialogTheme() noexcept;
    void RequestCloseLeftoverCleanupDialog() noexcept;
    void CloseLeftoverCleanupDialog() noexcept;

    struct SharedDirectoryRow final
    {
        std::wstring name;
        std::wstring localPath;
        std::wstring type;
        std::wstring remark;
        bool openable = false;
    };
    struct SharedDirectoriesDialogState final : DxUi::IGridModel, DxUi::IGridDelegate
    {
        using DxUi::IGridDelegate::OnGridRowActivated;
        using DxUi::IGridDelegate::OnGridSelectionChanged;

        SharedDirectoriesDialogState()                                               = default;
        SharedDirectoriesDialogState(const SharedDirectoriesDialogState&)            = delete;
        SharedDirectoriesDialogState& operator=(const SharedDirectoriesDialogState&) = delete;
        SharedDirectoriesDialogState(SharedDirectoriesDialogState&&)                 = delete;
        SharedDirectoriesDialogState& operator=(SharedDirectoriesDialogState&&)      = delete;

        static HRESULT EnsureWindowClass() noexcept;
        static LRESULT CALLBACK WndProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) noexcept;

        [[nodiscard]] size_t GetRowCount() const noexcept override;
        [[nodiscard]] size_t GetColumnCount() const noexcept override;
        [[nodiscard]] DxUi::GridColumnDesc GetColumn(size_t columnIndex) const override;
        void GetCellData(size_t rowIndex, size_t columnIndex, DxUi::GridCellData& outCell) const override;
        [[nodiscard]] uint64_t GetStableRowId(size_t rowIndex) const noexcept override;
        [[nodiscard]] std::optional<size_t> FindRowByStableId(uint64_t rowId) const noexcept override;
        void OnGridSelectionChanged(DxUi::Grid& sender) override;
        void OnGridRowActivated(DxUi::Grid& sender, size_t rowIndex) override;

        void SetRows(std::vector<SharedDirectoryRow> newRows, HRESULT hr);
        [[nodiscard]] bool SelectRow(size_t rowIndex) noexcept;
        [[nodiscard]] bool OnCreate(HWND createdHwnd) noexcept;
        void BuildUi();
        void ApplyTheme() noexcept;
        void Layout() noexcept;
        void UpdateEmptyState() noexcept;
        void OnNcDestroy(HWND destroyedHwnd) noexcept;

        FolderWindow* owner = nullptr;
        Pane pane           = Pane::Left;
        AppTheme theme;
        DxUi::ThemePalette palette{};
        DxUi::WindowHost dxHost;
        DxUi::Panel* root          = nullptr;
        DxUi::Grid* grid           = nullptr;
        DxUi::Label* emptyLabel    = nullptr;
        DxUi::Button* openButton   = nullptr;
        DxUi::Button* manageButton = nullptr;
        DxUi::Button* closeButton  = nullptr;
        std::vector<DxUi::GridColumnDesc> columns;
        std::vector<SharedDirectoryRow> rows;
        size_t selectedIndex = static_cast<size_t>(-1);
        HRESULT lastError    = S_OK;
        bool destroyed       = false;
        wil::unique_hwnd hwnd;
    };
    [[nodiscard]] std::vector<SharedDirectoryRow> CollectSharedDirectoryRows(HRESULT& outHr) const noexcept;
    void RefreshSharedDirectoriesDialogRows() noexcept;
    void ApplySharedDirectoriesDialogTheme() noexcept;
    void RequestCloseSharedDirectoriesDialog() noexcept;
    void CloseSharedDirectoriesDialog() noexcept;
    [[nodiscard]] bool OpenSharedDirectoriesDialogSelection() noexcept;
    void OpenSharedDirectoriesManagement() noexcept;

private:
    class NetworkChangeSubscription;

    struct PreviewPropertiesFieldControls
    {
        DxUi::Label* key   = nullptr;
        DxUi::Label* value = nullptr;
    };

    struct PreviewPropertiesSectionControls
    {
        DxUi::Label* title    = nullptr;
        DxUi::CardPanel* card = nullptr;
        std::vector<PreviewPropertiesFieldControls> fields;
        bool compact = false;
    };

    wil::unique_hwnd _hWnd;
    HINSTANCE _hInstance = nullptr;
    UINT _dpi            = USER_DEFAULT_SCREEN_DPI;

    // Child components
#pragma warning(push)
// Owner: FolderWindow. mutex/jthread alignment makes this harmless ARM64 padding unavoidable.
// Review if PaneState's synchronization ownership or aggregate layout changes.
#pragma warning(disable : 4324)
    struct PaneState
    {
        PaneState() = default;
        // Explicitly delete copy/move operations
        PaneState(const PaneState&)            = delete;
        PaneState(PaneState&&)                 = delete;
        PaneState& operator=(const PaneState&) = delete;
        PaneState& operator=(PaneState&&)      = delete;

        NavigationView navigationView;
        FolderView folderView;
        wil::unique_hwnd hNavigationView;
        wil::unique_hwnd hFolderView;
        wil::unique_hwnd hFilterBar;
        DxUi::WindowHost filterBarHost;
        DxUi::Label* filterBarLabel    = nullptr;
        DxUi::ComboBox* filterBarCombo = nullptr;
        DxUi::Toggle* filterBarToggle  = nullptr;
        wil::unique_hwnd hStatusBar;
        wil::unique_hwnd hPreviewTabs;
        DxUi::WindowHost previewTabsHost;
        DxUi::TabControl* previewTabsControl = nullptr;
        wil::unique_hwnd hPreviewContent;
        DxUi::WindowHost previewContentHost;
        DxUi::Label* previewContentLabel           = nullptr;
        DxUi::ScrollPanel* previewPropertiesScroll = nullptr;
        std::vector<PreviewPropertiesSectionControls> previewPropertiesSections;
        bool previewPropertiesCardMode     = false;
        bool previewPropertiesUsesRainbow  = false;
        size_t previewPropertiesFieldCount = 0u;
        bool navigationBarVisible          = true;
        bool filterBarVisible              = false;
        bool statusBarVisible              = true;
        bool previewTabsVisible            = false;
        bool previewTabSelected            = false;
        bool terminalTabSelected           = false;
        bool terminalOpen                  = false;
        wil::com_ptr<ITerminal> terminal;
        HWND terminalHwnd                               = nullptr;
        TerminalLocationKind terminalSourceLocationKind = TerminalLocationKind::Unsupported;
        std::wstring terminalSourcePluginShortId;
        std::filesystem::path terminalSourcePath;
        uint64_t terminalSourceGeneration             = 0u;
        uint32_t terminalOriginalSourcePaneInstanceId = 0u;
        std::filesystem::path previewedPath;
        std::wstring previewText;
        std::wstring previewViewerPluginId;
        ViewerInstance* previewViewerInstance = nullptr;
        uint64_t previewBytes                 = 0;
        FolderView::SelectionStats selectionStats{};
        uint64_t selectionSizeGeneration = 0;
        std::jthread selectionSizeThread;
        std::mutex selectionSizeMutex;
        std::condition_variable selectionSizeCv;
        bool selectionSizeWorkPending        = false;
        uint64_t selectionSizeWorkGeneration = 0;
        std::vector<std::filesystem::path> selectionSizeWorkFolders;
        wil::com_ptr<IFileSystem> selectionSizeWorkFileSystem;
        std::shared_ptr<std::stop_source> selectionSizeWorkStopSource;
        FolderView::EnumerationCompletedCallback enumerationCompletedCallback;
#ifdef ENABLE_TESTS
        FolderView::EnumerationSettledCallback enumerationSettledCallback;
#endif

        struct PendingNavigationToPaintMetric final
        {
            std::filesystem::path targetFolder;
            std::chrono::steady_clock::time_point startedAt{};
            std::wstring metricName;
            std::wstring detail;
            uint64_t value0 = 0u;
            uint64_t value1 = 0u;
        };
        std::optional<PendingNavigationToPaintMetric> pendingNavigationToPaintMetric;

        std::jthread changeCaseThread;
        uint64_t changeAttributesTaskId = 0u;
        std::jthread changeAttributesThread;
        std::jthread makeFileListThread;
        bool selectionFolderBytesPending = false;
        bool selectionFolderBytesValid   = false;
        uint64_t selectionFolderBytes    = 0;
#ifdef ENABLE_TESTS
        uint64_t debugSelectionSizeRequestCount        = 0u;
        HRESULT debugSelectionSizeLastCompletionStatus = E_PENDING;
        std::vector<std::filesystem::path> debugSelectionSizeLastRequestedSelectedPaths;
        std::vector<std::filesystem::path> debugSelectionSizeLastRequestedFolderPaths;
#endif
        std::wstring statusSelectionText;
        std::wstring statusSortText;
        std::wstring statusSecurityText;
        // I35 R8.9: "N decision(s) pending — click to open" while any File Operations decision waits.
        std::wstring statusDecisionText;
        std::wstring filterBarText;
        bool filterBarSyncing          = false;
        uint32_t statusFocusHueDegrees = 0;
        bool sortIndicatorHot          = false;

        wil::unique_hmodule fileSystemModule;
        wil::com_ptr<IFileSystem> fileSystem;
        std::wstring pluginId;
        std::wstring pluginShortId;
        std::wstring instanceContext;

        std::optional<std::filesystem::path> currentPath;
        bool updatingPath = false;

        std::vector<std::filesystem::path> navigationHistory;
        size_t navigationHistoryIndex       = 0;
        bool navigationHistorySuspendRecord = false;
    };
#pragma warning(pop)

    bool SanityCheckBothPanes(PaneState& src, PaneState& dest, FileSystemOperation operation);
    // A pane Copy/Move/Delete whose admission failed shows why in the source pane instead of
    // vanishing; a cancel (S_FALSE, ERROR_CANCELLED) or shutdown stays silent.
    void ReportFileOperationAdmissionFailure(Pane pane, FileSystemOperation operation, HRESULT hr);
    bool RefuseFileOperationForPendingExit(Pane pane, UINT operationLabelId) noexcept;
    bool RefuseUnsupportedScheduledRename(Pane pane, UINT commandLabelId);
    void ShowFileOperationRefusedForPendingExit(Pane pane, FileSystemOperation operation) noexcept;
    void ShowFileOperationRefusedForPendingExit(Pane pane, UINT operationLabelId) noexcept;
    // A resolved-path admission (Find Files, Compare Directories) refused while the exit is pending
    // shows why in its source pane, or the focused pane when the source pane is not open.
    bool RefuseResolvedFileOperationForPendingExit(std::wstring_view sourcePluginId,
                                                   std::wstring_view sourceInstanceContext,
                                                   const std::vector<std::filesystem::path>& sourcePaths,
                                                   FileSystemOperation operation) noexcept;

    PaneState _leftPane;
    PaneState _rightPane;
    std::optional<FileActionFailure> _lastFileActionFailure;
    Pane _activePane           = Pane::Left;
    HWND _lastFocusedPaneChild = nullptr;
    FunctionBar _functionBar;
    bool _functionBarVisible                = true;
    const ShortcutManager* _shortcutManager = nullptr;

    // Layout
    SIZE _clientSize{};
    RECT _leftPaneRect{};
    RECT _rightPaneRect{};
    RECT _splitterRect{};
    RECT _leftNavigationRect{};
    RECT _leftFilterBarRect{};
    RECT _leftFolderViewRect{};
    RECT _leftStatusBarRect{};
    RECT _leftPreviewTabsRect{};
    RECT _leftPreviewContentRect{};
    RECT _rightNavigationRect{};
    RECT _rightFilterBarRect{};
    RECT _rightFolderViewRect{};
    RECT _rightStatusBarRect{};
    RECT _rightPreviewTabsRect{};
    RECT _rightPreviewContentRect{};
    RECT _functionBarRect{};
    float _splitRatio                  = 0.5f;
    bool _viewWidthAdjustActive        = false;
    float _viewWidthAdjustRestoreRatio = 0.5f;
    std::optional<float> _zoomRestoreSplitRatio;
    std::optional<Pane> _zoomedPane;
    bool _draggingSplitter                      = false;
    int _splitterDragOffsetPx                   = 0;
    SplitterArrowZone _hoveredSplitterArrowZone = SplitterArrowZone::None;
    bool _trackingSplitterMouseLeave            = false;
    wil::unique_hbrush _backgroundBrush;
    wil::unique_hbrush _splitterBrush;
    wil::unique_hbrush _splitterGripBrush;
    wil::unique_hbrush _splitterArrowHoverBrush;
    AppTheme _theme;
    uint32_t _statusBarRainbowHueDegrees = 0;
    ShowSortMenuCallback _showSortMenuCallback;
    PanePathChangedCallback _panePathChangedCallback;

    struct FileOperationCompletedSubscription final
    {
        uint64_t token = 0;
        FileOperationCompletedCallback callback;
        std::weak_ptr<void> lifetimeGuard;
        bool hasLifetimeGuard = false;
    };
    std::vector<FileOperationCompletedSubscription> _fileOperationCompletedCallbacks;
    uint64_t _nextFileOperationCompletedCallbackToken = 1;
    std::unordered_map<uint64_t, FileOperationCompletedCallback> _fileOperationRequestCompletionCallbacks;

    std::unique_ptr<FileOperationState, FileOperationStateDeleter> _fileOperations;
    size_t _fileOperationPromptDispatchDepth = 0u;
    bool _fileOperationResetDeferred         = false;
    HWND _fileOperationsDeferredCloseTarget  = nullptr;
    // The deferred close's WM_CLOSE is posted; the exit stays pending until it has been handled.
    bool _fileOperationsDeferredClosePosted = false;
    // Set on a secondary FolderWindow (Compare Directories) so it refuses work during the application exit.
    FolderWindow* _applicationExitFolderWindow = nullptr;
    // On the application FolderWindow: the linked secondary FolderWindows whose engines its exit covers.
    std::vector<FolderWindow*> _exitLinkedFolderWindows;
#ifdef ENABLE_TESTS
    bool _debugFileOperationStateRetainedDuringNestedPromptShutdown = false;
    DebugShellActionCallback _debugShellActionCallback;
    std::optional<ChangeAttributesOptions> _debugNextChangeAttributesOptions;
    std::optional<ChangeAttributesReport> _debugLastChangeAttributesReport;
    std::optional<std::vector<ShellNewTemplateDefinition>> _debugShellNewTemplates;
    std::optional<std::wstring> _debugNextShellNewFileName;
    CommandShellLaunchCallback _debugCommandShellLaunchCallback;
    std::optional<std::wstring> _debugCommandShellTerminalOverride;
#endif
    Common::Settings::Settings* _settings = nullptr;
    bool _showHiddenFiles                 = true;
    bool _showSystemFiles                 = true;
    uint32_t _folderHistoryMax            = 20u;
    std::vector<std::filesystem::path> _folderHistory;

    struct SavedSelection final
    {
        // Saved for future restore improvements (e.g., validating the source folder/plugin context or offering a plugin-aware restore).
        // Current restore selects by display name only.
        std::wstring sourcePluginId;
        std::wstring sourceInstanceContext;
        std::filesystem::path sourceFolder;
        std::vector<std::wstring> displayNames;
    };
    std::optional<SavedSelection> _savedSelection;
    std::optional<Pane> _previewSourcePane;
    bool _previewRefreshPending          = false;
    bool _suppressEmbeddedTerminalLayout = false;

    ViewerCallbackState _viewerCallback;
    std::vector<std::unique_ptr<ViewerInstance>> _viewerInstances;
    std::vector<OpenedExternalFileEntry> _openedExternalFiles;
    uint64_t _nextOpenedExternalFileId = 1;
    std::unique_ptr<OpenedFilesDialogState, OpenedFilesDialogStateDeleter> _openedFilesDialog;
    std::unique_ptr<SharedDirectoriesDialogState> _sharedDirectoriesDialog;
    std::unique_ptr<LeftoverCleanupDialogState, LeftoverCleanupDialogStateDeleter> _leftoverCleanupDialog;
#ifdef ENABLE_TESTS
    bool _debugLeftoverCleanupPermanentForSelfTest         = false;
    bool _debugLeftoverCleanupDeleteUnsupportedForSelfTest = false;
    uint64_t _debugLeftoverCleanupLastTaskId               = 0u;
    std::optional<SharedDirectoriesDebugProviderResult> _debugSharedDirectoriesProviderResult;
    std::optional<ArchiveCommandDebugOptions> _debugNextArchiveCommandOptions;
    std::optional<ArchiveCommandDebugResult> _debugLastArchiveCommandResult;
#endif

    std::unique_ptr<NetworkChangeSubscription> _networkChangeSubscription;
    uint64_t _lastNetworkConnectivityRefreshTick = 0;

#ifdef ENABLE_TESTS
    PreviewEmbeddedChildFaultForTest _debugNextPreviewEmbeddedChildFault = PreviewEmbeddedChildFaultForTest::None;
    size_t _debugPreviewLastOpenCreatedChildCount                        = 0u;
    size_t _debugPreviewLastOpenDetectedChildCount                       = 0u;
    size_t _debugPreviewLastOpenHiddenRejectedChildCount                 = 0u;
    bool _debugPreviewLastOpenRejectedChildCardinality                   = false;
    bool _debugPreviewLastReopenRejectedChildSet                         = false;
#endif

    friend LRESULT CALLBACK FolderWindowDxHostWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept;
    friend class FileOperationsPopupInternal::FileOperationsPopupState;
    friend struct FolderWindowFileOperationsStateInternal::CrossFileSystemBridge;
};
#pragma warning(pop)

#ifdef ENABLE_TESTS
[[nodiscard]] inline bool PostDxUiPromptCloseDebugCommand(HWND hwnd, UINT message, WPARAM command) noexcept
{
    if (! hwnd || message == 0u || IsWindow(hwnd) == FALSE)
    {
        return false;
    }

    // Closing a modal DxUi prompt tears down its TSF/native-input state. Always post
    // test close commands so teardown never occurs inside a cross-thread SendMessage stack.
    return PostMessageW(hwnd, message, command, 0) != FALSE;
}
#endif
