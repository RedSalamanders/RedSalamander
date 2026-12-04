#pragma once

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>

#include <filesystem>
#ifdef ENABLE_TESTS
#include <optional>
#include <string>
#include <string_view>
#include <vector>
#endif

namespace Common::Settings
{
struct Settings;
}

namespace CrashHandler
{
struct PendingReport;
}

namespace CrashQuarantine
{
using PersistSettingsFn = HRESULT (*)(Common::Settings::Settings&) noexcept;

// Peek, present once (looping on settings-save failure), persist accepted plugin disable choice,
// and acknowledge the exact report only after a successful save or explicit dismissal.
void OfferPreviousCrashRecovery(Common::Settings::Settings& settings,
                                PersistSettingsFn persistSettings         = nullptr,
                                const std::filesystem::path& settingsPath = {}) noexcept;

#ifdef ENABLE_TESTS
struct RecoveryPromptRequest final
{
    std::wstring title;
    std::wstring content;
    std::wstring acceptLabel;
    std::wstring keepLabel;
    std::wstring openFolderLabel;
    std::filesystem::path crashDirectory;
    std::vector<std::wstring> pluginsToDisable;
    bool hasDisableChoice = false;
};

struct RecoveryPromptResponse final
{
    HRESULT dialogHr = S_OK;
    int choice       = IDCANCEL;
    bool openFolder  = false;
};

struct RecoveryTestHooks final
{
    void* context                                                                                         = nullptr;
    std::optional<CrashHandler::PendingReport> (*peekPending)(void* context) noexcept                     = nullptr;
    bool (*acknowledgePending)(void* context, const CrashHandler::PendingReport& report) noexcept         = nullptr;
    std::vector<std::wstring> (*readActivePlugins)(void* context) noexcept                                = nullptr;
    RecoveryPromptResponse (*presentPrompt)(void* context, const RecoveryPromptRequest& request) noexcept = nullptr;
    void (*openFolder)(void* context, const std::filesystem::path& directory) noexcept                    = nullptr;
};

void RunCrashRecoveryForTest(Common::Settings::Settings& settings,
                             PersistSettingsFn persistSettings,
                             const std::filesystem::path& settingsPath,
                             const RecoveryTestHooks& hooks) noexcept;

// Pure: given whether a crash marker exists and the active FS plugin ids from the previous session,
// returns the ids that should be offered for disable (non-empty ids not already disabled in settings).
// No file I/O, no UI, no SessionState. Returns empty when there is no offer to make.
[[nodiscard]] std::vector<std::wstring> SelectPluginsToDisable(bool markerExists,
                                                               const std::vector<std::wstring>& activeFileSystemPluginIds,
                                                               const Common::Settings::Settings& settings) noexcept;

// Test-only exposure of the apply step (disables a plugin id in the settings struct, mirroring the
// production YES branch). No I/O, no UI.
void DisablePluginIdInSettingsForTest(std::wstring_view pluginId, Common::Settings::Settings& settings) noexcept;
#endif
} // namespace CrashQuarantine
