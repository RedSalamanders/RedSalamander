#include "CrashQuarantine.h"

#include "Framework.h"

#include <algorithm>
#include <exception>
#include <filesystem>
#include <format>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include <commctrl.h>
#include <shellapi.h>

#include "CrashHandler.h"
#include "Helpers.h"
#include "SessionState.h"
#include "SettingsStore.h"
#include "resource.h"

#pragma comment(lib, "Comctl32.lib")

namespace CrashQuarantine
{
namespace
{
[[nodiscard]] bool IsDisabledPluginId(std::wstring_view pluginId, const Common::Settings::Settings& settings) noexcept
{
    for (const std::wstring& disabled : settings.plugins.disabledPluginIds)
    {
        if (OrdinalString::EqualsNoCase(pluginId, disabled))
        {
            return true;
        }
    }
    return false;
}

void DisablePluginIdInSettings(std::wstring_view pluginId, Common::Settings::Settings& settings) noexcept
{
    if (pluginId.empty())
    {
        return;
    }

    if (! IsDisabledPluginId(pluginId, settings))
    {
        settings.plugins.disabledPluginIds.emplace_back(pluginId);
    }

    if (OrdinalString::EqualsNoCase(settings.plugins.currentFileSystemPluginId, pluginId))
    {
        settings.plugins.currentFileSystemPluginId.clear();
    }
}

// Pure decision core: filter active ids to non-empty ids not already disabled. No I/O, no UI.
[[nodiscard]] std::vector<std::wstring> ComputePluginsToDisable(bool markerExists,
                                                                const std::vector<std::wstring>& activeFileSystemPluginIds,
                                                                const Common::Settings::Settings& settings) noexcept
{
    std::vector<std::wstring> toDisable;
    if (! markerExists)
    {
        return toDisable;
    }

    toDisable.reserve(activeFileSystemPluginIds.size());
    for (const std::wstring& id : activeFileSystemPluginIds)
    {
        if (id.empty())
        {
            continue;
        }
        if (! IsDisabledPluginId(id, settings))
        {
            toDisable.push_back(id);
        }
    }
    return toDisable;
}

struct RecoveryCallbacks final
{
    void* context                                                                  = nullptr;
    std::optional<CrashHandler::PendingReport> (*peekPending)(void*) noexcept      = nullptr;
    bool (*acknowledgePending)(void*, const CrashHandler::PendingReport&) noexcept = nullptr;
    std::vector<std::wstring> (*readActivePlugins)(void*) noexcept                 = nullptr;
    HRESULT (*presentDialog)(void*,
                             const std::wstring& title,
                             const std::wstring& content,
                             const std::wstring& acceptLabel,
                             const std::wstring& keepLabel,
                             const std::wstring& openFolderLabel,
                             bool hasDisableChoice,
                             int& choiceOut,
                             bool& openFolderOut) noexcept                         = nullptr;
    void (*openFolder)(void*, const std::filesystem::path&) noexcept               = nullptr;
};

[[nodiscard]] std::optional<CrashHandler::PendingReport> ProductionPeekPending(void*) noexcept
{
    try
    {
        return CrashHandler::PeekPendingReport();
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        return std::nullopt;
    }
}

[[nodiscard]] bool ProductionAcknowledgePending(void*, const CrashHandler::PendingReport& report) noexcept
{
    return CrashHandler::AcknowledgePendingReport(report);
}

[[nodiscard]] std::vector<std::wstring> ProductionReadActivePlugins(void*) noexcept
{
    try
    {
        const auto state = SessionState::TryRead();
        return state ? state->activeFileSystemPluginIds : std::vector<std::wstring>{};
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        return {};
    }
}

[[nodiscard]] HRESULT ProductionPresentDialog(void*,
                                              const std::wstring& title,
                                              const std::wstring& content,
                                              const std::wstring& acceptLabel,
                                              const std::wstring& keepLabel,
                                              const std::wstring& openFolderLabel,
                                              bool hasDisableChoice,
                                              int& choiceOut,
                                              bool& openFolderOut) noexcept
{
    choiceOut     = 0;
    openFolderOut = FALSE;

    const TASKDIALOG_BUTTON buttons[] = {{hasDisableChoice ? IDYES : IDOK, acceptLabel.c_str()}, {IDNO, keepLabel.c_str()}};
    TASKDIALOGCONFIG dialog{};
    dialog.cbSize              = sizeof(dialog);
    dialog.dwFlags             = TDF_ALLOW_DIALOG_CANCELLATION;
    dialog.cButtons            = hasDisableChoice ? 2u : 1u;
    dialog.pButtons            = buttons;
    dialog.nDefaultButton      = buttons[0].nButtonID;
    dialog.pszWindowTitle      = title.c_str();
    dialog.pszMainIcon         = TD_WARNING_ICON;
    dialog.pszContent          = content.c_str();
    dialog.pszVerificationText = openFolderLabel.c_str();

    BOOL openFlag    = FALSE;
    const HRESULT hr = TaskDialogIndirect(&dialog, &choiceOut, nullptr, &openFlag);
    openFolderOut    = openFlag != FALSE;
    return hr;
}

void ProductionOpenFolder(void*, const std::filesystem::path& directory) noexcept
{
    static_cast<void>(ShellExecuteW(nullptr, L"open", directory.c_str(), nullptr, nullptr, SW_SHOWNORMAL));
}

[[nodiscard]] std::wstring FormatSaveFailureNote(const std::filesystem::path& settingsPath, HRESULT saveHr)
{
    std::wstring note = FormatStringResource(nullptr, IDS_FMT_SETTINGS_SAVE_FAILED, settingsPath.wstring(), static_cast<unsigned long>(saveHr));
    if (note.empty())
    {
        note = std::format(L"{} (0x{:08X})", settingsPath.wstring(), static_cast<unsigned long>(saveHr));
    }
    return note;
}

void RunCrashRecoveryCore(Common::Settings::Settings& settings,
                          PersistSettingsFn persistSettings,
                          const std::filesystem::path& settingsPath,
                          const RecoveryCallbacks& callbacks)
{
    const auto report = callbacks.peekPending(callbacks.context);
    if (! report)
        return;

    const auto activePlugins = callbacks.readActivePlugins(callbacks.context);
    const auto toDisable     = ComputePluginsToDisable(true, activePlugins, settings);
    const std::wstring title = LoadStringResource(nullptr, toDisable.empty() ? IDS_CRASH_DETECTED_TITLE : IDS_CRASH_QUARANTINE_TITLE);
    std::wstring baseContent = report->dumpPath.empty() ? LoadStringResource(nullptr, IDS_CRASH_DETECTED_MESSAGE)
                                                        : FormatStringResource(nullptr, IDS_CRASH_DETECTED_MESSAGE_FMT, report->dumpPath);
    if (! toDisable.empty())
    {
        std::wstring pluginList;
        for (const auto& id : toDisable)
        {
            if (! pluginList.empty())
                pluginList.append(L"\r\n");
            pluginList.append(id);
        }
        const UINT warningId = toDisable.size() > 1 ? IDS_CRASH_QUARANTINE_MESSAGE_PLURAL_FMT : IDS_CRASH_QUARANTINE_MESSAGE_FMT;
        if (! baseContent.empty())
            baseContent.append(L"\r\n\r\n");
        baseContent.append(FormatStringResource(nullptr, warningId, pluginList));
    }

    const std::wstring openFolderLabel = LoadStringResource(nullptr, IDS_CRASH_OPEN_FOLDER_OPTION);
    const std::wstring acceptLabel     = LoadStringResource(nullptr, toDisable.empty() ? IDS_BTN_OK : IDS_BTN_YES);
    const std::wstring keepLabel       = toDisable.empty() ? std::wstring{} : LoadStringResource(nullptr, IDS_BTN_NO);
    const bool hasDisableChoice        = ! toDisable.empty();

    const PersistSettingsFn effectivePersist = persistSettings != nullptr ? persistSettings : [](Common::Settings::Settings& updated) noexcept -> HRESULT
    { return Common::Settings::SaveSettings(L"RedSalamander", updated); };
    const std::filesystem::path effectiveSettingsPath = settingsPath.empty() ? Common::Settings::GetSettingsPath(L"RedSalamander") : settingsPath;

    std::wstring saveFailureNote;
    bool folderOpened = false;
    for (;;)
    {
        std::wstring content = baseContent;
        if (! saveFailureNote.empty())
        {
            if (! content.empty())
                content.append(L"\r\n\r\n");
            content.append(saveFailureNote);
        }

        int choice      = 0;
        bool openFolder = false;
        const HRESULT dialogHr =
            callbacks.presentDialog(callbacks.context, title, content, acceptLabel, keepLabel, openFolderLabel, hasDisableChoice, choice, openFolder);
        if (FAILED(dialogHr) || choice == IDCANCEL)
            return;

        if (openFolder && ! folderOpened)
        {
            folderOpened = true;
            callbacks.openFolder(callbacks.context, report->directory);
        }

        if (choice == IDYES)
        {
            Common::Settings::Settings candidate = settings;
            for (const auto& id : toDisable)
            {
                DisablePluginIdInSettings(id, candidate);
            }

            const HRESULT saveHr = effectivePersist(candidate);
            if (FAILED(saveHr))
            {
                saveFailureNote = FormatSaveFailureNote(effectiveSettingsPath, saveHr);
                if (! candidate.persistence.lastRetainedBackupPath.empty())
                {
                    saveFailureNote.append(L"\r\n\r\n");
                    saveFailureNote.append(candidate.persistence.lastRetainedBackupPath.native());
                }
                continue;
            }

            settings = std::move(candidate);
            static_cast<void>(callbacks.acknowledgePending(callbacks.context, *report));
            return;
        }

        if (choice == IDNO || choice == IDOK)
        {
            static_cast<void>(callbacks.acknowledgePending(callbacks.context, *report));
            return;
        }
        return;
    }
}
} // namespace

#ifdef ENABLE_TESTS
void RunCrashRecoveryForTest(Common::Settings::Settings& settings,
                             PersistSettingsFn persistSettings,
                             const std::filesystem::path& settingsPath,
                             const RecoveryTestHooks& hooks) noexcept
{
    try
    {
        RecoveryCallbacks callbacks{};
        callbacks.context            = hooks.context;
        callbacks.peekPending        = hooks.peekPending != nullptr ? hooks.peekPending : ProductionPeekPending;
        callbacks.acknowledgePending = hooks.acknowledgePending != nullptr ? hooks.acknowledgePending : ProductionAcknowledgePending;
        callbacks.readActivePlugins  = hooks.readActivePlugins != nullptr ? hooks.readActivePlugins : ProductionReadActivePlugins;
        callbacks.openFolder         = hooks.openFolder != nullptr ? hooks.openFolder : ProductionOpenFolder;

        struct PromptAdapter final
        {
            const RecoveryTestHooks* _hooks        = nullptr;
            const std::filesystem::path* _crashDir = nullptr;
            std::vector<std::wstring> _activePlugins;
        };
        const auto active = callbacks.readActivePlugins(callbacks.context);
        const auto peeked = callbacks.peekPending(callbacks.context);
        PromptAdapter adapter{};
        adapter._hooks         = &hooks;
        adapter._crashDir      = peeked ? &peeked->directory : nullptr;
        adapter._activePlugins = active;

        const auto cachedPeek = [](void* raw) noexcept -> std::optional<CrashHandler::PendingReport>
        {
            auto* state = static_cast<PromptAdapter*>(raw);
            return state->_hooks->peekPending != nullptr ? state->_hooks->peekPending(state->_hooks->context) : std::nullopt;
        };
        const auto cachedRead = [](void* raw) noexcept -> std::vector<std::wstring>
        {
            auto* state = static_cast<PromptAdapter*>(raw);
            return state->_activePlugins;
        };
        const auto presentViaHook = [](void* raw,
                                       const std::wstring& title,
                                       const std::wstring& content,
                                       const std::wstring& acceptLabel,
                                       const std::wstring& keepLabel,
                                       const std::wstring& openFolderLabel,
                                       bool hasDisableChoice,
                                       int& choiceOut,
                                       bool& openFolderOut) noexcept -> HRESULT
        {
            auto* state = static_cast<PromptAdapter*>(raw);
            if (state->_hooks->presentPrompt == nullptr)
                return E_FAIL;
            RecoveryPromptRequest request{};
            request.title            = title;
            request.content          = content;
            request.acceptLabel      = acceptLabel;
            request.keepLabel        = keepLabel;
            request.openFolderLabel  = openFolderLabel;
            request.crashDirectory   = state->_crashDir != nullptr ? *state->_crashDir : std::filesystem::path{};
            request.pluginsToDisable = state->_activePlugins;
            request.hasDisableChoice = hasDisableChoice;
            const auto response      = state->_hooks->presentPrompt(state->_hooks->context, request);
            choiceOut                = response.choice;
            openFolderOut            = response.openFolder;
            return response.dialogHr;
        };

        callbacks.context           = &adapter;
        callbacks.peekPending       = cachedPeek;
        callbacks.readActivePlugins = cachedRead;
        if (hooks.acknowledgePending != nullptr)
        {
            callbacks.acknowledgePending = [](void* raw, const CrashHandler::PendingReport& r) noexcept
            {
                auto* state = static_cast<PromptAdapter*>(raw);
                return state->_hooks->acknowledgePending(state->_hooks->context, r);
            };
        }
        else
        {
            callbacks.acknowledgePending = [](void*, const CrashHandler::PendingReport& r) noexcept { return CrashHandler::AcknowledgePendingReport(r); };
        }
        if (hooks.openFolder != nullptr)
        {
            callbacks.openFolder = [](void* raw, const std::filesystem::path& dir) noexcept
            {
                auto* state = static_cast<PromptAdapter*>(raw);
                state->_hooks->openFolder(state->_hooks->context, dir);
            };
        }
        callbacks.presentDialog = presentViaHook;
        RunCrashRecoveryCore(settings, persistSettings, settingsPath, callbacks);
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        // Recovery is a healthy-start action. A failure here leaves the local report intact.
    }
}

std::vector<std::wstring> SelectPluginsToDisable(bool markerExists,
                                                 const std::vector<std::wstring>& activeFileSystemPluginIds,
                                                 const Common::Settings::Settings& settings) noexcept
{
    return ComputePluginsToDisable(markerExists, activeFileSystemPluginIds, settings);
}

void DisablePluginIdInSettingsForTest(std::wstring_view pluginId, Common::Settings::Settings& settings) noexcept
{
    DisablePluginIdInSettings(pluginId, settings);
}
#endif

void OfferPreviousCrashRecovery(Common::Settings::Settings& settings, PersistSettingsFn persistSettings, const std::filesystem::path& settingsPath) noexcept
{
    try
    {
        RecoveryCallbacks callbacks{};
        callbacks.peekPending        = ProductionPeekPending;
        callbacks.acknowledgePending = ProductionAcknowledgePending;
        callbacks.readActivePlugins  = ProductionReadActivePlugins;
        callbacks.presentDialog      = ProductionPresentDialog;
        callbacks.openFolder         = ProductionOpenFolder;
        RunCrashRecoveryCore(settings, persistSettings, settingsPath, callbacks);
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        // Recovery is a healthy-start action. A failure here leaves the local report intact.
    }
}
} // namespace CrashQuarantine
