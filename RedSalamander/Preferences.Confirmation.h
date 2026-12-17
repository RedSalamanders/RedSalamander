#pragma once

#include <array>

#include "Preferences.Internal.h"

class ConfirmationPane final
{
public:
    void InitializePage(HWND host, PreferencesDialogState& state) noexcept;
    void Refresh(HWND host, PreferencesDialogState& state) noexcept;
    void Destroy() noexcept;
    void LayoutPage(HWND host, PreferencesDialogState& state, int x, int& y, int width, const PreferencesTypographyContext& typography) noexcept;

private:
    struct Row
    {
        DxUi::CardPanel* card = nullptr;
        DxUi::Label* title    = nullptr;
        DxUi::Toggle* toggle  = nullptr;
    };

    DxUi::Panel* _root = nullptr;
    std::array<Row, 5> _rows{};
    bool _syncing = false;
};

namespace PrefsConfirmation
{
void MergeChangedSettings(Common::Settings::Settings& latest, const Common::Settings::Settings& baseline, const Common::Settings::Settings& working) noexcept;
} // namespace PrefsConfirmation
