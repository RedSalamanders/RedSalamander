#include "Framework.h"

#include "Preferences.Confirmation.h"

#include "Helpers.h"
#include "Resource.h"
#include "UiMetrics.h"

namespace
{
using Common::Settings::ConfirmationSettings;
using Common::Settings::ConfirmationTargets;
using Common::Settings::Settings;

struct ConfirmationControl
{
    bool& (*field)(ConfirmationTargets&) noexcept;
    UINT titleId;
    UINT helpId;
};

constexpr std::array kControls{
    ConfirmationControl{[](ConfirmationTargets& values) noexcept -> bool& { return values.copy; }, IDS_PREFS_CONFIRM_COPY, IDS_PREFS_CONFIRM_COPY_HELP},
    ConfirmationControl{[](ConfirmationTargets& values) noexcept -> bool& { return values.move; }, IDS_PREFS_CONFIRM_MOVE, IDS_PREFS_CONFIRM_MOVE_HELP},
    ConfirmationControl{[](ConfirmationTargets& values) noexcept -> bool& { return values.paste; }, IDS_PREFS_CONFIRM_PASTE, IDS_PREFS_CONFIRM_PASTE_HELP},
    ConfirmationControl{
        [](ConfirmationTargets& values) noexcept -> bool& { return values.dragDrop; }, IDS_PREFS_CONFIRM_DRAG_DROP, IDS_PREFS_CONFIRM_DRAG_DROP_HELP},
    ConfirmationControl{
        [](ConfirmationTargets& values) noexcept -> bool& { return values.deleteItems; }, IDS_PREFS_CONFIRM_RECYCLE, IDS_PREFS_CONFIRM_RECYCLE_HELP},
};

void SetConfirmationSettings(Settings& settings, ConfirmationSettings confirmation) noexcept
{
    if (Common::Settings::HasNonDefaultConfirmationSettings(confirmation))
        settings.confirmations = confirmation;
    else
        settings.confirmations.reset();
}
} // namespace

void PrefsConfirmation::MergeChangedSettings(Settings& latest, const Settings& baseline, const Settings& working) noexcept
{
    auto original = baseline.confirmations.value_or(ConfirmationSettings{});
    auto draft    = working.confirmations.value_or(ConfirmationSettings{});
    if (original == draft)
        return;

    auto merged = latest.confirmations.value_or(ConfirmationSettings{});
    for (const auto& control : kControls)
    {
        if (control.field(original.confirmOn) != control.field(draft.confirmOn))
            control.field(merged.confirmOn) = control.field(draft.confirmOn);
    }
    SetConfirmationSettings(latest, merged);
}

void ConfirmationPane::InitializePage(HWND host, PreferencesDialogState& state) noexcept
{
    auto* const root = state.pageHostDxContentRootControl;
    if (! host || ! root || (_root == root && PrefsUi::HasRetainedDxChildren(root)))
        return;

    _root = root;
    for (size_t index = 0; index < kControls.size(); ++index)
    {
        const auto& control = kControls[index];
        auto& row           = _rows[index];
        row.card            = root->AddChild<DxUi::CardPanel>();
        row.title           = root->AddChild<DxUi::Label>();
        row.title->SetFontRole(DxUi::FontRole::Body);
        row.title->SetMultiline(true);
        row.toggle = root->AddChild<DxUi::Toggle>();
        row.toggle->SetOnToggled([this, host, field = control.field](bool checked) noexcept
        {
            if (_syncing || ! IsWindow(host))
                return;
            auto* const dialogState = PrefsUi::GetDialogState(host);
            const HWND dialog       = GetAncestor(host, GA_ROOT);
            if (! dialogState || ! IsWindow(dialog))
                return;

            auto draft             = dialogState->workingSettings.confirmations.value_or(ConfirmationSettings{});
            field(draft.confirmOn) = checked;
            SetConfirmationSettings(dialogState->workingSettings, draft);
            SetDirty(dialog, *dialogState);
            Refresh(host, *dialogState);
        });
    }
}

void ConfirmationPane::Refresh(HWND host, PreferencesDialogState& state) noexcept
{
    InitializePage(host, state);
    if (! _root || ! state.pageHostDxHost)
        return;

    auto draft     = state.workingSettings.confirmations.value_or(ConfirmationSettings{});
    const auto off = LoadStringResource(nullptr, IDS_PREFS_COMMON_OFF);
    const auto on  = LoadStringResource(nullptr, IDS_PREFS_COMMON_ON);
    _syncing       = true;
    for (size_t index = 0; index < kControls.size(); ++index)
    {
        const auto& control = kControls[index];
        const auto& row     = _rows[index];
        const auto title    = LoadStringResource(nullptr, control.titleId);
        row.title->SetText(title);
        row.toggle->SetStateLabels(off, on);
        row.toggle->SetAccessibleName(title);
        row.toggle->SetAccessibleHelpText(LoadStringResource(nullptr, control.helpId));
        row.toggle->SetChecked(control.field(draft.confirmOn));
    }
    _syncing = false;
    state.pageHostDxHost->Invalidate();
}

void ConfirmationPane::Destroy() noexcept
{
    _root = nullptr;
    _rows.fill({});
}

void ConfirmationPane::LayoutPage(HWND host, PreferencesDialogState& state, int x, int& y, int width, const PreferencesTypographyContext& typography) noexcept
{
    Refresh(host, state);
    if (! _root)
        return;

    Debug::Perf::Scope layoutPerf(L"preferences.ui.confirmation_layout_us");
    layoutPerf.SetValue0(static_cast<uint64_t>(std::max(0, width)));
    layoutPerf.SetValue1(typography.dpi);

    using namespace PrefsLayoutConstants;
    const bool compact         = state.workingSettings.ui.value_or(Common::Settings::UiSettings{}).compactMode;
    const UINT dpi             = (std::max<UINT>)(typography.dpi, USER_DEFAULT_SCREEN_DPI);
    const int rowHeight        = UiMetrics::ScaleDip(dpi, compact ? 22 : kRowHeightDip);
    const int paddingX         = UiMetrics::ScaleDip(dpi, compact ? 10 : kCardPaddingXDip);
    const int paddingY         = UiMetrics::ScaleDip(dpi, compact ? 6 : kCardPaddingYDip);
    const int spacingY         = UiMetrics::ScaleDip(dpi, compact ? 6 : kCardSpacingYDip);
    const int offWidth         = PrefsUi::MeasureSingleLineTextWidthPx(typography, typography.strong, LoadStringResource(nullptr, IDS_PREFS_COMMON_OFF));
    const int onWidth          = PrefsUi::MeasureSingleLineTextWidthPx(typography, typography.strong, LoadStringResource(nullptr, IDS_PREFS_COMMON_ON));
    const int toggleFixedWidth = UiMetrics::ScaleDip(dpi, 2 * kTogglePaddingXDip + kToggleGapXDip + kToggleTrackWidthDip);
    const int toggleWidth      = (std::max)(UiMetrics::ScaleDip(dpi, kMinToggleWidthDip), toggleFixedWidth + (std::max)(offWidth, onWidth));
    const int titleWidth       = (std::max)(0, width - 2 * paddingX - toggleWidth - UiMetrics::ScaleDip(dpi, kCardGapXDip));
    const auto bounds          = [dpi](int left, int top, int right, int bottom) noexcept
    {
        const float factor = 96.0f / static_cast<float>(dpi);
        return D2D1::RectF(
            static_cast<float>(left) * factor, static_cast<float>(top) * factor, static_cast<float>(right) * factor, static_cast<float>(bottom) * factor);
    };

    for (const auto& row : _rows)
    {
        const int titleHeight = PrefsUi::MeasureWrappedTextHeightPx(typography, typography.body, titleWidth, row.title->GetText());
        const int cardHeight  = (std::max)(rowHeight, titleHeight) + 2 * paddingY;
        const int titleTop    = y + (cardHeight - titleHeight) / 2;
        const int toggleTop   = y + (cardHeight - rowHeight) / 2;
        const int toggleRight = x + width - paddingX;
        row.card->SetBounds(bounds(x, y, x + width, y + cardHeight));
        row.title->SetBounds(bounds(x + paddingX, titleTop, x + paddingX + titleWidth, titleTop + titleHeight));
        row.toggle->SetBounds(bounds(toggleRight - toggleWidth, toggleTop, toggleRight, toggleTop + rowHeight));
        y += cardHeight + spacingY;
    }
}
