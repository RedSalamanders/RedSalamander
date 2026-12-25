#pragma once

#include "FolderWindow.FileOperationsInternal.h"

// These transitions require ConflictArbiter::mutex. The event is a wake-up hint;
// accepted state, including its generation, is the sole decision authority.
namespace FileOperations::ConflictBroker
{
using Task = FolderWindow::FileOperationState::Task;

using Placement = FileOperations::ConflictActionPlacement;

[[nodiscard]] constexpr bool IsSourceRemovalComparisonRule(Task::ConflictAction action) noexcept
{
    using Action = Task::ConflictAction;
    return action == Action::DiscardSourceSameComparison || action == Action::DiscardSourceSameSizeAndDate;
}

struct Decision final
{
    Task::ConflictAction action = Task::ConflictAction::None;
    bool applyToAll             = false;
    uint64_t generation         = 0u;
};

[[nodiscard]] constexpr Task::ConflictAction ContextualAnswer(Task::ConflictAction action) noexcept
{
    using Action = Task::ConflictAction;
    if (action == Action::ReplaceOlder || action == Action::ReplaceNewer || action == Action::ReplaceSmaller || action == Action::ReplaceLarger)
        return Action::Overwrite;
    if (action == Action::SkipSameSizeAndDate)
        return Action::Skip;
    if (action == Action::DiscardSourceSameSizeAndDate || action == Action::DiscardSourceSameSize || action == Action::DiscardSourceOlder ||
        action == Action::DiscardSourceNewer || action == Action::DiscardSourceSmaller || action == Action::DiscardSourceLarger ||
        action == Action::DiscardSourceMatchingNames || action == Action::DiscardSourceSameComparison)
    {
        return Action::DiscardSource;
    }
    return Action::None;
}

void ResetLocked(Task::ConflictArbiter& arbiter) noexcept;
bool TryAcceptLocked(
    Task::ConflictArbiter& arbiter, uint64_t generation, Task::ConflictAction action, std::optional<bool> applyToAll, Placement placement) noexcept;
[[nodiscard]] std::optional<Decision> PendingLocked(const Task::ConflictArbiter& arbiter, uint64_t generation) noexcept;
} // namespace FileOperations::ConflictBroker
