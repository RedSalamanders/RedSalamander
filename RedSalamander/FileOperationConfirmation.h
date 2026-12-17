#pragma once

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>

#include "FileSystemPathIdentity.h"
#include "LocalizationManager.h"
#include "PlugInterfaces/FileSystem.h"
#include "PlugInterfaces/Host.h"

#include <cstdint>
#include <filesystem>
#include <string>
#include <string_view>
#include <vector>

struct NonRevertableFileOperationPromptCounts
{
    unsigned long long fileCount    = 0;
    unsigned long long folderCount  = 0;
    unsigned long long unknownCount = 0;
    std::filesystem::path sampleFile;
    bool hasSampleFile = false;
};

enum class FileOperationCountNoun : uint8_t
{
    Item,
    File,
    Folder,
};

[[nodiscard]] std::wstring FormatFileOperationCountNoun(FileOperationCountNoun noun, unsigned long long count) noexcept;

// Display-only: sourceIdentity may be supplied only for one captured endpoint
// identity domain. Unknown/mixed domains use the bounded Multiple locations
// summary; every displayed path retains its raw spelling.
[[nodiscard]] std::wstring FormatFileOperationConfirmationSource(const std::vector<std::filesystem::path>& sourcePaths,
                                                                 const NonRevertableFileOperationPromptCounts& counts,
                                                                 const FileSystemPathIdentity* sourceIdentity) noexcept;

// Display only. The folder and provider context are borrowed from the same
// admission. Never feed their combined display text back into a file operation.
struct FileOperationConfirmationDestination final
{
    std::wstring_view folder;
    const FileSystemPathIdentity* identity = nullptr;
    std::wstring_view pluginShortId{};
    std::wstring_view instanceContext{};

    [[nodiscard]] std::wstring Format() const noexcept;
};

[[nodiscard]] bool ConfirmNonRevertableFileOperation(HWND owner,
                                                     IFileSystem* fileSystem,
                                                     FileSystemOperation operation,
                                                     const std::vector<std::filesystem::path>& sourcePaths,
                                                     const std::filesystem::path& destinationFolder) noexcept;

[[nodiscard]] bool ConfirmNonRevertableFileOperation(HWND owner,
                                                     FileSystemOperation operation,
                                                     const std::vector<std::filesystem::path>& sourcePaths,
                                                     const FileOperationConfirmationDestination& destination,
                                                     const NonRevertableFileOperationPromptCounts& counts,
                                                     HostFileOperationPromptOptions* options      = nullptr,
                                                     std::wstring_view confirmationMessage        = {},
                                                     const FileSystemPathIdentity* sourceIdentity = nullptr,
                                                     std::wstring_view appendedNotice             = {}) noexcept;
