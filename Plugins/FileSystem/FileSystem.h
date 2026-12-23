#pragma once

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>

#include <algorithm>
#include <atomic>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <cwchar>
#include <format>
#include <memory>
#include <mutex>
#include <new>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

#pragma warning(push)
#pragma warning(disable : 4625 4626 5026 5027 4514 28182) // WIL headers: deleted copy/move and unreferenced inline Helpers
#include <wil/com.h>
#include <wil/resource.h>
#pragma warning(pop)

#include "FileSystemRouteProviderBase.h"
#include "LocalDirectoryMetadata.h"
#include "PlugInterfaces/DriveInfo.h"
#include "PlugInterfaces/FileSystem.h"
#include "PlugInterfaces/Informations.h"
#include "PlugInterfaces/NavigationMenu.h"

enum class FileSystemReparsePointPolicy : uint8_t
{
    Preserve,
    Skip,
};

enum class FileSystemSearchBackendPreference : uint8_t
{
    Auto,
    Service,
    LocalIndex,
    Scan,
};

enum class FileSystemConcurrencyMode : uint8_t
{
    Auto,
    Manual,
};

namespace LocalSearchIndexCore
{
class Repository;
}

class FilesInformation final : public IFilesInformation
{
public:
    FilesInformation();
    ~FilesInformation();

    // Explicitly delete copy/move operations (COM objects are not copyable/movable)
    FilesInformation(const FilesInformation&)            = delete;
    FilesInformation(FilesInformation&&)                 = delete;
    FilesInformation& operator=(const FilesInformation&) = delete;
    FilesInformation& operator=(FilesInformation&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override;
    ULONG STDMETHODCALLTYPE AddRef() noexcept override;
    ULONG STDMETHODCALLTYPE Release() noexcept override;

    HRESULT STDMETHODCALLTYPE GetBuffer(FileInfo** ppFileInfo) noexcept override;
    HRESULT STDMETHODCALLTYPE GetBufferSize(unsigned long* pSize) noexcept override;
    HRESULT STDMETHODCALLTYPE GetAllocatedSize(unsigned long* pSize) noexcept override;
    HRESULT STDMETHODCALLTYPE GetCount(unsigned long* pCount) noexcept override;
    HRESULT STDMETHODCALLTYPE Get(unsigned long index, FileInfo** ppEntry) noexcept override;

private:
    // Internal writer API (not part of the public COM interface)
    // Used by FileSystem to build the buffer during ReadDirectoryInfo().
    HRESULT BeginWrite(FileInfo** ppFileInfo) noexcept;
    void UpdateUsage(unsigned long bytesUsed, unsigned long count) noexcept;
    void MaybeTrimBuffer() noexcept;

    friend class FileSystem;

    void ResetDirectoryState(bool clearPath) noexcept;
    void ResizeBuffer(size_t newSize) noexcept;
    bool PathEquals(const std::wstring& other) const noexcept;
    size_t ComputeEntrySize(const FileInfo* entry) const noexcept;
    HRESULT LocateEntry(unsigned long index, FileInfo** ppEntry) const noexcept;

    std::atomic_ulong _refCount{1};
    std::vector<std::byte> _buffer;
    unsigned long _count     = 0;
    unsigned long _usedBytes = 0;

    std::wstring _requestedPath;
    bool _enumerationInitialized = false;
    bool _enumerationComplete    = false;
    bool _hasPendingEntry        = false;
    WIN32_FIND_DATAW _pendingEntry{};
    wil::unique_hfind _findHandle;

    // Handle-based enumeration state (GetFileInformationByHandleEx) for local disks.
    bool _useHandleEnumeration          = false;
    bool _enumerationRestartScan        = true;
    size_t _enumerationBufferOffset     = 0;
    size_t _enumerationBufferBytesValid = 0;
    wil::unique_handle _directoryHandle;
    std::vector<std::byte> _enumerationBuffer;
};

class FileSystem final : public IFileSystem,
                         public IFileSystemCooperativeCopy,
                         public IFileSystemCopyWithMetadataConsent,
                         public IFileSystemMoveWithExpectedSource,
                         public FileSystemRouteCapabilitiesBase,
                         public IFileSystemObjectBinding,
                         public Common::LocalDirectoryMetadata::ILocalDirectoryMetadata,
                         public IFileSystemCorroboratedRename,
                         public IFileSystemExpectedOccupantPublication,
                         public IFileSystemIdentityDelete,
                         public IFileSystemGuardedRecycle,
                         public IFileSystemSearch,
                         public IFileSystemIO,
                         public IFileSystemItemStreams,
                         public IFileSystemDirectoryOperations,
                         public IFileSystemDirectoryWatch,
                         public IInformations,
                         public INavigationMenu,
                         public IDriveInfo
{
public:
    FileSystem();

    // Explicitly delete copy/move operations (COM objects are not copyable/movable)
    FileSystem(const FileSystem&)            = delete;
    FileSystem(FileSystem&&)                 = delete;
    FileSystem& operator=(const FileSystem&) = delete;
    FileSystem& operator=(FileSystem&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override;
    ULONG STDMETHODCALLTYPE AddRef() noexcept override;
    ULONG STDMETHODCALLTYPE Release() noexcept override;

    HRESULT STDMETHODCALLTYPE GetMetaData(const PluginMetaData** metaData) noexcept override;
    HRESULT STDMETHODCALLTYPE GetConfigurationSchema(const char** schemaJsonUtf8) noexcept override;
    HRESULT STDMETHODCALLTYPE SetConfiguration(const char* configurationJsonUtf8) noexcept override;
    HRESULT STDMETHODCALLTYPE GetConfiguration(const char** configurationJsonUtf8) noexcept override;
    HRESULT STDMETHODCALLTYPE SomethingToSave(BOOL* pSomethingToSave) noexcept override;
    [[nodiscard]] static const char* StaticConfigurationSchema() noexcept;

    HRESULT STDMETHODCALLTYPE GetMenuItems(const NavigationMenuItem** items, unsigned int* count) noexcept override;
    HRESULT STDMETHODCALLTYPE ExecuteMenuCommand(unsigned int commandId) noexcept override;
    HRESULT STDMETHODCALLTYPE SetCallback(INavigationMenuCallback* callback, void* cookie) noexcept override;

    HRESULT STDMETHODCALLTYPE GetDriveInfo(const wchar_t* path, DriveInfo* info) noexcept override;
    HRESULT STDMETHODCALLTYPE GetDriveMenuItems(const wchar_t* path, const NavigationMenuItem** items, unsigned int* count) noexcept override;
    HRESULT STDMETHODCALLTYPE ExecuteDriveMenuCommand(unsigned int commandId, const wchar_t* path) noexcept override;

    HRESULT STDMETHODCALLTYPE ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppFilesInformation) noexcept override;
    HRESULT STDMETHODCALLTYPE CreateDirectory(const wchar_t* path) noexcept override;
    HRESULT STDMETHODCALLTYPE GetDirectorySize(const wchar_t* path,
                                               FileSystemFlags flags,
                                               IFileSystemDirectorySizeCallback* callback,
                                               void* cookie,
                                               FileSystemDirectorySizeResult* result) noexcept override;
    HRESULT STDMETHODCALLTYPE WatchDirectory(const wchar_t* path, IFileSystemDirectoryWatchCallback* callback, void* cookie) noexcept override;
    HRESULT STDMETHODCALLTYPE UnwatchDirectory(const wchar_t* path) noexcept override;
    HRESULT STDMETHODCALLTYPE CopyItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options = nullptr,
                                       IFileSystemCallback* callback    = nullptr,
                                       void* cookie                     = nullptr) noexcept override;
    HRESULT STDMETHODCALLTYPE CopyItemWithTaskBudget(const wchar_t* sourcePath,
                                                     const wchar_t* destinationPath,
                                                     FileSystemFlags flags,
                                                     const FileSystemOptions* options,
                                                     IFileSystemCallback* callback,
                                                     void* cookie,
                                                     IFileSystemTaskTransferBudget* budget) noexcept override;
    HRESULT STDMETHODCALLTYPE CopyItemWithMetadataConsent(const wchar_t* sourcePath,
                                                          const wchar_t* destinationPath,
                                                          FileSystemFlags flags,
                                                          const FileSystemOptions* options,
                                                          IFileSystemCallback* callback,
                                                          void* cookie,
                                                          IFileSystemTaskTransferBudget* budget,
                                                          IFileSystemCopyMetadataConsent* consent) noexcept override;
    HRESULT STDMETHODCALLTYPE MoveItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options = nullptr,
                                       IFileSystemCallback* callback    = nullptr,
                                       void* cookie                     = nullptr) noexcept override;
    HRESULT STDMETHODCALLTYPE MoveItemWithExpectedSource(const wchar_t* sourcePath,
                                                         const wchar_t* destinationPath,
                                                         FileSystemFlags flags,
                                                         const FileSystemOptions* options,
                                                         IFileSystemCallback* callback,
                                                         void* cookie,
                                                         IFileSystemBoundObject* expectedSource) noexcept override;
    HRESULT STDMETHODCALLTYPE DeleteItem(const wchar_t* path,
                                         FileSystemFlags flags,
                                         const FileSystemOptions* options = nullptr,
                                         IFileSystemCallback* callback    = nullptr,
                                         void* cookie                     = nullptr) noexcept override;
    HRESULT STDMETHODCALLTYPE RenameItem(const wchar_t* sourcePath,
                                         const wchar_t* destinationPath,
                                         FileSystemFlags flags,
                                         const FileSystemOptions* options = nullptr,
                                         IFileSystemCallback* callback    = nullptr,
                                         void* cookie                     = nullptr) noexcept override;
    HRESULT STDMETHODCALLTYPE CopyItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options = nullptr,
                                        IFileSystemCallback* callback    = nullptr,
                                        void* cookie                     = nullptr) noexcept override;
    HRESULT STDMETHODCALLTYPE MoveItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options = nullptr,
                                        IFileSystemCallback* callback    = nullptr,
                                        void* cookie                     = nullptr) noexcept override;
    HRESULT STDMETHODCALLTYPE DeleteItems(const wchar_t* const* paths,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options = nullptr,
                                          IFileSystemCallback* callback    = nullptr,
                                          void* cookie                     = nullptr) noexcept override;
    HRESULT STDMETHODCALLTYPE RenameItems(const FileSystemRenamePair* items,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options = nullptr,
                                          IFileSystemCallback* callback    = nullptr,
                                          void* cookie                     = nullptr) noexcept override;

    HRESULT STDMETHODCALLTYPE Search(const FileSystemSearchQuery* query, IFileSystemSearchCallback* callback, void* cookie) noexcept override;

    HRESULT STDMETHODCALLTYPE GetAttributes(const wchar_t* path, unsigned long* fileAttributes) noexcept override;

    HRESULT STDMETHODCALLTYPE CreateFileReader(const wchar_t* path, IFileReader** reader) noexcept override;

    HRESULT STDMETHODCALLTYPE CreateFileWriter(const wchar_t* path, FileSystemFlags flags, IFileWriter** writer) noexcept override;

    HRESULT STDMETHODCALLTYPE GetFileBasicInformation(const wchar_t* path, FileSystemBasicInformation* info) noexcept override;

    HRESULT STDMETHODCALLTYPE SetFileBasicInformation(const wchar_t* path, const FileSystemBasicInformation* info) noexcept override;

    HRESULT STDMETHODCALLTYPE GetItemProperties(const wchar_t* path, const char** jsonUtf8) noexcept override;
    HRESULT STDMETHODCALLTYPE DeleteItemStream(const wchar_t* path, const wchar_t* streamName) noexcept override;

#if defined(ENABLE_TESTS)
    HRESULT STDMETHODCALLTYPE GetRouteFacts(const wchar_t* path,
                                            FileSystemOperation operation,
                                            FileSystemArena* arena,
                                            FileSystemRouteFacts* facts) noexcept override;
    HRESULT STDMETHODCALLTYPE IsTransferPeerAllowed(
        const wchar_t* path, FileSystemOperation operation, FileSystemTransferPeerRole role, const wchar_t* peerPluginId, BOOL* allowed) noexcept override;
#endif

    HRESULT STDMETHODCALLTYPE GetPathCapabilities(const wchar_t* path, FileSystemOperation operation, const char** jsonUtf8) noexcept override;
    HRESULT STDMETHODCALLTYPE BindObject(const wchar_t* path, FileSystemBindFlags flags, IFileSystemBoundObject** bound) noexcept override;
    HRESULT STDMETHODCALLTYPE CapturePublishedDirectoryIdentity(IFileSystemBoundObject* published,
                                                                const wchar_t* path,
                                                                Common::LocalDirectoryMetadata::Identity* identity) noexcept override;
    HRESULT STDMETHODCALLTYPE RestorePublishedDirectoryMetadata(const wchar_t* path,
                                                                const Common::LocalDirectoryMetadata::Identity* identity,
                                                                const FileSystemBasicInformation* info) noexcept override;
    HRESULT STDMETHODCALLTYPE CaptureCorroboratedRenameSource(const wchar_t* path,
                                                              const FileSystemOptions* options,
                                                              IFileSystemCorroboratedRenameSource** source) noexcept override;
    // IFileSystemExpectedOccupantPublication: Replace at a location that opens a file and cannot identify it.
    HRESULT STDMETHODCALLTYPE ReadExpectedOccupant(const wchar_t* path, FileSystemExpectedOccupant* occupant) noexcept override;
    HRESULT STDMETHODCALLTYPE PublishOverExpectedOccupant(IFileSystemBoundObject* ownedStage,
                                                          const wchar_t* finalPath,
                                                          const FileSystemExpectedOccupant* expected,
                                                          FileSystemFlags flags,
                                                          const FileSystemOptions* options,
                                                          FileSystemConditionalMutationResult* result,
                                                          IFileSystemBoundObject** published) noexcept override;
    // I63 B7: the metadata classes of a file this location opens but cannot identify (a Move source).
    HRESULT STDMETHODCALLTYPE ReadUnidentifiedMetadataFeatures(const wchar_t* path,
                                                               const FileSystemOptions* options,
                                                               uint32_t* presentFeatures) noexcept override;
    // I35 R7.3 (D-7.3): only for an object this location opens but cannot identify (no FileIdInfo, or an
    // all-zero id); ResolveDeleteIdentity refuses with ERROR_NOT_SUPPORTED an object BindObject can bind,
    // so a delete by name never replaces exact authority.
    HRESULT STDMETHODCALLTYPE ResolveDeleteIdentity(const wchar_t* path,
                                                    const FileSystemOptions* options,
                                                    FileSystemDeleteIdentity* identity) noexcept override;
    HRESULT STDMETHODCALLTYPE DeleteIfIdentity(const wchar_t* path,
                                               const FileSystemDeleteIdentity* identity,
                                               FileSystemFlags flags,
                                               const FileSystemOptions* options,
                                               IFileSystemCallback* callback,
                                               void* cookie) noexcept override;
    HRESULT STDMETHODCALLTYPE RecycleIfSourceUnchanged(const wchar_t* path,
                                                       const FileSystemBoundObjectSnapshot* expectedObject,
                                                       const FileSystemDeleteIdentity* corroboration,
                                                       __int64 expectedLastWriteTime,
                                                       const FileSystemOptions* options,
                                                       IFileSystemCallback* callback,
                                                       void* cookie) noexcept override;
    HRESULT STDMETHODCALLTYPE CreateExclusiveWriter(const wchar_t* stagePath,
                                                    const FileSystemOptions* options,
                                                    IFileWriter** writer,
                                                    IFileSystemBoundObject** ownedStage) noexcept override;
    HRESULT STDMETHODCALLTYPE CreateExclusiveDirectory(const wchar_t* stagePath,
                                                       const FileSystemOptions* options,
                                                       IFileSystemBoundObject** ownedStage) noexcept override;
    HRESULT STDMETHODCALLTYPE ReadBoundLink(IFileSystemBoundObject* boundLink,
                                            const FileSystemLinkTransform* transform,
                                            const FileSystemOptions* options,
                                            FileSystemLinkInformation* information) noexcept override;
    HRESULT STDMETHODCALLTYPE CreateExclusiveLink(const wchar_t* stagePath,
                                                  const FileSystemLinkInformation* information,
                                                  const FileSystemOptions* options,
                                                  IFileSystemBoundObject** ownedStage) noexcept override;
    HRESULT STDMETHODCALLTYPE GetTransferHints(const wchar_t* path,
                                               FileSystemOperation operationType,
                                               FileSystemTransferEndpoint endpoint,
                                               FileSystemTransferHints* hints) noexcept override;
    HRESULT STDMETHODCALLTYPE GetStorageCharacteristics(const wchar_t* path, FileSystemStorageCharacteristics* characteristics) noexcept override;

protected:
    HRESULT BuildFileSystemRouteDescriptor(const wchar_t* path, FileSystemOperation operation, FileSystemRouteDescriptor& descriptor) noexcept override;

private:
    ~FileSystem();

    struct RecycleSourceExpectation
    {
        const FileSystemBoundObjectSnapshot* object;
        const FileSystemDeleteIdentity* corroboration;
        __int64 lastWriteTime;
    };

    HRESULT DeleteItemImpl(const wchar_t* path,
                           FileSystemFlags flags,
                           const FileSystemOptions* options,
                           IFileSystemCallback* callback,
                           void* cookie,
                           const RecycleSourceExpectation* recycleExpectation) noexcept;

    HRESULT MoveItemImpl(const wchar_t* sourcePath,
                         const wchar_t* destinationPath,
                         FileSystemFlags flags,
                         const FileSystemOptions* options,
                         IFileSystemCallback* callback,
                         void* cookie,
                         IFileSystemBoundObject* expectedSource) noexcept;

    HRESULT CopyItemImpl(const wchar_t* sourcePath,
                         const wchar_t* destinationPath,
                         FileSystemFlags flags,
                         const FileSystemOptions* options,
                         IFileSystemCallback* callback,
                         void* cookie,
                         IFileSystemTaskTransferBudget* budget,
                         IFileSystemCopyMetadataConsent* consent = nullptr) noexcept;

    static constexpr wchar_t kPluginId[]      = L"builtin/file-system";
    static constexpr wchar_t kPluginShortId[] = L"file";
    static constexpr wchar_t kPluginAuthor[]  = L"RedSalamander";
    static constexpr wchar_t kPluginVersion[] = VERSINFO_PLUGIN_VERSION;

    static constexpr char kSchemaJson[] = R"json(
{
    "version": 1,
    "title": "File System",
    "fields": [
    {
      "key": "concurrencyMode",
      "type": "option",
      "label": "Concurrency mode",
      "description": "Auto resolves copy/move and permanent-delete concurrency from storage characteristics at task start. Manual uses the numeric limits below.",
      "default": "auto",
      "options": [
        { "value": "auto", "label": "Auto (storage hints)" },
        { "value": "manual", "label": "Manual (use numeric limits below)" }
      ]
    },
    {
      "key": "copyMoveMaxConcurrency",
      "type": "value",
      "label": "Copy/Move max concurrency",
      "description": "Manual-mode Copy/Move worker budget for selected items and recursive directory contents. 1 disables internal parallelism in Manual mode.",
      "default": 4,
      "min": 1,
      "max": 16
    },
    {
      "key": "deleteMaxConcurrency",
      "type": "value",
      "label": "Delete max concurrency",
      "description": "Maximum number of worker threads used by Delete batch operations (top-level items).",
      "default": 8,
      "min": 1,
      "max": 64
    },
    {
      "key": "deleteRecycleBinMaxConcurrency",
      "type": "value",
      "label": "Delete (Recycle Bin) max concurrency",
      "description": "Maximum concurrency for Recycle Bin deletes. Keep this small to reduce shell overhead.",
      "default": 2,
      "min": 1,
      "max": 16
    },
    {
      "key": "recycleBinBatchSize",
      "type": "value",
      "label": "Recycle Bin batch size",
      "description": "Maximum sibling items grouped into one Recycle Bin shell batch. 1 disables batching.",
      "default": 500,
      "min": 1,
      "max": 1000
    },
    {
      "key": "enumerationSoftMaxBufferMiB",
      "type": "value",
      "label": "Enumeration soft cap (MiB)",
      "description": "Soft cap for the directory enumeration buffer (in MiB). When exceeded, the plugin may grow up to the hard cap as a fallback.",
      "default": 512,
      "min": 1,
      "max": 4095
    },
    {
      "key": "enumerationHardMaxBufferMiB",
      "type": "value",
      "label": "Enumeration hard cap (MiB)",
      "description": "Hard cap for the directory enumeration buffer (in MiB). Must be >= soft cap; exceeding returns ERROR_INSUFFICIENT_BUFFER.",
      "default": 2048,
      "min": 1,
      "max": 4095
    },
    {
      "key": "reparsePointPolicy",
      "type": "option",
      "label": "Reparse points (symlinks/junctions)",
      "description": "When recursively copying/moving directories, preserve each reparse point as a link object or skip it. Targets are never followed.",
      "default": "preserve",
      "options": [
        { "value": "preserve", "label": "Preserve link/reparse object" },
        { "value": "skip", "label": "Skip reparse points" }
      ]
    },
    {
      "key": "searchBackendPreference",
      "type": "option",
      "label": "Search backend preference",
      "description": "Preferred local search backend. Auto chooses the best available backend; unavailable indexed backends fall back to scan.",
      "default": "auto",
      "options": [
        { "value": "auto", "label": "Auto (best available)" },
        { "value": "service", "label": "Prefer Windows service" },
        { "value": "local-index", "label": "Prefer local index" },
        { "value": "scan", "label": "Force scan" }
      ]
    },
    {
      "key": "searchMaxDirectoryWalkers",
      "type": "value",
      "label": "Search max directory walkers",
      "description": "Worker count used by the parallel recursive scan walk for name-only searches. 1 disables the parallel walk.",
      "default": 4,
      "min": 1,
      "max": 8
    }
  ]
}
)json";

    static constexpr FileSystemConcurrencyMode kDefaultConcurrencyMode                 = FileSystemConcurrencyMode::Auto;
    static constexpr unsigned int kDefaultCopyMoveMaxConcurrency                       = 4u;
    static constexpr unsigned int kDefaultDeleteMaxConcurrency                         = 8u;
    static constexpr unsigned int kDefaultDeleteRecycleBinMaxConcurrency               = 2u;
    static constexpr unsigned int kDefaultRecycleBinBatchSize                          = 500u;
    static constexpr unsigned long kDefaultEnumerationSoftMaxBufferMiB                 = 512ul;
    static constexpr unsigned long kDefaultEnumerationHardMaxBufferMiB                 = 2048ul;
    static constexpr FileSystemReparsePointPolicy kDefaultReparsePointPolicy           = FileSystemReparsePointPolicy::Preserve;
    static constexpr FileSystemSearchBackendPreference kDefaultSearchBackendPreference = FileSystemSearchBackendPreference::Auto;
    static constexpr unsigned int kDefaultSearchMaxDirectoryWalkers                    = 4u;

    static constexpr unsigned int kMaxCopyMoveMaxConcurrency         = 16u;
    static constexpr unsigned int kMaxDeleteMaxConcurrency           = 64u;
    static constexpr unsigned int kMaxDeleteRecycleBinMaxConcurrency = 16u;
    static constexpr unsigned int kMaxRecycleBinBatchSize            = 1000u;
    static constexpr unsigned int kMaxSearchMaxDirectoryWalkers      = 8u;

    PluginMetaData _metaData{};

    // Guards configuration/capabilities and other shared state that is mutated during normal operation
    // (Preferences updates, menu/drive info string storage, etc.). File operations capture a snapshot
    // of the relevant settings at the start of each call to avoid holding this lock during IO.
    std::mutex _stateMutex;

    std::string _configurationJson;
    std::string _capabilitiesJson;
    mutable std::mutex _propertiesMutex;
    std::string _lastPropertiesJson;
    struct StorageCharacteristicsCacheEntry final
    {
        std::wstring backingVolumeGuidDevicePath;
        std::wstring driveRoot;
        UINT driveType   = DRIVE_UNKNOWN;
        bool highLatency = false;
        FileSystemStorageCharacteristics characteristics{};
    };

    // One current physical probe per lexical volume root. A fresh backing GUID and route
    // context are checked before reuse; a remount replaces the entry instead of accumulating
    // snapshots for every volume ever assigned to this root.
    std::mutex _storageCharacteristicsMutex;
    std::unordered_map<std::wstring, StorageCharacteristicsCacheEntry> _storageCharacteristicsCache;

    FileSystemConcurrencyMode _concurrencyMode                 = kDefaultConcurrencyMode;
    unsigned int _copyMoveMaxConcurrency                       = kDefaultCopyMoveMaxConcurrency;
    unsigned int _deleteMaxConcurrency                         = kDefaultDeleteMaxConcurrency;
    unsigned int _deleteRecycleBinMaxConcurrency               = kDefaultDeleteRecycleBinMaxConcurrency;
    unsigned int _recycleBinBatchSize                          = kDefaultRecycleBinBatchSize;
    unsigned long _enumerationSoftMaxBufferMiB                 = kDefaultEnumerationSoftMaxBufferMiB;
    unsigned long _enumerationHardMaxBufferMiB                 = kDefaultEnumerationHardMaxBufferMiB;
    FileSystemReparsePointPolicy _reparsePointPolicy           = kDefaultReparsePointPolicy;
    FileSystemSearchBackendPreference _searchBackendPreference = kDefaultSearchBackendPreference;
    unsigned int _searchMaxDirectoryWalkers                    = kDefaultSearchMaxDirectoryWalkers;
    std::shared_ptr<LocalSearchIndexCore::Repository> _searchIndexRepository;
    std::wstring _searchServiceUnavailablePipeName;
    ULONGLONG _searchServiceUnavailableUntilTick = 0u;
#ifdef _DEBUG
    unsigned int _directorySizeDelayMs = 0u;
#endif

    struct MenuEntry
    {
        std::wstring label;
        std::wstring path;
        std::wstring iconPath;
        NavigationMenuItemFlags flags = NAV_MENU_ITEM_FLAG_NONE;
        unsigned int commandId        = 0;
    };

    std::vector<MenuEntry> _menuEntries;
    std::vector<NavigationMenuItem> _menuEntryView;
    INavigationMenuCallback* _navigationMenuCallback = nullptr;
    void* _navigationMenuCallbackCookie              = nullptr;
    std::vector<MenuEntry> _driveMenuEntries;
    std::vector<NavigationMenuItem> _driveMenuEntryView;

    std::wstring _driveDisplayName;
    std::wstring _driveVolumeLabel;
    std::wstring _driveFileSystem;
    DriveInfo _driveInfo{};

    void EnsureRequestedPath(FilesInformation& info, const std::wstring& path) noexcept;

    HRESULT PopulateFilesInformation(FilesInformation& info, const std::wstring& path, unsigned long& bytesWritten, unsigned long& entryCount) noexcept;
    HRESULT PopulateServerShares(FilesInformation& info, std::wstring_view serverName, unsigned long& bytesWritten, unsigned long& entryCount) noexcept;
    HRESULT EnsureEnumeration(FilesInformation& info, const std::wstring& path) noexcept;
    HRESULT StartEnumeration(FilesInformation& info, const std::wstring& path) noexcept;
    HRESULT PopulateBuffer(FilesInformation& info, unsigned long& bytesWritten, unsigned long& entryCount, size_t& lastEntrySize) noexcept;

    HRESULT StartEnumerationWin32(FilesInformation& info, const std::wstring& path) noexcept;
    HRESULT StartEnumerationHandle(FilesInformation& info, const std::wstring& path) noexcept;
    HRESULT FetchNextEntryWin32(FilesInformation& info, WIN32_FIND_DATAW& data) noexcept;
    HRESULT PopulateBufferWin32(FilesInformation& info, unsigned long& bytesWritten, unsigned long& entryCount, size_t& lastEntrySize) noexcept;
    HRESULT PopulateBufferHandle(FilesInformation& info, unsigned long& bytesWritten, unsigned long& entryCount, size_t& lastEntrySize) noexcept;

    class DirectoryWatch;

    std::mutex _watchMutex;
    std::unordered_map<std::wstring, std::unique_ptr<DirectoryWatch>> _directoryWatches;

    std::atomic_ulong _refCount{1};

    void UpdateCapabilitiesJson(std::string_view rootId, bool remoteRoute) noexcept;
};

[[nodiscard]] const char* GetFileSystemStaticConfigurationSchema() noexcept;
