#pragma once

#include "PlugInterfaces/FileSystem.h"

namespace Common::LocalDirectoryMetadata
{
struct Identity final
{
    enum class Proof : uint8_t
    {
        None,
        FileId,
        FileIndex,
    };

    Proof proof                 = Proof::None;
    uint64_t volumeSerialNumber = 0u;
    FILE_ID_128 fileId{};
    uint64_t fileIndex = 0u;
};

// Built-in Local provider only. Capture from the object returned by publication while
// its handle is still open. Keep the identity, without the handle, during traversal.
// A file index is accepted only for restoring basic metadata on that created directory.
interface __declspec(uuid("0a5ec2e1-58a7-42d2-8a08-11bbee8f61bc")) __declspec(novtable) ILocalDirectoryMetadata : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE CapturePublishedDirectoryIdentity(
        IFileSystemBoundObject * published, const wchar_t* path, Identity* identity) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE RestorePublishedDirectoryMetadata(
        const wchar_t* path, const Identity* identity, const FileSystemBasicInformation* info) noexcept = 0;
};
} // namespace Common::LocalDirectoryMetadata
