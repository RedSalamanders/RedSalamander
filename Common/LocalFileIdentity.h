#pragma once

#ifndef WIN32_LEAN_AND_MEAN
#define WIN32_LEAN_AND_MEAN
#endif
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <Windows.h>

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <span>

namespace Common::LocalFileIdentity
{
inline constexpr std::array<unsigned char, 8> kPersistentFileIdNamespace{{'R', 'S', 'L', 'F', 'I', 'D', '2', 0}};
inline constexpr std::array<unsigned char, 8> kRetainedHandleNamespace{{'R', 'S', 'L', 'H', 'N', 'D', '1', 0}};

// Existing built-in Local provider object-id representation. Only persistent Win32 identities
// can be matched against an independently held handle. The retained-handle tag is a nonce.
struct LocalObjectIdentityPayload final
{
    std::array<unsigned char, 8> namespaceTag = kPersistentFileIdNamespace;
    uint64_t volumeSerialNumber               = 0;
    FILE_ID_128 fileId{};
};
static_assert(sizeof(LocalObjectIdentityPayload) == 32u);

[[nodiscard]] inline bool IsRetainedHandleIdentity(const LocalObjectIdentityPayload& identity) noexcept
{
    return identity.namespaceTag == kRetainedHandleNamespace;
}

[[nodiscard]] inline bool HasPersistentFileId(const FILE_ID_128& fileId) noexcept
{
    return std::ranges::any_of(fileId.Identifier, [](BYTE value) noexcept { return value != 0u; });
}

[[nodiscard]] inline HRESULT MakePersistentLocalObjectIdentity(const FILE_ID_INFO& fileIdInfo, LocalObjectIdentityPayload& identity) noexcept
{
    identity = {};
    if (fileIdInfo.VolumeSerialNumber == 0u || ! HasPersistentFileId(fileIdInfo.FileId))
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);

    identity.volumeSerialNumber = fileIdInfo.VolumeSerialNumber;
    identity.fileId             = fileIdInfo.FileId;
    return S_OK;
}

[[nodiscard]] inline bool DecodePersistentObjectIdentity(std::span<const std::byte> bytes, LocalObjectIdentityPayload& identity) noexcept
{
    if (bytes.size() != sizeof(identity))
        return false;
    std::memcpy(&identity, bytes.data(), bytes.size());
    return identity.namespaceTag == kPersistentFileIdNamespace && identity.volumeSerialNumber != 0u && HasPersistentFileId(identity.fileId);
}

[[nodiscard]] inline HRESULT QueryExactLocalObjectIdentity(HANDLE file, LocalObjectIdentityPayload& identity) noexcept
{
    identity = {};
    if (file == nullptr || file == INVALID_HANDLE_VALUE)
        return HRESULT_FROM_WIN32(ERROR_INVALID_HANDLE);

    FILE_ID_INFO fileIdInfo{};
    if (! GetFileInformationByHandleEx(file, FileIdInfo, &fileIdInfo, sizeof(fileIdInfo)))
    {
        const DWORD error = GetLastError();
        if (error == ERROR_INVALID_PARAMETER || error == ERROR_INVALID_FUNCTION || error == ERROR_NOT_SUPPORTED)
            return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        return HRESULT_FROM_WIN32(error != ERROR_SUCCESS ? error : ERROR_GEN_FAILURE);
    }
    return MakePersistentLocalObjectIdentity(fileIdInfo, identity);
}

using LocalFileRevision = std::array<int64_t, 4>;

[[nodiscard]] inline HRESULT ReadLocalFileRevision(HANDLE file, int64_t sizeBytes, LocalFileRevision& revision) noexcept
{
    FILE_BASIC_INFO basic{};
    if (! GetFileInformationByHandleEx(file, FileBasicInfo, &basic, sizeof(basic)))
    {
        const DWORD error = GetLastError();
        return HRESULT_FROM_WIN32(error != ERROR_SUCCESS ? error : ERROR_GEN_FAILURE);
    }
    if (basic.ChangeTime.QuadPart <= 0 || basic.LastWriteTime.QuadPart <= 0)
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);

    revision = {basic.CreationTime.QuadPart, basic.LastWriteTime.QuadPart, basic.ChangeTime.QuadPart, sizeBytes};
    return S_OK;
}

[[nodiscard]] inline bool MatchesPersistentFile(HANDLE file,
                                                std::span<const std::byte> expectedIdentity,
                                                std::span<const std::byte> expectedRevision,
                                                uint64_t expectedSize) noexcept
{
    LocalObjectIdentityPayload expected{};
    LocalObjectIdentityPayload current{};
    LARGE_INTEGER size{};
    if (! DecodePersistentObjectIdentity(expectedIdentity, expected) || QueryExactLocalObjectIdentity(file, current) != S_OK ||
        current.volumeSerialNumber != expected.volumeSerialNumber || std::memcmp(&current.fileId, &expected.fileId, sizeof(current.fileId)) != 0 ||
        ! GetFileSizeEx(file, &size) || size.QuadPart < 0 || static_cast<uint64_t>(size.QuadPart) != expectedSize)
        return false;

    if (expectedRevision.empty())
        return true;
    LocalFileRevision revision{};
    return ReadLocalFileRevision(file, size.QuadPart, revision) == S_OK && std::ranges::equal(std::as_bytes(std::span(revision)), expectedRevision);
}
} // namespace Common::LocalFileIdentity
