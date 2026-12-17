#pragma once

#include "FileSystem.h"

#include <cstring>
#include <span>
#include <string_view>
#include <type_traits>

// Optional append-only record for GetFileBasicInformation -> SetExpectedReplacement.
// The provider records both values in the same read as the basic facts. Only the
// provider interprets them. Neither a timestamp nor a fresh path lookup is an ID.
namespace FileSystemWriterReplacement
{
struct Observation final
{
    FileSystemBasicInformation basic{.sizeBytes = sizeof(Observation)};
    uint32_t objectBytes   = 0u;
    uint32_t revisionBytes = 0u;
    std::byte token[4096]{};
};
static_assert(std::is_standard_layout_v<Observation> && offsetof(Observation, basic) == 0u);

[[nodiscard]] inline const Observation* Extended(const FileSystemBasicInformation* info) noexcept
{
    return info && info->sizeBytes >= sizeof(Observation) ? reinterpret_cast<const Observation*>(info) : nullptr;
}

[[nodiscard]] inline std::span<const std::byte> Bytes(std::string_view value) noexcept
{
    return std::as_bytes(std::span(value));
}

[[nodiscard]] inline std::span<const std::byte> Bytes(std::wstring_view value) noexcept
{
    return std::as_bytes(std::span(value));
}

template <typename Object, typename Revision>
[[nodiscard]] HRESULT Capture(FileSystemBasicInformation* info, const Object& object, const Revision& revision) noexcept
{
    if (! Extended(info))
        return E_INVALIDARG;
    auto& result         = *reinterpret_cast<Observation*>(info);
    result.objectBytes   = 0u;
    result.revisionBytes = 0u;
    const auto id        = Bytes(object);
    const auto rev       = Bytes(revision);
    // An unversioned S3 object may supply just the ETag. Other providers require an ID as well.
    if (rev.empty() || id.size() > sizeof(result.token) || rev.size() > sizeof(result.token) - id.size())
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    if (! id.empty())
        std::memcpy(result.token, id.data(), id.size());
    std::memcpy(result.token + id.size(), rev.data(), rev.size());
    result.objectBytes   = static_cast<uint32_t>(id.size());
    result.revisionBytes = static_cast<uint32_t>(rev.size());
    return S_OK;
}

template <typename Object, typename Revision>
[[nodiscard]] bool Matches(const FileSystemBasicInformation* info, const Object& object, const Revision& revision) noexcept
{
    const auto* observed = Extended(info);
    if (! observed || ! observed->revisionBytes || observed->objectBytes > sizeof(observed->token) ||
        observed->revisionBytes > sizeof(observed->token) - observed->objectBytes)
        return false;
    const auto id  = Bytes(object);
    const auto rev = Bytes(revision);
    return id.size() == observed->objectBytes && rev.size() == observed->revisionBytes &&
           (id.empty() || std::memcmp(observed->token, id.data(), id.size()) == 0) && std::memcmp(observed->token + id.size(), rev.data(), rev.size()) == 0;
}
} // namespace FileSystemWriterReplacement
