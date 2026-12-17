#pragma once

#include <cstddef>
#include <cstdint>
#include <cstring>
#include <optional>
#include <span>
#include <string_view>

namespace Common::LocalExtendedAttributes
{
struct FilteredAttributes
{
    size_t bytes               = 0u;
    bool containsKernelRecords = false;
};

// NTFS owns the $Kernel.Purge. cache. User-mode backup must leave this cache to
// Windows while preserving any application attributes in the same backup stream.
// The input is a bounded FILE_FULL_EA_INFORMATION chain. Only use the compacted
// prefix on success. A malformed record is never evidence that attributes are absent.
[[nodiscard]] inline std::optional<FilteredAttributes> FilterNtfsBackup(std::span<std::byte> bytes) noexcept
{
    constexpr size_t header    = 8u;
    bool containsKernelRecords = false;
    size_t read                = 0u;
    size_t written             = 0u;
    size_t last                = 0u;
    while (read < bytes.size())
    {
        const auto entry = bytes.subspan(read);
        if (entry.size() < header + 1u)
            return std::nullopt;

        uint32_t next        = 0u;
        uint16_t valueLength = 0u;
        std::memcpy(&next, entry.data(), sizeof(next));
        std::memcpy(&valueLength, entry.data() + 6u, sizeof(valueLength));
        const size_t nameLength = std::to_integer<uint8_t>(entry[5u]);
        const size_t length     = header + nameLength + 1u + valueLength;
        const size_t stride     = next != 0u ? static_cast<size_t>(next) : entry.size();
        if (nameLength == 0u || stride < length || stride > entry.size() || stride - length > 3u ||
            (next != 0u && (next % 4u != 0u || stride == entry.size())) || entry[header + nameLength] != std::byte{})
            return std::nullopt;

        const std::string_view name(reinterpret_cast<const char*>(entry.data() + header), nameLength);
        if (name.find('\0') != std::string_view::npos)
            return std::nullopt;
        const auto beginsWith = [name](std::string_view prefix) noexcept
        {
            if (name.size() <= prefix.size())
                return false;
            for (size_t index = 0u; index < prefix.size(); ++index)
            {
                const char ch = name[index];
                if ((ch >= 'a' && ch <= 'z' ? ch - 'a' + 'A' : ch) != prefix[index])
                    return false;
            }
            return true;
        };

        if (! beginsWith("$KERNEL.PURGE."))
        {
            containsKernelRecords = containsKernelRecords || beginsWith("$KERNEL.");
            // Records keep their original widths. The next retained record will
            // begin at this record's original NextEntryOffset after compaction.
            last = written;
            if (read != written)
                std::memmove(bytes.data() + written, entry.data(), stride);
            written += stride;
        }
        read += stride;
    }
    if (written != 0u)
    {
        const uint32_t end = 0u;
        std::memcpy(bytes.data() + last, &end, sizeof(end));
    }
    return FilteredAttributes{written, containsKernelRecords};
}
} // namespace Common::LocalExtendedAttributes
