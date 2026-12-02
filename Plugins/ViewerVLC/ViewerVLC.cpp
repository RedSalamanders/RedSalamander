#include "ViewerVLC.h"

#include <algorithm>
#include <array>
#include <chrono>
#include <cmath>
#include <cstdint>
#include <cwctype>
#include <format>
#include <limits>
#include <optional>
#include <string_view>
#include <utility>
#include <vector>

#include <commdlg.h>
#include <d2d1.h>
#include <d2d1helper.h>
#include <dwmapi.h>
#include <dwrite.h>
#include <shellapi.h>
#include <shlobj_core.h>
#include <winreg.h>

#include <yyjson.h>

#include "Helpers.h"
#include "PathUtils.h"
#include "UriEncoding.h"
#include "ViewerTitleBarTheme.h"
#include "Win32CallbackHelpers.h"
#include "WindowMessages.h"
#include "WindowSizing.h"
#include <DxUi/Typography.h>

#include "resource.h"

extern HINSTANCE g_hInstance;

namespace Typography = DxUi::Typography;

#pragma comment(lib, "Dwmapi.lib")
#pragma comment(lib, "d2d1.lib")
#pragma comment(lib, "dwrite.lib")
#pragma comment(lib, "Shell32.lib")

// libVLC forward declarations (loaded dynamically; no headers required).
struct libvlc_instance_t;
struct libvlc_media_t;
struct libvlc_media_player_t;
using libvlc_time_t = int64_t;

namespace
{
constexpr UINT_PTR kUiTimerId                        = 1;
constexpr UINT kUiTimerIntervalMs                    = 200;
constexpr UINT_PTR kHudAnimTimerId                   = 2;
constexpr UINT kHudAnimIntervalMs                    = 16;
constexpr UINT_PTR kLoadingTimerId                   = 3;
constexpr UINT kLoadingTimerIntervalMs               = 100;
constexpr ULONGLONG kLoadingOverlayDelayMs           = 800;
constexpr int kLoadingSpinnerDotCount                = 12;
constexpr int kLoadingSpinnerOrbitDip                = 19;
constexpr int kLoadingSpinnerDotRadiusDip            = 3;
constexpr int kLoadingSpinnerActiveDotRadiusDip      = 5;
constexpr int kLoadingSpinnerHaloRadiusDip           = 25;
constexpr int kLoadingSpinnerRightInsetDip           = 48;
constexpr int kLoadingSpinnerTopInsetDip             = 28;
constexpr int kLoadingSpinnerTextReserveDip          = 112;
constexpr float kHudDimOpacity                       = 0.18f;
constexpr ULONGLONG kHudIdleDimDelayMs               = 20'000;
constexpr wchar_t kWheelForwardOriginalWndProcProp[] = L"RS.ViewerVLC.WheelForwardOriginalWndProc";
constexpr wchar_t kWheelForwardOwnerProp[]           = L"RS.ViewerVLC.WheelForwardOwner";
constexpr wchar_t kHudGlyphPlay                      = static_cast<wchar_t>(0xE768);
constexpr wchar_t kHudGlyphPause                     = static_cast<wchar_t>(0xE769);
constexpr wchar_t kHudGlyphStop                      = static_cast<wchar_t>(0xE71A);
constexpr wchar_t kHudGlyphSnapshot                  = static_cast<wchar_t>(0xE722);
constexpr wchar_t kHudGlyphVolume                    = static_cast<wchar_t>(0xE767);
constexpr wchar_t kHudGlyphMute                      = static_cast<wchar_t>(0xE74F);
const int kViewerVlcModuleAnchor                     = 0;
std::atomic_uint64_t g_nextViewerVlcWindowIdentity{1};
std::atomic_uint64_t g_asyncResultPostFailures{0};

constexpr char kViewerVlcSchemaJson[] = R"json(
{
  "version": 1,
  "title": "VLC Viewer",
  "fields": [
    {
      "key": "vlcInstallPath",
      "label": "VLC installation folder",
      "type": "text",
      "default": "",
      "browse": "folder",
      "description": "Folder containing vlc.exe and libvlc.dll (typically: C:\\Program Files\\VideoLAN\\VLC)."
    },
    {
      "key": "autoDetectVlc",
      "label": "Auto-detect VLC",
      "type": "bool",
      "default": true,
      "description": "If enabled, the viewer will try common install locations when the path is empty."
    },
    {
      "key": "quiet",
      "label": "Quiet mode",
      "type": "bool",
      "default": true,
      "description": "Reduce VLC logging."
    },
    {
      "key": "defaultPlaybackRatePercent",
      "label": "Default playback speed (%)",
      "type": "value",
      "default": 100,
      "min": 25,
      "max": 400,
      "description": "Applied when a file is opened. 100 = normal speed."
    },
    {
      "key": "fileCachingMs",
      "label": "File caching (ms)",
      "type": "value",
      "default": 300,
      "min": 0,
      "max": 60000,
      "description": "Local file buffer. Increase if playback stutters on slow media."
    },
    {
      "key": "networkCachingMs",
      "label": "Network caching (ms)",
      "type": "value",
      "default": 1000,
      "min": 0,
      "max": 60000,
      "description": "Network stream buffer. Increase for unstable connections."
    },
    {
      "key": "avcodecHw",
      "label": "Hardware decoding",
      "type": "option",
      "default": "any",
      "description": "Decoder acceleration (maps to --avcodec-hw).",
      "options": [
        { "value": "any", "label": "Auto" },
        { "value": "none", "label": "Off" },
        { "value": "dxva2", "label": "DXVA2" },
        { "value": "d3d11va", "label": "D3D11VA" }
      ]
    },
    {
      "key": "audioVisualization",
      "label": "Audio visualization",
      "type": "option",
      "default": "visual",
      "description": "When opening audio-only files, show a visualizer (maps to --audio-visual).",
      "options": [
        { "value": "off", "label": "Off" },
        { "value": "any", "label": "Any visualization" },
        { "value": "projectm", "label": "ProjectM" },
        { "value": "spectrometer", "label": "Spectrometer" },
        { "value": "spectrum", "label": "Spectrum" },
        { "value": "vumeter", "label": "VU Meter" },
        { "value": "goom", "label": "Goom" },
        { "value": "glspectrum", "label": "3D Spectrum" },
        { "value": "visual", "label": "Visual" }
      ]
    },
    {
      "key": "videoOutput",
      "label": "Video output (vout)",
      "type": "text",
      "default": "",
      "description": "Optional override for --vout (example: direct3d11)."
    },
    {
      "key": "audioOutput",
      "label": "Audio output (aout)",
      "type": "text",
      "default": "",
      "description": "Optional override for --aout (example: mmdevice)."
    },
    {
      "key": "extraArgs",
      "label": "Extra VLC arguments",
      "type": "text",
      "default": "",
      "description": "Trusted-user libVLC options (space-separated). Plugin/search/module-loading overrides are rejected. Example: --no-sub-autodetect-file"
    },
    {
      "key": "lastVolumePercent",
      "label": "Last volume (%)",
      "type": "value",
      "default": 100,
      "min": 0,
      "max": 100,
      "description": "Remembered playback volume used when opening the next video."
    },
    {
      "key": "muted",
      "label": "Muted",
      "type": "bool",
      "default": false,
      "description": "Remember whether the VLC viewer was muted when it last saved settings."
    }
  ]
}
)json";

[[nodiscard]] const char* GetViewerVlcStaticConfigurationSchemaImpl() noexcept
{
    return kViewerVlcSchemaJson;
}

template <typename T> [[nodiscard]] bool TryLoadProc(HMODULE module, const char* name, T& out) noexcept
{
#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    out = reinterpret_cast<T>(GetProcAddress(module, name));
#pragma warning(pop)
    return out != nullptr;
}

using Common::Colors::BlendColorRefTruncate;
using Common::Colors::ColorRefFromArgb;
using Common::Colors::ColorRefFromHsvClampedNegativeHueToZero;
using Common::Colors::StableVisualHash32Utf16V1;

#ifdef ENABLE_TESTS
[[nodiscard]] uint32_t OpaqueArgbFromColorRef(COLORREF color) noexcept
{
    return 0xFF000000u | (static_cast<uint32_t>(GetRValue(color)) << 16u) | (static_cast<uint32_t>(GetGValue(color)) << 8u) |
           static_cast<uint32_t>(GetBValue(color));
}
#endif

[[nodiscard]] COLORREF ResolveAccentColor(const ViewerTheme& theme, std::wstring_view seed) noexcept
{
    if (theme.rainbowMode)
    {
        const uint32_t h = StableVisualHash32Utf16V1(seed);
        const float hue  = static_cast<float>(h % 360u);
        const float sat  = theme.darkBase ? 0.70f : 0.55f;
        const float val  = theme.darkBase ? 0.95f : 0.85f;
        return ColorRefFromHsvClampedNegativeHueToZero(hue, sat, val);
    }

    return ColorRefFromArgb(theme.accentArgb);
}

[[nodiscard]] D2D1_COLOR_F ColorFFromColorRef(COLORREF color, float alpha = 1.0f) noexcept
{
    const float r = static_cast<float>(GetRValue(color)) / 255.0f;
    const float g = static_cast<float>(GetGValue(color)) / 255.0f;
    const float b = static_cast<float>(GetBValue(color)) / 255.0f;
    return D2D1::ColorF(r, g, b, alpha);
}

[[nodiscard]] D2D1_RECT_F RectFFromRect(const RECT& rc) noexcept
{
    return D2D1::RectF(static_cast<float>(rc.left), static_cast<float>(rc.top), static_cast<float>(rc.right), static_cast<float>(rc.bottom));
}

struct LoadingSpinnerVisualSpec
{
    int dotCount            = kLoadingSpinnerDotCount;
    float orbitPx           = 0.0f;
    float dotRadiusPx       = 0.0f;
    float activeDotRadiusPx = 0.0f;
    float haloRadiusPx      = 0.0f;
    float rightInsetPx      = 0.0f;
    float topInsetPx        = 0.0f;
    COLORREF accent         = RGB(0, 120, 212);
    bool rainbowMode        = false;
    float rainbowHue        = 0.0f;
    float rainbowSaturation = 0.70f;
    float rainbowValue      = 0.95f;
};

[[nodiscard]] LoadingSpinnerVisualSpec MakeLoadingSpinnerVisualSpec(
    const ViewerTheme* theme, bool themed, UINT dpi, COLORREF accent, std::wstring_view seed) noexcept
{
    const auto px = [&](int dip) noexcept { return std::max(1.0f, static_cast<float>(MulDiv(dip, static_cast<int>(dpi), 96))); };

    LoadingSpinnerVisualSpec spec{};
    spec.orbitPx           = px(kLoadingSpinnerOrbitDip);
    spec.dotRadiusPx       = px(kLoadingSpinnerDotRadiusDip);
    spec.activeDotRadiusPx = px(kLoadingSpinnerActiveDotRadiusDip);
    spec.haloRadiusPx      = px(kLoadingSpinnerHaloRadiusDip);
    spec.rightInsetPx      = px(kLoadingSpinnerRightInsetDip);
    spec.topInsetPx        = px(kLoadingSpinnerTopInsetDip);
    spec.accent            = accent;
    spec.rainbowMode       = themed && theme && theme->rainbowMode != FALSE && theme->highContrast == FALSE;
    if (spec.rainbowMode)
    {
        spec.rainbowHue        = static_cast<float>(StableVisualHash32Utf16V1(seed) % 360u);
        spec.rainbowSaturation = (theme && theme->darkBase != FALSE) ? 0.78f : 0.66f;
        spec.rainbowValue      = (theme && theme->darkBase != FALSE) ? 1.0f : 0.90f;
    }
    return spec;
}

[[nodiscard]] COLORREF ResolveLoadingSpinnerDotColor(const LoadingSpinnerVisualSpec& spec, int dotIndex) noexcept
{
    if (! spec.rainbowMode || spec.dotCount <= 0)
    {
        return spec.accent;
    }

    const float step = 360.0f / static_cast<float>(spec.dotCount);
    float hue        = spec.rainbowHue + (static_cast<float>(dotIndex) * step);
    while (hue >= 360.0f)
    {
        hue -= 360.0f;
    }
    return ColorRefFromHsvClampedNegativeHueToZero(hue, spec.rainbowSaturation, spec.rainbowValue);
}

struct HudLayout
{
    RECT play{};
    RECT stop{};
    RECT snapshot{};
    RECT seekHit{};
    RECT seekTrack{};
    RECT time{};
    RECT speed{};
    RECT volumeMute{};
    RECT volumeHit{};
    RECT volumeTrack{};
};

[[nodiscard]] HudLayout ComputeHudLayout(int width, int height, UINT dpi) noexcept
{
    HudLayout layout{};

    const auto px = [&](int dip) noexcept { return MulDiv(dip, static_cast<int>(dpi), 96); };

    const int inset   = px(12);
    const int gap     = px(10);
    const int btn     = px(36);
    const int timeW   = px(140);
    const int volumeW = px(96);
    const int trackH  = std::max(1, px(6));

    const int y = std::max(0, (height - btn) / 2);

    int x       = inset;
    layout.play = {x, y, x + btn, y + btn};
    x += btn + gap;
    layout.stop = {x, y, x + btn, y + btn};
    x += btn + gap;
    layout.snapshot = {x, y, x + btn, y + btn};
    x += btn + gap;

    int right        = std::max(x, width - inset);
    const int slider = ((right - x) >= (btn + gap + px(64))) ? std::min(volumeW, std::max(px(64), right - x - btn - gap)) : 0;
    if (slider > 0)
    {
        layout.volumeHit   = {std::max(x, right - slider), y, right, y + btn};
        const int trackY   = y + (btn - trackH) / 2;
        layout.volumeTrack = {layout.volumeHit.left + px(8), trackY, layout.volumeHit.right - px(8), trackY + trackH};
        right              = std::max<int>(x, static_cast<int>(layout.volumeHit.left) - gap);
    }

    layout.volumeMute = {std::max(x, right - btn), y, right, y + btn};
    right             = std::max<int>(x, static_cast<int>(layout.volumeMute.left) - gap);

    layout.speed = {std::max(x, right - btn), y, right, y + btn};
    right        = std::max<int>(x, static_cast<int>(layout.speed.left) - gap);

    const bool showTime = (right - x) >= (timeW + px(80));
    if (showTime)
    {
        layout.time = {std::max(x, right - timeW), y, right, y + btn};
        right       = std::max<int>(x, static_cast<int>(layout.time.left) - gap);
    }
    else
    {
        layout.time = {};
    }

    layout.seekHit   = {x, y, std::max(x, right), y + btn};
    const int trackY = y + (btn - trackH) / 2;
    layout.seekTrack = {x, trackY, std::max(x, right), trackY + trackH};

    return layout;
}

[[nodiscard]] std::wstring Utf16FromUtf8(std::string_view text) noexcept
{
    return Common::Strings::Utf16FromUtf8StrictOrEmpty(text);
}

[[nodiscard]] std::string Utf8FromUtf16(std::wstring_view text) noexcept
{
    return Common::Strings::Utf8FromUtf16StrictOrEmpty(text);
}

[[nodiscard]] bool IsRegularFile(const std::filesystem::path& path) noexcept
{
    if (path.empty())
    {
        return false;
    }

    std::error_code ec;
    return std::filesystem::is_regular_file(path, ec);
}

[[nodiscard]] bool IsDirectory(const std::filesystem::path& path) noexcept
{
    if (path.empty())
    {
        return false;
    }

    std::error_code ec;
    return std::filesystem::is_directory(path, ec);
}

[[nodiscard]] std::filesystem::path NormalizeVlcInstallPath(const std::filesystem::path& input) noexcept
{
    if (input.empty())
    {
        return {};
    }

    std::filesystem::path installDir = input;
    if (IsRegularFile(installDir))
    {
        const std::wstring ext = installDir.extension().wstring();
        if (_wcsicmp(ext.c_str(), L".exe") == 0 || _wcsicmp(ext.c_str(), L".dll") == 0)
        {
            installDir = installDir.parent_path();
        }
    }

    std::error_code ec;
    const std::filesystem::path absolute = std::filesystem::absolute(installDir, ec);
    return ec ? std::filesystem::path{} : absolute.lexically_normal();
}

[[nodiscard]] bool IsVlcInstallDir(const std::filesystem::path& path) noexcept
{
    if (path.empty())
    {
        return false;
    }

    return IsRegularFile(path / L"libvlc.dll") && IsRegularFile(path / L"vlc.exe") && IsDirectory(path / L"plugins");
}

[[nodiscard]] std::optional<std::filesystem::path> TryReadRegPath(HKEY root, std::wstring_view subKey, std::wstring_view valueName) noexcept
{
    const std::wstring subKeyStr(subKey);
    const std::wstring valueStr(valueName);
    const wchar_t* valuePtr = valueStr.empty() ? nullptr : valueStr.c_str();

    DWORD type          = 0;
    DWORD bytes         = 0;
    const LSTATUS first = RegGetValueW(root, subKeyStr.c_str(), valuePtr, RRF_RT_REG_SZ | RRF_RT_REG_EXPAND_SZ, &type, nullptr, &bytes);
    if (first != ERROR_SUCCESS || bytes < sizeof(wchar_t))
    {
        return std::nullopt;
    }

    std::wstring buffer(static_cast<size_t>(bytes / sizeof(wchar_t)), L'\0');
    const LSTATUS second = RegGetValueW(root, subKeyStr.c_str(), valuePtr, RRF_RT_REG_SZ | RRF_RT_REG_EXPAND_SZ, &type, buffer.data(), &bytes);
    if (second != ERROR_SUCCESS || bytes < sizeof(wchar_t))
    {
        return std::nullopt;
    }

    const size_t wcharCount = static_cast<size_t>(bytes / sizeof(wchar_t));
    buffer.resize(wcharCount);

    if (! buffer.empty() && buffer.back() == L'\0')
    {
        buffer.pop_back();
    }

    if (buffer.empty())
    {
        return std::nullopt;
    }

    if (type == REG_EXPAND_SZ)
    {
        const DWORD needed = ExpandEnvironmentStringsW(buffer.c_str(), nullptr, 0);
        if (needed > 0 && needed < 32768)
        {
            std::wstring expanded(static_cast<size_t>(needed), L'\0');
            const DWORD written = ExpandEnvironmentStringsW(buffer.c_str(), expanded.data(), needed);
            if (written > 0 && written <= needed)
            {
                if (! expanded.empty() && expanded.back() == L'\0')
                {
                    expanded.pop_back();
                }
                if (! expanded.empty())
                {
                    buffer = std::move(expanded);
                }
            }
        }
    }

    return std::filesystem::path(buffer);
}

[[nodiscard]] std::optional<std::filesystem::path> TryGetKnownFolderPath(REFKNOWNFOLDERID folderId) noexcept
{
    wil::unique_cotaskmem_string path;
    if (FAILED(SHGetKnownFolderPath(folderId, KF_FLAG_DEFAULT, nullptr, path.put())) || ! path || path.get()[0] == L'\0')
    {
        return std::nullopt;
    }
    return std::filesystem::path(path.get());
}

[[nodiscard]] std::optional<std::filesystem::path> AutoDetectVlcInstallDir() noexcept
{
    for (HKEY root : {HKEY_LOCAL_MACHINE, HKEY_CURRENT_USER})
    {
        if (auto p = TryReadRegPath(root, L"SOFTWARE\\VideoLAN\\VLC", L"InstallDir"); p.has_value())
        {
            const std::filesystem::path dir = NormalizeVlcInstallPath(p.value());
            if (IsVlcInstallDir(dir))
            {
                return dir;
            }
        }

        if (auto p = TryReadRegPath(root, L"SOFTWARE\\Wow6432Node\\VideoLAN\\VLC", L"InstallDir"); p.has_value())
        {
            const std::filesystem::path dir = NormalizeVlcInstallPath(p.value());
            if (IsVlcInstallDir(dir))
            {
                return dir;
            }
        }

        if (auto p = TryReadRegPath(root, L"SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\vlc.exe", L""); p.has_value())
        {
            const std::filesystem::path dir = NormalizeVlcInstallPath(p.value());
            if (IsVlcInstallDir(dir))
            {
                return dir;
            }
        }
    }

    if (const auto programFiles = TryGetKnownFolderPath(FOLDERID_ProgramFiles); programFiles.has_value())
    {
        const std::filesystem::path dir = programFiles.value() / L"VideoLAN" / L"VLC";
        if (IsVlcInstallDir(dir))
        {
            return dir;
        }
    }

    if (const auto programFilesX86 = TryGetKnownFolderPath(FOLDERID_ProgramFilesX86); programFilesX86.has_value())
    {
        const std::filesystem::path dir = programFilesX86.value() / L"VideoLAN" / L"VLC";
        if (IsVlcInstallDir(dir))
        {
            return dir;
        }
    }

    return std::nullopt;
}

[[nodiscard]] bool EqualsIgnoreCase(std::wstring_view a, std::wstring_view b) noexcept
{
    if (a.size() != b.size())
    {
        return false;
    }

    for (size_t i = 0; i < a.size(); ++i)
    {
        if (std::towlower(a[i]) != std::towlower(b[i]))
        {
            return false;
        }
    }

    return true;
}

[[nodiscard]] bool IsAudioExtension(std::wstring_view ext) noexcept
{
    static constexpr std::array<std::wstring_view, 11> kAudioExts{{
        L".m4a",
        L".mp3",
        L".aac",
        L".flac",
        L".wav",
        L".ogg",
        L".opus",
        L".wma",
        L".mka",
        L".aif",
        L".aiff",
    }};

    for (const auto& e : kAudioExts)
    {
        if (EqualsIgnoreCase(ext, e))
        {
            return true;
        }
    }

    return false;
}

[[nodiscard]] constexpr char AsciiLower(const char value) noexcept
{
    return value >= 'A' && value <= 'Z' ? static_cast<char>(value + ('a' - 'A')) : value;
}

[[nodiscard]] bool EqualsAsciiIgnoreCase(std::string_view left, std::string_view right) noexcept
{
    if (left.size() != right.size())
    {
        return false;
    }

    for (size_t index = 0; index < left.size(); ++index)
    {
        if (AsciiLower(left[index]) != AsciiLower(right[index]))
        {
            return false;
        }
    }
    return true;
}

[[nodiscard]] bool IsValidVlcModuleToken(std::string_view value, bool allowEmpty) noexcept
{
    if (value.empty())
    {
        return allowEmpty;
    }
    if (value.size() > 64 || value.front() == '-' || value.front() == '.')
    {
        return false;
    }

    return std::ranges::all_of(value, [](const char ch) noexcept {
        return (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z') || (ch >= '0' && ch <= '9') || ch == '_' || ch == '-' || ch == '.';
    });
}

[[nodiscard]] bool IsAllowedAvcodecHardware(std::string_view value) noexcept
{
    static constexpr std::array<std::string_view, 4> kAllowed{{"any", "none", "dxva2", "d3d11va"}};
    return std::ranges::any_of(kAllowed, [value](const std::string_view allowed) noexcept { return EqualsAsciiIgnoreCase(value, allowed); });
}

[[nodiscard]] bool IsAllowedAudioVisualization(std::string_view value) noexcept
{
    static constexpr std::array<std::string_view, 9> kAllowed{
        {"off", "any", "projectm", "spectrometer", "spectrum", "vumeter", "goom", "glspectrum", "visual"}};
    return std::ranges::any_of(kAllowed, [value](const std::string_view allowed) noexcept { return EqualsAsciiIgnoreCase(value, allowed); });
}

[[nodiscard]] bool IsDangerousVlcExtraOption(std::string_view key) noexcept
{
    if (key.size() > 3u && EqualsAsciiIgnoreCase(key.substr(0u, 3u), "no-"))
    {
        key.remove_prefix(3u);
    }

    static constexpr std::array<std::string_view, 32> kDenied{{
        "plugin-path",
        "plugins-cache",
        "reset-plugins-cache",
        "config",
        "vlm-conf",
        "module",
        "intf",
        "extraintf",
        "control",
        "lua",
        "sout",
        "codec",
        "dec-dev",
        "demux",
        "access",
        "stream-filter",
        "video-filter",
        "audio-filter",
        "sub-filter",
        "services-discovery",
        "keystore",
        "input-slave",
        "plugins-scan",
        "ignore-config",
        "http",
        "rc",
        "telnet",
        "sub-source",
        "video-splitter",
        "logfile",
        "file-logging",
        "pidfile",
    }};

    if (EqualsAsciiIgnoreCase(key, "vout") || EqualsAsciiIgnoreCase(key, "aout") || EqualsAsciiIgnoreCase(key, "avcodec-hw") ||
        EqualsAsciiIgnoreCase(key, "audio-visual"))
    {
        return true;
    }

    return std::ranges::any_of(kDenied,
                               [key](const std::string_view denied) noexcept
    {
        if (key.size() < denied.size())
        {
            return false;
        }
        if (! EqualsAsciiIgnoreCase(key.substr(0, denied.size()), denied))
        {
            return false;
        }
        return key.size() == denied.size() || key[denied.size()] == '-';
    });
}

[[nodiscard]] bool ValidateVlcExtraArgument(std::string_view argument) noexcept
{
    if (argument.size() < 3 || argument.size() > 512 || ! argument.starts_with("--"))
    {
        return false;
    }
    if (std::ranges::any_of(argument, [](const char ch) noexcept { return static_cast<unsigned char>(ch) < 0x20u || ch == 0x7f; }))
    {
        return false;
    }

    const size_t equals        = argument.find('=');
    const std::string_view key = argument.substr(2, equals == std::string_view::npos ? std::string_view::npos : equals - 2);
    if (key.empty() || ! std::ranges::all_of(key, [](const char ch) noexcept {
        return (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z') || (ch >= '0' && ch <= '9') || ch == '-';
    }))
    {
        return false;
    }
    return ! IsDangerousVlcExtraOption(key);
}

[[nodiscard]] bool SplitVlcArgs(std::string_view text, std::vector<std::string>& args) noexcept
{
    args.clear();
    if (text.size() > 4096)
    {
        return false;
    }
    std::string current;
    bool inQuotes  = false;
    char quoteChar = '\0';
    bool escaping  = false;

    const auto flush = [&]
    {
        if (! current.empty())
        {
            if (args.size() >= 64)
            {
                return;
            }
            args.push_back(std::move(current));
            current.clear();
        }
    };

    for (const char ch : text)
    {
        const bool isSpace = (ch == ' ') || (ch == '\t') || (ch == '\r') || (ch == '\n');
        if (! inQuotes && isSpace)
        {
            flush();
            continue;
        }

        if (escaping)
        {
            current.push_back(ch);
            escaping = false;
            continue;
        }

        if (inQuotes)
        {
            if (ch == quoteChar)
            {
                inQuotes = false;
                continue;
            }

            if (ch == '\\')
            {
                escaping = true;
                continue;
            }

            current.push_back(ch);
            continue;
        }

        if (ch == '"' || ch == '\'')
        {
            inQuotes  = true;
            quoteChar = ch;
            continue;
        }

        current.push_back(ch);
    }

    if (escaping || inQuotes)
    {
        return false;
    }

    flush();
    if (! current.empty() || args.size() > 64)
    {
        return false;
    }
    return std::ranges::all_of(args, ValidateVlcExtraArgument);
}

[[nodiscard]] bool IsValidVlcConfiguration(const std::string_view avcodecHw,
                                           const std::string_view videoOutput,
                                           const std::string_view audioOutput,
                                           const std::string_view audioVisualization,
                                           const std::string_view extraArgs) noexcept
{
    if (! IsAllowedAvcodecHardware(avcodecHw) || ! IsValidVlcModuleToken(videoOutput, true) || ! IsValidVlcModuleToken(audioOutput, true) ||
        ! IsAllowedAudioVisualization(audioVisualization))
    {
        return false;
    }

    std::vector<std::string> parsed;
    return SplitVlcArgs(extraArgs, parsed);
}

[[nodiscard]] std::wstring FormatDurationMs(libvlc_time_t ms) noexcept
{
    if (ms <= 0)
    {
        return L"--:--";
    }

    const int64_t totalSeconds = ms / 1000;
    const int64_t seconds      = totalSeconds % 60;
    const int64_t minutes      = (totalSeconds / 60) % 60;
    const int64_t hours        = totalSeconds / 3600;

    if (hours > 0)
    {
        return std::format(L"{:d}:{:02d}:{:02d}", hours, minutes, seconds);
    }

    return std::format(L"{:02d}:{:02d}", minutes, seconds);
}

[[nodiscard]] std::wstring FormatPlaybackRate(float rate) noexcept
{
    const float clamped = std::clamp(rate, 0.25f, 4.0f);
    const float r0      = std::round(clamped);
    if (std::fabs(clamped - r0) < 0.001f)
    {
        return std::format(L"{:.0f}×", clamped);
    }

    const float r1 = std::round(clamped * 2.0f) / 2.0f;
    if (std::fabs(clamped - r1) < 0.001f)
    {
        return std::format(L"{:.1f}×", clamped);
    }

    return std::format(L"{:.2f}×", clamped);
}
} // namespace

const char* GetViewerVlcStaticConfigurationSchema() noexcept
{
    return GetViewerVlcStaticConfigurationSchemaImpl();
}

struct VlcState
{
    VlcState()                           = default;
    VlcState(const VlcState&)            = delete;
    VlcState(VlcState&&)                 = delete;
    VlcState& operator=(const VlcState&) = delete;
    VlcState& operator=(VlcState&&)      = delete;
    ~VlcState()                          = default;

    wil::unique_hmodule module;

    libvlc_instance_t*(__cdecl* libvlc_new)(int, const char* const*)                                            = nullptr;
    void(__cdecl* libvlc_retain)(libvlc_instance_t*)                                                            = nullptr;
    void(__cdecl* libvlc_release)(libvlc_instance_t*)                                                           = nullptr;
    libvlc_media_t*(__cdecl* libvlc_media_new_path)(libvlc_instance_t*, const char*)                            = nullptr;
    libvlc_media_t*(__cdecl* libvlc_media_new_location)(libvlc_instance_t*, const char*)                        = nullptr;
    void(__cdecl* libvlc_media_add_option)(libvlc_media_t*, const char*)                                        = nullptr;
    void(__cdecl* libvlc_media_release)(libvlc_media_t*)                                                        = nullptr;
    libvlc_media_player_t*(__cdecl* libvlc_media_player_new_from_media)(libvlc_media_t*)                        = nullptr;
    void(__cdecl* libvlc_media_player_set_media)(libvlc_media_player_t*, libvlc_media_t*)                       = nullptr;
    void(__cdecl* libvlc_media_player_release)(libvlc_media_player_t*)                                          = nullptr;
    void(__cdecl* libvlc_media_player_set_hwnd)(libvlc_media_player_t*, void*)                                  = nullptr;
    int(__cdecl* libvlc_media_player_play)(libvlc_media_player_t*)                                              = nullptr;
    void(__cdecl* libvlc_media_player_pause)(libvlc_media_player_t*)                                            = nullptr;
    void(__cdecl* libvlc_media_player_stop)(libvlc_media_player_t*)                                             = nullptr;
    int(__cdecl* libvlc_media_player_is_playing)(libvlc_media_player_t*)                                        = nullptr;
    libvlc_time_t(__cdecl* libvlc_media_player_get_time)(libvlc_media_player_t*)                                = nullptr;
    void(__cdecl* libvlc_media_player_set_time)(libvlc_media_player_t*, libvlc_time_t)                          = nullptr;
    libvlc_time_t(__cdecl* libvlc_media_player_get_length)(libvlc_media_player_t*)                              = nullptr;
    int(__cdecl* libvlc_media_player_set_rate)(libvlc_media_player_t*, float)                                   = nullptr;
    float(__cdecl* libvlc_media_player_get_rate)(libvlc_media_player_t*)                                        = nullptr;
    int(__cdecl* libvlc_audio_set_volume)(libvlc_media_player_t*, int)                                          = nullptr;
    int(__cdecl* libvlc_audio_get_volume)(libvlc_media_player_t*)                                               = nullptr;
    int(__cdecl* libvlc_video_take_snapshot)(libvlc_media_player_t*, unsigned, const char*, unsigned, unsigned) = nullptr;

    struct InstanceDeleter
    {
        void(__cdecl* release)(libvlc_instance_t*) = nullptr;
        void operator()(libvlc_instance_t* p) const noexcept
        {
            if (p && release)
            {
                release(p);
            }
        }
    };

    struct MediaDeleter
    {
        void(__cdecl* release)(libvlc_media_t*) = nullptr;
        void operator()(libvlc_media_t* p) const noexcept
        {
            if (p && release)
            {
                release(p);
            }
        }
    };

    struct PlayerDeleter
    {
        void(__cdecl* release)(libvlc_media_player_t*) = nullptr;
        void operator()(libvlc_media_player_t* p) const noexcept
        {
            if (p && release)
            {
                release(p);
            }
        }
    };

    std::unique_ptr<libvlc_instance_t, InstanceDeleter> instance{nullptr, {}};
    std::unique_ptr<libvlc_media_t, MediaDeleter> media{nullptr, {}};
    std::unique_ptr<libvlc_media_player_t, PlayerDeleter> player{nullptr, {}};

    // Worker-only: set_media can synchronously stop the old input. This state is
    // exclusively owned by the work item; the UI neither queries nor releases it.
    HRESULT PrepareMedia(const std::filesystem::path& path, std::string_view audioVisualization, std::wstring& error) noexcept
    {
        Debug::Perf::Scope perf(L"viewer.vlc.prepare_media_worker_us");
        if (! instance || ! libvlc_media_new_path || ! libvlc_media_new_location || ! libvlc_media_release || ! libvlc_media_player_new_from_media ||
            ! libvlc_media_player_set_media || ! libvlc_media_player_release)
        {
            error = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_LIBVLC_UNAVAILABLE);
            return E_UNEXPECTED;
        }
        const std::filesystem::path normalizedPath = path.lexically_normal().make_preferred();
        const bool extended    = Common::Paths::IsExtendedWindowsPath(normalizedPath.native()) ||
                                 (normalizedPath.native().size() >= MAX_PATH && Common::Paths::IsFullyAbsoluteWindowsPath(normalizedPath.native()));
        const std::string utf8 = Utf8FromUtf16(extended ? Common::Paths::ToExtendedWin32Path(normalizedPath.native()) : normalizedPath.native());
        if (utf8.empty())
        {
            error = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_UTF8_PATH_FAILED);
            return E_INVALIDARG;
        }
        std::unique_ptr<libvlc_media_t, MediaDeleter> next(nullptr, {libvlc_media_release});
        if (extended)
        {
            const std::string location = std::format("file:///{}", Common::Uri::PercentEncodeBytes(utf8));
            next.reset(libvlc_media_new_location(instance.get(), location.c_str()));
        }
        else
        {
            next.reset(libvlc_media_new_path(instance.get(), utf8.c_str()));
        }
        if (! next)
        {
            error = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_MEDIA_NEW_PATH_FAILED);
            return E_FAIL;
        }
        if (IsAudioExtension(normalizedPath.extension().wstring()) && ! audioVisualization.empty() && audioVisualization != "off")
        {
            const std::string option = std::format(":audio-visual={}", audioVisualization);
            libvlc_media_add_option(next.get(), option.c_str());
        }
        if (player)
        {
            Debug::Perf::Scope switchPerf(L"viewer.vlc.set_media_worker_us");
            libvlc_media_player_set_media(player.get(), next.get());
        }
        else
        {
            player = std::unique_ptr<libvlc_media_player_t, PlayerDeleter>(libvlc_media_player_new_from_media(next.get()), {libvlc_media_player_release});
            if (! player)
            {
                error = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_PLAYER_NEW_FAILED);
                return E_FAIL;
            }
        }
        media = std::move(next);
        return S_OK;
    }

    std::filesystem::path installDir;
    std::string instanceArgsKey;
    std::unique_ptr<VlcState> deferredCleanupNext;
    uint64_t cleanupRequestId      = 0u;
    uint64_t cleanupWindowIdentity = 0u;
#ifdef ENABLE_TESTS
    uint32_t cleanupDelayMs = 0u;
    std::shared_ptr<wil::unique_handle> cleanupReleaseGate;
#endif
};

struct ViewerVLC::VlcLoadSpec
{
    std::filesystem::path installDir;
    std::vector<std::string> argStorage;
    std::string instanceArgsKey;
};

struct ViewerVLC::VlcAsyncLoadResult
{
    VlcAsyncLoadResult()                                     = default;
    VlcAsyncLoadResult(const VlcAsyncLoadResult&)            = delete;
    VlcAsyncLoadResult(VlcAsyncLoadResult&&)                 = delete;
    VlcAsyncLoadResult& operator=(const VlcAsyncLoadResult&) = delete;
    VlcAsyncLoadResult& operator=(VlcAsyncLoadResult&&)      = delete;
    ~VlcAsyncLoadResult()
    {
        for (auto* pending : {&state, &retiredState})
        {
            if (*pending && owner)
            {
                (*pending)->cleanupRequestId      = requestId;
                (*pending)->cleanupWindowIdentity = windowIdentity;
                owner->DeferVlcStateCleanup(std::move(*pending));
            }
        }
    }

    wil::unique_hmodule moduleKeepAlive;
    uint64_t requestId      = 0;
    uint64_t windowIdentity = 0;
    std::filesystem::path path;
    wil::com_ptr<IViewer> self;
    ViewerVLC* owner = nullptr;
    std::unique_ptr<VlcState> state;
    std::unique_ptr<VlcState> retiredState;
    std::wstring error;
    OverlayErrorKind errorKind = OverlayErrorKind::Playback;
    bool mediaSwitch           = false;
    bool initialLoad           = false;
    bool mediaPrepared         = false;
    HRESULT hr                 = E_FAIL;
    uint64_t elapsedUs         = 0;
};

struct ViewerVLC::VlcAsyncLoadWork
{
    VlcAsyncLoadWork()                                   = default;
    VlcAsyncLoadWork(const VlcAsyncLoadWork&)            = delete;
    VlcAsyncLoadWork(VlcAsyncLoadWork&&)                 = delete;
    VlcAsyncLoadWork& operator=(const VlcAsyncLoadWork&) = delete;
    VlcAsyncLoadWork& operator=(VlcAsyncLoadWork&&)      = delete;

    wil::unique_hmodule moduleKeepAlive;
    wil::com_ptr<IViewer> self;
    ViewerVLC* owner        = nullptr;
    HWND hwnd               = nullptr;
    uint64_t requestId      = 0;
    uint64_t windowIdentity = 0;
    std::filesystem::path path;
    ViewerVlcConfig config;
    std::filesystem::path reusableInstallDir;
    std::string reusableInstanceArgsKey;
    bool hasReusableInstance = false;
    std::unique_ptr<VlcState> state;
    std::shared_ptr<std::atomic_bool> canceled;
    bool initialLoad = false;
#ifdef ENABLE_TESTS
    uint32_t delayMs        = 0;
    bool failCompletionPost = false;
    std::shared_ptr<wil::unique_handle> mediaReleaseGate;
#endif
};

struct ViewerVLC::VlcAsyncCloseResult
{
    VlcAsyncCloseResult()                                      = default;
    VlcAsyncCloseResult(const VlcAsyncCloseResult&)            = delete;
    VlcAsyncCloseResult(VlcAsyncCloseResult&&)                 = delete;
    VlcAsyncCloseResult& operator=(const VlcAsyncCloseResult&) = delete;
    VlcAsyncCloseResult& operator=(VlcAsyncCloseResult&&)      = delete;

    wil::unique_hmodule moduleKeepAlive;
    wil::com_ptr<IViewer> self;
    HWND hwnd               = nullptr;
    uint64_t requestId      = 0;
    uint64_t windowIdentity = 0;
    uint64_t elapsedUs      = 0;
};

struct ViewerVLC::VlcAsyncCloseWork
{
    VlcAsyncCloseWork()                                    = default;
    VlcAsyncCloseWork(const VlcAsyncCloseWork&)            = delete;
    VlcAsyncCloseWork(VlcAsyncCloseWork&&)                 = delete;
    VlcAsyncCloseWork& operator=(const VlcAsyncCloseWork&) = delete;
    VlcAsyncCloseWork& operator=(VlcAsyncCloseWork&&)      = delete;

    wil::unique_hmodule moduleKeepAlive;
    wil::com_ptr<IViewer> self;
    ViewerVLC* owner        = nullptr;
    HWND hwnd               = nullptr;
    uint64_t requestId      = 0;
    uint64_t windowIdentity = 0;
    std::unique_ptr<VlcState> state;
#ifdef ENABLE_TESTS
    uint32_t delayMs = 0;
    std::shared_ptr<wil::unique_handle> releaseGate;
    bool failCompletionPost = false;
#endif
};

namespace
{
constexpr DWORD kVlcModuleLoadFlags = LOAD_LIBRARY_SEARCH_DLL_LOAD_DIR | LOAD_LIBRARY_SEARCH_DEFAULT_DIRS;

#ifdef ENABLE_TESTS
void ApplyDebugStopDelay(const uint32_t delayMs, const std::shared_ptr<wil::unique_handle>& releaseGate = {}) noexcept
{
    if (releaseGate && releaseGate->get())
    {
        static_cast<void>(WaitForSingleObject(releaseGate->get(), 30'000u));
    }
    if (delayMs != 0)
    {
        Sleep(delayMs);
    }
}
#endif

void NotifyVlcAsyncFallback(HWND hwnd, const uint64_t windowIdentity) noexcept
{
    if (hwnd == nullptr || windowIdentity == 0u || IsWindow(hwnd) == FALSE)
    {
        return;
    }

    DWORD_PTR ignored = 0u;
    static_cast<void>(
        SendMessageTimeoutW(hwnd, WndMsg::kViewerVlcAsyncFallbackReady, static_cast<WPARAM>(windowIdentity), 0, SMTO_ABORTIFHUNG | SMTO_BLOCK, 100u, &ignored));
}

} // namespace

bool ViewerVLC::EnsureVlcCleanupDispatcher() noexcept
{
    if (_cleanupDispatcherWork)
    {
        return true;
    }

    wil::unique_hmodule modulePin = AcquireModuleReferenceFromAddress(&kViewerVlcModuleAnchor);
    if (! modulePin)
    {
        Debug::Error(L"ViewerVLC: failed to pin the plugin module for the cleanup dispatcher.");
        return false;
    }

    wil::unique_threadpool_work_nowait work(CreateThreadpoolWork(&ViewerVLC::VlcCleanupDispatcherCallback, this, nullptr));
    if (! work)
    {
        Debug::ErrorWithLastError(L"ViewerVLC: CreateThreadpoolWork failed for the cleanup dispatcher.");
        return false;
    }

    _cleanupDispatcherModulePin = std::move(modulePin);
    _cleanupDispatcherWork      = std::move(work);
    return true;
}

void ViewerVLC::ScheduleVlcCleanupDispatcher() noexcept
{
    bool submit = false;
    {
        std::lock_guard lock(_cleanupDispatcherMutex);
        if (! _cleanupDispatcherWork || _cleanupDispatcherScheduled || (_deferredCleanupHead == nullptr && _syntheticCleanupCount == 0u))
        {
            return;
        }

        _cleanupDispatcherScheduled = true;
        AddRef(); // Balanced by the dispatcher callback after it has stopped touching this object.
        submit = true;
    }

    if (submit)
    {
        SubmitThreadpoolWork(_cleanupDispatcherWork.get());
    }
}

void CALLBACK ViewerVLC::VlcCleanupDispatcherCallback(PTP_CALLBACK_INSTANCE instance, void* context, PTP_WORK /*work*/) noexcept
{
    auto* self = static_cast<ViewerVLC*>(context);
    if (self == nullptr)
    {
        return;
    }

    wil::unique_hmodule callbackPin = AcquireModuleReferenceFromAddress(&kViewerVlcModuleAnchor);
    if (! callbackPin)
    {
        std::terminate();
    }
    TransferModulePinToCallbackReturn(instance, callbackPin);

    bool completedAny = false;
    for (;;)
    {
        std::unique_ptr<VlcState> state;
        uint64_t requestId      = 0u;
        uint64_t windowIdentity = 0u;
#ifdef ENABLE_TESTS
        uint32_t delayMs = 0u;
        std::shared_ptr<wil::unique_handle> releaseGate;
#endif
        bool synthetic = false;
        {
            std::lock_guard lock(self->_cleanupDispatcherMutex);
            if (self->_deferredCleanupHead)
            {
                state                      = std::move(self->_deferredCleanupHead);
                self->_deferredCleanupHead = std::move(state->deferredCleanupNext);
                requestId                  = state->cleanupRequestId;
                windowIdentity             = state->cleanupWindowIdentity;
#ifdef ENABLE_TESTS
                delayMs     = state->cleanupDelayMs;
                releaseGate = std::move(state->cleanupReleaseGate);
#endif
            }
            else if (self->_syntheticCleanupCount != 0u)
            {
                --self->_syntheticCleanupCount;
                synthetic      = true;
                requestId      = self->_syntheticCleanupRequestId;
                windowIdentity = self->_syntheticCleanupWindowIdentity;
#ifdef ENABLE_TESTS
                delayMs     = self->_syntheticCleanupDelayMs;
                releaseGate = std::exchange(self->_syntheticCleanupReleaseGate, std::shared_ptr<wil::unique_handle>{});
#endif
            }
            else
            {
                self->_cleanupDispatcherScheduled = false;
                break;
            }
        }

#ifdef ENABLE_TESTS
        ApplyDebugStopDelay(delayMs, releaseGate);
#endif
        const auto startedAt = std::chrono::steady_clock::now();
        if (state && state->player && state->libvlc_media_player_stop)
        {
            state->libvlc_media_player_stop(state->player.get());
        }
        state.reset();

        if (! synthetic)
        {
            static_cast<void>(self->_deferredCleanupCount.fetch_sub(1u, std::memory_order_acq_rel));
        }
        else
        {
            self->_syntheticCleanupPending.store(false, std::memory_order_release);
        }

        self->RecordAsyncFallbackCompletion(
            AsyncFallbackCompletion{.kind = AsyncFallbackKind::Cleanup, .requestId = requestId, .windowIdentity = windowIdentity, .hr = S_OK});
        Debug::Perf::Emit(L"viewer.vlc.cleanup_us",
                          synthetic ? L"dispatcher-synthetic" : L"dispatcher-stop-release",
                          Debug::Perf::ElapsedUs(startedAt),
                          requestId,
                          windowIdentity,
                          S_OK);
        completedAny = true;
    }

    if (completedAny)
    {
        const HWND notifyWindow       = self->_cleanupNotifyWindow.load(std::memory_order_acquire);
        const uint64_t notifyIdentity = self->_cleanupNotifyIdentity.load(std::memory_order_acquire);
        NotifyVlcAsyncFallback(notifyWindow, notifyIdentity);
    }

    static_cast<void>(self->Release());
}

ViewerVLC::ViewerVLC()
{
    _metaId          = L"builtin/viewer-vlc";
    _metaShortId     = L"viewvlc";
    _metaName        = LoadEmbeddedStringResource(g_hInstance, IDS_VIEWERVLC_NAME);
    _metaDescription = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DESCRIPTION);

    _metaData.id          = _metaId.c_str();
    _metaData.shortId     = _metaShortId.c_str();
    _metaData.name        = _metaName.empty() ? nullptr : _metaName.c_str();
    _metaData.description = _metaDescription.empty() ? nullptr : _metaDescription.c_str();
    _metaData.author      = nullptr;
    _metaData.version     = VERSINFO_PLUGIN_VERSION;

    static_cast<void>(SetConfiguration(nullptr));
}

ViewerVLC::~ViewerVLC()
{
    if (_vlc || _deferredCleanupCount.load(std::memory_order_acquire) != 0u || _syntheticCleanupPending.load(std::memory_order_acquire))
    {
        // A libVLC-owning state must only reach destruction through an asynchronous cleanup callback.
        std::terminate();
    }
}

void ViewerVLC::SetHost(IHost* host) noexcept
{
    _hostAlerts = nullptr;

    if (! host)
    {
        return;
    }

    wil::com_ptr_nothrow<IHostAlerts> alerts;
    const HRESULT hr = host->QueryInterface(__uuidof(IHostAlerts), alerts.put_void());
    if (SUCCEEDED(hr) && alerts)
    {
        _hostAlerts = std::move(alerts);
    }
}

HRESULT STDMETHODCALLTYPE ViewerVLC::QueryInterface(REFIID riid, void** ppvObject) noexcept
{
    if (ppvObject == nullptr)
    {
        return E_POINTER;
    }

    *ppvObject = nullptr;

    if (riid == __uuidof(IUnknown) || riid == __uuidof(IViewer))
    {
        *ppvObject = static_cast<IViewer*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IInformations))
    {
        *ppvObject = static_cast<IInformations*>(this);
        AddRef();
        return S_OK;
    }

    return E_NOINTERFACE;
}

ULONG STDMETHODCALLTYPE ViewerVLC::AddRef() noexcept
{
    return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
}

ULONG STDMETHODCALLTYPE ViewerVLC::Release() noexcept
{
    const ULONG refs = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
    if (refs == 0)
    {
        delete this;
    }
    return refs;
}

HRESULT STDMETHODCALLTYPE ViewerVLC::GetMetaData(const PluginMetaData** metaData) noexcept
{
    if (metaData == nullptr)
    {
        return E_POINTER;
    }

    *metaData = &_metaData;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE ViewerVLC::GetConfigurationSchema(const char** schemaJsonUtf8) noexcept
{
    if (schemaJsonUtf8 == nullptr)
    {
        return E_POINTER;
    }

    *schemaJsonUtf8 = GetViewerVlcStaticConfigurationSchema();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE ViewerVLC::SetConfiguration(const char* configurationJsonUtf8) noexcept
{
    std::wstring vlcInstallPath;
    bool autoDetectVlc                  = true;
    bool quiet                          = true;
    uint32_t fileCachingMs              = 300;
    uint32_t networkCachingMs           = 1000;
    uint32_t defaultPlaybackRatePercent = 100;
    std::string avcodecHw               = "any";
    std::string videoOutput;
    std::string audioOutput;
    std::string audioVisualization = "visual";
    std::string extraArgs;
    uint32_t lastVolumePercent = 100;
    bool muted                 = false;

    const auto readClampedUint = [](yyjson_val* value, const uint32_t minimum, const uint32_t maximum, const uint32_t fallback) noexcept
    {
        if (value == nullptr)
        {
            return fallback;
        }
        if (yyjson_is_sint(value))
        {
            const int64_t raw = yyjson_get_sint(value);
            return static_cast<uint32_t>(std::clamp<int64_t>(raw, static_cast<int64_t>(minimum), static_cast<int64_t>(maximum)));
        }
        if (yyjson_is_uint(value))
        {
            const uint64_t raw = yyjson_get_uint(value);
            return static_cast<uint32_t>(std::clamp<uint64_t>(raw, minimum, maximum));
        }
        return fallback;
    };

    if (configurationJsonUtf8 != nullptr && configurationJsonUtf8[0] != '\0')
    {
        yyjson_doc* doc = yyjson_read(configurationJsonUtf8, strlen(configurationJsonUtf8), YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM);
        if (doc)
        {
            auto freeDoc = wil::scope_exit([&] { yyjson_doc_free(doc); });

            yyjson_val* root = yyjson_doc_get_root(doc);
            if (root && yyjson_is_obj(root))
            {
                if (yyjson_val* v = yyjson_obj_get(root, "vlcInstallPath"); v && yyjson_is_str(v))
                {
                    const char* s = yyjson_get_str(v);
                    if (s)
                    {
                        vlcInstallPath = Utf16FromUtf8(s);
                    }
                }

                if (yyjson_val* v = yyjson_obj_get(root, "autoDetectVlc"); v)
                {
                    if (yyjson_is_bool(v))
                    {
                        autoDetectVlc = yyjson_get_bool(v);
                    }
                    else if (yyjson_is_sint(v))
                    {
                        autoDetectVlc = yyjson_get_sint(v) != 0;
                    }
                    else if (yyjson_is_uint(v))
                    {
                        autoDetectVlc = yyjson_get_uint(v) != 0;
                    }
                }

                if (yyjson_val* v = yyjson_obj_get(root, "quiet"); v)
                {
                    if (yyjson_is_bool(v))
                    {
                        quiet = yyjson_get_bool(v);
                    }
                    else if (yyjson_is_sint(v))
                    {
                        quiet = yyjson_get_sint(v) != 0;
                    }
                    else if (yyjson_is_uint(v))
                    {
                        quiet = yyjson_get_uint(v) != 0;
                    }
                }

                if (yyjson_val* v = yyjson_obj_get(root, "fileCachingMs"); v && (yyjson_is_sint(v) || yyjson_is_uint(v)))
                {
                    fileCachingMs = readClampedUint(v, 0u, 60'000u, fileCachingMs);
                }

                if (yyjson_val* v = yyjson_obj_get(root, "networkCachingMs"); v && (yyjson_is_sint(v) || yyjson_is_uint(v)))
                {
                    networkCachingMs = readClampedUint(v, 0u, 60'000u, networkCachingMs);
                }

                if (yyjson_val* v = yyjson_obj_get(root, "defaultPlaybackRatePercent"); v && (yyjson_is_sint(v) || yyjson_is_uint(v)))
                {
                    defaultPlaybackRatePercent = readClampedUint(v, 25u, 400u, defaultPlaybackRatePercent);
                }

                if (yyjson_val* v = yyjson_obj_get(root, "avcodecHw"); v && yyjson_is_str(v))
                {
                    if (const char* s = yyjson_get_str(v); s)
                    {
                        avcodecHw = s;
                    }
                }

                if (yyjson_val* v = yyjson_obj_get(root, "videoOutput"); v && yyjson_is_str(v))
                {
                    if (const char* s = yyjson_get_str(v); s)
                    {
                        videoOutput = s;
                    }
                }

                if (yyjson_val* v = yyjson_obj_get(root, "audioOutput"); v && yyjson_is_str(v))
                {
                    if (const char* s = yyjson_get_str(v); s)
                    {
                        audioOutput = s;
                    }
                }

                if (yyjson_val* v = yyjson_obj_get(root, "audioVisualization"); v && yyjson_is_str(v))
                {
                    if (const char* s = yyjson_get_str(v); s)
                    {
                        audioVisualization = s;
                    }
                }

                if (yyjson_val* v = yyjson_obj_get(root, "extraArgs"); v && yyjson_is_str(v))
                {
                    if (const char* s = yyjson_get_str(v); s)
                    {
                        extraArgs = s;
                    }
                }

                if (yyjson_val* v = yyjson_obj_get(root, "lastVolumePercent"); v && (yyjson_is_sint(v) || yyjson_is_uint(v)))
                {
                    lastVolumePercent = readClampedUint(v, 0u, 100u, lastVolumePercent);
                }

                if (yyjson_val* v = yyjson_obj_get(root, "muted"); v)
                {
                    if (yyjson_is_bool(v))
                    {
                        muted = yyjson_get_bool(v);
                    }
                    else if (yyjson_is_sint(v))
                    {
                        muted = yyjson_get_sint(v) != 0;
                    }
                    else if (yyjson_is_uint(v))
                    {
                        muted = yyjson_get_uint(v) != 0;
                    }
                }
            }
        }
    }

    if (! IsValidVlcConfiguration(avcodecHw, videoOutput, audioOutput, audioVisualization, extraArgs))
    {
        Debug::Warning(L"ViewerVLC: rejected unsafe or malformed VLC option configuration.");
        return E_INVALIDARG;
    }

    _config.vlcInstallPath             = std::filesystem::path(vlcInstallPath);
    _config.autoDetectVlc              = autoDetectVlc;
    _config.quiet                      = quiet;
    _config.fileCachingMs              = fileCachingMs;
    _config.networkCachingMs           = networkCachingMs;
    _config.defaultPlaybackRatePercent = defaultPlaybackRatePercent;
    _config.avcodecHw                  = avcodecHw;
    _config.videoOutput                = videoOutput;
    _config.audioOutput                = audioOutput;
    _config.audioVisualization         = audioVisualization;
    _config.extraArgs                  = extraArgs;
    _config.lastVolumePercent          = lastVolumePercent;
    _config.muted                      = muted;

    _hudRate                = std::clamp(static_cast<float>(_config.defaultPlaybackRatePercent) / 100.0f, 0.25f, 4.0f);
    _hudVolumeValue         = std::clamp<int>(static_cast<int>(_config.lastVolumePercent), 0, 100);
    _hudPreviousVolumeValue = (_hudVolumeValue > 0) ? _hudVolumeValue : 100;
    _hudMuted               = _config.muted;

    return RebuildConfigurationJson();
}

HRESULT STDMETHODCALLTYPE ViewerVLC::GetConfiguration(const char** configurationJsonUtf8) noexcept
{
    if (configurationJsonUtf8 == nullptr)
    {
        return E_POINTER;
    }

    *configurationJsonUtf8 = _configurationJson.empty() ? nullptr : _configurationJson.c_str();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE ViewerVLC::SomethingToSave(BOOL* pSomethingToSave) noexcept
{
    if (pSomethingToSave == nullptr)
    {
        return E_POINTER;
    }

    *pSomethingToSave = ConfigurationDiffersFromDefaults() ? TRUE : FALSE;
    return S_OK;
}

HRESULT ViewerVLC::RebuildConfigurationJson() noexcept
{
    yyjson_mut_doc* doc = yyjson_mut_doc_new(nullptr);
    if (! doc)
    {
        return E_OUTOFMEMORY;
    }

    auto freeDoc = wil::scope_exit([&] { yyjson_mut_doc_free(doc); });

    yyjson_mut_val* root = yyjson_mut_obj(doc);
    if (! root)
    {
        return E_OUTOFMEMORY;
    }
    yyjson_mut_doc_set_root(doc, root);

    const auto addString = [&](const char* key, std::string_view value) noexcept -> bool
    {
        yyjson_mut_val* k = yyjson_mut_strncpy(doc, key, strlen(key));
        yyjson_mut_val* v = yyjson_mut_strncpy(doc, value.data(), value.size());
        return k != nullptr && v != nullptr && yyjson_mut_obj_add(root, k, v);
    };

    const auto addBool = [&](const char* key, bool value) noexcept -> bool
    {
        yyjson_mut_val* k = yyjson_mut_strncpy(doc, key, strlen(key));
        yyjson_mut_val* v = yyjson_mut_bool(doc, value);
        return k != nullptr && v != nullptr && yyjson_mut_obj_add(root, k, v);
    };

    const auto addUint = [&](const char* key, uint32_t value) noexcept -> bool
    {
        yyjson_mut_val* k = yyjson_mut_strncpy(doc, key, strlen(key));
        yyjson_mut_val* v = yyjson_mut_uint(doc, value);
        return k != nullptr && v != nullptr && yyjson_mut_obj_add(root, k, v);
    };

    const std::string installPathUtf8 = Utf8FromUtf16(_config.vlcInstallPath.wstring());
    const bool ok = addString("vlcInstallPath", installPathUtf8) && addBool("autoDetectVlc", _config.autoDetectVlc) && addBool("quiet", _config.quiet) &&
                    addUint("defaultPlaybackRatePercent", _config.defaultPlaybackRatePercent) && addUint("fileCachingMs", _config.fileCachingMs) &&
                    addUint("networkCachingMs", _config.networkCachingMs) && addString("avcodecHw", _config.avcodecHw) &&
                    addString("videoOutput", _config.videoOutput) && addString("audioOutput", _config.audioOutput) &&
                    addString("audioVisualization", _config.audioVisualization) && addString("extraArgs", _config.extraArgs) &&
                    addUint("lastVolumePercent", _config.lastVolumePercent) && addBool("muted", _config.muted);
    if (! ok)
    {
        return E_OUTOFMEMORY;
    }

    yyjson_write_err err{};
    size_t len = 0;
    wil::unique_any<char*, decltype(&::free), ::free> json(yyjson_mut_write_opts(doc, YYJSON_WRITE_NOFLAG, nullptr, &len, &err));
    if (! json || len == 0)
    {
        Debug::Warning(L"ViewerVLC: Failed to serialize configuration JSON: code: {}", err.code);
        _configurationJson = "{}";
        return S_OK;
    }

    _configurationJson.assign(json.get(), len);
    return S_OK;
}

bool ViewerVLC::ConfigurationDiffersFromDefaults() const noexcept
{
    return ! _config.vlcInstallPath.empty() || ! _config.autoDetectVlc || ! _config.quiet || _config.fileCachingMs != 300 || _config.networkCachingMs != 1000 ||
           _config.defaultPlaybackRatePercent != 100 || _config.avcodecHw != "any" || ! _config.videoOutput.empty() || ! _config.audioOutput.empty() ||
           _config.audioVisualization != "visual" || ! _config.extraArgs.empty() || _config.lastVolumePercent != 100 || _config.muted;
}

ATOM ViewerVLC::RegisterWndClass(HINSTANCE instance) noexcept
{
    static ATOM atom = 0;
    if (atom)
    {
        return atom;
    }

    WNDCLASSEXW wc{};
    wc.cbSize        = sizeof(wc);
    wc.style         = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    wc.lpfnWndProc   = &WndProcThunk;
    wc.hInstance     = instance;
    wc.hCursor       = LoadCursorW(nullptr, IDC_ARROW);
    wc.hbrBackground = nullptr;
    wc.lpszClassName = kClassName;
    atom             = RegisterClassExW(&wc);
    if (atom == 0)
    {
        const DWORD lastError = GetLastError();
        if (lastError == ERROR_CLASS_ALREADY_EXISTS)
        {
            atom = 1;
        }
        else
        {
            Debug::ErrorWithLastError(L"ViewerVLC: RegisterClassExW failed.");
        }
    }
    return atom;
}

ATOM ViewerVLC::RegisterVideoClass(HINSTANCE instance) noexcept
{
    static ATOM atom = 0;
    if (atom)
    {
        return atom;
    }

    WNDCLASSEXW wc{};
    wc.cbSize        = sizeof(wc);
    wc.style         = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    wc.lpfnWndProc   = &VideoProcThunk;
    wc.hInstance     = instance;
    wc.hCursor       = LoadCursorW(nullptr, IDC_ARROW);
    wc.hbrBackground = nullptr;
    wc.lpszClassName = kVideoClassName;
    atom             = RegisterClassExW(&wc);
    if (atom == 0)
    {
        const DWORD lastError = GetLastError();
        if (lastError == ERROR_CLASS_ALREADY_EXISTS)
        {
            atom = 1;
        }
        else
        {
            Debug::ErrorWithLastError(L"ViewerVLC: RegisterVideoClass: RegisterClassExW failed.");
        }
    }
    return atom;
}

ATOM ViewerVLC::RegisterOverlayClass(HINSTANCE instance) noexcept
{
    static ATOM atom = 0;
    if (atom)
    {
        return atom;
    }

    WNDCLASSEXW wc{};
    wc.cbSize        = sizeof(wc);
    wc.style         = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    wc.lpfnWndProc   = &OverlayProcThunk;
    wc.hInstance     = instance;
    wc.hCursor       = LoadCursorW(nullptr, IDC_ARROW);
    wc.hbrBackground = nullptr;
    wc.lpszClassName = kOverlayClassName;
    atom             = RegisterClassExW(&wc);
    if (atom == 0)
    {
        const DWORD lastError = GetLastError();
        if (lastError == ERROR_CLASS_ALREADY_EXISTS)
        {
            atom = 1;
        }
        else
        {
            Debug::ErrorWithLastError(L"ViewerVLC: RegisterOverlayClass: RegisterClassExW failed.");
        }
    }
    return atom;
}

ATOM ViewerVLC::RegisterHudClass(HINSTANCE instance) noexcept
{
    static ATOM atom = 0;
    if (atom)
    {
        return atom;
    }

    WNDCLASSEXW wc{};
    wc.cbSize        = sizeof(wc);
    wc.style         = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    wc.lpfnWndProc   = &HudProcThunk;
    wc.hInstance     = instance;
    wc.hCursor       = LoadCursorW(nullptr, IDC_ARROW);
    wc.hbrBackground = nullptr;
    wc.lpszClassName = kHudClassName;
    atom             = RegisterClassExW(&wc);
    if (atom == 0)
    {
        const DWORD lastError = GetLastError();
        if (lastError == ERROR_CLASS_ALREADY_EXISTS)
        {
            atom = 1;
        }
        else
        {
            Debug::ErrorWithLastError(L"ViewerVLC: RegisterHudClass: RegisterClassExW failed.");
        }
    }
    return atom;
}

ATOM ViewerVLC::RegisterSeekPreviewClass(HINSTANCE instance) noexcept
{
    static ATOM atom = 0;
    if (atom)
    {
        return atom;
    }

    WNDCLASSEXW wc{};
    wc.cbSize        = sizeof(wc);
    wc.style         = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc   = &SeekPreviewProcThunk;
    wc.hInstance     = instance;
    wc.hCursor       = LoadCursorW(nullptr, IDC_ARROW);
    wc.hbrBackground = nullptr;
    wc.lpszClassName = kSeekPreviewClassName;
    atom             = RegisterClassExW(&wc);
    if (atom == 0)
    {
        const DWORD lastError = GetLastError();
        if (lastError == ERROR_CLASS_ALREADY_EXISTS)
        {
            atom = 1;
        }
        else
        {
            Debug::ErrorWithLastError(L"ViewerVLC: RegisterSeekPreviewClass: RegisterClassExW failed.");
        }
    }
    return atom;
}

LRESULT CALLBACK ViewerVLC::WndProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    ViewerVLC* self = reinterpret_cast<ViewerVLC*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (! self && msg == WM_NCCREATE)
    {
        const auto* cs = reinterpret_cast<const CREATESTRUCTW*>(lp);
        self           = reinterpret_cast<ViewerVLC*>(cs ? cs->lpCreateParams : nullptr);
        if (self)
        {
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        }
    }

    if (self)
    {
        return self->WndProc(hwnd, msg, wp, lp);
    }

    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT CALLBACK ViewerVLC::VideoProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    ViewerVLC* self = reinterpret_cast<ViewerVLC*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (! self && msg == WM_NCCREATE)
    {
        const auto* cs = reinterpret_cast<const CREATESTRUCTW*>(lp);
        self           = reinterpret_cast<ViewerVLC*>(cs ? cs->lpCreateParams : nullptr);
        if (self)
        {
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        }
    }

    if (self)
    {
        return self->VideoProc(hwnd, msg, wp, lp);
    }

    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT CALLBACK ViewerVLC::HudProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    ViewerVLC* self = reinterpret_cast<ViewerVLC*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (! self && msg == WM_NCCREATE)
    {
        const auto* cs = reinterpret_cast<const CREATESTRUCTW*>(lp);
        self           = reinterpret_cast<ViewerVLC*>(cs ? cs->lpCreateParams : nullptr);
        if (self)
        {
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        }
    }

    if (self)
    {
        return self->HudProc(hwnd, msg, wp, lp);
    }

    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT CALLBACK ViewerVLC::OverlayProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    ViewerVLC* self = reinterpret_cast<ViewerVLC*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (! self && msg == WM_NCCREATE)
    {
        const auto* cs = reinterpret_cast<const CREATESTRUCTW*>(lp);
        self           = reinterpret_cast<ViewerVLC*>(cs ? cs->lpCreateParams : nullptr);
        if (self)
        {
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        }
    }

    if (self)
    {
        return self->OverlayProc(hwnd, msg, wp, lp);
    }

    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT CALLBACK ViewerVLC::SeekPreviewProcThunk(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    ViewerVLC* self = reinterpret_cast<ViewerVLC*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (! self && msg == WM_NCCREATE)
    {
        const auto* cs = reinterpret_cast<const CREATESTRUCTW*>(lp);
        self           = reinterpret_cast<ViewerVLC*>(cs ? cs->lpCreateParams : nullptr);
        if (self)
        {
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        }
    }

    if (self)
    {
        return self->SeekPreviewProc(hwnd, msg, wp, lp);
    }

    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT CALLBACK ViewerVLC::WheelForwardProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    auto* self = reinterpret_cast<ViewerVLC*>(GetPropW(hwnd, kWheelForwardOwnerProp));
    if (msg == WM_MOUSEWHEEL && self)
    {
        self->OnSurfaceMouseWheel(wp);
        return 0;
    }

    if (msg == WM_NCDESTROY)
    {
        const WNDPROC originalWndProc = RedSalamander::Win32Callback::GetStoredWndProc(hwnd, kWheelForwardOriginalWndProcProp);
        if (self)
        {
            std::erase(self->_wheelForwardedChildren, hwnd);
        }

        if (originalWndProc)
        {
            const auto currentWndProc = reinterpret_cast<WNDPROC>(GetWindowLongPtrW(hwnd, GWLP_WNDPROC));
            if (currentWndProc == &ViewerVLC::WheelForwardProc)
            {
                static_cast<void>(RedSalamander::Win32Callback::SetWindowLongPtrNoThrow(hwnd, GWLP_WNDPROC, reinterpret_cast<LONG_PTR>(originalWndProc)));
            }
        }
        RemovePropW(hwnd, kWheelForwardOriginalWndProcProp);
        RemovePropW(hwnd, kWheelForwardOwnerProp);

        return originalWndProc ? RedSalamander::Win32Callback::CallWindowProcNoThrow(originalWndProc, hwnd, msg, wp, lp) : DefWindowProcW(hwnd, msg, wp, lp);
    }

    return RedSalamander::Win32Callback::CallStoredWndProc(hwnd, kWheelForwardOriginalWndProcProp, msg, wp, lp);
}

LRESULT ViewerVLC::WndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    switch (msg)
    {
        case WM_CREATE: OnCreate(hwnd); return 0;
        case WM_SIZE: OnSize(LOWORD(lp), HIWORD(lp)); return 0;
        case WndMsg::kViewerVlcAsyncOpenComplete:
        {
            auto result = TakeMessagePayload<VlcAsyncLoadResult>(hwnd, msg, lp);
            OnAsyncVlcLoadComplete(std::move(result));
            return 0;
        }
        case WndMsg::kViewerVlcAsyncCloseComplete:
        {
            auto result = TakeMessagePayload<VlcAsyncCloseResult>(hwnd, msg, lp);
            OnAsyncVlcCloseComplete(std::move(result));
            return 0;
        }
        case WndMsg::kViewerVlcAsyncFallbackReady:
            if (static_cast<uint64_t>(wp) == _windowIdentity)
            {
                DrainAsyncFallbackCompletions();
            }
            return 0;
#ifdef ENABLE_TESTS
        case WndMsg::kViewerVlcDebugGetSnapshot:
        {
            auto* snapshot = reinterpret_cast<WndMsg::ViewerVlcDebugSnapshot*>(lp);
            if (! snapshot)
            {
                return FALSE;
            }

            *snapshot                = {};
            snapshot->loadingActive  = _loadingUiActive;
            snapshot->loadingVisible = _loadingUiVisible;
            snapshot->missingVisible = _missingUiVisible;
            static_cast<void>(wcsncpy_s(snapshot->overlayTitle, GetOverlayTitleText().c_str(), _TRUNCATE));
            static_cast<void>(wcsncpy_s(snapshot->overlayBody, GetOverlayBodyText().c_str(), _TRUNCATE));
            snapshot->overlayOffersDownload       = ! GetOverlayLinkUrl().empty();
            snapshot->hasVideoChild               = _hVideo && IsWindow(_hVideo.get()) != FALSE;
            snapshot->vlcModuleLoaded             = _vlc && _vlc->module;
            snapshot->vlcInstanceLoaded           = _vlc && _vlc->instance;
            snapshot->vlcPlayerCreated            = _vlc && _vlc->player;
            snapshot->vlcInstanceIdentity         = _vlc ? reinterpret_cast<uintptr_t>(_vlc->instance.get()) : 0u;
            snapshot->vlcPlayerIdentity           = _vlc ? reinterpret_cast<uintptr_t>(_vlc->player.get()) : 0u;
            snapshot->mediaSwitchPending          = _mediaSwitchInFlight;
            snapshot->mediaSwitchRestartRequested = _mediaSwitchRestartRequested;
            snapshot->mediaSwitchCoalesced        = _mediaSwitchCoalesced;
            snapshot->hudStopAvailable            = snapshot->vlcPlayerCreated || _pendingLoadWorkCount != 0u;
            snapshot->hudStopFocused              = _hudFocus == HudPart::Stop;
            if (snapshot->hasVideoChild)
            {
                const LONG_PTR style               = GetWindowLongPtrW(_hVideo.get(), GWL_STYLE);
                snapshot->videoChildIsChildWindow  = (style & WS_CHILD) != 0;
                snapshot->videoChildParentIsViewer = GetParent(_hVideo.get()) == _hWnd.get();
            }
            snapshot->muted    = _hudMuted;
            snapshot->volume   = _hudVolumeValue;
            snapshot->timeMs   = _hudTimeMs;
            snapshot->lengthMs = _hudLengthMs;
            if (_hHud)
            {
                static_cast<void>(EnsureHudDirect2D(_hHud.get()));
            }
            snapshot->hudButtonsUseFilledButtonStyle = true;
            snapshot->hudIconsUseIconFont            = _hudIconFormat != nullptr;
            snapshot->playPauseIconGlyph             = GetHudPlayPauseGlyph();
            snapshot->stopIconGlyph                  = kHudGlyphStop;
            snapshot->snapshotIconGlyph              = kHudGlyphSnapshot;
            snapshot->volumeIconUsesIconFont         = _hudIconFormat != nullptr;
            snapshot->volumeIconGlyph                = GetHudVolumeGlyph();

            if (_loadingUiActive || _loadingUiVisible)
            {
                const UINT dpi               = _hMissingOverlay ? GetDpiForWindow(_hMissingOverlay.get()) : (_hWnd ? GetDpiForWindow(_hWnd.get()) : 96u);
                const bool themed            = _hasTheme && ! _theme.highContrast;
                const std::wstring_view seed = _currentPath.empty() ? std::wstring_view(L"ViewerVLC") : std::wstring_view(_currentPath.native());
                const COLORREF accent        = themed ? ResolveAccentColor(_theme, seed) : GetSysColor(COLOR_HIGHLIGHT);
                const LoadingSpinnerVisualSpec spinner    = MakeLoadingSpinnerVisualSpec(_hasTheme ? &_theme : nullptr, themed, dpi, accent, seed);
                snapshot->loadingSpinnerUsesRainbow       = spinner.rainbowMode;
                snapshot->loadingSpinnerDotCount          = spinner.dotCount;
                snapshot->loadingSpinnerOrbitPx           = static_cast<LONG>(std::lround(spinner.orbitPx));
                snapshot->loadingSpinnerDotRadiusPx       = static_cast<LONG>(std::lround(spinner.dotRadiusPx));
                snapshot->loadingSpinnerActiveDotRadiusPx = static_cast<LONG>(std::lround(spinner.activeDotRadiusPx));
                snapshot->loadingSpinnerFirstDotArgb      = OpaqueArgbFromColorRef(ResolveLoadingSpinnerDotColor(spinner, 0));
                snapshot->loadingSpinnerSecondDotArgb     = OpaqueArgbFromColorRef(ResolveLoadingSpinnerDotColor(spinner, 1));
            }

            snapshot->windowIdentity              = _windowIdentity;
            snapshot->loadRequestId               = _asyncOpenGeneration;
            snapshot->pendingLoadWorkCount        = _pendingLoadWorkCount;
            snapshot->initialLoadInFlight         = _initialLoadInFlight;
            snapshot->initialLoadRestartRequested = _initialLoadRestartRequested;
            snapshot->initialLoadCoalesced        = _initialLoadCoalesced;
            snapshot->loadQueueAccepted           = _loadQueueAccepted;
            snapshot->loadQueueRejected           = _loadQueueRejected;
            snapshot->staleLoadResults            = _staleLoadResults;
            snapshot->cleanupCompletions          = _cleanupCompletions;
            snapshot->deferredCleanupCount =
                _deferredCleanupCount.load(std::memory_order_acquire) + (_syntheticCleanupPending.load(std::memory_order_acquire) ? 1u : 0u);
            snapshot->cleanupDeferrals          = _cleanupDeferrals.load(std::memory_order_acquire);
            snapshot->cleanupSubmitFailures     = _cleanupSubmitFailures;
            snapshot->cleanupAllocationFailures = _cleanupAllocationFailures;
            snapshot->asyncResultPostFailures   = g_asyncResultPostFailures.load(std::memory_order_acquire);
            snapshot->loadPostFallbacks         = _loadPostFallbacks;
            snapshot->cleanupPostFallbacks      = _cleanupPostFallbacks;
            snapshot->closePending              = _closePending;

            const SIZE snapshotSize  = ComputeSnapshotSize();
            snapshot->snapshotWidth  = snapshotSize.cx;
            snapshot->snapshotHeight = snapshotSize.cy;

            RECT hudClient{};
            if (_hWnd && GetClientRect(_hWnd.get(), &hudClient) != 0)
            {
                const int hudW                = std::max<LONG>(0, hudClient.right - hudClient.left);
                const int hudH                = MulDiv(64, static_cast<int>(GetDpiForWindow(_hWnd.get())), 96);
                const HudLayout layout        = ComputeHudLayout(hudW, hudH, GetDpiForWindow(_hWnd.get()));
                snapshot->hasVolumeMuteButton = ! IsRectEmpty(&layout.volumeMute);
                snapshot->hasVolumeSlider     = ! IsRectEmpty(&layout.volumeHit) && ! IsRectEmpty(&layout.volumeTrack);
            }
            return TRUE;
        }
        case WndMsg::kViewerVlcDebugForceLoadingVisible:
            SetMissingUiVisible(false, {});
            SetLoadingUiVisible(true);
            _loadingStartedTick = GetTickCount64() - (kLoadingOverlayDelayMs + 1);
            OnTimer(kLoadingTimerId);
            return TRUE;
        case WndMsg::kViewerVlcDebugSetPlaybackState:
        {
            const auto* state = reinterpret_cast<const WndMsg::ViewerVlcDebugPlaybackState*>(lp);
            if (! state)
            {
                return FALSE;
            }
            if (state->presentHudForKeyboardFixture)
            {
                // Optional libVLC availability must not race the retained HUD's
                // keyboard fixture. All async UI producers must have retired first.
                if (_pendingLoadWorkCount != 0u || _pendingCloseCleanupCount != 0u || _closePending || _mediaSwitchInFlight)
                    return FALSE;
                SetLoadingUiVisible(false);
                SetMissingUiVisible(false, {});
            }
            _hudLengthMs            = std::max<int64_t>(0, state->lengthMs);
            _hudTimeMs              = (_hudLengthMs > 0) ? std::clamp<int64_t>(state->timeMs, 0, _hudLengthMs) : std::max<int64_t>(0, state->timeMs);
            _hudDragTimeMs          = _hudTimeMs;
            _hudVolumeValue         = std::clamp(state->volume, 0, 100);
            _hudPreviousVolumeValue = (_hudVolumeValue > 0) ? _hudVolumeValue : 100;
            _hudMuted               = state->muted;
            PersistVolumeState();
            if (_hHud)
            {
                InvalidateRect(_hHud.get(), nullptr, FALSE);
            }
            return TRUE;
        }
        case WndMsg::kViewerVlcDebugWheel:
        {
            const auto* wheel = reinterpret_cast<const WndMsg::ViewerVlcDebugWheel*>(lp);
            if (! wheel)
            {
                return FALSE;
            }
            SeekByWheel(wheel->wheelDelta, wheel->shift, wheel->ctrl);
            return TRUE;
        }
        case WndMsg::kViewerVlcDebugToggleMute: ToggleMute(); return TRUE;
        case WndMsg::kViewerVlcDebugWheelVideoChild:
        {
            const auto* wheel = reinterpret_cast<const WndMsg::ViewerVlcDebugWheel*>(lp);
            if (! wheel || ! DebugEnsureWheelVideoChild())
            {
                return FALSE;
            }

            const WPARAM wheelParam =
                MAKEWPARAM((wheel->shift ? MK_SHIFT : 0) | (wheel->ctrl ? MK_CONTROL : 0), static_cast<WORD>(static_cast<short>(wheel->wheelDelta)));
            SendMessageW(_debugWheelVideoChild.get(), WM_MOUSEWHEEL, wheelParam, 0);
            return TRUE;
        }
        case WndMsg::kViewerVlcDebugSetStopDelay:
        {
            const auto* delay = reinterpret_cast<const WndMsg::ViewerVlcDebugStopDelay*>(lp);
            if (! delay)
            {
                return FALSE;
            }

            std::shared_ptr<wil::unique_handle> releaseGate;
            if (delay->releaseGate)
            {
                wil::unique_handle duplicate;
                const HANDLE process = GetCurrentProcess();
                if (DuplicateHandle(process, delay->releaseGate, process, duplicate.put(), SYNCHRONIZE, FALSE, 0u) == FALSE)
                {
                    return FALSE;
                }
                releaseGate = std::make_shared<wil::unique_handle>(std::move(duplicate));
            }

            _debugStopDelayMs     = std::min<uint32_t>(delay->delayMs, 10'000u);
            _debugStopReleaseGate = std::move(releaseGate);
            return TRUE;
        }
        case WndMsg::kViewerVlcDebugSetAsyncControl:
        {
            const auto* control = reinterpret_cast<const WndMsg::ViewerVlcDebugAsyncControl*>(lp);
            if (! control)
            {
                return FALSE;
            }

            std::shared_ptr<wil::unique_handle> mediaGate;
            if (control->mediaSwitchReleaseGate)
            {
                wil::unique_handle duplicate;
                const HANDLE process = GetCurrentProcess();
                if (! DuplicateHandle(process, control->mediaSwitchReleaseGate, process, duplicate.put(), SYNCHRONIZE, FALSE, 0u))
                    return FALSE;
                mediaGate = std::make_shared<wil::unique_handle>(std::move(duplicate));
            }

            _debugLoadDelayMs                 = std::min<uint32_t>(control->loadDelayMs, 10'000u);
            _debugFailNextLoadSubmit          = control->failNextLoadSubmit;
            _debugFailNextLoadCompletionPost  = control->failNextLoadCompletionPost;
            _debugFailNextCloseCompletionPost = control->failNextCloseCompletionPost;
            _debugFailNextCleanupSubmit       = control->failNextCleanupSubmit;
            _debugFailNextCleanupAllocation   = control->failNextCleanupAllocation;
            _debugMediaSwitchReleaseGate      = std::move(mediaGate);
            _debugFailNextMediaSubmit         = control->failNextMediaSubmit;
            _debugFailNextMediaCompletionPost = control->failNextMediaCompletionPost;
            return TRUE;
        }
#endif
        case WM_GETMINMAXINFO:
            if (auto* info = reinterpret_cast<MINMAXINFO*>(lp))
            {
                Common::WindowSizing::ApplyMinimumClientTrackSizeForDips(hwnd, *info, 360, 240);
            }
            return 0;
        case WM_SETFOCUS:
            if (TryRestoreFocusFromEmbeddedSetFocus(wp))
            {
                return 0;
            }
            if (! _embeddedMode && _hVideo)
            {
                SetFocus(_hVideo.get());
            }
            return 0;
        case WM_TIMER: OnTimer(static_cast<UINT_PTR>(wp)); return 0;
        case WM_KEYDOWN:
            if (wp == VK_ESCAPE)
            {
                if (_isFullscreen)
                {
                    SetFullscreen(false);
                }
                else
                {
                    static_cast<void>(Close());
                }
                return 0;
            }
            break;
        case WM_MOUSEWHEEL: OnSurfaceMouseWheel(wp); return 0;
        case WM_NCACTIVATE: ApplyTitleBarTheme(wp != FALSE); return DefWindowProcW(hwnd, msg, wp, lp);
        case WM_LBUTTONDBLCLK: ToggleFullscreen(); return 0;
        case WM_PAINT:
        {
            PAINTSTRUCT ps{};
            wil::unique_hdc_paint hdc = wil::BeginPaint(hwnd, &ps);
            if (hdc)
            {
                HBRUSH brush = _backgroundBrush ? _backgroundBrush.get() : GetSysColorBrush(COLOR_WINDOW);
                FillRect(hdc.get(), &ps.rcPaint, brush);
            }
            return 0;
        }
        case WM_ERASEBKGND: return 1;
        case WM_CLOSE: static_cast<void>(Close()); return 0;
        case WM_NCDESTROY: return OnNcDestroy(hwnd, wp, lp);
        default: break;
    }

    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT ViewerVLC::VideoProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    switch (msg)
    {
        case WM_SETFOCUS:
            if (TryRestoreFocusFromEmbeddedSetFocus(wp))
            {
                return 0;
            }
            break;
        case WM_LBUTTONDOWN:
            _hudLastActivityTick = 0;
            if (_hHud)
            {
                UpdateHudOpacityTarget(_hHud.get(), true);
            }
            if (! _embeddedMode)
            {
                SetFocus(hwnd);
            }
            return 0;
        case WM_LBUTTONDBLCLK: ToggleFullscreen(); return 0;
        case WM_MOUSEWHEEL: OnSurfaceMouseWheel(wp); return 0;
        case WM_PARENTNOTIFY:
        {
            const UINT childMsg = LOWORD(wp);
            if (childMsg == WM_LBUTTONDBLCLK)
            {
                ToggleFullscreen();
                return 0;
            }
            if (childMsg == WM_LBUTTONDOWN)
            {
                const POINT pt      = {static_cast<int>(static_cast<short>(LOWORD(lp))), static_cast<int>(static_cast<short>(HIWORD(lp)))};
                const ULONGLONG now = GetTickCount64();
                const UINT maxDelay = GetDoubleClickTime();
                const int dx        = (pt.x >= _videoLastClickPos.x) ? (pt.x - _videoLastClickPos.x) : (_videoLastClickPos.x - pt.x);
                const int dy        = (pt.y >= _videoLastClickPos.y) ? (pt.y - _videoLastClickPos.y) : (_videoLastClickPos.y - pt.y);
                const int maxDx     = GetSystemMetrics(SM_CXDOUBLECLK);
                const int maxDy     = GetSystemMetrics(SM_CYDOUBLECLK);

                if (_videoLastClickTick != 0 && now >= _videoLastClickTick && (now - _videoLastClickTick) <= maxDelay && dx <= maxDx && dy <= maxDy)
                {
                    _videoLastClickTick = 0;
                    ToggleFullscreen();
                    return 0;
                }

                _videoLastClickTick = now;
                _videoLastClickPos  = pt;
            }
            break;
        }
        case WM_KEYDOWN:
        {
            const UINT vkey = static_cast<UINT>(wp);

            if (vkey == VK_ESCAPE)
            {
                if (_isFullscreen)
                {
                    SetFullscreen(false);
                }
                else
                {
                    static_cast<void>(Close());
                }
                return 0;
            }

            if ((GetKeyState(VK_MENU) & 0x8000) != 0)
            {
                break;
            }

            const bool ctrl  = (GetKeyState(VK_CONTROL) & 0x8000) != 0;
            const bool shift = (GetKeyState(VK_SHIFT) & 0x8000) != 0;

            const auto markActivity = [&]
            {
                _hudLastActivityTick = GetTickCount64();
                if (_hHud)
                {
                    UpdateHudOpacityTarget(_hHud.get(), true);
                    InvalidateRect(_hHud.get(), nullptr, FALSE);
                }
            };

            if (vkey == VK_TAB)
            {
                if (_hHud && IsWindowVisible(_hHud.get()) != 0)
                {
                    SetFocus(_hHud.get());
                    markActivity();
                    return 0;
                }
                break;
            }

            if (vkey == VK_RETURN || vkey == VK_SPACE)
            {
                TogglePlayPause();
                markActivity();
                return 0;
            }

            if (! ctrl)
            {
                const int stepVolume = 5;
                switch (vkey)
                {
                    case VK_UP:
                        SetVolume(_hudVolumeValue + stepVolume);
                        markActivity();
                        return 0;
                    case VK_DOWN:
                        SetVolume(_hudVolumeValue - stepVolume);
                        markActivity();
                        return 0;
                    default: break;
                }

                const int64_t len       = _hudLengthMs;
                const int64_t stepSmall = (len > 0) ? std::max<int64_t>(1000, len / 200) : 5000;
                const int64_t stepLarge = (len > 0) ? std::max<int64_t>(5000, len / 20) : 30'000;
                const int64_t step      = shift ? stepLarge : stepSmall;

                switch (vkey)
                {
                    case VK_LEFT:
                        SeekRelativeMs(-step);
                        markActivity();
                        return 0;
                    case VK_RIGHT:
                        SeekRelativeMs(step);
                        markActivity();
                        return 0;
                    case VK_PRIOR:
                        SeekRelativeMs(-stepLarge);
                        markActivity();
                        return 0;
                    case VK_NEXT:
                        SeekRelativeMs(stepLarge);
                        markActivity();
                        return 0;
                    case VK_HOME:
                        SeekAbsoluteMs(0);
                        markActivity();
                        return 0;
                    case VK_END:
                        if (len > 0)
                        {
                            SeekAbsoluteMs(len);
                            markActivity();
                            return 0;
                        }
                        break;
                    default: break;
                }
            }
            break;
        }
        case WM_ERASEBKGND: return 1;
        case WM_PAINT:
        {
            PAINTSTRUCT ps{};
            wil::unique_hdc_paint hdc = wil::BeginPaint(hwnd, &ps);
            if (hdc)
            {
                FillRect(hdc.get(), &ps.rcPaint, reinterpret_cast<HBRUSH>(GetStockObject(BLACK_BRUSH)));
            }
            return 0;
        }
        case WM_NCDESTROY: SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0); return DefWindowProcW(hwnd, msg, wp, lp);
        default: break;
    }

    return DefWindowProcW(hwnd, msg, wp, lp);
}

LRESULT ViewerVLC::HudProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    switch (msg)
    {
        case WM_GETDLGCODE: return DLGC_WANTARROWS | DLGC_WANTTAB | DLGC_WANTCHARS;
        case WM_SIZE: OnHudSize(hwnd, LOWORD(lp), HIWORD(lp)); return 0;
        case WM_TIMER:
            if (wp == kHudAnimTimerId)
            {
                OnHudTimer(hwnd);
                return 0;
            }
            break;
        case WM_MOUSEMOVE:
        {
            const POINT pt = {static_cast<int>(static_cast<short>(LOWORD(lp))), static_cast<int>(static_cast<short>(HIWORD(lp)))};
            OnHudMouseMove(hwnd, pt);
            return 0;
        }
        case WM_MOUSELEAVE: OnHudMouseLeave(hwnd); return 0;
        case WM_LBUTTONDOWN:
        {
            const POINT pt = {static_cast<int>(static_cast<short>(LOWORD(lp))), static_cast<int>(static_cast<short>(HIWORD(lp)))};
            OnHudLButtonDown(hwnd, pt);
            return 0;
        }
        case WM_LBUTTONUP:
        {
            const POINT pt = {static_cast<int>(static_cast<short>(LOWORD(lp))), static_cast<int>(static_cast<short>(HIWORD(lp)))};
            OnHudLButtonUp(hwnd, pt);
            return 0;
        }
        case WM_LBUTTONDBLCLK:
        {
            const POINT pt = {static_cast<int>(static_cast<short>(LOWORD(lp))), static_cast<int>(static_cast<short>(HIWORD(lp)))};
            if (HitTestHud(hwnd, pt) == HudPart::None)
            {
                ToggleFullscreen();
                return 0;
            }
            break;
        }
        case WM_KEYDOWN: OnHudKeyDown(hwnd, static_cast<UINT>(wp)); return 0;
        case WM_MOUSEWHEEL: OnHudMouseWheel(hwnd, wp); return 0;
        case WM_SETFOCUS:
            if (TryRestoreFocusFromEmbeddedSetFocus(wp))
            {
                return 0;
            }
            _hudLastActivityTick = GetTickCount64();
            UpdateHudOpacityTarget(hwnd, true);
            return 0;
        case WM_KILLFOCUS: OnHudKillFocus(hwnd); return 0;
        case WM_PAINT: OnHudPaint(hwnd); return 0;
        case WM_ERASEBKGND: return 1;
        default: break;
    }

    return DefWindowProcW(hwnd, msg, wp, lp);
}

bool ViewerVLC::TryRestoreFocusFromEmbeddedSetFocus(WPARAM previousFocusParam) noexcept
{
    if (! _embeddedMode)
    {
        return false;
    }

    const auto isExternalFocusTarget = [this](HWND hwnd) noexcept
    { return hwnd != nullptr && IsWindow(hwnd) != FALSE && (_hWnd == nullptr || (hwnd != _hWnd.get() && IsChild(_hWnd.get(), hwnd) == FALSE)); };

    HWND focusTarget = isExternalFocusTarget(_embeddedFocusReturnWindow) ? _embeddedFocusReturnWindow : reinterpret_cast<HWND>(previousFocusParam);
    if (isExternalFocusTarget(focusTarget))
    {
        SetFocus(focusTarget);
    }
    return true;
}

LRESULT ViewerVLC::OverlayProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    switch (msg)
    {
        case WM_SIZE: OnOverlaySize(hwnd, LOWORD(lp), HIWORD(lp)); return 0;
        case WM_PAINT: OnOverlayPaint(hwnd); return 0;
        case WM_LBUTTONDBLCLK: ToggleFullscreen(); return 0;
        case WM_MOUSEWHEEL: OnSurfaceMouseWheel(wp); return 0;
        case WM_MOUSEMOVE:
        {
            const POINT pt = {static_cast<int>(static_cast<short>(LOWORD(lp))), static_cast<int>(static_cast<short>(HIWORD(lp)))};
            OnOverlayMouseMove(hwnd, pt);
            return 0;
        }
        case WM_MOUSELEAVE: OnOverlayMouseLeave(hwnd); return 0;
        case WM_LBUTTONUP:
        {
            const POINT pt = {static_cast<int>(static_cast<short>(LOWORD(lp))), static_cast<int>(static_cast<short>(HIWORD(lp)))};
            OnOverlayLButtonUp(hwnd, pt);
            return 0;
        }
        case WM_SETCURSOR:
        {
            const LRESULT handled = OnOverlaySetCursor(hwnd);
            if (handled != FALSE)
            {
                return handled;
            }
            return DefWindowProcW(hwnd, msg, wp, lp);
        }
        case WM_ERASEBKGND: return 1;
        default: return DefWindowProcW(hwnd, msg, wp, lp);
    }
}

LRESULT ViewerVLC::SeekPreviewProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) noexcept
{
    switch (msg)
    {
        case WM_SIZE: OnSeekPreviewSize(hwnd, LOWORD(lp), HIWORD(lp)); return 0;
        case WM_PAINT: OnSeekPreviewPaint(hwnd); return 0;
        case WM_MOUSEWHEEL: OnSurfaceMouseWheel(wp); return 0;
        case WM_ERASEBKGND: return 1;
        case WM_NCHITTEST: return HTTRANSPARENT;
        case WM_NCDESTROY: SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0); return DefWindowProcW(hwnd, msg, wp, lp);
        default: return DefWindowProcW(hwnd, msg, wp, lp);
    }
}

void ViewerVLC::OnCreate(HWND hwnd) noexcept
{
    InitPostedPayloadWindow(hwnd);
    _cleanupNotifyWindow.store(hwnd, std::memory_order_release);
    _cleanupNotifyIdentity.store(_windowIdentity, std::memory_order_release);

    if (RegisterVideoClass(g_hInstance))
    {
        _hVideo.reset(CreateWindowExW(
            0, kVideoClassName, nullptr, WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS, 0, 0, 0, 0, hwnd, nullptr, g_hInstance, this));
    }

    if (! _hVideo)
    {
        _hVideo.reset(CreateWindowExW(
            0, L"Static", nullptr, WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS | SS_BLACKRECT, 0, 0, 0, 0, hwnd, nullptr, g_hInstance, nullptr));
    }

    if (RegisterHudClass(g_hInstance))
    {
        _hHud.reset(CreateWindowExW(0, kHudClassName, nullptr, WS_CHILD | WS_VISIBLE | WS_TABSTOP, 0, 0, 0, 0, hwnd, nullptr, g_hInstance, this));
    }

    if (RegisterOverlayClass(g_hInstance))
    {
        _hMissingOverlay.reset(CreateWindowExW(0, kOverlayClassName, nullptr, WS_CHILD | WS_CLIPSIBLINGS, 0, 0, 0, 0, hwnd, nullptr, g_hInstance, this));
    }

    if (RegisterSeekPreviewClass(g_hInstance))
    {
        _hSeekPreview.reset(CreateWindowExW(0, kSeekPreviewClassName, nullptr, WS_CHILD | WS_CLIPSIBLINGS, 0, 0, 0, 0, hwnd, nullptr, g_hInstance, this));
    }

    CreateOrUpdateWindowBackgroundBrush();
    ApplyTitleBarTheme(true);

    SetMissingUiVisible(false, {});
}

void ViewerVLC::OnDestroy() noexcept
{
    ++_asyncOpenGeneration;
    CancelPendingMediaOpen();
    SetLoadingUiVisible(false);
    if (! _destroyingAfterCleanup)
    {
        if (_vlc)
        {
            RetireVlcStateAsync(std::move(_vlc), false);
        }
#ifdef ENABLE_TESTS
        else if (_debugStopDelayMs != 0u || _debugStopReleaseGate)
        {
            if (! TryQueueVlcStateCleanup(_vlc))
            {
                DeferSyntheticVlcCleanup();
            }
        }
#endif
    }

    if (! _closeNotificationSent)
    {
        _closeNotificationSent = true;
        NotifyViewerClosed();
    }
}

LRESULT ViewerVLC::OnNcDestroy(HWND hwnd, WPARAM wp, LPARAM lp) noexcept
{
    _cleanupNotifyWindow.store(nullptr, std::memory_order_release);
    _cleanupNotifyIdentity.store(0u, std::memory_order_release);
    OnDestroy();
    static_cast<void>(DrainPostedPayloadsForWindow(hwnd));

#ifdef ENABLE_TESTS
    _debugWheelVideoChild.release();
#endif
    RemoveVideoChildWheelForwarding();
    _hVideo.release();
    _hHud.release();
    _hMissingOverlay.release();
    _hSeekPreview.release();
    _hWnd.release();
    SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);

    _overlayLinkRect      = {};
    _overlayLinkHot       = false;
    _overlayTrackingMouse = false;
    _overlayDetails.clear();

    _backgroundBrush.reset();
    _backgroundColor = CLR_INVALID;

    _hudHot                 = HudPart::None;
    _hudPressed             = HudPart::None;
    _hudFocus               = HudPart::PlayPause;
    _hudTrackingMouse       = false;
    _hudSeekDragging        = false;
    _hudVolumeDragging      = false;
    _hudOpacity             = 1.0f;
    _hudTargetOpacity       = 1.0f;
    _hudAnimTimerId         = 0;
    _hudVolumeValue         = 100;
    _hudPreviousVolumeValue = 100;
    _hudMuted               = false;
    _hudTimeMs              = 0;
    _hudLengthMs            = 0;
    _hudPlaying             = false;
    _hudDragTimeMs          = 0;

    _hudRenderTarget.reset();
    _hudTextFormat.reset();
    _hudMonoFormat.reset();
    _hudIconFormat.reset();

    _overlayRenderTarget.reset();
    _overlayTitleFormat.reset();
    _overlayBodyFormat.reset();
    _overlayLinkFormat.reset();
    _overlayTextDpi = 0;

    _hudDWriteFactory.reset();
    _hudD2DFactory.reset();

    _loadingTimerId              = 0;
    _loadingUiActive             = false;
    _loadingUiVisible            = false;
    _loadingStartedTick          = 0;
    _windowIdentity              = 0;
    _closePending                = false;
    _destroyingAfterCleanup      = false;
    _pendingLoadWorkCount        = 0;
    _initialLoadInFlight         = false;
    _initialLoadRestartRequested = false;
    _pendingInitialLoadPath.clear();
    _mediaSwitchInFlight  = false;
    _mediaSwitchRequestId = 0u;
    _mediaSwitchCanceled.reset();
    _pendingCloseCleanupCount = 0;
    {
        std::lock_guard lock(_asyncFallbackMutex);
        _asyncFallbackLoadCount     = 0;
        _asyncFallbackCleanupCount  = 0;
        _asyncFallbackNewestLoad    = {};
        _asyncFallbackNewestCleanup = {};
    }

    Release();
    return DefWindowProcW(hwnd, WM_NCDESTROY, wp, lp);
}

void ViewerVLC::OnSize(UINT width, UINT height) noexcept
{
    if (! _hWnd)
    {
        return;
    }

    Layout(_hWnd.get(), width, height);
}

HRESULT STDMETHODCALLTYPE ViewerVLC::Open(const ViewerOpenContext* context) noexcept
{
    if (! context || context->sizeBytes < sizeof(ViewerOpenContext) || ! context->focusedPath || context->focusedPath[0] == L'\0')
    {
        Debug::Error(L"ViewerVLC: Open called with an invalid context (focusedPath missing).");
        return E_INVALIDARG;
    }

    if (_closePending)
    {
        return HRESULT_FROM_WIN32(ERROR_BUSY);
    }

    if (! EnsureVlcCleanupDispatcher())
    {
        return E_OUTOFMEMORY;
    }

    const std::filesystem::path path(context->focusedPath);
    _currentPath = path;

    const bool embeddedMode   = IsEmbeddedOpen(*context);
    const HWND embeddedParent = embeddedMode ? context->ownerWindow : nullptr;
    if (embeddedMode && (embeddedParent == nullptr || IsWindow(embeddedParent) == FALSE))
    {
        Debug::Error(L"ViewerVLC: embedded Open requires a valid ownerWindow parent.");
        return E_INVALIDARG;
    }
    const HWND embeddedFocusReturnWindow = embeddedMode ? GetFocus() : nullptr;
    if (ShouldRecreateViewerWindow(embeddedMode, embeddedParent))
    {
        static_cast<void>(Close());
        if (_hWnd)
        {
            return HRESULT_FROM_WIN32(ERROR_BUSY);
        }
    }
    _embeddedFocusReturnWindow = embeddedFocusReturnWindow;

    if (! _hWnd)
    {
        if (! RegisterWndClass(g_hInstance))
        {
            return E_FAIL;
        }

        RECT ownerRect{};
        int x = CW_USEDEFAULT;
        int y = CW_USEDEFAULT;
        int w = 900;
        int h = 700;
        if (embeddedMode)
        {
            RECT client{};
            if (GetClientRect(embeddedParent, &client) == 0)
            {
                const DWORD lastError = Debug::ErrorWithLastError(L"ViewerVLC: GetClientRect failed for embedded preview parent.");
                return HRESULT_FROM_WIN32(lastError);
            }
            x = 0;
            y = 0;
            w = std::max(1L, client.right - client.left);
            h = std::max(1L, client.bottom - client.top);
        }
        else if (context->ownerWindow && GetWindowRect(context->ownerWindow, &ownerRect) != 0)
        {
            x = ownerRect.left;
            y = ownerRect.top;
            w = std::max(1L, ownerRect.right - ownerRect.left);
            h = std::max(1L, ownerRect.bottom - ownerRect.top);
        }

        const std::wstring caption = embeddedMode ? std::wstring{} : LoadStringResource(g_hInstance, IDS_VIEWERVLC_WINDOW_CAPTION);
        const DWORD style          = embeddedMode ? (WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS) : (WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN);
        _windowIdentity            = g_nextViewerVlcWindowIdentity.fetch_add(1, std::memory_order_relaxed);
        _closeNotificationSent     = false;
        _destroyingAfterCleanup    = false;
        HWND window = CreateWindowExW(0, kClassName, caption.c_str(), style, x, y, w, h, embeddedMode ? embeddedParent : nullptr, nullptr, g_hInstance, this);
        if (! window)
        {
            _windowIdentity       = 0;
            const DWORD lastError = Debug::ErrorWithLastError(L"ViewerVLC: CreateWindowExW failed.");
            return HRESULT_FROM_WIN32(lastError);
        }

        _hWnd.reset(window);
        _embeddedMode = embeddedMode;
        CreateOrUpdateWindowBackgroundBrush();
        if (! embeddedMode)
        {
            ApplyTitleBarTheme(true);
        }

        AddRef(); // Self-reference for window lifetime (released in WM_NCDESTROY)
        ShowWindow(_hWnd.get(), embeddedMode ? SW_SHOWNA : SW_SHOWNORMAL);
        if (! embeddedMode)
        {
            static_cast<void>(SetForegroundWindow(_hWnd.get()));
        }
    }
    else
    {
        if (_embeddedMode)
        {
            RECT client{};
            if (embeddedParent != nullptr && GetClientRect(embeddedParent, &client) != 0)
            {
                SetWindowPos(_hWnd.get(),
                             nullptr,
                             0,
                             0,
                             std::max(1L, client.right - client.left),
                             std::max(1L, client.bottom - client.top),
                             SWP_NOZORDER | SWP_NOACTIVATE);
            }
            ShowWindow(_hWnd.get(), SW_SHOWNA);
        }
        else
        {
            ShowWindow(_hWnd.get(), SW_SHOWNORMAL);
            static_cast<void>(SetForegroundWindow(_hWnd.get()));
        }
    }

    if (_hWnd && ! _embeddedMode)
    {
        SetWindowTextW(_hWnd.get(),
                       std::format(L"{} - {}", _currentPath.filename().wstring(), LoadStringResource(g_hInstance, IDS_VIEWERVLC_WINDOW_CAPTION)).c_str());
        ApplyTitleBarTheme(GetForegroundWindow() == _hWnd.get());
    }

    static_cast<void>(StartPlayback(_currentPath));
    return S_OK;
}

HRESULT STDMETHODCALLTYPE ViewerVLC::Close() noexcept
{
    AddRef();
    const auto releaseSelf = wil::scope_exit([&]() noexcept { Release(); });
    BeginDeferredClose();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE ViewerVLC::SetTheme(const ViewerTheme* theme) noexcept
{
    if (! theme || theme->sizeBytes < sizeof(ViewerTheme))
    {
        return E_INVALIDARG;
    }

    _theme    = *theme;
    _hasTheme = true;

    if (_hWnd)
    {
        CreateOrUpdateWindowBackgroundBrush();
        ApplyTitleBarTheme(GetForegroundWindow() == _hWnd.get());
        InvalidateRect(_hWnd.get(), nullptr, TRUE);
    }
    if (_hMissingOverlay)
    {
        InvalidateRect(_hMissingOverlay.get(), nullptr, TRUE);
    }
    if (_hHud)
    {
        InvalidateRect(_hHud.get(), nullptr, TRUE);
    }

    return S_OK;
}

void ViewerVLC::ApplyTitleBarTheme(bool windowActive) noexcept
{
    if (! _hasTheme || ! _hWnd)
    {
        return;
    }

    const std::wstring_view seed = _currentPath.empty() ? std::wstring_view(L"title") : std::wstring_view(_currentPath.native());
    RedSalamander::ViewerChrome::ApplyTitleBarTheme(_hWnd.get(), _theme, windowActive, seed);
}

void ViewerVLC::CreateOrUpdateWindowBackgroundBrush() noexcept
{
    const COLORREF desired = (_hasTheme && ! _theme.highContrast) ? ColorRefFromArgb(_theme.backgroundArgb) : GetSysColor(COLOR_WINDOW);
    if (_backgroundBrush && _backgroundColor == desired)
    {
        return;
    }

    _backgroundColor = desired;
    _backgroundBrush.reset(CreateSolidBrush(desired));
    if (! _backgroundBrush)
    {
        _backgroundColor = CLR_INVALID;
    }
}

void ViewerVLC::TogglePlayPause() noexcept
{
    if (! _vlc || ! _vlc->player)
    {
        return;
    }

    const bool playing = _vlc->libvlc_media_player_is_playing && (_vlc->libvlc_media_player_is_playing(_vlc->player.get()) != 0);

    if (playing)
    {
        if (_vlc->libvlc_media_player_pause)
        {
            _vlc->libvlc_media_player_pause(_vlc->player.get());
        }
    }
    else
    {
        if (_vlc->libvlc_media_player_play)
        {
            static_cast<void>(_vlc->libvlc_media_player_play(_vlc->player.get()));
        }
    }

    UpdatePlaybackUi();
}

void ViewerVLC::StopCommand() noexcept
{
    StopPlayback();
}

void ViewerVLC::SeekAbsoluteMs(int64_t timeMs) noexcept
{
    if (! _vlc || ! _vlc->player || ! _vlc->libvlc_media_player_set_time)
    {
        if (_hudLengthMs > 0)
        {
            const int64_t clamped = std::clamp<int64_t>(timeMs, 0, _hudLengthMs);
            _hudTimeMs            = clamped;
            _hudDragTimeMs        = clamped;
            if (_hHud)
            {
                InvalidateRect(_hHud.get(), nullptr, FALSE);
            }
        }
        return;
    }

    int64_t length = 0;
    if (_vlc->libvlc_media_player_get_length)
    {
        length = static_cast<int64_t>(_vlc->libvlc_media_player_get_length(_vlc->player.get()));
    }

    const int64_t clamped = (length > 0) ? std::clamp<int64_t>(timeMs, 0, length) : std::max<int64_t>(0, timeMs);
    _vlc->libvlc_media_player_set_time(_vlc->player.get(), static_cast<libvlc_time_t>(clamped));
    _hudTimeMs     = clamped;
    _hudDragTimeMs = clamped;
    UpdatePlaybackUi();
}

void ViewerVLC::SeekRelativeMs(int64_t deltaMs) noexcept
{
    SeekAbsoluteMs(_hudTimeMs + deltaMs);
}

void ViewerVLC::SetVolume(int volume) noexcept
{
    _hudVolumeValue = std::clamp(volume, 0, 100);
    if (_hudVolumeValue > 0)
    {
        _hudPreviousVolumeValue = _hudVolumeValue;
        _hudMuted               = false;
    }
    ApplyVolumeToPlayer();
    PersistVolumeState();
    if (_hHud)
    {
        UpdateHudOpacityTarget(_hHud.get(), false);
        InvalidateRect(_hHud.get(), nullptr, TRUE);
    }
}

void ViewerVLC::ApplyVolumeToPlayer() noexcept
{
    if (_vlc && _vlc->player && _vlc->libvlc_audio_set_volume)
    {
        static_cast<void>(_vlc->libvlc_audio_set_volume(_vlc->player.get(), _hudMuted ? 0 : _hudVolumeValue));
    }
}

void ViewerVLC::ToggleMute() noexcept
{
    if (_hudMuted)
    {
        _hudMuted = false;
        if (_hudVolumeValue == 0)
        {
            _hudVolumeValue = std::clamp(_hudPreviousVolumeValue, 1, 100);
        }
    }
    else
    {
        if (_hudVolumeValue > 0)
        {
            _hudPreviousVolumeValue = _hudVolumeValue;
        }
        _hudMuted = true;
    }

    ApplyVolumeToPlayer();
    PersistVolumeState();
    if (_hHud)
    {
        UpdateHudOpacityTarget(_hHud.get(), false);
        InvalidateRect(_hHud.get(), nullptr, TRUE);
    }
}

void ViewerVLC::PersistVolumeState() noexcept
{
    _config.lastVolumePercent = static_cast<uint32_t>(std::clamp(_hudVolumeValue, 0, 100));
    _config.muted             = _hudMuted;
    static_cast<void>(RebuildConfigurationJson());
}

int64_t ViewerVLC::ComputeWheelSeekDeltaMs(bool shift, bool ctrl) const noexcept
{
    if (shift && ctrl)
    {
        return 300'000;
    }
    if (ctrl)
    {
        return 60'000;
    }
    if (shift)
    {
        return 3'000;
    }
    return 10'000;
}

void ViewerVLC::SeekByWheel(int wheelDelta, bool shift, bool ctrl) noexcept
{
    if (wheelDelta == 0 || _hudLengthMs <= 0)
    {
        return;
    }

    const int64_t step = ComputeWheelSeekDeltaMs(shift, ctrl);
    SeekRelativeMs(wheelDelta > 0 ? step : -step);
    _hudLastActivityTick = GetTickCount64();
    if (_hHud)
    {
        UpdateHudOpacityTarget(_hHud.get(), true);
        InvalidateRect(_hHud.get(), nullptr, FALSE);
    }
}

void ViewerVLC::OnSurfaceMouseWheel(WPARAM wheelParam) noexcept
{
    SeekByWheel(static_cast<short>(GET_WHEEL_DELTA_WPARAM(wheelParam)),
                (GET_KEYSTATE_WPARAM(wheelParam) & MK_SHIFT) != 0,
                (GET_KEYSTATE_WPARAM(wheelParam) & MK_CONTROL) != 0);
}

wchar_t ViewerVLC::GetHudPlayPauseGlyph() const noexcept
{
    return _hudPlaying ? kHudGlyphPause : kHudGlyphPlay;
}

wchar_t ViewerVLC::GetHudVolumeGlyph() const noexcept
{
    return (_hudMuted || _hudVolumeValue == 0) ? kHudGlyphMute : kHudGlyphVolume;
}

bool ViewerVLC::InstallVideoChildWheelForwarding(HWND child) noexcept
{
    if (! child || IsWindow(child) == FALSE)
    {
        return false;
    }

    if (child == _hWnd.get() || child == _hVideo.get() || child == _hHud.get() || child == _hMissingOverlay.get() || child == _hSeekPreview.get())
    {
        return false;
    }

    if (RedSalamander::Win32Callback::GetStoredWndProc(child, kWheelForwardOriginalWndProcProp))
    {
        static_cast<void>(RedSalamander::Win32Callback::SetPropNoThrow(child, kWheelForwardOwnerProp, reinterpret_cast<HANDLE>(this)));
        if (std::ranges::find(_wheelForwardedChildren, child) == _wheelForwardedChildren.end())
        {
            _wheelForwardedChildren.push_back(child);
        }
        return true;
    }

    if (! RedSalamander::Win32Callback::SetPropNoThrow(child, kWheelForwardOwnerProp, reinterpret_cast<HANDLE>(this)))
    {
        return false;
    }

    if (! RedSalamander::Win32Callback::InstallWndProcHook(child, kWheelForwardOriginalWndProcProp, &ViewerVLC::WheelForwardProc))
    {
        RemovePropW(child, kWheelForwardOwnerProp);
        return false;
    }

    if (std::ranges::find(_wheelForwardedChildren, child) == _wheelForwardedChildren.end())
    {
        _wheelForwardedChildren.push_back(child);
    }
    return true;
}

void ViewerVLC::RefreshVideoChildWheelForwarding() noexcept
{
    if (! _hVideo || IsWindow(_hVideo.get()) == FALSE)
    {
        RemoveVideoChildWheelForwarding();
        return;
    }

    std::erase_if(_wheelForwardedChildren,
                  [this](HWND child) noexcept
    {
        if (! child || IsWindow(child) == FALSE)
        {
            return true;
        }

        if (IsChild(_hVideo.get(), child) == FALSE)
        {
            RedSalamander::Win32Callback::RestoreWndProcHook(child, kWheelForwardOriginalWndProcProp, &ViewerVLC::WheelForwardProc);
            RemovePropW(child, kWheelForwardOwnerProp);
            return true;
        }
        return false;
    });

    EnumChildWindows(_hVideo.get(),
                     [](HWND child, LPARAM context) noexcept -> BOOL
    {
        auto* self = reinterpret_cast<ViewerVLC*>(context);
        if (self)
        {
            static_cast<void>(self->InstallVideoChildWheelForwarding(child));
        }
        return TRUE;
    },
                     reinterpret_cast<LPARAM>(this));
}

void ViewerVLC::RemoveVideoChildWheelForwarding() noexcept
{
    for (HWND child : _wheelForwardedChildren)
    {
        if (! child || IsWindow(child) == FALSE)
        {
            continue;
        }

        RedSalamander::Win32Callback::RestoreWndProcHook(child, kWheelForwardOriginalWndProcProp, &ViewerVLC::WheelForwardProc);
        RemovePropW(child, kWheelForwardOwnerProp);
    }
    _wheelForwardedChildren.clear();
}

#ifdef ENABLE_TESTS
bool ViewerVLC::DebugEnsureWheelVideoChild() noexcept
{
    if (_debugWheelVideoChild && IsWindow(_debugWheelVideoChild.get()) != FALSE)
    {
        RefreshVideoChildWheelForwarding();
        return true;
    }

    if (! _hVideo || IsWindow(_hVideo.get()) == FALSE)
    {
        return false;
    }

    _debugWheelVideoChild.reset(
        CreateWindowExW(0, L"Static", nullptr, WS_CHILD | WS_VISIBLE | SS_BLACKRECT, 0, 0, 24, 24, _hVideo.get(), nullptr, g_hInstance, nullptr));
    if (! _debugWheelVideoChild)
    {
        return false;
    }

    RefreshVideoChildWheelForwarding();
    return true;
}
#endif

SIZE ViewerVLC::ComputeSnapshotSize() const noexcept
{
    RECT rc{};
    HWND hwnd = _hVideo ? _hVideo.get() : (_hWnd ? _hWnd.get() : nullptr);
    if (hwnd && GetClientRect(hwnd, &rc) != 0)
    {
        const LONG w = std::max<LONG>(0, rc.right - rc.left);
        const LONG h = std::max<LONG>(0, rc.bottom - rc.top);
        if (w > 0 && h > 0)
        {
            return SIZE{w, h};
        }
    }

    return SIZE{0, 0};
}

void ViewerVLC::SetPlaybackRate(float rate) noexcept
{
    const float clamped = std::clamp(rate, 0.25f, 4.0f);
    _hudRate            = clamped;

    if (_vlc && _vlc->player && _vlc->libvlc_media_player_set_rate)
    {
        static_cast<void>(_vlc->libvlc_media_player_set_rate(_vlc->player.get(), clamped));
    }

    if (_hHud)
    {
        UpdateHudOpacityTarget(_hHud.get(), false);
        InvalidateRect(_hHud.get(), nullptr, TRUE);
    }
}

void ViewerVLC::StepPlaybackRate(int deltaSteps) noexcept
{
    static constexpr std::array<float, 7> kRates{{0.50f, 0.75f, 1.00f, 1.25f, 1.50f, 2.00f, 3.00f}};

    const float current = _hudRate;
    int bestIndex       = 2;
    float bestDelta     = std::numeric_limits<float>::max();
    for (int i = 0; i < static_cast<int>(kRates.size()); ++i)
    {
        const float d = std::fabs(kRates[static_cast<size_t>(i)] - current);
        if (d < bestDelta)
        {
            bestDelta = d;
            bestIndex = i;
        }
    }

    const int next = std::clamp(bestIndex + deltaSteps, 0, static_cast<int>(kRates.size()) - 1);
    SetPlaybackRate(kRates[static_cast<size_t>(next)]);
}

void ViewerVLC::ToggleFullscreen() noexcept
{
    SetFullscreen(! _isFullscreen);
}

void ViewerVLC::SetFullscreen(bool enabled) noexcept
{
    if (! _hWnd)
    {
        return;
    }

    if (enabled == _isFullscreen)
    {
        return;
    }

    HWND hwnd = _hWnd.get();
    if (enabled)
    {
        _restoreStyle     = static_cast<DWORD>(GetWindowLongPtrW(hwnd, GWL_STYLE));
        _restoreExStyle   = static_cast<DWORD>(GetWindowLongPtrW(hwnd, GWL_EXSTYLE));
        _restorePlacement = WINDOWPLACEMENT{sizeof(WINDOWPLACEMENT)};
        static_cast<void>(GetWindowPlacement(hwnd, &_restorePlacement));

        MONITORINFO mi{sizeof(mi)};
        const HMONITOR monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
        if (GetMonitorInfoW(monitor, &mi) == 0)
        {
            return;
        }

        const DWORD newStyle   = (_restoreStyle & ~WS_OVERLAPPEDWINDOW) | WS_POPUP;
        const DWORD newExStyle = (_restoreExStyle & ~WS_EX_WINDOWEDGE);
        SetWindowLongPtrW(hwnd, GWL_STYLE, static_cast<LONG_PTR>(newStyle));
        SetWindowLongPtrW(hwnd, GWL_EXSTYLE, static_cast<LONG_PTR>(newExStyle));

        const RECT mrc = mi.rcMonitor;
        SetWindowPos(hwnd,
                     HWND_TOP,
                     mrc.left,
                     mrc.top,
                     std::max(1, static_cast<int>(mrc.right - mrc.left)),
                     std::max(1, static_cast<int>(mrc.bottom - mrc.top)),
                     SWP_NOOWNERZORDER | SWP_FRAMECHANGED);

        _isFullscreen = true;
    }
    else
    {
        SetWindowLongPtrW(hwnd, GWL_STYLE, static_cast<LONG_PTR>(_restoreStyle));
        SetWindowLongPtrW(hwnd, GWL_EXSTYLE, static_cast<LONG_PTR>(_restoreExStyle));

        if (_restorePlacement.length == sizeof(WINDOWPLACEMENT))
        {
            static_cast<void>(SetWindowPlacement(hwnd, &_restorePlacement));
        }

        SetWindowPos(hwnd, nullptr, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOOWNERZORDER | SWP_FRAMECHANGED);
        _isFullscreen = false;
    }

    ApplyTitleBarTheme(GetForegroundWindow() == hwnd);
}

void ViewerVLC::OnTimer(UINT_PTR timerId) noexcept
{
    DrainAsyncFallbackCompletions();
    if (! _hWnd)
    {
        return;
    }

    if (timerId == kLoadingTimerId)
    {
        if (! _loadingUiActive || ! _hWnd)
        {
            SetLoadingUiVisible(false);
            return;
        }

        const ULONGLONG now = GetTickCount64();
        if (! _loadingUiVisible && now >= _loadingStartedTick && (now - _loadingStartedTick) >= kLoadingOverlayDelayMs)
        {
            _loadingUiVisible = true;
            if (_hMissingOverlay)
            {
                ShowWindow(_hMissingOverlay.get(), SW_SHOW);
            }
            if (_hHud)
            {
                ShowWindow(_hHud.get(), _mediaSwitchInFlight ? SW_SHOW : SW_HIDE);
            }
            RECT rc{};
            if (GetClientRect(_hWnd.get(), &rc) != 0)
            {
                Layout(_hWnd.get(), static_cast<UINT>(std::max<LONG>(0, rc.right - rc.left)), static_cast<UINT>(std::max<LONG>(0, rc.bottom - rc.top)));
            }
        }

        if (_loadingUiVisible && _hMissingOverlay)
        {
            InvalidateRect(_hMissingOverlay.get(), nullptr, FALSE);
        }
        return;
    }

    if (timerId != kUiTimerId)
    {
        return;
    }

    UpdatePlaybackUi();
}

LRESULT ViewerVLC::OnNotify(const NMHDR* hdr) noexcept
{
    if (! hdr)
    {
        return 0;
    }

    return 0;
}

void ViewerVLC::Layout(HWND hwnd, UINT width, UINT height) noexcept
{
    if (! hwnd)
    {
        return;
    }

    const int w = static_cast<int>(width);
    const int h = static_cast<int>(height);
    if (w <= 0 || h <= 0)
    {
        return;
    }

    const UINT dpi   = GetDpiForWindow(hwnd);
    const auto scale = [&](int dip) noexcept { return MulDiv(dip, static_cast<int>(dpi), 96); };

    const int margin = scale(10);
    const int gap    = scale(8);

    const bool showHud  = ! _missingUiVisible && (! _loadingUiVisible || _mediaSwitchInFlight);
    const int barHeight = showHud ? scale(64) : 0;

    const int barY = std::max(0, h - barHeight);

    if (_hVideo)
    {
        SetWindowPos(_hVideo.get(), nullptr, 0, 0, w, barY, SWP_NOZORDER | SWP_NOACTIVATE);
        RefreshVideoChildWheelForwarding();
    }

    if (_hHud)
    {
        ShowWindow(_hHud.get(), showHud ? SW_SHOW : SW_HIDE);
        if (showHud)
        {
            SetWindowPos(_hHud.get(), HWND_TOP, 0, barY, w, barHeight, SWP_NOACTIVATE);
        }
    }

    if (_hMissingOverlay)
    {
        const int overlayMaxWidth = scale(680);
        const int overlayWidth    = std::min(std::max(1, w - 2 * margin), overlayMaxWidth);

        const int overlayPadding = scale(16);
        const int titleHeight    = scale(28);
        const int bodyHeight     = scale(92);
        const int linkHeight     = scale(22);
        const int overlayHeight  = overlayPadding * 2 + titleHeight + gap + bodyHeight + gap + linkHeight;

        const int overlayX = (w - overlayWidth) / 2;
        const int overlayY = std::max(margin, (barY - overlayHeight) / 3);

        SetWindowPos(_hMissingOverlay.get(), HWND_TOP, overlayX, overlayY, overlayWidth, overlayHeight, SWP_NOACTIVATE);
    }

    // Keep Stop reachable even when a small viewport makes the loading panel overlap the HUD.
    if (showHud && _mediaSwitchInFlight && _hHud)
    {
        SetWindowPos(_hHud.get(), HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    }
    UpdateSeekPreviewLayout();
}

void ViewerVLC::UpdatePlaybackUi() noexcept
{
    if (_missingUiVisible || _loadingUiActive)
    {
        return;
    }

    const bool hasPlayer = _vlc && _vlc->player != nullptr;
    bool playing         = false;
    int volume           = _hudVolumeValue;
    float rate           = _hudRate;
    int64_t nowMs        = 0;
    int64_t lenMs        = 0;

    if (hasPlayer)
    {
        RefreshVideoChildWheelForwarding();

        if (_vlc->libvlc_media_player_is_playing)
        {
            playing = _vlc->libvlc_media_player_is_playing(_vlc->player.get()) != 0;
        }
        if (_vlc->libvlc_media_player_get_time)
        {
            nowMs = static_cast<int64_t>(_vlc->libvlc_media_player_get_time(_vlc->player.get()));
        }
        if (_vlc->libvlc_media_player_get_length)
        {
            lenMs = static_cast<int64_t>(_vlc->libvlc_media_player_get_length(_vlc->player.get()));
        }
        if (_vlc->libvlc_audio_get_volume)
        {
            const int v = _vlc->libvlc_audio_get_volume(_vlc->player.get());
            if (v >= 0 && ! _hudMuted)
            {
                volume = v;
            }
        }
        if (_vlc->libvlc_media_player_get_rate)
        {
            const float r = _vlc->libvlc_media_player_get_rate(_vlc->player.get());
            if (r > 0.0f)
            {
                rate = r;
            }
        }
    }

    _hudPlaying  = playing;
    _hudLengthMs = std::max<int64_t>(0, lenMs);
    if (! _hudSeekDragging)
    {
        _hudTimeMs     = std::max<int64_t>(0, nowMs);
        _hudDragTimeMs = _hudTimeMs;
    }
    _hudVolumeValue = std::clamp(volume, 0, 100);
    if (_hudVolumeValue > 0)
    {
        _hudPreviousVolumeValue = _hudVolumeValue;
    }
    _hudRate = std::clamp(rate, 0.25f, 4.0f);

    if (_hHud)
    {
        UpdateHudOpacityTarget(_hHud.get(), false);
        InvalidateRect(_hHud.get(), nullptr, TRUE);
    }
}

void ViewerVLC::SetMissingUiVisible(bool visible, std::wstring_view details, OverlayErrorKind errorKind) noexcept
{
    if (visible)
    {
        SetLoadingUiVisible(false);
    }

    _missingUiVisible = visible;
    _overlayErrorKind = errorKind;
    _overlayDetails.assign(details);
    _overlayLinkRect      = {};
    _overlayLinkHot       = false;
    _overlayTrackingMouse = false;

    if (_hMissingOverlay)
    {
        ShowWindow(_hMissingOverlay.get(), visible ? SW_SHOW : SW_HIDE);
        InvalidateRect(_hMissingOverlay.get(), nullptr, TRUE);
    }

    if (_hHud)
    {
        ShowWindow(_hHud.get(), visible ? SW_HIDE : SW_SHOW);
        InvalidateRect(_hHud.get(), nullptr, TRUE);
    }

    if (_hWnd)
    {
        RECT rc{};
        if (GetClientRect(_hWnd.get(), &rc) != 0)
        {
            Layout(_hWnd.get(), static_cast<UINT>(std::max<LONG>(0, rc.right - rc.left)), static_cast<UINT>(std::max<LONG>(0, rc.bottom - rc.top)));
        }
        InvalidateRect(_hWnd.get(), nullptr, TRUE);
    }

    if (visible)
    {
        return;
    }

    UpdatePlaybackUi();
}

void ViewerVLC::SetLoadingUiVisible(bool visible) noexcept
{
    _loadingUiActive = visible;
    if (visible)
    {
        _loadingStartedTick = GetTickCount64();
        _loadingUiVisible   = false;
        _overlayDetails.clear();
        _overlayLinkRect      = {};
        _overlayLinkHot       = false;
        _overlayTrackingMouse = false;
        if (_hWnd && _loadingTimerId == 0)
        {
            _loadingTimerId = SetTimer(_hWnd.get(), kLoadingTimerId, kLoadingTimerIntervalMs, nullptr);
        }
    }
    else
    {
        if (_hWnd && _loadingTimerId != 0)
        {
            KillTimer(_hWnd.get(), _loadingTimerId);
        }
        _loadingTimerId     = 0;
        _loadingStartedTick = 0;
        _loadingUiVisible   = false;
    }

    if (_hMissingOverlay && ! _missingUiVisible)
    {
        ShowWindow(_hMissingOverlay.get(), (visible && _loadingUiVisible) ? SW_SHOW : SW_HIDE);
        InvalidateRect(_hMissingOverlay.get(), nullptr, TRUE);
    }

    if (_hHud && ! _missingUiVisible)
    {
        ShowWindow(_hHud.get(), visible && ! _mediaSwitchInFlight ? SW_HIDE : SW_SHOW);
        InvalidateRect(_hHud.get(), nullptr, TRUE);
    }

    if (_hWnd)
    {
        RECT rc{};
        if (GetClientRect(_hWnd.get(), &rc) != 0)
        {
            Layout(_hWnd.get(), static_cast<UINT>(std::max<LONG>(0, rc.right - rc.left)), static_cast<UINT>(std::max<LONG>(0, rc.bottom - rc.top)));
        }
    }
}

bool ViewerVLC::EnsureHudDirect2D(HWND hwnd) noexcept
{
    if (! _hudD2DFactory)
    {
        D2D1_FACTORY_OPTIONS options{};
        const HRESULT hr = D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, options, _hudD2DFactory.put());
        if (FAILED(hr))
        {
            return false;
        }
    }

    if (! _hudDWriteFactory)
    {
        const HRESULT hr = DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory), reinterpret_cast<IUnknown**>(_hudDWriteFactory.put()));
        if (FAILED(hr))
        {
            return false;
        }
    }

    const UINT dpi = GetDpiForWindow(hwnd);

    if (! _hudRenderTarget)
    {
        RECT rc{};
        GetClientRect(hwnd, &rc);
        const UINT32 width  = static_cast<UINT32>(std::max<LONG>(0, rc.right - rc.left));
        const UINT32 height = static_cast<UINT32>(std::max<LONG>(0, rc.bottom - rc.top));

        D2D1_RENDER_TARGET_PROPERTIES rtProps = D2D1::RenderTargetProperties();
        rtProps.dpiX                          = 96.0f;
        rtProps.dpiY                          = 96.0f;

        const D2D1_HWND_RENDER_TARGET_PROPERTIES hwndProps = D2D1::HwndRenderTargetProperties(hwnd, D2D1::SizeU(width, height));
        const HRESULT hr                                   = _hudD2DFactory->CreateHwndRenderTarget(rtProps, hwndProps, _hudRenderTarget.put());
        if (FAILED(hr))
        {
            return false;
        }

        _hudRenderTarget->SetDpi(96.0f, 96.0f);
        _hudRenderTarget->SetTextAntialiasMode(D2D1_TEXT_ANTIALIAS_MODE_CLEARTYPE);
    }

    if (_hudTextDpi != dpi)
    {
        _hudTextDpi = dpi;
        _hudTextFormat.reset();
        _hudMonoFormat.reset();
        _hudIconFormat.reset();
    }

    if (! _hudTextFormat && _hudDWriteFactory)
    {
        const float size = static_cast<float>(MulDiv(12, static_cast<int>(dpi), 96));
        const HRESULT hr = Typography::CreateTextFormat(_hudDWriteFactory.get(), Typography::MakeUiTextSpec(size), _hudTextFormat.put());
        if (SUCCEEDED(hr))
        {
            _hudTextFormat->SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP);
            _hudTextFormat->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER);
            _hudTextFormat->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_CENTER);
        }
    }

    if (! _hudMonoFormat && _hudDWriteFactory)
    {
        const float size = static_cast<float>(MulDiv(12, static_cast<int>(dpi), 96));
        const HRESULT hr = Typography::CreateTextFormat(_hudDWriteFactory.get(), Typography::MakeUiMonospaceSpec(size), _hudMonoFormat.put());
        if (SUCCEEDED(hr))
        {
            _hudMonoFormat->SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP);
            _hudMonoFormat->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER);
            _hudMonoFormat->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_TRAILING);
        }
    }

    if (! _hudIconFormat && _hudDWriteFactory)
    {
        const float size = static_cast<float>(MulDiv(18, static_cast<int>(dpi), 96));
        const HRESULT hr = Typography::CreateTextFormat(_hudDWriteFactory.get(), Typography::MakeUiIconSpec(size), _hudIconFormat.put());
        if (SUCCEEDED(hr))
        {
            _hudIconFormat->SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP);
            _hudIconFormat->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER);
            _hudIconFormat->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_CENTER);
        }
    }

    return _hudRenderTarget != nullptr;
}

void ViewerVLC::DiscardHudRenderTarget() noexcept
{
    _hudRenderTarget.reset();
}

bool ViewerVLC::EnsureOverlayDirect2D(HWND hwnd) noexcept
{
    if (! _hudD2DFactory)
    {
        D2D1_FACTORY_OPTIONS options{};
        const HRESULT hr = D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, options, _hudD2DFactory.put());
        if (FAILED(hr))
        {
            return false;
        }
    }

    if (! _hudDWriteFactory)
    {
        const HRESULT hr = DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory), reinterpret_cast<IUnknown**>(_hudDWriteFactory.put()));
        if (FAILED(hr))
        {
            return false;
        }
    }

    const UINT dpi = GetDpiForWindow(hwnd);

    if (! _overlayRenderTarget)
    {
        RECT rc{};
        GetClientRect(hwnd, &rc);
        const UINT32 width  = static_cast<UINT32>(std::max<LONG>(0, rc.right - rc.left));
        const UINT32 height = static_cast<UINT32>(std::max<LONG>(0, rc.bottom - rc.top));

        D2D1_RENDER_TARGET_PROPERTIES rtProps = D2D1::RenderTargetProperties();
        rtProps.dpiX                          = 96.0f;
        rtProps.dpiY                          = 96.0f;

        const D2D1_HWND_RENDER_TARGET_PROPERTIES hwndProps = D2D1::HwndRenderTargetProperties(hwnd, D2D1::SizeU(width, height));
        const HRESULT hr                                   = _hudD2DFactory->CreateHwndRenderTarget(rtProps, hwndProps, _overlayRenderTarget.put());
        if (FAILED(hr))
        {
            return false;
        }

        _overlayRenderTarget->SetDpi(96.0f, 96.0f);
        _overlayRenderTarget->SetTextAntialiasMode(D2D1_TEXT_ANTIALIAS_MODE_CLEARTYPE);
    }

    if (_overlayTextDpi != dpi)
    {
        _overlayTextDpi = dpi;
        _overlayTitleFormat.reset();
        _overlayBodyFormat.reset();
        _overlayLinkFormat.reset();
    }

    if (! _overlayTitleFormat && _hudDWriteFactory)
    {
        const float size = static_cast<float>(MulDiv(17, static_cast<int>(dpi), 96));
        const HRESULT hr =
            Typography::CreateTextFormat(_hudDWriteFactory.get(), Typography::MakeUiTextSpec(size, DWRITE_FONT_WEIGHT_SEMI_BOLD), _overlayTitleFormat.put());
        if (SUCCEEDED(hr))
        {
            _overlayTitleFormat->SetWordWrapping(DWRITE_WORD_WRAPPING_WRAP);
            _overlayTitleFormat->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_NEAR);
            _overlayTitleFormat->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_LEADING);
        }
    }

    if (! _overlayBodyFormat && _hudDWriteFactory)
    {
        const float size = static_cast<float>(MulDiv(12, static_cast<int>(dpi), 96));
        const HRESULT hr = Typography::CreateTextFormat(_hudDWriteFactory.get(), Typography::MakeUiTextSpec(size), _overlayBodyFormat.put());
        if (SUCCEEDED(hr))
        {
            _overlayBodyFormat->SetWordWrapping(DWRITE_WORD_WRAPPING_WRAP);
            _overlayBodyFormat->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_NEAR);
            _overlayBodyFormat->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_LEADING);
        }
    }

    if (! _overlayLinkFormat && _hudDWriteFactory)
    {
        const float size = static_cast<float>(MulDiv(12, static_cast<int>(dpi), 96));
        const HRESULT hr = Typography::CreateTextFormat(_hudDWriteFactory.get(), Typography::MakeUiTextSpec(size), _overlayLinkFormat.put());
        if (SUCCEEDED(hr))
        {
            _overlayLinkFormat->SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP);
            _overlayLinkFormat->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_NEAR);
            _overlayLinkFormat->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_LEADING);
        }
    }

    return _overlayRenderTarget != nullptr;
}

void ViewerVLC::DiscardOverlayRenderTarget() noexcept
{
    _overlayRenderTarget.reset();
}

void ViewerVLC::OnOverlaySize(HWND /*hwnd*/, UINT width, UINT height) noexcept
{
    if (! _overlayRenderTarget)
    {
        return;
    }

    const UINT32 w = static_cast<UINT32>(width);
    const UINT32 h = static_cast<UINT32>(height);
    _overlayRenderTarget->Resize(D2D1::SizeU(w, h));
}

bool ViewerVLC::EnsureSeekPreviewDirect2D(HWND hwnd) noexcept
{
    if (! _hudD2DFactory)
    {
        D2D1_FACTORY_OPTIONS options{};
        const HRESULT hr = D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, options, _hudD2DFactory.put());
        if (FAILED(hr))
        {
            return false;
        }
    }

    if (! _hudDWriteFactory)
    {
        const HRESULT hr = DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory), reinterpret_cast<IUnknown**>(_hudDWriteFactory.put()));
        if (FAILED(hr))
        {
            return false;
        }
    }

    const UINT dpi = GetDpiForWindow(hwnd);

    if (! _seekPreviewRenderTarget)
    {
        RECT rc{};
        GetClientRect(hwnd, &rc);
        const UINT32 width  = static_cast<UINT32>(std::max<LONG>(0, rc.right - rc.left));
        const UINT32 height = static_cast<UINT32>(std::max<LONG>(0, rc.bottom - rc.top));

        D2D1_RENDER_TARGET_PROPERTIES rtProps = D2D1::RenderTargetProperties();
        rtProps.dpiX                          = 96.0f;
        rtProps.dpiY                          = 96.0f;

        const D2D1_HWND_RENDER_TARGET_PROPERTIES hwndProps = D2D1::HwndRenderTargetProperties(hwnd, D2D1::SizeU(width, height));
        const HRESULT hr                                   = _hudD2DFactory->CreateHwndRenderTarget(rtProps, hwndProps, _seekPreviewRenderTarget.put());
        if (FAILED(hr))
        {
            return false;
        }

        _seekPreviewRenderTarget->SetDpi(96.0f, 96.0f);
        _seekPreviewRenderTarget->SetTextAntialiasMode(D2D1_TEXT_ANTIALIAS_MODE_CLEARTYPE);
    }

    if (_seekPreviewTextDpi != dpi)
    {
        _seekPreviewTextDpi = dpi;
        _seekPreviewTextFormat.reset();
    }

    if (! _seekPreviewTextFormat && _hudDWriteFactory)
    {
        const float size = static_cast<float>(MulDiv(11, static_cast<int>(dpi), 96));
        const HRESULT hr = Typography::CreateTextFormat(_hudDWriteFactory.get(), Typography::MakeUiMonospaceSpec(size), _seekPreviewTextFormat.put());
        if (SUCCEEDED(hr))
        {
            _seekPreviewTextFormat->SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP);
            _seekPreviewTextFormat->SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER);
            _seekPreviewTextFormat->SetTextAlignment(DWRITE_TEXT_ALIGNMENT_CENTER);
        }
    }

    return _seekPreviewRenderTarget != nullptr;
}

void ViewerVLC::DiscardSeekPreviewRenderTarget() noexcept
{
    _seekPreviewRenderTarget.reset();
}

void ViewerVLC::OnSeekPreviewSize(HWND /*hwnd*/, UINT width, UINT height) noexcept
{
    if (! _seekPreviewRenderTarget)
    {
        return;
    }

    const UINT32 w = static_cast<UINT32>(width);
    const UINT32 h = static_cast<UINT32>(height);
    _seekPreviewRenderTarget->Resize(D2D1::SizeU(w, h));
}

void ViewerVLC::UpdateSeekPreviewTargetTimeMs(int64_t timeMs) noexcept
{
    if (! _hSeekPreview || _hudLengthMs <= 0)
    {
        return;
    }

    const int64_t clamped = std::clamp<int64_t>(timeMs, 0, _hudLengthMs);
    const int64_t quant   = (clamped / 1000) * 1000;
    if (quant == _seekPreviewTargetTimeMs)
    {
        return;
    }

    _seekPreviewTargetTimeMs = quant;
    InvalidateRect(_hSeekPreview.get(), nullptr, FALSE);
}

void ViewerVLC::UpdateSeekPreviewLayout() noexcept
{
    if (! _hWnd || ! _hHud || ! _hSeekPreview)
    {
        return;
    }

    const bool show = _hudSeekDragging && ! _missingUiVisible && (_hudLengthMs > 0) && (_vlc && _vlc->player);
    if (! show)
    {
        ShowWindow(_hSeekPreview.get(), SW_HIDE);
        return;
    }

    RECT hostRc{};
    if (GetClientRect(_hWnd.get(), &hostRc) == 0)
    {
        return;
    }
    const int hostW = std::max<LONG>(0, hostRc.right - hostRc.left);

    const UINT dpi = GetDpiForWindow(_hSeekPreview.get());
    const auto px  = [&](int dip) noexcept { return MulDiv(dip, static_cast<int>(dpi), 96); };

    const int w = px(112);
    const int h = px(34);

    POINT hudOrigin{0, 0};
    MapWindowPoints(_hHud.get(), _hWnd.get(), &hudOrigin, 1);

    RECT hudClient{};
    if (GetClientRect(_hHud.get(), &hudClient) == 0)
    {
        return;
    }

    const int hudW         = std::max<LONG>(0, hudClient.right - hudClient.left);
    const int hudH         = std::max<LONG>(0, hudClient.bottom - hudClient.top);
    const UINT hudDpi      = GetDpiForWindow(_hHud.get());
    const HudLayout layout = ComputeHudLayout(hudW, hudH, hudDpi);

    const int trackW   = std::max(1, static_cast<int>(layout.seekTrack.right - layout.seekTrack.left));
    const double ratio = (_hudLengthMs > 0) ? std::clamp(static_cast<double>(_hudDragTimeMs) / static_cast<double>(_hudLengthMs), 0.0, 1.0) : 0.0;
    const int fillW    = static_cast<int>(std::lround(static_cast<double>(trackW) * ratio));
    const int thumbX   = static_cast<int>(layout.seekTrack.left) + fillW;

    POINT thumbPt{thumbX, static_cast<int>(layout.seekTrack.top)};
    MapWindowPoints(_hHud.get(), _hWnd.get(), &thumbPt, 1);

    int x = thumbPt.x - (w / 2);
    int y = hudOrigin.y - h - px(8);

    const int clampMargin = px(8);
    x                     = std::clamp(x, clampMargin, std::max(clampMargin, hostW - w - clampMargin));
    y                     = std::max(clampMargin, y);

    SetWindowPos(_hSeekPreview.get(), HWND_TOP, x, y, w, h, SWP_NOACTIVATE | SWP_SHOWWINDOW);
}

void ViewerVLC::ClearSeekPreview() noexcept
{
    if (_hSeekPreview)
    {
        ShowWindow(_hSeekPreview.get(), SW_HIDE);
    }

    _seekPreviewTargetTimeMs = -1;
}

void ViewerVLC::OnSeekPreviewPaint(HWND hwnd) noexcept
{
    PAINTSTRUCT ps{};
    wil::unique_hdc_paint paintDc = wil::BeginPaint(hwnd, &ps);
    if (! paintDc)
    {
        return;
    }

    if (! EnsureSeekPreviewDirect2D(hwnd) || ! _seekPreviewRenderTarget)
    {
        return;
    }

    RECT client{};
    if (GetClientRect(hwnd, &client) == 0)
    {
        return;
    }

    const int w    = std::max<LONG>(0, client.right - client.left);
    const int h    = std::max<LONG>(0, client.bottom - client.top);
    const UINT dpi = GetDpiForWindow(hwnd);
    const auto px  = [&](int dip) noexcept { return MulDiv(dip, static_cast<int>(dpi), 96); };

    const bool themed            = _hasTheme && ! _theme.highContrast;
    const COLORREF windowBg      = themed ? ColorRefFromArgb(_theme.backgroundArgb) : GetSysColor(COLOR_WINDOW);
    const COLORREF windowFg      = themed ? ColorRefFromArgb(_theme.textArgb) : GetSysColor(COLOR_WINDOWTEXT);
    const std::wstring_view seed = _currentPath.empty() ? std::wstring_view(L"ViewerVLC") : std::wstring_view(_currentPath.native());
    const COLORREF accent        = themed ? ResolveAccentColor(_theme, seed) : GetSysColor(COLOR_HIGHLIGHT);

    const COLORREF cardBg = themed ? BlendColorRefTruncate(windowBg, windowFg, 18u) : GetSysColor(COLOR_WINDOW);
    const COLORREF border = themed ? BlendColorRefTruncate(cardBg, accent, 92u) : GetSysColor(COLOR_HIGHLIGHT);

    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushBg;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushBorder;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushText;

    _seekPreviewRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(cardBg), brushBg.put());
    _seekPreviewRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(border), brushBorder.put());
    _seekPreviewRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(windowFg), brushText.put());

    const float radius = static_cast<float>(px(10));
    const float stroke = std::max(1.0f, static_cast<float>(px(1)));

    const int padding        = px(6);
    const D2D1_RECT_F cardRc = D2D1::RectF(0.5f, 0.5f, static_cast<float>(w) - 0.5f, static_cast<float>(h) - 0.5f);
    const D2D1_RECT_F labelRc =
        D2D1::RectF(static_cast<float>(padding), static_cast<float>(padding), static_cast<float>(w - padding), static_cast<float>(h - padding));

    _seekPreviewRenderTarget->BeginDraw();
    _seekPreviewRenderTarget->Clear(ColorFFromColorRef(cardBg));

    _seekPreviewRenderTarget->FillRoundedRectangle(D2D1::RoundedRect(cardRc, radius, radius), brushBg.get());
    _seekPreviewRenderTarget->DrawRoundedRectangle(D2D1::RoundedRect(cardRc, radius, radius), brushBorder.get(), stroke);

    if (_seekPreviewTextFormat && _seekPreviewTargetTimeMs >= 0)
    {
        const std::wstring label = FormatDurationMs(static_cast<libvlc_time_t>(_seekPreviewTargetTimeMs));
        _seekPreviewRenderTarget->DrawTextW(
            label.c_str(), static_cast<UINT32>(label.size()), _seekPreviewTextFormat.get(), labelRc, brushText.get(), D2D1_DRAW_TEXT_OPTIONS_CLIP);
    }

    const HRESULT hr = _seekPreviewRenderTarget->EndDraw();
    if (hr == D2DERR_RECREATE_TARGET)
    {
        DiscardSeekPreviewRenderTarget();
    }
}

void ViewerVLC::UpdateHudOpacityTarget(HWND hwnd, bool forceInvalidate) noexcept
{
    if (_hasTheme && _theme.highContrast)
    {
        _hudOpacity       = 1.0f;
        _hudTargetOpacity = 1.0f;
        if (_hudAnimTimerId != 0)
        {
            KillTimer(hwnd, _hudAnimTimerId);
            _hudAnimTimerId = 0;
        }
        if (forceInvalidate)
        {
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return;
    }

    const bool hasPlayer      = _vlc && _vlc->player != nullptr;
    const ULONGLONG now       = GetTickCount64();
    const bool recentlyActive = (_hudLastActivityTick != 0) && (now >= _hudLastActivityTick) && ((now - _hudLastActivityTick) < kHudIdleDimDelayMs);
    const bool active         = _hudTrackingMouse || _hudSeekDragging || _hudVolumeDragging || (GetFocus() == hwnd) || recentlyActive;
    const float target        = (! hasPlayer) ? 1.0f : (active ? 1.0f : kHudDimOpacity);

    if (target == _hudTargetOpacity)
    {
        if (forceInvalidate)
        {
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return;
    }

    _hudTargetOpacity = target;
    if (_hudAnimTimerId == 0)
    {
        _hudAnimTimerId = SetTimer(hwnd, kHudAnimTimerId, kHudAnimIntervalMs, nullptr);
    }
    if (forceInvalidate)
    {
        InvalidateRect(hwnd, nullptr, FALSE);
    }
}

void ViewerVLC::CycleHudFocus(bool backwards) noexcept
{
    HudPart next = _hudFocus;
    switch (next)
    {
        case HudPart::None: next = HudPart::PlayPause; break;
        case HudPart::PlayPause: next = backwards ? HudPart::Volume : HudPart::Stop; break;
        case HudPart::Stop: next = backwards ? HudPart::PlayPause : HudPart::Snapshot; break;
        case HudPart::Snapshot: next = backwards ? HudPart::Stop : HudPart::Seek; break;
        case HudPart::Seek: next = backwards ? HudPart::Snapshot : HudPart::Speed; break;
        case HudPart::Speed: next = backwards ? HudPart::Seek : HudPart::VolumeMute; break;
        case HudPart::VolumeMute: next = backwards ? HudPart::Speed : HudPart::Volume; break;
        case HudPart::Volume: next = backwards ? HudPart::VolumeMute : HudPart::PlayPause; break;
    }
    _hudFocus = next;
}

ViewerVLC::HudPart ViewerVLC::HitTestHud(HWND hwnd, POINT pt) const noexcept
{
    RECT rc{};
    if (GetClientRect(hwnd, &rc) == 0)
    {
        return HudPart::None;
    }

    const int w            = std::max<LONG>(0, rc.right - rc.left);
    const int h            = std::max<LONG>(0, rc.bottom - rc.top);
    const UINT dpi         = GetDpiForWindow(hwnd);
    const HudLayout layout = ComputeHudLayout(w, h, dpi);

    if (PtInRect(&layout.play, pt) != 0)
        return HudPart::PlayPause;
    if (PtInRect(&layout.stop, pt) != 0)
        return HudPart::Stop;
    if (PtInRect(&layout.snapshot, pt) != 0)
        return HudPart::Snapshot;
    if (PtInRect(&layout.speed, pt) != 0)
        return HudPart::Speed;
    if (PtInRect(&layout.volumeMute, pt) != 0)
        return HudPart::VolumeMute;
    if (! IsRectEmpty(&layout.volumeHit) && PtInRect(&layout.volumeHit, pt) != 0)
        return HudPart::Volume;
    if (PtInRect(&layout.seekHit, pt) != 0)
        return HudPart::Seek;
    return HudPart::None;
}

void ViewerVLC::UpdateHudSeekDrag(HWND hwnd, POINT pt) noexcept
{
    if (! _hudSeekDragging || _hudLengthMs <= 0)
    {
        return;
    }

    RECT rc{};
    if (GetClientRect(hwnd, &rc) == 0)
    {
        return;
    }

    const int w            = std::max<LONG>(0, rc.right - rc.left);
    const int h            = std::max<LONG>(0, rc.bottom - rc.top);
    const UINT dpi         = GetDpiForWindow(hwnd);
    const HudLayout layout = ComputeHudLayout(w, h, dpi);

    const int trackW = std::max<int>(1, static_cast<int>(layout.seekTrack.right - layout.seekTrack.left));
    const int x      = pt.x - static_cast<int>(layout.seekTrack.left);
    const int px     = std::clamp(x, 0, trackW);
    const double t   = static_cast<double>(px) / static_cast<double>(trackW);
    _hudDragTimeMs   = static_cast<int64_t>(std::llround(static_cast<double>(_hudLengthMs) * t));

    UpdateSeekPreviewTargetTimeMs(_hudDragTimeMs);
    UpdateSeekPreviewLayout();
    InvalidateRect(hwnd, nullptr, FALSE);
}

void ViewerVLC::UpdateHudVolumeDrag(HWND hwnd, POINT pt) noexcept
{
    if (! _hudVolumeDragging)
    {
        return;
    }

    RECT rc{};
    if (GetClientRect(hwnd, &rc) == 0)
    {
        return;
    }

    const int w            = std::max<LONG>(0, rc.right - rc.left);
    const int h            = std::max<LONG>(0, rc.bottom - rc.top);
    const UINT dpi         = GetDpiForWindow(hwnd);
    const HudLayout layout = ComputeHudLayout(w, h, dpi);
    if (IsRectEmpty(&layout.volumeTrack))
    {
        return;
    }

    const int areaW = std::max<int>(1, static_cast<int>(layout.volumeTrack.right - layout.volumeTrack.left));
    const int x     = pt.x - static_cast<int>(layout.volumeTrack.left);
    const int px    = std::clamp(x, 0, areaW);
    const double t  = static_cast<double>(px) / static_cast<double>(areaW);
    SetVolume(static_cast<int>(std::lround(t * 100.0)));
}

void ViewerVLC::OnHudSize(HWND /*hwnd*/, UINT width, UINT height) noexcept
{
    if (! _hudRenderTarget)
    {
        return;
    }

    const UINT32 w = static_cast<UINT32>(width);
    const UINT32 h = static_cast<UINT32>(height);
    _hudRenderTarget->Resize(D2D1::SizeU(w, h));
}

void ViewerVLC::OnHudTimer(HWND hwnd) noexcept
{
    const float diff = _hudTargetOpacity - _hudOpacity;
    if (std::fabs(diff) <= 0.02f)
    {
        _hudOpacity = _hudTargetOpacity;
        if (_hudAnimTimerId != 0)
        {
            KillTimer(hwnd, _hudAnimTimerId);
            _hudAnimTimerId = 0;
        }
    }
    else
    {
        _hudOpacity += diff * 0.25f;
    }

    InvalidateRect(hwnd, nullptr, FALSE);
}

void ViewerVLC::OnHudMouseMove(HWND hwnd, POINT pt) noexcept
{
    _hudLastActivityTick = GetTickCount64();

    if (! _hudTrackingMouse)
    {
        TRACKMOUSEEVENT tme{};
        tme.cbSize    = sizeof(tme);
        tme.dwFlags   = TME_LEAVE;
        tme.hwndTrack = hwnd;
        if (TrackMouseEvent(&tme) != 0)
        {
            _hudTrackingMouse = true;
            UpdateHudOpacityTarget(hwnd, false);
        }
    }

    if (_hudSeekDragging)
    {
        UpdateHudSeekDrag(hwnd, pt);
        return;
    }
    if (_hudVolumeDragging)
    {
        UpdateHudVolumeDrag(hwnd, pt);
        return;
    }

    const HudPart hot = HitTestHud(hwnd, pt);
    if (hot != _hudHot)
    {
        _hudHot = hot;
        InvalidateRect(hwnd, nullptr, FALSE);
    }
}

void ViewerVLC::OnHudMouseLeave(HWND hwnd) noexcept
{
    _hudTrackingMouse = false;
    if (_hudHot != HudPart::None)
    {
        _hudHot = HudPart::None;
        InvalidateRect(hwnd, nullptr, FALSE);
    }
    UpdateHudOpacityTarget(hwnd, true);
}

void ViewerVLC::OnHudLButtonDown(HWND hwnd, POINT pt) noexcept
{
    if (! _embeddedMode)
    {
        SetFocus(hwnd);
    }
    _hudLastActivityTick = GetTickCount64();

    const HudPart part = HitTestHud(hwnd, pt);
    _hudPressed        = part;
    if (part != HudPart::None)
    {
        _hudFocus = part;
    }

    UpdateHudOpacityTarget(hwnd, true);

    if (part == HudPart::Seek && _hudLengthMs > 0)
    {
        _seekDragWasPlaying = _hudPlaying;
        if (_seekDragWasPlaying && _vlc && _vlc->player && _vlc->libvlc_media_player_pause)
        {
            _vlc->libvlc_media_player_pause(_vlc->player.get());
        }
        _hudSeekDragging = true;
        SetCapture(hwnd);
        UpdateHudSeekDrag(hwnd, pt);
        return;
    }

    if (part == HudPart::Volume)
    {
        _hudVolumeDragging = true;
        SetCapture(hwnd);
        UpdateHudVolumeDrag(hwnd, pt);
        return;
    }

    if (part != HudPart::None)
    {
        SetCapture(hwnd);
    }

    InvalidateRect(hwnd, nullptr, FALSE);
}

void ViewerVLC::OnHudLButtonUp(HWND hwnd, POINT pt) noexcept
{
    _hudLastActivityTick = GetTickCount64();

    const HudPart part    = HitTestHud(hwnd, pt);
    const HudPart pressed = _hudPressed;
    _hudPressed           = HudPart::None;

    if (_hudSeekDragging)
    {
        _hudSeekDragging = false;
        if (GetCapture() == hwnd)
        {
            ReleaseCapture();
        }
        SeekAbsoluteMs(_hudDragTimeMs);
        if (_seekDragWasPlaying && _vlc && _vlc->player && _vlc->libvlc_media_player_play)
        {
            static_cast<void>(_vlc->libvlc_media_player_play(_vlc->player.get()));
        }
        _seekDragWasPlaying = false;
        ClearSeekPreview();
        UpdateHudOpacityTarget(hwnd, true);
        InvalidateRect(hwnd, nullptr, FALSE);
        return;
    }

    if (_hudVolumeDragging)
    {
        _hudVolumeDragging = false;
        if (GetCapture() == hwnd)
        {
            ReleaseCapture();
        }
        UpdateHudOpacityTarget(hwnd, true);
        InvalidateRect(hwnd, nullptr, FALSE);
        return;
    }

    if (GetCapture() == hwnd)
    {
        ReleaseCapture();
    }

    if (pressed != HudPart::None && pressed == part)
    {
        switch (pressed)
        {
            case HudPart::None: break;
            case HudPart::PlayPause: TogglePlayPause(); break;
            case HudPart::Stop: StopCommand(); break;
            case HudPart::Snapshot: TakeSnapshot(); break;
            case HudPart::Seek: break;
            case HudPart::Speed: StepPlaybackRate(1); break;
            case HudPart::VolumeMute: ToggleMute(); break;
            case HudPart::Volume: break;
        }
    }

    UpdateHudOpacityTarget(hwnd, true);
    InvalidateRect(hwnd, nullptr, FALSE);
}

void ViewerVLC::OnHudKeyDown(HWND hwnd, UINT vkey) noexcept
{
    if (vkey == VK_ESCAPE)
    {
        if (_isFullscreen)
        {
            SetFullscreen(false);
            return;
        }

        static_cast<void>(Close());
        return;
    }

    _hudLastActivityTick = GetTickCount64();

    const bool shift = (GetKeyState(VK_SHIFT) & 0x8000) != 0;
    if (vkey == VK_TAB)
    {
        CycleHudFocus(shift);
        UpdateHudOpacityTarget(hwnd, true);
        return;
    }

    if (vkey == VK_RETURN || vkey == VK_SPACE)
    {
        switch (_hudFocus)
        {
            case HudPart::None: break;
            case HudPart::PlayPause: TogglePlayPause(); break;
            case HudPart::Stop: StopCommand(); break;
            case HudPart::Snapshot: TakeSnapshot(); break;
            case HudPart::Seek: break;
            case HudPart::Speed: StepPlaybackRate(1); break;
            case HudPart::VolumeMute: ToggleMute(); break;
            case HudPart::Volume: break;
        }
        UpdateHudOpacityTarget(hwnd, true);
        return;
    }

    const int64_t len = _hudLengthMs;
    if (_hudFocus == HudPart::Seek && len > 0)
    {
        const int64_t stepSmall = std::max<int64_t>(1000, len / 200);
        const int64_t stepLarge = std::max<int64_t>(5000, len / 20);

        switch (vkey)
        {
            case VK_LEFT: SeekRelativeMs(-stepSmall); return;
            case VK_RIGHT: SeekRelativeMs(stepSmall); return;
            case VK_PRIOR: SeekRelativeMs(-stepLarge); return;
            case VK_NEXT: SeekRelativeMs(stepLarge); return;
            case VK_HOME: SeekAbsoluteMs(0); return;
            case VK_END: SeekAbsoluteMs(len); return;
            default: break;
        }
    }
    else if (_hudFocus == HudPart::Volume)
    {
        const int step = 5;
        switch (vkey)
        {
            case VK_UP: SetVolume(_hudVolumeValue + step); return;
            case VK_DOWN: SetVolume(_hudVolumeValue - step); return;
            case VK_LEFT: SetVolume(_hudVolumeValue - step); return;
            case VK_RIGHT: SetVolume(_hudVolumeValue + step); return;
            case VK_HOME: SetVolume(0); return;
            case VK_END: SetVolume(100); return;
            default: break;
        }
    }
    else if (_hudFocus == HudPart::Speed)
    {
        switch (vkey)
        {
            case VK_UP: StepPlaybackRate(1); return;
            case VK_DOWN: StepPlaybackRate(-1); return;
            case VK_LEFT: StepPlaybackRate(-1); return;
            case VK_RIGHT: StepPlaybackRate(1); return;
            case VK_PRIOR: StepPlaybackRate(1); return;
            case VK_NEXT: StepPlaybackRate(-1); return;
            case VK_HOME: SetPlaybackRate(1.0f); return;
            case VK_END: SetPlaybackRate(3.0f); return;
            default: break;
        }
    }
}

void ViewerVLC::OnHudMouseWheel(HWND /*hwnd*/, WPARAM wheelParam) noexcept
{
    const int wheelDelta = static_cast<short>(GET_WHEEL_DELTA_WPARAM(wheelParam));
    if (wheelDelta == 0)
    {
        return;
    }

    _hudLastActivityTick = GetTickCount64();

    if (_hudFocus == HudPart::Volume)
    {
        SetVolume(_hudVolumeValue + (wheelDelta > 0 ? 5 : -5));
        return;
    }

    if (_hudFocus == HudPart::Speed)
    {
        StepPlaybackRate(wheelDelta > 0 ? 1 : -1);
        return;
    }

    if (_hudFocus == HudPart::Seek && _hudLengthMs > 0)
    {
        SeekByWheel(wheelDelta, (GET_KEYSTATE_WPARAM(wheelParam) & MK_SHIFT) != 0, (GET_KEYSTATE_WPARAM(wheelParam) & MK_CONTROL) != 0);
        return;
    }

    SeekByWheel(wheelDelta, (GET_KEYSTATE_WPARAM(wheelParam) & MK_SHIFT) != 0, (GET_KEYSTATE_WPARAM(wheelParam) & MK_CONTROL) != 0);
}

void ViewerVLC::OnHudKillFocus(HWND hwnd) noexcept
{
    _hudPressed        = HudPart::None;
    _hudSeekDragging   = false;
    _hudVolumeDragging = false;
    if (GetCapture() == hwnd)
    {
        ReleaseCapture();
    }
    UpdateHudOpacityTarget(hwnd, true);
    InvalidateRect(hwnd, nullptr, FALSE);
}

void ViewerVLC::OnHudPaint(HWND hwnd) noexcept
{
    PAINTSTRUCT ps{};
    wil::unique_hdc_paint paintDc = wil::BeginPaint(hwnd, &ps);
    if (! paintDc)
    {
        return;
    }

    if (! EnsureHudDirect2D(hwnd) || ! _hudRenderTarget)
    {
        return;
    }

    RECT client{};
    if (GetClientRect(hwnd, &client) == 0)
    {
        return;
    }

    const int w            = std::max<LONG>(0, client.right - client.left);
    const int h            = std::max<LONG>(0, client.bottom - client.top);
    const UINT dpi         = GetDpiForWindow(hwnd);
    const HudLayout layout = ComputeHudLayout(w, h, dpi);
    const auto px          = [&](int dip) noexcept { return MulDiv(dip, static_cast<int>(dpi), 96); };

    const bool themed            = _hasTheme && ! _theme.highContrast;
    const COLORREF bg            = themed ? ColorRefFromArgb(_theme.backgroundArgb) : GetSysColor(COLOR_WINDOW);
    const COLORREF fg            = themed ? ColorRefFromArgb(_theme.textArgb) : GetSysColor(COLOR_WINDOWTEXT);
    const std::wstring_view seed = _currentPath.empty() ? std::wstring_view(L"ViewerVLC") : std::wstring_view(_currentPath.native());
    const COLORREF accent        = themed ? ResolveAccentColor(_theme, seed) : GetSysColor(COLOR_HIGHLIGHT);

    const uint8_t dimA       = static_cast<uint8_t>(std::lround(std::clamp(_hudOpacity, 0.0f, 1.0f) * 255.0f));
    const COLORREF fgDim     = BlendColorRefTruncate(bg, fg, dimA);
    const COLORREF accentDim = BlendColorRefTruncate(bg, accent, dimA);

    const COLORREF border    = themed ? BlendColorRefTruncate(bg, fg, 64u) : GetSysColor(COLOR_WINDOWFRAME);
    const COLORREF borderDim = BlendColorRefTruncate(bg, border, dimA);

    const COLORREF hoverFill     = BlendColorRefTruncate(bg, accent, 34u);
    const COLORREF hoverFillDim  = BlendColorRefTruncate(bg, hoverFill, dimA);
    const COLORREF pressFill     = BlendColorRefTruncate(bg, accent, 56u);
    const COLORREF pressFillDim  = BlendColorRefTruncate(bg, pressFill, dimA);
    const COLORREF buttonFill    = themed ? BlendColorRefTruncate(bg, fg, 18u) : GetSysColor(COLOR_BTNFACE);
    const COLORREF buttonFillDim = BlendColorRefTruncate(bg, buttonFill, dimA);
    const COLORREF mutedFill     = BlendColorRefTruncate(bg, accent, 44u);
    const COLORREF mutedFillDim  = BlendColorRefTruncate(bg, mutedFill, dimA);

    const uint8_t disabledA   = static_cast<uint8_t>(std::lround(static_cast<float>(dimA) * 0.55f));
    const COLORREF fgDisabled = BlendColorRefTruncate(bg, fg, disabledA);

    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushText;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushTextDisabled;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushAccent;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushBorder;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushHover;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushPress;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushButton;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushMutedButton;

    _hudRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(fgDim), brushText.put());
    _hudRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(fgDisabled), brushTextDisabled.put());
    _hudRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(accentDim), brushAccent.put());
    _hudRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(borderDim), brushBorder.put());
    _hudRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(hoverFillDim), brushHover.put());
    _hudRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(pressFillDim), brushPress.put());
    _hudRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(buttonFillDim), brushButton.put());
    _hudRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(mutedFillDim), brushMutedButton.put());

    const float radius = static_cast<float>(px(6));
    const float stroke = std::max(1.0f, static_cast<float>(px(1)));

    const bool hasPlayer = _vlc && _vlc->player != nullptr;
    const bool allowSeek = hasPlayer && _hudLengthMs > 0;

    const auto drawButtonBackground = [&](const RECT& rcBtn, HudPart part, bool enabled)
    {
        const bool hot         = (_hudHot == part);
        const bool pressed     = (_hudPressed == part);
        const bool focused     = (_hudFocus == part) && (GetFocus() == hwnd);
        const bool mutedButton = part == HudPart::VolumeMute && (_hudMuted || _hudVolumeValue == 0);

        ID2D1Brush* fillBrush = mutedButton ? brushMutedButton.get() : brushButton.get();
        if (enabled && pressed)
        {
            fillBrush = brushPress.get();
        }
        else if (enabled && (hot || focused))
        {
            fillBrush = brushHover.get();
        }

        if (fillBrush)
        {
            _hudRenderTarget->FillRoundedRectangle(D2D1::RoundedRect(RectFFromRect(rcBtn), radius, radius), fillBrush);
        }

        _hudRenderTarget->DrawRoundedRectangle(
            D2D1::RoundedRect(RectFFromRect(rcBtn), radius, radius), mutedButton ? brushAccent.get() : brushBorder.get(), stroke);

        if (focused)
        {
            const float focusStroke = stroke * 2.0f;
            _hudRenderTarget->DrawRoundedRectangle(D2D1::RoundedRect(RectFFromRect(rcBtn), radius + 1.0f, radius + 1.0f), brushAccent.get(), focusStroke);
        }
    };

    const auto drawIconGlyph = [&](const RECT& rcBtn, wchar_t glyph, ID2D1Brush* brush)
    {
        if (! _hudIconFormat || ! brush || glyph == L'\0')
        {
            return;
        }

        const wchar_t text[] = {glyph, L'\0'};
        _hudRenderTarget->DrawTextW(text, 1, _hudIconFormat.get(), RectFFromRect(rcBtn), brush, D2D1_DRAW_TEXT_OPTIONS_CLIP);
    };

    _hudRenderTarget->BeginDraw();
    _hudRenderTarget->Clear(ColorFFromColorRef(bg));

    drawButtonBackground(layout.play, HudPart::PlayPause, hasPlayer);
    drawIconGlyph(layout.play, GetHudPlayPauseGlyph(), hasPlayer ? brushText.get() : brushTextDisabled.get());

    const bool canStop = hasPlayer || _pendingLoadWorkCount != 0u;
    drawButtonBackground(layout.stop, HudPart::Stop, canStop);
    drawIconGlyph(layout.stop, kHudGlyphStop, canStop ? brushText.get() : brushTextDisabled.get());

    drawButtonBackground(layout.snapshot, HudPart::Snapshot, hasPlayer);
    drawIconGlyph(layout.snapshot, kHudGlyphSnapshot, hasPlayer ? brushText.get() : brushTextDisabled.get());

    // Seek bar
    const RECT trackRc      = layout.seekTrack;
    const float trackRadius = std::max(1.0f, static_cast<float>(px(3)));
    _hudRenderTarget->FillRoundedRectangle(D2D1::RoundedRect(RectFFromRect(trackRc), trackRadius, trackRadius), brushBorder.get());

    const int trackW    = std::max(1, static_cast<int>(trackRc.right - trackRc.left));
    const int64_t lenMs = _hudLengthMs;
    const int64_t posMs = _hudSeekDragging ? _hudDragTimeMs : _hudTimeMs;
    const double ratio  = (lenMs > 0) ? std::clamp(static_cast<double>(posMs) / static_cast<double>(lenMs), 0.0, 1.0) : 0.0;
    const int fillW     = static_cast<int>(std::lround(static_cast<double>(trackW) * ratio));
    if (fillW > 0)
    {
        RECT fillRc  = trackRc;
        fillRc.right = std::min(trackRc.right, trackRc.left + fillW);
        _hudRenderTarget->FillRoundedRectangle(D2D1::RoundedRect(RectFFromRect(fillRc), trackRadius, trackRadius),
                                               allowSeek ? brushAccent.get() : brushBorder.get());
    }

    const float thumbX = static_cast<float>(trackRc.left + fillW);
    const float thumbY = (static_cast<float>(trackRc.top) + static_cast<float>(trackRc.bottom)) * 0.5f;
    const float thumbR = std::max(3.0f, static_cast<float>(px(6)));
    const D2D1_ELLIPSE thumb{D2D1::Point2F(thumbX, thumbY), thumbR, thumbR};
    _hudRenderTarget->FillEllipse(thumb, allowSeek ? brushText.get() : brushTextDisabled.get());
    _hudRenderTarget->DrawEllipse(thumb, allowSeek ? brushAccent.get() : brushBorder.get(), stroke);

    const bool seekFocused = (_hudFocus == HudPart::Seek) && (GetFocus() == hwnd);
    if (seekFocused)
    {
        RECT focusRc = layout.seekHit;
        focusRc.top += px(6);
        focusRc.bottom -= px(6);
        _hudRenderTarget->DrawRoundedRectangle(D2D1::RoundedRect(RectFFromRect(focusRc), radius, radius), brushAccent.get(), stroke * 2.0f);
    }

    // Time label
    if (! IsRectEmpty(&layout.time) && _hudMonoFormat)
    {
        const std::wstring label =
            (lenMs > 0) ? std::format(L"{} / {}", FormatDurationMs(static_cast<libvlc_time_t>(posMs)), FormatDurationMs(static_cast<libvlc_time_t>(lenMs)))
                        : LoadEmbeddedStringResource(g_hInstance, IDS_VIEWERVLC_LABEL_TIME_UNKNOWN);

        const D2D1_RECT_F textRc = RectFFromRect(layout.time);
        _hudRenderTarget->DrawTextW(
            label.c_str(), static_cast<UINT32>(label.size()), _hudMonoFormat.get(), textRc, brushText.get(), D2D1_DRAW_TEXT_OPTIONS_CLIP);
    }

    // Speed
    if (! IsRectEmpty(&layout.speed))
    {
        drawButtonBackground(layout.speed, HudPart::Speed, hasPlayer);
        if (_hudTextFormat)
        {
            const std::wstring rateText = FormatPlaybackRate(_hudRate);
            const D2D1_RECT_F rateRc    = RectFFromRect(layout.speed);
            _hudRenderTarget->DrawTextW(rateText.c_str(),
                                        static_cast<UINT32>(rateText.size()),
                                        _hudTextFormat.get(),
                                        rateRc,
                                        hasPlayer ? brushText.get() : brushTextDisabled.get(),
                                        D2D1_DRAW_TEXT_OPTIONS_CLIP);
        }
    }

    // Volume mute and slider
    drawButtonBackground(layout.volumeMute, HudPart::VolumeMute, true);
    const bool mutedVolume = _hudMuted || _hudVolumeValue == 0;
    drawIconGlyph(layout.volumeMute, GetHudVolumeGlyph(), mutedVolume ? brushAccent.get() : brushText.get());

    if (! IsRectEmpty(&layout.volumeHit))
    {
        const RECT volumeTrack   = layout.volumeTrack;
        const float volumeRadius = std::max(1.0f, static_cast<float>(px(3)));
        _hudRenderTarget->FillRoundedRectangle(D2D1::RoundedRect(RectFFromRect(volumeTrack), volumeRadius, volumeRadius), brushBorder.get());

        const int volumeTrackW = std::max(1, static_cast<int>(volumeTrack.right - volumeTrack.left));
        const double vRatio    = std::clamp(static_cast<double>(_hudVolumeValue) / 100.0, 0.0, 1.0);
        RECT volumeFill        = volumeTrack;
        volumeFill.right       = std::min(volumeTrack.right, volumeTrack.left + static_cast<int>(std::lround(static_cast<double>(volumeTrackW) * vRatio)));
        if (volumeFill.right > volumeFill.left)
        {
            _hudRenderTarget->FillRoundedRectangle(D2D1::RoundedRect(RectFFromRect(volumeFill), volumeRadius, volumeRadius),
                                                   mutedVolume ? brushMutedButton.get() : brushAccent.get());
        }

        const float thumbVx = static_cast<float>(volumeFill.right);
        const float thumbVy = (static_cast<float>(volumeTrack.top) + static_cast<float>(volumeTrack.bottom)) * 0.5f;
        const D2D1_ELLIPSE volumeThumb{D2D1::Point2F(thumbVx, thumbVy), thumbR, thumbR};
        _hudRenderTarget->FillEllipse(volumeThumb, brushText.get());
        _hudRenderTarget->DrawEllipse(volumeThumb, brushAccent.get(), stroke);

        const bool volFocused = (_hudFocus == HudPart::Volume) && (GetFocus() == hwnd);
        if (volFocused)
        {
            RECT focusRc = layout.volumeHit;
            focusRc.top += px(6);
            focusRc.bottom -= px(6);
            _hudRenderTarget->DrawRoundedRectangle(D2D1::RoundedRect(RectFFromRect(focusRc), radius, radius), brushAccent.get(), stroke * 2.0f);
        }
    }

    // Top border line
    _hudRenderTarget->DrawLine(D2D1::Point2F(0.0f, 0.5f), D2D1::Point2F(static_cast<float>(w), 0.5f), brushBorder.get(), stroke);

    const HRESULT hr = _hudRenderTarget->EndDraw();
    if (hr == D2DERR_RECREATE_TARGET)
    {
        DiscardHudRenderTarget();
    }
}

void ViewerVLC::OnOverlayPaint(HWND hwnd) noexcept
{
    PAINTSTRUCT ps{};
    wil::unique_hdc_paint paintDc = wil::BeginPaint(hwnd, &ps);
    if (! paintDc)
    {
        return;
    }

    if (! EnsureOverlayDirect2D(hwnd) || ! _overlayRenderTarget)
    {
        return;
    }

    RECT rc{};
    if (GetClientRect(hwnd, &rc) == 0)
    {
        return;
    }

    const int w = std::max<LONG>(0, rc.right - rc.left);
    const int h = std::max<LONG>(0, rc.bottom - rc.top);
    if (w <= 0 || h <= 0)
    {
        return;
    }

    const UINT dpi = GetDpiForWindow(hwnd);
    const auto px  = [&](int dip) noexcept { return MulDiv(dip, static_cast<int>(dpi), 96); };

    const bool themed = _hasTheme && ! _theme.highContrast;

    const COLORREF cardBg = themed ? ColorRefFromArgb(_theme.alertInfoBackgroundArgb) : GetSysColor(COLOR_INFOBK);
    const COLORREF cardFg = themed ? ColorRefFromArgb(_theme.alertInfoTextArgb) : GetSysColor(COLOR_INFOTEXT);

    const std::wstring_view seed = _currentPath.empty() ? std::wstring_view(L"ViewerVLC") : std::wstring_view(_currentPath.native());
    const COLORREF accent        = themed ? ResolveAccentColor(_theme, seed) : GetSysColor(COLOR_HIGHLIGHT);
    const COLORREF border        = themed ? BlendColorRefTruncate(cardBg, accent, 92u) : GetSysColor(COLOR_HIGHLIGHT);

    const COLORREF linkFg    = themed ? accent : GetSysColor(COLOR_HOTLIGHT);
    const COLORREF linkFgHot = themed ? BlendColorRefTruncate(linkFg, cardFg, 96u) : GetSysColor(COLOR_HIGHLIGHT);

    const int stripeW = px(6);
    const int padding = px(16);
    const int gap     = px(8);

    const float radius = static_cast<float>(px(8));
    const float stroke = std::max(1.0f, static_cast<float>(px(1)));

    RECT contentRc{padding + stripeW, padding, w - padding, h - padding};
    if (contentRc.right <= contentRc.left || contentRc.bottom <= contentRc.top)
    {
        return;
    }

    RECT textContentRc = contentRc;
    if (_loadingUiVisible)
    {
        const int spinnerReserve = px(kLoadingSpinnerTextReserveDip);
        const int minTextWidth   = px(220);
        if ((textContentRc.right - spinnerReserve) >= (textContentRc.left + minTextWidth))
        {
            textContentRc.right -= spinnerReserve;
        }
    }

    const std::wstring title     = GetOverlayTitleText();
    const std::wstring body      = GetOverlayBodyText();
    const std::wstring linkLabel = GetOverlayLinkLabelText();

    RECT titleRc   = textContentRc;
    titleRc.bottom = titleRc.top;
    int y          = textContentRc.top;

    if (! title.empty() && _hudDWriteFactory && _overlayTitleFormat)
    {
        wil::com_ptr_nothrow<IDWriteTextLayout> titleLayout;
        const float layoutW = static_cast<float>(textContentRc.right - textContentRc.left);
        const float layoutH = static_cast<float>(textContentRc.bottom - textContentRc.top);
        if (SUCCEEDED(_hudDWriteFactory->CreateTextLayout(
                title.c_str(), static_cast<UINT32>(title.size()), _overlayTitleFormat.get(), layoutW, layoutH, titleLayout.put())))
        {
            DWRITE_TEXT_METRICS metrics{};
            if (SUCCEEDED(titleLayout->GetMetrics(&metrics)))
            {
                const int titleH = std::max(0, static_cast<int>(std::ceil(metrics.height)));
                titleRc.bottom   = std::min(textContentRc.bottom, titleRc.top + titleH);
                y                = std::min(textContentRc.bottom, titleRc.bottom + gap);
            }
        }
    }

    RECT linkRc{};
    _overlayLinkRect = {};
    wil::com_ptr_nothrow<IDWriteTextLayout> linkLayout;

    if (! linkLabel.empty() && _hudDWriteFactory && _overlayLinkFormat)
    {
        const float layoutW = static_cast<float>(textContentRc.right - textContentRc.left);
        const float layoutH = static_cast<float>(textContentRc.bottom - textContentRc.top);
        if (SUCCEEDED(_hudDWriteFactory->CreateTextLayout(
                linkLabel.c_str(), static_cast<UINT32>(linkLabel.size()), _overlayLinkFormat.get(), layoutW, layoutH, linkLayout.put())))
        {
            DWRITE_TEXT_METRICS metrics{};
            if (SUCCEEDED(linkLayout->GetMetrics(&metrics)))
            {
                const int linkW = std::max(0, static_cast<int>(std::ceil(metrics.widthIncludingTrailingWhitespace)));
                const int linkH = std::max(0, static_cast<int>(std::ceil(metrics.height)));

                linkRc.left   = textContentRc.left;
                linkRc.right  = std::min(textContentRc.right, textContentRc.left + linkW);
                linkRc.bottom = textContentRc.bottom;
                linkRc.top    = std::max(y, static_cast<int>(linkRc.bottom) - linkH);

                if (! IsRectEmpty(&linkRc))
                {
                    _overlayLinkRect = linkRc;
                }
            }

            const DWRITE_TEXT_RANGE full{0, static_cast<UINT32>(linkLabel.size())};
            static_cast<void>(linkLayout->SetUnderline(TRUE, full));
        }
    }

    RECT bodyRc = textContentRc;
    bodyRc.top  = y;
    if (! IsRectEmpty(&linkRc))
    {
        bodyRc.bottom = std::max(bodyRc.top, linkRc.top - gap);
    }

    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushText;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushBorder;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushAccent;
    wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushLink;

    _overlayRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(cardFg), brushText.put());
    _overlayRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(border), brushBorder.put());
    _overlayRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(accent), brushAccent.put());
    _overlayRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(_overlayLinkHot ? linkFgHot : linkFg), brushLink.put());

    _overlayRenderTarget->BeginDraw();
    _overlayRenderTarget->Clear(ColorFFromColorRef(cardBg));

    const D2D1_RECT_F cardRc = D2D1::RectF(0.5f, 0.5f, static_cast<float>(w) - 0.5f, static_cast<float>(h) - 0.5f);
    _overlayRenderTarget->DrawRoundedRectangle(D2D1::RoundedRect(cardRc, radius, radius), brushBorder.get(), stroke);

    const D2D1_RECT_F stripeRc = D2D1::RectF(1.0f, 1.0f, static_cast<float>(1 + stripeW), static_cast<float>(h) - 1.0f);
    _overlayRenderTarget->FillRectangle(stripeRc, brushAccent.get());

    if (_loadingUiVisible)
    {
        const ULONGLONG elapsed                = (_loadingStartedTick != 0) ? (GetTickCount64() - _loadingStartedTick) : 0;
        const LoadingSpinnerVisualSpec spinner = MakeLoadingSpinnerVisualSpec(_hasTheme ? &_theme : nullptr, themed, dpi, accent, seed);
        const int activeIndex                  = static_cast<int>((elapsed / 90) % static_cast<ULONGLONG>(spinner.dotCount));
        const float centerX                    = static_cast<float>(contentRc.right) - spinner.rightInsetPx;
        const float centerY                    = static_cast<float>(contentRc.top) + spinner.topInsetPx;

        wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushHalo;
        _overlayRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(BlendColorRefTruncate(cardBg, accent, 44u)), brushHalo.put());
        if (brushHalo)
        {
            const D2D1_ELLIPSE halo{D2D1::Point2F(centerX, centerY), spinner.haloRadiusPx, spinner.haloRadiusPx};
            _overlayRenderTarget->DrawEllipse(halo, brushHalo.get(), std::max(1.0f, stroke));
        }

        for (int i = 0; i < spinner.dotCount; ++i)
        {
            const double angle     = (-1.57079632679489661923) + ((static_cast<double>(i) / static_cast<double>(spinner.dotCount)) * 6.28318530717958647692);
            const int distance     = (spinner.dotCount + i - activeIndex) % spinner.dotCount;
            const float freshness  = 1.0f - (static_cast<float>(distance) / static_cast<float>(spinner.dotCount));
            const uint8_t alpha    = static_cast<uint8_t>(std::clamp(82.0f + (freshness * 173.0f), 82.0f, 255.0f));
            const float dotR       = spinner.dotRadiusPx + ((spinner.activeDotRadiusPx - spinner.dotRadiusPx) * freshness);
            const COLORREF dotBase = ResolveLoadingSpinnerDotColor(spinner, i);
            wil::com_ptr_nothrow<ID2D1SolidColorBrush> brushDot;
            _overlayRenderTarget->CreateSolidColorBrush(ColorFFromColorRef(BlendColorRefTruncate(cardBg, dotBase, alpha)), brushDot.put());
            if (brushDot)
            {
                const D2D1_ELLIPSE dot{D2D1::Point2F(centerX + static_cast<float>(std::cos(angle)) * spinner.orbitPx,
                                                     centerY + static_cast<float>(std::sin(angle)) * spinner.orbitPx),
                                       dotR,
                                       dotR};
                _overlayRenderTarget->FillEllipse(dot, brushDot.get());
            }
        }
    }

    if (titleRc.bottom > titleRc.top && _overlayTitleFormat)
    {
        _overlayRenderTarget->DrawTextW(
            title.c_str(), static_cast<UINT32>(title.size()), _overlayTitleFormat.get(), RectFFromRect(titleRc), brushText.get(), D2D1_DRAW_TEXT_OPTIONS_CLIP);
    }

    if (! body.empty() && bodyRc.bottom > bodyRc.top && _overlayBodyFormat)
    {
        _overlayRenderTarget->DrawTextW(
            body.c_str(), static_cast<UINT32>(body.size()), _overlayBodyFormat.get(), RectFFromRect(bodyRc), brushText.get(), D2D1_DRAW_TEXT_OPTIONS_CLIP);
    }

    if (! IsRectEmpty(&linkRc) && linkLayout)
    {
        const D2D1_POINT_2F origin{static_cast<float>(linkRc.left), static_cast<float>(linkRc.top)};
        _overlayRenderTarget->DrawTextLayout(origin, linkLayout.get(), brushLink.get(), D2D1_DRAW_TEXT_OPTIONS_CLIP);
    }

    const HRESULT hr = _overlayRenderTarget->EndDraw();
    if (hr == D2DERR_RECREATE_TARGET)
    {
        DiscardOverlayRenderTarget();
    }
}

void ViewerVLC::OnOverlayMouseMove(HWND hwnd, POINT pt) noexcept
{
    const bool hot = PtInRect(&_overlayLinkRect, pt) != 0;
    if (hot != _overlayLinkHot)
    {
        _overlayLinkHot = hot;
        InvalidateRect(hwnd, nullptr, TRUE);
    }

    if (! _overlayTrackingMouse)
    {
        TRACKMOUSEEVENT tme{};
        tme.cbSize    = sizeof(tme);
        tme.dwFlags   = TME_LEAVE;
        tme.hwndTrack = hwnd;
        if (TrackMouseEvent(&tme) != 0)
        {
            _overlayTrackingMouse = true;
        }
    }
}

void ViewerVLC::OnOverlayMouseLeave(HWND hwnd) noexcept
{
    _overlayTrackingMouse = false;
    if (_overlayLinkHot)
    {
        _overlayLinkHot = false;
        InvalidateRect(hwnd, nullptr, TRUE);
    }
}

void ViewerVLC::OnOverlayLButtonUp(HWND hwnd, POINT pt) noexcept
{
    if (PtInRect(&_overlayLinkRect, pt) == 0)
    {
        return;
    }

    const std::wstring url = GetOverlayLinkUrl();
    if (url.empty())
    {
        return;
    }

    static_cast<void>(ShellExecuteW(_hWnd ? _hWnd.get() : hwnd, L"open", url.c_str(), nullptr, nullptr, SW_SHOWNORMAL));
}

LRESULT ViewerVLC::OnOverlaySetCursor(HWND /*hwnd*/) noexcept
{
    if (! _overlayLinkHot)
    {
        return FALSE;
    }

    HCURSOR cursor = LoadCursorW(nullptr, IDC_HAND);
    if (! cursor)
    {
        cursor = LoadCursorW(nullptr, IDC_ARROW);
    }

    SetCursor(cursor);
    return TRUE;
}

std::wstring ViewerVLC::GetOverlayTitleText() const
{
    if (_loadingUiVisible)
    {
        return LoadStringResource(g_hInstance, IDS_VIEWERVLC_LOADING_TITLE);
    }
    return LoadStringResource(g_hInstance, _overlayErrorKind == OverlayErrorKind::Installation ? IDS_VIEWERVLC_MISSING_TITLE : IDS_VIEWERVLC_ERROR_TITLE);
}

std::wstring ViewerVLC::GetOverlayBodyText() const
{
    if (_loadingUiVisible)
    {
        return LoadStringResource(g_hInstance, IDS_VIEWERVLC_LOADING_BODY);
    }

    if (_overlayErrorKind != OverlayErrorKind::Installation)
    {
        return _overlayDetails;
    }
    std::wstring message = LoadStringResource(g_hInstance, IDS_VIEWERVLC_MISSING_BODY);
    if (! _overlayDetails.empty())
    {
        message = std::format(L"{}\r\n\r\n{}", message, _overlayDetails);
    }
    return message;
}

std::wstring ViewerVLC::GetOverlayLinkLabelText() const
{
    if (_loadingUiVisible || ! _missingUiVisible || _overlayErrorKind != OverlayErrorKind::Installation)
    {
        return {};
    }
    return LoadStringResource(g_hInstance, IDS_VIEWERVLC_MISSING_LINK_LABEL);
}

std::wstring ViewerVLC::GetOverlayLinkUrl() const
{
    if (_loadingUiVisible || ! _missingUiVisible || _overlayErrorKind != OverlayErrorKind::Installation)
    {
        return {};
    }
    return L"https://www.videolan.org/vlc/";
}

bool ViewerVLC::BuildVlcLoadSpec(const ViewerVlcConfig& config, VlcLoadSpec& spec, std::wstring& outError, OverlayErrorKind& outErrorKind) noexcept
{
    outError.clear();
    outErrorKind = OverlayErrorKind::Playback;
    spec         = {};

    if (! IsValidVlcConfiguration(config.avcodecHw, config.videoOutput, config.audioOutput, config.audioVisualization, config.extraArgs))
    {
        outError = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_CONFIGURATION_REJECTED);
        return false;
    }

    std::filesystem::path installDir;
    if (! config.vlcInstallPath.empty())
    {
        const std::filesystem::path configured = NormalizeVlcInstallPath(config.vlcInstallPath);
        if (IsVlcInstallDir(configured))
        {
            installDir = configured;
        }
        else
        {
            outError = FormatStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_CONFIGURED_PATH_INVALID_FMT, configured.wstring());
        }
    }

    if (installDir.empty() && config.autoDetectVlc)
    {
        const auto detected = AutoDetectVlcInstallDir();
        if (detected.has_value())
        {
            installDir = detected.value();
        }
    }

    if (installDir.empty())
    {
        outErrorKind = OverlayErrorKind::Installation;
        if (outError.empty())
        {
            outError = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_INSTALL_NOT_FOUND);
        }
        return false;
    }

    spec.installDir = installDir;
    spec.argStorage.reserve(16);
    spec.argStorage.emplace_back("--no-video-title-show");
    if (config.quiet)
    {
        spec.argStorage.emplace_back("--quiet");
    }

    if (config.fileCachingMs > 0)
    {
        spec.argStorage.push_back(std::format("--file-caching={}", config.fileCachingMs));
    }

    if (config.networkCachingMs > 0)
    {
        spec.argStorage.push_back(std::format("--network-caching={}", config.networkCachingMs));
    }

    if (! config.avcodecHw.empty())
    {
        spec.argStorage.push_back(std::format("--avcodec-hw={}", config.avcodecHw));
    }

    if (! config.videoOutput.empty())
    {
        spec.argStorage.push_back(std::format("--vout={}", config.videoOutput));
    }

    if (! config.audioOutput.empty())
    {
        spec.argStorage.push_back(std::format("--aout={}", config.audioOutput));
    }

    if (! config.extraArgs.empty())
    {
        std::vector<std::string> extra;
        if (! SplitVlcArgs(config.extraArgs, extra))
        {
            outError = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_CONFIGURATION_REJECTED);
            return false;
        }
        for (const auto& a : extra)
        {
            if (! a.empty())
            {
                spec.argStorage.push_back(a);
            }
        }
    }

    spec.instanceArgsKey.reserve(spec.argStorage.size() * 32);
    for (const auto& a : spec.argStorage)
    {
        spec.instanceArgsKey.append(a);
        spec.instanceArgsKey.push_back('\n');
    }

    return true;
}

std::unique_ptr<VlcState> ViewerVLC::LoadVlcState(const VlcLoadSpec& spec, std::wstring& outError) noexcept
{
    outError.clear();
    auto state             = std::make_unique<VlcState>();
    state->installDir      = spec.installDir;
    state->instanceArgsKey = spec.instanceArgsKey;

    const std::filesystem::path dllPath = spec.installDir / L"libvlc.dll";

    HMODULE module = LoadLibraryExW(dllPath.c_str(), nullptr, kVlcModuleLoadFlags);
    if (! module)
    {
        const DWORD lastError = GetLastError();
        outError              = FormatStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_LOAD_DLL_FAILED_FMT, dllPath.wstring(), lastError);
        return nullptr;
    }

    state->module.reset(module);

    bool ok = true;
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_new", state->libvlc_new);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_release", state->libvlc_release);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_new_path", state->libvlc_media_new_path);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_new_location", state->libvlc_media_new_location);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_add_option", state->libvlc_media_add_option);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_release", state->libvlc_media_release);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_new_from_media", state->libvlc_media_player_new_from_media);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_set_media", state->libvlc_media_player_set_media);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_release", state->libvlc_media_player_release);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_set_hwnd", state->libvlc_media_player_set_hwnd);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_play", state->libvlc_media_player_play);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_pause", state->libvlc_media_player_pause);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_stop", state->libvlc_media_player_stop);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_is_playing", state->libvlc_media_player_is_playing);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_get_time", state->libvlc_media_player_get_time);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_set_time", state->libvlc_media_player_set_time);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_get_length", state->libvlc_media_player_get_length);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_audio_set_volume", state->libvlc_audio_set_volume);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_audio_get_volume", state->libvlc_audio_get_volume);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_video_take_snapshot", state->libvlc_video_take_snapshot);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_set_rate", state->libvlc_media_player_set_rate);
    ok      = ok && TryLoadProc(state->module.get(), "libvlc_media_player_get_rate", state->libvlc_media_player_get_rate);

    if (! ok)
    {
        outError = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_EXPORTS_MISSING);
        return nullptr;
    }
    static_cast<void>(TryLoadProc(state->module.get(), "libvlc_retain", state->libvlc_retain));

    state->instance.get_deleter().release = state->libvlc_release;
    state->media.get_deleter().release    = state->libvlc_media_release;
    state->player.get_deleter().release   = state->libvlc_media_player_release;

    std::vector<const char*> argv;
    argv.reserve(spec.argStorage.size());
    for (const auto& a : spec.argStorage)
    {
        argv.push_back(a.c_str());
    }

    libvlc_instance_t* inst = state->libvlc_new(static_cast<int>(argv.size()), argv.data());
    if (! inst)
    {
        outError = LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_LIBVLC_NEW_FAILED);
        return nullptr;
    }

    state->instance.reset(inst);
    return state;
}

void ViewerVLC::CancelPendingMediaOpen() noexcept
{
    _mediaSwitchRestartRequested = false;
    _pendingMediaPath.clear();
    _initialLoadRestartRequested = false;
    _pendingInitialLoadPath.clear();
    if (_mediaSwitchCanceled)
        _mediaSwitchCanceled->store(true, std::memory_order_release);
}

void ViewerVLC::BeginAsyncVlcLoad(const std::filesystem::path& path) noexcept
{
    if (! _hWnd || _closePending)
        return;
    const uint64_t requestId = ++_asyncOpenGeneration;
    if (_mediaSwitchInFlight)
    {
        _pendingMediaPath            = path;
        _mediaSwitchRestartRequested = true;
        _mediaSwitchCanceled->store(true, std::memory_order_release);
        ++_mediaSwitchCoalesced;
        SetMissingUiVisible(false, {});
        SetLoadingUiVisible(true);
        return;
    }
    if (_initialLoadInFlight)
    {
        _pendingInitialLoadPath      = path;
        _initialLoadRestartRequested = true;
        ++_initialLoadCoalesced;
        Debug::Perf::Emit(L"viewer.vlc.queue", L"initial-coalesced", 0u, requestId, _windowIdentity, S_OK);
        SetMissingUiVisible(false, {});
        SetLoadingUiVisible(true);
        return;
    }
    const bool initialLoad = _vlc == nullptr;
    QueueAsyncVlcLoad(path, std::move(_vlc), requestId, initialLoad);
}

void ViewerVLC::QueueAsyncVlcLoad(const std::filesystem::path& path, std::unique_ptr<VlcState> state, uint64_t requestId, bool initialLoad) noexcept
{
    if (! _hWnd || _closePending)
    {
        RetireVlcStateAsync(std::move(state), false);
        return;
    }

    if (initialLoad)
        _initialLoadInFlight = true;
    ++_pendingLoadWorkCount;
    auto pendingOnFailure = wil::scope_exit([&]() noexcept
    {
        if (_pendingLoadWorkCount > 0u)
            --_pendingLoadWorkCount;
        if (initialLoad)
        {
            _initialLoadInFlight         = false;
            _initialLoadRestartRequested = false;
            _pendingInitialLoadPath.clear();
        }
        EnsureVlcCleanupProgress();
        CompleteCloseAfterCleanup();
    });
    auto work             = std::make_unique<VlcAsyncLoadWork>();
    work->moduleKeepAlive = AcquireModuleReferenceFromAddress(&kViewerVlcModuleAnchor);
    if (! work->moduleKeepAlive)
    {
        ++_loadQueueRejected;
        RetireVlcStateAsync(std::move(state), false);
        SetLoadingUiVisible(false);
        SetMissingUiVisible(true, LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_ASYNC_SUBMIT_FAILED));
        Debug::Perf::Emit(L"viewer.vlc.queue", L"module-pin-failed", 0u, _asyncOpenGeneration, _windowIdentity, HRESULT_FROM_WIN32(ERROR_MOD_NOT_FOUND));
        return;
    }
    work->self             = static_cast<IViewer*>(this);
    work->owner            = this;
    work->hwnd             = _hWnd.get();
    work->requestId        = requestId;
    work->windowIdentity   = _windowIdentity;
    work->initialLoad      = initialLoad;
    work->path             = path;
    work->config           = _config;
    work->state            = std::move(state);
    const bool mediaSwitch = work->state != nullptr && ! initialLoad;
    if (work->state && work->state->instance && work->state->module)
    {
        work->reusableInstallDir      = work->state->installDir;
        work->reusableInstanceArgsKey = work->state->instanceArgsKey;
        work->hasReusableInstance     = true;
    }
    if (mediaSwitch)
    {
        RemoveVideoChildWheelForwarding();
        _mediaSwitchInFlight  = true;
        _mediaSwitchRequestId = requestId;
        _mediaSwitchCanceled  = std::make_shared<std::atomic_bool>(false);
        work->canceled        = _mediaSwitchCanceled;
    }
#ifdef ENABLE_TESTS
    work->delayMs                 = _debugLoadDelayMs;
    const bool failLoadPost       = std::exchange(_debugFailNextLoadCompletionPost, false);
    const bool failMediaPost      = mediaSwitch && std::exchange(_debugFailNextMediaCompletionPost, false);
    work->failCompletionPost      = failLoadPost || failMediaPost;
    const bool failLoadSubmit     = std::exchange(_debugFailNextLoadSubmit, false);
    const bool failMediaSubmit    = mediaSwitch && std::exchange(_debugFailNextMediaSubmit, false);
    const bool forceSubmitFailure = failLoadSubmit || failMediaSubmit;
    if (mediaSwitch)
    {
        work->mediaReleaseGate          = _debugMediaSwitchReleaseGate;
        work->state->cleanupDelayMs     = _debugStopDelayMs;
        work->state->cleanupReleaseGate = _debugStopReleaseGate;
    }
#else
    constexpr bool forceSubmitFailure = false;
#endif
    const uint64_t submittedWindowIdentity = work->windowIdentity;
    SetMissingUiVisible(false, {});
    SetLoadingUiVisible(true);

    const BOOL queued = forceSubmitFailure ? FALSE
                                           : TrySubmitThreadpoolCallback(
                                                 [](PTP_CALLBACK_INSTANCE instance, void* context) noexcept
    {
        std::unique_ptr<VlcAsyncLoadWork> work(static_cast<VlcAsyncLoadWork*>(context));
        if (work && work->moduleKeepAlive)
        {
            TransferModulePinToCallbackReturn(instance, work->moduleKeepAlive);
        }

        const auto startedAt = std::chrono::steady_clock::now();
#ifdef ENABLE_TESTS
        ApplyDebugStopDelay(work->delayMs);
#endif

        auto result             = std::make_unique<VlcAsyncLoadResult>();
        result->moduleKeepAlive = AcquireModuleReferenceFromAddress(&kViewerVlcModuleAnchor);
        result->requestId       = work->requestId;
        result->windowIdentity  = work->windowIdentity;
        result->initialLoad     = work->initialLoad;
        result->path            = work->path;
        result->self            = work->self;
        result->owner           = work->owner;
        result->mediaSwitch     = work->canceled != nullptr;
        result->state           = std::move(work->state);
#ifdef ENABLE_TESTS
        ApplyDebugStopDelay(0u, work->mediaReleaseGate);
#endif

        // Prefix only the I/O spelling; keep the user's path for identity, navigation, and diagnostics.
        const std::filesystem::path ioPath(Common::Paths::ToExtendedWin32Path(work->path.lexically_normal().make_preferred().native()));
        // status follows links and retains native not-found errors that exists would clear.
        std::error_code pathError;
        const std::filesystem::file_status status = std::filesystem::status(ioPath, pathError);
        if (pathError)
        {
            const DWORD lastError = static_cast<DWORD>(pathError.value());
            result->error         = FormatStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_FILE_ACCESS_FAILED_FMT, work->path.wstring(), lastError);
            result->hr            = HRESULT_FROM_WIN32(lastError);
        }
        else if (! std::filesystem::is_regular_file(status))
        {
            result->error = FormatStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_NOT_REGULAR_FILE_FMT, work->path.wstring());
            result->hr    = HRESULT_FROM_WIN32(ERROR_DIRECTORY);
        }
        else
        {
            VlcLoadSpec spec{};
            if (! BuildVlcLoadSpec(work->config, spec, result->error, result->errorKind))
            {
                result->hr = HRESULT_FROM_WIN32(ERROR_MOD_NOT_FOUND);
            }
            else
            {
                const bool reuse =
                    work->hasReusableInstance && work->reusableInstallDir == spec.installDir && work->reusableInstanceArgsKey == spec.instanceArgsKey;
                if (! reuse)
                {
                    result->retiredState = std::move(result->state);
                    result->state        = LoadVlcState(spec, result->error);
                }
                if (work->canceled && work->canceled->load(std::memory_order_acquire))
                    result->hr = HRESULT_FROM_WIN32(ERROR_CANCELLED);
                else if (result->state)
                {
                    result->hr            = result->state->PrepareMedia(work->path, work->config.audioVisualization, result->error);
                    result->mediaPrepared = SUCCEEDED(result->hr);
                }
                else
                    result->hr = HRESULT_FROM_WIN32(ERROR_MOD_NOT_FOUND);
            }
        }

        result->elapsedUs = Debug::Perf::ElapsedUs(startedAt);
        Debug::Perf::Emit(L"viewer.vlc.load_us", L"worker", result->elapsedUs, result->requestId, result->windowIdentity, result->hr);

#ifdef ENABLE_TESTS
        const bool forceCompletionPostFailure = work->failCompletionPost;
#else
        constexpr bool forceCompletionPostFailure = false;
#endif
        const HRESULT completionHr = result->hr;
        if (! result->moduleKeepAlive)
        {
            result.reset();
            g_asyncResultPostFailures.fetch_add(1, std::memory_order_acq_rel);
            if (work->owner)
            {
                work->owner->RecordAsyncFallbackCompletion(AsyncFallbackCompletion{.kind           = AsyncFallbackKind::Load,
                                                                                   .requestId      = work->requestId,
                                                                                   .windowIdentity = work->windowIdentity,
                                                                                   .hr             = HRESULT_FROM_WIN32(ERROR_MOD_NOT_FOUND)});
            }
            NotifyVlcAsyncFallback(work->hwnd, work->windowIdentity);
            Debug::Warning(L"ViewerVLC: could not pin the module for the async VLC initialization result.");
            return;
        }
        const bool posted = ! forceCompletionPostFailure && PostMessagePayload(work->hwnd, WndMsg::kViewerVlcAsyncOpenComplete, 0, std::move(result));
        if (! posted)
        {
            result.reset();
            g_asyncResultPostFailures.fetch_add(1, std::memory_order_acq_rel);
            if (work->owner)
            {
                work->owner->RecordAsyncFallbackCompletion(AsyncFallbackCompletion{
                    .kind = AsyncFallbackKind::Load, .requestId = work->requestId, .windowIdentity = work->windowIdentity, .hr = completionHr});
            }
            NotifyVlcAsyncFallback(work->hwnd, work->windowIdentity);
            Debug::Warning(L"ViewerVLC: Failed to post async VLC initialization result.");
        }
    },
                                                 work.get(),
                                                 nullptr);

    if (queued == 0)
    {
        ++_loadQueueRejected;
        Debug::Perf::Emit(L"viewer.vlc.queue", L"submit-failed", 0u, requestId, submittedWindowIdentity, HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_MEMORY));
        if (mediaSwitch)
        {
            _mediaSwitchInFlight  = false;
            _mediaSwitchRequestId = 0u;
            _mediaSwitchCanceled.reset();
        }
        RetireVlcStateAsync(std::move(work->state), false);
        SetLoadingUiVisible(false);
        SetMissingUiVisible(true, LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_ASYNC_SUBMIT_FAILED));
        return;
    }

    pendingOnFailure.release();
    ++_loadQueueAccepted;
    Debug::Perf::Emit(L"viewer.vlc.queue", L"accepted", 0u, requestId, submittedWindowIdentity, S_OK);
    static_cast<void>(work.release());
}

void ViewerVLC::OnAsyncVlcLoadComplete(std::unique_ptr<VlcAsyncLoadResult> result) noexcept
{
    Debug::Perf::Scope perf(L"viewer.vlc.apply_load_ui_us");
    if (! result)
        return;
    const bool sameWindow = result->self.get() == static_cast<IViewer*>(this) && result->windowIdentity != 0 && result->windowIdentity == _windowIdentity &&
                            _hWnd && IsWindow(_hWnd.get()) != FALSE;
    if (! sameWindow)
    {
        ++_staleLoadResults;
        if (result->retiredState)
            RetireVlcStateAsync(std::move(result->retiredState), false);
        RetireVlcStateAsync(std::move(result->state), false);
        return;
    }
    if (_pendingLoadWorkCount > 0u)
        --_pendingLoadWorkCount;
    const bool mediaSwitch = result->mediaSwitch && result->requestId == _mediaSwitchRequestId;
    if (mediaSwitch)
    {
        _mediaSwitchInFlight  = false;
        _mediaSwitchRequestId = 0u;
        _mediaSwitchCanceled.reset();
    }
    if (result->retiredState)
        RetireVlcStateAsync(std::move(result->retiredState), false);
    if (result->initialLoad)
    {
        _initialLoadInFlight = false;
        if (_initialLoadRestartRequested && ! _closePending)
        {
            const auto path              = std::exchange(_pendingInitialLoadPath, std::filesystem::path{});
            _initialLoadRestartRequested = false;
            ++_staleLoadResults;
            QueueAsyncVlcLoad(path, std::move(result->state), _asyncOpenGeneration, true);
            return;
        }
        _initialLoadRestartRequested = false;
        _pendingInitialLoadPath.clear();
    }
    if (mediaSwitch && _mediaSwitchRestartRequested && ! _closePending)
    {
        ++_staleLoadResults;
        const auto path              = std::exchange(_pendingMediaPath, std::filesystem::path{});
        _mediaSwitchRestartRequested = false;
        // Retain ownership for the latest request without publishing or playing
        // the superseded media. There is one worker and one pending path.
        QueueAsyncVlcLoad(path, std::move(result->state), _asyncOpenGeneration);
        return;
    }
    if (_closePending || result->requestId != _asyncOpenGeneration)
    {
        ++_staleLoadResults;
        RetireVlcStateAsync(std::move(result->state), false);
        EnsureVlcCleanupProgress();
        CompleteCloseAfterCleanup();
        return;
    }
    SetLoadingUiVisible(false);
    if (FAILED(result->hr) || ! result->state || ! result->mediaPrepared)
    {
        RetireVlcStateAsync(std::move(result->state), false);
        SetMissingUiVisible(true, result->error, result->errorKind);
        return;
    }
    if (_vlc)
        RetireVlcStateAsync(std::move(_vlc), false);
    _vlc         = std::move(result->state);
    _isAudioFile = IsAudioExtension(result->path.extension().wstring());
    static_cast<void>(StartPlaybackWithLoadedVlc());
}
void ViewerVLC::BeginDeferredClose() noexcept
{
    const auto startedAt = std::chrono::steady_clock::now();
    if (! _hWnd || _closePending)
    {
        return;
    }

    _closePending = true;
    ++_closeRequestId;
    ++_asyncOpenGeneration;
    CancelPendingMediaOpen();

    if (_uiTimerId != 0)
    {
        static_cast<void>(KillTimer(_hWnd.get(), _uiTimerId));
        _uiTimerId = 0;
    }
    if (_hHud && _hudAnimTimerId != 0)
    {
        static_cast<void>(KillTimer(_hHud.get(), _hudAnimTimerId));
        _hudAnimTimerId = 0;
    }
    SetLoadingUiVisible(false);
    if (HWND capture = GetCapture(); capture && (capture == _hWnd.get() || IsChild(_hWnd.get(), capture) != FALSE))
    {
        static_cast<void>(ReleaseCapture());
    }
    _hudSeekDragging   = false;
    _hudVolumeDragging = false;
    _hudPressed        = HudPart::None;
    _hudHot            = HudPart::None;
    ClearSeekPreview();
    RemoveVideoChildWheelForwarding();

    if (_isFullscreen)
    {
        SetFullscreen(false);
    }
    if (_hSeekPreview)
    {
        ShowWindow(_hSeekPreview.get(), SW_HIDE);
    }
    if (_hMissingOverlay)
    {
        ShowWindow(_hMissingOverlay.get(), SW_HIDE);
    }
    if (_hHud)
    {
        ShowWindow(_hHud.get(), SW_HIDE);
    }
    if (_hVideo)
    {
        ShowWindow(_hVideo.get(), SW_HIDE);
    }
    ShowWindow(_hWnd.get(), SW_HIDE);

    bool needsCleanup =
        _vlc != nullptr || _deferredCleanupCount.load(std::memory_order_acquire) != 0u || _syntheticCleanupPending.load(std::memory_order_acquire);
#ifdef ENABLE_TESTS
    needsCleanup = needsCleanup || _debugStopDelayMs != 0 || _debugStopReleaseGate;
#endif
    if (needsCleanup)
    {
        static_cast<void>(TryQueueDeferredCloseCleanup());
    }

    Debug::Perf::Emit(L"viewer.vlc.close_ui_us", L"return", Debug::Perf::ElapsedUs(startedAt), _pendingLoadWorkCount, _pendingCloseCleanupCount, S_OK);
    EnsureVlcCleanupProgress();
    CompleteCloseAfterCleanup();
}

bool ViewerVLC::TryQueueDeferredCloseCleanup() noexcept
{
    bool currentQueued       = true;
    bool needsCurrentCleanup = _vlc != nullptr;
#ifdef ENABLE_TESTS
    needsCurrentCleanup = needsCurrentCleanup ||
                          (_closePending && (_debugStopDelayMs != 0 || _debugStopReleaseGate) && ! _syntheticCleanupPending.load(std::memory_order_acquire));
#endif
    if (needsCurrentCleanup)
    {
        if (_vlc)
        {
            _vlc->cleanupRequestId      = _closeRequestId;
            _vlc->cleanupWindowIdentity = _cleanupNotifyIdentity.load(std::memory_order_acquire);
#ifdef ENABLE_TESTS
            _vlc->cleanupDelayMs     = _debugStopDelayMs;
            _vlc->cleanupReleaseGate = _debugStopReleaseGate;
#endif
        }
        currentQueued = TryQueueVlcStateCleanup(_vlc);
        if (currentQueued)
        {
            _syntheticCleanupPending.store(false, std::memory_order_release);
        }
        else
        {
            if (_vlc)
            {
                DeferVlcStateCleanup(std::move(_vlc));
            }
            else
            {
                DeferSyntheticVlcCleanup();
            }
        }
    }

    const bool deferredQueued = ScheduleDeferredVlcStateCleanup();
    EnsureVlcCleanupProgress();
    return currentQueued && deferredQueued;
}

bool ViewerVLC::TryQueueVlcStateCleanup(std::unique_ptr<VlcState>& state) noexcept
{
    if (! _hWnd)
    {
        return false;
    }
#ifndef ENABLE_TESTS
    if (! state)
    {
        return true;
    }
#else
    if (! state && _debugStopDelayMs == 0 && ! _debugStopReleaseGate)
    {
        return true;
    }
#endif

#ifdef ENABLE_TESTS
    const uint32_t cleanupDelayMs                                = state ? state->cleanupDelayMs : _debugStopDelayMs;
    const std::shared_ptr<wil::unique_handle> cleanupReleaseGate = (state && state->cleanupReleaseGate) ? state->cleanupReleaseGate : _debugStopReleaseGate;
#endif

    bool forceAllocationFailure = false;
#ifdef ENABLE_TESTS
    forceAllocationFailure = std::exchange(_debugFailNextCleanupAllocation, false);
#endif
    auto work = forceAllocationFailure ? std::unique_ptr<VlcAsyncCloseWork>{} : std::unique_ptr<VlcAsyncCloseWork>(new (std::nothrow) VlcAsyncCloseWork{});
    if (! work)
    {
        ++_cleanupAllocationFailures;
        Debug::Perf::Emit(L"viewer.vlc.queue", L"cleanup-allocation-failed", 0u, _closeRequestId, _windowIdentity, E_OUTOFMEMORY);
        return false;
    }

    work->moduleKeepAlive = AcquireModuleReferenceFromAddress(&kViewerVlcModuleAnchor);
    if (! work->moduleKeepAlive)
    {
        ++_cleanupAllocationFailures;
        Debug::Perf::Emit(L"viewer.vlc.queue", L"cleanup-module-pin-failed", 0u, _closeRequestId, _windowIdentity, HRESULT_FROM_WIN32(ERROR_MOD_NOT_FOUND));
        return false;
    }
    work->self           = static_cast<IViewer*>(this);
    work->owner          = this;
    work->hwnd           = _hWnd.get();
    work->requestId      = _closeRequestId;
    work->windowIdentity = _windowIdentity;
    work->state          = std::move(state);
#ifdef ENABLE_TESTS
    work->delayMs            = cleanupDelayMs;
    work->releaseGate        = cleanupReleaseGate;
    work->failCompletionPost = std::exchange(_debugFailNextCloseCompletionPost, false);
#endif

    bool forceSubmitFailure = false;
#ifdef ENABLE_TESTS
    forceSubmitFailure = std::exchange(_debugFailNextCleanupSubmit, false);
#endif
    const BOOL queued = forceSubmitFailure ? FALSE
                                           : TrySubmitThreadpoolCallback(
                                                 [](PTP_CALLBACK_INSTANCE instance, void* context) noexcept
    {
        std::unique_ptr<VlcAsyncCloseWork> work(static_cast<VlcAsyncCloseWork*>(context));
        if (work && work->moduleKeepAlive)
        {
            TransferModulePinToCallbackReturn(instance, work->moduleKeepAlive);
        }
        const auto startedAt = std::chrono::steady_clock::now();

#ifdef ENABLE_TESTS
        ApplyDebugStopDelay(work->delayMs, work->releaseGate);
#endif
        if (work->state && work->state->player && work->state->libvlc_media_player_stop)
        {
            work->state->libvlc_media_player_stop(work->state->player.get());
        }
        work->state.reset();

        auto result             = std::make_unique<VlcAsyncCloseResult>();
        result->moduleKeepAlive = AcquireModuleReferenceFromAddress(&kViewerVlcModuleAnchor);
        result->self            = work->self;
        result->hwnd            = work->hwnd;
        result->requestId       = work->requestId;
        result->windowIdentity  = work->windowIdentity;
        result->elapsedUs       = Debug::Perf::ElapsedUs(startedAt);
        Debug::Perf::Emit(L"viewer.vlc.cleanup_us", L"stop-release", result->elapsedUs, result->requestId, result->windowIdentity, S_OK);

#ifdef ENABLE_TESTS
        const bool forceCompletionPostFailure = work->failCompletionPost;
#else
        constexpr bool forceCompletionPostFailure = false;
#endif
        if (! result->moduleKeepAlive)
        {
            result.reset();
            g_asyncResultPostFailures.fetch_add(1, std::memory_order_acq_rel);
            if (work->owner)
            {
                work->owner->RecordAsyncFallbackCompletion(AsyncFallbackCompletion{.kind           = AsyncFallbackKind::Cleanup,
                                                                                   .requestId      = work->requestId,
                                                                                   .windowIdentity = work->windowIdentity,
                                                                                   .hr             = HRESULT_FROM_WIN32(ERROR_MOD_NOT_FOUND)});
            }
            NotifyVlcAsyncFallback(work->hwnd, work->windowIdentity);
            Debug::Warning(L"ViewerVLC: could not pin the module for the async close result.");
            return;
        }
        const bool posted = ! forceCompletionPostFailure && PostMessagePayload(work->hwnd, WndMsg::kViewerVlcAsyncCloseComplete, 0, std::move(result));
        if (! posted)
        {
            result.reset();
            g_asyncResultPostFailures.fetch_add(1, std::memory_order_acq_rel);
            if (work->owner)
            {
                work->owner->RecordAsyncFallbackCompletion(AsyncFallbackCompletion{.kind           = AsyncFallbackKind::Cleanup,
                                                                                   .requestId      = work->requestId,
                                                                                   .windowIdentity = work->windowIdentity,
                                                                                   .hr             = HRESULT_FROM_WIN32(ERROR_WRITE_FAULT)});
            }
            NotifyVlcAsyncFallback(work->hwnd, work->windowIdentity);
            Debug::Warning(L"ViewerVLC: async close payload post failed; queued the identity-bound UI fallback.");
        }
    },
                                                 work.get(),
                                                 nullptr);

    if (queued == 0)
    {
        state = std::move(work->state);
        ++_cleanupSubmitFailures;
        Debug::Perf::Emit(L"viewer.vlc.queue", L"cleanup-submit-failed", 0u, _closeRequestId, _windowIdentity, HRESULT_FROM_WIN32(ERROR_NOT_ENOUGH_MEMORY));
        return false;
    }

    ++_pendingCloseCleanupCount;
    Debug::Perf::Emit(L"viewer.vlc.queue", L"cleanup-accepted", 0u, _closeRequestId, _windowIdentity, S_OK);
    static_cast<void>(work.release());
    return true;
}

bool ViewerVLC::ScheduleDeferredVlcStateCleanup() noexcept
{
    ScheduleVlcCleanupDispatcher();
    return _deferredCleanupCount.load(std::memory_order_acquire) == 0u && ! _syntheticCleanupPending.load(std::memory_order_acquire);
}

void ViewerVLC::DeferVlcStateCleanup(std::unique_ptr<VlcState> state) noexcept
{
    if (! state)
    {
        return;
    }

    {
        std::lock_guard lock(_cleanupDispatcherMutex);
        state->deferredCleanupNext = std::move(_deferredCleanupHead);
        _deferredCleanupHead       = std::move(state);
        static_cast<void>(_deferredCleanupCount.fetch_add(1u, std::memory_order_release));
    }
    ++_cleanupDeferrals;
    Debug::Perf::Emit(L"viewer.vlc.queue",
                      L"cleanup-retained-by-dispatcher",
                      0u,
                      _deferredCleanupCount.load(std::memory_order_acquire),
                      _cleanupNotifyIdentity.load(std::memory_order_acquire),
                      S_OK);
    ScheduleVlcCleanupDispatcher();
}

void ViewerVLC::DeferSyntheticVlcCleanup() noexcept
{
    if (_syntheticCleanupPending.exchange(true, std::memory_order_acq_rel))
    {
        return;
    }

    {
        std::lock_guard lock(_cleanupDispatcherMutex);
        ++_syntheticCleanupCount;
        _syntheticCleanupRequestId      = _closeRequestId;
        _syntheticCleanupWindowIdentity = _cleanupNotifyIdentity.load(std::memory_order_acquire);
#ifdef ENABLE_TESTS
        _syntheticCleanupDelayMs     = _debugStopDelayMs;
        _syntheticCleanupReleaseGate = _debugStopReleaseGate;
#endif
    }
    ++_cleanupDeferrals;
    ScheduleVlcCleanupDispatcher();
}

void ViewerVLC::EnsureVlcCleanupProgress() noexcept
{
    ScheduleVlcCleanupDispatcher();
}

void ViewerVLC::OnAsyncVlcCloseComplete(std::unique_ptr<VlcAsyncCloseResult> result) noexcept
{
    if (! result || result->self.get() != static_cast<IViewer*>(this) || result->hwnd != _hWnd.get() || result->windowIdentity != _windowIdentity || ! _hWnd)
    {
        Debug::Perf::Emit(L"viewer.vlc.queue",
                          L"stale-cleanup",
                          result ? result->elapsedUs : 0u,
                          result ? result->requestId : 0u,
                          result ? result->windowIdentity : 0u,
                          HRESULT_FROM_WIN32(ERROR_CANCELLED));
        return;
    }

    if (_pendingCloseCleanupCount > 0)
    {
        --_pendingCloseCleanupCount;
    }
    ++_cleanupCompletions;
    static_cast<void>(ScheduleDeferredVlcStateCleanup());
    EnsureVlcCleanupProgress();
    CompleteCloseAfterCleanup();
}

void ViewerVLC::RecordAsyncFallbackCompletion(AsyncFallbackCompletion completion) noexcept
{
    std::lock_guard lock(_asyncFallbackMutex);
    if (completion.kind == AsyncFallbackKind::Load)
    {
        ++_asyncFallbackLoadCount;
        if (_asyncFallbackNewestLoad.windowIdentity == 0 || completion.requestId >= _asyncFallbackNewestLoad.requestId)
        {
            _asyncFallbackNewestLoad = completion;
        }
    }
    else
    {
        ++_asyncFallbackCleanupCount;
        _asyncFallbackNewestCleanup = completion;
    }
}

void ViewerVLC::DrainAsyncFallbackCompletions() noexcept
{
    uint64_t loadCount    = 0;
    uint64_t cleanupCount = 0;
    AsyncFallbackCompletion newestLoad{};
    AsyncFallbackCompletion newestCleanup{};
    {
        std::lock_guard lock(_asyncFallbackMutex);
        loadCount     = std::exchange(_asyncFallbackLoadCount, 0u);
        cleanupCount  = std::exchange(_asyncFallbackCleanupCount, 0u);
        newestLoad    = std::exchange(_asyncFallbackNewestLoad, AsyncFallbackCompletion{});
        newestCleanup = std::exchange(_asyncFallbackNewestCleanup, AsyncFallbackCompletion{});
    }

    bool mediaCompletion      = false;
    bool initialRestartQueued = false;
    if (loadCount != 0u)
    {
        const uint64_t retiredLoads = std::min<uint64_t>(_pendingLoadWorkCount, loadCount);
        _pendingLoadWorkCount -= retiredLoads;
        _loadPostFallbacks += loadCount;

        const bool sameWindow        = newestLoad.windowIdentity != 0 && newestLoad.windowIdentity == _windowIdentity;
        const bool initialCompletion = sameWindow && _initialLoadInFlight;
        if (initialCompletion)
        {
            _initialLoadInFlight = false;
            if (_initialLoadRestartRequested && ! _closePending)
            {
                const auto path              = std::exchange(_pendingInitialLoadPath, std::filesystem::path{});
                _initialLoadRestartRequested = false;
                QueueAsyncVlcLoad(path, {}, _asyncOpenGeneration, true);
                initialRestartQueued = true;
            }
            else
            {
                _initialLoadRestartRequested = false;
                _pendingInitialLoadPath.clear();
            }
        }
        mediaCompletion = sameWindow && _mediaSwitchInFlight && newestLoad.requestId == _mediaSwitchRequestId;
        if (mediaCompletion)
        {
            _mediaSwitchInFlight  = false;
            _mediaSwitchRequestId = 0u;
            _mediaSwitchCanceled.reset();
        }
        const bool currentTerminal = sameWindow && ! _closePending && newestLoad.requestId == _asyncOpenGeneration && ! initialRestartQueued;
        _staleLoadResults += loadCount - (currentTerminal ? 1u : 0u);
        if (currentTerminal)
        {
            SetLoadingUiVisible(false);
            SetMissingUiVisible(true, LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_ASYNC_RESULT_DELIVERY_FAILED));
            Debug::Perf::Emit(L"viewer.vlc.queue", L"load-post-fallback-terminal", 0u, newestLoad.requestId, newestLoad.windowIdentity, newestLoad.hr);
        }
        else
        {
            const wchar_t* label =
                ! sameWindow ? L"post-fallback-stale-window" : (_closePending ? L"load-post-fallback-closed" : L"load-post-fallback-stale-request");
            Debug::Perf::Emit(L"viewer.vlc.queue", label, 0u, newestLoad.requestId, newestLoad.windowIdentity, newestLoad.hr);
        }
    }

    if (mediaCompletion && _mediaSwitchRestartRequested && ! _closePending)
    {
        const auto path              = std::exchange(_pendingMediaPath, std::filesystem::path{});
        _mediaSwitchRestartRequested = false;
        QueueAsyncVlcLoad(path, {}, _asyncOpenGeneration);
    }

    if (cleanupCount != 0u)
    {
        if (newestCleanup.windowIdentity != 0 && newestCleanup.windowIdentity == _windowIdentity)
        {
            const uint64_t retiredCleanups = std::min<uint64_t>(_pendingCloseCleanupCount, cleanupCount);
            _pendingCloseCleanupCount -= retiredCleanups;
            _cleanupCompletions += cleanupCount;
            _cleanupPostFallbacks += cleanupCount;
            Debug::Perf::Emit(
                L"viewer.vlc.queue", L"cleanup-post-fallback-terminal", 0u, newestCleanup.requestId, newestCleanup.windowIdentity, newestCleanup.hr);
        }
        else
        {
            Debug::Perf::Emit(L"viewer.vlc.queue", L"post-fallback-stale-window", 0u, newestCleanup.requestId, newestCleanup.windowIdentity, newestCleanup.hr);
        }
    }

    static_cast<void>(ScheduleDeferredVlcStateCleanup());
    EnsureVlcCleanupProgress();
    CompleteCloseAfterCleanup();
}

void ViewerVLC::CompleteCloseAfterCleanup() noexcept
{
    if (! _closePending || ! _hWnd || _pendingLoadWorkCount != 0 || _pendingCloseCleanupCount != 0 || _vlc ||
        _deferredCleanupCount.load(std::memory_order_acquire) != 0u || _syntheticCleanupPending.load(std::memory_order_acquire))
    {
        return;
    }

    _destroyingAfterCleanup    = true;
    _embeddedMode              = false;
    _embeddedFocusReturnWindow = nullptr;
    _hWnd.reset();
}

bool ViewerVLC::StartPlayback(const std::filesystem::path& path) noexcept
{
    if (path.empty())
    {
        StopPlayback();
        SetMissingUiVisible(true, LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_PATH_EMPTY));
        return false;
    }

    _hudRate = std::clamp(static_cast<float>(_config.defaultPlaybackRatePercent) / 100.0f, 0.25f, 4.0f);
    BeginAsyncVlcLoad(path);
    return true;
}

bool ViewerVLC::StartPlaybackWithLoadedVlc() noexcept
{
    Debug::Perf::Scope perf(L"viewer.vlc.start_playback_ui_us");
    if (_closePending)
    {
        return false;
    }

    if (! _vlc || ! _vlc->instance || ! _vlc->player || ! _vlc->media)
    {
        SetMissingUiVisible(true, LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_LIBVLC_UNAVAILABLE));
        return false;
    }

    if (! _hVideo || IsWindow(_hVideo.get()) == FALSE || GetParent(_hVideo.get()) != _hWnd.get())
    {
        Debug::Warning(L"ViewerVLC::StartPlaybackWithLoadedVlc: refusing to start playback without a valid embedded video child window.");
        SetMissingUiVisible(true, LoadStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_PLAYER_NEW_FAILED));
        return false;
    }

    _hudSeekDragging    = false;
    _hudVolumeDragging  = false;
    _hudPressed         = HudPart::None;
    _hudHot             = HudPart::None;
    _hudTimeMs          = 0;
    _hudLengthMs        = 0;
    _hudDragTimeMs      = 0;
    _hudPlaying         = false;
    _seekDragWasPlaying = false;
    ClearSeekPreview();
    RemoveVideoChildWheelForwarding();

    if (_vlc->libvlc_media_player_set_hwnd)
        _vlc->libvlc_media_player_set_hwnd(_vlc->player.get(), _hVideo.get());
    if (_vlc->libvlc_media_player_set_rate)
        _vlc->libvlc_media_player_set_rate(_vlc->player.get(), std::clamp(_hudRate, 0.25f, 4.0f));
    ApplyVolumeToPlayer();

    SetMissingUiVisible(false, {});

    if (_vlc->libvlc_media_player_play)
    {
        Debug::Perf::Scope playPerf(L"viewer.vlc.play_ui_us");
        const int rc = _vlc->libvlc_media_player_play(_vlc->player.get());
        if (rc != 0)
        {
            SetMissingUiVisible(true, FormatStringResource(g_hInstance, IDS_VIEWERVLC_DETAILS_PLAYER_PLAY_FAILED_FMT, rc));
            RetireCurrentPlayerAsync(true);
            return false;
        }
    }

    if (_hWnd)
    {
        _uiTimerId = SetTimer(_hWnd.get(), kUiTimerId, kUiTimerIntervalMs, nullptr);
    }

    RefreshVideoChildWheelForwarding();
    _hudLastActivityTick = GetTickCount64();

    UpdatePlaybackUi();
    return true;
}

void ViewerVLC::StopPlayback() noexcept
{
    ++_asyncOpenGeneration;
    CancelPendingMediaOpen();
    SetLoadingUiVisible(false);
    RetireCurrentPlayerAsync(true);
}

void ViewerVLC::RetireCurrentPlayerAsync(bool updateUi) noexcept
{
    RetireVlcStateAsync(std::move(_vlc), updateUi);
}

void ViewerVLC::RetireVlcStateAsync(std::unique_ptr<VlcState> state, bool updateUi) noexcept
{
    if (_hWnd && _uiTimerId != 0)
    {
        KillTimer(_hWnd.get(), _uiTimerId);
        _uiTimerId = 0;
    }

    _hudSeekDragging    = false;
    _hudVolumeDragging  = false;
    _hudPressed         = HudPart::None;
    _hudHot             = HudPart::None;
    _hudDragTimeMs      = 0;
    _seekDragWasPlaying = false;
    ClearSeekPreview();
    RemoveVideoChildWheelForwarding();

    if (state)
    {
        state->cleanupRequestId      = _closeRequestId;
        state->cleanupWindowIdentity = _cleanupNotifyIdentity.load(std::memory_order_acquire);
#ifdef ENABLE_TESTS
        state->cleanupDelayMs     = _debugStopDelayMs;
        state->cleanupReleaseGate = _debugStopReleaseGate;
#endif
        if (! TryQueueVlcStateCleanup(state))
        {
            Debug::Warning(L"ViewerVLC: retaining playback state until asynchronous cleanup can be queued.");
            DeferVlcStateCleanup(std::move(state));
        }
    }
    if (updateUi)
    {
        UpdatePlaybackUi();
    }
}

void ViewerVLC::TakeSnapshot() noexcept
{
    if (! _vlc || ! _vlc->player || ! _vlc->libvlc_video_take_snapshot || ! _hWnd)
    {
        return;
    }

    std::array<wchar_t, 2048> fileBuffer{};
    fileBuffer[0] = L'\0';

    const std::wstring filter = LoadStringResource(g_hInstance, IDS_VIEWERVLC_FILEDLG_FILTER_PNG);
    const std::wstring title  = LoadStringResource(g_hInstance, IDS_VIEWERVLC_FILEDLG_TITLE_SNAPSHOT);

    OPENFILENAMEW ofn{};
    ofn.lStructSize  = sizeof(ofn);
    ofn.hwndOwner    = _hWnd.get();
    ofn.lpstrFile    = fileBuffer.data();
    ofn.nMaxFile     = static_cast<DWORD>(fileBuffer.size());
    ofn.lpstrFilter  = filter.c_str();
    ofn.nFilterIndex = 1;
    ofn.lpstrDefExt  = L"png";
    ofn.lpstrTitle   = title.empty() ? nullptr : title.c_str();
    ofn.Flags        = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST | OFN_EXPLORER | OFN_NOCHANGEDIR | OFN_HIDEREADONLY;

    if (! GetSaveFileNameW(&ofn))
    {
        return;
    }

    const std::filesystem::path outPath(fileBuffer.data());
    const std::string outUtf8 = Utf8FromUtf16(outPath.wstring());
    if (outUtf8.empty())
    {
        return;
    }

    const SIZE snapshotSize       = ComputeSnapshotSize();
    const unsigned snapshotWidth  = static_cast<unsigned>(std::max<LONG>(0, snapshotSize.cx));
    const unsigned snapshotHeight = static_cast<unsigned>(std::max<LONG>(0, snapshotSize.cy));
    const int rc                  = _vlc->libvlc_video_take_snapshot(_vlc->player.get(), 0, outUtf8.c_str(), snapshotWidth, snapshotHeight);
    if (rc == 0)
    {
        return;
    }

    if (! _hostAlerts)
    {
        return;
    }

    const std::wstring message = FormatStringResource(g_hInstance, IDS_VIEWERVLC_SNAPSHOT_FAILED_FMT, rc);

    HostAlertRequest request{};
    request.sizeBytes    = sizeof(request);
    request.scope        = HOST_ALERT_SCOPE_WINDOW;
    request.modality     = HOST_ALERT_MODELESS;
    request.severity     = HOST_ALERT_ERROR;
    request.targetWindow = _hWnd.get();
    request.title        = nullptr;
    request.message      = message.c_str();
    request.closable     = TRUE;

    static_cast<void>(_hostAlerts->ShowAlert(&request, _hWnd.get()));
}
