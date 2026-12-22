#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>

#include <winsock2.h>
#include <ws2tcpip.h>

#include <bcrypt.h>

#include <shellapi.h>
#include <winhttp.h>

#include "FileSystemMicrosoftDrive.h"

#include <algorithm>
#include <array>
#include <atomic>
#include <charconv>
#include <chrono>
#include <cstring>
#include <format>
#include <functional>
#include <limits>
#include <new>
#include <optional>
#include <span>
#include <string>
#include <string_view>
#include <thread>
#include <utility>

#pragma warning(push)
#pragma warning(disable : 6297 28182)
#include <yyjson.h>
#pragma warning(pop)

#include "ContentDigest.h"
#include "DeleteOnCloseTemporaryFile.h"
#include "FileSystemDiscoveryScope.h"
#include "FileSystemMicrosoftDriveResources.h"
#include "HandleIo.h"
#include "Helpers.h"
#include "PaginationGuard.h"
#include "UriEncoding.h"
#include "YyjsonHelpers.h"
#include "resource.h"

extern HINSTANCE g_hInstance;

namespace FsMs
{
constexpr uint64_t kDefaultThrottleDelayMs    = 1'000ull;
constexpr uint64_t kAuthTimeoutMs             = 5ull * 60ull * 1'000ull;
constexpr uint64_t kGraphSimpleUploadMaxBytes = 250ull * 1024ull * 1024ull;
constexpr uint64_t kGraphChunkAlignmentBytes  = 320ull * 1024ull;
constexpr size_t kMaximumHttpResponseBytes    = 64u * 1024u * 1024u;

constexpr std::wstring_view kGraphBaseUrl = L"https://graph.microsoft.com/v1.0";

#if defined(ENABLE_TESTS)
std::mutex g_debugGraphBaseUrlMutex;
std::wstring g_debugGraphBaseUrlOverride; // `http://127.0.0.1:<port>/v1.0` while a loopback fixture is active

// The fixture origin (`http://127.0.0.1:<port>`) every Graph, download, and upload URL must start with.
[[nodiscard]] std::wstring DebugGraphOverrideOrigin() noexcept
{
    std::lock_guard lock(g_debugGraphBaseUrlMutex);
    const size_t suffix = g_debugGraphBaseUrlOverride.rfind(L"/v1.0");
    return suffix == std::wstring::npos ? std::wstring{} : g_debugGraphBaseUrlOverride.substr(0, suffix);
}

[[nodiscard]] bool IsDebugGraphOverrideUrl(std::wstring_view url) noexcept
{
    const std::wstring origin = DebugGraphOverrideOrigin();
    return ! origin.empty() && url.size() > origin.size() && url.starts_with(origin) && url[origin.size()] == L'/';
}
#endif

[[nodiscard]] std::wstring GraphBaseUrl() noexcept
{
#if defined(ENABLE_TESTS)
    {
        std::lock_guard lock(g_debugGraphBaseUrlMutex);
        if (! g_debugGraphBaseUrlOverride.empty())
        {
            return g_debugGraphBaseUrlOverride;
        }
    }
#endif
    return std::wstring(kGraphBaseUrl);
}
constexpr std::wstring_view kAuthHost                       = L"login.microsoftonline.com";
constexpr std::wstring_view kOneDrivePersonalContentHost    = L"my.microsoftpersonalcontent.com";
constexpr std::wstring_view kLoopbackPath                   = L"/redsalamander/oauth2";
constexpr std::wstring_view kDefaultAuthUserAgent           = L"RedSalamander Microsoft Drive/0.1";
constexpr std::wstring_view kDefaultOAuthPageSummarySuccess = L"Your Microsoft account is linked. Return to RedSalamander to keep browsing.";
constexpr std::wstring_view kDefaultOAuthPageSummaryFailure = L"Microsoft sign-in did not finish in this browser tab. Return to RedSalamander and try again.";
constexpr std::wstring_view kDefaultOAuthPageFunSuccess     = L"sparkles|Cloud handshake complete. Your files are ready to roam.";
constexpr std::wstring_view kDefaultOAuthPageFunFailure     = L"warning|The sign-in lost its footing. Head back for another try.";

constexpr std::wstring_view kScopeOneDrivePersonal = L"offline_access Files.ReadWrite User.Read openid profile";
constexpr std::wstring_view kScopeOneDriveBusiness = L"offline_access Files.ReadWrite User.Read openid profile";
constexpr std::wstring_view kScopeSharePoint       = L"offline_access Files.ReadWrite.All Sites.ReadWrite.All User.Read openid profile";

struct ConnectionProfileInfo
{
    std::wstring id;
    std::wstring name;
    std::wstring pluginId;
    std::wstring host;
    std::wstring initialPath = L"/";
    std::wstring userName;
    std::wstring authMode;
    std::wstring authorityOverride;
    std::wstring driveId;
    bool savePassword = false;
};

struct DriveContext
{
    ConnectionProfileInfo profile;
    std::wstring connectionName;
    std::wstring drivePath = L"/";
    std::wstring authority;
    std::wstring scopeText;
    std::wstring siteId;
    std::wstring driveId;
    std::wstring driveDisplayName;
    std::wstring driveVolumeLabel;
    std::wstring driveWebUrl;
    bool persistRefreshToken = false;
};

struct HttpHeader
{
    std::wstring_view name;
    std::wstring value;
};

struct HttpResponse
{
    DWORD statusCode = 0;
    std::string body;
    std::wstring retryAfter;
    std::wstring requestId;
    std::wstring location;
    std::wstring contentType;
    std::wstring contentRange;
    std::wstring contentLength;
};

struct ItemMetadata
{
    std::wstring id;
    std::wstring name;
    std::wstring parentId;
    std::wstring parentDriveId;
    std::string rawJson;
    std::wstring downloadUrl;
    std::wstring eTag;
    uint64_t sizeBytes       = 0;
    __int64 creationTime     = 0;
    __int64 lastAccessTime   = 0;
    __int64 lastWriteTime    = 0;
    __int64 changeTime       = 0;
    unsigned long attributes = 0;
    bool isFolder            = false;
    bool remoteReference     = false;
    bool sizeKnown           = false;
    std::string sha256HashBase64;   // R3-2: file.hashes as Graph reports them for the stored content
    std::string sha1HashBase64;     //       (business/SharePoint: sha256Hash + quickXorHash,
    std::string quickXorHashBase64; //        personal: sha1Hash + quickXorHash)
};

struct MoveMetadataMetrics
{
    uint64_t metadataGetCount                 = 0u;
    uint64_t metadataGetUs                    = 0u;
    uint64_t mergeChildCount                  = 0u;
    uint64_t overwriteValidationCount         = 0u;
    uint64_t overwriteValidationUs            = 0u;
    uint64_t overwriteValidationConflictCount = 0u;
};

struct AuthCodeResult
{
    std::wstring code;
    std::wstring state;
    std::wstring error;
    std::wstring errorDescription;
};

struct TokenResponse
{
    std::string accessToken;
    std::wstring refreshToken;
    uint64_t expiresInSeconds = 0;
    std::wstring error;
    std::wstring errorDescription;
};

[[nodiscard]] std::wstring Utf16FromUtf8(std::string_view text) noexcept
{
    return Common::Strings::Utf16FromUtf8StrictOrEmpty(text);
}

[[nodiscard]] std::string Utf8FromUtf16(std::wstring_view text) noexcept
{
    return Common::Strings::Utf8FromUtf16StrictOrEmpty(text);
}

[[nodiscard]] std::wstring LoadStringResourceOrFallback(unsigned int id, std::wstring_view fallback) noexcept
{
    std::wstring text = LoadStringResource(g_hInstance, id);
    if (! text.empty())
    {
        return text;
    }

    return std::wstring(fallback);
}

[[nodiscard]] std::wstring LoadEmbeddedStringResourceOrFallback(unsigned int id, std::wstring_view fallback) noexcept
{
    std::wstring text = LoadEmbeddedStringResource(g_hInstance, id);
    if (! text.empty())
    {
        return text;
    }

    return std::wstring(fallback);
}

[[nodiscard]] const wchar_t* LocalizedPluginName(FileSystemMicrosoftDriveMode mode) noexcept
{
    switch (mode)
    {
        case FileSystemMicrosoftDriveMode::OneDrivePersonal:
        {
            static const std::wstring text = LoadStringResource(g_hInstance, IDS_FILESYSTEMMICROSOFTDRIVE_ONEDRIVE_PERSONAL_NAME);
            return text.c_str();
        }
        case FileSystemMicrosoftDriveMode::OneDriveBusiness:
        {
            static const std::wstring text = LoadStringResource(g_hInstance, IDS_FILESYSTEMMICROSOFTDRIVE_ONEDRIVE_BUSINESS_NAME);
            return text.c_str();
        }
        case FileSystemMicrosoftDriveMode::SharePoint:
        {
            static const std::wstring text = LoadEmbeddedStringResource(g_hInstance, IDS_FILESYSTEMMICROSOFTDRIVE_SHAREPOINT_NAME);
            return text.c_str();
        }
    }

    static const std::wstring fallback = LoadEmbeddedStringResource(g_hInstance, IDS_FILESYSTEMMICROSOFTDRIVE_NAME);
    return fallback.c_str();
}

[[nodiscard]] const wchar_t* LocalizedPluginDescription(FileSystemMicrosoftDriveMode mode) noexcept
{
    switch (mode)
    {
        case FileSystemMicrosoftDriveMode::OneDrivePersonal:
        {
            static const std::wstring text = LoadStringResource(g_hInstance, IDS_FILESYSTEMMICROSOFTDRIVE_ONEDRIVE_PERSONAL_DESCRIPTION);
            return text.c_str();
        }
        case FileSystemMicrosoftDriveMode::OneDriveBusiness:
        {
            static const std::wstring text = LoadStringResource(g_hInstance, IDS_FILESYSTEMMICROSOFTDRIVE_ONEDRIVE_BUSINESS_DESCRIPTION);
            return text.c_str();
        }
        case FileSystemMicrosoftDriveMode::SharePoint:
        {
            static const std::wstring text = LoadStringResource(g_hInstance, IDS_FILESYSTEMMICROSOFTDRIVE_SHAREPOINT_DESCRIPTION);
            return text.c_str();
        }
    }

    static const std::wstring fallback;
    return fallback.c_str();
}

[[nodiscard]] std::string HtmlEscapeUtf8(std::wstring_view text) noexcept
{
    const std::string utf8 = Utf8FromUtf16(text);
    if (utf8.empty() && ! text.empty())
    {
        return {};
    }

    std::string escaped;
    escaped.reserve(utf8.size());
    for (const char chValue : utf8)
    {
        const unsigned char ch = static_cast<unsigned char>(chValue);
        switch (ch)
        {
            case '&': escaped.append("&amp;"); break;
            case '<': escaped.append("&lt;"); break;
            case '>': escaped.append("&gt;"); break;
            case '"': escaped.append("&quot;"); break;
            case '\'': escaped.append("&#39;"); break;
            default: escaped.push_back(static_cast<char>(ch)); break;
        }
    }

    return escaped;
}

struct AuthPageMessageVariant
{
    std::string emojiHtml;
    std::string message;
};

[[nodiscard]] std::wstring_view TrimAuthPageTextPart(std::wstring_view text) noexcept
{
    while (! text.empty())
    {
        const wchar_t ch = text.front();
        if (ch != L' ' && ch != L'\t' && ch != L'\r' && ch != L'\n')
        {
            break;
        }

        text.remove_prefix(1);
    }

    while (! text.empty())
    {
        const wchar_t ch = text.back();
        if (ch != L' ' && ch != L'\t' && ch != L'\r' && ch != L'\n')
        {
            break;
        }

        text.remove_suffix(1);
    }

    return text;
}

[[nodiscard]] std::string LookupAuthPageEmojiHtml(const std::wstring_view token, const bool success) noexcept
{
    if (token == L"sparkles")
    {
        return "&#x2728;";
    }
    if (token == L"party")
    {
        return "&#x1F389;";
    }
    if (token == L"rocket")
    {
        return "&#x1F680;";
    }
    if (token == L"compass")
    {
        return "&#x1F9ED;";
    }
    if (token == L"cloud")
    {
        return "&#x2601;&#xFE0F;";
    }
    if (token == L"glowstar")
    {
        return "&#x1F31F;";
    }
    if (token == L"check")
    {
        return "&#x2705;";
    }
    if (token == L"fire")
    {
        return "&#x1F525;";
    }
    if (token == L"rainbow")
    {
        return "&#x1F308;";
    }
    if (token == L"wave")
    {
        return "&#x1F44B;";
    }
    if (token == L"warning")
    {
        return "&#x26A0;&#xFE0F;";
    }
    if (token == L"rain")
    {
        return "&#x1F327;&#xFE0F;";
    }
    if (token == L"repair")
    {
        return "&#x1F6E0;&#xFE0F;";
    }
    if (token == L"detour")
    {
        return "&#x1F9ED;";
    }
    if (token == L"anchor")
    {
        return "&#x2693;";
    }
    if (token == L"flash")
    {
        return "&#x26A1;";
    }
    if (token == L"umbrella")
    {
        return "&#x2602;&#xFE0F;";
    }
    if (token == L"map")
    {
        return "&#x1F5FA;&#xFE0F;";
    }
    if (token == L"tools")
    {
        return "&#x1F527;";
    }
    if (token == L"retry")
    {
        return "&#x1F501;";
    }

    return success ? "&#x2728;" : "&#x26A0;&#xFE0F;";
}

[[nodiscard]] AuthPageMessageVariant LoadAuthPageMessageVariant(bool success) noexcept
{
    constexpr std::array<unsigned int, 10> kSuccessMessageIds = {{
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS_2,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS_3,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS_4,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS_5,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS_6,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS_7,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS_8,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS_9,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_SUCCESS_10,
    }};
    constexpr std::array<unsigned int, 10> kFailureMessageIds = {{
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE_2,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE_3,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE_4,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE_5,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE_6,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE_7,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE_8,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE_9,
        IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BODY_FAILURE_10,
    }};

    const auto& messageIds = success ? kSuccessMessageIds : kFailureMessageIds;
    const ULONGLONG tick   = GetTickCount64();
    const uint32_t seed    = static_cast<uint32_t>(tick ^ (tick >> 32) ^ GetCurrentProcessId() ^ GetCurrentThreadId());
    const unsigned int id  = messageIds[static_cast<size_t>(seed % static_cast<uint32_t>(messageIds.size()))];

    const std::wstring value = LoadStringResourceOrFallback(id, success ? kDefaultOAuthPageFunSuccess : kDefaultOAuthPageFunFailure);
    const std::wstring_view view(value);
    const size_t delimiter = view.find(L'|');
    if (delimiter == std::wstring_view::npos)
    {
        return {LookupAuthPageEmojiHtml({}, success), HtmlEscapeUtf8(TrimAuthPageTextPart(view))};
    }

    const std::wstring_view emojiToken = TrimAuthPageTextPart(view.substr(0, delimiter));
    const std::wstring_view message    = TrimAuthPageTextPart(view.substr(delimiter + 1));
    return {LookupAuthPageEmojiHtml(emojiToken, success), HtmlEscapeUtf8(message)};
}

[[nodiscard]] std::string LoadAuthPageSummaryHtml(bool success) noexcept
{
    const std::wstring value = LoadStringResourceOrFallback(success ? IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_SUMMARY_SUCCESS
                                                                    : IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_SUMMARY_FAILURE,
                                                            success ? kDefaultOAuthPageSummarySuccess : kDefaultOAuthPageSummaryFailure);

    const std::wstring_view summary = TrimAuthPageTextPart(value);
    const size_t delimiter          = summary.find(L". ");
    if (delimiter == std::wstring_view::npos)
    {
        return HtmlEscapeUtf8(summary);
    }

    const std::wstring_view firstLine  = TrimAuthPageTextPart(summary.substr(0, delimiter + 1));
    const std::wstring_view secondLine = TrimAuthPageTextPart(summary.substr(delimiter + 2));
    if (secondLine.empty())
    {
        return HtmlEscapeUtf8(firstLine);
    }

    std::string html = HtmlEscapeUtf8(firstLine);
    html.append("<br>");
    html.append(HtmlEscapeUtf8(secondLine));
    return html;
}

[[nodiscard]] std::string BuildAuthPageIllustration(bool success) noexcept
{
    if (success)
    {
        return R"svg(<svg viewBox="0 0 220 220" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
<defs>
<radialGradient id="rsSuccessCoinFace" cx="0" cy="0" r="1" gradientUnits="userSpaceOnUse" gradientTransform="translate(76 54) rotate(44.5) scale(156.77)">
<stop stop-color="#FFE8B5"/>
<stop offset="0.56" stop-color="#FFB04D"/>
<stop offset="1" stop-color="#ED6A2A"/>
</radialGradient>
<linearGradient id="rsSuccessCoinRim" x1="34" y1="28" x2="180" y2="192" gradientUnits="userSpaceOnUse">
<stop stop-color="#FFD38B"/>
<stop offset="0.54" stop-color="#F28734"/>
<stop offset="1" stop-color="#C84B22"/>
</linearGradient>
</defs>
<circle cx="112" cy="112" r="86" fill="#7A2F19" fill-opacity="0.16"/>
<circle cx="110" cy="108" r="84" fill="url(#rsSuccessCoinRim)"/>
<circle cx="110" cy="106" r="75" fill="url(#rsSuccessCoinFace)"/>
<circle cx="110" cy="106" r="75" stroke="#FFD99B" stroke-opacity="0.55" stroke-width="3"/>
<ellipse cx="82" cy="70" rx="44" ry="29" fill="white" fill-opacity="0.22"/>
<path d="M73 148C89 160 110 167 136 164" stroke="#B74220" stroke-opacity="0.16" stroke-width="13" stroke-linecap="round"/>
</svg>)svg";
    }

    return R"svg(<svg viewBox="0 0 220 220" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
<defs>
<radialGradient id="rsFailureCoinFace" cx="0" cy="0" r="1" gradientUnits="userSpaceOnUse" gradientTransform="translate(76 54) rotate(44.5) scale(156.77)">
<stop stop-color="#FFE0B0"/>
<stop offset="0.52" stop-color="#FF9850"/>
<stop offset="1" stop-color="#D95332"/>
</radialGradient>
<linearGradient id="rsFailureCoinRim" x1="34" y1="28" x2="180" y2="192" gradientUnits="userSpaceOnUse">
<stop stop-color="#FFC98A"/>
<stop offset="0.52" stop-color="#E26B3B"/>
<stop offset="1" stop-color="#9E331F"/>
</linearGradient>
</defs>
<circle cx="112" cy="112" r="86" fill="#661E17" fill-opacity="0.18"/>
<circle cx="110" cy="108" r="84" fill="url(#rsFailureCoinRim)"/>
<circle cx="110" cy="106" r="75" fill="url(#rsFailureCoinFace)"/>
<circle cx="110" cy="106" r="75" stroke="#FFCB96" stroke-opacity="0.42" stroke-width="3"/>
<ellipse cx="82" cy="70" rx="44" ry="29" fill="white" fill-opacity="0.18"/>
<path d="M72 149C88 160 110 165 137 161" stroke="#992C1B" stroke-opacity="0.20" stroke-width="13" stroke-linecap="round"/>
</svg>)svg";
}
[[nodiscard]] std::string BuildAuthResultHttpResponse(bool success) noexcept
{
    const std::string appTitle = HtmlEscapeUtf8(LoadEmbeddedStringResourceOrFallback(IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_APP_TITLE, L"RedSalamander"));
    const std::string brandKicker =
        HtmlEscapeUtf8(LoadStringResourceOrFallback(IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_BRAND_KICKER, L"Microsoft Drive connection"));
    const std::string title = HtmlEscapeUtf8(
        LoadStringResourceOrFallback(success ? IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_TITLE_SUCCESS : IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_TITLE_FAILURE,
                                     success ? L"Connection complete" : L"Connection interrupted"));
    const std::string summaryHtml           = LoadAuthPageSummaryHtml(success);
    const AuthPageMessageVariant funMessage = LoadAuthPageMessageVariant(success);
    const std::string illustration          = BuildAuthPageIllustration(success);
    const std::string footer                = HtmlEscapeUtf8(
        LoadStringResourceOrFallback(IDS_FILESYSTEMMICROSOFTDRIVE_OAUTH_PAGE_FOOTER_HINT, L"You can close this tab and go back to RedSalamander."));

    std::string html;
    html.reserve(8192);
    html.append("<!doctype html><html lang=\"en\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">");
    html.append("<title>");
    html.append(appTitle);
    html.append("</title><style>"
                ":root{color-scheme:light;}"
                "*{box-sizing:border-box;}"
                "html,body{min-height:100%;margin:0;}"
                "body{display:grid;place-items:center;padding:clamp(18px,4vw,34px);overflow:auto;color:#201913;"
                "font-family:\"Segoe UI Variable Display\",\"Segoe UI Variable Text\",\"Aptos\",\"Segoe UI\",system-ui,sans-serif;");
    html.append(success ? "background:radial-gradient(circle at 11% 16%,rgba(255,205,132,.60) 0,rgba(255,205,132,.22) 28%,transparent 52%),"
                          "radial-gradient(circle at 88% 80%,rgba(231,90,57,.16) 0,rgba(231,90,57,0) 32%,transparent 48%),"
                          "linear-gradient(155deg,#fffaf4 0%,#f6eee2 52%,#f7f5ef 100%);"
                        : "background:radial-gradient(circle at 11% 16%,rgba(255,180,146,.60) 0,rgba(255,180,146,.24) 28%,transparent 52%),"
                          "radial-gradient(circle at 88% 80%,rgba(188,47,44,.18) 0,rgba(188,47,44,0) 30%,transparent 48%),"
                          "linear-gradient(155deg,#fff8f4 0%,#f7ece4 52%,#f7f3ef 100%);");
    html.append("}"
                "body::before,body::after{content:\"\";position:fixed;pointer-events:none;border-radius:999px;filter:blur(12px);opacity:.72;}"
                "body::before{width:34vmax;height:34vmax;top:-11vmax;right:-9vmax;background:rgba(255,214,164,.24);}"
                "body::after{width:24vmax;height:24vmax;left:-8vmax;bottom:-8vmax;background:rgba(228,92,57,.12);}"
                ".card{position:relative;width:min(100%,940px);overflow:hidden;border-radius:36px;padding:28px 32px 24px;"
                "background:linear-gradient(180deg,rgba(255,255,255,.92) 0%,rgba(255,249,241,.84) 100%);"
                "border:1px solid rgba(108,73,43,.12);box-shadow:0 30px 90px rgba(91,60,31,.18),inset 0 1px 0 rgba(255,255,255,.68);"
                "backdrop-filter:blur(14px);}"
                ".hero{display:grid;grid-template-columns:220px minmax(0,1fr);column-gap:4px;align-items:start;}"
                ".art{position:relative;min-height:220px;display:grid;place-items:start end;overflow:visible;}"
                ".art::before{content:\"\";position:absolute;inset:36px 0 auto auto;width:190px;height:190px;border-radius:999px;"
                "background:radial-gradient(circle at 34% 28%,rgba(255,226,165,.34) 0,rgba(255,226,165,.16) 30%,rgba(235,110,44,.10) 58%,transparent "
                "76%);filter:blur(16px);}"
                ".art svg{position:relative;display:block;width:min(100%,212px);height:auto;filter:drop-shadow(0 18px 34px rgba(125,68,28,.18));}"
                ".copy{min-width:0;padding-top:6px;display:flex;flex-direction:column;margin-left:-34px;}"
                ".masthead{margin-bottom:18px;}"
                ".masthead-kicker{font-size:11px;font-weight:800;letter-spacing:.18em;text-transform:uppercase;color:#86614a;}"
                ".masthead-title{margin-top:2px;font-size:clamp(36px,5.2vw,60px);line-height:.90;font-weight:900;letter-spacing:-.06em;color:#23180f;}"
                ".flow{display:flex;flex-direction:column;width:min(100%,42rem);margin-left:auto;}");
    html.append(success ? ".note{background:linear-gradient(135deg,rgba(255,248,238,.94) 0%,rgba(255,243,225,.92) 54%,rgba(255,229,185,.90) 100%);border:1px "
                          "solid rgba(232,143,72,.22);}"
                          ".note::before{background:radial-gradient(circle at 100% 0%,rgba(255,208,117,.42) 0,rgba(255,208,117,0) 42%),radial-gradient(circle "
                          "at 0% 100%,rgba(231,90,57,.14) 0,rgba(231,90,57,0) 38%);}"
                          ".footer-mark{color:#bf5623;background:rgba(255,247,238,.86);}"
                        : ".note{background:linear-gradient(135deg,rgba(255,244,239,.94) 0%,rgba(255,234,225,.92) 54%,rgba(255,221,193,.88) 100%);border:1px "
                          "solid rgba(220,95,78,.22);}"
                          ".note::before{background:radial-gradient(circle at 100% 0%,rgba(255,196,113,.38) 0,rgba(255,196,113,0) 42%),radial-gradient(circle "
                          "at 0% 100%,rgba(220,95,78,.16) 0,rgba(220,95,78,0) 38%);}"
                          ".footer-mark{color:#bf4d35;background:rgba(255,244,239,.88);}");
    html.append(".title{margin:6px 0 "
                "10px;font-size:clamp(30px,4vw,46px);line-height:1.02;font-weight:850;letter-spacing:-.05em;color:#23180f;max-width:none;white-space:nowrap;}"
                ".summary{margin:0;width:100%;max-width:34rem;font-size:18px;line-height:1.75;color:#5d4c3f;}"
                ".summary br{display:block;content:\"\";margin-top:.15em;}"
                ".note{position:relative;display:grid;grid-template-columns:auto "
                "minmax(0,1fr);gap:20px;align-items:center;width:100%;margin-top:22px;padding:20px 26px;border-radius:30px;"
                "overflow:hidden;box-shadow:inset 0 1px 0 rgba(255,255,255,.55),0 18px 36px rgba(88,62,38,.08);}"
                ".note::before{content:\"\";position:absolute;inset:0;pointer-events:none;}"
                ".note>*{position:relative;z-index:1;}"
                ".note-emoji{display:grid;place-items:center;width:72px;height:72px;border-radius:22px;font-size:40px;line-height:1;"
                "font-family:\"Segoe UI Emoji\",\"Apple Color Emoji\",\"Noto Color Emoji\",\"Segoe UI Symbol\",sans-serif;"
                "background:linear-gradient(180deg,rgba(255,255,255,.96) 0%,rgba(255,245,232,.86) 100%);border:1px solid rgba(126,85,45,.10);box-shadow:0 12px "
                "24px rgba(110,71,34,.10);}"
                ".note-text{margin:0;font-size:18px;line-height:1.5;font-weight:800;color:#35261b;}"
                ".footer{display:flex;align-items:center;gap:10px;margin-top:24px;padding-top:18px;border-top:1px solid rgba(82,64,43,.10);"
                "font-size:13px;font-weight:600;color:#7c6b5e;}"
                ".footer-mark{width:28px;height:28px;border-radius:999px;display:grid;place-items:center;background:rgba(255,255,255,.72);"
                "border:1px solid rgba(82,64,43,.08);font-size:14px;}"
                "@media (max-width:700px){"
                "body{place-items:start center;}"
                ".card{padding:22px 18px 18px;border-radius:30px;}"
                ".hero{grid-template-columns:1fr;gap:12px;}"
                ".art{place-items:start center;min-height:180px;}"
                ".art::before{inset:22px auto auto 50%;width:170px;height:170px;transform:translateX(-50%);}"
                ".copy{padding-top:0;margin-left:0;}"
                ".masthead{margin-bottom:16px;}"
                ".flow{width:100%;margin-left:0;}"
                ".art svg{width:min(78%,204px);}"
                ".title{margin-top:12px;font-size:32px;}"
                ".summary{font-size:16px;}"
                ".note{gap:14px;padding:16px 18px;}"
                ".note-emoji{width:60px;height:60px;font-size:34px;}"
                ".note-text{font-size:16px;}"
                "}"
                "</style></head><body><main class=\"card\"><section class=\"hero\"><div class=\"art\" aria-hidden=\"true\">");
    html.append(illustration);
    html.append("</div><div class=\"copy\"><header class=\"masthead\"><div class=\"masthead-kicker\">");
    html.append(brandKicker);
    html.append("</div><div class=\"masthead-title\">");
    html.append(appTitle);
    html.append("</div></header><div class=\"flow\"><h1 class=\"title\">");
    html.append(title);
    html.append("</h1><p class=\"summary\">");
    html.append(summaryHtml);
    html.append("</p></div></div></section><section class=\"note\"><div class=\"note-emoji\" aria-hidden=\"true\">");
    html.append(funMessage.emojiHtml);
    html.append("</div><div><p class=\"note-text\">");
    html.append(funMessage.message);
    html.append("</p></div></section><div class=\"footer\"><div class=\"footer-mark\" aria-hidden=\"true\">");
    html.append(success ? "↩" : "↺");
    html.append("</div><div>");
    html.append(footer);
    html.append("</div></div></main></body></html>");

    std::string response;
    response.reserve(html.size() + 320);
    response.append(success ? "HTTP/1.1 200 OK\r\n" : "HTTP/1.1 400 Bad Request\r\n");
    response.append("Content-Type: text/html; charset=utf-8\r\n");
    response.append("Cache-Control: no-store\r\n");
    response.append("Content-Security-Policy: default-src 'none'; style-src 'unsafe-inline'; img-src data:; base-uri 'none'; form-action 'none'\r\n");
    response.append("Connection: close\r\n\r\n");
    response.append(html);
    return response;
}

using SecureWipe::SecureClear;

[[nodiscard]] std::wstring NormalizePluginPath(std::wstring_view rawPath) noexcept
{
    std::wstring path(rawPath);
    if (path.empty())
    {
        return L"/";
    }

    for (wchar_t& ch : path)
    {
        if (ch == L'\\')
        {
            ch = L'/';
        }
    }

    if (! path.empty() && path.front() != L'/')
    {
        path.insert(path.begin(), L'/');
    }

    std::wstring collapsed;
    collapsed.reserve(path.size());

    bool prevSlash = false;
    for (const wchar_t ch : path)
    {
        const bool slash = ch == L'/';
        if (slash && prevSlash)
        {
            continue;
        }

        collapsed.push_back(ch);
        prevSlash = slash;
    }

    if (collapsed.empty())
    {
        return L"/";
    }

    return collapsed;
}

[[nodiscard]] std::wstring CanonicalizeInputPath(std::wstring_view rawPath) noexcept
{
    std::wstring_view view(rawPath);
    const size_t colon = view.find(L':');
    if (colon != std::wstring_view::npos && colon > 0)
    {
        std::wstring_view suffix = view.substr(colon + 1u);
        if (! suffix.empty() && (suffix.front() == L'/' || suffix.front() == L'\\'))
        {
            return NormalizePluginPath(suffix);
        }
    }

    return NormalizePluginPath(view);
}

[[nodiscard]] std::wstring TrimTrailingSlashPreserveRoot(std::wstring path) noexcept
{
    while (path.size() > 1u && path.back() == L'/')
    {
        path.pop_back();
    }

    return path;
}

[[nodiscard]] bool IsSameOrDescendantPath(std::wstring_view ancestorPath, std::wstring_view candidatePath) noexcept
{
    if (OrdinalString::EqualsNoCase(ancestorPath, candidatePath))
    {
        return true;
    }

    if (ancestorPath == L"/")
    {
        return ! candidatePath.empty() && candidatePath != L"/";
    }

    if (candidatePath.size() <= ancestorPath.size() || candidatePath[ancestorPath.size()] != L'/')
    {
        return false;
    }

    return OrdinalString::EqualsNoCase(std::wstring(candidatePath.substr(0, ancestorPath.size())), std::wstring(ancestorPath));
}

[[nodiscard]] std::vector<std::wstring_view> SplitPathSegments(std::wstring_view path) noexcept
{
    std::vector<std::wstring_view> segments;
    size_t index = 0;
    while (index < path.size())
    {
        while (index < path.size() && path[index] == L'/')
        {
            ++index;
        }

        if (index >= path.size())
        {
            break;
        }

        const size_t next = path.find(L'/', index);
        if (next == std::wstring_view::npos)
        {
            segments.push_back(path.substr(index));
            break;
        }

        segments.push_back(path.substr(index, next - index));
        index = next + 1u;
    }

    return segments;
}

[[nodiscard]] std::wstring JoinMicrosoftDrivePath(std::wstring_view parent, std::wstring_view leaf) noexcept
{
    std::wstring result = NormalizePluginPath(parent);
    if (result.empty())
    {
        result = L"/";
    }

    if (result.size() > 1u && result.back() == L'/')
    {
        result.pop_back();
    }

    result.push_back(L'/');
    result.append(leaf);
    return NormalizePluginPath(result);
}

[[nodiscard]] HRESULT SplitParentAndLeaf(std::wstring_view path, std::wstring& parentOut, std::wstring& leafOut) noexcept
{
    std::wstring normalized = TrimTrailingSlashPreserveRoot(NormalizePluginPath(path));
    if (normalized == L"/" || normalized.empty())
    {
        return E_INVALIDARG;
    }

    const size_t slash = normalized.find_last_of(L'/');
    if (slash == std::wstring::npos)
    {
        return E_INVALIDARG;
    }

    parentOut = normalized.substr(0, slash);
    if (parentOut.empty())
    {
        parentOut = L"/";
    }

    leafOut = normalized.substr(slash + 1u);
    return leafOut.empty() ? E_INVALIDARG : S_OK;
}

[[nodiscard]] bool ParseFixedDigits(std::wstring_view text, size_t offset, size_t count, int& valueOut) noexcept
{
    if (offset + count > text.size())
    {
        return false;
    }

    int value = 0;
    for (size_t i = 0; i < count; ++i)
    {
        const wchar_t ch = text[offset + i];
        if (ch < L'0' || ch > L'9')
        {
            return false;
        }

        value = (value * 10) + static_cast<int>(ch - L'0');
    }

    valueOut = value;
    return true;
}

[[nodiscard]] __int64 ParseIso8601FileTime(std::wstring_view text) noexcept
{
    if (text.size() < 20u)
    {
        return 0;
    }

    int year   = 0;
    int month  = 0;
    int day    = 0;
    int hour   = 0;
    int minute = 0;
    int second = 0;
    if (! ParseFixedDigits(text, 0, 4, year) || text[4] != L'-' || ! ParseFixedDigits(text, 5, 2, month) || text[7] != L'-' ||
        ! ParseFixedDigits(text, 8, 2, day) || (text[10] != L'T' && text[10] != L't') || ! ParseFixedDigits(text, 11, 2, hour) || text[13] != L':' ||
        ! ParseFixedDigits(text, 14, 2, minute) || text[16] != L':' || ! ParseFixedDigits(text, 17, 2, second))
    {
        return 0;
    }

    SYSTEMTIME st{};
    st.wYear   = static_cast<WORD>(year);
    st.wMonth  = static_cast<WORD>(month);
    st.wDay    = static_cast<WORD>(day);
    st.wHour   = static_cast<WORD>(hour);
    st.wMinute = static_cast<WORD>(minute);
    st.wSecond = static_cast<WORD>(second);

    size_t index = 19u;
    if (index < text.size() && text[index] == L'.')
    {
        ++index;
        int milliseconds = 0;
        int factor       = 100;
        while (index < text.size())
        {
            const wchar_t ch = text[index];
            if (ch < L'0' || ch > L'9')
            {
                break;
            }

            if (factor > 0)
            {
                milliseconds += static_cast<int>(ch - L'0') * factor;
                factor /= 10;
            }

            ++index;
        }
        st.wMilliseconds = static_cast<WORD>(milliseconds);
    }

    if (index >= text.size() || (text[index] != L'Z' && text[index] != L'z'))
    {
        return 0;
    }

    FILETIME ft{};
    if (SystemTimeToFileTime(&st, &ft) == 0)
    {
        return 0;
    }

    ULARGE_INTEGER ull{};
    ull.LowPart  = ft.dwLowDateTime;
    ull.HighPart = ft.dwHighDateTime;
    return static_cast<__int64>(ull.QuadPart);
}

[[nodiscard]] std::optional<std::wstring> TryGetJsonString(yyjson_val* root, const char* key) noexcept
{
    const Common::Json::MemberResult<std::string_view> value = Common::Json::GetStringMember(root, key, Common::Json::MemberRequirement::Optional);
    return value.HasValue() ? std::optional<std::wstring>{Utf16FromUtf8(value.value)} : std::nullopt;
}

[[nodiscard]] std::optional<uint64_t> TryGetJsonUInt(yyjson_val* root, const char* key) noexcept
{
    if (! root || ! yyjson_is_obj(root) || ! key)
    {
        return std::nullopt;
    }

    yyjson_val* value = yyjson_obj_get(root, key);
    if (! value)
    {
        return std::nullopt;
    }

    if (yyjson_is_uint(value))
    {
        return yyjson_get_uint(value);
    }

    if (yyjson_is_int(value))
    {
        const int64_t signedValue = yyjson_get_sint(value);
        if (signedValue >= 0)
        {
            return static_cast<uint64_t>(signedValue);
        }
    }

    if (yyjson_is_str(value))
    {
        const char* text = yyjson_get_str(value);
        if (! text)
        {
            return std::nullopt;
        }

        uint64_t parsed = 0;
        for (const char* p = text; *p; ++p)
        {
            if (*p < '0' || *p > '9')
            {
                return std::nullopt;
            }

            if (parsed > ((std::numeric_limits<uint64_t>::max)() / 10ull))
            {
                return std::nullopt;
            }

            parsed = (parsed * 10ull) + static_cast<uint64_t>(*p - '0');
        }

        return parsed;
    }

    return std::nullopt;
}

[[nodiscard]] std::optional<bool> TryGetJsonBool(yyjson_val* root, const char* key) noexcept
{
    const Common::Json::MemberResult<bool> value = Common::Json::GetBoolMember(root, key, Common::Json::MemberRequirement::Optional);
    return value.HasValue() ? std::optional<bool>{value.value} : std::nullopt;
}

[[nodiscard]] HRESULT ResetFilePointerToStart(HANDLE file) noexcept
{
    return Common::HandleIo::Rewind(file);
}

[[nodiscard]] HRESULT GetFileSizeBytes(HANDLE file, uint64_t& sizeBytesOut) noexcept
{
    return Common::HandleIo::GetFileSizeBounded(file, (std::numeric_limits<uint64_t>::max)(), sizeBytesOut);
}

[[nodiscard]] std::wstring PercentEncodeUtf8(std::wstring_view text) noexcept
{
    std::wstring encoded;
    return Common::Uri::TryPercentEncodeUtf8ToWide(text, Common::Uri::SlashPolicy::Encode, encoded) ? encoded : std::wstring{};
}

[[nodiscard]] std::wstring PercentEncodeGraphPath(std::wstring_view path) noexcept
{
    const auto segments = SplitPathSegments(path);
    if (segments.empty())
    {
        return {};
    }

    std::wstring normalized;
    bool first = true;
    for (const std::wstring_view segment : segments)
    {
        if (! first)
        {
            normalized.push_back(L'/');
        }
        first = false;
        normalized.append(segment);
    }
    std::wstring encoded;
    return Common::Uri::TryPercentEncodeUtf8ToWide(normalized, Common::Uri::SlashPolicy::Preserve, encoded) ? encoded : std::wstring{};
}

[[nodiscard]] bool TryAppendByteFromHex(wchar_t high, wchar_t low, std::string& out) noexcept
{
    auto decode = [](wchar_t ch) noexcept -> int
    {
        if (ch >= L'0' && ch <= L'9')
        {
            return static_cast<int>(ch - L'0');
        }
        if (ch >= L'A' && ch <= L'F')
        {
            return static_cast<int>(10 + (ch - L'A'));
        }
        if (ch >= L'a' && ch <= L'f')
        {
            return static_cast<int>(10 + (ch - L'a'));
        }
        return -1;
    };

    const int hi = decode(high);
    const int lo = decode(low);
    if (hi < 0 || lo < 0)
    {
        return false;
    }

    out.push_back(static_cast<char>((hi << 4) | lo));
    return true;
}

[[nodiscard]] std::wstring UrlDecodeToUtf16(std::wstring_view text) noexcept
{
    std::string utf8;
    utf8.reserve(text.size());

    for (size_t index = 0; index < text.size(); ++index)
    {
        const wchar_t ch = text[index];
        if (ch == L'+')
        {
            utf8.push_back(' ');
            continue;
        }

        if (ch == L'%' && (index + 2u) < text.size())
        {
            if (TryAppendByteFromHex(text[index + 1u], text[index + 2u], utf8))
            {
                index += 2u;
                continue;
            }
        }

        if (ch > 0x7F)
        {
            return {};
        }

        utf8.push_back(static_cast<char>(ch));
    }

    return Utf16FromUtf8(utf8);
}

[[nodiscard]] std::wstring GetQueryValue(std::wstring_view query, std::wstring_view key) noexcept
{
    size_t index = 0;
    while (index < query.size())
    {
        const size_t amp                   = query.find(L'&', index);
        const std::wstring_view pair       = query.substr(index, amp == std::wstring_view::npos ? std::wstring_view::npos : (amp - index));
        const size_t equal                 = pair.find(L'=');
        const std::wstring_view currentKey = (equal == std::wstring_view::npos) ? pair : pair.substr(0, equal);
        if (OrdinalString::EqualsNoCase(currentKey, key))
        {
            const std::wstring_view value = (equal == std::wstring_view::npos) ? std::wstring_view{} : pair.substr(equal + 1u);
            return UrlDecodeToUtf16(value);
        }

        if (amp == std::wstring_view::npos)
        {
            break;
        }
        index = amp + 1u;
    }

    return {};
}

[[nodiscard]] std::wstring Base64UrlEncode(std::span<const std::byte> bytes) noexcept
{
    static constexpr char kAlphabet[] = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";

    std::wstring out;
    out.reserve(((bytes.size() + 2u) / 3u) * 4u);

    size_t index = 0;
    while (index + 3u <= bytes.size())
    {
        const uint32_t block =
            (static_cast<uint32_t>(bytes[index]) << 16u) | (static_cast<uint32_t>(bytes[index + 1u]) << 8u) | static_cast<uint32_t>(bytes[index + 2u]);
        out.push_back(static_cast<wchar_t>(kAlphabet[(block >> 18u) & 0x3Fu]));
        out.push_back(static_cast<wchar_t>(kAlphabet[(block >> 12u) & 0x3Fu]));
        out.push_back(static_cast<wchar_t>(kAlphabet[(block >> 6u) & 0x3Fu]));
        out.push_back(static_cast<wchar_t>(kAlphabet[block & 0x3Fu]));
        index += 3u;
    }

    const size_t remaining = bytes.size() - index;
    if (remaining == 1u)
    {
        const uint32_t block = static_cast<uint32_t>(bytes[index]) << 16u;
        out.push_back(static_cast<wchar_t>(kAlphabet[(block >> 18u) & 0x3Fu]));
        out.push_back(static_cast<wchar_t>(kAlphabet[(block >> 12u) & 0x3Fu]));
    }
    else if (remaining == 2u)
    {
        const uint32_t block = (static_cast<uint32_t>(bytes[index]) << 16u) | (static_cast<uint32_t>(bytes[index + 1u]) << 8u);
        out.push_back(static_cast<wchar_t>(kAlphabet[(block >> 18u) & 0x3Fu]));
        out.push_back(static_cast<wchar_t>(kAlphabet[(block >> 12u) & 0x3Fu]));
        out.push_back(static_cast<wchar_t>(kAlphabet[(block >> 6u) & 0x3Fu]));
    }

    return out;
}

[[nodiscard]] HRESULT ComputeSha256(std::wstring_view text, std::array<std::byte, 32>& digestOut) noexcept
{
    const std::string utf8 = Utf8FromUtf16(text);
    if (utf8.empty() && ! text.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NO_UNICODE_TRANSLATION);
    }

    wil::unique_bcrypt_algorithm algorithm;
    NTSTATUS status = BCryptOpenAlgorithmProvider(algorithm.put(), BCRYPT_SHA256_ALGORITHM, nullptr, 0);
    if (! BCRYPT_SUCCESS(status))
    {
        return HRESULT_FROM_NT(status);
    }

    DWORD hashObjectBytes = 0;
    DWORD resultBytes     = 0;
    status = BCryptGetProperty(algorithm.get(), BCRYPT_OBJECT_LENGTH, reinterpret_cast<PUCHAR>(&hashObjectBytes), sizeof(hashObjectBytes), &resultBytes, 0);
    if (! BCRYPT_SUCCESS(status) || hashObjectBytes == 0)
    {
        return HRESULT_FROM_NT(status);
    }

    std::vector<std::byte> hashObject(hashObjectBytes);
    wil::unique_bcrypt_hash hash;
    status = BCryptCreateHash(algorithm.get(), hash.put(), reinterpret_cast<PUCHAR>(hashObject.data()), static_cast<ULONG>(hashObject.size()), nullptr, 0, 0);
    if (! BCRYPT_SUCCESS(status))
    {
        return HRESULT_FROM_NT(status);
    }

    status = BCryptHashData(hash.get(), reinterpret_cast<PUCHAR>(const_cast<char*>(utf8.data())), static_cast<ULONG>(utf8.size()), 0);
    if (! BCRYPT_SUCCESS(status))
    {
        return HRESULT_FROM_NT(status);
    }

    status = BCryptFinishHash(hash.get(), reinterpret_cast<PUCHAR>(digestOut.data()), static_cast<ULONG>(digestOut.size()), 0);
    if (! BCRYPT_SUCCESS(status))
    {
        return HRESULT_FROM_NT(status);
    }

    return S_OK;
}

[[nodiscard]] HRESULT BuildPkceValues(std::wstring& verifierOut, std::wstring& challengeOut, std::wstring& stateOut) noexcept
{
    verifierOut.clear();
    challengeOut.clear();
    stateOut.clear();

    std::array<std::byte, 32> verifierBytes{};
    HRESULT hr = Common::Crypto::GenerateRandomBytes(verifierBytes);
    if (FAILED(hr))
    {
        return hr;
    }

    std::array<std::byte, 16> stateBytes{};
    hr = Common::Crypto::GenerateRandomBytes(stateBytes);
    if (FAILED(hr))
    {
        return hr;
    }

    verifierOut = Base64UrlEncode(verifierBytes);
    stateOut    = Base64UrlEncode(stateBytes);
    if (verifierOut.empty() || stateOut.empty())
    {
        return E_FAIL;
    }

    std::array<std::byte, 32> digest{};
    hr = ComputeSha256(verifierOut, digest);
    if (FAILED(hr))
    {
        SecureClear(verifierOut);
        SecureClear(stateOut);
        return hr;
    }

    challengeOut = Base64UrlEncode(digest);
    if (challengeOut.empty())
    {
        SecureClear(verifierOut);
        SecureClear(stateOut);
        return E_FAIL;
    }

    return S_OK;
}

[[nodiscard]] bool ParseRetryAfterMs(std::wstring_view retryAfter, uint64_t& delayMsOut) noexcept
{
    delayMsOut = 0;
    if (retryAfter.empty())
    {
        return false;
    }

    uint64_t seconds = 0;
    for (const wchar_t ch : retryAfter)
    {
        if (ch < L'0' || ch > L'9')
        {
            return false;
        }

        seconds = (seconds * 10ull) + static_cast<uint64_t>(ch - L'0');
    }

    delayMsOut = seconds * 1'000ull;
    return true;
}

[[nodiscard]] bool IsRetryableGraphThrottleStatus(DWORD statusCode) noexcept
{
    return statusCode == 429u || statusCode == 503u || statusCode == 504u;
}

[[nodiscard]] uint64_t ComputeGraphRetryDelayMs(std::wstring_view retryAfter, int attempt) noexcept
{
    uint64_t delayMs = kDefaultThrottleDelayMs;
    if (! ParseRetryAfterMs(retryAfter, delayMs))
    {
        delayMs = kDefaultThrottleDelayMs * static_cast<uint64_t>(attempt + 1);
    }
    return delayMs;
}

// R0f-Graph containment. The owning File Operations call keeps its options on the current thread
// (`GraphOperationOptionsScope` at every mutation entry point); `SendHttpRequest` polls the host's
// operation control before each attempt, between request-body chunks, between response chunks, and
// while sleeping before a throttle retry, and reports the host's own verdict (ERROR_CANCELLED /
// ERROR_TIMEOUT) for any transport failure observed after Cancel or a passed deadline. A server that
// stops answering is bounded by the WinHTTP resolve/connect/send/receive timeouts
// (`GraphProviderWatchdogTimeoutMs`); transport failures are never retried.
thread_local const FileSystemOptions* t_graphOperationOptions = nullptr;

class GraphOperationOptionsScope final
{
public:
    explicit GraphOperationOptionsScope(const FileSystemOptions* options) noexcept : _previous(t_graphOperationOptions)
    {
        if (options != nullptr)
        {
            t_graphOperationOptions = options;
        }
    }
    ~GraphOperationOptionsScope()
    {
        t_graphOperationOptions = _previous;
    }
    GraphOperationOptionsScope(const GraphOperationOptionsScope&)            = delete;
    GraphOperationOptionsScope& operator=(const GraphOperationOptionsScope&) = delete;
    GraphOperationOptionsScope(GraphOperationOptionsScope&&)                 = delete;
    GraphOperationOptionsScope& operator=(GraphOperationOptionsScope&&)      = delete;

private:
    const FileSystemOptions* _previous = nullptr;
};

[[nodiscard]] HRESULT GraphOperationControlVerdict() noexcept
{
    return FileSystemCheckOperationControl(t_graphOperationOptions);
}

[[nodiscard]] HRESULT GraphTransportFailure(DWORD lastError) noexcept
{
    if (const HRESULT control = GraphOperationControlVerdict(); FAILED(control))
    {
        return control;
    }
    return HRESULT_FROM_WIN32(lastError);
}

[[nodiscard]] bool ShouldRetryGraphHttpResponse(bool allowRetry, DWORD statusCode, int attempt) noexcept
{
    return allowRetry && IsRetryableGraphThrottleStatus(statusCode) && attempt < 3;
}

#if defined(ENABLE_TESTS)
std::atomic_bool g_debugMicrosoftDriveBypassAccessTokenForSelfTest{false};
std::atomic_bool g_debugMicrosoftDriveSuppressRetrySleepForSelfTest{false};
std::atomic_bool g_debugMicrosoftDriveUseSyntheticContextForSelfTest{false};
thread_local bool g_forceLegacyMicrosoftDriveMergeDestinationRefetch         = false;
thread_local bool g_skipMicrosoftDriveOverwriteMutationValidationForSelfTest = false;

using DebugHttpRequestHook = HRESULT (*)(void* cookie,
                                         std::wstring_view method,
                                         std::wstring_view url,
                                         std::span<const HttpHeader> headers,
                                         std::string_view bodyUtf8,
                                         bool allowRetry,
                                         HttpResponse& responseOut) noexcept;

std::mutex g_debugMicrosoftDriveHttpHookMutex;
DebugHttpRequestHook g_debugMicrosoftDriveHttpHook = nullptr;
void* g_debugMicrosoftDriveHttpHookCookie          = nullptr;

using DebugHttpDiagnosticHook                                   = void (*)(void* cookie, std::wstring_view diagnostic) noexcept;
DebugHttpDiagnosticHook g_debugMicrosoftDriveHttpDiagnosticHook = nullptr;
void* g_debugMicrosoftDriveHttpDiagnosticHookCookie             = nullptr;

class DebugHttpRequestHookScope final
{
public:
    DebugHttpRequestHookScope(DebugHttpRequestHook hook, void* cookie) noexcept
    {
        std::lock_guard lock(g_debugMicrosoftDriveHttpHookMutex);
        _previousHook                       = g_debugMicrosoftDriveHttpHook;
        _previousCookie                     = g_debugMicrosoftDriveHttpHookCookie;
        g_debugMicrosoftDriveHttpHook       = hook;
        g_debugMicrosoftDriveHttpHookCookie = cookie;
    }

    ~DebugHttpRequestHookScope()
    {
        std::lock_guard lock(g_debugMicrosoftDriveHttpHookMutex);
        g_debugMicrosoftDriveHttpHook       = _previousHook;
        g_debugMicrosoftDriveHttpHookCookie = _previousCookie;
    }

    DebugHttpRequestHookScope(const DebugHttpRequestHookScope&)            = delete;
    DebugHttpRequestHookScope& operator=(const DebugHttpRequestHookScope&) = delete;
    DebugHttpRequestHookScope(DebugHttpRequestHookScope&&)                 = delete;
    DebugHttpRequestHookScope& operator=(DebugHttpRequestHookScope&&)      = delete;

private:
    DebugHttpRequestHook _previousHook = nullptr;
    void* _previousCookie              = nullptr;
};

class DebugHttpDiagnosticHookScope final
{
public:
    DebugHttpDiagnosticHookScope(DebugHttpDiagnosticHook hook, void* cookie) noexcept
    {
        std::lock_guard lock(g_debugMicrosoftDriveHttpHookMutex);
        _previousHook                                 = g_debugMicrosoftDriveHttpDiagnosticHook;
        _previousCookie                               = g_debugMicrosoftDriveHttpDiagnosticHookCookie;
        g_debugMicrosoftDriveHttpDiagnosticHook       = hook;
        g_debugMicrosoftDriveHttpDiagnosticHookCookie = cookie;
    }

    ~DebugHttpDiagnosticHookScope()
    {
        std::lock_guard lock(g_debugMicrosoftDriveHttpHookMutex);
        g_debugMicrosoftDriveHttpDiagnosticHook       = _previousHook;
        g_debugMicrosoftDriveHttpDiagnosticHookCookie = _previousCookie;
    }

    DebugHttpDiagnosticHookScope(const DebugHttpDiagnosticHookScope&)            = delete;
    DebugHttpDiagnosticHookScope& operator=(const DebugHttpDiagnosticHookScope&) = delete;
    DebugHttpDiagnosticHookScope(DebugHttpDiagnosticHookScope&&)                 = delete;
    DebugHttpDiagnosticHookScope& operator=(DebugHttpDiagnosticHookScope&&)      = delete;

private:
    DebugHttpDiagnosticHook _previousHook = nullptr;
    void* _previousCookie                 = nullptr;
};

class DebugFlagScope final
{
public:
    DebugFlagScope(std::atomic_bool& flag, bool value) noexcept : _flag(flag), _previous(flag.exchange(value))
    {
    }

    ~DebugFlagScope()
    {
        _flag.store(_previous);
    }

    DebugFlagScope(const DebugFlagScope&)            = delete;
    DebugFlagScope& operator=(const DebugFlagScope&) = delete;
    DebugFlagScope(DebugFlagScope&&)                 = delete;
    DebugFlagScope& operator=(DebugFlagScope&&)      = delete;

private:
    std::atomic_bool& _flag;
    bool _previous = false;
};

[[nodiscard]] bool TryHandleDebugHttpRequest(std::wstring_view method,
                                             std::wstring_view url,
                                             std::span<const HttpHeader> headers,
                                             const std::byte* bodyBytes,
                                             size_t bodySizeBytes,
                                             bool allowRetry,
                                             HttpResponse& responseOut,
                                             HRESULT& hrOut) noexcept
{
    DebugHttpRequestHook hook = nullptr;
    void* cookie              = nullptr;
    {
        std::lock_guard lock(g_debugMicrosoftDriveHttpHookMutex);
        hook   = g_debugMicrosoftDriveHttpHook;
        cookie = g_debugMicrosoftDriveHttpHookCookie;
    }

    if (! hook)
    {
        return false;
    }

    const std::string_view bodyUtf8 =
        bodyBytes && bodySizeBytes != 0u ? std::string_view(reinterpret_cast<const char*>(bodyBytes), bodySizeBytes) : std::string_view{};
    hrOut = hook(cookie, method, url, headers, bodyUtf8, allowRetry, responseOut);
    return true;
}
#endif

[[nodiscard]] std::wstring DescribeHttpRequestTarget(std::wstring_view url) noexcept;

void SleepBeforeGraphRetry(uint64_t delayMs) noexcept
{
#if defined(ENABLE_TESTS)
    if (g_debugMicrosoftDriveSuppressRetrySleepForSelfTest.load())
    {
        return;
    }
#endif
    // A throttle backoff is a quiet point: Cancel or a passed deadline ends it early (the next
    // attempt then returns the host's verdict).
    const auto deadline = std::chrono::steady_clock::now() + std::chrono::milliseconds(delayMs);
    while (true)
    {
        const auto now = std::chrono::steady_clock::now();
        if (now >= deadline || FAILED(GraphOperationControlVerdict()))
        {
            return;
        }
        std::this_thread::sleep_for((std::min)(std::chrono::duration_cast<std::chrono::milliseconds>(deadline - now), std::chrono::milliseconds(100)));
    }
}

void LogAndSleepBeforeGraphRetry(std::wstring_view method, std::wstring_view url, DWORD statusCode, std::wstring_view retryAfter, int attempt) noexcept
{
    const uint64_t delayMs = ComputeGraphRetryDelayMs(retryAfter, attempt);
    Debug::Info(L"Microsoft Drive: retrying request after throttle. method='{}' target='{}' status={} delayMs={}",
                method,
                DescribeHttpRequestTarget(url),
                statusCode,
                delayMs);
    SleepBeforeGraphRetry(delayMs);
}

[[nodiscard]] HRESULT EnsureWinsockStarted(WSADATA& dataOut) noexcept
{
    const int rc = WSAStartup(MAKEWORD(2, 2), &dataOut);
    return rc == 0 ? S_OK : HRESULT_FROM_WIN32(static_cast<unsigned long>(rc));
}

[[nodiscard]] HRESULT LastSocketErrorHresult() noexcept
{
    return HRESULT_FROM_WIN32(static_cast<unsigned long>(WSAGetLastError()));
}

[[nodiscard]] HRESULT SetExclusiveAddressUse(SOCKET socketHandle) noexcept
{
    BOOL exclusive = TRUE;
    if (setsockopt(socketHandle, SOL_SOCKET, SO_EXCLUSIVEADDRUSE, reinterpret_cast<const char*>(&exclusive), sizeof(exclusive)) != 0)
    {
        return LastSocketErrorHresult();
    }
    return S_OK;
}

[[nodiscard]] HRESULT CreateIpv4LoopbackListener(unsigned short requestedPort, wil::unique_socket& listenerOut, unsigned short& actualPortOut) noexcept
{
    listenerOut.reset();
    actualPortOut = 0;

    wil::unique_socket listener(socket(AF_INET, SOCK_STREAM, IPPROTO_TCP));
    if (! listener)
    {
        return LastSocketErrorHresult();
    }

    HRESULT hr = SetExclusiveAddressUse(listener.get());
    if (FAILED(hr))
    {
        return hr;
    }

    sockaddr_in address{};
    address.sin_family      = AF_INET;
    address.sin_addr.s_addr = htonl(INADDR_LOOPBACK);
    address.sin_port        = htons(requestedPort);
    if (bind(listener.get(), reinterpret_cast<const sockaddr*>(&address), sizeof(address)) != 0)
    {
        return LastSocketErrorHresult();
    }

    if (listen(listener.get(), 1) != 0)
    {
        return LastSocketErrorHresult();
    }

    sockaddr_in boundAddress{};
    int boundLength = sizeof(boundAddress);
    if (getsockname(listener.get(), reinterpret_cast<sockaddr*>(&boundAddress), &boundLength) != 0)
    {
        return LastSocketErrorHresult();
    }

    actualPortOut = ntohs(boundAddress.sin_port);
    listenerOut   = std::move(listener);
    return S_OK;
}

[[nodiscard]] HRESULT CreateIpv6LoopbackListener(unsigned short requestedPort, wil::unique_socket& listenerOut) noexcept
{
    listenerOut.reset();

    wil::unique_socket listener(socket(AF_INET6, SOCK_STREAM, IPPROTO_TCP));
    if (! listener)
    {
        return LastSocketErrorHresult();
    }

    HRESULT hr = SetExclusiveAddressUse(listener.get());
    if (FAILED(hr))
    {
        return hr;
    }

    sockaddr_in6 address{};
    address.sin6_family = AF_INET6;
    address.sin6_addr   = in6addr_loopback;
    address.sin6_port   = htons(requestedPort);
    if (bind(listener.get(), reinterpret_cast<const sockaddr*>(&address), sizeof(address)) != 0)
    {
        return LastSocketErrorHresult();
    }

    if (listen(listener.get(), 1) != 0)
    {
        return LastSocketErrorHresult();
    }

    listenerOut = std::move(listener);
    return S_OK;
}

struct AuthRedirectControl final
{
    AuthRedirectControl()                                      = default;
    AuthRedirectControl(const AuthRedirectControl&)            = delete;
    AuthRedirectControl& operator=(const AuthRedirectControl&) = delete;
    AuthRedirectControl(AuthRedirectControl&&)                 = delete;
    AuthRedirectControl& operator=(AuthRedirectControl&&)      = delete;

    std::mutex mutex;
    std::condition_variable cv;
    bool ready  = false;
    bool failed = false;
    std::atomic<bool> cancelled{false};
    std::wstring redirectUri;
};

[[nodiscard]] HRESULT WaitForAuthRedirect(std::wstring_view expectedPath,
                                          std::wstring_view expectedState,
                                          AuthRedirectControl& control,
                                          AuthCodeResult& resultOut) noexcept
{
    const auto signalFailure = [&]() noexcept
    {
        std::scoped_lock lock(control.mutex);
        control.failed = true;
        control.cv.notify_all();
    };
    resultOut = {};

    WSADATA wsa{};
    HRESULT hr = EnsureWinsockStarted(wsa);
    if (FAILED(hr))
    {
        signalFailure();
        return hr;
    }
    auto cleanupWsa = wil::scope_exit([&] { WSACleanup(); });

    wil::unique_socket listenerV4;
    unsigned short port = 0;
    hr                  = CreateIpv4LoopbackListener(0, listenerV4, port);
    if (FAILED(hr))
    {
        signalFailure();
        return hr;
    }

    wil::unique_socket listenerV6;
    const HRESULT ipv6Hr = CreateIpv6LoopbackListener(port, listenerV6);
    if (FAILED(ipv6Hr))
    {
        Debug::Warning(L"Microsoft Drive: IPv6 localhost auth listener unavailable (hr=0x{:08X}); falling back to IPv4 loopback only.",
                       static_cast<unsigned long>(ipv6Hr));
    }

    // Desktop app registrations use the localhost exception and vary only the loopback port at runtime.
    {
        std::scoped_lock lock(control.mutex);
        control.redirectUri = std::format(L"http://localhost:{}{}", port, expectedPath);
        control.ready       = true;
        control.cv.notify_all();
    }

    const ULONGLONG deadline = GetTickCount64() + kAuthTimeoutMs;
    fd_set readSet{};
    int selectResult = 0;
    for (;;)
    {
        if (control.cancelled.load(std::memory_order_acquire))
        {
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }
        const ULONGLONG now = GetTickCount64();
        if (now >= deadline)
        {
            return HRESULT_FROM_WIN32(ERROR_TIMEOUT);
        }
        const ULONGLONG remainingMs = std::min<ULONGLONG>(deadline - now, 100ull);
        FD_ZERO(&readSet);
        FD_SET(listenerV4.get(), &readSet);
        if (listenerV6)
        {
            FD_SET(listenerV6.get(), &readSet);
        }
        timeval timeout{};
        timeout.tv_sec  = static_cast<long>(remainingMs / 1000ull);
        timeout.tv_usec = static_cast<long>((remainingMs % 1000ull) * 1000ull);
        selectResult    = select(0, &readSet, nullptr, nullptr, &timeout);
        if (selectResult != 0)
        {
            break;
        }
    }
    if (selectResult == SOCKET_ERROR)
    {
        return LastSocketErrorHresult();
    }

    wil::unique_socket client;
    if (listenerV6 && FD_ISSET(listenerV6.get(), &readSet))
    {
        client.reset(accept(listenerV6.get(), nullptr, nullptr));
    }
    else if (FD_ISSET(listenerV4.get(), &readSet))
    {
        client.reset(accept(listenerV4.get(), nullptr, nullptr));
    }

    if (! client)
    {
        return LastSocketErrorHresult();
    }

    std::array<char, 8 * 1024> requestBytes{};
    const int received = recv(client.get(), requestBytes.data(), static_cast<int>(requestBytes.size()) - 1, 0);
    if (received <= 0)
    {
        const unsigned long errorCode = received == 0 ? ERROR_CONNECTION_ABORTED : static_cast<unsigned long>(WSAGetLastError());
        return HRESULT_FROM_WIN32(errorCode);
    }

    requestBytes[static_cast<size_t>(received)] = '\0';
    const std::string_view requestView(requestBytes.data(), static_cast<size_t>(received));
    const size_t lineEnd = requestView.find("\r\n");
    if (lineEnd == std::string_view::npos)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    const std::string_view requestLine = requestView.substr(0, lineEnd);
    if (! requestLine.starts_with("GET "))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    const size_t pathStart = 4u;
    const size_t pathEnd   = requestLine.find(' ', pathStart);
    if (pathEnd == std::string_view::npos || pathEnd <= pathStart)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    const std::wstring requestTarget = Utf16FromUtf8(requestLine.substr(pathStart, pathEnd - pathStart));
    if (requestTarget.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    const size_t queryPos = requestTarget.find(L'?');
    const std::wstring_view requestPath =
        queryPos == std::wstring::npos ? std::wstring_view(requestTarget) : std::wstring_view(requestTarget).substr(0, queryPos);
    const std::wstring_view query = queryPos == std::wstring::npos ? std::wstring_view{} : std::wstring_view(requestTarget).substr(queryPos + 1u);
    const bool stateMatches       = OrdinalString::EqualsNoCase(requestPath, expectedPath);
    resultOut.code                = GetQueryValue(query, L"code");
    resultOut.state               = GetQueryValue(query, L"state");
    resultOut.error               = GetQueryValue(query, L"error");
    resultOut.errorDescription    = GetQueryValue(query, L"error_description");

    const bool valid = stateMatches && OrdinalString::EqualsNoCase(resultOut.state, expectedState) &&
                       ((! resultOut.code.empty() && resultOut.error.empty()) || (! resultOut.error.empty() && resultOut.code.empty()));

    const std::string response = BuildAuthResultHttpResponse(valid);
    static_cast<void>(send(client.get(), response.data(), static_cast<int>(response.size()), 0));
    shutdown(client.get(), SD_BOTH);

    return valid ? S_OK : HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
}

[[nodiscard]] HINTERNET GetSharedWinHttpSession() noexcept
{
    struct SessionState
    {
        std::once_flag initOnce;
        wil::unique_winhttp_hinternet session;

        SessionState()                               = default;
        SessionState(const SessionState&)            = delete;
        SessionState& operator=(const SessionState&) = delete;
        SessionState(SessionState&&)                 = delete;
        SessionState& operator=(SessionState&&)      = delete;
    };

    static SessionState state;
    std::call_once(state.initOnce,
                   [&]() noexcept
    {
        state.session.reset(WinHttpOpen(kDefaultAuthUserAgent.data(), WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY, WINHTTP_NO_PROXY_NAME, WINHTTP_NO_PROXY_BYPASS, 0));
        if (! state.session)
        {
            Debug::ErrorWithLastError(L"MicrosoftDrive: WinHttpOpen failed");
            return;
        }

        DWORD decompression = WINHTTP_DECOMPRESSION_FLAG_GZIP | WINHTTP_DECOMPRESSION_FLAG_DEFLATE;
        static_cast<void>(WinHttpSetOption(state.session.get(), WINHTTP_OPTION_DECOMPRESSION, &decompression, sizeof(decompression)));

#ifdef WINHTTP_OPTION_ENABLE_HTTP_PROTOCOL
        DWORD protocol = WINHTTP_PROTOCOL_FLAG_HTTP2;
        static_cast<void>(WinHttpSetOption(state.session.get(), WINHTTP_OPTION_ENABLE_HTTP_PROTOCOL, &protocol, sizeof(protocol)));
#endif
    });

    return state.session.get();
}

[[nodiscard]] std::wstring QueryStringHeader(HINTERNET request, DWORD query) noexcept
{
    DWORD required = 0;
    if (WinHttpQueryHeaders(request, query, WINHTTP_HEADER_NAME_BY_INDEX, nullptr, &required, WINHTTP_NO_HEADER_INDEX) == 0)
    {
        if (GetLastError() != ERROR_INSUFFICIENT_BUFFER || required < sizeof(wchar_t))
        {
            return {};
        }
    }

    std::wstring value(required / sizeof(wchar_t), L'\0');
    if (WinHttpQueryHeaders(request, query, WINHTTP_HEADER_NAME_BY_INDEX, value.data(), &required, WINHTTP_NO_HEADER_INDEX) == 0)
    {
        return {};
    }

    if (! value.empty() && value.back() == L'\0')
    {
        value.pop_back();
    }
    return value;
}

[[nodiscard]] std::wstring QueryStringHeader(HINTERNET request, DWORD query, const wchar_t* headerName) noexcept
{
    DWORD required = 0;
    if (WinHttpQueryHeaders(request, query, headerName, nullptr, &required, WINHTTP_NO_HEADER_INDEX) == 0)
    {
        if (GetLastError() != ERROR_INSUFFICIENT_BUFFER || required < sizeof(wchar_t))
        {
            return {};
        }
    }

    std::wstring value(required / sizeof(wchar_t), L'\0');
    if (WinHttpQueryHeaders(request, query, headerName, value.data(), &required, WINHTTP_NO_HEADER_INDEX) == 0)
    {
        return {};
    }

    if (! value.empty() && value.back() == L'\0')
    {
        value.pop_back();
    }
    return value;
}

struct ParsedHttpUrl final
{
    ParsedHttpUrl() = default;
    ~ParsedHttpUrl()
    {
        SecureClear(pathAndQuery);
    }

    ParsedHttpUrl(const ParsedHttpUrl&)            = delete;
    ParsedHttpUrl& operator=(const ParsedHttpUrl&) = delete;

    INTERNET_SCHEME scheme = static_cast<INTERNET_SCHEME>(0);
    INTERNET_PORT port     = 0;
    std::wstring host;
    std::wstring pathAndQuery;
    bool hasUserInfo = false;
    bool hasFragment = false;
};

struct ValidatedGraphApiUrl final
{
    ValidatedGraphApiUrl() = default;
    ~ValidatedGraphApiUrl()
    {
        SecureClear(value);
    }

    ValidatedGraphApiUrl(const ValidatedGraphApiUrl&)            = delete;
    ValidatedGraphApiUrl& operator=(const ValidatedGraphApiUrl&) = delete;

    std::wstring value;
};

struct ValidatedPreauthenticatedUploadUrl final
{
    ValidatedPreauthenticatedUploadUrl() = default;
    ~ValidatedPreauthenticatedUploadUrl()
    {
        SecureClear(value);
    }

    ValidatedPreauthenticatedUploadUrl(const ValidatedPreauthenticatedUploadUrl&)            = delete;
    ValidatedPreauthenticatedUploadUrl& operator=(const ValidatedPreauthenticatedUploadUrl&) = delete;

    std::wstring value;

    [[nodiscard]] bool empty() const noexcept
    {
        return value.empty();
    }
};

[[nodiscard]] HRESULT CrackUrl(std::wstring_view url, ParsedHttpUrl& parsedOut) noexcept
{
    parsedOut.scheme = static_cast<INTERNET_SCHEME>(0);
    parsedOut.port   = 0;
    parsedOut.host.clear();
    SecureClear(parsedOut.pathAndQuery);
    parsedOut.hasUserInfo = false;
    parsedOut.hasFragment = false;

    std::wstring urlCopy(url);
    URL_COMPONENTS components{};
    components.dwStructSize      = sizeof(components);
    components.dwSchemeLength    = static_cast<DWORD>(-1);
    components.dwHostNameLength  = static_cast<DWORD>(-1);
    components.dwUserNameLength  = static_cast<DWORD>(-1);
    components.dwPasswordLength  = static_cast<DWORD>(-1);
    components.dwUrlPathLength   = static_cast<DWORD>(-1);
    components.dwExtraInfoLength = static_cast<DWORD>(-1);

    // We want pointers back into urlCopy; ICU_ESCAPE is only valid when WinHTTP copies into caller buffers.
    if (WinHttpCrackUrl(urlCopy.data(), static_cast<DWORD>(urlCopy.size()), 0, &components) == 0)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }

    parsedOut.scheme = components.nScheme;
    parsedOut.port   = components.nPort;
    parsedOut.host.assign(components.lpszHostName, components.dwHostNameLength);
    parsedOut.pathAndQuery.assign(components.lpszUrlPath, components.dwUrlPathLength);
    if (components.dwExtraInfoLength > 0)
    {
        parsedOut.pathAndQuery.append(components.lpszExtraInfo, components.dwExtraInfoLength);
    }

    if (parsedOut.pathAndQuery.empty())
    {
        parsedOut.pathAndQuery = L"/";
    }

    parsedOut.hasUserInfo = components.dwUserNameLength != 0u || components.dwPasswordLength != 0u;
    parsedOut.hasFragment = url.find(L'#') != std::wstring_view::npos;

    return S_OK;
}

[[nodiscard]] bool IsHostOrSubdomainOf(std::wstring_view host, std::wstring_view approvedRoot) noexcept
{
    if (OrdinalString::EqualsNoCase(host, approvedRoot))
    {
        return true;
    }
    if (host.size() <= approvedRoot.size() || host[host.size() - approvedRoot.size() - 1u] != L'.')
    {
        return false;
    }
    return OrdinalString::EqualsNoCase(host.substr(host.size() - approvedRoot.size()), approvedRoot);
}

[[nodiscard]] bool IsApprovedPreauthenticatedUploadHost(std::wstring_view host) noexcept
{
    // Microsoft Graph documents OneDrive upload-session URLs under *.up.1drv.com. Business and
    // SharePoint sessions use the tenant's *.sharepoint.com service origin.
    return IsHostOrSubdomainOf(host, L"up.1drv.com") || IsHostOrSubdomainOf(host, L"sharepoint.com");
}

[[nodiscard]] bool IsGraphV1Path(std::wstring_view pathAndQuery) noexcept
{
    const size_t queryOffset     = pathAndQuery.find(L'?');
    const std::wstring_view path = queryOffset == std::wstring_view::npos ? pathAndQuery : pathAndQuery.substr(0u, queryOffset);
    return path == L"/v1.0" || (path.size() > 6u && path.starts_with(L"/v1.0/"));
}

[[nodiscard]] HRESULT ValidateGraphApiUrl(std::wstring_view url, ValidatedGraphApiUrl& validatedOut) noexcept
{
    SecureClear(validatedOut.value);
#if defined(ENABLE_TESTS)
    if (IsDebugGraphOverrideUrl(url))
    {
        validatedOut.value.assign(url);
        return S_OK;
    }
#endif
    ParsedHttpUrl parsed{};
    const HRESULT hr = CrackUrl(url, parsed);
    if (FAILED(hr))
    {
        return hr;
    }
    if (parsed.scheme != INTERNET_SCHEME_HTTPS || parsed.port != INTERNET_DEFAULT_HTTPS_PORT || parsed.hasUserInfo || parsed.hasFragment ||
        ! OrdinalString::EqualsNoCase(parsed.host, L"graph.microsoft.com") || ! IsGraphV1Path(parsed.pathAndQuery))
    {
        return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    }
    validatedOut.value.assign(url);
    return S_OK;
}

[[nodiscard]] HRESULT ValidatePreauthenticatedUploadUrl(std::wstring_view url,
                                                        FileSystemMicrosoftDriveMode mode,
                                                        ValidatedPreauthenticatedUploadUrl& validatedOut) noexcept
{
    SecureClear(validatedOut.value);
#if defined(ENABLE_TESTS)
    if (IsDebugGraphOverrideUrl(url))
    {
        validatedOut.value.assign(url);
        return S_OK;
    }
#endif
    ParsedHttpUrl parsed{};
    const HRESULT hr = CrackUrl(url, parsed);
    if (FAILED(hr))
    {
        return hr;
    }
    // Personal Graph upload sessions can use the exact Microsoft consumer content host.
    const bool personalContent =
        mode == FileSystemMicrosoftDriveMode::OneDrivePersonal && OrdinalString::EqualsNoCase(parsed.host, kOneDrivePersonalContentHost);
    if (parsed.scheme != INTERNET_SCHEME_HTTPS || parsed.port != INTERNET_DEFAULT_HTTPS_PORT || parsed.hasUserInfo || parsed.hasFragment ||
        (! personalContent && ! IsApprovedPreauthenticatedUploadHost(parsed.host)))
    {
        return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    }
    validatedOut.value.assign(url);
    return S_OK;
}

[[nodiscard]] std::wstring DescribeHttpRequestTarget(std::wstring_view url) noexcept
{
    ParsedHttpUrl parsed{};
    if (FAILED(CrackUrl(url, parsed)))
    {
        return L"invalid";
    }

    const bool https = parsed.scheme == INTERNET_SCHEME_HTTPS;
    if (https && OrdinalString::EqualsNoCase(parsed.host, L"graph.microsoft.com") && IsGraphV1Path(parsed.pathAndQuery))
    {
        return L"https/graph-api";
    }
    if (https && OrdinalString::EqualsNoCase(parsed.host, kAuthHost))
    {
        return L"https/oauth-authority";
    }
    if (https && (IsApprovedPreauthenticatedUploadHost(parsed.host) || OrdinalString::EqualsNoCase(parsed.host, kOneDrivePersonalContentHost)))
    {
        return L"https/preauthenticated-upload";
    }
    return https ? L"https/external" : L"plaintext-or-unknown/external";
}

void EmitSanitizedHttpDiagnostic(std::wstring diagnostic) noexcept
{
#if defined(ENABLE_TESTS)
    DebugHttpDiagnosticHook hook = nullptr;
    void* cookie                 = nullptr;
    {
        std::lock_guard lock(g_debugMicrosoftDriveHttpHookMutex);
        hook   = g_debugMicrosoftDriveHttpDiagnosticHook;
        cookie = g_debugMicrosoftDriveHttpDiagnosticHookCookie;
    }
    if (hook)
    {
        hook(cookie, diagnostic);
    }
#endif
    Debug::Warning(L"{}", diagnostic);
}

void LogHttpTransportFailure(
    std::wstring_view stage, std::wstring_view method, std::wstring_view url, HRESULT hr, size_t byteCount, size_t headerCount, bool bearerPresent) noexcept
{
    EmitSanitizedHttpDiagnostic(std::format(L"Microsoft Drive: HTTP request failed. stage='{}' method='{}' target='{}' hr=0x{:08X} bytes={} "
                                            L"headerCount={} bearerPresent={}.",
                                            stage,
                                            method,
                                            DescribeHttpRequestTarget(url),
                                            static_cast<unsigned long>(hr),
                                            byteCount,
                                            headerCount,
                                            bearerPresent));
}

void LogHttpResponseFailure(std::wstring_view method, std::wstring_view url, DWORD status, std::wstring_view requestId, size_t responseBytes) noexcept
{
    Debug::Warning(L"Microsoft Drive: HTTP response failed. method='{}' target='{}' status={} requestId='{}' bytes={}.",
                   method,
                   DescribeHttpRequestTarget(url),
                   status,
                   requestId.empty() ? std::wstring_view(L"<none>") : requestId,
                   responseBytes);
}

[[nodiscard]] HRESULT SendHttpRequest(const FileSystemMicrosoftDrive::Settings& settings,
                                      std::wstring_view method,
                                      std::wstring_view url,
                                      const char* bearerToken,
                                      std::span<const HttpHeader> headers,
                                      const std::byte* bodyBytes,
                                      size_t bodySizeBytes,
                                      HANDLE bodyFile,
                                      bool allowRetry,
                                      bool disableRedirects,
                                      HttpResponse& responseOut,
                                      size_t maximumResponseBytes = kMaximumHttpResponseBytes) noexcept
{
    responseOut              = {};
    const bool bearerPresent = bearerToken && bearerToken[0] != '\0';

    const HINTERNET session = GetSharedWinHttpSession();
    if (! session)
    {
        return HRESULT_FROM_WIN32(ERROR_WINHTTP_INTERNAL_ERROR);
    }

    for (int attempt = 0; attempt < 4; ++attempt)
    {
        if (const HRESULT control = GraphOperationControlVerdict(); FAILED(control))
        {
            return control;
        }
#if defined(ENABLE_TESTS)
        {
            HRESULT debugHr = S_OK;
            if (TryHandleDebugHttpRequest(method, url, headers, bodyBytes, bodySizeBytes, allowRetry, responseOut, debugHr))
            {
                if (FAILED(debugHr))
                {
                    LogHttpTransportFailure(L"debug-transport", method, url, debugHr, bodySizeBytes, headers.size(), bearerPresent);
                    return debugHr;
                }
                if (ShouldRetryGraphHttpResponse(allowRetry, responseOut.statusCode, attempt))
                {
                    LogAndSleepBeforeGraphRetry(method, url, responseOut.statusCode, responseOut.retryAfter, attempt);
                    continue;
                }
                if (responseOut.body.size() > maximumResponseBytes)
                {
                    responseOut.body.clear();
                    return HRESULT_FROM_WIN32(ERROR_FILE_TOO_LARGE);
                }
                return S_OK;
            }
        }
#endif

        ParsedHttpUrl parsed{};
        HRESULT hr = CrackUrl(url, parsed);
        if (FAILED(hr))
        {
            LogHttpTransportFailure(L"CrackUrl", method, url, hr, bodySizeBytes, headers.size(), bearerPresent);
            return hr;
        }

        wil::unique_winhttp_hinternet connection(WinHttpConnect(session, parsed.host.c_str(), parsed.port, 0));
        if (! connection)
        {
            const DWORD lastError = GetLastError();
            LogHttpTransportFailure(L"WinHttpConnect", method, url, HRESULT_FROM_WIN32(lastError), bodySizeBytes, headers.size(), bearerPresent);
            return GraphTransportFailure(lastError);
        }

        const DWORD requestFlags = (parsed.scheme == INTERNET_SCHEME_HTTPS) ? WINHTTP_FLAG_SECURE : 0;
        wil::unique_winhttp_hinternet request(WinHttpOpenRequest(connection.get(),
                                                                 std::wstring(method).c_str(),
                                                                 parsed.pathAndQuery.c_str(),
                                                                 nullptr,
                                                                 WINHTTP_NO_REFERER,
                                                                 WINHTTP_DEFAULT_ACCEPT_TYPES,
                                                                 requestFlags));
        if (! request)
        {
            const DWORD lastError = GetLastError();
            LogHttpTransportFailure(L"WinHttpOpenRequest", method, url, HRESULT_FROM_WIN32(lastError), bodySizeBytes, headers.size(), bearerPresent);
            return GraphTransportFailure(lastError);
        }

        if (disableRedirects)
        {
            DWORD disabledFeatures = WINHTTP_DISABLE_REDIRECTS;
            if (WinHttpSetOption(request.get(), WINHTTP_OPTION_DISABLE_FEATURE, &disabledFeatures, sizeof(disabledFeatures)) == 0)
            {
                const DWORD lastError = GetLastError();
                LogHttpTransportFailure(
                    L"WinHttpSetOption(disable-redirects)", method, url, HRESULT_FROM_WIN32(lastError), bodySizeBytes, headers.size(), bearerPresent);
                return GraphTransportFailure(lastError);
            }
        }

        const int timeoutMs = static_cast<int>(std::min<uint32_t>(settings.requestTimeoutMs, static_cast<uint32_t>((std::numeric_limits<int>::max)())));
        const int connectMs = static_cast<int>(std::min<uint32_t>(settings.connectTimeoutMs, static_cast<uint32_t>((std::numeric_limits<int>::max)())));
        static_cast<void>(WinHttpSetTimeouts(request.get(), connectMs, connectMs, timeoutMs, timeoutMs));

        if (bodySizeBytes > static_cast<size_t>((std::numeric_limits<DWORD>::max)()))
        {
            return HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW);
        }

        std::wstring headerBlock;
        for (const HttpHeader& header : headers)
        {
            headerBlock.append(header.name);
            headerBlock.append(L": ");
            headerBlock.append(header.value);
            headerBlock.append(L"\r\n");
        }

        std::wstring authorizationHeader;
        auto clearAuthorizationHeader = wil::scope_exit([&] { SecureClear(authorizationHeader); });
        if (bearerPresent)
        {
            authorizationHeader = L"Authorization: Bearer ";
            authorizationHeader.append(Utf16FromUtf8(bearerToken));
            if (WinHttpAddRequestHeaders(request.get(),
                                         authorizationHeader.c_str(),
                                         static_cast<DWORD>(authorizationHeader.size()),
                                         WINHTTP_ADDREQ_FLAG_ADD | WINHTTP_ADDREQ_FLAG_REPLACE) == 0)
            {
                const DWORD lastError = GetLastError();
                LogHttpTransportFailure(L"WinHttpAddRequestHeaders", method, url, HRESULT_FROM_WIN32(lastError), bodySizeBytes, headers.size(), bearerPresent);
                return GraphTransportFailure(lastError);
            }
        }

        const DWORD totalBytes = static_cast<DWORD>(bodySizeBytes);
        void* optionalBody     = WINHTTP_NO_REQUEST_DATA;
        DWORD optionalLength   = 0;
        if (bodyBytes && totalBytes != 0)
        {
            optionalBody   = const_cast<std::byte*>(bodyBytes);
            optionalLength = totalBytes;
        }

        if (WinHttpSendRequest(request.get(),
                               headerBlock.empty() ? WINHTTP_NO_ADDITIONAL_HEADERS : headerBlock.c_str(),
                               headerBlock.empty() ? 0u : static_cast<DWORD>(headerBlock.size()),
                               optionalBody,
                               optionalLength,
                               totalBytes,
                               0) == 0)
        {
            const DWORD lastError = GetLastError();
            LogHttpTransportFailure(L"WinHttpSendRequest", method, url, HRESULT_FROM_WIN32(lastError), bodySizeBytes, headers.size(), bearerPresent);
            return GraphTransportFailure(lastError);
        }

        if (bodyFile && bodySizeBytes != 0)
        {
            hr = ResetFilePointerToStart(bodyFile);
            if (FAILED(hr))
            {
                return hr;
            }

            std::array<std::byte, 64 * 1024> chunk{};
            uint64_t remaining = bodySizeBytes;
            while (remaining > 0)
            {
                if (const HRESULT control = GraphOperationControlVerdict(); FAILED(control))
                {
                    return control;
                }
                const DWORD chunkSize = static_cast<DWORD>(std::min<uint64_t>(remaining, chunk.size()));
                DWORD read            = 0;
                if (ReadFile(bodyFile, chunk.data(), chunkSize, &read, nullptr) == 0)
                {
                    const DWORD lastError = GetLastError();
                    LogHttpTransportFailure(L"ReadFile(request-body)", method, url, HRESULT_FROM_WIN32(lastError), read, headers.size(), bearerPresent);
                    return GraphTransportFailure(lastError);
                }

                if (read == 0)
                {
                    return HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
                }

                DWORD written = 0;
                if (WinHttpWriteData(request.get(), chunk.data(), read, &written) == 0)
                {
                    const DWORD lastError = GetLastError();
                    LogHttpTransportFailure(L"WinHttpWriteData", method, url, HRESULT_FROM_WIN32(lastError), read, headers.size(), bearerPresent);
                    return GraphTransportFailure(lastError);
                }

                if (written != read)
                {
                    return HRESULT_FROM_WIN32(ERROR_WRITE_FAULT);
                }

                remaining -= static_cast<uint64_t>(read);
            }
        }

        if (WinHttpReceiveResponse(request.get(), nullptr) == 0)
        {
            const DWORD lastError = GetLastError();
            LogHttpTransportFailure(L"WinHttpReceiveResponse", method, url, HRESULT_FROM_WIN32(lastError), bodySizeBytes, headers.size(), bearerPresent);
            return GraphTransportFailure(lastError);
        }

        DWORD statusCode = 0;
        DWORD statusSize = sizeof(statusCode);
        if (WinHttpQueryHeaders(request.get(),
                                WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
                                WINHTTP_HEADER_NAME_BY_INDEX,
                                &statusCode,
                                &statusSize,
                                WINHTTP_NO_HEADER_INDEX) == 0)
        {
            const DWORD lastError = GetLastError();
            LogHttpTransportFailure(L"WinHttpQueryHeaders(status)", method, url, HRESULT_FROM_WIN32(lastError), 0u, headers.size(), bearerPresent);
            return GraphTransportFailure(lastError);
        }

        responseOut.statusCode    = statusCode;
        responseOut.retryAfter    = QueryStringHeader(request.get(), WINHTTP_QUERY_RETRY_AFTER);
        responseOut.requestId     = QueryStringHeader(request.get(), WINHTTP_QUERY_CUSTOM, L"request-id");
        responseOut.location      = QueryStringHeader(request.get(), WINHTTP_QUERY_LOCATION);
        responseOut.contentType   = QueryStringHeader(request.get(), WINHTTP_QUERY_CONTENT_TYPE);
        responseOut.contentRange  = QueryStringHeader(request.get(), WINHTTP_QUERY_CUSTOM, L"Content-Range");
        responseOut.contentLength = QueryStringHeader(request.get(), WINHTTP_QUERY_CONTENT_LENGTH);
        responseOut.body.clear();

        while (true)
        {
            if (const HRESULT control = GraphOperationControlVerdict(); FAILED(control))
            {
                return control;
            }
            DWORD available = 0;
            if (WinHttpQueryDataAvailable(request.get(), &available) == 0)
            {
                const DWORD lastError = GetLastError();
                LogHttpTransportFailure(
                    L"WinHttpQueryDataAvailable", method, url, HRESULT_FROM_WIN32(lastError), responseOut.body.size(), headers.size(), bearerPresent);
                return GraphTransportFailure(lastError);
            }

            if (available == 0)
            {
                break;
            }

            const size_t start = responseOut.body.size();
            if (static_cast<size_t>(available) > maximumResponseBytes - std::min(maximumResponseBytes, start))
            {
                responseOut.body.clear();
                return HRESULT_FROM_WIN32(ERROR_FILE_TOO_LARGE);
            }
            responseOut.body.resize(start + available);
            DWORD read = 0;
            if (WinHttpReadData(request.get(), responseOut.body.data() + start, available, &read) == 0)
            {
                const DWORD lastError = GetLastError();
                LogHttpTransportFailure(L"WinHttpReadData", method, url, HRESULT_FROM_WIN32(lastError), available, headers.size(), bearerPresent);
                return GraphTransportFailure(lastError);
            }
            responseOut.body.resize(start + read);
        }

        if (ShouldRetryGraphHttpResponse(allowRetry, statusCode, attempt))
        {
            LogAndSleepBeforeGraphRetry(method, url, statusCode, responseOut.retryAfter, attempt);
            continue;
        }

        return S_OK;
    }

    return E_FAIL;
}

[[nodiscard]] HRESULT SendAuthenticatedGraphHttpRequest(const FileSystemMicrosoftDrive::Settings& settings,
                                                        std::wstring_view method,
                                                        std::wstring_view rawUrl,
                                                        const char* bearerToken,
                                                        std::span<const HttpHeader> headers,
                                                        const std::byte* bodyBytes,
                                                        size_t bodySizeBytes,
                                                        HANDLE bodyFile,
                                                        bool allowRetry,
                                                        HttpResponse& responseOut) noexcept
{
    ValidatedGraphApiUrl graphUrl{};
    const HRESULT hr = ValidateGraphApiUrl(rawUrl, graphUrl);
    if (FAILED(hr))
    {
        LogHttpTransportFailure(L"ValidateGraphApiUrl", method, rawUrl, hr, bodySizeBytes, headers.size(), bearerToken && bearerToken[0] != '\0');
        return hr;
    }
    return SendHttpRequest(settings, method, graphUrl.value, bearerToken, headers, bodyBytes, bodySizeBytes, bodyFile, allowRetry, true, responseOut);
}

[[nodiscard]] HRESULT SendPreauthenticatedUploadRequest(const FileSystemMicrosoftDrive::Settings& settings,
                                                        std::wstring_view method,
                                                        const ValidatedPreauthenticatedUploadUrl& uploadUrl,
                                                        std::span<const HttpHeader> headers,
                                                        const std::byte* bodyBytes,
                                                        size_t bodySizeBytes,
                                                        bool allowRetry,
                                                        HttpResponse& responseOut) noexcept
{
    if (uploadUrl.empty())
    {
        return E_INVALIDARG;
    }
    return SendHttpRequest(settings, method, uploadUrl.value, nullptr, headers, bodyBytes, bodySizeBytes, nullptr, allowRetry, true, responseOut);
}

[[nodiscard]] HRESULT HresultFromGraphError(DWORD statusCode, std::string_view bodyUtf8) noexcept
{
    std::wstring code;
    if (! bodyUtf8.empty())
    {
        yyjson_doc* doc = yyjson_read(bodyUtf8.data(), bodyUtf8.size(), YYJSON_READ_ALLOW_BOM);
        if (doc)
        {
            Common::Json::UniqueDocument docOwner{doc};
            yyjson_val* root = yyjson_doc_get_root(doc);
            if (root && yyjson_is_obj(root))
            {
                if (yyjson_val* error = yyjson_obj_get(root, "error"); error && yyjson_is_obj(error))
                {
                    code = TryGetJsonString(error, "code").value_or(L"");
                }
            }
        }
    }

    if (statusCode == 400u)
    {
        if (OrdinalString::EqualsNoCase(code, L"nameAlreadyExists"))
        {
            return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
        }
        return E_INVALIDARG;
    }
    if (statusCode == 401u)
    {
        return HRESULT_FROM_WIN32(ERROR_LOGON_FAILURE);
    }
    if (statusCode == 403u)
    {
        return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
    }
    if (statusCode == 404u)
    {
        return HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND);
    }
    if (statusCode == 409u)
    {
        return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
    }
    if (statusCode == 412u)
    {
        return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
    }
    if (statusCode == 429u)
    {
        return MAKE_HRESULT(SEVERITY_ERROR, FACILITY_HTTP, 429);
    }
    if (statusCode == 503u || statusCode == 504u)
    {
        return HRESULT_FROM_WIN32(ERROR_TIMEOUT);
    }
    if (statusCode == 507u || OrdinalString::EqualsNoCase(code, L"quotaLimitReached"))
    {
        return HRESULT_FROM_WIN32(ERROR_DISK_FULL);
    }

    return E_FAIL;
}

[[nodiscard]] std::wstring BuildTokenEndpoint(std::wstring_view authority) noexcept
{
    return std::format(L"https://{}/{}/oauth2/v2.0/token", kAuthHost, PercentEncodeUtf8(authority));
}

[[nodiscard]] std::wstring BuildAuthorizeUrl(std::wstring_view clientId,
                                             std::wstring_view authority,
                                             std::wstring_view redirectUri,
                                             std::wstring_view scopeText,
                                             std::wstring_view verifierChallenge,
                                             std::wstring_view state,
                                             std::wstring_view loginHint) noexcept
{
    std::wstring url = std::format(
        L"https://{}/{}/oauth2/v2.0/"
        L"authorize?client_id={}&response_type=code&redirect_uri={}&response_mode=query&scope={}&state={}&code_challenge={}&code_challenge_method=S256",
        kAuthHost,
        PercentEncodeUtf8(authority),
        PercentEncodeUtf8(clientId),
        PercentEncodeUtf8(redirectUri),
        PercentEncodeUtf8(scopeText),
        PercentEncodeUtf8(state),
        PercentEncodeUtf8(verifierChallenge));
    if (! loginHint.empty())
    {
        url.append(L"&login_hint=");
        url.append(PercentEncodeUtf8(loginHint));
    }

    return url;
}

[[nodiscard]] HRESULT ParseTokenResponse(std::string_view bodyUtf8, TokenResponse& tokenOut) noexcept
{
    tokenOut = {};

    yyjson_doc* doc = yyjson_read(bodyUtf8.data(), bodyUtf8.size(), YYJSON_READ_ALLOW_BOM);
    if (! doc)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    Common::Json::UniqueDocument docOwner{doc};

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    if (yyjson_val* error = yyjson_obj_get(root, "error"); error && yyjson_is_str(error))
    {
        tokenOut.error            = TryGetJsonString(root, "error").value_or(L"");
        tokenOut.errorDescription = TryGetJsonString(root, "error_description").value_or(L"");
        return S_OK;
    }

    const auto accessToken = TryGetJsonString(root, "access_token");
    if (! accessToken.has_value())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    tokenOut.accessToken = Utf8FromUtf16(*accessToken);
    if (tokenOut.accessToken.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NO_UNICODE_TRANSLATION);
    }

    tokenOut.refreshToken     = TryGetJsonString(root, "refresh_token").value_or(L"");
    tokenOut.expiresInSeconds = TryGetJsonUInt(root, "expires_in").value_or(0);
    return S_OK;
}

[[nodiscard]] HRESULT ExchangeTokenRequest(const FileSystemMicrosoftDrive::Settings& settings,
                                           std::wstring_view authority,
                                           std::wstring_view formBody,
                                           TokenResponse& tokenOut) noexcept
{
    const std::string formUtf8 = Utf8FromUtf16(formBody);
    if (formUtf8.empty() && ! formBody.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NO_UNICODE_TRANSLATION);
    }

    const std::wstring url                  = BuildTokenEndpoint(authority);
    const std::array<HttpHeader, 2> headers = {
        HttpHeader{L"Content-Type", L"application/x-www-form-urlencoded"},
        HttpHeader{L"Accept", L"application/json"},
    };

    HttpResponse response{};
    const HRESULT hr = SendHttpRequest(
        settings, L"POST", url, nullptr, headers, reinterpret_cast<const std::byte*>(formUtf8.data()), formUtf8.size(), nullptr, true, false, response);
    if (FAILED(hr))
    {
        return hr;
    }

    const HRESULT parseHr = ParseTokenResponse(response.body, tokenOut);
    if (FAILED(parseHr))
    {
        return parseHr;
    }

    if (response.statusCode < 200u || response.statusCode >= 300u || ! tokenOut.error.empty())
    {
        const std::wstring_view oauthError = tokenOut.error.empty() ? std::wstring_view(L"<none>") : std::wstring_view(tokenOut.error);
        const std::wstring_view oauthErrorDescription =
            tokenOut.errorDescription.empty() ? std::wstring_view(L"<none>") : std::wstring_view(tokenOut.errorDescription);
        Debug::Warning(L"Microsoft Drive OAuth token request failed. authority='{}' status={} oauthError='{}' oauthErrorDescription='{}'",
                       authority,
                       response.statusCode,
                       oauthError,
                       oauthErrorDescription);
        return HRESULT_FROM_WIN32(OrdinalString::EqualsNoCase(tokenOut.error, L"invalid_grant") ? ERROR_LOGON_FAILURE : ERROR_ACCESS_DENIED);
    }

    return S_OK;
}

[[nodiscard]] HRESULT RefreshAccessToken(const FileSystemMicrosoftDrive::Settings& settings,
                                         std::wstring_view clientId,
                                         std::wstring_view authority,
                                         std::wstring_view scopeText,
                                         std::wstring_view refreshToken,
                                         TokenResponse& tokenOut) noexcept
{
    const std::wstring formBody = std::format(L"client_id={}&scope={}&refresh_token={}&grant_type=refresh_token",
                                              PercentEncodeUtf8(clientId),
                                              PercentEncodeUtf8(scopeText),
                                              PercentEncodeUtf8(refreshToken));
    return ExchangeTokenRequest(settings, authority, formBody, tokenOut);
}

[[nodiscard]] HRESULT ExchangeAuthorizationCode(const FileSystemMicrosoftDrive::Settings& settings,
                                                std::wstring_view clientId,
                                                std::wstring_view authority,
                                                std::wstring_view scopeText,
                                                std::wstring_view redirectUri,
                                                std::wstring_view authorizationCode,
                                                std::wstring_view codeVerifier,
                                                TokenResponse& tokenOut) noexcept
{
    const std::wstring formBody = std::format(L"client_id={}&scope={}&code={}&redirect_uri={}&grant_type=authorization_code&code_verifier={}",
                                              PercentEncodeUtf8(clientId),
                                              PercentEncodeUtf8(scopeText),
                                              PercentEncodeUtf8(authorizationCode),
                                              PercentEncodeUtf8(redirectUri),
                                              PercentEncodeUtf8(codeVerifier));
    return ExchangeTokenRequest(settings, authority, formBody, tokenOut);
}

[[nodiscard]] HRESULT LaunchInteractiveAuth(const FileSystemMicrosoftDrive::Settings& settings,
                                            std::wstring_view clientId,
                                            std::wstring_view authority,
                                            std::wstring_view scopeText,
                                            std::wstring_view loginHint,
                                            TokenResponse& tokenOut) noexcept
{
    std::wstring verifier;
    std::wstring challenge;
    std::wstring state;
    HRESULT hr = BuildPkceValues(verifier, challenge, state);
    if (FAILED(hr))
    {
        return hr;
    }
    auto clearSecrets = wil::scope_exit([&]
    {
        SecureClear(verifier);
        SecureClear(state);
    });

    AuthRedirectControl redirectControl;
    std::wstring redirectUri;
    AuthCodeResult authResult{};
    HRESULT redirectWaitHr = S_OK;
    bool shellLaunchFailed = false;
    std::thread listenerThread([&]() noexcept
    {
        const HRESULT localHr = WaitForAuthRedirect(kLoopbackPath, state, redirectControl, authResult);
        if (FAILED(localHr))
        {
            redirectWaitHr = localHr;
            if (authResult.error.empty())
            {
                authResult.error = L"redirect_wait_failed";
            }
        }
    });

    {
        std::unique_lock lock(redirectControl.mutex);
        redirectControl.cv.wait(lock, [&]() noexcept { return redirectControl.ready || redirectControl.failed; });
        redirectUri = redirectControl.redirectUri;
    }

    if (! redirectUri.empty())
    {
        Debug::Info(L"Microsoft Drive: launching interactive auth. clientId='{}' authority='{}' redirectUri='{}' scope='{}' loginHintPresent={}",
                    clientId,
                    authority,
                    redirectUri,
                    scopeText,
                    loginHint.empty() ? L"false" : L"true");
        const std::wstring authorizeUrl = BuildAuthorizeUrl(clientId, authority, redirectUri, scopeText, challenge, state, loginHint);
        HINSTANCE shellResult           = ShellExecuteW(nullptr, L"open", authorizeUrl.c_str(), nullptr, nullptr, SW_SHOWNORMAL);
        if (reinterpret_cast<INT_PTR>(shellResult) <= 32)
        {
            Debug::Warning(L"Microsoft Drive: failed to open browser for interactive auth. shellResult={} clientId='{}' authority='{}' redirectUri='{}'",
                           static_cast<long long>(reinterpret_cast<INT_PTR>(shellResult)),
                           clientId,
                           authority,
                           redirectUri);
            shellLaunchFailed = true;
            redirectControl.cancelled.store(true, std::memory_order_release);
        }
    }

    if (listenerThread.joinable())
    {
        listenerThread.join();
    }

    if (shellLaunchFailed)
    {
        authResult.error = L"shell_execute_failed";
    }

    if (! authResult.error.empty())
    {
        const std::wstring_view authErrorDescription =
            authResult.errorDescription.empty() ? std::wstring_view(L"<none>") : std::wstring_view(authResult.errorDescription);
        Debug::Warning(L"Microsoft Drive: interactive auth failed. clientId='{}' authority='{}' redirectUri='{}' scope='{}' authError='{}' "
                       L"authErrorDescription='{}' listenerHr=0x{:08X}",
                       clientId,
                       authority,
                       redirectUri,
                       scopeText,
                       authResult.error,
                       authErrorDescription,
                       static_cast<unsigned long>(redirectWaitHr));
        return HRESULT_FROM_WIN32(OrdinalString::EqualsNoCase(authResult.error, L"access_denied") ? ERROR_CANCELLED : ERROR_LOGON_FAILURE);
    }

    if (redirectUri.empty() || authResult.code.empty() || ! OrdinalString::EqualsNoCase(authResult.state, state))
    {
        return HRESULT_FROM_WIN32(ERROR_LOGON_FAILURE);
    }

    const HRESULT exchangeHr = ExchangeAuthorizationCode(settings, clientId, authority, scopeText, redirectUri, authResult.code, verifier, tokenOut);
    if (FAILED(exchangeHr))
    {
        Debug::Warning(L"Microsoft Drive: authorization-code exchange failed. clientId='{}' authority='{}' redirectUri='{}' scope='{}' hr=0x{:08X}",
                       clientId,
                       authority,
                       redirectUri,
                       scopeText,
                       static_cast<unsigned long>(exchangeHr));
    }

    return exchangeHr;
}

[[nodiscard]] HRESULT ResolveConnectionProfile(IHostConnections* hostConnections,
                                               FileSystemMicrosoftDriveMode mode,
                                               std::wstring_view connectionName,
                                               ConnectionProfileInfo& profileOut) noexcept
{
    profileOut = {};

    if (! hostConnections)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    wil::unique_cotaskmem_ptr<char> json;
    {
        char* rawJson    = nullptr;
        const HRESULT hr = hostConnections->GetConnectionJsonUtf8(std::wstring(connectionName).c_str(), &rawJson);
        if (FAILED(hr))
        {
            return hr;
        }

        json.reset(rawJson);
    }

    if (! json || json.get()[0] == '\0')
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    yyjson_doc* doc = yyjson_read(json.get(), strlen(json.get()), YYJSON_READ_ALLOW_BOM);
    if (! doc)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    Common::Json::UniqueDocument docOwner{doc};

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    profileOut.id           = TryGetJsonString(root, "id").value_or(L"");
    profileOut.name         = TryGetJsonString(root, "name").value_or(std::wstring(connectionName));
    profileOut.pluginId     = TryGetJsonString(root, "pluginId").value_or(L"");
    profileOut.host         = TryGetJsonString(root, "host").value_or(L"");
    profileOut.initialPath  = TryGetJsonString(root, "initialPath").value_or(L"/");
    profileOut.userName     = TryGetJsonString(root, "userName").value_or(L"");
    profileOut.authMode     = TryGetJsonString(root, "authMode").value_or(L"password");
    profileOut.savePassword = TryGetJsonBool(root, "savePassword").value_or(false);

    const wchar_t* expectedPluginId = nullptr;
    switch (mode)
    {
        case FileSystemMicrosoftDriveMode::OneDrivePersonal: expectedPluginId = L"builtin/file-system-onedrive-personal"; break;
        case FileSystemMicrosoftDriveMode::OneDriveBusiness: expectedPluginId = L"builtin/file-system-onedrive-business"; break;
        case FileSystemMicrosoftDriveMode::SharePoint: expectedPluginId = L"builtin/file-system-sharepoint"; break;
    }

    if (! expectedPluginId || ! OrdinalString::EqualsNoCase(profileOut.pluginId, expectedPluginId))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_NAME);
    }

    if (! OrdinalString::EqualsNoCase(profileOut.authMode, L"oauth2Pkce"))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    if (yyjson_val* extra = yyjson_obj_get(root, "extra"); extra && yyjson_is_obj(extra))
    {
        profileOut.authorityOverride = TryGetJsonString(extra, "tenantAuthority").value_or(L"");
        profileOut.driveId           = TryGetJsonString(extra, "driveId").value_or(L"");
    }

    profileOut.initialPath = NormalizePluginPath(profileOut.initialPath.empty() ? std::wstring_view(L"/") : std::wstring_view(profileOut.initialPath));
    return S_OK;
}

[[nodiscard]] HRESULT ResolveConnectionFromPluginPath(FileSystemMicrosoftDriveMode mode,
                                                      IHostConnections* hostConnections,
                                                      std::wstring_view rawPath,
                                                      ConnectionProfileInfo& profileOut,
                                                      std::wstring& connectionNameOut,
                                                      std::wstring& drivePathOut) noexcept
{
    connectionNameOut.clear();
    drivePathOut.clear();

    const std::wstring canonicalPath = CanonicalizeInputPath(rawPath);
    if (canonicalPath == L"/" || canonicalPath.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_CONNECTED);
    }

    constexpr std::wstring_view kConnPrefix = L"/@conn:";
    if (! OrdinalString::StartsWithNoCase(canonicalPath, kConnPrefix))
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_CONNECTED);
    }

    const std::wstring_view rest = std::wstring_view(canonicalPath).substr(kConnPrefix.size());
    const size_t nextSlash       = rest.find(L'/');
    const std::wstring_view name = nextSlash == std::wstring_view::npos ? rest : rest.substr(0, nextSlash);
    if (name.empty())
    {
        return E_INVALIDARG;
    }

    connectionNameOut.assign(name);
    HRESULT hr = ResolveConnectionProfile(hostConnections, mode, connectionNameOut, profileOut);
    if (FAILED(hr))
    {
        return hr;
    }

    if (nextSlash == std::wstring_view::npos)
    {
        drivePathOut = profileOut.initialPath;
    }
    else
    {
        drivePathOut = NormalizePluginPath(rest.substr(nextSlash));
    }

    if (drivePathOut.empty())
    {
        drivePathOut = L"/";
    }

    return S_OK;
}

[[nodiscard]] std::wstring DetermineAuthority(const ConnectionProfileInfo& profile, FileSystemMicrosoftDriveMode mode) noexcept
{
    if (! profile.authorityOverride.empty())
    {
        return profile.authorityOverride;
    }

    switch (mode)
    {
        case FileSystemMicrosoftDriveMode::OneDrivePersonal: return L"consumers";
        case FileSystemMicrosoftDriveMode::OneDriveBusiness: return L"organizations";
        case FileSystemMicrosoftDriveMode::SharePoint: return L"organizations";
        default: return L"organizations";
    }
}

[[nodiscard]] std::wstring DetermineScope(FileSystemMicrosoftDriveMode mode) noexcept
{
    switch (mode)
    {
        case FileSystemMicrosoftDriveMode::OneDrivePersonal: return std::wstring(kScopeOneDrivePersonal);
        case FileSystemMicrosoftDriveMode::OneDriveBusiness: return std::wstring(kScopeOneDriveBusiness);
        case FileSystemMicrosoftDriveMode::SharePoint: return std::wstring(kScopeSharePoint);
        default: return std::wstring(kScopeOneDriveBusiness);
    }
}

[[nodiscard]] HRESULT ParseSharePointHost(std::wstring_view rawHost, std::wstring& hostNameOut, std::wstring& sitePathOut) noexcept
{
    hostNameOut.clear();
    sitePathOut.clear();

    std::wstring host(rawHost);
    if (host.empty())
    {
        return E_INVALIDARG;
    }

    for (wchar_t& ch : host)
    {
        if (ch == L'\\')
        {
            ch = L'/';
        }
    }

    constexpr std::wstring_view kHttps = L"https://";
    constexpr std::wstring_view kHttp  = L"http://";
    if (OrdinalString::StartsWithNoCase(host, kHttps))
    {
        host.erase(0, kHttps.size());
    }
    else if (OrdinalString::StartsWithNoCase(host, kHttp))
    {
        host.erase(0, kHttp.size());
    }

    const size_t slash = host.find(L'/');
    if (slash == std::wstring::npos)
    {
        hostNameOut = host;
    }
    else
    {
        hostNameOut = host.substr(0, slash);
        sitePathOut = NormalizePluginPath(host.substr(slash));
        if (sitePathOut == L"/")
        {
            sitePathOut.clear();
        }
    }

    return hostNameOut.empty() ? E_INVALIDARG : S_OK;
}

[[nodiscard]] bool UsesMeDriveEndpoints(const DriveContext& context) noexcept
{
    return OrdinalString::EqualsNoCase(context.profile.pluginId, L"builtin/file-system-onedrive-personal") ||
           OrdinalString::EqualsNoCase(context.profile.pluginId, L"builtin/file-system-onedrive-business");
}

[[nodiscard]] std::wstring BuildGraphDriveBaseUrl(const DriveContext& context) noexcept
{
    if (UsesMeDriveEndpoints(context))
    {
        return std::format(L"{}/me/drive", GraphBaseUrl());
    }

    return std::format(L"{}/drives/{}", GraphBaseUrl(), PercentEncodeUtf8(context.driveId));
}

[[nodiscard]] std::wstring BuildGraphItemMetadataUrl(const DriveContext& context, std::wstring_view drivePath, bool includeDownloadUrl) noexcept
{
    const std::wstring trimmedPath  = TrimTrailingSlashPreserveRoot(NormalizePluginPath(drivePath));
    const std::wstring driveBaseUrl = BuildGraphDriveBaseUrl(context);

    if (includeDownloadUrl)
    {
        if (trimmedPath == L"/" || trimmedPath.empty())
        {
            return std::format(L"{}/root", driveBaseUrl);
        }

        return std::format(L"{}/root:/{}:", driveBaseUrl, PercentEncodeGraphPath(trimmedPath));
    }

    const std::wstring select = L"$select=id,name,parentReference,eTag,size,createdDateTime,lastModifiedDateTime,file,folder,webUrl";
    if (trimmedPath == L"/" || trimmedPath.empty())
    {
        return std::format(L"{}/root?{}", driveBaseUrl, select);
    }

    return std::format(L"{}/root:/{}:?{}", driveBaseUrl, PercentEncodeGraphPath(trimmedPath), select);
}

[[nodiscard]] std::wstring BuildGraphChildrenUrl(const DriveContext& context, std::wstring_view drivePath, uint32_t pageSize) noexcept
{
    const std::wstring trimmedPath = TrimTrailingSlashPreserveRoot(NormalizePluginPath(drivePath));
    const std::wstring query =
        std::format(L"$top={}&$select=id,name,parentReference,eTag,size,createdDateTime,lastModifiedDateTime,file,folder,webUrl", pageSize);
    const std::wstring driveBaseUrl = BuildGraphDriveBaseUrl(context);

    if (trimmedPath == L"/" || trimmedPath.empty())
    {
        return std::format(L"{}/root/children?{}", driveBaseUrl, query);
    }

    return std::format(L"{}/root:/{}:/children?{}", driveBaseUrl, PercentEncodeGraphPath(trimmedPath), query);
}

[[nodiscard]] std::wstring BuildGraphCreateDirectoryUrl(const DriveContext& context, std::wstring_view parentItemId) noexcept
{
    if (UsesMeDriveEndpoints(context))
    {
        return std::format(L"{}/me/drive/items/{}/children", GraphBaseUrl(), PercentEncodeUtf8(parentItemId));
    }

    return std::format(L"{}/drives/{}/items/{}/children", GraphBaseUrl(), PercentEncodeUtf8(context.driveId), PercentEncodeUtf8(parentItemId));
}

[[nodiscard]] std::wstring BuildGraphItemByIdUrl(const DriveContext& context, std::wstring_view itemId) noexcept
{
    if (UsesMeDriveEndpoints(context))
    {
        return std::format(L"{}/me/drive/items/{}", GraphBaseUrl(), PercentEncodeUtf8(itemId));
    }

    return std::format(L"{}/drives/{}/items/{}", GraphBaseUrl(), PercentEncodeUtf8(context.driveId), PercentEncodeUtf8(itemId));
}

[[nodiscard]] std::wstring BuildGraphUploadContentUrl(const DriveContext& context, std::wstring_view drivePath) noexcept
{
    const std::wstring trimmedPath  = TrimTrailingSlashPreserveRoot(NormalizePluginPath(drivePath));
    const std::wstring driveBaseUrl = BuildGraphDriveBaseUrl(context);
    return std::format(L"{}/root:/{}:/content", driveBaseUrl, PercentEncodeGraphPath(trimmedPath));
}

[[nodiscard]] std::wstring BuildGraphCreateUploadSessionUrl(const DriveContext& context, std::wstring_view drivePath) noexcept
{
    const std::wstring trimmedPath  = TrimTrailingSlashPreserveRoot(NormalizePluginPath(drivePath));
    const std::wstring driveBaseUrl = BuildGraphDriveBaseUrl(context);
    return std::format(L"{}/root:/{}:/createUploadSession", driveBaseUrl, PercentEncodeGraphPath(trimmedPath));
}

[[nodiscard]] HRESULT ParseItemMetadata(std::string_view bodyUtf8, ItemMetadata& itemOut) noexcept
{
    itemOut = {};

    yyjson_doc* doc = yyjson_read(bodyUtf8.data(), bodyUtf8.size(), YYJSON_READ_ALLOW_BOM);
    if (! doc)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    Common::Json::UniqueDocument docOwner{doc};

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    itemOut.id   = TryGetJsonString(root, "id").value_or(L"");
    itemOut.name = TryGetJsonString(root, "name").value_or(L"");
    if (yyjson_val* parentReference = yyjson_obj_get(root, "parentReference"); parentReference && yyjson_is_obj(parentReference))
    {
        itemOut.parentId      = TryGetJsonString(parentReference, "id").value_or(L"");
        itemOut.parentDriveId = TryGetJsonString(parentReference, "driveId").value_or(L"");
    }
    if (yyjson_val* const remote = yyjson_obj_get(root, "remoteItem"); remote && ! yyjson_is_null(remote))
        itemOut.remoteReference = true;
    if (const auto size = TryGetJsonUInt(root, "size"))
    {
        itemOut.sizeBytes = *size;
        itemOut.sizeKnown = true;
    }
    itemOut.creationTime   = ParseIso8601FileTime(TryGetJsonString(root, "createdDateTime").value_or(L""));
    itemOut.lastWriteTime  = ParseIso8601FileTime(TryGetJsonString(root, "lastModifiedDateTime").value_or(L""));
    itemOut.lastAccessTime = itemOut.lastWriteTime;
    itemOut.changeTime     = itemOut.lastWriteTime;
    itemOut.downloadUrl    = TryGetJsonString(root, "@microsoft.graph.downloadUrl").value_or(L"");
    itemOut.eTag           = TryGetJsonString(root, "eTag").value_or(L"");
    if (yyjson_val* file = yyjson_obj_get(root, "file"); file != nullptr && yyjson_is_obj(file))
    {
        if (yyjson_val* hashes = yyjson_obj_get(file, "hashes"); hashes != nullptr && yyjson_is_obj(hashes))
        {
            const auto readHash = [hashes](const char* key, std::string& out)
            {
                if (yyjson_val* value = yyjson_obj_get(hashes, key); value != nullptr && yyjson_is_str(value))
                {
                    out.assign(yyjson_get_str(value), yyjson_get_len(value));
                }
            };
            readHash("sha256Hash", itemOut.sha256HashBase64);
            readHash("sha1Hash", itemOut.sha1HashBase64);
            readHash("quickXorHash", itemOut.quickXorHashBase64);
        }
    }
    itemOut.attributes = yyjson_obj_get(root, "folder") != nullptr ? FILE_ATTRIBUTE_DIRECTORY : FILE_ATTRIBUTE_NORMAL;
    itemOut.isFolder   = (itemOut.attributes & FILE_ATTRIBUTE_DIRECTORY) != 0;
    itemOut.rawJson.assign(bodyUtf8.data(), bodyUtf8.size());
    return itemOut.id.empty() ? HRESULT_FROM_WIN32(ERROR_INVALID_DATA) : S_OK;
}

[[nodiscard]] HRESULT ParseDriveInfo(std::string_view bodyUtf8, std::wstring& driveIdOut, std::wstring& displayNameOut, std::wstring& webUrlOut) noexcept
{
    driveIdOut.clear();
    displayNameOut.clear();
    webUrlOut.clear();

    yyjson_doc* doc = yyjson_read(bodyUtf8.data(), bodyUtf8.size(), YYJSON_READ_ALLOW_BOM);
    if (! doc)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    Common::Json::UniqueDocument docOwner{doc};

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    driveIdOut     = TryGetJsonString(root, "id").value_or(L"");
    displayNameOut = TryGetJsonString(root, "name").value_or(L"");
    webUrlOut      = TryGetJsonString(root, "webUrl").value_or(L"");
    return driveIdOut.empty() ? HRESULT_FROM_WIN32(ERROR_INVALID_DATA) : S_OK;
}

[[nodiscard]] HRESULT ParseSiteId(std::string_view bodyUtf8, std::wstring& siteIdOut, std::wstring& displayNameOut) noexcept
{
    siteIdOut.clear();
    displayNameOut.clear();

    yyjson_doc* doc = yyjson_read(bodyUtf8.data(), bodyUtf8.size(), YYJSON_READ_ALLOW_BOM);
    if (! doc)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    Common::Json::UniqueDocument docOwner{doc};

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    siteIdOut      = TryGetJsonString(root, "id").value_or(L"");
    displayNameOut = TryGetJsonString(root, "displayName").value_or(L"");
    return siteIdOut.empty() ? HRESULT_FROM_WIN32(ERROR_INVALID_DATA) : S_OK;
}

[[nodiscard]] HRESULT ParseChildren(std::string_view bodyUtf8,
                                    std::vector<FilesInformationMicrosoftDrive::Entry>& entriesOut,
                                    std::wstring& nextLinkOut,
                                    bool* incompleteDueToInvalidChildNameOut = nullptr) noexcept
{
    entriesOut.clear();
    nextLinkOut.clear();
    if (incompleteDueToInvalidChildNameOut)
    {
        *incompleteDueToInvalidChildNameOut = false;
    }

    yyjson_doc* doc = yyjson_read(bodyUtf8.data(), bodyUtf8.size(), YYJSON_READ_ALLOW_BOM);
    if (! doc)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    Common::Json::UniqueDocument docOwner{doc};

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    nextLinkOut       = TryGetJsonString(root, "@odata.nextLink").value_or(L"");
    yyjson_val* value = yyjson_obj_get(root, "value");
    if (! value || ! yyjson_is_arr(value))
    {
        return S_OK;
    }

    size_t index     = 0;
    size_t max       = 0;
    yyjson_val* item = nullptr;
    yyjson_arr_foreach(value, index, max, item)
    {
        if (! item || ! yyjson_is_obj(item))
        {
            // A malformed (non-object) array element means we cannot account for this child. Mark the
            // enumeration incomplete so a recursive merge-move never treats the source as fully drained
            // and deletes it -- same data-safety contract as the empty-name case below.
            if (incompleteDueToInvalidChildNameOut)
            {
                *incompleteDueToInvalidChildNameOut = true;
            }
            continue;
        }

        FilesInformationMicrosoftDrive::Entry entry{};
        entry.name = TryGetJsonString(item, "name").value_or(L"");
        if (entry.name.empty())
        {
            if (incompleteDueToInvalidChildNameOut)
            {
                *incompleteDueToInvalidChildNameOut = true;
            }
            continue;
        }
        entry.sizeBytes      = TryGetJsonUInt(item, "size").value_or(0);
        entry.creationTime   = ParseIso8601FileTime(TryGetJsonString(item, "createdDateTime").value_or(L""));
        entry.lastWriteTime  = ParseIso8601FileTime(TryGetJsonString(item, "lastModifiedDateTime").value_or(L""));
        entry.lastAccessTime = entry.lastWriteTime;
        entry.changeTime     = entry.lastWriteTime;
        entry.attributes     = yyjson_obj_get(item, "folder") != nullptr ? FILE_ATTRIBUTE_DIRECTORY : FILE_ATTRIBUTE_NORMAL;
        entriesOut.push_back(std::move(entry));
    }

    return S_OK;
}

[[nodiscard]] HRESULT WriteMutableJsonDocument(yyjson_mut_doc* doc, std::string& jsonUtf8Out) noexcept
{
    if (! doc)
    {
        return E_INVALIDARG;
    }

    size_t length = 0;
    char* rawJson = yyjson_mut_write(doc, 0, &length);
    if (! rawJson)
    {
        return E_OUTOFMEMORY;
    }
    auto freeJson = wil::scope_exit([&] { free(rawJson); });

    jsonUtf8Out.assign(rawJson, length);
    return S_OK;
}

[[nodiscard]] std::string FormatItemPropertiesSize(uint64_t sizeBytes)
{
    const std::wstring exactBytes = std::format(L"{} bytes", sizeBytes);
    if (sizeBytes < 1024ull)
    {
        return Utf8FromUtf16(exactBytes);
    }

    return Utf8FromUtf16(std::format(L"{} ({})", FormatBytesCompact(sizeBytes), exactBytes));
}

[[nodiscard]] std::string FormatFileTimeLocal(__int64 fileTimeValue) noexcept
{
    if (fileTimeValue <= 0)
    {
        return {};
    }

    ULARGE_INTEGER ull{};
    ull.QuadPart = static_cast<ULONGLONG>(fileTimeValue);

    FILETIME fileTime{};
    fileTime.dwLowDateTime  = ull.LowPart;
    fileTime.dwHighDateTime = ull.HighPart;

    FILETIME localFileTime{};
    if (FileTimeToLocalFileTime(&fileTime, &localFileTime) == 0)
    {
        return {};
    }

    SYSTEMTIME localSystemTime{};
    if (FileTimeToSystemTime(&localFileTime, &localSystemTime) == 0)
    {
        return {};
    }

    return Utf8FromUtf16(std::format(L"{:04}-{:02}-{:02} {:02}:{:02}:{:02}",
                                     localSystemTime.wYear,
                                     localSystemTime.wMonth,
                                     localSystemTime.wDay,
                                     localSystemTime.wHour,
                                     localSystemTime.wMinute,
                                     localSystemTime.wSecond));
}

[[nodiscard]] std::string JsonScalarToStringUtf8(yyjson_val* value)
{
    if (! value)
    {
        return {};
    }

    if (yyjson_is_str(value))
    {
        const char* text = yyjson_get_str(value);
        return text ? std::string(text, yyjson_get_len(value)) : std::string();
    }
    if (yyjson_is_bool(value))
    {
        return yyjson_get_bool(value) != 0 ? "true" : "false";
    }
    if (yyjson_is_null(value))
    {
        return "null";
    }
    if (yyjson_is_uint(value))
    {
        return std::format("{}", yyjson_get_uint(value));
    }
    if (yyjson_is_sint(value))
    {
        return std::format("{}", yyjson_get_sint(value));
    }
    if (yyjson_is_real(value))
    {
        return std::format("{}", yyjson_get_real(value));
    }

    return {};
}

void AddPropertiesField(yyjson_mut_doc* doc, yyjson_mut_val* fields, std::string_view key, std::string_view value) noexcept
{
    if (! doc || ! fields || key.empty() || value.empty())
    {
        return;
    }

    yyjson_mut_val* field = yyjson_mut_obj(doc);
    yyjson_mut_obj_add_strncpy(doc, field, "key", key.data(), key.size());
    yyjson_mut_obj_add_strncpy(doc, field, "value", value.data(), value.size());
    yyjson_mut_arr_add_val(fields, field);
}

void AddPropertiesFieldWide(yyjson_mut_doc* doc, yyjson_mut_val* fields, std::string_view key, std::wstring_view value) noexcept
{
    if (value.empty())
    {
        return;
    }

    AddPropertiesField(doc, fields, key, Utf8FromUtf16(value));
}

[[nodiscard]] yyjson_mut_val* AddPropertiesSection(yyjson_mut_doc* doc, yyjson_mut_val* sections, const char* title) noexcept
{
    yyjson_mut_val* section = yyjson_mut_obj(doc);
    yyjson_mut_obj_add_strcpy(doc, section, "title", title);

    yyjson_mut_val* fields = yyjson_mut_arr(doc);
    yyjson_mut_obj_add_val(doc, section, "fields", fields);
    yyjson_mut_arr_add_val(sections, section);
    return fields;
}

void AddJsonScalarFields(yyjson_mut_doc* doc, yyjson_mut_val* fields, yyjson_val* value, std::string_view prefix, size_t depth) noexcept
{
    if (! doc || ! fields || ! value || depth > 3u)
    {
        return;
    }

    if (yyjson_is_obj(value))
    {
        size_t index       = 0u;
        size_t max         = 0u;
        yyjson_val* keyVal = nullptr;
        yyjson_val* val    = nullptr;
        yyjson_obj_foreach(value, index, max, keyVal, val)
        {
            const char* keyText = yyjson_get_str(keyVal);
            if (! keyText)
            {
                continue;
            }

            const std::string key(keyText, yyjson_get_len(keyVal));
            if (key == "@microsoft.graph.downloadUrl")
            {
                continue;
            }

            std::string displayKey(prefix);
            if (! displayKey.empty())
            {
                displayKey.push_back('.');
            }
            displayKey.append(key);

            AddJsonScalarFields(doc, fields, val, displayKey, depth + 1u);
        }
        return;
    }

    if (yyjson_is_arr(value))
    {
        AddPropertiesField(doc, fields, std::string(prefix) + ".count", std::format("{}", yyjson_arr_size(value)));
        return;
    }

    AddPropertiesField(doc, fields, prefix, JsonScalarToStringUtf8(value));
}

[[nodiscard]] HRESULT BuildItemPropertiesJson(const DriveContext& context, const ItemMetadata& item, std::string& jsonUtf8Out) noexcept
{
    yyjson_doc* rawDoc = nullptr;
    if (! item.rawJson.empty())
    {
        rawDoc = yyjson_read(item.rawJson.data(), item.rawJson.size(), YYJSON_READ_ALLOW_BOM);
    }
    Common::Json::UniqueDocument rawDocOwner{rawDoc};

    yyjson_val* rawRoot = rawDoc ? yyjson_doc_get_root(rawDoc) : nullptr;
    if (rawRoot && ! yyjson_is_obj(rawRoot))
    {
        rawRoot = nullptr;
    }

    yyjson_mut_doc* doc = yyjson_mut_doc_new(nullptr);
    if (! doc)
    {
        return E_OUTOFMEMORY;
    }
    Common::Json::UniqueMutableDocument docOwner{doc};

    yyjson_mut_val* root = yyjson_mut_obj(doc);
    yyjson_mut_doc_set_root(doc, root);
    yyjson_mut_obj_add_int(doc, root, "version", 1);
    yyjson_mut_obj_add_strcpy(doc, root, "title", "properties");

    yyjson_mut_val* sections = yyjson_mut_arr(doc);
    yyjson_mut_obj_add_val(doc, root, "sections", sections);

    const std::wstring normalizedPath = NormalizePluginPath(context.drivePath);
    const bool isDirectory            = item.isFolder || (item.attributes & FILE_ATTRIBUTE_DIRECTORY) != 0;

    yyjson_mut_val* general = AddPropertiesSection(doc, sections, "General");
    AddPropertiesFieldWide(doc, general, "Name", item.name.empty() ? std::wstring_view(normalizedPath) : std::wstring_view(item.name));
    AddPropertiesFieldWide(doc, general, "Path", normalizedPath);
    AddPropertiesField(doc, general, "Type", isDirectory ? "Directory" : "File");
    if (! isDirectory || item.sizeBytes != 0u)
    {
        AddPropertiesField(doc, general, "Size", FormatItemPropertiesSize(item.sizeBytes));
    }

    yyjson_mut_val* remote = AddPropertiesSection(doc, sections, "Remote");
    AddPropertiesFieldWide(doc, remote, "Item ID", item.id);
    AddPropertiesFieldWide(doc, remote, "Drive path", normalizedPath);
    if (rawRoot)
    {
        AddPropertiesFieldWide(doc, remote, "Web URL", TryGetJsonString(rawRoot, "webUrl").value_or(L""));
        AddPropertiesFieldWide(doc, remote, "ETag", TryGetJsonString(rawRoot, "eTag").value_or(L""));
        AddPropertiesFieldWide(doc, remote, "CTag", TryGetJsonString(rawRoot, "cTag").value_or(L""));
    }
    AddPropertiesField(doc, remote, "Download URL available", item.downloadUrl.empty() ? "false" : "true");

    yyjson_mut_val* drive = AddPropertiesSection(doc, sections, "Drive");
    AddPropertiesFieldWide(doc, drive, "Drive ID", context.driveId);
    AddPropertiesFieldWide(doc, drive, "Site ID", context.siteId);
    AddPropertiesFieldWide(doc, drive, "Drive name", context.driveDisplayName);
    AddPropertiesFieldWide(doc, drive, "Volume label", context.driveVolumeLabel);
    AddPropertiesFieldWide(doc, drive, "Drive web URL", context.driveWebUrl);

    yyjson_mut_val* connection = AddPropertiesSection(doc, sections, "Connection");
    AddPropertiesFieldWide(doc, connection, "Connection name", context.connectionName);
    AddPropertiesFieldWide(doc, connection, "User", context.profile.userName);
    AddPropertiesFieldWide(doc, connection, "Authentication", context.profile.authMode);
    AddPropertiesField(doc, connection, "Save password", context.profile.savePassword ? "true" : "false");
    AddPropertiesFieldWide(doc, connection, "Authority", context.authority);

    yyjson_mut_val* timestamps = AddPropertiesSection(doc, sections, "Timestamps");
    AddPropertiesField(doc, timestamps, "Created", FormatFileTimeLocal(item.creationTime));
    AddPropertiesField(doc, timestamps, "Modified", FormatFileTimeLocal(item.lastWriteTime));
    AddPropertiesField(doc, timestamps, "Accessed", FormatFileTimeLocal(item.lastAccessTime));
    AddPropertiesField(doc, timestamps, "Changed", FormatFileTimeLocal(item.changeTime));

    if (rawRoot)
    {
        yyjson_mut_val* graph = AddPropertiesSection(doc, sections, "Graph");
        AddJsonScalarFields(doc, graph, rawRoot, "", 0u);
    }

    return WriteMutableJsonDocument(doc, jsonUtf8Out);
}

[[nodiscard]] HRESULT BuildJsonBodyForDirectory(std::wstring_view name, std::string& jsonUtf8Out) noexcept
{
    const std::string nameUtf8 = Utf8FromUtf16(name);
    if (nameUtf8.empty() && ! name.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NO_UNICODE_TRANSLATION);
    }

    yyjson_mut_doc* doc = yyjson_mut_doc_new(nullptr);
    if (! doc)
    {
        return E_OUTOFMEMORY;
    }
    Common::Json::UniqueMutableDocument docOwner{doc};

    yyjson_mut_val* root = yyjson_mut_obj(doc);
    yyjson_mut_doc_set_root(doc, root);
    static_cast<void>(yyjson_mut_obj_add_strcpy(doc, root, "name", nameUtf8.c_str()));
    static_cast<void>(yyjson_mut_obj_add_strcpy(doc, root, "@microsoft.graph.conflictBehavior", "fail"));
    static_cast<void>(yyjson_mut_obj_add_val(doc, root, "folder", yyjson_mut_obj(doc)));
    return WriteMutableJsonDocument(doc, jsonUtf8Out);
}

[[nodiscard]] HRESULT BuildJsonBodyForMoveRename(std::wstring_view newName, std::wstring_view parentId, bool includeParent, std::string& jsonUtf8Out) noexcept
{
    const std::string nameUtf8   = Utf8FromUtf16(newName);
    const std::string parentUtf8 = Utf8FromUtf16(parentId);
    if ((nameUtf8.empty() && ! newName.empty()) || (includeParent && parentUtf8.empty()))
    {
        return HRESULT_FROM_WIN32(ERROR_NO_UNICODE_TRANSLATION);
    }

    yyjson_mut_doc* doc = yyjson_mut_doc_new(nullptr);
    if (! doc)
    {
        return E_OUTOFMEMORY;
    }
    Common::Json::UniqueMutableDocument docOwner{doc};

    yyjson_mut_val* root = yyjson_mut_obj(doc);
    yyjson_mut_doc_set_root(doc, root);
    static_cast<void>(yyjson_mut_obj_add_strcpy(doc, root, "name", nameUtf8.c_str()));
    if (includeParent)
    {
        yyjson_mut_val* parentReference = yyjson_mut_obj(doc);
        static_cast<void>(yyjson_mut_obj_add_strcpy(doc, parentReference, "id", parentUtf8.c_str()));
        static_cast<void>(yyjson_mut_obj_add_val(doc, root, "parentReference", parentReference));
    }

    return WriteMutableJsonDocument(doc, jsonUtf8Out);
}

[[nodiscard]] HRESULT BuildJsonBodyForUploadSession(bool allowOverwrite, std::string& jsonUtf8Out) noexcept
{
    jsonUtf8Out = allowOverwrite ? R"json({"item":{"@microsoft.graph.conflictBehavior":"replace"}})json"
                                 : R"json({"item":{"@microsoft.graph.conflictBehavior":"fail"}})json";
    return S_OK;
}

[[nodiscard]] HRESULT ParseUploadUrl(std::string_view bodyUtf8, FileSystemMicrosoftDriveMode mode, ValidatedPreauthenticatedUploadUrl& uploadUrlOut) noexcept
{
    SecureClear(uploadUrlOut.value);

    yyjson_doc* doc = yyjson_read(bodyUtf8.data(), bodyUtf8.size(), YYJSON_READ_ALLOW_BOM);
    if (! doc)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    Common::Json::UniqueDocument docOwner{doc};

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    std::wstring rawUploadUrl = TryGetJsonString(root, "uploadUrl").value_or(L"");
    auto clearRawUploadUrl    = wil::scope_exit([&] { SecureClear(rawUploadUrl); });
    if (rawUploadUrl.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    return ValidatePreauthenticatedUploadUrl(rawUploadUrl, mode, uploadUrlOut);
}

[[nodiscard]] HRESULT ParseNextExpectedUploadOffset(std::string_view bodyUtf8, uint64_t totalBytes, uint64_t& offsetOut) noexcept
{
    offsetOut       = 0u;
    yyjson_doc* doc = yyjson_read(bodyUtf8.data(), bodyUtf8.size(), YYJSON_READ_ALLOW_BOM);
    if (! doc)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    Common::Json::UniqueDocument docOwner{doc};

    yyjson_val* root   = yyjson_doc_get_root(doc);
    yyjson_val* ranges = root && yyjson_is_obj(root) ? yyjson_obj_get(root, "nextExpectedRanges") : nullptr;
    if (! ranges || ! yyjson_is_arr(ranges) || yyjson_arr_size(ranges) == 0u)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    bool foundOffset  = false;
    uint64_t minimum  = (std::numeric_limits<uint64_t>::max)();
    size_t index      = 0u;
    size_t max        = 0u;
    yyjson_val* value = nullptr;
    yyjson_arr_foreach(ranges, index, max, value)
    {
        if (! value || ! yyjson_is_str(value))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }
        const std::string_view range(yyjson_get_str(value), yyjson_get_len(value));
        const size_t dash = range.find('-');
        if (dash == std::string_view::npos || dash == 0u || range.find('-', dash + 1u) != std::string_view::npos)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        uint64_t start         = 0u;
        const auto startResult = std::from_chars(range.data(), range.data() + dash, start);
        if (startResult.ec != std::errc{} || startResult.ptr != range.data() + dash || start >= totalBytes)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        if (dash + 1u < range.size())
        {
            uint64_t end         = 0u;
            const auto endResult = std::from_chars(range.data() + dash + 1u, range.data() + range.size(), end);
            if (endResult.ec != std::errc{} || endResult.ptr != range.data() + range.size() || end < start || end >= totalBytes)
            {
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }
        }

        minimum     = (std::min)(minimum, start);
        foundOffset = true;
    }

    if (! foundOffset)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    offsetOut = minimum;
    return S_OK;
}

[[nodiscard]] HRESULT BuildDriveContext(FileSystemMicrosoftDrive& fs, std::wstring_view rawPath, DriveContext& contextOut) noexcept
{
#if defined(ENABLE_TESTS)
    if (g_debugMicrosoftDriveUseSyntheticContextForSelfTest.load(std::memory_order_acquire))
    {
        const std::wstring canonicalPath = CanonicalizeInputPath(rawPath);
        // Native documentation uses an invented alias while the existing fake
        // Graph endpoint is active. Never resolve a real account in this branch.
        const std::wstring_view kDebugPrefix =
            OrdinalString::StartsWithNoCase(canonicalPath, L"/@conn:Demo OneDrive") ? L"/@conn:Demo OneDrive" : L"/@conn:microsoft-drive-selftest";
        if (! OrdinalString::StartsWithNoCase(canonicalPath, kDebugPrefix) ||
            (canonicalPath.size() > kDebugPrefix.size() && canonicalPath[kDebugPrefix.size()] != L'/'))
        {
            return HRESULT_FROM_WIN32(ERROR_NOT_CONNECTED);
        }

        contextOut                     = {};
        contextOut.connectionName      = L"microsoft-drive-selftest";
        contextOut.profile.name        = contextOut.connectionName;
        contextOut.profile.pluginId    = L"builtin/file-system-onedrive-personal";
        contextOut.profile.authMode    = L"oauth2Pkce";
        contextOut.authority           = L"consumers";
        contextOut.scopeText           = L"offline_access Files.ReadWrite User.Read openid profile";
        contextOut.driveId             = L"drive-selftest";
        contextOut.driveDisplayName    = L"Microsoft Drive SelfTest";
        contextOut.driveVolumeLabel    = L"Microsoft Drive SelfTest";
        contextOut.persistRefreshToken = false;
        contextOut.drivePath           = canonicalPath.size() == kDebugPrefix.size() ? L"/" : canonicalPath.substr(kDebugPrefix.size());
        return S_OK;
    }
#endif

    contextOut = {};

    ConnectionProfileInfo profile;
    std::wstring connectionName;
    std::wstring drivePath;
    HRESULT hr = ResolveConnectionFromPluginPath(fs.Mode(), fs.GetHostConnections(), rawPath, profile, connectionName, drivePath);
    if (FAILED(hr))
    {
        return hr;
    }

    contextOut.profile             = std::move(profile);
    contextOut.connectionName      = std::move(connectionName);
    contextOut.drivePath           = std::move(drivePath);
    contextOut.authority           = DetermineAuthority(contextOut.profile, fs.Mode());
    contextOut.scopeText           = DetermineScope(fs.Mode());
    contextOut.persistRefreshToken = contextOut.profile.savePassword;

    if (fs.TryGetCachedDrive(
            contextOut.connectionName, contextOut.siteId, contextOut.driveId, contextOut.driveDisplayName, contextOut.driveVolumeLabel, contextOut.driveWebUrl))
    {
        fs.UpdateDriveInfoSnapshot(contextOut.driveDisplayName, contextOut.driveVolumeLabel);
        return S_OK;
    }

    std::string accessToken;
    hr = fs.AcquireAccessTokenForConnection(
        contextOut.connectionName, contextOut.profile.userName, contextOut.authority, contextOut.scopeText, contextOut.persistRefreshToken, accessToken);
    if (FAILED(hr))
    {
        return hr;
    }
    auto clearAccessToken = wil::scope_exit([&] { SecureClear(accessToken); });

    const std::array<HttpHeader, 1> headers = {HttpHeader{L"Accept", L"application/json"}};
    if (fs.Mode() == FileSystemMicrosoftDriveMode::OneDrivePersonal || fs.Mode() == FileSystemMicrosoftDriveMode::OneDriveBusiness)
    {
        HttpResponse response{};
        hr = SendAuthenticatedGraphHttpRequest(fs.SnapshotSettings(),
                                               L"GET",
                                               std::format(L"{}/me/drive?$select=id,name,webUrl", GraphBaseUrl()),
                                               accessToken.c_str(),
                                               headers,
                                               nullptr,
                                               0,
                                               nullptr,
                                               true,
                                               response);
        if (FAILED(hr))
        {
            return hr;
        }
        if (response.statusCode < 200u || response.statusCode >= 300u)
        {
            return HresultFromGraphError(response.statusCode, response.body);
        }

        hr = ParseDriveInfo(response.body, contextOut.driveId, contextOut.driveDisplayName, contextOut.driveWebUrl);
        if (FAILED(hr))
        {
            return hr;
        }
        contextOut.driveVolumeLabel = contextOut.driveDisplayName;
    }
    else
    {
        std::wstring hostName;
        std::wstring sitePath;
        hr = ParseSharePointHost(contextOut.profile.host, hostName, sitePath);
        if (FAILED(hr))
        {
            return hr;
        }

        std::wstring siteUrl;
        if (sitePath.empty())
        {
            siteUrl = std::format(L"{}/sites/{}?$select=id,displayName", GraphBaseUrl(), PercentEncodeUtf8(hostName));
        }
        else
        {
            siteUrl = std::format(L"{}/sites/{}:{}?$select=id,displayName", GraphBaseUrl(), PercentEncodeUtf8(hostName), PercentEncodeGraphPath(sitePath));
        }

        HttpResponse siteResponse{};
        hr = SendAuthenticatedGraphHttpRequest(fs.SnapshotSettings(), L"GET", siteUrl, accessToken.c_str(), headers, nullptr, 0, nullptr, true, siteResponse);
        if (FAILED(hr))
        {
            return hr;
        }
        if (siteResponse.statusCode < 200u || siteResponse.statusCode >= 300u)
        {
            return HresultFromGraphError(siteResponse.statusCode, siteResponse.body);
        }

        std::wstring siteDisplayName;
        hr = ParseSiteId(siteResponse.body, contextOut.siteId, siteDisplayName);
        if (FAILED(hr))
        {
            return hr;
        }

        const std::wstring driveUrl = ! contextOut.profile.driveId.empty()
                                          ? std::format(L"{}/drives/{}?$select=id,name,webUrl", GraphBaseUrl(), PercentEncodeUtf8(contextOut.profile.driveId))
                                          : std::format(L"{}/sites/{}/drive?$select=id,name,webUrl", GraphBaseUrl(), PercentEncodeUtf8(contextOut.siteId));

        HttpResponse driveResponse{};
        hr = SendAuthenticatedGraphHttpRequest(fs.SnapshotSettings(), L"GET", driveUrl, accessToken.c_str(), headers, nullptr, 0, nullptr, true, driveResponse);
        if (FAILED(hr))
        {
            return hr;
        }
        if (driveResponse.statusCode < 200u || driveResponse.statusCode >= 300u)
        {
            return HresultFromGraphError(driveResponse.statusCode, driveResponse.body);
        }

        hr = ParseDriveInfo(driveResponse.body, contextOut.driveId, contextOut.driveDisplayName, contextOut.driveWebUrl);
        if (FAILED(hr))
        {
            return hr;
        }
        contextOut.driveVolumeLabel = siteDisplayName.empty() ? contextOut.driveDisplayName : siteDisplayName;
    }

    fs.UpdateDriveInfoSnapshot(contextOut.driveDisplayName, contextOut.driveVolumeLabel);
    fs.StoreCachedDrive(
        contextOut.connectionName, contextOut.siteId, contextOut.driveId, contextOut.driveDisplayName, contextOut.driveVolumeLabel, contextOut.driveWebUrl);

    return S_OK;
}

[[nodiscard]] HRESULT SendGraphJsonRequest(FileSystemMicrosoftDrive& fs,
                                           const DriveContext& context,
                                           std::wstring_view method,
                                           std::wstring_view url,
                                           std::string_view bodyUtf8,
                                           std::span<const HttpHeader> extraHeaders,
                                           bool allowRetry,
                                           HttpResponse& responseOut,
                                           bool* requestStartedOut = nullptr) noexcept
{
    if (requestStartedOut != nullptr)
    {
        *requestStartedOut = false;
    }
    for (int attempt = 0; attempt < 2; ++attempt)
    {
        std::string accessToken;
        HRESULT hr = fs.AcquireAccessTokenForConnection(
            context.connectionName, context.profile.userName, context.authority, context.scopeText, context.persistRefreshToken, accessToken);
        if (FAILED(hr))
        {
            return hr;
        }
        auto clearToken = wil::scope_exit([&] { SecureClear(accessToken); });

        std::vector<HttpHeader> headers;
        headers.reserve(extraHeaders.size() + 2u);
        headers.push_back(HttpHeader{L"Accept", L"application/json"});
        if (! bodyUtf8.empty())
        {
            headers.push_back(HttpHeader{L"Content-Type", L"application/json"});
        }
        for (const HttpHeader& header : extraHeaders)
        {
            headers.push_back(header);
        }

        if (requestStartedOut != nullptr)
        {
            *requestStartedOut = true;
        }
        hr = SendAuthenticatedGraphHttpRequest(fs.SnapshotSettings(),
                                               method,
                                               url,
                                               accessToken.c_str(),
                                               headers,
                                               bodyUtf8.empty() ? nullptr : reinterpret_cast<const std::byte*>(bodyUtf8.data()),
                                               bodyUtf8.size(),
                                               nullptr,
                                               allowRetry,
                                               responseOut);
        if (FAILED(hr))
        {
            return hr;
        }

        if (responseOut.statusCode != 401u || attempt != 0)
        {
            return S_OK;
        }

        fs.ClearCachedAccessToken(context.connectionName);
    }

    return S_OK;
}

[[nodiscard]] HRESULT GetItemMetadataFromUrl(
    FileSystemMicrosoftDrive& fs, const DriveContext& context, std::wstring_view url, bool logNotFoundResponse, ItemMetadata& itemOut) noexcept
{
    HttpResponse response{};
    const HRESULT hr = SendGraphJsonRequest(fs, context, L"GET", url, {}, {}, true, response);
    if (FAILED(hr))
    {
        return hr;
    }

    if (response.statusCode < 200u || response.statusCode >= 300u)
    {
        if (logNotFoundResponse || response.statusCode != 404u)
        {
            LogHttpResponseFailure(L"GET", url, response.statusCode, response.requestId, response.body.size());
        }
        return HresultFromGraphError(response.statusCode, response.body);
    }

    return ParseItemMetadata(response.body, itemOut);
}

[[nodiscard]] HRESULT GetItemMetadata(FileSystemMicrosoftDrive& fs,
                                      const DriveContext& context,
                                      std::wstring_view drivePath,
                                      bool includeDownloadUrl,
                                      ItemMetadata& itemOut,
                                      MoveMetadataMetrics* moveMetrics = nullptr) noexcept
{
    const auto startedAt = std::chrono::steady_clock::now();
    auto recordMoveProbe = wil::scope_exit([&]() noexcept
    {
        if (moveMetrics != nullptr)
        {
            ++moveMetrics->metadataGetCount;
            moveMetrics->metadataGetUs += Debug::Perf::ElapsedUs(startedAt);
        }
    });

    const std::wstring url = BuildGraphItemMetadataUrl(context, drivePath, includeDownloadUrl);
    return GetItemMetadataFromUrl(fs, context, url, true, itemOut);
}

[[nodiscard]] HRESULT GetItemMetadataById(FileSystemMicrosoftDrive& fs, const DriveContext& context, std::wstring_view itemId, ItemMetadata& itemOut) noexcept
{
    const std::wstring url = BuildGraphItemByIdUrl(context, itemId);
    return GetItemMetadataFromUrl(fs, context, url, false, itemOut);
}

[[nodiscard]] HRESULT ListDirectory(FileSystemMicrosoftDrive& fs,
                                    const DriveContext& context,
                                    std::wstring_view drivePath,
                                    std::vector<FilesInformationMicrosoftDrive::Entry>& entriesOut,
                                    bool* incompleteDueToInvalidChildNameOut    = nullptr,
                                    const std::function<HRESULT()>& checkCancel = {}) noexcept
{
    entriesOut.clear();
    if (incompleteDueToInvalidChildNameOut)
    {
        *incompleteDueToInvalidChildNameOut = false;
    }

    const FileSystemMicrosoftDrive::Settings settings = fs.SnapshotSettings();
    std::wstring nextUrl                              = BuildGraphChildrenUrl(context, drivePath, settings.pageSize);
    auto clearNextUrl                                 = wil::scope_exit([&] { SecureClear(nextUrl); });
    const uint64_t nowTickMs                          = GetTickCount64();
    const uint64_t pagingDurationMs                   = std::clamp<uint64_t>(static_cast<uint64_t>(settings.requestTimeoutMs) * 10ull, 60'000ull, 600'000ull);
    Common::Paging::Limits pagingLimits{
        .deadlineTickMs = Common::Paging::DeadlineFromNow(nowTickMs, pagingDurationMs),
    };
    if (checkCancel)
    {
        pagingLimits.cancellationProbe  = [](void* cookie) noexcept -> HRESULT { return (*static_cast<const std::function<HRESULT()>*>(cookie))(); };
        pagingLimits.cancellationCookie = const_cast<std::function<HRESULT()>*>(&checkCancel);
    }
    Common::Paging::WideContinuationGuard pager(pagingLimits);
    bool firstPage = true;
    while (! nextUrl.empty())
    {
        const HRESULT pageBoundaryHr = firstPage ? pager.BeginFirstPage(nextUrl, GetTickCount64()) : pager.BeginContinuation(nextUrl, GetTickCount64());
        firstPage                    = false;
        if (FAILED(pageBoundaryHr))
        {
            Debug::Warning(L"Microsoft Drive: rejected bounded Graph pagination. method='GET' target='{}' hr=0x{:08X}.",
                           DescribeHttpRequestTarget(nextUrl),
                           static_cast<unsigned long>(pageBoundaryHr));
            return pageBoundaryHr;
        }

        HttpResponse response{};
        const HRESULT hr = SendGraphJsonRequest(fs, context, L"GET", nextUrl, {}, {}, true, response);
        if (FAILED(hr))
        {
            return hr;
        }

        if (response.statusCode < 200u || response.statusCode >= 300u)
        {
            LogHttpResponseFailure(L"GET", nextUrl, response.statusCode, response.requestId, response.body.size());
            return HresultFromGraphError(response.statusCode, response.body);
        }

        std::vector<FilesInformationMicrosoftDrive::Entry> pageEntries;
        std::wstring nextLink;
        auto clearNextLink                       = wil::scope_exit([&] { SecureClear(nextLink); });
        bool pageIncompleteDueToInvalidChildName = false;
        const HRESULT parseHr                    = ParseChildren(response.body, pageEntries, nextLink, &pageIncompleteDueToInvalidChildName);
        if (FAILED(parseHr))
        {
            return parseHr;
        }
        if (pageIncompleteDueToInvalidChildName && incompleteDueToInvalidChildNameOut)
        {
            *incompleteDueToInvalidChildNameOut = true;
        }

        const HRESULT pageHr = pager.CompletePage(pageEntries.size(), response.body.size(), ! nextLink.empty(), nextLink, GetTickCount64());
        if (FAILED(pageHr))
        {
            Debug::Warning(L"Microsoft Drive: rejected invalid or oversized Graph page sequence. hr=0x{:08X}.", static_cast<unsigned long>(pageHr));
            return pageHr;
        }

        entriesOut.insert(entriesOut.end(), std::make_move_iterator(pageEntries.begin()), std::make_move_iterator(pageEntries.end()));
        SecureClear(nextUrl);
        nextUrl = std::move(nextLink);
    }

    return S_OK;
}

[[nodiscard]] HRESULT EnsureParentMetadata(FileSystemMicrosoftDrive& fs,
                                           const DriveContext& context,
                                           std::wstring_view parentPath,
                                           ItemMetadata& parentOut,
                                           MoveMetadataMetrics* moveMetrics = nullptr) noexcept
{
    const HRESULT hr = GetItemMetadata(fs, context, parentPath, false, parentOut, moveMetrics);
    if (FAILED(hr))
    {
        return hr;
    }

    return parentOut.isFolder ? S_OK : HRESULT_FROM_WIN32(ERROR_DIRECTORY);
}

[[nodiscard]] bool IsNotFoundStatus(HRESULT hr) noexcept;

[[nodiscard]] HRESULT CreateDirectoryItem(FileSystemMicrosoftDrive& fs, const DriveContext& context, std::wstring_view drivePath) noexcept
{
    std::wstring parentPath;
    std::wstring leafName;
    HRESULT hr = SplitParentAndLeaf(drivePath, parentPath, leafName);
    if (FAILED(hr))
    {
        return hr;
    }

    ItemMetadata parent{};
    hr = EnsureParentMetadata(fs, context, parentPath, parent);
    if (FAILED(hr))
    {
        return hr;
    }

    std::string bodyUtf8;
    hr = BuildJsonBodyForDirectory(leafName, bodyUtf8);
    if (FAILED(hr))
    {
        return hr;
    }

    const std::wstring createUrl = BuildGraphCreateDirectoryUrl(context, parent.id);
    for (int attempt = 0; attempt < 4; ++attempt)
    {
        HttpResponse response{};
        hr = SendGraphJsonRequest(fs, context, L"POST", createUrl, bodyUtf8, {}, false, response);
        if (FAILED(hr))
        {
            return hr;
        }

        if (response.statusCode == 409u)
        {
            return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
        }
        if (response.statusCode >= 200u && response.statusCode < 300u)
        {
            return S_OK;
        }

        if (ShouldRetryGraphHttpResponse(true, response.statusCode, attempt))
        {
            ItemMetadata created{};
            const HRESULT probeHr = GetItemMetadata(fs, context, drivePath, false, created);
            if (SUCCEEDED(probeHr))
            {
                return created.isFolder ? S_OK : HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
            }
            if (! IsNotFoundStatus(probeHr))
            {
                return probeHr;
            }

            LogAndSleepBeforeGraphRetry(L"POST", createUrl, response.statusCode, response.retryAfter, attempt);
            continue;
        }

        return HresultFromGraphError(response.statusCode, response.body);
    }

    return HRESULT_FROM_WIN32(ERROR_TIMEOUT);
}

[[nodiscard]] HRESULT DeleteItemById(FileSystemMicrosoftDrive& fs, const DriveContext& context, std::wstring_view itemId) noexcept
{
    if (const HRESULT control = GraphOperationControlVerdict(); FAILED(control))
        return control;

    HttpResponse response{};
    bool requestStarted = false;
    const HRESULT hr    = SendGraphJsonRequest(fs, context, L"DELETE", BuildGraphItemByIdUrl(context, itemId), {}, {}, false, response, &requestStarted);
    if (FAILED(hr) && ! requestStarted)
    {
        return hr;
    }
    if (FAILED(hr) || response.statusCode == 408u || response.statusCode >= 500u ||
        (response.statusCode >= 200u && response.statusCode < 300u && response.statusCode != 204u))
    {
        // A request can still commit after an unsuccessful reply or a GET that finds the old item.
        ItemMetadata reconciled{};
        const HRESULT reconcileHr = GetItemMetadataById(fs, context, itemId, reconciled);
        return IsNotFoundStatus(reconcileHr) ? S_OK : HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE);
    }

    if (response.statusCode == 204u || response.statusCode == 404u)
        return S_OK;
    if (response.statusCode == 429u)
        return HRESULT_FROM_WIN32(ERROR_RETRY);

    return HresultFromGraphError(response.statusCode, response.body);
}

// One item this call discovered, as Graph already describes it on the metadata GET every mutation
// pays for anyway: a folder, or a file of the reported size. The entry point owns the governed
// call's scope and its closure; the helpers below only report what they found.
using MoveDiscoveryReporter = std::function<void(bool isFolder, uint64_t sizeBytes)>;

[[nodiscard]] HRESULT DeleteItemByPath(FileSystemMicrosoftDrive& fs,
                                       const DriveContext& context,
                                       std::wstring_view drivePath,
                                       const MoveDiscoveryReporter& reportDiscovery = {}) noexcept
{
    ItemMetadata item{};
    HRESULT hr = GetItemMetadata(fs, context, drivePath, false, item);
    if (FAILED(hr))
    {
        return hr;
    }
    if (reportDiscovery)
    {
        // Graph recycles an item as one object, so a delete discovers the item it names and
        // nothing beneath it, known before anything is removed.
        reportDiscovery(item.isFolder, item.sizeBytes);
    }

    return DeleteItemById(fs, context, item.id);
}

[[nodiscard]] HRESULT MoveItemById(FileSystemMicrosoftDrive& fs,
                                   const DriveContext& context,
                                   std::wstring_view itemId,
                                   std::wstring_view newName,
                                   std::wstring_view parentId,
                                   bool includeParent,
                                   std::wstring_view expectedEtag = {},
                                   bool requireDestinationReceipt = false) noexcept
{
    std::string bodyUtf8;
    HRESULT hr = BuildJsonBodyForMoveRename(newName, parentId, includeParent, bodyUtf8);
    if (FAILED(hr))
    {
        return hr;
    }

    const std::array<HttpHeader, 1> conditionalHeaders = {HttpHeader{L"If-Match", std::wstring(expectedEtag)}};
    const std::span<const HttpHeader> requestHeaders(conditionalHeaders.data(), expectedEtag.empty() ? 0u : conditionalHeaders.size());

    HttpResponse response{};
    hr = SendGraphJsonRequest(fs, context, L"PATCH", BuildGraphItemByIdUrl(context, itemId), bodyUtf8, requestHeaders, ! requireDestinationReceipt, response);
    const auto matchesPublication = [&](const ItemMetadata& published) noexcept
    { return published.id == itemId && published.name == newName && (parentId.empty() || published.parentId == parentId); };
    if (FAILED(hr))
    {
        ItemMetadata reconciled{};
        const HRESULT reconcileHr = GetItemMetadataById(fs, context, itemId, reconciled);
        return SUCCEEDED(reconcileHr) && matchesPublication(reconciled) ? S_OK : hr;
    }

    if (response.statusCode < 200u || response.statusCode >= 300u)
        return HresultFromGraphError(response.statusCode, response.body);
    if (! requireDestinationReceipt)
        return S_OK;

    ItemMetadata published{};
    if (SUCCEEDED(ParseItemMetadata(response.body, published)) && matchesPublication(published))
        return S_OK;
    const HRESULT observed = GetItemMetadataById(fs, context, itemId, published);
    return SUCCEEDED(observed) && matchesPublication(published) ? S_OK : HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE);
}

[[nodiscard]] HRESULT BuildRollbackLeafName(std::wstring& leafOut) noexcept
{
    return Common::Paths::BuildUniqueSiblingName(
        std::wstring_view{}, std::wstring_view(L".redsalamander-rollback-"), std::wstring_view{}, (std::numeric_limits<size_t>::max)(), leafOut);
}

[[nodiscard]] HRESULT PrepareOverwriteBackup(FileSystemMicrosoftDrive& fs,
                                             const DriveContext& context,
                                             const ItemMetadata& existingDestination,
                                             std::wstring_view destinationPath,
                                             std::wstring_view destinationParentPath,
                                             std::wstring& backupItemIdOut,
                                             MoveMetadataMetrics* moveMetrics = nullptr) noexcept
{
    backupItemIdOut.clear();

    if (existingDestination.isFolder || existingDestination.id.empty() || existingDestination.parentId.empty() || existingDestination.name.empty() ||
        existingDestination.eTag.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
    }

    for (unsigned int attempt = 0; attempt < 16u; ++attempt)
    {
        std::wstring backupLeaf;
        HRESULT hr = BuildRollbackLeafName(backupLeaf);
        if (FAILED(hr))
        {
            return hr;
        }

        const std::wstring backupPath = JoinMicrosoftDrivePath(destinationParentPath, backupLeaf);
        ItemMetadata existingBackup{};
        hr = GetItemMetadata(fs, context, backupPath, false, existingBackup, moveMetrics);
        if (SUCCEEDED(hr))
        {
            continue;
        }
        if (! IsNotFoundStatus(hr))
        {
            return hr;
        }

        ItemMetadata mutationDestination = existingDestination;
        bool validateMutationIdentity    = true;
#if defined(ENABLE_TESTS)
        validateMutationIdentity = ! g_skipMicrosoftDriveOverwriteMutationValidationForSelfTest;
#endif
        if (validateMutationIdentity)
        {
            const auto validationStartedAt = std::chrono::steady_clock::now();
            ItemMetadata currentDestination{};
            hr = GetItemMetadata(fs, context, destinationPath, false, currentDestination, moveMetrics);
            if (moveMetrics != nullptr)
            {
                ++moveMetrics->overwriteValidationCount;
                moveMetrics->overwriteValidationUs += Debug::Perf::ElapsedUs(validationStartedAt);
            }

            const bool sameMutationIdentity =
                SUCCEEDED(hr) && currentDestination.id == existingDestination.id && currentDestination.parentId == existingDestination.parentId &&
                currentDestination.name == existingDestination.name && currentDestination.eTag == existingDestination.eTag && ! currentDestination.eTag.empty();
            if (! sameMutationIdentity)
            {
                if (moveMetrics != nullptr)
                {
                    ++moveMetrics->overwriteValidationConflictCount;
                }
                return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
            }
            mutationDestination = std::move(currentDestination);
        }

        hr = MoveItemById(fs, context, mutationDestination.id, backupLeaf, {}, false, mutationDestination.eTag);
        if (hr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH))
        {
            if (moveMetrics != nullptr)
            {
                ++moveMetrics->overwriteValidationConflictCount;
            }
            return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
        }
        if (FAILED(hr))
        {
            return hr;
        }

        backupItemIdOut = mutationDestination.id;
        return S_OK;
    }

    return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
}

// Per-child conflict callback: (sourceDisplayPath, destinationDisplayPath, status, action out).
using MoveIssueReporter = std::function<HRESULT(const wchar_t*, const wchar_t*, HRESULT, FileSystemIssueAction&)>;
using CancelProbe       = std::function<HRESULT()>;

struct MoveCommitResult
{
    bool primaryMutationCommitted = false;
    bool observedRenameCollision  = false;
    HRESULT cleanupStatus         = S_OK;
    HRESULT rollbackStatus        = S_OK;
};

[[nodiscard]] const FileSystemItemMutationResult* BuildMoveMutationResult(const MoveCommitResult& commitResult,
                                                                          FileSystemItemMutationResult& itemMutationResult) noexcept
{
    if (! commitResult.primaryMutationCommitted && ! commitResult.observedRenameCollision)
    {
        return nullptr;
    }

    itemMutationResult.sizeBytes            = sizeof(itemMutationResult);
    itemMutationResult.outcomeKnown         = TRUE;
    itemMutationResult.mutationCommitted    = commitResult.primaryMutationCommitted ? TRUE : FALSE;
    itemMutationResult.originalStillPresent = commitResult.observedRenameCollision ? TRUE : FALSE;
    itemMutationResult.ownedStageDisposition =
        FAILED(commitResult.cleanupStatus) ? FileSystemOwnedStageDisposition::Retained : FileSystemOwnedStageDisposition::NotApplicable;
    return &itemMutationResult;
}

// R0f-Graph: a Recycle completion carries the provider's mutation truth. Success means the item
// reached the recycle bin; a definitive refusal means nothing was mutated; anything else
// (cancellation, transport failure mid-request) carries no record and stays indeterminate.
[[nodiscard]] const FileSystemItemMutationResult* BuildRecycleMutationResult(HRESULT itemHr, FileSystemItemMutationResult& itemMutationResult) noexcept
{
    const bool notFound          = IsNotFoundStatus(itemHr);
    const bool definitiveRefusal = notFound || itemHr == HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED) || itemHr == HRESULT_FROM_WIN32(ERROR_DIR_NOT_EMPTY) ||
                                   itemHr == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) || itemHr == HRESULT_FROM_WIN32(ERROR_INVALID_NAME) ||
                                   itemHr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) || itemHr == HRESULT_FROM_WIN32(ERROR_RETRY) || itemHr == E_INVALIDARG;
    if (FAILED(itemHr) && ! definitiveRefusal)
    {
        return nullptr;
    }
    itemMutationResult.sizeBytes             = sizeof(itemMutationResult);
    itemMutationResult.outcomeKnown          = TRUE;
    itemMutationResult.mutationCommitted     = SUCCEEDED(itemHr) ? TRUE : FALSE;
    itemMutationResult.originalStillPresent  = (SUCCEEDED(itemHr) || notFound) ? FALSE : TRUE;
    itemMutationResult.ownedStageDisposition = FileSystemOwnedStageDisposition::NotApplicable;
    return &itemMutationResult;
}

enum class MoveDestinationLookupState
{
    Missing,
    Present,
};

struct MoveDestinationLookupHint
{
    MoveDestinationLookupState state = MoveDestinationLookupState::Missing;
    ItemMetadata item{};
};

[[nodiscard]] HRESULT MoveOrRenameItem(FileSystemMicrosoftDrive& fs,
                                       const DriveContext& sourceContext,
                                       const DriveContext& destinationContext,
                                       std::wstring_view sourcePath,
                                       std::wstring_view destinationPath,
                                       FileSystemFlags flags,
                                       const MoveIssueReporter& reportIssue             = {},
                                       bool allowDirectoryMerge                         = true,
                                       const CancelProbe& checkCancel                   = {},
                                       MoveCommitResult* commitResultOut                = nullptr,
                                       MoveMetadataMetrics* moveMetrics                 = nullptr,
                                       const MoveDestinationLookupHint* destinationHint = nullptr,
                                       const MoveDiscoveryReporter& reportDiscovery     = {}) noexcept;

[[nodiscard]] bool IsMergeChildPartialFailure(HRESULT hr) noexcept
{
    return hr == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
}

// Moves every child of sourceFolderPath into the existing destinationFolderPath (server-side
// moves), walking an explicit frame stack where both sides have a folder of the same name. Collisions
// are resolved per child via reportIssue. The source folder is always retained after a successful merge
// because Graph has no atomic "delete only if still empty" operation; this prevents deleting
// a child added concurrently after the merge listing.
[[nodiscard]] HRESULT MergeMoveFolderIntoExisting(FileSystemMicrosoftDrive& fs,
                                                  const DriveContext& sourceContext,
                                                  const DriveContext& destinationContext,
                                                  const std::wstring& sourceFolderPath,
                                                  const std::wstring& destinationFolderPath,
                                                  FileSystemFlags flags,
                                                  const MoveIssueReporter& reportIssue,
                                                  const CancelProbe& checkCancel,
                                                  bool& anySkipped,
                                                  bool& subtreeFullyMovedOut,
                                                  MoveMetadataMetrics* moveMetrics,
                                                  const MoveDiscoveryReporter& reportDiscovery) noexcept
{
    subtreeFullyMovedOut          = false;
    const bool allowOverwriteFlag = (flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) != 0;
    struct MergeFrame final
    {
        std::wstring sourcePath;
        std::wstring destinationPath;
        std::vector<FilesInformationMicrosoftDrive::Entry> children;
        size_t nextChild = 0u;
    };
    std::vector<MergeFrame> frames;
    const auto pushFrame = [&](std::wstring frameSourcePath, std::wstring frameDestinationPath) noexcept -> HRESULT
    {
        if (checkCancel)
        {
            const HRESULT cancelHr = checkCancel();
            if (FAILED(cancelHr))
            {
                return cancelHr;
            }
        }
        MergeFrame frame{
            .sourcePath      = std::move(frameSourcePath),
            .destinationPath = std::move(frameDestinationPath),
        };
        bool sourceEnumerationIncomplete = false;
        const HRESULT listHr             = ListDirectory(fs, sourceContext, frame.sourcePath, frame.children, &sourceEnumerationIncomplete, checkCancel);
        if (FAILED(listHr))
        {
            return listHr;
        }
        if (sourceEnumerationIncomplete)
        {
            anySkipped = true;
        }
        frames.push_back(std::move(frame));
        return S_OK;
    };

    RETURN_IF_FAILED(pushFrame(sourceFolderPath, destinationFolderPath));
    while (! frames.empty())
    {
        MergeFrame& frame = frames.back();
        if (frame.nextChild == frame.children.size())
        {
            frames.pop_back();
            continue;
        }

        const FilesInformationMicrosoftDrive::Entry child = frame.children[frame.nextChild++];
        if (moveMetrics != nullptr)
        {
            ++moveMetrics->mergeChildCount;
        }

        HRESULT hr = S_OK;
        if (checkCancel)
        {
            hr = checkCancel();
            if (FAILED(hr))
            {
                return hr;
            }
        }

        const std::wstring childSource      = JoinMicrosoftDrivePath(frame.sourcePath, child.name);
        const std::wstring childDestination = JoinMicrosoftDrivePath(frame.destinationPath, child.name);
        const bool childIsFolder            = (child.attributes & FILE_ATTRIBUTE_DIRECTORY) != 0;

        ItemMetadata existingChild{};
        MoveDestinationLookupHint destinationHint{};
        const HRESULT probeHr = GetItemMetadata(fs, destinationContext, childDestination, false, existingChild, moveMetrics);
        if (FAILED(probeHr))
        {
            if (! IsNotFoundStatus(probeHr))
            {
                return probeHr;
            }

            hr = MoveOrRenameItem(fs,
                                  sourceContext,
                                  destinationContext,
                                  childSource,
                                  childDestination,
                                  static_cast<FileSystemFlags>(flags & ~FILESYSTEM_FLAG_ALLOW_OVERWRITE),
                                  MoveIssueReporter{},
                                  true,
                                  CancelProbe{},
                                  nullptr,
                                  moveMetrics,
                                  &destinationHint,
                                  reportDiscovery);
            if (FAILED(hr))
            {
                if (IsMergeChildPartialFailure(hr))
                {
                    anySkipped = true;
                    continue;
                }
                return hr;
            }
            continue;
        }

        destinationHint.state = MoveDestinationLookupState::Present;
        destinationHint.item  = existingChild;

        if (childIsFolder && existingChild.isFolder)
        {
            hr = pushFrame(childSource, childDestination);
            if (FAILED(hr))
            {
                if (IsMergeChildPartialFailure(hr))
                {
                    anySkipped = true;
                    continue;
                }
                return hr;
            }
            continue;
        }

        bool typeMismatch   = childIsFolder != existingChild.isFolder;
        bool overwriteChild = allowOverwriteFlag && ! typeMismatch;
        bool childSkipped   = false;
        if (! overwriteChild)
        {
            if (! reportIssue)
            {
                return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
            }
            else
            {
                while (! childSkipped && ! overwriteChild)
                {
                    FileSystemIssueAction action = FileSystemIssueAction::Cancel;
                    hr                           = reportIssue(childSource.c_str(), childDestination.c_str(), HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS), action);
                    if (FAILED(hr))
                    {
                        return hr;
                    }

                    switch (action)
                    {
                        case FileSystemIssueAction::Overwrite:
                        case FileSystemIssueAction::ReplaceLink:
                        case FileSystemIssueAction::ReplaceReadOnly:
                            if (typeMismatch)
                            {
                                // Graph drives cannot replace across item kinds; unresolvable here.
                                childSkipped = true;
                                break;
                            }
                            overwriteChild = true;
                            break;
                        case FileSystemIssueAction::Retry:
                        {
                            ItemMetadata reprobe{};
                            const HRESULT retryHr = GetItemMetadata(fs, destinationContext, childDestination, false, reprobe, moveMetrics);
                            if (SUCCEEDED(retryHr))
                            {
                                existingChild         = std::move(reprobe);
                                destinationHint.state = MoveDestinationLookupState::Present;
                                destinationHint.item  = existingChild;
                                typeMismatch          = childIsFolder != existingChild.isFolder;
                                continue;
                            }
                            if (! IsNotFoundStatus(retryHr))
                            {
                                return retryHr;
                            }
                            destinationHint = {};
                            overwriteChild  = true; // conflict resolved externally; plain move below
                            break;
                        }
                        case FileSystemIssueAction::Skip: childSkipped = true; break;
                        case FileSystemIssueAction::KeepBoth:
                        case FileSystemIssueAction::PermanentDelete:
                        case FileSystemIssueAction::Cancel:
                        case FileSystemIssueAction::None:
                        default: return HRESULT_FROM_WIN32(ERROR_CANCELLED);
                    }
                }
            }
        }

        if (childSkipped)
        {
            if (reportDiscovery)
            {
                // Never reaches a move call, but it is still work this call found.
                reportDiscovery(childIsFolder, child.sizeBytes);
            }
            anySkipped = true;
            continue;
        }

        hr = MoveOrRenameItem(fs,
                              sourceContext,
                              destinationContext,
                              childSource,
                              childDestination,
                              static_cast<FileSystemFlags>(flags | FILESYSTEM_FLAG_ALLOW_OVERWRITE),
                              MoveIssueReporter{},
                              true,
                              CancelProbe{},
                              nullptr,
                              moveMetrics,
                              &destinationHint,
                              reportDiscovery);
        if (FAILED(hr))
        {
            if (IsMergeChildPartialFailure(hr))
            {
                anySkipped = true;
                continue;
            }
            return hr;
        }
    }

    if (checkCancel)
    {
        const HRESULT cancelHr = checkCancel();
        if (FAILED(cancelHr))
        {
            return cancelHr;
        }
    }

    // Graph item DELETE is recursive and this provider has no atomic "delete only if still empty"
    // primitive. Even an immediately preceding empty re-list leaves a race in which another client can
    // add a child before DELETE. Keep the drained source folder and report partial cleanup; this is less
    // convenient than a perfect folder MOVE, but it cannot erase a concurrently-added child's only copy.
    anySkipped = true;
    return S_OK;
}

[[nodiscard]] HRESULT MoveOrRenameItem(FileSystemMicrosoftDrive& fs,
                                       const DriveContext& sourceContext,
                                       const DriveContext& destinationContext,
                                       std::wstring_view sourcePath,
                                       std::wstring_view destinationPath,
                                       FileSystemFlags flags,
                                       const MoveIssueReporter& reportIssue,
                                       bool allowDirectoryMerge,
                                       const CancelProbe& checkCancel,
                                       MoveCommitResult* commitResultOut,
                                       MoveMetadataMetrics* moveMetrics,
                                       const MoveDestinationLookupHint* destinationHint,
                                       const MoveDiscoveryReporter& reportDiscovery) noexcept
{
    if (commitResultOut)
    {
        *commitResultOut = {};
    }
    if (! OrdinalString::EqualsNoCase(sourceContext.connectionName, destinationContext.connectionName) ||
        ! OrdinalString::EqualsNoCase(sourceContext.driveId, destinationContext.driveId))
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    const std::wstring normalizedSource      = TrimTrailingSlashPreserveRoot(NormalizePluginPath(sourcePath));
    const std::wstring normalizedDestination = TrimTrailingSlashPreserveRoot(NormalizePluginPath(destinationPath));
    const bool samePathIdentity              = OrdinalString::EqualsNoCase(normalizedSource, normalizedDestination);
    if (! samePathIdentity && IsSameOrDescendantPath(normalizedSource, normalizedDestination))
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_PARAMETER);
    }

    ItemMetadata sourceItem{};
    HRESULT hr = GetItemMetadata(fs, sourceContext, normalizedSource, false, sourceItem, moveMetrics);
    if (FAILED(hr))
    {
        return hr;
    }
    if (reportDiscovery)
    {
        // The item this move relocates, known before anything changes. A folder moved whole is one
        // directory and none of its descendants; a merge below reports each child it visits.
        reportDiscovery(sourceItem.isFolder, sourceItem.sizeBytes);
    }

    std::wstring sourceParentPath;
    std::wstring sourceLeafName;
    hr = SplitParentAndLeaf(normalizedSource, sourceParentPath, sourceLeafName);
    if (FAILED(hr))
    {
        return hr;
    }

    ItemMetadata sourceParent{};
    hr = EnsureParentMetadata(fs, sourceContext, sourceParentPath, sourceParent, moveMetrics);
    if (FAILED(hr))
    {
        return hr;
    }

    std::wstring destinationParentPath;
    std::wstring destinationName;
    hr = SplitParentAndLeaf(normalizedDestination, destinationParentPath, destinationName);
    if (FAILED(hr))
    {
        return hr;
    }

    std::wstring backupItemId;
    ItemMetadata existingDestination{};
    bool useDestinationHint = destinationHint != nullptr;
#if defined(ENABLE_TESTS)
    useDestinationHint = useDestinationHint && ! g_forceLegacyMicrosoftDriveMergeDestinationRefetch;
#endif
    if (useDestinationHint)
    {
        if (destinationHint->state == MoveDestinationLookupState::Present)
        {
            if (destinationHint->item.id.empty())
            {
                return E_INVALIDARG;
            }
            existingDestination = destinationHint->item;
            hr                  = S_OK;
        }
        else
        {
            hr = HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND);
        }
    }
    else
    {
        hr = GetItemMetadata(fs, destinationContext, normalizedDestination, false, existingDestination, moveMetrics);
    }
    if (SUCCEEDED(hr))
    {
        const bool destinationIsSource = OrdinalString::EqualsNoCase(existingDestination.id, sourceItem.id);
        if (destinationIsSource && normalizedSource == normalizedDestination)
        {
            return S_OK;
        }

        if (! destinationIsSource && allowDirectoryMerge && sourceItem.isFolder && existingDestination.isFolder)
        {
            // Directory-onto-directory MERGES (normative rule): folder existence is never an
            // overwrite conflict; only per-child collisions prompt.
            bool anySkipped        = false;
            bool subtreeFullyMoved = false;
            hr                     = MergeMoveFolderIntoExisting(fs,
                                                                 sourceContext,
                                                                 destinationContext,
                                                                 normalizedSource,
                                                                 normalizedDestination,
                                                                 flags,
                                                                 reportIssue,
                                                                 checkCancel,
                                                                 anySkipped,
                                                                 subtreeFullyMoved,
                                                                 moveMetrics,
                                                                 reportDiscovery);
            if (FAILED(hr))
            {
                return hr;
            }
            return anySkipped ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : S_OK;
        }

        if (! destinationIsSource && (! allowDirectoryMerge || (flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) == 0))
        {
            // Rename has no expected-occupant replacement contract. An observed collision
            // returns before any backup or primary PATCH, even with the legacy overwrite flag.
            if (! allowDirectoryMerge && commitResultOut != nullptr)
                commitResultOut->observedRenameCollision = true;
            return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
        }

        if (! destinationIsSource)
        {
            hr = PrepareOverwriteBackup(fs, destinationContext, existingDestination, normalizedDestination, destinationParentPath, backupItemId, moveMetrics);
            if (FAILED(hr))
            {
                return hr;
            }
        }
    }
    else if (! IsNotFoundStatus(hr))
    {
        return hr;
    }

    ItemMetadata destinationParent{};
    hr = EnsureParentMetadata(fs, destinationContext, destinationParentPath, destinationParent, moveMetrics);
    if (FAILED(hr))
    {
        if (! backupItemId.empty())
        {
            const HRESULT restoreHr = MoveItemById(fs, destinationContext, backupItemId, destinationName, {}, false);
            if (commitResultOut)
            {
                commitResultOut->rollbackStatus = restoreHr;
            }
            return FAILED(restoreHr) ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : hr;
        }
        return hr;
    }

    const bool includeParent = ! OrdinalString::EqualsNoCase(destinationParent.id, sourceParent.id);
    if (checkCancel)
    {
        hr = checkCancel();
        if (FAILED(hr))
        {
            if (! backupItemId.empty())
            {
                const HRESULT restoreHr = MoveItemById(fs, destinationContext, backupItemId, destinationName, {}, false);
                if (commitResultOut)
                {
                    commitResultOut->rollbackStatus = restoreHr;
                }
                return FAILED(restoreHr) ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : hr;
            }
            return hr;
        }
    }
    const std::wstring_view expectedSourceRevision = allowDirectoryMerge ? std::wstring_view{} : std::wstring_view(sourceItem.eTag);
    hr = MoveItemById(fs, sourceContext, sourceItem.id, destinationName, destinationParent.id, includeParent, expectedSourceRevision);
    if (FAILED(hr))
    {
        if (! backupItemId.empty())
        {
            const HRESULT restoreHr = MoveItemById(fs, destinationContext, backupItemId, destinationName, {}, false);
            if (commitResultOut)
            {
                commitResultOut->rollbackStatus = restoreHr;
            }
            return FAILED(restoreHr) ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : hr;
        }
        return hr;
    }

    if (commitResultOut)
    {
        commitResultOut->primaryMutationCommitted = true;
    }

    if (! backupItemId.empty())
    {
        const HRESULT cleanupHr = DeleteItemById(fs, destinationContext, backupItemId);
        if (FAILED(cleanupHr))
        {
            if (commitResultOut)
            {
                commitResultOut->cleanupStatus = cleanupHr;
            }
            Debug::Warning(L"Microsoft Drive: move committed but overwrite-backup cleanup remains pending. hr=0x{:08X}.",
                           static_cast<unsigned long>(cleanupHr));
            return S_OK;
        }
    }

    return S_OK;
}

[[nodiscard]] uint64_t ComputeUploadChunkSizeBytes(const FileSystemMicrosoftDrive::Settings& settings) noexcept
{
    uint64_t chunkBytes = static_cast<uint64_t>(settings.uploadChunkMiB) * 1024ull * 1024ull;
    chunkBytes          = std::max<uint64_t>(chunkBytes, kGraphChunkAlignmentBytes);
    chunkBytes          = (chunkBytes / kGraphChunkAlignmentBytes) * kGraphChunkAlignmentBytes;
    return chunkBytes == 0 ? kGraphChunkAlignmentBytes : chunkBytes;
}

[[nodiscard]] bool IsNotFoundStatus(HRESULT hr) noexcept
{
    return hr == HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND) || hr == HRESULT_FROM_WIN32(ERROR_PATH_NOT_FOUND);
}

[[nodiscard]] HRESULT CheckShouldCancel(const FileSystemOptions* options, IFileSystemCallback* callback, void* cookie, bool& cancelledOut) noexcept
{
    cancelledOut                     = false;
    const HRESULT operationControlHr = FileSystemCheckOperationControl(options);
    if (FAILED(operationControlHr))
    {
        return operationControlHr;
    }
    if (! callback)
    {
        return S_OK;
    }

    BOOL cancel      = FALSE;
    const HRESULT hr = callback->FileSystemShouldCancel(&cancel, cookie);
    if (FAILED(hr))
    {
        return hr;
    }

    cancelledOut = cancel == TRUE;
    return S_OK;
}

[[nodiscard]] HRESULT ReportItemResult(IFileSystemCallback* callback,
                                       FileSystemOperation operationType,
                                       unsigned long totalItems,
                                       unsigned long completedItems,
                                       unsigned long itemIndex,
                                       const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       HRESULT status,
                                       const FileSystemOptions* options,
                                       void* cookie,
                                       const FileSystemItemMutationResult* mutationResult = nullptr) noexcept
{
    if (! callback)
    {
        return S_OK;
    }

    auto* mutableOptions = const_cast<FileSystemOptions*>(options);
    HRESULT hr = callback->FileSystemProgress(operationType, totalItems, completedItems, 0, 0, sourcePath, destinationPath, 0, 0, mutableOptions, 0, cookie);
    if (FAILED(hr))
    {
        return hr;
    }

    return callback->FileSystemItemCompleted(operationType, itemIndex, sourcePath, destinationPath, status, mutationResult, mutableOptions, cookie);
}

[[nodiscard]] bool TryParseUnsignedDecimal(std::wstring_view text, uint64_t& value) noexcept
{
    value = 0u;
    if (text.empty())
    {
        return false;
    }
    for (const wchar_t character : text)
    {
        if (character < L'0' || character > L'9')
        {
            return false;
        }
        const uint64_t digit = static_cast<uint64_t>(character - L'0');
        if (value > ((std::numeric_limits<uint64_t>::max)() - digit) / 10u)
        {
            return false;
        }
        value = value * 10u + digit;
    }
    return true;
}

[[nodiscard]] bool TryParseContentRange(std::wstring_view text, uint64_t& start, uint64_t& end, uint64_t& total) noexcept
{
    constexpr std::wstring_view prefix = L"bytes ";
    if (text.size() <= prefix.size() || ! OrdinalString::StartsWithNoCase(text, prefix))
    {
        return false;
    }
    text.remove_prefix(prefix.size());
    const size_t dash  = text.find(L'-');
    const size_t slash = text.find(L'/');
    return dash != std::wstring_view::npos && slash != std::wstring_view::npos && dash != 0u && slash > dash + 1u && slash + 1u < text.size() &&
           TryParseUnsignedDecimal(text.substr(0u, dash), start) && TryParseUnsignedDecimal(text.substr(dash + 1u, slash - dash - 1u), end) &&
           TryParseUnsignedDecimal(text.substr(slash + 1u), total);
}

[[nodiscard]] HRESULT ValidateRangedDownloadResponse(const HttpResponse& response, uint64_t offset, uint64_t requestedBytes, uint64_t totalBytes) noexcept
{
    uint64_t contentLength = 0u;
    if (! TryParseUnsignedDecimal(response.contentLength, contentLength) || contentLength != requestedBytes || response.body.size() != requestedBytes)
    {
        return HRESULT_FROM_WIN32(ERROR_READ_FAULT);
    }
    if (response.statusCode == 200u)
    {
        return offset == 0u && requestedBytes == totalBytes && response.contentRange.empty() ? S_OK : HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    if (response.statusCode != 206u || requestedBytes == 0u)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    uint64_t actualStart       = 0u;
    uint64_t actualEnd         = 0u;
    uint64_t actualTotal       = 0u;
    const uint64_t expectedEnd = offset + requestedBytes - 1u;
    return TryParseContentRange(response.contentRange, actualStart, actualEnd, actualTotal) && actualStart == offset && actualEnd == expectedEnd &&
                   actualTotal == totalBytes
               ? S_OK
               : HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
}

[[nodiscard]] HRESULT AddSeekOffset(uint64_t base, __int64 offset, uint64_t& result) noexcept
{
    result = 0u;
    if (offset >= 0)
    {
        const uint64_t magnitude = static_cast<uint64_t>(offset);
        if (base > (std::numeric_limits<uint64_t>::max)() - magnitude)
        {
            return HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW);
        }
        result = base + magnitude;
        return S_OK;
    }

    const uint64_t magnitude = static_cast<uint64_t>(-(offset + 1)) + 1u;
    if (base < magnitude)
    {
        return HRESULT_FROM_WIN32(ERROR_NEGATIVE_SEEK);
    }
    result = base - magnitude;
    return S_OK;
}

class MicrosoftDriveRangedFileReader final : public IFileReader
{
public:
    MicrosoftDriveRangedFileReader(FileSystemMicrosoftDrive& fileSystem,
                                   DriveContext context,
                                   std::wstring drivePath,
                                   uint64_t sizeBytes,
                                   std::wstring downloadUrl,
                                   std::wstring eTag) noexcept
        : _fileSystem(&fileSystem),
          _context(std::move(context)),
          _drivePath(std::move(drivePath)),
          _sizeBytes(sizeBytes),
          _downloadUrl(std::move(downloadUrl)),
          _eTag(std::move(eTag)),
          _settings(fileSystem.SnapshotSettings())
    {
    }

    MicrosoftDriveRangedFileReader(const MicrosoftDriveRangedFileReader&)            = delete;
    MicrosoftDriveRangedFileReader(MicrosoftDriveRangedFileReader&&)                 = delete;
    MicrosoftDriveRangedFileReader& operator=(const MicrosoftDriveRangedFileReader&) = delete;
    MicrosoftDriveRangedFileReader& operator=(MicrosoftDriveRangedFileReader&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (! ppvObject)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileReader))
        {
            *ppvObject = static_cast<IFileReader*>(this);
            AddRef();
            return S_OK;
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (result == 0)
        {
            delete this;
        }
        return result;
    }

    HRESULT STDMETHODCALLTYPE GetSize(uint64_t* sizeBytes) noexcept override
    {
        if (! sizeBytes)
        {
            return E_POINTER;
        }

        *sizeBytes = _sizeBytes;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Seek(__int64 offset, unsigned long origin, uint64_t* newPosition) noexcept override
    {
        if (! newPosition)
        {
            return E_POINTER;
        }

        *newPosition = 0;

        uint64_t base = 0;
        switch (origin)
        {
            case FILE_BEGIN: base = 0; break;
            case FILE_CURRENT: base = _position; break;
            case FILE_END: base = _sizeBytes; break;
            default: return E_INVALIDARG;
        }

        uint64_t next       = 0u;
        const HRESULT addHr = AddSeekOffset(base, offset, next);
        if (FAILED(addHr))
        {
            return addHr;
        }

        _position    = next;
        *newPosition = _position;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Read(void* buffer, unsigned long bytesToRead, unsigned long* bytesRead) noexcept override
    {
        if (! bytesRead)
        {
            return E_POINTER;
        }

        *bytesRead = 0;
        if (bytesToRead == 0)
        {
            return S_OK;
        }
        if (! buffer)
        {
            return E_POINTER;
        }

        auto* output            = static_cast<std::byte*>(buffer);
        unsigned long totalRead = 0;
        while (totalRead < bytesToRead && _position < _sizeBytes)
        {
            const uint64_t cacheEnd = _cacheOffset + static_cast<uint64_t>(_cache.size());
            if (_cache.empty() || _position < _cacheOffset || _position >= cacheEnd)
            {
                const HRESULT hr = FetchRange(_position, bytesToRead - totalRead);
                if (FAILED(hr))
                {
                    return hr;
                }

                if (_cache.empty())
                {
                    break;
                }
            }

            const size_t cacheIndex = static_cast<size_t>(_position - _cacheOffset);
            if (cacheIndex >= _cache.size())
            {
                return HRESULT_FROM_WIN32(ERROR_READ_FAULT);
            }

            const size_t available = _cache.size() - cacheIndex;
            const size_t toCopy    = std::min<size_t>(available, bytesToRead - totalRead);
            memcpy(output + totalRead, _cache.data() + cacheIndex, toCopy);
            totalRead += static_cast<unsigned long>(toCopy);
            _position += static_cast<uint64_t>(toCopy);
        }

        *bytesRead = totalRead;
        return S_OK;
    }

private:
    ~MicrosoftDriveRangedFileReader() = default;

    [[nodiscard]] HRESULT RefreshDownloadUrl() noexcept
    {
        ItemMetadata item{};
        const HRESULT hr = GetItemMetadata(*_fileSystem, _context, _drivePath, true, item);
        if (FAILED(hr))
        {
            Debug::Warning(L"Microsoft Drive: failed to refresh download URL. connection='{}' drivePath='{}' hr=0x{:08X}",
                           _context.connectionName,
                           _drivePath,
                           static_cast<unsigned long>(hr));
            return hr;
        }

        if (item.isFolder)
        {
            return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
        }

        if (! _eTag.empty() && ! item.eTag.empty() && _eTag != item.eTag)
        {
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        }
        if (item.sizeBytes != _sizeBytes)
        {
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        }
        _downloadUrl = std::move(item.downloadUrl);
        if (_downloadUrl.empty())
        {
            Debug::Warning(L"Microsoft Drive: metadata response did not contain download URL. connection='{}' drivePath='{}' itemId='{}'",
                           _context.connectionName,
                           _drivePath,
                           item.id.empty() ? std::wstring_view(L"<none>") : std::wstring_view(item.id));
        }
        return _downloadUrl.empty() ? HRESULT_FROM_WIN32(ERROR_INVALID_DATA) : S_OK;
    }

    [[nodiscard]] HRESULT FetchRange(uint64_t offset, unsigned long minimumBytes) noexcept
    {
        _cache.clear();

        if (offset >= _sizeBytes)
        {
            _cacheOffset = offset;
            return S_OK;
        }

        uint64_t chunkBytes = std::max<uint64_t>(minimumBytes, 256ull * 1024ull);
        chunkBytes          = std::min<uint64_t>(chunkBytes, 16ull * 1024ull * 1024ull);
        chunkBytes          = std::min<uint64_t>(chunkBytes, _sizeBytes - offset);

        for (int attempt = 0; attempt < 2; ++attempt)
        {
            HRESULT hr = _downloadUrl.empty() ? RefreshDownloadUrl() : S_OK;
            if (FAILED(hr))
            {
                return hr;
            }

            const uint64_t endOffset                = offset + chunkBytes - 1ull;
            const std::array<HttpHeader, 3> headers = {
                HttpHeader{L"Accept", L"application/octet-stream"},
                HttpHeader{L"Range", std::format(L"bytes={}-{}", offset, endOffset)},
                HttpHeader{L"If-Match", _eTag},
            };
            const std::span<const HttpHeader> requestHeaders(headers.data(), _eTag.empty() ? 2u : headers.size());

            HttpResponse response{};
            hr = SendHttpRequest(
                _settings, L"GET", _downloadUrl, nullptr, requestHeaders, nullptr, 0, nullptr, true, false, response, static_cast<size_t>(chunkBytes));
            if (FAILED(hr))
            {
                Debug::Warning(L"Microsoft Drive: ranged download request failed. connection='{}' drivePath='{}' offset={} bytes={} hr=0x{:08X}",
                               _context.connectionName,
                               _drivePath,
                               offset,
                               chunkBytes,
                               static_cast<unsigned long>(hr));
                return hr;
            }

            if ((response.statusCode == 401u || response.statusCode == 403u) && attempt == 0)
            {
                _downloadUrl.clear();
                continue;
            }

            if (response.statusCode != 200u && response.statusCode != 206u)
            {
                Debug::Warning(
                    L"Microsoft Drive: ranged download returned unexpected status. connection='{}' drivePath='{}' offset={} bytes={} status={} requestId='{}'",
                    _context.connectionName,
                    _drivePath,
                    offset,
                    chunkBytes,
                    response.statusCode,
                    response.requestId.empty() ? std::wstring_view(L"<none>") : std::wstring_view(response.requestId));
                return HresultFromGraphError(response.statusCode, response.body);
            }

            hr = ValidateRangedDownloadResponse(response, offset, chunkBytes, _sizeBytes);
            if (FAILED(hr))
            {
                return hr;
            }
            _cacheOffset = offset;
            _cache.resize(response.body.size());
            if (! response.body.empty())
            {
                memcpy(_cache.data(), response.body.data(), response.body.size());
            }
            return S_OK;
        }

        return HRESULT_FROM_WIN32(ERROR_READ_FAULT);
    }

    std::atomic_ulong _refCount{1};
    wil::com_ptr<FileSystemMicrosoftDrive> _fileSystem;
    DriveContext _context;
    std::wstring _drivePath;
    uint64_t _position    = 0;
    uint64_t _sizeBytes   = 0;
    uint64_t _cacheOffset = 0;
    std::wstring _downloadUrl;
    std::wstring _eTag;
    FileSystemMicrosoftDrive::Settings _settings;
    std::vector<std::byte> _cache;
};

class MicrosoftDriveFileWriter final : public IFileWriter,
                                       public IFileWriterExpectedSize,
                                       public IFileWriterCommitSizeProof,
                                       public IFileWriterExpectedReplacement,
                                       public IFileWriterContentProof
{
public:
    MicrosoftDriveFileWriter(FileSystemMicrosoftDrive& fileSystem, std::wstring destinationPath, FileSystemFlags flags, wil::unique_hfile tempFile) noexcept
        : _fileSystem(&fileSystem),
          _destinationPath(std::move(destinationPath)),
          _flags(flags),
          _tempFile(std::move(tempFile))
    {
    }

    MicrosoftDriveFileWriter(const MicrosoftDriveFileWriter&)            = delete;
    MicrosoftDriveFileWriter(MicrosoftDriveFileWriter&&)                 = delete;
    MicrosoftDriveFileWriter& operator=(const MicrosoftDriveFileWriter&) = delete;
    MicrosoftDriveFileWriter& operator=(MicrosoftDriveFileWriter&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (! ppvObject)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileWriter))
        {
            *ppvObject = static_cast<IFileWriter*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileWriterExpectedSize))
        {
            *ppvObject = static_cast<IFileWriterExpectedSize*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileWriterCommitSizeProof))
        {
            *ppvObject = static_cast<IFileWriterCommitSizeProof*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileWriterExpectedReplacement))
        {
            *ppvObject = static_cast<IFileWriterExpectedReplacement*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileWriterContentProof))
        {
            *ppvObject = static_cast<IFileWriterContentProof*>(this);
            AddRef();
            return S_OK;
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (result == 0)
        {
            delete this;
        }
        return result;
    }

    HRESULT STDMETHODCALLTYPE GetPosition(uint64_t* positionBytes) noexcept override
    {
        if (! positionBytes)
        {
            return E_POINTER;
        }

        *positionBytes = _position;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE SetExpectedSize(uint64_t sizeBytes) noexcept override
    {
        if (FAILED(_failureStatus))
            return _failureStatus;
        if (_committed || _position != 0u || (_hasExpectedSize && sizeBytes != _expectedSize))
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
        }

        _expectedSize    = sizeBytes;
        _hasExpectedSize = true;
        if (sizeBytes != 0u)
        {
            // A known non-empty size lets Write stream through a Graph upload session. Closing
            // the delete-on-close fallback here keeps temporary-disk use at zero for bridge copies.
            _tempFile.reset();
            _streaming = true;
        }
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetCommittedSize(uint64_t* sizeBytes) noexcept override
    {
        if (! sizeBytes)
        {
            return E_POINTER;
        }

        *sizeBytes = 0u;
        if (! _committed)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
        }

        *sizeBytes = _publishedItem.sizeBytes;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Write(const void* buffer, unsigned long bytesToWrite, unsigned long* bytesWritten) noexcept override
    {
        if (! bytesWritten)
        {
            return E_POINTER;
        }

        *bytesWritten = 0;

        if (_committed)
        {
            return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
        }
        if (FAILED(_failureStatus))
            return _failureStatus;
        if (bytesToWrite == 0)
        {
            return S_OK;
        }
        if (! buffer)
        {
            return E_POINTER;
        }
        if (_hasExpectedSize && (_position > _expectedSize || bytesToWrite > _expectedSize - _position))
        {
            _failureStatus = HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            return _failureStatus;
        }
        if (_streaming)
        {
            _failureStatus = WriteStreaming(buffer, bytesToWrite, bytesWritten);
            return _failureStatus;
        }
        if (! _tempFile)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_HANDLE);
        }

        DWORD written = 0;
        if (WriteFile(_tempFile.get(), buffer, bytesToWrite, &written, nullptr) == 0)
        {
            _failureStatus = HRESULT_FROM_WIN32(GetLastError());
            return _failureStatus;
        }

        _position += static_cast<uint64_t>(written);
        *bytesWritten  = written;
        _failureStatus = written == bytesToWrite ? S_OK : HRESULT_FROM_WIN32(ERROR_WRITE_FAULT);
        return _failureStatus;
    }

    HRESULT STDMETHODCALLTYPE Commit() noexcept override;

    // The basic writer approval cannot bind an upload to the observed item through
    // final publication. Refuse the request before accepting any content.
    HRESULT STDMETHODCALLTYPE SetExpectedReplacement(const FileSystemBasicInformation* expected) noexcept override
    {
        if (! expected || expected->sizeBytes < sizeof(FileSystemBasicInformation))
        {
            return E_INVALIDARG;
        }
        if ((_flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) == 0 || _committed || _position != 0u)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
        }
        _failureStatus = expected->lastWriteTime == 0 ? HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) : HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        return _failureStatus;
    }

private:
    ~MicrosoftDriveFileWriter()
    {
        if (_committed || _publicationIndeterminate || _uploadUrl.empty())
        {
            return;
        }

        // A private upload session can still be cleaned up after its owning transfer was canceled.
        const auto* operationOptions = t_graphOperationOptions;
        t_graphOperationOptions      = nullptr;
        const auto restoreOptions    = wil::scope_exit([&]() noexcept { t_graphOperationOptions = operationOptions; });
        HttpResponse response{};
        const HRESULT hr = SendPreauthenticatedUploadRequest(_uploadSettings, L"DELETE", _uploadUrl, {}, nullptr, 0u, false, response);
        if (FAILED(hr) || (response.statusCode < 200u || response.statusCode >= 300u) && response.statusCode != 404u)
        {
            Debug::Warning(L"Microsoft Drive: upload-session cleanup failed. destination='{}' hr=0x{:08X} status={}.",
                           _destinationPath,
                           static_cast<unsigned long>(hr),
                           response.statusCode);
        }
    }

    [[nodiscard]] HRESULT InitializeStreamingUpload() noexcept;
    // R3-2: Graph reports file.hashes for the item it stored; the host hashes the streamed bytes
    // with the declared algorithms and compares the one the drive returned.
    HRESULT STDMETHODCALLTYPE GetContentProofAlgorithms(uint32_t* algorithmMask) noexcept override
    {
        if (algorithmMask == nullptr)
        {
            return E_POINTER;
        }
        *algorithmMask =
            (1u << FILESYSTEM_CONTENT_PROOF_SHA256_256) | (1u << FILESYSTEM_CONTENT_PROOF_SHA1_160) | (1u << FILESYSTEM_CONTENT_PROOF_QUICKXOR_160);
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetCommittedContentProof(FileSystemContentProof* proof) noexcept override
    {
        if (proof == nullptr)
        {
            return E_POINTER;
        }
        if (! _committed)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
        }
        struct Candidate
        {
            FileSystemContentProofAlgorithm algorithm;
            const std::string* base64;
        };
        const Candidate candidates[] = {{FILESYSTEM_CONTENT_PROOF_SHA256_256, &_publishedItem.sha256HashBase64},
                                        {FILESYSTEM_CONTENT_PROOF_SHA1_160, &_publishedItem.sha1HashBase64},
                                        {FILESYSTEM_CONTENT_PROOF_QUICKXOR_160, &_publishedItem.quickXorHashBase64}};
        for (const Candidate& candidate : candidates)
        {
            std::vector<std::byte> digest;
            if (candidate.base64->empty() || ! Common::Crypto::DecodeBase64Digest(*candidate.base64, digest) ||
                digest.size() != FileSystemContentProofDigestBytes(candidate.algorithm))
            {
                continue;
            }
            uint64_t committedBytes = 0u;
            RETURN_IF_FAILED(GetCommittedSize(&committedBytes));
            *proof                  = {};
            proof->sizeBytes        = sizeof(*proof);
            proof->algorithm        = candidate.algorithm;
            proof->contentSizeBytes = committedBytes;
            std::memcpy(proof->digest, digest.data(), digest.size());
            return S_OK;
        }
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    [[nodiscard]] HRESULT FlushStreamingChunk() noexcept;
    [[nodiscard]] HRESULT SendUploadFragment(std::span<const std::byte> bytes, uint64_t startOffset, uint64_t totalBytes, uint64_t& nextOffset) noexcept;
    [[nodiscard]] HRESULT FinishPublicationResponse(HRESULT transportStatus,
                                                    const HttpResponse& response,
                                                    uint64_t expectedSize,
                                                    bool sessionFragment) noexcept;
    [[nodiscard]] HRESULT CommitValidated() noexcept;
    [[nodiscard]] HRESULT WriteStreaming(const void* buffer, unsigned long bytesToWrite, unsigned long* bytesWritten) noexcept;
    [[nodiscard]] HRESULT UploadSimple(const DriveContext& context, std::wstring_view drivePath, uint64_t fileSize, bool allowOverwrite) noexcept;
    [[nodiscard]] HRESULT UploadWithSession(const DriveContext& context, std::wstring_view drivePath, uint64_t fileSize, bool allowOverwrite) noexcept;

    std::atomic_ulong _refCount{1};
    wil::com_ptr<FileSystemMicrosoftDrive> _fileSystem;
    std::wstring _destinationPath;
    FileSystemFlags _flags = FILESYSTEM_FLAG_NONE;
    wil::unique_hfile _tempFile;
    uint64_t _position      = 0;
    uint64_t _expectedSize  = 0;
    uint64_t _uploadedBytes = 0;
    FileSystemMicrosoftDrive::Settings _uploadSettings;
    ValidatedPreauthenticatedUploadUrl _uploadUrl;
    std::vector<std::byte> _uploadBuffer;
    size_t _uploadChunkBytes = 0;
    HRESULT _failureStatus   = S_OK;
    bool _hasExpectedSize    = false;
    bool _streaming          = false;
    ItemMetadata _publishedItem; // R3-2: the item Graph returned for the published content
    bool _streamInitialized        = false;
    bool _publicationIndeterminate = false;
    bool _committed                = false;
};

} // namespace FsMs

using namespace FsMs;

FileSystemMicrosoftDrive::FileSystemMicrosoftDrive(FileSystemMicrosoftDriveMode mode, IHost* host) : _mode(mode)
{
    switch (_mode)
    {
        case FileSystemMicrosoftDriveMode::OneDrivePersonal:
            _metaData.id          = kPluginIdOneDrivePersonal;
            _metaData.shortId     = kPluginShortIdOneDrivePersonal;
            _metaData.name        = LocalizedPluginName(FileSystemMicrosoftDriveMode::OneDrivePersonal);
            _metaData.description = LocalizedPluginDescription(FileSystemMicrosoftDriveMode::OneDrivePersonal);
            break;
        case FileSystemMicrosoftDriveMode::OneDriveBusiness:
            _metaData.id          = kPluginIdOneDriveBusiness;
            _metaData.shortId     = kPluginShortIdOneDriveBusiness;
            _metaData.name        = LocalizedPluginName(FileSystemMicrosoftDriveMode::OneDriveBusiness);
            _metaData.description = LocalizedPluginDescription(FileSystemMicrosoftDriveMode::OneDriveBusiness);
            break;
        case FileSystemMicrosoftDriveMode::SharePoint:
            _metaData.id          = kPluginIdSharePoint;
            _metaData.shortId     = kPluginShortIdSharePoint;
            _metaData.name        = LocalizedPluginName(FileSystemMicrosoftDriveMode::SharePoint);
            _metaData.description = LocalizedPluginDescription(FileSystemMicrosoftDriveMode::SharePoint);
            break;
    }

    _metaData.author  = kPluginAuthor;
    _metaData.version = kPluginVersion;

    _configurationJsonStorage[0] = "{}";
    _configurationJsonStorage[1] = "{}";
    _propertiesJson              = "{}";
    _driveFileSystem             = _metaData.shortId ? _metaData.shortId : L"";

    if (host)
    {
        static_cast<void>(host->QueryInterface(__uuidof(IHostAlerts), _hostAlerts.put_void()));
        static_cast<void>(host->QueryInterface(__uuidof(IHostConnections), _hostConnections.put_void()));
    }
}

FileSystemMicrosoftDrive::~FileSystemMicrosoftDrive()
{
    std::lock_guard lock(_stateMutex);
    for (auto& [key, token] : _tokenCacheByConnectionName)
    {
        SecureClear(token.accessToken);
    }
    _tokenCacheByConnectionName.clear();
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::QueryInterface(REFIID riid, void** ppvObject) noexcept
{
    if (! ppvObject)
    {
        return E_POINTER;
    }

    if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileSystem))
    {
        *ppvObject = static_cast<IFileSystem*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemPathCapabilities2))
    {
        *ppvObject = static_cast<IFileSystemPathCapabilities2*>(static_cast<IFileSystem*>(this));
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemRouteCapabilities))
    {
        *ppvObject = static_cast<IFileSystemRouteCapabilities*>(static_cast<FileSystemRouteCapabilitiesBase*>(this));
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemIO))
    {
        *ppvObject = static_cast<IFileSystemIO*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemProbedRename))
    {
        *ppvObject = static_cast<IFileSystemProbedRename*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemDirectoryOperations))
    {
        *ppvObject = static_cast<IFileSystemDirectoryOperations*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IFileSystemAtomicWriter))
    {
        *ppvObject = static_cast<IFileSystemAtomicWriter*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IInformations))
    {
        *ppvObject = static_cast<IInformations*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(INavigationMenu))
    {
        *ppvObject = static_cast<INavigationMenu*>(this);
        AddRef();
        return S_OK;
    }

    if (riid == __uuidof(IDriveInfo))
    {
        *ppvObject = static_cast<IDriveInfo*>(this);
        AddRef();
        return S_OK;
    }

    *ppvObject = nullptr;
    return E_NOINTERFACE;
}

ULONG STDMETHODCALLTYPE FileSystemMicrosoftDrive::AddRef() noexcept
{
    return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
}

ULONG STDMETHODCALLTYPE FileSystemMicrosoftDrive::Release() noexcept
{
    const ULONG result = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
    if (result == 0)
    {
        delete this;
    }
    return result;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetMetaData(const PluginMetaData** metaData) noexcept
{
    if (! metaData)
    {
        return E_POINTER;
    }

    *metaData = &_metaData;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetConfigurationSchema(const char** schemaJsonUtf8) noexcept
{
    if (! schemaJsonUtf8)
    {
        return E_POINTER;
    }

    *schemaJsonUtf8 = StaticConfigurationSchema(_mode);
    return S_OK;
}

const char* GetFileSystemMicrosoftDriveStaticConfigurationSchema(FileSystemMicrosoftDriveMode mode) noexcept
{
    return FileSystemMicrosoftDrive::StaticConfigurationSchema(mode);
}

const char* FileSystemMicrosoftDrive::StaticConfigurationSchema(FileSystemMicrosoftDriveMode mode) noexcept
{
    static_cast<void>(mode);
    return kSchemaJson;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::SetConfiguration(const char* configurationJsonUtf8) noexcept
{
    Settings nextSettings{};
    std::string nextConfiguration = "{}";
    if (configurationJsonUtf8 != nullptr && configurationJsonUtf8[0] != '\0')
    {
        nextConfiguration                   = configurationJsonUtf8;
        Common::Json::ObjectDocument parsed = Common::Json::ParseObjectDocument(nextConfiguration, YYJSON_READ_JSON5 | YYJSON_READ_ALLOW_BOM);
        if (! parsed)
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        }

        yyjson_val* root = parsed.root;
        if (const auto value = TryGetJsonString(root, "clientId"); value.has_value())
        {
            nextSettings.clientId = value.value();
        }
        if (const auto value = TryGetJsonUInt(root, "connectTimeoutMs"); value.has_value() && value.value() >= 1u)
        {
            nextSettings.connectTimeoutMs = static_cast<uint32_t>((std::min)(value.value(), 600'000ull));
        }
        if (const auto value = TryGetJsonUInt(root, "requestTimeoutMs"); value.has_value() && value.value() >= 1u)
        {
            nextSettings.requestTimeoutMs = static_cast<uint32_t>((std::min)(value.value(), 600'000ull));
        }
        if (const auto value = TryGetJsonUInt(root, "pageSize"); value.has_value() && value.value() >= 1u)
        {
            nextSettings.pageSize = static_cast<uint32_t>((std::min)(value.value(), 999ull));
        }
        if (const auto value = TryGetJsonUInt(root, "uploadChunkMiB"); value.has_value() && value.value() >= 1u)
        {
            nextSettings.uploadChunkMiB = static_cast<uint32_t>((std::min)(value.value(), 32ull));
        }
    }

    std::lock_guard lock(_stateMutex);
    for (auto& [key, token] : _tokenCacheByConnectionName)
    {
        SecureClear(token.accessToken);
    }
    _tokenCacheByConnectionName.clear();
    _driveCacheByConnectionName.clear();
    _settings = std::move(nextSettings);

    const size_t nextIndex               = 1u - _configurationJsonIndex;
    _configurationJsonStorage[nextIndex] = std::move(nextConfiguration);
    _configurationJsonIndex              = nextIndex;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetConfiguration(const char** configurationJsonUtf8) noexcept
{
    if (! configurationJsonUtf8)
    {
        return E_POINTER;
    }

    std::lock_guard lock(_stateMutex);
    *configurationJsonUtf8 = _configurationJsonStorage[_configurationJsonIndex].c_str();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::SomethingToSave(BOOL* pSomethingToSave) noexcept
{
    if (! pSomethingToSave)
    {
        return E_POINTER;
    }

    std::lock_guard lock(_stateMutex);
    const auto& config = _configurationJsonStorage[_configurationJsonIndex];
    *pSomethingToSave  = (! config.empty() && config != "{}") ? TRUE : FALSE;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetMenuItems(const NavigationMenuItem** items, unsigned int* count) noexcept
{
    if (! items || ! count)
    {
        return E_POINTER;
    }

    static NavigationMenuItem menuItems[3]{};
    menuItems[0].flags     = NAV_MENU_ITEM_FLAG_HEADER;
    menuItems[0].label     = _metaData.name;
    menuItems[0].path      = nullptr;
    menuItems[0].iconPath  = nullptr;
    menuItems[0].commandId = 0;

    menuItems[1].flags     = NAV_MENU_ITEM_FLAG_SEPARATOR;
    menuItems[1].label     = nullptr;
    menuItems[1].path      = nullptr;
    menuItems[1].iconPath  = nullptr;
    menuItems[1].commandId = 0;

    menuItems[2].flags     = NAV_MENU_ITEM_FLAG_NONE;
    menuItems[2].label     = L"/";
    menuItems[2].path      = L"/";
    menuItems[2].iconPath  = nullptr;
    menuItems[2].commandId = 0;

    *items = menuItems;
    *count = static_cast<unsigned int>(std::size(menuItems));
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::ExecuteMenuCommand([[maybe_unused]] unsigned int commandId) noexcept
{
    return E_NOTIMPL;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::SetCallback(INavigationMenuCallback* callback, void* cookie) noexcept
{
    _navigationMenuCallbackState.Set(callback, cookie);
    return S_OK;
}

bool FileSystemMicrosoftDrive::TryCaptureNavigationMenuCallback(NavigationMenuCallbackSnapshot& snapshot) noexcept
{
    return _navigationMenuCallbackState.TryCapture(snapshot);
}

HRESULT FileSystemMicrosoftDrive::InvokeNavigationMenuCallback(const NavigationMenuCallbackSnapshot& snapshot, const wchar_t* path) noexcept
{
    INavigationMenuCallback* callback = nullptr;
    void* cookie                      = nullptr;
    if (! _navigationMenuCallbackState.TryEnter(snapshot, callback, cookie))
    {
        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
    }

    auto finishInvoke = wil::scope_exit([this]() noexcept { _navigationMenuCallbackState.FinishInvoke(); });
    return callback->NavigationMenuRequestNavigate(path, cookie);
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetDriveInfo(const wchar_t* path, DriveInfo* info) noexcept
{
    if (! info)
    {
        return E_POINTER;
    }

    const wchar_t* scheme    = _metaData.shortId ? _metaData.shortId : L"";
    std::wstring displayName = std::format(L"{}:/", scheme);
    std::wstring volumeLabel;

    if (path && path[0] != L'\0')
    {
        ConnectionProfileInfo profile{};
        std::wstring connectionName;
        std::wstring drivePath;
        if (SUCCEEDED(ResolveConnectionFromPluginPath(_mode, GetHostConnections(), path, profile, connectionName, drivePath)))
        {
            std::wstring siteId;
            std::wstring driveId;
            std::wstring cachedDisplayName;
            std::wstring cachedVolumeLabel;
            std::wstring cachedWebUrl;
            if (TryGetCachedDrive(connectionName, siteId, driveId, cachedDisplayName, cachedVolumeLabel, cachedWebUrl) && ! cachedDisplayName.empty())
            {
                displayName = cachedDisplayName;
                volumeLabel = cachedVolumeLabel;
            }
            else
            {
                displayName = std::format(L"{}://{}", scheme, connectionName);
            }

            if (! drivePath.empty() && drivePath != L"/")
            {
                displayName.append(drivePath);
            }
        }
    }

    {
        std::lock_guard lock(_stateMutex);
        _driveDisplayName = std::move(displayName);
        _driveVolumeLabel = std::move(volumeLabel);

        info->flags = static_cast<DriveInfoFlags>(DRIVE_INFO_FLAG_HAS_DISPLAY_NAME | DRIVE_INFO_FLAG_HAS_FILE_SYSTEM);
        if (! _driveVolumeLabel.empty())
        {
            info->flags = static_cast<DriveInfoFlags>(info->flags | DRIVE_INFO_FLAG_HAS_VOLUME_LABEL);
        }

        info->displayName = _driveDisplayName.empty() ? nullptr : _driveDisplayName.c_str();
        info->volumeLabel = _driveVolumeLabel.empty() ? nullptr : _driveVolumeLabel.c_str();
        info->fileSystem  = _driveFileSystem.empty() ? nullptr : _driveFileSystem.c_str();
        info->totalBytes  = 0;
        info->freeBytes   = 0;
        info->usedBytes   = 0;
    }

    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetDriveMenuItems([[maybe_unused]] const wchar_t* path,
                                                                      const NavigationMenuItem** items,
                                                                      unsigned int* count) noexcept
{
    if (! items || ! count)
    {
        return E_POINTER;
    }

    *items = nullptr;
    *count = 0;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::ExecuteDriveMenuCommand([[maybe_unused]] unsigned int commandId,
                                                                            [[maybe_unused]] const wchar_t* path) noexcept
{
    return E_NOTIMPL;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppFilesInformation) noexcept
{
    if (! ppFilesInformation)
    {
        return E_POINTER;
    }

    *ppFilesInformation = nullptr;
    if (! path || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    DriveContext context{};
    HRESULT hr = BuildDriveContext(*this, path, context);
    if (FAILED(hr))
    {
        return hr;
    }

    const std::wstring normalizedDrivePath = TrimTrailingSlashPreserveRoot(NormalizePluginPath(context.drivePath));
    if (normalizedDrivePath != L"/")
    {
        ItemMetadata item{};
        hr = GetItemMetadata(*this, context, normalizedDrivePath, false, item);
        if (FAILED(hr))
        {
            return hr;
        }

        if (! item.isFolder)
        {
            return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
        }
    }

    std::vector<FilesInformationMicrosoftDrive::Entry> entries;
    hr = ListDirectory(*this, context, normalizedDrivePath, entries);
    if (FAILED(hr))
    {
        return hr;
    }

    auto* info = new (std::nothrow) FilesInformationMicrosoftDrive();
    if (! info)
    {
        return E_OUTOFMEMORY;
    }

    hr = info->BuildFromEntries(std::move(entries));
    if (FAILED(hr))
    {
        info->Release();
        return hr;
    }

    UpdateDriveInfoSnapshot(context.driveDisplayName, context.driveVolumeLabel);
    *ppFilesInformation = info;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::CopyItem([[maybe_unused]] const wchar_t* sourcePath,
                                                             [[maybe_unused]] const wchar_t* destinationPath,
                                                             [[maybe_unused]] FileSystemFlags flags,
                                                             const FileSystemOptions* options,
                                                             [[maybe_unused]] IFileSystemCallback* callback,
                                                             [[maybe_unused]] void* cookie) noexcept
{
    const GraphOperationOptionsScope operationOptionsScope(options);
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

namespace
{
// Shared core for MoveItem/MoveItems: drive contexts, caller-namespace conflict reporting and
// the merge-capable MoveOrRenameItem call. Item-result reporting stays with the caller so batch
// moves don't double-report per item.
HRESULT MoveSingleItemWithConflicts(FileSystemMicrosoftDrive& fs,
                                    const wchar_t* sourcePath,
                                    const wchar_t* destinationPath,
                                    FileSystemFlags flags,
                                    const FileSystemOptions* options,
                                    IFileSystemCallback* callback,
                                    void* cookie,
                                    MoveCommitResult* commitResultOut            = nullptr,
                                    const MoveDiscoveryReporter& reportDiscovery = {}) noexcept
{
    if (! sourcePath || ! destinationPath || sourcePath[0] == L'\0' || destinationPath[0] == L'\0')
    {
        return E_INVALIDARG;
    }
    if (! FileSystemOptionsHaveValidHeader(options) ||
        (options != nullptr && options->moveMode != FILESYSTEM_MOVE_DEFAULT && options->moveMode != FILESYSTEM_MOVE_NATIVE_ONLY))
    {
        return E_INVALIDARG;
    }

    DriveContext sourceContext{};
    HRESULT hr = BuildDriveContext(fs, sourcePath, sourceContext);
    if (FAILED(hr))
    {
        return hr;
    }

    DriveContext destinationContext{};
    hr = BuildDriveContext(fs, destinationPath, destinationContext);
    if (FAILED(hr))
    {
        return hr;
    }

    FileSystemOptions optionsState{};
    if (options != nullptr)
    {
        optionsState = *options;
    }
    optionsState.sizeBytes             = sizeof(FileSystemOptions);
    FileSystemOptions* callbackOptions = callback ? &optionsState : nullptr;

    const std::wstring sourceDriveRoot      = TrimTrailingSlashPreserveRoot(NormalizePluginPath(sourceContext.drivePath));
    const std::wstring destinationDriveRoot = TrimTrailingSlashPreserveRoot(NormalizePluginPath(destinationContext.drivePath));

    // Conflict prompts must name paths in the caller's namespace; merge children arrive in
    // drive-path form, so the suffix beyond the drive root is grafted onto the original path.
    const auto mapChildToOriginal =
        [](const std::wstring& originalRoot, const std::wstring& driveRoot, std::wstring_view childDrivePath) noexcept -> std::wstring
    {
        std::wstring display = originalRoot;
        if (childDrivePath.size() > driveRoot.size())
        {
            const std::wstring childPrefix(childDrivePath.substr(0, driveRoot.size()));
            if (OrdinalString::EqualsNoCase(childPrefix, driveRoot))
            {
                std::wstring_view suffix = childDrivePath.substr(driveRoot.size());
                while (! suffix.empty() && (suffix.front() == L'/' || suffix.front() == L'\\'))
                {
                    suffix.remove_prefix(1);
                }
                if (! suffix.empty())
                {
                    if (! display.empty() && display.back() != L'/' && display.back() != L'\\')
                    {
                        display.push_back(L'/');
                    }
                    display.append(suffix);
                }
            }
        }
        return display;
    };

    const std::wstring originalSource(sourcePath);
    const std::wstring originalDestination(destinationPath);

    const auto reportIssue =
        [&](const wchar_t* conflictSource, const wchar_t* conflictDestination, HRESULT status, FileSystemIssueAction& action) noexcept -> HRESULT
    {
        action = FileSystemIssueAction::Cancel;
        if (! callback)
        {
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }

        const std::wstring mappedSource      = mapChildToOriginal(originalSource, sourceDriveRoot, conflictSource ? conflictSource : L"");
        const std::wstring mappedDestination = mapChildToOriginal(originalDestination, destinationDriveRoot, conflictDestination ? conflictDestination : L"");
        wil::com_ptr<IFileSystemBoundObject> expectedDestination;
        const HRESULT issueHr = callback->FileSystemIssue(
            FILESYSTEM_MOVE, mappedSource.c_str(), mappedDestination.c_str(), status, &action, expectedDestination.put(), callbackOptions, cookie);
        if (SUCCEEDED(issueHr) &&
            (action == FileSystemIssueAction::Overwrite || action == FileSystemIssueAction::ReplaceReadOnly || action == FileSystemIssueAction::ReplaceLink))
        {
            // Graph path mutation cannot consume a host-bound destination authority yet.
            return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
        }
        return issueHr == E_ABORT ? HRESULT_FROM_WIN32(ERROR_CANCELLED) : issueHr;
    };

    const CancelProbe checkCancel = CancelProbe([options, callback, cookie]() noexcept -> HRESULT
    {
        bool cancelled         = false;
        const HRESULT cancelHr = CheckShouldCancel(options, callback, cookie, cancelled);
        if (FAILED(cancelHr))
        {
            return cancelHr;
        }
        return cancelled ? HRESULT_FROM_WIN32(ERROR_CANCELLED) : S_OK;
    });

    MoveMetadataMetrics moveMetrics{};
    const HRESULT result = MoveOrRenameItem(fs,
                                            sourceContext,
                                            destinationContext,
                                            sourceContext.drivePath,
                                            destinationContext.drivePath,
                                            flags,
                                            callback ? MoveIssueReporter(reportIssue) : MoveIssueReporter{},
                                            true,
                                            checkCancel,
                                            commitResultOut,
                                            &moveMetrics,
                                            nullptr,
                                            reportDiscovery);
    if (moveMetrics.mergeChildCount != 0u && Debug::Perf::IsCaptureEnabled())
    {
        const std::wstring_view detail(destinationPath);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.Merge.MetadataGetCount", detail, 0u, moveMetrics.metadataGetCount, moveMetrics.mergeChildCount, result);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.Merge.MetadataGetUs",
                          detail,
                          moveMetrics.metadataGetUs,
                          moveMetrics.metadataGetCount,
                          moveMetrics.mergeChildCount,
                          result);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.Merge.ChildCount", detail, 0u, moveMetrics.mergeChildCount, 0u, result);
    }
    if (moveMetrics.overwriteValidationCount != 0u && Debug::Perf::IsCaptureEnabled())
    {
        const std::wstring_view detail(destinationPath);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.OverwriteValidation.MetadataGetCount",
                          detail,
                          0u,
                          moveMetrics.overwriteValidationCount,
                          moveMetrics.overwriteValidationConflictCount,
                          result);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.OverwriteValidation.MetadataGetUs",
                          detail,
                          moveMetrics.overwriteValidationUs,
                          moveMetrics.overwriteValidationCount,
                          moveMetrics.overwriteValidationConflictCount,
                          result);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.OverwriteValidation.ConflictCount",
                          detail,
                          0u,
                          moveMetrics.overwriteValidationConflictCount,
                          moveMetrics.overwriteValidationCount,
                          result);
    }
    return result;
}
} // namespace

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::MoveItem(const wchar_t* sourcePath,
                                                             const wchar_t* destinationPath,
                                                             FileSystemFlags flags,
                                                             const FileSystemOptions* options,
                                                             IFileSystemCallback* callback,
                                                             void* cookie) noexcept
{
    const GraphOperationOptionsScope operationOptionsScope(options);
    // One governed call is one discovery scope, reported through this call's own options and
    // never through the thread-local GraphOperationOptionsScope, which belongs to whichever call
    // owns the current thread. The header is validated before the scope reads it; the helper
    // reports the same E_INVALIDARG it always did, into an inert scope.
    Common::FileOperations::DiscoveryScope discovery(FileSystemOptionsHaveValidHeader(options) ? options : nullptr);
    const auto reportDiscovery = [&discovery](bool isFolder, uint64_t sizeBytes) noexcept
    { static_cast<void>(isFolder ? discovery.AddDirectory() : discovery.AddFile(sizeBytes)); };
    MoveCommitResult commitResult{};
    const HRESULT hr = MoveSingleItemWithConflicts(*this, sourcePath, destinationPath, flags, options, callback, cookie, &commitResult, reportDiscovery);
    discovery.Close();
    FileSystemItemMutationResult itemMutationResult{};
    const FileSystemItemMutationResult* mutationResult = BuildMoveMutationResult(commitResult, itemMutationResult);
    const HRESULT callbackHr = ReportItemResult(callback, FILESYSTEM_MOVE, 1, 1, 0, sourcePath, destinationPath, hr, options, cookie, mutationResult);
    return FAILED(callbackHr) ? callbackHr : hr;
}

namespace
{
// Shared core for DeleteItem/DeleteItems: recycle one path and report its item result. The
// discovery scope stays with the caller so a batch closes it once, after its last root.
HRESULT DeleteSingleItem(FileSystemMicrosoftDrive& fs,
                         const wchar_t* path,
                         FileSystemFlags flags,
                         const FileSystemOptions* options,
                         IFileSystemCallback* callback,
                         void* cookie,
                         const MoveDiscoveryReporter& reportDiscovery) noexcept
{
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }

    bool cancelled = false;
    HRESULT hr     = CheckShouldCancel(options, callback, cookie, cancelled);
    if (FAILED(hr))
    {
        return hr;
    }
    if (cancelled)
    {
        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
    }

    if (! path || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    if ((flags & FILESYSTEM_FLAG_USE_RECYCLE_BIN) == 0)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    DriveContext context{};
    hr = BuildDriveContext(fs, path, context);
    if (FAILED(hr))
    {
        return hr;
    }

    if ((flags & FILESYSTEM_FLAG_RECURSIVE) == 0)
    {
        ItemMetadata item{};
        hr = GetItemMetadata(fs, context, context.drivePath, false, item);
        if (FAILED(hr))
        {
            return hr;
        }

        if (item.isFolder)
        {
            std::vector<FilesInformationMicrosoftDrive::Entry> entries;
            hr = ListDirectory(fs, context, context.drivePath, entries);
            if (FAILED(hr))
            {
                return hr;
            }
            if (! entries.empty())
            {
                hr = HRESULT_FROM_WIN32(ERROR_DIR_NOT_EMPTY);
                FileSystemItemMutationResult refusal{};
                const HRESULT callbackHr =
                    ReportItemResult(callback, FILESYSTEM_DELETE, 1, 1, 0, path, nullptr, hr, options, cookie, BuildRecycleMutationResult(hr, refusal));
                return FAILED(callbackHr) ? callbackHr : hr;
            }
        }
    }

    hr = DeleteItemByPath(fs, context, context.drivePath, reportDiscovery);
    FileSystemItemMutationResult itemMutationResult{};
    const HRESULT callbackHr =
        ReportItemResult(callback, FILESYSTEM_DELETE, 1, 1, 0, path, nullptr, hr, options, cookie, BuildRecycleMutationResult(hr, itemMutationResult));
    return FAILED(callbackHr) ? callbackHr : hr;
}
} // namespace

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::DeleteItem(
    const wchar_t* path, FileSystemFlags flags, const FileSystemOptions* options, IFileSystemCallback* callback, void* cookie) noexcept
{
    const GraphOperationOptionsScope operationOptionsScope(options);
    // One governed call is one discovery scope, reported through this call's own options and
    // never through the thread-local GraphOperationOptionsScope. The item is the whole total, so
    // the scope closes the moment it is known.
    Common::FileOperations::DiscoveryScope discovery(FileSystemOptionsHaveValidHeader(options) ? options : nullptr);
    return DeleteSingleItem(*this,
                            path,
                            flags,
                            options,
                            callback,
                            cookie,
                            [&discovery](bool isFolder, uint64_t sizeBytes) noexcept
    {
        static_cast<void>(isFolder ? discovery.AddDirectory() : discovery.AddFile(sizeBytes));
        discovery.Close();
    });
}

namespace
{
[[nodiscard]] HRESULT RenameGraphItem(FileSystemMicrosoftDrive& fileSystem,
                                      const wchar_t* sourcePath,
                                      const wchar_t* destinationPath,
                                      FileSystemFlags flags,
                                      const FileSystemOptions* options,
                                      IFileSystemCallback* callback,
                                      void* cookie,
                                      std::optional<MoveCommitResult>& commitResult) noexcept
{
    const CancelProbe checkCancel = CancelProbe([options, callback, cookie]() noexcept -> HRESULT
    {
        bool cancelled         = false;
        const HRESULT cancelHr = CheckShouldCancel(options, callback, cookie, cancelled);
        if (FAILED(cancelHr))
        {
            return cancelHr;
        }
        return cancelled ? HRESULT_FROM_WIN32(ERROR_CANCELLED) : S_OK;
    });
    const HRESULT cancelHr        = checkCancel();
    if (FAILED(cancelHr))
    {
        return cancelHr;
    }

    if (! sourcePath || ! destinationPath || sourcePath[0] == L'\0' || destinationPath[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    DriveContext sourceContext{};
    HRESULT hr = BuildDriveContext(fileSystem, sourcePath, sourceContext);
    if (FAILED(hr))
    {
        return hr;
    }

    DriveContext destinationContext{};
    hr = BuildDriveContext(fileSystem, destinationPath, destinationContext);
    if (FAILED(hr))
    {
        return hr;
    }

    // Rename never merges and never replaces an observed occupant.
    return MoveOrRenameItem(fileSystem,
                            sourceContext,
                            destinationContext,
                            sourceContext.drivePath,
                            destinationContext.drivePath,
                            flags,
                            MoveIssueReporter{},
                            false,
                            checkCancel,
                            &commitResult.emplace(),
                            nullptr,
                            nullptr);
}
} // namespace

namespace
{
struct GraphRenameSelection final
{
    std::wstring driveId;
    std::wstring parentId;
    std::wstring sourceId;
    std::wstring exactName;
    std::wstring revision;

    bool operator==(const GraphRenameSelection&) const = default;
};

[[nodiscard]] HRESULT ReadGraphRenameItem(FileSystemMicrosoftDrive& fileSystem,
                                          const DriveContext& context,
                                          std::wstring_view path,
                                          ItemMetadata& item) noexcept
{
    std::wstring url = BuildGraphItemMetadataUrl(context, path, false);
    url.append(L",remoteItem");
    return GetItemMetadataFromUrl(fileSystem, context, url, false, item);
}

[[nodiscard]] HRESULT ReadGraphRenameSelection(FileSystemMicrosoftDrive& fileSystem,
                                               std::wstring_view sourcePath,
                                               DriveContext& context,
                                               std::wstring& parentPath,
                                               GraphRenameSelection& selection) noexcept
{
    RETURN_IF_FAILED(BuildDriveContext(fileSystem, sourcePath, context));
    std::wstring requestedLeaf;
    RETURN_IF_FAILED(SplitParentAndLeaf(context.drivePath, parentPath, requestedLeaf));
    ItemMetadata parent{};
    RETURN_IF_FAILED(ReadGraphRenameItem(fileSystem, context, parentPath, parent));
    ItemMetadata selected{};
    RETURN_IF_FAILED(ReadGraphRenameItem(fileSystem, context, context.drivePath, selected));
    if (parent.id.empty() || ! parent.isFolder || parent.remoteReference || selected.remoteReference || selected.id.empty() || selected.eTag.empty() ||
        context.driveId.empty() || selected.name != requestedLeaf || selected.parentId != parent.id ||
        (! selected.parentDriveId.empty() && selected.parentDriveId != context.driveId))
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    selection = GraphRenameSelection{.driveId   = context.driveId,
                                     .parentId  = std::move(parent.id),
                                     .sourceId  = std::move(selected.id),
                                     .exactName = std::move(selected.name),
                                     .revision  = std::move(selected.eTag)};
    return S_OK;
}
} // namespace

class FileSystemMicrosoftDrive::ProbedRenameSource final : public IFileSystemProbedRenameSource
{
public:
    ProbedRenameSource(FileSystemMicrosoftDrive* fileSystem, std::wstring path, GraphRenameSelection selection)
        : _fileSystem(fileSystem),
          _sourcePath(std::move(path)),
          _selection(std::move(selection))
    {
    }

    ProbedRenameSource(const ProbedRenameSource&)            = delete;
    ProbedRenameSource(ProbedRenameSource&&)                 = delete;
    ProbedRenameSource& operator=(const ProbedRenameSource&) = delete;
    ProbedRenameSource& operator=(ProbedRenameSource&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** value) noexcept override
    {
        if (! value)
            return E_POINTER;
        *value = nullptr;
        if (riid != __uuidof(IUnknown) && riid != __uuidof(IFileSystemProbedRenameSource))
            return E_NOINTERFACE;
        *value = static_cast<IFileSystemProbedRenameSource*>(this);
        AddRef();
        return S_OK;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refs.fetch_add(1u, std::memory_order_relaxed) + 1u;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG remaining = _refs.fetch_sub(1u, std::memory_order_acq_rel) - 1u;
        if (remaining == 0u)
            delete this;
        return remaining;
    }

    HRESULT STDMETHODCALLTYPE RenameToFreeSibling(const wchar_t* leaf,
                                                  const FileSystemOptions* options,
                                                  FileSystemCorroboratedRenameResult* result) noexcept override
    {
        if (! result)
            return E_POINTER;
        if (result->sizeBytes != sizeof(*result))
            return E_INVALIDARG;
        *result = {};
        if (! leaf || ! FileSystemOptionsHaveValidHeader(options) || _selection.exactName == leaf)
            return E_INVALIDARG;

        std::wstring providerParent;
        std::wstring oldLeaf;
        RETURN_IF_FAILED(SplitParentAndLeaf(_sourcePath, providerParent, oldLeaf));
        FileSystemChildNameValidation nameCheck{};
        nameCheck.sizeBytes = sizeof(nameCheck);
        RETURN_IF_FAILED(_fileSystem->ValidateChildName(providerParent.c_str(), leaf, FILESYSTEM_RENAME, &nameCheck));
        if (nameCheck.status != FILESYSTEM_CHILD_NAME_VALID)
            return nameCheck.failureStatus;

        const auto started = std::chrono::steady_clock::now();
        const GraphOperationOptionsScope operationOptionsScope(options);
        RETURN_IF_FAILED(FileSystemCheckOperationControl(options));
        DriveContext context{};
        std::wstring driveParent;
        GraphRenameSelection current{};
        const HRESULT recheck = ReadGraphRenameSelection(*_fileSystem, _sourcePath, context, driveParent, current);
        if (IsNotFoundStatus(recheck) || recheck == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) || (SUCCEEDED(recheck) && current != _selection))
            return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        RETURN_IF_FAILED(recheck);

        const std::wstring destinationPath = JoinMicrosoftDrivePath(driveParent, leaf);
        ItemMetadata occupant{};
        const HRESULT probe = ReadGraphRenameItem(*_fileSystem, context, destinationPath, occupant);
        if (SUCCEEDED(probe))
        {
            if (occupant.id != _selection.sourceId)
            {
                result->mutation.outcomeKnown         = TRUE;
                result->mutation.originalStillPresent = TRUE;
                return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
            }
            if (occupant.remoteReference || occupant.parentId != _selection.parentId || occupant.name != _selection.exactName ||
                occupant.eTag != _selection.revision || ! OrdinalString::EqualsNoCase(leaf, _selection.exactName))
                return HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH);
        }
        else if (! IsNotFoundStatus(probe))
        {
            return probe;
        }

        RETURN_IF_FAILED(FileSystemCheckOperationControl(options));
        result->mutationAttempted = TRUE;
        const HRESULT status      = MoveItemById(*_fileSystem, context, _selection.sourceId, leaf, _selection.parentId, false, _selection.revision, true);
        if (SUCCEEDED(status))
        {
            result->mutation.outcomeKnown      = TRUE;
            result->mutation.mutationCommitted = TRUE;
        }
        Debug::Perf::Emit(L"fileops.microsoft_drive.probed_rename_us", L"revision guarded", Debug::Perf::ElapsedUs(started), 1u, 0u, status);
        return status;
    }

private:
    std::atomic_ulong _refs{1u};
    const wil::com_ptr<FileSystemMicrosoftDrive> _fileSystem;
    const std::wstring _sourcePath;
    const GraphRenameSelection _selection;
};

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::CaptureProbedRenameSource(const wchar_t* path,
                                                                              const FileSystemOptions* options,
                                                                              IFileSystemProbedRenameSource** source) noexcept
{
    if (! source)
        return E_POINTER;
    *source = nullptr;
    if (! path || path[0] == L'\0' || ! FileSystemOptionsHaveValidHeader(options))
        return E_INVALIDARG;
    if (Mode() != FileSystemMicrosoftDriveMode::OneDrivePersonal)
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);

    const GraphOperationOptionsScope operationOptionsScope(options);
    RETURN_IF_FAILED(FileSystemCheckOperationControl(options));
    std::wstring canonicalPath = CanonicalizeInputPath(path);
    DriveContext context{};
    std::wstring parentPath;
    GraphRenameSelection selected{};
    RETURN_IF_FAILED(ReadGraphRenameSelection(*this, canonicalPath, context, parentPath, selected));
    RETURN_IF_FAILED(FileSystemCheckOperationControl(options));

    wil::com_ptr_nothrow<IFileSystemProbedRenameSource> captured;
    captured.attach(new (std::nothrow) ProbedRenameSource(this, std::move(canonicalPath), std::move(selected)));
    if (! captured)
        return E_OUTOFMEMORY;
    *source = captured.detach();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::RenameItem(const wchar_t* sourcePath,
                                                               const wchar_t* destinationPath,
                                                               FileSystemFlags flags,
                                                               const FileSystemOptions* options,
                                                               IFileSystemCallback* callback,
                                                               void* cookie) noexcept
{
    const GraphOperationOptionsScope operationOptionsScope(options);
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }

    std::optional<MoveCommitResult> commitResult;
    const HRESULT hr = RenameGraphItem(*this, sourcePath, destinationPath, flags, options, callback, cookie, commitResult);
    if (! commitResult.has_value())
        return hr;

    FileSystemItemMutationResult itemMutationResult{};
    const FileSystemItemMutationResult* mutationResult = BuildMoveMutationResult(commitResult.value(), itemMutationResult);
    const HRESULT callbackHr = ReportItemResult(callback, FILESYSTEM_RENAME, 1, 1, 0, sourcePath, destinationPath, hr, options, cookie, mutationResult);
    return FAILED(callbackHr) ? callbackHr : hr;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::CopyItems(const wchar_t* const* sourcePaths,
                                                              unsigned long count,
                                                              const wchar_t* destinationFolder,
                                                              FileSystemFlags flags,
                                                              const FileSystemOptions* options,
                                                              IFileSystemCallback* callback,
                                                              void* cookie) noexcept
{
    const GraphOperationOptionsScope operationOptionsScope(options);
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }

    if ((! sourcePaths && count != 0) || ! destinationFolder || destinationFolder[0] == L'\0')
    {
        return (! sourcePaths && count != 0) ? E_POINTER : E_INVALIDARG;
    }

    const std::wstring destinationRoot = CanonicalizeInputPath(destinationFolder);
    const bool continueOnError         = (flags & FILESYSTEM_FLAG_CONTINUE_ON_ERROR) != 0;
    HRESULT firstFailure               = S_OK;
    bool hadFailure                    = false;
    for (unsigned long i = 0; i < count; ++i)
    {
        bool cancelled = false;
        HRESULT hr     = CheckShouldCancel(options, callback, cookie, cancelled);
        if (FAILED(hr))
        {
            return hr;
        }
        if (cancelled)
        {
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }

        if (! sourcePaths[i] || sourcePaths[i][0] == L'\0')
        {
            hr                       = E_INVALIDARG;
            const HRESULT callbackHr = ReportItemResult(callback, FILESYSTEM_COPY, count, i + 1u, i, sourcePaths[i], destinationFolder, hr, options, cookie);
            if (FAILED(callbackHr))
            {
                return callbackHr;
            }
            hadFailure = true;
            if (SUCCEEDED(firstFailure))
            {
                firstFailure = hr;
            }
            if (! continueOnError)
            {
                return hr;
            }
            continue;
        }

        std::wstring parentPath;
        std::wstring leafName;
        hr = SplitParentAndLeaf(CanonicalizeInputPath(sourcePaths[i]), parentPath, leafName);
        if (SUCCEEDED(hr))
        {
            const std::wstring destinationPath = JoinMicrosoftDrivePath(destinationRoot, leafName);
            hr                                 = CopyItem(sourcePaths[i], destinationPath.c_str(), flags, options, nullptr, nullptr);
            const HRESULT callbackHr =
                ReportItemResult(callback, FILESYSTEM_COPY, count, i + 1u, i, sourcePaths[i], destinationPath.c_str(), hr, options, cookie);
            if (FAILED(callbackHr))
            {
                return callbackHr;
            }
        }
        else
        {
            const HRESULT callbackHr = ReportItemResult(callback, FILESYSTEM_COPY, count, i + 1u, i, sourcePaths[i], destinationFolder, hr, options, cookie);
            if (FAILED(callbackHr))
            {
                return callbackHr;
            }
        }
        if (FAILED(hr) && SUCCEEDED(firstFailure))
        {
            firstFailure = hr;
            hadFailure   = true;
            if (! continueOnError)
            {
                return hr;
            }
        }
    }

    return (hadFailure && continueOnError) ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : firstFailure;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::MoveItems(const wchar_t* const* sourcePaths,
                                                              unsigned long count,
                                                              const wchar_t* destinationFolder,
                                                              FileSystemFlags flags,
                                                              const FileSystemOptions* options,
                                                              IFileSystemCallback* callback,
                                                              void* cookie) noexcept
{
    const GraphOperationOptionsScope operationOptionsScope(options);
    if (! FileSystemOptionsHaveValidHeader(options) ||
        (options != nullptr && options->moveMode != FILESYSTEM_MOVE_DEFAULT && options->moveMode != FILESYSTEM_MOVE_NATIVE_ONLY))
    {
        return E_INVALIDARG;
    }

    if ((! sourcePaths && count != 0) || ! destinationFolder || destinationFolder[0] == L'\0')
    {
        return (! sourcePaths && count != 0) ? E_POINTER : E_INVALIDARG;
    }

    const std::wstring destinationRoot = CanonicalizeInputPath(destinationFolder);
    const bool continueOnError         = (flags & FILESYSTEM_FLAG_CONTINUE_ON_ERROR) != 0;
    HRESULT firstFailure               = S_OK;
    bool hadFailure                    = false;
    // One governed call is one discovery scope for every selected root, reported through this
    // call's own options; it closes once, after the last root, when this frame ends.
    Common::FileOperations::DiscoveryScope discovery(options);
    const auto reportDiscovery = [&discovery](bool isFolder, uint64_t sizeBytes) noexcept
    { static_cast<void>(isFolder ? discovery.AddDirectory() : discovery.AddFile(sizeBytes)); };
    for (unsigned long i = 0; i < count; ++i)
    {
        bool cancelled = false;
        HRESULT hr     = CheckShouldCancel(options, callback, cookie, cancelled);
        if (FAILED(hr))
        {
            return hr;
        }
        if (cancelled)
        {
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }

        if (! sourcePaths[i] || sourcePaths[i][0] == L'\0')
        {
            hr                       = E_INVALIDARG;
            const HRESULT callbackHr = ReportItemResult(callback, FILESYSTEM_MOVE, count, i + 1u, i, sourcePaths[i], destinationFolder, hr, options, cookie);
            if (FAILED(callbackHr))
            {
                return callbackHr;
            }
            hadFailure = true;
            if (SUCCEEDED(firstFailure))
            {
                firstFailure = hr;
            }
            if (! continueOnError)
            {
                return hr;
            }
            continue;
        }

        std::wstring parentPath;
        std::wstring leafName;
        MoveCommitResult commitResult{};
        hr = SplitParentAndLeaf(CanonicalizeInputPath(sourcePaths[i]), parentPath, leafName);
        if (SUCCEEDED(hr))
        {
            const std::wstring destinationPath = JoinMicrosoftDrivePath(destinationRoot, leafName);
            // Pass the real callback so directory merges can prompt per child; the batch-level
            // ReportItemResult below stays the single item-result reporter.
            hr = MoveSingleItemWithConflicts(*this, sourcePaths[i], destinationPath.c_str(), flags, options, callback, cookie, &commitResult, reportDiscovery);
            FileSystemItemMutationResult itemMutationResult{};
            const FileSystemItemMutationResult* mutationResult = BuildMoveMutationResult(commitResult, itemMutationResult);
            const HRESULT callbackHr =
                ReportItemResult(callback, FILESYSTEM_MOVE, count, i + 1u, i, sourcePaths[i], destinationPath.c_str(), hr, options, cookie, mutationResult);
            if (FAILED(callbackHr))
            {
                return callbackHr;
            }
        }
        else
        {
            const HRESULT callbackHr = ReportItemResult(callback, FILESYSTEM_MOVE, count, i + 1u, i, sourcePaths[i], destinationFolder, hr, options, cookie);
            if (FAILED(callbackHr))
            {
                return callbackHr;
            }
        }
        if (FAILED(hr) && SUCCEEDED(firstFailure))
        {
            firstFailure = hr;
            hadFailure   = true;
            if (! continueOnError)
            {
                return hr;
            }
        }
    }

    return (hadFailure && continueOnError) ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : firstFailure;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::DeleteItems(const wchar_t* const* paths,
                                                                unsigned long count,
                                                                FileSystemFlags flags,
                                                                const FileSystemOptions* options,
                                                                IFileSystemCallback* callback,
                                                                void* cookie) noexcept
{
    const GraphOperationOptionsScope operationOptionsScope(options);
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }

    if (! paths && count != 0)
    {
        return E_POINTER;
    }

    const bool continueOnError = (flags & FILESYSTEM_FLAG_CONTINUE_ON_ERROR) != 0;
    HRESULT firstFailure       = S_OK;
    bool hadFailure            = false;
    // One governed call is one discovery scope for every selected root, reported through this
    // call's own options; it closes once, after the last root, when this frame ends.
    Common::FileOperations::DiscoveryScope discovery(options);
    const auto reportDiscovery = [&discovery](bool isFolder, uint64_t sizeBytes) noexcept
    { static_cast<void>(isFolder ? discovery.AddDirectory() : discovery.AddFile(sizeBytes)); };
    for (unsigned long i = 0; i < count; ++i)
    {
        bool cancelled = false;
        HRESULT hr     = CheckShouldCancel(options, callback, cookie, cancelled);
        if (FAILED(hr))
        {
            return hr;
        }
        if (cancelled)
        {
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }

        if (! paths[i] || paths[i][0] == L'\0')
        {
            hr                       = E_INVALIDARG;
            const HRESULT callbackHr = ReportItemResult(callback, FILESYSTEM_DELETE, count, i + 1u, i, paths[i], nullptr, hr, options, cookie);
            if (FAILED(callbackHr))
            {
                return callbackHr;
            }
            hadFailure = true;
            if (SUCCEEDED(firstFailure))
            {
                firstFailure = hr;
            }
            if (! continueOnError)
            {
                return hr;
            }
            continue;
        }

        hr = DeleteSingleItem(*this, paths[i], flags, options, nullptr, nullptr, reportDiscovery);
        FileSystemItemMutationResult itemMutationResult{};
        const HRESULT callbackHr = ReportItemResult(
            callback, FILESYSTEM_DELETE, count, i + 1u, i, paths[i], nullptr, hr, options, cookie, BuildRecycleMutationResult(hr, itemMutationResult));
        if (FAILED(callbackHr))
        {
            return callbackHr;
        }
        if (FAILED(hr) && SUCCEEDED(firstFailure))
        {
            firstFailure = hr;
            hadFailure   = true;
            if (! continueOnError)
            {
                return hr;
            }
        }
    }

    return (hadFailure && continueOnError) ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : firstFailure;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::RenameItems(const FileSystemRenamePair* items,
                                                                unsigned long count,
                                                                FileSystemFlags flags,
                                                                const FileSystemOptions* options,
                                                                IFileSystemCallback* callback,
                                                                void* cookie) noexcept
{
    const GraphOperationOptionsScope operationOptionsScope(options);
    if (! FileSystemOptionsHaveValidHeader(options))
    {
        return E_INVALIDARG;
    }

    if (! items && count != 0)
    {
        return E_POINTER;
    }

    for (unsigned long i = 0; i < count; ++i)
    {
        if (items[i].sizeBytes != sizeof(FileSystemRenamePair))
        {
            return E_INVALIDARG;
        }
    }

    const bool continueOnError = (flags & FILESYSTEM_FLAG_CONTINUE_ON_ERROR) != 0;
    HRESULT firstFailure       = S_OK;
    bool hadFailure            = false;
    for (unsigned long i = 0; i < count; ++i)
    {
        bool cancelled = false;
        HRESULT hr     = CheckShouldCancel(options, callback, cookie, cancelled);
        if (FAILED(hr))
        {
            return hr;
        }
        if (cancelled)
        {
            return HRESULT_FROM_WIN32(ERROR_CANCELLED);
        }

        if (! items[i].sourcePath || items[i].sourcePath[0] == L'\0' || ! items[i].newName || items[i].newName[0] == L'\0')
        {
            hr                       = E_INVALIDARG;
            const HRESULT callbackHr = ReportItemResult(callback, FILESYSTEM_RENAME, count, i + 1u, i, items[i].sourcePath, nullptr, hr, options, cookie);
            if (FAILED(callbackHr))
            {
                return callbackHr;
            }
            hadFailure = true;
            if (SUCCEEDED(firstFailure))
            {
                firstFailure = hr;
            }
            if (! continueOnError)
            {
                return hr;
            }
            continue;
        }

        std::wstring parentPath;
        std::wstring existingLeafName;
        hr = SplitParentAndLeaf(CanonicalizeInputPath(items[i].sourcePath), parentPath, existingLeafName);
        std::wstring destinationPath;
        std::optional<MoveCommitResult> commitResult;
        if (SUCCEEDED(hr))
        {
            if (! items[i].newName || items[i].newName[0] == L'\0' || wcschr(items[i].newName, L'/') || wcschr(items[i].newName, L'\\'))
            {
                hr = E_INVALIDARG;
            }
            else
            {
                destinationPath = JoinMicrosoftDrivePath(parentPath, items[i].newName);
                hr              = RenameGraphItem(*this, items[i].sourcePath, destinationPath.c_str(), flags, options, nullptr, nullptr, commitResult);
            }
        }

        FileSystemItemMutationResult itemMutationResult{};
        const FileSystemItemMutationResult* mutationResult =
            commitResult.has_value() ? BuildMoveMutationResult(commitResult.value(), itemMutationResult) : nullptr;
        const HRESULT callbackHr = ReportItemResult(callback,
                                                    FILESYSTEM_RENAME,
                                                    count,
                                                    i + 1u,
                                                    i,
                                                    items[i].sourcePath,
                                                    destinationPath.empty() ? nullptr : destinationPath.c_str(),
                                                    hr,
                                                    options,
                                                    cookie,
                                                    mutationResult);
        if (FAILED(callbackHr))
        {
            return callbackHr;
        }
        if (FAILED(hr) && SUCCEEDED(firstFailure))
        {
            firstFailure = hr;
            hadFailure   = true;
            if (! continueOnError)
            {
                return hr;
            }
        }
    }

    return (hadFailure && continueOnError) ? HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) : firstFailure;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetPathCapabilities(const wchar_t* path, FileSystemOperation operation, const char** jsonUtf8) noexcept
{
    if (! jsonUtf8)
    {
        return E_POINTER;
    }
    *jsonUtf8 = nullptr;
    if (! path || path[0] == L'\0' || operation < FILESYSTEM_COPY || operation > FILESYSTEM_CREATE_DIRECTORY)
    {
        return E_INVALIDARG;
    }

    std::wstring rootIdentity        = L"provider-root";
    const std::wstring canonicalPath = CanonicalizeInputPath(path);
    if (canonicalPath != L"/")
    {
#if defined(ENABLE_TESTS)
        if (g_debugMicrosoftDriveUseSyntheticContextForSelfTest.load(std::memory_order_acquire))
        {
            // The loopback fixture has no connection profile; its synthetic context owns the root.
            DriveContext syntheticContext{};
            const HRESULT syntheticHr = BuildDriveContext(*this, canonicalPath, syntheticContext);
            if (FAILED(syntheticHr))
            {
                return syntheticHr;
            }
            rootIdentity = syntheticContext.driveId;
        }
        else
#endif
        {
            ConnectionProfileInfo profile;
            std::wstring connectionName;
            std::wstring drivePath;
            const HRESULT resolveHr = ResolveConnectionFromPluginPath(_mode, GetHostConnections(), canonicalPath, profile, connectionName, drivePath);
            if (FAILED(resolveHr))
            {
                return resolveHr;
            }
            rootIdentity = ! profile.driveId.empty() ? profile.driveId : connectionName;
        }
    }

    const std::string encodedRoot = Utf8FromUtf16(PercentEncodeUtf8(rootIdentity));
    if (encodedRoot.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    std::lock_guard lock(_stateMutex);
    _capabilitiesJson.assign(kCapabilitiesJson);
    constexpr std::string_view placeholder = "configured-drive-root";
    const size_t offset                    = _capabilitiesJson.find(placeholder);
    if (offset == std::string::npos)
    {
        _capabilitiesJson.clear();
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    _capabilitiesJson.replace(offset, placeholder.size(), std::format("microsoft-drive:{}", encodedRoot));
    constexpr std::string_view watchdogPlaceholder = "configured-drive-watchdog-ms";
    const size_t watchdogOffset                    = _capabilitiesJson.find(watchdogPlaceholder);
    if (watchdogOffset == std::string::npos)
    {
        _capabilitiesJson.clear();
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }
    _capabilitiesJson.replace(
        watchdogOffset,
        watchdogPlaceholder.size(),
        std::to_string(FileSystemMicrosoftDriveInternal::GraphProviderWatchdogTimeoutMs(_settings.connectTimeoutMs, _settings.requestTimeoutMs)));
    *jsonUtf8 = _capabilitiesJson.c_str();
    return S_OK;
}

unsigned long FileSystemMicrosoftDriveInternal::GraphProviderWatchdogTimeoutMs(uint32_t connectTimeoutMs, uint32_t requestTimeoutMs) noexcept
{
    // WinHttpSetTimeouts(resolve = connect, connect, send = request, receive = request): one attempt.
    const uint64_t bound = 2ull * static_cast<uint64_t>(connectTimeoutMs) + 2ull * static_cast<uint64_t>(requestTimeoutMs);
    return static_cast<unsigned long>((std::min)(bound, static_cast<uint64_t>((std::numeric_limits<unsigned long>::max)())));
}

#if defined(ENABLE_TESTS)
void FileSystemMicrosoftDriveSelfTest::ConfigureFakeGraph(const wchar_t* baseUrl, bool enable) noexcept
{
    {
        std::lock_guard lock(g_debugGraphBaseUrlMutex);
        g_debugGraphBaseUrlOverride = (enable && baseUrl != nullptr) ? std::wstring(baseUrl) : std::wstring{};
    }
    g_debugMicrosoftDriveBypassAccessTokenForSelfTest.store(enable);
    g_debugMicrosoftDriveSuppressRetrySleepForSelfTest.store(enable);
    g_debugMicrosoftDriveUseSyntheticContextForSelfTest.store(enable, std::memory_order_release);
}
#endif

HRESULT FileSystemMicrosoftDrive::BuildFileSystemRouteDescriptor(const wchar_t* path,
                                                                 FileSystemOperation operation,
                                                                 FileSystemRouteDescriptor& descriptor) noexcept
{
    static_cast<void>(operation);
    if (path == nullptr || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    std::wstring rootIdentity        = L"provider-root";
    const std::wstring canonicalPath = CanonicalizeInputPath(path);
    if (canonicalPath != L"/")
    {
#if defined(ENABLE_TESTS)
        if (g_debugMicrosoftDriveUseSyntheticContextForSelfTest.load(std::memory_order_acquire))
        {
            // The loopback fixture has no connection profile; its synthetic context owns the root.
            DriveContext syntheticContext{};
            const HRESULT syntheticHr = BuildDriveContext(*this, canonicalPath, syntheticContext);
            if (FAILED(syntheticHr))
            {
                return syntheticHr;
            }
            rootIdentity = syntheticContext.driveId;
        }
        else
#endif
        {
            ConnectionProfileInfo profile;
            std::wstring connectionName;
            std::wstring drivePath;
            const HRESULT resolveHr = ResolveConnectionFromPluginPath(_mode, GetHostConnections(), canonicalPath, profile, connectionName, drivePath);
            if (FAILED(resolveHr))
            {
                return resolveHr;
            }
            rootIdentity = ! profile.driveId.empty() ? profile.driveId : connectionName;
        }
    }

    const std::wstring encodedRoot = PercentEncodeUtf8(rootIdentity);
    if (encodedRoot.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    descriptor               = {};
    descriptor.providerId    = _metaData.id != nullptr ? _metaData.id : L"";
    descriptor.pathProfileId = L"microsoft-drive-graph";
    descriptor.rootId        = std::format(L"microsoft-drive:{}", encodedRoot);
    descriptor.availability  = FILESYSTEM_ROUTE_AVAILABLE;
    // R0f-Graph: every WinHTTP step under a task polls the operation control and is bounded by the
    // resolve/connect/send/receive timeouts (transport failures are not retried).
    descriptor.cancellationRoute    = FILESYSTEM_CANCELLATION_PROVIDER_WATCHDOG;
    descriptor.cancellationDeadline = true;
    {
        const Settings settings = SnapshotSettings();
        descriptor.providerWatchdogTimeoutMs =
            FileSystemMicrosoftDriveInternal::GraphProviderWatchdogTimeoutMs(settings.connectTimeoutMs, settings.requestTimeoutMs);
    }
    descriptor.proofFlags                     = FILESYSTEM_ROUTE_PROOF_WRITER_DIGEST; // R3-2: file.hashes of the published item
    descriptor.namespaceKind                  = FILESYSTEM_NAMESPACE_PROVIDER_VIRTUAL_FOLDER;
    descriptor.componentComparison            = FILESYSTEM_ROUTE_COMPONENT_ORDINAL_IGNORE_CASE;
    descriptor.caseOnlyRename                 = FILESYSTEM_ROUTE_CASE_ONLY_SUPPORTED;
    descriptor.maxComponentUtf16              = 255u;
    descriptor.copyMoveMaxConcurrency         = 1u;
    descriptor.deleteMaxConcurrency           = 4u;
    descriptor.deleteRecycleBinMaxConcurrency = 1u;
    descriptor.moveOperation                  = true;
    descriptor.nativeMoveOperation            = true;
    descriptor.createDirectoryOperation       = true;
    descriptor.propertiesOperation            = true;
    descriptor.readOperation                  = true;
    descriptor.writeOperation                 = true;
    descriptor.recycleOperation               = true;
    descriptor.renameOperation                = true;
    descriptor.committedSize                  = true;
    descriptor.exportCopyAll                  = true;
    descriptor.importCopyAll                  = true;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetTransferHints([[maybe_unused]] const wchar_t* path,
                                                                     [[maybe_unused]] FileSystemOperation operationType,
                                                                     [[maybe_unused]] FileSystemTransferEndpoint endpoint,
                                                                     FileSystemTransferHints* hints) noexcept
{
    if (! path || path[0] == L'\0' || ! hints)
    {
        return E_INVALIDARG;
    }
    if (hints->sizeBytes < sizeof(FileSystemTransferHints))
    {
        return E_INVALIDARG;
    }

    hints->latencyClass = FILESYSTEM_TRANSFER_LATENCY_CLOUD;
    hints->flags =
        FILESYSTEM_TRANSFER_HINT_PREFERS_LARGE_BUFFERS | FILESYSTEM_TRANSFER_HINT_PREFERS_SEQUENTIAL_IO | FILESYSTEM_TRANSFER_HINT_HIGH_METADATA_COST;
    hints->preferredBufferBytes      = 8u * 1024u * 1024u;
    hints->preferredProgressPeriodMs = 200u;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetStorageCharacteristics([[maybe_unused]] const wchar_t* path,
                                                                              FileSystemStorageCharacteristics* characteristics) noexcept
{
    if (! path || path[0] == L'\0' || ! characteristics)
    {
        return E_INVALIDARG;
    }
    if (characteristics->sizeBytes < sizeof(FileSystemStorageCharacteristics))
    {
        return E_INVALIDARG;
    }

    characteristics->storageKind = FILESYSTEM_STORAGE_CLOUD;
    characteristics->flags = FILESYSTEM_STORAGE_FLAG_HIGH_LATENCY | FILESYSTEM_STORAGE_FLAG_PREFERS_SEQUENTIAL_IO | FILESYSTEM_STORAGE_FLAG_SUPPORTS_DEEP_QUEUE;
    characteristics->queueDepthHint               = 8u;
    characteristics->preferredCopyMoveConcurrency = 8u;
    characteristics->preferredDeleteConcurrency   = 8u;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetAttributes(const wchar_t* path, unsigned long* fileAttributes) noexcept
{
    if (! fileAttributes)
    {
        return E_POINTER;
    }

    *fileAttributes = 0;
    if (! path || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    if (CanonicalizeInputPath(path) == L"/")
    {
        *fileAttributes = FILE_ATTRIBUTE_DIRECTORY;
        return S_OK;
    }

    DriveContext context{};
    const HRESULT hr = BuildDriveContext(*this, path, context);
    if (FAILED(hr))
    {
        return hr;
    }

    ItemMetadata item{};
    const HRESULT metadataHr = GetItemMetadata(*this, context, context.drivePath, false, item);
    if (FAILED(metadataHr))
    {
        return metadataHr;
    }

    *fileAttributes = item.attributes;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::CreateFileReader(const wchar_t* path, IFileReader** reader) noexcept
{
    if (! reader)
    {
        return E_POINTER;
    }

    *reader = nullptr;
    if (! path || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    DriveContext context{};
    HRESULT hr = BuildDriveContext(*this, path, context);
    if (FAILED(hr))
    {
        return hr;
    }

    ItemMetadata item{};
    hr = GetItemMetadata(*this, context, context.drivePath, true, item);
    if (FAILED(hr))
    {
        Debug::Warning(L"Microsoft Drive: CreateFileReader metadata lookup failed. connection='{}' drivePath='{}' hr=0x{:08X}",
                       context.connectionName,
                       context.drivePath,
                       static_cast<unsigned long>(hr));
        return hr;
    }
    if (item.isFolder)
    {
        return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
    }
    if (item.downloadUrl.empty())
    {
        Debug::Warning(L"Microsoft Drive: CreateFileReader missing download URL. connection='{}' drivePath='{}' itemId='{}'",
                       context.connectionName,
                       context.drivePath,
                       item.id.empty() ? std::wstring_view(L"<none>") : std::wstring_view(item.id));
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
    }

    const std::wstring drivePath = context.drivePath;
    auto* impl                   = new (std::nothrow)
        MicrosoftDriveRangedFileReader(*this, std::move(context), drivePath, item.sizeBytes, std::move(item.downloadUrl), std::move(item.eTag));
    if (! impl)
    {
        return E_OUTOFMEMORY;
    }

    *reader = impl;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::CreateFileWriter(const wchar_t* path, FileSystemFlags flags, IFileWriter** writer) noexcept
{
    if (! writer)
    {
        return E_POINTER;
    }

    *writer = nullptr;
    if (! path || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    const std::wstring normalizedPath = TrimTrailingSlashPreserveRoot(CanonicalizeInputPath(path));
    if (normalizedPath == L"/")
    {
        return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
    }

    wil::unique_hfile tempFile;
    constexpr Common::Files::DeleteOnCloseTemporaryFileOptions tempOptions{
        .prefix = L"rsm",
    };
    const HRESULT tempHr = Common::Files::CreateDeleteOnCloseTemporaryFile(tempOptions, tempFile);
    if (FAILED(tempHr))
    {
        return tempHr;
    }

    auto* impl = new (std::nothrow) MicrosoftDriveFileWriter(*this, normalizedPath, flags, std::move(tempFile));
    if (! impl)
    {
        return E_OUTOFMEMORY;
    }

    *writer = impl;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetFileBasicInformation(const wchar_t* path, FileSystemBasicInformation* info) noexcept
{
    if (! info)
    {
        return E_POINTER;
    }
    if (info->sizeBytes < sizeof(FileSystemBasicInformation))
    {
        return E_INVALIDARG;
    }
    if (! path || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    DriveContext context{};
    HRESULT hr = BuildDriveContext(*this, path, context);
    if (FAILED(hr))
    {
        return hr;
    }

    ItemMetadata item{};
    hr = GetItemMetadata(*this, context, context.drivePath, false, item);
    if (FAILED(hr))
    {
        return hr;
    }

    info->creationTime   = item.creationTime;
    info->lastAccessTime = item.lastAccessTime;
    info->lastWriteTime  = item.lastWriteTime;
    info->attributes     = item.attributes;
    FileSystemBasicInformationWithSize::SetSizeIfRequested(
        *info,
        item.sizeKnown && ! item.remoteReference && (item.attributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) == 0u ? item.sizeBytes
                                                                                                                                        : UINT64_MAX);
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::SetFileBasicInformation([[maybe_unused]] const wchar_t* path,
                                                                            [[maybe_unused]] const FileSystemBasicInformation* info) noexcept
{
    return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetItemProperties(const wchar_t* path, const char** jsonUtf8) noexcept
{
    if (! jsonUtf8)
    {
        return E_POINTER;
    }

    *jsonUtf8 = nullptr;
    if (! path || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    DriveContext context{};
    HRESULT hr = BuildDriveContext(*this, path, context);
    if (FAILED(hr))
    {
        return hr;
    }

    ItemMetadata item{};
    hr = GetItemMetadata(*this, context, context.drivePath, true, item);
    if (FAILED(hr))
    {
        return hr;
    }

    std::string propertiesJson;
    hr = BuildItemPropertiesJson(context, item, propertiesJson);
    if (FAILED(hr))
    {
        return hr;
    }

    hr = SetPropertiesJson(std::move(propertiesJson));
    if (FAILED(hr))
    {
        return hr;
    }

    std::lock_guard lock(_stateMutex);
    *jsonUtf8 = _propertiesJson.c_str();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::CreateDirectory(const wchar_t* path) noexcept
{
    if (! path || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    DriveContext context{};
    HRESULT hr = BuildDriveContext(*this, path, context);
    if (FAILED(hr))
    {
        return hr;
    }

    if (context.drivePath == L"/")
    {
        return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
    }

    return CreateDirectoryItem(*this, context, context.drivePath);
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::SupportsAtomicWriterCommit(const wchar_t* path, FileSystemFlags flags, BOOL* supported) noexcept
{
    if (supported == nullptr)
    {
        return E_POINTER;
    }
    *supported = FALSE;
    if (path == nullptr || path[0] == L'\0')
    {
        return E_INVALIDARG;
    }

    constexpr uint32_t knownFlags =
        FILESYSTEM_FLAG_ALLOW_OVERWRITE | FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY | FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_CONTINUE_ON_ERROR;
    const uint32_t requestedFlags = static_cast<uint32_t>(flags);
    if ((requestedFlags & ~knownFlags) != 0u ||
        ((requestedFlags & FILESYSTEM_FLAG_ALLOW_REPLACE_READONLY) != 0u && (requestedFlags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) == 0u))
    {
        return E_INVALIDARG;
    }

    // An upload session can enforce creation under a fresh name. The current
    // writer cannot condition its final range on the exact occupant approved
    // before the upload. Keep ordinary create and Keep both available.
    *supported = (requestedFlags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) == 0u ? TRUE : FALSE;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE FileSystemMicrosoftDrive::GetDirectorySize(
    const wchar_t* path, FileSystemFlags flags, IFileSystemDirectorySizeCallback* callback, void* cookie, FileSystemDirectorySizeResult* result) noexcept
{
    if (! result)
    {
        return E_POINTER;
    }
    if (result->sizeBytes != sizeof(FileSystemDirectorySizeResult))
    {
        return E_INVALIDARG;
    }

    result->totalBytes     = 0;
    result->fileCount      = 0;
    result->directoryCount = 0;
    result->status         = S_OK;

    if (! path || path[0] == L'\0')
    {
        result->status = E_INVALIDARG;
        return result->status;
    }

    DriveContext context{};
    HRESULT hr = BuildDriveContext(*this, path, context);
    if (FAILED(hr))
    {
        result->status = hr;
        return hr;
    }

    ItemMetadata rootItem{};
    hr = GetItemMetadata(*this, context, context.drivePath, false, rootItem);
    if (FAILED(hr))
    {
        result->status = hr;
        return hr;
    }

    if (! rootItem.isFolder)
    {
        result->totalBytes = rootItem.sizeBytes;
        result->fileCount  = 1;
        if (callback)
        {
            hr = callback->DirectorySizeProgress(1, result->totalBytes, result->fileCount, result->directoryCount, path, cookie);
            if (FAILED(hr))
            {
                result->status = hr;
            }
        }
        return result->status;
    }

    const bool recursive = (flags & FILESYSTEM_FLAG_RECURSIVE) != 0;
    std::vector<std::wstring> pending;
    pending.push_back(context.drivePath);
    uint64_t scannedEntries = 0;

    while (! pending.empty())
    {
        BOOL cancel = FALSE;
        if (callback)
        {
            hr = callback->DirectorySizeShouldCancel(&cancel, cookie);
            if (FAILED(hr))
            {
                result->status = hr;
                return hr;
            }
            if (cancel)
            {
                result->status = HRESULT_FROM_WIN32(ERROR_CANCELLED);
                return result->status;
            }
        }

        const std::wstring current = std::move(pending.back());
        pending.pop_back();

        std::vector<FilesInformationMicrosoftDrive::Entry> entries;
        hr = ListDirectory(*this, context, current, entries);
        if (FAILED(hr))
        {
            result->status = hr;
            return hr;
        }

        for (const auto& entry : entries)
        {
            ++scannedEntries;

            if ((entry.attributes & FILE_ATTRIBUTE_DIRECTORY) != 0)
            {
                ++result->directoryCount;
                if (recursive)
                {
                    pending.push_back(JoinMicrosoftDrivePath(current, entry.name));
                }
            }
            else
            {
                result->totalBytes += entry.sizeBytes;
                ++result->fileCount;
            }

            if (callback && (scannedEntries % 128u) == 0u)
            {
                const std::wstring currentPath = JoinMicrosoftDrivePath(current, entry.name);
                hr =
                    callback->DirectorySizeProgress(scannedEntries, result->totalBytes, result->fileCount, result->directoryCount, currentPath.c_str(), cookie);
                if (FAILED(hr))
                {
                    result->status = hr;
                    return hr;
                }
            }
        }

        if (! recursive)
        {
            break;
        }
    }

    if (callback)
    {
        hr = callback->DirectorySizeProgress(scannedEntries, result->totalBytes, result->fileCount, result->directoryCount, nullptr, cookie);
        if (FAILED(hr))
        {
            result->status = hr;
            return hr;
        }
    }

    return S_OK;
}

HRESULT MicrosoftDriveFileWriter::InitializeStreamingUpload() noexcept
{
    if (_streamInitialized)
    {
        return S_OK;
    }
    if (! _hasExpectedSize || _expectedSize == 0u)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_STATE);
    }

    const auto reportFailure = [](std::wstring_view stage, HRESULT failure, DWORD httpStatus = 0u) noexcept
    {
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.UploadSessionFailure", stage, 0u, httpStatus, 0u, failure);
        return failure;
    };

    DriveContext context{};
    HRESULT hr = BuildDriveContext(*_fileSystem, _destinationPath, context);
    if (FAILED(hr))
    {
        return reportFailure(L"drive context", hr);
    }

    const std::wstring normalizedPath = TrimTrailingSlashPreserveRoot(NormalizePluginPath(context.drivePath));
    if (normalizedPath == L"/")
    {
        return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
    }

    const bool allowOverwrite = (_flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) != 0;
    if (! allowOverwrite)
    {
        ItemMetadata existing{};
        hr = GetItemMetadata(*_fileSystem, context, normalizedPath, false, existing);
        if (SUCCEEDED(hr))
        {
            return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
        }
        if (! IsNotFoundStatus(hr))
        {
            return reportFailure(L"target probe", hr);
        }
    }
    std::string bodyUtf8;
    hr = BuildJsonBodyForUploadSession(allowOverwrite, bodyUtf8);
    if (FAILED(hr))
    {
        return reportFailure(L"session request body", hr);
    }

    HttpResponse sessionResponse{};
    auto clearSessionResponseBody = wil::scope_exit([&] { SecureClear(sessionResponse.body); });
    hr = SendGraphJsonRequest(*_fileSystem, context, L"POST", BuildGraphCreateUploadSessionUrl(context, normalizedPath), bodyUtf8, {}, false, sessionResponse);
    if (FAILED(hr))
    {
        return reportFailure(L"create session transport", hr);
    }
    if (sessionResponse.statusCode < 200u || sessionResponse.statusCode >= 300u)
    {
        return reportFailure(L"create session response", HresultFromGraphError(sessionResponse.statusCode, sessionResponse.body), sessionResponse.statusCode);
    }

    hr = ParseUploadUrl(sessionResponse.body, _fileSystem->Mode(), _uploadUrl);
    if (FAILED(hr))
    {
        return reportFailure(L"session URL validation", hr, sessionResponse.statusCode);
    }

    _uploadSettings             = _fileSystem->SnapshotSettings();
    const uint64_t chunkBytes64 = ComputeUploadChunkSizeBytes(_uploadSettings);
    if (chunkBytes64 == 0u || chunkBytes64 > static_cast<uint64_t>((std::numeric_limits<size_t>::max)()) ||
        chunkBytes64 > static_cast<uint64_t>((std::numeric_limits<unsigned long>::max)()))
    {
        return HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW);
    }

    _uploadChunkBytes = static_cast<size_t>(chunkBytes64);
    try
    {
        _uploadBuffer.reserve(static_cast<size_t>((std::min)(_expectedSize, chunkBytes64)));
    }
    catch (const std::bad_alloc&)
    {
        return E_OUTOFMEMORY;
    }
    _streamInitialized = true;
    return S_OK;
}

HRESULT MicrosoftDriveFileWriter::FinishPublicationResponse(HRESULT transportStatus,
                                                            const HttpResponse& response,
                                                            uint64_t expectedSize,
                                                            bool sessionFragment) noexcept
{
    if (SUCCEEDED(transportStatus))
    {
        switch (response.statusCode)
        {
            case 200u:
            case 201u:
                if (ParseItemMetadata(response.body, _publishedItem) == S_OK && ! _publishedItem.isFolder && ! _publishedItem.remoteReference &&
                    _publishedItem.sizeKnown && _publishedItem.sizeBytes == expectedSize)
                {
                    _publicationIndeterminate = false;
                    return S_OK;
                }
                break;
            case 202u:
                if (sessionFragment)
                    return S_FALSE; // The upload session must still prove that it needs a suffix.
                break;
            case 400u:
            case 401u:
            case 403u:
            case 404u:
            case 409u:
            case 412u:
            case 413u:
            case 415u:
            case 422u:
            case 423u:
            case 507u: _publicationIndeterminate = false; return HresultFromGraphError(response.statusCode, response.body);
            default: break;
        }
    }
    Debug::Perf::Emit(L"FileOps.MicrosoftDrive.UploadSessionFailure", L"publication outcome unknown", 0u, response.statusCode, 0u, transportStatus);
    return HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE);
}

HRESULT MicrosoftDriveFileWriter::SendUploadFragment(std::span<const std::byte> bytes, uint64_t startOffset, uint64_t totalBytes, uint64_t& nextOffset) noexcept
{
    if (bytes.empty() || totalBytes < startOffset || bytes.size() > totalBytes - startOffset)
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);

    const uint64_t endOffset                = startOffset + bytes.size() - 1u;
    const bool isFinal                      = endOffset + 1u == totalBytes;
    const std::array<HttpHeader, 3> headers = {
        HttpHeader{L"Accept", L"application/json"},
        HttpHeader{L"Content-Length", std::format(L"{}", bytes.size())},
        HttpHeader{L"Content-Range", std::format(L"bytes {}-{}/{}", startOffset, endOffset, totalBytes)},
    };
    if (const HRESULT control = GraphOperationControlVerdict(); FAILED(control))
        return control;
    if (isFinal)
        _publicationIndeterminate = true;
    HttpResponse response{};
    HRESULT hr = SendPreauthenticatedUploadRequest(_uploadSettings, L"PUT", _uploadUrl, headers, bytes.data(), bytes.size(), ! isFinal, response);
    if (isFinal)
    {
        hr = FinishPublicationResponse(hr, response, totalBytes, true);
        if (hr == S_OK)
        {
            nextOffset = totalBytes;
            return S_OK;
        }
        if (FAILED(hr))
            return hr;
    }
    else if (FAILED(hr))
        return hr;
    else if (response.statusCode == 200u || response.statusCode == 201u)
    {
        _publicationIndeterminate = true;
        return HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE);
    }
    else if (response.statusCode != 202u)
        return HresultFromGraphError(response.statusCode, response.body);

    hr = ParseNextExpectedUploadOffset(response.body, totalBytes, nextOffset);
    if (FAILED(hr) || nextOffset <= startOffset || nextOffset > endOffset + 1u || nextOffset >= totalBytes)
        return HRESULT_FROM_WIN32(isFinal ? ERROR_IO_INCOMPLETE : ERROR_INVALID_DATA);
    if (isFinal)
    {
        _publicationIndeterminate = false;
        return HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
    }
    return S_OK;
}

HRESULT MicrosoftDriveFileWriter::FlushStreamingChunk() noexcept
{
    unsigned int partialAcknowledgements = 0u;
    while (! _uploadBuffer.empty())
    {
        if (! _streamInitialized)
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);

        uint64_t nextOffset = 0u;
        const HRESULT hr    = SendUploadFragment(_uploadBuffer, _uploadedBytes, _expectedSize, nextOffset);
        if (FAILED(hr))
            return hr;
        const size_t acceptedBytes = static_cast<size_t>(nextOffset - _uploadedBytes);
        if (acceptedBytes < _uploadBuffer.size() && ++partialAcknowledgements > 16u)
            return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
        _uploadedBytes = nextOffset;
        _uploadBuffer.erase(_uploadBuffer.begin(), _uploadBuffer.begin() + static_cast<std::ptrdiff_t>(acceptedBytes));
    }
    return S_OK;
}

HRESULT MicrosoftDriveFileWriter::WriteStreaming(const void* buffer, unsigned long bytesToWrite, unsigned long* bytesWritten) noexcept
{
    HRESULT hr = InitializeStreamingUpload();
    if (FAILED(hr))
    {
        return hr;
    }

    const auto* input = static_cast<const std::byte*>(buffer);
    while (*bytesWritten < bytesToWrite)
    {
        const size_t available = _uploadChunkBytes - _uploadBuffer.size();
        const size_t remaining = static_cast<size_t>(bytesToWrite - *bytesWritten);
        const size_t toCopy    = (std::min)(available, remaining);
        const size_t oldSize   = _uploadBuffer.size();
        _uploadBuffer.resize(oldSize + toCopy);
        std::memcpy(_uploadBuffer.data() + oldSize, input + *bytesWritten, toCopy);
        *bytesWritten += static_cast<unsigned long>(toCopy);
        _position += static_cast<uint64_t>(toCopy);

        // The last PUT can publish under the final name. Only Commit may send it.
        if (_uploadBuffer.size() == _uploadChunkBytes && _position < _expectedSize)
        {
            hr = FlushStreamingChunk();
            if (FAILED(hr))
            {
                return hr;
            }
        }
    }
    return S_OK;
}

HRESULT MicrosoftDriveFileWriter::UploadSimple(const DriveContext& context, std::wstring_view drivePath, uint64_t fileSize, bool allowOverwrite) noexcept
{
    std::string accessToken;
    HRESULT hr = _fileSystem->AcquireAccessTokenForConnection(
        context.connectionName, context.profile.userName, context.authority, context.scopeText, context.persistRefreshToken, accessToken);
    if (FAILED(hr))
    {
        return hr;
    }
    auto clearToken = wil::scope_exit([&] { SecureClear(accessToken); });

    std::vector<HttpHeader> headers;
    headers.push_back(HttpHeader{L"Accept", L"application/json"});
    headers.push_back(HttpHeader{L"Content-Type", L"application/octet-stream"});
    if (! allowOverwrite)
    {
        headers.push_back(HttpHeader{L"If-None-Match", L"*"});
    }

    HttpResponse response{};
    if (const HRESULT control = GraphOperationControlVerdict(); FAILED(control))
        return control;
    _publicationIndeterminate = true;
    hr                        = SendAuthenticatedGraphHttpRequest(_fileSystem->SnapshotSettings(),
                                                                  L"PUT",
                                                                  BuildGraphUploadContentUrl(context, drivePath),
                                                                  accessToken.c_str(),
                                                                  headers,
                                                                  nullptr,
                                                                  static_cast<size_t>(fileSize),
                                                                  _tempFile.get(),
                                                                  false,
                                                                  response);
    return FinishPublicationResponse(hr, response, fileSize, false);
}

HRESULT MicrosoftDriveFileWriter::UploadWithSession(const DriveContext& context, std::wstring_view drivePath, uint64_t fileSize, bool allowOverwrite) noexcept
{
    std::string bodyUtf8;
    HRESULT hr = BuildJsonBodyForUploadSession(allowOverwrite, bodyUtf8);
    if (FAILED(hr))
    {
        return hr;
    }

    HttpResponse sessionResponse{};
    auto clearSessionResponseBody = wil::scope_exit([&] { SecureClear(sessionResponse.body); });
    hr = SendGraphJsonRequest(*_fileSystem, context, L"POST", BuildGraphCreateUploadSessionUrl(context, drivePath), bodyUtf8, {}, false, sessionResponse);
    if (FAILED(hr))
    {
        return hr;
    }
    if (sessionResponse.statusCode < 200u || sessionResponse.statusCode >= 300u)
    {
        return HresultFromGraphError(sessionResponse.statusCode, sessionResponse.body);
    }

    hr = ParseUploadUrl(sessionResponse.body, _fileSystem->Mode(), _uploadUrl);
    if (FAILED(hr))
    {
        return hr;
    }

    _uploadSettings           = _fileSystem->SnapshotSettings();
    const uint64_t chunkBytes = ComputeUploadChunkSizeBytes(_uploadSettings);
    if (chunkBytes == 0u || chunkBytes > static_cast<uint64_t>((std::numeric_limits<unsigned long>::max)()))
    {
        return HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW);
    }

    hr = ResetFilePointerToStart(_tempFile.get());
    if (FAILED(hr))
    {
        return hr;
    }

    std::vector<std::byte> buffer(static_cast<size_t>(chunkBytes));
    uint64_t offset                      = 0;
    unsigned int partialAcknowledgements = 0u;
    while (offset < fileSize)
    {
        const uint64_t remaining = fileSize - offset;
        const DWORD toRead       = static_cast<DWORD>(std::min<uint64_t>(remaining, chunkBytes));

        DWORD read = 0;
        if (ReadFile(_tempFile.get(), buffer.data(), toRead, &read, nullptr) == 0)
        {
            return HRESULT_FROM_WIN32(GetLastError());
        }
        if (read != toRead)
        {
            return HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
        }

        const uint64_t endOffset = offset + static_cast<uint64_t>(read);
        uint64_t nextOffset      = 0u;
        hr                       = SendUploadFragment(std::span<const std::byte>(buffer.data(), read), offset, fileSize, nextOffset);
        if (FAILED(hr))
            return hr;
        if (nextOffset < endOffset)
        {
            if (++partialAcknowledgements > 16u)
            {
                return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);
            }
        }
        else
        {
            partialAcknowledgements = 0u;
        }

        offset = nextOffset;
        if (offset != endOffset)
        {
            LARGE_INTEGER position{};
            position.QuadPart = static_cast<LONGLONG>(offset);
            if (SetFilePointerEx(_tempFile.get(), position, nullptr, FILE_BEGIN) == FALSE)
            {
                return HRESULT_FROM_WIN32(GetLastError());
            }
        }
    }

    return S_OK;
}

HRESULT MicrosoftDriveFileWriter::Commit() noexcept
{
    if (_committed)
    {
        return S_OK;
    }
    if (FAILED(_failureStatus))
        return _failureStatus;
    _failureStatus = CommitValidated();
    _committed     = _failureStatus == S_OK;
    return _failureStatus;
}

HRESULT MicrosoftDriveFileWriter::CommitValidated() noexcept
{
    if (_hasExpectedSize && _position != _expectedSize)
        return HRESULT_FROM_WIN32(ERROR_HANDLE_EOF);
    if (_streaming)
    {
        HRESULT hr = FlushStreamingChunk();
        if (FAILED(hr))
        {
            return hr;
        }
        if (_uploadedBytes != _expectedSize)
        {
            return HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY);
        }

        return S_OK;
    }
    if (! _tempFile)
    {
        return HRESULT_FROM_WIN32(ERROR_INVALID_HANDLE);
    }

    DriveContext context{};
    HRESULT hr = BuildDriveContext(*_fileSystem, _destinationPath, context);
    if (FAILED(hr))
    {
        return hr;
    }

    const std::wstring normalizedPath = TrimTrailingSlashPreserveRoot(NormalizePluginPath(context.drivePath));
    if (normalizedPath == L"/")
    {
        return HRESULT_FROM_WIN32(ERROR_DIRECTORY);
    }

    const bool allowOverwrite = (_flags & FILESYSTEM_FLAG_ALLOW_OVERWRITE) != 0;
    if (! allowOverwrite)
    {
        ItemMetadata existing{};
        hr = GetItemMetadata(*_fileSystem, context, normalizedPath, false, existing);
        if (SUCCEEDED(hr))
        {
            return HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
        }
        if (! IsNotFoundStatus(hr))
        {
            return hr;
        }
    }
    uint64_t fileSize = 0;
    hr                = GetFileSizeBytes(_tempFile.get(), fileSize);
    if (FAILED(hr))
    {
        return hr;
    }
    if (fileSize != _position)
        return HRESULT_FROM_WIN32(ERROR_INVALID_DATA);

    return fileSize <= kGraphSimpleUploadMaxBytes ? UploadSimple(context, normalizedPath, fileSize, allowOverwrite)
                                                  : UploadWithSession(context, normalizedPath, fileSize, allowOverwrite);
}

FileSystemMicrosoftDrive::Settings FileSystemMicrosoftDrive::SnapshotSettings() const noexcept
{
    std::lock_guard lock(_stateMutex);
    return _settings;
}

IHostConnections* FileSystemMicrosoftDrive::GetHostConnections() const noexcept
{
    return _hostConnections.get();
}

IHostAlerts* FileSystemMicrosoftDrive::GetHostAlerts() const noexcept
{
    return _hostAlerts.get();
}

void FileSystemMicrosoftDrive::ShowMissingClientIdAlert() const noexcept
{
    IHostAlerts* const hostAlerts = GetHostAlerts();
    if (! hostAlerts)
    {
        return;
    }

    std::wstring pluginName = _metaData.name ? _metaData.name : LocalizedPluginName(_mode);
    if (pluginName.empty())
    {
        pluginName = L"Microsoft Drive";
    }

    const std::wstring title   = LoadStringResource(g_hInstance, IDS_FILESYSTEMMICROSOFTDRIVE_ALERT_TITLE_SIGNIN_CONFIG_REQUIRED);
    const std::wstring message = FormatStringResource(g_hInstance, IDS_FILESYSTEMMICROSOFTDRIVE_ALERT_MSG_MISSING_CLIENT_ID_FMT, pluginName);
    if (message.empty())
    {
        return;
    }

    HostAlertRequest request{};
    request.sizeBytes    = sizeof(request);
    request.scope        = HOST_ALERT_SCOPE_APPLICATION;
    request.modality     = HOST_ALERT_MODAL;
    request.severity     = HOST_ALERT_ERROR;
    request.targetWindow = nullptr;
    request.title        = title.empty() ? nullptr : title.c_str();
    request.message      = message.c_str();
    request.closable     = TRUE;

    static_cast<void>(hostAlerts->ShowAlert(&request, nullptr));
}

HRESULT FileSystemMicrosoftDrive::AcquireAccessTokenForConnection(std::wstring_view connectionName,
                                                                  std::wstring_view userName,
                                                                  std::wstring_view authority,
                                                                  std::wstring_view scopeText,
                                                                  bool persistRefreshToken,
                                                                  std::string& accessTokenOut) noexcept
{
    accessTokenOut.clear();

#if defined(ENABLE_TESTS)
    if (g_debugMicrosoftDriveBypassAccessTokenForSelfTest.load())
    {
        accessTokenOut = "microsoft-drive-selftest-token";
        return S_OK;
    }

    // A selftest that blocks activation must never enter the system browser or
    // write back a refresh token to the credential used by the installed profile.
    static const bool nonActivatingSelfTest = []() noexcept
    {
        int argc = 0;
        wil::unique_hlocal_ptr<wchar_t*> argv(CommandLineToArgvW(GetCommandLineW(), &argc));
        if (argv)
        {
            for (int i = 1; i < argc; ++i)
            {
                if (OrdinalString::EqualsNoCase(argv.get()[i], L"--selftest-no-activate"))
                {
                    return true;
                }
            }
        }
        return false;
    }();
    if (nonActivatingSelfTest)
    {
        persistRefreshToken = false;
    }
#endif

    const Settings settings = SnapshotSettings();
    if (settings.clientId.empty())
    {
#if defined(ENABLE_TESTS)
        if (nonActivatingSelfTest)
        {
            return HRESULT_FROM_WIN32(ERROR_BAD_CONFIGURATION);
        }
#endif
        ShowMissingClientIdAlert();
        return HRESULT_FROM_WIN32(ERROR_BAD_CONFIGURATION);
    }

    const std::wstring cacheKey(connectionName);
    const uint64_t nowTickMs = GetTickCount64();

    {
        std::lock_guard lock(_stateMutex);
        const auto it = _tokenCacheByConnectionName.find(cacheKey);
        if (it != _tokenCacheByConnectionName.end() && ! it->second.accessToken.empty() && it->second.expiresAtTickMs > (nowTickMs + 30'000ull))
        {
            accessTokenOut = it->second.accessToken;
            return S_OK;
        }
    }

    std::wstring refreshToken;
    auto clearRefreshToken = wil::scope_exit([&] { SecureClear(refreshToken); });

    IHostConnections* hostConnections = GetHostConnections();
    if (hostConnections)
    {
        wchar_t* rawSecret     = nullptr;
        const HRESULT secretHr = hostConnections->GetConnectionSecret(cacheKey.c_str(), HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN, nullptr, &rawSecret);
        if (SUCCEEDED(secretHr) && rawSecret)
        {
            const size_t rawLength = wcslen(rawSecret);
            refreshToken.assign(rawSecret, rawLength);
            SecureZeroMemory(rawSecret, rawLength * sizeof(wchar_t));
            CoTaskMemFree(rawSecret);
        }
        else if (FAILED(secretHr) && secretHr != HRESULT_FROM_WIN32(ERROR_NOT_FOUND))
        {
            return secretHr;
        }
    }

    auto cacheToken = [&](TokenResponse& token) noexcept -> HRESULT
    {
        if (token.accessToken.empty())
        {
            return HRESULT_FROM_WIN32(ERROR_LOGON_FAILURE);
        }

        const uint64_t ttlSeconds    = std::max<uint64_t>(token.expiresInSeconds, 60ull);
        const uint64_t expiresAtTick = nowTickMs + (ttlSeconds * 1000ull);

        {
            std::lock_guard lock(_stateMutex);
            CachedToken& cached = _tokenCacheByConnectionName[cacheKey];
            SecureClear(cached.accessToken);
            cached.accessToken     = token.accessToken;
            cached.expiresAtTickMs = expiresAtTick;
        }

        accessTokenOut = token.accessToken;
        return S_OK;
    };

    if (! refreshToken.empty())
    {
        TokenResponse refreshed{};
        HRESULT hr = RefreshAccessToken(settings, settings.clientId, authority, scopeText, refreshToken, refreshed);
        if (SUCCEEDED(hr))
        {
            if (hostConnections && ! refreshed.refreshToken.empty())
            {
                const HRESULT storeHr = hostConnections->SetConnectionSecret(
                    cacheKey.c_str(), HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN, refreshed.refreshToken.c_str(), persistRefreshToken ? TRUE : FALSE);
                if (FAILED(storeHr))
                {
                    Debug::Warning(
                        L"Microsoft Drive: Failed to store refreshed token for '{}' (hr=0x{:08X}).", cacheKey.c_str(), static_cast<unsigned long>(storeHr));
                }
            }

            return cacheToken(refreshed);
        }

#if defined(ENABLE_TESTS)
        if (nonActivatingSelfTest)
        {
            Debug::Warning(L"Microsoft Drive: saved sign-in failed during non-activating selftest (hr=0x{:08X}).", static_cast<unsigned long>(hr));
            return hr;
        }
#endif

        const std::wstring_view oauthError = refreshed.error.empty() ? std::wstring_view(L"<none>") : std::wstring_view(refreshed.error);
        const std::wstring_view oauthErrorDescription =
            refreshed.errorDescription.empty() ? std::wstring_view(L"<none>") : std::wstring_view(refreshed.errorDescription);
        Debug::Warning(L"Microsoft Drive: refresh-token auth failed for '{}' (hr=0x{:08X}) authority='{}' clientId='{}' scope='{}' oauthError='{}' "
                       L"oauthErrorDescription='{}'; falling back to interactive auth.",
                       cacheKey.c_str(),
                       static_cast<unsigned long>(hr),
                       authority,
                       settings.clientId,
                       scopeText,
                       oauthError,
                       oauthErrorDescription);

        if (hr == HRESULT_FROM_WIN32(ERROR_LOGON_FAILURE) && hostConnections)
        {
            static_cast<void>(hostConnections->DeleteConnectionSecret(cacheKey.c_str(), HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN, TRUE));
        }
    }

#if defined(ENABLE_TESTS)
    if (nonActivatingSelfTest)
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }
#endif

    TokenResponse interactive{};
    Debug::Info(L"Microsoft Drive: starting interactive auth for '{}' authority='{}' clientId='{}' scope='{}' loginHintPresent={} persistRefreshToken={}",
                cacheKey.c_str(),
                authority,
                settings.clientId,
                scopeText,
                userName.empty() ? L"false" : L"true",
                persistRefreshToken ? L"true" : L"false");
    const HRESULT authHr = LaunchInteractiveAuth(settings, settings.clientId, authority, scopeText, userName, interactive);
    if (FAILED(authHr))
    {
        return authHr;
    }

    if (hostConnections && ! interactive.refreshToken.empty())
    {
        const HRESULT storeHr = hostConnections->SetConnectionSecret(
            cacheKey.c_str(), HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN, interactive.refreshToken.c_str(), persistRefreshToken ? TRUE : FALSE);
        if (FAILED(storeHr))
        {
            Debug::Warning(L"Microsoft Drive: Failed to store refresh token for '{}' (hr=0x{:08X}).", cacheKey.c_str(), static_cast<unsigned long>(storeHr));
        }
    }

    return cacheToken(interactive);
}

void FileSystemMicrosoftDrive::ClearCachedAccessToken(std::wstring_view connectionName) noexcept
{
    std::lock_guard lock(_stateMutex);
    auto it = _tokenCacheByConnectionName.find(std::wstring(connectionName));
    if (it == _tokenCacheByConnectionName.end())
    {
        return;
    }

    SecureClear(it->second.accessToken);
    _tokenCacheByConnectionName.erase(it);
}

void FileSystemMicrosoftDrive::UpdateDriveInfoSnapshot(std::wstring_view displayName, std::wstring_view volumeLabel) noexcept
{
    std::lock_guard lock(_stateMutex);
    _driveDisplayName.assign(displayName);
    _driveVolumeLabel.assign(volumeLabel);
}

HRESULT FileSystemMicrosoftDrive::SetPropertiesJson(std::string jsonUtf8) noexcept
{
    std::lock_guard lock(_stateMutex);
    _propertiesJson = jsonUtf8.empty() ? "{}" : std::move(jsonUtf8);
    return S_OK;
}

FileSystemMicrosoftDriveMode FileSystemMicrosoftDrive::Mode() const noexcept
{
    return _mode;
}

bool FileSystemMicrosoftDrive::TryGetCachedDrive(std::wstring_view connectionName,
                                                 std::wstring& siteIdOut,
                                                 std::wstring& driveIdOut,
                                                 std::wstring& displayNameOut,
                                                 std::wstring& volumeLabelOut,
                                                 std::wstring& webUrlOut) const noexcept
{
    std::lock_guard lock(_stateMutex);
    const auto it = _driveCacheByConnectionName.find(std::wstring(connectionName));
    if (it == _driveCacheByConnectionName.end() || it->second.driveId.empty())
    {
        return false;
    }

    siteIdOut      = it->second.siteId;
    driveIdOut     = it->second.driveId;
    displayNameOut = it->second.displayName;
    volumeLabelOut = it->second.volumeLabel;
    webUrlOut      = it->second.webUrl;
    return true;
}

void FileSystemMicrosoftDrive::StoreCachedDrive(std::wstring_view connectionName,
                                                std::wstring_view siteId,
                                                std::wstring_view driveId,
                                                std::wstring_view displayName,
                                                std::wstring_view volumeLabel,
                                                std::wstring_view webUrl) noexcept
{
    std::lock_guard lock(_stateMutex);
    CachedDrive& cached = _driveCacheByConnectionName[std::wstring(connectionName)];
    cached.siteId.assign(siteId);
    cached.driveId.assign(driveId);
    cached.displayName.assign(displayName);
    cached.volumeLabel.assign(volumeLabel);
    cached.webUrl.assign(webUrl);
}

#if defined(ENABLE_TESTS)
namespace
{
struct DebugDriveItem
{
    std::wstring id;
    std::wstring name;
    std::wstring parentId;
    std::wstring eTag;
    std::string content;
    bool isFolder = false;
};

struct DebugDriveRequest
{
    std::wstring method;
    std::wstring url;
    bool allowRetry  = false;
    bool hasIfMatch  = false;
    DWORD statusCode = 0;
};

[[nodiscard]] std::string JsonQuote(std::wstring_view value) noexcept
{
    std::string utf8 = Utf8FromUtf16(value);
    std::string quoted;
    quoted.reserve(utf8.size() + 2u);
    quoted.push_back('"');
    for (const char ch : utf8)
    {
        switch (ch)
        {
            case '\\': quoted.append("\\\\"); break;
            case '"': quoted.append("\\\""); break;
            case '\b': quoted.append("\\b"); break;
            case '\f': quoted.append("\\f"); break;
            case '\n': quoted.append("\\n"); break;
            case '\r': quoted.append("\\r"); break;
            case '\t': quoted.append("\\t"); break;
            default: quoted.push_back(ch); break;
        }
    }
    quoted.push_back('"');
    return quoted;
}

[[nodiscard]] std::wstring EnsureLeadingSlash(std::wstring path) noexcept
{
    if (path.empty() || path.front() != L'/')
    {
        path.insert(path.begin(), L'/');
    }
    return NormalizePluginPath(path);
}

[[nodiscard]] std::wstring ExtractRootPathFromDebugUrl(std::wstring_view url) noexcept
{
    const size_t root = url.find(L"/root");
    if (root == std::wstring_view::npos)
    {
        return {};
    }

    const size_t afterRoot = root + std::wstring_view(L"/root").size();
    if (afterRoot >= url.size() || url[afterRoot] == L'?' || url.substr(afterRoot).starts_with(L"/children"))
    {
        return L"/";
    }

    constexpr std::wstring_view kPathPrefix = L":/";
    if (! url.substr(afterRoot).starts_with(kPathPrefix))
    {
        return {};
    }

    const size_t pathStart = afterRoot + kPathPrefix.size();
    const size_t pathEnd   = url.find(L':', pathStart);
    if (pathEnd == std::wstring_view::npos || pathEnd < pathStart)
    {
        return {};
    }

    return EnsureLeadingSlash(std::wstring(url.substr(pathStart, pathEnd - pathStart)));
}

[[nodiscard]] std::wstring ExtractItemIdFromDebugUrl(std::wstring_view url) noexcept
{
    constexpr std::wstring_view kItems = L"/items/";
    const size_t itemStart             = url.find(kItems);
    if (itemStart == std::wstring_view::npos)
    {
        return {};
    }

    const size_t idStart = itemStart + kItems.size();
    size_t idEnd         = url.find(L'/', idStart);
    if (idEnd == std::wstring_view::npos)
    {
        idEnd = url.find(L'?', idStart);
    }
    if (idEnd == std::wstring_view::npos)
    {
        idEnd = url.size();
    }
    return std::wstring(url.substr(idStart, idEnd - idStart));
}

[[nodiscard]] bool TryReadDebugMoveBody(std::string_view bodyUtf8, std::wstring& nameOut, std::wstring& parentIdOut) noexcept
{
    nameOut.clear();
    parentIdOut.clear();

    yyjson_doc* doc = yyjson_read(bodyUtf8.data(), bodyUtf8.size(), YYJSON_READ_ALLOW_BOM);
    if (! doc)
    {
        return false;
    }
    Common::Json::UniqueDocument docOwner{doc};

    yyjson_val* root = yyjson_doc_get_root(doc);
    if (! root || ! yyjson_is_obj(root))
    {
        return false;
    }

    nameOut = TryGetJsonString(root, "name").value_or(L"");
    if (yyjson_val* parent = yyjson_obj_get(root, "parentReference"); parent && yyjson_is_obj(parent))
    {
        parentIdOut = TryGetJsonString(parent, "id").value_or(L"");
    }
    return ! nameOut.empty();
}

[[nodiscard]] std::wstring_view FindDebugHeader(std::span<const HttpHeader> headers, std::wstring_view name) noexcept;

class DebugGraphDrive final
{
public:
    DebugGraphDrive()
    {
        _items.push_back(DebugDriveItem{.id = L"root", .name = L"", .parentId = L"", .eTag = L"\"v0\"", .isFolder = true});
    }

    DebugGraphDrive(const DebugGraphDrive&)            = delete;
    DebugGraphDrive& operator=(const DebugGraphDrive&) = delete;
    DebugGraphDrive(DebugGraphDrive&&)                 = delete;
    DebugGraphDrive& operator=(DebugGraphDrive&&)      = delete;

    DebugDriveItem* AddFolder(std::wstring_view path)
    {
        return AddItem(path, true);
    }

    DebugDriveItem* AddFile(std::wstring_view path)
    {
        return AddItem(path, false);
    }

    DebugDriveItem* AddRawChild(std::wstring_view parentPath, std::wstring_view name, bool isFolder)
    {
        DebugDriveItem* parent = FindByPath(parentPath);
        if (! parent || ! parent->isFolder)
        {
            return nullptr;
        }

        _items.push_back(DebugDriveItem{
            .id = std::format(L"id-{}", _nextId++), .name = std::wstring(name), .parentId = parent->id, .eTag = NextEtag(), .isFolder = isFolder});
        return &_items.back();
    }

    [[nodiscard]] bool MoveAndRewriteExternally(std::wstring_view sourcePath,
                                                std::wstring_view destinationParentPath,
                                                std::wstring_view destinationName,
                                                std::string_view content) noexcept
    {
        DebugDriveItem* item         = FindByPath(sourcePath);
        DebugDriveItem* targetParent = FindByPath(destinationParentPath);
        if (! item || ! targetParent || ! targetParent->isFolder || FindChild(targetParent->id, destinationName) != nullptr)
        {
            return false;
        }

        item->parentId = targetParent->id;
        item->name.assign(destinationName);
        item->content.assign(content);
        item->eTag = NextEtag();
        return true;
    }

    [[nodiscard]] bool ReplaceFileExternally(std::wstring_view path, std::string_view content, std::wstring& replacementIdOut) noexcept
    {
        replacementIdOut.clear();
        DebugDriveItem* existing = FindByPath(path);
        if (! existing || existing->isFolder)
        {
            return false;
        }

        const std::wstring oldId    = existing->id;
        const std::wstring name     = existing->name;
        const std::wstring parentId = existing->parentId;
        const auto found            = std::find_if(_items.begin(), _items.end(), [&](const DebugDriveItem& item) noexcept { return item.id == oldId; });
        if (found == _items.end())
        {
            return false;
        }
        _items.erase(found);
        _items.push_back(DebugDriveItem{.id       = std::format(L"id-{}", _nextId++),
                                        .name     = name,
                                        .parentId = parentId,
                                        .eTag     = NextEtag(),
                                        .content  = std::string(content),
                                        .isFolder = false});
        replacementIdOut = _items.back().id;
        return true;
    }

    [[nodiscard]] bool RewriteFileExternally(std::wstring_view path, std::string_view content) noexcept
    {
        DebugDriveItem* item = FindByPath(path);
        if (! item || item->isFolder)
        {
            return false;
        }
        item->content.assign(content);
        item->eTag = NextEtag();
        return true;
    }

    [[nodiscard]] std::wstring ItemEtag(std::wstring_view path) noexcept
    {
        const DebugDriveItem* item = FindByPath(path);
        return item ? item->eTag : std::wstring{};
    }

    [[nodiscard]] std::string ItemContent(std::wstring_view path) noexcept
    {
        const DebugDriveItem* item = FindByPath(path);
        return item ? item->content : std::string{};
    }

    [[nodiscard]] bool Exists(std::wstring_view path, bool isFolder) noexcept
    {
        const DebugDriveItem* item = FindByPath(path);
        return item && item->isFolder == isFolder;
    }

    [[nodiscard]] std::wstring ItemId(std::wstring_view path) noexcept
    {
        const DebugDriveItem* item = FindByPath(path);
        return item ? item->id : std::wstring{};
    }

    [[nodiscard]] bool HasItemId(std::wstring_view id) const noexcept
    {
        return FindById(id) != nullptr;
    }

    [[nodiscard]] bool HasExactLeafName(std::wstring_view path, std::wstring_view expectedName) noexcept
    {
        const DebugDriveItem* item = FindByPath(path);
        return item != nullptr && item->name == expectedName;
    }

    void SetGetDelayMs(unsigned long delayMs) noexcept
    {
        _getDelayMs = delayMs;
    }

    [[nodiscard]] unsigned int CountRequests(std::wstring_view method) const noexcept
    {
        unsigned int count = 0;
        for (const DebugDriveRequest& request : requests)
        {
            if (OrdinalString::EqualsNoCase(request.method, method))
            {
                ++count;
            }
        }
        return count;
    }

    [[nodiscard]] unsigned int CountItemIdGetRequests() const noexcept
    {
        unsigned int count = 0;
        for (const DebugDriveRequest& request : requests)
        {
            if (OrdinalString::EqualsNoCase(request.method, L"GET") && request.url.find(L"/items/") != std::wstring::npos)
            {
                ++count;
            }
        }
        return count;
    }

    [[nodiscard]] bool AllRequestsAllowedRetry(std::wstring_view method) const noexcept
    {
        bool saw = false;
        for (const DebugDriveRequest& request : requests)
        {
            if (OrdinalString::EqualsNoCase(request.method, method))
            {
                saw = true;
                if (! request.allowRetry)
                {
                    return false;
                }
            }
        }
        return saw;
    }

    [[nodiscard]] bool AllRequestsDisallowedRetry(std::wstring_view method) const noexcept
    {
        bool saw = false;
        for (const DebugDriveRequest& request : requests)
        {
            if (OrdinalString::EqualsNoCase(request.method, method))
            {
                saw = true;
                if (request.allowRetry)
                {
                    return false;
                }
            }
        }
        return saw;
    }

    [[nodiscard]] bool AllRequestsOmittedIfMatch(std::wstring_view method) const noexcept
    {
        bool saw = false;
        for (const DebugDriveRequest& request : requests)
        {
            if (OrdinalString::EqualsNoCase(request.method, method))
            {
                saw = true;
                if (request.hasIfMatch)
                {
                    return false;
                }
            }
        }
        return saw;
    }

    [[nodiscard]] HRESULT Handle(std::wstring_view method,
                                 std::wstring_view url,
                                 std::span<const HttpHeader> headers,
                                 std::string_view bodyUtf8,
                                 bool allowRetry,
                                 HttpResponse& responseOut) noexcept
    {
        responseOut         = {};
        HRESULT transportHr = S_OK;
        if (OrdinalString::EqualsNoCase(method, L"GET"))
        {
            if (_getDelayMs != 0u)
            {
                Sleep(_getDelayMs);
            }
            if (url.find(L"/children") != std::wstring_view::npos)
            {
                HandleChildren(url, responseOut);
            }
            else if (url.find(L"/items/") != std::wstring_view::npos)
            {
                HandleMetadataById(url, responseOut);
            }
            else
            {
                HandleMetadata(url, responseOut);
            }
        }
        else if (OrdinalString::EqualsNoCase(method, L"PATCH"))
        {
            ++_patchAttemptCount;
            if (patchPreCommitTransportFailureOnAttempt > 0 && _patchAttemptCount == patchPreCommitTransportFailureOnAttempt)
            {
                transportHr = HRESULT_FROM_WIN32(ERROR_WINHTTP_CONNECTION_ERROR);
            }
            else
            {
                HandlePatch(url, headers, bodyUtf8, responseOut);
                if (patchCommitThenTransportFailureOnAttempt > 0 && _patchAttemptCount == patchCommitThenTransportFailureOnAttempt &&
                    responseOut.statusCode >= 200u && responseOut.statusCode < 300u)
                {
                    transportHr = HRESULT_FROM_WIN32(ERROR_WINHTTP_CONNECTION_ERROR);
                }
            }
        }
        else if (OrdinalString::EqualsNoCase(method, L"DELETE"))
        {
            ++_deleteAttemptCount;
            if (! replacePathBeforeNextDelete.empty())
            {
                std::wstring replacementId;
                static_cast<void>(ReplaceFileExternally(replacePathBeforeNextDelete, "replacement", replacementId));
                lastReplacementId = std::move(replacementId);
                replacePathBeforeNextDelete.clear();
            }
            if (deletePreCommitTransportFailureOnAttempt > 0 && _deleteAttemptCount == deletePreCommitTransportFailureOnAttempt)
            {
                transportHr = HRESULT_FROM_WIN32(ERROR_WINHTTP_CONNECTION_ERROR);
            }
            else
            {
                HandleDelete(url, responseOut);
                if (deleteCommitThenRetryableResponseOnAttempt > 0 && _deleteAttemptCount == deleteCommitThenRetryableResponseOnAttempt &&
                    responseOut.statusCode == 204u)
                {
                    responseOut.statusCode = 503u;
                    responseOut.retryAfter = L"0";
                    responseOut.body       = R"json({"error":{"code":"serviceUnavailable"}})json";
                }
                else if (deleteCommitThenTransportFailureOnAttempt > 0 && _deleteAttemptCount == deleteCommitThenTransportFailureOnAttempt &&
                         responseOut.statusCode == 204u)
                {
                    transportHr = HRESULT_FROM_WIN32(ERROR_WINHTTP_CONNECTION_ERROR);
                }
            }
        }
        else if (OrdinalString::EqualsNoCase(method, L"POST"))
        {
            HandlePost(url, bodyUtf8, responseOut);
        }
        else
        {
            responseOut.statusCode = 400u;
            responseOut.body       = R"json({"error":{"code":"badRequest"}})json";
        }

        requests.push_back(DebugDriveRequest{
            .method     = std::wstring(method),
            .url        = std::wstring(url),
            .allowRetry = allowRetry,
            .hasIfMatch = ! FindDebugHeader(headers, L"If-Match").empty(),
            .statusCode = responseOut.statusCode,
        });
        return transportHr;
    }

    int patchThrottleRemaining                     = 0;
    int deleteThrottleRemaining                    = 0;
    int postAmbiguousCreateRemaining               = 0;
    int patchCommitThenTransportFailureOnAttempt   = 0;
    int patchPreCommitTransportFailureOnAttempt    = 0;
    int deleteCommitThenRetryableResponseOnAttempt = 0;
    int deleteCommitThenTransportFailureOnAttempt  = 0;
    int deletePreCommitTransportFailureOnAttempt   = 0;
    std::wstring replacePathBeforeNextDelete;
    std::wstring lastReplacementId;
    std::vector<DebugDriveRequest> requests;

private:
    DebugDriveItem* AddItem(std::wstring_view rawPath, bool isFolder)
    {
        const std::wstring path = TrimTrailingSlashPreserveRoot(NormalizePluginPath(rawPath));
        if (path == L"/" || path.empty())
        {
            return FindById(L"root");
        }

        const size_t slash            = path.find_last_of(L'/');
        const std::wstring parentPath = slash == 0u ? L"/" : path.substr(0, slash);
        const std::wstring name       = path.substr(slash + 1u);
        DebugDriveItem* parent        = AddItem(parentPath, true);
        if (! parent)
        {
            return nullptr;
        }

        if (DebugDriveItem* existing = FindChild(parent->id, name))
        {
            existing->isFolder = isFolder;
            return existing;
        }

        _items.push_back(
            DebugDriveItem{.id = std::format(L"id-{}", _nextId++), .name = name, .parentId = parent->id, .eTag = NextEtag(), .isFolder = isFolder});
        return &_items.back();
    }

    [[nodiscard]] std::wstring NextEtag()
    {
        return std::format(L"\"v{}\"", _nextVersion++);
    }

    [[nodiscard]] DebugDriveItem* FindById(std::wstring_view id) noexcept
    {
        for (DebugDriveItem& item : _items)
        {
            if (OrdinalString::EqualsNoCase(item.id, id))
            {
                return &item;
            }
        }
        return nullptr;
    }

    [[nodiscard]] const DebugDriveItem* FindById(std::wstring_view id) const noexcept
    {
        for (const DebugDriveItem& item : _items)
        {
            if (OrdinalString::EqualsNoCase(item.id, id))
            {
                return &item;
            }
        }
        return nullptr;
    }

    [[nodiscard]] DebugDriveItem* FindChild(std::wstring_view parentId, std::wstring_view name) noexcept
    {
        for (DebugDriveItem& item : _items)
        {
            if (OrdinalString::EqualsNoCase(item.parentId, parentId) && OrdinalString::EqualsNoCase(item.name, name))
            {
                return &item;
            }
        }
        return nullptr;
    }

    [[nodiscard]] const DebugDriveItem* FindChild(std::wstring_view parentId, std::wstring_view name) const noexcept
    {
        for (const DebugDriveItem& item : _items)
        {
            if (OrdinalString::EqualsNoCase(item.parentId, parentId) && OrdinalString::EqualsNoCase(item.name, name))
            {
                return &item;
            }
        }
        return nullptr;
    }

    [[nodiscard]] DebugDriveItem* FindByPath(std::wstring_view rawPath) noexcept
    {
        const std::wstring path = TrimTrailingSlashPreserveRoot(NormalizePluginPath(rawPath));
        if (path == L"/" || path.empty())
        {
            return FindById(L"root");
        }

        DebugDriveItem* current = FindById(L"root");
        size_t start            = 1u;
        while (current && start < path.size())
        {
            const size_t slash      = path.find(L'/', start);
            const size_t segmentEnd = slash == std::wstring::npos ? path.size() : slash;
            const std::wstring name = path.substr(start, segmentEnd - start);
            current                 = FindChild(current->id, name);
            start                   = slash == std::wstring::npos ? path.size() : slash + 1u;
        }
        return current;
    }

    [[nodiscard]] const DebugDriveItem* FindByPath(std::wstring_view rawPath) const noexcept
    {
        const std::wstring path = TrimTrailingSlashPreserveRoot(NormalizePluginPath(rawPath));
        if (path == L"/" || path.empty())
        {
            return FindById(L"root");
        }

        const DebugDriveItem* current = FindById(L"root");
        size_t start                  = 1u;
        while (current && start < path.size())
        {
            const size_t slash      = path.find(L'/', start);
            const size_t segmentEnd = slash == std::wstring::npos ? path.size() : slash;
            const std::wstring name = path.substr(start, segmentEnd - start);
            current                 = FindChild(current->id, name);
            start                   = slash == std::wstring::npos ? path.size() : slash + 1u;
        }
        return current;
    }

    [[nodiscard]] std::string ItemJson(const DebugDriveItem& item) const noexcept
    {
        return std::format(R"json({{"id":{},"name":{},"eTag":{},"size":0,"parentReference":{{"id":{}}},{}}})json",
                           JsonQuote(item.id),
                           JsonQuote(item.name),
                           JsonQuote(item.eTag),
                           JsonQuote(item.parentId),
                           item.isFolder ? R"json("folder":{})json" : R"json("file":{})json");
    }

    [[nodiscard]] std::string ChildrenJson(std::wstring_view parentId) const noexcept
    {
        std::string json = R"json({"value":[)json";
        bool first       = true;
        for (const DebugDriveItem& item : _items)
        {
            if (! OrdinalString::EqualsNoCase(item.parentId, parentId))
            {
                continue;
            }
            if (! first)
            {
                json.push_back(',');
            }
            first = false;
            json.append(ItemJson(item));
        }
        json.append("]}");
        return json;
    }

    void SetNotFound(HttpResponse& responseOut) const noexcept
    {
        responseOut.statusCode = 404u;
        responseOut.body       = R"json({"error":{"code":"itemNotFound"}})json";
    }

    void HandleMetadata(std::wstring_view url, HttpResponse& responseOut) const noexcept
    {
        const std::wstring path    = ExtractRootPathFromDebugUrl(url);
        const DebugDriveItem* item = FindByPath(path);
        if (! item)
        {
            SetNotFound(responseOut);
            return;
        }
        responseOut.statusCode = 200u;
        responseOut.body       = ItemJson(*item);
    }

    void HandleMetadataById(std::wstring_view url, HttpResponse& responseOut) const noexcept
    {
        const DebugDriveItem* item = FindById(ExtractItemIdFromDebugUrl(url));
        if (! item)
        {
            SetNotFound(responseOut);
            return;
        }
        responseOut.statusCode = 200u;
        responseOut.body       = ItemJson(*item);
    }

    void HandleChildren(std::wstring_view url, HttpResponse& responseOut) const noexcept
    {
        const std::wstring path    = ExtractRootPathFromDebugUrl(url);
        const DebugDriveItem* item = FindByPath(path);
        if (! item)
        {
            SetNotFound(responseOut);
            return;
        }
        if (! item->isFolder)
        {
            responseOut.statusCode = 400u;
            responseOut.body       = R"json({"error":{"code":"notAFolder"}})json";
            return;
        }
        responseOut.statusCode = 200u;
        responseOut.body       = ChildrenJson(item->id);
    }

    void HandlePatch(std::wstring_view url, std::span<const HttpHeader> headers, std::string_view bodyUtf8, HttpResponse& responseOut) noexcept
    {
        if (patchThrottleRemaining > 0)
        {
            --patchThrottleRemaining;
            responseOut.statusCode = 429u;
            responseOut.retryAfter = L"0";
            responseOut.body       = R"json({"error":{"code":"tooManyRequests"}})json";
            return;
        }

        DebugDriveItem* item = FindById(ExtractItemIdFromDebugUrl(url));
        if (! item)
        {
            SetNotFound(responseOut);
            return;
        }

        const std::wstring_view expectedEtag = FindDebugHeader(headers, L"If-Match");
        if (! expectedEtag.empty() && expectedEtag != item->eTag)
        {
            responseOut.statusCode = 412u;
            responseOut.body       = R"json({"error":{"code":"preconditionFailed"}})json";
            return;
        }

        std::wstring name;
        std::wstring parentId;
        if (! TryReadDebugMoveBody(bodyUtf8, name, parentId))
        {
            responseOut.statusCode = 400u;
            responseOut.body       = R"json({"error":{"code":"badRequest"}})json";
            return;
        }

        DebugDriveItem* targetParent = parentId.empty() ? FindById(item->parentId) : FindById(parentId);
        if (! targetParent || ! targetParent->isFolder)
        {
            SetNotFound(responseOut);
            return;
        }
        if (DebugDriveItem* collision = FindChild(targetParent->id, name); collision != nullptr && collision != item)
        {
            responseOut.statusCode = 409u;
            responseOut.body       = R"json({"error":{"code":"nameAlreadyExists"}})json";
            return;
        }
        item->parentId = targetParent->id;
        item->name     = name;
        item->eTag     = NextEtag();

        responseOut.statusCode = 200u;
        responseOut.body       = ItemJson(*item);
    }

    void HandleDelete(std::wstring_view url, HttpResponse& responseOut) noexcept
    {
        if (deleteThrottleRemaining > 0)
        {
            --deleteThrottleRemaining;
            responseOut.statusCode = 429u;
            responseOut.retryAfter = L"0";
            responseOut.body       = R"json({"error":{"code":"tooManyRequests"}})json";
            return;
        }

        const std::wstring id = ExtractItemIdFromDebugUrl(url);
        const auto it =
            std::find_if(_items.begin(), _items.end(), [&](const DebugDriveItem& item) noexcept { return OrdinalString::EqualsNoCase(item.id, id); });
        if (it == _items.end())
        {
            SetNotFound(responseOut);
            return;
        }

        _items.erase(it);
        responseOut.statusCode = 204u;
    }

    void HandlePost(std::wstring_view url, std::string_view bodyUtf8, HttpResponse& responseOut) noexcept
    {
        const std::wstring parentId = ExtractItemIdFromDebugUrl(url);
        DebugDriveItem* parent      = FindById(parentId);
        if (! parent || ! parent->isFolder)
        {
            SetNotFound(responseOut);
            return;
        }

        std::wstring name;
        std::wstring ignoredParentId;
        if (! TryReadDebugMoveBody(bodyUtf8, name, ignoredParentId))
        {
            responseOut.statusCode = 400u;
            responseOut.body       = R"json({"error":{"code":"badRequest"}})json";
            return;
        }

        if (FindChild(parent->id, name))
        {
            responseOut.statusCode = 409u;
            responseOut.body       = R"json({"error":{"code":"nameAlreadyExists"}})json";
            return;
        }

        _items.push_back(DebugDriveItem{.id = std::format(L"id-{}", _nextId++), .name = name, .parentId = parent->id, .eTag = NextEtag(), .isFolder = true});
        DebugDriveItem& created = _items.back();

        if (postAmbiguousCreateRemaining > 0)
        {
            --postAmbiguousCreateRemaining;
            responseOut.statusCode = 503u;
            responseOut.retryAfter = L"0";
            responseOut.body       = R"json({"error":{"code":"serviceUnavailable"}})json";
            return;
        }

        responseOut.statusCode = 201u;
        responseOut.body       = ItemJson(created);
    }

    std::vector<DebugDriveItem> _items;
    unsigned int _nextId      = 1;
    unsigned int _nextVersion = 1;
    unsigned long _getDelayMs = 0u;
    int _patchAttemptCount    = 0;
    int _deleteAttemptCount   = 0;
};

[[nodiscard]] HRESULT DebugGraphHook(void* cookie,
                                     std::wstring_view method,
                                     std::wstring_view url,
                                     std::span<const HttpHeader> headers,
                                     std::string_view bodyUtf8,
                                     bool allowRetry,
                                     HttpResponse& responseOut) noexcept
{
    if (! cookie)
    {
        return E_POINTER;
    }
    return static_cast<DebugGraphDrive*>(cookie)->Handle(method, url, headers, bodyUtf8, allowRetry, responseOut);
}

[[nodiscard]] DriveContext MakeDebugDriveContext() noexcept
{
    DriveContext context{};
    context.connectionName      = L"microsoft-drive-selftest";
    context.profile.name        = context.connectionName;
    context.profile.pluginId    = L"builtin/file-system-onedrive-personal";
    context.profile.authMode    = L"oauth2Pkce";
    context.authority           = L"consumers";
    context.scopeText           = L"offline_access Files.ReadWrite User.Read openid profile";
    context.driveId             = L"drive-selftest";
    context.driveDisplayName    = L"Microsoft Drive SelfTest";
    context.driveVolumeLabel    = L"Microsoft Drive SelfTest";
    context.persistRefreshToken = false;
    return context;
}

constexpr Common::DebugSelfTest::Check DebugCheck{L"Microsoft Drive"};

[[nodiscard]] wil::com_ptr<FileSystemMicrosoftDrive> MakeDebugFileSystem() noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs;
    auto* raw = new (std::nothrow) FileSystemMicrosoftDrive(FileSystemMicrosoftDriveMode::OneDrivePersonal, nullptr);
    if (raw)
    {
        fs.attach(raw);
    }
    return fs;
}

class DebugLegacyMicrosoftDriveMergeDestinationRefetchScope final
{
public:
    explicit DebugLegacyMicrosoftDriveMergeDestinationRefetchScope(bool enabled) noexcept : _previous(g_forceLegacyMicrosoftDriveMergeDestinationRefetch)
    {
        g_forceLegacyMicrosoftDriveMergeDestinationRefetch = enabled;
    }

    ~DebugLegacyMicrosoftDriveMergeDestinationRefetchScope() noexcept
    {
        g_forceLegacyMicrosoftDriveMergeDestinationRefetch = _previous;
    }

    DebugLegacyMicrosoftDriveMergeDestinationRefetchScope(const DebugLegacyMicrosoftDriveMergeDestinationRefetchScope&)            = delete;
    DebugLegacyMicrosoftDriveMergeDestinationRefetchScope& operator=(const DebugLegacyMicrosoftDriveMergeDestinationRefetchScope&) = delete;
    DebugLegacyMicrosoftDriveMergeDestinationRefetchScope(DebugLegacyMicrosoftDriveMergeDestinationRefetchScope&&)                 = delete;
    DebugLegacyMicrosoftDriveMergeDestinationRefetchScope& operator=(DebugLegacyMicrosoftDriveMergeDestinationRefetchScope&&)      = delete;

private:
    bool _previous = false;
};

class DebugOverwriteMutationValidationScope final
{
public:
    explicit DebugOverwriteMutationValidationScope(bool skipValidation) noexcept : _previous(g_skipMicrosoftDriveOverwriteMutationValidationForSelfTest)
    {
        g_skipMicrosoftDriveOverwriteMutationValidationForSelfTest = skipValidation;
    }

    ~DebugOverwriteMutationValidationScope() noexcept
    {
        g_skipMicrosoftDriveOverwriteMutationValidationForSelfTest = _previous;
    }

    DebugOverwriteMutationValidationScope(const DebugOverwriteMutationValidationScope&)            = delete;
    DebugOverwriteMutationValidationScope& operator=(const DebugOverwriteMutationValidationScope&) = delete;
    DebugOverwriteMutationValidationScope(DebugOverwriteMutationValidationScope&&)                 = delete;
    DebugOverwriteMutationValidationScope& operator=(DebugOverwriteMutationValidationScope&&)      = delete;

private:
    bool _previous = false;
};

struct DebugMergeMetadataScenarioResult
{
    MoveMetadataMetrics metrics{};
    unsigned int graphGetCount   = 0u;
    unsigned int graphPatchCount = 0u;
    bool graphCorrect            = false;
    HRESULT hr                   = E_FAIL;
};

[[nodiscard]] DebugMergeMetadataScenarioResult RunDebugMergeMetadataScenario(FileSystemMicrosoftDrive& fs, bool forceLegacyRefetch) noexcept
{
    constexpr size_t kChildCount = 16u;
    const DriveContext context   = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFolder(L"/dst/Foo");
    for (size_t i = 0u; i < kChildCount; ++i)
    {
        graph.AddFile(std::format(L"/src/Foo/item-{:02}.txt", i));
    }
    graph.SetGetDelayMs(3u);

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    DebugLegacyMicrosoftDriveMergeDestinationRefetchScope legacyScope(forceLegacyRefetch);

    DebugMergeMetadataScenarioResult result{};
    result.hr = MoveOrRenameItem(
        fs, context, context, L"/src/Foo", L"/dst/Foo", FILESYSTEM_FLAG_RECURSIVE, MoveIssueReporter{}, true, CancelProbe{}, nullptr, &result.metrics);
    result.graphGetCount   = graph.CountRequests(L"GET");
    result.graphPatchCount = graph.CountRequests(L"PATCH");
    result.graphCorrect    = result.hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && graph.Exists(L"/src/Foo", true);
    for (size_t i = 0u; i < kChildCount && result.graphCorrect; ++i)
    {
        const std::wstring name = std::format(L"item-{:02}.txt", i);
        result.graphCorrect     = ! graph.Exists(std::format(L"/src/Foo/{}", name), false) && graph.Exists(std::format(L"/dst/Foo/{}", name), false);
    }
    return result;
}

void RunDebugMergeDestinationMetadataReuseSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"merge metadata-reuse selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DebugMergeMetadataScenarioResult baseline  = RunDebugMergeMetadataScenario(*fs, true);
    const DebugMergeMetadataScenarioResult candidate = RunDebugMergeMetadataScenario(*fs, false);
    constexpr uint64_t kChildCount                   = 16u;
    constexpr uint64_t kLegacyMetadataGets           = 3u + (kChildCount * 5u);
    constexpr uint64_t kCandidateMetadataGets        = 3u + (kChildCount * 4u);

    DebugCheck(baseline.graphCorrect, L"legacy merge metadata baseline should move every child and retain only source-folder cleanup debt", passed, failed);
    DebugCheck(baseline.metrics.metadataGetCount == kLegacyMetadataGets && baseline.graphGetCount == kLegacyMetadataGets + 1u &&
                   baseline.graphPatchCount == kChildCount && baseline.metrics.mergeChildCount == kChildCount,
               L"legacy merge metadata baseline should perform five item-metadata GETs per child plus top-level lookups",
               passed,
               failed);
    DebugCheck(candidate.graphCorrect, L"candidate merge metadata path should preserve child moves and source-folder cleanup debt", passed, failed);
    DebugCheck(candidate.metrics.metadataGetCount == kCandidateMetadataGets && candidate.graphGetCount == kCandidateMetadataGets + 1u &&
                   candidate.graphPatchCount == kChildCount && candidate.metrics.mergeChildCount == kChildCount,
               L"candidate merge metadata path should remove exactly one destination GET per child",
               passed,
               failed);
    // Exact request counts above are the deterministic performance gate. Wall-clock ratios remain
    // archived telemetry because scheduler stalls can dominate a 3-ms synthetic request on a busy host.
    DebugCheck(baseline.metrics.metadataGetUs > 0u && candidate.metrics.metadataGetUs > 0u,
               L"merge metadata performance scenarios should publish nonzero timing evidence",
               passed,
               failed);

    if (Debug::Perf::IsCaptureEnabled())
    {
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.Merge.Baseline",
                          L"16-child no-conflict merge; legacy destination refetch; fixed 3-ms GET latency",
                          baseline.metrics.metadataGetUs,
                          baseline.metrics.metadataGetCount,
                          baseline.graphGetCount,
                          baseline.hr);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.Merge.Candidate",
                          L"16-child no-conflict merge; merge-local destination lookup reuse; fixed 3-ms GET latency",
                          candidate.metrics.metadataGetUs,
                          candidate.metrics.metadataGetCount,
                          candidate.graphGetCount,
                          candidate.hr);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.Merge.Improvement",
                          L"candidate removes one item-metadata GET per merge child",
                          baseline.metrics.metadataGetUs - (std::min)(baseline.metrics.metadataGetUs, candidate.metrics.metadataGetUs),
                          baseline.metrics.metadataGetCount,
                          candidate.metrics.metadataGetCount,
                          candidate.hr);
    }
}

struct DebugOverwriteValidationPerfResult
{
    MoveMetadataMetrics metrics{};
    unsigned int graphGetCount    = 0u;
    unsigned int graphPatchCount  = 0u;
    unsigned int graphDeleteCount = 0u;
    bool graphCorrect             = false;
    HRESULT hr                    = E_FAIL;
};

[[nodiscard]] DebugOverwriteValidationPerfResult RunDebugOverwriteValidationPerfScenario(FileSystemMicrosoftDrive& fs, bool skipValidation) noexcept
{
    constexpr size_t kChildCount = 16u;
    const DriveContext context   = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFolder(L"/dst/Foo");
    std::array<std::wstring, kChildCount> sourceIds{};
    std::array<std::wstring, kChildCount> oldDestinationIds{};
    for (size_t i = 0u; i < kChildCount; ++i)
    {
        const std::wstring name = std::format(L"item-{:02}.txt", i);
        graph.AddFile(std::format(L"/src/Foo/{}", name));
        graph.AddFile(std::format(L"/dst/Foo/{}", name));
        sourceIds[i]         = graph.ItemId(std::format(L"/src/Foo/{}", name));
        oldDestinationIds[i] = graph.ItemId(std::format(L"/dst/Foo/{}", name));
    }
    graph.SetGetDelayMs(3u);

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    DebugOverwriteMutationValidationScope validationScope(skipValidation);

    DebugOverwriteValidationPerfResult result{};
    result.hr               = MoveOrRenameItem(fs,
                                               context,
                                               context,
                                               L"/src/Foo",
                                               L"/dst/Foo",
                                               static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE),
                                               MoveIssueReporter{},
                                               true,
                                               CancelProbe{},
                                               nullptr,
                                               &result.metrics);
    result.graphGetCount    = graph.CountRequests(L"GET");
    result.graphPatchCount  = graph.CountRequests(L"PATCH");
    result.graphDeleteCount = graph.CountRequests(L"DELETE");
    result.graphCorrect     = result.hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && graph.Exists(L"/src/Foo", true);
    for (size_t i = 0u; i < kChildCount && result.graphCorrect; ++i)
    {
        const std::wstring name = std::format(L"item-{:02}.txt", i);
        result.graphCorrect     = graph.ItemId(std::format(L"/dst/Foo/{}", name)) == sourceIds[i] && ! graph.Exists(std::format(L"/src/Foo/{}", name), false) &&
                                  ! graph.HasItemId(oldDestinationIds[i]);
    }
    return result;
}

void RunDebugOverwriteMutationValidationPerfSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"overwrite validation perf test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DebugOverwriteValidationPerfResult baseline  = RunDebugOverwriteValidationPerfScenario(*fs, true);
    const DebugOverwriteValidationPerfResult candidate = RunDebugOverwriteValidationPerfScenario(*fs, false);
    constexpr uint64_t kChildCount                     = 16u;
    constexpr uint64_t kBaselineMetadataGets           = 3u + (kChildCount * 5u);
    constexpr uint64_t kCandidateMetadataGets          = 3u + (kChildCount * 6u);

    DebugCheck(baseline.graphCorrect && candidate.graphCorrect,
               L"overwrite validation perf baseline/candidate should preserve exact overwrite results and cleanup debt",
               passed,
               failed);
    DebugCheck(baseline.metrics.metadataGetCount == kBaselineMetadataGets && baseline.graphGetCount == kBaselineMetadataGets + 1u &&
                   baseline.metrics.overwriteValidationCount == 0u && baseline.graphPatchCount == kChildCount * 2u && baseline.graphDeleteCount == kChildCount,
               L"overwrite validation perf baseline should retain the prior five metadata GETs per overwrite child",
               passed,
               failed);
    DebugCheck(candidate.metrics.metadataGetCount == kCandidateMetadataGets && candidate.graphGetCount == kCandidateMetadataGets + 1u &&
                   candidate.metrics.overwriteValidationCount == kChildCount && candidate.metrics.overwriteValidationConflictCount == 0u &&
                   candidate.graphPatchCount == kChildCount * 2u && candidate.graphDeleteCount == kChildCount,
               L"overwrite validation perf candidate should add exactly one validation GET per overwrite child and no extra mutation requests",
               passed,
               failed);
    // The exact +1 GET per child assertion above is the stable overhead budget. Keep elapsed time as
    // advisory archived evidence rather than a scheduler-sensitive contract-test threshold.
    DebugCheck(baseline.metrics.metadataGetUs > 0u && candidate.metrics.metadataGetUs > 0u,
               L"overwrite validation performance scenarios should publish nonzero timing evidence",
               passed,
               failed);

    if (Debug::Perf::IsCaptureEnabled())
    {
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.OverwriteValidation.Baseline",
                          L"16-child overwrite merge; pre-validation request shape; fixed 3-ms GET latency",
                          baseline.metrics.metadataGetUs,
                          baseline.metrics.metadataGetCount,
                          baseline.graphGetCount,
                          baseline.hr);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.OverwriteValidation.Candidate",
                          L"16-child overwrite merge; mutation-time identity validation; fixed 3-ms GET latency",
                          candidate.metrics.metadataGetUs,
                          candidate.metrics.metadataGetCount,
                          candidate.graphGetCount,
                          candidate.hr);
        Debug::Perf::Emit(L"FileOps.MicrosoftDrive.OverwriteValidation.Overhead",
                          L"candidate adds exactly one conditional-mutation validation GET per overwritten child",
                          candidate.metrics.metadataGetUs - (std::min)(baseline.metrics.metadataGetUs, candidate.metrics.metadataGetUs),
                          baseline.metrics.metadataGetCount,
                          candidate.metrics.metadataGetCount,
                          candidate.hr);
    }
}

void RunDebugMergeDestinationHintOverwriteSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"merge destination-hint overwrite test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFolder(L"/dst/Foo");
    graph.AddFile(L"/src/Foo/conflict.txt");
    graph.AddFile(L"/dst/Foo/conflict.txt");
    const std::wstring sourceId         = graph.ItemId(L"/src/Foo/conflict.txt");
    const std::wstring oldDestinationId = graph.ItemId(L"/dst/Foo/conflict.txt");

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    MoveMetadataMetrics metrics{};
    const HRESULT hr = MoveOrRenameItem(*fs,
                                        context,
                                        context,
                                        L"/src/Foo",
                                        L"/dst/Foo",
                                        static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE),
                                        MoveIssueReporter{},
                                        true,
                                        CancelProbe{},
                                        nullptr,
                                        &metrics);

    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY), L"merge destination-hint overwrite should retain only source-folder cleanup debt", passed, failed);
    DebugCheck(graph.ItemId(L"/dst/Foo/conflict.txt") == sourceId && ! graph.HasItemId(oldDestinationId) && ! graph.Exists(L"/src/Foo/conflict.txt", false),
               L"merge destination-hint overwrite should replace the old destination identity and clean its backup",
               passed,
               failed);
    DebugCheck(metrics.metadataGetCount == 9u && metrics.mergeChildCount == 1u && metrics.overwriteValidationCount == 1u &&
                   metrics.overwriteValidationConflictCount == 0u && graph.CountRequests(L"GET") == 10u && graph.CountRequests(L"PATCH") == 2u &&
                   graph.CountRequests(L"DELETE") == 1u,
               L"merge destination-hint overwrite should add one mutation-time validation GET and preserve backup/move/cleanup mutations",
               passed,
               failed);
}

struct MovedAwayOverwriteDebugContext
{
    DebugGraphDrive* graph = nullptr;
    std::wstring movedItemId;
    std::wstring movedItemEtag;
    std::string movedItemContent;
    bool injected = false;
};

[[nodiscard]] HRESULT MovedAwayOverwriteDebugHook(void* cookie,
                                                  std::wstring_view method,
                                                  std::wstring_view url,
                                                  std::span<const HttpHeader> headers,
                                                  std::string_view bodyUtf8,
                                                  bool allowRetry,
                                                  HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<MovedAwayOverwriteDebugContext*>(cookie);
    if (! context || ! context->graph)
    {
        return E_POINTER;
    }

    const HRESULT hr = DebugGraphHook(context->graph, method, url, headers, bodyUtf8, allowRetry, responseOut);
    if (SUCCEEDED(hr) && ! context->injected && OrdinalString::EqualsNoCase(method, L"GET") && responseOut.statusCode == 200u &&
        OrdinalString::EqualsNoCase(ExtractRootPathFromDebugUrl(url), L"/dst/Foo/conflict.txt"))
    {
        context->movedItemId = context->graph->ItemId(L"/dst/Foo/conflict.txt");
        context->injected =
            context->graph->MoveAndRewriteExternally(L"/dst/Foo/conflict.txt", L"/elsewhere", L"important.txt", "important-content-after-external-move");
        if (context->injected)
        {
            context->movedItemEtag    = context->graph->ItemEtag(L"/elsewhere/important.txt");
            context->movedItemContent = context->graph->ItemContent(L"/elsewhere/important.txt");
        }
    }
    return hr;
}

void RunDebugMovedAwayOverwriteFailsClosedSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"moved-away overwrite test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFolder(L"/dst/Foo");
    graph.AddFolder(L"/elsewhere");
    graph.AddFile(L"/src/Foo/conflict.txt");
    graph.AddFile(L"/dst/Foo/conflict.txt");
    const std::wstring sourceId = graph.ItemId(L"/src/Foo/conflict.txt");
    MovedAwayOverwriteDebugContext injection{.graph = &graph};

    DebugHttpRequestHookScope hook(MovedAwayOverwriteDebugHook, &injection);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    MoveMetadataMetrics metrics{};
    const HRESULT hr = MoveOrRenameItem(*fs,
                                        context,
                                        context,
                                        L"/src/Foo",
                                        L"/dst/Foo",
                                        static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE),
                                        MoveIssueReporter{},
                                        true,
                                        CancelProbe{},
                                        nullptr,
                                        &metrics);

    DebugCheck(injection.injected && hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY),
               L"moved-away overwrite test should inject the external mutation and report a partial folder move",
               passed,
               failed);
    DebugCheck(graph.ItemId(L"/elsewhere/important.txt") == injection.movedItemId && graph.ItemEtag(L"/elsewhere/important.txt") == injection.movedItemEtag &&
                   graph.ItemContent(L"/elsewhere/important.txt") == injection.movedItemContent && graph.ItemId(L"/src/Foo/conflict.txt") == sourceId &&
                   ! graph.Exists(L"/dst/Foo/conflict.txt", false),
               L"mutation-time overwrite validation should leave the externally moved identity, revision, content, and MOVE source untouched",
               passed,
               failed);
    DebugCheck(metrics.metadataGetCount == 8u && metrics.overwriteValidationCount == 1u && metrics.overwriteValidationConflictCount == 1u &&
                   graph.CountRequests(L"GET") == 9u && graph.CountRequests(L"PATCH") == 0u && graph.CountRequests(L"DELETE") == 0u,
               L"moved-away overwrite should pay one mutation-time validation GET and issue no stale backup, source move, or cleanup mutation",
               passed,
               failed);
}

enum class SamePathOverwriteMutationKind
{
    ReplaceItem,
    RewriteAfterValidation,
};

struct SamePathOverwriteDebugContext
{
    DebugGraphDrive* graph             = nullptr;
    SamePathOverwriteMutationKind kind = SamePathOverwriteMutationKind::ReplaceItem;
    unsigned int destinationGetCount   = 0u;
    std::wstring injectedItemId;
    std::wstring injectedItemEtag;
    std::string injectedItemContent;
    bool injected = false;
};

[[nodiscard]] HRESULT SamePathOverwriteDebugHook(void* cookie,
                                                 std::wstring_view method,
                                                 std::wstring_view url,
                                                 std::span<const HttpHeader> headers,
                                                 std::string_view bodyUtf8,
                                                 bool allowRetry,
                                                 HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<SamePathOverwriteDebugContext*>(cookie);
    if (! context || ! context->graph)
    {
        return E_POINTER;
    }

    const HRESULT hr = DebugGraphHook(context->graph, method, url, headers, bodyUtf8, allowRetry, responseOut);
    if (SUCCEEDED(hr) && ! context->injected && OrdinalString::EqualsNoCase(method, L"GET") && responseOut.statusCode == 200u &&
        OrdinalString::EqualsNoCase(ExtractRootPathFromDebugUrl(url), L"/dst/Foo/conflict.txt"))
    {
        ++context->destinationGetCount;
        const unsigned int injectionGet = context->kind == SamePathOverwriteMutationKind::ReplaceItem ? 1u : 2u;
        if (context->destinationGetCount == injectionGet)
        {
            if (context->kind == SamePathOverwriteMutationKind::ReplaceItem)
            {
                context->injected = context->graph->ReplaceFileExternally(L"/dst/Foo/conflict.txt", "replacement-content", context->injectedItemId);
            }
            else
            {
                context->injected       = context->graph->RewriteFileExternally(L"/dst/Foo/conflict.txt", "rewritten-after-validation");
                context->injectedItemId = context->graph->ItemId(L"/dst/Foo/conflict.txt");
            }
            if (context->injected)
            {
                context->injectedItemEtag    = context->graph->ItemEtag(L"/dst/Foo/conflict.txt");
                context->injectedItemContent = context->graph->ItemContent(L"/dst/Foo/conflict.txt");
            }
        }
    }
    return hr;
}

void RunDebugSamePathOverwriteRacesFailClosedSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    for (const SamePathOverwriteMutationKind kind : {SamePathOverwriteMutationKind::ReplaceItem, SamePathOverwriteMutationKind::RewriteAfterValidation})
    {
        wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
        if (! DebugCheck(static_cast<bool>(fs), L"same-path overwrite race test should allocate Microsoft Drive instance", passed, failed))
        {
            return;
        }

        const DriveContext context = MakeDebugDriveContext();
        DebugGraphDrive graph;
        graph.AddFolder(L"/src/Foo");
        graph.AddFolder(L"/dst/Foo");
        graph.AddFile(L"/src/Foo/conflict.txt");
        graph.AddFile(L"/dst/Foo/conflict.txt");
        const std::wstring sourceId = graph.ItemId(L"/src/Foo/conflict.txt");
        SamePathOverwriteDebugContext injection{.graph = &graph, .kind = kind};

        DebugHttpRequestHookScope hook(SamePathOverwriteDebugHook, &injection);
        DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
        DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
        MoveMetadataMetrics metrics{};
        const HRESULT hr = MoveOrRenameItem(*fs,
                                            context,
                                            context,
                                            L"/src/Foo",
                                            L"/dst/Foo",
                                            static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE),
                                            MoveIssueReporter{},
                                            true,
                                            CancelProbe{},
                                            nullptr,
                                            &metrics);

        const unsigned int expectedPatchCount = kind == SamePathOverwriteMutationKind::ReplaceItem ? 0u : 1u;
        DebugCheck(injection.injected && hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY),
                   L"same-path overwrite race should inject the requested replacement/revision change and report a partial move",
                   passed,
                   failed);
        DebugCheck(graph.ItemId(L"/dst/Foo/conflict.txt") == injection.injectedItemId &&
                       graph.ItemEtag(L"/dst/Foo/conflict.txt") == injection.injectedItemEtag &&
                       graph.ItemContent(L"/dst/Foo/conflict.txt") == injection.injectedItemContent && graph.ItemId(L"/src/Foo/conflict.txt") == sourceId,
                   L"same-path overwrite race should preserve the replacement/current revision and MOVE source",
                   passed,
                   failed);
        DebugCheck(metrics.metadataGetCount == 8u && metrics.overwriteValidationCount == 1u && metrics.overwriteValidationConflictCount == 1u &&
                       graph.CountRequests(L"GET") == 9u && graph.CountRequests(L"PATCH") == expectedPatchCount && graph.CountRequests(L"DELETE") == 0u,
                   L"same-path overwrite race should stop before source publication and destructive cleanup",
                   passed,
                   failed);
    }
}

class DebugOverwriteIssueCallback final : public IFileSystemCallback
{
public:
    HRESULT STDMETHODCALLTYPE FileSystemProgress([[maybe_unused]] FileSystemOperation operationType,
                                                 [[maybe_unused]] unsigned long totalItems,
                                                 [[maybe_unused]] unsigned long completedItems,
                                                 [[maybe_unused]] uint64_t totalBytes,
                                                 [[maybe_unused]] uint64_t completedBytes,
                                                 [[maybe_unused]] const wchar_t* currentSourcePath,
                                                 [[maybe_unused]] const wchar_t* currentDestinationPath,
                                                 [[maybe_unused]] uint64_t currentItemTotalBytes,
                                                 [[maybe_unused]] uint64_t currentItemCompletedBytes,
                                                 [[maybe_unused]] FileSystemOptions* options,
                                                 [[maybe_unused]] uint64_t progressStreamId,
                                                 [[maybe_unused]] void* cookie) noexcept override
    {
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemItemCompleted([[maybe_unused]] FileSystemOperation operationType,
                                                      [[maybe_unused]] unsigned long itemIndex,
                                                      [[maybe_unused]] const wchar_t* sourcePath,
                                                      [[maybe_unused]] const wchar_t* destinationPath,
                                                      HRESULT status,
                                                      const FileSystemItemMutationResult* mutationResult,
                                                      [[maybe_unused]] FileSystemOptions* options,
                                                      [[maybe_unused]] void* cookie) noexcept override
    {
        ++completionCount;
        lastCompletionStatus = status;
        lastMutation         = mutationResult ? std::optional{*mutationResult} : std::nullopt;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemShouldCancel(BOOL* cancelOut, [[maybe_unused]] void* cookie) noexcept override
    {
        if (! cancelOut)
        {
            return E_POINTER;
        }
        *cancelOut = FALSE;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemIssue([[maybe_unused]] FileSystemOperation operationType,
                                              [[maybe_unused]] const wchar_t* sourcePath,
                                              [[maybe_unused]] const wchar_t* destinationPath,
                                              [[maybe_unused]] HRESULT status,
                                              FileSystemIssueAction* actionOut,
                                              IFileSystemBoundObject** expectedDestination,
                                              [[maybe_unused]] FileSystemOptions* options,
                                              [[maybe_unused]] void* cookie) noexcept override
    {
        if (! actionOut || ! expectedDestination)
        {
            return E_POINTER;
        }
        *expectedDestination = nullptr;
        ++issueCount;
        *actionOut = FileSystemIssueAction::Overwrite;
        return S_OK;
    }

    unsigned int issueCount      = 0u;
    unsigned int completionCount = 0u;
    HRESULT lastCompletionStatus = E_UNEXPECTED;
    std::optional<FileSystemItemMutationResult> lastMutation;
};

enum class PublicOverwriteMutationKind
{
    MoveAway,
    ReplaceItem,
};

struct PublicOverwriteDebugContext
{
    DebugGraphDrive* graph = nullptr;
    std::wstring destinationPath;
    PublicOverwriteMutationKind kind = PublicOverwriteMutationKind::MoveAway;
    std::wstring movedParentPath     = L"/elsewhere";
    std::wstring movedName           = L"important.txt";
    std::wstring injectedPath;
    std::wstring injectedItemId;
    std::wstring injectedItemEtag;
    std::string injectedItemContent;
    bool injected = false;
};

void InjectPublicOverwriteMutation(PublicOverwriteDebugContext& context) noexcept
{
    if (context.kind == PublicOverwriteMutationKind::MoveAway)
    {
        context.injectedPath   = JoinMicrosoftDrivePath(context.movedParentPath, context.movedName);
        context.injectedItemId = context.graph->ItemId(context.destinationPath);
        context.injected =
            context.graph->MoveAndRewriteExternally(context.destinationPath, context.movedParentPath, context.movedName, "public-entrypoint-moved-content");
    }
    else
    {
        context.injectedPath = context.destinationPath;
        context.injected     = context.graph->ReplaceFileExternally(context.destinationPath, "public-entrypoint-replacement-content", context.injectedItemId);
    }
    if (context.injected)
    {
        context.injectedItemEtag    = context.graph->ItemEtag(context.injectedPath);
        context.injectedItemContent = context.graph->ItemContent(context.injectedPath);
    }
}

[[nodiscard]] HRESULT PublicOverwriteDebugHook(void* cookie,
                                               std::wstring_view method,
                                               std::wstring_view url,
                                               std::span<const HttpHeader> headers,
                                               std::string_view bodyUtf8,
                                               bool allowRetry,
                                               HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<PublicOverwriteDebugContext*>(cookie);
    if (! context || ! context->graph)
    {
        return E_POINTER;
    }

    const HRESULT hr = DebugGraphHook(context->graph, method, url, headers, bodyUtf8, allowRetry, responseOut);
    if (SUCCEEDED(hr) && ! context->injected && OrdinalString::EqualsNoCase(method, L"GET") && responseOut.statusCode == 200u &&
        OrdinalString::EqualsNoCase(ExtractRootPathFromDebugUrl(url), context->destinationPath))
    {
        InjectPublicOverwriteMutation(*context);
    }
    return hr;
}

void RunDebugPublicOverwriteEntryPointMatrixSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    constexpr std::wstring_view kPluginRoot = L"/@conn:microsoft-drive-selftest";
    for (const bool useMoveItems : {false, true})
    {
        for (const bool promptGrantedOverwrite : {false, true})
        {
            wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
            if (! DebugCheck(static_cast<bool>(fs), L"public overwrite matrix should allocate Microsoft Drive instance", passed, failed))
            {
                return;
            }

            DebugGraphDrive graph;
            graph.AddFolder(L"/src");
            graph.AddFolder(L"/dst");
            graph.AddFolder(L"/elsewhere");

            std::wstring sourceDrivePath;
            std::wstring destinationDrivePath;
            std::wstring sourcePluginPath;
            std::wstring destinationPluginPath;
            std::wstring destinationFolderPluginPath = std::format(L"{}/dst", kPluginRoot);
            if (promptGrantedOverwrite)
            {
                sourceDrivePath      = L"/src/Folder";
                destinationDrivePath = L"/dst/Folder/conflict.txt";
                graph.AddFolder(sourceDrivePath);
                graph.AddFolder(L"/dst/Folder");
                graph.AddFile(L"/src/Folder/conflict.txt");
                graph.AddFile(destinationDrivePath);
                sourcePluginPath      = std::format(L"{}{}", kPluginRoot, sourceDrivePath);
                destinationPluginPath = std::format(L"{}/dst/Folder", kPluginRoot);
            }
            else
            {
                sourceDrivePath      = L"/src/item.txt";
                destinationDrivePath = L"/dst/item.txt";
                graph.AddFile(sourceDrivePath);
                graph.AddFile(destinationDrivePath);
                sourcePluginPath      = std::format(L"{}{}", kPluginRoot, sourceDrivePath);
                destinationPluginPath = std::format(L"{}{}", kPluginRoot, destinationDrivePath);
            }
            const std::wstring sourceId = promptGrantedOverwrite ? graph.ItemId(L"/src/Folder/conflict.txt") : graph.ItemId(sourceDrivePath);

            const PublicOverwriteMutationKind mutationKind = useMoveItems ? PublicOverwriteMutationKind::ReplaceItem : PublicOverwriteMutationKind::MoveAway;
            PublicOverwriteDebugContext injection{.graph = &graph, .destinationPath = destinationDrivePath, .kind = mutationKind};
            DebugOverwriteIssueCallback callback;
            DebugHttpRequestHookScope hook(PublicOverwriteDebugHook, &injection);
            DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
            DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
            DebugFlagScope syntheticContext(g_debugMicrosoftDriveUseSyntheticContextForSelfTest, true);

            const FileSystemFlags flags =
                promptGrantedOverwrite ? FILESYSTEM_FLAG_RECURSIVE : static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE);
            HRESULT hr = E_UNEXPECTED;
            if (useMoveItems)
            {
                const wchar_t* sources[] = {sourcePluginPath.c_str()};
                hr                       = fs->MoveItems(sources, 1u, destinationFolderPluginPath.c_str(), flags, nullptr, &callback, nullptr);
            }
            else
            {
                hr = fs->MoveItem(sourcePluginPath.c_str(), destinationPluginPath.c_str(), flags, nullptr, &callback, nullptr);
            }

            // A direct callback may request Overwrite, but Graph path mutation cannot consume the
            // exact expected-destination authority required by that destructive grant. The public
            // entry points must therefore fail closed before either source or destination changes.
            const HRESULT expectedHr = promptGrantedOverwrite ? HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) : HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
            const std::wstring preservedSourcePath = promptGrantedOverwrite ? L"/src/Folder/conflict.txt" : sourceDrivePath;
            const std::wstring resultContract =
                std::format(L"public {} overwrite matrix should inject the race and report the fail-closed item result once "
                            L"(promptGranted={}, injected={}, hr=0x{:08X}, expected=0x{:08X}, completions={}, completion=0x{:08X})",
                            useMoveItems ? L"MoveItems" : L"MoveItem",
                            promptGrantedOverwrite,
                            injection.injected,
                            static_cast<unsigned int>(hr),
                            static_cast<unsigned int>(expectedHr),
                            callback.completionCount,
                            static_cast<unsigned int>(callback.lastCompletionStatus));
            DebugCheck(injection.injected && hr == expectedHr && callback.completionCount == 1u && callback.lastCompletionStatus == expectedHr,
                       resultContract.c_str(),
                       passed,
                       failed);
            DebugCheck(callback.issueCount == (promptGrantedOverwrite ? 1u : 0u),
                       L"public overwrite matrix should consume exactly one prompt grant only for the callback-driven cases",
                       passed,
                       failed);
            DebugCheck(graph.ItemId(injection.injectedPath) == injection.injectedItemId &&
                           graph.ItemEtag(injection.injectedPath) == injection.injectedItemEtag &&
                           graph.ItemContent(injection.injectedPath) == injection.injectedItemContent && graph.ItemId(preservedSourcePath) == sourceId &&
                           graph.CountRequests(L"PATCH") == 0u && graph.CountRequests(L"DELETE") == 0u,
                       L"public MoveItem/MoveItems overwrite matrix should preserve concurrent destination and source identities without mutations",
                       passed,
                       failed);
        }
    }
}

struct ParallelPublicOverwriteDebugContext
{
    ParallelPublicOverwriteDebugContext()                                                      = default;
    ParallelPublicOverwriteDebugContext(const ParallelPublicOverwriteDebugContext&)            = delete;
    ParallelPublicOverwriteDebugContext& operator=(const ParallelPublicOverwriteDebugContext&) = delete;
    ParallelPublicOverwriteDebugContext(ParallelPublicOverwriteDebugContext&&)                 = delete;
    ParallelPublicOverwriteDebugContext& operator=(ParallelPublicOverwriteDebugContext&&)      = delete;

    DebugGraphDrive* graph = nullptr;
    std::array<PublicOverwriteDebugContext, 2> scenarios{};
    std::mutex mutex;
};

[[nodiscard]] HRESULT ParallelPublicOverwriteDebugHook(void* cookie,
                                                       std::wstring_view method,
                                                       std::wstring_view url,
                                                       std::span<const HttpHeader> headers,
                                                       std::string_view bodyUtf8,
                                                       bool allowRetry,
                                                       HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<ParallelPublicOverwriteDebugContext*>(cookie);
    if (! context || ! context->graph)
    {
        return E_POINTER;
    }

    std::lock_guard lock(context->mutex);
    const HRESULT hr = DebugGraphHook(context->graph, method, url, headers, bodyUtf8, allowRetry, responseOut);
    if (SUCCEEDED(hr) && OrdinalString::EqualsNoCase(method, L"GET") && responseOut.statusCode == 200u)
    {
        const std::wstring path = ExtractRootPathFromDebugUrl(url);
        for (PublicOverwriteDebugContext& scenario : context->scenarios)
        {
            if (! scenario.injected && OrdinalString::EqualsNoCase(path, scenario.destinationPath))
            {
                InjectPublicOverwriteMutation(scenario);
            }
        }
    }
    return hr;
}

void RunDebugParallelPublicOverwriteEntryPointsFailClosedSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> moveItemFs  = MakeDebugFileSystem();
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> moveItemsFs = MakeDebugFileSystem();
    if (! DebugCheck(moveItemFs && moveItemsFs, L"parallel public overwrite test should allocate both Microsoft Drive instances", passed, failed))
    {
        return;
    }

    DebugGraphDrive graph;
    graph.AddFolder(L"/src");
    graph.AddFolder(L"/dst");
    graph.AddFolder(L"/quarantine-a");
    graph.AddFile(L"/src/a.txt");
    graph.AddFile(L"/dst/a.txt");
    graph.AddFile(L"/src/b.txt");
    graph.AddFile(L"/dst/b.txt");
    const std::wstring sourceAId = graph.ItemId(L"/src/a.txt");
    const std::wstring sourceBId = graph.ItemId(L"/src/b.txt");

    ParallelPublicOverwriteDebugContext context{};
    context.graph        = &graph;
    context.scenarios[0] = PublicOverwriteDebugContext{.graph           = &graph,
                                                       .destinationPath = L"/dst/a.txt",
                                                       .kind            = PublicOverwriteMutationKind::MoveAway,
                                                       .movedParentPath = L"/quarantine-a",
                                                       .movedName       = L"held-a.txt"};
    context.scenarios[1] = PublicOverwriteDebugContext{.graph = &graph, .destinationPath = L"/dst/b.txt", .kind = PublicOverwriteMutationKind::ReplaceItem};

    DebugOverwriteIssueCallback moveItemCallback;
    DebugOverwriteIssueCallback moveItemsCallback;
    DebugHttpRequestHookScope hook(ParallelPublicOverwriteDebugHook, &context);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    DebugFlagScope syntheticContext(g_debugMicrosoftDriveUseSyntheticContextForSelfTest, true);

    HRESULT moveItemHr  = E_UNEXPECTED;
    HRESULT moveItemsHr = E_UNEXPECTED;
    try
    {
        std::jthread moveItemThread([&]() noexcept
        {
            moveItemHr = moveItemFs->MoveItem(L"/@conn:microsoft-drive-selftest/src/a.txt",
                                              L"/@conn:microsoft-drive-selftest/dst/a.txt",
                                              static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE),
                                              nullptr,
                                              &moveItemCallback,
                                              nullptr);
        });
        std::jthread moveItemsThread([&]() noexcept
        {
            const wchar_t* sources[] = {L"/@conn:microsoft-drive-selftest/src/b.txt"};
            moveItemsHr              = moveItemsFs->MoveItems(sources,
                                                              1u,
                                                              L"/@conn:microsoft-drive-selftest/dst",
                                                              static_cast<FileSystemFlags>(FILESYSTEM_FLAG_RECURSIVE | FILESYSTEM_FLAG_ALLOW_OVERWRITE),
                                                              nullptr,
                                                              &moveItemsCallback,
                                                              nullptr);
        });
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::system_error&)
    {
        // Test-thread creation is the only throwing boundary here; record a deterministic harness failure.
        DebugCheck(false, L"parallel public overwrite test should create both bounded jthreads", passed, failed);
        return;
    }

    const HRESULT conflictHr = HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS);
    DebugCheck(moveItemHr == conflictHr && moveItemsHr == conflictHr && context.scenarios[0].injected && context.scenarios[1].injected,
               L"parallel MoveItem/MoveItems overwrite calls should both observe their injected mutation and fail closed",
               passed,
               failed);
    DebugCheck(graph.ItemId(L"/src/a.txt") == sourceAId && graph.ItemId(L"/src/b.txt") == sourceBId &&
                   graph.ItemId(context.scenarios[0].injectedPath) == context.scenarios[0].injectedItemId &&
                   graph.ItemId(context.scenarios[1].injectedPath) == context.scenarios[1].injectedItemId && graph.CountRequests(L"PATCH") == 0u &&
                   graph.CountRequests(L"DELETE") == 0u,
               L"parallel MoveItem/MoveItems overwrite calls should preserve both sources and concurrent destination identities",
               passed,
               failed);
    DebugCheck(moveItemCallback.completionCount == 1u && moveItemsCallback.completionCount == 1u && moveItemCallback.issueCount == 0u &&
                   moveItemsCallback.issueCount == 0u,
               L"parallel MoveItem/MoveItems overwrite calls should report one result each without prompt leakage",
               passed,
               failed);
}

void RunDebugMergeDestinationHintRetryToMissingSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"merge destination-hint Retry test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFolder(L"/dst/Foo");
    graph.AddFile(L"/src/Foo/retry.txt");
    graph.AddFile(L"/dst/Foo/retry.txt");
    const std::wstring sourceId         = graph.ItemId(L"/src/Foo/retry.txt");
    const std::wstring oldDestinationId = graph.ItemId(L"/dst/Foo/retry.txt");
    unsigned int prompts                = 0u;
    MoveIssueReporter reporter          = [&](const wchar_t*, const wchar_t*, HRESULT, FileSystemIssueAction& action) noexcept -> HRESULT
    {
        ++prompts;
        const HRESULT deleteHr = DeleteItemById(*fs, context, oldDestinationId);
        if (FAILED(deleteHr))
        {
            return deleteHr;
        }
        action = FileSystemIssueAction::Retry;
        return S_OK;
    };

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    MoveMetadataMetrics metrics{};
    const HRESULT hr =
        MoveOrRenameItem(*fs, context, context, L"/src/Foo", L"/dst/Foo", FILESYSTEM_FLAG_RECURSIVE, reporter, true, CancelProbe{}, nullptr, &metrics);

    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY) && prompts == 1u,
               L"merge destination-hint Retry-to-missing should re-probe once and retain only source-folder cleanup debt",
               passed,
               failed);
    DebugCheck(graph.ItemId(L"/dst/Foo/retry.txt") == sourceId && ! graph.Exists(L"/src/Foo/retry.txt", false),
               L"merge destination-hint Retry-to-missing should replace the original hint before moving",
               passed,
               failed);
    DebugCheck(metrics.metadataGetCount == 8u && metrics.mergeChildCount == 1u && graph.CountRequests(L"GET") == 9u && graph.CountRequests(L"PATCH") == 1u &&
                   graph.CountRequests(L"DELETE") == 1u,
               L"merge destination-hint Retry-to-missing should pay one explicit re-probe but no nested duplicate destination GET",
               passed,
               failed);
}

void RunDebugNestedMergeDestinationHintSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"nested merge destination-hint test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo/Sub");
    graph.AddFolder(L"/dst/Foo/Sub");
    graph.AddFile(L"/src/Foo/Sub/leaf.txt");
    const std::wstring sourceId = graph.ItemId(L"/src/Foo/Sub/leaf.txt");

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    MoveMetadataMetrics metrics{};
    const HRESULT hr = MoveOrRenameItem(
        *fs, context, context, L"/src/Foo", L"/dst/Foo", FILESYSTEM_FLAG_RECURSIVE, MoveIssueReporter{}, true, CancelProbe{}, nullptr, &metrics);

    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY), L"nested merge destination-hint move should retain source-folder cleanup debt", passed, failed);
    DebugCheck(graph.ItemId(L"/dst/Foo/Sub/leaf.txt") == sourceId && ! graph.Exists(L"/src/Foo/Sub/leaf.txt", false) && graph.Exists(L"/src/Foo/Sub", true),
               L"nested merge destination-hint move should preserve recursive identity and source-folder safety",
               passed,
               failed);
    DebugCheck(metrics.metadataGetCount == 8u && metrics.mergeChildCount == 2u && graph.CountRequests(L"GET") == 10u && graph.CountRequests(L"PATCH") == 1u,
               L"nested merge destination-hint move should avoid the leaf duplicate GET while retaining both directory listings",
               passed,
               failed);
}

struct MergeLateDestinationDebugContext
{
    DebugGraphDrive* graph = nullptr;
    std::wstring injectedDestinationId;
    bool injected = false;
};

[[nodiscard]] HRESULT MergeLateDestinationDebugHook(void* cookie,
                                                    std::wstring_view method,
                                                    std::wstring_view url,
                                                    std::span<const HttpHeader> headers,
                                                    std::string_view bodyUtf8,
                                                    bool allowRetry,
                                                    HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<MergeLateDestinationDebugContext*>(cookie);
    if (! context || ! context->graph)
    {
        return E_POINTER;
    }

    const HRESULT hr = DebugGraphHook(context->graph, method, url, headers, bodyUtf8, allowRetry, responseOut);
    if (SUCCEEDED(hr) && ! context->injected && OrdinalString::EqualsNoCase(method, L"GET") && responseOut.statusCode == 404u &&
        OrdinalString::EqualsNoCase(ExtractRootPathFromDebugUrl(url), L"/dst/Foo/late.txt"))
    {
        if (DebugDriveItem* injected = context->graph->AddFile(L"/dst/Foo/late.txt"))
        {
            context->injectedDestinationId = injected->id;
            context->injected              = true;
        }
    }
    return hr;
}

void RunDebugMergeLateDestinationFailsClosedSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"merge late-destination test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFolder(L"/dst/Foo");
    graph.AddFile(L"/src/Foo/late.txt");
    const std::wstring sourceId = graph.ItemId(L"/src/Foo/late.txt");
    MergeLateDestinationDebugContext injection{.graph = &graph};

    DebugHttpRequestHookScope hook(MergeLateDestinationDebugHook, &injection);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    MoveMetadataMetrics metrics{};
    const HRESULT hr = MoveOrRenameItem(
        *fs, context, context, L"/src/Foo", L"/dst/Foo", FILESYSTEM_FLAG_RECURSIVE, MoveIssueReporter{}, true, CancelProbe{}, nullptr, &metrics);

    DebugCheck(injection.injected && hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY),
               L"merge late-destination race should be injected and reported as a partial move",
               passed,
               failed);
    DebugCheck(graph.ItemId(L"/src/Foo/late.txt") == sourceId && graph.ItemId(L"/dst/Foo/late.txt") == injection.injectedDestinationId,
               L"merge late-destination race should preserve both the source and independently-created destination identities",
               passed,
               failed);
    DebugCheck(metrics.metadataGetCount == 7u && metrics.mergeChildCount == 1u && graph.CountRequests(L"GET") == 8u && graph.CountRequests(L"PATCH") == 1u &&
                   graph.CountRequests(L"DELETE") == 0u,
               L"merge late-destination race should fail closed at PATCH without a duplicate destination GET or destructive cleanup",
               passed,
               failed);
}

void RunDebugPatchRetryMergeSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }
    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFile(L"/src/Foo/child.txt");
    graph.AddFolder(L"/dst/Foo");
    graph.patchThrottleRemaining = 1;

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = MoveOrRenameItem(*fs, context, context, L"/src/Foo", L"/dst/Foo", FILESYSTEM_FLAG_RECURSIVE);
    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY), L"throttled child PATCH merge should retain the source folder as cleanup debt", passed, failed);
    DebugCheck(graph.CountRequests(L"PATCH") == 2u, L"throttled child PATCH should be attempted twice", passed, failed);
    DebugCheck(graph.AllRequestsAllowedRetry(L"PATCH"), L"PATCH Graph mutations should enable retry handling", passed, failed);
    DebugCheck(graph.Exists(L"/dst/Foo/child.txt", false), L"retried child move should land in destination", passed, failed);
    DebugCheck(! graph.Exists(L"/src/Foo/child.txt", false), L"retried child move should leave no source child behind", passed, failed);
    DebugCheck(graph.Exists(L"/src/Foo", true), L"merged source folder should remain because Graph cannot delete it atomically only-if-empty", passed, failed);
    DebugCheck(graph.CountRequests(L"DELETE") == 0u, L"directory merge should never issue recursive source-folder DELETE", passed, failed);
}

void RunDebugProbedRenameSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fileSystem = MakeDebugFileSystem();
    wil::com_ptr<IFileSystemProbedRename> capability;
    if (! DebugCheck(fileSystem && fileSystem.try_query_to(capability.put()) && capability,
                     L"Personal Graph fixture should expose the probed Rename interface",
                     passed,
                     failed))
        return;

    DebugGraphDrive graph;
    graph.AddFolder(L"/inventory");
    graph.AddFile(L"/inventory/source.txt");
    graph.AddFile(L"/inventory/occupied.txt");
    const auto sourceId   = graph.ItemId(L"/inventory/source.txt");
    const auto occupantId = graph.ItemId(L"/inventory/occupied.txt");

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    DebugFlagScope syntheticContext(g_debugMicrosoftDriveUseSyntheticContextForSelfTest, true);
    constexpr wchar_t sourcePath[] = L"/@conn:microsoft-drive-selftest/inventory/source.txt";
    wil::com_ptr<IFileSystemProbedRenameSource> source;
    if (! DebugCheck(capability->CaptureProbedRenameSource(sourcePath, nullptr, source.put()) == S_OK && source,
                     L"Graph must capture the selected ID, parent and revision",
                     passed,
                     failed))
        return;

    const auto started = std::chrono::steady_clock::now();
    FileSystemCorroboratedRenameResult receipt{};
    const HRESULT collision = source->RenameToFreeSibling(L"occupied.txt", nullptr, &receipt);
    DebugCheck(collision == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS) && receipt.mutationAttempted == FALSE && receipt.mutation.outcomeKnown == TRUE &&
                   receipt.mutation.originalStillPresent == TRUE && receipt.mutation.mutationCommitted == FALSE && graph.CountRequests(L"PATCH") == 0u &&
                   graph.ItemId(L"/inventory/occupied.txt") == occupantId,
               L"Known Graph sibling collision must retain the selection and occupant without PATCH",
               passed,
               failed);

    if (! DebugCheck(graph.RewriteFileExternally(L"/inventory/source.txt", "revised selection"),
                     L"Graph fixture must mutate only the revision at the existing address",
                     passed,
                     failed))
        return;
    receipt             = {};
    const HRESULT stale = source->RenameToFreeSibling(L"stale.txt", nullptr, &receipt);
    DebugCheck(stale == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH) && receipt.mutationAttempted == FALSE && graph.CountRequests(L"PATCH") == 0u &&
                   graph.ItemId(L"/inventory/source.txt") == sourceId,
               L"A captured Graph revision must refuse the changed file before PATCH",
               passed,
               failed);

    source.reset();
    if (! DebugCheck(capability->CaptureProbedRenameSource(sourcePath, nullptr, source.put()) == S_OK && source,
                     L"Graph must capture a newly selected revision",
                     passed,
                     failed))
        return;

    receipt               = {};
    const HRESULT renamed = source->RenameToFreeSibling(L"Source.txt", nullptr, &receipt);
    const auto patch      = std::ranges::find_if(graph.requests, [](const DebugDriveRequest& request) noexcept { return request.method == L"PATCH"; });
    DebugCheck(renamed == S_OK && receipt.mutationAttempted == TRUE && receipt.mutation.outcomeKnown == TRUE && receipt.mutation.mutationCommitted == TRUE &&
                   receipt.mutation.originalStillPresent == FALSE && graph.CountRequests(L"PATCH") == 1u && graph.CountRequests(L"DELETE") == 0u &&
                   patch != graph.requests.end() && patch->hasIfMatch && ! graph.AllRequestsAllowedRetry(L"PATCH") &&
                   graph.ItemId(L"/inventory/Source.txt") == sourceId && graph.HasExactLeafName(L"/inventory/Source.txt", L"Source.txt"),
               L"Case-only Graph Rename must submit one guarded PATCH and report exact same-parent publication",
               passed,
               failed);
    Debug::Perf::Emit(L"FileOps.SelfTest.GraphProbedRenameUs",
                      L"collision,stale revision,case-only",
                      Debug::Perf::ElapsedUs(started),
                      graph.CountRequests(L"GET"),
                      graph.CountRequests(L"PATCH"),
                      renamed);
}

void RunDebugPublicRenameReceiptsSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"public Rename receipt fixture should allocate Microsoft Drive instance", passed, failed))
        return;

    DebugGraphDrive graph;
    graph.AddFile(L"/source.txt");
    graph.AddFile(L"/occupied.txt");
    graph.AddFolder(L"/elsewhere");
    const std::wstring sourceId   = graph.ItemId(L"/source.txt");
    const std::wstring occupiedId = graph.ItemId(L"/occupied.txt");

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    DebugFlagScope syntheticContext(g_debugMicrosoftDriveUseSyntheticContextForSelfTest, true);
    DebugOverwriteIssueCallback callback;
    constexpr wchar_t sourcePath[]   = L"/@conn:microsoft-drive-selftest/source.txt";
    constexpr wchar_t occupiedPath[] = L"/@conn:microsoft-drive-selftest/occupied.txt";
    constexpr wchar_t occupiedLeaf[] = L"occupied.txt";
    const auto knownCollision        = [&]() noexcept
    {
        return callback.lastCompletionStatus == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS) && callback.lastMutation.has_value() &&
               callback.lastMutation.value().outcomeKnown == TRUE && callback.lastMutation.value().mutationCommitted == FALSE &&
               callback.lastMutation.value().originalStillPresent == TRUE;
    };
    const auto started   = std::chrono::steady_clock::now();
    const HRESULT single = fs->RenameItem(sourcePath, occupiedPath, FILESYSTEM_FLAG_ALLOW_OVERWRITE, nullptr, &callback, nullptr);
    DebugCheck(single == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS) && callback.completionCount == 1u && knownCollision(),
               L"An observed Graph Rename collision should produce a known refusal even with the overwrite flag",
               passed,
               failed);

    FileSystemArenaOwner arena;
    if (! DebugCheck(SUCCEEDED(arena.Initialize(512u)), L"Batch Rename should allocate the caller arena", passed, failed))
        return;
    auto* pair = static_cast<FileSystemRenamePair*>(AllocateFromFileSystemArena(arena.Get(), sizeof(FileSystemRenamePair), alignof(FileSystemRenamePair)));
    auto* arenaSource = static_cast<wchar_t*>(AllocateFromFileSystemArena(arena.Get(), sizeof(sourcePath), alignof(wchar_t)));
    auto* arenaLeaf   = static_cast<wchar_t*>(AllocateFromFileSystemArena(arena.Get(), sizeof(occupiedLeaf), alignof(wchar_t)));
    if (! DebugCheck(pair && arenaSource && arenaLeaf, L"Batch Rename inputs should fit the caller arena", passed, failed))
        return;
    std::ranges::copy(sourcePath, arenaSource);
    std::ranges::copy(occupiedLeaf, arenaLeaf);
    *pair = {sizeof(FileSystemRenamePair), arenaSource, arenaLeaf};

    const HRESULT batch = fs->RenameItems(pair, 1u, FILESYSTEM_FLAG_ALLOW_OVERWRITE, nullptr, &callback, nullptr);
    DebugCheck(batch == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS) && callback.completionCount == 2u && knownCollision() && graph.CountRequests(L"PATCH") == 0u &&
                   graph.CountRequests(L"DELETE") == 0u && graph.ItemId(L"/source.txt") == sourceId && graph.ItemId(L"/occupied.txt") == occupiedId,
               L"Batch Rename should preserve both IDs and forward the same collision receipt without mutations",
               passed,
               failed);

    constexpr wchar_t caseOnlyLeaf[] = L"Source.txt";
    static_assert(sizeof(caseOnlyLeaf) <= sizeof(occupiedLeaf));
    std::ranges::copy(caseOnlyLeaf, arenaLeaf);
    const HRESULT caseOnly = fs->RenameItems(pair, 1u, FILESYSTEM_FLAG_NONE, nullptr, &callback, nullptr);
    const bool revisionPinned =
        std::ranges::any_of(graph.requests, [](const DebugDriveRequest& request) noexcept { return request.method == L"PATCH" && request.hasIfMatch; });
    DebugCheck(caseOnly == S_OK && callback.completionCount == 3u && callback.lastMutation.has_value() && callback.lastMutation.value().outcomeKnown == TRUE &&
                   callback.lastMutation.value().mutationCommitted == TRUE && callback.lastMutation.value().originalStillPresent == FALSE &&
                   graph.CountRequests(L"PATCH") == 1u && revisionPinned && graph.ItemId(L"/Source.txt") == sourceId &&
                   graph.HasExactLeafName(L"/Source.txt", L"Source.txt"),
               L"Case-only Graph Rename should keep its ID and forward the revision-guarded commit receipt",
               passed,
               failed);
    Debug::Perf::Emit(L"FileOps.SelfTest.GraphRenameReceiptUs",
                      L"collision-and-case-only",
                      static_cast<uint64_t>(std::chrono::duration_cast<std::chrono::microseconds>(std::chrono::steady_clock::now() - started).count()),
                      graph.CountRequests(L"GET"),
                      graph.CountRequests(L"PATCH"),
                      caseOnly);

    const auto dropReplyAfterExternalMove = [](void* cookie,
                                               std::wstring_view method,
                                               std::wstring_view url,
                                               std::span<const HttpHeader> headers,
                                               std::string_view bodyUtf8,
                                               bool allowRetry,
                                               HttpResponse& response) noexcept
    {
        const HRESULT hr = DebugGraphHook(cookie, method, url, headers, bodyUtf8, allowRetry, response);
        if (SUCCEEDED(hr) && method == L"PATCH" && response.statusCode == 200u &&
            static_cast<DebugGraphDrive*>(cookie)->MoveAndRewriteExternally(L"/renamed.txt", L"/elsewhere", L"renamed.txt", "fixture"))
        {
            return HRESULT_FROM_WIN32(ERROR_CONNECTION_ABORTED);
        }
        return hr;
    };
    DebugHttpRequestHookScope replyLoss(dropReplyAfterExternalMove, &graph);
    const HRESULT uncertain = fs->RenameItem(sourcePath, L"/@conn:microsoft-drive-selftest/renamed.txt", FILESYSTEM_FLAG_NONE, nullptr, &callback, nullptr);
    DebugCheck(uncertain == HRESULT_FROM_WIN32(ERROR_CONNECTION_ABORTED) && callback.completionCount == 4u && ! callback.lastMutation.has_value() &&
                   graph.ItemId(L"/elsewhere/renamed.txt") == sourceId && graph.ItemId(L"/occupied.txt") == occupiedId && graph.CountRequests(L"DELETE") == 0u,
               L"Reconciliation must keep a lost reply unknown when the ID has the requested name under another parent",
               passed,
               failed);
}

void RunDebugCaseOnlyRenameSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"case-only rename selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFile(L"/CaseOnly.txt");

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = MoveOrRenameItem(*fs, context, context, L"/CaseOnly.txt", L"/caseonly.txt", FILESYSTEM_FLAG_NONE);
    DebugCheck(hr == S_OK, L"Microsoft Drive case-only rename should succeed", passed, failed);
    DebugCheck(graph.CountRequests(L"PATCH") == 1u, L"Microsoft Drive case-only rename should issue one Graph PATCH", passed, failed);
    DebugCheck(graph.CountItemIdGetRequests() == 0u, L"successful Microsoft Drive rename should not issue a reconciliation GET", passed, failed);
    DebugCheck(
        graph.HasExactLeafName(L"/caseonly.txt", L"caseonly.txt"), L"Microsoft Drive case-only rename should update the stored leaf casing", passed, failed);
}

void RunDebugGraphFailureMappingSelfTest(unsigned int& passed, unsigned int& failed)
{
    DebugCheck(HresultFromGraphError(429u, R"({"error":{"code":"tooManyRequests"}})") == MAKE_HRESULT(SEVERITY_ERROR, FACILITY_HTTP, 429) &&
                   HresultFromGraphError(503u, {}) == HRESULT_FROM_WIN32(ERROR_TIMEOUT) && HresultFromGraphError(504u, {}) == HRESULT_FROM_WIN32(ERROR_TIMEOUT),
               L"the Graph generic error mapping should distinguish HTTP 429 from HTTP 503 and 504",
               passed,
               failed);
}

void RunDebugDeleteThrottleRefusalSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }
    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFile(L"/delete-me.txt");
    graph.deleteThrottleRemaining = 1;

    const std::wstring itemId = graph.ItemId(L"/delete-me.txt");
    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = DeleteItemById(*fs, context, itemId);
    FileSystemItemMutationResult receipt{};
    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_RETRY) && BuildRecycleMutationResult(hr, receipt) == &receipt && receipt.outcomeKnown == TRUE &&
                   receipt.mutationCommitted == FALSE && receipt.originalStillPresent == TRUE && graph.HasItemId(itemId),
               L"Graph throttle is a known refusal that leaves the accepted item present",
               passed,
               failed);
    DebugCheck(graph.CountRequests(L"DELETE") == 1u && graph.AllRequestsDisallowedRetry(L"DELETE") && graph.CountItemIdGetRequests() == 0u,
               L"a refused DELETE must not replay or reconcile a request Graph definitively throttled",
               passed,
               failed);
}

void RunDebugR0dRecycleDeleteSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"R0d recycle Delete selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    DebugGraphDrive graph;
    graph.AddFile(L"/permanent-unavailable.txt");
    graph.AddFile(L"/recycle-stable-id.txt");
    const std::wstring acceptedId                     = graph.ItemId(L"/recycle-stable-id.txt");
    constexpr std::wstring_view permanentProviderPath = L"/@conn:microsoft-drive-selftest/permanent-unavailable.txt";
    constexpr std::wstring_view recycleProviderPath   = L"/@conn:microsoft-drive-selftest/recycle-stable-id.txt";

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    DebugFlagScope syntheticContext(g_debugMicrosoftDriveUseSyntheticContextForSelfTest, true);
    FileSystemOptions options{};
    options.sizeBytes = sizeof(FileSystemOptions);

    const HRESULT permanentHr = fs->DeleteItem(permanentProviderPath.data(), FILESYSTEM_FLAG_NONE, &options, nullptr, nullptr);
    DebugCheck(permanentHr == HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED) && graph.Exists(L"/permanent-unavailable.txt", false),
               L"Microsoft Drive Permanent Delete must be unavailable before Graph mutation",
               passed,
               failed);

    graph.replacePathBeforeNextDelete = L"/recycle-stable-id.txt";
    const HRESULT recycleHr           = fs->DeleteItem(recycleProviderPath.data(), FILESYSTEM_FLAG_USE_RECYCLE_BIN, &options, nullptr, nullptr);
    DebugCheck(recycleHr == S_OK && ! graph.HasItemId(acceptedId) && graph.Exists(L"/recycle-stable-id.txt", false) && ! graph.lastReplacementId.empty() &&
                   graph.ItemId(L"/recycle-stable-id.txt") == graph.lastReplacementId,
               L"Microsoft Drive Recycle must consume the accepted stable item ID and preserve a same-path replacement",
               passed,
               failed);
    DebugCheck(graph.CountRequests(L"DELETE") == 1u && graph.AllRequestsOmittedIfMatch(L"DELETE"),
               L"Microsoft Drive ordinary Graph Recycle must target an item ID without root ETag/If-Match",
               passed,
               failed);
}

void RunDebugCommittedDeleteUnavailableSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"committed DELETE reconciliation selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFile(L"/delete-then-retry.txt");
    const std::wstring itemId                        = graph.ItemId(L"/delete-then-retry.txt");
    graph.deleteCommitThenRetryableResponseOnAttempt = 1;

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = DeleteItemById(*fs, context, itemId);
    DebugCheck(hr == S_OK && ! graph.HasItemId(itemId), L"an unavailable response after commit can be reconciled by the absent stable ID", passed, failed);
    DebugCheck(graph.CountRequests(L"DELETE") == 1u && graph.AllRequestsDisallowedRetry(L"DELETE") && graph.CountItemIdGetRequests() == 1u,
               L"an ambiguous DELETE should use a read-only reconciliation and never reissue deletion",
               passed,
               failed);
}

void RunDebugAmbiguousBackupPatchReconciliationSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"ambiguous backup PATCH selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src");
    graph.AddFolder(L"/dst");
    graph.AddFile(L"/src/item.txt");
    graph.AddFile(L"/dst/item.txt");
    const std::wstring sourceId                    = graph.ItemId(L"/src/item.txt");
    const std::wstring destinationId               = graph.ItemId(L"/dst/item.txt");
    graph.patchCommitThenTransportFailureOnAttempt = 1;

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = MoveOrRenameItem(*fs, context, context, L"/src/item.txt", L"/dst/item.txt", FILESYSTEM_FLAG_ALLOW_OVERWRITE);
    DebugCheck(hr == S_OK, L"committed overwrite-backup PATCH with a lost response should reconcile and complete", passed, failed);
    DebugCheck(graph.ItemId(L"/dst/item.txt") == sourceId && ! graph.HasItemId(destinationId) && ! graph.Exists(L"/src/item.txt", false),
               L"reconciled overwrite-backup PATCH should complete the requested move and delete the old destination identity",
               passed,
               failed);
    DebugCheck(graph.CountRequests(L"PATCH") == 2u && graph.CountRequests(L"DELETE") == 1u && graph.CountItemIdGetRequests() == 1u,
               L"ambiguous overwrite-backup PATCH should add exactly one by-ID reconciliation GET",
               passed,
               failed);
}

void RunDebugAmbiguousPrimaryPatchReconciliationSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"ambiguous primary PATCH selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src");
    graph.AddFolder(L"/dst");
    graph.AddFile(L"/src/item.txt");
    graph.AddFile(L"/dst/item.txt");
    const std::wstring sourceId                    = graph.ItemId(L"/src/item.txt");
    const std::wstring destinationId               = graph.ItemId(L"/dst/item.txt");
    graph.patchCommitThenTransportFailureOnAttempt = 2;

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = MoveOrRenameItem(*fs, context, context, L"/src/item.txt", L"/dst/item.txt", FILESYSTEM_FLAG_ALLOW_OVERWRITE);
    DebugCheck(hr == S_OK, L"committed primary PATCH with a lost response should reconcile without rollback", passed, failed);
    DebugCheck(graph.ItemId(L"/dst/item.txt") == sourceId && ! graph.HasItemId(destinationId) && ! graph.Exists(L"/src/item.txt", false),
               L"reconciled primary PATCH should keep the committed source identity and remove the overwrite backup",
               passed,
               failed);
    DebugCheck(graph.CountRequests(L"PATCH") == 2u && graph.CountRequests(L"DELETE") == 1u && graph.CountItemIdGetRequests() == 1u,
               L"ambiguous primary PATCH should add exactly one by-ID reconciliation GET and no rollback PATCH",
               passed,
               failed);
}

void RunDebugPreCommitPatchFailureSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"pre-commit PATCH selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    {
        DebugGraphDrive graph;
        graph.AddFile(L"/before.txt");
        const std::wstring itemId                     = graph.ItemId(L"/before.txt");
        graph.patchPreCommitTransportFailureOnAttempt = 1;
        DebugHttpRequestHookScope hook(DebugGraphHook, &graph);

        const HRESULT hr = MoveItemById(*fs, context, itemId, L"after.txt", {}, false);
        DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_WINHTTP_CONNECTION_ERROR),
                   L"pre-commit PATCH transport failure should preserve the original mutation failure",
                   passed,
                   failed);
        DebugCheck(graph.Exists(L"/before.txt", false) && ! graph.Exists(L"/after.txt", false),
                   L"pre-commit PATCH transport failure should preserve the original item state",
                   passed,
                   failed);
        DebugCheck(graph.CountRequests(L"PATCH") == 1u && graph.CountItemIdGetRequests() == 1u,
                   L"pre-commit PATCH transport failure should perform one bounded by-ID reconciliation GET",
                   passed,
                   failed);
    }

    {
        DebugGraphDrive graph;
        graph.AddFolder(L"/source");
        graph.AddFolder(L"/target");
        graph.AddFile(L"/source/same-name.txt");
        const std::wstring itemId                     = graph.ItemId(L"/source/same-name.txt");
        const std::wstring targetParentId             = graph.ItemId(L"/target");
        graph.patchPreCommitTransportFailureOnAttempt = 1;
        DebugHttpRequestHookScope hook(DebugGraphHook, &graph);

        const HRESULT hr = MoveItemById(*fs, context, itemId, L"same-name.txt", targetParentId, true);
        DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_WINHTTP_CONNECTION_ERROR),
                   L"PATCH reconciliation should not accept a name match under the wrong parent",
                   passed,
                   failed);
        DebugCheck(graph.Exists(L"/source/same-name.txt", false) && ! graph.Exists(L"/target/same-name.txt", false) && graph.CountRequests(L"PATCH") == 1u &&
                       graph.CountItemIdGetRequests() == 1u,
                   L"failed parent-changing PATCH should preserve its source identity after one reconciliation GET",
                   passed,
                   failed);
    }
}

void RunDebugAmbiguousDeleteReconciliationSelfTest(unsigned int& passed, unsigned int& failed) noexcept
{
    wil::com_ptr_nothrow<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"ambiguous DELETE selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    {
        DebugGraphDrive graph;
        graph.AddFile(L"/delete-committed.txt");
        const std::wstring itemId                       = graph.ItemId(L"/delete-committed.txt");
        graph.deleteCommitThenTransportFailureOnAttempt = 1;
        DebugHttpRequestHookScope hook(DebugGraphHook, &graph);

        const HRESULT hr = DeleteItemById(*fs, context, itemId);
        DebugCheck(hr == S_OK && ! graph.HasItemId(itemId), L"committed DELETE with a lost response should reconcile by ID as success", passed, failed);
        DebugCheck(graph.CountRequests(L"DELETE") == 1u && graph.CountItemIdGetRequests() == 1u,
                   L"ambiguous committed DELETE should add exactly one by-ID reconciliation GET",
                   passed,
                   failed);
    }

    {
        DebugGraphDrive graph;
        DebugHttpRequestHookScope hook(DebugGraphHook, &graph);

        const HRESULT hr = DeleteItemById(*fs, context, L"already-gone-id");
        DebugCheck(hr == S_OK, L"item-ID DELETE should treat direct itemNotFound as idempotent success", passed, failed);
        DebugCheck(graph.CountRequests(L"DELETE") == 1u && graph.CountItemIdGetRequests() == 0u,
                   L"direct itemNotFound DELETE should not require a reconciliation GET",
                   passed,
                   failed);
    }

    {
        DebugGraphDrive graph;
        graph.AddFile(L"/delete-preserved.txt");
        const std::wstring itemId                      = graph.ItemId(L"/delete-preserved.txt");
        graph.deletePreCommitTransportFailureOnAttempt = 1;
        DebugHttpRequestHookScope hook(DebugGraphHook, &graph);

        const HRESULT hr = DeleteItemById(*fs, context, itemId);
        FileSystemItemMutationResult receipt{};
        DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE) && graph.HasItemId(itemId) && BuildRecycleMutationResult(hr, receipt) == nullptr,
                   L"an item still present during DELETE reconciliation cannot prove the request won't commit later",
                   passed,
                   failed);
        DebugCheck(graph.CountRequests(L"DELETE") == 1u && graph.CountItemIdGetRequests() == 1u,
                   L"pre-commit DELETE transport failure should perform one bounded by-ID reconciliation GET",
                   passed,
                   failed);
    }
}

void RunDebugPostCreateReconcileSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }
    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/parent");
    graph.postAmbiguousCreateRemaining = 1;

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = CreateDirectoryItem(*fs, context, L"/parent/new-folder");
    DebugCheck(hr == S_OK, L"ambiguous POST create should reconcile committed directory", passed, failed);
    DebugCheck(graph.CountRequests(L"POST") == 1u, L"ambiguous committed POST create should not be blindly replayed", passed, failed);
    DebugCheck(graph.AllRequestsDisallowedRetry(L"POST"), L"POST create should use explicit reconciliation instead of blind transport retry", passed, failed);
    DebugCheck(graph.Exists(L"/parent/new-folder", true), L"ambiguous POST create should leave created folder visible", passed, failed);
}

void RunDebugTypeMismatchPartialMergeSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }
    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFolder(L"/src/Foo/conflict");
    graph.AddFile(L"/src/Foo/ok.txt");
    graph.AddFolder(L"/dst/Foo");
    graph.AddFile(L"/dst/Foo/conflict");

    unsigned int prompts             = 0;
    const MoveIssueReporter reporter = [&](const wchar_t*, const wchar_t*, HRESULT status, FileSystemIssueAction& action) noexcept -> HRESULT
    {
        ++prompts;
        if (status != HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS))
        {
            return E_FAIL;
        }
        action = FileSystemIssueAction::Overwrite;
        return S_OK;
    };

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = MoveOrRenameItem(*fs, context, context, L"/src/Foo", L"/dst/Foo", FILESYSTEM_FLAG_RECURSIVE, reporter);
    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY), L"type-mismatch overwrite should finish as partial copy", passed, failed);
    DebugCheck(prompts == 1u, L"type-mismatch merge should prompt exactly once", passed, failed);
    DebugCheck(graph.Exists(L"/src/Foo", true), L"partial merge should preserve source folder", passed, failed);
    DebugCheck(graph.Exists(L"/src/Foo/conflict", true), L"unresolvable type-mismatch source child should remain", passed, failed);
    DebugCheck(! graph.Exists(L"/src/Foo/ok.txt", false), L"non-conflicting sibling should still move", passed, failed);
    DebugCheck(graph.Exists(L"/dst/Foo/ok.txt", false), L"non-conflicting sibling should land in destination", passed, failed);
    DebugCheck(graph.Exists(L"/dst/Foo/conflict", false), L"type-mismatch destination child should remain unchanged", passed, failed);
}

void RunDebugDescendantMoveGuardSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance for descendant guard", passed, failed))
    {
        return;
    }
    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFolder(L"/src/Foo/Sub");

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = MoveOrRenameItem(*fs, context, context, L"/src/Foo", L"/src/Foo/Sub", FILESYSTEM_FLAG_RECURSIVE);
    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_INVALID_PARAMETER), L"moving a folder into its own descendant should be rejected", passed, failed);
    DebugCheck(graph.Exists(L"/src/Foo", true), L"descendant-guard failure should preserve source folder", passed, failed);
    DebugCheck(graph.Exists(L"/src/Foo/Sub", true), L"descendant-guard failure should preserve descendant folder", passed, failed);
}

void RunDebugParseChildrenSkipsEmptyNameSelfTest(unsigned int& passed, unsigned int& failed)
{
    std::vector<FilesInformationMicrosoftDrive::Entry> entries;
    std::wstring nextLink;
    bool incompleteDueToInvalidChildName = false;
    constexpr std::string_view body      = R"json({"value":[{"id":"bad","name":"","folder":{}},{"id":"ok","name":"ok.txt","size":3,"file":{}}]})json";

    const HRESULT hr = ParseChildren(body, entries, nextLink, &incompleteDueToInvalidChildName);
    DebugCheck(hr == S_OK, L"ParseChildren should accept a page containing an empty-name child", passed, failed);
    DebugCheck(incompleteDueToInvalidChildName, L"ParseChildren should mark pages containing empty-name children as incomplete", passed, failed);
    DebugCheck(entries.size() == 1u, L"ParseChildren should skip empty-name children", passed, failed);
    if (entries.size() == 1u)
    {
        DebugCheck(entries[0].name == L"ok.txt", L"ParseChildren should preserve valid siblings after an empty-name child", passed, failed);
    }
}

void RunDebugEmptyNameChildBlocksSourceDeleteSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(
            static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance for empty-name child source-delete guard", passed, failed))
    {
        return;
    }
    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFile(L"/src/Foo/ok.txt");
    graph.AddFolder(L"/dst/Foo");
    DebugCheck(graph.AddRawChild(L"/src/Foo", L"", false) != nullptr, L"debug graph should add malformed empty-name source child", passed, failed);

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = MoveOrRenameItem(*fs, context, context, L"/src/Foo", L"/dst/Foo", FILESYSTEM_FLAG_RECURSIVE);
    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY), L"empty-name child merge should finish as partial copy", passed, failed);
    DebugCheck(graph.Exists(L"/src/Foo", true), L"empty-name child merge should preserve source folder", passed, failed);
    DebugCheck(! graph.Exists(L"/src/Foo/ok.txt", false), L"empty-name child merge should still move valid siblings", passed, failed);
    DebugCheck(graph.Exists(L"/dst/Foo/ok.txt", false), L"empty-name child merge should land valid siblings in destination", passed, failed);
}

struct MergeConcurrentAddContext final
{
    DebugGraphDrive* graph = nullptr;
    bool injected          = false;
};

// Inject a new source child after the originally-enumerated child commits at the destination. The merge
// must leave the source folder in place because Graph DELETE cannot atomically require it to remain empty.
[[nodiscard]] HRESULT MergeConcurrentAddHook(void* cookie,
                                             std::wstring_view method,
                                             std::wstring_view url,
                                             std::span<const HttpHeader> headers,
                                             std::string_view bodyUtf8,
                                             bool allowRetry,
                                             HttpResponse& responseOut) noexcept
{
    auto* ctx = static_cast<MergeConcurrentAddContext*>(cookie);
    if (! ctx || ! ctx->graph)
    {
        return E_POINTER;
    }

    const HRESULT hr = DebugGraphHook(ctx->graph, method, url, headers, bodyUtf8, allowRetry, responseOut);
    if (SUCCEEDED(hr) && OrdinalString::EqualsNoCase(method, L"PATCH") && ! ctx->injected)
    {
        ctx->graph->AddFile(L"/src/Foo/late.txt");
        ctx->injected = true;
    }
    return hr;
}

void RunDebugMergeNeverRecursivelyDeletesSourceFolderSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance for re-list drain guard", passed, failed))
    {
        return;
    }
    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFolder(L"/src/Foo");
    graph.AddFile(L"/src/Foo/ok.txt");
    graph.AddFolder(L"/dst/Foo");

    MergeConcurrentAddContext injection{};
    injection.graph = &graph;

    DebugHttpRequestHookScope hook(MergeConcurrentAddHook, &injection);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = MoveOrRenameItem(*fs, context, context, L"/src/Foo", L"/dst/Foo", FILESYSTEM_FLAG_RECURSIVE);

    DebugCheck(injection.injected, L"merge race test should inject a child after the original child move", passed, failed);
    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY), L"safe merge should report retained source-folder cleanup", passed, failed);
    DebugCheck(graph.Exists(L"/src/Foo", true), L"safe merge should retain the source folder", passed, failed);
    DebugCheck(graph.Exists(L"/src/Foo/late.txt", false), L"safe merge should preserve the concurrently-added child", passed, failed);
    DebugCheck(graph.Exists(L"/dst/Foo/ok.txt", false), L"safe merge should still move the originally enumerated child", passed, failed);
    DebugCheck(! graph.Exists(L"/src/Foo/ok.txt", false), L"safe merge should remove the moved child from the source", passed, failed);
    DebugCheck(graph.CountRequests(L"DELETE") == 0u, L"safe merge should issue no recursive source-folder DELETE", passed, failed);
}

void RunDebugMoveRejectsInvalidOptionsSizeSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance for invalid Move options guard", passed, failed))
    {
        return;
    }

    FileSystemOptions badOptions{};
    badOptions.sizeBytes = sizeof(FileSystemOptions) - 1u;
    const HRESULT hr     = MoveSingleItemWithConflicts(*fs, L"/src.txt", L"/dst.txt", FILESYSTEM_FLAG_NONE, &badOptions, nullptr, nullptr);
    DebugCheck(hr == E_INVALIDARG, L"Microsoft Drive Move should reject invalid FileSystemOptions::sizeBytes before reading options", passed, failed);

    FileSystemOptions badMoveMode{};
    badMoveMode.sizeBytes        = sizeof(FileSystemOptions);
    badMoveMode.moveMode         = static_cast<FileSystemMoveMode>(2u);
    const HRESULT badModeHr      = MoveSingleItemWithConflicts(*fs, L"/src.txt", L"/dst.txt", FILESYSTEM_FLAG_NONE, &badMoveMode, nullptr, nullptr);
    const HRESULT badBatchModeHr = fs->MoveItems(nullptr, 0u, L"/", FILESYSTEM_FLAG_NONE, &badMoveMode, nullptr, nullptr);
    DebugCheck(badModeHr == E_INVALIDARG, L"Microsoft Drive Move should reject an unknown FileSystemOptions::moveMode before provider I/O", passed, failed);
    DebugCheck(
        badBatchModeHr == E_INVALIDARG, L"Microsoft Drive MoveItems should reject an unknown FileSystemOptions::moveMode before provider I/O", passed, failed);

    FileSystemOptions badLinkPolicy{};
    badLinkPolicy.sizeBytes     = sizeof(FileSystemOptions);
    badLinkPolicy.linkPolicy    = static_cast<FileSystemLinkPolicy>(0u);
    const HRESULT badLinkMoveHr = MoveSingleItemWithConflicts(*fs, L"/src.txt", L"/dst.txt", FILESYSTEM_FLAG_NONE, &badLinkPolicy, nullptr, nullptr);
    const HRESULT badLinkCopyHr = fs->CopyItem(L"/src.txt", L"/dst.txt", FILESYSTEM_FLAG_NONE, &badLinkPolicy, nullptr, nullptr);
    DebugCheck(badLinkMoveHr == E_INVALIDARG && badLinkCopyHr == E_INVALIDARG,
               L"Microsoft Drive entry points should reject the reserved Follow link-policy value before provider I/O",
               passed,
               failed);
}

void RunDebugNativeOnlyMoveModeSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"native-only Move should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    DebugGraphDrive graph;
    graph.AddFolder(L"/src");
    graph.AddFolder(L"/dst");
    graph.AddFile(L"/src/native.txt");
    graph.AddFile(L"/src/native-batch.txt");
    const std::wstring sourceId      = graph.ItemId(L"/src/native.txt");
    const std::wstring batchSourceId = graph.ItemId(L"/src/native-batch.txt");

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
    DebugFlagScope syntheticContext(g_debugMicrosoftDriveUseSyntheticContextForSelfTest, true);

    FileSystemOptions options{};
    options.sizeBytes = sizeof(FileSystemOptions);
    options.moveMode  = FILESYSTEM_MOVE_NATIVE_ONLY;
    const HRESULT hr  = fs->MoveItem(
        L"/@conn:microsoft-drive-selftest/src/native.txt", L"/@conn:microsoft-drive-selftest/dst/native.txt", FILESYSTEM_FLAG_NONE, &options, nullptr, nullptr);
    const wchar_t* batchSources[] = {L"/@conn:microsoft-drive-selftest/src/native-batch.txt"};
    const HRESULT batchHr         = fs->MoveItems(batchSources, 1u, L"/@conn:microsoft-drive-selftest/dst", FILESYSTEM_FLAG_NONE, &options, nullptr, nullptr);
    DebugCheck(hr == S_OK && batchHr == S_OK && graph.ItemId(L"/dst/native.txt") == sourceId && graph.ItemId(L"/dst/native-batch.txt") == batchSourceId &&
                   ! graph.Exists(L"/src/native.txt", false) && ! graph.Exists(L"/src/native-batch.txt", false),
               L"Microsoft Drive NativeOnly single and batch Move should preserve each Graph item identity at the destination",
               passed,
               failed);
    DebugCheck(graph.CountRequests(L"PATCH") == 2u && graph.CountRequests(L"DELETE") == 0u,
               L"Microsoft Drive NativeOnly single and batch Move should use one Graph PATCH per item and no copy-delete fallback",
               passed,
               failed);
}

void RunDebugDeepMergeIterativeSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance for deep iterative merge", passed, failed))
    {
        return;
    }
    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;

    std::wstring sourcePath = L"/src/Foo";
    std::wstring destPath   = L"/dst/Foo";
    graph.AddFolder(sourcePath);
    graph.AddFolder(destPath);
    for (unsigned int depth = 0; depth < 70u; ++depth)
    {
        const std::wstring leaf = std::format(L"d{}", depth);
        sourcePath              = JoinMicrosoftDrivePath(sourcePath, leaf);
        destPath                = JoinMicrosoftDrivePath(destPath, leaf);
        graph.AddFolder(sourcePath);
        graph.AddFolder(destPath);
    }
    graph.AddFile(JoinMicrosoftDrivePath(sourcePath, L"leaf.txt"));

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr = MoveOrRenameItem(*fs, context, context, L"/src/Foo", L"/dst/Foo", FILESYSTEM_FLAG_RECURSIVE);
    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_PARTIAL_COPY),
               L"deep Microsoft Drive merge should complete iteratively and report only the retained source folders as partial cleanup",
               passed,
               failed);
    DebugCheck(! graph.Exists(JoinMicrosoftDrivePath(sourcePath, L"leaf.txt"), false) && graph.Exists(JoinMicrosoftDrivePath(destPath, L"leaf.txt"), false),
               L"deep Microsoft Drive merge should move the leaf beyond the former depth-64 cutoff",
               passed,
               failed);
}

struct RollbackCollisionDebugContext final
{
    DebugGraphDrive* graph           = nullptr;
    unsigned int collisionsRemaining = 0u;
    unsigned int collisionCount      = 0u;
    std::wstring firstCollisionPath;
    std::wstring publishedBackupLeaf;
};

[[nodiscard]] HRESULT RollbackCollisionDebugHook(void* cookie,
                                                 std::wstring_view method,
                                                 std::wstring_view url,
                                                 std::span<const HttpHeader> headers,
                                                 std::string_view bodyUtf8,
                                                 bool allowRetry,
                                                 HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<RollbackCollisionDebugContext*>(cookie);
    if (context == nullptr || context->graph == nullptr)
    {
        return E_POINTER;
    }
    if (method == L"GET" && context->collisionsRemaining != 0u)
    {
        const std::wstring path = ExtractRootPathFromDebugUrl(url);
        if (path.starts_with(L"/.redsalamander-rollback-"))
        {
            --context->collisionsRemaining;
            ++context->collisionCount;
            if (context->firstCollisionPath.empty())
            {
                context->firstCollisionPath = path;
            }
            context->graph->AddFile(path);
        }
    }
    if (method == L"PATCH")
    {
        std::wstring parent;
        static_cast<void>(TryReadDebugMoveBody(bodyUtf8, context->publishedBackupLeaf, parent));
    }
    return DebugGraphHook(context->graph, method, url, headers, bodyUtf8, allowRetry, responseOut);
}

void RunDebugOverwriteBackupCollisionSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"rollback collision test allocates a Microsoft Drive instance", passed, failed))
    {
        return;
    }
    const DriveContext context = MakeDebugDriveContext();
    for (const unsigned int collisionLimit : {1u, 16u})
    {
        DebugGraphDrive graph;
        graph.AddFile(L"/dst.txt");
        const std::wstring originalId = graph.ItemId(L"/dst.txt");
        RollbackCollisionDebugContext collisions{.graph = &graph, .collisionsRemaining = collisionLimit};
        DebugHttpRequestHookScope hook(RollbackCollisionDebugHook, &collisions);
        DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
        DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);
        ItemMetadata destination{};
        const HRESULT metadataHr = GetItemMetadata(*fs, context, L"/dst.txt", false, destination);
        std::wstring backupId;
        const HRESULT hr = FAILED(metadataHr) ? metadataHr : PrepareOverwriteBackup(*fs, context, destination, L"/dst.txt", L"/", backupId);
        DebugCheck(collisions.collisionCount == collisionLimit && graph.Exists(collisions.firstCollisionPath, false),
                   L"rollback collision retries preserve every occupied generated sibling",
                   passed,
                   failed);
        if (collisionLimit == 1u)
        {
            constexpr std::wstring_view kMarker = L".redsalamander-rollback-";
            DebugCheck(hr == S_OK && backupId == originalId && collisions.publishedBackupLeaf.starts_with(kMarker) &&
                           collisions.publishedBackupLeaf.size() == kMarker.size() + 32u &&
                           JoinMicrosoftDrivePath(L"/", collisions.publishedBackupLeaf) != collisions.firstCollisionPath &&
                           graph.ItemId(JoinMicrosoftDrivePath(L"/", collisions.publishedBackupLeaf)) == originalId,
                       L"retry uses a fresh recognized 32-hex rollback shape and preserves the original destination identity",
                       passed,
                       failed);
        }
        else
        {
            DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS) && backupId.empty() && graph.ItemId(L"/dst.txt") == originalId &&
                           graph.CountRequests(L"PATCH") == 0u,
                       L"sixteen occupied rollback names fail closed without mutating the destination",
                       passed,
                       failed);
        }
    }
}

void RunDebugOverwriteCancelRestoresDestinationSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"debug selftest should allocate Microsoft Drive instance for overwrite rollback", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFile(L"/src.txt");
    graph.AddFile(L"/dst.txt");

    DebugHttpRequestHookScope hook(DebugGraphHook, &graph);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    const HRESULT hr =
        MoveOrRenameItem(*fs, context, context, L"/src.txt", L"/dst.txt", FILESYSTEM_FLAG_ALLOW_OVERWRITE, MoveIssueReporter{}, true, []() noexcept {
        return HRESULT_FROM_WIN32(ERROR_CANCELLED);
    });

    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_CANCELLED), L"overwrite move cancellation should propagate ERROR_CANCELLED", passed, failed);
    DebugCheck(graph.Exists(L"/src.txt", false), L"cancelled overwrite move should preserve the source", passed, failed);
    DebugCheck(graph.Exists(L"/dst.txt", false), L"cancelled overwrite move should restore the original destination", passed, failed);
}

struct CleanupFailureDebugContext final
{
    DebugGraphDrive* graph       = nullptr;
    unsigned int cleanupAttempts = 0u;
};

[[nodiscard]] HRESULT CleanupFailureDebugHook(void* cookie,
                                              std::wstring_view method,
                                              std::wstring_view url,
                                              std::span<const HttpHeader> headers,
                                              std::string_view bodyUtf8,
                                              bool allowRetry,
                                              HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<CleanupFailureDebugContext*>(cookie);
    if (! context || ! context->graph)
    {
        return E_POINTER;
    }
    if (OrdinalString::EqualsNoCase(method, L"DELETE"))
    {
        ++context->cleanupAttempts;
        responseOut.statusCode = 500u;
        responseOut.body       = R"json({"error":{"code":"serverError"}})json";
        return S_OK;
    }
    return DebugGraphHook(context->graph, method, url, headers, bodyUtf8, allowRetry, responseOut);
}

void RunDebugCommittedMoveCleanupFailureIsWarningSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"cleanup-warning test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const DriveContext context = MakeDebugDriveContext();
    DebugGraphDrive graph;
    graph.AddFile(L"/src.txt");
    graph.AddFile(L"/dst.txt");
    const std::wstring sourceId         = graph.ItemId(L"/src.txt");
    const std::wstring oldDestinationId = graph.ItemId(L"/dst.txt");

    CleanupFailureDebugContext failure{.graph = &graph};
    DebugHttpRequestHookScope hook(CleanupFailureDebugHook, &failure);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope noRetrySleep(g_debugMicrosoftDriveSuppressRetrySleepForSelfTest, true);

    MoveCommitResult commit{};
    const HRESULT hr =
        MoveOrRenameItem(*fs, context, context, L"/src.txt", L"/dst.txt", FILESYSTEM_FLAG_ALLOW_OVERWRITE, MoveIssueReporter{}, true, CancelProbe{}, &commit);
    DebugCheck(hr == S_OK, L"committed move should remain successful when only backup cleanup fails", passed, failed);
    DebugCheck(commit.primaryMutationCommitted && FAILED(commit.cleanupStatus) && commit.rollbackStatus == S_OK,
               L"committed move should return structured cleanup debt without rollback failure",
               passed,
               failed);
    FileSystemItemMutationResult itemMutationResult{};
    const FileSystemItemMutationResult* mutationResult = BuildMoveMutationResult(commit, itemMutationResult);
    DebugCheck(mutationResult == &itemMutationResult && mutationResult->outcomeKnown == TRUE && mutationResult->mutationCommitted == TRUE &&
                   mutationResult->originalStillPresent == FALSE && mutationResult->ownedStageDisposition == FileSystemOwnedStageDisposition::Retained,
               L"Microsoft Drive committed move cleanup debt should produce a known committed Retained callback receipt",
               passed,
               failed);
    DebugCheck(! graph.Exists(L"/src.txt", false) && graph.ItemId(L"/dst.txt") == sourceId,
               L"cleanup-warning move should leave the requested source-to-destination mutation committed",
               passed,
               failed);
    DebugCheck(graph.HasItemId(oldDestinationId), L"failed cleanup should retain the recoverable overwrite backup", passed, failed);
    DebugCheck(failure.cleanupAttempts > 0u, L"cleanup-warning test should exercise backup deletion failure", passed, failed);
}

[[nodiscard]] std::wstring_view FindDebugHeader(std::span<const HttpHeader> headers, std::wstring_view name) noexcept
{
    const auto found =
        std::find_if(headers.begin(), headers.end(), [&](const HttpHeader& header) noexcept { return OrdinalString::EqualsNoCase(header.name, name); });
    return found == headers.end() ? std::wstring_view{} : std::wstring_view(found->value);
}

void RunDebugCredentialUrlValidationSelfTest(unsigned int& passed, unsigned int& failed)
{
    ValidatedGraphApiUrl graphUrl{};
    DebugCheck(SUCCEEDED(ValidateGraphApiUrl(L"https://graph.microsoft.com/v1.0/me/drive?$skiptoken=opaque", graphUrl)),
               L"Graph URL validation should accept the configured HTTPS v1.0 origin",
               passed,
               failed);
    DebugCheck(FAILED(ValidateGraphApiUrl(L"http://graph.microsoft.com/v1.0/me/drive", graphUrl)),
               L"Graph URL validation should reject plaintext HTTP",
               passed,
               failed);
    DebugCheck(FAILED(ValidateGraphApiUrl(L"https://graph.microsoft.com.evil.example/v1.0/me/drive", graphUrl)),
               L"Graph URL validation should reject foreign origins",
               passed,
               failed);
    DebugCheck(FAILED(ValidateGraphApiUrl(L"https://user@graph.microsoft.com/v1.0/me/drive", graphUrl)),
               L"Graph URL validation should reject userinfo",
               passed,
               failed);
    DebugCheck(FAILED(ValidateGraphApiUrl(L"https://graph.microsoft.com/v1.0/me/drive#fragment", graphUrl)),
               L"Graph URL validation should reject fragments",
               passed,
               failed);
    DebugCheck(FAILED(ValidateGraphApiUrl(L"https://graph.microsoft.com:444/v1.0/me/drive", graphUrl)),
               L"Graph URL validation should reject non-default ports",
               passed,
               failed);
    DebugCheck(FAILED(ValidateGraphApiUrl(L"https://graph.microsoft.com:invalid/v1.0/me/drive", graphUrl)),
               L"Graph URL validation should reject malformed ports",
               passed,
               failed);

    ValidatedPreauthenticatedUploadUrl uploadUrl{};
    DebugCheck(SUCCEEDED(ValidatePreauthenticatedUploadUrl(
                   L"https://sn3302.up.1drv.com/up/session?opaque=1", FileSystemMicrosoftDriveMode::OneDrivePersonal, uploadUrl)),
               L"upload URL validation should accept the documented OneDrive preauthenticated origin",
               passed,
               failed);
    constexpr std::wstring_view personalContentUrl = L"https://my.microsoftpersonalcontent.com/personal/fixture/_api/upload?opaque=1";
    DebugCheck(SUCCEEDED(ValidatePreauthenticatedUploadUrl(personalContentUrl, FileSystemMicrosoftDriveMode::OneDrivePersonal, uploadUrl)) &&
                   uploadUrl.value == personalContentUrl,
               L"personal upload sessions must preserve the exact Microsoft consumer content URL",
               passed,
               failed);
    DebugCheck(FAILED(ValidatePreauthenticatedUploadUrl(personalContentUrl, FileSystemMicrosoftDriveMode::OneDriveBusiness, uploadUrl)) &&
                   FAILED(ValidatePreauthenticatedUploadUrl(personalContentUrl, FileSystemMicrosoftDriveMode::SharePoint, uploadUrl)),
               L"the personal content origin must stay outside business and SharePoint upload authority",
               passed,
               failed);
    DebugCheck(FAILED(ValidatePreauthenticatedUploadUrl(
                   L"https://sub.my.microsoftpersonalcontent.com/personal/fixture/_api/upload", FileSystemMicrosoftDriveMode::OneDrivePersonal, uploadUrl)) &&
                   FAILED(ValidatePreauthenticatedUploadUrl(L"https://my.microsoftpersonalcontent.com.example/personal/fixture/_api/upload",
                                                            FileSystemMicrosoftDriveMode::OneDrivePersonal,
                                                            uploadUrl)),
               L"the personal content origin must match the entire host",
               passed,
               failed);
    DebugCheck(FAILED(ValidatePreauthenticatedUploadUrl(
                   L"https://my.microsoftpersonalcontent.com:444/personal/fixture/_api/upload", FileSystemMicrosoftDriveMode::OneDrivePersonal, uploadUrl)),
               L"the personal content origin requires the normal HTTPS port",
               passed,
               failed);
    DebugCheck(SUCCEEDED(ValidatePreauthenticatedUploadUrl(
                   L"https://tenant.sharepoint.com/_api/upload?opaque=1", FileSystemMicrosoftDriveMode::SharePoint, uploadUrl)),
               L"upload URL validation should accept a tenant SharePoint preauthenticated origin",
               passed,
               failed);
    DebugCheck(FAILED(ValidatePreauthenticatedUploadUrl(L"http://sn3302.up.1drv.com/up/session", FileSystemMicrosoftDriveMode::OneDrivePersonal, uploadUrl)),
               L"upload URL validation should reject plaintext HTTP",
               passed,
               failed);
    DebugCheck(
        FAILED(ValidatePreauthenticatedUploadUrl(L"https://up.1drv.com.evil.example/up/session", FileSystemMicrosoftDriveMode::OneDrivePersonal, uploadUrl)),
        L"upload URL validation should reject suffix-confusion origins",
        passed,
        failed);
    DebugCheck(
        FAILED(ValidatePreauthenticatedUploadUrl(L"https://user@sn3302.up.1drv.com/up/session", FileSystemMicrosoftDriveMode::OneDrivePersonal, uploadUrl)),
        L"upload URL validation should reject userinfo",
        passed,
        failed);
    DebugCheck(
        FAILED(ValidatePreauthenticatedUploadUrl(L"https://sn3302.up.1drv.com/up/session#fragment", FileSystemMicrosoftDriveMode::OneDrivePersonal, uploadUrl)),
        L"upload URL validation should reject fragments",
        passed,
        failed);
}

enum class ContinuationDebugScenario
{
    ApprovedSameOrigin,
    ForeignOrigin,
    PlaintextOrigin,
    Repeated,
};

struct ContinuationDebugContext final
{
    ContinuationDebugScenario scenario = ContinuationDebugScenario::ApprovedSameOrigin;
    unsigned int requestCount          = 0u;
};

[[nodiscard]] HRESULT ContinuationDebugHook(void* cookie,
                                            std::wstring_view method,
                                            [[maybe_unused]] std::wstring_view url,
                                            [[maybe_unused]] std::span<const HttpHeader> headers,
                                            [[maybe_unused]] std::string_view bodyUtf8,
                                            [[maybe_unused]] bool allowRetry,
                                            HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<ContinuationDebugContext*>(cookie);
    if (context == nullptr || ! OrdinalString::EqualsNoCase(method, L"GET"))
    {
        return E_UNEXPECTED;
    }

    ++context->requestCount;
    responseOut.statusCode = 200u;
    if (context->requestCount == 1u)
    {
        std::string_view nextLink;
        switch (context->scenario)
        {
            case ContinuationDebugScenario::ApprovedSameOrigin:
            case ContinuationDebugScenario::Repeated: nextLink = "https://graph.microsoft.com/v1.0/drives/debug/root/children?$skiptoken=page-two"; break;
            case ContinuationDebugScenario::ForeignOrigin: nextLink = "https://foreign.example/v1.0/drives/debug/root/children?$skiptoken=stolen"; break;
            case ContinuationDebugScenario::PlaintextOrigin: nextLink = "http://graph.microsoft.com/v1.0/drives/debug/root/children?$skiptoken=stolen"; break;
        }
        responseOut.body = std::format(R"json({{"value":[],"@odata.nextLink":"{}"}})json", nextLink);
        return S_OK;
    }

    responseOut.body = context->scenario == ContinuationDebugScenario::Repeated
                           ? R"json({"value":[],"@odata.nextLink":"https://graph.microsoft.com/v1.0/drives/debug/root/children?$skiptoken=page-two"})json"
                           : R"json({"value":[]})json";
    return S_OK;
}

void RunDebugContinuationBoundarySelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"continuation boundary test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }
    const DriveContext driveContext = MakeDebugDriveContext();
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);

    const auto runScenario = [&](ContinuationDebugScenario scenario, HRESULT expectedHr, unsigned int expectedRequests, std::wstring_view message)
    {
        ContinuationDebugContext context{.scenario = scenario};
        DebugHttpRequestHookScope hook(ContinuationDebugHook, &context);
        std::vector<FilesInformationMicrosoftDrive::Entry> entries;
        const HRESULT hr = ListDirectory(*fs, driveContext, L"/", entries);
        DebugCheck(hr == expectedHr && context.requestCount == expectedRequests, message.data(), passed, failed);
    };

    runScenario(ContinuationDebugScenario::ApprovedSameOrigin, S_OK, 2u, L"approved same-origin Graph pagination should issue the second request");
    runScenario(ContinuationDebugScenario::ForeignOrigin,
                HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED),
                1u,
                L"foreign Graph continuation should fail before a second request");
    runScenario(ContinuationDebugScenario::PlaintextOrigin,
                HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED),
                1u,
                L"plaintext Graph continuation should fail before a second request");
    runScenario(
        ContinuationDebugScenario::Repeated, HRESULT_FROM_WIN32(ERROR_INVALID_DATA), 2u, L"repeated Graph continuation should fail before a third request");
}

struct CredentialDiagnosticDebugContext final
{
    unsigned int requestCount = 0u;
    std::wstring captured;
};

[[nodiscard]] HRESULT CredentialDiagnosticFailureHook(void* cookie,
                                                      [[maybe_unused]] std::wstring_view method,
                                                      [[maybe_unused]] std::wstring_view url,
                                                      [[maybe_unused]] std::span<const HttpHeader> headers,
                                                      [[maybe_unused]] std::string_view bodyUtf8,
                                                      [[maybe_unused]] bool allowRetry,
                                                      [[maybe_unused]] HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<CredentialDiagnosticDebugContext*>(cookie);
    if (context == nullptr)
    {
        return E_POINTER;
    }
    ++context->requestCount;
    return HRESULT_FROM_WIN32(ERROR_WINHTTP_CANNOT_CONNECT);
}

void CredentialDiagnosticCapture(void* cookie, std::wstring_view diagnostic) noexcept
{
    auto* context = static_cast<CredentialDiagnosticDebugContext*>(cookie);
    if (context)
    {
        context->captured.append(diagnostic);
        context->captured.push_back(L'\n');
    }
}

void RunDebugCredentialDiagnosticRedactionSelfTest(unsigned int& passed, unsigned int& failed)
{
    constexpr char kBearerSentinel[]            = "OBSERVATORY_BEARER_SENTINEL";
    constexpr std::wstring_view kGraphSentinel  = L"OBSERVATORY_GRAPH_QUERY_SENTINEL";
    constexpr std::wstring_view kUploadSentinel = L"OBSERVATORY_UPLOAD_QUERY_SENTINEL";
    CredentialDiagnosticDebugContext context{};
    DebugHttpRequestHookScope requestHook(CredentialDiagnosticFailureHook, &context);
    DebugHttpDiagnosticHookScope diagnosticHook(CredentialDiagnosticCapture, &context);

    FileSystemMicrosoftDrive::Settings settings{};
    HttpResponse response{};
    const std::wstring graphUrl = std::format(L"https://graph.microsoft.com/v1.0/me/drive?$skiptoken={}", kGraphSentinel);
    HRESULT hr                  = SendAuthenticatedGraphHttpRequest(settings, L"GET", graphUrl, kBearerSentinel, {}, nullptr, 0u, nullptr, false, response);
    DebugCheck(FAILED(hr), L"injected authorized Graph transport failure should propagate", passed, failed);

    ValidatedPreauthenticatedUploadUrl uploadUrl{};
    const std::wstring rawUploadUrl = std::format(L"https://my.microsoftpersonalcontent.com/personal/fixture/_api/upload?auth={}", kUploadSentinel);
    hr                              = ValidatePreauthenticatedUploadUrl(rawUploadUrl, FileSystemMicrosoftDriveMode::OneDrivePersonal, uploadUrl);
    if (SUCCEEDED(hr))
    {
        hr = SendPreauthenticatedUploadRequest(settings, L"PUT", uploadUrl, {}, nullptr, 0u, false, response);
    }
    DebugCheck(FAILED(hr), L"injected preauthenticated upload transport failure should propagate", passed, failed);
    DebugCheck(context.requestCount == 2u, L"diagnostic redaction test should inject both transport failures", passed, failed);
    DebugCheck(context.captured.find(Utf16FromUtf8(kBearerSentinel)) == std::wstring::npos,
               L"captured diagnostics must not contain the bearer sentinel",
               passed,
               failed);
    DebugCheck(context.captured.find(kGraphSentinel) == std::wstring::npos && context.captured.find(kUploadSentinel) == std::wstring::npos,
               L"captured diagnostics must not contain Graph or upload-session query sentinels",
               passed,
               failed);
    DebugCheck(context.captured.find(L"https/graph-api") != std::wstring::npos && context.captured.find(L"https/preauthenticated-upload") != std::wstring::npos,
               L"captured diagnostics should retain only the redacted request target classes",
               passed,
               failed);
}

struct RangedVersionSwapDebugContext final
{
    unsigned int rangeRequests     = 0u;
    bool allRangesPinned           = true;
    bool firstRangeMatchesEightMiB = true;
};

[[nodiscard]] HRESULT RangedVersionSwapDebugHook(void* cookie,
                                                 std::wstring_view method,
                                                 std::wstring_view url,
                                                 std::span<const HttpHeader> headers,
                                                 [[maybe_unused]] std::string_view bodyUtf8,
                                                 [[maybe_unused]] bool allowRetry,
                                                 HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<RangedVersionSwapDebugContext*>(cookie);
    if (context == nullptr)
    {
        return E_POINTER;
    }

    if (url.find(L"graph.microsoft.com") != std::wstring_view::npos)
    {
        responseOut.statusCode = 200u;
        responseOut.body =
            R"json({"id":"swap","name":"swap.bin","size":8650752,"eTag":"\"v1\"","@microsoft.graph.downloadUrl":"https://download.test/swap","file":{}})json";
        return S_OK;
    }

    if (! OrdinalString::EqualsNoCase(method, L"GET") || url != L"https://download.test/swap")
    {
        return E_UNEXPECTED;
    }

    ++context->rangeRequests;
    context->allRangesPinned = context->allRangesPinned && FindDebugHeader(headers, L"If-Match") == L"\"v1\"";
    if (context->rangeRequests == 1u)
    {
        context->firstRangeMatchesEightMiB = FindDebugHeader(headers, L"Range") == L"bytes=0-8388607";
        responseOut.statusCode             = 206u;
        responseOut.body.assign(8u * 1024u * 1024u, 'A');
        responseOut.contentLength = L"8388608";
        responseOut.contentRange  = L"bytes 0-8388607/8650752";
    }
    else
    {
        responseOut.statusCode = 412u;
        responseOut.body       = R"json({"error":{"code":"preconditionFailed"}})json";
    }
    return S_OK;
}

void RunDebugRangedReaderPinsVersionSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"ranged-reader version test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    RangedVersionSwapDebugContext context{};
    DebugHttpRequestHookScope hook(RangedVersionSwapDebugHook, &context);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope syntheticContext(g_debugMicrosoftDriveUseSyntheticContextForSelfTest, true);

    wil::com_ptr<IFileReader> reader;
    HRESULT hr = fs->CreateFileReader(L"/@conn:microsoft-drive-selftest/swap.bin", reader.addressof());
    DebugCheck(SUCCEEDED(hr) && reader, L"ranged-reader version test should create a reader", passed, failed);
    if (FAILED(hr) || ! reader)
    {
        return;
    }

    std::vector<std::byte> buffer(8u * 1024u * 1024u);
    unsigned long bytesRead = 0u;
    hr                      = reader->Read(buffer.data(), static_cast<unsigned long>(buffer.size()), &bytesRead);
    DebugCheck(SUCCEEDED(hr) && bytesRead == buffer.size(), L"one 8 MiB pinned range should satisfy the bridge-sized read", passed, failed);
    DebugCheck(context.firstRangeMatchesEightMiB, L"8 MiB reader request should issue one matching range GET", passed, failed);
    buffer.resize(256u * 1024u);
    hr = reader->Read(buffer.data(), static_cast<unsigned long>(buffer.size()), &bytesRead);
    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_REVISION_MISMATCH), L"same-size version swap should fail the second range closed", passed, failed);
    DebugCheck(context.rangeRequests == 2u, L"version-swap test should issue exactly two range requests", passed, failed);
    DebugCheck(context.allRangesPinned, L"every Microsoft Drive range request should carry the metadata ETag precondition", passed, failed);
}

void RunDebugRangedResponseAndSeekSelfTest(unsigned int& passed, unsigned int& failed)
{
    HttpResponse response{};
    response.statusCode = 206u;
    response.body.assign(4u, 'x');
    response.contentLength = L"4";
    response.contentRange  = L"bytes 8-11/20";
    DebugCheck(
        ValidateRangedDownloadResponse(response, 8u, 4u, 20u) == S_OK, L"ranged response validator should accept the exact requested interval", passed, failed);

    response.contentRange.clear();
    DebugCheck(ValidateRangedDownloadResponse(response, 8u, 4u, 20u) == HRESULT_FROM_WIN32(ERROR_INVALID_DATA),
               L"ranged response validator should reject missing Content-Range",
               passed,
               failed);
    response.contentRange = L"bytes malformed";
    DebugCheck(ValidateRangedDownloadResponse(response, 8u, 4u, 20u) == HRESULT_FROM_WIN32(ERROR_INVALID_DATA),
               L"ranged response validator should reject malformed Content-Range",
               passed,
               failed);
    response.contentRange = L"bytes 9-12/20";
    DebugCheck(ValidateRangedDownloadResponse(response, 8u, 4u, 20u) == HRESULT_FROM_WIN32(ERROR_INVALID_DATA),
               L"ranged response validator should reject a shifted interval",
               passed,
               failed);
    response.contentRange = L"bytes 8-11/20";
    response.body.resize(3u);
    DebugCheck(ValidateRangedDownloadResponse(response, 8u, 4u, 20u) == HRESULT_FROM_WIN32(ERROR_READ_FAULT),
               L"ranged response validator should reject a truncated body",
               passed,
               failed);
    response.body.resize(5u);
    DebugCheck(ValidateRangedDownloadResponse(response, 8u, 4u, 20u) == HRESULT_FROM_WIN32(ERROR_READ_FAULT),
               L"ranged response validator should reject an oversized body",
               passed,
               failed);
    response.body.resize(4u);
    response.contentLength = L"5";
    DebugCheck(ValidateRangedDownloadResponse(response, 8u, 4u, 20u) == HRESULT_FROM_WIN32(ERROR_READ_FAULT),
               L"ranged response validator should reject inconsistent Content-Length",
               passed,
               failed);

    uint64_t result = 0u;
    DebugCheck(AddSeekOffset((std::numeric_limits<uint64_t>::max)(), 0, result) == S_OK && result == (std::numeric_limits<uint64_t>::max)(),
               L"seek arithmetic should retain bases above INT64_MAX",
               passed,
               failed);
    DebugCheck(AddSeekOffset((std::numeric_limits<uint64_t>::max)(), 1, result) == HRESULT_FROM_WIN32(ERROR_ARITHMETIC_OVERFLOW),
               L"seek arithmetic should reject positive overflow",
               passed,
               failed);
    DebugCheck(AddSeekOffset(static_cast<uint64_t>((std::numeric_limits<__int64>::max)()), (std::numeric_limits<__int64>::min)(), result) ==
                   HRESULT_FROM_WIN32(ERROR_NEGATIVE_SEEK),
               L"seek arithmetic should handle INT64_MIN without signed overflow",
               passed,
               failed);
    DebugCheck(AddSeekOffset(1u, -1, result) == S_OK && result == 0u, L"seek arithmetic should accept the exact zero boundary", passed, failed);
}

struct StreamingUploadDebugContext final
{
    uint64_t expectedBytes        = 0u;
    uint64_t receivedBytes        = 0u;
    unsigned int uploadPuts       = 0u;
    unsigned int publishingPuts   = 0u;
    unsigned int cancelDeletes    = 0u;
    DWORD finalStatus             = 201u;
    bool validRanges              = true;
    bool publishingRetryAllowed   = false;
    bool losePublicationReply     = false;
    bool invalidNextExpectedRange = false;
    bool omitPublishedSize        = false;
    std::optional<uint64_t> publishedSize;
    bool omitOccupantETag        = false;
    unsigned int sessionsCreated = 0u;
};

class CanceledUploadControl final : public IFileSystemOperationControl
{
public:
    HRESULT STDMETHODCALLTYPE FileSystemShouldAbort(BOOL* abort, void*) noexcept override
    {
        if (abort == nullptr)
            return E_POINTER;
        *abort = TRUE;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemGetDiscoveryMode(FileSystemDiscoveryMode* mode, void*) noexcept override
    {
        if (mode == nullptr)
            return E_POINTER;
        *mode = FILESYSTEM_DISCOVERY_AHEAD;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemReportDiscoveryProgress(const FileSystemDiscoveryProgress*, void*) noexcept override
    {
        return S_OK;
    }
};

[[nodiscard]] HRESULT StreamingUploadDebugHook(void* cookie,
                                               std::wstring_view method,
                                               std::wstring_view url,
                                               std::span<const HttpHeader> headers,
                                               std::string_view bodyUtf8,
                                               bool allowRetry,
                                               HttpResponse& responseOut) noexcept
{
    auto* context = static_cast<StreamingUploadDebugContext*>(cookie);
    if (context == nullptr)
    {
        return E_POINTER;
    }

    if (context->omitOccupantETag && OrdinalString::EqualsNoCase(method, L"GET"))
    {
        responseOut.statusCode = 200u;
        responseOut.body       = R"json({"id":"replacement","size":4,"lastModifiedDateTime":"2024-01-02T03:04:05Z","file":{}})json";
        return S_OK;
    }
    if (OrdinalString::EqualsNoCase(method, L"POST") && url.find(L"createUploadSession") != std::wstring_view::npos)
    {
        ++context->sessionsCreated;
        responseOut.statusCode = 200u;
        responseOut.body       = R"json({"uploadUrl":"https://my.microsoftpersonalcontent.com/personal/fixture/_api/upload?opaque=streaming-selftest"})json";
        return S_OK;
    }
    if (OrdinalString::EqualsNoCase(method, L"DELETE") &&
        url == L"https://my.microsoftpersonalcontent.com/personal/fixture/_api/upload?opaque=streaming-selftest")
    {
        ++context->cancelDeletes;
        responseOut.statusCode = 204u;
        return S_OK;
    }
    const auto publish = [&]() noexcept -> HRESULT
    {
        ++context->publishingPuts;
        context->publishingRetryAllowed = context->publishingRetryAllowed || allowRetry;
        if (context->losePublicationReply)
            return HRESULT_FROM_WIN32(ERROR_WINHTTP_CONNECTION_ERROR);
        responseOut.statusCode = context->finalStatus;
        responseOut.body       = context->omitPublishedSize
                                     ? R"json({"id":"uploaded"})json"
                                     : std::format(R"json({{"id":"uploaded","size":{}}})json", context->publishedSize.value_or(context->expectedBytes));
        if (context->finalStatus == 202u && context->expectedBytes != 0u)
            responseOut.body = std::format(R"json({{"nextExpectedRanges":["{}-"]}})json", context->expectedBytes - 1u);
        return S_OK;
    };
    if (OrdinalString::EqualsNoCase(method, L"PUT") && url.ends_with(L":/content"))
        return publish();
    if (! OrdinalString::EqualsNoCase(method, L"PUT") ||
        url != L"https://my.microsoftpersonalcontent.com/personal/fixture/_api/upload?opaque=streaming-selftest")
    {
        return E_UNEXPECTED;
    }

    const uint64_t start             = context->receivedBytes;
    const uint64_t end               = start + bodyUtf8.size() - 1u;
    const std::wstring expectedRange = std::format(L"bytes {}-{}/{}", start, end, context->expectedBytes);
    context->validRanges             = context->validRanges && FindDebugHeader(headers, L"Content-Range") == expectedRange;
    context->receivedBytes += bodyUtf8.size();
    ++context->uploadPuts;
    if (context->receivedBytes == context->expectedBytes)
        return publish();
    responseOut.statusCode    = 202u;
    const uint64_t nextOffset = context->invalidNextExpectedRange ? context->expectedBytes - 1u : context->receivedBytes;
    responseOut.body          = std::format(R"json({{"nextExpectedRanges":["{}-"]}})json", nextOffset);
    return S_OK;
}

void RunDebugWriterStreamsBeforeCommitSelfTest(unsigned int& passed, unsigned int& failed)
{
    wil::com_ptr<FileSystemMicrosoftDrive> fs = MakeDebugFileSystem();
    if (! DebugCheck(static_cast<bool>(fs), L"streaming-writer test should allocate Microsoft Drive instance", passed, failed))
    {
        return;
    }

    const uint64_t chunkBytes = ComputeUploadChunkSizeBytes(fs->SnapshotSettings());
    StreamingUploadDebugContext context{.expectedBytes = chunkBytes + 100u};
    DebugHttpRequestHookScope hook(StreamingUploadDebugHook, &context);
    DebugFlagScope tokenBypass(g_debugMicrosoftDriveBypassAccessTokenForSelfTest, true);
    DebugFlagScope syntheticContext(g_debugMicrosoftDriveUseSyntheticContextForSelfTest, true);

    wil::com_ptr<IFileWriter> writer;
    HRESULT hr = fs->CreateFileWriter(L"/@conn:microsoft-drive-selftest/streamed.bin", FILESYSTEM_FLAG_ALLOW_OVERWRITE, writer.addressof());
    DebugCheck(SUCCEEDED(hr) && writer, L"streaming-writer test should create a writer", passed, failed);
    if (FAILED(hr) || ! writer)
    {
        return;
    }

    wil::com_ptr<IFileWriterExpectedSize> expectedSizeWriter;
    hr = writer->QueryInterface(IID_PPV_ARGS(expectedSizeWriter.addressof()));
    DebugCheck(SUCCEEDED(hr) && expectedSizeWriter, L"Microsoft Drive writer should expose the expected-size streaming contract", passed, failed);
    if (FAILED(hr) || ! expectedSizeWriter)
    {
        return;
    }

    wil::com_ptr<IFileWriterCommitSizeProof> commitSizeProof;
    hr = writer->QueryInterface(IID_PPV_ARGS(commitSizeProof.addressof()));
    DebugCheck(SUCCEEDED(hr) && commitSizeProof, L"Microsoft Drive writer should expose the committed-size proof contract", passed, failed);
    uint64_t committedSize = 0u;
    DebugCheck(commitSizeProof && commitSizeProof->GetCommittedSize(&committedSize) == HRESULT_FROM_WIN32(ERROR_INVALID_STATE),
               L"Microsoft Drive committed-size proof should reject queries before Commit",
               passed,
               failed);

    hr = expectedSizeWriter->SetExpectedSize(context.expectedBytes);
    DebugCheck(SUCCEEDED(hr), L"streaming writer should accept the final size before the first Write", passed, failed);

    std::vector<std::byte> chunk(static_cast<size_t>(chunkBytes), std::byte{0x5a});
    unsigned long written = 0u;
    hr                    = writer->Write(chunk.data(), static_cast<unsigned long>(chunk.size()), &written);
    DebugCheck(SUCCEEDED(hr) && written == chunk.size(), L"streaming writer should accept and upload the first aligned chunk", passed, failed);
    DebugCheck(context.uploadPuts == 1u, L"Microsoft Drive upload must start during Write, before Commit", passed, failed);

    const std::array<std::byte, 100> tail{};
    hr = writer->Write(tail.data(), static_cast<unsigned long>(tail.size()), &written);
    DebugCheck(SUCCEEDED(hr) && written == tail.size() && context.publishingPuts == 0u,
               L"streaming writer should hold the short final fragment until Commit",
               passed,
               failed);
    const unsigned int putsBeforeCommit = context.uploadPuts;
    hr                                  = writer->Commit();
    DebugCheck(SUCCEEDED(hr), L"streaming writer Commit should publish the buffered final fragment", passed, failed);
    DebugCheck(writer->Commit() == S_OK && context.uploadPuts == putsBeforeCommit + 1u && context.publishingPuts == 1u && ! context.publishingRetryAllowed,
               L"streaming writer Commit should send the final fragment once without replaying prior bytes",
               passed,
               failed);
    DebugCheck(context.receivedBytes == context.expectedBytes && context.validRanges,
               L"streaming upload should send every byte once with contiguous Content-Range values",
               passed,
               failed);
    committedSize = 0u;
    DebugCheck(commitSizeProof && SUCCEEDED(commitSizeProof->GetCommittedSize(&committedSize)) && committedSize == context.expectedBytes,
               L"Microsoft Drive committed-size proof should return the exact successful Commit byte count",
               passed,
               failed);

    commitSizeProof.reset();
    writer.reset();
    DebugCheck(context.cancelDeletes == 0u, L"committed streaming upload should not cancel its completed session", passed, failed);

    context.expectedBytes            = chunkBytes + 100u;
    context.receivedBytes            = 0u;
    context.uploadPuts               = 0u;
    context.invalidNextExpectedRange = true;
    wil::com_ptr<IFileWriter> invalidRangeWriter;
    hr = fs->CreateFileWriter(L"/@conn:microsoft-drive-selftest/invalid-range.bin", FILESYSTEM_FLAG_ALLOW_OVERWRITE, invalidRangeWriter.addressof());
    wil::com_ptr<IFileWriterExpectedSize> invalidRangeExpectedSize;
    if (SUCCEEDED(hr) && invalidRangeWriter)
    {
        hr = invalidRangeWriter->QueryInterface(IID_PPV_ARGS(invalidRangeExpectedSize.addressof()));
    }
    if (SUCCEEDED(hr) && invalidRangeExpectedSize)
    {
        hr = invalidRangeExpectedSize->SetExpectedSize(context.expectedBytes);
    }
    written = 0u;
    if (SUCCEEDED(hr) && invalidRangeWriter)
    {
        hr = invalidRangeWriter->Write(chunk.data(), static_cast<unsigned long>(chunk.size()), &written);
    }
    DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_INVALID_DATA), L"streaming upload should reject nextExpectedRanges beyond the submitted chunk", passed, failed);
    invalidRangeExpectedSize.reset();
    invalidRangeWriter.reset();
    context.invalidNextExpectedRange = false;
    context.receivedBytes            = 0u;
    context.uploadPuts               = 0u;
    context.cancelDeletes            = 0u;

    wil::com_ptr<IFileWriter> abandonedWriter;
    written = 0u;
    hr      = fs->CreateFileWriter(L"/@conn:microsoft-drive-selftest/abandoned.bin", FILESYSTEM_FLAG_ALLOW_OVERWRITE, abandonedWriter.addressof());
    wil::com_ptr<IFileWriterExpectedSize> abandonedExpectedSize;
    if (SUCCEEDED(hr) && abandonedWriter)
    {
        hr = abandonedWriter->QueryInterface(IID_PPV_ARGS(abandonedExpectedSize.addressof()));
    }
    if (SUCCEEDED(hr) && abandonedExpectedSize)
    {
        hr = abandonedExpectedSize->SetExpectedSize(chunkBytes + 200u);
    }
    if (SUCCEEDED(hr) && abandonedWriter)
    {
        hr = abandonedWriter->Write(tail.data(), static_cast<unsigned long>(tail.size()), &written);
    }
    DebugCheck(SUCCEEDED(hr) && abandonedWriter && abandonedExpectedSize && written == tail.size(),
               L"abandoned streaming upload should initialize and buffer a partial session",
               passed,
               failed);
    abandonedExpectedSize.reset();
    abandonedWriter.reset();
    DebugCheck(context.cancelDeletes == 1u, L"releasing an uncommitted streaming writer should cancel its upload session", passed, failed);

    const auto createWriter = [&](uint64_t size) noexcept
    {
        wil::com_ptr<IFileWriter> candidate;
        wil::com_ptr<IFileWriterExpectedSize> expected;
        if (FAILED(fs->CreateFileWriter(L"/@conn:microsoft-drive-selftest/finalization.bin", FILESYSTEM_FLAG_ALLOW_OVERWRITE, candidate.put())) ||
            ! candidate || FAILED(candidate->QueryInterface(IID_PPV_ARGS(expected.put()))) || ! expected || FAILED(expected->SetExpectedSize(size)))
            candidate.reset();
        return candidate;
    };
    for (const uint64_t size : {uint64_t{0u}, chunkBytes})
    {
        for (const bool extra : {false, true})
        {
            context = {.expectedBytes = size};
            writer  = createWriter(size);
            if (! DebugCheck(writer && writer->Write(chunk.data(), static_cast<unsigned long>(size), &written) == S_OK && written == size &&
                                 context.publishingPuts == 0u && context.uploadPuts == 0u,
                             L"zero-length and exact-chunk input must remain private before Commit",
                             passed,
                             failed))
                return;
            if (extra)
            {
                hr = writer->Write(chunk.data(), 1u, &written);
                DebugCheck(hr == HRESULT_FROM_WIN32(ERROR_INVALID_DATA) && written == 0u && writer->Commit() == hr && context.publishingPuts == 0u,
                           L"extra bytes must fail immediately and leave no eligible publication",
                           passed,
                           failed);
            }
            else
            {
                DebugCheck(writer->Commit() == S_OK && writer->Commit() == S_OK && context.publishingPuts == 1u && ! context.publishingRetryAllowed,
                           L"zero-length and exact-chunk input must each publish once during Commit",
                           passed,
                           failed);
            }
            writer.reset();
            DebugCheck(context.cancelDeletes == (extra && size != 0u ? 1u : 0u), L"an overrun should cancel only an existing private session", passed, failed);
        }
    }

    context = {.expectedBytes = chunkBytes};
    writer  = createWriter(chunkBytes);
    if (! DebugCheck(writer && writer->Write(tail.data(), static_cast<unsigned long>(tail.size()), &written) == S_OK &&
                         writer->Commit() == HRESULT_FROM_WIN32(ERROR_HANDLE_EOF) && context.publishingPuts == 0u,
                     L"Commit must reject a short declared stream before sending its final fragment",
                     passed,
                     failed))
        return;
    writer.reset();
    DebugCheck(context.cancelDeletes == 1u, L"short input should discard its private session", passed, failed);

    context = {.expectedBytes = chunkBytes};
    writer  = createWriter(chunkBytes);
    if (! DebugCheck(writer && writer->Write(chunk.data(), static_cast<unsigned long>(chunk.size()), &written) == S_OK,
                     L"cancel fixture must stage its exact final fragment",
                     passed,
                     failed))
        return;
    {
        CanceledUploadControl control;
        FileSystemOptions options{};
        options.sizeBytes        = sizeof(options);
        options.operationControl = &control;
        const GraphOperationOptionsScope canceled(&options);
        DebugCheck(writer->Commit() == HRESULT_FROM_WIN32(ERROR_CANCELLED) && context.publishingPuts == 0u,
                   L"cancel before final dispatch must leave the object unpublished",
                   passed,
                   failed);
        writer.reset();
    }
    DebugCheck(context.cancelDeletes == 1u, L"cancel before final dispatch should discard the private session", passed, failed);

    for (const DWORD finalStatus : {0u, 202u, 404u, 412u, 422u, 423u, 429u, 503u, 507u})
    {
        context = {.expectedBytes = chunkBytes, .finalStatus = finalStatus, .losePublicationReply = finalStatus == 0u};
        writer  = createWriter(chunkBytes);
        if (! DebugCheck(writer && writer->Write(chunk.data(), static_cast<unsigned long>(chunk.size()), &written) == S_OK,
                         L"final status fixture must stage its exact final fragment",
                         passed,
                         failed))
            return;
        const bool definiteHttpRefusal = finalStatus == 404u || finalStatus == 412u || finalStatus == 422u || finalStatus == 423u || finalStatus == 507u;
        const bool unpublished         = finalStatus == 202u || definiteHttpRefusal;
        const HRESULT expected         = finalStatus == 202u   ? HRESULT_FROM_WIN32(ERROR_HANDLE_EOF)
                                         : definiteHttpRefusal ? HresultFromGraphError(finalStatus, {})
                                                               : HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE);
        DebugCheck(writer->Commit() == expected && writer->Commit() == expected && context.publishingPuts == 1u && ! context.publishingRetryAllowed,
                   L"an incomplete, refused or lost final reply must end publication without retry",
                   passed,
                   failed);
        writer.reset();
        DebugCheck(context.cancelDeletes == (unpublished ? 1u : 0u), L"session cleanup requires a definite unpublished result", passed, failed);
    }

    for (const bool omitSize : {false, true})
    {
        for (const uint64_t expectedBytes : {uint64_t{0u}, chunkBytes})
        {
            context = {.expectedBytes = expectedBytes, .omitPublishedSize = omitSize, .publishedSize = expectedBytes == 0u ? uint64_t{1u} : expectedBytes - 1u};
            writer  = createWriter(expectedBytes);
            if (! DebugCheck(writer && (expectedBytes == 0u || writer->Write(chunk.data(), static_cast<unsigned long>(chunk.size()), &written) == S_OK),
                             L"publication size fixture must supply exactly the expected input",
                             passed,
                             failed))
                return;

            constexpr HRESULT unknown = HRESULT_FROM_WIN32(ERROR_IO_INCOMPLETE);
            wil::com_ptr_nothrow<IFileWriterCommitSizeProof> proof;
            uint64_t committedBytes = UINT64_MAX;
            DebugCheck(writer->Commit() == unknown && writer->Commit() == unknown && context.publishingPuts == 1u && ! context.publishingRetryAllowed &&
                           writer->QueryInterface(IID_PPV_ARGS(proof.put())) == S_OK && proof &&
                           proof->GetCommittedSize(&committedBytes) == HRESULT_FROM_WIN32(ERROR_INVALID_STATE) && committedBytes == 0u,
                       L"a successful HTTP reply with missing or different service size cannot prove a committed write",
                       passed,
                       failed);
            proof.reset();
            writer.reset();
            DebugCheck(context.cancelDeletes == 0u, L"an unproved successful reply must not trigger upload-session cancellation", passed, failed);
        }
    }

    context = {.expectedBytes = chunkBytes, .omitOccupantETag = true};
    writer  = createWriter(chunkBytes);
    wil::com_ptr_nothrow<IFileWriterExpectedReplacement> replacement;
    FileSystemBasicInformation expected{};
    expected.sizeBytes            = sizeof(expected);
    expected.lastWriteTime        = ParseIso8601FileTime(L"2024-01-02T03:04:05Z");
    written                       = 0u;
    BOOL create                   = FALSE;
    BOOL replace                  = TRUE;
    constexpr auto* target        = L"/@conn:microsoft-drive-selftest/finalization.bin";
    constexpr HRESULT unsupported = HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    DebugCheck(fs->SupportsAtomicWriterCommit(target, FILESYSTEM_FLAG_NONE, &create) == S_OK && create == TRUE &&
                   fs->SupportsAtomicWriterCommit(target, FILESYSTEM_FLAG_ALLOW_OVERWRITE, &replace) == S_OK && replace == FALSE && writer &&
                   expected.lastWriteTime > 0 && writer->QueryInterface(IID_PPV_ARGS(replacement.put())) == S_OK && replacement &&
                   replacement->SetExpectedReplacement(&expected) == unsupported &&
                   writer->Write(chunk.data(), static_cast<unsigned long>(chunk.size()), &written) == unsupported && written == 0u &&
                   writer->Commit() == unsupported && context.sessionsCreated == 0u && context.publishingPuts == 0u,
               L"Graph supports exclusive creation but never turns a timestamp approval into an overwrite session",
               passed,
               failed);
}
} // namespace

extern "C" __declspec(dllexport) HRESULT __stdcall RedSalamanderMicrosoftDriveDebugSelfTests(unsigned int* passed, unsigned int* failed)
{
    if (! passed || ! failed)
    {
        return E_POINTER;
    }

    *passed = 0;
    *failed = 0;

    RunDebugMergeDestinationMetadataReuseSelfTest(*passed, *failed);
    RunDebugOverwriteMutationValidationPerfSelfTest(*passed, *failed);
    RunDebugMergeDestinationHintOverwriteSelfTest(*passed, *failed);
    RunDebugMovedAwayOverwriteFailsClosedSelfTest(*passed, *failed);
    RunDebugSamePathOverwriteRacesFailClosedSelfTest(*passed, *failed);
    RunDebugPublicOverwriteEntryPointMatrixSelfTest(*passed, *failed);
    RunDebugParallelPublicOverwriteEntryPointsFailClosedSelfTest(*passed, *failed);
    RunDebugMergeDestinationHintRetryToMissingSelfTest(*passed, *failed);
    RunDebugNestedMergeDestinationHintSelfTest(*passed, *failed);
    RunDebugMergeLateDestinationFailsClosedSelfTest(*passed, *failed);
    RunDebugPatchRetryMergeSelfTest(*passed, *failed);
    RunDebugCaseOnlyRenameSelfTest(*passed, *failed);
    RunDebugPublicRenameReceiptsSelfTest(*passed, *failed);
    RunDebugProbedRenameSelfTest(*passed, *failed);
    RunDebugGraphFailureMappingSelfTest(*passed, *failed);
    RunDebugDeleteThrottleRefusalSelfTest(*passed, *failed);
    RunDebugR0dRecycleDeleteSelfTest(*passed, *failed);
    RunDebugCommittedDeleteUnavailableSelfTest(*passed, *failed);
    RunDebugAmbiguousBackupPatchReconciliationSelfTest(*passed, *failed);
    RunDebugAmbiguousPrimaryPatchReconciliationSelfTest(*passed, *failed);
    RunDebugPreCommitPatchFailureSelfTest(*passed, *failed);
    RunDebugAmbiguousDeleteReconciliationSelfTest(*passed, *failed);
    RunDebugPostCreateReconcileSelfTest(*passed, *failed);
    RunDebugTypeMismatchPartialMergeSelfTest(*passed, *failed);
    RunDebugDescendantMoveGuardSelfTest(*passed, *failed);
    RunDebugParseChildrenSkipsEmptyNameSelfTest(*passed, *failed);
    RunDebugEmptyNameChildBlocksSourceDeleteSelfTest(*passed, *failed);
    RunDebugMergeNeverRecursivelyDeletesSourceFolderSelfTest(*passed, *failed);
    RunDebugMoveRejectsInvalidOptionsSizeSelfTest(*passed, *failed);
    RunDebugNativeOnlyMoveModeSelfTest(*passed, *failed);
    RunDebugDeepMergeIterativeSelfTest(*passed, *failed);
    RunDebugOverwriteBackupCollisionSelfTest(*passed, *failed);
    RunDebugOverwriteCancelRestoresDestinationSelfTest(*passed, *failed);
    RunDebugCommittedMoveCleanupFailureIsWarningSelfTest(*passed, *failed);
    RunDebugCredentialUrlValidationSelfTest(*passed, *failed);
    RunDebugContinuationBoundarySelfTest(*passed, *failed);
    RunDebugCredentialDiagnosticRedactionSelfTest(*passed, *failed);
    RunDebugRangedReaderPinsVersionSelfTest(*passed, *failed);
    RunDebugRangedResponseAndSeekSelfTest(*passed, *failed);
    RunDebugWriterStreamsBeforeCommitSelfTest(*passed, *failed);
    FileSystemMicrosoftDriveSelfTest::RunGraphStalledRequestCancelSelfTests(*passed, *failed);
    FileSystemMicrosoftDriveSelfTest::RunGraphZeroTimestampReplaceSelfTests(*passed, *failed);

    return *failed == 0u ? S_OK : E_FAIL;
}
#endif
