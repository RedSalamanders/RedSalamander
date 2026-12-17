#pragma once

#include <cstdint>
#include <unknwn.h>
#include <wchar.h>

#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>

#ifndef __IFileSystem_FWD_DEFINED__
#define __IFileSystem_FWD_DEFINED__
interface IFileSystem;
#endif

#pragma warning(push)
#pragma warning(disable : 4820) // padding in data structure

// ABI evolution policy for host/plugin interfaces in this file:
// - The current supported boundary is source-tree/release lockstep. Retained IIDs and sizeBytes do not support mixed-release binaries.
// - A same-GUID COM interface has a fixed vtable layout. Do not insert, remove, reorder, or change existing virtual slots.
// - Append-only same-GUID changes are allowed only when old-plugin/new-host compatibility is explicitly covered by a test fixture.
// - If compatibility is not proven, define a new interface IID/name (for example IHostConnections2) and expose it via QueryInterface.
// - New-plugin/old-host compatibility must use QueryInterface for the newer IID instead of assuming appended slots exist on an older host.

// Root host services object (extensible via QueryInterface).
// UUID: {c7191bad-276e-4f7b-91ec-4803315413a7}
interface __declspec(uuid("c7191bad-276e-4f7b-91ec-4803315413a7")) __declspec(novtable) IHost : public IUnknown{};

enum HostAlertScope : uint32_t
{
    HOST_ALERT_SCOPE_PANE_CONTENT = 1, // pane without navigation bar
    HOST_ALERT_SCOPE_PANE         = 2, // pane with navigation bar
    HOST_ALERT_SCOPE_APPLICATION  = 3, // application window
    HOST_ALERT_SCOPE_WINDOW       = 4, // specific HWND (request.targetWindow)
};

// Non-null pane-routing cookies for HOST_ALERT_SCOPE_PANE_CONTENT / HOST_ALERT_SCOPE_PANE.
// nullptr preserves legacy focused-pane routing.
enum HostPaneCookie : uintptr_t
{
    HOST_PANE_COOKIE_LEFT  = 1,
    HOST_PANE_COOKIE_RIGHT = 2,
};

enum HostAlertModality : uint32_t
{
    HOST_ALERT_MODELESS = 1,
    HOST_ALERT_MODAL    = 2,
};

enum HostAlertSeverity : uint32_t
{
    HOST_ALERT_ERROR   = 1,
    HOST_ALERT_WARNING = 2,
    HOST_ALERT_INFO    = 3,
    HOST_ALERT_BUSY    = 4,
};

struct HostAlertRequest
{
    uint32_t sizeBytes; // Caller-provided byte size; unknown tail fields are ignored.

    HostAlertScope scope;
    HostAlertModality modality;
    HostAlertSeverity severity;

    // Used only when scope == HOST_ALERT_SCOPE_WINDOW.
    HWND targetWindow;

    // Strings are UTF-16, NUL-terminated, caller-owned, and only valid for the duration of the call.
    const wchar_t* title;   // optional (nullptr/empty allowed)
    const wchar_t* message; // required for user-visible alerts

    // If FALSE, the host does not expose a close “X” and does not dismiss the alert on Esc.
    // Typical use: fatal errors that require navigation away, or busy states.
    BOOL closable;

    uint32_t reserved[8];
};

// UUID: {06da0f05-fe31-4273-9029-22037e3b1ea8}
interface __declspec(uuid("06da0f05-fe31-4273-9029-22037e3b1ea8")) __declspec(novtable) IHostAlerts : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE ShowAlert(const HostAlertRequest* request, void* cookie) noexcept = 0;
    virtual HRESULT STDMETHODCALLTYPE ClearAlert(HostAlertScope scope, void* cookie) noexcept           = 0;
};

enum HostPromptButtons : uint32_t
{
    HOST_PROMPT_BUTTONS_OK            = 1,
    HOST_PROMPT_BUTTONS_OK_CANCEL     = 2,
    HOST_PROMPT_BUTTONS_YES_NO        = 3,
    HOST_PROMPT_BUTTONS_YES_NO_CANCEL = 4,
};

// Result values intentionally match Win32 MessageBox IDs (IDOK/IDCANCEL/IDYES/IDNO).
enum HostPromptResult : uint32_t
{
    HOST_PROMPT_RESULT_NONE   = 0,
    HOST_PROMPT_RESULT_OK     = 1, // IDOK
    HOST_PROMPT_RESULT_CANCEL = 2, // IDCANCEL
    HOST_PROMPT_RESULT_YES    = 6, // IDYES
    HOST_PROMPT_RESULT_NO     = 7, // IDNO
};

// Optional semantic presentation for prompts whose affirmative action is a
// file operation. The host keeps the standard result/button ABI while using an
// operation-specific icon, palette, title fallback, and affirmative label.
enum HostPromptPresentation : uint32_t
{
    HOST_PROMPT_PRESENTATION_DEFAULT        = 0,
    HOST_PROMPT_PRESENTATION_COPY           = 1,
    HOST_PROMPT_PRESENTATION_MOVE           = 2,
    HOST_PROMPT_PRESENTATION_DELETE         = 3,
    HOST_PROMPT_PRESENTATION_ARTIFACT_TOUCH = 4,
    // Host-internal fail-closed answer of the possible-artifact touch guard. Labels: YES "Retry";
    // OK, or NO together with YES and CANCEL, "Open location in File Explorer"; CANCEL, OK alone, or NO
    // without CANCEL, "Close". No result grants a receipt.
    HOST_PROMPT_PRESENTATION_ARTIFACT_BLOCKED = 5,
    HOST_PROMPT_PRESENTATION_RECYCLE          = 6,
    HOST_PROMPT_PRESENTATION_MOVE_CONTINUE    = 7,
};

enum HostFileOperationLinkPolicy : uint32_t
{
    HOST_FILE_OPERATION_LINK_PRESERVE = 0,
    HOST_FILE_OPERATION_LINK_SKIP     = 1,
};

enum HostFileOperationExecutionMode : uint32_t
{
    HOST_FILE_OPERATION_EXECUTION_QUEUE    = 0,
    HOST_FILE_OPERATION_EXECUTION_PARALLEL = 1,
};

enum HostFileOperationVerificationAvailability : uint32_t
{
    HOST_FILE_OPERATION_VERIFICATION_SUPPORTED              = 0,
    HOST_FILE_OPERATION_VERIFICATION_UNSUPPORTED            = 1,
    HOST_FILE_OPERATION_VERIFICATION_CHECK_DURING_OPERATION = 2,
    HOST_FILE_OPERATION_VERIFICATION_NOT_APPLICABLE         = 3,
};

// Zero keeps the row hidden for callers that do not consume task collision rules.
enum HostFileOperationCollisionPolicy : uint32_t
{
    HOST_FILE_OPERATION_COLLISION_UNSPECIFIED   = 0,
    HOST_FILE_OPERATION_COLLISION_ASK           = 1,
    HOST_FILE_OPERATION_COLLISION_SKIP          = 2,
    HOST_FILE_OPERATION_COLLISION_KEEP_BOTH     = 3,
    HOST_FILE_OPERATION_COLLISION_REPLACE_OLDER = 4,
};

// Optional, operation-specific confirmation state. The caller owns this
// structure for the synchronous ShowPrompt call. The host writes accepted
// values back only when the affirmative prompt action is chosen.
struct HostFileOperationPromptOptions
{
    uint32_t sizeBytes;
    HostFileOperationLinkPolicy linkPolicy;
    uint32_t verifyAfterCopy;
    HostFileOperationExecutionMode executionMode;
    uint32_t clipboardMoveConsumesCutList;
    uint64_t bandwidthLimitBytesPerSecond; // 0 means unlimited.
    HostFileOperationVerificationAvailability verificationAvailability;
    HostFileOperationCollisionPolicy collisionPolicy; // Former reserved[0]. Affects this task only.
    uint32_t reserved[4];
};

static_assert(sizeof(HostFileOperationPromptOptions) == 56u);

struct HostPromptRequest
{
    uint32_t sizeBytes; // Caller-provided byte size; unknown tail fields are ignored.

    HostAlertScope scope;
    HostAlertSeverity severity;
    HostPromptButtons buttons;

    // Used only when scope == HOST_ALERT_SCOPE_WINDOW.
    HWND targetWindow;

    // Strings are UTF-16, NUL-terminated, caller-owned, and only valid for the duration of the call.
    const wchar_t* title;   // optional (nullptr/empty allowed)
    const wchar_t* message; // required

    // Optional: if set to a value that exists in `buttons`, the host SHOULD default-focus it.
    // Use HOST_PROMPT_RESULT_NONE to indicate no preference.
    HostPromptResult defaultResult;

    // Optional visual/action treatment. Unknown values fall back to DEFAULT.
    HostPromptPresentation presentation;

    // Optional in/out state for COPY and MOVE confirmation. The pointer and
    // pointed-to storage remain caller-owned and valid for this synchronous
    // call, including synchronous cross-thread dispatch to the host UI.
    HostFileOperationPromptOptions* fileOperationOptions;

    uint32_t reserved[5];
};

// UUID: {afb5a715-1110-41f3-b7bb-133d6ca735fd}
interface __declspec(uuid("afb5a715-1110-41f3-b7bb-133d6ca735fd")) __declspec(novtable) IHostPrompts : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE ShowPrompt(const HostPromptRequest* request, void* cookie, HostPromptResult* result) noexcept = 0;
};

enum HostConnectionSecretKind : uint32_t
{
    HOST_CONNECTION_SECRET_PASSWORD            = 1,
    HOST_CONNECTION_SECRET_SSH_KEY_PASSPHRASE  = 2,
    HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN = 3,
};

struct HostConnectionManagerRequest
{
    uint32_t sizeBytes; // Caller-provided byte size; unknown tail fields are ignored.

    // Optional filter: only show connections whose ConnectionProfile.pluginId matches this value.
    // nullptr/empty means "all connections".
    const wchar_t* filterPluginId;

    // Optional owner window for the dialog. If null, the host chooses an appropriate parent.
    HWND ownerWindow;

    uint32_t reserved[8];
};

struct HostConnectionManagerResult
{
    uint32_t sizeBytes; // Caller-provided byte size; unknown tail fields are ignored.

    // On S_OK, the host allocates a NUL-terminated UTF-16 string with CoTaskMemAlloc and stores it here.
    // Callers must free it with CoTaskMemFree().
    // On S_FALSE, this is set to nullptr.
    //
    // This is the unique user-visible connection name (ConnectionProfile.name).
    wchar_t* connectionName;

    uint32_t reserved[8];
};

// Vtable slot order is part of the IHostConnections ABI. Same-GUID edits must follow the ABI evolution policy above.
// UUID: {018b09cf-dd4e-47ac-b013-baef06220cff}
interface __declspec(uuid("018b09cf-dd4e-47ac-b013-baef06220cff")) __declspec(novtable) IHostConnections : public IUnknown
{
    // Shows the Connection Manager dialog and returns the selected connection name.
    // Returns:
    // - S_OK: user selected a connection (result->connectionName is non-null)
    // - S_FALSE: user cancelled (result->connectionName is null)
    virtual HRESULT STDMETHODCALLTYPE ShowConnectionManager(const HostConnectionManagerRequest* request, HostConnectionManagerResult* result) noexcept = 0;

    // Returns a UTF-8 JSON object describing a saved connection (non-secret fields).
    // connectionName is the (case-insensitive) unique ConnectionProfile.name.
    // On success, the host allocates a NUL-terminated UTF-8 string with CoTaskMemAlloc and stores it in *jsonUtf8.
    // Callers must free it with CoTaskMemFree().
    // If the host UI window/owner state is not available, returns HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE).
    virtual HRESULT STDMETHODCALLTYPE GetConnectionJsonUtf8(const wchar_t* connectionName, char** jsonUtf8) noexcept = 0;

    // Returns the requested secret (password/passphrase/refresh-token), optionally protected by Windows Hello (host policy).
    // On success, the host allocates a NUL-terminated UTF-16 string with CoTaskMemAlloc and stores it in *secretOut.
    // Callers must free it with CoTaskMemFree().
    //
    // This function does NOT prompt for secret entry. If the secret is not available (not saved and no session-cached secret),
    // it returns HRESULT_FROM_WIN32(ERROR_NOT_FOUND).
    // If the host UI window/owner state is not available, returns HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE).
    virtual HRESULT STDMETHODCALLTYPE GetConnectionSecret(
        const wchar_t* connectionName, HostConnectionSecretKind kind, HWND ownerWindow, wchar_t** secretOut) noexcept = 0;

    // Prompts the user (themed) for a secret (password/passphrase) and stores it in a per-session in-memory cache keyed
    // by (connectionId, secretKind). The secret is NOT persisted to WinCred.
    // HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN is not promptable.
    //
    // Returns:
    // - S_OK: secretOut is non-null (may be empty for SSH key passphrase to indicate "no passphrase")
    // - S_FALSE: user cancelled (secretOut is null)
    //
    // Only password/passphrase secret kinds are promptable.
    virtual HRESULT STDMETHODCALLTYPE PromptForConnectionSecret(
        const wchar_t* connectionName, HostConnectionSecretKind kind, HWND ownerWindow, wchar_t** secretOut) noexcept = 0;

    // Clears any per-session cached secret for this connection (does not modify WinCred).
    // If the host UI window/owner state is not available, returns HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE).
    virtual HRESULT STDMETHODCALLTYPE ClearCachedConnectionSecret(const wchar_t* connectionName, HostConnectionSecretKind kind) noexcept = 0;

    // FTP-only: if a server rejects anonymous login, the plugin may ask the host to:
    // - prompt the user for credentials,
    // - persistently flip the profile to authMode=password + update userName,
    // - keep the password session-only (unless the user later saves it via Connection Manager).
    //
    // Returns:
    // - S_OK: profile updated and a session password is available
    // - S_FALSE: user cancelled
    virtual HRESULT STDMETHODCALLTYPE UpgradeFtpAnonymousToPassword(const wchar_t* connectionName, HWND ownerWindow) noexcept = 0;

    // Stores a secret for a saved connection.
    //
    // - persist == TRUE: persist to WinCred when supported by the host/profile.
    // - persist == FALSE: keep it in the host's per-session in-memory cache only.
    //
    // For persist == TRUE, durable WinCred save/delete succeeds before the host exposes the new session value.
    // secret must be non-null. An empty string clears the session value and, when persist == TRUE, deletes persisted storage.
    // If the host UI window/owner state is not available, returns HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE).
    virtual HRESULT STDMETHODCALLTYPE SetConnectionSecret(
        const wchar_t* connectionName, HostConnectionSecretKind kind, const wchar_t* secret, BOOL persist) noexcept = 0;

    // Deletes any cached and/or persisted secret for a saved connection.
    // For deletePersisted == TRUE, durable WinCred deletion succeeds before the host clears the session value.
    // If the host UI window/owner state is not available, returns HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE).
    virtual HRESULT STDMETHODCALLTYPE DeleteConnectionSecret(const wchar_t* connectionName, HostConnectionSecretKind kind, BOOL deletePersisted) noexcept = 0;
};

enum HostPaneExecuteFlags : uint32_t
{
    HOST_PANE_EXECUTE_FLAG_NONE            = 0,
    HOST_PANE_EXECUTE_FLAG_ACTIVATE_WINDOW = 0x1,
};

struct HostPaneExecuteRequest
{
    uint32_t sizeBytes; // Caller-provided byte size; unknown tail fields are ignored.

    HostPaneExecuteFlags flags;

    // Folder path to navigate to in the active pane (UTF-16, NUL-terminated, caller-owned).
    const wchar_t* folderPath;

    // Optional: leaf display name to focus after navigation (UTF-16, NUL-terminated, caller-owned).
    // This is NOT a path; it must not contain separators.
    const wchar_t* focusItemDisplayName;

    // Optional: FolderView command id to execute after navigation completes (e.g. IDM_FOLDERVIEW_CONTEXT_*). 0 = none.
    unsigned int folderViewCommandId;

    uint32_t reserved[8];
};

// UUID: {2f1a61a6-6e8c-4c1e-ae33-0f2cfb42e3b9}
interface __declspec(uuid("2f1a61a6-6e8c-4c1e-ae33-0f2cfb42e3b9")) __declspec(novtable) IHostPaneExecute : public IUnknown
{
    // Executes a request in the active pane. The host may activate its main window and navigate/focus as needed.
    virtual HRESULT STDMETHODCALLTYPE ExecuteInActivePane(const HostPaneExecuteRequest* request) noexcept = 0;
};

struct HostViewerOpenRequest
{
    uint32_t sizeBytes; // Caller-provided byte size; unknown tail fields are ignored.

    // Stable viewer plugin identifier (for example: "builtin/viewer-text").
    const wchar_t* pluginId;

    // Optional owner window for initial placement/activation.
    HWND ownerWindow;

    // Active filesystem instance for all provided paths.
    // The pointer remains caller-owned and valid only for the duration of the call.
    IFileSystem* fileSystem;

    // Optional localized display name for the active filesystem plugin.
    const wchar_t* fileSystemName;

    // Focused item path (UTF-16, NUL-terminated).
    const wchar_t* focusedPath;

    // Optional current selection (UTF-16, NUL-terminated paths).
    const wchar_t* const* selectionPaths;
    unsigned long selectionCount;

    // Optional ordered list of “other files” for next/previous navigation in the viewer.
    const wchar_t* const* otherFiles;
    unsigned long otherFileCount;
    unsigned long focusedOtherFileIndex;

    // ViewerOpenFlags bitmask from PlugInterfaces/Viewer.h.
    uint32_t viewerFlags;

    uint32_t reserved[8];
};

// UUID: {f15c66ea-fec2-46b1-a643-e06bf0db15c7}
interface __declspec(uuid("f15c66ea-fec2-46b1-a643-e06bf0db15c7")) __declspec(novtable) IHostViewers : public IUnknown
{
    // Opens a viewer window using the provided plugin id and viewer-open context.
    virtual HRESULT STDMETHODCALLTYPE OpenViewer(const HostViewerOpenRequest* request) noexcept = 0;
};

enum HostViewerAction : uint32_t
{
    HOST_VIEWER_OPEN_OTHER_PANE = 1,
    HOST_VIEWER_RECYCLE         = 2,
    HOST_VIEWER_DELETE          = 3,
    HOST_VIEWER_OPEN_FOCUS_PANE = 4,
};

struct HostViewerActionRequest
{
    uint32_t sizeBytes;
    HostViewerAction action;
    IFileSystem* fileSystem;             // Pinned source instance; caller-owned for this synchronous call.
    const wchar_t* const* paths;         // Real provider paths, never synthesized aggregate names.
    uint32_t pathCount;                  // 1..128; pane actions require exactly one directory path.
    const wchar_t* focusItemDisplayName; // Optional leaf to reveal for either pane action; null for cleanup.
    uint32_t reserved[8];
};

// Optional UI-thread service. The host binds the exact source instance to an existing pane;
// absent/stale bindings fail closed. Removal always enters normal File Operations confirmation.
// UUID: {5e077582-8ae2-4969-919a-01f6ee9d5794}
interface __declspec(uuid("5e077582-8ae2-4969-919a-01f6ee9d5794")) __declspec(novtable) IHostViewerActions : public IUnknown
{
    virtual HRESULT STDMETHODCALLTYPE ExecuteViewerAction(const HostViewerActionRequest* request, uint64_t* taskId) noexcept = 0;
};

#pragma warning(pop)
