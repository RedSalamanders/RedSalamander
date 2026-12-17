# Settings File & Advanced Configuration

RedSalamander stores per-user settings as JSON5 under:

- `%LocalAppData%\\RedSalamander\\Settings\\`

Typical filenames:

- Release uses `RedSalamander.settings.json`.
- Debug uses `RedSalamander-debug.settings.json`.

If the Release file is missing, RedSalamander reads the previous `RedSalamander-<Major>.<Minor>.settings.json` for the current major and minor version. Debug can read the Release file when its own file is missing. The first save creates the selected profile and preserves the source file.

You can open the main settings file from **Preferences -> Advanced -> Open settings file**.
For viewer settings, open **File > Open Settings File** in [RedMonitor](Monitor.md).

## Settings sections at a glance

The [shipped schema](../Specs/SettingsStore.schema.json) is the complete key/type
reference. The sections below map it to the product documentation; use Preferences
for ordinary edits and let the app maintain session/placement state.

| Section | Purpose and owning guide |
| --- | --- |
| `$schema` | Editor schema reference. |
| `schemaVersion` | Format version and upgrade handling, described below. |
| `windows` | Saved window placement; [Main Window](MainWindow.md). |
| `theme` | Selected theme and definitions; [Themes](Themes.md). |
| `plugins` | Enabled plugins, paths and plugin configurations; [Plugins](Plugins.md). |
| `fileActions` | Viewer/editor actions and associations; [Preferences](Preferences.md). |
| `userMenu` | Configured external actions; [Selections and File Lists](SelectionsAndLists.md). |
| `makeFileList` | Last report options; [Make File List](#configure-make-file-list-defaults). |
| `mainMenu` | Menu/function-bar visibility; [Main Window](MainWindow.md). |
| `startup` | Startup paths and options; [Getting Started](GettingStarted.md). |
| `ui` | Language and UI options; [Preferences](Preferences.md). |
| `mouse` | Pointer-driven pane focus; [Mouse](#mouse). |
| `cache` | Directory information/watch retention; [Cache](#cache). |
| `folders` | Pane paths and folder-view state; [Navigation](NavigationAndPaths.md). |
| `shortcuts` | Scoped key bindings and aliases; [Keyboard Shortcuts](KeyboardShortcuts.md). |
| `terminal` | Floating window/tab restoration; [Terminal](Terminal.md). |
| `extensions` | File-system/archive extension associations; [Plugins](Plugins.md). |
| `connections` | Non-secret profiles; [Connections](Connections.md) and [Portable Devices](PortableDevices.md). |
| `fileOperations` | Host defaults and diagnostic retention; [File Operations](FileOperations.md). |
| `confirmations` | Optional prompts for routine operations. [Confirmation settings](#choose-when-to-confirm-file-operations) |
| `compareDirectories` | Compare defaults; [Compare Directories](CompareDirectories.md). |
| `hotPaths` | Ten navigation bookmarks; [Navigation](NavigationAndPaths.md). |
| `selectionMasks` | Reusable selection masks; [Selections](SelectionsAndLists.md). |
| `search` | Find history/options; [Find Files](FindFiles.md). |
| `batchRename` | Rename defaults/history; [Batch Rename](BatchRename.md). |

Terminal shell/font/security options belong to the Terminal plugin's configuration
under `plugins`; `terminal` holds host session restoration data. MTP profile
device/storage identity and `extra.readOnly` belong to `connections`. Connection
Manager manages secrets separately from this JSON file.

## Verified SMB destinations

A move from the native C: volume can offer **Delete source** for an existing file on a
registered SMB destination. Before registering a directory, confirm with its administrator
that it is a direct export backed by storage separate from the PC's C: volume. Use a
signed or encrypted SMB connection. Loopback and DFS destinations are ineligible.

Run this read-only PowerShell example with the verified UNC directory. It prints a JSON
entry with the directory's current SMB volume serial and file index.

```powershell
$directory = '\\nas.example\transfer\incoming'
Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

public static class SmbDirectoryRegistration
{
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(string path, uint access, uint share,
        IntPtr security, uint creation, uint flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetFileInformationByHandle(SafeFileHandle file, [Out] uint[] info);

    public static object Read(string path)
    {
        const uint readAttributes = 0x80, shareAll = 7, openExisting = 3;
        const uint openDirectoryNoFollow = 0x02200000;
        using (var file = CreateFileW(path, readAttributes, shareAll, IntPtr.Zero,
            openExisting, openDirectoryNoFollow, IntPtr.Zero))
        {
            if (file.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error());
            var info = new uint[13]; // BY_HANDLE_FILE_INFORMATION.
            if (!GetFileInformationByHandle(file, info)) throw new Win32Exception(Marshal.GetLastWin32Error());
            if ((info[0] & 0x410) != 0x10) throw new ArgumentException("Expected a regular directory.");
            ulong index = ((ulong)info[11] << 32) | info[12];
            if (info[7] == 0 || index == 0) throw new ArgumentException("SMB directory identity unavailable.");
            return new { path, volumeSerialNumber = info[7], directoryFileIndex = index.ToString("X16") };
        }
    }
}
'@
[SmbDirectoryRegistration]::Read($directory) | ConvertTo-Json
```

Put the entry in the `fileOperations.verifiedSmbDeleteSourceRoots` array in the
current profile, alongside your other File Operations settings. Use one matching
registration per directory tree. For example, an entry can look like this.

```json
"fileOperations": {
  "verifiedSmbDeleteSourceRoots": [
    {
      "path": "\\\\nas.example\\transfer\\incoming",
      "volumeSerialNumber": 12345678,
      "directoryFileIndex": "0000000000012345"
    }
  ]
}
```

If the export moves or changes storage, remove its old entry and repeat the verification.
The app rechecks the directory and both files before acting on a collision answer.
It compares file identity and metadata. **Delete source** is your decision to keep the
existing file's contents.

## Schemas

Two schema files are relevant:

- `RedSalamander.settings.schema.json` next to your user settings file
- `SettingsStore.schema.json` next to `RedSalamander.exe`

The user-side schema file is the easiest one to use when validating manual edits.

### Schema version and upgrades

Every settings file carries a `schemaVersion` field at its root, and RedSalamander loads only the exact version it was built for. There is no automatic preference migration: the app never rewrites an older file into the current shape.

```json
{
  "schemaVersion": 16
}
```

If the active profile has a missing, malformed or unsupported older `schemaVersion` at cold startup, RedSalamander backs it up to `*.bad.<UTC timestamp>` and uses built-in defaults. A profile from a newer schema stays in place and requires confirmation for replacement. A previous filename used as a migration source also stays in place.

For the maintainer-facing rules around bumping the version, see [Settings Store Internals](dev/SettingsStore-Internals.md).

## Safe manual-edit workflow

1. Back up the current settings file.
2. Edit the JSON5 file.
3. Save the file.
4. RedSalamander detects the change and applies it without restart.

Notes:

- JSON5 is accepted, so comments and trailing commas are allowed.
- If the edited file is valid, the running app updates immediately.
- If a settings-related dialog is open with unsaved edits, that dialog prompts to reload from disk or keep editing.
- If the edited file is invalid or uses an unsupported schema version during live reload, the running app keeps its current settings and shows a warning; the file is not renamed or backed up in that live path.
- On a later cold startup / recovery load, an invalid settings file still falls back to defaults and is backed up to `.bad.*`.
- Connection Manager secrets are not stored in this JSON file; only non-secret profile data is kept there.
- RedSalamander watches the main settings JSON. RedMonitor watches its viewer profile.

## Common advanced edits

### Configure Terminal shortcuts

Prefer **Preferences -> Keyboard -> Terminal**: it enumerates all 39
Terminal-context command definitions and their aliases from the live command
registry. Manual bindings live in `shortcuts.terminal`; global bindings such as
Preferences, Open Settings File, and the RedSalamander Command Palette live in
`shortcuts.application` only.

Each entry uses either `vk` or `keyPosition`, never both. The physical
`numberRowPlus` and `numberRowMinus` tokens keep main-keyboard zoom stable across
layouts:

```json
{
  "shortcuts": {
    "application": [
      { "vk": "P", "ctrl": true, "shift": true, "commandId": "cmd/app/commandPalette" }
    ],
    "terminal": [
      { "vk": "F", "ctrl": true, "shift": true, "commandId": "cmd/terminal/find" },
      { "vk": "VK_BE", "ctrl": true, "shift": true, "commandId": "cmd/terminal/suggestions" },
      { "keyPosition": "numberRowPlus", "ctrl": true, "commandId": "cmd/terminal/font/increase" },
      { "keyPosition": "numberRowMinus", "ctrl": true, "commandId": "cmd/terminal/font/decrease" },
      { "vk": "P", "ctrl": true, "shift": true, "commandId": "cmd/shortcut/passthrough" }
    ]
  }
}
```

`cmd/shortcut/passthrough` is valid only in Terminal scope and forwards the
original chord to the terminal application. `cmd/shortcut/unassigned` consumes
the chord as **No action**. Omitting a canonical default does not remove it;
startup restores missing defaults, so use the unassigned sentinel when you
intentionally remove one. See [Keyboard Shortcuts](KeyboardShortcuts.md) for the
complete factory binding table. Import/export from Preferences is safer than
hand-editing command IDs.

### Disable archive auto-mount

This stops archive/container extensions from opening as virtual file systems automatically:

```json
{
  "extensions": {
    "openWithFileSystemByExtension": {}
  }
}
```

### Configure viewer and editor actions

Viewer and editor launch behavior lives under `fileActions`. Actions describe what can be launched; associations describe which action is used for a file match and command:

```json
{
  "fileActions": {
    "viewers": {
      "actions": [
        {
          "id": "viewer-text",
          "displayName": "Text Viewer",
          "enabled": true,
          "kind": "viewerPlugin",
          "pluginId": "builtin/viewer-text",
          "appliesTo": {
            "matches": [{ "kind": "default" }],
            "computerNames": []
          }
        }
      ],
      "associations": [
        {
          "match": { "kind": "extension", "value": ".log" },
          "viewActionId": "viewer-text",
          "alternateViewActionId": ""
        },
        {
          "match": { "kind": "default" },
          "viewActionId": "viewer-text",
          "alternateViewActionId": ""
        }
      ]
    }
  }
}
```

Editor actions use the same action shape under `fileActions.editors`; editor associations use `editActionId`, `alternateEditActionId`, and `editNewActionId`.

Common built-in viewer IDs:

- `builtin/viewer-text`
- `builtin/viewer-imgraw`
- `builtin/viewer-space`
- `builtin/viewer-pe`
- `builtin/viewer-sqlite`
- `builtin/viewer-vlc`
- `builtin/viewer-web`
- `builtin/viewer-json`
- `builtin/viewer-markdown`

Common built-in file-system IDs:

- `builtin/file-system`
- `builtin/file-system-7z`
- `builtin/file-system-ftp`
- `builtin/file-system-sftp`
- `builtin/file-system-scp`
- `builtin/file-system-imap`
- `builtin/file-system-gdrive`
- `builtin/file-system-onedrive-personal`
- `builtin/file-system-onedrive-business`
- `builtin/file-system-sharepoint`
- `builtin/file-system-s3`
- `builtin/file-system-s3table`
- `builtin/file-system-dummy`

### Configure pane view options

Per-pane view options live in `folders.items[].view`. The most common fields are:

- `display`: `"brief"` or `"detailed"`
- `sortBy`: `"none"`, `"name"`, `"extension"`, `"time"`, `"size"`, or `"attributes"`
- `sortDirection`: `"ascending"` or `"descending"`
- `fileExtensionsVisible`: show file extensions in the pane's displayed labels
- `thumbnailsVisible`: show thumbnail-sized visuals in the pane, using shell thumbnails when available and icon fallback otherwise
- `navigationBarVisible`: show the pane navigation/address bar
- `filterBarVisible`: show the pane persistent filter bar
- `statusBarVisible`: show the pane status bar

### Configure User Menu commands

The `userMenu` section stores external commands shown by `F9` and **Commands -> User Menu**. Entries use the same macro fields as viewer/editor external actions:

```json
{
  "userMenu": {
    "actions": [
      {
        "id": "open-log-tool",
        "displayName": "Open in Log Tool",
        "enabled": true,
        "kind": "externalProgram",
        "executablePath": "C:\\Tools\\LogTool\\LogTool.exe",
        "arguments": "{PathAndFilename}",
        "workingDirectory": "{Path}",
        "appliesTo": {
          "matches": [{ "kind": "extension", "value": ".log" }],
          "computerNames": []
        }
      }
    ]
  }
}
```

Useful macros include `{Path}`, `{FullPath}`, `{PathAndFilename}`, `{Filename}`, `{SelectedPathsFile}`, `{OppositePanePath}`, and `{ComputerName}`.

External-action `executablePath` values must be explicit absolute drive, UNC, or Win32 extended paths, or use
the supported macros above when the expanded result is still explicit and absolute. Bare program names such as
`notepad.exe` and relative paths are preserved for repair but forced disabled; they are never resolved through
`PATH` or the current working directory. Arguments and working directories may also use the macros above.

After editing `fileActions`, User Menu, plugin, or file-system extension association settings outside the app, use **Commands -> Reread Associations** to reload those sections without restarting. The command preserves the current pane folders, rebuilds dynamic action menus, refreshes both panes, and leaves the previous valid runtime settings in place if the file is invalid.

### Configure Make File List defaults

The `makeFileList` section stores the last options selected in **Commands -> Make File List**:

```json
{
  "makeFileList": {
    "sourceMode": "currentFolder",
    "recursive": true,
    "format": "csv",
    "outputTarget": "file",
    "outputFile": "C:\\Reports\\files.csv",
    "textMacro": "{filename}|{size}|{attributes}",
    "includeName": true,
    "includeFullPath": true,
    "includeSize": true,
    "includeModified": true,
    "includeAttributes": false,
    "includeDirectories": true
  }
}
```

`sourceMode` is `"selection"` or `"currentFolder"`. `format` is `"text"`, `"csv"`, or `"json"`. `outputTarget` is `"clipboard"` or `"file"`. Text output expands `{filename}`, `{name}`, `{fullPath}`, `{path}`, `{size}`, `{modified}`, `{attributes}`, and `{isDirectory}` for each generated row.

### Tune file-operations defaults

Some file-operations defaults are stored in the settings file:

```json
{
  "fileOperations": {
    "autoDismissSuccess": true,
    "maxDiagnosticsLogFiles": 14,
    "maxIssueReportFiles": 60
  }
}
```

The values above are the built-in defaults: `maxDiagnosticsLogFiles` defaults to `14` and `maxIssueReportFiles` defaults to `60`. Substitute your own retention values; you only need to keep the fields you actually change.

### Choose when to confirm file operations

Use **Preferences → Confirmation** to ask before routine Copy, Move, Paste, file drag and drop, or moving items to the Recycle Bin. Each option defaults to off. This example enables Paste and Recycle Bin confirmation.

```json
{
  "confirmations": {
    "confirmOn": {
      "paste": true,
      "delete": true
    }
  }
}
```

The other switches are `copy`, `move`, and `dragDrop`. Paste and drag and drop use their respective switches even when they copy or move files. Missing or invalid values use the off default. RedSalamander saves enabled switches and removes the section when all five are off. Safety prompts such as permanent-delete consent still apply. [File Operations](FileOperations.md)

### Reset Find dialog history and defaults

The Find Files and Directories window stores its recent values and last-used options under `search`.

Removing that section resets the dialog to defaults. If you prefer to keep the section present explicitly, an empty object has the same effect:

```json
{
  "search": {}
}
```

If you also want to reset the dialog window position, remove `windows.FindFilesWindow`.

## Other settings sections

The settings file has additional top-level sections beyond the ones above. Several are documented in detail on their own pages; edit them there in the app rather than by hand where possible:

- `shortcuts` - keyboard shortcut bindings. See [Keyboard Shortcuts](KeyboardShortcuts.md).
- `terminal.floatingWindow` - singleton floating Terminal placement plus the ordered current tab IDs, profiles, providers, and trusted paths. Closed tabs are removed; no process, screen, or history state is stored. Normally let the app maintain this section.
- `connections` - saved Connection Manager profiles (non-secret fields only). See [Connections](Connections.md).
- `compareDirectories` - Compare Directories command options. See [Compare Directories](CompareDirectories.md).
- `hotPaths` - the 10 hot-path bookmark slots (`Ctrl+1` .. `Ctrl+0`). See [Navigation & Path Syntax](NavigationAndPaths.md).
- `theme` - active theme and user theme definitions. See [Themes](Themes.md).
- `mainMenu` - menu-bar and function-bar visibility (`menuBarVisible`, `functionBarVisible`). See the **View** menu in [Main Window](MainWindow.md).
- `ui.language` - application language override. See [Localization](dev/Localization.md).
- `mouse` - the two independent pointer-driven pane-focus settings from `Preferences -> Mouse`.

The `theme.themes[]` entries and standalone `Themes\*.theme.json5` files require `formatVersion: 2`. They store reusable authored values under `palette` and map semantic application keys under `colors`; values may be literals, references, supported transforms, system sources, or allowlisted stable runtime sources. Missing-version/version-1 themes are rejected, and exports are never flattened to legacy direct colors. Prefer Preferences for selection/import/export and RedConfigure for dependency-aware authoring. See [Themes](Themes.md) for examples and the function overview.

A few sections have no dedicated page. Brief guidance for editing them by hand:

### mouse

The Mouse Preferences page normally edits these values. Each boolean is independent: the first enables focus-following all the time, while the second can enable it only while either pane has an open terminal.

```json
{
  "mouse": {
    "focusFollowsPointer": false,
    "focusFollowsPointerWhenTerminalOpen": true
  }
}
```

### startup

Startup behavior preferences. The only field is `showSplash`, which controls whether a splash screen appears when startup takes longer than about 300ms:

```json
{
  "startup": {
    "showSplash": false
  }
}
```

### cache

Limits for the directory-info cache. Fields live under `cache.directoryInfo`. `maxBytes` accepts an integer count of KiB or a string such as `"256 MB"`; `maxWatchers` and `mruWatched` bound the folder-watcher and recently-watched lists:

```json
{
  "cache": {
    "directoryInfo": {
      "maxBytes": "256 MB",
      "maxWatchers": 64,
      "mruWatched": 256
    }
  }
}
```

### selectionMasks

Most-recent-first mask histories for the Select, Unselect, and Filter dialogs (up to 10 entries each). Clearing a list resets that dialog's history:

```json
{
  "selectionMasks": {
    "selectHistory": ["*.cpp", "*.h"],
    "unselectHistory": [],
    "filterHistory": []
  }
}
```

### batchRename

Persisted Batch Rename options and pattern histories. The full feature is documented on [Batch Rename](BatchRename.md); the section stores last-used options (such as `includeSubdirectories` and `caseSensitive`) plus recent masks, name templates, and search/replace patterns. Removing the section, or leaving an empty object, resets it to defaults:

```json
{
  "batchRename": {}
}
```

## When manual editing is useful

- Disabling archive auto-mount globally
- Bulk-changing file-action associations
- Inspecting or resetting advanced values not exposed in the UI

For basic reset instructions, see: [Troubleshooting / Reset](Troubleshooting.md)
