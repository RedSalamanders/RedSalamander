# Crash handling

This contract owns local crash reports, restart recovery and isolated crash probes for RedSalamander.
The startup contract sets their order relative to the rest of the application.
[Startup and bootstrap](Core_StartupBootstrap.md)

## Installation and fatal paths

An ordinary start pins its fixed local crash directory and initializes the completion event and writer
buffers before startup services, COM, windows or workers. DbgHelp is linked at process load. Startup
returns a failure when the crash state cannot be initialized. Command help and harness startup leave
the product crash store alone.

The top-level SEH filter, unhandled exception filter, `std::terminate`, CRT pure virtual call, invalid
parameter and `SIGABRT` join one fatal writer. CRT callbacks capture an exception context and
assign a distinct fatal code. The elected thread creates and flushes one local minidump, then
atomically publishes its marker from an owned temporary file. A second faulting thread waits for
that attempt to finish. Recursion on the writer thread ends the process immediately. The process
terminates with the original exception code or the assigned CRT failure code.

The application uses fixed buffers, bounded custom formatting, and local file operations in the fault writer, and reserves stack headroom (`SetThreadStackGuarantee`) on installed main and crash-worker threads. It records the stack and exception context in the minidump (using extended-length Win32 paths where needed). If creating, writing, or flushing the minidump or publishing its marker fails, the fault writer emits a bounded `<stamp>-p<pid>.failure.txt` diagnostic receipt in the same local crash store and still terminates with the original exception or CRT failure code. Symbolization runs in a healthy analysis process. The dump, receipt, and marker stay on the local machine. Existing text stack reports remain available for forensics.

On `DxUi` API revision 6+, the main executable installs one process-owned `Common::DxUiFailureHost` (`DxUi::Failure::Host`) and publishes its `DxUi::Failure::ProcessHooks` through `Common::DxUiFailureBridge::PublishProcessDxUiFailureServices`. Exception-bearing `DxUi` fatal boundaries call `ReportDxUiFailure` -> `CrashHandler::WriteExceptionDump` to emit a single local minidump and pending restart marker through the same crash store without overlapping writes. At orderly exit, `RunApplication()` destroys process UI singletons (`ShutdownHostServicesUi()`, `ShutdownCommandPaletteWindow()`, `ShutdownFloatingTerminalWindow()`), shuts down plugin managers (`FileSystemPluginManager::Shutdown`, `ViewerPluginManager::Shutdown`) and `DxUi::ShutdownAllWindowHostsForProcessExit()`, detaches deferred plugin modules, and only then retires `Common::DxUiFailureHost`.

## Local artifacts and restart

The local store is `%LOCALAPPDATA%\RedSalamander\Crashes`. The `last_crash.txt` marker
contains the completed dump path in UTF-16. New dumps use
`RedSalamander-report-v1-<20-digit UTC file time>-p<pid>.dmp`. An associated text sidecar
uses the same stem and a `.txt` extension. Existing dump names and sidecars remain readable.

On the next healthy interactive start, inspect (`PeekPendingReport`) the marker without retiring it yet and present a single localized dialog. Show the local dump path when it is available. The dialog offers the crash folder and, when the previous session recorded active file-system plugins, offers to disable the implicated plugins before plugin initialization. When the user accepts disabling an implicated plugin, persist the settings update through the owning settings save contract before acknowledging the exact observed marker identity (`AcknowledgePendingReport`). A settings save failure is reported in the recovery UI while keeping settings untouched and keeping the notice available for retry or cancellation. A newer crash notice that replaces the marker prevents stale acknowledgment. Dialog failures and `IDCANCEL` preserve the pending notice; explicit dismissal (`IDNO`/`IDOK`) acknowledges the exact observed notice. The folder and plugin decisions remain independent, and fatal `std::bad_alloc` terminates at the boundary. A headless start leaves the pending notice for the next interactive start; self-test runs install an isolated crash store under their owned run artifacts (`selftest-crashes`) and leave `%LOCALAPPDATA%\RedSalamander\Crashes` untouched.

Healthy interactive startup keeps the newest ten owned dumps with their sidecars and newest ten owned failure receipts. It preserves an older pending dump through its restart notice, prunes orphaned owned `.txt` sidecars and foreign/dead `pending-*.tmp` staged markers, and keeps legacy files, unrelated files and reparse points. Cleanup is confined to the fixed local store (including `> MAX_PATH` directories via extended paths). A later healthy start retries incomplete cleanup.

## Qualification

- `--crash-probe` and its `--crash-test` alias use the governed test run's artifact directory.
  `--crash-probe-worker` exercises two overlapping faults. Both routes precede normal startup.
- The ordinary probe raises a non-continuable access violation. ASan Debug uses a distinct
  application-defined exception code. Verify real sanitizer detection separately.
- `CrashHandlingTests` covers child-process SEH, worker overlap and abort. Verify each exit code,
  one nonempty dump and the marker's exact path. Its healthy fixtures cover zero, ten and eleven
  reports, a pending older dump, legacy evidence and a headless start followed by two claims.
- On the grouped qualification source, verify the single interactive dialog, its crash-folder
  action and the implicated-plugin decision through the governed desktop route. Preserve the
  native x64 and ARM64 evidence with the build receipts.
