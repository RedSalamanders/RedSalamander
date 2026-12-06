Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot '../Build/ProcessStreaming.psm1') -Scope Local -ErrorAction Stop

function Initialize-RSHostedDesktopNative {
    $nativeSource = @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using Microsoft.Win32.SafeHandles;
namespace RedSalamander.Testing {
    // DEVMODEW is a fixed 220-byte public Win32 structure. Preserve the complete
    // enumerated mode, including fields the test fixture does not change.
    [StructLayout(LayoutKind.Explicit, Size = 220)]
    public struct DisplayMode {
        [FieldOffset(68)] public ushort Size;
        [FieldOffset(72)] public uint Fields;
        [FieldOffset(168)] public uint BitsPerPixel;
        [FieldOffset(172)] public uint Width;
        [FieldOffset(176)] public uint Height;
        [FieldOffset(184)] public uint Frequency;
    }
    [StructLayout(LayoutKind.Sequential)]
    public struct Rectangle { public int Left, Top, Right, Bottom; }
    public sealed class SafeDesktopHandle : Microsoft.Win32.SafeHandles.SafeHandleZeroOrMinusOneIsInvalid {
        public SafeDesktopHandle() : base(true) {}
        public int ReleaseError;
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool CloseDesktop(IntPtr desktop);
        protected override bool ReleaseHandle() {
            bool closed = CloseDesktop(handle);
            if (!closed) ReleaseError = Marshal.GetLastWin32Error();
            return closed;
        }
    }
    // A launcher-owned foreground window on the rendered Default desktop. WGC
    // on the hosted images cannot capture alternate Win32 desktops. All window
    // operations and its live message queue remain on one dedicated thread.
    // Diagnostic data only: no path/title/command line and no process-control authority.
    public sealed class HostedProcessFacts {
        public uint HandleProcess, ParentProcess, Session;
        public long CreationTime;
        public int OpenError, IdentityError, CreationError, ImageError, SessionError, JobError, ParentError, ParentStatus;
        public bool Opened, CreationAvailable, ImageAvailable, DigestAvailable, SessionAvailable, AnyJobAvailable, AnyJob, ParentAvailable;
        public string ImageKind = "other", ImageDigest = "";
    }
    internal sealed class HostedForegroundBoundary : IDisposable {
        private sealed class SafeWindowHandle : Microsoft.Win32.SafeHandles.SafeHandleZeroOrMinusOneIsInvalid {
            public SafeWindowHandle() : base(true) {}
            internal int ReleaseError { get; private set; }
            [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)] private static extern bool DestroyWindow(IntPtr window);
            protected override bool ReleaseHandle() {
                bool destroyed = DestroyWindow(handle);
                if (!destroyed) ReleaseError = Marshal.GetLastWin32Error();
                return destroyed;
            }
        }
        [StructLayout(LayoutKind.Sequential)] private struct Point { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)] private struct Message {
            public IntPtr Window; public uint Id; public UIntPtr WParam; public IntPtr LParam;
            public uint Time; public Point Position; public uint Private;
        }
        [StructLayout(LayoutKind.Sequential)] private struct GuiThreadInfo {
            public uint Size, Flags;
            public IntPtr Active, Focus, Capture, MenuOwner, MoveSize, Caret;
            public Rectangle CaretBounds;
        }
        [StructLayout(LayoutKind.Sequential)] private struct KeyboardInput {
            public ushort VirtualKey, ScanCode;
            public uint Flags, Time;
            public UIntPtr ExtraInfo;
        }
        [StructLayout(LayoutKind.Explicit, Size = 40)] private struct NativeInput {
            [FieldOffset(0)] public uint Type;
            [FieldOffset(8)] public KeyboardInput Keyboard;
        }
        [UnmanagedFunctionPointer(CallingConvention.Winapi)]
        private delegate IntPtr BoundarySubclassProcedure(IntPtr window, uint message, UIntPtr wParam, IntPtr lParam, UIntPtr subclass, UIntPtr data);
        [DllImport("comctl32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool SetWindowSubclass(IntPtr window, BoundarySubclassProcedure procedure, UIntPtr subclass, UIntPtr data);
        [DllImport("comctl32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool RemoveWindowSubclass(IntPtr window, BoundarySubclassProcedure procedure, UIntPtr subclass);
        [DllImport("comctl32.dll", ExactSpelling = true)] private static extern IntPtr DefSubclassProc(IntPtr window, uint message, UIntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool RegisterHotKey(IntPtr window, int id, uint modifiers, uint key);
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool UnregisterHotKey(IntPtr window, int id);
        [DllImport("user32.dll", ExactSpelling = true)] private static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)] private static extern uint SendInput(uint count, NativeInput[] input, int size);
        [DllImport("kernel32.dll", ExactSpelling = true)] private static extern uint GetCurrentProcessId();
        [DllImport("kernel32.dll", ExactSpelling = true)] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        private static extern SafeWindowHandle CreateWindowExW(uint extended, string className, string name, uint style,
            int x, int y, int width, int height, IntPtr parent, IntPtr menu, IntPtr instance, IntPtr parameter);
        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("user32.dll", ExactSpelling = true)] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll", ExactSpelling = true)] private static extern IntPtr SetFocus(IntPtr window);
        [DllImport("user32.dll", ExactSpelling = true)] private static extern IntPtr GetFocus();
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)] private static extern IntPtr GetWindowLongPtrW(IntPtr window, int index);
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)] private static extern IntPtr SetWindowLongPtrW(IntPtr window, int index, IntPtr value);
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);
        [DllImport("user32.dll", ExactSpelling = true)] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("user32.dll", ExactSpelling = true)] private static extern IntPtr GetAncestor(IntPtr window, uint flags);
        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool IsWindow(IntPtr window);
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);
        [DllImport("user32.dll", ExactSpelling = true)] private static extern int GetSystemMetrics(int index);
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        private static extern uint MsgWaitForMultipleObjectsEx(uint count, IntPtr[] handles, uint milliseconds, uint mask, uint flags);
        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool PeekMessageW(out Message message, IntPtr window, uint first, uint last, uint remove);
        [DllImport("user32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool TranslateMessage(ref Message message);
        [DllImport("user32.dll", ExactSpelling = true)] private static extern IntPtr DispatchMessageW(ref Message message);
        private readonly SafeDesktopHandle desktop;
        private readonly AutoResetEvent stop = new AutoResetEvent(false);
        private readonly ManualResetEventSlim ready = new ManualResetEventSlim(false);
        private readonly Thread thread;
        private readonly TimeSpan joinThreshold;
        private volatile bool canceled;
        private volatile bool retiring;
        private volatile Exception failure;
        private bool threadStarted;
        private bool disposed;
        private readonly BoundarySubclassProcedure subclassProcedure;
        private static readonly UIntPtr BoundarySubclassId = new UIntPtr(0x52534244u);
        private const int BoundaryHotkeyId = 0x5253;
        private IntPtr activationWindow, activationOriginal;
        private OriginalForegroundFocus activationOriginalFocus;
        private uint activationOriginalThread, activationOriginalProcess;
        private bool hotkeyArmed, hotkeyHandled, hotkeyAcquired;
        private Exception hotkeyCallbackFailure;
        private OriginalForegroundFocus savedForeground;
        private IntPtr ownedWindow;
        private uint ownedThread;
        internal bool Restored { get; private set; }
        internal HostedForegroundBoundary(SafeDesktopHandle desktop) {
            this.desktop = desktop;
            subclassProcedure = BoundarySubclassCallback;
            joinThreshold = TimeSpan.FromSeconds(10);
            thread = new Thread(Run) { IsBackground = true, Name = "RedSalamander hosted foreground boundary" };
        }
        // Managed-only control: an already-started synthetic thread and short threshold;
        // it never invokes Run or opens a desktop/window. Production always uses ten seconds.
        internal HostedForegroundBoundary(Thread managedWorker, TimeSpan managedThreshold) {
            if (managedWorker == null || !managedWorker.IsAlive || managedThreshold <= TimeSpan.Zero)
                throw new ArgumentException("The managed drain control requires a live worker and positive threshold.");
            thread = managedWorker;
            subclassProcedure = BoundarySubclassCallback;
            threadStarted = true;
            joinThreshold = managedThreshold;
        }
        internal void Start() {
            thread.Start();
            threadStarted = true;
            if (!ready.Wait(TimeSpan.FromSeconds(10))) {
                Cancel();
                throw new TimeoutException("The hosted foreground boundary did not initialize.");
            }
            if (failure != null) {
                throw new InvalidOperationException("Cannot establish the hosted foreground boundary.", failure);
            }
        }
        private void Cancel() {
            // Do not wait for a native window call: a stuck call must not hold up
            // cancellation or the bounded join. An already executing call cannot
            // be revoked; the worker checks this sticky state before proceeding.
            canceled = true;
            stop.Set();
        }
        // Immutable observation, not ownership of either HWND and not write authority.
        internal sealed class OriginalForegroundFocus {
            internal readonly IntPtr Original, Focus, FocusRoot;
            internal readonly uint OriginalThread, OriginalProcess, FocusThread, FocusProcess;
            internal OriginalForegroundFocus(IntPtr original, uint thread, uint process, IntPtr focus, uint focusThread, uint focusProcess, IntPtr root) {
                Original = original; OriginalThread = thread; OriginalProcess = process;
                Focus = focus; FocusThread = focusThread; FocusProcess = focusProcess; FocusRoot = root;
            }
        }
        private static Tuple<uint, uint, IntPtr, bool> ReadFocusWindowIdentity(IntPtr window) {
            bool valid = window != IntPtr.Zero && IsWindow(window);
            uint process = 0;
            uint thread = window == IntPtr.Zero ? 0 : GetWindowThreadProcessId(window, out process);
            return Tuple.Create(thread, process, window == IntPtr.Zero ? IntPtr.Zero : GetAncestor(window, 2), valid);
        }
        private static bool ValidFocusWindow(Tuple<uint, uint, IntPtr, bool> value, IntPtr original) {
            return value.Item4 && value.Item1 != 0 && value.Item2 != 0 && value.Item3 == original;
        }
        private static bool SameFocusWindow(Tuple<uint, uint, IntPtr, bool> a, Tuple<uint, uint, IntPtr, bool> b) {
            return a.Item1 == b.Item1 && a.Item2 == b.Item2 && a.Item3 == b.Item3 && a.Item4 == b.Item4;
        }
        private static bool MatchesOriginal(Tuple<IntPtr, uint, uint> value, IntPtr original, uint thread, uint process) {
            return original != IntPtr.Zero && thread != 0 && process != 0 &&
                value.Item1 == original && value.Item2 == thread && value.Item3 == process;
        }
        // Original-foreground semantics: the HWND-derived thread can be a remapped
        // console identity. The documented foreground queue is queried directly.
        internal static OriginalForegroundFocus CaptureOriginalForegroundFocus(IntPtr original, uint thread, uint process,
            Func<Tuple<IntPtr, uint, uint>> foreground, Func<uint, Tuple<IntPtr, IntPtr>> query,
            Func<IntPtr, Tuple<uint, uint, IntPtr, bool>> windowIdentity) {
            var before = foreground();
            var originalBefore = windowIdentity(original);
            if (!MatchesOriginal(before, original, thread, process) || !ValidFocusWindow(originalBefore, original) ||
                originalBefore.Item1 != thread || originalBefore.Item2 != process)
                throw new InvalidOperationException("The original foreground identity is unavailable before focus sampling.");
            var gui = query(0);
            // Invalid/transitional active values cannot establish this exact boundary.
            // This is a conservative witness, not a claim that the API always returns it.
            if (gui.Item1 != original)
                throw new InvalidOperationException("The foreground GUI active window does not identify the saved original.");
            var focusBefore = gui.Item2 == IntPtr.Zero ? null : windowIdentity(gui.Item2);
            var focusAfter = gui.Item2 == IntPtr.Zero ? null : windowIdentity(gui.Item2);
            var originalAfter = windowIdentity(original);
            var after = foreground();
            if (!MatchesOriginal(after, original, thread, process) || !SameFocusWindow(originalBefore, originalAfter))
                throw new InvalidOperationException("The original foreground identity changed during focus sampling.");
            if (gui.Item2 != IntPtr.Zero && (!ValidFocusWindow(focusBefore, original) || !SameFocusWindow(focusBefore, focusAfter)))
                throw new InvalidOperationException("The foreground focus identity or parent root is unavailable or changed.");
            return new OriginalForegroundFocus(original, thread, process, gui.Item2,
                focusBefore == null ? 0 : focusBefore.Item1, focusBefore == null ? 0 : focusBefore.Item2,
                focusBefore == null ? IntPtr.Zero : focusBefore.Item3);
        }
        internal static bool SameOriginalForegroundFocus(OriginalForegroundFocus saved, OriginalForegroundFocus observed) {
            return saved != null && observed != null && saved.Original == observed.Original &&
                saved.OriginalThread == observed.OriginalThread && saved.OriginalProcess == observed.OriginalProcess &&
                saved.Focus == observed.Focus && saved.FocusThread == observed.FocusThread &&
                saved.FocusProcess == observed.FocusProcess && saved.FocusRoot == observed.FocusRoot;
        }
        // Conservative hosted admission follows the native ViewerPE distinction:
        // a related cross-owner focus can be observed already restored, but cannot
        // grant a restoration write or permission to acquire our boundary first.
        internal static bool MayWriteOriginalForeground(OriginalForegroundFocus saved) {
            return saved != null && (saved.Original == IntPtr.Zero || saved.Focus == IntPtr.Zero ||
                (saved.FocusThread == saved.OriginalThread && saved.FocusProcess == saved.OriginalProcess));
        }
        private static OriginalForegroundFocus ReadOriginalForegroundFocus(uint thread, IntPtr original, uint process,
            string stage, string originalAtCapture) {
            return CaptureOriginalForegroundFocus(original, thread, process, ReadForegroundIdentityForDiagnostics,
                queryThread => {
                    if (queryThread != 0) throw new InvalidOperationException("Original focus must use the foreground queue.");
                    var gui = ReadFocus(thread, original, process, stage, originalAtCapture);
                    return Tuple.Create(gui.Active, gui.Focus);
                }, ReadFocusWindowIdentity);
        }
        private static void ValidateSavedOriginalFocus(OriginalForegroundFocus saved, bool afterWait) {
            if ((!afterWait && HostedDesktopNative.InputDesktopName() != "Default") ||
                (afterWait && !IsVerifiedInheritedDesktop(HostedDesktopNative.ReadDesktopContext(0))))
                throw new InvalidOperationException("The hosted desktop changed before original foreground restoration.");
            if (!IsSavedOriginalFocusLive(saved, ReadFocusWindowIdentity))
                throw new InvalidOperationException("The saved hosted original or focus window changed identity or root.");
        }
        internal static bool IsSavedOriginalFocusLive(OriginalForegroundFocus saved,
            Func<IntPtr, Tuple<uint, uint, IntPtr, bool>> identity) {
            if (saved.Original == IntPtr.Zero) return true;
            var original = identity(saved.Original);
            if (!ValidFocusWindow(original, saved.Original) || original.Item1 != saved.OriginalThread || original.Item2 != saved.OriginalProcess)
                return false;
            if (saved.Focus != IntPtr.Zero) {
                var focus = identity(saved.Focus);
                if (!ValidFocusWindow(focus, saved.Original) || focus.Item1 != saved.FocusThread || focus.Item2 != saved.FocusProcess || focus.Item3 != saved.FocusRoot)
                    return false;
            }
            return true;
        }
        private static void VerifyOriginalForeground(IntPtr original, uint originalThread, uint originalProcess, OriginalForegroundFocus originalFocus) {
            if (HostedDesktopNative.InputDesktopName() != "Default" || GetForegroundWindow() != original)
                throw new InvalidOperationException("The hosted desktop or foreground changed before boundary acquisition.");
            if (original != IntPtr.Zero) {
                uint process;
                if (!IsWindow(original) || GetWindowThreadProcessId(original, out process) != originalThread || process != originalProcess ||
                    !SameOriginalForegroundFocus(originalFocus, ReadOriginalForegroundFocus(originalThread, original, originalProcess, "verify-original-focus", null)) || GetForegroundWindow() != original)
                    throw new InvalidOperationException("The hosted foreground identity or focus changed before boundary acquisition.");
            }
        }
        private static GuiThreadInfo ReadFocus(uint thread, IntPtr original, uint originalProcess, string stage, string originalAtCapture) {
            uint size = (uint)Marshal.SizeOf<GuiThreadInfo>();
            var info = new GuiThreadInfo { Size = size };
            if (thread == 0) throw new InvalidOperationException("The original hosted foreground thread is unavailable.");
            if (!GetGUIThreadInfo(0, ref info)) {
                int error = Marshal.GetLastWin32Error();
                throw CaptureFocusReadFailure(error, thread, size, original, originalProcess, stage, originalAtCapture);
            }
            return info;
        }
        // DesktopProbe only: unlike ReadFocus, this cold sampler reports unavailable
        // GUI state without authorizing acquisition, restoration or qualification.
        private static Tuple<IntPtr, uint, uint> ReadForegroundIdentityForDiagnostics() {
            IntPtr window = GetForegroundWindow();
            uint process = 0;
            uint thread = window == IntPtr.Zero ? 0 : GetWindowThreadProcessId(window, out process);
            return Tuple.Create(window, thread, process);
        }
        private static object ReadForegroundGuiForDiagnostics(uint thread) {
            uint size = (uint)Marshal.SizeOf<GuiThreadInfo>();
            var info = new GuiThreadInfo { Size = size };
            bool success = GetGUIThreadInfo(thread, ref info);
            int error = success ? 0 : Marshal.GetLastWin32Error();
            // The output structure is unspecified on failure: never inspect it there.
            object outputs = success ? new System.Collections.Generic.Dictionary<string, object> {
                { "active", HexWindow(info.Active) }, { "focus", HexWindow(info.Focus) },
                { "capture", HexWindow(info.Capture) }, { "menuOwner", HexWindow(info.MenuOwner) },
                { "moveSize", HexWindow(info.MoveSize) }, { "caret", HexWindow(info.Caret) }, { "flags", info.Flags }
            } : null;
            return new System.Collections.Generic.Dictionary<string, object> {
                { "requestedThread", thread }, { "inputSize", size }, { "attempted", true },
                { "success", success }, { "savedError", success ? null : (object)error }, { "outputs", outputs }
            };
        }
        private static Tuple<string, int> ReadForegroundClassForDiagnostics(IntPtr window) {
            if (window == IntPtr.Zero) return Tuple.Create<string, int>(null, 0);
            var text = new StringBuilder(256);
            int length = HostedDesktopNative.GetClassNameW(window, text, text.Capacity);
            int error = length > 0 ? 0 : Marshal.GetLastWin32Error();
            return Tuple.Create(length > 0 ? text.ToString() : null, error);
        }
        private static string HexWindow(IntPtr window) {
            return "0x" + window.ToInt64().ToString("X", System.Globalization.CultureInfo.InvariantCulture);
        }
        private static object ForegroundIdentityData(Tuple<IntPtr, uint, uint> identity) {
            return new System.Collections.Generic.Dictionary<string, object> {
                { "hwnd", HexWindow(identity.Item1) }, { "thread", identity.Item2 }, { "process", identity.Item3 }
            };
        }
        private static bool SameForegroundIdentity(Tuple<IntPtr, uint, uint> left, Tuple<IntPtr, uint, uint> right) {
            return left.Item1 == right.Item1 && left.Item2 == right.Item2 && left.Item3 == right.Item3;
        }
        // Managed readers exercise the actual fixed orchestration without native UI.
        // No returned fact grants permission or substitutes for ReadFocus.
        internal static object ObserveForegroundQueueForDiagnostics(
            Func<Tuple<IntPtr, uint, uint>> readIdentity, Func<uint, object> readGui,
            Func<IntPtr, Tuple<string, int>> readClass) {
            DateTimeOffset started = DateTimeOffset.UtcNow;
            var explicitBefore = readIdentity();
            var originalClass = readClass(explicitBefore.Item1);
            object explicitQuery = explicitBefore.Item2 == 0 ?
                new System.Collections.Generic.Dictionary<string, object> {
                    { "requestedThread", 0u }, { "inputSize", (uint)Marshal.SizeOf<GuiThreadInfo>() },
                    { "attempted", false }, { "success", false }, { "savedError", null }, { "outputs", null }
                } : readGui(explicitBefore.Item2);
            var explicitAfter = readIdentity();
            var zeroBefore = readIdentity();
            object zeroQuery = readGui(0);
            var zeroAfter = readIdentity();
            bool stable = explicitBefore.Item1 != IntPtr.Zero && explicitBefore.Item2 != 0 && explicitBefore.Item3 != 0 &&
                SameForegroundIdentity(explicitBefore, explicitAfter) && SameForegroundIdentity(explicitBefore, zeroBefore) &&
                SameForegroundIdentity(explicitBefore, zeroAfter);
            bool classKnown = originalClass.Item1 != null;
            return new System.Collections.Generic.Dictionary<string, object> {
                { "schema", "red-salamander.foreground-queue-observation.v1" },
                { "startedUtc", started.ToString("o") }, { "completedUtc", DateTimeOffset.UtcNow.ToString("o") },
                { "processArchitecture", RuntimeInformation.ProcessArchitecture.ToString() },
                { "osArchitecture", RuntimeInformation.OSArchitecture.ToString() }, { "pointerBytes", IntPtr.Size },
                { "explicitBefore", ForegroundIdentityData(explicitBefore) }, { "explicitQuery", explicitQuery },
                { "explicitAfter", ForegroundIdentityData(explicitAfter) }, { "zeroBefore", ForegroundIdentityData(zeroBefore) },
                { "zeroQuery", zeroQuery }, { "zeroAfter", ForegroundIdentityData(zeroAfter) },
                { "originalClass", new System.Collections.Generic.Dictionary<string, object> {
                    { "attempted", explicitBefore.Item1 != IntPtr.Zero }, { "known", classKnown },
                    { "value", originalClass.Item1 }, { "savedError", classKnown || explicitBefore.Item1 == IntPtr.Zero ? null : (object)originalClass.Item2 },
                    { "correlated", stable }, { "isConsoleWindowClass", stable && classKnown ?
                        (object)String.Equals(originalClass.Item1, "ConsoleWindowClass", StringComparison.Ordinal) : null }
                } },
                { "fourSampleIdentityStable", stable }, { "interpretationPermitted", stable },
                { "nonAtomic", true }, { "acceptanceAuthority", false }
            };
        }
        internal static object CaptureForegroundQueueForDiagnostics() {
            return ObserveForegroundQueueForDiagnostics(ReadForegroundIdentityForDiagnostics,
                ReadForegroundGuiForDiagnostics, ReadForegroundClassForDiagnostics);
        }
        // Failure-only observations cannot authorize a retry or replace the saved query error.
        internal static Win32Exception FocusReadFailure(int error, uint thread, uint size, IntPtr original, uint originalProcess,
            string stage, string originalAtCapture, Func<IntPtr, string> observe) {
            string observation = CaptureIdentityForDiagnostics(original, observe);
            return new Win32Exception(error, String.Format(System.Globalization.CultureInfo.InvariantCulture,
                "Cannot verify the original hosted foreground focus. stage={0}; queryThread=0; expectedOriginalThread={1}; requestedPid={2}; " +
                "requestedHwnd=0x{3:X}; cbSize={4}; pointerBytes={5}; failureObservation={{{6}}}; " +
                "nonAtomic=True; failedGuiFields=unspecified; originalAtCapture={{{7}}}",
                stage, thread, originalProcess, original.ToInt64(), size, IntPtr.Size, observation, originalAtCapture ?? "unavailable"));
        }
        private static Win32Exception CaptureFocusReadFailure(int error, uint thread, uint size, IntPtr original, uint originalProcess,
            string stage, string originalAtCapture) {
            // Keep captured-parameter storage and delegate creation out of the successful query method.
            return FocusReadFailure(error, thread, size, original, originalProcess, stage, originalAtCapture,
                window => ObserveFocusFailureWindow(window, thread, originalProcess));
        }
        // Unlike DescribeWindowIdentityCore, this fixed failure sample opens no
        // process handles and reads only the original HWND relation and foreground.
        private static string ObserveFocusFailureWindow(IntPtr original, uint expectedThread, uint expectedProcess) {
            bool valid = IsWindow(original);
            uint process = 0;
            uint thread = original == IntPtr.Zero ? 0 : GetWindowThreadProcessId(original, out process);
            IntPtr foreground = GetForegroundWindow();
            return String.Format(System.Globalization.CultureInfo.InvariantCulture,
                "originalWindowValid={0}; observedThread={1}; observedPid={2}; threadMatches={3}; processMatches={4}; " +
                "currentForeground=0x{5:X}; foregroundMatches={6}; capturedUtc={7:o}",
                valid, thread, process, thread != 0 && thread == expectedThread, process != 0 && process == expectedProcess,
                foreground.ToInt64(), foreground == original, DateTimeOffset.UtcNow);
        }
        internal static ushort[] RemainingOwnedChordKeyUps(uint downs, uint ups) {
            if (downs > 2) throw new ArgumentOutOfRangeException("downs");
            if (ups > downs) throw new ArgumentOutOfRangeException("ups");
            if (downs == ups) return Array.Empty<ushort>();
            if (downs == 1 || ups == 1) return new ushort[] { 0x12 };
            return new ushort[] { 0x87, 0x12 };
        }
        internal static bool AllowsOwnedBoundaryChord(string request, string stockRequest, string actions, string runner, string repository, Architecture os, Architecture process) {
            // Keyboard recovery owns only this boundary; ARM64 stock-window permission stays separate.
            return actions == "true" && runner == "github-hosted" && repository == "RedSalamanders/RedSalamander" &&
                ((request == "default" && os == Architecture.X64 && process == Architecture.X64) ||
                 (stockRequest == "1" && os == Architecture.Arm64 && process == Architecture.Arm64));
        }
        private IntPtr BoundarySubclassCallback(IntPtr window, uint message, UIntPtr wParam, IntPtr lParam, UIntPtr subclass, UIntPtr data) {
            if (message == 0x0312 && subclass == BoundarySubclassId && wParam.ToUInt64() == BoundaryHotkeyId && hotkeyArmed) {
                hotkeyHandled = true;
                // Capture named failures for the worker; never throw across WndProc.
                try {
                    uint process;
                    if (!canceled && window == activationWindow && IsWindow(window) && IsWindowVisible(window) &&
                        GetWindowThreadProcessId(window, out process) == GetCurrentThreadId() && process == GetCurrentProcessId()) {
                        if (GetForegroundWindow() == window && GetFocus() == window) {
                            if (HostedDesktopNative.InputDesktopName() != "Default")
                                throw new InvalidOperationException("Input desktop changed during owned hotkey admission.");
                            hotkeyAcquired = true;
                        } else {
                            VerifyOriginalForeground(activationOriginal, activationOriginalThread, activationOriginalProcess, activationOriginalFocus);
                            if (!canceled) {
                                bool accepted = SetForegroundWindow(window);
                                if (!canceled) {
                                    SetFocus(window);
                                    hotkeyAcquired = accepted && GetForegroundWindow() == window && GetFocus() == window;
                                }
                            }
                        }
                    }
                // Native callback boundary: retain every managed failure for the owning thread;
                // none may unwind through the unmanaged window procedure.
                } catch (Exception error) { hotkeyCallbackFailure = error; }
                return IntPtr.Zero;
            }
            return DefSubclassProc(window, message, wParam, lParam);
        }
        private void AcquireWithOwnedHotkey(IntPtr handle, IntPtr original, uint originalThread, uint originalProcess, OriginalForegroundFocus originalFocus) {
            if (!AllowsOwnedBoundaryChord(Environment.GetEnvironmentVariable("REDSALAMANDER_HOSTED_TEST_DESKTOP"),
                Environment.GetEnvironmentVariable("RS_HOSTED_ARM64_STOCK_PREPARATION"),
                Environment.GetEnvironmentVariable("GITHUB_ACTIONS"), Environment.GetEnvironmentVariable("RUNNER_ENVIRONMENT"),
                Environment.GetEnvironmentVariable("GITHUB_REPOSITORY"), RuntimeInformation.OSArchitecture, RuntimeInformation.ProcessArchitecture))
                throw new InvalidOperationException("The hosted boundary did not acquire real foreground ownership; keyboard admission is limited to selected project-hosted native x64 or ARM64 roles.");
            // ABI/layer exception: the compiler-free inline .NET host cannot include
            // TestSupport.Tests.DirectedSelfTestInputWarning.h. Mirror its owned
            // ALT+F24 acknowledgement/release protocol for this existing neutral
            // boundary only. Product suites keep their canonical native warning.
            VerifyOriginalForeground(original, originalThread, originalProcess, originalFocus);
            if (Marshal.SizeOf<NativeInput>() != 40 || Marshal.SizeOf<KeyboardInput>() != 24)
                throw new InvalidOperationException("Unexpected native keyboard input ABI.");
            activationWindow = handle; activationOriginal = original;
            activationOriginalThread = originalThread; activationOriginalProcess = originalProcess;
            activationOriginalFocus = originalFocus;
            hotkeyHandled = false; hotkeyAcquired = false; hotkeyCallbackFailure = null;
            bool subclassed = false, registered = false;
            uint downs = 0, ups = 0;
            Exception operationFailure = null;
            var cleanupFailures = new System.Collections.Generic.List<Exception>();
            try {
                if (canceled) throw new InvalidOperationException("Hosted keyboard admission was canceled before registration.");
                if (!SetWindowSubclass(handle, subclassProcedure, BoundarySubclassId, UIntPtr.Zero))
                    throw new InvalidOperationException("Cannot install the owned hosted hotkey callback.");
                subclassed = true;
                if (!RegisterHotKey(handle, BoundaryHotkeyId, 0x4001, 0x87))
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot register the owned hosted hotkey.");
                registered = true;
                VerifyOriginalForeground(original, originalThread, originalProcess, originalFocus);
                foreach (int key in new[] { 0x87, 0x10, 0x11, 0x12, 0x5b, 0x5c })
                    if ((GetAsyncKeyState(key) & 0x8000) != 0)
                        throw new InvalidOperationException("Held input prevents the owned hosted hotkey.");
                if (canceled) throw new InvalidOperationException("Hosted keyboard admission was canceled before input.");
                hotkeyArmed = true;
                var input = new[] {
                    new NativeInput { Type = 1, Keyboard = new KeyboardInput { VirtualKey = 0x12 } },
                    new NativeInput { Type = 1, Keyboard = new KeyboardInput { VirtualKey = 0x87 } }
                };
                downs = SendInput(2, input, Marshal.SizeOf<NativeInput>());
                if (downs != 2) throw new Win32Exception(Marshal.GetLastWin32Error(), "The owned hosted chord was only partially inserted.");
                var timer = System.Diagnostics.Stopwatch.StartNew();
                while (!canceled && !hotkeyHandled && timer.ElapsedMilliseconds < 500) {
                    Message message;
                    while (PeekMessageW(out message, handle, 0x0312, 0x0312, 1))
                        DispatchMessageW(ref message);
                    if (!hotkeyHandled && !canceled) {
                        uint wait = MsgWaitForMultipleObjectsEx(0, null, 10, 0x0080, 0x0004);
                        if (wait == 0xffffffff) throw new Win32Exception(Marshal.GetLastWin32Error(), "The owned hosted hotkey wait failed.");
                    }
                }
                if (hotkeyCallbackFailure != null)
                    throw new InvalidOperationException("The owned hosted hotkey callback refused activation.", hotkeyCallbackFailure);
                if (canceled || !hotkeyHandled || !hotkeyAcquired)
                    throw new InvalidOperationException("The real owned hosted hotkey did not acquire foreground and focus.");
            } catch (Win32Exception error) { operationFailure = error; }
              catch (InvalidOperationException error) { operationFailure = error; }
            finally {
                hotkeyArmed = false;
                // SendInput acknowledges an inserted prefix. Release only our own
                // inserted keys, in reverse order, including partial key-up insertion.
                for (int attempt = 0; attempt != 2 && ups < downs; ++attempt) {
                    ushort[] keys = RemainingOwnedChordKeyUps(downs, ups);
                    var release = new NativeInput[keys.Length];
                    for (int i = 0; i < keys.Length; ++i)
                        release[i] = new NativeInput { Type = 1, Keyboard = new KeyboardInput { VirtualKey = keys[i], Flags = 2 } };
                    ups += SendInput((uint)release.Length, release, Marshal.SizeOf<NativeInput>());
                }
                if (ups != downs) cleanupFailures.Add(new InvalidOperationException("The owned hosted chord did not acknowledge every key release."));
                if (registered && !UnregisterHotKey(handle, BoundaryHotkeyId))
                    cleanupFailures.Add(new Win32Exception(Marshal.GetLastWin32Error(), "Cannot unregister the owned hosted hotkey."));
                if (subclassed && !RemoveWindowSubclass(handle, subclassProcedure, BoundarySubclassId))
                    cleanupFailures.Add(new InvalidOperationException("Cannot retire the owned hosted hotkey callback."));
                try { Console.Error.WriteLine("HostedDefaultDesktop.BoundaryHotkey handled=" + hotkeyHandled + "; acquired=" + hotkeyAcquired + "; downs=" + downs + "; ups=" + ups + "; foreground=" + GetForegroundWindow().ToInt64() + "; focus=" + GetFocus().ToInt64()); }
                catch (System.IO.IOException) { /* Preserve input/drain results if the diagnostic stream is closed. */ }
                catch (ObjectDisposedException) { /* Preserve input/drain results if diagnostics were disposed. */ }
            }
            if (operationFailure != null) cleanupFailures.Insert(0, operationFailure);
            if (cleanupFailures.Count != 0) throw new AggregateException("Owned hosted keyboard admission failed.", cleanupFailures);
            if (HostedDesktopNative.InputDesktopName() != "Default" || GetForegroundWindow() != handle || GetFocus() != handle)
                throw new InvalidOperationException("The owned hosted hotkey foreground or focus was lost after release.");
        }
        internal static long BoundaryReturnStyle(long style) { return style & ~0x08000080L; }
        private void EnableBoundaryReturn(IntPtr handle) {
            uint process;
            if (canceled || !IsVerifiedInheritedDesktop(HostedDesktopNative.ReadDesktopContext(0)) || !IsWindow(handle) ||
                GetWindowThreadProcessId(handle, out process) != GetCurrentThreadId() || process != GetCurrentProcessId() ||
                GetForegroundWindow() != handle || GetFocus() != handle)
                throw new InvalidOperationException("Hosted boundary ownership changed before enabling automatic return.");
            Marshal.SetLastPInvokeError(0);
            long before = GetWindowLongPtrW(handle, -20).ToInt64();
            int error = Marshal.GetLastWin32Error();
            if (before == 0 && error != 0) throw new Win32Exception(error, "Cannot read hosted boundary extended style.");
            if ((before & 0x08000000L) == 0) throw new InvalidOperationException("Hosted boundary was not created without automatic activation.");
            if (canceled) throw new InvalidOperationException("Hosted boundary startup was canceled before style change.");
            long expected = BoundaryReturnStyle(before);
            Marshal.SetLastPInvokeError(0);
            IntPtr previous = SetWindowLongPtrW(handle, -20, new IntPtr(expected));
            error = Marshal.GetLastWin32Error();
            if (previous == IntPtr.Zero && error != 0) throw new Win32Exception(error, "Cannot enable hosted boundary return.");
            if (previous.ToInt64() != before) throw new InvalidOperationException("Hosted boundary extended style changed unexpectedly.");
            if (canceled) throw new InvalidOperationException("Hosted boundary startup was canceled during style change.");
            if (!SetWindowPos(handle, IntPtr.Zero, 0, 0, 0, 0, 0x0037))
                throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot apply hosted boundary extended style.");
            Marshal.SetLastPInvokeError(0);
            long after = GetWindowLongPtrW(handle, -20).ToInt64();
            error = Marshal.GetLastWin32Error();
            if (after == 0 && error != 0) throw new Win32Exception(error, "Cannot verify hosted boundary extended style.");
            if (canceled || after != expected || !IsVerifiedInheritedDesktop(HostedDesktopNative.ReadDesktopContext(0)) ||
                !IsWindow(handle) || GetWindowThreadProcessId(handle, out process) != GetCurrentThreadId() || process != GetCurrentProcessId() ||
                GetForegroundWindow() != handle || GetFocus() != handle)
                throw new InvalidOperationException("Hosted boundary ownership or style changed during return setup.");
            try { Console.Error.WriteLine("HostedDefaultDesktop.BoundaryStyle before=" + before + "; after=" + after); }
            catch (System.IO.IOException) { /* Preserve setup result if diagnostics are unavailable. */ }
            catch (ObjectDisposedException) { /* Preserve setup result if diagnostics were disposed. */ }
        }
        internal static uint RestoreWaitMilliseconds(long elapsed) {
            if (elapsed < 0) throw new ArgumentOutOfRangeException(nameof(elapsed));
            return elapsed >= 1500 ? 0u : (uint)Math.Min(10, 1500 - elapsed);
        }
        internal static bool CanWaitForForegroundRestore(IntPtr current, IntPtr boundary, long elapsed) {
            if (elapsed < 0) throw new ArgumentOutOfRangeException(nameof(elapsed));
            return elapsed < 1500 && (current == IntPtr.Zero || current == boundary);
        }
        private static void WaitOneRestoreMessage(System.Diagnostics.Stopwatch timer) {
            uint interval = RestoreWaitMilliseconds(timer.ElapsedMilliseconds);
            if (interval == 0) return;
            uint wait = MsgWaitForMultipleObjectsEx(0, null, interval, 0x04ff, 0x0004);
            if (wait == 0xffffffff) throw new Win32Exception(Marshal.GetLastWin32Error(), "The hosted restoration queue wait failed.");
            if (wait == 0) {
                Message message;
                if (PeekMessageW(out message, IntPtr.Zero, 0, 0, 1)) {
                    if (message.Id == 0x0012) throw new InvalidOperationException("The hosted restoration queue was quit.");
                    TranslateMessage(ref message);
                    DispatchMessageW(ref message);
                }
            }
        }
        internal static string CaptureIdentityForDiagnostics(IntPtr window, Func<IntPtr, string> observe) {
            // Identity enrichment cannot replace an ownership refusal. Fatal CLR failures
            // retain their fatal behavior; neither titles nor exception messages are logged.
            try { return observe(window) ?? "unavailable"; }
            catch (Exception error) when (!(error is OutOfMemoryException) && !(error is StackOverflowException) && !(error is AccessViolationException)) {
                return String.Format(System.Globalization.CultureInfo.InvariantCulture,
                    "hwnd=0x{0:X}; capturedUtc={1:o}; unavailable={2}", window.ToInt64(), DateTimeOffset.UtcNow, error.GetType().Name);
            }
        }
        internal static InvalidOperationException ForeignForegroundRefusal(IntPtr current, IntPtr original, IntPtr boundary,
            string originalAtCapture, Func<IntPtr, string> observe) {
            var refusal = new InvalidOperationException("A foreign foreground change must not be replaced by the hosted fixture.");
            try {
                string details = String.Format(System.Globalization.CultureInfo.InvariantCulture,
                    " capturedUtc={0:o}; current={{{1}}}; originalAtCapture={{{2}}}; originalNow={{{3}}}; boundary={{{4}}}",
                    DateTimeOffset.UtcNow, CaptureIdentityForDiagnostics(current, observe), originalAtCapture ?? "unavailable",
                    CaptureIdentityForDiagnostics(original, observe), CaptureIdentityForDiagnostics(boundary, observe));
                return new InvalidOperationException(refusal.Message + details);
            }
            catch (Exception error) when (!(error is OutOfMemoryException) && !(error is StackOverflowException) && !(error is AccessViolationException)) {
                return refusal;
            }
        }
        private void RestoreForeground(IntPtr handle, IntPtr original, uint originalThread, uint originalProcess, OriginalForegroundFocus originalFocus,
            string originalAtCapture) {
            if (HostedDesktopNative.InputDesktopName() != "Default")
                throw new InvalidOperationException("A foreign input-desktop change must not be replaced by the hosted fixture.");
            RestoreOriginalForeground(handle, originalFocus, GetForegroundWindow,
                afterWait => ValidateSavedOriginalFocus(originalFocus, afterWait),
                () => ReadOriginalForegroundFocus(originalThread, original, originalProcess, "restore-original-focus", originalAtCapture),
                SetForegroundWindow, WaitOneRestoreMessage, timer => timer.ElapsedMilliseconds,
                current => ForeignForegroundRefusal(current, original, handle, originalAtCapture, HostedDesktopNative.DescribeWindowIdentity));
        }
        // Dedicated hosted-fixture orchestration seam. Production binds the same
        // native readers, one writer, message-aware wait and Stopwatch as before.
        // Expected focus is immutable; a later observation can never rebase it.
        internal static void RestoreOriginalForeground(IntPtr handle, OriginalForegroundFocus saved,
            Func<IntPtr> foreground, Action<bool> validateSaved, Func<object> observeOriginal,
            Func<IntPtr, bool> requestOriginal, Action<System.Diagnostics.Stopwatch> waitMessage,
            Func<System.Diagnostics.Stopwatch, long> elapsed, Func<IntPtr, Exception> foreignRefusal) {
            IntPtr original = saved.Original;
            validateSaved(false);
            IntPtr current = foreground();
            if (current == handle && original != IntPtr.Zero) {
                if (!MayWriteOriginalForeground(saved))
                    throw new InvalidOperationException("The saved related focus grants no hosted restoration-write authority.");
                validateSaved(false);
                current = foreground();
                if (current != handle) throw foreignRefusal(current);
                if (!requestOriginal(original))
                    throw new InvalidOperationException("Cannot restore the original hosted foreground window.");
                var timer = System.Diagnostics.Stopwatch.StartNew();
                do {
                    current = foreground();
                    if (current == original) break;
                    long waited = elapsed(timer);
                    if (!CanWaitForForegroundRestore(current, handle, waited))
                        throw new InvalidOperationException("The original hosted foreground window was not restored. current=" + current.ToInt64() +
                            "; original=" + original.ToInt64() + "; handle=" + handle.ToInt64() + "; elapsedMs=" + waited);
                    waitMessage(timer);
                    validateSaved(true);
                } while (true);
            }
            // A previously empty foreground is verified after retiring our HWND.
            if (original == IntPtr.Zero && current == handle) return;
            if (current != original)
                throw foreignRefusal(current);
            if (original != IntPtr.Zero) {
                var timer = System.Diagnostics.Stopwatch.StartNew();
                while (true) {
                    if (foreground() != original)
                        throw new InvalidOperationException("The original hosted foreground changed before native focus observation.");
                    if (SameOriginalForegroundFocus(saved, (OriginalForegroundFocus)observeOriginal())) break;
                    if (foreground() != original || elapsed(timer) >= 1500)
                        throw new InvalidOperationException("The original hosted native focus was not restored.");
                    waitMessage(timer);
                    validateSaved(true);
                }
            }
        }
        // Pure predicate shared by the actual worker and managed-only controls.
        internal static bool IsVerifiedInheritedDesktop(DesktopContext context) {
            return context != null && context.WindowStation == "WinSta0" && context.WindowStationError == 0 &&
                context.ThreadDesktop == "Default" && context.ThreadDesktopError == 0 &&
                context.InputDesktop == "Default" && context.InputDesktopError == 0;
        }
        internal HostedRetirementForeground ReadForeignRetirementForeground() {
            IntPtr current = GetForegroundWindow();
            if (canceled || retiring || savedForeground == null || current == IntPtr.Zero ||
                current == savedForeground.Original || current == ownedWindow)
                return null;
            uint process, ownedProcess;
            uint currentThread = GetWindowThreadProcessId(current, out process);
            uint runnerProcess = GetCurrentProcessId();
            if (currentThread == 0 || process == 0 || process == savedForeground.OriginalProcess || process == runnerProcess ||
                GetWindowThreadProcessId(ownedWindow, out ownedProcess) != ownedThread || ownedProcess != runnerProcess ||
                !IsVerifiedInheritedDesktop(HostedDesktopNative.ReadDesktopContext(0)) ||
                !IsSavedOriginalFocusLive(savedForeground, ReadFocusWindowIdentity))
                return null;
            uint processNow;
            if (GetWindowThreadProcessId(current, out processNow) != currentThread || processNow != process ||
                GetForegroundWindow() != current || canceled || retiring)
                return null;
            return new HostedRetirementForeground(current.ToInt64(), process, currentThread);
        }
        private void Run() {
            try {
                // The fresh worker inherits its process desktop. Verify the actual
                // worker and input context without narrowing its inherited handle rights.
                if (desktop == null || desktop.IsInvalid || !IsVerifiedInheritedDesktop(HostedDesktopNative.ReadDesktopContext(0)))
                    throw new InvalidOperationException("The hosted foreground worker did not inherit WinSta0/Default and the Default input desktop.");
                IntPtr original = GetForegroundWindow();
                uint originalProcess = 0;
                uint originalThread = original == IntPtr.Zero ? 0 : GetWindowThreadProcessId(original, out originalProcess);
                // This minimal entry-time creation query is intentional. A retirement-time
                // query cannot retroactively identify the process instance saved at entry.
                string originalAtCapture = CaptureIdentityForDiagnostics(original, HostedDesktopNative.DescribeEntryWindowIdentity);
                OriginalForegroundFocus originalFocus = original == IntPtr.Zero ?
                    new OriginalForegroundFocus(IntPtr.Zero, 0, 0, IntPtr.Zero, 0, 0, IntPtr.Zero) :
                    ReadOriginalForegroundFocus(originalThread, original, originalProcess, "entry-original-focus", originalAtCapture);
                if (!MayWriteOriginalForeground(originalFocus))
                    throw new InvalidOperationException("The saved related focus cannot authorize hosted boundary acquisition and restoration.");
                if (canceled) throw new InvalidOperationException("Hosted boundary startup was canceled before window creation.");
                var window = CreateWindowExW(0x08040080, "STATIC", "RedSalamander hosted test boundary", 0x90000000,
                    Math.Max(0, GetSystemMetrics(0) - 8), Math.Max(0, GetSystemMetrics(1) - 8), 8, 8,
                    IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
                Exception actionFailure = null;
                Exception restoreFailure = null;
                using (window) {
                    if (window == null || window.IsInvalid)
                        throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot create the hosted foreground boundary.");
                    IntPtr handle = window.DangerousGetHandle();
                    try {
                        if (canceled) throw new InvalidOperationException("Hosted boundary startup was canceled before foreground acquisition.");
                        VerifyOriginalForeground(original, originalThread, originalProcess, originalFocus);
                        if (canceled) throw new InvalidOperationException("Hosted boundary startup was canceled before foreground acquisition.");
                        if (!SetForegroundWindow(handle))
                            AcquireWithOwnedHotkey(handle, original, originalThread, originalProcess, originalFocus);
                        if (canceled) throw new InvalidOperationException("Hosted boundary startup was canceled during foreground acquisition.");
                        SetFocus(handle);
                        if (canceled) throw new InvalidOperationException("Hosted boundary startup was canceled during focus acquisition.");
                        if (GetForegroundWindow() != handle || GetFocus() != handle)
                            throw new InvalidOperationException("The hosted boundary did not acquire real native focus.");
                        EnableBoundaryReturn(handle);
                        if (canceled) throw new InvalidOperationException("Hosted boundary startup was canceled before readiness.");
                        // Publish immutable retirement identity before signalling readiness.
                        savedForeground = originalFocus;
                        ownedWindow = handle;
                        ownedThread = GetCurrentThreadId();
                        ready.Set();
                        var waits = new[] { stop.SafeWaitHandle.DangerousGetHandle() };
                        for (;;) {
                            uint result = MsgWaitForMultipleObjectsEx(1, waits, 0xffffffff, 0x04ff, 0x0004);
                            if (result == 0) break;
                            if (result != 1) throw new Win32Exception(Marshal.GetLastWin32Error(), "The hosted foreground queue wait failed.");
                            Message message;
                            while (PeekMessageW(out message, IntPtr.Zero, 0, 0, 1)) {
                                TranslateMessage(ref message);
                                DispatchMessageW(ref message);
                            }
                        }
                    // Owner-thread boundary: retire the fixture even for an unexpected managed
                    // failure, then propagate it together with any restoration failure.
                    } catch (Exception error) { actionFailure = error; }
                    finally {
                        retiring = true;
                        try { RestoreForeground(handle, original, originalThread, originalProcess, originalFocus, originalAtCapture); }
                        catch (Exception error) { restoreFailure = error; }
                    }
                }
                var failures = new System.Collections.Generic.List<Exception>();
                if (actionFailure != null) failures.Add(actionFailure);
                if (restoreFailure != null) failures.Add(restoreFailure);
                if (window.ReleaseError != 0) failures.Add(new Win32Exception(window.ReleaseError, "Cannot retire the hosted foreground window."));
                if (failures.Count != 0)
                    throw new AggregateException("Hosted boundary operation or retirement failed.", failures);
                Restored = GetForegroundWindow() == original;
                if (!Restored) throw new InvalidOperationException("The hosted foreground restoration did not match its original window.");
            } catch (Exception error) { failure = error; }
            finally { ready.Set(); }
        }
        public void Dispose() {
            if (disposed) return;
            Cancel();
            bool timeout = threadStarted && !thread.Join(joinThreshold);
            // Preserve the caller-owned interactive mutex while a boundary can still
            // touch foreground. Hosted supervision is the fail-stop if it never exits.
            if (timeout) {
                try { Console.Error.WriteLine("HostedDefaultDesktop.BoundaryJoinThresholdExceeded=1; retaining interactive lease until worker exit."); }
                catch (System.IO.IOException) { /* Preserve the timeout and continue safe drain if diagnostics fail. */ }
                catch (ObjectDisposedException) { /* Preserve the timeout and continue safe drain if diagnostics are closed. */ }
                thread.Join();
            }
            // A failed subclass retirement may leave the callback installed until
            // the owner window/thread dies. Keep the delegate rooted through join.
            GC.KeepAlive(subclassProcedure);
            disposed = true;
            ready.Dispose(); stop.Dispose();
            if (timeout) throw new TimeoutException("The hosted foreground thread exceeded its retirement threshold and later drained.", failure);
            if (failure != null) throw new InvalidOperationException("The hosted foreground boundary failed.", failure);
        }
    }
    public sealed class HostedDefaultDesktopLease : IDisposable {
        private readonly SafeDesktopHandle desktop;
        private HostedForegroundBoundary boundary;
        private readonly object disposalLock = new object();
        private bool disposed;
        public readonly string Name = "Default";
        public bool Restored { get; private set; }
        public bool ForegroundBoundaryReady { get; private set; }
        internal HostedDefaultDesktopLease(SafeDesktopHandle desktop) { this.desktop = desktop; }
        internal void StartForegroundBoundary() {
            boundary = new HostedForegroundBoundary(desktop);
            boundary.Start();
            ForegroundBoundaryReady = true;
        }
        public HostedRetirementForeground ReadForeignRetirementForeground() {
            lock (disposalLock) {
                return !disposed && ForegroundBoundaryReady ? boundary.ReadForeignRetirementForeground() : null;
            }
        }
        public void Dispose() {
            lock (disposalLock) {
                if (disposed) return;
                Exception desktopFailure = null;
                Exception boundaryFailure = null;
                try {
                    if (HostedDesktopNative.InputDesktopName() != Name)
                        throw new InvalidOperationException("A foreign input-desktop change must not be replaced by the hosted fixture.");
                } catch (Win32Exception error) { desktopFailure = error; }
                  catch (InvalidOperationException error) { desktopFailure = error; }
                try { if (boundary != null) boundary.Dispose(); }
                catch (TimeoutException timeout) { boundaryFailure = timeout; }
                catch (InvalidOperationException error) { boundaryFailure = error; }
                // The worker has drained before the retained lease handle closes; no
                // foreground work may outlive the interactive mutex.
                desktop.Dispose();
                disposed = true;
                if (desktop.ReleaseError != 0) {
                    var closeFailure = new Win32Exception(desktop.ReleaseError, "Cannot retire the hosted input desktop handle.");
                    if (desktopFailure != null) desktopFailure = new AggregateException(desktopFailure, closeFailure);
                    else desktopFailure = closeFailure;
                }
                if (desktopFailure != null && boundaryFailure != null)
                    throw new AggregateException("Hosted desktop and boundary retirement both failed.", desktopFailure, boundaryFailure);
                if (desktopFailure != null) throw new InvalidOperationException("Hosted desktop retirement failed.", desktopFailure);
                if (boundaryFailure != null) throw new InvalidOperationException("Hosted boundary retirement failed.", boundaryFailure);
                Restored = boundary != null && boundary.Restored && HostedDesktopNative.InputDesktopName() == Name;
                if (!Restored) throw new InvalidOperationException("The hosted desktop and foreground restoration were not verified.");
            }
        }
    }
    public sealed class HostedRetirementForeground {
        private readonly long window;
        private readonly uint process, thread;
        internal HostedRetirementForeground(long window, uint process, uint thread) {
            this.window = window; this.process = process; this.thread = thread;
        }
        public bool Matches(long window, uint process, uint thread) {
            return this.window == window && this.process == process && this.thread == thread;
        }
    }
    public sealed class DesktopContext {
        public string WindowStation = "";
        public int WindowStationError;
        public string ThreadDesktop = "";
        public int ThreadDesktopError;
        public string InputDesktop = "";
        public int InputDesktopError;
        public string ForegroundDesktop = "";
        public int ForegroundDesktopError;
    }
    public static class HostedDesktopNative {
        private const string ImplementationSourceHash = "__RS_HOSTED_NATIVE_SOURCE_HASH__";
        public static object ReadForegroundQueueDiagnostics() {
            return HostedForegroundBoundary.CaptureForegroundQueueForDiagnostics();
        }
        [DllImport("kernel32.dll", ExactSpelling = true)] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)] private static extern IntPtr GetProcessWindowStation();
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)] private static extern IntPtr GetThreadDesktop(uint thread);
        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)] private static extern SafeDesktopHandle OpenInputDesktop(uint flags, [MarshalAs(UnmanagedType.Bool)] bool inherit, uint access);

        [DllImport("user32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool GetUserObjectInformationW(IntPtr handle, int index, StringBuilder text, uint bytes, out uint needed);
        private static string ObjectName(IntPtr handle, out int error) {
            error = 0;
            if (handle == IntPtr.Zero) { error = Marshal.GetLastWin32Error(); return ""; }
            var name = new StringBuilder(256);
            uint needed;
            if (!GetUserObjectInformationW(handle, 2, name, (uint)(name.Capacity * 2), out needed)) {
                error = Marshal.GetLastWin32Error(); return "";
            }
            return name.ToString();
        }
        public static string InputDesktopName() {
            using (var desktop = OpenInputDesktop(0, false, 1)) {
                if (desktop == null || desktop.IsInvalid)
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot identify the current input desktop.");
                int error;
                string name = ObjectName(desktop.DangerousGetHandle(), out error);
                if (error != 0 || String.IsNullOrEmpty(name)) throw new Win32Exception(error, "Cannot read the current input desktop name.");
                return name;
            }
        }
        public static HostedDefaultDesktopLease EnterDefaultDesktop() {
            int error;
            string station = ObjectName(GetProcessWindowStation(), out error);
            if (error != 0 || station != "WinSta0") throw new InvalidOperationException("Hosted UI tests require WinSta0.");
            string threadDesktop = ObjectName(GetThreadDesktop(GetCurrentThreadId()), out error);
            if (error != 0 || threadDesktop != "Default") throw new InvalidOperationException("The hosted caller must belong to Default.");
            SafeDesktopHandle desktop = OpenInputDesktop(0, false, 0x83); // READOBJECTS | CREATEWINDOW | WRITEOBJECTS
            if (desktop == null || desktop.IsInvalid) {
                int openError = Marshal.GetLastWin32Error();
                if (desktop != null) desktop.Dispose();
                throw new Win32Exception(openError, "Cannot retain the rendered hosted input desktop.");
            }
            HostedDefaultDesktopLease lease = null;
            Exception setupFailure = null;
            try {
                string name = ObjectName(desktop.DangerousGetHandle(), out error);
                if (error != 0 || name != "Default") throw new InvalidOperationException("The hosted input desktop must be Default.");
                lease = new HostedDefaultDesktopLease(desktop);
                lease.StartForegroundBoundary();
                return lease;
            }
            catch (Win32Exception failure) { setupFailure = failure; }
            catch (InvalidOperationException failure) { setupFailure = failure; }
            catch (TimeoutException failure) { setupFailure = failure; }
            catch (AggregateException failure) { setupFailure = failure; }
            Exception cleanupFailure = null;
            try { if (lease != null) lease.Dispose(); else desktop.Dispose(); }
            catch (Win32Exception failure) { cleanupFailure = failure; }
            catch (InvalidOperationException failure) { cleanupFailure = failure; }
            catch (TimeoutException failure) { cleanupFailure = failure; }
            catch (AggregateException failure) { cleanupFailure = failure; }
            if (cleanupFailure != null)
                throw new AggregateException("Hosted desktop setup and cleanup both failed.", setupFailure, cleanupFailure);
            throw new InvalidOperationException("Hosted desktop setup failed.", setupFailure);
        }
        public static DesktopContext ReadDesktopContext(uint foregroundThread) {
            var result = new DesktopContext();
            result.WindowStation = ObjectName(GetProcessWindowStation(), out result.WindowStationError);
            result.ThreadDesktop = ObjectName(GetThreadDesktop(GetCurrentThreadId()), out result.ThreadDesktopError);
            // READOBJECTS only: neither desktop switching nor foreground permission is requested.
            using (var input = OpenInputDesktop(0, false, 1)) {
                if (input == null || input.IsInvalid) result.InputDesktopError = Marshal.GetLastWin32Error();
                else result.InputDesktop = ObjectName(input.DangerousGetHandle(), out result.InputDesktopError);
            }
            if (foregroundThread != 0)
                result.ForegroundDesktop = ObjectName(GetThreadDesktop(foregroundThread), out result.ForegroundDesktopError);
            return result;
        }
        internal static string FormatWindowIdentity(IntPtr window, uint thread, uint process, string className, bool classKnown,
            DateTimeOffset capturedUtc) {
            string safeClass = (className ?? "").Replace("\r", "\\r").Replace("\n", "\\n").Replace("\"", "\\\"");
            return String.Format(System.Globalization.CultureInfo.InvariantCulture,
                "hwnd=0x{0:X}; thread={1}; pid={2}; classKnown={3}; class=\"{4}\"; capturedUtc={5:o}",
                window.ToInt64(), thread, process, classKnown, safeClass, capturedUtc);
        }
        internal static string DescribeWindowIdentity(IntPtr window) {
            return DescribeWindowIdentityCore(window, true);
        }
        internal static string DescribeEntryWindowIdentity(IntPtr window) {
            return DescribeWindowIdentityCore(window, false);
        }
        private static string DescribeWindowIdentityCore(IntPtr window, bool extended) {
            DateTimeOffset capturedUtc = DateTimeOffset.UtcNow;
            uint process = 0;
            uint thread = window == IntPtr.Zero ? 0 : GetWindowThreadProcessId(window, out process);
            var className = new StringBuilder(256);
            bool classKnown = window != IntPtr.Zero && GetClassNameW(window, className, className.Capacity) > 0;
            string identity = FormatWindowIdentity(window, thread, process, className.ToString(), classKnown, capturedUtc);
            SafeProcessHandle childLease = null, parentLease = null;
            try {
                int queries = 0;
                Func<uint, bool, HostedProcessFacts> read = (pid, full) => {
                    var lease = OpenProcess(0x1000, false, pid);
                    int error = lease == null || lease.IsInvalid ? Marshal.GetLastWin32Error() : 0;
                    if (++queries == 1) childLease = lease; else parentLease = lease;
                    return ReadProcessFacts(lease, pid, full, error);
                };
                return identity + "; process={" + ObserveProcessForWindow(window, thread, process, extended, read, ReadWindowProcessIdentity) + "}";
            } finally {
                // Pin both process instances through the final HWND relation sample, even on exceptions.
                if (parentLease != null) parentLease.Dispose();
                if (childLease != null) childLease.Dispose();
            }
        }
        // ABI/layer exception: the inline managed harness cannot consume the C++
        // Commands adapter. Reuse the same query-only held-handle pattern as
        // HostedStockSurface and the bounded basic-information query from SanitizedEnvironment.
        // Both adapters hash the exact queried UTF-16LE path bytes with SHA-256.
        [StructLayout(LayoutKind.Sequential)]
        private struct ProcessBasicInformation {
            public IntPtr Reserved1, PebBaseAddress, Reserved2_0, Reserved2_1, UniqueProcessId, InheritedFromUniqueProcessId;
        }
        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        private static extern SafeProcessHandle OpenProcess(uint access, bool inherit, uint process);
        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)] private static extern uint GetProcessId(SafeProcessHandle process);
        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool GetProcessTimes(SafeProcessHandle process, out long created, out long exited, out long kernel, out long user);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool QueryFullProcessImageNameW(SafeProcessHandle process, uint flags, StringBuilder image, ref uint length);
        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool ProcessIdToSessionId(uint process, out uint session);
        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)] private static extern bool IsProcessInJob(SafeProcessHandle process, IntPtr job, out bool member);
        [DllImport("ntdll.dll", ExactSpelling = true)] private static extern int NtQueryInformationProcess(SafeProcessHandle process, uint informationClass,
            out ProcessBasicInformation information, uint length, IntPtr returnedLength);
        internal static string ProcessImageKind(string path) {
            int separator = Math.Max(path.LastIndexOf('\\'), path.LastIndexOf('/'));
            string leaf = path.Substring(separator + 1);
            foreach (string known in new[] { "WindowsTerminal.exe", "OpenConsole.exe", "conhost.exe", "pwsh.exe", "powershell.exe", "cmd.exe",
                "hosted-compute-agent", "hosted-compute-agent.exe", "RedSalamander.exe", "RedSalamanderSearchService.exe" })
                if (String.Equals(leaf, known, StringComparison.OrdinalIgnoreCase)) return known;
            return "other";
        }
        internal static string ProcessImageDigest(string path) {
            // Encoding.Unicode's default fallback would replace unpaired surrogates.
            // Windows chars are UTF-16LE code units; copy them verbatim, without a BOM/terminator.
            byte[] bytes = new byte[checked(path.Length * 2)];
            Buffer.BlockCopy(path.ToCharArray(), 0, bytes, 0, bytes.Length);
            using (var sha = System.Security.Cryptography.SHA256.Create())
                return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
        }
        private static HostedProcessFacts ReadProcessFacts(SafeProcessHandle process, uint processId, bool extended, int openError) {
            var result = new HostedProcessFacts();
            if (process == null || process.IsInvalid) { result.OpenError = openError; return result; }
            result.Opened = true;
            result.HandleProcess = GetProcessId(process);
            if (result.HandleProcess == 0) result.IdentityError = Marshal.GetLastWin32Error();
            if (result.HandleProcess != processId) return result;
            long exited, kernel, user;
            result.CreationAvailable = GetProcessTimes(process, out result.CreationTime, out exited, out kernel, out user);
            if (!result.CreationAvailable) result.CreationError = Marshal.GetLastWin32Error();
            if (!extended) return result;
            var image = new StringBuilder(4096); uint length = (uint)image.Capacity;
            result.ImageAvailable = QueryFullProcessImageNameW(process, 0, image, ref length);
            if (result.ImageAvailable) {
                string path = image.ToString();
                result.ImageKind = ProcessImageKind(path);
                result.ImageDigest = ProcessImageDigest(path);
                result.DigestAvailable = true;
            } else result.ImageError = Marshal.GetLastWin32Error();
            result.SessionAvailable = ProcessIdToSessionId(processId, out result.Session);
            if (!result.SessionAvailable) result.SessionError = Marshal.GetLastWin32Error();
            result.AnyJobAvailable = IsProcessInJob(process, IntPtr.Zero, out result.AnyJob);
            if (!result.AnyJobAvailable) result.JobError = Marshal.GetLastWin32Error();
            ProcessBasicInformation information;
            result.ParentStatus = NtQueryInformationProcess(process, 0, out information, (uint)Marshal.SizeOf<ProcessBasicInformation>(), IntPtr.Zero);
            long parent = information.InheritedFromUniqueProcessId.ToInt64();
            if (result.ParentStatus >= 0 && information.UniqueProcessId.ToInt64() == processId && parent > 0 && parent <= UInt32.MaxValue) {
                result.ParentAvailable = true; result.ParentProcess = (uint)parent;
            } else if (result.ParentStatus >= 0) result.ParentError = 13;
            return result;
        }
        // Synchronous bridge for stock preparation: the caller owns the captured
        // query-only lease. Never reopen the captured PID or select another HWND.
        public static string DescribeHeldProcess(IntPtr window, uint thread, uint process, SafeProcessHandle lease,
            long capturedCreation, bool extended) {
            SafeProcessHandle parentLease = null;
            try {
                Func<SafeProcessHandle, uint, bool, HostedProcessFacts> readHeld = (held, pid, full) => ReadProcessFacts(held, pid, full, 0);
                Func<uint, bool, HostedProcessFacts> readParent = (pid, full) => {
                    parentLease = OpenProcess(0x1000, false, pid);
                    int error = parentLease == null || parentLease.IsInvalid ? Marshal.GetLastWin32Error() : 0;
                    return ReadProcessFacts(parentLease, pid, full, error);
                };
                return ObserveHeldProcessForWindow(window, thread, process, lease, capturedCreation, extended, readHeld, readParent, ReadWindowProcessIdentity);
            } finally {
                if (parentLease != null) parentLease.Dispose();
            }
        }
        // Fake readers exercise the real borrowed-lease path without live desktop calls.
        internal static string ObserveHeldProcessForWindow(IntPtr window, uint thread, uint process, SafeProcessHandle lease,
            long capturedCreation, bool extended, Func<SafeProcessHandle,uint,bool,HostedProcessFacts> readHeld,
            Func<uint,bool,HostedProcessFacts> readParent, Func<IntPtr,Tuple<uint,uint,int>> readWindow) {
            bool borrowed = false;
            try {
                if (lease != null && !lease.IsInvalid) lease.DangerousAddRef(ref borrowed);
                int reads = 0;
                Func<uint,bool,HostedProcessFacts> read = (pid, full) => {
                    if (++reads == 1) {
                        if (pid != process) throw new InvalidOperationException("Captured process query mismatch.");
                        return readHeld(lease, pid, full);
                    }
                    return readParent(pid, full);
                };
                return ObserveCapturedProcessForWindow(window, thread, process, capturedCreation, extended, read, readWindow);
            } finally { if (borrowed) lease.DangerousRelease(); }
        }
        private static Tuple<uint, uint, int> ReadWindowProcessIdentity(IntPtr window) {
            uint process; uint thread = GetWindowThreadProcessId(window, out process);
            return Tuple.Create(thread, process, thread == 0 ? Marshal.GetLastWin32Error() : 0);
        }
        private static string FormatProcessFacts(HostedProcessFacts value, bool extended) {
            string basic = String.Format(System.Globalization.CultureInfo.InvariantCulture,
                "opened={0}; openError={1}; handlePid={2}; identityError={3}; creationKnown={4}; creationFileTime100ns={5}; creationError={6}",
                value.Opened, value.OpenError, value.HandleProcess, value.IdentityError, value.CreationAvailable, value.CreationTime, value.CreationError);
            if (!extended) return basic;
            string digest = value.ImageDigest ?? "";
            bool digestKnown = value.DigestAvailable && digest.Length == 64;
            foreach (char c in digest) if (!((c >= '0' && c <= '9') || (c >= 'a' && c <= 'f'))) digestKnown = false;
            // Even an injected backend cannot put a raw path or arbitrary name into diagnostics.
            string kind = ProcessImageKind(value.ImageKind ?? "");
            return basic + String.Format(System.Globalization.CultureInfo.InvariantCulture,
                "; imageKnown={0}; imageError={1}; imageKind={2}; pathDigestAlgorithm=SHA256-UTF16LE; pathDigestKnown={3}; pathDigest={4}; " +
                "sessionKnown={5}; session={6}; sessionError={7}; anyJobKnown={8}; anyJob={9}; jobError={10}; exactTestJob=unavailable; " +
                "parentKnown={11}; parentPid={12}; parentError={13}; parentNtStatus=0x{14:X8}",
                value.ImageAvailable, value.ImageError, kind, digestKnown, digestKnown ? digest : "unavailable",
                value.SessionAvailable, value.Session, value.SessionError, value.AnyJobAvailable, value.AnyJob, value.JobError,
                value.ParentAvailable, value.ParentProcess, value.ParentError, unchecked((uint)value.ParentStatus));
        }
        // Fake readers exercise the actual orchestration; this is not a process-control seam.
        internal static string ObserveProcessForWindow(IntPtr window, uint thread, uint process, bool extended,
            Func<uint, bool, HostedProcessFacts> readProcess, Func<IntPtr, Tuple<uint, uint, int>> readWindow) {
            return ObserveCapturedProcessForWindow(window, thread, process, 0, extended, readProcess, readWindow);
        }
        internal static string ObserveCapturedProcessForWindow(IntPtr window, uint thread, uint process, long capturedCreation, bool extended,
            Func<uint, bool, HostedProcessFacts> readProcess, Func<IntPtr, Tuple<uint, uint, int>> readWindow) {
            DateTimeOffset observedUtc = DateTimeOffset.UtcNow;
            if (thread == 0 || process == 0) return "instanceAvailable=False; unavailable=InvalidWindowIdentity";
            HostedProcessFacts child = readProcess(process, extended);
            bool instance = child.Opened && child.HandleProcess == process && child.CreationAvailable && child.CreationTime > 0;
            bool creationMatch = capturedCreation > 0 && instance && child.CreationTime == capturedCreation;
            if (capturedCreation != 0) instance = instance && creationMatch;
            HostedProcessFacts parent = new HostedProcessFacts(); bool parentQueried = false, compatible = false;
            if (extended && instance && child.ParentAvailable && child.ParentProcess != 0 && child.ParentProcess != process) {
                parentQueried = true; parent = readProcess(child.ParentProcess, false);
                compatible = parent.Opened && parent.HandleProcess == child.ParentProcess && parent.CreationAvailable &&
                    parent.CreationTime > 0 && parent.CreationTime <= child.CreationTime;
            }
            var final = readWindow(window);
            bool stable = final.Item1 != 0 && final.Item1 == thread && final.Item2 == process;
            return String.Format(System.Globalization.CultureInfo.InvariantCulture,
                "observedUtc={0:o}; extended={1}; instanceAvailable={2}; {3}; parentQueried={4}; parent={{{5}}}; parentCreationCompatible={6}; " +
                "relationStable={7}; finalPid={8}; finalThread={9}; relationError={10}; capturedCreationFileTime100ns={11}; creationMatchesCapture={12}; " +
                "childReads=1; parentReads={13}; relationReads=1; sequential observations only; parent compatibility is not creator/ownership proof",
                observedUtc, extended, instance, FormatProcessFacts(child, extended), parentQueried, FormatProcessFacts(parent, false), compatible,
                stable, final.Item2, final.Item1, final.Item3, capturedCreation, creationMatch, parentQueried ? 1 : 0);
        }
        [DllImport("user32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool EnumDisplaySettingsW(string device, int index, ref DisplayMode mode);
        [DllImport("user32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        public static extern int ChangeDisplaySettingsExW(string device, ref DisplayMode mode, IntPtr window, uint flags, IntPtr reserved);
        [DllImport("user32.dll", EntryPoint = "SystemParametersInfoW", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetWorkArea(uint action, uint parameter, ref Rectangle area, uint flags);
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] public static extern int GetSystemMetrics(int index);
        [DllImport("user32.dll", SetLastError = true)] public static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("user32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        public static extern int GetClassNameW(IntPtr window, StringBuilder name, int count);
    }
}
'@
    # Add-Type cannot replace an existing type. Bind the normalized template before
    # accepting a cached type; reflection of a literal field invokes no native code.
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $sourceHash = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($nativeSource.Replace("`r`n", "`n")))).Replace('-', '').ToLowerInvariant()
    } finally { $sha.Dispose() }
    $loaded = 'RedSalamander.Testing.HostedDesktopNative' -as [type]
    if ($null -ne $loaded) {
        $field = $loaded.GetField('ImplementationSourceHash', [Reflection.BindingFlags]::Static -bor [Reflection.BindingFlags]::NonPublic)
        if ($null -eq $field -or [string]$field.GetRawConstantValue() -cne $sourceHash) {
            throw 'Hosted desktop native source differs from the loaded type; start a fresh PowerShell process.'
        }
        return
    }
    Add-Type -TypeDefinition ($nativeSource.Replace('__RS_HOSTED_NATIVE_SOURCE_HASH__', $sourceHash))
}

function Initialize-RSHostedStockSurfaceNative {
    Initialize-RSHostedDesktopNative
    if ('RedSalamander.Testing.HostedStockSurface' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using Microsoft.Win32.SafeHandles;
namespace RedSalamander.Testing {
    // Only the three explicitly approved hosted stock windows may be closed.
    // A retained process handle and a fresh HWND/thread/session check precede WM_CLOSE.
    public sealed class HostedStockSurface : IDisposable {
        private sealed class DesktopHandle : SafeHandleZeroOrMinusOneIsInvalid {
            public DesktopHandle() : base(true) {}
            [DllImport("user32.dll", ExactSpelling=true)] [return:MarshalAs(UnmanagedType.Bool)] static extern bool CloseDesktop(IntPtr h);
            protected override bool ReleaseHandle() { return CloseDesktop(handle); }
        }
        [DllImport("user32.dll", ExactSpelling=true, SetLastError=true)] static extern IntPtr GetProcessWindowStation();
        [DllImport("user32.dll", ExactSpelling=true, SetLastError=true)] static extern IntPtr GetThreadDesktop(uint tid);
        [DllImport("user32.dll", ExactSpelling=true, SetLastError=true)] static extern DesktopHandle OpenInputDesktop(uint flags,bool inherit,uint access);
        [DllImport("user32.dll", CharSet=CharSet.Unicode, ExactSpelling=true, SetLastError=true)] [return:MarshalAs(UnmanagedType.Bool)] static extern bool GetUserObjectInformationW(IntPtr h,int index,StringBuilder name,uint bytes,out uint needed);
        [DllImport("user32.dll", ExactSpelling=true)] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll", ExactSpelling=true)] static extern IntPtr GetShellWindow();
        [DllImport("user32.dll", ExactSpelling=true)] static extern uint GetWindowThreadProcessId(IntPtr h,out uint p);
        [DllImport("user32.dll", CharSet=CharSet.Unicode, ExactSpelling=true)] static extern int GetWindowTextW(IntPtr h,StringBuilder s,int n);
        [DllImport("user32.dll", CharSet=CharSet.Unicode, ExactSpelling=true)] static extern int GetClassNameW(IntPtr h,StringBuilder s,int n);
        [DllImport("user32.dll", ExactSpelling=true)] [return:MarshalAs(UnmanagedType.Bool)] static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll", ExactSpelling=true)] [return:MarshalAs(UnmanagedType.Bool)] static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll", ExactSpelling=true, SetLastError=true)] [return:MarshalAs(UnmanagedType.Bool)] static extern bool PostMessageW(IntPtr h,uint m,UIntPtr w,IntPtr l);
        [DllImport("kernel32.dll", ExactSpelling=true, SetLastError=true)] static extern SafeProcessHandle OpenProcess(uint access,bool inherit,uint pid);
        [DllImport("kernel32.dll", ExactSpelling=true)] static extern uint GetCurrentProcessId();
        [DllImport("kernel32.dll", ExactSpelling=true)] static extern uint GetCurrentThreadId();
        [DllImport("kernel32.dll", ExactSpelling=true, SetLastError=true)] static extern uint GetProcessId(SafeProcessHandle process);
        [DllImport("kernel32.dll", ExactSpelling=true, SetLastError=true)] [return:MarshalAs(UnmanagedType.Bool)] static extern bool ProcessIdToSessionId(uint pid,out uint session);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, ExactSpelling=true, SetLastError=true)] [return:MarshalAs(UnmanagedType.Bool)] static extern bool QueryFullProcessImageNameW(SafeProcessHandle p,uint flags,StringBuilder s,ref uint n);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, ExactSpelling=true)] static extern int GetApplicationUserModelId(SafeProcessHandle p,ref uint n,StringBuilder s);
        [DllImport("dwmapi.dll", ExactSpelling=true)] static extern int DwmGetWindowAttribute(IntPtr h,uint attr,out uint value,uint size);
        [DllImport("kernel32.dll", ExactSpelling=true, SetLastError=true)] [return:MarshalAs(UnmanagedType.Bool)] static extern bool GetProcessTimes(SafeProcessHandle p,out long created,out long exited,out long kernel,out long user);
        private sealed class ArgumentHandle : SafeHandleZeroOrMinusOneIsInvalid {
            public ArgumentHandle():base(true) {}
            [DllImport("kernel32.dll", ExactSpelling=true)] static extern IntPtr LocalFree(IntPtr h);
            protected override bool ReleaseHandle(){return LocalFree(handle)==IntPtr.Zero;}
        }
        [DllImport("shell32.dll", CharSet=CharSet.Unicode, ExactSpelling=true, SetLastError=true)] static extern ArgumentHandle CommandLineToArgvW(string command,out int count);
        private readonly SafeProcessHandle process;
        private readonly IntPtr window;
        private bool closed, wslAuthorized;
        private long wslCreationFileTime;
        public string CapturedUtc { get; private set; }
        public bool CreationKnown { get; private set; }
        public long CreationFileTime100ns { get; private set; }
        public int CreationError { get; private set; }
        public bool CloseRequested { get { return closed; } }
        public int WslArgumentCount { get; private set; }
        public bool WslArgumentMatch { get; private set; }
        public long WslCreationUtcTicks { get; private set; }
        public bool WslCreationMatch { get; private set; }
        public string Kind { get; private set; }
        public long Window { get { return window.ToInt64(); } }
        public uint Thread { get; private set; }
        public uint Process { get; private set; }
        public uint Session { get; private set; }
        public string Title { get; private set; }
        public string Class { get; private set; }
        public string Image { get; private set; }
        public string ApplicationId { get; private set; }
        public int ApplicationIdStatus { get; private set; }
        public string ForegroundDesktop { get; private set; }
        public int ForegroundDesktopError { get; private set; }
        private HostedStockSurface(IntPtr h,uint tid,uint pid,uint session,SafeProcessHandle p,string title,string cls,string image,string app,string kind) {
            window=h;Thread=tid;Process=pid;Session=session;process=p;Title=title;Class=cls;Image=image;ApplicationId=app;Kind=kind;
        }
        // This bridge borrows the original lease synchronously; only the canonical
        // observer may interpret process facts. Diagnostics never change classification.
        public string DescribeCapturedProcess(Func<IntPtr,uint,uint,SafeProcessHandle,long,bool,string> observe) {
            try { return observe(window,Thread,Process,process,CreationKnown && CreationFileTime100ns > 0 ? CreationFileTime100ns : -1,true); }
            catch(Exception error) when (!(error is OutOfMemoryException) && !(error is StackOverflowException) && !(error is AccessViolationException)) {
                return "instanceAvailable=False; unavailable="+error.GetType().Name;
            }
        }
        private static void RequireHostedArm64() {
            if(Environment.GetEnvironmentVariable("RS_HOSTED_ARM64_STOCK_PREPARATION")!="1" ||
               Environment.GetEnvironmentVariable("GITHUB_ACTIONS")!="true" || Environment.GetEnvironmentVariable("RUNNER_ENVIRONMENT")!="github-hosted" ||
               Environment.GetEnvironmentVariable("GITHUB_REPOSITORY")!="RedSalamanders/RedSalamander" ||
               RuntimeInformation.OSArchitecture!=Architecture.Arm64 || RuntimeInformation.ProcessArchitecture!=Architecture.Arm64)
                throw new InvalidOperationException("Stock surface preparation is limited to the explicitly selected project-hosted native ARM64 role.");
        }
        private static string ObjectName(IntPtr h) {
            if(h==IntPtr.Zero)throw new InvalidOperationException("Desktop or window station is unavailable.");
            var name=new StringBuilder(256);uint needed;
            if(!GetUserObjectInformationW(h,2,name,(uint)(name.Capacity*2),out needed))throw new Win32Exception(Marshal.GetLastWin32Error(),"Cannot identify desktop or station.");
            return name.ToString();
        }
        private static void RequireDefault(uint thread) {
            if(ObjectName(GetProcessWindowStation())!="WinSta0" || ObjectName(GetThreadDesktop(GetCurrentThreadId()))!="Default")
                throw new InvalidOperationException("Stock preparation requires WinSta0 and the Default caller desktop.");
            using(var input=OpenInputDesktop(0,false,1)) {
                if(input==null || input.IsInvalid || ObjectName(input.DangerousGetHandle())!="Default")
                    throw new InvalidOperationException("Stock preparation requires the Default input desktop.");
            }
        }
        private static string ReadTitle(IntPtr h) {var s=new StringBuilder(1024);GetWindowTextW(h,s,s.Capacity);return s.ToString();}
        private static string ReadClass(IntPtr h) {var s=new StringBuilder(256);GetClassNameW(h,s,s.Capacity);return s.ToString();}
        private static string ReadImage(SafeProcessHandle p) {uint n=4096;var s=new StringBuilder((int)n);if(!QueryFullProcessImageNameW(p,0,s,ref n))throw new Win32Exception(Marshal.GetLastWin32Error(),"Cannot identify the hosted foreground image.");return s.ToString();}
        private static string ReadApp(SafeProcessHandle p,out int status) {uint n=2048;var s=new StringBuilder((int)n);status=GetApplicationUserModelId(p,ref n,s);return status==0?s.ToString():"";}
        private static string Classify(IntPtr h,string title,string cls,string image,string app,int appStatus) {
            string windows=Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            if(h==GetShellWindow() && cls=="Progman" && String.Equals(image,System.IO.Path.Combine(windows,"explorer.exe"),StringComparison.OrdinalIgnoreCase))return "Shell";
            if(title=="Microsoft account" && cls=="Windows.UI.Core.CoreWindow" && app=="Microsoft.Windows.CloudExperienceHost_cw5n1h2txyewy!App" &&
               String.Equals(image,System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System),"WWAHost.exe"),StringComparison.OrdinalIgnoreCase))return "Account";
            if(title=="Search" && cls=="Windows.UI.Core.CoreWindow" && app=="MicrosoftWindows.Client.CBS_cw5n1h2txyewy!CortanaUI" &&
               String.Equals(image,System.IO.Path.Combine(windows,"SystemApps","MicrosoftWindows.Client.CBS_cw5n1h2txyewy","SearchHost.exe"),StringComparison.OrdinalIgnoreCase))return "Search";
            if(ConsoleIdentityMatches(title,cls,image,app,appStatus,System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System),"wsl.exe")))return "WslStartup";
            // Observation only: the hosted agent can become foreground after startup windows retire.
            // It is never included in RequestClose's action allowlist.
            if(ConsoleIdentityMatches(title,cls,image,app,appStatus,System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData),"GitHub","HostedComputeAgent","hosted-compute-agent")))return "RunnerConsole";
            return "Unknown";
        }
        internal static bool ConsoleIdentityMatches(string title,string cls,string image,string app,int appStatus,string expected) {
            return cls=="ConsoleWindowClass" && String.IsNullOrEmpty(app) && appStatus==15703 &&
                String.Equals(title,expected,StringComparison.OrdinalIgnoreCase) && String.Equals(image,expected,StringComparison.OrdinalIgnoreCase);
        }
        internal static bool WslArgumentsMatch(string[] args,string image) {
            return args!=null && args.Length==4 &&
                (String.Equals(args[0],image,StringComparison.OrdinalIgnoreCase) || String.Equals(args[0],"wsl.exe",StringComparison.OrdinalIgnoreCase)) &&
                args[1]=="--update" && args[2]=="--confirm" && args[3]=="--prompt-before-exit";
        }
        internal static bool WslCreationMatches(long capturedTicks,long queriedTicks) {
            // CIM timestamps have microsecond precision; accept only its sub-microsecond rounding difference.
            return capturedTicks>0 && queriedTicks>0 && Math.Abs(capturedTicks-queriedTicks)<10;
        }
        public void AuthorizeWsl(string command,long queriedCreationTicks) {
            RequireHostedArm64(); RequireDefault(Thread);
            if(Kind!="WslStartup" || closed || process==null || process.IsInvalid)throw new InvalidOperationException("WSL authorization requires the captured approved console.");
            long created,exited,kernel,user;
            if(!GetProcessTimes(process,out created,out exited,out kernel,out user))throw new Win32Exception(Marshal.GetLastWin32Error(),"Cannot bind WSL process creation.");
            WslCreationUtcTicks=DateTime.FromFileTimeUtc(created).Ticks;
            WslCreationMatch=WslCreationMatches(WslCreationUtcTicks,queriedCreationTicks);
            if(!WslCreationMatch)throw new InvalidOperationException("WSL process creation identity does not match CIM.");
            if(String.IsNullOrWhiteSpace(command))throw new InvalidOperationException("WSL startup argument sequence is unavailable or mismatched.");
            int count=0; using(var argv=CommandLineToArgvW(command,out count)) {
                WslArgumentCount=count;
                if(argv==null || argv.IsInvalid || count!=4)throw new InvalidOperationException("WSL startup argument sequence is unavailable or mismatched.");
                var values=new string[count];for(int i=0;i<count;i++)values[i]=Marshal.PtrToStringUni(Marshal.ReadIntPtr(argv.DangerousGetHandle(),i*IntPtr.Size));
                WslArgumentMatch=WslArgumentsMatch(values,Image);
                if(!WslArgumentMatch)throw new InvalidOperationException("WSL startup argument sequence is unavailable or mismatched.");
            }
            wslCreationFileTime=created;wslAuthorized=true;
        }
        public static HostedStockSurface Capture(bool allowUnavailableIdentity) {
            RequireHostedArm64();IntPtr h=GetForegroundWindow();uint pid;uint tid=GetWindowThreadProcessId(h,out pid);RequireDefault(tid);
            if(h==IntPtr.Zero && pid==0 && tid==0 && GetForegroundWindow()==IntPtr.Zero)return new HostedStockSurface(h,0,0,0,null,"","","","","Empty");
            if(h==IntPtr.Zero || pid==0 || tid==0) {
                if(allowUnavailableIdentity)return null;
                throw new InvalidOperationException("Foreground identity is unavailable.");
            }
            uint session,own;if(!ProcessIdToSessionId(pid,out session) || !ProcessIdToSessionId(GetCurrentProcessId(),out own) || session!=own)
                throw new InvalidOperationException("Foreground and runner session differ or are unavailable.");
            var p=OpenProcess(0x1000,false,pid);if(p==null || p.IsInvalid){int error=Marshal.GetLastWin32Error();if(p!=null)p.Dispose();throw new Win32Exception(error,"Cannot retain the foreground process.");}
            bool transferred=false;
            try {
                int appStatus;string title=ReadTitle(h),cls=ReadClass(h),image=ReadImage(p),app=ReadApp(p,out appStatus);
                string capturedUtc=DateTimeOffset.UtcNow.ToString("o",System.Globalization.CultureInfo.InvariantCulture);
                long created,exited,kernel,user;
                bool creationKnown=GetProcessTimes(p,out created,out exited,out kernel,out user);
                int creationError=creationKnown ? 0 : Marshal.GetLastWin32Error();
                uint currentPid;uint currentTid=GetWindowThreadProcessId(h,out currentPid);
                if(GetProcessId(p)!=pid || GetForegroundWindow()!=h || currentPid!=pid || currentTid!=tid)throw new InvalidOperationException("Foreground changed while captured.");
                string kind=Classify(h,title,cls,image,app,appStatus);
                if(kind=="WslStartup" && !IsWindowVisible(h))kind="HiddenWsl";
                var result=new HostedStockSurface(h,tid,pid,session,p,title,cls,image,app,kind);result.ApplicationIdStatus=appStatus;
                result.CapturedUtc=capturedUtc;
                result.CreationKnown=creationKnown;
                result.CreationFileTime100ns=created;
                result.CreationError=creationError;
                // Foreign thread desktop access is often denied by hosted Windows. It is
                // diagnostic only; WinSta0, caller/input Default and session are required.
                IntPtr foregroundDesktop=GetThreadDesktop(tid);
                if(foregroundDesktop==IntPtr.Zero)result.ForegroundDesktopError=Marshal.GetLastWin32Error();
                else {var name=new StringBuilder(256);uint needed;if(GetUserObjectInformationW(foregroundDesktop,2,name,(uint)(name.Capacity*2),out needed))result.ForegroundDesktop=name.ToString();else result.ForegroundDesktopError=Marshal.GetLastWin32Error();}
                transferred=true;return result;
            } finally { if(!transferred)p.Dispose(); }
        }
        private bool ProcessExited() {
            if(process==null || process.IsInvalid)return false;
            long created,exited,kernel,user;
            return GetProcessTimes(process,out created,out exited,out kernel,out user) && exited!=0;
        }
        public static bool EvaluateRetirementState(string kind,bool windowExists,bool sameOwner,bool isForeground,bool windowVisible,bool dwmCloaked,bool processExited) {
            if(kind=="Search"){
                return !windowExists || (sameOwner && !isForeground && (!windowVisible || dwmCloaked));
            }
            if(kind=="WslStartup"){
                return !windowExists && processExited;
            }
            return !windowExists || processExited;
        }
        private bool Retired() {
            bool windowExists=IsWindow(window);
            bool processExited=ProcessExited();
            if(!windowExists){
                return EvaluateRetirementState(Kind,false,false,false,false,false,processExited);
            }
            uint pid;uint tid=GetWindowThreadProcessId(window,out pid);
            bool sameOwner=pid==Process && tid==Thread;
            bool isForeground=GetForegroundWindow()==window;
            if(!sameOwner || isForeground)return false;
            bool hidden=!IsWindowVisible(window);
            bool cloaked=false;
            if(!hidden && Kind=="Search"){uint mask;int hr=DwmGetWindowAttribute(window,14,out mask,sizeof(uint));cloaked=hr>=0 && mask==2u;}
            if(!EvaluateRetirementState(Kind,true,sameOwner,isForeground,!hidden,cloaked,processExited))return false;
            if(!IsWindow(window)){
                return EvaluateRetirementState(Kind,false,false,false,false,false,ProcessExited());
            }
            tid=GetWindowThreadProcessId(window,out pid);
            return EvaluateRetirementState(Kind,true,pid==Process && tid==Thread,GetForegroundWindow()==window,!hidden,cloaked,ProcessExited());
        }
        public void RequestClose() {
            RequireHostedArm64();RequireDefault(Thread);
            if(closed || (Kind!="Account" && Kind!="Search" && Kind!="WslStartup") || process==null || process.IsInvalid || (Kind=="WslStartup" && !wslAuthorized))throw new InvalidOperationException("Only one close for a captured approved stock surface is allowed.");
            uint pid;uint tid=GetWindowThreadProcessId(window,out pid);uint session, ownSession;int appStatus;string app=ReadApp(process,out appStatus);
            if(GetForegroundWindow()!=window || pid!=Process || tid!=Thread || GetProcessId(process)!=Process ||
               !ProcessIdToSessionId(pid,out session) || !ProcessIdToSessionId(GetCurrentProcessId(),out ownSession) || session!=Session || session!=ownSession || ReadTitle(window)!=Title || ReadClass(window)!=Class ||
               app!=ApplicationId || appStatus!=ApplicationIdStatus || !String.Equals(ReadImage(process),Image,StringComparison.OrdinalIgnoreCase) ||
               Classify(window,Title,Class,Image,ApplicationId,appStatus)!=Kind)
                throw new InvalidOperationException("Approved stock surface changed before close.");
            if(Kind=="WslStartup") {
                if(!IsWindowVisible(window))throw new InvalidOperationException("WSL startup console is no longer visible.");
                long created,exited,kernel,user;
                if(!GetProcessTimes(process,out created,out exited,out kernel,out user) || created!=wslCreationFileTime)
                    throw new InvalidOperationException("WSL process creation identity changed before close.");
            }
            closed=true;
            if(!PostMessageW(window,0x0010,UIntPtr.Zero,IntPtr.Zero))throw new Win32Exception(Marshal.GetLastWin32Error(),"Approved stock surface refused WM_CLOSE.");
            var timer=System.Diagnostics.Stopwatch.StartNew();
            while(!Retired() && timer.ElapsedMilliseconds<5000)System.Threading.Thread.Sleep(25);
            if(!Retired())throw new InvalidOperationException("Approved stock surface did not retire within five seconds.");
        }
        public void Dispose() { if(process!=null)process.Dispose(); }
    }
}
'@
}

function Get-RSHostedDesktopState {
    Initialize-RSHostedDesktopNative
    $mode = [RedSalamander.Testing.DisplayMode]::new()
    $mode.Size = 220
    if (-not [RedSalamander.Testing.HostedDesktopNative]::EnumDisplaySettingsW([NullString]::Value, -1, [ref]$mode)) {
        throw 'Cannot read the current hosted display mode.'
    }
    $work = [RedSalamander.Testing.Rectangle]::new()
    if (-not [RedSalamander.Testing.HostedDesktopNative]::GetWorkArea(0x30, 0, [ref]$work, 0)) {
        throw 'Cannot read the hosted desktop work area.'
    }
    $foreground = [RedSalamander.Testing.HostedDesktopNative]::GetForegroundWindow()
    $foregroundProcess = [uint32]0
    $foregroundThread = [RedSalamander.Testing.HostedDesktopNative]::GetWindowThreadProcessId($foreground, [ref]$foregroundProcess)
    $className = [Text.StringBuilder]::new(256)
    $null = [RedSalamander.Testing.HostedDesktopNative]::GetClassNameW($foreground, $className, $className.Capacity)
    $foregroundOwner = if ($foregroundProcess -eq 0) { $null } else { Get-Process -Id $foregroundProcess -ErrorAction SilentlyContinue }
    $processName = if ($null -eq $foregroundOwner) { '' } else { $foregroundOwner.ProcessName }
    $screenWidth = [RedSalamander.Testing.HostedDesktopNative]::GetSystemMetrics(0)
    if ($screenWidth -le 0) { throw 'Cannot determine the hosted display coordinate scale.' }
    [pscustomobject]@{
        Mode = $mode
        Width = [int]$mode.Width
        Height = [int]$mode.Height
        CoordinateScale = [double]$mode.Width / $screenWidth
        WorkWidth = $work.Right - $work.Left
        WorkHeight = $work.Bottom - $work.Top
        Session = [Diagnostics.Process]::GetCurrentProcess().SessionId
        ForegroundThread = $foregroundThread
        ForegroundProcess = $foregroundProcess
        ForegroundName = $processName
        ForegroundClass = $className.ToString()
        DesktopContext = [RedSalamander.Testing.HostedDesktopNative]::ReadDesktopContext($foregroundThread)
    }
}

function Get-RSHostedForegroundQueueDiagnostics {
    # Private cold DesktopProbe seam; never used by acquisition or restoration.
    Initialize-RSHostedDesktopNative
    [RedSalamander.Testing.HostedDesktopNative]::ReadForegroundQueueDiagnostics()
}

function Get-RSHostedDesktopDiagnostics {
    <#
    .SYNOPSIS
        Reads hosted desktop identities and individual access errors.
    .DESCRIPTION
        Refuses outside GitHub Actions. Reads the calling window station and desktop,
        input desktop and foreground thread desktop, alongside display/session facts.
        Unavailable names retain their Windows error; they do not establish a mismatch.
        Does not send input, activate windows or change display/session settings.
        Adds one non-atomic, four-identity-sample comparison of the HWND-derived
        thread and documented foreground-zero GUI query. Errors and bounded class
        observations are evidence only; changed identities prohibit interpretation.
    .OUTPUTS
        A diagnostic object, excluding the native display-mode restoration structure.
    .NOTES
        Read-only Windows GitHub Actions diagnostics; creates no qualification receipt.
    .EXAMPLE
        Get-RSHostedDesktopDiagnostics | ConvertTo-Json -Depth 5
    #>
    [CmdletBinding()]
    param()
    if ($env:GITHUB_ACTIONS -cne 'true') { throw 'Hosted desktop diagnostics are restricted to GitHub Actions.' }
    $diagnostics = Get-RSHostedDesktopState | Select-Object * -ExcludeProperty Mode
    $diagnostics | Add-Member -NotePropertyName ForegroundQueue -NotePropertyValue (Get-RSHostedForegroundQueueDiagnostics)
    $diagnostics
}

function Get-RSHostedDisplayModes {
    Initialize-RSHostedDesktopNative
    for ($index = 0; $index -lt 4096; $index++) {
        $mode = [RedSalamander.Testing.DisplayMode]::new()
        $mode.Size = 220
        if (-not [RedSalamander.Testing.HostedDesktopNative]::EnumDisplaySettingsW([NullString]::Value, $index, [ref]$mode)) { return }
        $mode
    }
    throw 'Hosted display mode enumeration exceeded its safety bound.'
}

function Get-RSHostedInputDesktopRequest {
    <#
    .SYNOPSIS
        Selects the rendered Default-desktop fixture for this project's hosted native entries.
    .DESCRIPTION
        Returns default only on this project's GitHub-hosted runner. Paired comparisons
        retain the original desktop so a historical baseline and current candidate use
        the same fixture. This policy performs no native calls or environment mutation.
    .PARAMETER PairedComparison
        Preserves the original input desktop for both sides of a matched study.
    .OUTPUTS
        The string default, or null to retain the original desktop without a boundary.
    .EXAMPLE
        Get-RSHostedInputDesktopRequest -PairedComparison:$false
    #>
    [CmdletBinding()]
    param([switch]$PairedComparison)
    if ($PairedComparison -or $env:GITHUB_ACTIONS -cne 'true' -or
        $env:RUNNER_ENVIRONMENT -cne 'github-hosted' -or $env:GITHUB_REPOSITORY -cne 'RedSalamanders/RedSalamander') {
        return $null
    }
    'default'
}

function Get-RSHostedStockPreparationRequest {
    <#
    .SYNOPSIS
        Selects the approved stock-surface preparation for an eligible hosted ARM64 native role.
    .DESCRIPTION
        Returns 1 only for this repository's native ARM64 hosted ReleaseTest or an interactive
        Qualification. Local, x64, self-hosted, other repositories and paired studies return null.
        This pure policy performs no desktop calls. The native guard independently verifies the host.
    .PARAMETER Phase
        Canonical project adapter phase.
    .PARAMETER Platform
        Canonical native target platform.
    .PARAMETER QualificationScope
        Canonical project adapter scope; paired studies and read-only probes are excluded.
    .PARAMETER OsArchitecture
        Policy-test override; the native action independently verifies the actual OS architecture.
    .PARAMETER ProcessArchitecture
        Policy-test override; the native action independently verifies the actual process architecture.
    .OUTPUTS
        String 1 for the approved role, otherwise null.
    .EXAMPLE
        Get-RSHostedStockPreparationRequest -Phase ReleaseTest -Platform ARM64 -QualificationScope Normal
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Phase,[Parameter(Mandatory)][string]$Platform,
          [Parameter(Mandatory)][string]$QualificationScope,
          [string]$OsArchitecture=[Runtime.InteropServices.RuntimeInformation]::OSArchitecture.ToString(),
          [string]$ProcessArchitecture=[Runtime.InteropServices.RuntimeInformation]::ProcessArchitecture.ToString())
    if($Platform -cne 'ARM64' -or $OsArchitecture -cne 'Arm64' -or $ProcessArchitecture -cne 'Arm64' -or
       $env:GITHUB_ACTIONS -cne 'true' -or $env:RUNNER_ENVIRONMENT -cne 'github-hosted' -or
       $env:GITHUB_REPOSITORY -cne 'RedSalamanders/RedSalamander' -or
       $QualificationScope -cin @('R0ePaired','DesktopProbe') -or
       ($Phase -cne 'ReleaseTest' -and ($Phase -cne 'Qualification' -or $QualificationScope -cnotin @('Normal','Full','CommandsHandoff','FileOpsVolumes','ViewerSpaceCapture','CommandsUiAttribution')))) {return $null}
    '1'
}

# WSL alone needs query-only command-line and creation-time evidence; the held
# native process handle validates that CIM refers to the same process instance.
function Get-RSHostedWslProcess {
    param([Parameter(Mandatory)][uint32]$ProcessId)
    Get-CimInstance -ClassName Win32_Process -Filter ("ProcessId = {0}" -f $ProcessId) -ErrorAction Stop
}

function Get-RSHostedStockSurface {
    param([switch]$AllowUnavailableIdentity)
    Initialize-RSHostedStockSurfaceNative
    [RedSalamander.Testing.HostedStockSurface]::Capture($AllowUnavailableIdentity.IsPresent)
}

function Invoke-RSHostedArm64StockPreparation {
    <#
    .SYNOPSIS
        Prepare the hosted ARM64 Default desktop for an interactive native entry.
    .DESCRIPTION
        Under the runner's existing interactive mutex, inspects only the foreground and may
        request one ordinary close each for the explicitly approved stock Microsoft account,
        Search and exact WSL update startup windows. WSL additionally requires matching
        held-process/CIM creation identity and the exact parsed update arguments. Exact image, AUMID, class, title, session, desktop and captured
        HWND/thread/process identity are checked with retained process handles. The exact same-session
        GitHub compute-agent console is observed without a close request. Unknown surfaces
        fail closed. A bounded five-second observation after account close catches the delayed
        Search transition. A hidden WSL console stays observation-only within the current
        startup deadline. A persistent hidden foreground fails setup. No input,
        process termination, generic window dismissal or policy
        change is performed. Each close has a create-only intent and result under the marked root.
    .PARAMETER RepoRoot
        Project checkout for the current runner entry and sandbox ownership check.
    .OUTPUTS
        The source-bound audit location and any WSL process instance closed during startup.
    .EXAMPLE
        Invoke-RSHostedArm64StockPreparation -RepoRoot $PWD
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$RepoRoot)
    if($env:RS_HOSTED_ARM64_STOCK_PREPARATION -cne '1' -or
       $env:GITHUB_ACTIONS -cne 'true' -or $env:RUNNER_ENVIRONMENT -cne 'github-hosted' -or
       $env:GITHUB_REPOSITORY -cne 'RedSalamanders/RedSalamander' -or
       [Runtime.InteropServices.RuntimeInformation]::OSArchitecture.ToString() -cne 'Arm64' -or
       [Runtime.InteropServices.RuntimeInformation]::ProcessArchitecture.ToString() -cne 'Arm64'){
        throw 'Stock-surface preparation is restricted to the selected project-hosted native ARM64 role.'
    }
    Import-Module (Join-Path $PSScriptRoot 'TestSandbox.psm1')
    $root=Assert-RSTestSandboxContainedPath -TestRoot $env:REDSALAMANDER_TEST_ROOT -Path $env:REDSALAMANDER_TEST_ROOT
    $directory=Assert-RSTestSandboxContainedPath -TestRoot $root -Path (Join-Path $root ('evidence/hosted-stock-preparation/'+[guid]::NewGuid().ToString('N'))) -RequireDescendant
    if(Test-Path -LiteralPath $directory){throw 'Stock preparation audit directory already exists.'}
    [void][IO.Directory]::CreateDirectory($directory)
    $headCapture = Invoke-RSCapturedProcess -StandardOutputEncoding ([Text.UTF8Encoding]::new($false)) -FilePath 'git' -Arguments @('-C', $RepoRoot, 'rev-parse', 'HEAD') -WorkingDirectory $RepoRoot
    $sourceHead = ($headCapture.StdOut | Out-String).Trim()
    if ($headCapture.ExitCode -ne 0 -or $sourceHead -cnotmatch '^[0-9a-f]{40}$') { throw 'Cannot bind stock preparation to the exact checkout head.' }
    $startupWsl = Invoke-RSHostedStockPreparationCore -Directory $directory -SourceHead $sourceHead
    Write-Host ("Hosted ARM64 stock preparation audit: $directory")
    return [pscustomobject]@{ TestRoot=$root; Directory=$directory; SourceHead=$sourceHead; StartupWsl=$startupWsl }
}

# A retained stock capture supplies the exact target and all close authorization.
function Invoke-RSHostedStockClose {
    param([Parameter(Mandatory)]$Surface, [Parameter(Mandatory)][string]$Directory,
          [Parameter(Mandatory)][string]$SourceHead, $RetirementDesktop, $StartupWsl, [int]$NativeExitCode)

    $isWsl = $Surface.Kind -ceq 'WslStartup'
    $stem = $Surface.Kind.ToLowerInvariant()
    if ($null -ne $RetirementDesktop) {
        if (-not $isWsl) { throw 'Only the verified WSL updater can be closed during hosted retirement.' }
        $stem = 'retirement-' + $stem
    }
    $intentPath = Join-Path $Directory ($stem + '-intent.json')
    $resultPath = Join-Path $Directory ($stem + '-result.json')
    $intent = [ordered]@{
        schema='red-salamander.hosted-stock-intent.v1'; kind=$Surface.Kind; window=$Surface.Window
        thread=$Surface.Thread; process=$Surface.Process; session=$Surface.Session; title=$Surface.Title
        class=$Surface.Class; image=$Surface.Image; application_id=$Surface.ApplicationId
        foreground_desktop=$Surface.ForegroundDesktop; foreground_desktop_error=$Surface.ForegroundDesktopError
        source_head=$SourceHead; requested_utc=[DateTimeOffset]::UtcNow.ToString('o')
    }
    if ($null -ne $RetirementDesktop) { $intent['entry_exit_code'] = $NativeExitCode }
    $bytes = [Text.UTF8Encoding]::new($false).GetBytes(($intent | ConvertTo-Json -Depth 4))
    $stream = [IO.File]::Open($intentPath,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::Read)
    try { $stream.Write($bytes,0,$bytes.Length); $stream.Flush($true) } finally { $stream.Dispose() }

    $closeFailure = $null
    $resultFailure = $null
    $wslCimCreationTicks = $null
    try {
        if ($isWsl) {
            $wsl = Get-RSHostedWslProcess -ProcessId $Surface.Process
            if ($null -eq $wsl -or [uint32]$wsl.ProcessId -ne $Surface.Process -or $null -eq $wsl.CreationDate -or
                -not [string]::Equals([string]$wsl.ExecutablePath,$Surface.Image,[StringComparison]::OrdinalIgnoreCase)) {
                throw 'WSL CIM process identity is unavailable or mismatched.'
            }
            $wslCimCreationTicks = $wsl.CreationDate.ToUniversalTime().Ticks
            $Surface.AuthorizeWsl([string]$wsl.CommandLine,$wslCimCreationTicks)
        }
        if ($null -ne $RetirementDesktop) {
            if ($null -ne $StartupWsl -and $Surface.Process -eq $StartupWsl.Process -and
                $Surface.WslCreationUtcTicks -eq $StartupWsl.CreationUtcTicks) {
                throw 'The WSL process instance already received its one permitted startup close.'
            }
            $foreground = $RetirementDesktop.ReadForeignRetirementForeground()
            if ($null -eq $foreground -or -not $foreground.Matches($Surface.Window,$Surface.Process,$Surface.Thread)) {
                throw 'The hosted retirement foreground or boundary changed before the WSL close.'
            }
        }
        $Surface.RequestClose()
    } catch { $closeFailure = $_ }

    try {
        $result = [ordered]@{
            schema='red-salamander.hosted-stock-result.v1'
            intent_sha256=(Get-FileHash -LiteralPath $intentPath -Algorithm SHA256).Hash
            retired=$null -eq $closeFailure
            error=if ($closeFailure) { $closeFailure.Exception.Message } else { $null }
            observed_utc=[DateTimeOffset]::UtcNow.ToString('o')
        }
        if ($isWsl) {
            $result['close_requested'] = $Surface.CloseRequested
            $result['creation_utc_ticks'] = $Surface.WslCreationUtcTicks
            $result['cim_creation_utc_ticks'] = $wslCimCreationTicks
            $result['creation_match'] = $Surface.WslCreationMatch
            $result['application_id_status'] = $Surface.ApplicationIdStatus
            $result['argument_count'] = $Surface.WslArgumentCount
            $result['arguments_match'] = $Surface.WslArgumentMatch
        }
        $bytes = [Text.UTF8Encoding]::new($false).GetBytes(($result | ConvertTo-Json -Depth 4))
        $stream = [IO.File]::Open($resultPath,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::Read)
        try { $stream.Write($bytes,0,$bytes.Length); $stream.Flush($true) } finally { $stream.Dispose() }
    } catch { $resultFailure = $_ }
    if ($closeFailure -and $resultFailure) {
        throw [AggregateException]::new('Stock close and audit result both failed.', [Exception[]]@($closeFailure.Exception,$resultFailure.Exception))
    }
    if ($closeFailure) { throw $closeFailure }
    if ($resultFailure) { throw $resultFailure }
}

function Invoke-RSHostedArm64StockRetirement {
    param([Parameter(Mandatory)]$Desktop, [Parameter(Mandatory)]$Preparation,
          [Parameter(Mandatory)][ValidateSet(0,1)][int]$NativeExitCode)

    $foreground = $Desktop.ReadForeignRetirementForeground()
    if ($null -eq $foreground) { return }
    $surface = Get-RSHostedStockSurface
    try {
        if ($surface.Kind -cne 'WslStartup' -or -not $foreground.Matches($surface.Window,$surface.Process,$surface.Thread)) { return }
        $directory = Assert-RSTestSandboxContainedPath -TestRoot $Preparation.TestRoot -Path $Preparation.Directory -RequireDescendant
        Invoke-RSHostedStockClose -Surface $surface -Directory $directory -SourceHead $Preparation.SourceHead `
            -RetirementDesktop $Desktop -StartupWsl $Preparation.StartupWsl -NativeExitCode $NativeExitCode
    } finally { $surface.Dispose() }
}

# Internal state machine is separated so fixtures can mock observations and closes;
# the guarded entry above always supplies the fixed five-second observation window.
function Invoke-RSHostedStockPreparationCore {
    param([Parameter(Mandatory)][string]$Directory,[Parameter(Mandatory)][string]$SourceHead,[int]$ObservationMilliseconds=5000)
    $seen=@{};$timer=[Diagnostics.Stopwatch]::StartNew();$preparationError=$null;$completed=$false;$lastObservation=$null;$firstObservation=$null;$observationCount=0;$extendedCount=0;$failure=$null;$wslCloseRequested=$false
    $startupWsl = $null
    $afterApprovedClose = $false
    $start=[ordered]@{schema='red-salamander.hosted-stock-preparation.v1';source_head=$SourceHead;started_utc=[DateTimeOffset]::UtcNow.ToString('o')}
    $startBytes=[Text.UTF8Encoding]::new($false).GetBytes(($start|ConvertTo-Json));$startStream=[IO.File]::Open((Join-Path $directory 'start.json'),[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::Read)
    try{$startStream.Write($startBytes,0,$startBytes.Length);$startStream.Flush($true)}finally{$startStream.Dispose()}
    try { while($true){
        $surface=Get-RSHostedStockSurface -AllowUnavailableIdentity:$afterApprovedClose
        $afterApprovedClose = $false
        if ($null -eq $surface) {
            # A retiring stock dialog can leave an incomplete foreground identity during handoff.
            Start-Sleep -Milliseconds 100
            $surface=Get-RSHostedStockSurface
        }
        try {
            $lastObservation=[ordered]@{kind=$surface.Kind;window=$surface.Window;thread=$surface.Thread;process=$surface.Process;session=$surface.Session;title=$surface.Title;class=$surface.Class;image=$surface.Image;application_id=$surface.ApplicationId;foreground_desktop=$surface.ForegroundDesktop;foreground_desktop_error=$surface.ForegroundDesktopError}
            $lastObservation['captured_utc']=$surface.CapturedUtc
            $lastObservation['creation_known']=$surface.CreationKnown
            $lastObservation['creation_file_time_100ns']=$surface.CreationFileTime100ns
            $lastObservation['creation_error']=$surface.CreationError
            $observationCount++
            if($null -eq $firstObservation){
                $firstObservation=[ordered]@{kind=$surface.Kind;window=$surface.Window;thread=$surface.Thread;process=$surface.Process;session=$surface.Session;
                    captured_utc=$surface.CapturedUtc;creation_known=$surface.CreationKnown;creation_file_time_100ns=$surface.CreationFileTime100ns;creation_error=$surface.CreationError}
            }
            if($surface.Kind -cnotin @('Empty','Shell','RunnerConsole','Account','Search','WslStartup','HiddenWsl')){
                # The direct managed delegate preserves fatal CLR propagation. It borrows
                # the captured lease; no current-foreground/PID lookup selects a new target.
                Initialize-RSHostedDesktopNative
                $observer=[RedSalamander.Testing.HostedDesktopNative].GetMethod('DescribeHeldProcess').CreateDelegate(
                    [Func[IntPtr,uint32,uint32,Microsoft.Win32.SafeHandles.SafeProcessHandle,long,bool,string]])
                $extendedCount++
                $lastObservation['process_diagnostic']=$surface.DescribeCapturedProcess($observer)
                throw 'An unapproved foreground surface prevents hosted preparation.'
            }
            if($surface.Kind -cin @('Account','Search','WslStartup')){
                if($seen.ContainsKey($surface.Kind)){throw 'An approved stock surface reappeared after its one permitted close.'}
                $seen[$surface.Kind]=$true
                try {
                    Invoke-RSHostedStockClose -Surface $surface -Directory $directory -SourceHead $SourceHead
                    if ($surface.Kind -ceq 'WslStartup') {
                        $startupWsl = [pscustomobject]@{ Process=$surface.Process; CreationUtcTicks=$surface.WslCreationUtcTicks }
                    }
                } finally {
                    if ($surface.Kind -ceq 'WslStartup') { $wslCloseRequested = $surface.CloseRequested }
                }
                if($surface.Kind -cin @('Account','WslStartup')){$timer.Restart()}
                $afterApprovedClose = $true
                continue
            }
        } finally {if($null -ne $surface){$surface.Dispose()}}
        if($timer.ElapsedMilliseconds -ge $ObservationMilliseconds){
            if($lastObservation.kind -ceq 'HiddenWsl'){throw 'The hidden WSL console still owns foreground at the startup observation deadline.'}
            break
        }
        Start-Sleep -Milliseconds 100
    };$completed=$true } catch {$failure=$_;$preparationError=$_.Exception.Message}
    try {
        $completion=[ordered]@{schema='red-salamander.hosted-stock-preparation-result.v1';completed=$completed;error=$preparationError;
            account_close_requested=$seen.ContainsKey('Account');search_close_requested=$seen.ContainsKey('Search');wsl_startup_close_requested=$wslCloseRequested;
            first_observation=$firstObservation;last_observation=$lastObservation;observation_count=$observationCount;extended_observations=$extendedCount;
            observation_limit='foreground snapshots only; absence is not background-process absence or creator proof';finished_utc=[DateTimeOffset]::UtcNow.ToString('o')}
        $bytes=[Text.UTF8Encoding]::new($false).GetBytes(($completion|ConvertTo-Json -Depth 5));$stream=[IO.File]::Open((Join-Path $directory 'completion.json'),[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::Read)
        try{$stream.Write($bytes,0,$bytes.Length);$stream.Flush($true)}finally{$stream.Dispose()}
    } catch {
        if($failure){throw [AggregateException]::new('Stock preparation and completion audit both failed.', [Exception[]]@($failure.Exception,$_.Exception))}
        throw
    }
    if($failure){throw $failure}
    return $startupWsl
}

# Windows Console Host CLSID. Both per-user default-terminal values name it to
# select classic conhost instead of the "Let Windows decide" Terminal handoff.
$script:RSHostedConsoleHostClsid = '{B23D10C0-E52E-411E-9D5B-C09FDF709C7D}'
$script:RSHostedConsoleHostValueNames = @('DelegationConsole','DelegationTerminal')

function Get-RSHostedWslPackageVersion {
    $packageExecutable = Join-Path ([Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFiles)) 'WSL\wsl.exe'
    if (-not (Test-Path -LiteralPath $packageExecutable -PathType Leaf)) { return $null }
    $version = [Diagnostics.FileVersionInfo]::GetVersionInfo($packageExecutable)
    return [version]::new($version.FileMajorPart, $version.FileMinorPart, $version.FileBuildPart, $version.FilePrivatePart)
}

function Invoke-RSHostedWslMsi {
    param([string]$Path, [string]$WorkingDirectory, [string]$EngineRoot)
    Import-Module (Join-Path $EngineRoot 'Tools/Modules/Ci.Policy.psm1') -Scope Local -DisableNameChecking
    $windowsInstaller = Join-Path ([Environment]::SystemDirectory) 'msiexec.exe'
    Invoke-CiProcess -FilePath $windowsInstaller -Arguments @('/i', $Path, '/qn', '/norestart') `
        -WorkingDirectory $WorkingDirectory -TimeoutSeconds 300 -AllowFailure
}

function Initialize-RSHostedArm64WslPackage {
    <#
    .SYNOPSIS
        Prepares the WSL prerequisite on an eligible ephemeral GitHub-hosted ARM64 test runner.
    .DESCRIPTION
        Reuses a sufficiently recent WSL package from the runner image. Otherwise, verifies
        the pinned Microsoft ARM64 MSI and installs it silently before the native test action.
        Linux distribution and Windows feature setup are outside this prerequisite.
    .PARAMETER Phase
        Canonical project CI phase selected by the native batch.
    .PARAMETER Platform
        Canonical native target platform. The role policy also verifies the running architecture.
    .PARAMETER QualificationScope
        Canonical project CI qualification scope.
    .PARAMETER TestRoot
        Existing marked sandbox for scratch and readiness evidence.
    .PARAMETER EngineRoot
        The adapter's verified pinned CI engine.
    .PARAMETER ScratchDirectory
        The current adapter's governed temporary directory for the partial or complete MSI.
    .PARAMETER EvidenceDirectory
        The current hosted lane's governed evidence directory.
    .PARAMETER SourceCommit
        Source commit from the admitted native batch descriptor.
    .OUTPUTS
        Source-bound WSL package readiness evidence in the hosted lane.
    .NOTES
        Requires the pinned CI process module and the project's native GitHub-hosted ARM64
        test role. A package, installer exit, or installed-version failure stops readiness.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Phase, [Parameter(Mandatory)][string]$Platform,
          [Parameter(Mandatory)][string]$QualificationScope, [Parameter(Mandatory)][string]$TestRoot,
          [Parameter(Mandatory)][string]$EngineRoot, [Parameter(Mandatory)][string]$ScratchDirectory,
          [Parameter(Mandatory)][string]$EvidenceDirectory,
          [Parameter(Mandatory)][ValidatePattern('^[0-9a-f]{40}$')][string]$SourceCommit)
    $ErrorActionPreference = 'Stop'
    if (-not (Get-RSHostedStockPreparationRequest -Phase $Phase -Platform $Platform -QualificationScope $QualificationScope)) {
        throw 'WSL package preparation is restricted to this repository''s hosted native ARM64 test roles.'
    }

    Import-Module (Join-Path $PSScriptRoot 'TestSandbox.psm1') -Scope Local
    $scratch = Assert-RSTestSandboxContainedPath -TestRoot $TestRoot -Path $ScratchDirectory -RequireDescendant
    $evidence = Assert-RSTestSandboxContainedPath -TestRoot $TestRoot -Path $EvidenceDirectory -RequireDescendant
    $nonce = [guid]::NewGuid().ToString('N')
    $recordDirectory = Assert-RSTestSandboxContainedPath -TestRoot $TestRoot `
        -Path (Join-Path $evidence "wsl-package-$nonce") -RequireDescendant
    [void][IO.Directory]::CreateDirectory($recordDirectory)
    $minimumVersion = [version]'3.0.5.0'
    $pinnedSha256 = '0596d4e3f4df1d7c78eed39ac83576863a9fd663c90fac35f76ba7d2c8d79157'
    $audit = [ordered]@{
        schema = 'red-salamander.hosted-arm64-wsl-package.v1'
        source_commit = $SourceCommit
        run_id = $env:GITHUB_RUN_ID
        run_attempt = $env:GITHUB_RUN_ATTEMPT
        minimum_version = [string]$minimumVersion
        pinned_sha256 = $pinnedSha256
        prior_version = $null
        installed_version = $null
        download_sha256 = $null
        installer_exit = $null
        verified = $false
        error = $null
    }

    try {
        $version = Get-RSHostedWslPackageVersion
        $audit.prior_version = [string]$version
        if ($null -eq $version -or $version -lt $minimumVersion) {
            $packageUri = "https://github.com/microsoft/WSL/releases/download/3.0.5/wsl.3.0.5.0.arm64.msi?rsArm64Wsl=$nonce"
            $package = Assert-RSTestSandboxContainedPath -TestRoot $TestRoot `
                -Path (Join-Path $scratch "wsl-$nonce.arm64.msi") -RequireDescendant
            try {
                Invoke-WebRequest -Uri $packageUri -OutFile $package -TimeoutSec 300
                $audit.download_sha256 = (Get-FileHash -LiteralPath $package -Algorithm SHA256).Hash.ToLowerInvariant()
                if ($audit.download_sha256 -cne $pinnedSha256) { throw 'Hosted ARM64 WSL package SHA-256 mismatch.' }
                $signature = Get-AuthenticodeSignature -LiteralPath $package
                if ($signature.Status -ne 'Valid' -or
                    $signature.SignerCertificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false) -cne 'Microsoft Corporation') {
                    throw 'Hosted ARM64 WSL package Microsoft signature could not be verified.'
                }
                $audit.installer_exit = (Invoke-RSHostedWslMsi -Path $package -WorkingDirectory $scratch -EngineRoot $EngineRoot).exitCode
                if ($audit.installer_exit -ne 0) { throw "Hosted ARM64 WSL package installation failed ($($audit.installer_exit))." }
            } finally {
                if ([IO.File]::Exists($package)) { [IO.File]::Delete($package) }
            }
            $version = Get-RSHostedWslPackageVersion
        }
        $audit.installed_version = [string]$version
        if ($null -eq $version -or $version -lt $minimumVersion) { throw 'Hosted ARM64 WSL package version is below the required version.' }
        $audit.verified = $true
    } catch {
        $audit.error = $_.Exception.Message
        throw
    } finally {
        $audit.observed_utc = [DateTimeOffset]::UtcNow.ToString('o')
        $record = $audit | ConvertTo-Json -Depth 4
        [IO.File]::WriteAllText((Join-Path $recordDirectory 'readiness.json'), $record)
        Write-Host ('Hosted ARM64 WSL package: ' + ($audit | ConvertTo-Json -Depth 4 -Compress))
    }
}

function Set-RSHostedConsoleHostDelegation {
    <#
    .SYNOPSIS
        Makes new consoles on the hosted runner use the classic Windows Console Host.
    .DESCRIPTION
        For the existing hosted ARM64 stock-preparation roles, select Windows Console Host
        for new console windows. Both HKCU\Console\%%Startup delegation values are read back
        and recorded in a create-only audit. The foreground boundary retains its existing rules.
    .PARAMETER Phase
        Canonical adapter phase.
    .PARAMETER Platform
        Canonical native target platform.
    .PARAMETER QualificationScope
        Canonical adapter scope.
    .PARAMETER TestRoot
        Marked test sandbox root.
    .PARAMETER EvidenceDirectory
        Current hosted lane's evidence directory under the test root.
    .PARAMETER SourceCommit
        Source commit from the validated native batch descriptor.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Phase, [Parameter(Mandatory)][string]$Platform,
          [Parameter(Mandatory)][string]$QualificationScope, [Parameter(Mandatory)][string]$TestRoot,
          [Parameter(Mandatory)][string]$EvidenceDirectory,
          [Parameter(Mandatory)][ValidatePattern('^[0-9a-f]{40}$')][string]$SourceCommit)
    $ErrorActionPreference='Stop'
    if (-not (Get-RSHostedStockPreparationRequest -Phase $Phase -Platform $Platform -QualificationScope $QualificationScope)) {
        throw 'Console-host delegation is restricted to this repository''s hosted native ARM64 test roles.'
    }
    Import-Module (Join-Path $PSScriptRoot 'TestSandbox.psm1')
    $root = Assert-RSTestSandboxContainedPath -TestRoot $TestRoot -Path $TestRoot
    $evidence = Assert-RSTestSandboxContainedPath -TestRoot $root -Path $EvidenceDirectory -RequireDescendant
    $directory = Assert-RSTestSandboxContainedPath -TestRoot $root `
        -Path (Join-Path $evidence ('console-host-' + [guid]::NewGuid().ToString('N'))) -RequireDescendant
    [void][IO.Directory]::CreateDirectory($directory)
    $key=[Microsoft.Win32.Registry]::CurrentUser.CreateSubKey('Console\%%Startup',$true)
    if($null -eq $key){throw 'Cannot open HKCU\Console\%%Startup for writing.'}
    try {
        $read={param($name) $key.GetValue($name,$null,[Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)}.GetNewClosure()
        $write={param($name,$value) $key.SetValue($name,$value,[Microsoft.Win32.RegistryValueKind]::String)}.GetNewClosure()
        $audit=Invoke-RSHostedConsoleHostDelegationCore -Directory $directory -Read $read -Write $write -SourceCommit $SourceCommit
    } finally {$key.Dispose()}
    Write-Host ('Hosted console host delegation: '+($audit|ConvertTo-Json -Depth 4 -Compress))
}

# Internal read/write/verify step, separated so fixtures supply an in-memory registry.
function Invoke-RSHostedConsoleHostDelegationCore {
    param([Parameter(Mandatory)][string]$Directory, [Parameter(Mandatory)][scriptblock]$Read,
          [Parameter(Mandatory)][scriptblock]$Write, [Parameter(Mandatory)][string]$SourceCommit)
    $ErrorActionPreference = 'Stop'
    $clsid = $script:RSHostedConsoleHostClsid
    $prior = [ordered]@{}
    $after = [ordered]@{}
    $changed = [Collections.Generic.List[string]]::new()
    $failure = $null
    $stream = [IO.File]::Open((Join-Path $Directory 'delegation.json'), [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::Read)
    try {
        try {
            foreach ($name in $script:RSHostedConsoleHostValueNames) {
                $prior[$name] = & $Read $name
            }
            foreach ($name in $script:RSHostedConsoleHostValueNames) {
                if (-not [string]::Equals($prior[$name], $clsid, [StringComparison]::OrdinalIgnoreCase)) {
                    & $Write $name $clsid
                    $changed.Add($name)
                }
            }
            foreach ($name in $script:RSHostedConsoleHostValueNames) {
                $after[$name] = & $Read $name
            }
            foreach ($name in $script:RSHostedConsoleHostValueNames) {
                if (-not [string]::Equals($after[$name], $clsid, [StringComparison]::OrdinalIgnoreCase)) {
                    throw "Console-host delegation value $name did not read back as the Windows Console Host."
                }
            }
        } catch {
            $failure = $_
        }
        $audit = [ordered]@{
            schema = 'red-salamander.hosted-console-host-delegation.v1'
            source_commit = $SourceCommit
            run_id = $env:GITHUB_RUN_ID
            run_attempt = $env:GITHUB_RUN_ATTEMPT
            key = 'HKCU\Console\%%Startup'
            console_host_clsid = $clsid
            prior = $prior
            after = $after
            changed = @($changed)
            verified = $null -eq $failure
            error = if ($failure) { $failure.Exception.Message } else { $null }
            observed_utc = [DateTimeOffset]::UtcNow.ToString('o')
        }
        $bytes = [Text.UTF8Encoding]::new($false).GetBytes(($audit | ConvertTo-Json -Depth 4))
        $stream.Write($bytes, 0, $bytes.Length)
        $stream.Flush($true)
    } finally {
        $stream.Dispose()
    }
    if ($failure) { throw $failure }
    return $audit
}

function New-RSHostedDefaultDesktop {
    Initialize-RSHostedDesktopNative
    [RedSalamander.Testing.HostedDesktopNative]::EnterDefaultDesktop()
}

function New-RSHostedDesktopProcessScope {
    param([Parameter(Mandatory)][string]$Name)
    Import-Module (Join-Path $PSScriptRoot '../Build/SanitizedEnvironment.psm1')
    if ($Name -cne 'Default') { throw 'Only the rendered Default desktop may be selected.' }
    [RedSalamander.Tooling.ContainedProcess]::UseHostedDefaultDesktop()
}

function Write-RSHostedSetupFailureDiagnostic {
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$ErrorRecord)

    # Domain-local captured-error formatting: no generic ErrorRecord tree formatter
    # exists at this compiler-free layer. It performs no desktop/native observation
    # and is called only after setup failed; logging must not replace that failure.
    try {
        $maximumDepth = 8; $maximumNodes = 32; $maximumFieldCharacters = 1024
        $maximumOutputCharacters = 16384; $payloadLimit = $maximumOutputCharacters - 160
        $output = [Text.StringBuilder]::new()
        $truncation = [Collections.Generic.List[string]]::new()
        $appendField = {
            param([string]$Label, [AllowNull()][string]$Value)
            if ($null -eq $Value) { $Value = '<unavailable>' }
            if ($Value.Length -gt $maximumFieldCharacters) {
                $Value = $Value.Substring(0, $maximumFieldCharacters)
                [void]$truncation.Add('field-string')
            }
            $line = $Label + $Value + [Environment]::NewLine
            $remaining = $payloadLimit - $output.Length
            if ($remaining -lt $line.Length) { [void]$truncation.Add('output-string') }
            if ($remaining -gt 0) { [void]$output.Append($line, 0, [Math]::Min($remaining, $line.Length)) }
        }
        & $appendField '' 'Hosted Default desktop setup exception: captured ErrorRecord'
        & $appendField 'limits=' 'depth8,nodes32,field1024,total16384 UTF-16 characters'
        & $appendField 'errorId=' ([string]$ErrorRecord.FullyQualifiedErrorId)
        & $appendField 'category=' ([string]$ErrorRecord.CategoryInfo)
        $pending = [Collections.Generic.Queue[object]]::new()
        $pending.Enqueue([pscustomobject]@{ Exception=$ErrorRecord.Exception; Depth=0; Path='root' })
        $stacks = [Collections.Generic.List[object]]::new()
        $visited = 0
        while ($pending.Count -gt 0) {
            $node = $pending.Dequeue(); $exception = $node.Exception; $visited++
            & $appendField ('exception['+$node.Path+'].type=') $exception.GetType().FullName
            & $appendField ('exception['+$node.Path+'].HResult=') ('0x'+$exception.HResult.ToString('X8'))
            if ($exception -is [ComponentModel.Win32Exception]) {
                & $appendField ('exception['+$node.Path+'].NativeErrorCode=') ([string]$exception.NativeErrorCode)
            }
            if ($exception -is [AggregateException]) {
                # Its composite Message recursively reads excluded descendants before clipping.
                & $appendField ('exception['+$node.Path+'].message=') '[aggregate-summary-omitted]'
            } else {
                & $appendField ('exception['+$node.Path+'].message=') $exception.Message
            }
            $stack = [string]$exception.StackTrace
            if ($stack.Length -gt $maximumFieldCharacters) {
                $stack = $stack.Substring(0, $maximumFieldCharacters)
                [void]$truncation.Add('field-string')
            }
            $stacks.Add([pscustomobject]@{ Path=$node.Path; Text=$stack })
            if ($exception -is [AggregateException]) {
                $children = $exception.InnerExceptions
            } elseif ($null -ne $exception.InnerException) {
                $children = @($exception.InnerException)
            } else { $children = @() }
            if ($children.Count -gt 0 -and $node.Depth -ge $maximumDepth) {
                [void]$truncation.Add('depth')
                continue
            }
            for ($index = 0; $index -lt $children.Count; ++$index) {
                if ($visited + $pending.Count -ge $maximumNodes) {
                    [void]$truncation.Add('node-count')
                    break
                }
                $pending.Enqueue([pscustomobject]@{
                    Exception=$children[$index]; Depth=($node.Depth+1); Path=($node.Path+'.'+$index)
                })
            }
        }
        & $appendField 'scriptStack=' ([string]$ErrorRecord.ScriptStackTrace)
        foreach ($stack in $stacks) { & $appendField ('exception['+$stack.Path+'].stack=') $stack.Text }
        if ($truncation.Count -gt 0) {
            [void]$output.Append('[diagnostic-truncated: '+(($truncation | Sort-Object -Unique) -join ',')+']')
        }
        Write-Host -Object $output.ToString()
    } catch [OutOfMemoryException] { throw }
      catch [StackOverflowException] { throw }
      catch [AccessViolationException] { throw }
      catch {
        # Mirror the existing hosted observer fatal exclusions above. At this
        # nonfatal diagnostic boundary the caller rethrows its original setup
        # ErrorRecord if formatting or the diagnostic sink fails.
    }
}
function Write-RSHostedLifecycleDiagnostic {
    # Fixed lifecycle rows and the existing retirement exception chain only;
    # mirror Write-RSHostedSetupFailureDiagnostic's nonfatal/fatal sink policy.
    param([Parameter(Mandatory)][string]$Stage, [AllowNull()]$Desktop, [AllowNull()]$ErrorRecord)
    try {
        if ($Stage -ceq 'entered') {
            Write-Host ('Hosted Default desktop entered: ' + $Desktop.Name + '; foregroundBoundaryReady=' + $Desktop.ForegroundBoundaryReady)
        } elseif ($Stage -ceq 'restore-result') {
            Write-Host ('Hosted Default desktop retired: ' + $Desktop.Name + '; restored=' + $Desktop.Restored)
        } else {
            Write-Host ('[selftest-boundary] stage=' + $Stage + '; observedUtc=' + [DateTime]::UtcNow.ToString('o'))
            if ($null -ne $ErrorRecord) {
                Write-Host ('Hosted Default desktop retirement exception: ' + $ErrorRecord.Exception.ToString())
            }
        }
    } catch [OutOfMemoryException] { throw }
      catch [StackOverflowException] { throw }
      catch [AccessViolationException] { throw }
      catch {
        # Logging cannot replace the captured action/retirement result.
        $cause = $_.Exception
        while ($cause -isnot [AggregateException] -and $cause -isnot [OutOfMemoryException] -and $cause -isnot [StackOverflowException] -and $cause -isnot [AccessViolationException] -and $null -ne $cause.InnerException) { $cause = $cause.InnerException }
        $pending = [Collections.Generic.Queue[Exception]]::new(); $pending.Enqueue($cause)
        while ($pending.Count -gt 0) {
            $leaf = $pending.Dequeue()
            if ($leaf -is [OutOfMemoryException] -or $leaf -is [StackOverflowException] -or $leaf -is [AccessViolationException]) { throw $cause }
            if ($leaf -is [AggregateException]) { foreach ($inner in $leaf.InnerExceptions) { $pending.Enqueue($inner) } }
            elseif ($null -ne $leaf.InnerException) { $pending.Enqueue($leaf.InnerException) }
        }
    }
}

function New-RSHostedDesktopActionResult {
    <#
    .SYNOPSIS
        Wraps a native job exit code for hosted desktop invocation alongside diagnostic output.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][int]$NativeExitCode,
        [AllowNull()][object[]]$Output = @()
    )
    [pscustomobject]@{
        PSTypeName     = 'RedSalamander.Testing.HostedDesktopActionResult'
        NativeExitCode = [int]$NativeExitCode
        Output         = @($Output)
    }
}

function Resolve-RSHostedActionNativeExitCode {
    param([AllowNull()]$ActionResult)
    if ($null -eq $ActionResult) { return $null }
    if ($ActionResult -is [int]) { return $ActionResult }
    $items = @($ActionResult)
    $typed = @($items | Where-Object {
        $null -ne $_ -and $_.PSObject -and ($_.PSObject.TypeNames -contains 'RedSalamander.Testing.HostedDesktopActionResult')
    })
    if ($typed.Count -eq 1) { return [int]$typed[0].NativeExitCode }
    if ($typed.Count -gt 1) { return $null }
    $ints = @($items | Where-Object { $_ -is [int] })
    if ($ints.Count -eq 1 -and $items[-1] -is [int]) { return [int]$ints[0] }
    return $null
}

function Invoke-RSWithHostedDefaultDesktop {
    <#
    .SYNOPSIS
        Runs one leased hosted interactive entry on the rendered Default desktop.
    .DESCRIPTION
        Hosted-only and called inside the runner's interactive mutex. Requires WinSta0 and
        Default for both the caller and input desktop, explicitly directs contained children
        there and uses the existing native input warning. After verified acquisition the owned
        neutral window becomes eligible for automatic return and may appear on the taskbar.
        A thread-owned neutral window must acquire real foreground and focus before the action
        starts. After contained child drain,
        restores the original foreground and native focus, joins the live window thread and
        closes its retained desktop handle. No input desktop is created or switched.
         A transient null foreground is tolerated only after an accepted return request,
         within the existing bounded wait; another window still fails restoration.
        After direct foreground refusal, the selected project-hosted native x64 or opted-in ARM64 role may
        use one guarded registered Alt+F24 handoff to the owned neutral window in 500 ms.
        This runner prelude precedes the child warning; product input retains the shared
        native warning. Held input, partial-release, focus and retirement failures reject it.
        A ten-second retirement threshold records a failure; the caller retains its interactive
        lease until the worker exits. Hosted workflow supervision handles a worker that never drains.
        Refuses secure or unknown desktops.
        Native focus/input assertions are unchanged. A foreign desktop switch is preserved
        and reported as a fixture failure. Local use is refused before native calls.
    .PARAMETER Action
        Synchronous entry operation that closes its containment job before returning.
        A single native exit code of 0 or 1 enables opted-in retirement after successful scope cleanup.
    .OUTPUTS
        Action output and boundary/readiness/restoration diagnostics, including the
        action-start/return and before-retirement/retired/failure console phases.
        These direct lifecycle facts cannot identify a foreign process creator.
        The output also includes the
        bounded captured setup traversal/emitted text with visited nonaggregate messages, aggregate-summary-omitted markers, existing HResult and Win32 codes,
        and the complete exception chain when retirement fails. Original failures remain fatal.
    .NOTES
        Owns only a neutral foreground window on the ephemeral hosted runner's Default desktop.
        With the project adapter's approved ARM64 opt-in, prepares only the three identified
        stock foreground surfaces before creating the boundary. After a normal native exit
        and process-scope retirement, it can also request one close of a different, fully
        verified WSL updater instance before the normal original foreground and focus checks.
        A native test failure remains a failure when desktop retirement succeeds.
        Foreign-foreground refusal reports current, saved/original and boundary window
        identities with capture times. Diagnostic failure never grants restoration authority.
        Stock preparation records first/last minimal captured process identities. Unknown
        refusal enriches the exact held process instance through the canonical observer,
        without reopening its PID or selecting another foreground target. Query errors
        and nonpositive captured creation remain unavailable; snapshots do not establish
        creator or background absence.
    .EXAMPLE
        Invoke-RSWithHostedDefaultDesktop -Action { Invoke-OwnedNativeTestEntry }
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][scriptblock]$Action)
    if ($env:GITHUB_ACTIONS -cne 'true' -or $env:RUNNER_ENVIRONMENT -cne 'github-hosted' -or
        $env:GITHUB_REPOSITORY -cne 'RedSalamanders/RedSalamander') {
        throw 'Hosted foreground boundaries are restricted to the project GitHub-hosted runner.'
    }
    $desktop = $null; $processScope = $null; $actionError = $null; $restoreError = $null
    $setupPrimaryError = $null; $scopeRestoreError = $null; $stockRetirementError = $null
    $actionDiagnosticError = $null; $beforeRetirementDiagnosticError = $null; $retirementDiagnosticError = $null
    $stockPreparation = $null
    try {
        if ($env:RS_HOSTED_ARM64_STOCK_PREPARATION -ceq '1') {
            $stockPreparation = Invoke-RSHostedArm64StockPreparation -RepoRoot ([IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../../..')))
        }
        try {
            $desktop = New-RSHostedDefaultDesktop
        } catch {
            $setupPrimaryError = $_
            Write-RSHostedSetupFailureDiagnostic -ErrorRecord $_
            throw
        }
        if ($desktop.ForegroundBoundaryReady -cne $true) { throw 'The hosted Default desktop has no verified foreground boundary.' }
        Write-RSHostedLifecycleDiagnostic -Stage 'entered' -Desktop $desktop
        $processScope = New-RSHostedDesktopProcessScope -Name $desktop.Name
        Write-RSHostedLifecycleDiagnostic -Stage 'action-start'
        $result = & $Action
        $nativeExitCode = Resolve-RSHostedActionNativeExitCode -ActionResult $result
        Write-RSHostedLifecycleDiagnostic -Stage 'action-returned'
    } catch {
        $actionError = $_
        if ($null -ne $setupPrimaryError -and -not [object]::ReferenceEquals($setupPrimaryError.Exception, $actionError.Exception)) {
            # Preserve the original setup evidence while retaining the exact fatal
            # exception instance promised by the existing setup-sink contract.
            $actionError.Exception.Data['RSHostedSetupPrimaryError'] = $setupPrimaryError
        }
        try { Write-RSHostedLifecycleDiagnostic -Stage 'action-or-setup-failed' } catch { $actionDiagnosticError = $_ }
    } finally {
        try {
            try {
                try { Write-RSHostedLifecycleDiagnostic -Stage 'before-retirement' } catch { $beforeRetirementDiagnosticError = $_ }
            }
            finally {
                try {
                    try { if ($null -ne $processScope) { $processScope.Dispose() } } catch { $scopeRestoreError = $_ }
                    if ($null -ne $stockPreparation -and $null -ne $desktop -and $null -ne $processScope -and
                        $null -eq $actionError -and $null -eq $scopeRestoreError -and $null -eq $beforeRetirementDiagnosticError -and
                        $null -ne $nativeExitCode -and $nativeExitCode -in @(0,1)) {
                        try {
                            Invoke-RSHostedArm64StockRetirement -Desktop $desktop -Preparation $stockPreparation -NativeExitCode $nativeExitCode
                        } catch { $stockRetirementError = $_ }
                    }
                } finally { if ($null -ne $desktop) { $desktop.Dispose() } }
            }
            if ($null -ne $scopeRestoreError) { throw $scopeRestoreError }
            if ($null -ne $desktop) {
                Write-RSHostedLifecycleDiagnostic -Stage 'restore-result' -Desktop $desktop
                if ($desktop.Restored -ne $true) { throw 'The hosted Default desktop did not restore its original foreground and focus.' }
                Write-RSHostedLifecycleDiagnostic -Stage 'retired'
            }
        } catch {
            $restoreError = $_
            # PowerShell's outer method-invocation message hides the native boundary cause.
            try { Write-RSHostedLifecycleDiagnostic -Stage 'retirement-failed' -ErrorRecord $_ } catch { $retirementDiagnosticError = $_ }
        }
    }
    if ($null -ne $scopeRestoreError -or $null -ne $stockRetirementError -or $null -ne $actionDiagnosticError -or
        $null -ne $beforeRetirementDiagnosticError -or $null -ne $retirementDiagnosticError) {
        # Keep the earlier primary alongside a fatal diagnostic after all owned
        # retirement. A sink can rethrow the same exception instance at each row.
        $records = @()
        $causes = @()
        foreach ($record in @($actionError, $scopeRestoreError, $stockRetirementError, $restoreError, $actionDiagnosticError, $beforeRetirementDiagnosticError, $retirementDiagnosticError)) {
            if ($null -eq $record) { continue }
            $cause = $record.Exception
            while ($cause -isnot [AggregateException] -and $cause -isnot [OutOfMemoryException] -and $cause -isnot [StackOverflowException] -and $cause -isnot [AccessViolationException] -and $null -ne $cause.InnerException) { $cause = $cause.InnerException }
            if (@($causes | Where-Object { [object]::ReferenceEquals($_, $cause) }).Count -eq 0) { $records += $record; $causes += $cause }
        }
        if ($records.Count -eq 1) { throw $records[0] }
        throw [AggregateException]::new('Native entry, hosted desktop retirement or fatal lifecycle diagnostics failed.', [Exception[]]@($records | ForEach-Object { $_.Exception }))
    }
    if ($null -ne $actionError -and $null -ne $restoreError) {
        throw [AggregateException]::new('Native entry and hosted desktop restoration both failed.', [Exception[]]@($actionError.Exception, $restoreError.Exception))
    }
    if ($null -ne $restoreError) { throw $restoreError }
    if ($null -ne $actionError) { throw $actionError }
    $result
}

function Set-RSHostedDisplayMode {
    param([Parameter(Mandatory)][object]$Mode)
    Initialize-RSHostedDesktopNative
    $nativeMode = $Mode
    $probe = [RedSalamander.Testing.HostedDesktopNative]::ChangeDisplaySettingsExW([NullString]::Value, [ref]$nativeMode, [IntPtr]::Zero, 2, [IntPtr]::Zero)
    if ($probe -ne 0) { throw "Hosted display mode validation failed: $probe." }
    $result = [RedSalamander.Testing.HostedDesktopNative]::ChangeDisplaySettingsExW([NullString]::Value, [ref]$nativeMode, [IntPtr]::Zero, 0, [IntPtr]::Zero)
    if ($result -ne 0) { throw "Hosted display mode change failed: $result." }
}

function Invoke-RSWithHostedTestDesktop {
    <#
    .SYNOPSIS
        Runs hosted native UI qualification with a sufficient display and restores it.
    .DESCRIPTION
        Refuses outside GitHub Actions. Reads the current display/foreground state, uses
        only a driver-enumerated 32-bit mode of at least 1920x1080 scaled for the display
        coordinates when required, verifies at least 1800x1000 of work area, runs the action and restores the original
        mode in finally. Does not change animation preferences, take screenshots, activate
        a window, install tools or reduce native test requirements. Unsupported setup and
        failed restoration are errors. Native harness warnings and desktop leases still apply.
    .PARAMETER Action
        Synchronous qualification action. Exceptions propagate after restoration.
    .OUTPUTS
        The action's output, with desktop diagnostics on the host stream.
    .NOTES
        Windows GitHub-hosted runner fixture only. No persistent display/registry changes.
        Direct callers include build-reusable.yml, nightly-flake.yml and
        ghostty-runtime-product-qualification.yml. Contract: Testing_SelfTests.md.
    .EXAMPLE
        Invoke-RSWithHostedTestDesktop -Action { ./Tools/Run-AllTests.ps1 -Suite CI -SkipBuild }
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][scriptblock]$Action)
    if ($env:GITHUB_ACTIONS -cne 'true') { throw 'Hosted desktop setup is restricted to GitHub Actions.' }
    $before = Get-RSHostedDesktopState
    Write-Host ('Hosted desktop before: ' + ($before | Select-Object * -ExcludeProperty Mode | ConvertTo-Json -Compress))
    $changed = $false
    $actionError = $null
    $restoreError = $null
    try {
        $minimumWidth = [Math]::Ceiling(1920 * $before.CoordinateScale)
        $minimumHeight = [Math]::Ceiling(1080 * $before.CoordinateScale)
        if ($before.Width -lt $minimumWidth -or $before.Height -lt $minimumHeight) {
            $mode = Get-RSHostedDisplayModes |
                Where-Object { $_.Width -ge $minimumWidth -and $_.Height -ge $minimumHeight -and $_.BitsPerPixel -eq 32 } |
                Sort-Object @{ Expression = { [int64]$_.Width * $_.Height } }, Frequency |
                Select-Object -First 1
            if ($null -eq $mode) { throw 'No supported hosted display mode can contain the required native capture viewports.' }
            $changed = $true
            Set-RSHostedDisplayMode -Mode $mode
        }
        $timer = [Diagnostics.Stopwatch]::StartNew()
        do {
            $ready = Get-RSHostedDesktopState
            if ($ready.WorkWidth -ge 1800 -and $ready.WorkHeight -ge 1000) { break }
            Start-Sleep -Milliseconds 100
        } while ($timer.ElapsedMilliseconds -lt 3000)
        Write-Host ('Hosted desktop ready: ' + ($ready | Select-Object * -ExcludeProperty Mode | ConvertTo-Json -Compress))
        if ($ready.WorkWidth -lt 1800 -or $ready.WorkHeight -lt 1000) { throw 'The hosted desktop work area cannot contain the required native UI fixtures.' }
        & $Action
    } catch {
        $actionError = $_
    } finally {
        if ($changed) {
            try {
                Set-RSHostedDisplayMode -Mode $before.Mode
                $restored = Get-RSHostedDesktopState
                if ($restored.Width -ne $before.Width -or $restored.Height -ne $before.Height) { throw 'Hosted desktop display restoration did not converge.' }
                Write-Host ('Hosted desktop restored: ' + ($restored | Select-Object * -ExcludeProperty Mode | ConvertTo-Json -Compress))
            } catch {
                $restoreError = $_
            }
        }
    }
    if ($null -ne $actionError -and $null -ne $restoreError) {
        throw [System.AggregateException]::new('Hosted desktop action and display restoration both failed.', @($actionError.Exception, $restoreError.Exception))
    }
    if ($null -ne $actionError) { throw $actionError }
    if ($null -ne $restoreError) { throw $restoreError }
}

Export-ModuleMember -Function Invoke-RSWithHostedTestDesktop, Get-RSHostedDesktopDiagnostics, Invoke-RSWithHostedDefaultDesktop, Get-RSHostedInputDesktopRequest, Get-RSHostedStockPreparationRequest, Initialize-RSHostedArm64WslPackage, Set-RSHostedConsoleHostDelegation, New-RSHostedDesktopActionResult
