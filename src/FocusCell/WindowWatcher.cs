using System;
using System.Windows.Forms;
using static FocusCell.NativeMethods;

namespace FocusCell
{
    /// <summary>
    /// Tells the controller when the grid may have moved without a selection change. Excel has no
    /// events for this and does not reliably send window messages when it scrolls, so two sources
    /// are used:
    /// <list type="bullet">
    /// <item>Window messages of the active Excel main window and grid (EXCEL7): moving, resizing,
    /// wheel and scroll messages. Hooked with SetWindowSubclass, which chains safely with other
    /// subclassers.</item>
    /// <item>Mouse and keyboard input on Excel's UI thread (thread-local hooks): wheel, clicks,
    /// drags and key presses start a short burst of checks, which covers scroll bars, the wheel,
    /// the zoom slider and keyboard scrolling. Between inputs nothing runs.</item>
    /// </list>
    /// A slow timer also lets the controller check for changes that come with no message or input at
    /// all: a macro or another program scrolling or zooming the window.
    /// No object-model call is made inside a window or hook procedure: signals are coalesced into
    /// one posted message and the refresh runs from the message loop.
    /// </summary>
    internal sealed class WindowWatcher : NativeWindow, IDisposable
    {
        private static readonly IntPtr SubclassId = (IntPtr)0x46434C4C; // "FCLL"
        private static readonly IntPtr BurstTimerId = (IntPtr)1;
        private static readonly IntPtr PollTimerId = (IntPtr)2;
        private const uint PollIntervalMs = 250;
        private const int WM_REFRESH = WM_APP + 1;
        private const uint BurstIntervalMs = 15;
        private const int BurstLengthMs = 400;
        private const int VK_LBUTTON = 0x01;

        // Delegates kept in fields so the GC does not collect them while Windows holds them.
        private readonly SubclassProc _subclassProc;
        private readonly HookProc _mouseProc, _keyboardProc;
        private readonly IntPtr _mouseHook, _keyboardHook;
        private readonly Action _onChange, _onPoll;
        private IntPtr _main, _grid;
        private bool _pending, _bursting;
        private int _burstEnd;

        public WindowWatcher(Action onChange, Action onPoll)
        {
            _onChange = onChange;
            _onPoll = onPoll;
            _subclassProc = SubclassCallback;
            _mouseProc = MouseCallback;
            _keyboardProc = KeyboardCallback;
            CreateHandle(new CreateParams { Parent = (IntPtr)(-3) }); // message-only window
            int thread = GetCurrentThreadId();
            _mouseHook = SetWindowsHookEx(WH_MOUSE, _mouseProc, IntPtr.Zero, thread);
            _keyboardHook = SetWindowsHookEx(WH_KEYBOARD, _keyboardProc, IntPtr.Zero, thread);
            SetTimer(Handle, PollTimerId, PollIntervalMs, IntPtr.Zero);
        }

        /// <summary>Watches this main window and grid; detaches from the previous pair.</summary>
        public void Watch(IntPtr main, IntPtr grid)
        {
            if (main == _main && grid == _grid) return;
            Detach();
            if (main != IntPtr.Zero && SetWindowSubclass(main, _subclassProc, SubclassId, IntPtr.Zero)) _main = main;
            if (grid != IntPtr.Zero && SetWindowSubclass(grid, _subclassProc, SubclassId, IntPtr.Zero)) _grid = grid;
        }

        private void Detach()
        {
            if (_main != IntPtr.Zero) RemoveWindowSubclass(_main, _subclassProc, SubclassId);
            if (_grid != IntPtr.Zero) RemoveWindowSubclass(_grid, _subclassProc, SubclassId);
            _main = _grid = IntPtr.Zero;
        }

        private IntPtr SubclassCallback(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam, IntPtr id, IntPtr refData)
        {
            IntPtr result = DefSubclassProc(hWnd, msg, wParam, lParam);
            switch (msg)
            {
                case WM_WINDOWPOSCHANGED:
                case WM_SIZE:
                case WM_ACTIVATEAPP:
                    Signal();
                    break;
                case WM_MOUSEWHEEL:
                case WM_MOUSEHWHEEL:
                case WM_VSCROLL:
                case WM_HSCROLL:
                    // Excel animates scrolling, so keep checking for a moment.
                    StartBurst();
                    break;
                case WM_NCDESTROY:
                    RemoveWindowSubclass(hWnd, _subclassProc, SubclassId);
                    if (hWnd == _main) _main = IntPtr.Zero;
                    if (hWnd == _grid) _grid = IntPtr.Zero;
                    break;
            }
            return result;
        }

        private IntPtr MouseCallback(int code, IntPtr wParam, IntPtr lParam)
        {
            if (code >= 0)
            {
                int msg = wParam.ToInt32();
                bool move = msg == WM_MOUSEMOVE || msg == WM_NCMOUSEMOVE;
                // Plain hovering is ignored; moves count only while a button is held (dragging).
                if (!move || (GetAsyncKeyState(VK_LBUTTON) & 0x8000) != 0) StartBurst();
            }
            return CallNextHookEx(_mouseHook, code, wParam, lParam);
        }

        private IntPtr KeyboardCallback(int code, IntPtr wParam, IntPtr lParam)
        {
            if (code >= 0) StartBurst();
            return CallNextHookEx(_keyboardHook, code, wParam, lParam);
        }

        private void StartBurst()
        {
            _burstEnd = Environment.TickCount + BurstLengthMs;
            if (_bursting) return;
            _bursting = true;
            SetTimer(Handle, BurstTimerId, BurstIntervalMs, IntPtr.Zero);
        }

        /// <summary>Queues a refresh to run once Excel has finished what it is doing.</summary>
        public void Signal()
        {
            if (_pending) return;
            _pending = true;
            PostMessage(Handle, WM_REFRESH, IntPtr.Zero, IntPtr.Zero);
        }

        protected override void WndProc(ref Message m)
        {
            switch (m.Msg)
            {
                case WM_REFRESH:
                    _pending = false;
                    _onChange();
                    return;
                case WM_TIMER when m.WParam == PollTimerId:
                    _onPoll();
                    return;
                case WM_TIMER:
                    if (Environment.TickCount - _burstEnd > 0)
                    {
                        KillTimer(Handle, BurstTimerId);
                        _bursting = false;
                    }
                    _onChange();
                    return;
            }
            base.WndProc(ref m);
        }

        public void Dispose()
        {
            if (_bursting) KillTimer(Handle, BurstTimerId);
            KillTimer(Handle, PollTimerId);
            if (_mouseHook != IntPtr.Zero) UnhookWindowsHookEx(_mouseHook);
            if (_keyboardHook != IntPtr.Zero) UnhookWindowsHookEx(_keyboardHook);
            Detach();
            DestroyHandle();
        }
    }
}
