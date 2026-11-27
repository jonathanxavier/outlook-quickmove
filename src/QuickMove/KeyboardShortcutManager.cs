using System;
using System.Runtime.InteropServices;
using System.Windows.Input;
using System.Windows.Threading;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace QuickMove
{
    internal sealed class KeyboardShortcutManager : IDisposable
    {
        private const int WH_KEYBOARD = 2;
        private const int HC_ACTION = 0;

        private const int VK_SHIFT = 0x10;
        private const int VK_CONTROL = 0x11;
        private const int VK_MENU = 0x12;
        private const int VK_LWIN = 0x5B;
        private const int VK_RWIN = 0x5C;

        private delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [ComImport]
        [Guid("00000114-0000-0000-C000-000000000046")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IOleWindow
        {
            [PreserveSig]
            int GetWindow(out IntPtr phwnd);
        }

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, HookProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        [DllImport("user32.dll")]
        private static extern short GetKeyState(int nVirtKey);

        [DllImport("user32.dll")]
        private static extern IntPtr GetActiveWindow();

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindowEnabled(IntPtr hWnd);

        private readonly Outlook.Application _application;
        private readonly Action _onQuickMove;
        private readonly Action _onQuickBrowse;
        private readonly Dispatcher _dispatcher;
        private readonly HookProc _hookProc;

        private IntPtr _hookHandle = IntPtr.Zero;
        private ShortcutBinding _quickMoveBinding = ShortcutBinding.Empty;
        private ShortcutBinding _quickBrowseBinding = ShortcutBinding.Empty;
        private bool _isModalOpen;
        private bool _isDispatchPending;
        private bool _disposed;

        public ShortcutBinding QuickMoveBinding => _quickMoveBinding;
        public ShortcutBinding QuickBrowseBinding => _quickBrowseBinding;

        public KeyboardShortcutManager(Outlook.Application application, Action onQuickMove, Action onQuickBrowse)
        {
            _application = application ?? throw new ArgumentNullException(nameof(application));
            _onQuickMove = onQuickMove ?? throw new ArgumentNullException(nameof(onQuickMove));
            _onQuickBrowse = onQuickBrowse ?? throw new ArgumentNullException(nameof(onQuickBrowse));
            _dispatcher = Dispatcher.CurrentDispatcher;
            _hookProc = HookCallback;
        }

        public void UpdateBindings(ShortcutBinding quickMove, ShortcutBinding quickBrowse)
        {
            _quickMoveBinding = quickMove ?? ShortcutBinding.Empty;
            _quickBrowseBinding = quickBrowse ?? ShortcutBinding.Empty;
        }

        public void Install()
        {
            if (_disposed || _hookHandle != IntPtr.Zero)
            {
                return;
            }

            uint threadId = GetCurrentThreadId();
            _hookHandle = SetWindowsHookEx(WH_KEYBOARD, _hookProc, IntPtr.Zero, threadId);
        }

        public void SetModalOpen(bool isOpen)
        {
            _isModalOpen = isOpen;
        }

        private static bool IsKeyDown(int virtualKey)
        {
            return (GetKeyState(virtualKey) & 0x8000) != 0;
        }

        private static ModifierKeys GetCurrentModifiers()
        {
            ModifierKeys modifiers = ModifierKeys.None;
            if (IsKeyDown(VK_CONTROL))
            {
                modifiers |= ModifierKeys.Control;
            }
            if (IsKeyDown(VK_MENU))
            {
                modifiers |= ModifierKeys.Alt;
            }
            if (IsKeyDown(VK_SHIFT))
            {
                modifiers |= ModifierKeys.Shift;
            }
            return modifiers;
        }

        private bool IsActiveMailExplorerReady()
        {
            try
            {
                Outlook.Explorer explorer = _application.ActiveWindow() as Outlook.Explorer;
                if (explorer == null || explorer.CurrentFolder == null)
                {
                    return false;
                }

                if (explorer is IOleWindow oleWindow && oleWindow.GetWindow(out IntPtr explorerHwnd) == 0 && explorerHwnd != IntPtr.Zero)
                {
                    IntPtr activeHwnd = GetActiveWindow();
                    if (activeHwnd != explorerHwnd || !IsWindowEnabled(explorerHwnd))
                    {
                        return false;
                    }
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode == HC_ACTION && !_isModalOpen && !_isDispatchPending)
            {
                long lp = lParam.ToInt64();
                bool isKeyUp = (lp & 0x80000000L) != 0;
                bool wasAlreadyDown = (lp & 0x40000000L) != 0;

                if (!isKeyUp && !wasAlreadyDown)
                {
                    int vk = unchecked((int)wParam.ToInt64());
                    bool couldMatchMove = !_quickMoveBinding.IsEmpty && _quickMoveBinding.VirtualKey == vk;
                    bool couldMatchBrowse = !_quickBrowseBinding.IsEmpty && _quickBrowseBinding.VirtualKey == vk;

                    if ((couldMatchMove || couldMatchBrowse) && !IsKeyDown(VK_LWIN) && !IsKeyDown(VK_RWIN))
                    {
                        ModifierKeys modifiers = GetCurrentModifiers();
                        Action matchedAction = null;

                        if (couldMatchMove && _quickMoveBinding.Matches(vk, modifiers))
                        {
                            matchedAction = _onQuickMove;
                        }
                        else if (couldMatchBrowse && _quickBrowseBinding.Matches(vk, modifiers))
                        {
                            matchedAction = _onQuickBrowse;
                        }

                        if (matchedAction != null && IsActiveMailExplorerReady())
                        {
                            _isDispatchPending = true;
                            _dispatcher.BeginInvoke(DispatcherPriority.Normal, new Action(() =>
                            {
                                try
                                {
                                    matchedAction();
                                }
                                finally
                                {
                                    _isDispatchPending = false;
                                }
                            }));

                            return (IntPtr)1;
                        }
                    }
                }
            }

            return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            if (_hookHandle != IntPtr.Zero)
            {
                UnhookWindowsHookEx(_hookHandle);
                _hookHandle = IntPtr.Zero;
            }
        }
    }
}
