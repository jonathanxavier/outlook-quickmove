using Microsoft.Win32;
using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace QuickMove
{
    public partial class ShortcutSettingsWindow : Window
    {
        public ShortcutBinding QuickMoveShortcut { get; private set; }
        public ShortcutBinding QuickBrowseShortcut { get; private set; }

        public ShortcutSettingsWindow(ShortcutBinding currentQuickMove, ShortcutBinding currentQuickBrowse)
        {
            InitializeComponent();

            if (IsWindowsInDarkMode())
            {
                ApplyDarkTheme();
            }

#if DEBUG
            Title = "QuickMove " + ThisAddIn.version + " - Shortcuts DEBUG";
#else
            Title = "QuickMove " + ThisAddIn.version + " - Shortcuts";
#endif

            QuickMoveShortcut = currentQuickMove ?? ShortcutBinding.Empty;
            QuickBrowseShortcut = currentQuickBrowse ?? ShortcutBinding.Empty;

            RefreshFields();
            txtQuickMoveShortcut.Focus();
        }

        private void RefreshFields()
        {
            txtQuickMoveShortcut.Text = QuickMoveShortcut.ToDisplayString();
            txtQuickBrowseShortcut.Text = QuickBrowseShortcut.ToDisplayString();
        }

        private void ShowValidationError(string message)
        {
            if (string.IsNullOrEmpty(message))
            {
                txtValidation.Text = string.Empty;
                txtValidation.Visibility = Visibility.Collapsed;
            }
            else
            {
                txtValidation.Text = message;
                txtValidation.Visibility = Visibility.Visible;
            }
        }

        private void CaptureKeyStroke(KeyEventArgs e, bool isQuickMove)
        {
            Key key = e.Key == Key.System ? e.SystemKey : e.Key;
            ModifierKeys modifiers = Keyboard.Modifiers;

            if (key == Key.Tab && modifiers == ModifierKeys.None)
            {
                return;
            }

            if (key == Key.Escape && modifiers == ModifierKeys.None)
            {
                return;
            }

            e.Handled = true;

            if ((key == Key.Back || key == Key.Delete) && modifiers == ModifierKeys.None)
            {
                if (isQuickMove)
                {
                    QuickMoveShortcut = ShortcutBinding.Empty;
                }
                else
                {
                    QuickBrowseShortcut = ShortcutBinding.Empty;
                }

                ShowValidationError(null);
                RefreshFields();
                return;
            }

            if (ShortcutBinding.IsModifierOnlyKey(key))
            {
                return;
            }

            if (!ShortcutBinding.IsValidCombination(modifiers, key))
            {
                ShowValidationError("Shortcut must include Ctrl or Alt (or use a function key F1-F24), and cannot use the Windows key.");
                return;
            }

            ShortcutBinding candidate = new ShortcutBinding(modifiers, key);
            ShortcutBinding other = isQuickMove ? QuickBrowseShortcut : QuickMoveShortcut;

            if (!other.IsEmpty && candidate.Equals(other))
            {
                ShowValidationError("QuickMove and QuickBrowse cannot use the same shortcut (" + candidate + ").");
                return;
            }

            if (isQuickMove)
            {
                QuickMoveShortcut = candidate;
            }
            else
            {
                QuickBrowseShortcut = candidate;
            }

            ShowValidationError(null);
            RefreshFields();
        }

        private void txtQuickMoveShortcut_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            CaptureKeyStroke(e, true);
        }

        private void txtQuickBrowseShortcut_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            CaptureKeyStroke(e, false);
        }

        private void btnClearQuickMove_Click(object sender, RoutedEventArgs e)
        {
            QuickMoveShortcut = ShortcutBinding.Empty;
            ShowValidationError(null);
            RefreshFields();
        }

        private void btnClearQuickBrowse_Click(object sender, RoutedEventArgs e)
        {
            QuickBrowseShortcut = ShortcutBinding.Empty;
            ShowValidationError(null);
            RefreshFields();
        }

        private void btnResetDefaults_Click(object sender, RoutedEventArgs e)
        {
            QuickMoveShortcut = ShortcutBinding.ParseOrDefault(ShortcutBinding.DefaultQuickMove, ShortcutBinding.DefaultQuickMove);
            QuickBrowseShortcut = ShortcutBinding.ParseOrDefault(ShortcutBinding.DefaultQuickBrowse, ShortcutBinding.DefaultQuickBrowse);
            ShowValidationError(null);
            RefreshFields();
        }

        private void btnSave_Click(object sender, RoutedEventArgs e)
        {
            if (!QuickMoveShortcut.IsEmpty && QuickMoveShortcut.Equals(QuickBrowseShortcut))
            {
                ShowValidationError("QuickMove and QuickBrowse cannot use the same shortcut.");
                return;
            }

            DialogResult = true;
            Close();
        }

        private void btnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private void ApplyDarkTheme()
        {
            SolidColorBrush windowBg = new SolidColorBrush(Color.FromRgb(31, 31, 31));
            SolidColorBrush inputBg = new SolidColorBrush(Color.FromRgb(45, 45, 45));
            SolidColorBrush borderBrush = new SolidColorBrush(Color.FromRgb(85, 85, 85));
            SolidColorBrush textFg = new SolidColorBrush(Color.FromRgb(255, 255, 255));

            Background = windowBg;
            lblInstructions.Foreground = textFg;
            lblQuickMove.Foreground = textFg;
            lblQuickBrowse.Foreground = textFg;

            Control[] controls =
            {
                txtQuickMoveShortcut,
                txtQuickBrowseShortcut,
                btnClearQuickMove,
                btnClearQuickBrowse,
                btnResetDefaults,
                btnSave,
                btnCancel
            };

            foreach (Control ctrl in controls)
            {
                ctrl.Background = inputBg;
                ctrl.Foreground = textFg;
                ctrl.BorderBrush = borderBrush;
            }

            txtValidation.Foreground = new SolidColorBrush(Color.FromRgb(255, 128, 128));
        }

        private static bool IsWindowsInDarkMode()
        {
            const string registryKey = @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize";
            const string registryValue = "AppsUseLightTheme";

            object theme = Registry.GetValue(registryKey, registryValue, 1);
            return theme is int value && value == 0;
        }
    }
}
