using System;
using System.Collections.Generic;
using System.Windows.Input;

namespace QuickMove
{
    public sealed class ShortcutBinding : IEquatable<ShortcutBinding>
    {
        public const string DefaultQuickMove = "Ctrl+Alt+M";
        public const string DefaultQuickBrowse = "Ctrl+Alt+B";

        public static readonly ShortcutBinding Empty = new ShortcutBinding(ModifierKeys.None, Key.None);

        public ModifierKeys Modifiers { get; }
        public Key Key { get; }
        public int VirtualKey { get; }
        public bool IsEmpty => Key == Key.None;

        public ShortcutBinding(ModifierKeys modifiers, Key key)
        {
            if (key == Key.None)
            {
                Modifiers = ModifierKeys.None;
                Key = Key.None;
                VirtualKey = 0;
                return;
            }

            if (!IsValidCombination(modifiers, key))
            {
                throw new ArgumentException("Invalid shortcut key combination.");
            }

            Modifiers = modifiers;
            Key = key;
            VirtualKey = KeyInterop.VirtualKeyFromKey(key);
        }

        public static bool IsModifierOnlyKey(Key key)
        {
            return key == Key.None
                || key == Key.LeftCtrl || key == Key.RightCtrl
                || key == Key.LeftAlt || key == Key.RightAlt
                || key == Key.LeftShift || key == Key.RightShift
                || key == Key.LWin || key == Key.RWin
                || key == Key.System
                || key == Key.DeadCharProcessed
                || key == Key.ImeProcessed;
        }

        public static bool IsFunctionKey(Key key)
        {
            return key >= Key.F1 && key <= Key.F24;
        }

        public static bool IsValidCombination(ModifierKeys modifiers, Key key)
        {
            if (IsModifierOnlyKey(key))
            {
                return false;
            }

            if ((modifiers & ModifierKeys.Windows) != 0)
            {
                return false;
            }

            // Function keys (F1-F24) may be used alone or with any modifier;
            // all other keys require at least Ctrl or Alt so normal typing is unaffected.
            if (IsFunctionKey(key))
            {
                return true;
            }

            return (modifiers & (ModifierKeys.Control | ModifierKeys.Alt)) != 0;
        }

        public bool Matches(int virtualKey, ModifierKeys activeModifiers)
        {
            return !IsEmpty && VirtualKey == virtualKey && Modifiers == activeModifiers;
        }

        public static ShortcutBinding ParseOrDefault(string value, string fallback)
        {
            if (TryParse(value, out ShortcutBinding parsed))
            {
                return parsed;
            }

            if (TryParse(fallback, out ShortcutBinding fallbackBinding))
            {
                return fallbackBinding;
            }

            return Empty;
        }

        public static bool TryParse(string value, out ShortcutBinding binding)
        {
            binding = Empty;

            if (string.IsNullOrWhiteSpace(value))
            {
                return true;
            }

            string trimmed = value.Trim();
            if (string.Equals(trimmed, "None", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            string[] parts = trimmed.Split(new[] { '+' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0)
            {
                return true;
            }

            ModifierKeys modifiers = ModifierKeys.None;
            Key key = Key.None;

            for (int i = 0; i < parts.Length; i++)
            {
                string token = parts[i].Trim();
                if (token.Length == 0)
                {
                    return false;
                }

                if (string.Equals(token, "Ctrl", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(token, "Control", StringComparison.OrdinalIgnoreCase))
                {
                    modifiers |= ModifierKeys.Control;
                }
                else if (string.Equals(token, "Alt", StringComparison.OrdinalIgnoreCase))
                {
                    modifiers |= ModifierKeys.Alt;
                }
                else if (string.Equals(token, "Shift", StringComparison.OrdinalIgnoreCase))
                {
                    modifiers |= ModifierKeys.Shift;
                }
                else
                {
                    if (key != Key.None || !TryParseKeyToken(token, out key))
                    {
                        return false;
                    }
                }
            }

            if (!IsValidCombination(modifiers, key))
            {
                return false;
            }

            binding = new ShortcutBinding(modifiers, key);
            return true;
        }

        private static bool TryParseKeyToken(string token, out Key key)
        {
            if (token.Length == 1 && token[0] >= '0' && token[0] <= '9')
            {
                key = Key.D0 + (token[0] - '0');
                return true;
            }

            return Enum.TryParse(token, true, out key) && !IsModifierOnlyKey(key);
        }

        private static string FormatKeyToken(Key key)
        {
            if (key >= Key.D0 && key <= Key.D9)
            {
                return ((char)('0' + (key - Key.D0))).ToString();
            }

            return key.ToString();
        }

        public string ToDisplayString()
        {
            return IsEmpty ? "None" : ToString();
        }

        public override string ToString()
        {
            if (IsEmpty)
            {
                return string.Empty;
            }

            List<string> parts = new List<string>(4);
            if ((Modifiers & ModifierKeys.Control) != 0)
            {
                parts.Add("Ctrl");
            }
            if ((Modifiers & ModifierKeys.Alt) != 0)
            {
                parts.Add("Alt");
            }
            if ((Modifiers & ModifierKeys.Shift) != 0)
            {
                parts.Add("Shift");
            }

            parts.Add(FormatKeyToken(Key));
            return string.Join("+", parts);
        }

        public bool Equals(ShortcutBinding other)
        {
            if (ReferenceEquals(other, null))
            {
                return false;
            }

            return Modifiers == other.Modifiers && Key == other.Key;
        }

        public override bool Equals(object obj)
        {
            return Equals(obj as ShortcutBinding);
        }

        public override int GetHashCode()
        {
            return ((int)Modifiers * 397) ^ (int)Key;
        }
    }
}
