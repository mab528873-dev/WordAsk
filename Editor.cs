using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Automation;
using System.Windows.Forms;

namespace WordAsk {
    static class Native {
        [DllImport("user32.dll")] internal static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] internal static extern uint GetClipboardSequenceNumber();
        [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] internal static extern bool RegisterHotKey(IntPtr h, int id, uint modifiers, uint key);
        [DllImport("user32.dll")] internal static extern bool UnregisterHotKey(IntPtr h, int id);
        [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, Visitor fn, IntPtr arg);
        delegate bool Visitor(IntPtr h, IntPtr arg);
        [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint obj, ref Guid id,
            [MarshalAs(UnmanagedType.IDispatch)] out object result);
        internal static string ClassName(IntPtr h) {
            var name = new StringBuilder(256);
            GetClassName(h, name, name.Capacity);
            return name.ToString();
        }
        internal static object WordWindow(IntPtr root) {
            object window = null;
            EnumChildWindows(root, delegate(IntPtr child, IntPtr ignored) {
                if (ClassName(child) != "_WwG") return true;
                Guid dispatch = new Guid("00020400-0000-0000-C000-000000000046");
                return AccessibleObjectFromWindow(child, 0xfffffff0, ref dispatch, out window) != 0 || window == null;
            }, IntPtr.Zero);
            if (window == null) throw new InvalidOperationException("无法访问 Word，请在可编辑的文档正文中选中文字。");
            return window;
        }
    }

    sealed class Request {
        internal IntPtr Root;
        internal string Text, Scope;
        internal uint ClipboardVersion;
        internal WordSelection Word;
        internal string WorkingDirectory() {
            if(Word!=null && System.IO.Path.IsPathRooted(Word.Name) && !Word.Name.StartsWith(@"\\") && Word.Name.Length>3 && Word.Name[1]==':') {
                string path=System.IO.Path.GetDirectoryName(Word.Name);
                if(path.Length>3 && System.IO.Directory.Exists(path)) return path;
            }
            return System.IO.Directory.CreateDirectory(System.IO.Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),"WordAsk 工作区")).FullName;
        }
        internal static Request Capture(bool clipboard) {
            IntPtr h = Native.GetForegroundWindow();
            var r = new Request { Root = h, Scope = h.ToString() };
            if (clipboard) {
                r.Text = Clipboard.GetText();
                r.Scope = "clipboard";
            } else if (Native.ClassName(h) == "OpusApp") {
                r.Word = WordSelection.Read(h);
                r.Text = r.Word.Text;
                r.Scope += "|" + r.Word.Name;
            } else {
                AutomationElement el = AutomationElement.FocusedElement;
                object pattern;
                if (el == null || el.Current.IsPassword || !el.TryGetCurrentPattern(TextPattern.Pattern, out pattern))
                    throw new InvalidOperationException("此处未提供选区。可先复制问题，再按 Ctrl+Alt+B。");
                var ranges = ((TextPattern)pattern).GetSelection();
                if (ranges.Length == 1) r.Text = ranges[0].GetText(-1);
                r.Scope += "|" + el.Current.ProcessId + "|" + el.Current.AutomationId;
            }
            if (Native.GetForegroundWindow() != h) throw new InvalidOperationException("窗口已切换，未发送。");
            if (String.IsNullOrWhiteSpace(r.Text)) throw new InvalidOperationException("请先选中问题或任务文字。");
            r.ClipboardVersion = Native.GetClipboardSequenceNumber();
            return r;
        }
    }

    sealed class WordSelection {
        internal string Name, Text;
        readonly int start, end;
        readonly object original;
        WordSelection(object range) {
            dynamic r = range;
            if ((int)r.StoryType != 1) throw new InvalidOperationException("请在 Word 正文内使用，页眉、脚注等可用复制模式。");
            start = (int)r.Start;
            end = (int)r.End;
            Name = (string)r.Document.FullName;
            Text = (string)r.Text ?? "";
            if (Text.IndexOf('\a') >= 0 || Text.IndexOf('\f') >= 0)
                throw new InvalidOperationException("选区跨单元格或分节符，请只选正文文字。");
            original = range;
        }
        internal static WordSelection Read(IntPtr h) {
            dynamic window = Native.WordWindow(h);
            return new WordSelection((object)window.Selection.Range.Duplicate);
        }
        internal bool Matches(IntPtr h, Func<IntPtr> foreground) {
            if(foreground()!=h) return false;
            dynamic window=Native.WordWindow(h);
            dynamic current=window.Selection.Range;
            return (int)current.Start==start && (int)current.End==end && (string)current.Text==Text &&
                (string)current.Document.FullName==Name && (bool)current.IsEqual(original);
        }
        internal bool Append(IntPtr h, string answer, Func<IntPtr> foreground) {
            if (foreground() != h) return false;
            dynamic window = Native.WordWindow(h);
            dynamic r = window.Selection.Range.Duplicate;
            if ((int)r.Start != start || (int)r.End != end || (string)r.Text != Text ||
                (string)r.Document.FullName != Name || !(bool)r.IsEqual(original) ||
                (bool)r.Document.ReadOnly || (int)r.Document.ProtectionType != -1) return false;
            // Keep any paragraph mark in the document and insert before it.
            int at = Text.EndsWith("\r", StringComparison.Ordinal) ? end - 1 : end;
            r.SetRange(at, at);
            bool suffix = at < (int)r.Document.Content.End - 1 && (string)r.Document.Range(at, at+1).Text != "\r";
            string value = "\r" + answer.Replace("\r\n","\r").Replace('\n','\r').Replace("\a","") + (suffix ? "\r" : "");
            if (foreground() != h || (int)window.Selection.Start != start || (int)window.Selection.End != end ||
                (string)window.Selection.Text != Text || (int)r.Start != at || (int)r.End != at) return false;
            r.Text = value;
            // Do not leave the question highlighted where typing could overwrite it.
            try {
                if (foreground() == h && (int)window.Selection.Start == start) {
                    int caret = (int)r.End - (suffix ? 1 : 0);
                    window.Selection.SetRange(caret, caret);
                }
            } catch { /* The insert already succeeded. */ }
            return true;
        }
    }
}
