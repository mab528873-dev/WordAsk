using System;
using System.Drawing;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.Collections.Generic;

namespace WordAsk {
    // This small status strip ignores clicks and never takes keyboard focus.
    sealed class Notice : Form {
        readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
        readonly Label line = new Label();
        internal bool Allowed;
        internal string Status = "就绪";
        internal void Silence() { Allowed = false; timer.Stop(); Hide(); }
        protected override bool ShowWithoutActivation { get { return true; } }
        protected override CreateParams CreateParams {
            get {
                CreateParams p = base.CreateParams;
                p.ExStyle |= 0x08000000 | 0x80 | 0x20;
                return p;
            }
        }
        internal Notice() {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.FromArgb(23,46,58);
            line.ForeColor = Color.White;
            line.Font = new Font("Microsoft YaHei UI",10F);
            line.Dock = DockStyle.Fill;
            line.TextAlign = ContentAlignment.MiddleLeft;
            line.Padding = new Padding(16,8,16,8);
            Controls.Add(line);
            timer.Tick += delegate { Hide(); timer.Stop(); };
        }
        internal void Say(string s, int ms) {
            Status = s;
            if (!Allowed) return;
            timer.Stop();
            line.Text = "WordAsk   ·   " + s;
            Rectangle area = Screen.FromHandle(Native.GetForegroundWindow()).WorkingArea;
            int width = Math.Min(area.Width - 40, 490);
            int height = TextRenderer.MeasureText(line.Text, line.Font, new Size(width-44, 500),
                TextFormatFlags.WordBreak).Height + 26;
            Bounds = new Rectangle(area.Right - width - 16, area.Bottom - height - 16, width, height);
            if (!Visible) Show();
            timer.Interval = ms;
            timer.Start();
        }
        protected override void Dispose(bool disposing) { if (disposing) timer.Dispose(); base.Dispose(disposing); }
    }

    sealed class Tray : NativeWindow, IDisposable {
        readonly AppServer agent = new AppServer();
        Approval approval;
        bool clearing;
        SynchronizationContext ui;
        readonly Notice notice = new Notice();
        readonly NotifyIcon icon = new NotifyIcon();
        readonly Icon badge = MakeBadge();
        [DllImport("user32.dll")] static extern bool DestroyIcon(IntPtr handle);
        static Icon MakeBadge() {
            using (var bmp = new Bitmap(32,32))
            using (var ctx = Graphics.FromImage(bmp))
            using (var pen = new Pen(Color.White,3.5f)) {
                ctx.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                ctx.Clear(Color.FromArgb(15,91,170));
                ctx.DrawLines(pen,new [] {new Point(4,7),new Point(10,25),new Point(16,11),
                                          new Point(22,25),new Point(28,7)});
                IntPtr handle = bmp.GetHicon();
                try { return (Icon)Icon.FromHandle(handle).Clone(); } finally { DestroyIcon(handle); }
            }
        }
        readonly ContextMenuStrip menu = new ContextMenuStrip();
        readonly List<Model> models = Catalog.Load();
        readonly Preferences prefs;
        readonly ToolStripMenuItem modelMenu = new ToolStripMenuItem();
        readonly ToolStripMenuItem speedMenu = new ToolStripMenuItem();
        readonly ToolStripMenuItem effortMenu = new ToolStripMenuItem();
        readonly ToolStripMenuItem notices = new ToolStripMenuItem("显示右下角提示");
        readonly ToolStripMenuItem web = new ToolStripMenuItem("联网搜索");
        readonly ToolStripMenuItem desktop = new ToolStripMenuItem("允许在桌面及其子文件夹新建文件");
        readonly ToolStripMenuItem status = new ToolStripMenuItem();
        readonly string keys = "JKLBU";
        readonly string conflicts;
        CancellationTokenSource running;
        string last;
        bool closed;
        internal Tray(bool check) {
            CreateHandle(new CreateParams { Caption = "WordAsk.Hotkeys" });
            // Install a WinForms synchronization context before any background requests.
            SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
            ui=SynchronizationContext.Current;
            try { prefs = check ? new Preferences() : Preferences.Load(Preferences.PathName, models); }
            catch { prefs = new Preferences(); notice.Status = "无法读取设置，使用默认值。"; }
            notice.Allowed = prefs.ShowNotices;
            for (int i = 0; i < keys.Length; i++)
                if (!Native.RegisterHotKey(Handle, i+1, 0x4003, keys[i])) conflicts += " " + keys[i];
            status.Enabled = false;
            menu.Items.Add(status);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(modelMenu);
            menu.Items.Add(speedMenu);
            menu.Items.Add(effortMenu);
            menu.Items.Add(web);
            web.Click += delegate { prefs.WebSearch = !prefs.WebSearch; Save(); };
            menu.Items.Add(desktop);
            desktop.Click += delegate { prefs.DesktopSave = !prefs.DesktopSave; Save(); };
            menu.Items.Add(notices);
            notices.Click += delegate { prefs.ShowNotices = !prefs.ShowNotices; Save(); };
            menu.Opening += delegate {
                status.Text = "WordAsk  ·  " + (approval!=null ? "等待授权，请返回原窗口" : running == null ? notice.Status : "正在处理");
                RefreshSettings();
            };
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Ctrl + Alt + J    选区新提问").Enabled = false;
            menu.Items.Add("Ctrl + Alt + K    选区追问").Enabled = false;
            menu.Items.Add("Ctrl + Alt + U    原生任务（同 J）").Enabled = false;
            menu.Items.Add("Ctrl + Alt + B    发送剪贴板文字").Enabled = false;
            menu.Items.Add("复制上次回答   Ctrl + Alt + L", null, delegate { Copy(); });
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("停止并断开当前会话", null, delegate { Reset(); });
            menu.Items.Add("退出 WordAsk", null, delegate { Application.ExitThread(); });
            icon.Icon = badge;
            icon.Text = "WordAsk  |  Ctrl + Alt + J";
            icon.ContextMenuStrip = menu;
            icon.DoubleClick += delegate { menu.Show(Cursor.Position); };
            icon.Visible = true;
            if (!Ready || prefs.ShowNotices) Help();
        }
        void Save() {
            if (!prefs.ShowNotices) notice.Silence();
            else notice.Allowed = true;
            try { prefs.Save(Preferences.PathName); }
            catch { notice.Say("无法保存设置，本次运行仍然有效。",5000); }
        }
        void Choice(ToolStripMenuItem parent, string title, bool selected, Action change) {
            var row = new ToolStripMenuItem(title) { Checked = selected };
            row.Click += delegate { change(); Save(); };
            parent.DropDownItems.Add(row);
        }
        void RefreshSettings() {
            notices.Checked = prefs.ShowNotices;
            web.Checked = prefs.WebSearch;
            desktop.Checked = prefs.DesktopSave;
            Model selected = models.Find(m => m.slug == prefs.ModelId);
            modelMenu.Text = "模型    " + (selected == null ? "CLI 自动" : selected.display_name);
            speedMenu.Text = "输出速度    " + (prefs.Fast ? "快速" : "标准");
            effortMenu.Text = "推理强度    " + (prefs.Effort == "" ? "模型默认" : prefs.Effort);
            foreach (var group in new [] {modelMenu,speedMenu,effortMenu})
                while (group.DropDownItems.Count > 0) group.DropDownItems[0].Dispose();
            Choice(modelMenu,"CLI 自动",selected == null,delegate { prefs.Select(null); });
            foreach (var model in models)
                Choice(modelMenu,model.display_name ?? model.slug, model == selected,delegate { prefs.Select(model); });
            if (models.Count == 0) modelMenu.DropDownItems.Add("请先登录并运行 Codex CLI").Enabled = false;
            Choice(speedMenu,"标准", !prefs.Fast,delegate { prefs.Fast = false; });
            if (selected == null || selected.Fast)
                Choice(speedMenu,"快速 Fast（消耗更多额度）",prefs.Fast,delegate { prefs.Fast = true; });
            Choice(effortMenu,"模型默认",prefs.Effort == "",delegate { prefs.Effort = ""; });
            if (selected == null) effortMenu.DropDownItems.Add("请先选择具体模型").Enabled = false;
            else if (selected.supported_reasoning_levels != null) {
                foreach (var level in selected.supported_reasoning_levels) {
                    if (level == null || !Preferences.Valid(level.effort)) continue;
                    string value = level.effort;
                    Choice(effortMenu,value,prefs.Effort == value,delegate { prefs.Effort = value; });
                }
            }
        }
        internal bool TestQuiet() {
            RefreshSettings();
            RefreshSettings();
            Help();
            Reset();
            Copy();
            return !notice.Visible && !notice.Allowed && !notices.Checked && !web.Checked && speedMenu.DropDownItems.Count == 2;
        }
        internal bool Ready { get { return string.IsNullOrEmpty(conflicts); } }
        void Help() {
            if (!Ready) notice.Say("快捷键被占用 Ctrl+Alt+" + conflicts + "。请关闭冲突软件后重启助手。",10000);
            else notice.Say("选中问题，Ctrl+Alt+J 提问，Ctrl+Alt+K 追问。Word 中保持选区，其他软件用 Ctrl+V 粘贴。",7000);
        }
        void Reset() {
            if (running != null) running.Cancel();
            if(approval!=null) approval.Decide(false);
            if(running==null) agent.Dispose(); else clearing=true;
            last = null;
            notice.Say("已断开会话，本机 Codex 历史仍保留。",3000);
        }
        void Copy() {
            if (last == null) { notice.Say("还没有可复制的回答。",3500); return; }
            try {
                Clipboard.SetText(last.Replace("\r\n","\n").Replace("\n","\r\n"));
                notice.Say("已复制回答，在目标位置按 Ctrl+V 粘贴。",4500);
            } catch { notice.Say("剪贴板正忙，请再按 Ctrl+Alt+L。",4000); }
        }
        protected override void WndProc(ref Message m) {
            if (m.Msg == 0x0312) {
                int action = m.WParam.ToInt32();
                if (action == 61 || action == 62) {
                    if (approval!=null) approval.Decide(action==61);
                }
                else if (action == 3) Copy();
                else Send(action == 2, action == 4);
            } else base.WndProc(ref m);
        }
        bool AskApproval(Request request,string details,CancellationToken token) {
            var gate=new TaskCompletionSource<bool>();
            ui.Post(delegate {
                if(closed || token.IsCancellationRequested || approval!=null) { gate.TrySetResult(false);return; }
                var prompt=new Approval();
                approval=prompt;
                Action<bool> finish=delegate(bool yes) {
                    approval=null;
                    try { prompt.Dispose(); } finally { gate.TrySetResult(yes); }
                };
                try {
                    if(!prompt.ShowRequest(Handle,request,details,finish)) finish(false);
                } catch { finish(false); }
            },null);
            gate.Task.Wait(token);
            return gate.Task.Result;
        }
        async void Send(bool follow, bool clipboard) {
            if (running != null) { notice.Say("正在处理，可在托盘菜单停止。",3000); return; }
            CancellationTokenSource pending=null;
            try {
                Request request=Request.Capture(clipboard);
                if(follow && agent.Scope!=request.Scope) {
                    notice.Say("请先在当前窗口按 Ctrl+Alt+J 开始对话。",4500); return;
                }
                string cwd=follow?agent.DirectoryName:request.WorkingDirectory();
                var config=prefs.Snapshot();
                pending=running=new CancellationTokenSource();
                var token=pending.Token;
                agent.Confirm=details=>AskApproval(request,details,token);
                icon.Text="WordAsk  |  Codex 正在处理";
                notice.Say("已提交给 Codex，请保留选区。",3000);
                string reply=await Task.Run(()=>agent.Ask(request.Scope,cwd,request.Text,follow,config,token));
                if(closed) return;
                token.ThrowIfCancellationRequested();
                last=reply;
                if(request.Word!=null) {
                    bool done=false;
                    try { done=request.Word.Append(request.Root,reply,Native.GetForegroundWindow); } catch {}
                    notice.Say(done ? "已写入 Word，Ctrl+Z 可撤销文字插入。" :
                        "已完成，原选区已变化。Ctrl+Alt+L 可复制答复。",5000);
                } else if(request.ClipboardVersion==Native.GetClipboardSequenceNumber() &&
                        Native.GetForegroundWindow()==request.Root) Copy();
                else notice.Say("回答已就绪。Ctrl+Alt+L 可复制。",5000);
            } catch(Exception ex) {
                if(closed) return;
                if(pending!=null && pending.IsCancellationRequested) notice.Say("已停止，已完成的文件操作不会回滚。",4500);
                else if(ex is InvalidOperationException) notice.Say(ex.Message,6000);
                else notice.Say(pending==null ? "无法读取选区，请检查文档和工作目录。" :
                    "后台服务异常，请检查 Codex 登录、配置和连接。",5500);
            } finally {
                if(pending!=null) { running=null; agent.Confirm=null; pending.Dispose(); }
                if(clearing) { agent.Dispose(); clearing=false; }
                if(!closed) icon.Text="WordAsk  |  Ctrl + Alt + J";
            }
        }
        public void Dispose() {
            closed = true;
            if(approval!=null) approval.Decide(false);
            if(running!=null) running.Cancel();
            else agent.Dispose();
            for (int i = 0; i < keys.Length; i++) Native.UnregisterHotKey(Handle,i+1);
            icon.Visible = false;
            icon.Dispose();
            badge.Dispose();
            menu.Dispose();
            notice.Dispose();
            DestroyHandle();
        }
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        [STAThread] static int Main(string[] args) {
            bool first;
            using (var mutex = new Mutex(true,@"Local\WordAsk.Desktop.1",out first)) {
                if (!first) return 2;
                SetProcessDPIAware();
                Application.EnableVisualStyles();
                IntPtr before = Native.GetForegroundWindow();
                bool check = args.Length == 1 && args[0] == "--check";
                using (var tray = new Tray(check)) {
                    if (check) {
                        if (!tray.TestQuiet()) return 4;
                        Application.DoEvents();
                        if (before != Native.GetForegroundWindow()) return 3;
                        return tray.Ready ? 0 : 1;
                    }
                    Application.Run();
                }
                return 0;
            }
        }
    }
}
