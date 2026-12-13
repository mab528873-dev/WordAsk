using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace WordAsk {
    // Owned by the requesting window, independent of its current selection.
    sealed class Approval : Form {
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr hwnd,out RECT rect);
        [DllImport("user32.dll")] static extern bool IsWindow(IntPtr hwnd);
        [StructLayout(LayoutKind.Sequential)] struct RECT {public int l,t,r,b;}
        sealed class OwnerWindow : IWin32Window {
            public IntPtr Handle {get;set;}
        }
        readonly Timer timer=new Timer();
        readonly Button accept=new Button(), decline=new Button();
        readonly Label title=new Label(), help=new Label(), clock=new Label();
        readonly TextBox detail=new TextBox();
        IntPtr host, root;
        Action<bool> finished;
        DateTime until, ready;
        bool keyY,keyN,allow,showing;
        internal Func<IntPtr> Foreground=Native.GetForegroundWindow;
        internal bool HasDecisionButtons { get {return accept.Text.Contains("批准") && decline.Text.Contains("拒绝");} }
        protected override bool ShowWithoutActivation {get{return true;}}
        protected override CreateParams CreateParams {
            get {var p=base.CreateParams;p.ExStyle|=0x08000000|0x80;return p;}
        }
        protected override void WndProc(ref Message m) {
            if(m.Msg==0x21) {m.Result=new IntPtr(3);return;}
            base.WndProc(ref m);
        }
        internal Approval() {
            FormBorderStyle=FormBorderStyle.None;
            StartPosition=FormStartPosition.Manual;
            ShowInTaskbar=false;
            Font=new Font("Microsoft YaHei UI",10);
            BackColor=Color.FromArgb(21,61,89);
            var panel=new TableLayoutPanel { Dock=DockStyle.Fill,ColumnCount=2,RowCount=4,
                BackColor=Color.White,Padding=new Padding(15,8,15,12),Margin=Padding.Empty};
            Padding=new Padding(2);
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,50));
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,50));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute,42));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute,37));
            panel.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute,53));
            title.Text="WordAsk  ·  Codex 请求授权";
            title.Font=new Font(Font.FontFamily,12,FontStyle.Bold);
            title.ForeColor=BackColor;
            title.TextAlign=ContentAlignment.MiddleLeft;
            clock.TextAlign=ContentAlignment.MiddleRight;
            clock.ForeColor=Color.FromArgb(133,70,16);
            help.TextAlign=ContentAlignment.MiddleLeft;
            help.Text="请核对操作和路径。点击下方按钮或按对应快捷键，不能确认请拒绝。";
            detail.ReadOnly=true;
            detail.Multiline=true;
            detail.WordWrap=true;
            detail.ScrollBars=ScrollBars.Vertical;
            detail.BackColor=Color.FromArgb(244,248,250);
            detail.ForeColor=Color.FromArgb(25,40,52);
            detail.BorderStyle=BorderStyle.FixedSingle;
            detail.MaxLength=0;
            accept.BackColor=BackColor; accept.ForeColor=Color.White;
            decline.BackColor=Color.FromArgb(245,233,229); decline.ForeColor=Color.Maroon;
            accept.FlatStyle=decline.FlatStyle=FlatStyle.Flat;
            accept.Click+=delegate { Decide(true); };
            decline.Click+=delegate { Decide(false); };
            panel.Controls.Add(title,0,0);panel.Controls.Add(clock,1,0);
            panel.Controls.Add(help,0,1);panel.SetColumnSpan(help,2);
            panel.Controls.Add(detail,0,2);panel.SetColumnSpan(detail,2);
            panel.Controls.Add(decline,0,3);panel.Controls.Add(accept,1,3);
            foreach(Control control in panel.Controls) control.Dock=DockStyle.Fill;
            Controls.Add(panel);
            timer.Interval=200;
            timer.Tick+=delegate { RefreshPanel(); };
        }
        internal bool ShowRequest(IntPtr owner,Request req,string details,Action<bool> callback) {
            root=req.Root;
            if(!IsWindow(root))return false;
            host=owner;
            FormatDetails(details);
            ready=DateTime.UtcNow.AddMilliseconds(600);
            until=DateTime.UtcNow.AddMinutes(5);
            finished=callback;
            timer.Start();
            RefreshPanel();
            return true;
        }
        internal void FormatDetails(string details) {
            allow=!String.IsNullOrWhiteSpace(details) && details.Length<=200000;
            detail.Text=allow?Regex.Replace(details.Replace("\r\n","\n").Replace('\r','\n'),
                @"[\p{Cf}\u0000-\u0009\u000b-\u001f]",m=>"\\u"+((int)m.Value[0]).ToString("X4")).Replace("\n","\r\n"):
                "请求内容无法完整显示，不能批准。请拒绝后让 Codex 拆分任务。";
            detail.SelectionStart=0;
            detail.SelectionLength=0;
            SetButtonLabels();
            accept.Enabled=false;
        }
        void SetButtonLabels() {
            accept.Text="批准本次"+(keyY?"    Ctrl + Alt + Y":"（点击批准）");
            decline.Text="拒绝"+(keyN?"    Ctrl + Alt + N":"（点击拒绝）");
        }
        void Unregister() {
            if(keyY) Native.UnregisterHotKey(host,61);
            if(keyN) Native.UnregisterHotKey(host,62);
            keyY=keyN=false;
        }
        void RefreshPanel() {
            var left=until-DateTime.UtcNow;
            if(left.TotalSeconds<=0 || !IsWindow(root)) {Decide(false);return;}
            IntPtr fg=Foreground();
            if(fg!=root && (!IsHandleCreated || fg!=Handle)) {
                if(Visible) Hide();
                if(showing){Unregister();showing=false;}
                return;
            }
            RECT r;
            if(!GetWindowRect(root,out r))return;
            var screen=Screen.FromHandle(root).WorkingArea;
            var area=Rectangle.Intersect(screen,Rectangle.FromLTRB(r.l,r.t,r.r,r.b));
            if(area.Width<200 || area.Height<180) area=screen;
            int width=Math.Min(850,Math.Max(450,area.Width-42));
            int height=Math.Min(Math.Max(300,area.Height-65),detail.TextLength>330?480:320);
            int x=Math.Max(screen.Left,Math.Min(screen.Right-width,area.Left+(area.Width-width)/2));
            int y=Math.Max(screen.Top,Math.Min(screen.Bottom-height,area.Bottom-height-38));
            var bounds=new Rectangle(x,y,width,height);
            if(Bounds!=bounds) Bounds=bounds;
            clock.Text="等待选择  ·  "+Math.Ceiling(left.TotalSeconds)+" 秒后自动拒绝";
            if(!showing) {
                keyY=allow && Native.RegisterHotKey(host,61,0x4003,'Y');
                keyN=Native.RegisterHotKey(host,62,0x4003,'N');
                SetButtonLabels();
                showing=true;
                ready=DateTime.UtcNow.AddMilliseconds(600);
            }
            accept.Enabled=allow && DateTime.UtcNow>=ready;
            if(!Visible) Show(new OwnerWindow{Handle=root});
        }
        internal void Decide(bool yes) {
            if(yes && (!allow || !Visible || !accept.Enabled || DateTime.UtcNow>=until ||
                (Foreground()!=root && Foreground()!=Handle))) return;
            var done=finished;
            finished=null;
            if(done!=null)done(yes);
        }
        protected override void Dispose(bool disposing) {
            if(disposing) {timer.Dispose();Unregister();}
            base.Dispose(disposing);
        }
    }
}
