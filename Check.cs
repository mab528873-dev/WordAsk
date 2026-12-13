using System;
using System.IO;
using System.Threading;
using System.Runtime.InteropServices;

namespace WordAsk {
    class Check {
        static void Require(bool ok, string label) {
            if(!ok) throw new Exception("Failed: "+label);
            Console.WriteLine("OK "+label);
        }
        static void ExportCheck(bool online) {
            string folder=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"ExportTest-"+Guid.NewGuid().ToString("N"));
            string root=Path.Combine(folder,"Desktop");
            string child=Path.Combine(root,"课程资料");
            Directory.CreateDirectory(child);
            string file=Path.Combine(folder,"样本.txt");
            string code=Guid.NewGuid().ToString("N");
            File.WriteAllText(file,code);
            var exporter=new DesktopExport(root);
            try {
                Require(File.ReadAllText(exporter.CopyNew(folder,"样本.txt","样本.txt"))==code,"create new");
                Require(exporter.CopyNew(folder,"样本.txt","样本.txt").EndsWith(" (1).txt"),"preserve existing");
                foreach(string target in new[]{"../escape.txt","a.cmd","x.txt:stream","Z:/outside.txt"}) {
                    bool denied=false;
                    try{exporter.CopyNew(folder,"样本.txt",target);}catch(InvalidOperationException){denied=true;}
                    Require(denied,"reject invalid target");
                }
                if(online) using(var app=new AppServer()) using(var timeout=new CancellationTokenSource(150000)) {
                    app.Desktop=exporter;
                    app.TestLog=Console.WriteLine;
                    app.Confirm=s=>false;
                    string reply=app.Ask("test",folder,"请将本工作目录里已完成的 样本.txt 导出至桌面的课程资料文件夹，文件名为 成品.txt。只使用内置的桌面导出功能。请返回实际保存路径。",false,new Preferences{Effort="low"},timeout.Token);
                    Console.WriteLine(reply);
                    Require(app.Exports==1 && File.ReadAllText(Path.Combine(child,"成品.txt"))==code,"native desktop export without approval");
                }
            } finally {
                File.Delete(file);File.Delete(Path.Combine(root,"样本.txt"));File.Delete(Path.Combine(root,"样本 (1).txt"));
                File.Delete(Path.Combine(child,"成品.txt"));
                foreach(var d in new[]{child,root,folder}) {
                    if(Directory.GetFileSystemEntries(d).Length>0) continue;
                    for(int i=0;i<30;i++) {
                        try { Directory.Delete(d,false); break; }
                        catch(IOException) { Thread.Sleep(150); }
                    }
                }
            }
        }
        static void Online() {
            string folder=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"Test-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            string input=Path.Combine(folder,"input.txt"), output=Path.Combine(folder,"output.txt");
            string code="WA-"+Guid.NewGuid().ToString("N").Substring(0,10);
            File.WriteAllText(input,code);
            using(var server=new AppServer())
            using(var cts=new CancellationTokenSource(240000)) {
                server.TestLog=Console.WriteLine;
                server.Confirm=delegate(string s){Console.WriteLine("Test declined: "+s);return false;};
                try {
                    var pref=new Preferences {Effort="low"};
                    string answer=server.Ask("test",folder,
                        "请实际读取工作目录中的 input.txt，把其中的编号原样写入同一目录的新文件 output.txt。禁止访问其他目录，禁止打开任何窗口。最后仅回答该编号。",false,pref,cts.Token);
                    Console.WriteLine("Model "+server.Model+" Actions "+server.Commands+" edits "+server.FileChanges+" answer "+answer);
                    Require(answer.Contains(code) && File.Exists(output) && File.ReadAllText(output).Trim()==code,"native file operations");
                    Require(server.Searches==0,"no web searches");
                    string result=server.Ask("test",folder,"不要使用工具。请只复述我刚才让你写入的编号。",true,pref,cts.Token);
                    Require(result.Contains(code),"follow-up");
                    pref.WebSearch=true;
                    result=server.Ask("test",folder,"请先复述上轮的编号（仅在回答中使用，不得搜索此编号），并实际联网搜索 Python 官方网站的下载页面，附官网链接。",true,pref,cts.Token);
                    Console.WriteLine("Searches "+server.Searches+" "+result);
                    Require(result.Contains(code) && result.Contains("python.org") && server.Searches>0,"resume + web search");
                } finally {
                    server.Dispose();
                    File.Delete(input); File.Delete(output);
                    if(Directory.GetFileSystemEntries(folder).Length==0) Directory.Delete(folder,false);
                }
            }
        }
        [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr hwnd, uint relation);
        static void SimulatedWindow() {
            using(var window=new System.Windows.Forms.Form())
            using(var host=new System.Windows.Forms.Control()) {
                var req=new Request{Root=window.Handle};
                foreach(bool approve in new[]{false,true}) using(var panel=new Approval()) {
                    panel.Opacity=0;
                    bool active=false;
                    panel.Foreground=()=>active?req.Root:IntPtr.Zero;
                    bool? answer=null;
                    Require(panel.ShowRequest(host.Handle,req,"仅模拟授权，未连接实际命令。"+new string('a',5500),yes=>answer=yes),"request opened");
                    Require(!panel.Visible && answer==null,"inactive waits");
                    Action<bool> simulate=present=>{
                        active=present;
                        for(int i=0;i<(present?24:9);i++){System.Windows.Forms.Application.DoEvents();Thread.Sleep(50);}
                    };
                    simulate(true);
                    Require(panel.HasDecisionButtons && panel.Visible && GetWindow(panel.Handle,4)==window.Handle,"owned by simulated foreground window");
                    simulate(false);
                    Require(!panel.Visible && answer==null,"wait after switching away");
                    simulate(true);
                    Require(panel.Visible && answer==null,"restored after returning");
                    foreach(System.Windows.Forms.Control c in panel.Controls[0].Controls) {
                        var b=c as System.Windows.Forms.Button;
                        if(b!=null && b.Text.StartsWith(approve?"批准":"拒绝")) b.PerformClick();
                    }
                    Require(answer==approve,approve?"accept click":"decline click");
                }
            }
        }
        static void OfficeCheck() {
            dynamic app=null,doc=null;
            var before=Native.GetForegroundWindow();
            try {
                app=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
                app.Visible=false;
                doc=app.Documents.Add();
                doc.Content.Text="第一行\r第二行";
                IntPtr h=new IntPtr((int)doc.ActiveWindow.Hwnd);
                doc.Range(0,7).Select();
                var selection=WordSelection.Read(h);
                Require(selection.Text=="第一行\r第二行","raw Word text and newlines");
                Require(selection.Matches(h,()=>h),"Word identity");
                Require(!selection.Append(h,"结果",()=>IntPtr.Zero),"different foreground blocked");
                var req=new Request{Root=h,Word=selection};
                using(var owner=new System.Windows.Forms.Control())
                using(var notice=new Approval()) {
                    notice.Foreground=()=>h;
                    notice.Opacity=0;
                    bool? answer=null;
                    doc.Range(0,1).Select();
                    Require(notice.ShowRequest(owner.Handle,req,"仅测试，不会执行命令"+new string('x',5000),yes=>answer=yes),"long approval after selection change");
                    Console.WriteLine("Parent "+GetWindow(notice.Handle,4)+" Word "+h+" buttons "+notice.HasDecisionButtons+" visible "+notice.Visible);
                    Require(GetWindow(notice.Handle,4)==h && notice.HasDecisionButtons && notice.Visible,"Word-owned prompt and decision controls");
                    notice.Decide(false);
                    Require(answer==false,"explicit denial");
                }
                using(var owner=new System.Windows.Forms.Control())
                using(var notice=new Approval()) {
                    bool active=false;
                    notice.Foreground=()=>active?h:IntPtr.Zero;
                    notice.Opacity=0;
                    bool? answer=null;
                    Require(notice.ShowRequest(owner.Handle,req,"仅测试，不会执行命令",yes=>answer=yes) && !notice.Visible && answer==null,"wait when Word inactive");
                    active=true;
                    for(int i=0;i<30;i++){System.Windows.Forms.Application.DoEvents(); Thread.Sleep(50);}
                    Require(notice.Visible && answer==null,"prompt restored on returning to Word");
                    notice.Decide(true);
                    Require(answer==true,"synthetic approval");
                }
                doc.Range(0,7).Select();
                Require((string)doc.Content.Text=="第一行\r第二行\r","no prompt saved to document");
                Require(selection.Append(h,"结果",()=>h) && (string)doc.Content.Text=="第一行\r第二行\r结果\r","inline Word reply");
                doc.Undo();
                Require((string)doc.Content.Text=="第一行\r第二行\r","one undo");
                Require(Native.GetForegroundWindow()==before,"foreground unchanged");
            }finally{ if(doc!=null) doc.Close(0); if(app!=null) app.Quit(0); }
        }
        [STAThread] static int Main(string[] args) {
            try {
                if(Array.IndexOf(args,"simulated")>=0) {SimulatedWindow();return 0;}
                if(Array.IndexOf(args,"offline")>=0) {
                    using(var panel=new Approval()) {
                        panel.FormatDetails("申请原因：测试长命令\r"+new string('A',5000));
                        Require(panel.HasDecisionButtons && !panel.Visible,"in-memory approval labels and long content (no display)");
                        panel.FormatDetails("");
                        Require(panel.HasDecisionButtons && !panel.Visible,"empty request rendered safely");
                    }
                    Require(new Preferences().DesktopSave,"desktop export default enabled");
                    ExportCheck(false);
                    return 0;
                }
                if(Array.IndexOf(args,"export")>=0) {ExportCheck(Array.IndexOf(args,"online")>=0);return 0;}
                if(Array.IndexOf(args,"word")>=0) OfficeCheck();
                if(Array.IndexOf(args,"online")>=0) Online();
                return 0;
            } catch(Exception e) {Console.Error.WriteLine(e);return 1;}
        }
    }
}
