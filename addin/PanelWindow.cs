using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ZColin.MailPanel
{
    internal sealed class Request
    {
        public int id { get; set; }
        public string command { get; set; }
        public int width { get; set; }
        public int index { get; set; }
        public int size { get; set; }
        public string action { get; set; }
        public string name { get; set; }
        public Query query { get; set; }
        public MailRef mail { get; set; }
        public MailRef[] mails { get; set; }
        public string[] keep { get; set; }
    }

    // Modeless Outlook-owned window. There is no external listener or automation server.
    internal sealed class PanelWindow : PanelFrame
    {
        private readonly OutlookMail mail;
        private readonly Sync sync;
        private readonly bool standalone;
        private WebView2 view;
        internal const string PageUrl="https://mailpanel.invalid/panel.html";
        private readonly Panel cover=new Panel {Dock=DockStyle.Fill,BackColor=Color.White};
        private readonly Label message=new Label {Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleCenter};
        private readonly Button retry=new Button {Text="重新加载",Width=100,Height=34,FlatStyle=FlatStyle.Flat,Visible=false};
        private readonly System.Windows.Forms.Timer timeout=new System.Windows.Forms.Timer {Interval=15000};
        private bool displayed, appRegion;
        private string stage;
        private bool maximized;
        private readonly JavaScriptSerializer json=new JavaScriptSerializer {MaxJsonLength=32*1024*1024};
        private readonly System.Windows.Forms.Timer timer=new System.Windows.Forms.Timer {Interval=1000};
        private CancellationTokenSource query;
        private object source;
        private bool exporting, stop, saved;
        private static bool loader;
        private string previousStatus;
        private static string WidthPath { get {return Path.Combine(Sync.Root,"width.txt");} }

        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        private sealed class OwnerHandle : IWin32Window
        {
            public IntPtr Handle {get; private set;}
            public OwnerHandle() {Handle=GetForegroundWindow();}
        }

        internal PanelWindow(OutlookMail mail, Sync sync, object item) : base(item==null)
        {
            this.mail=mail;this.sync=sync;source=item;
            standalone=item!=null;
            Text=standalone?"克隆成草稿 · MailPanel":"邮件检索 · MailPanel";
            var strip=new Panel {Dock=DockStyle.Top,Height=44,BackColor=Color.FromArgb(22,49,88)};
            var title=new Label {Text="    MailPanel     /     "+(standalone?"克隆成草稿":"邮件检索"),ForeColor=Color.White,
                Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft};
            title.MouseDown+=(s,e)=>{if (e.Button==MouseButtons.Left) CaptionAction("drag");};
            var close=new Button {Text="×",AccessibleName="关闭",Dock=DockStyle.Right,Width=46,ForeColor=Color.White,FlatStyle=FlatStyle.Flat};
            close.FlatAppearance.BorderSize=0;
            close.FlatAppearance.MouseOverBackColor=Color.FromArgb(193,36,52);
            close.Click+=(s,e)=>Close();
            strip.Controls.Add(title);
            strip.Controls.Add(close);
            retry.BackColor=Color.FromArgb(18,103,189);
            retry.ForeColor=Color.White;
            retry.FlatAppearance.BorderSize=0;
            retry.Click+=(s,e)=>StartBrowser();
            cover.Resize+=(s,e)=>retry.Location=new Point((cover.Width-retry.Width)/2,cover.Height/2+68);
            cover.Controls.Add(retry);
            cover.Controls.Add(message);
            cover.Controls.Add(strip);
            Controls.Add(cover);
            timer.Tick+=Publish;
            timeout.Tick+=(s,e)=>Fail(view,stage+"超时");
        }

        internal void Present()
        {
            if (!Visible)
            {
                var owner=new OwnerHandle();
                var screen=Screen.FromHandle(owner.Handle).WorkingArea;
                StartPosition=FormStartPosition.Manual;
                Size=new Size(Math.Min(Width,screen.Width),Math.Min(Height,screen.Height));
                Location=new Point(screen.Left+(screen.Width-Width)/2,screen.Top+(screen.Height-Height)/2);
                Show(owner);
            }
            if (WindowState==FormWindowState.Minimized) WindowState=FormWindowState.Normal;
            Activate();
            if (displayed && !standalone) Post(new {focusSearch=true});
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            StartBrowser();
        }

        private bool Current(WebView2 browser)
        {
            return !IsDisposed && !Disposing && browser!=null && browser==view && !browser.IsDisposed;
        }

        private void Fail(WebView2 browser,string reason)
        {
            if (!Current(browser) || retry.Visible) return;
            timeout.Stop();
            timer.Stop();
            if (query!=null) query.Cancel();
            stop=true;
            displayed=false;
            message.Text="MailPanel 未能显示界面\n\n"+reason;
            cover.Visible=true;
            cover.BringToFront();
            retry.Visible=true;
            retry.Focus();
        }

        // Keep the native cover until the bundled UI has received the host's reply and rendered.
        private async void StartBrowser()
        {
            if (view!=null)
            {
                var old=view;
                view=null;
                old.Dispose();
            }
            retry.Visible=false;
            message.Text="正在打开 MailPanel…";
            stage="初始化 WebView2";
            timeout.Start();
            var browser=new WebView2 {Dock=DockStyle.Fill,DefaultBackgroundColor=Color.White};
            view=browser;
            Controls.Add(browser);
            cover.BringToFront();
            try
            {
                var assembly=Assembly.GetExecutingAssembly();
                if (!loader)
                {
                    try {CoreWebView2Environment.SetLoaderDllFolderPath(Path.GetDirectoryName(assembly.Location));}
                    catch (InvalidOperationException) {} // Already bound by the SDK.
                    loader=true;
                }
                var environment=await CoreWebView2Environment.CreateAsync(null,Path.Combine(Sync.Root,"WebView2"));
                if (!Current(browser) || retry.Visible) return;
                stage="创建显示控件";
                await browser.EnsureCoreWebView2Async(environment);
                if (!Current(browser) || retry.Visible) return;
                var web=browser.CoreWebView2;
                web.Settings.AreHostObjectsAllowed=false;
                web.Settings.AreDevToolsEnabled=false;
                web.Settings.AreDefaultContextMenusEnabled=false;
                web.Settings.IsStatusBarEnabled=false;
                web.Settings.IsWebMessageEnabled=true;
                web.Settings.AreBrowserAcceleratorKeysEnabled=false;
                web.Settings.IsZoomControlEnabled=false;
                try { web.Settings.IsNonClientRegionSupportEnabled=true; appRegion=true; }
                catch (NotImplementedException) { appRegion=false; }
                web.NewWindowRequested+=(s,args)=>args.Handled=true;
                web.PermissionRequested+=(s,args)=>args.State=CoreWebView2PermissionState.Deny;

                // Only the embedded document can navigate or call Outlook. No files or local server.
                stage="加载内嵌页面";
                byte[] page;
                using (var stream=assembly.GetManifestResourceStream("panel.html"))
                using (var buffer=new MemoryStream()) {stream.CopyTo(buffer);page=buffer.ToArray();}
                web.AddWebResourceRequestedFilter("*",CoreWebView2WebResourceContext.All,
                    CoreWebView2WebResourceRequestSourceKinds.All);
                web.WebResourceRequested+=(s,args)=>{
                    bool allowed=args.Request.Method=="GET" && args.Request.Uri==PageUrl &&
                        args.ResourceContext==CoreWebView2WebResourceContext.Document;
                    args.Response=allowed ? environment.CreateWebResourceResponse(new MemoryStream(page,false),200,"OK",
                        "Content-Type: text/html; charset=utf-8\r\nCache-Control: no-store\r\nX-Content-Type-Options: nosniff") :
                        environment.CreateWebResourceResponse(null,403,"Forbidden","");
                };
                web.NavigationStarting+=(s,args)=>args.Cancel=args.Uri!=PageUrl;
                web.NavigationCompleted+=(s,args)=>{
                    if (!args.IsSuccess) Fail(browser,"页面加载失败 · "+args.WebErrorStatus);
                    else stage="连接加载项";
                };
                web.ProcessFailed+=(s,args)=>{
                    var kind=args.ProcessFailedKind;
                    if (kind==CoreWebView2ProcessFailedKind.BrowserProcessExited ||
                        kind==CoreWebView2ProcessFailedKind.RenderProcessExited ||
                        kind==CoreWebView2ProcessFailedKind.RenderProcessUnresponsive)
                        Fail(browser,"显示进程异常 · "+kind);
                };
                web.WebMessageReceived+=(s,args)=>{
                    if (!Current(browser) || args.Source!=PageUrl || retry.Visible) return;
                    string data=args.WebMessageAsJson;
                    BeginInvoke(new Action(()=>{if (Current(browser) && !retry.Visible) Dispatch(data);}));
                };
                web.Navigate(PageUrl);
            }
            catch (Exception ex) { Fail(browser,stage+"失败 · 0x"+ex.HResult.ToString("X8")); }
        }

        private void Post(object data)
        {
            if (!Current(view) || retry.Visible) return;
            string payload=json.Serialize(data);
            try {view.CoreWebView2.PostWebMessageAsJson(payload);}
            catch (Exception ex) {Fail(view,"界面通信失败 · 0x"+ex.HResult.ToString("X8"));}
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (WindowState==FormWindowState.Minimized) return;
            bool now=WindowState==FormWindowState.Maximized;
            if (displayed && now!=maximized) Post(new {maximized=now});
            maximized=now;
        }

        private void Publish(object sender,EventArgs e)
        {
            if (IsDisposed) return;
            string status=json.Serialize(sync.Status);
            if (status==previousStatus) return;
            previousStatus=status;
            Post(new {status=sync.Status});
        }

        private async void Dispatch(string data)
        {
            if (IsDisposed) return;
            Request r=null;
            try
            {
                r=json.Deserialize<Request>(data);
                if (r.action=="window") {CaptionAction(r.command);return;}
                if (r.action=="displayed")
                {
                    timeout.Stop();
                    displayed=true;
                    cover.Visible=false;
                    view.Focus();
                    if (!standalone) {timer.Start(); if (!sync.Status.ready) sync.Request();}
                    return;
                }
                if (r.action=="startupError") { Fail(view,"界面初始化失败"); return; }
                if (standalone && r.action!="ready" && r.action!="clone" && r.action!="discard") return;
                object value=null;
                switch (r.action)
                {
                    case "ready":
                        if (standalone) value=new {draft=mail.DraftPreview(source),appRegion=appRegion};
                        else
                        {
                            int width=36;
                            if (File.Exists(WidthPath)) int.TryParse(File.ReadAllText(WidthPath),out width);
                            value=new {status=sync.Status,width=width,appRegion=appRegion,maximized=maximized};
                        }
                        break;
                    case "sync":sync.Request();break;
                    case "width":
                        Directory.CreateDirectory(Sync.Root);
                        File.WriteAllText(WidthPath,Math.Max(26,Math.Min(62,r.width)).ToString());break;
                    case "search":
                        if (!sync.Status.ready) throw new InvalidOperationException("首次索引尚未完成");
                        if (query!=null) throw new InvalidOperationException("正在检索");
                        string path=sync.PathName;
                        using (var cancel=new CancellationTokenSource(TimeSpan.FromSeconds(90)))
                        {
                            query=cancel;
                            try {value=await Task.Run(()=>MailIndex.Search(path,r.query,cancel.Token));}
                            catch {if (cancel.IsCancellationRequested) throw new OperationCanceledException("检索已取消或超时"); throw;}
                            finally {query=null;}
                        }
                        break;
                    case "cancel": if (query!=null) query.Cancel();break;
                    case "detail":value=mail.Detail(r.mail.entryId,r.mail.storeId);break;
                    case "open":((dynamic)mail.GetItem(r.mail)).Display(false);break;
                    case "openFile":
                    case "saveFile":
                        value=Attachments.Transfer(this,mail.GetItem(r.mail),r);break;
                    case "prepareDraft":
                        source=null;
                        object target=mail.GetItem(r.mail);
                        value=mail.DraftPreview(target);
                        source=target;
                        saved=false;
                        break;
                    case "clone":
                        if (saved || source==null) throw new InvalidOperationException("请重新选择原邮件");
                        SavedDraft created=mail.Clone(source,r.keep);
                        saved=true;
                        source=null;
                        await OpenSavedDraft(created);
                        if (IsDisposed) return;
                        break;
                    case "discard":source=null; if (standalone) {Close();return;}break;
                    case "save":value=ExportOne(r.mail);break;
                    case "batch":value=await ExportMany(r.mails);break;
                    case "stop":stop=true;break;
                    default:throw new ArgumentException("未知操作");
                }
                Post(new {id=r.id,value=value});
            }
            catch (Exception error)
            {
                if (r!=null && r.action=="ready") {Fail(view,standalone?"无法读取邮件，请检查原件和权限。":"无法读取本地设置。");return;}
                if (!IsDisposed && r!=null) Post(new {id=r.id,error=error.Message});
            }
        }

        private async Task OpenSavedDraft(SavedDraft created)
        {
            // Let Outlook leave the WebView callback and commit. Retry a pending lookup, never Save or Display.
            foreach (int delay in new[]{200,600})
            {
                await Task.Delay(delay);
                if (IsDisposed) return;
                try { if (mail.TryOpenDraft(created)) return; }
                catch { break; }
            }
            MessageBox.Show(this,"草稿已保存，Outlook 暂时无法打开。请在草稿箱查看，无需重复克隆。",Text);
        }

        internal static string Filename(string subject,bool preserveExtension=false)
        {
            string name=(subject??"").Trim();
            foreach (char c in Path.GetInvalidFileNameChars()) name=name.Replace(c,'_');
            if (name.Length>96)
            {
                string ext=preserveExtension?Path.GetExtension(name):"";
                if (ext.Length>24) ext="";
                int cut=96-ext.Length;
                if (char.IsHighSurrogate(name[cut-1])) cut--;
                name=name.Substring(0,cut)+ext;
            }
            name=name.TrimEnd('.',' ');
            if (name.Length==0) name="无主题";
            if (System.Text.RegularExpressions.Regex.IsMatch(name,@"^(CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9])(\.|$)",
                System.Text.RegularExpressions.RegexOptions.IgnoreCase)) name="_"+name;
            return name;
        }

        private object ExportOne(MailRef item)
        {
            using (var dialog=new SaveFileDialog {DefaultExt="msg",Filter="Outlook 邮件 (*.msg)|*.msg",
                FileName=Filename(item.subject)+".msg",OverwritePrompt=true,RestoreDirectory=true})
            {
                if (dialog.ShowDialog(this)!=DialogResult.OK) return null;
                mail.ExportMsg(item.entryId,item.storeId,dialog.FileName);
                return new {saved=true,path=dialog.FileName};
            }
        }

        private async Task<object> ExportMany(MailRef[] items)
        {
            if (exporting) throw new InvalidOperationException("正在导出");
            string directory="";
            var done=new List<int>();
            var errors=new List<string>();
            exporting=true;stop=false;
            try
            {
                using (var dialog=new FolderBrowserDialog { Description="选择 MSG 保存位置" })
                {
                    if (dialog.ShowDialog(this)!=DialogResult.OK) stop=true;
                    else directory=dialog.SelectedPath;
                }
                for (int i=0;!stop && i<items.Length;i++)
                {
                    var item=items[i];
                    try
                    {
                        string stem=Filename(item.subject),file=Path.Combine(directory,stem+".msg");
                        for (int n=2;File.Exists(file)||Directory.Exists(file);n++)
                            file=Path.Combine(directory,stem+" ("+n+").msg");
                        mail.ExportMsg(item.entryId,item.storeId,file,false);
                        done.Add(i);
                    }
                    catch (Exception ex) {errors.Add(item.subject+" · "+ex.Message);}
                    Post(new {progress=(i+1)+" / "+items.Length});
                    await Task.Delay(20);
                }
                return new {done=done,errors=errors,stopped=stop,directory=directory};
            }
            finally {exporting=false;}
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                stop=true;source=null;
                if (query!=null) query.Cancel();
                timer.Dispose();
                timeout.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
