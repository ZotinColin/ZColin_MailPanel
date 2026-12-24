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
    internal sealed class PanelWindow : Form
    {
        private readonly OutlookMail mail;
        private readonly Sync sync;
        private readonly bool standalone;
        private readonly WebView2 view=new WebView2();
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

        internal PanelWindow(OutlookMail mail, Sync sync, object item)
        {
            this.mail=mail;this.sync=sync;source=item;
            standalone=item!=null;
            Text=standalone?"克隆成草稿 · MailPanel":"邮件检索 · MailPanel";
            ShowInTaskbar=false; ShowIcon=false;
            StartPosition=FormStartPosition.CenterScreen;
            AutoScaleMode=AutoScaleMode.Dpi;
            AutoScaleDimensions=new SizeF(96,96);
            BackColor=Color.White;
            ClientSize=standalone?new Size(460,382):new Size(1136,744);
            MinimumSize=standalone?new Size(380,340):new Size(640,480);
            if (standalone) MaximizeBox=false;
            var loading=new Label {Text="正在打开 MailPanel…",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleCenter};
            Controls.Add(loading);
            view.Dock=DockStyle.Fill;
            Controls.Add(view);
            view.BringToFront();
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
            if (view.CoreWebView2!=null && !standalone)
                view.CoreWebView2.ExecuteScriptAsync("document.querySelector('#keyword').select()");
        }

        protected override async void OnShown(EventArgs e)
        {
            base.OnShown(e);
            try
            {
                var assembly=Assembly.GetExecutingAssembly();
                if (!loader)
                {
                    try {CoreWebView2Environment.SetLoaderDllFolderPath(Path.GetDirectoryName(assembly.Location));}
                    catch (InvalidOperationException) {} // The SDK loader is already bound in this process.
                    loader=true;
                }
                var environment=await CoreWebView2Environment.CreateAsync(null,Path.Combine(Sync.Root,"WebView2"));
                if (IsDisposed) return;
                await view.EnsureCoreWebView2Async(environment);
                if (IsDisposed) return;
                var web=view.CoreWebView2;
                web.Settings.AreHostObjectsAllowed=false;
                web.Settings.AreDevToolsEnabled=false;
                web.Settings.AreDefaultContextMenusEnabled=false;
                web.Settings.IsStatusBarEnabled=false;
                web.Settings.IsWebMessageEnabled=true;
                web.NewWindowRequested+=(s,args)=>args.Handled=true;
                web.NavigationStarting+=(s,args)=>args.Cancel=args.Uri!="about:blank";
                web.PermissionRequested+=(s,args)=>args.State=CoreWebView2PermissionState.Deny;
                web.WebMessageReceived+=(s,args)=>{
                    if (IsDisposed || args.Source!="about:blank") return;
                    // Exit the WebView callback before any Outlook or modal dialog operation.
                    string data=args.WebMessageAsJson;
                    BeginInvoke(new Action(()=>Dispatch(data)));
                };
                using (var stream=assembly.GetManifestResourceStream("panel.html"))
                using (var reader=new StreamReader(stream)) web.NavigateToString(reader.ReadToEnd());
            }
            catch (Exception error)
            {
                if (IsDisposed) return;
                MessageBox.Show(this,"无法启动检索界面，请检查 Microsoft Edge WebView2 运行时。\n"+error.Message,
                    Text,MessageBoxButtons.OK,MessageBoxIcon.Error);
                Close();
            }
        }

        private void Post(object data)
        {
            if (!IsDisposed && view.CoreWebView2!=null) view.CoreWebView2.PostWebMessageAsJson(json.Serialize(data));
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
                if (standalone && r.action!="ready" && r.action!="clone" && r.action!="discard") return;
                object value=null;
                switch (r.action)
                {
                    case "ready":
                        if (standalone) value=new {draft=mail.DraftPreview(source)};
                        else
                        {
                            int width=36;
                            if (File.Exists(WidthPath)) int.TryParse(File.ReadAllText(WidthPath),out width);
                            value=new {status=sync.Status,width=width};
                            timer.Tick+=Publish; timer.Start();
                            if (!sync.Status.ready) sync.Request();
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
                        source=mail.GetItem(r.mail);
                        saved=false;
                        value=mail.DraftPreview(source);break;
                    case "clone":
                        if (saved || source==null) throw new InvalidOperationException("请重新选择原邮件");
                        dynamic item=mail.Clone(source,r.keep);
                        saved=true;
                        try {item.Display(false);}
                        catch {MessageBox.Show(this,"草稿已保存，请从 Outlook 草稿箱打开。",Text);}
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
                if (!IsDisposed && r!=null) Post(new {id=r.id,error=error.Message});
            }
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
            }
            base.Dispose(disposing);
        }
    }
}
