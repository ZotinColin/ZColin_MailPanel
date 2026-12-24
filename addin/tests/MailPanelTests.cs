using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Web.Script.Serialization;
using System.Xml.Linq;
using Microsoft.Win32;
using ZColin.MailPanel;

internal static partial class MailPanelTests
{
    private static int checks;
    private static void Check(bool ok,string message)
    {
        if (!ok) throw new Exception(message);
        checks++;
    }
    private static void Fails(Action action,string what)
    {
        try {action();}
        catch {checks++; return;}
        throw new Exception("Expected failure: "+what);
    }

    [STAThread]
    public static void Main(string[] args)
    {
        string temp=Path.Combine(Path.GetTempPath(),"mailpanel-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        try
        {
            string dll=Path.GetFullPath(args[0]);
            Check(AssemblyName.GetAssemblyName(dll).Version.ToString()==BuildInfo.Addin+".0","assembly version");
            if (Environment.OSVersion.Platform==PlatformID.Win32NT)
            {
                Check(File.ReadAllBytes(dll).SequenceEqual(File.ReadAllBytes(typeof(Connect).Assembly.Location)),
                    "tests must run against the installer DLL");
                Console.WriteLine("Testing package DLL "+typeof(Connect).Assembly.FullName);
            }
            Ribbon();
            Reading(temp);
            Draft();
            Index(temp);
            if (Environment.GetEnvironmentVariable("MAILPANEL_STA_TEST")=="1") Pump(temp);
            Installation(temp,dll);
            if (Environment.GetEnvironmentVariable("MAILPANEL_WEBVIEW_TEST")=="1") WindowsPanels(temp);
            Console.WriteLine("PASS: "+checks+" checks · ribbon, OOM projections, drafts, MSG, SQLite FTS, installation and rollback");
        }
        finally {Directory.Delete(temp,true);}
    }

    private static void Ribbon()
    {
        var addin=new Connect();
        foreach (string id in new[]{"Explorer","Mail.Read","Mail.Compose"})
        {
            var doc=XDocument.Parse(addin.GetCustomUI("Microsoft.Outlook."+id));
            XNamespace ui="http://schemas.microsoft.com/office/2009/07/customui";
            var actions=doc.Descendants(ui+"button").ToArray();
            Check(actions.Length==(id=="Explorer"?4:1),"command count");
            foreach (var action in actions)
                Check(typeof(ICommands).GetMethod((string)action.Attribute("onAction"))!=null,"callback binding");
        }
        Check(addin.GetCustomUI("Microsoft.Outlook.Contact")=="","unrelated contexts");
        Check(typeof(Connect).GUID==new Guid(Maintenance.Clsid),"CLSID matches");
        var area=new System.Drawing.Size(800,600);
        Check(PanelFrame.BorderAt(new System.Drawing.Point(3,10),area,4)==13 &&
            PanelFrame.BorderAt(new System.Drawing.Point(789,597),area,4)==17 &&
            PanelFrame.BorderAt(new System.Drawing.Point(200,200),area,4)==1,"frame resize edges");
        foreach (var radius in new[] {10,15,20})
        using (var frame=PanelFrame.Rounded(area,radius))
            Check(!frame.IsVisible(0,0) && !frame.IsVisible(799,0) && !frame.IsVisible(799,599) &&
                !frame.IsVisible(0,599) && frame.IsVisible(radius,1) && frame.IsVisible(400,300),"rounded frame");
        Check(PanelFrame.Rounded(area,0)==null,"maximized window fills work area");
        var lifecycle=typeof(Connect).GetInterfaceMap(typeof(IDTExtensibility2));
        Check(lifecycle.TargetMethods.Select(m=>m.Name).SequenceEqual(new[]{
            "OnConnection","OnDisconnection","OnAddInsUpdate","OnStartupComplete","OnBeginShutdown"}),"Office lifecycle order");
        using (var reader=new StreamReader(typeof(Connect).Assembly.GetManifestResourceStream("panel.html")))
        {
            string html=reader.ReadToEnd();
            Check(!html.Contains("previewItems") && html.Contains("BY ZotinColin") && html.Contains("sandbox="),"production resources");
        }
        var command=new JavaScriptSerializer().Deserialize<Request>("{\"id\":8,\"action\":\"search\",\"query\":{\"subject\":\"书单\",\"limit\":1000}}");
        Check(command.query.subject=="书单" && command.query.limit==1000 && command.id==8,"request binding");
    }

    private static void Reading(string root)
    {
        var app=new FakeApplication();
        var mail=new OutlookMail(app);
        Folder f=mail.Folders().Single();
        Check(f.Store=="store" && f.Id=="folder","folder catalog");
        mail.BeginIndex(f,null);
        bool done=false;
        int seen=0;
        while (!done) {var rows=mail.Page(out done);Check(rows.Count<=128,"bounded table");seen+=rows.Count;}
        Check(seen==129,"page continuity");
        var m=new FakeMail { BodyUnreadable=true,HtmlUnsupported=true };
        app.Session.Factory=id=>m;
        m.PropertyAccessor.Values["http://schemas.microsoft.com/mapi/proptag/0x1000001F"]="兼容正文 😀";
        Check((string)mail.Detail("e","s")["body"]=="兼容正文 😀","Unicode MAPI recovery");
        m.PropertyAccessor.Values.Clear();
        m.PropertyAccessor.Values["http://schemas.microsoft.com/mapi/proptag/0x1000001E"]="ANSI 正文";
        Check((string)mail.Detail("e","s")["body"]=="ANSI 正文","ANSI MAPI recovery");
        m.PropertyAccessor.Values.Clear();
        m.Attachments=new FakeCollection(new UnsupportedAttachment(),new FakeAttachment{DenySave=true},new FakeAttachment());
        var limited=mail.Detail("e","s");
        Check((bool)limited["bodyUnavailable"] && ((List<object>)limited["files"]).Count==3,"restricted body must retain attachments");
        m.HtmlUnsupported=false;
        Check(!(bool)mail.Detail("e","s")["bodyUnavailable"],"HTML-only preview");
        var picture=new FakeAttachment {Size=32};
        var denied=new FakeAttachment {Size=16,DenySave=true};
        foreach (var part in new[]{picture,denied})
        {
            part.PropertyAccessor.Values["http://schemas.microsoft.com/mapi/proptag/0x3712001F"]="<photo>";
            part.PropertyAccessor.Values["http://schemas.microsoft.com/mapi/proptag/0x370E001F"]="image/png; name=photo.png";
        }
        m.Attachments=new FakeCollection(denied,picture,new FakeAttachment());
        m.Html="<p>示例<img src='cid:photo'></p>";
        var preview=mail.Detail("e","s");
        Check(((List<object>)preview["files"]).Count==3 && ((List<object>)preview["inlineImages"]).Count==1
            && ((List<string>)preview["metadataWarnings"]).Count==1,"isolate denied preview");
        Check(picture.SavedPath!=null && !File.Exists(picture.SavedPath),"preview cleanup");
        m.BodyFailure=new COMException("RPC unavailable",unchecked((int)0x800706BA));
        Fails(()=>mail.Detail("e","s"),"lost connection cannot masquerade as partial mail");
        m.BodyFailure=null;
        string destination=Path.Combine(root,"file.msg");
        mail.ExportMsg("e","s",destination);
        Check(m.SaveType==9 && File.Exists(destination) && app.Session.LastStore=="s" && app.Session.LastEntry=="e","Unicode MSG from original");
        Fails(()=>mail.ExportMsg("e","s",destination,false),"batch overwrite");
        File.WriteAllText(destination,"keep");m.SaveFailure=true;
        Fails(()=>mail.ExportMsg("e","s",destination),"partial export");
        Check(File.ReadAllText(destination)=="keep" && Directory.GetFiles(root).Length==1,"atomic export");
        m.SaveFailure=false; m.SaveNothing=true;
        Fails(()=>mail.ExportMsg("e","s",destination),"missing export");
        Check(File.ReadAllText(destination)=="keep","keep destination when Outlook saves nothing");
        Check(Attachments.CanOpen("文件.Pdf") && !Attachments.CanOpen("文件.pdf.exe") && !Attachments.CanOpen("../文件.xlsx")
            && !Attachments.CanOpen("文本\u202Egpj.exe"),"unsafe open types");
        Check(PanelWindow.Filename(new string('a',120)+".xlsx",true).EndsWith(".xlsx"),"attachment extension");
        Fails(()=>Attachments.Transfer(null,m,new Request{action="openFile",index=3,name="stale.pdf"}),"moved attachment");
        Fails(()=>Attachments.Transfer(null,m,new Request{action="openFile",index=3,name="image.png",size=300}),"changed attachment");
        app.IsTrusted=false;
        Fails(()=>mail.Detail("e","s"),"untrusted detail");
        Fails(()=>mail.ExportMsg("e","s",destination),"untrusted export");
        mail.Detach();
        Fails(()=>mail.Folders().ToArray(),"detached");
    }

    private static FakeCollection People()
    {
        return new FakeCollection(new FakeRecipient(),new FakeRecipient {Type=2},new FakeRecipient {Type=3});
    }

    private static void Draft()
    {
        var app=new FakeApplication();
        var mail=new OutlookMail(app);
        const string tag="http://schemas.microsoft.com/mapi/proptag/";
        const string html="<html><body><table style='color:red'><tr><td><b>活动</b></td></tr></table><img src='cid:photo'></body></html>";
        var photo=new FakeAttachment {Size=72};
        photo.PropertyAccessor.SetProperty(tag+"0x3712001F","photo");
        photo.PropertyAccessor.SetProperty(tag+"0x370E001F","image/png");
        photo.PropertyAccessor.SetProperty(tag+"0x7FFE000B",true);
        var pdf=new FakeAttachment {FileName="附件.pdf",Size=35};
        var original=new FakeMail {Recipients=People(),Subject="活动",Html=html,BodyUnreadable=true,
            Attachments=new FakeCollection(photo,pdf)};
        Check(Object.ReferenceEquals(mail.Selection(new FakeCollection(original),"CloneMenu"),original),"context menu target");
        Fails(()=>mail.Selection(new FakeCollection(original,new FakeMail()),"CloneMenu"),"multi item");

        var result=app.Next=new FakeDraft {Recipients=People()};
        var saved=mail.Clone(original,new[]{"cc"});
        Check(original.SaveType==0 && original.Recipients.Count==3 && original.Html==html,"source intact");
        Check(result.Saved && result.Saves==1 && result.Closed && !result.Displayed && !result.Sent &&
            result.Subject=="活动" && result.SentOnBehalfOfName=="" && !result.ReadReceiptRequested &&
            !result.OriginatorDeliveryReportRequested && result.ReplyRecipients.Count==0,"saved and closed writer");
        var cc=(FakeRecipient)result.Recipients[1];
        Check(result.Recipients.Count==1 && cc.Type==2 && cc.AddressEntry==((FakeRecipient)original.Recipients[2]).AddressEntry,
            "only original CC address entry");
        Check(result.BodyFormat==2 && result.HTMLBody==html && result.Body==null && result.RTFBody==null,
            "HTML source with layout, styles and CID, never plaintext");
        var inline=(FakeAttachment)result.Attachments[1];
        var attached=(FakeAttachment)result.Attachments[2];
        Check(inline.Size==photo.Size && (string)inline.PropertyAccessor.GetProperty(tag+"0x3712001F")=="photo" &&
            (string)inline.PropertyAccessor.GetProperty(tag+"0x370E001F")=="image/png" &&
            (bool)inline.PropertyAccessor.GetProperty(tag+"0x7FFE000B"),"inline image properties");
        Check(attached.FileName==pdf.FileName && attached.Size==pdf.Size &&
            !Directory.Exists(Path.GetDirectoryName(photo.SavedPath)) && !Directory.Exists(Path.GetDirectoryName(pdf.SavedPath)),
            "file copied and temporary files removed");
        Check(mail.TryOpenDraft(saved) && result.Displayed && app.Session.LastEntry=="new-draft" &&
            app.Session.LastStore=="draft-store" && app.Created==1,
            "reopen only the committed draft in its own store");

        app.Next=new FakeDraft {Recipients=People()};
        mail.Clone(original,new string[0]);
        Check(app.Next.Recipients.Count==0,"no implicit recipients");
        app.Next=new FakeDraft {Recipients=People()};
        mail.Clone(original,new[]{"to","bcc"});
        Check(app.Next.Recipients.Count==2 && ((FakeRecipient)app.Next.Recipients[2]).Type==3,"explicit BCC");

        var plain=new FakeMail {BodyFormat=1,HtmlUnsupported=true,Body="one\r\n  two",Attachments=new FakeCollection()};
        app.Next=new FakeDraft();
        mail.Clone(plain,null);
        Check(app.Next.BodyFormat==1 && app.Next.Body==plain.Body && app.Next.HTMLBody==null,"plain text line breaks");
        var rich=new FakeMail {BodyFormat=3,BodyUnreadable=true,HtmlUnsupported=true,Attachments=new FakeCollection(),
            RTFBody=System.Text.Encoding.ASCII.GetBytes(@"{\rtf1\ansi\b bold\b0  plain}")};
        app.Next=new FakeDraft();
        mail.Clone(rich,null);
        Check(app.Next.BodyFormat==3 && app.Next.RTFBody.SequenceEqual(rich.RTFBody) && app.Next.Body==null &&
            app.Next.HTMLBody==null,"original RTF bytes");
        rich.Attachments=new FakeCollection(new FakeAttachment {Type=6,DenySave=true});
        rich.Native=new FakeDraft {BodyFormat=3,Attachments=new FakeCollection(new FakeAttachment {Type=6}),
            Recipients=People(),Subject="FW",RTFBody=new byte[]{0}};
        mail.Clone(rich,null);
        Check(rich.Native.Saved && rich.Native.Subject==rich.Subject && rich.Native.Recipients.Count==0 &&
            rich.Native.RTFBody.SequenceEqual(rich.RTFBody) && rich.Native.Attachments.Count==1,"native RTF and OLE");
        rich.Native=new FakeDraft();
        Fails(()=>mail.Clone(rich,null),"partial attachment loss");
        Check(!rich.Native.Saved && rich.Native.Closed,"discard partial native copy");

        app.Next=new FakeDraft();
        pdf.DenySave=true;
        Fails(()=>mail.Clone(original,null),"attachment access denied");
        Check(!app.Next.Saved && app.Next.Closed && !File.Exists(photo.SavedPath),"discard partial new item");
        Fails(()=>mail.Clone(new FakeMail {HtmlUnsupported=true},null),"do not downconvert unavailable HTML");
        app.Next=new FakeDraft {FailSave=true};
        Fails(()=>mail.Clone(plain,null),"save failed");
        Check(app.Next.Closed && !app.Next.Saved && !app.Next.Displayed,"discard failed save");
        app.Next=new FakeDraft {NoId=true};
        var missing=mail.Clone(plain,null);
        Fails(()=>mail.TryOpenDraft(missing),"no ID after save");
        Check(app.Next.Saves==1 && app.Next.Saved && app.Next.Closed && !app.Next.Displayed,"do not duplicate saved draft");
        Fails(()=>mail.Clone(new FakeMail {Permission=1},null),"protected draft");
        Fails(()=>mail.Clone(new FakeMail {MessageClass="IPM.Note.SMIME.MultipartSigned"},null),"signed draft");
        Fails(()=>mail.Clone(new FakeMail {Class=26},null),"non-mail");
    }

    private static void Index(string root)
    {
        string path=Path.Combine(root,"index.sqlite");
        var app=new FakeApplication();
        var mail=new OutlookMail(app);
        var f=mail.Folders().Single();
        var date=new DateTime(2026,12,24,16,0,0,DateTimeKind.Local);
        const string body="大写 ABC_100% \"q\" 😀a";
        app.Session.Factory=id=>new FakeMail {Subject=id=="b"?"只读邮件":"周末活动 "+id,Body=body+" \t\r\n\u3000",ReceivedTime=date,
            BodyUnreadable=id=="b",HtmlUnsupported=id=="b",PropertyAccessorUnsupported=id=="b"};
        var rows=new[]{"a","b","c"}.Select(id=>new IndexRow {Id=id,Modified=23}).ToList();
        Func<Query,Results> find=q=>MailIndex.Search(path,q,CancellationToken.None);
        using (var db=new Sqlite(path))
        {
            MailIndex.Initialize(db); MailIndex.Activate(db,new[]{f});
            f.Generation=DateTime.UtcNow.Ticks;
            Check(f.Since==null && MailIndex.Changed(db,f,rows).Count==3,"first pass");
            for (int n=0;n<rows.Count;)
            {
                int used;
                mail.ReadChanged(f.Store,rows,n,out used);
                Check(used>0,"bounded work makes progress");n+=used;
            }
            Check(rows[1].Error!=null && rows[2].Error==null && FakeAddress.Lookups==0,"item isolation and SMTP fast path");
            var extra=new List<IndexRow>{new IndexRow{Id="d"}};
            app.Session.Factory=id=>new FakeMail{Recipients=new FakeCollection(
                new FakeRecipient{Type=3,Address="private@example.invalid"},
                new FakeRecipient{Type=2,PropertyAccessor=new FakeProperties(null)})};
            int processed;
            mail.ReadChanged(f.Store,extra,0,out processed);
            Check((string)extra[0].Mail["ccAddresses"]=="reader@example.invalid" &&
                (string)extra[0].Mail["toAddresses"]=="","directory fallback and BCC omission");
            MailIndex.Write(db,f,rows);
            Check((string)find(new Query{subject="周末活动 a"}).items.Single()["preview"]==body,
                "search returns an indexed preview without trailing Unicode whitespace");
            Check(MailIndex.Count(db)==3 && (bool)find(new Query{subject="只读"}).items.Single()["limited"],"header fallback searchable");
            Check(find(new Query{keyword="周末活动",sender="OWNER@example",recipients="to@example.invalid",folder="archive",body="ABC_100%",
                dateFrom="2026-12-24",dateTo="2026-12-24",hasAttachments="yes",importance="high"}).items.Count==2,"FTS and literal combined matching");
            Check(find(new Query{keyword="\"q\""}).items.Count==2 && find(new Query{body="😀a"}).items.Count==2,"quotes and short Unicode");
            Check(find(new Query{subject="活动",hasAttachments="no"}).items.Count==0,"attachment filter");
            Check(find(new Query{dateFrom="2026-12-25"}).items.Count==0,"local dates");
            Check(find(new Query{limit=2}).truncated,"bounded result");
            Check(MailIndex.Changed(db,f,rows).Single().Id=="b","retry partial rows only");
            rows[0].Modified++;
            var changed=MailIndex.Changed(db,f,rows).First();
            changed.Mail["body"]="replacement";MailIndex.Write(db,f,new List<IndexRow>{changed});
            Check(find(new Query {body="abc"}).items.Count==1 && find(new Query {body="replace"}).items.Count==1,"FTS update");
            MailIndex.Activate(db,new Folder[0]);
            Check(find(new Query()).items.Count==0,"detached stores excluded");
            MailIndex.Activate(db,new[]{f});
            f.Generation=DateTime.UtcNow.Ticks;
            MailIndex.Changed(db,f,new List<IndexRow>{rows[0]});
            Check(MailIndex.Count(db)==3,"incomplete pass cannot prune");
            Check(MailIndex.Finish(db,f)==2 && MailIndex.Count(db)==1,"full pass removes missing entries");
            MailIndex.Activate(db,new[]{f});
            Check(f.Since.HasValue,"incremental watermark");
            Fails(()=>MailIndex.Search(path,new Query(),new CancellationToken(true)),"cancel");
        }
    }

    private static void Pump(string temp)
    {
        int sta=Thread.CurrentThread.ManagedThreadId;
        var app=new FakeApplication();
        // One inaccessible store plus three different message-level access failures.
        app.Session.Stores=new FakeCollection(new object(),new FakeStore());
        app.Session.Factory=id=>{
            if (Thread.CurrentThread.ManagedThreadId!=sta) throw new Exception("wrong thread");
            if (id=="1") throw new UnauthorizedAccessException("item denied");
            return new FakeMail {BodyUnreadable=id=="2"||id=="3",HtmlUnsupported=id=="2"};
        };
        using (var sync=new Sync(new OutlookMail(app),temp))
        {
            sync.Request();
            var clock=System.Diagnostics.Stopwatch.StartNew();
            while (sync.Status.next=="" && clock.ElapsedMilliseconds<12000)
            {
                System.Windows.Forms.Application.DoEvents();
                Thread.Sleep(5);
            }
            Check(sync.Status.ready && sync.Status.issue!="" && sync.Status.failed==2,
                "partial sync expected, got "+sync.Status.issue+" / "+sync.Status.failed);
            Check(sync.Status.indexed==129,"readable store remains active and table header survives");
            var records=MailIndex.Search(sync.PathName,new Query(),CancellationToken.None).items;
            Check(records.Any(r=>(string)r["subject"]=="表格主题 1" && (bool)r["limited"]),"table-only fallback");
            Check(records.Any(r=>(string)r["entryId"]=="3" && (string)r["preview"]=="正文" && !(bool)r["limited"]),"HTML-only index");
        }
    }

    private static void Installation(string temp,string dll)
    {
        string key=@"Software\ZColin\MailPanel.Test-"+Guid.NewGuid().ToString("N");
        string source=Path.Combine(temp,"package"),root=Path.Combine(temp,"安装 目录");
        Directory.CreateDirectory(source);
        foreach (string file in Directory.GetFiles(Path.GetDirectoryName(dll))) File.Copy(file,Path.Combine(source,Path.GetFileName(file)));
        File.WriteAllText(Path.Combine(source,"Uninstall.exe"),"test");
        foreach (var arch in new[]{"x86","x64"})
        {
            Directory.CreateDirectory(Path.Combine(source,arch));
            foreach (var lib in new[]{"WebView2Loader.dll","MailPanelSQLite.dll"})
                File.WriteAllText(Path.Combine(source,arch,lib),arch);
        }
        try
        {
            using (var user=Registry.CurrentUser.CreateSubKey(key))
            using (var x86=user.CreateSubKey("view32"))
            using (var x64=user.CreateSubKey("view64"))
            {
                Action<string> apply=arch=>Maintenance.Apply(user,x86,x64,root,source,arch,()=>{});
                Func<string> location=()=>{using (var k=user.OpenSubKey(Maintenance.Programs)) return (string)k.GetValue("InstallLocation");};
                apply("x86");
                string first=location();
                using (var k=user.OpenSubKey(Maintenance.OfficeRoot)) Check((int)k.GetValue("LoadBehavior")==3,"startup registration");
                Check(File.ReadAllText(Path.Combine(first,"LICENSE.txt"))==File.ReadAllText("LICENSE"),"license installed intact");
                Check(File.ReadAllText(Path.Combine(first,"WebView2Loader.dll"))=="x86","x86 payload");
                int n=0;
                Fails(()=>Maintenance.Apply(user,x86,x64,root,source,"x64",()=>{if (++n==2) throw new IOException("simulated failure");}),"late install failure");
                Check(location()==first && Directory.Exists(first) && Directory.GetDirectories(root).Length==1,"rollback restores files/registry");
                apply("x64");
                using (var k=x64.OpenSubKey(Maintenance.ClassRoot+@"\InprocServer32"))
                    Check(((string)k.GetValue("CodeBase")).Contains("%20") && x86.OpenSubKey(Maintenance.ClassRoot)==null,"view switch, URI encoding");
                Check(!Directory.Exists(first) && File.ReadAllText(Path.Combine(location(),"MailPanelSQLite.dll"))=="x64","upgrade cleanup");
                apply("x64");
                File.WriteAllText(Path.Combine(root,"keep.sqlite"),"keep");
                apply(null);
                Check(user.OpenSubKey(Maintenance.Programs)==null && user.OpenSubKey(Maintenance.OfficeRoot)==null
                    && Directory.GetDirectories(root).Length==0 && File.Exists(Path.Combine(root,"keep.sqlite")),"uninstall preserves index");
                using (var other=user.CreateSubKey(Maintenance.ProgRoot)) other.SetValue("Owner","other");
                Fails(()=>apply("x86"),"foreign registration");
            }
        }
        finally {Registry.CurrentUser.DeleteSubKeyTree(key,false);}
    }
}
