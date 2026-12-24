using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using ZColin.MailPanel;

internal static partial class MailPanelTests
{
    [DllImport("user32.dll")]
    private static extern int GetWindowRgn(IntPtr window,IntPtr region);

    private static bool RoundedWindow(Control control)
    {
        using (var graphics=control.CreateGraphics())
        // An infinite Region maps to a null HRGN on .NET Framework.
        using (var buffer=new Region(new Rectangle(0,0,1,1)))
        {
            var native=buffer.GetHrgn(graphics);
            try
            {
                if (GetWindowRgn(control.Handle,native)==0) return false;
                int x=control.Width-1,y=control.Height-1;
                using (var clip=Region.FromHrgn(native))
                    return !clip.IsVisible(0,0) && !clip.IsVisible(x,0) && !clip.IsVisible(x,y) &&
                        !clip.IsVisible(0,y) && clip.IsVisible(x/2,1) && clip.IsVisible(x-1,y/2);
            }
            finally { buffer.ReleaseHrgn(native); }
        }
    }

    // Pump the same STA that owns the real Windows control, with synthetic messages only.
    private static void Until(Func<bool> ready,string step)
    {
        var time=Stopwatch.StartNew();
        do
        {
            Application.DoEvents();
            if (ready()) return;
            Thread.Sleep(15);
        } while (time.ElapsedMilliseconds<24000);
        throw new TimeoutException(step);
    }

    private static string Script(WebView2 view,string javascript)
    {
        var script=view.CoreWebView2.ExecuteScriptAsync(javascript);
        Until(()=>script.IsCompleted,"WebView2 script");
        return script.GetAwaiter().GetResult();
    }

    private static WebView2 ShowPanel(PanelWindow panel,string kind)
    {
        panel.Show();
        var cover=panel.Controls.OfType<Panel>().Single();
        Until(()=>{
            if (cover.Controls.OfType<Button>().Any(b=>b.Visible))
                throw new Exception(cover.Controls.OfType<Label>().Single().Text);
            return !cover.Visible;
        },kind+" handshake");
        var view=panel.Controls.OfType<WebView2>().Single();
        Check(view.Visible && view.CoreWebView2.Source==PanelWindow.PageUrl,"local UI document");
        Check(panel.FormBorderStyle==FormBorderStyle.None,"custom frame");
        Check(RoundedWindow(panel),kind+" native window corner clipping");
        Check(RoundedWindow(view),kind+" WebView corner clipping");
        Console.WriteLine("WebView2 "+view.CoreWebView2.Environment.BrowserVersionString+" "+kind+" connected");
        return view;
    }

    private static void CheckFrame(WebView2 view,string kind)
    {
        // Test actual painted pixels without storing a screenshot or sending it anywhere.
        using (var stream=new MemoryStream())
        {
            var task=view.CoreWebView2.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png,stream);
            Until(()=>task.IsCompleted,kind+" capture");
            task.GetAwaiter().GetResult();
            stream.Position=0;
            using (var image=new Bitmap(stream))
            {
                int navy=0,paper=0;
                for (int y=0;y<image.Height;y+=6)
                    for (int x=0;x<image.Width;x+=6)
                    {
                        Color c=image.GetPixel(x,y);
                        if (c.B>60 && c.B>c.R+35 && c.R<70) navy++;
                        if (c.R>235 && c.G>235 && c.B>235) paper++;
                    }
                Console.WriteLine(kind+" "+image.Width+"x"+image.Height+" caption="+navy+" surface="+paper);
                Check(navy>50 && paper>300,kind+" painted content");
            }
        }
    }

    private static void WindowsPanels(string temp)
    {
        var app=new FakeApplication();
        app.Session.Factory=id=>new FakeMail {Subject="Sample "+id,Recipients=People()};
        var mail=new OutlookMail(app);
        using (var sync=new Sync(mail,Path.Combine(temp,"browser-test")))
        using (var search=new PanelWindow(mail,sync,null))
        {
            WebView2 view=ShowPanel(search,"search");
            Until(()=>Script(view,"document.querySelectorAll('.row').length>2 && !document.querySelector('#details').hidden")=="true","search results");
            CheckFrame(view,"search");
            search.Width-=60;
            Check(RoundedWindow(search) && RoundedWindow(view),"resize clips both windows");
            search.WindowState=FormWindowState.Maximized;
            Until(()=>search.Region==null && view.Region==null && search.Padding.All==0,"maximized frame");
            search.WindowState=FormWindowState.Normal;
            Until(()=>RoundedWindow(search) && RoundedWindow(view),"restored frame");
            Script(view,"{const input=document.querySelector('#keyword');"+
                "for(const text of ['Sample 1','Sample 12','Sample 129']) {input.value=text;input.dispatchEvent(new Event('input',{bubbles:true}))}}");
            Until(()=>Script(view,"document.querySelectorAll('.row').length===1 && document.querySelector('.topic').textContent==='Sample 129'")=="true",
                "live search without submit");
            ((FakeStore)app.Session.Stores[1]).Root.Entries.Remove("129");
            Script(view,"document.querySelector('#health').click();document.querySelector('#refresh').click();"+
                "document.querySelector('#index .dialogTitle button').click()");
            Until(()=>Script(view,"document.querySelectorAll('.row').length===0 && document.querySelector('#total').textContent==='0 封'")=="true",
                "removed item cleared from open search");
            Check(sync.Status.removed==1 && sync.Status.indexed==128 && sync.Status.same==128,"deletion-only update");
            Script(view,"document.querySelector('#keyword').value='';document.querySelector('#keyword').dispatchEvent(new Event('input',{bubbles:true}))");
            Until(()=>Script(view,"document.querySelectorAll('.row').length>2")=="true","clear keyword");
            Console.WriteLine("Verified native corners, live search and automatic removal of deleted results");
            Script(view,"document.querySelectorAll('.row')[2].dispatchEvent(new MouseEvent('contextmenu',{bubbles:true}));"+
                "document.querySelector('[data-action=prepareDraft]').click()");
            Until(()=>Script(view,"document.querySelector('#draft').open")=="true","row draft");
            Check(Script(view,"document.querySelector('.summary strong').textContent===document.querySelectorAll('.topic')[2].textContent")=="true",
                "context menu draft targets clicked result");
            app.Next=new FakeDraft {Recipients=People()};
            app.Session.DelayDraft=true;
            Script(view,"document.querySelector('.people input[name=cc]').click();document.querySelector('#create').click()");
            Until(()=>app.Next.Displayed,"draft displayed");
            Check(app.Next.Saved && !app.Next.Sent && app.Next.Recipients.Count==1 &&
                ((FakeRecipient)app.Next.Recipients[1]).Type==2,"result clone keeps only CC");
            Check(!app.Session.DelayDraft && app.Created==1 && app.Next.Closed && app.Next.Saves==1 && app.Next.BodyFormat==2 &&
                app.Next.HTMLBody==new FakeMail().Html && app.Session.LastEntry=="new-draft" &&
                app.Session.LastStore=="draft-store","search clone reopens saved HTML draft");
            Until(()=>Script(view,"!document.querySelector('#draft').open")=="true","draft closed");
            Script(view,"document.querySelector('#clone').click()");
            Until(()=>Script(view,"document.querySelector('#draft').open")=="true","preview draft");
            Check(Script(view,"document.querySelector('.summary strong').textContent===document.querySelectorAll('.topic')[2].textContent")=="true",
                "immediate reopen targets current preview");
            Script(view,"document.querySelector('#discard').click()");
            using (var draft=new PanelWindow(mail,sync,new FakeMail {Recipients=People()}))
            {
                var dialog=ShowPanel(draft,"standalone");
                Check(Script(dialog,"document.body.classList.contains('standalone') && document.querySelector('#draft').open")=="true","standalone draft");
                CheckFrame(dialog,"standalone");
                Script(dialog,"document.querySelector('#discard').click()");
                Until(()=>draft.IsDisposed,"standalone cancel");
            }
            var rich=new FakeMail {BodyFormat=3,Attachments=new FakeCollection(),
                RTFBody=System.Text.Encoding.ASCII.GetBytes(@"{\rtf1\ansi\b Hello}")};
            app.Next=new FakeDraft();
            using (var draft=new PanelWindow(mail,sync,rich))
            {
                var dialog=ShowPanel(draft,"standalone RTF");
                Script(dialog,"document.querySelector('#create').click()");
                Until(()=>app.Next.Displayed && draft.IsDisposed,"standalone draft opened");
                Check(app.Next.Saves==1 && app.Next.Closed && app.Next.BodyFormat==3 &&
                    app.Next.RTFBody.SequenceEqual(rich.RTFBody),"standalone reopens RTF draft");
            }
            Console.WriteLine("Verified HTML and RTF draft creation, close and reopen in both WebView2 panels");
        }
    }
}
