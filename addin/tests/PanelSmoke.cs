using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using ZColin.MailPanel;

internal static partial class MailPanelTests
{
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
            Script(view,"document.querySelectorAll('.row')[2].dispatchEvent(new MouseEvent('contextmenu',{bubbles:true}));"+
                "document.querySelector('[data-action=prepareDraft]').click()");
            Until(()=>Script(view,"document.querySelector('#draft').open")=="true","row draft");
            Check(Script(view,"document.querySelector('.summary strong').textContent===document.querySelectorAll('.topic')[2].textContent")=="true",
                "context menu draft targets clicked result");
            app.Next=new FakeDraft {Recipients=People()};
            Script(view,"document.querySelector('.people input[name=cc]').click();document.querySelector('#create').click()");
            Until(()=>app.Next.Displayed,"draft displayed");
            Check(app.Next.Saved && !app.Next.Sent && app.Next.Recipients.Count==1 &&
                ((FakeRecipient)app.Next.Recipients[1]).Type==2,"result clone keeps only CC");
            Until(()=>Script(view,"!document.querySelector('#draft').open")=="true","draft closed");
            Script(view,"document.querySelector('#clone').click()");
            Until(()=>Script(view,"document.querySelector('#draft').open")=="true","preview draft");
            Script(view,"document.querySelector('#discard').click()");
            using (var draft=new PanelWindow(mail,sync,new FakeMail {Recipients=People()}))
            {
                var dialog=ShowPanel(draft,"standalone");
                Check(Script(dialog,"document.body.classList.contains('standalone') && document.querySelector('#draft').open")=="true","standalone draft");
                CheckFrame(dialog,"standalone");
                Script(dialog,"document.querySelector('#discard').click()");
                Until(()=>draft.IsDisposed,"standalone cancel");
            }
        }
    }
}
