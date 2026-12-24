using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace ZColin.MailPanel
{
    [ComVisible(true), ComImport, Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComVisible(true), Guid("8EF46D56-9B10-4DD3-8447-C9299CB74E60")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ICommands
    {
        [DispId(101)] void Search([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(102)] void CloneDraft([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("C3573E75-0E32-4840-A872-76129E2229F8")]
    [ProgId("ZColin.MailPanel"),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(ICommands))]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, ICommands
    {
        private OutlookMail mail;
        private Sync sync;
        private PanelWindow search, draft;

        private const string Start="<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><ribbon><tabs>";
        private const string SearchButton="<button id='MailPanelFind' label='邮件检索' size='large' imageMso='AdvancedFind' onAction='Search' keytip='ZS'/>";
        private const string CloneButton=" label='克隆成草稿' imageMso='Copy' onAction='CloneDraft'/>";
        public string GetCustomUI(string ribbonId)
        {
            switch (ribbonId)
            {
                case "Microsoft.Outlook.Explorer":
                    return Start+"<tab idMso='TabMail'><group id='MailPanelHome' label='MailPanel' insertAfterMso='GroupMailRespond'>"+
                        SearchButton+"<button id='CloneHome' size='large'"+CloneButton+"</group></tab></tabs>"+
                        "<contextualTabs><tabSet idMso='TabSetSearch'><tab idMso='TabSearchQuery'>"+
                        "<group id='MailPanelSearch' label='MailPanel' insertAfterMso='GroupSearchScope'>"+
                        SearchButton.Replace("MailPanelFind","MailPanelFindContext")+"</group></tab></tabSet></contextualTabs></ribbon>"+
                        "<contextMenus><contextMenu idMso='ContextMenuMailItem'><button id='CloneMenu'"+CloneButton+
                        "</contextMenu></contextMenus></customUI>";
                case "Microsoft.Outlook.Mail.Read":
                case "Microsoft.Outlook.Mail.Compose":
                    string tab=ribbonId.EndsWith(".Read",StringComparison.Ordinal)?"TabReadMessage":"TabNewMailMessage";
                    return Start+"<tab idMso='"+tab+"'><group id='MailPanelMessage' label='MailPanel'>"+
                        "<button id='CloneInspector' size='large'"+CloneButton+"</group></tab></tabs></ribbon></customUI>";
                default:return "";
            }
        }

        public void OnConnection(object app, int mode, object addin, ref Array custom)
        {
            Shutdown();
            try {mail=new OutlookMail(app);sync=new Sync(mail);}
            catch (Exception ex) {Shutdown(); ShowError(ex);}
        }
        public void OnStartupComplete(ref Array custom) {}
        public void OnAddInsUpdate(ref Array custom) {}
        public void OnBeginShutdown(ref Array custom) {Shutdown();}
        public void OnDisconnection(int mode,ref Array custom) {Shutdown();}

        public void Search(object control)
        {
            if (sync==null) return;
            try
            {
                if (search==null || search.IsDisposed) search=new PanelWindow(mail,sync,null);
                search.Present();
            }
            catch (Exception ex) { ShowError(ex); }
        }

        public void CloneDraft(object control)
        {
            if (mail==null) return;
            try
            {
                dynamic button=control;
                object source=mail.Selection((object)button.Context,(string)button.Id);
                mail.CheckDraftSource(source);
                if (draft!=null && !draft.IsDisposed) draft.Close();
                draft=new PanelWindow(mail,sync,source);
                draft.Present();
            }
            catch (Exception ex) { ShowError(ex); }
        }

        internal static void ShowError(Exception error)
        {
            MessageBox.Show(error.Message,"ZColin MailPanel",MessageBoxButtons.OK,MessageBoxIcon.Warning);
        }

        private void Shutdown()
        {
            try { if (sync!=null) sync.Dispose(); } catch {}
            try { if (search!=null) search.Dispose(); } catch {}
            try { if (draft!=null) draft.Dispose(); } catch {}
            try { if (mail!=null) {mail.Detach(); Attachments.Cleanup();} } catch {}
            search=null; draft=null; sync=null; mail=null;
        }
    }
}
