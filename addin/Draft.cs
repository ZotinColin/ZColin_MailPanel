using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace ZColin.MailPanel
{
    internal sealed class MailRef
    {
        public string storeId { get; set; }
        public string entryId { get; set; }
        public string subject { get; set; }
    }

    internal sealed class SavedDraft
    {
        internal string Entry, Store;
        internal int Format, Attachments;
    }

    internal sealed partial class OutlookMail
    {
        internal string Profile()
        {
            EnsureTrust();
            string profile=(string)((dynamic)application).Session.CurrentProfileName;
            if (string.IsNullOrEmpty(profile)) throw new InvalidOperationException("Outlook 配置尚未就绪");
            return profile;
        }

        internal object Selection(object context, string control)
        {
            EnsureTrust();
            dynamic window=context;
            if (control=="CloneInspector") return window.CurrentItem;
            // A shortcut menu supplies its own Selection, which can differ from ActiveExplorer.
            dynamic selected=control=="CloneMenu"?window:window.Selection;
            if ((int)selected.Count!=1) throw new InvalidOperationException("请先选择一封邮件");
            return selected[1];
        }

        internal void CheckDraftSource(object source)
        {
            EnsureTrust();
            dynamic item=source;
            if (item==null || (int)item.Class!=43) throw new InvalidOperationException("请选择普通邮件");
            if ((int)item.Permission!=0 || ((string)item.MessageClass).StartsWith("IPM.Note.SMIME",StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("受权限保护或加密签名的邮件无法克隆");
        }

        internal object DraftPreview(object source)
        {
            CheckDraftSource(source);
            dynamic item=source;
            object recipients=item.Recipients;
            try
            {
                int[] counts=RecipientCounts(recipients);
                return new { subject=(string)item.Subject, counts=new {to=counts[1],cc=counts[2],bcc=counts[3]},
                    count=AttachmentCount(source) };
            }
            finally { ReleaseDraftObject(recipients); }
        }

        private static int[] RecipientCounts(object collection)
        {
            dynamic recipients=collection;
            var counts=new int[4];
            int total=(int)recipients.Count;
            for (int i=1;i<=total;i++)
            {
                dynamic recipient=recipients[i];
                try
                {
                    int type=(int)recipient.Type;
                    if (type>=1 && type<=3) counts[type]++;
                }
                finally { ReleaseDraftObject((object)recipient); }
            }
            return counts;
        }

        private const int Plain=1, Html=2, RichText=3;

        // Only release references acquired for this operation. Outlook owns the source and session.
        private static void ReleaseDraftObject(object value)
        {
            if (value==null || !Marshal.IsComObject(value)) return;
            try { Marshal.ReleaseComObject(value); }
            catch (InvalidComObjectException) {}
        }

        private static object ReadOriginalBody(object source,int format)
        {
            dynamic original=source;
            switch (format)
            {
                case Html:
                    string html=Optional(()=>(string)original.HTMLBody,null);
                    if (html!=null && (html.Length>0 || PlainText(source)=="")) return html;
                    break;
                case RichText:
                    byte[] rtf=Optional(()=>(byte[])original.RTFBody,null);
                    if (rtf!=null && rtf.Length>0) return rtf;
                    break;
                case Plain:
                    string text=PlainText(source);
                    if (text!=null) return text;
                    break;
            }
            throw new InvalidOperationException("无法按原格式读取正文，已停止克隆。");
        }

        private static void CopyAddresses(object source,object target,string[] keep)
        {
            dynamic original=source, draft=target;
            var fields=new HashSet<string>(keep??new string[0]);
            string[] names={"","to","cc","bcc"};
            int[] expected=new int[4];
            dynamic replies=null, addresses=null, recipients=null;
            try
            {
                replies=draft.ReplyRecipients;
                for (int n=(int)replies.Count;n>0;n--) replies.Remove(n);
                recipients=draft.Recipients;
                for (int n=(int)recipients.Count;n>0;n--) recipients.Remove(n);
                if (fields.Count==0) return;
                addresses=original.Recipients;
                int count=(int)addresses.Count;
                for (int n=1;n<=count;n++)
                {
                    dynamic from=null, added=null, entry=null;
                    try
                    {
                        from=addresses[n];
                        int type=(int)from.Type;
                        if (type<1 || type>3 || !fields.Contains(names[type])) continue;
                        string address=Text(()=>from.Address);
                        if ((bool)from.Resolved) entry=Optional(()=>(object)from.AddressEntry,null);
                        if (entry==null && !address.Contains("@"))
                            throw new InvalidOperationException("无法确认所选地址，请取消勾选该组后重试。");
                        added=recipients.Add(address.Length>0?address:(string)from.Name);
                        if (entry!=null) added.AddressEntry=entry;
                        added.Type=type;
                        expected[type]++;
                    }
                    finally
                    {
                        ReleaseDraftObject((object)added);
                        ReleaseDraftObject((object)entry);
                        ReleaseDraftObject((object)from);
                    }
                }
                int[] actual=RecipientCounts((object)recipients);
                for (int n=1;n<=3;n++)
                    if (actual[n]!=expected[n]) throw new InvalidOperationException("Outlook 未能完整复制所选地址。");
            }
            finally
            {
                ReleaseDraftObject((object)recipients);
                ReleaseDraftObject((object)addresses);
                ReleaseDraftObject((object)replies);
            }
        }

        // Build one unsent message. Never obtain its body from the index or the sanitized HTML preview.
        internal SavedDraft Clone(object source,string[] keep)
        {
            CheckDraftSource(source);
            dynamic original=source, app=application, draft=null;
            int format=(int)original.BodyFormat;
            object body=ReadOriginalBody(source,format);
            int count=AttachmentCount(source);
            var saved=new SavedDraft {Format=format,Attachments=count};
            bool committed=false;
            try
            {
                // Native Outlook objects (e.g. OLE in RTF) cannot be round-tripped through files.
                bool native=NeedsNativeAttachments(source,format,count);
                draft=native?original.Forward():app.CreateItem(0);
                if (draft==null || (int)draft.Class!=43 || (bool)draft.Sent || ReferenceEquals(source,(object)draft))
                    throw new InvalidOperationException("Outlook 未能创建可编辑的草稿。");
                draft.Subject=(string)original.Subject;
                draft.SentOnBehalfOfName="";
                draft.ReadReceiptRequested=false;
                draft.OriginatorDeliveryReportRequested=false;
                CopyAddresses(source,(object)draft,keep);
                if ((int)draft.BodyFormat!=format) draft.BodyFormat=format;
                if (!native && count>0) CopyFiles(source,(object)draft,count);
                // Set exactly one representation last. Writing Body after HTMLBody strips formatting.
                if (format==Html) draft.HTMLBody=(string)body;
                else if (format==RichText) draft.RTFBody=(byte[])body;
                else draft.Body=(string)body;
                CheckDraftContent((object)draft,saved);
                draft.Save();
                if (!(bool)draft.Saved) throw new InvalidOperationException("Outlook 未能保存草稿。");
                committed=true;
                // Once Save succeeds, an unavailable identifier must never cause a second draft.
                object parent=null;
                try
                {
                    saved.Entry=(string)draft.EntryID;
                    parent=draft.Parent;
                    saved.Store=(string)((dynamic)parent).StoreID;
                }
                catch (Exception) { saved.Entry=null; }
                finally {ReleaseDraftObject(parent);}
                return saved;
            }
            finally
            {
                if (draft!=null && !ReferenceEquals(source,(object)draft))
                {
                    try {draft.Close(committed?0:1);} catch {} // olSave / olDiscard
                    ReleaseDraftObject((object)draft);
                }
            }
        }

        private static void CheckDraftContent(object target,SavedDraft saved)
        {
            dynamic draft=target;
            if ((int)draft.BodyFormat!=saved.Format)
                throw new InvalidOperationException("Outlook 更改了邮件正文格式。");
            if (AttachmentCount(target)!=saved.Attachments)
                throw new InvalidOperationException("Outlook 未能完整复制附件。");
        }

        // Resolve a new reference from the saved store, after the writer and its children are closed.
        internal bool TryOpenDraft(SavedDraft saved)
        {
            object item;
            try { item=GetItem(new MailRef {entryId=saved.Entry,storeId=saved.Store}); }
            catch (COMException) { return false; } // Store not ready. Only the lookup can be retried.
            if (item==null) return false;
            dynamic draft=item;
            try
            {
                if ((int)draft.Class!=43 || (bool)draft.Sent)
                    throw new InvalidOperationException("当前项目不是可编辑草稿。");
                CheckDraftContent(item,saved);
                draft.Display(false);
                return true;
            }
            finally {ReleaseDraftObject(item);}
        }
    }
}
