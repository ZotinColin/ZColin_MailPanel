using System;
using System.Collections.Generic;
using System.IO;

namespace ZColin.MailPanel
{
    internal sealed class MailRef
    {
        public string storeId { get; set; }
        public string entryId { get; set; }
        public string subject { get; set; }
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
            int[] counts=RecipientCounts((object)item.Recipients);
            return new { subject=(string)item.Subject, counts=new {to=counts[1],cc=counts[2],bcc=counts[3]},
                count=(int)item.Attachments.Count };
        }

        private static int[] RecipientCounts(object collection)
        {
            dynamic recipients=collection;
            var counts=new int[4];
            int total=(int)recipients.Count;
            for (int i=1;i<=total;i++)
            {
                int type=(int)recipients[i].Type;
                if (type>=1 && type<=3) counts[type]++;
            }
            return counts;
        }

        // Outlook owns the MIME/RTF/OLE conversion. Never recreate an item from the index
        // or call MailItem.Copy(), which would write back to the source folder.
        internal object Clone(object source, string[] keep)
        {
            CheckDraftSource(source);
            dynamic original=source;
            var fields=new HashSet<string>(keep??new string[0]);
            string path=Path.Combine(Path.GetTempPath(),"MailPanel-"+Guid.NewGuid().ToString("N")+".oft");
            dynamic draft=null;
            bool saved=false;
            try
            {
                original.SaveAs(path,2); // olTemplate
                dynamic app=application;
                draft=app.CreateItemFromTemplate(path,app.Session.GetDefaultFolder(16)); // olFolderDrafts
                if ((int)draft.Class!=43 || (bool)draft.Sent || (int)draft.Attachments.Count!=(int)original.Attachments.Count)
                    throw new InvalidOperationException("Outlook 未能完整复制邮件或附件");
                draft.Subject=(string)original.Subject;
                draft.SentOnBehalfOfName="";
                draft.ReadReceiptRequested=false;
                draft.OriginatorDeliveryReportRequested=false;
                dynamic reply=draft.ReplyRecipients;
                for (int i=(int)reply.Count;i>0;i--) reply.Remove(i);
                dynamic recipients=draft.Recipients;
                string[] names={"","to","cc","bcc"};
                for (int i=(int)recipients.Count;i>0;i--)
                {
                    int type=(int)recipients[i].Type;
                    if (type<1 || type>3 || !fields.Contains(names[type])) recipients.Remove(i);
                }
                int[] expected=RecipientCounts((object)original.Recipients);
                int[] actual=RecipientCounts((object)recipients);
                for (int i=1;i<=3;i++)
                    if (actual[i]!=(fields.Contains(names[i])?expected[i]:0))
                        throw new InvalidOperationException("Outlook 未能完整复制所选地址，请取消勾选后重试");
                draft.Save();
                saved=true;
                return draft;
            }
            finally
            {
                if (!saved && draft!=null) {try {draft.Close(1);} catch {} } // olDiscard, new item only
                RemoveTemporaryFile(path);
            }
        }
    }
}
