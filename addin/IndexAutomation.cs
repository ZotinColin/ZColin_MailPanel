using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;

namespace ZColin.MailPanel
{
    internal sealed class IndexScope
    {
        internal readonly HashSet<string> CompleteStores=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        internal readonly List<Folder> Deleted=new List<Folder>();
    }

    internal sealed partial class OutlookMail
    {
        // Outlook invokes automation on its STA. One short-lived table cursor, never a background OOM thread.
        private object indexTable;
        private readonly Dictionary<string, string> indexAddresses = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        private void EnsureTrust()
        {
            if (application == null) throw new InvalidOperationException("Outlook 已断开");
            if (!Convert.ToBoolean(((dynamic)application).IsTrusted, CultureInfo.InvariantCulture))
                throw new InvalidOperationException("Outlook 尚未信任 MailPanel，请检查加载项及组织策略");
        }

        private static Folder DeletedFolder(object source,string storeId)
        {
            dynamic store=source, deleted=null;
            try
            {
                try { deleted=store.GetDefaultFolder(3); } // olFolderDeletedItems, per store
                catch (COMException error)
                {
                    if (SessionFailed(error)) throw;
                    // Some providers expose the wastebasket only on the message store.
                    dynamic properties=store.PropertyAccessor;
                    string id=properties.BinaryToString(properties.GetProperty(Mapi+"0x35E30102"));
                    if (string.IsNullOrEmpty(id)) throw;
                    return new Folder { Store=storeId,Id=id };
                }
                if (deleted==null)
                {
                    string id=Text(()=>store.PropertyAccessor.BinaryToString(store.PropertyAccessor.GetProperty(Mapi+"0x35E30102")));
                    return id==""?null:new Folder {Store=storeId,Id=id};
                }
                string entry=(string)deleted.EntryID;
                if (string.IsNullOrEmpty(entry)) throw new InvalidOperationException("无法识别已删除邮件文件夹");
                return new Folder {Store=storeId,Id=entry,Path=Text(()=>deleted.FolderPath)};
            }
            finally { ReleaseCursorObject((object)deleted); }
        }

        internal IEnumerable<Folder> Folders(Action<string> warning=null,IndexScope scope=null)
        {
            EnsureTrust();
            indexAddresses.Clear();
            dynamic stores = ((dynamic)application).Session.Stores;
            int count=(int)stores.Count;
            for (int n=1; n<=count; n++)
            {
                string storeId="", name="邮箱 "+n;
                object root=null;
                var excluded=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                bool complete=true;
                Action<string> report=message=>{complete=false;if (warning!=null) warning(message);};
                try
                {
                    dynamic store=stores[n];
                    storeId=(string)store.StoreID;
                    name=(string)store.DisplayName;
                    var deleted=DeletedFolder((object)store,storeId);
                    if (deleted!=null)
                    {
                        excluded.Add(deleted.Id);
                        if (scope!=null) scope.Deleted.Add(deleted);
                    }
                    root=store.GetRootFolder();
                    dynamic searches=store.GetSearchFolders();
                    for (int j=1; j<=(int)searches.Count; j++) excluded.Add((string)searches[j].EntryID);
                }
                catch (Exception error)
                {
                    if (SessionFailed(error)) throw;
                    report(name+" · "+error.Message);
                }
                if (root==null) continue;
                foreach (Folder f in Walk(root,storeId,name,excluded,report)) yield return f;
                if (complete && scope!=null) scope.CompleteStores.Add(storeId);
            }
        }

        private IEnumerable<Folder> Walk(object source,string store,string name,HashSet<string> excluded,Action<string> warning)
        {
            dynamic folder=source, children=null;
            Folder current=null;
            int count=0;
            try
            {
                string id=(string)folder.EntryID;
                if (!excluded.Contains(id))
                {
                    children=folder.Folders;
                    // Search folders return no Folders collection, even when GetSearchFolders is unavailable.
                    if (children!=null && (int)folder.DefaultItemType==0)
                        current=new Folder {Id=id, Store=store, Path=(string)folder.FolderPath, Name=name};
                    if (children!=null) count=(int)children.Count;
                }
            }
            catch (Exception error)
            {
                if (SessionFailed(error)) throw;
                if (warning!=null) warning(name+" · "+error.Message);
            }
            if (current!=null) yield return current;
            for (int n=1; n<=count; n++)
            {
                object child;
                try {child=children[n];}
                catch (Exception error)
                {
                    if (SessionFailed(error)) throw;
                    if (warning!=null) warning(name+" · "+error.Message);
                    continue;
                }
                foreach (Folder f in Walk(child,store,name,excluded,warning)) yield return f;
            }
        }

        internal void BeginIndex(Folder folder)
        {
            EnsureTrust();
            dynamic source = ((dynamic)application).Session.GetFolderFromID(folder.Id,folder.Store);
            // A moved or deleted item leaves no modification timestamp behind.
            try { indexTable=source.GetTable("",0); }
            finally { ReleaseCursorObject((object)source); }
        }

        private static void ReleaseCursorObject(object value)
        {
            if (value!=null && System.Runtime.InteropServices.Marshal.IsComObject(value))
                System.Runtime.InteropServices.Marshal.ReleaseComObject(value);
        }

        internal void EndIndex()
        {
            object table=indexTable;
            indexTable=null;
            ReleaseCursorObject(table);
        }

        // Outlook returns these default columns for a mail folder. GetArray avoids per-item COM calls.
        internal List<IndexRow> Page(out bool done)
        {
            dynamic table=indexTable;
            var rows=new List<IndexRow>();
            if (!(bool)table.EndOfTable)
            {
                Array data=(Array)table.GetArray(512);
                if (data!=null && data.Length==0 && (bool)table.EndOfTable)
                {
                    done=true;
                    EndIndex();
                    return rows;
                }
                if (data==null || data.Rank!=2 || data.Length==0 ||
                    (data.GetLength(0)!=5 && data.GetLength(1)!=5))
                    throw new InvalidOperationException("邮件列表不完整");
                // SAFEARRAY dimensions can be reversed by the automation marshaler.
                bool columnsFirst=data.GetLength(0)==5 && (data.GetLength(1)!=5 || data.GetValue(3,0) is DateTime);
                int count=data.GetLength(columnsFirst?1:0);
                for (int i=0;i<count;i++)
                {
                    string kind=Cell(data,columnsFirst,i,4) as string;
                    if (string.IsNullOrEmpty(kind) || !kind.StartsWith("IPM.Note",StringComparison.OrdinalIgnoreCase)) continue;
                    string id=Cell(data,columnsFirst,i,0) as string;
                    if (string.IsNullOrEmpty(id)) throw new InvalidOperationException("邮件标识不可用");
                    object created=Cell(data,columnsFirst,i,2), modified=Cell(data,columnsFirst,i,3);
                    rows.Add(new IndexRow {
                        Id=id,Subject=Cell(data,columnsFirst,i,1) as string,
                        Created=created is DateTime?((DateTime)created).ToUniversalTime().ToString("o"):"",
                        Modified=modified is DateTime?((DateTime)modified).ToUniversalTime().Ticks:0
                    });
                }
            }
            done=(bool)table.EndOfTable;
            if (done) EndIndex();
            return rows;
        }

        private static object Cell(Array data,bool columnsFirst,int row,int column)
        {
            return columnsFirst?data.GetValue(column,row):data.GetValue(row,column);
        }

        private static bool StillInFolder(object source,Folder folder)
        {
            if (source==null) return false;
            object parent=Optional(()=>(object)((dynamic)source).Parent,null);
            if (parent==null) return true;
            try
            {
                string current=Text(()=>((dynamic)parent).EntryID);
                return current=="" || string.Equals(current,folder.Id,StringComparison.OrdinalIgnoreCase);
            }
            finally {ReleaseCursorObject(parent);}
        }

        internal void ReadChanged(Folder folder, List<IndexRow> rows, int offset, out int processed)
        {
            EnsureTrust();
            var clock = Stopwatch.StartNew();
            dynamic session = ((dynamic)application).Session;
            processed = 0;
            int budget = BodyLimit;
            while (offset + processed < rows.Count && processed < 32)
            {
                var row = rows[offset + processed];
                object source = null;
                row.Error = null;
                row.Mail = null;
                try
                {
                    source = session.GetItemFromID(row.Id, folder.Store);
                    if (StillInFolder(source,folder))
                    {
                        row.Mail = IndexMessage(source, row);
                        budget -= ((string)row.Mail["body"]).Length;
                    }
                }
                catch (Exception ex)
                {
                    if (SessionFailed(ex)) throw;
                    // A deletion between the table scan and item lookup must not create a header-only hit.
                    if (source!=null || (ex.HResult!=unchecked((int)0x8004010F) && ex.HResult!=unchecked((int)0x8004010A)))
                    {
                        row.Error = "邮件内容不可用";
                        row.Mail = IndexMessage(null, row);
                    }
                }
                finally { ReleaseCursorObject(source); }
                processed++;
                if (budget <= 0 || clock.ElapsedMilliseconds >= 35) break;
            }
        }

        private const int BodyLimit = 2 * 1024 * 1024;
        private static readonly Regex Markup = new Regex(
            @"<(style|script|head)\b.*?</\1>|<[^>]*>", RegexOptions.IgnoreCase | RegexOptions.Singleline,
            TimeSpan.FromMilliseconds(80));

        private Dictionary<string,object> IndexMessage(object source, IndexRow row)
        {
            dynamic mail = source;
            var record = source == null ? new Dictionary<string,object> {
                {"subject", ""}, {"senderName", ""}, {"senderAddress", ""}, {"to", ""}, {"cc", ""},
                {"receivedAt", ""}, {"sentAt", ""}, {"importance", "normal"}
            } : Header(source);
            if ((string)record["subject"] == "") record["subject"] = row.Subject ?? "";
            if (source == null && (string)record["subject"] == "") return null;
            record["createdAt"] = row.Created ?? Timestamp(() => mail.CreationTime);
            record["toAddresses"] = record["ccAddresses"] = record["body"] = "";
            record["hasAttachments"] = record["hasImages"] = false;
            if (source == null) return record;

            string body = PlainText(source);
            dynamic files = Optional(() => (object)mail.Attachments, null);
            int count = files == null ? 0 : Optional(() => (int)files.Count, 0);
            record["hasAttachments"] = count > 0;
            bool images = false;
            for (int i = 1; i <= count && !images; i++)
                images = Optional(() => ImageType(AttachmentName((object)files[i])) != "", false);

            string html = images && body != null ? "" : Text(() => mail.HTMLBody);
            record["hasImages"] = images || html.IndexOf("<img", StringComparison.OrdinalIgnoreCase) >= 0;
            if (body == null && html.Length > 0 && html.Length <= BodyLimit)
            {
                string decoded = Optional(() => System.Net.WebUtility.HtmlDecode(Markup.Replace(html, " ")).Trim(), "");
                if (decoded.Length > 0) body = decoded;
            }
            if (body == null || body.Length > BodyLimit)
            {
                row.Error = body == null ? "正文不可读" : "正文过长";
                return record;
            }
            record["body"] = body;
            RecipientAddresses(source, record);
            return record;
        }

        private void RecipientAddresses(object source, Dictionary<string,object> record)
        {
            dynamic people = Optional(() => (object)((dynamic)source).Recipients, null);
            if (people == null) return;
            var to = new List<string>();
            var cc = new List<string>();
            int count = Optional(() => (int)people.Count, 0);
            for (int i = 1; i <= count; i++)
            {
                dynamic person = Optional(() => (object)people[i], null);
                int kind = person == null ? 0 : Optional(() => (int)person.Type, 0);
                if (kind != 1 && kind != 2) continue;
                string smtp = Smtp((object)person, Text(() => person.Address), "0x39FE", () => person.AddressEntry);
                if (smtp.Length > 0) (kind == 1 ? to : cc).Add(smtp);
            }
            record["toAddresses"] = string.Join("; ", to);
            record["ccAddresses"] = string.Join("; ", cc);
        }
    }
}
