using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Diagnostics;
using System.Globalization;

namespace ZColin.MailPanel
{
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

        internal IEnumerable<Folder> Folders(Action<string> warning=null)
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
                try
                {
                    dynamic store=stores[n];
                    storeId=(string)store.StoreID;
                    name=(string)store.DisplayName;
                    root=store.GetRootFolder();
                    dynamic searches=store.GetSearchFolders();
                    for (int j=1; j<=(int)searches.Count; j++) excluded.Add((string)searches[j].EntryID);
                }
                catch (Exception error)
                {
                    if (SessionFailed(error)) throw;
                    if (warning!=null) warning(name+" · "+error.Message);
                }
                if (root==null) continue;
                foreach (Folder f in Walk(root,storeId,name,excluded,warning)) yield return f;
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
                    if ((int)folder.DefaultItemType==0)
                        current=new Folder {Id=id, Store=store, Path=(string)folder.FolderPath, Name=name};
                    children=folder.Folders;
                    count=(int)children.Count;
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

        internal void BeginIndex(Folder folder, DateTime? since)
        {
            EnsureTrust();
            dynamic source = ((dynamic)application).Session.GetFolderFromID(folder.Id,folder.Store);
            string filter = since.HasValue ? "@SQL=\"DAV:getlastmodified\" >= '" +
                since.Value.ToUniversalTime().ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture) + "'" : "";
            indexTable = source.GetTable(filter, 0);
            ((dynamic)indexTable).Sort("LastModificationTime", false);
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

        internal List<IndexRow> Page(out bool done,Action<string> denied=null)
        {
            dynamic table = indexTable;
            var rows = new List<IndexRow>();
            var clock = Stopwatch.StartNew();
            int visited = 0;
            while (!(bool)table.EndOfTable && visited < 128 && clock.ElapsedMilliseconds < 30)
            {
                dynamic row = table.GetNextRow();
                visited++;
                try
                {
                    string messageClass=(string)row["MessageClass"];
                    if (messageClass==null || !messageClass.StartsWith("IPM.Note",StringComparison.OrdinalIgnoreCase)) continue;
                    DateTime modified=(DateTime)row["LastModificationTime"];
                    rows.Add(new IndexRow {
                        Id=(string)row["EntryID"], Modified=modified.ToUniversalTime().Ticks,
                        Subject=Text(() => row["Subject"]),
                        Created=Timestamp(() => row["CreationTime"])
                    });
                }
                catch (Exception error)
                {
                    if (SessionFailed(error) || denied==null) throw;
                    denied(error.Message);
                }
                finally { ReleaseCursorObject((object)row); }
            }
            done = (bool)table.EndOfTable;
            if (done) EndIndex();
            return rows;
        }

        internal void ReadChanged(string storeId, List<IndexRow> rows, int offset, out int processed)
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
                try
                {
                    source = session.GetItemFromID(row.Id, storeId);
                    row.Mail = IndexMessage(source, row);
                    budget -= ((string)row.Mail["body"]).Length;
                }
                catch (Exception ex)
                {
                    if (SessionFailed(ex)) throw;
                    row.Error = "邮件内容不可用";
                    row.Mail = IndexMessage(null, row);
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
