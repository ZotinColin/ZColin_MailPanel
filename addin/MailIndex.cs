using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Web.Script.Serialization;

namespace ZColin.MailPanel
{
    internal sealed class Folder
    {
        internal string Store, Id, Path, Name;
        internal DateTime? Since;
        internal long Generation;
    }

    internal sealed class IndexRow
    {
        internal string Id, Error, Subject, Created;
        internal long Modified;
        internal bool Exists;
        internal Dictionary<string,object> Mail;
    }

    internal sealed class Query
    {
        public string keyword { get; set; }
        public string sender { get; set; }
        public string subject { get; set; }
        public string recipients { get; set; }
        public string cc { get; set; }
        public string body { get; set; }
        public string folder { get; set; }
        public string store { get; set; }
        public string hasAttachments { get; set; }
        public string importance { get; set; }
        public string dateFrom { get; set; }
        public string dateTo { get; set; }
        public bool oldest { get; set; }
        public int limit { get; set; }
    }

    internal sealed class Results
    {
        public List<Dictionary<string,object>> items = new List<Dictionary<string,object>>();
        public bool truncated;
    }

    internal static class MailIndex
    {
        private const string Active = " FROM mails m JOIN folders f ON f.store=m.store AND f.id=m.folder WHERE f.active=1";
        private static readonly string[] Fields = { "subject", "sender", "recipients", "cc", "body" };

        internal static void Initialize(Sqlite db)
        {
            db.Exec("PRAGMA journal_mode=WAL");
            db.Transaction(delegate {
                db.Exec("CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY,value TEXT)");
                db.Exec(@"CREATE TABLE IF NOT EXISTS folders(store TEXT,id TEXT,path TEXT,name TEXT,normalized TEXT,
                    active INTEGER,watermark INTEGER DEFAULT 0,full_at INTEGER DEFAULT 0,PRIMARY KEY(store,id))");
                db.Exec(@"CREATE TABLE IF NOT EXISTS mails(id INTEGER PRIMARY KEY,store TEXT,entry TEXT,folder TEXT,
                    modified INTEGER,seen INTEGER,stamp INTEGER,attachments INTEGER,importance TEXT,summary TEXT,
                    subject TEXT,sender TEXT,recipients TEXT,cc TEXT,body TEXT,UNIQUE(store,entry))");
                db.Exec("CREATE INDEX IF NOT EXISTS by_folder ON mails(store,folder)");
                db.Exec("CREATE INDEX IF NOT EXISTS by_time ON mails(stamp DESC,id DESC)");
                db.Exec(@"CREATE VIRTUAL TABLE IF NOT EXISTS lookup USING fts5(subject,sender,recipients,cc,body,
                    content='mails',content_rowid='id',tokenize='trigram')");
                db.Exec(@"CREATE TRIGGER IF NOT EXISTS insert_mail AFTER INSERT ON mails BEGIN
                    INSERT INTO lookup(rowid,subject,sender,recipients,cc,body)
                    VALUES(new.id,new.subject,new.sender,new.recipients,new.cc,new.body); END");
                db.Exec(@"CREATE TRIGGER IF NOT EXISTS delete_mail AFTER DELETE ON mails BEGIN
                    INSERT INTO lookup(lookup,rowid,subject,sender,recipients,cc,body)
                    VALUES('delete',old.id,old.subject,old.sender,old.recipients,old.cc,old.body); END");
            });
        }

        internal static void Activate(Sqlite db, IEnumerable<Folder> folders)
        {
            db.Transaction(delegate {
                db.Exec("UPDATE folders SET active=0");
                foreach (Folder f in folders)
                {
                    db.Exec(@"INSERT INTO folders(store,id,path,name,normalized,active) VALUES(?,?,?,?,?,1)
                        ON CONFLICT(store,id) DO UPDATE SET active=1,path=excluded.path,name=excluded.name,normalized=excluded.normalized",
                        f.Store,f.Id,f.Path,f.Name,(f.Path+" "+f.Name).ToLowerInvariant());
                    var record=db.Rows("SELECT watermark,full_at FROM folders WHERE store=? AND id=?",f.Store,f.Id).Single();
                    f.Since = null;
                    long ticks=long.Parse(record[0]);
                    if (ticks>0 && long.Parse(record[1])>DateTime.UtcNow.AddDays(-1).Ticks)
                        f.Since=new DateTime(ticks,DateTimeKind.Utc).AddMinutes(-1);
                }
            });
        }

        internal static int Count(Sqlite db) { return int.Parse(db.Rows("SELECT count(*)"+Active).Single()[0]); }

        // A full pass marks known IDs, but a failed/interrupted pass never prunes.
        internal static List<IndexRow> Changed(Sqlite db, Folder folder, List<IndexRow> rows)
        {
            if (rows.Count==0) return rows;
            var ids=rows.Select(r=>(object)r.Id).ToList();
            string marks=string.Join(",",ids.Select(id=>"?"));
            var existing=db.Rows("SELECT entry,modified,folder FROM mails WHERE store=? AND entry IN ("+marks+")",
                new object[]{folder.Store}.Concat(ids).ToArray()).ToDictionary(x=>x[0]);
            var changes=new List<IndexRow>();
            foreach (var row in rows)
            {
                string[] record;
                row.Exists=existing.TryGetValue(row.Id,out record);
                if (!row.Exists || record[2]!=folder.Id || long.Parse(record[1])!=row.Modified) changes.Add(row);
            }
            if (!folder.Since.HasValue && existing.Count>0)
                db.Exec("UPDATE mails SET seen=? WHERE store=? AND folder=? AND entry IN ("+marks+")",
                    new object[]{folder.Generation,folder.Store,folder.Id}.Concat(ids).ToArray());
            return changes;
        }

        internal static void Write(Sqlite db, Folder f, List<IndexRow> rows)
        {
            var json = new JavaScriptSerializer();
            db.Transaction(delegate {
                foreach (var row in rows)
                {
                    var m=row.Mail;
                    if (row.Exists) db.Exec("DELETE FROM mails WHERE store=? AND entry=?",f.Store,row.Id);
                    if (m==null) continue;
                    var body=(string)m["body"];
                    // Bind to the .NET Framework overload even when compiled with Mono.
                    var preview=body.Substring(0,Math.Min(body.Length,180)).TrimEnd((char[])null);
                    if (preview.Length!=0 && char.IsHighSurrogate(preview[preview.Length-1])) preview=preview.Substring(0,preview.Length-1);
                    DateTime stamp=DateTime.MinValue;
                    foreach (string name in new[]{"receivedAt","sentAt","createdAt"})
                    {
                        DateTime date;
                        if (DateTime.TryParse((string)m[name],CultureInfo.InvariantCulture,DateTimeStyles.RoundtripKind,out date)
                            && date.Year>1900 && date.Year<4500) { stamp=date.ToUniversalTime(); break; }
                    }
                    string summary=json.Serialize(new {
                        storeId=f.Store,entryId=row.Id,subject=m["subject"],senderName=m["senderName"],senderAddress=m["senderAddress"],
                        date=stamp==DateTime.MinValue?"":stamp.ToString("o"),preview=preview.Replace('\r',' ').Replace('\n',' '),
                        limited=row.Error!=null,hasImages=m["hasImages"],hasAttachments=m["hasAttachments"],importance=m["importance"]
                    });
                    db.Exec(@"INSERT INTO mails(store,entry,folder,modified,seen,stamp,attachments,importance,summary,subject,sender,recipients,cc,body)
                        VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",f.Store,row.Id,f.Id,row.Error==null?row.Modified:-1L,f.Generation,stamp.Ticks,
                        m["hasAttachments"],m["importance"],summary,((string)m["subject"]).ToLowerInvariant(),
                        (m["senderName"]+" "+m["senderAddress"]).ToLowerInvariant(),(m["to"]+" "+m["toAddresses"]).ToLowerInvariant(),
                        (m["cc"]+" "+m["ccAddresses"]).ToLowerInvariant(),body.ToLowerInvariant());
                }
            });
        }

        internal static int Finish(Sqlite db, Folder f)
        {
            int removed=0;
            db.Transaction(delegate {
                if (!f.Since.HasValue)
                    removed=db.Exec("DELETE FROM mails WHERE store=? AND folder=? AND seen<>?",f.Store,f.Id,f.Generation);
                db.Exec(@"UPDATE folders SET watermark=?, full_at=CASE WHEN ? THEN full_at ELSE ? END WHERE store=? AND id=?",
                    f.Generation,f.Since.HasValue,f.Generation,f.Store,f.Id);
            });
            return removed;
        }

        private static bool LongEnough(string value)
        {
            int count=0;
            foreach (char c in value) if (!char.IsLowSurrogate(c) && ++count==3) return true;
            return false;
        }

        internal static Results Search(string path, Query q, CancellationToken token)
        {
            var where=new List<string>();
            var parameters=new List<object>();
            var fts=new List<string>();
            string[] terms={q.subject,q.sender,q.recipients,q.cc,q.body,q.keyword};
            for (int i=0;i<terms.Length;i++)
            {
                string value=(terms[i]??"").Trim().ToLowerInvariant();
                if (value.Length==0) continue;
                bool global=i==Fields.Length;
                if (LongEnough(value))
                    fts.Add((global?"":Fields[i]+": ")+"\""+value.Replace("\"","\"\"")+"\"");
                var cols=global?Fields:new[]{Fields[i]};
                where.Add("("+string.Join(" OR ",cols.Select(c=>"instr(m."+c+",?)>0"))+")");
                foreach (var col in cols) parameters.Add(value);
            }
            if (fts.Count>0)
            {
                where.Add("m.id IN (SELECT rowid FROM lookup WHERE lookup MATCH ?)");
                parameters.Add(string.Join(" AND ",fts));
            }
            if (!string.IsNullOrWhiteSpace(q.folder)) { where.Add("instr(f.normalized,?)>0"); parameters.Add(q.folder.Trim().ToLowerInvariant()); }
            if (!string.IsNullOrEmpty(q.store)) { where.Add("m.store=?"); parameters.Add(q.store); }
            if (!string.IsNullOrEmpty(q.importance)) { where.Add("m.importance=?"); parameters.Add(q.importance); }
            if (!string.IsNullOrEmpty(q.hasAttachments)) { where.Add("m.attachments=?");parameters.Add(q.hasAttachments=="yes"); }
            foreach (var key in new[]{"from","to"})
            {
                string date=key=="from"?q.dateFrom:q.dateTo;
                if (string.IsNullOrEmpty(date)) continue;
                var local=DateTime.ParseExact(date,"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.AssumeLocal);
                where.Add(key=="from"?"m.stamp>=?":"m.stamp<?");
                parameters.Add((key=="from"?local:local.AddDays(1)).ToUniversalTime().Ticks);
            }
            int limit=q.limit>0 && q.limit<=5000?q.limit:1000;
            string sql="SELECT m.summary,f.path,f.name"+Active+
                string.Concat(where.Select(s=>" AND "+s))+(q.oldest?" ORDER BY m.stamp,m.id":" ORDER BY m.stamp DESC,m.id DESC")+" LIMIT ?";
            parameters.Add(limit+1);
            var result=new Results();
            var json=new JavaScriptSerializer();
            using (var db=new Sqlite(path))
            using (token.Register(db.Interrupt))
            {
                token.ThrowIfCancellationRequested();
                foreach (var row in db.Rows(sql,parameters.ToArray()))
                {
                    token.ThrowIfCancellationRequested();
                    if (result.items.Count==limit) {result.truncated=true;break;}
                    var item=json.Deserialize<Dictionary<string,object>>(row[0]);
                    item["folderPath"]=row[1];item["storeName"]=row[2];result.items.Add(item);
                }
            }
            return result;
        }
    }
}
