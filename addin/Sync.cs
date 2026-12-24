using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ZColin.MailPanel
{
    internal sealed class SyncStatus
    {
        public string version = BuildInfo.Version, lastSync="", issue="", folder="", next="";
        public bool ready, running, refresh;
        public int added, updated, removed, same, failed, done, total, indexed;
        public object[] stores;
    }

    // Tick advances the iterator on Outlook's STA. Only yielded SQL work runs on the pool.
    internal sealed class Sync : IDisposable
    {
        private readonly OutlookMail mail;
        private readonly Timer clock=new Timer();
        private IEnumerator<Action> scan;
        private Sqlite db;
        private Task pending;
        private bool disposed, ticking;
        private DateTime due=DateTime.UtcNow;
        internal string PathName { get; private set; }
        internal SyncStatus Status = new SyncStatus();
        internal static readonly string Root=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"ZColin","MailPanel");

        private readonly string dataRoot;
        internal Sync(OutlookMail source,string root=null)
        {
            dataRoot=root??Root;
            mail=source;
            clock.Interval=3500;
            clock.Tick+=Tick;
            clock.Start();
        }

        internal void Request()
        {
            if (!disposed && scan==null) {due=DateTime.UtcNow;clock.Interval=15;}
        }

        private void Tick(object sender, EventArgs args)
        {
            if (disposed || ticking || (pending!=null && !pending.IsCompleted)) return;
            ticking=true;
            try
            {
                if (scan==null)
                {
                    if (DateTime.UtcNow<due) return;
                    clock.Interval=15;
                    Status=new SyncStatus {running=true,ready=Status.ready,indexed=Status.indexed,
                        stores=Status.stores,lastSync=Status.lastSync};
                    scan=Run().GetEnumerator();
                }
                if (pending!=null)
                {
                    var task=pending;pending=null;
                    task.GetAwaiter().GetResult();
                }
                if (!scan.MoveNext()) {Finish();return;}
                if (!disposed && scan.Current!=null) pending=Task.Run(scan.Current);
            }
            catch (Exception error)
            {
                Status.issue="同步未完成，稍后重试。"+error.Message;
                Finish();
            }
            finally
            {
                ticking=false;
                if (disposed && scan!=null) Release();
            }
        }

        private void Finish()
        {
            Release();
            Status.folder="";
            Status.running=false;
            due=DateTime.UtcNow.AddSeconds(Status.issue=="" || Status.failed>0 ? 300 : 60);
            Status.next=due.ToString("o");
            if (!disposed) clock.Interval=1000;
        }

        private void Release()
        {
            if (scan!=null) scan.Dispose();
            scan=null;
            mail.EndIndex();

            if (pending==null)
            {
                CloseDatabase();
            }
            else pending.ContinueWith(t=>{var ignored=t.Exception;CloseDatabase();});
            pending=null;
        }

        private void CloseDatabase()
        {
            if (db!=null) db.Dispose();
            db=null;
        }

        public void Dispose()
        {
            disposed=true;
            clock.Stop();clock.Dispose();
            if (!ticking) Release();
        }

        private IEnumerable<Action> Run()
        {
            string profile=mail.Profile();
            string key;
            using (var hash=System.Security.Cryptography.SHA256.Create())
                key=BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(profile))).Replace("-","");
            string path=Path.Combine(dataRoot,"Index",key+".sqlite");
            if (PathName!=path) { Status.ready=false; PathName=path; }
            string last="";
            yield return delegate {
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                db=new Sqlite(path);
                MailIndex.Initialize(db);
                last=db.Rows("SELECT value FROM meta WHERE key='last'").Select(x=>x[0]).FirstOrDefault()??"";
            };
            Status.lastSync=last;
            var folders=new List<Folder>();
            var scope=new IndexScope();
            var slice=Stopwatch.StartNew();
            bool incomplete=false;
            int completedFolders=0;
            foreach (var f in mail.Folders(message=>{
                incomplete=true;
                Status.issue="部分邮箱或文件夹不可用 · "+message;
            },scope))
            {
                folders.Add(f);
                if (slice.ElapsedMilliseconds>25) {yield return null;slice.Restart();}
            }
            Status.total=folders.Count;
            Status.stores=folders.GroupBy(f=>f.Store).Select(g=>(object)new { id=g.Key,name=g.First().Name }).ToArray();
            int count=0, removed=0;
            yield return delegate {removed=MailIndex.Activate(db,folders,scope);count=MailIndex.Count(db);};
            Status.removed=removed;
            Status.refresh=Status.ready && count!=Status.indexed;
            Status.indexed=count;
            if (folders.Count==0) throw new InvalidOperationException("当前配置中没有可用的邮件文件夹");
            Status.ready=Status.ready || last!="";

            // Inventory all stores first. An archive may be enumerated before the original mailbox.
            var queued=new List<Folder>();
            foreach (Folder f in folders)
            {
                Status.folder="核对 · "+f.Path;
                bool done=false, changed=false, first=true;
                yield return delegate {MailIndex.BeginFolder(db,f);};
                while (!done)
                {
                    List<IndexRow> page;
                    try
                    {
                        if (first) { mail.BeginIndex(f);first=false; }
                        page=mail.Page(out done);
                    }
                    catch (Exception error)
                    {
                        incomplete=true;
                        Status.issue="文件夹未完成 · "+f.Path+" · "+error.Message;
                        mail.EndIndex();
                        break;
                    }
                    int same=0;
                    yield return delegate {same=MailIndex.Queue(db,f,page);};
                    Status.same+=same;
                    if (same!=page.Count) changed=true;
                }
                if (!done)
                {
                    // Keep the cache for a retry, but do not offer an unverified folder in results.
                    yield return delegate {db.Exec("UPDATE folders SET active=0 WHERE store=? AND id=?",f.Store,f.Id);};
                    Status.refresh=true;
                    Status.done++;
                    continue;
                }
                yield return delegate {removed=MailIndex.Finish(db,f);};
                Status.removed+=removed;
                Status.indexed-=removed;
                if (changed) queued.Add(f);
                else {Status.done++;completedFolders++;}
            }
            foreach (var f in queued)
            {
                Status.folder="读取 · "+f.Path;
                foreach (var step in ReadChanges(f)) yield return step;
                Status.done++;
                completedFolders++;
            }
            string completed=DateTime.UtcNow.ToString("o");
            yield return delegate {
                if (!incomplete) db.Exec("INSERT OR REPLACE INTO meta(key,value) VALUES('last',?)",completed);
                count=MailIndex.Count(db);
            };
            Status.indexed=count;
            if (!incomplete) Status.lastSync=completed;
            if (completedFolders>0) Status.ready=true;
        }

        private IEnumerable<Action> ReadChanges(Folder folder)
        {
            string after="";
            while (true)
            {
                List<IndexRow> rows=null;
                yield return delegate {rows=MailIndex.Pending(db,folder,after);};
                if (rows.Count==0) yield break;
                int offset=0;
                while (offset<rows.Count)
                {
                    int processed;
                    mail.ReadChanged(folder,rows,offset,out processed);
                    var batch=rows.GetRange(offset,processed);
                    yield return delegate { MailIndex.Write(db,folder,batch); };
                    foreach (var row in batch)
                    {
                        if (row.Error!=null)
                        {
                            Status.failed++;
                            if (Status.issue=="") Status.issue="有邮件未能读取，将在下一轮重试。"+row.Error;
                        }
                        if (row.Mail==null)
                        {
                            if (row.Exists) { Status.removed++;Status.indexed--; }
                        }
                        else if (row.Exists) Status.updated++;
                        else {Status.indexed++;Status.added++;}
                        row.Mail=null;
                    }
                    offset+=processed;
                }
                if (rows.Count<128) yield break;
                after=rows[rows.Count-1].Id;
            }
        }
    }
}
