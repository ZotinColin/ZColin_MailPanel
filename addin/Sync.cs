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
        public bool ready, running;
        public int added, updated, same, failed, done, total, indexed;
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
            var slice=Stopwatch.StartNew();
            bool incomplete=false;
            int completedFolders=0;
            foreach (var f in mail.Folders(message=>{
                incomplete=true;
                Status.issue="部分邮箱或文件夹不可用 · "+message;
            }))
            {
                folders.Add(f);
                if (slice.ElapsedMilliseconds>25) {yield return null;slice.Restart();}
            }
            if (folders.Count==0) throw new InvalidOperationException("当前配置中没有可用的邮件文件夹");
            Status.total=folders.Count;
            Status.stores=folders.GroupBy(f=>f.Store).Select(g=>(object)new { id=g.Key,name=g.First().Name }).ToArray();
            int count=0;
            yield return delegate {MailIndex.Activate(db,folders);count=MailIndex.Count(db);};
            Status.indexed=count;
            Status.ready=Status.ready || last!="";
            foreach (Folder f in folders)
            {
                Status.folder=f.Path;
                f.Generation=DateTime.UtcNow.Ticks;
                using (var steps=ReadFolder(f).GetEnumerator())
                {
                    while (true)
                    {
                        bool hasMore;
                        try { hasMore=steps.MoveNext(); }
                        catch (Exception error)
                        {
                            incomplete=true;
                            Status.issue="文件夹未完成 · "+f.Path+" · "+error.Message;
                            mail.EndIndex();
                            break;
                        }
                        if (!hasMore) {completedFolders++;break;}
                        yield return steps.Current;
                    }
                }
                Status.done++;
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

        private IEnumerable<Action> ReadFolder(Folder folder)
        {
            mail.BeginIndex(folder,folder.Since);
            int failures=Status.failed;
            bool done=false;
            while (!done)
            {
                var page=mail.Page(out done,message=>{
                    Status.failed++;
                    if (Status.issue=="") Status.issue="部分邮件列表信息无法读取 · "+message;
                });
                List<IndexRow> changed=null;
                yield return delegate { changed=MailIndex.Changed(db,folder,page); };
                Status.same+=page.Count-changed.Count;
                int offset=0;
                while (offset<changed.Count)
                {
                    int processed;
                    mail.ReadChanged(folder.Store,changed,offset,out processed);
                    var batch=changed.GetRange(offset,processed);
                    yield return delegate { MailIndex.Write(db,folder,batch); };
                    foreach (var row in batch)
                    {
                        if (row.Error!=null)
                        {
                            Status.failed++;
                            if (Status.issue=="") Status.issue="有邮件未能读取，将在下一轮重试。"+row.Error;
                        }
                        else if (row.Exists) Status.updated++;
                        else {Status.indexed++;Status.added++;}
                        row.Mail=null;
                    }
                    offset+=processed;
                }
            }
            if (Status.failed==failures)
            {
                int removed=0;
                yield return delegate { removed=MailIndex.Finish(db,folder); };
                Status.indexed-=removed;
            }
        }
    }
}
