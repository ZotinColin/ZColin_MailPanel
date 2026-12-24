using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using ZColin.MailPanel;

internal static partial class MailPanelTests
{
    private static void RunSync(Sync sync)
    {
        var before=sync.Status;
        sync.Request();
        Until(()=>before!=sync.Status && !sync.Status.running,"sync finished");
        Check(sync.Status.ready && !sync.Status.issue.StartsWith("同步未完成"),"sync: "+sync.Status.issue);
    }

    private static void Membership(string temp)
    {
        var app=new FakeApplication();
        var inbox=new FakeFolder("inbox",@"Sample A\Inbox","keep","soft","hard","move","locked"){ColumnsFirst=true};
        var trash=new FakeFolder("waste",@"Sample A\Gelöschte Elemente","oldtrash");
        var nested=new FakeFolder("nested",trash.FolderPath+@"\Older","oldchild");
        var regular=new FakeFolder("custom",@"Sample A\Inbox\Deleted Items","ordinary");
        var search=new FakeFolder("virtual",@"Sample A\Search","virtual");
        trash.Folders.Append(nested);
        inbox.Folders=new FakeCollection(trash,regular,search);
        var primary=new FakeStore {Root=inbox,Searches=new FakeCollection(search)};
        var archive=new FakeFolder("archive",@"Sample B\Saved");
        var otherTrash=new FakeFolder("other-trash",@"Sample B\已删除邮件","archive-trash");
        archive.Folders.Append(otherTrash);
        var pst=new FakeStore {StoreID="other",DisplayName="Two",Root=archive,Trash=otherTrash};
        app.Session.Stores=new FakeCollection(pst,primary);
        var reads=new List<string>();
        using (var sync=new Sync(new OutlookMail(app),Path.Combine(temp,"membership")))
        {
            Func<string,List<Dictionary<string,object>>> find=keyword=>
                MailIndex.Search(sync.PathName,new Query {keyword=keyword},CancellationToken.None).items;
            bool noOverlap=false;
            app.Session.Factory=id=>{
                reads.Add(id);
                if (id=="locked") throw new UnauthorizedAccessException();
                if (id=="gone") throw new COMException("not found",unchecked((int)0x8004010F));
                if (id=="moved") noOverlap=find("travelnotes").Count==0;
                bool same=id=="moved"||id=="move"||id=="copy";
                return new FakeMail {Subject=same?"travelnotes":"item "+id,Body=same?"route":"unique"+id,
                    Parent=id=="moved-late"?trash:null};
            };

            // Simulate an existing index built before trash was distinguished from ordinary folders.
            RunSync(sync);
            Check(sync.Status.indexed==8 && find("oldchild").Count==1 && find("oldtrash").Count==1,"legacy rows");
            Check(search.TableReads==0 && otherTrash.TableReads==0,"search and second store's wastebasket excluded");
            using (var db=new Sqlite(sync.PathName))
            {
                // The previous schema would still consider this index fresh for another day.
                db.Exec("ALTER TABLE folders ADD COLUMN watermark INTEGER DEFAULT 0");
                db.Exec("ALTER TABLE folders ADD COLUMN full_at INTEGER DEFAULT 0");
                db.Exec("ALTER TABLE mails ADD COLUMN seen INTEGER");
                db.Exec("UPDATE folders SET watermark=?,full_at=?",DateTime.UtcNow.Ticks,DateTime.UtcNow.Ticks);
                db.Exec("UPDATE mails SET seen=?",DateTime.UtcNow.Ticks);
            }
            primary.Trash=trash;
            inbox.Folders.Append(new object()); // Partial tree must not block cleanup of known trash.
            inbox.Entries.Remove("soft");trash.Entries.Add("soft");
            inbox.Entries.Remove("hard");
            inbox.Entries.Remove("move");archive.Entries.Add("moved");
            reads.Clear();
            RunSync(sync);
            Check(trash.TableReads==1 && nested.TableReads==1 && find("ordinary").Count==1,
                "skip localized trash subtree, keep ordinary namesakes");
            Check(find("uniquesoft").Count==0 && find("uniquehard").Count==0 && find("oldtrash").Count==0 &&
                find("oldchild").Count==0 && sync.Status.removed==5,"soft, hard and legacy deletes");
            Check(noOverlap && (string)find("travelnotes").Single()["storeId"]=="other",
                "archive first, changed store and entry, no duplicate");
            Check(reads.Count==2 && reads.Contains("moved") && reads.Contains("locked") && sync.Status.failed==1,
                "only new and restricted bodies requested");
            using (var db=new Sqlite(sync.PathName))
            {
                Check(!db.Rows("SELECT entry FROM mails WHERE entry IN ('soft','hard','move','oldtrash','oldchild')").Any(),
                    "obsolete rows deleted from local storage");
                Check(!db.Rows("SELECT rowid FROM lookup WHERE lookup MATCH 'uniquehard OR uniquesoft OR uniqueoldchild'").Any(),
                    "full-text terms removed");
            }

            // Empty trash, remove a whole folder, and race a delete and move against the item lookup.
            trash.Entries.Clear();
            inbox.Folders=new FakeCollection(trash,search);
            inbox.Entries.AddRange(new[]{"copy","gone","moved-late"});
            RunSync(sync);
            Check(find("uniquesoft").Count==0 && find("ordinary").Count==0 &&
                find("gone").Count==0 && find("moved-late").Count==0,"empty trash, removed folder and late changes");
            Check(find("travelnotes").Count==2,"separate live copies preserved");

            inbox.Entries.Remove("keep");inbox.Entries.Remove("gone");inbox.Entries.Remove("moved-late");
            inbox.FailAfter=1;
            RunSync(sync);
            using (var db=new Sqlite(sync.PathName))
                Check(db.Rows("SELECT id FROM mails WHERE entry='keep'").Any() && find("uniquekeep").Count==0,
                    "interrupted inventory hidden without purging cache");
            inbox.FailAfter=-1;
            inbox.Entries.Add("soft"); // Restored with the same old modification time.
            RunSync(sync);
            Check(find("uniquesoft").Count==1 && find("uniquekeep").Count==0 && sync.Status.indexed==4,
                "retry inventory, including restored items without timestamp changes");
            archive.Entries.Clear();
            RunSync(sync);
            Check(find("travelnotes").Count==1 && (string)find("travelnotes").Single()["entryId"]=="copy",
                "empty folder clears last archived item");
            var localArchive=new FakeFolder("local-archive",@"Sample A\Archive","copy");
            inbox.Entries.Remove("copy");
            inbox.Folders.Append(localArchive);
            RunSync(sync);
            Check((string)find("travelnotes").Single()["folderPath"]==localArchive.FolderPath,
                "same store move with unchanged entry ID and modification time");
            Console.WriteLine("Verified trash exclusion, deletion, restoration, partial scans and archive transfers");
        }
    }
}
