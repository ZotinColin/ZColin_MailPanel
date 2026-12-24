using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;

public class FakeDraft
{
    public int Class=43, BodyFormat=1, Saves;
    public string EntryID, HTMLBody, Body;
    public byte[] RTFBody;
    public FakeDraftFolder Parent=new FakeDraftFolder();
    public bool Displayed, FailSave, NoId;
    public bool Sent, Saved, Closed, ReadReceiptRequested=true, OriginatorDeliveryReportRequested=true;
    public string Subject="", SentOnBehalfOfName="previous";
    public FakeCollection ReplyRecipients=new FakeCollection(new FakeRecipient());
    public FakeCollection Recipients=new FakeCollection(),Attachments=new FakeCollection();
    public void Save()
    {
        Saves++;
        if (FailSave) throw new IOException();
        Saved=true;
        EntryID=NoId?null:"new-draft";
    }
    public void Close(int mode) { Closed=true; }
    public void Display(bool modal) { throw new InvalidOperationException("writer still open"); }
}

public sealed class FakeDraftFolder
{
    public string StoreID="draft-store";
}

public sealed class FakeEditor
{
    private readonly FakeDraft saved;
    public int Class=43;
    public bool Sent;
    public FakeEditor(FakeDraft draft) { saved=draft; }
    public int BodyFormat { get { return saved.BodyFormat; } }
    public FakeCollection Attachments { get { return saved.Attachments; } }
    public void Display(bool modal) { saved.Displayed=true; }
}

public class FakeApplication
{
    public bool IsTrusted=true;
    public FakeSession Session=new FakeSession();
    public FakeDraft Next;
    public int Created;
    public FakeDraft CreateItem(int type)
    {
        if (type!=0) throw new ArgumentException();
        Created++;
        Session.Writer=Next;
        return Next;
    }
}
public class FakeCollection
{
    private List<object> values;
    public FakeCollection(params object[] items) { values = new List<object>(items); }
    public int Count { get { return values.Count; } }
    public void Remove(int index){values.RemoveAt(index-1);}
    public void Append(object item) { values.Add(item); }
    public object this[int index] { get { return values[index - 1]; } }
    public FakeRecipient Add(string address)
    {
        var recipient=new FakeRecipient {Address=address};
        values.Add(recipient);
        return recipient;
    }
    public FakeAttachment Add(string path,int type)
    {
        if (type!=1) throw new ArgumentException();
        var file=new FakeAttachment {FileName=Path.GetFileName(path),Size=File.ReadAllBytes(path).Length};
        values.Add(file);
        return file;
    }
}

public sealed class FakeSession
{
    public FakeDraft Writer;
    public bool DelayDraft;
    public string LastEntry, LastStore;
    public string CurrentProfileName { get { return "Sample"; } }
    public FakeCollection Stores = new FakeCollection(new FakeStore());
    public Func<string,FakeMail> Factory = id => new FakeMail();

    public FakeFolder GetFolderFromID(string entry, string store)
    {
        for (int i=1;i<=Stores.Count;i++)
        {
            var current=Stores[i] as FakeStore;
            if (current!=null && current.StoreID==store) return current.Root.Find(entry);
        }
        throw new ArgumentException();
    }
    public object GetItemFromID(string entry, string store)
    {
        LastEntry = entry;
        LastStore = store;
        if (entry=="new-draft")
        {
            if (store!="draft-store" || Writer==null || !Writer.Saved || !Writer.Closed)
                throw new InvalidOperationException("saved draft is not available");
            if (DelayDraft)
            {
                DelayDraft=false;
                throw new COMException("pending",unchecked((int)0x8004010F));
            }
            return new FakeEditor(Writer);
        }
        return Factory(entry);
    }
}

public sealed class FakeStore
{
    public const string Inbox = "Archive/Inbox";
    public string StoreID="store", DisplayName="Sample";
    public FakeFolder Root=new FakeFolder(), Trash;
    public FakeCollection Searches=new FakeCollection();
    public FakeFolder GetRootFolder() { return Root; }
    public FakeFolder GetDefaultFolder(int type)
    {
        if (type!=3) throw new ArgumentException();
        return Trash;
    }
    public FakeCollection GetSearchFolders() { return Searches; }
}

public sealed class FakeFolder
{
    public string EntryID="folder", FolderPath=FakeStore.Inbox;
    public int DefaultItemType, TableReads, FailAfter=-1;
    public bool ColumnsFirst;
    public FakeCollection Folders=new FakeCollection();
    public List<string> Entries=new List<string>();
    public FakeFolder()
    {
        for (int i=1;i<=129;i++) Entries.Add(i.ToString());
    }
    public FakeFolder(string id,string path,params string[] entries)
    {
        EntryID=id;FolderPath=path;Entries.AddRange(entries);
    }
    public FakeFolder Find(string id)
    {
        if (EntryID==id) return this;
        for (int i=1;i<=Folders.Count;i++)
        {
            var child=Folders[i] as FakeFolder;
            var match=child==null?null:child.Find(id);
            if (match!=null) return match;
        }
        return null;
    }
    public FakeTable GetTable(string filter, int contents)
    {
        if (contents!=0 || filter!="") throw new ArgumentException("expected full membership");
        TableReads++;
        return new FakeTable(this);
    }
}

public sealed class FakeTable
{
    private readonly FakeFolder folder;
    private int number;
    public FakeTable(FakeFolder source) { folder=source; }
    public bool EndOfTable { get { return number>=folder.Entries.Count; } }
    public object[,] GetArray(int limit)
    {
        if (folder.FailAfter>=0 && number>=folder.FailAfter) throw new IOException("interrupted");
        int count=Math.Min(folder.Entries.Count-number,Math.Min(128,limit));
        if (folder.FailAfter>=0) count=Math.Min(count,folder.FailAfter-number);
        bool cols=folder.ColumnsFirst;
        var data=new object[cols?5:count,cols?count:5];
        for (int i=0;i<count;i++)
        {
            string entry=folder.Entries[number++];
            DateTime modified=new DateTime(2026,1,1,0,0,0,DateTimeKind.Utc);
            object[] values={entry,"表格主题 "+entry,modified,modified,"IPM.Note"};
            for (int j=0;j<values.Length;j++) data[cols?j:i,cols?i:j]=values[j];
        }
        return data;
    }
}

public sealed class FakeMail
{
    public FakeFolder Parent;
    public int BodyFormat=2;
    public byte[] RTFBody;
    public FakeDraft Native;
    public FakeDraft Forward() { return Native; }
    public int Class = 43, Permission, Importance = 2, SaveType;
    public string Subject = "读书会", MessageClass = "IPM.Note";
    public string SenderName = "小满", SenderEmailAddress = "sample-owner", SenderEmailType = "EX";
    public string To = "小溪", CC = "";
    public DateTime ReceivedTime = DateTime.UtcNow, SentOn = DateTime.UtcNow, CreationTime = DateTime.UtcNow;
    public FakeCollection Recipients = new FakeCollection(new FakeRecipient());
    public FakeCollection Attachments = new FakeCollection(new FakeAttachment());
    public bool BodyUnreadable, HtmlUnsupported, PropertyAccessorUnsupported, SaveFailure, SaveNothing;
    public Exception BodyFailure;
    public string Html = "<p>正文<img src='https://example.invalid/photo.png'></p>";
    private string content = "示例邮件正文";
    private readonly FakeProperties stored = new FakeProperties("owner@example.invalid");

    public string Body
    {
        get
        {
            if (BodyFailure != null) throw BodyFailure;
            if (BodyUnreadable) throw new COMException("Body", unchecked((int)0x80070005));
            return content;
        }
        set { content = value; }
    }
    public string HTMLBody
    {
        get
        {
            if (HtmlUnsupported) throw new NotSupportedException();
            return Html;
        }
    }
    public FakeProperties PropertyAccessor
    {
        get
        {
            if (PropertyAccessorUnsupported) throw new NotSupportedException();
            return stored;
        }
    }

    public void SaveAs(string path, int format)
    {
        SaveType = format;
        if (SaveNothing) return;
        File.WriteAllText(path, "sample");
        if (SaveFailure) throw new IOException();
    }
}

public class FakeAttachment
{
    public int Type=1;
    public string FileName = "image.png";
    public int Size;
    public FakeProperties PropertyAccessor = new FakeProperties(null);
    public bool DenySave;
    public string SavedPath;
    public void SaveAsFile(string path)
    {
        if (DenySave) throw new UnauthorizedAccessException();
        SavedPath = path;
        File.WriteAllBytes(path, new byte[Size]);
    }
}

public sealed class UnsupportedAttachment
{
    public string DisplayName { get { return "对象"; } }
    public string FileName { get { throw new NotSupportedException(); } }
    public int Size { get { return 5; } }
}

public sealed class FakeRecipient
{
    public int Type = 1;
    public bool Resolved=true;
    public string Name="Sample";
    public string Address = "sample-recipient";
    public FakeProperties PropertyAccessor = new FakeProperties("to@example.invalid");
    public FakeAddress AddressEntry=new FakeAddress();
}

public sealed class FakeProperties
{
    public readonly Dictionary<string,object> Values = new Dictionary<string,object>();
    private readonly string smtp;
    public FakeProperties(string address) { smtp = address; }
    public object[] GetProperties(string[] names)
    {
        return Array.ConvertAll(names, key => key.EndsWith("001F") ? (object)smtp : null);
    }
    public object GetProperty(string key) { return Values[key]; }
    public void SetProperty(string key, object value) { Values[key]=value; }
}

public sealed class FakeAddress
{
    public static int Lookups;
    public string Type { get { return "EX"; } }
    public string PrimarySmtpAddress { get { return "reader@example.invalid"; } }
    public object GetExchangeUser()
    {
        Lookups++;
        return this;
    }
}
