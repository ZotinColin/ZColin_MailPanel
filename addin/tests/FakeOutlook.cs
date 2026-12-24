using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;

public class FakeDraft
{
    public int Class=43;
    public bool Displayed;
    public void Display(bool modal) { Displayed=true; }
    public bool Sent, Saved, Closed, ReadReceiptRequested=true, OriginatorDeliveryReportRequested=true;
    public string Subject="", SentOnBehalfOfName="previous";
    public FakeCollection ReplyRecipients=new FakeCollection(new FakeRecipient());
    public FakeCollection Recipients,Attachments=new FakeCollection(new FakeAttachment());
    public void Save() { Saved=true; }
    public void Close(int mode) {Closed=true;}
}

public class FakeApplication
{
    public bool IsTrusted=true;
    public FakeSession Session=new FakeSession();
    public FakeDraft Next;
    public string Template;
    public FakeDraft CreateItemFromTemplate(string path,object target)
    {
        if (!File.Exists(path) || (int)target!=16) throw new Exception("missing template or wrong Drafts folder");
        Template=path;
        return Next;
    }
}
public class FakeCollection
{
    private List<object> values;
    public FakeCollection(params object[] items) { values = new List<object>(items); }
    public int Count { get { return values.Count; } }
    public void Remove(int index){values.RemoveAt(index-1);}
    public object this[int index] { get { return values[index - 1]; } }
}

public sealed class FakeSession
{
    public string LastEntry, LastStore;
    public string CurrentProfileName { get { return "Sample"; } }
    public FakeCollection Stores = new FakeCollection(new FakeStore());
    public Func<string,FakeMail> Factory = id => new FakeMail();

    public int GetDefaultFolder(int type) { return type; }
    public FakeFolder GetFolderFromID(string entry, string store)
    {
        if (entry != "folder" || store != "store") throw new ArgumentException();
        return new FakeFolder();
    }
    public FakeMail GetItemFromID(string entry, string store)
    {
        LastEntry = entry;
        LastStore = store;
        return Factory(entry);
    }
}

public sealed class FakeStore
{
    public const string Inbox = "Archive/Inbox";
    public string StoreID { get { return "store"; } }
    public string DisplayName { get { return "Sample"; } }
    public FakeFolder GetRootFolder() { return new FakeFolder(); }
    public FakeCollection GetSearchFolders() { return new FakeCollection(); }
}

public sealed class FakeFolder
{
    public string EntryID { get { return "folder"; } }
    public string FolderPath { get { return FakeStore.Inbox; } }
    public int DefaultItemType { get { return 0; } }
    public readonly FakeCollection Folders = new FakeCollection();
    public FakeTable GetTable(string filter, int contents)
    {
        if (contents != 0) throw new ArgumentException();
        return new FakeTable();
    }
}

public sealed class FakeTable
{
    private int number;
    public bool EndOfTable { get { return number >= 129; } }
    public void Sort(string field, bool descending)
    {
        if (field != "LastModificationTime" || descending) throw new ArgumentException();
    }
    public Dictionary<string,object> GetNextRow()
    {
        if (EndOfTable) throw new InvalidOperationException();
        DateTime modified = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddMinutes(++number);
        return new Dictionary<string,object> {
            {"Subject", "表格主题 " + number}, {"MessageClass", "IPM.Note"}, {"EntryID", number.ToString()},
            {"CreationTime", modified}, {"LastModificationTime", modified}
        };
    }
}

public sealed class FakeMail
{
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
    public string Address = "sample-recipient";
    public FakeProperties PropertyAccessor = new FakeProperties("to@example.invalid");
    public FakeAddress AddressEntry { get { return new FakeAddress(); } }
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
