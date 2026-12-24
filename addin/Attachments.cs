using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace ZColin.MailPanel
{
    [ComImport,Guid("73DB1241-1E85-4581-8E4F-A81E1D0F8C57"),InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IAttachmentExecute
    {
        void SetClientTitle([MarshalAs(UnmanagedType.LPWStr)]string title);
        void SetClientGuid(ref Guid guid);
        void SetLocalPath([MarshalAs(UnmanagedType.LPWStr)]string path);
        void SetFileName([MarshalAs(UnmanagedType.LPWStr)]string name);
        void SetSource([MarshalAs(UnmanagedType.LPWStr)]string url);
        void SetReferrer([MarshalAs(UnmanagedType.LPWStr)]string url);
        [PreserveSig] int CheckPolicy();
        void Prompt(IntPtr owner,int prompt,out int action);
        void Save();
        void Execute(IntPtr owner,[MarshalAs(UnmanagedType.LPWStr)]string verb,IntPtr process);
    }

    internal static class Attachments
    {
        private static readonly HashSet<string> Formats=new HashSet<string>(
            ".pdf .docx .xlsx .pptx .jpg .jpeg .png .gif .bmp .webp .txt .csv .msg .eml".Split(new[]{' '}),StringComparer.OrdinalIgnoreCase);
        private static readonly string Cache=Path.Combine(Sync.Root,"Attachments");

        internal static bool CanOpen(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || name!=name.Trim() || name.IndexOfAny(Path.GetInvalidFileNameChars())>=0) return false;
            foreach (char c in name) if (char.GetUnicodeCategory(c)==System.Globalization.UnicodeCategory.Format) return false;
            return Formats.Contains(Path.GetExtension(name));
        }

        internal static void Cleanup()
        {
            if (!Directory.Exists(Cache)) return;
            try
            {
                foreach (string file in Directory.EnumerateFiles(Cache,"mp-*"))
                {
                    Guid id;
                    string name=Path.GetFileNameWithoutExtension(file);
                    if (name.Length!=35 || !Guid.TryParseExact(name.Substring(3),"N",out id)) continue;
                    try {File.Delete(file);} catch (IOException) {}
                }
            }
            catch (UnauthorizedAccessException) {}
            catch (IOException) {}
        }

        internal static string Transfer(Form owner,object source,Request request)
        {
            bool open=request.action=="openFile";
            dynamic attachments=((dynamic)source).Attachments;
            if (request.index<1 || request.index>(int)attachments.Count) throw new InvalidOperationException("附件已更改，请重新打开邮件");
            dynamic attachment=attachments[request.index];
            string name=OutlookMail.AttachmentName((object)attachment);
            if (string.IsNullOrWhiteSpace(name)) name="附件 "+request.index+"（名称不可读）";
            if (name!=request.name || (request.size>0 && request.size!=(int)attachment.Size))
                throw new InvalidOperationException("附件已更改，请重新打开邮件");
            string target=null,dir=Cache;
            if (open)
            {
                if (!CanOpen(name)) throw new InvalidOperationException("请将此类型的附件另存为文件");
                Directory.CreateDirectory(dir);
            }
            else
            {
                using (var dialog=new SaveFileDialog {FileName=PanelWindow.Filename(name,true),Title="附件另存为",OverwritePrompt=true,RestoreDirectory=true})
                {
                    if (dialog.ShowDialog(owner)!=DialogResult.OK) return null;
                    target=dialog.FileName;
                    dir=Path.GetDirectoryName(target);
                }
            }
            string ext=Path.GetExtension(target??name);
            string path=Path.Combine(dir,"mp-"+Guid.NewGuid().ToString("N")+ext);
            bool opened=false;
            try
            {
                attachment.SaveAsFile(path);
                if (!File.Exists(path)) throw new IOException("Outlook 未能保存附件");
                var manager=(IAttachmentExecute)Activator.CreateInstance(Type.GetTypeFromCLSID(
                    new Guid("4125DD96-E03A-4103-8F70-E0597D803B9C"),true));
                try
                {
                    var client=typeof(Connect).GUID;
                    manager.SetClientGuid(ref client);
                    manager.SetLocalPath(path);
                    // Give Windows Attachment Manager an Internet-zone origin, never a sender-provided URL.
                    manager.SetSource("https://attachment.invalid/");
                    if (open)
                    {
                        int policy=manager.CheckPolicy();
                        if (policy<0) Marshal.ThrowExceptionForHR(policy);
                        if (policy!=0)
                        {
                            int choice;
                            manager.Prompt(owner.Handle,2,out choice);
                            if (choice!=2) return null;
                        }
                        manager.Execute(owner.Handle,"open",IntPtr.Zero);
                        opened=true;
                    }
                    else
                    {
                        manager.Save();
                        if (File.Exists(target)) File.Replace(path,target,null);
                        else File.Move(path,target);
                    }
                }
                finally { Marshal.ReleaseComObject(manager); }
                return target;
            }
            catch (Exception ex)
            {
                throw new IOException("附件操作未完成，请检查邮件权限或在 Outlook 中打开原件。 "+ex.Message,ex);
            }
            finally {if (!opened) {try {File.Delete(path);} catch (IOException) {}}}
        }
    }

    internal sealed partial class OutlookMail
    {
        private static readonly Dictionary<string,string> ImageTypes = new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase) {
            {"png","image/png"}, {"gif","image/gif"}, {"jpg","image/jpeg"}, {"jpeg","image/jpeg"},
            {"bmp","image/bmp"}, {"webp","image/webp"}
        };

        internal static string AttachmentName(object file)
        {
            dynamic part = file;
            string filename = Text(() => part.FileName);
            return string.IsNullOrWhiteSpace(filename) ? Text(() => part.DisplayName) : filename;
        }

        private static string ImageType(string filename)
        {
            int dot = filename.LastIndexOf('.');
            string type;
            return dot >= 0 && ImageTypes.TryGetValue(filename.Substring(dot + 1), out type) ? type : "";
        }

        private static void PreviewAttachments(object source, Dictionary<string,object> output, List<string> warnings, string html)
        {
            var files = new List<object>();
            var images = new List<object>();
            output["files"] = files;
            output["inlineImages"] = images;
            dynamic parts = Optional(() => (object)((dynamic)source).Attachments, null);
            int count = parts == null ? -1 : Optional(() => (int)parts.Count, -1);
            if (count < 0) warnings.Add("无法读取附件列表");
            int remaining = 6 * 1024 * 1024;
            bool hasCid = html.IndexOf("cid:", StringComparison.OrdinalIgnoreCase) >= 0;
            int failed = 0;
            for (int index = 1; index <= count; index++)
            {
                try
                {
                    object file = parts[index];
                    string name = AttachmentName(file);
                    if (string.IsNullOrWhiteSpace(name)) name = "附件 " + index + "（名称不可读）";
                    int size = Optional(() => (int)((dynamic)file).Size, 0);
                    files.Add(new { index, name, size, canOpen = Attachments.CanOpen(name) });
                    if (hasCid && size > 0 && size <= remaining && size <= 2 * 1024 * 1024)
                        remaining -= ReadImage(file, name, remaining, images);
                }
                catch (Exception ex)
                {
                    if (SessionFailed(ex)) throw;
                    failed++;
                }
            }
            if (failed > 0) warnings.Add(failed + " 个附件无法完整预览");
        }

        private static int ReadImage(object file, string name, int remaining, List<object> images)
        {
            dynamic part = file;
            dynamic properties = part.PropertyAccessor;
            string contentId = Text(() => properties.GetProperty(Mapi + "0x3712001F")).Trim(' ', '<', '>');
            if (contentId.Length == 0) return 0;
            string type = Text(() => properties.GetProperty(Mapi + "0x370E001F")).Split(new[]{';'},2)[0].Trim().ToLowerInvariant();
            if (type == "") type = ImageType(name);
            if (type == "image/jpg") type = "image/jpeg";
            if (!ImageTypes.ContainsValue(type)) return 0;

            var path = Path.Combine(Path.GetTempPath(), "MailPanel-" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                part.SaveAsFile(path);
                long length = new FileInfo(path).Length;
                if (length == 0 || length > Math.Min(remaining, 2 * 1024 * 1024)) return 0;
                byte[] bytes = File.ReadAllBytes(path);
                images.Add(new { contentId, dataUrl = "data:" + type + ";base64," + Convert.ToBase64String(bytes) });
                return bytes.Length;
            }
            finally { RemoveTemporaryFile(path); }
        }
    }
}
