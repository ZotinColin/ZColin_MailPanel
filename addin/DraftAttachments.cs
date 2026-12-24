using System;
using System.IO;

namespace ZColin.MailPanel
{
    internal sealed partial class OutlookMail
    {
        private static int AttachmentCount(object source)
        {
            dynamic attachments=((dynamic)source).Attachments;
            try { return (int)attachments.Count; }
            finally { ReleaseDraftObject((object)attachments); }
        }

        private static bool CanStageFile(string name)
        {
            return !string.IsNullOrWhiteSpace(name) && name.IndexOfAny(new[]{'/','\\',':'})<0 &&
                name==PanelWindow.Filename(name,true);
        }

        private static bool NeedsNativeAttachments(object source,int format,int count)
        {
            if (count==0) return false;
            if (format==RichText) return true;
            dynamic originals=((dynamic)source).Attachments;
            try
            {
                for (int n=1;n<=count;n++)
                {
                    dynamic part=originals[n];
                    try
                    {
                        if ((int)part.Type!=1) return true; // Not olByValue, e.g. an embedded message.
                        if (!CanStageFile((string)part.FileName)) return true;
                    }
                    finally {ReleaseDraftObject((object)part);}
                }
                return false;
            }
            finally {ReleaseDraftObject((object)originals);}
        }

        // Copy only the MIME properties needed for cid: / relative links in the original HTML.
        private static void CopyInlineProperties(object source,object target)
        {
            dynamic from=null, to=null;
            try
            {
                from=((dynamic)source).PropertyAccessor;
                foreach (string tag in new[]{"0x3712001F","0x3713001F","0x370E001F","0x7FFE000B"})
                {
                    string key=Mapi+tag;
                    object value=Optional(()=>(object)from.GetProperty(key),null);
                    if (value==null && tag.EndsWith("001F",StringComparison.Ordinal))
                        value=Optional(()=>(object)from.GetProperty(key.Substring(0,key.Length-1)+"E"),null);
                    if (string.IsNullOrEmpty(value as string) && !object.Equals(value,true)) continue;
                    if (to==null) to=((dynamic)target).PropertyAccessor;
                    to.SetProperty(key,value);
                }
            }
            finally
            {
                ReleaseDraftObject((object)to);
                ReleaseDraftObject((object)from);
            }
        }

        private static void CopyFiles(object source,object target,int count)
        {
            dynamic originals=null, copies=null;
            try
            {
                originals=((dynamic)source).Attachments;
                copies=((dynamic)target).Attachments;
                for (int n=1;n<=count;n++)
                {
                    dynamic file=originals[n], added=null;
                    string folder=Path.Combine(Path.GetTempPath(),"MailPanel-"+Guid.NewGuid().ToString("N"));
                    string path=null;
                    try
                    {
                        string name=(string)file.FileName;
                        if (!CanStageFile(name))
                            throw new InvalidOperationException("附件名称已变化，请重新打开原件。");
                        Directory.CreateDirectory(folder);
                        path=Path.Combine(folder,name);
                        file.SaveAsFile(path);
                        added=copies.Add(path,1); // olByValue
                        CopyInlineProperties((object)file,(object)added);
                    }
                    finally
                    {
                        ReleaseDraftObject((object)added);
                        ReleaseDraftObject((object)file);
                        if (path!=null)
                        {
                            RemoveTemporaryFile(path);
                            try {Directory.Delete(folder);} catch (IOException) {} catch (UnauthorizedAccessException) {}
                        }
                    }
                }
            }
            finally
            {
                ReleaseDraftObject((object)copies);
                ReleaseDraftObject((object)originals);
            }
        }
    }
}
