using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;

namespace ZColin.MailPanel
{
    internal sealed partial class OutlookMail
    {
        private object application;
        private const string Mapi = "http://schemas.microsoft.com/mapi/proptag/";

        internal OutlookMail(object host) { application = host; }

        internal void Detach()
        {
            application = null;
            indexAddresses.Clear();
            EndIndex();
        }

        internal object GetItem(MailRef mail)
        {
            EnsureTrust();
            if (mail == null || string.IsNullOrWhiteSpace(mail.entryId) || string.IsNullOrWhiteSpace(mail.storeId))
                throw new ArgumentException("邮件标识不完整");
            dynamic session = ((dynamic)application).Session;
            return session.GetItemFromID(mail.entryId, mail.storeId);
        }

        internal void ExportMsg(string entryId, string storeId, string path, bool replace = true)
        {
            if (!Path.IsPathRooted(path) || !".msg".Equals(Path.GetExtension(path), StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("请选择完整的 MSG 文件路径");
            dynamic message = GetItem(new MailRef { entryId = entryId, storeId = storeId });
            var target = new FileInfo(path);
            var staging = new FileInfo(Path.Combine(target.DirectoryName, Guid.NewGuid().ToString("N") + ".msg"));
            try
            {
                // Outlook writes a Unicode MSG. A failed save must leave the destination intact.
                message.SaveAs(staging.FullName, 9);
                if (!staging.Exists || staging.Length == 0) throw new IOException("MSG 文件为空");
                if (replace && target.Exists) File.Replace(staging.FullName, target.FullName, null);
                else File.Move(staging.FullName, target.FullName);
            }
            catch (Exception ex) { throw new IOException("无法导出 MSG。请检查文件和邮件权限。", ex); }
            finally { RemoveTemporaryFile(staging.FullName); }
        }

        private static void RemoveTemporaryFile(string path)
        {
            try { File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        // A busy or disconnected host must interrupt the scan. Per-property denials can be isolated.
        private static bool SessionFailed(Exception ex)
        {
            for (; ex != null; ex = ex.InnerException)
            {
                if (ex is InvalidComObjectException) return true;
                if (!(ex is COMException)) continue;
                switch (unchecked((uint)ex.HResult))
                {
                    case 0x80010001: case 0x80010006: case 0x80010007: case 0x80010012:
                    case 0x80010108: case 0x80010109: case 0x8001010A: case 0x8001010B:
                    case 0x800401E3: case 0x800401FD: case 0x800706BA: case 0x800706BE:
                    case 0x800706BF: case 0x80080005: return true;
                }
            }
            return false;
        }

        private static T Optional<T>(Func<T> read, T fallback)
        {
            try { return read(); }
            catch (Exception ex)
            {
                if (SessionFailed(ex)) throw;
                return fallback;
            }
        }

        private static string Text(Func<object> read)
        {
            return Optional(() => read() as string, null) ?? "";
        }

        private static string Timestamp(Func<object> read)
        {
            return Optional(() => ((DateTime)read()).ToUniversalTime().ToString("o"), "");
        }

        // A readable empty body is valid. After an access error, empty MAPI fields are inconclusive.
        private static string PlainText(dynamic mail)
        {
            string direct = Optional(() => (string)mail.Body ?? "", (string)null);
            if (direct != null) return direct;
            dynamic accessor = Optional(() => (object)mail.PropertyAccessor, null);
            if (accessor == null) return null;
            foreach (var suffix in new[] { "001F", "001E" })
            {
                string stored = Text(() => accessor.GetProperty(Mapi + "0x1000" + suffix));
                if (!string.IsNullOrWhiteSpace(stored)) return stored;
            }
            return null;
        }

        private Dictionary<string,object> Header(object source)
        {
            dynamic item = source;
            string raw = Text(() => item.SenderEmailAddress);
            bool exchange = string.Equals(Text(() => item.SenderEmailType), "EX", StringComparison.OrdinalIgnoreCase);
            int priority = Optional(() => (int)item.Importance, 1);
            return new Dictionary<string,object> {
                {"subject", Text(() => item.Subject)}, {"senderName", Text(() => item.SenderName)},
                {"senderAddress", exchange ? Smtp(source, raw, "0x5D01", () => item.Sender) : raw},
                {"to", Text(() => item.To)}, {"cc", Text(() => item.CC)},
                {"receivedAt", Timestamp(() => item.ReceivedTime)}, {"sentAt", Timestamp(() => item.SentOn)},
                {"importance", priority == 1 ? "normal" : priority == 2 ? "high" : "low"}
            };
        }

        // Prefer cached message properties to directory access. Keep raw identities if offline.
        private string Smtp(object owner, string address, string tag, Func<object> directory)
        {
            if (address.Contains("@")) return address;
            string[] keys = { Mapi + tag + "001F", Mapi + tag + "001E" };
            Array stored = Optional(() => ((dynamic)owner).PropertyAccessor.GetProperties(keys) as Array, null);
            if (stored != null)
                foreach (object field in stored)
                    if (field is string && ((string)field).Contains("@")) return (string)field;

            string known;
            if (address.Length > 0 && indexAddresses.TryGetValue(address, out known)) return known;
            string resolved = Text(() => {
                dynamic entry = directory();
                if (entry == null || (string)entry.Type != "EX") return null;
                dynamic principal = entry.GetExchangeUser() ?? entry.GetExchangeDistributionList();
                return principal == null ? null : principal.PrimarySmtpAddress;
            });
            if (!resolved.Contains("@")) return address;
            if (address.Length > 0 && indexAddresses.Count < 4096) indexAddresses[address] = resolved;
            return resolved;
        }

        internal Dictionary<string,object> Detail(string entryId, string storeId)
        {
            object source;
            try { source = GetItem(new MailRef { entryId = entryId, storeId = storeId }); }
            catch (Exception ex)
            {
                throw new InvalidOperationException("此邮件受限、已移动或暂时不可读，请尝试打开原件。", ex);
            }
            dynamic message = source;
            var data = Header(source);
            string plain = PlainText(source);
            string html = Text(() => message.HTMLBody);
            bool unavailable = plain == null && string.IsNullOrWhiteSpace(html);
            var warnings = new List<string>();
            if (unavailable) warnings.Add("正文受限或暂时不可读，请在 Outlook 中打开原件。");
            data["htmlBody"] = html;
            data["body"] = plain ?? "";
            data["bodyUnavailable"] = unavailable;
            data["metadataWarnings"] = warnings;
            PreviewAttachments(source, data, warnings, html);
            return data;
        }
    }
}
