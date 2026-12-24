using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace ZColin.MailPanel
{
    // Runs only from the temporary directory of the NSIS installer or uninstaller.
    internal static class Maintenance
    {
        internal const string Id="ZColin.MailPanel";
        internal const string Clsid="{C3573E75-0E32-4840-A872-76129E2229F8}";
        internal const string ClassRoot=@"Software\Classes\CLSID\"+Clsid;
        internal const string ProgRoot=@"Software\Classes\"+Id;
        internal const string OfficeRoot=@"Software\Microsoft\Office\Outlook\Addins\"+Id;
        internal const string Programs=@"Software\Microsoft\Windows\CurrentVersion\Uninstall\"+Id;
        private const string Product="ZColin MailPanel";
        private static readonly string[] Common={Id+".dll","Microsoft.Web.WebView2.Core.dll","Microsoft.Web.WebView2.WinForms.dll",
            "LICENSE.txt","WebView2.LICENSE.txt","WebView2.NOTICE.txt","SQLite.LICENSE.txt","Uninstall.exe"};
        private static readonly string[] Native={"MailPanelSQLite.dll","WebView2Loader.dll"};
        private static readonly string Root=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"ZColin","MailPanel");

        [STAThread]
        private static int Main(string[] args)
        {
            bool owned;
            using (var mutex=new Mutex(true,@"Local\ZColin.MailPanel.Setup",out owned))
            try
            {
                if (!owned) throw new InvalidOperationException("另一项安装操作仍在运行");
                bool remove=args.Length==1 && args[0]=="uninstall";
                if (!remove && (args.Length!=1 || args[0]!="install")) throw new ArgumentException("请从安装程序启动");
                RequireClosed();
                string arch=remove?null:Detect();
                using (var user=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,RegistryView.Default))
                using (var x86=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,RegistryView.Registry32))
                using (var x64=Environment.Is64BitOperatingSystem?RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,RegistryView.Registry64):null)
                {
                    Apply(user,x86,x64,Root,AppDomain.CurrentDomain.BaseDirectory,arch,RequireClosed);
                }
                return 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message,Product,MessageBoxButtons.OK,MessageBoxIcon.Error);
                return 1;
            }
        }

        private static void RequireClosed()
        {
            foreach (var process in Process.GetProcessesByName("OUTLOOK"))
                using (process) if (process.SessionId==Process.GetCurrentProcess().SessionId)
                    throw new InvalidOperationException("请保存邮件，正常退出经典 Outlook 后重试。");
        }

        private static string Read(RegistryKey root,string path,string name="")
        {
            using (var key=root.OpenSubKey(path)) return key==null?"":Convert.ToString(key.GetValue(name,""));
        }

        private static string Detect()
        {
            const string runtime=@"Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}";
            using (var machine=RegistryKey.OpenBaseKey(RegistryHive.LocalMachine,RegistryView.Registry32))
            {
                string version=Read(machine,runtime,"pv");
                if (version=="" || version=="0.0.0.0") version=Read(Registry.CurrentUser,runtime,"pv");
                if (version=="" || version=="0.0.0.0")
                    throw new InvalidOperationException("请安装 Microsoft Edge WebView2 运行时后重试。");
            }
            foreach (var view in new[]{RegistryView.Registry32,RegistryView.Registry64})
            using (var classes=RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot,view))
            {
                string id=Read(classes,@"Outlook.Application\CLSID");
                if (id=="") continue;
                string command=Read(classes,@"CLSID\"+id+@"\LocalServer32").TrimStart(' ','"');
                int end=command.IndexOf("OUTLOOK.EXE",StringComparison.OrdinalIgnoreCase);
                if (end<0) continue;
                string path=Environment.ExpandEnvironmentVariables(command.Substring(0,end+11));
                if (!File.Exists(path)) continue;
                using (var pe=new BinaryReader(File.OpenRead(path)))
                {
                    pe.BaseStream.Position=0x3c;
                    pe.BaseStream.Position=pe.ReadInt32()+4;
                    switch (pe.ReadUInt16())
                    {
                        case 0x014c:return "x86";
                        case 0x8664:return "x64";
                        default:throw new InvalidOperationException("仅支持 x86 或 x64 版经典 Outlook");
                    }
                }
            }
            throw new InvalidOperationException("未检测到经典 Outlook，请先安装并启动一次经典 Outlook。");
        }

        private static void Put(RegistryKey hive,string path,string name,object value)
        {
            using (var key=hive.CreateSubKey(path)) key.SetValue(name,value);
        }

        // Only the four private registry trees are snapshotted. Unknown owners abort before any edit.
        private static void Capture(RegistryKey hive,string path,List<Action> restore)
        {
            using (var key=hive.OpenSubKey(path))
            {
                if (key==null) return;
                var values=new List<Action<RegistryKey>>();
                foreach (string name in key.GetValueNames())
                {
                    object value=key.GetValue(name,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
                    var kind=key.GetValueKind(name);
                    values.Add(k=>k.SetValue(name,value,kind));
                }
                restore.Add(delegate {
                    using (var dest=hive.CreateSubKey(path)) foreach (var copy in values) copy(dest);
                });
                foreach (string name in key.GetSubKeyNames()) Capture(hive,path+"\\"+name,restore);
            }
        }

        private static void Own(RegistryKey hive,string path,List<Action> restore,List<Action> clear)
        {
            using (var key=hive.OpenSubKey(path))
            {
                if (key!=null && ((string)key.GetValue("Owner","")!=Id ||
                    (path==ProgRoot && Read(key,"CLSID")!="" && Read(key,"CLSID")!=Clsid) ||
                    (path==ClassRoot && Read(key,"InprocServer32","Class")!="" && Read(key,"InprocServer32","Class")!=Id+".Connect")))
                    throw new InvalidOperationException("注册项不属于 MailPanel，已停止操作。\n"+path);
            }
            Capture(hive,path,restore);
            clear.Add(()=>hive.DeleteSubKeyTree(path,false));
        }

        internal static void Apply(RegistryKey user,RegistryKey x86,RegistryKey x64,string root,string package,string arch,Action verify)
        {
            var restore=new List<Action>();
            var clear=new List<Action>();
            Own(user,OfficeRoot,restore,clear);
            Own(user,Programs,restore,clear);
            Own(user,ProgRoot,restore,clear);
            Own(x86,ClassRoot,restore,clear);
            if (x64!=null) Own(x64,ClassRoot,restore,clear);
            string previous=Read(user,Programs,"InstallLocation");
            string dest=Path.Combine(root,"Addin-"+Guid.NewGuid().ToString("N"));
            bool changed=false;
            try
            {
                if (arch!=null)
                {
                    Directory.CreateDirectory(dest);
                    foreach (string name in Common) File.Copy(Path.Combine(package,name),Path.Combine(dest,name));
                    foreach (string name in Native) File.Copy(Path.Combine(package,arch,name),Path.Combine(dest,name));
                    string fullName=AssemblyName.GetAssemblyName(Path.Combine(dest,Id+".dll")).FullName;
                    if (fullName!=Id+", Version="+BuildInfo.Addin+".0, Culture=neutral, PublicKeyToken=null")
                        throw new InvalidDataException("安装包内的加载项版本不一致。");
                }
                verify();
                changed=true;
                foreach (var delete in clear) delete();
                if (arch!=null)
                {
                    Register(user,arch=="x64"?x64:x86,dest);
                    if (Read(user,OfficeRoot,"LoadBehavior")!="3") throw new IOException("注册验证失败");
                    verify();
                }
            }
            catch
            {
                if (changed)
                {
                    foreach (var delete in clear) delete();
                    foreach (var undo in restore) undo();
                }
                Clean(root,dest);
                throw;
            }
            Clean(root,previous);
        }

        private static void Register(RegistryKey user,RegistryKey classes,string dest)
        {
            string dll=Path.Combine(dest,Id+".dll");
            string server=ClassRoot+@"\InprocServer32";
            Put(classes,ClassRoot,"Owner",Id);
            Put(classes,ClassRoot,"",Product);
            Put(classes,ClassRoot+@"\ProgId","",Id);
            Put(classes,server,"","mscoree.dll");
            Put(classes,server,"ThreadingModel","Both");
            Put(classes,server,"Class",Id+".Connect");
            Put(classes,server,"Assembly",AssemblyName.GetAssemblyName(dll).FullName);
            Put(classes,server,"RuntimeVersion","v4.0.30319");
            Put(classes,server,"CodeBase",new Uri(dll).AbsoluteUri);
            Put(user,ProgRoot,"Owner",Id);
            Put(user,ProgRoot,"",Product);
            Put(user,ProgRoot+@"\CLSID","",Clsid);
            Put(user,Programs,"Owner",Id);
            Put(user,Programs,"DisplayName",Product+" · Outlook 加载项");
            Put(user,Programs,"DisplayVersion",BuildInfo.Version);
            Put(user,Programs,"Publisher","ZotinColin");
            Put(user,Programs,"InstallLocation",dest);
            Put(user,Programs,"UninstallString","\""+Path.Combine(dest,"Uninstall.exe")+"\"");
            Put(user,Programs,"NoModify",1);
            Put(user,Programs,"NoRepair",1);
            Put(user,OfficeRoot,"Owner",Id);
            Put(user,OfficeRoot,"FriendlyName",Product);
            Put(user,OfficeRoot,"Description","邮件检索与克隆成草稿");
            Put(user,OfficeRoot,"LoadBehavior",3);
        }

        private static void Clean(string root,string dir)
        {
            Guid id;
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir) || Path.GetDirectoryName(dir)!=root ||
                !Path.GetFileName(dir).StartsWith("Addin-",StringComparison.Ordinal) ||
                !Guid.TryParseExact(Path.GetFileName(dir).Substring(6),"N",out id) ||
                (File.GetAttributes(dir)&FileAttributes.ReparsePoint)!=0) return;
            foreach (string name in new List<string>(Common) {Native[0],Native[1]})
                File.Delete(Path.Combine(dir,name));
            if (Directory.GetFileSystemEntries(dir).Length==0) Directory.Delete(dir);
        }
    }
}
