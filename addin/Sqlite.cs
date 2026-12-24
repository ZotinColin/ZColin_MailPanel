using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;

namespace ZColin.MailPanel
{
    // One connection per scan or query. Native state never crosses into Outlook callbacks.
    internal sealed class Sqlite : IDisposable
    {
        private IntPtr db;
        private const CallingConvention C = CallingConvention.Cdecl;
#if PORTABLE
        private const string Library = "libsqlite3.so.0";
#else
        private const string Library = "MailPanelSQLite.dll";
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
        private static extern IntPtr LoadLibraryEx(string file, IntPtr reserved, int flags);

        static Sqlite()
        {
            string file = Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location), Library);
            if (LoadLibraryEx(file, IntPtr.Zero, 0x800) == IntPtr.Zero)
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        }
#endif
        [DllImport(Library, CallingConvention=C, CharSet=CharSet.Unicode, ExactSpelling=true)]
        private static extern int sqlite3_open16(string path, out IntPtr handle);
        [DllImport(Library, CallingConvention=C)] private static extern int sqlite3_close_v2(IntPtr handle);
        [DllImport(Library, CallingConvention=C)] private static extern IntPtr sqlite3_errmsg16(IntPtr handle);
        [DllImport(Library, CallingConvention=C)] private static extern void sqlite3_interrupt(IntPtr handle);
        [DllImport(Library, CallingConvention=C, CharSet=CharSet.Unicode, ExactSpelling=true)]
        private static extern int sqlite3_prepare16_v2(IntPtr handle, string sql, int bytes, out IntPtr stmt, IntPtr tail);
        [DllImport(Library, CallingConvention=C, CharSet=CharSet.Unicode, ExactSpelling=true)]
        private static extern int sqlite3_bind_text16(IntPtr stmt, int index, string value, int bytes, IntPtr destructor);
        [DllImport(Library, CallingConvention=C)] private static extern int sqlite3_bind_int64(IntPtr stmt, int index, long value);
        [DllImport(Library, CallingConvention=C)] private static extern int sqlite3_step(IntPtr stmt);
        [DllImport(Library, CallingConvention=C)] private static extern IntPtr sqlite3_column_text16(IntPtr stmt, int col);
        [DllImport(Library, CallingConvention=C)] private static extern int sqlite3_column_count(IntPtr stmt);
        [DllImport(Library, CallingConvention=C)] private static extern int sqlite3_finalize(IntPtr stmt);
        [DllImport(Library, CallingConvention=C)] private static extern int sqlite3_changes(IntPtr db);

        internal Sqlite(string path)
        {
            try
            {
                Check(sqlite3_open16(path, out db));
                Exec("PRAGMA busy_timeout=5000");
                Exec("PRAGMA cache_size=-8192");
            }
            catch { Dispose(); throw; }
        }

        private void Check(int code)
        {
            if (code != 0) throw new IOException(db == IntPtr.Zero ? "无法打开本地索引" : Marshal.PtrToStringUni(sqlite3_errmsg16(db)));
        }

        internal IEnumerable<string[]> Rows(string sql, params object[] args)
        {
            IntPtr stmt;
            Check(sqlite3_prepare16_v2(db, sql, -1, out stmt, IntPtr.Zero));
            try
            {
                for (int i = 0; i < args.Length; i++)
                {
                    string text = args[i] as string;
                    if (text != null) Check(sqlite3_bind_text16(stmt, i+1, text, text.Length*2, new IntPtr(-1)));
                    else Check(sqlite3_bind_int64(stmt, i+1, Convert.ToInt64(args[i],CultureInfo.InvariantCulture)));
                }
                int code;
                while ((code=sqlite3_step(stmt)) == 100)
                {
                    string[] row = new string[sqlite3_column_count(stmt)];
                    for (int i = 0; i < row.Length; i++) row[i] = Marshal.PtrToStringUni(sqlite3_column_text16(stmt,i)) ?? "";
                    yield return row;
                }
                if (code != 101) Check(code);
            }
            finally { sqlite3_finalize(stmt); }
        }

        internal void Interrupt() { sqlite3_interrupt(db); }
        internal int Exec(string sql, params object[] args)
        {
            foreach (var row in Rows(sql,args)) { }
            return sqlite3_changes(db);
        }

        internal void Transaction(Action action)
        {
            Exec("BEGIN IMMEDIATE");
            try { action(); Exec("COMMIT"); }
            catch { Exec("ROLLBACK"); throw; }
        }

        public void Dispose()
        {
            if (db != IntPtr.Zero) sqlite3_close_v2(db);
            db = IntPtr.Zero;
        }
    }
}
