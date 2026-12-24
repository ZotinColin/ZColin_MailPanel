using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace ZColin.MailPanel
{
    // A WebView owns the caption. Keep Windows' move/resize loop and monitor work area.
    internal class PanelFrame : Form
    {
        private const int ResizeFrame=0x40000, SystemMenu=0x80000, MinButton=0x20000, MaxButton=0x10000;
        private const int NcCalcSize=0x83, NcHitTest=0x84, GetMinMaxInfo=0x24, NcLeftDown=0xA1;
        private const int Caption=2;
        private readonly bool resizable;
        private int edge;

        [StructLayout(LayoutKind.Sequential)]
        private struct Limits { public Point reserved, size, position, minimum, maximum; }

        [DllImport("user32.dll")] private static extern bool ReleaseCapture();
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam);

        internal PanelFrame(bool canResize)
        {
            resizable=canResize;
            FormBorderStyle=FormBorderStyle.None;
            ShowInTaskbar=false;
            ShowIcon=false;
            MaximizeBox=canResize;
            AutoScaleMode=AutoScaleMode.Dpi;
            AutoScaleDimensions=new SizeF(96,96);
            BackColor=Color.FromArgb(208,216,228);
            ClientSize=canResize ? new Size(1136,752) : new Size(468,442);
            MinimumSize=canResize ? new Size(640,480) : new Size(350,332);
            UpdateEdge();
        }

        protected override CreateParams CreateParams
        {
            get
            {
                var p=base.CreateParams;
                p.Style|=SystemMenu|MinButton;
                if (resizable) p.Style|=ResizeFrame|MaxButton;
                return p;
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateEdge();
        }

        private void UpdateEdge()
        {
            edge=WindowState==FormWindowState.Maximized?0:resizable?4:1;
            Padding=new Padding(edge);
        }

        internal static int BorderAt(Point p,Size size,int width)
        {
            bool left=p.X<width, right=p.X>=size.Width-width;
            if (p.Y<width) return left?13:right?14:12;
            if (p.Y>=size.Height-width) return left?16:right?17:15;
            return left?10:right?11:1;
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg==NcCalcSize) { m.Result=IntPtr.Zero; return; }
            if (m.Msg==NcHitTest && resizable && edge>0)
            {
                var screen=new Point(unchecked((int)m.LParam.ToInt64()));
                m.Result=(IntPtr)BorderAt(PointToClient(screen),ClientSize,edge);
                return;
            }
            base.WndProc(ref m);
            if (m.Msg==GetMinMaxInfo && resizable)
            {
                var monitor=Screen.FromHandle(m.HWnd);
                var work=monitor.WorkingArea;
                var limits=(Limits)Marshal.PtrToStructure(m.LParam,typeof(Limits));
                limits.position=new Point(work.X-monitor.Bounds.X,work.Y-monitor.Bounds.Y);
                limits.size=new Point(work.Width,work.Height);
                Marshal.StructureToPtr(limits,m.LParam,false);
            }
        }

        protected void CaptionAction(string command)
        {
            switch (command)
            {
                case "close": Close();break;
                case "minimize": WindowState=FormWindowState.Minimized;break;
                case "maximize":
                    if (resizable) WindowState=WindowState==FormWindowState.Maximized?
                        FormWindowState.Normal:FormWindowState.Maximized;
                    break;
                case "drag":
                    if (MouseButtons!=MouseButtons.Left) break;
                    Point pos=Cursor.Position;
                    ReleaseCapture();
                    SendMessage(Handle,NcLeftDown,(IntPtr)Caption,(IntPtr)((pos.Y<<16)|(pos.X&0xffff)));
                    break;
            }
        }
    }
}
