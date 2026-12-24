using System;
using System.Drawing;
using System.Drawing.Drawing2D;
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
        private const int WmDpiChanged=0x02e0;
        private int edge, radius, dpi=96;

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

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            using (var graphics=CreateGraphics()) dpi=(int)Math.Round(graphics.DpiX);
            UpdateEdge();
        }

        protected override void OnControlAdded(ControlEventArgs e)
        {
            base.OnControlAdded(e);
            // The loading cover and the WebView are both docked to the client area.
            e.Control.Region=Rounded(DisplayRectangle.Size,radius-edge);
        }

        private void UpdateEdge()
        {
            if (WindowState==FormWindowState.Minimized) return;
            bool full=WindowState==FormWindowState.Maximized;
            edge=full?0:resizable?(4*dpi+48)/96:1;
            radius=full?0:(10*dpi+48)/96;
            Padding=new Padding(edge);
            if (!IsHandleCreated) return;
            Region=Rounded(Size,radius);
            foreach (Control child in Controls) child.Region=Rounded(DisplayRectangle.Size,radius-edge);
        }

        // Clip both HWNDs so the inset around the WebView follows the outer curve.
        internal static Region Rounded(Size size,int radius)
        {
            int w=size.Width,h=size.Height;
            int d=Math.Min(2*radius,Math.Min(w,h));
            if (d<=0) return null;
            using (var path=new GraphicsPath())
            {
                path.AddArc(0,0,d,d,180,90);
                path.AddArc(w-d,0,d,d,270,90);
                path.AddArc(w-d,h-d,d,d,0,90);
                path.AddArc(0,h-d,d,d,90,90);
                path.CloseFigure();
                return new Region(path);
            }
        }

        internal static int BorderAt(Point p,Size size,int width)
        {
            bool left=p.X<width, right=p.X>=size.Width-width;
            int grip=width*3;
            if (p.Y<width || ((left||right) && p.Y<grip)) return p.X<grip?13:p.X>=size.Width-grip?14:12;
            if (p.Y>=size.Height-width || ((left||right) && p.Y>=size.Height-grip)) return p.X<grip?16:p.X>=size.Width-grip?17:15;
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
            if (m.Msg==WmDpiChanged)
            {
                dpi=(int)(m.WParam.ToInt64()&0xffff);
                UpdateEdge();
            }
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
