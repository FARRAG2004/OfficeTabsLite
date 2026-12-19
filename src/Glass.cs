using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace OfficeTabsLiteCenter
{
    internal static class Glass
    {
        internal static readonly Color Ink = Color.FromArgb(23, 40, 80);
        internal static readonly Color Muted = Color.FromArgb(69, 88, 121);
        internal static readonly Color Blue = Color.FromArgb(32, 87, 219);
        // ButtonBase can skip the background pass with owner drawing. Initialize
        // the entire buffer, including rounded corners, on every real repaint.
        internal static void PaintBase(Control control, Graphics g)
        {
            Form form = control.FindForm();
            g.Clear(Color.AliceBlue);
            if (form == null || form.BackgroundImage == null) return;
            Point offset = form.PointToClient(control.PointToScreen(Point.Empty));
            g.DrawImage(form.BackgroundImage, control.ClientRectangle,
                new Rectangle(offset,control.ClientSize), GraphicsUnit.Pixel);
        }

        internal static GraphicsPath Round(RectangleF r, float radius)
        {
            var path = new GraphicsPath();
            float d = Math.Min(2 * radius, Math.Min(r.Width, r.Height));
            path.AddArc(r.Left, r.Top, d,d,180,90);
            path.AddArc(r.Right-d,r.Top,d,d,270,90);
            path.AddArc(r.Right-d,r.Bottom-d,d,d,0,90);
            path.AddArc(r.Left,r.Bottom-d,d,d,90,90);
            path.CloseFigure();
            return path;
        }

        internal static void Surface(Graphics g, RectangleF r, float radius, Color start, Color end, Color edge)
        {
            using (var path = Round(r,radius))
            using (var brush = new LinearGradientBrush(r,start,end,70f))
            using (var line = new Pen(edge))
            {
                brush.WrapMode = WrapMode.TileFlipXY;
                g.FillPath(brush,path);
                g.DrawPath(line,path);
            }
        }

        static void Glow(Graphics g, int x, int y, int radius, Color color)
        {
            using (var path = new GraphicsPath())
            {
                path.AddEllipse(x-radius,y-radius,radius*2,radius*2);
                using (var b = new PathGradientBrush(path))
                {
                    b.CenterColor = color;
                    b.SurroundColors = new[] { Color.FromArgb(0,color) };
                    g.FillPath(b,path);
                }
            }
        }

        // Paint the frosted surface once at the display resolution. No desktop
        // capture, native blur dependency or continuous composition in Office.
        internal static Bitmap Wallpaper(Size size)
        {
            var bmp = new Bitmap(size.Width,size.Height);
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.ScaleTransform(size.Width/840f,size.Height/548f);
                g.Clear(Color.FromArgb(220,232,255));
                Glow(g,38,36,370,Color.FromArgb(204,252,255));
                Glow(g,690,48,420,Color.FromArgb(155,232,254));
                Glow(g,222,508,360,Color.FromArgb(156,165,255));
                Glow(g,832,532,380,Color.FromArgb(213,181,255));
                for (int i=0;i<3;i++)
                {
                    using (var wave = new GraphicsPath())
                    using (var rim = new Pen(Color.FromArgb(142,Color.White),1.4f))
                    using (var fill = new LinearGradientBrush(new Rectangle(0,300,450,300),
                        new[]{Color.FromArgb(105,54,200,255),Color.FromArgb(130,92,109,255),Color.FromArgb(160,68,210,245)}[i],
                        Color.FromArgb(18,255,255,255),40))
                    {
                        wave.AddBezier(-20,345+68*i,134,520+36*i,172,244+100*i,460,380+58*i);
                        wave.AddBezier(460,380+58*i,640,475+55*i,700,342+44*i,870,391+46*i);
                        wave.AddLine(870,610,-20,610);
                        fill.WrapMode=WrapMode.TileFlipXY;
                        wave.CloseFigure();
                        g.FillPath(fill,wave);
                        g.DrawPath(rim,wave);
                    }
                }
                for (int i=7;i>0;i--)
                    Surface(g,new RectangleF(220-i,18-i,602+2*i,514+2*i),19+i,
                        Color.FromArgb(3,38,65,139),Color.FromArgb(4,38,65,139),Color.Transparent);
                Surface(g,new RectangleF(218,16,605,515),20,Color.FromArgb(219,255,255,255),
                    Color.FromArgb(177,248,251,255),Color.White);
                using (var line = new Pen(Color.FromArgb(42,60,95,157)))
                    g.DrawLine(line,244,461,797,461);
            }
            return bmp;
        }
    }

    // Copy only the requested portion of the cached glass wallpaper. Transparent
    // labels can ask for a small slice without repainting the whole form.
    internal sealed class SettingsPage : Panel
    {
        protected override void OnPaintBackground(PaintEventArgs e)
        {
            Image image = Parent == null ? null : Parent.BackgroundImage;
            if (image == null) { base.OnPaintBackground(e); return; }
            Rectangle clip = Rectangle.Intersect(ClientRectangle, e.ClipRectangle);
            if (clip.Width <= 0 || clip.Height <= 0) return;
            Rectangle source = clip;
            source.Offset(Left, Top);
            e.Graphics.DrawImage(image, clip, source, GraphicsUnit.Pixel);
        }
    }

    internal sealed class GlassButton : Button
    {
        internal bool Primary, Selected;
        internal string Glyph;
        bool hover, down;
        public GlassButton()
        {
            FlatStyle=FlatStyle.Flat;
            FlatAppearance.BorderSize=0;
            UseVisualStyleBackColor=false;
            BackColor=Color.AliceBlue;
            Cursor=Cursors.Hand;
            SetStyle(ControlStyles.UserPaint|ControlStyles.Opaque|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);
        }
        protected override void OnMouseEnter(EventArgs e){base.OnMouseEnter(e);hover=true;Invalidate();}
        protected override void OnMouseLeave(EventArgs e){base.OnMouseLeave(e);hover=down=false;Invalidate();}
        protected override void OnMouseDown(MouseEventArgs e){base.OnMouseDown(e);down=true;Invalidate();}
        protected override void OnMouseUp(MouseEventArgs e){base.OnMouseUp(e);down=false;Invalidate();}
        protected override void OnPaint(PaintEventArgs e)
        {
            var g=e.Graphics;
            Glass.PaintBase(this,g);
            g.SmoothingMode=SmoothingMode.AntiAlias;
            float s=g.DpiX/96f;
            bool nav=Glyph!=null;
            var r=new RectangleF(1,1,Width-3,Height-3);
            if (Primary)
                Glass.Surface(g,r,10*s,hover?Color.FromArgb(34,102,240):Color.FromArgb(54,123,255),
                    down?Color.MidnightBlue:Color.FromArgb(42,71,210),Glass.Blue);
            else if (!nav || Selected || hover)
                Glass.Surface(g,r,11*s,Color.FromArgb(Selected?248:200,Color.White),
                    Color.FromArgb(down?100:hover?226:156,Color.White),nav?Color.White:Color.FromArgb(195,210,235));
            Color ink=Primary?Color.White:Selected?Glass.Blue:Glass.Ink;
            var bounds=ClientRectangle;
            if(nav)
            {
                using(var font=new Font("Segoe MDL2 Assets",13f))
                    TextRenderer.DrawText(g,Glyph,font,new Rectangle(0,0,(int)(50*s),Height),ink,
                        TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter);
                bounds.X=(int)(47*s);bounds.Width-=bounds.X;
            }
            TextRenderer.DrawText(g,Text,Font,bounds,ink,TextFormatFlags.VerticalCenter|
                (nav?TextFormatFlags.Left:TextFormatFlags.HorizontalCenter)|TextFormatFlags.NoPrefix);
            if(Focused && ShowFocusCues)ControlPaint.DrawFocusRectangle(g,Rectangle.Inflate(ClientRectangle,-5,-5));
        }
    }

    internal sealed class SwitchRow : CheckBox
    {
        readonly Image logo;
        bool hover;
        internal SwitchRow(string label,Image icon)
        {
            Text=label; logo=icon;
            AutoSize=false; BackColor=Color.AliceBlue;
            Cursor=Cursors.Hand;
            SetStyle(ControlStyles.UserPaint|ControlStyles.Opaque|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);
        }
        protected override void Dispose(bool disposing)
        {
            if(disposing && logo!=null)logo.Dispose();
            base.Dispose(disposing);
        }
        protected override void OnMouseEnter(EventArgs e){base.OnMouseEnter(e);hover=true;Invalidate();}
        protected override void OnMouseLeave(EventArgs e){base.OnMouseLeave(e);hover=false;Invalidate();}
        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g=e.Graphics;
            Glass.PaintBase(this,g);
            g.SmoothingMode=SmoothingMode.AntiAlias;
            float s=g.DpiX/96f;
            bool card=Height>55*s;
            if(card)
            {
                Glass.Surface(g,new RectangleF(1,2,Width-3,Height-3),14*s,
                    Color.FromArgb(19,46,78,160),Color.FromArgb(20,66,88,162),Color.Transparent);
                Glass.Surface(g,new RectangleF(1,0,Width-3,Height-4),14*s,Color.White,
                    Color.FromArgb(hover?246:186,248,252,255),hover?Color.FromArgb(117,168,255):Color.White);
                if(logo!=null)
                {
                    g.InterpolationMode=InterpolationMode.HighQualityBicubic;
                    g.DrawImage(logo,19*s,(Height-36*s)/2-1,36*s,36*s);
                }
            }
            int start=card?(int)((logo!=null?70:20)*s):0;
            int right=Width-(int)((card?65:38)*s);
            var text=new Rectangle(start,0,right-start-(int)(8*s),Height-2);
            TextRenderer.DrawText(g,Text,Font,text,Enabled?Glass.Ink:Glass.Muted,
                TextFormatFlags.Left|TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix);
            float h=(card?24:19)*s;
            float w=(card?45:36)*s;
            float y=(Height-h)/2-1;
            bool on=Enabled&&Checked;
            var track=new RectangleF(right,y,w,h);
            Glass.Surface(g,track,h/2,on?Color.FromArgb(53,140,255):Color.FromArgb(144,161,190),
                on?Glass.Blue:Color.FromArgb(124,143,174),Color.Transparent);
            float inset=3*s;
            g.FillEllipse(Brushes.White,right+inset+(on?w-h:0),y+inset,h-2*inset,h-2*inset);
            if(Focused && ShowFocusCues)ControlPaint.DrawFocusRectangle(g,Rectangle.Inflate(ClientRectangle,-5,-5));
        }
    }
}
