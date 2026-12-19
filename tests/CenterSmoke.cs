using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

class CenterSmoke
{
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
    static T Read<T>(Form form,string field)
    {
        return (T)form.GetType().GetField(field,BindingFlags.Instance|BindingFlags.NonPublic).GetValue(form);
    }
    static void Check(bool value,string test)
    {
        if (!value) throw new Exception(test);
        Console.WriteLine("PASS " + test);
    }

    [STAThread]
    static void Main()
    {
        SetProcessDPIAware();
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string dir=AppDomain.CurrentDomain.BaseDirectory;
        var asm=Assembly.LoadFrom(System.IO.Path.Combine(dir,"OfficeTabsLite-Center.exe"));
        using(var form=(Form)Activator.CreateInstance(asm.GetType("OfficeTabsLiteCenter.CenterForm")))
        {
            form.StartPosition=FormStartPosition.Manual;
            form.Location=new Point(-8000,-8000);
            form.ShowInTaskbar=false;
            form.Show();
            Application.DoEvents();
            var nav=Read<Button[]>(form,"_navItems");
            var pages=Read<Panel[]>(form,"_pages");
            var style=Read<RadioButton>(form,"_flat");
            foreach(var item in Read<CheckBox[]>(form,"_enable"))
            {
                if(!item.Enabled)continue;
                bool initial=item.Checked;
                item.GetType().GetMethod("OnClick",BindingFlags.Instance|BindingFlags.NonPublic).Invoke(item,new object[]{EventArgs.Empty});
                Check(item.Checked!=initial,item.Text + " switch");
            }
            for(int i=0;i<nav.Length;i++)
            {
                nav[i].PerformClick();
                Application.DoEvents();
                Check(pages[i].Visible,nav[i].Text);
                foreach(Control c in pages[i].Controls)
                    if(!pages[i].ClientRectangle.Contains(c.Bounds))throw new Exception("Clipped: "+c.Text);
                if(i==1)
                {
                    foreach(string name in new[]{"_trapezoid","_rounded","_flat"})
                    {
                        Read<RadioButton>(form,name).PerformClick();
                        using(var bitmap=new Bitmap(form.Width,form.Height))
                            form.DrawToBitmap(bitmap,new Rectangle(Point.Empty,bitmap.Size));
                    }
                    Check(style.Checked,"tab style selection");
                }
            }
            for(int step=0;step<60;step++)
            {
                int selected=(step*3)%nav.Length;
                nav[selected].PerformClick();
                nav[selected].PerformClick();
                Application.DoEvents();
                for(int i=0;i<pages.Length;i++)
                    if(pages[i].Visible!=(i==selected))throw new Exception("Wrong page after rapid switch");
            }
            Check(style.Checked,"60 rapid switches preserve selection and show only one page");
            form.CancelButton.PerformClick();
            Check(!form.Visible,"cancel without applying changes");
        }
    }
}
