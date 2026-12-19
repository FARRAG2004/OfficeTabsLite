// OfficeTabsLite Center - settings app for the Office Tabs Lite add-in.
// Turns the tabs on/off per Office app, picks the tab look (with a live preview using the
// add-in's own TabStrip control), and resets or repairs the add-in. Installed next to
// OfficeTabsLite.dll, whose TabsSettings class it shares.
//
// Build:
//   csc /target:winexe /out:OfficeTabsLite-Center.exe /win32icon:OfficeTabsLite.ico ^
//       /r:System.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll ^
//       /r:OfficeTabsLite.dll /resource:../assets/icon-256.png,Brand.png Glass.cs Center.cs

using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OfficeTabsLite;

[assembly: AssemblyTitle("Office Tabs Lite Center")]
[assembly: AssemblyProduct("Office Tabs Lite")]
[assembly: AssemblyVersion("2.10.2.0")]
[assembly: AssemblyFileVersion("2.10.2.0")]

namespace OfficeTabsLiteCenter
{
    internal static class Program
    {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();

        [STAThread]
        static void Main()
        {
            try { SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new CenterForm());
        }
    }

    internal class CenterForm : Form
    {
        const string Version = "2.10.2";
        static readonly Color Muted = Glass.Muted;
        readonly GlassButton[] _navItems;
        readonly Panel[] _pages;
        readonly CheckBox[] _enable = new CheckBox[3];
        readonly CheckBox[] _reset = new CheckBox[3];
        readonly RadioButton _rounded = new RadioButton(), _trapezoid = new RadioButton(), _flat = new RadioButton();
        readonly SwitchRow _group = new SwitchRow("",null), _icons = new SwitchRow("",null),
            _doubleClick = new SwitchRow("",null), _hideSingle = new SwitchRow("",null), _barBottom = new SwitchRow("",null);
        readonly TabStrip _preview = new TabStrip();
        readonly RadioButton _closeAsk = new RadioButton(), _closeFile = new RadioButton(), _closeAll = new RadioButton();
        readonly SwitchRow _restore = new SwitchRow("",null), _ctrlTab = new SwitchRow("",null), _wheel = new SwitchRow("",null);
        readonly Bitmap brand;

        public CenterForm()
        {
            SuspendLayout();
            AutoScaleDimensions = new SizeF(96F,96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Text = "Office Tabs Lite Center";
            Font = new Font("Segoe UI",10f);
            ForeColor=Glass.Ink;
            ClientSize = new Size(840,548);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            DoubleBuffered=true;
            BackColor=Color.AliceBlue;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            using(var file=typeof(CenterForm).Assembly.GetManifestResourceStream("Brand.png"))
            using(var img=Image.FromStream(file))brand=new Bitmap(img);
            Controls.Add(Logo(21,31,42));
            Controls.Add(Caption("Office Tabs Lite",72,38,12.5f,Glass.Ink,true));
            string[] names={"General","Appearance","Behavior","Advanced","About"};
            string[] glyphs={"\uE80F","\uE790","\uE765","\uE9E9","\uE946"};
            _navItems=new GlassButton[names.Length];
            for(int i=0;i<names.Length;i++)
            {
                int index=i;
                var item=new GlassButton { Text=names[i],Glyph=glyphs[i],Size=new Size(184,44),
                    Location=new Point(17,102+i*51),Font=new Font("Segoe UI Semibold",10.75f) };
                item.Click+=delegate{ShowPage(index);};
                Controls.Add(item); _navItems[i]=item;
            }
            Controls.Add(Caption("Version "+Version,28,494,9.25f,Glass.Ink,false));
            _pages=new[]{BuildGeneral(),BuildAppearance(),BuildBehavior(),BuildAdvanced(),BuildAbout()};
            foreach(Panel page in _pages) Controls.Add(page);
            var ok=MakeButton("OK",698,477,100,true);
            var apply=MakeButton("Apply",478,477,100,false);
            var cancel=MakeButton("Cancel",588,477,100,false);
            ok.Click+=delegate{if(ApplyChanges())Close();};
            apply.Click+=delegate{if(ApplyChanges())ShowSaved();};
            cancel.Click+=delegate{Close();};
            AcceptButton=ok; CancelButton=cancel;
            Controls.AddRange(new Control[]{apply,cancel,ok,_saved});
            _savedTimer.Tick+=delegate{_savedTimer.Stop();_saved.Visible=false;};
            ResumeLayout(true);
            LoadValues();
            ShowPage(0);
        }

        readonly Label _saved=new Label { Text="Changes saved",AutoSize=true,Visible=false,
            Location=new Point(250,486),BackColor=Color.Transparent,ForeColor=Color.FromArgb(10,104,90) };
        readonly Timer _savedTimer=new Timer { Interval=1800 };
        void ShowSaved(){_saved.Visible=true;_savedTimer.Stop();_savedTimer.Start();}

        protected override void OnLoad(EventArgs e)
        {
            BackgroundImage=Glass.Wallpaper(ClientSize);
            BackgroundImageLayout=ImageLayout.None;
            base.OnLoad(e);
        }
        protected override void Dispose(bool disposing)
        {
            if(disposing)
            {
                _savedTimer.Dispose();
                if(brand!=null)brand.Dispose();
                if(BackgroundImage!=null)BackgroundImage.Dispose();
            }
            base.Dispose(disposing);
        }

        PictureBox Logo(int x,int y,int size)
        {
            return new PictureBox {Image=brand,Location=new Point(x,y),Size=new Size(size,size),
                BackColor=Color.Transparent,SizeMode=PictureBoxSizeMode.Zoom};
        }

        [DllImport("user32.dll", CharSet=CharSet.Unicode)]
        static extern uint PrivateExtractIcons(string file,int index,int width,int height,
            out IntPtr icon,IntPtr ids,uint count,uint flags);
        [DllImport("user32.dll")] static extern bool DestroyIcon(IntPtr icon);

        static Image AppImage(int i)
        {
            string exe=new[]{"WINWORD.EXE","EXCEL.EXE","POWERPNT.EXE"}[i];
            foreach(string root in new[]{Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                      Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)})
                foreach(string dir in new[]{@"Microsoft Office\root\Office16",@"Microsoft Office\Office16",@"Microsoft Office\Office15"})
                {
                    try
                    {
                        string path=Path.Combine(root,dir,exe);
                        if(!File.Exists(path))continue;
                        IntPtr h;
                        if(PrivateExtractIcons(path,0,64,64,out h,IntPtr.Zero,1,0)==1 && h!=IntPtr.Zero)
                        {
                            try { using(var icon=Icon.FromHandle(h))return icon.ToBitmap(); }
                            finally { DestroyIcon(h); }
                        }
                        using(var icon=Icon.ExtractAssociatedIcon(path))return icon.ToBitmap();
                    }
                    catch { }
                }
            return null;
        }

        Panel BuildGeneral()
        {
            var p=NewPage("General");
            AddNote(p,"Choose which Office apps show document tabs.",62);
            for(int i=0;i<3;i++)
            {
                _enable[i]=new SwitchRow("Microsoft "+TabsSettings.Apps[i],AppImage(i))
                {
                    Location=new Point(28,109+i*89),Size=new Size(548,76),
                    Font=new Font("Segoe UI Semibold",12f)
                };
                p.Controls.Add(_enable[i]);
            }
            var info=new Label {Text="\uE946",Location=new Point(29,389),AutoSize=true,
                BackColor=Color.Transparent,ForeColor=Glass.Blue,Font=new Font("Segoe MDL2 Assets",12f)};
            p.Controls.Add(info);
            p.Controls.Add(Caption("Restart each app to apply changes.",56,387,10f,Muted,false));
            return p;
        }

        static void PlaceSwitch(Panel p,SwitchRow item,string text,int y)
        {
            item.Text=text;
            item.Location=new Point(30,y);
            item.Size=new Size(542,30);
            p.Controls.Add(item);
        }

        Panel BuildAppearance()
        {
            Panel p=NewPage("Appearance");
            AddSection(p,"Tab style",68);
            _rounded.Text="Rounded"; _trapezoid.Text="Trapezoid"; _flat.Text="Flat";
            var choices=new[]{_rounded,_trapezoid,_flat};
            for(int i=0;i<choices.Length;i++)
            {
                choices[i].AutoSize=true;
                choices[i].Location=new Point(31+i*153,100);
                choices[i].CheckedChanged+=delegate{UpdatePreview();};
                p.Controls.Add(choices[i]);
            }
            var frame=new Panel {Location=new Point(30,137),Size=new Size(542,36)};
            _preview.Dock=DockStyle.Fill;
            frame.Controls.Add(_preview);
            p.Controls.Add(frame);
            AddNote(p,"Select a tab to preview the active style.",181);
            AddSection(p,"Display options",217);
            PlaceSwitch(p,_group,"Group files under one taskbar button",247);
            PlaceSwitch(p,_icons,"Show file icons",281);
            PlaceSwitch(p,_doubleClick,"Double-click empty space to open a new file",315);
            PlaceSwitch(p,_hideSingle,"Hide the bar when only one file is open",349);
            PlaceSwitch(p,_barBottom,"Place tabs below the document",383);
            _icons.CheckedChanged+=delegate{UpdatePreview();};
            return p;
        }

        Panel BuildBehavior()
        {
            Panel p=NewPage("Behavior");
            AddSection(p,"When closing a window with several files open",74);
            _closeAsk.Text="Ask me each time";
            _closeFile.Text="Close only the current file";
            _closeAll.Text="Close all files";
            var choices=new[]{_closeAsk,_closeFile,_closeAll};
            for(int i=0;i<choices.Length;i++)
            {
                choices[i].AutoSize=true;
                choices[i].Location=new Point(31,112+i*32);
                p.Controls.Add(choices[i]);
            }
            AddSection(p,"Startup",220);
            PlaceSwitch(p,_restore,"Reopen files from the previous session",251);
            AddSection(p,"Keyboard and mouse",302);
            PlaceSwitch(p,_ctrlTab,"Switch tabs with Ctrl+Tab and Ctrl+Shift+Tab",335);
            PlaceSwitch(p,_wheel,"Switch tabs with the mouse wheel over the bar",373);
            return p;
        }

        Panel BuildAdvanced()
        {
            Panel p=NewPage("Advanced");
            AddSection(p,"Reset configuration",75);
            AddNote(p,"Re-enable tabs and clear Office’s add-in disable records for selected apps.",112);
            for(int i=0;i<3;i++)
            {
                _reset[i]=new CheckBox {Text="Reset "+TabsSettings.Apps[i],AutoSize=true,Location=new Point(31,154+i*33)};
                p.Controls.Add(_reset[i]);
            }
            AddSection(p,"Repair installation",277);
            AddNote(p,"Reinstall the add-in and enable tabs in all three Office apps.",314);
            var repair=MakeButton("Repair Office Tabs Lite…",30,358,211,false);
            repair.Click+=delegate{Repair();};
            p.Controls.Add(repair);
            return p;
        }

        Panel BuildAbout()
        {
            Panel p=NewPage("About");
            p.Controls.Add(Logo(30,87,80));
            p.Controls.Add(Caption("Office Tabs Lite",126,96,17f,Glass.Ink,true));
            p.Controls.Add(Caption("Version "+Version,128,134,10f,Muted,false));
            AddSection(p,"Using tabs",204);
            AddNote(p,"Click a tab to switch files. Middle-click to close a tab.",244);
            AddNote(p,"Select + to create a file. Right-click a tab for more actions.",279);
            AddNote(p,"Use Ctrl+Tab to move forward and Ctrl+Shift+Tab to go back.",314);
            AddNote(p,"Independent project. Not affiliated with Microsoft or ExtendOffice.",390);
            return p;
        }

        // ---------- values ----------
        void LoadValues()
        {
            for (int i = 0; i < 3; i++)
            {
                bool? on = TabsSettings.IsEnabledFor(TabsSettings.Apps[i]);
                _enable[i].Checked = on == true;
                _enable[i].Enabled = on.HasValue;
                _reset[i].Enabled = on.HasValue;
                if (!on.HasValue) _enable[i].Text += "  (not installed)";
            }
            TabsSettings s = TabsSettings.Load();
            _rounded.Checked = s.Style == TabStyle.Rounded;
            _trapezoid.Checked = s.Style == TabStyle.Trapezoid;
            _flat.Checked = s.Style == TabStyle.Flat;
            _group.Checked = s.GroupTaskbar;
            _icons.Checked = s.ShowIcons;
            _doubleClick.Checked = s.NewOnDoubleClick;
            _hideSingle.Checked = s.HideSingleTab;
            _barBottom.Checked = s.Position == BarPosition.Bottom;
            _closeAsk.Checked = s.WindowClose == CloseAction.Ask;
            _closeFile.Checked = s.WindowClose == CloseAction.CloseFile;
            _closeAll.Checked = s.WindowClose == CloseAction.CloseAll;
            _restore.Checked = s.RestoreSession;
            _ctrlTab.Checked = s.CtrlTab;
            _wheel.Checked = s.WheelSwitch;
            UpdatePreview();
        }

        TabStyle SelectedStyle()
        {
            if (_trapezoid.Checked) return TabStyle.Trapezoid;
            if (_flat.Checked) return TabStyle.Flat;
            return TabStyle.Rounded;
        }

        void UpdatePreview()
        {
            _preview.ShowPreview(SelectedStyle().ToString(), _icons.Checked);
        }

        bool ApplyChanges()
        {
            try
            {
                var s = new TabsSettings();
                s.Style = SelectedStyle();
                s.GroupTaskbar = _group.Checked;
                s.ShowIcons = _icons.Checked;
                s.NewOnDoubleClick = _doubleClick.Checked;
                s.HideSingleTab = _hideSingle.Checked;
                s.Position = _barBottom.Checked ? BarPosition.Bottom : BarPosition.Top;
                s.WindowClose = _closeFile.Checked ? CloseAction.CloseFile
                              : _closeAll.Checked ? CloseAction.CloseAll : CloseAction.Ask;
                s.RestoreSession = _restore.Checked;
                s.CtrlTab = _ctrlTab.Checked;
                s.WheelSwitch = _wheel.Checked;
                s.Save();

                string resetDone = "";
                for (int i = 0; i < 3; i++)
                {
                    string app = TabsSettings.Apps[i];
                    if (_reset[i].Checked)
                    {
                        TabsSettings.ResetApp(app);
                        _reset[i].Checked = false;
                        _enable[i].Checked = true;
                        resetDone += (resetDone.Length > 0 ? ", " : "") + app;
                    }
                    if (_enable[i].Enabled) TabsSettings.SetEnabledFor(app, _enable[i].Checked);
                }
                if (resetDone.Length > 0)
                    MessageBox.Show(this, "Configuration reset for: " + resetDone + ".\nRestart that app to load the tabs again.",
                                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Could not save the settings:\n\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        // Re-runs the installed setup in repair mode (re-extracts and re-registers the add-in).
        void Repair()
        {
            string setup = Path.Combine(Path.GetDirectoryName(Application.StartupPath), "OfficeTabsLite-Setup.exe");
            if (!File.Exists(setup))
            {
                MessageBox.Show(this, "The installer was not found next to the program:\n" + setup +
                                "\n\nRun OfficeTabsLite-Setup.exe again to repair.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            try
            {
                using (Process p = Process.Start(setup, "/repair")) p.WaitForExit();
                LoadValues();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Repair failed:\n\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ---------- helpers ----------
        // DoubleBuffered only covers a form's own drawing. Compose child
        // controls too so the user sees a complete page in one paint pass.
        // This style is limited to the standalone Center, never Office windows.
        protected override CreateParams CreateParams
        {
            get
            {
                const int WS_EX_COMPOSITED = 0x02000000;
                var cp = base.CreateParams;
                cp.ExStyle |= WS_EX_COMPOSITED;
                return cp;
            }
        }

        [DllImport("user32.dll")]
        static extern IntPtr SendMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")]
        static extern bool RedrawWindow(IntPtr window, IntPtr rect, IntPtr region, uint flags);

        int _currentPage = -1;
        void ShowPage(int index)
        {
            if (index == _currentPage) return;
            int previous = _currentPage;
            const int WM_SETREDRAW = 0x000B;
            bool batch = IsHandleCreated && Visible && previous >= 0;
            if (batch) SendMessage(Handle, WM_SETREDRAW, IntPtr.Zero, IntPtr.Zero);
            SuspendLayout();
            try
            {
                // Keep the previous page covering the background until its
                // replacement has been created, laid out and brought forward.
                _pages[index].Visible = true;
                _pages[index].BringToFront();
                if (previous >= 0)
                {
                    _pages[previous].Visible = false;
                    _navItems[previous].Selected = false;
                    _navItems[previous].Invalidate();
                }
                _currentPage = index;
                _navItems[index].Selected = true;
                _navItems[index].Invalidate();
            }
            finally
            {
                try { ResumeLayout(true); }
                finally
                {
                    if (batch && IsHandleCreated)
                    {
                        SendMessage(Handle, WM_SETREDRAW, new IntPtr(1), IntPtr.Zero);
                        // RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW
                        RedrawWindow(Handle, IntPtr.Zero, IntPtr.Zero, 0x0185);
                    }
                }
            }
        }

        static Label Caption(string text,int x,int y,float size,Color color,bool bold)
        {
            return new Label {Text=text,Location=new Point(x,y),AutoSize=true,BackColor=Color.Transparent,
                ForeColor=color,Font=new Font(bold?"Segoe UI Semibold":"Segoe UI",size),UseMnemonic=false};
        }

        Panel NewPage(string title)
        {
            var p=new SettingsPage {Location=new Point(218,16),Size=new Size(605,443),Visible=false};
            p.Controls.Add(Caption(title,25,16,20f,Glass.Ink,true));
            return p;
        }

        static void AddSection(Panel p,string text,int y)
        {
            p.Controls.Add(Caption(text,27,y,11.5f,Glass.Ink,true));
        }
        static void AddNote(Panel p,string text,int y)
        {
            p.Controls.Add(Caption(text,28,y,10f,Muted,false));
        }
        static Button MakeButton(string text,int x,int y,int width,bool primary)
        {
            return new GlassButton {Text=text,Location=new Point(x,y),Size=new Size(width,38),
                Font=new Font("Segoe UI Semibold",10f),Primary=primary};
        }
    }
}
