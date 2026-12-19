using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using OfficeTabsLite;
using Excel = Microsoft.Office.Interop.Excel;

class ExcelSmoke
{
    static void Check(bool ok, string test)
    {
        if (!ok) throw new Exception(test);
        Console.WriteLine("PASS " + test);
    }

    [STAThread]
    static int Main()
    {
        int result = Run();
        // Allow temporary automation proxies to release before the STA exits.
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        GC.WaitForPendingFinalizers();
        return result;
    }

    static int Run()
    {
        var before = new HashSet<int>();
        foreach (Process p in Process.GetProcessesByName("EXCEL")) before.Add(p.Id);
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        uint pid;
        Native.GetWindowThreadProcessId(new IntPtr((int)app.Hwnd),out pid);
        Check(pid != 0 && !before.Contains((int)pid) && !app.Visible && app.Workbooks.Count == 0,
              "isolated Excel " + pid);
        var books = new List<object>();
        var host = new Connect();
        Array args = null;
        try
        {
            app.Visible = true;
            host.OnConnection((object)app,0,null,ref args);
            string dir = Directory.CreateDirectory(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
                Guid.NewGuid().ToString())).FullName;
            dynamic a = app.Workbooks.Add();
            books.Add(a);
            a.SaveAs(Path.Combine(dir,"First.xlsx"),51);
            dynamic b = app.Workbooks.Add();
            books.Add(b);
            string path = Path.Combine(dir,"Second.xlsx");
            b.SaveAs(path,51);
            string ka = host.KeyOf((object)a.Windows[1]), kb = host.KeyOf((object)b.Windows[1]);
            Check(ka != null && kb != null && ka != kb && host.GetDocCount(null)==2, "two distinct windows");
            for (int i=0; i<20; i++)
            {
                string key = i%2==0 ? ka : kb;
                host.ActivateTab(key);
                if (host.KeyOf((object)app.ActiveWindow) != key) throw new Exception("wrong window");
            }
            Console.WriteLine("PASS 20 Excel switches");
            host.GetDocCount(null);
            string label = host.GetDocLabel(null,0);
            host.ActivateTab(ka);
            host.OnSelectDoc(null,null,0);
            Check(app.ActiveWindow.Caption == label, "ribbon selection after Excel reordered windows");
            a.Worksheets[1].Range["A1"].Value2 = 123;
            b.Worksheets[1].Range["A1"].Value2 = 456;
            host.SaveTab(ka);
            Check(a.Saved && !b.Saved, "save only requested workbook");
            host.SaveAll();
            Check(b.Saved, "save all");
            object extra = a.NewWindow();
            string kc = host.KeyOf(extra);
            a.Save();
            Check(host.GetDocCount(null)==3 && ka!=kc, "two views of first workbook");
            host.CloseTab(kc);
            Console.WriteLine("Remaining workbooks: " + app.Workbooks.Count + ", windows: " + app.Windows.Count);
            Check(app.Workbooks.Count==2 && a.Windows.Count==1 && host.KeyOf((object)a.Windows[1])==ka,
                  "close only extra view");
            a.Save();
            var events = (Excel.AppEvents_Event)app;
            bool vetoed = false;
            Excel.AppEvents_WorkbookBeforeCloseEventHandler veto =
                delegate(Excel.Workbook book, ref bool cancel) { vetoed = true; cancel = true; };
            events.WorkbookBeforeClose += veto;
            try { host.CloseTabs(new List<string> {kb, ka}); }
            finally { events.WorkbookBeforeClose -= veto; }
            Check(vetoed && app.Workbooks.Count == 2 && app.ActiveWorkbook.FullName == path,
                  "Excel BeforeClose cancellation stops batch");
            host.CloseTab(kb);
            Check(app.Workbooks.Count==1 && app.ActiveWorkbook.FullName==a.FullName, "close intended workbook");
            b = app.Workbooks.Open(path);
            books.Add(b);
            Check(b.Worksheets[1].Range["A1"].Value2==456, "saved cell survives reopen");
            kb = host.KeyOf((object)b.Windows[1]);
            host.RenameFile(kb, "Renamed");
            string renamed = Path.Combine(dir,"Renamed.xlsx");
            Check(File.Exists(renamed) && !File.Exists(path) && b.FullName == renamed &&
                  b.Worksheets[1].Range["A1"].Value2 == 456, "rename preserves cells");
            dynamic hidden = app.Workbooks.Add();
            books.Add(hidden);
            hidden.SaveAs(Path.Combine(dir,"Hidden.xlsx"),51);
            hidden.Windows[1].Visible=false;
            hidden.Worksheets[1].Range["A1"].Value2=789;
            Check(host.GetDocCount(null)==2, "exclude hidden workbook");
            host.SaveAll();
            Check(!hidden.Saved, "leave hidden edits untouched");
            hidden.Windows[1].Visible = true;
            Check(host.GetDocCount(null)==3, "unhide restores workbook to list");
            hidden.Windows[1].Visible = false;
            var keys = new List<string> {ka,host.KeyOf((object)b.Windows[1])};
            host.CloseTabs(keys);
            Check(app.Workbooks.Count==1 && !hidden.Windows[1].Visible, "batch close preserves hidden workbook");
            return 0;
        }
        catch(Exception e) { Console.Error.WriteLine(e); return 1; }
        finally
        {
            host.OnBeginShutdown(ref args);
            host.OnDisconnection(0,ref args);
            foreach (object book in books)
                try { ((dynamic)book).Close(false); } catch { }
            Console.WriteLine("Cleanup remaining workbooks: " + app.Workbooks.Count);
            if (app.Workbooks.Count==0)
            {
                app.Visible = false;
                app.Quit();
                System.Runtime.InteropServices.Marshal.FinalReleaseComObject((object)app);
                Console.WriteLine("Quit returned");
            }
        }
    }
}
