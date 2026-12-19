using System;
using System.Diagnostics;
using System.IO;
using OfficeTabsLite;

class PowerPointSmoke
{
    static void Check(bool ok, string test)
    {
        if (!ok) throw new Exception(test);
        Console.WriteLine("PASS " + test);
    }

    static void Cleanup(object item)
    {
        if (item == null) return;
        try
        {
            dynamic p = item;
            if (p.Slides.Count == 0 && (int)p.Saved == -1) p.Close();
        }
        catch { } // May already have been closed by the test.
    }

    [STAThread]
    static int Main()
    {
        if (Process.GetProcessesByName("POWERPNT").Length != 0)
        {
            Console.WriteLine("PowerPoint already running, skipped");
            return 2;
        }
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
        object first = null, second = null;
        Connect host = null;
        Array args = null;
        try
        {
            Check(app.Presentations.Count == 0, "private empty PowerPoint instance");
            first = app.Presentations.Add(-1);
            second = app.Presentations.Add(-1);
            var processes = Process.GetProcessesByName("POWERPNT");
            Check(processes.Length == 1, "one PowerPoint process");
            host = new Connect((uint)processes[0].Id);
            host.OnConnection((object)app, 0, null, ref args);
            dynamic a = first, b = second;
            object wa = a.Windows[1], wb = b.Windows[1];
            string ka = host.KeyOf(wa), kb = host.KeyOf(wb);
            Console.WriteLine("Keys: " + ka + " / " + kb);
            Check(ka != null && kb != null && ka != kb, "distinct native frames");
            string folder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, Guid.NewGuid().ToString());
            string pathA = Path.Combine(Directory.CreateDirectory(Path.Combine(folder,"A")).FullName,"Same.pptx");
            string pathB = Path.Combine(Directory.CreateDirectory(Path.Combine(folder,"B")).FullName,"Same.pptx");
            a.SaveAs(pathA,24);
            b.SaveAs(pathB,24);
            Check(a.Windows[1].Caption == b.Windows[1].Caption, "identical captions in separate folders");
            // Discard mappings learned before the files had identical captions.
            host.OnDisconnection(0,ref args);
            host = new Connect((uint)processes[0].Id);
            host.OnConnection((object)app,0,null,ref args);
            Check(host.KeyOf(wa) == ka && host.KeyOf(wb) == kb, "resolve identical captions with empty cache");
            for (int i = 0; i < 20; i++)
            {
                string key = i % 2 == 0 ? ka : kb;
                host.ActivateTab(key);
                if ((string)app.ActivePresentation.FullName != (i % 2 == 0 ? pathA : pathB)
                    || host.KeyOf((object)app.ActiveWindow) != key)
                    throw new Exception("wrong presentation at switch " + i);
            }
            Console.WriteLine("PASS 20 switches verified by full path");
            object extra = a.Windows[1].NewWindow();
            string kc = host.KeyOf(extra);
            Check(kc != null && kc != ka && kc != kb && host.GetDocCount(null)==3, "three editing windows");
            host.CloseTab(kc);
            Check(a.Windows.Count == 1 && app.Presentations.Count == 2 && host.KeyOf((object)a.Windows[1]) == ka, "close only extra view");
            host.CloseTab(kb);
            Check(app.Presentations.Count == 1 && app.ActivePresentation.FullName == pathA, "close only intended same-name file");
            second = null;
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
        finally
        {
            if (host != null)
            {
                host.OnBeginShutdown(ref args);
                host.OnDisconnection(0,ref args);
            }
            Cleanup(second);
            Cleanup(first);
            if (app.Presentations.Count == 0) app.Quit();
        }
    }
}
