using System;
using System.Diagnostics;
using System.Reflection;
using OfficeTabsLite;

class WordSmoke
{
    static void Check(bool ok, string name)
    {
        if (!ok) throw new Exception(name);
        Console.WriteLine("PASS " + name);
    }

    [STAThread]
    static void Main()
    {
        if (Process.GetProcessesByName("WINWORD").Length != 0)
            throw new InvalidOperationException("Word already running. Skipping isolated test.");
        dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        dynamic first = null, second = null;
        Array args = null;
        var host = new Connect();
        try
        {
            Check(!word.Visible && word.Documents.Count == 0, "empty private Word instance");
            host.OnConnection((object)word, 0, null, ref args);
            first = word.Documents.Add();
            second = word.Documents.Add();
            Check(host.GetDocCount(null) == 2, "two Word windows");
            string a = first.Windows[1].Hwnd.ToString();
            string b = second.Windows[1].Hwnd.ToString();
            for (int i=0; i<20; i++)
            {
                string key = i%2 == 0 ? a : b;
                host.ActivateTab(key);
                if (word.ActiveWindow.Hwnd.ToString() != key) throw new Exception("Word activation failed");
            }
            Console.WriteLine("PASS 20 Word window switches");
            dynamic extra = first.Windows[1].NewWindow();
            string c = extra.Hwnd.ToString();
            Check(a != c && host.GetDocCount(null)==3, "second view of first document");
            host.CloseTab(c);
            Check(first.Windows.Count==1 && first.Windows[1].Hwnd.ToString()==a && word.Documents.Count==2, "only requested Word view closed");
            var table = typeof(Connect).GetMethod("InWordTableCell",BindingFlags.NonPublic|BindingFlags.Instance);
            host.ActivateTab(a);
            Check(!(bool)table.Invoke(host,null), "Ctrl+Tab outside a table");
            dynamic grid = first.Tables.Add(first.Range(0,0), 2, 2);
            grid.Cell(1,1).Select();
            Check((bool)table.Invoke(host,null), "Word owns Ctrl+Tab in tables");
            host.CloseTab(b);
            second = null;
            Check(word.Documents.Count==1 && first.Windows.Count==1, "close other blank document");
        }
        finally
        {
            host.OnBeginShutdown(ref args);
            host.OnDisconnection(0,ref args);
            if ((object)second != null) try { second.Close(0); } catch { }
            if ((object)first != null) try { first.Close(0); } catch { }
            if (word.Documents.Count==0) word.Quit(0);
            Console.WriteLine("PASS cleanup and Word quit");
        }
    }
}
