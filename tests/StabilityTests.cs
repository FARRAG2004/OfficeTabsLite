using System;
using System.Collections.Generic;
using System.Reflection;
using OfficeTabsLite;

// Compile with the add-in source so the fake Office objects can exercise internal methods.
public class FakeOffice
{
    public string Name = "Excel";
    public bool Ready = true;
    public FakeOffice Windows { get { return this; } }
    public FakeOffice CommandBars { get { return this; } }
    public List<View> Views = new List<View>();
    public View ActiveWindow;
    public bool Busy, Cancel, IgnoreActivation, FailAfterClose;
    public int Commands;
    public Action DuringClose;
    public int Count { get { return Views.Count; } }
    public View this[int i] {
        get {
            if (Busy && i == 2) throw new InvalidOperationException();
            return Views[i-1];
        }
    }
    public class View {
        public int Hwnd;
        public bool Visible = true;
        public void Close() { Parent.ExecuteMso("FileClose"); }
        public FakeOffice Parent;
        public void Activate() { if (!Parent.IgnoreActivation) Parent.ActiveWindow = this; }
    }
    public FakeOffice() {
        for (int i=1; i<=3; i++) Views.Add(new View { Hwnd=i, Parent=this });
        ActiveWindow=Views[0];
    }
    public void ExecuteMso(string command) {
        if (command != "FileClose") throw new InvalidOperationException();
        Commands++;
        if (DuringClose != null) DuringClose();
        if (!Cancel) Views.Remove(ActiveWindow);
        Busy=FailAfterClose;
    }
}

class StabilityTests
{
    static void Check(bool ok, string name) {
        if (!ok) throw new Exception(name);
        Console.WriteLine("PASS " + name);
    }
    [STAThread]
    static void Main() {
        var app = new FakeOffice();
        var host = new Connect();
        Array args = null;
        host.OnConnection(app, 0, null, ref args);
        var keys = new List<string> { "1", "2", "3" };
        app.Ready=false;
        host.CloseTabs(keys);
        Check(app.Commands==0, "skip commands while Excel is not ready");
        app.Ready=true;
        app.Views[1].Visible=false;
        host.CloseTab("2");
        Check(app.Commands==0 && host.GetDocCount(null)==2, "ignore hidden window even with stale key");
        app.Views[1].Visible=true;
        app.Busy=true;
        host.CloseTabs(keys);
        Check(app.Commands==0 && host.GetDocCount(null)==0, "reject partial window list");
        app.Busy=false;
        app.IgnoreActivation=true;
        host.CloseTab("2");
        Check(app.Commands==0, "do not close wrong active window");
        app.IgnoreActivation=false;
        app.Cancel=true;
        host.CloseTabs(keys);
        Check(app.Commands==1 && app.Count==3, "cancel stops batch");
        app.Cancel=false;
        app.DuringClose=delegate { host.CloseTab("3"); };
        app.FailAfterClose=true;
        host.CloseTabs(keys);
        Check(app.Commands==2 && app.Count==2, "reject nested close and stop on failed rescan");
        app.Busy=app.FailAfterClose=false;
        host.CloseTabs(new List<string> { "2", "3" });
        Check(app.Commands==4 && app.Count==0, "resume after failure");
        host.OnStartupComplete(ref args);
        var pending = typeof(Connect).GetField("_pending", BindingFlags.Instance|BindingFlags.NonPublic);
        var timers = (HashSet<System.Windows.Forms.Timer>)pending.GetValue(host);
        Check(timers.Count==1, "startup scheduled");
        host.OnBeginShutdown(ref args);
        host.OnStartupComplete(ref args);
        Check(timers.Count==0 && Connect.Current==null, "shutdown cancels and blocks delayed work");
        host.OnDisconnection(0,ref args);
        using (var strip = new TabStrip()) { strip.Dispose(); }
        Check(true, "repeat strip disposal");
    }
}
