using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;

namespace ClaudeXDatabricks
{
    /// <summary>What the bridge needs from the pane it belongs to.</summary>
    interface IHost
    {
        Excel.Application App { get; }
        int Window { get; }           // the Excel window with the pane
        bool Editing();               // the user is typing in a cell, or a dialog is open
        void Post(string json);       // to the page
        void Later(Action work);      // in a moment, on this thread
        void Notify(string title, string text);  // tell the user, who is working in another window
    }

    /// <summary>
    /// Carries out what the page asks. A message is a list of steps that belong together (one ctx.sync() in the page):
    ///   {id, run, steps: [[step, number for the result or 0, number of what it works on or 0, …], …]}
    /// The answer is {id, values: [one per step], error: {code, text} or null}. {end: run} frees what a run made. {notify: title, text} goes to the user.
    /// Everything happens on Excel's own thread, one message after the other.
    /// </summary>
    sealed class Bridge
    {
        const int Large = 10000;  // cells, see Steps.Park

        sealed class Request
        {
            public object Id;
            public Dictionary<int, object> Made;
            public object[] Steps;
            public readonly List<object> Values = new List<object>();
            public bool Writes, IsLarge;
            public int Waited;
        }

        readonly IHost host;
        readonly Dictionary<int, Dictionary<int, object>> runs = new Dictionary<int, Dictionary<int, object>>();
        readonly Queue<Request> queue = new Queue<Request>();
        bool working, waiting;
        string book;

        public Bridge(IHost host) { this.host = host; }

        /// <summary>The page was loaded again: nobody waits for the old answers.</summary>
        public void Forget() { queue.Clear(); runs.Clear(); }

        /// <summary>An event for the page, with what it needs to know about it.</summary>
        public void Tell(string what, Dictionary<string, object> more = null) => host.Post(Json.Write(new Dictionary<string, object>(more ?? new Dictionary<string, object>()) { ["event"] = what }));

        public void Receive(string json)
        {
            var m = (Dictionary<string, object>)Json.Read(json);
            if (m.TryGetValue("end", out object ended)) { runs.Remove((int)(double)ended); return; }
            if (m.TryGetValue("notify", out object title)) { host.Notify((string)title, (string)m["text"]); return; }  // also while Excel is busy
            int run = (int)(double)m["run"];
            if (!runs.TryGetValue(run, out var made)) runs[run] = made = new Dictionary<int, object>();
            var steps = (object[])m["steps"];
            var q = new Request { Id = m["id"], Made = made, Steps = steps };
            double cells = 0;
            foreach (object[] s in steps)
            {
                q.Writes |= !Steps.Reads.Contains((string)s[0]);
                if ((string)s[0] == "range.set" && s[4] is object[] rows && rows.Length > 0) cells += (double)rows.Length * ((object[])rows[0]).Length;
            }
            q.IsLarge = cells > Large;
            queue.Enqueue(q);
            Work();
        }

        void Work()
        {
            if (working || waiting) return;  // Excel can handle other messages in the middle of a step
            working = true;
            try
            {
                while (queue.Count > 0)
                {
                    var q = queue.Peek();
                    if (!InEnglish(() => Carry(q)))
                    {
                        waiting = true;
                        if (++q.Waited % 10 == 0) Tell("busy", new Dictionary<string, object> { ["slides"] = q.Steps.ElementAtOrDefault(q.Values.Count) is object[] s && ((string)s[0]).StartsWith("slides.") });  // every 2 seconds
                        host.Later(() => { waiting = false; Work(); });
                        return;
                    }
                    if (queue.Count > 0 && queue.Peek() == q) queue.Dequeue();
                }
            }
            finally { working = false; }
        }

        /// <summary>Excel answers in the number format and language of the thread that asks. Always ask in English, whatever Windows is set to.</summary>
        public static T InEnglish<T>(Func<T> work)
        {
            var was = Thread.CurrentThread.CurrentCulture;
            Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            try { return work(); } finally { Thread.CurrentThread.CurrentCulture = was; }
        }

        /// <summary>Excel cannot do anything now, but it can in a moment: a cell is being edited, a dialog is open, or a macro runs.</summary>
        public static bool IsBusy(Exception e)
        {
            uint code = (uint)e.HResult;
            return code == 0x800AC472 || code == 0x80010001 || code == 0x8001010A;
        }

        /// <summary>Does the steps that are left. False: Excel is busy, go on from the same step later.</summary>
        bool Carry(Request q)
        {
            if (host.Editing()) return false;
            var app = host.App;
            Dictionary<string, object> error = null;
            object step = "";
            Excel.Window front = null;
            Action back = null;
            bool screen = true, alerts = true, quiet = false;
            try
            {
                var window = app.Windows.Cast<Excel.Window>().FirstOrDefault(w => w.Hwnd == host.Window) ?? throw new StepError("ItemNotFound", "The workbook was closed");
                var workbook = (Excel.Workbook)(object)window.Parent;
                string name = workbook.FullName;
                if (book != null && book != name) Tell("workbook");  // another file was opened in this window, or it has a new name
                book = name;
                var steps = new Steps(app, workbook, window, q.Made);
                if (q.Writes)
                {
                    front = app.ActiveWindow;
                    screen = app.ScreenUpdating; alerts = app.DisplayAlerts;
                    quiet = true;
                    app.ScreenUpdating = false; app.DisplayAlerts = false;
                    if (q.IsLarge) back = steps.Park();
                }
                while (q.Values.Count < q.Steps.Length)
                {
                    var s = (object[])q.Steps[q.Values.Count];
                    step = s[0];
                    int to = (int)(double)s[1], at = (int)(double)s[2];
                    object on = null, value = null;
                    if (at == 0 || q.Made.TryGetValue(at, out on) && on != null) value = steps.Do((string)step, on, s.Skip(3).ToArray());
                    else if (!Steps.Reads.Contains((string)step)) throw new StepError("ItemNotFound", "This step (" + step + ") works on something that is not there");
                    if (to != 0) { q.Made[to] = value; value = value != null; }
                    q.Values.Add(value);
                }
            }
            catch (Exception e)
            {
                if (!(e is StepError) && (IsBusy(e) || host.Editing())) return false;
                error = Explain(e, (string)step);
            }
            finally
            {
                if (quiet)
                {
                    Try(back);
                    Try(() => app.DisplayAlerts = alerts);
                    Try(() => app.ScreenUpdating = screen);
                    Try(() => { if (front != null && app.ActiveWindow.Hwnd != front.Hwnd) front.Activate(); });  // the user works in another workbook
                }
            }
            string answer;
            try { answer = Answer(q.Id, q.Values, error); }
            catch (ArgumentException e) { answer = Answer(q.Id, null, Explain(e, "answer")); }  // Excel gave something that is not text or a number
            host.Post(answer);
            return true;
        }

        static string Answer(object id, List<object> values, object error) => Json.Write(new Dictionary<string, object> { ["id"] = id, ["values"] = values, ["error"] = error });

        static void Try(Action work) { try { work?.Invoke(); } catch (Exception e) { Log.Write(e); } }

        static Dictionary<string, object> Explain(Exception e, string step)
        {
            var known = e as StepError;
            if (known == null) Log.Write(e, step);
            string text = e.Message;
            if (text.Contains("0x800A03EC")) text = "Excel refused this step (" + step + ")";  // it gave no reason
            return new Dictionary<string, object> { ["code"] = known?.Code ?? "GeneralException", ["text"] = text };
        }
    }
}
