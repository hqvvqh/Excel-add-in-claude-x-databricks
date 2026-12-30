using System;
using System.Collections.Generic;
using System.Reflection;
using Excel = Microsoft.Office.Interop.Excel;

namespace ClaudeXDatabricks
{
    /// <summary>Takes the messages of the page from the input, one per line, and writes the answers of the add-in. Used by test/addin_host.js.</summary>
    static class Program
    {
        sealed class Host : IHost
        {
            public readonly FApp Fake = new FApp();
            public readonly Queue<Action> Next = new Queue<Action>();
            public int Typing;  // how often Excel still says that a cell is being edited
            public Excel.Application App => (Excel.Application)Duck.Wrap(Fake);
            public int Window => FWindow.Number;
            public bool Editing() => Typing > 0 && Typing-- > 0;
            public void Post(string json) => Console.WriteLine(json);
            public void Later(Action work) => Next.Enqueue(work);
            public void Notify(string title, string text) => Console.WriteLine(Json.Write(new Dictionary<string, object> { ["event"] = "notified", ["title"] = title, ["text"] = text }));
        }

        static void Main()
        {
            Console.OutputEncoding = Console.InputEncoding = new System.Text.UTF8Encoding(false);  // not every Windows writes “ in its console
            Steps.LateBinder = (o, name, how, args) => ((Duck)o).It.Call((how == BindingFlags.GetProperty ? "get_" : "set_") + name, typeof(object), args);
            var office = new FSlides();
            Steps.PowerPoint = () => office; Steps.PowerPointRuns = () => true;
            var host = new Host();
            var bridge = new Bridge(host);
            host.Fake.Selected = () => bridge.Tell("selection");
            for (string line; (line = Console.ReadLine()) != null;)
            {
                string[] words = line.Split(' ', 2);
                if (words[0] == "!typing") host.Typing = int.Parse(words[1]);
                else if (words[0] == "!busy") host.Fake.Busy = int.Parse(words[1]);  // the write after so many others fails once, because Excel is busy
                else if (words[0] == "!office") office.Busy = int.Parse(words[1]);
                else if (words[0] == "!file") host.Fake.Book.Name = words[1];
                else if (line[0] == '{') bridge.Receive(line);
                while (host.Next.Count > 0) host.Next.Dequeue()();
            }
        }
    }

    static class Picture
    {
        public static string Of(object o) => o is Excel.Range ? "cell" : "plot";
        public static T KeepClipboard<T>(Func<T> work) => work();
    }
}
