using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace ClaudeXDatabricks
{
    /// <summary>A made-up PowerPoint: only what Slides.cs asks for, with the sizes and numbers that the real one has.</summary>
    sealed class FSlides
    {
        public static string Clipboard;
        static int late = 1;  // the clipboard is not ready at the first try, as in life
        public int Visible;
        public readonly PList<PShow> Shows = new PList<PShow>();
        public int Busy;  // so many times it refuses, because a window is open in it
        public PShowList Presentations => Busy-- > 0 ? throw new System.Runtime.InteropServices.COMException("Call was rejected by callee.", unchecked((int)0x80010001)) : new PShowList(this);
        public PShow ActivePresentation => Shows[0];
        public PList<PShow> Windows => Shows;
        public PList<PShow> ProtectedViewWindows => new PList<PShow>();

        public static PShape Paste()
        {
            if (late-- > 0) throw new InvalidOperationException("Clipboard is empty");
            return Clipboard == "chart" ? new PShape { Name = "Chart", HasChart = -1, Width = 480, Height = 288 } : new PShape { Name = "Table", Width = 300, Height = 120 };
        }
    }

    class PList<T> : List<T> { public T Item(int i) => this[i - 1]; }

    sealed class PShowList
    {
        readonly FSlides app;
        public PShowList(FSlides app) { this.app = app; }
        public int Count => app.Shows.Count;
        public PShow Item(int i) => app.Shows.Item(i);
        public PShow Add(int window) { var s = new PShow { Name = "Presentation" + (Count + 1) }; app.Shows.Insert(0, s); return s; }
    }

    sealed class PShow
    {
        public string Name;
        public PSlides Slides = new PSlides();
        public PMaster SlideMaster = new PMaster();
        public PSetup PageSetup = new PSetup();
    }
    sealed class PSetup { public float SlideWidth = 960, SlideHeight = 540; }
    /// <summary>The layouts of a new presentation: the kinds of their placeholders. 1: title, 3: title in the middle, 2 and 7: text and content, 13 to 16: number, header, footer, date.</summary>
    sealed class PMaster { public PList<PLayout> CustomLayouts = new PList<PLayout> { new PLayout(3, 4, 16, 15, 13), new PLayout(1, 7, 16, 15, 13), new PLayout(1, 16, 15, 13), new PLayout(16, 15, 13) }; }
    sealed class PLayout
    {
        public readonly bool TitleOnly;
        public PLayout(params int[] kinds) { TitleOnly = kinds[0] == 1 && kinds[1] > 12; Shapes.Placeholders.AddRange(kinds.Select(k => new PHolder { PlaceholderFormat = new PFormat { Type = k } })); }
        public PLayoutShapes Shapes = new PLayoutShapes();
    }
    sealed class PLayoutShapes { public PList<PHolder> Placeholders = new PList<PHolder>(); }
    sealed class PHolder { public PFormat PlaceholderFormat; }
    sealed class PFormat { public int Type; }

    sealed class PSlides : PList<PSlide>
    {
        int last = 255;
        public PSlide AddSlide(int at, PLayout layout)
        {
            if (!layout.TitleOnly) throw new InvalidOperationException("A layout with more than a title leaves empty boxes on the slide");
            var s = new PSlide(this) { SlideID = ++last }; Insert(at - 1, s); return s;
        }
        public PSlide FindBySlideID(int id) => this.FirstOrDefault(s => s.SlideID == id) ?? throw Fake.Refuse();
    }
    sealed class PSlide
    {
        readonly PSlides all;
        public PSlide(PSlides all) { this.all = all; Shapes = new PShapes(); }
        public int SlideID;
        public int SlideIndex => all.IndexOf(this) + 1;
        public readonly PShapes Shapes;
        public void Delete() => all.Remove(this);
        /// <summary>Refuses a slide on which something is outside, or on top of something else.</summary>
        public void Export(string file, string kind, int wide, int high)
        {
            foreach (var x in Shapes)
            {
                if (x.Left < 0 || x.Top < 0 || x.Left + x.Width > 960.5 || x.Top + x.Height > 540.5) throw new InvalidOperationException(x.Name + " is outside the slide");
                if (Shapes.Any(y => y != x && x.Left < y.Left + y.Width - .5 && y.Left < x.Left + x.Width - .5 && x.Top < y.Top + y.Height - .5 && y.Top < x.Top + x.Height - .5)) throw new InvalidOperationException(x.Name + " is on top of something");
            }
            File.WriteAllBytes(file, new byte[] { 1, 2, 3 });
        }
    }
    sealed class PShapes : PList<PShape>
    {
        public PShapes() { Add(new PShape { Name = "Title 1", Left = 66, Top = 28.75f, Width = 828, Height = 104.375f }); foreach (var x in this) x.Of = this; }
        public int HasTitle => -1;
        public PShape Title => this[0];
        PShape Put(PShape x) { x.Of = this; x.Name += " " + (Count + 1); Add(x); return x; }
        public PShape AddTextbox(int way, float left, float top, float wide, float high) => Put(new PShape { Name = "TextBox", Left = left, Top = top, Width = wide, Height = high });
        public PShape AddPicture(string file, int link, int save, float left, float top)
        {
            if (!File.Exists(file)) throw new FileNotFoundException(file);
            return Put(new PShape { Name = "Picture", Left = left, Top = top, Width = 1200, Height = 900 });
        }
        public PList<PShape> Paste() => new PList<PShape> { Put(FSlides.Paste()) };
        public PShape Item(string name) => this.First(x => x.Name == name);
    }
    sealed class PShape
    {
        public PShapes Of;
        public string Name;
        public int HasChart;
        float wide, high;
        public int LockAspectRatio = -1;
        public float Left, Top;
        public float Width { get => wide; set { if (wide > 0 && LockAspectRatio != 0) high *= value / wide; wide = value; } }
        public float Height { get => high; set { if (high > 0 && LockAspectRatio != 0) wide *= value / high; high = value; } }
        public PText TextFrame = new PText();
        public PChart Chart = new PChart();
        public void Delete() => Of.Remove(this);
    }
    sealed class PChart { public PChartData ChartData = new PChartData(); }
    sealed class PChartData { public bool IsLinked = true; }
    sealed class PText { public int WordWrap; public PRange TextRange = new PRange(); }
    sealed class PRange { public string Text = ""; public PFont Font = new PFont(); public PParagraph ParagraphFormat = new PParagraph(); }
    sealed class PFont { public float Size; }
    sealed class PParagraph { public float SpaceAfter; }
}
