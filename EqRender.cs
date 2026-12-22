// EqRender — render every Word OMML equation (OMath) in a .docx to a
// tightly-trimmed 300dpi CCITT-G4 TIFF, without modifying the document.
//
//   EqRender.exe <in.docx> <outdir>
//
// For each equation writes <outdir>\eq<NNNN>.tif, where NNNN is the
// equation's 1-based index in Word's doc.OMaths (document order, main story,
// tracked-deleted equations included). Keying by that index instead of a
// running counter lets docx2hlt align images with the m:oMath elements it
// walks even when some equations are skipped (deleted) or fail to render.
// It also
// appends "index<TAB>w_mm<TAB>h_mm" to <outdir>\eqmap.tsv where w/h are the
// intended display size (physical size of the rendered range scaled by the
// trim ratio). docx2hlt splices these images back into the paragraph text.
//
// Approach: Range.CopyAsPicture() puts an EnhancedMetafile of the equation
// — exactly as Word renders it — on the clipboard. We pull the EMF bits off
// the clipboard, rasterize at 300dpi, trim whitespace, threshold to bilevel
// and save as Group-4 TIFF (same recipe as the VSTO add-in's
// BuildTrimmedTiffBytes, minus the document mutation).
// Equations take the EMF from Range.EnhMetaFileBits instead when Word gives
// it: the clipboard round trip costs 5-10 s per object over a remote-desktop
// session (148 equations, 21 min; EnhMetaFileBits: 25 s, same
// drawing and size). Tables stay on the clipboard: EnhMetaFileBits lays a
// table wider than the text column out narrower than Word shows it.
//
// Tables are saved in gray (LZW TIFF, tblNNNN.tif): docx2hlt makes them
// 1-bit itself so cell shading becomes a dot screen instead of vanishing
// (light) or turning into a black block over the text (25% and darker).
//
// Long tables. CopyAsPicture lays the copied range out on one page of the
// document's page size and drops whatever does not fit: a table that runs
// over a page came out as its first page only. So, in the temp copy:
//   - every section gets the tallest page Word allows (22 in) with small
//     margins before the tables are copied, which holds a table of about
//     530 mm in one picture;
//   - a picture taller than 3/4 of that page may still be cut, so such a
//     table is split in two between rows (Table.Split; a column break at
//     the row for a table with vertically merged cells, where Split
//     refuses) and each half is copied again, until every part is below
//     that height. The parts are written as tblNNNN.tif, tblNNNN_02.tif...
//     The split is at the middle row - or, when docx2hlt left a
//     tblsplit.tsv in <outdir> ("ordinal<TAB>rows<TAB>r,r,..."), at the
//     listed row nearest to it: those are the rows no vertically merged
//     cell runs across.
// A table is scaled down only when it is wider than the page box (165 mm);
// its height is left alone. docx2hlt joins the parts and cuts the table into
// pictures of at most 222 mm at row borders.
// tblmap.tsv: "ordinal<TAB>part<TAB>w_mm<TAB>h_mm" (size at 300 dpi).
//
// Tables page by page (EQRENDER_TABLES=pages) - the way the Word add-in's
// TableInlineTiffTransformer does it: Word itself breaks the table into
// pages and every page becomes one picture.
//   - The table's range is exported to XPS straight from the document
//     (Range.ExportAsFixedFormat): Word lays the selection out from the top
//     of a page of the section's size, without header and footer, and
//     breaks it over as many pages as it needs. The table is not copied
//     anywhere, so it keeps the layout Word shows for it. (CopyAsPicture
//     fits the columns of an auto-width table again, leaves out the table
//     style's paragraph spacing, draws a full-width table in a 189 mm
//     frame without its right border and clips what is wider still; a
//     copy pasted into a blank document - the add-in - takes that
//     document's styles.)
//   - Every section's text area is made as tall as one picture (220 mm).
//     A table that fits one page is one picture; a longer one's pages are
//     the pictures: tblNNNN.tif, tblNNNN_02.tif.. Two exceptions, each one
//     more export: a table on two pages that is at most 255 mm in all goes
//     on one page and is drawn small enough for the page box (docx2hlt
//     always did that with a table that fills a Word page), and a table
//     drawn below 90% for its width gets taller pages, so that a picture
//     still fills the box.
//   - Rows are kept whole (Rows.AllowBreakAcrossPages off), so a page ends
//     at a row border. A row taller than the page would run off the sheet:
//     that table is exported again with rows free to break, and the border
//     Word draws at such a break is whited out (the add-in's
//     RemoveContinuationBorders). EQRENDER_ROWBREAK=doc leaves the rows of
//     every table as the document has them.
//   - The XPS pages are drawn at 300 dpi by WPF, cropped to their ink and
//     to one common width.
// tblmap.tsv then has two more columns: "page" (docx2hlt takes the parts as
// they are instead of joining and cutting them) and the scale of the table.
// A table this cannot do (more than one text column, footnotes, an export
// that fails) goes the CopyAsPicture way above.
//
// Uses late-bound Word COM (no interop assembly needed), plain .NET 4.x and,
// for the XPS pages, WPF (PresentationCore, ReachFramework).
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

internal static class EqRender
{
    private const float Dpi = 300f;
    private const int CropPaddingPx = 6;
    private const float MaxWidthMm = 165f;    // KIPO page box (E-218)
    private const float MaxHeightMm = 222f;
    private const float TallPagePt = 1584f;   // 22 in: Word's largest page height
    private const float TallMarginPt = 36f;
    private const double CutSlackMm = 25.0;   // a cut picture is this close to the page
    private const double PageBodyMm = 220.0;  // text area of a page of table: one picture
    private const double OnePictureMm = 255.0;    // up to this tall a table is one picture (222 x 1.15)

    [DllImport("user32.dll")] private static extern bool OpenClipboard(IntPtr hWndNewOwner);
    [DllImport("user32.dll")] private static extern bool CloseClipboard();
    [DllImport("user32.dll")] private static extern IntPtr GetClipboardData(uint uFormat);
    [DllImport("user32.dll")] private static extern bool EmptyClipboard();
    [DllImport("gdi32.dll")] private static extern IntPtr CopyEnhMetaFile(IntPtr hemfSrc, string file);
    [DllImport("gdi32.dll")] private static extern uint GetEnhMetaFileBits(IntPtr hemf, uint cbBuffer, byte[] lpbBuffer);
    [DllImport("gdi32.dll")] private static extern bool DeleteEnhMetaFile(IntPtr hemf);
    [DllImport("gdi32.dll")] private static extern uint GetEnhMetaFileHeader(IntPtr hemf, uint cbBuffer, byte[] lpemh);

    private const uint CF_ENHMETAFILE = 14;

    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Length < 2)
        {
            Console.Error.WriteLine("usage: EqRender <in.docx> <outdir>");
            return 2;
        }
        try
        {
            return Run(args[0], args[1]);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("EQRENDER-FAIL " + ex);
            return 1;
        }
    }

    // EQRENDER_SKIP_TBL=1: the caller puts tables in as tables, so only the
    // equations are wanted, those inside tables included
    private static readonly bool SkipTables =
        Environment.GetEnvironmentVariable("EQRENDER_SKIP_TBL") == "1";

    // EQRENDER_FAIL_TBL=n: table n fails to render (tests)
    private static readonly int FailTable = ParseInt(
        Environment.GetEnvironmentVariable("EQRENDER_FAIL_TBL"));

    private static int ParseInt(string v)
    {
        int n;
        return int.TryParse(v, out n) ? n : 0;
    }

    private static dynamic OpenCopy(dynamic app, string copy)
    {
        return app.Documents.Open(
            copy, ConfirmConversions: false, ReadOnly: true,
            AddToRecentFiles: false, Visible: false,
            OpenAndRepair: true, NoEncodingDialog: true);
    }

    // {start, end, ordinal} of the top-level tables that will be pictures;
    // the ordinal counts every top-level table. One holding tracked deletions
    // is not drawn (see Run), so it is left out.
    private static List<int[]> PictureTables(dynamic doc)
    {
        var spans = new List<int[]>();
        dynamic tables = doc.Tables;
        int n = 0, ord = 0;
        try { n = tables.Count; } catch { }
        for (int i = 1; i <= n; i++)
        {
            dynamic tbl = null, r = null;
            try
            {
                tbl = tables[i];
                int nest = 1;
                try { nest = tbl.NestingLevel; } catch { }
                if (nest != 1) continue;
                ord++;
                r = tbl.Range;
                if (!ContainsDeletedRevision(r))
                {
                    spans.Add(new[] { (int)r.Start, (int)r.End, ord });
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("tbl " + i + " (span): " + ex.Message);
            }
            finally
            {
                Release((object)r); Release((object)tbl);
            }
        }
        Release((object)tables);
        return spans;
    }

    // Ordinal of the table in `spans` that holds equation i, or 0.
    private static int TableOf(dynamic omaths, int i, List<int[]> spans)
    {
        dynamic om = null, r = null;
        try
        {
            om = omaths[i];
            r = om.Range;
            int at = r.Start;
            foreach (var s in spans)
            {
                if (at >= s[0] && at < s[1]) return s[2];
            }
        }
        catch { }
        finally
        {
            Release((object)r); Release((object)om);
        }
        return 0;
    }

    // Equation i as eqNNNN.tif plus its line in `map`.
    private static void RenderEquation(dynamic omaths, int i, string outdir,
        StringWriter map, ref int rendered, ref int skipped)
    {
        dynamic om = null;
        dynamic range = null;
        try
        {
            om = omaths[i];
            if (ContainsDeletedRevision(om.Range))
            {
                skipped++;
                return;
            }
            range = om.Range.Duplicate;
            byte[] emf = RangeEmfBits(range) ?? CopyRangeAsEmf(range);
            if (emf == null || emf.Length == 0)
            {
                Console.Error.WriteLine("eq " + i + ": no EMF on clipboard");
                return;
            }
            string tif = Path.Combine(outdir, string.Format("eq{0:D4}.tif", i));
            float wmm, hmm;
            SaveTrimmedTiff(UnclipEquationEmf(emf), tif, out wmm, out hmm);
            map.WriteLine(i + "\t" + Mm(wmm) + "\t" + Mm(hmm));
            rendered++;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("eq " + i + ": " + ex.Message);
        }
        finally
        {
            Release((object)range); Release((object)om);
        }
    }

    private static int Run(string srcPath, string outdir)
    {
        Directory.CreateDirectory(outdir);
        // Work on a temp copy: the user may already have the doc open in Word.
        string copy = Path.Combine(outdir, "_eqsrc" + Guid.NewGuid().ToString("N") + ".docx");
        File.Copy(srcPath, copy);

        Type wordType = Type.GetTypeFromProgID("Word.Application");
        if (wordType == null)
        {
            Console.Error.WriteLine("EQRENDER-FAIL Word is not installed");
            return 1;
        }
        dynamic app = Activator.CreateInstance(wordType);
        dynamic doc = null;
        int rendered = 0, eqSkipped = 0;
        var map = new StringWriter();
        var tmap = new StringWriter();
        int topLvl = 0, tblSkipped = 0, tblRendered = 0;
        try
        {
            app.Visible = false;
            app.DisplayAlerts = 0;              // wdAlertsNone
            app.Options.CheckGrammarAsYouType = false;
            app.Options.CheckSpellingAsYouType = false;
            app.AutomationSecurity = 3;         // msoAutomationSecurityForceDisable
            doc = OpenCopy(app, copy);

            dynamic omaths = doc.OMaths;
            int count = 0;
            try { count = omaths.Count; } catch { }
            if (Environment.GetEnvironmentVariable("EQRENDER_SKIP_EQ") == "1")
            {
                count = 0;              // table tests only
            }
            Console.WriteLine("OMATHS " + count);

            // An equation in a table that becomes a picture is part of that
            // picture: only the others are drawn here. A table that then
            // fails to render has its cells flattened to text, which needs
            // its equations after all: those are drawn at the end.
            var spans = SkipTables ? new List<int[]>() : PictureTables(doc);
            var inTable = new SortedDictionary<int, List<int>>();
            for (int i = 1; i <= count; i++)
            {
                int k = spans.Count > 0 ? TableOf(omaths, i, spans) : 0;
                if (k > 0)
                {
                    if (!inTable.ContainsKey(k)) inTable[k] = new List<int>();
                    inTable[k].Add(i);
                    continue;
                }
                RenderEquation(omaths, i, outdir, map, ref rendered, ref eqSkipped);
            }
            Release((object)omaths);

            // Tables: same visual pipeline — every top-level w:tbl
            // (NestingLevel 1) becomes tbl<ordinal>.tif (plus
            // tbl<ordinal>_NN.tif for the further parts of a very long one)
            // where ordinal is its document-order index among top-level
            // tables, so docx2hlt can align them with the w:tbl nodes it
            // walks. A table that fails to render simply has no tblmap.tsv
            // entry and the caller falls back to flattening just that
            // table's text.
            dynamic tables = doc.Tables;
            int tcount = 0;
            if (!SkipTables)
            {
                try { tcount = tables.Count; } catch { }
            }
            Console.WriteLine("TABLES " + tcount);

            // Ordinals first: the tables are then rendered from the last one
            // up, because splitting a long table adds a table to the
            // collection and shifts the index of every table after it.
            var ordinal = new int[tcount + 1];
            for (int i = 1; i <= tcount; i++)
            {
                dynamic tbl = null;
                try
                {
                    tbl = tables[i];
                    int nest = 1;
                    try { nest = tbl.NestingLevel; } catch { }
                    if (nest == 1)
                    {
                        ordinal[i] = ++topLvl;
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("tbl " + i + ": " + ex.Message);
                }
                finally
                {
                    Release((object)tbl);
                }
            }

            double pageMm = 0;
            if (topLvl > 0)
            {
                // the edits below (page size, table splits) are ours: they
                // must not show up in the pictures as tracked changes
                try { doc.TrackRevisions = false; } catch { }
                Console.WriteLine("TBLMODE " + (TablePages ? "pages" : "image"));
                if (TablePages)
                {
                    Log("page setup");
                    PagePrepare(doc);
                    Log("page setup done");
                }
            }
            var tlines = new SortedDictionary<int, string>();
            // Page by page first (when asked for): that changes no table, so
            // the order does not matter. What it leaves goes the
            // CopyAsPicture way below.
            var todo = new List<int>();
            for (int i = 1; i <= tcount; i++)
            {
                if (ordinal[i] == 0)
                {
                    continue;
                }
                dynamic tbl = null;
                try
                {
                    tbl = tables[i];
                    if (ContainsDeletedRevision(tbl.Range))
                    {
                        tblSkipped++;
                        continue;
                    }
                    if (FailTable == ordinal[i])
                    {
                        throw new Exception("EQRENDER_FAIL_TBL");
                    }
                    string lines = null;
                    if (TablePages)
                    {
                        try
                        {
                            lines = RenderTablePages(tbl, ordinal[i], outdir);
                        }
                        catch (Exception ex)
                        {
                            Console.Error.WriteLine("tbl " + i + " (pages): " + ex.Message);
                        }
                    }
                    if (lines != null)
                    {
                        tlines[ordinal[i]] = lines;
                        tblRendered++;
                    }
                    else
                    {
                        todo.Add(i);
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("tbl " + i + ": " + ex.Message);
                }
                finally
                {
                    Release((object)tbl);
                }
            }
            if (todo.Count > 0)
            {
                LoadSplitRows(outdir);
                Log("tall pages");
                pageMm = TallPages(doc);
                Log("tall pages set");
                Console.WriteLine("TBLPAGE " + Mm((float)pageMm));
            }
            for (int k = todo.Count - 1; k >= 0; k--)
            {
                int i = todo[k];
                dynamic tbl = null;
                try
                {
                    tbl = tables[i];
                    tlines[ordinal[i]] = RenderTable(doc, tbl, ordinal[i], outdir, pageMm);
                    tblRendered++;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("tbl " + i + ": " + ex.Message);
                }
                finally
                {
                    Release((object)tbl);
                }
            }
            foreach (string s in tlines.Values)
            {
                tmap.Write(s);
            }
            Release((object)tables);
            Console.WriteLine(string.Format(
                "TBLSUMMARY toplevel={0} skipped={1} rendered={2}",
                topLvl, tblSkipped, tblRendered));

            int inPictures = 0;
            var late = new List<int>();
            foreach (var kv in inTable)
            {
                if (tlines.ContainsKey(kv.Key)) inPictures += kv.Value.Count;
                else late.AddRange(kv.Value);
            }
            if (late.Count > 0)
            {
                // the table step changed page size and tables: start from
                // the file again, so these come out like the others
                doc.Close(false);
                Release((object)doc);
                doc = null;
                doc = OpenCopy(app, copy);
                dynamic again = doc.OMaths;
                foreach (int i in late)
                {
                    RenderEquation(again, i, outdir, map, ref rendered, ref eqSkipped);
                }
                Release((object)again);
            }
            Console.WriteLine("EQINTABLES pictured=" + inPictures +
                " redrawn=" + late.Count);
            Console.WriteLine(string.Format(
                "EQSUMMARY total={0} skipped={1} rendered={2}",
                count, eqSkipped + inPictures, rendered));
        }
        finally
        {
            try { if (doc != null) doc.Close(false); } catch { }
            try { app.Quit(false); } catch { }
            Release((object)doc); Release((object)app);
            try { File.Delete(copy); } catch { }
        }
        File.WriteAllText(Path.Combine(outdir, "eqmap.tsv"), map.ToString());
        File.WriteAllText(Path.Combine(outdir, "tblmap.tsv"), tmap.ToString());
        Console.WriteLine("OK rendered=" + rendered + " tables=" + tblRendered);
        return 0;
    }

    // --- tables ------------------------------------------------------------

    private static readonly bool Trace =
        !string.IsNullOrEmpty(Environment.GetEnvironmentVariable("EQRENDER_TRACE"));
    private static readonly System.Diagnostics.Stopwatch Clock =
        System.Diagnostics.Stopwatch.StartNew();

    private static void Log(string what)
    {
        if (Trace)
        {
            Console.Error.WriteLine("[" + Clock.ElapsedMilliseconds + " ms] " + what);
        }
    }

    // Give every section the tallest page Word allows, with small margins
    // and no header/footer offset: CopyAsPicture lays the copied range out
    // on one page of the section's size and drops the rest, so the page
    // decides how much of a long table one picture holds. Only heights
    // change - the text column, and with it every table's width, stays.
    // Returns the body height of the shortest page in mm.
    private static double TallPages(dynamic doc)
    {
        double body = double.MaxValue;
        try
        {
            dynamic secs = doc.Sections;
            int n = secs.Count;
            for (int i = 1; i <= n; i++)
            {
                dynamic ps = null;
                try
                {
                    ps = secs[i].PageSetup;
                    try { ps.PageHeight = TallPagePt; } catch { }
                    try { ps.TopMargin = TallMarginPt; ps.BottomMargin = TallMarginPt; } catch { }
                    try { ps.HeaderDistance = 0f; ps.FooterDistance = 0f; } catch { }
                    double b = (double)ps.PageHeight - Math.Abs((double)ps.TopMargin)
                               - Math.Abs((double)ps.BottomMargin);
                    if (b > 0 && b < body)
                    {
                        body = b;
                    }
                }
                catch { }
                finally
                {
                    Release((object)ps);
                }
            }
            Release((object)secs);
        }
        catch { }
        if (body == double.MaxValue)
        {
            body = 660;                 // page setup unreadable: an A4/Letter body
        }
        return body / 72.0 * 25.4;
    }

    // One top-level table -> tbl<ord>.tif (+ tbl<ord>_NN.tif); returns its
    // tblmap.tsv lines.
    private static string RenderTable(dynamic doc, dynamic tbl, int ord,
                                      string outdir, double pageMm)
    {
        // Pagination hints only say where a page may break. Cleared, a table
        // that does not fit its picture fills the page to the end instead of
        // stopping short of a row or paragraph that had to stay in one
        // piece - a cut picture is then always about one page tall, which is
        // what tells it from a whole one below.
        try { tbl.Rows.AllowBreakAcrossPages = -1; } catch { }
        try
        {
            dynamic pf = tbl.Range.ParagraphFormat;
            pf.KeepWithNext = 0;
            pf.KeepTogether = 0;
            Release((object)pf);
        }
        catch { }

        Log("tbl " + ord + ": copy");
        byte[] whole = CopyTable(tbl);
        Log("tbl " + ord + ": copied, " + Mm((float)FrameHeightMm(whole)) + " mm");
        double trust = pageMm * 0.75;
        if (FrameHeightMm(whole) > MaxHeightMm)
        {
            // an inline picture cannot be broken either: a page can end that
            // much earlier, so allow for the tallest one in the table
            double block = 0;
            try
            {
                dynamic shapes = tbl.Range.InlineShapes;
                int ns = Math.Min((int)shapes.Count, 300);
                for (int k = 1; k <= ns; k++)
                {
                    try
                    {
                        block = Math.Max(block, (double)shapes[k].Height / 72.0 * 25.4);
                    }
                    catch { }
                }
                Release((object)shapes);
            }
            catch { }
            trust = Math.Min(trust, pageMm - block - CutSlackMm);
        }
        var parts = new List<byte[]>();
        CollectParts(doc, tbl, ord, trust, pageMm, parts, 0, whole);

        // Rasterize at 300 dpi; the first part sets the scale of the whole
        // table (all parts share its grid): 1, or what brings a table wider
        // than the page box down to it. Gray, not 1-bit: docx2hlt turns cell
        // shading into a dot screen (a plain threshold made light shading
        // vanish and 25%+ shading a black block hiding the text).
        int maxW = MmToPx(MaxWidthMm);
        double scale = 1.0;
        var lines = new System.Text.StringBuilder();
        for (int p = 0; p < parts.Count; p++)
        {
            Log("tbl " + ord + ": render part " + (p + 1));
            Bitmap bmp = RenderCropped(parts[p], scale);
            Log("tbl " + ord + ": rendered " + bmp.Width + "x" + bmp.Height);
            try
            {
                if (bmp.Width > maxW)
                {
                    double s2 = scale * (maxW - 4) / (double)bmp.Width;
                    bmp.Dispose();
                    bmp = null;
                    if (p == 0)
                    {
                        scale = s2;
                    }
                    bmp = RenderCropped(parts[p], s2);
                }
                string name = p == 0
                    ? string.Format("tbl{0:D4}.tif", ord)
                    : string.Format("tbl{0:D4}_{1:D2}.tif", ord, p + 1);
                bmp.SetResolution(Dpi, Dpi);
                SaveLzw(bmp, Path.Combine(outdir, name));
                Log("tbl " + ord + ": saved " + name);
                lines.Append(ord + "\t" + (p + 1) + "\t" + Mm(bmp.Width / Dpi * 25.4f)
                             + "\t" + Mm(bmp.Height / Dpi * 25.4f) + "\n");
            }
            finally
            {
                if (bmp != null)
                {
                    bmp.Dispose();
                }
            }
            parts[p] = null;
        }
        return lines.ToString();
    }

    // tblsplit.tsv, written by docx2hlt for tables with vertically merged
    // cells: "ordinal<TAB>rows<TAB>r,r,..." - the rows (1-based) the table
    // can be split before without cutting such a cell in two.
    private static readonly Dictionary<int, KeyValuePair<int, HashSet<int>>> SplitRows =
        new Dictionary<int, KeyValuePair<int, HashSet<int>>>();

    private static void LoadSplitRows(string outdir)
    {
        try
        {
            string path = Path.Combine(outdir, "tblsplit.tsv");
            if (!File.Exists(path))
            {
                return;
            }
            foreach (string line in File.ReadAllLines(path))
            {
                string[] c = line.Split('\t');
                if (c.Length != 3)
                {
                    continue;
                }
                var rows = new HashSet<int>();
                foreach (string r in c[2].Split(','))
                {
                    int v;
                    if (int.TryParse(r, out v))
                    {
                        rows.Add(v);
                    }
                }
                SplitRows[int.Parse(c[0])] =
                    new KeyValuePair<int, HashSet<int>>(int.Parse(c[1]), rows);
            }
        }
        catch { }
    }

    // Row of a part (1-based within it) to split before: the middle one,
    // or - for a table with vertically merged cells - the row nearest to
    // it that no merged cell runs across. `above` = rows of the table over
    // this part; `whole` = rows of the table before any split.
    private static int SplitRow(int ord, int whole, int above, int n)
    {
        int mid = n / 2 + 1;
        KeyValuePair<int, HashSet<int>> hint;
        if (!SplitRows.TryGetValue(ord, out hint) || hint.Key != whole)
        {
            return mid;                 // no hint, or not the table it describes
        }
        int best = -1;
        for (int k = 2; k <= n; k++)
        {
            if (hint.Value.Contains(above + k)
                && (best < 0 || Math.Abs(k - mid) < Math.Abs(best - mid)))
            {
                best = k;
            }
        }
        return best < 0 ? mid : best;
    }

    // Pictures of `tbl`, top to bottom, each short enough to be whole
    // (`trustMm`): a taller one may have lost its end at the page break, so
    // the table is split in two between rows and each half copied again.
    private static void CollectParts(dynamic doc, dynamic tbl, int ord,
                                     double trustMm, double pageMm,
                                     List<byte[]> parts, int depth, byte[] emf,
                                     int whole = -1, int above = 0)
    {
        if (emf == null)
        {
            emf = CopyTable(tbl);
        }
        double h = FrameHeightMm(emf);
        if (h <= trustMm)
        {
            parts.Add(emf);
            return;
        }
        int n = 0;
        try { n = tbl.Rows.Count; } catch { }
        if (whole < 0)
        {
            whole = n;
        }
        int at = SplitRow(ord, whole, above, n);
        Log("tbl " + ord + ": " + Mm((float)h) + " mm, " + n + " rows - split before row " + at);
        dynamic rest = (n > 1 && depth < 24) ? SplitTable(doc, tbl, at) : null;
        Log("tbl " + ord + ": split " + (rest == null ? "failed" : "done"));
        if (rest == null)
        {
            // one row (or a table Word will not split) taller than the
            // picture can prove whole; as tall as the page, it is cut
            if (h > pageMm - CutSlackMm)
            {
                Console.WriteLine("TBLCUT " + ord + " " + Mm((float)h));
            }
            parts.Add(emf);
            return;
        }
        try
        {
            CollectParts(doc, tbl, ord, trustMm, pageMm, parts, depth + 1, null,
                         whole, above);
            CollectParts(doc, rest, ord, trustMm, pageMm, parts, depth + 1, null,
                         whole, above + at - 1);
        }
        finally
        {
            Release((object)rest);
        }
    }

    private static byte[] CopyTable(dynamic tbl)
    {
        dynamic range = null;
        try
        {
            range = tbl.Range.Duplicate;
            byte[] emf = CopyRangeAsEmf(range);
            if (emf == null || emf.Length == 0)
            {
                throw new InvalidOperationException("no EMF on clipboard");
            }
            return emf;
        }
        finally
        {
            Release((object)range);
        }
    }

    // Split `tbl` in place before row `row` (1-based) and return the lower
    // part; null when Word would not split it.
    private static dynamic SplitTable(dynamic doc, dynamic tbl, int row)
    {
        int before = 0;
        try { before = tbl.Rows.Count; } catch { }
        try
        {
            dynamic rest = tbl.Split(row);
            if (rest != null)
            {
                return rest;
            }
        }
        catch { }
        // Vertically merged cells: Split refuses the row ("cannot access
        // individual rows"). A column break at the start of a cell of that
        // row splits the table the same way (what Ctrl+Shift+Enter does).
        try
        {
            int cols = 63;
            try { cols = tbl.Columns.Count; } catch { }
            for (int c = 1; c <= cols; c++)
            {
                dynamic cell = null;
                try
                {
                    cell = tbl.Cell(row, c);
                    if ((int)cell.RowIndex != row)
                    {
                        continue;
                    }
                    int at = cell.Range.Start;
                    dynamic r = doc.Range(at, at);
                    r.InsertBreak(8);               // wdColumnBreak
                    Release((object)r);
                    break;
                }
                catch { }
                finally
                {
                    Release((object)cell);
                }
            }
            int after = tbl.Rows.Count;
            if (before <= 0 || after >= before)
            {
                return null;                        // nothing was split
            }
            int end = tbl.Range.End;
            dynamic next = doc.Range(end + 1, end + 2).Tables;
            if ((int)next.Count < 1)
            {
                return null;
            }
            return next[1];
        }
        catch
        {
            return null;
        }
    }

    // height of an EMF's frame (0.01 mm units in its header) in mm
    private static double FrameHeightMm(byte[] emf)
    {
        if (emf == null || emf.Length < 88)
        {
            return 0;
        }
        return (BitConverter.ToInt32(emf, 36) - BitConverter.ToInt32(emf, 28)) / 100.0;
    }

    // Rasterize an EMF at 300 dpi x `scale`, cropped to its content (plus
    // the usual padding). No fit to the page box: see RenderTable.
    private static Bitmap RenderCropped(byte[] emfBytes, double scale)
    {
        string tmp = Path.Combine(Path.GetTempPath(), "eqr_" + Guid.NewGuid().ToString("N") + ".emf");
        try
        {
            File.WriteAllBytes(tmp, emfBytes);
            using (var mf = new Metafile(tmp))
            {
                float hres = mf.HorizontalResolution;
                float vres = mf.VerticalResolution;
                if (hres <= 0) hres = 96f;
                if (vres <= 0) vres = 96f;
                double wIn = mf.Width / hres;
                double hIn = mf.Height / vres;
                int w = Math.Max(1, (int)Math.Ceiling(wIn * Dpi * scale));
                int h = Math.Max(1, (int)Math.Ceiling(hIn * Dpi * scale));
                using (var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb))
                {
                    bmp.SetResolution(Dpi, Dpi);
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.Clear(Color.White);
                        g.SmoothingMode = SmoothingMode.HighQuality;
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.CompositingQuality = CompositingQuality.HighQuality;
                        g.DrawImage(mf, new Rectangle(0, 0, w, h));
                    }
                    Rectangle bounds = FindContentBounds(bmp);
                    if (bounds.IsEmpty)
                    {
                        throw new InvalidOperationException("empty render");
                    }
                    return bmp.Clone(bounds, bmp.PixelFormat);
                }
            }
        }
        finally
        {
            try { File.Delete(tmp); } catch { }
        }
    }

    // --- tables, page by page ----------------------------------------------

    private static readonly bool TablePages = string.Equals(
        Environment.GetEnvironmentVariable("EQRENDER_TABLES"), "pages",
        StringComparison.OrdinalIgnoreCase);
    // rows are kept whole (a page ends at a row border) unless
    // EQRENDER_ROWBREAK=doc
    private static readonly bool RowsWhole = !string.Equals(
        Environment.GetEnvironmentVariable("EQRENDER_ROWBREAK"), "doc",
        StringComparison.OrdinalIgnoreCase);
    // borders are drawn on whole pixels unless EQRENDER_EDGE=aa
    private static readonly bool CrispLines = !string.Equals(
        Environment.GetEnvironmentVariable("EQRENDER_EDGE"), "aa",
        StringComparison.OrdinalIgnoreCase);
    private const double ProbeDpi = 100.0;      // a quick look at a page: where its ink is

    private sealed class PagePic
    {
        public Bitmap Bmp;      // the page cropped to its ink (plus padding)
        public int Left;        // x of that crop on the page, px
        public bool Cut;        // ink down to the foot of the sheet: it did not fit
    }

    // Every section made ready for the page-by-page export: nothing on the
    // sheet but the text area, at the same place on every page, and that
    // area as tall as one picture. (Header and footer are not exported with
    // a range anyway; their distance is taken out so that they cannot push
    // the text area down.)
    private static void PagePrepare(dynamic doc)
    {
        try
        {
            dynamic secs = doc.Sections;
            int n = secs.Count;
            for (int i = 1; i <= n; i++)
            {
                dynamic sec = null, ps = null;
                try
                {
                    sec = secs[i];
                    ps = sec.PageSetup;
                    try { ps.TopMargin = TallMarginPt; ps.BottomMargin = TallMarginPt; } catch { }
                    try { ps.HeaderDistance = 0f; ps.FooterDistance = 0f; } catch { }
                    try { ps.MirrorMargins = 0; } catch { }
                    try { ps.VerticalAlignment = 0; } catch { }     // wdAlignVerticalTop
                    try { ps.LineNumbering.Active = 0; } catch { }
                    try
                    {
                        dynamic pb = sec.Borders;                   // page border
                        pb.Enable = 0;
                        Release((object)pb);
                    }
                    catch { }
                    try { SetTextHeight(ps, PageBodyMm); } catch { }
                }
                catch { }
                finally
                {
                    Release((object)ps);
                    Release((object)sec);
                }
            }
            Release((object)secs);
        }
        catch { }
    }

    // One top-level table -> tbl<ord>.tif (+ tbl<ord>_NN.tif), one picture
    // per page Word breaks it into; returns its tblmap.tsv lines, or null
    // when this table has to go the CopyAsPicture way.
    private static string RenderTablePages(dynamic tbl, int ord, string outdir)
    {
        dynamic range = null, ps = null;
        string stem = Path.Combine(outdir, string.Format("_tbl{0:D4}", ord));
        var pics = new List<PagePic>();
        bool otherHeight = false;
        try
        {
            range = tbl.Range;
            ps = range.Sections[1].PageSetup;
            int cols = 1, notes = 0;
            try { cols = (int)ps.TextColumns.Count; } catch { }
            try { notes = (int)range.Footnotes.Count + (int)range.Endnotes.Count; } catch { }
            if (cols > 1 || notes > 0)
            {
                // columns: a page would hold two strips of the table side by
                // side; notes: their text would be printed under the table
                Log("tbl " + ord + ": " + cols + " text columns, " + notes
                    + " notes - not page by page");
                return null;
            }

            // Where a page may break: between rows only (unless asked to
            // leave the rows alone), and not where "keep with next" or text
            // wrapping around the table would move it. Only what is set is
            // changed: Word lays the table out again after every change.
            bool rowsBreak = !RowsWhole;
            if (RowsWhole)
            {
                try
                {
                    if ((int)tbl.Rows.AllowBreakAcrossPages != 0)
                    {
                        tbl.Rows.AllowBreakAcrossPages = 0;
                    }
                }
                catch { }
            }
            try
            {
                if ((int)tbl.Rows.WrapAroundText != 0)
                {
                    tbl.Rows.WrapAroundText = 0;
                }
            }
            catch { }
            try
            {
                dynamic pf = range.ParagraphFormat;
                if ((int)pf.KeepWithNext != 0) pf.KeepWithNext = 0;
                if ((int)pf.KeepTogether != 0) pf.KeepTogether = 0;
                if ((int)pf.PageBreakBefore != 0) pf.PageBreakBefore = 0;
                Release((object)pf);
            }
            catch { }

            int maxW = MmToPx(MaxWidthMm), maxH = MmToPx(MaxHeightMm);
            int pad = 2 * CropPaddingPx;
            // ink that fits the page box with the padding around it, mm
            double roomW = (maxW - pad - 2) / (double)Dpi * 25.4 - 0.5;
            double roomH = (maxH - pad - 2) / (double)Dpi * 25.4 - 0.5;
            int n;

            // 1. On pages as tall as one picture.
            string xps = stem + "a.xps";
            Log("tbl " + ord + ": export");
            ExportRange(range, xps);
            Log("tbl " + ord + ": exported");
            List<double[]> ink = ProbeXps(xps, 2, out n);
            if (n < 1 || ink.Count == 0)
            {
                return null;
            }
            double wmm = 0;
            foreach (double[] d in ink)
            {
                wmm = Math.Max(wmm, d[0]);
            }
            double sw = wmm > roomW ? roomW / wmm : 1.0;    // what its width asks for
            double scale = sw;
            if (n == 1)
            {
                scale = Math.Min(sw, roomH / ink[0][1]);
            }
            else
            {
                bool one = false;
                double total = ink[0][1] + (ink.Count > 1 ? ink[1][1] : 0);
                if (n == 2 && total * sw <= OnePictureMm)
                {
                    // 2. A little longer than one picture (up to 15%): the
                    //    whole table on one page, scaled down to the page
                    //    box - what docx2hlt always did with a table that
                    //    fills a Word page.
                    SetTextHeight(ps, total + 20);
                    otherHeight = true;
                    Log("tbl " + ord + ": " + Mm((float)total) + " mm on 2 pages - one page");
                    ExportRange(range, stem + "b.xps");
                    int n2;
                    List<double[]> ink2 = ProbeXps(stem + "b.xps", 1, out n2);
                    if (n2 == 1 && ink2.Count == 1)
                    {
                        one = true;
                        xps = stem + "b.xps";
                        scale = Math.Min(sw, roomH / ink2[0][1]);
                    }
                }
                if (!one && sw < 0.9)
                {
                    // 3. Scaled down a good deal for its width: taller
                    //    pages, so that a picture still fills the page box.
                    SetTextHeight(ps, PageBodyMm / sw);
                    otherHeight = true;
                    xps = stem + "c.xps";
                    Log("tbl " + ord + ": " + Mm((float)wmm) + " mm wide - taller pages");
                    ExportRange(range, xps);
                }
                else if (!one && otherHeight)
                {
                    SetTextHeight(ps, PageBodyMm);
                    otherHeight = false;
                }
            }
            Log("tbl " + ord + ": " + n + " page(s), " + Mm((float)wmm) + " mm wide, scale "
                + scale.ToString("0.####", System.Globalization.CultureInfo.InvariantCulture));
            pics.AddRange(RenderXps(xps, Dpi * scale));
            if (pics.Count == 0)
            {
                return null;
            }
            if (!rowsBreak && pics.Exists(p => p.Cut))
            {
                // A row taller than the page: kept whole it runs off the
                // sheet and the rest of it is lost. Let the rows of this
                // table break after all.
                Log("tbl " + ord + ": a row taller than the page - rows may break");
                DisposePics(pics);
                tbl.Rows.AllowBreakAcrossPages = -1;
                rowsBreak = true;
                xps = stem + "d.xps";
                ExportRange(range, xps);
                pics.AddRange(RenderXps(xps, Dpi * scale));
                if (pics.Count == 0)
                {
                    return null;
                }
            }
            int tallest = 0;
            foreach (PagePic p in pics)
            {
                tallest = Math.Max(tallest, p.Bmp.Height);
            }
            if (tallest > maxH && !pics.Exists(p => p.Cut))
            {
                // A row a little taller than the text area (a row that may
                // not break is put on a page of its own and runs into the
                // bottom margin): all there, but over the page box - the
                // table is drawn again, that much smaller.
                scale *= (maxH - 2) / (double)tallest;
                Log("tbl " + ord + ": a page of " + tallest + " px - scale "
                    + scale.ToString("0.####", System.Globalization.CultureInfo.InvariantCulture));
                DisposePics(pics);
                pics.AddRange(RenderXps(xps, Dpi * scale));
                if (pics.Count == 0)
                {
                    return null;
                }
            }
            Log("tbl " + ord + ": " + pics.Count + " page(s) drawn");

            // One width for all the pages. Where rows were left to break,
            // the border Word draws at such a break is taken out.
            int left = int.MaxValue, right = 0;
            foreach (PagePic p in pics)
            {
                left = Math.Min(left, p.Left);
                right = Math.Max(right, p.Left + p.Bmp.Width);
                if (p.Cut)
                {
                    Console.WriteLine("TBLCUT " + ord + " "
                        + Mm((float)(p.Bmp.Height / (Dpi * scale) * 25.4)));
                }
            }
            var lines = new System.Text.StringBuilder();
            for (int i = 0; i < pics.Count; i++)
            {
                if (pics[i].Bmp.Width != right - left)
                {
                    Bitmap wide = OnWhite(pics[i].Bmp, right - left, pics[i].Left - left);
                    pics[i].Bmp.Dispose();
                    pics[i].Bmp = wide;
                }
                Bitmap bmp = pics[i].Bmp;
                if (rowsBreak && pics.Count > 1)
                {
                    if (i > 0)
                    {
                        EraseJointBorder(bmp, true);
                    }
                    if (i < pics.Count - 1)
                    {
                        EraseJointBorder(bmp, false);
                    }
                }
                string name = i == 0
                    ? string.Format("tbl{0:D4}.tif", ord)
                    : string.Format("tbl{0:D4}_{1:D2}.tif", ord, i + 1);
                bmp.SetResolution(Dpi, Dpi);
                SaveLzw(bmp, Path.Combine(outdir, name));
                lines.Append(ord + "\t" + (i + 1) + "\t" + Mm(bmp.Width / Dpi * 25.4f)
                             + "\t" + Mm(bmp.Height / Dpi * 25.4f) + "\tpage\t"
                             + scale.ToString("0.####", System.Globalization.CultureInfo.InvariantCulture)
                             + "\n");
            }
            Log("tbl " + ord + ": saved");
            return lines.ToString();
        }
        finally
        {
            DisposePics(pics);
            if (otherHeight)
            {
                try { SetTextHeight(ps, PageBodyMm); } catch { }
            }
            Release((object)ps);
            Release((object)range);
            if (!Trace)
            {
                foreach (string s in new[] { "a", "b", "c", "d" })
                {
                    try { File.Delete(stem + s + ".xps"); } catch { }
                }
            }
        }
    }

    // The section's text area `mm` tall (the sheet at most Word's 22 in).
    private static void SetTextHeight(dynamic ps, double mm)
    {
        double pt = mm / 25.4 * 72.0 + 2 * TallMarginPt;
        ps.PageHeight = (float)Math.Min(pt, TallPagePt);
    }

    // The range alone to XPS: Word lays it out from the top of a page of its
    // section, without header and footer, over as many pages as it takes.
    private static void ExportRange(dynamic range, string xps)
    {
        try { File.Delete(xps); } catch { }
        // (OutputFileName, ExportFormat = wdExportFormatXPS, OpenAfterExport,
        //  OptimizeFor = print, ExportCurrentPage = false (the range only),
        //  Item = content without markup, IncludeDocProps, KeepIRM,
        //  CreateBookmarks = none, DocStructureTags, BitmapMissingFonts,
        //  UseISO19005_1)
        range.ExportAsFixedFormat(xps, 18, false, 0, false, 0, false, false, 0,
                                  false, true, false);
        if (!File.Exists(xps))
        {
            throw new InvalidOperationException("no XPS written");
        }
    }

    // A quick look at an XPS file: its page count, and for the first
    // `maxPages` pages that hold ink the width and height of that ink in mm.
    private static List<double[]> ProbeXps(string xps, int maxPages, out int pageCount)
    {
        var list = new List<double[]>();
        using (var doc = new System.Windows.Xps.Packaging.XpsDocument(xps, FileAccess.Read))
        {
            System.Windows.Documents.DocumentPaginator pg =
                doc.GetFixedDocumentSequence().DocumentPaginator;
            pg.ComputePageCount();
            pageCount = pg.PageCount;
            for (int i = 0; i < pageCount && list.Count < maxPages; i++)
            {
                System.Windows.Documents.DocumentPage page = pg.GetPage(i);
                try
                {
                    using (Bitmap bmp = RenderPage(page, ProbeDpi))
                    {
                        Rectangle b = FindContentBounds(bmp);
                        if (!b.IsEmpty)
                        {
                            // FindContentBounds pads the ink (less where
                            // it meets the edge of the sheet)
                            list.Add(new[]
                            {
                                (b.Width - 2 * CropPaddingPx) / ProbeDpi * 25.4,
                                (b.Height - 2 * CropPaddingPx) / ProbeDpi * 25.4
                            });
                        }
                    }
                }
                finally
                {
                    page.Dispose();
                }
            }
        }
        return list;
    }

    // The pages of an XPS file that hold ink, drawn at `dpi` and cropped to
    // the ink.
    private static List<PagePic> RenderXps(string xps, double dpi)
    {
        var list = new List<PagePic>();
        using (var doc = new System.Windows.Xps.Packaging.XpsDocument(xps, FileAccess.Read))
        {
            System.Windows.Documents.DocumentPaginator pg =
                doc.GetFixedDocumentSequence().DocumentPaginator;
            pg.ComputePageCount();
            for (int i = 0; i < pg.PageCount; i++)
            {
                System.Windows.Documents.DocumentPage page = pg.GetPage(i);
                try
                {
                    using (Bitmap bmp = RenderPage(page, dpi))
                    {
                        Rectangle b = FindContentBounds(bmp);
                        if (b.IsEmpty)
                        {
                            continue;
                        }
                        var p = new PagePic();
                        p.Bmp = bmp.Clone(b, PixelFormat.Format32bppArgb);
                        p.Left = b.Left;
                        p.Cut = b.Bottom >= bmp.Height;
                        list.Add(p);
                    }
                }
                finally
                {
                    page.Dispose();
                }
            }
        }
        return list;
    }

    // One XPS page as a bitmap. The add-in (RenderXpsPageToBitmap) paints
    // the page through a VisualBrush; that goes through an intermediate
    // bitmap and comes out soft (a 2 px border spread over 3-5 gray pixels).
    // Here the page's own visual is drawn straight into the bitmap.
    private static Bitmap RenderPage(System.Windows.Documents.DocumentPage page, double dpi)
    {
        int w = Math.Max(1, (int)Math.Ceiling(page.Size.Width * dpi / 96.0));
        int h = Math.Max(1, (int)Math.Ceiling(page.Size.Height * dpi / 96.0));
        var rtb = new System.Windows.Media.Imaging.RenderTargetBitmap(
            w, h, dpi, dpi, System.Windows.Media.PixelFormats.Pbgra32);
        var white = new System.Windows.Media.DrawingVisual();
        using (System.Windows.Media.DrawingContext dc = white.RenderOpen())
        {
            // white beyond the sheet too: its size is rarely a whole number
            // of pixels, and a half-covered last row or column of the bitmap
            // would count as ink
            dc.DrawRectangle(System.Windows.Media.Brushes.White, null,
                new System.Windows.Rect(-2, -2, page.Size.Width + 4, page.Size.Height + 4));
        }
        rtb.Render(white);
        if (CrispLines)
        {
            // Borders and shading on whole pixels, as in the EMF pictures:
            // antialiased, a border is 2 px here and 3 px there once the
            // picture is 1-bit. Text keeps its antialiasing.
            System.Windows.Media.RenderOptions.SetEdgeMode(
                page.Visual, System.Windows.Media.EdgeMode.Aliased);
        }
        rtb.Render(page.Visual);
        var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
        BitmapData bd = bmp.LockBits(new Rectangle(0, 0, w, h),
                                     ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
        try
        {
            rtb.CopyPixels(new System.Windows.Int32Rect(0, 0, w, h), bd.Scan0,
                           bd.Stride * h, bd.Stride);
        }
        finally
        {
            bmp.UnlockBits(bd);
        }
        return bmp;
    }

    // `src` on a white picture `width` px wide, `dx` px from its left edge.
    private static Bitmap OnWhite(Bitmap src, int width, int dx)
    {
        int h = src.Height;
        var dst = new Bitmap(width, h, PixelFormat.Format32bppArgb);
        BitmapData s = src.LockBits(new Rectangle(0, 0, src.Width, h),
                                    ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        BitmapData t = dst.LockBits(new Rectangle(0, 0, width, h),
                                    ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
        try
        {
            int ss = Math.Abs(s.Stride), ts = Math.Abs(t.Stride);
            byte[] sb = new byte[ss * h];
            byte[] tb = new byte[ts * h];
            Marshal.Copy(s.Scan0, sb, 0, sb.Length);
            for (int i = 0; i < tb.Length; i++)
            {
                tb[i] = 0xFF;
            }
            int n = Math.Min(src.Width, width - dx) * 4;
            for (int y = 0; y < h; y++)
            {
                Buffer.BlockCopy(sb, y * ss, tb, y * ts + dx * 4, n);
            }
            Marshal.Copy(tb, 0, t.Scan0, tb.Length);
        }
        finally
        {
            src.UnlockBits(s);
            dst.UnlockBits(t);
        }
        return dst;
    }

    // The add-in's RemoveContinuationBorders: where a row runs on to the next
    // page Word closes it with a border on both pages. White out that line -
    // the first pixel row within 48 px of the edge that is mostly dark.
    private static void EraseJointBorder(Bitmap bmp, bool top)
    {
        int w = bmp.Width, h = bmp.Height;
        BitmapData d = bmp.LockBits(new Rectangle(0, 0, w, h),
                                    ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
        try
        {
            int stride = Math.Abs(d.Stride);
            byte[] buf = new byte[stride * h];
            Marshal.Copy(d.Scan0, buf, 0, buf.Length);
            int found = -1;
            for (int k = 0; k < Math.Min(48, h) && found < 0; k++)
            {
                int y = top ? k : h - 1 - k;
                int dark = 0, row = y * stride;
                for (int x = 0; x < w; x++)
                {
                    int p = row + x * 4;
                    if (buf[p] < 220 && buf[p + 1] < 220 && buf[p + 2] < 220)
                    {
                        dark++;
                    }
                }
                if (dark >= w * 0.60)
                {
                    found = y;
                }
            }
            if (found >= 0)
            {
                for (int y = Math.Max(0, found - 4); y <= Math.Min(h - 1, found + 4); y++)
                {
                    int row = y * stride;
                    for (int x = 0; x < w * 4; x++)
                    {
                        buf[row + x] = 0xFF;
                    }
                }
                Marshal.Copy(buf, 0, d.Scan0, buf.Length);
            }
        }
        finally
        {
            bmp.UnlockBits(d);
        }
    }

    private static void DisposePics(List<PagePic> pics)
    {
        foreach (PagePic p in pics)
        {
            if (p.Bmp != null)
            {
                p.Bmp.Dispose();
                p.Bmp = null;
            }
        }
        pics.Clear();
    }

    // --- clipboard ---------------------------------------------------------

    private static byte[] RangeEmfBits(dynamic range)
    {
        try
        {
            byte[] b = range.EnhMetaFileBits as byte[];
            return b != null && b.Length > 0 ? b : null;
        }
        catch
        {
            return null;
        }
    }

    private static byte[] CopyRangeAsEmf(dynamic range)
    {
        for (int attempt = 0; attempt < 12; attempt++)
        {
            try
            {
                OpenClipboard(IntPtr.Zero);
                EmptyClipboard();
                CloseClipboard();
            }
            catch { }

            try { range.CopyAsPicture(); }
            catch (Exception ex)
            {
                Console.Error.WriteLine("CopyAsPicture: " + ex.Message);
            }

            byte[] emf = ReadClipboardEmf();
            if (emf != null && emf.Length > 0)
            {
                return emf;
            }
            Application.DoEvents();
            Thread.Sleep(200);
        }
        return null;
    }

    private static byte[] ReadClipboardEmf()
    {
        try
        {
            if (!OpenClipboard(IntPtr.Zero))
            {
                return null;
            }
            IntPtr h = GetClipboardData(CF_ENHMETAFILE);
            if (h == IntPtr.Zero)
            {
                return null;
            }
            IntPtr copy = CopyEnhMetaFile(h, null);
            if (copy == IntPtr.Zero)
            {
                return null;
            }
            try
            {
                uint n = GetEnhMetaFileBits(copy, 0, null);
                if (n == 0)
                {
                    return null;
                }
                byte[] buf = new byte[n];
                GetEnhMetaFileBits(copy, n, buf);
                return buf;
            }
            finally
            {
                DeleteEnhMetaFile(copy);
            }
        }
        catch
        {
            return null;
        }
        finally
        {
            CloseClipboard();
        }
    }

    // --- equation EMF unclip ----------------------------------------------

    private const uint EMR_EXTTEXTOUTA = 83;
    private const uint EMR_EXTTEXTOUTW = 84;
    private const uint EMR_EOF = 14;
    private const uint ETO_CLIPPED = 0x4;

    // Word's CopyAsPicture of an OMath gives a picture one text line tall
    // (18pt) and draws every glyph with ETO_CLIPPED to that line box, so a
    // fraction's numerator top and its whole denominator are cut off even
    // though their text records are in the EMF. Clear ETO_CLIPPED on the text
    // records and grow the header's bounds/frame vertically to cover every
    // non-blank text baseline (plus one line of margin each side); the
    // render is trimmed afterwards anyway. Tables are not touched — their
    // per-cell text clipping is real.
    private static byte[] UnclipEquationEmf(byte[] src)
    {
        if (src == null || src.Length < 88 || BitConverter.ToUInt32(src, 0) != 1)
        {
            return src;
        }
        byte[] emf = (byte[])src.Clone();
        int bTop = BitConverter.ToInt32(emf, 12), bBottom = BitConverter.ToInt32(emf, 20);
        int fTop = BitConverter.ToInt32(emf, 28), fBottom = BitConverter.ToInt32(emf, 36);
        int devY = BitConverter.ToInt32(emf, 76), mmY = BitConverter.ToInt32(emf, 84);
        if (devY <= 0 || mmY <= 0)
        {
            return src;
        }
        double hmmPerPx = mmY * 100.0 / devY;            // frame unit: 0.01 mm
        int lineH = Math.Max(1, (int)Math.Round((fBottom - fTop) / hmmPerPx));
        int minY = int.MaxValue, maxY = int.MinValue;

        int off = 0;
        while (off + 8 <= emf.Length)
        {
            uint type = BitConverter.ToUInt32(emf, off);
            int size = BitConverter.ToInt32(emf, off + 4);
            if (size < 8 || off + size > emf.Length || type == EMR_EOF)
            {
                break;
            }
            if ((type == EMR_EXTTEXTOUTW || type == EMR_EXTTEXTOUTA) && size >= 76)
            {
                // EMRTEXT at +36: ptlReference(x,y) nChars offString options rcl offDx
                int y = BitConverter.ToInt32(emf, off + 40);
                int nChars = BitConverter.ToInt32(emf, off + 44);
                int offString = BitConverter.ToInt32(emf, off + 48);
                uint options = BitConverter.ToUInt32(emf, off + 52);
                BitConverter.GetBytes(options & ~ETO_CLIPPED).CopyTo(emf, off + 52);
                if (!IsBlankText(emf, off + offString, nChars, type == EMR_EXTTEXTOUTW))
                {
                    minY = Math.Min(minY, y);
                    maxY = Math.Max(maxY, y);
                }
            }
            off += size;
        }
        if (minY == int.MaxValue)
        {
            return emf;
        }
        // baselines -> glyph extent: one line height above the top baseline
        // and below the bottom one is ample for ascenders/descenders. (Word's
        // equation EMFs are MM_TEXT with origin 0, so the logical baselines
        // are already in the header's device units.)
        int newTop = Math.Min(bTop, minY - lineH);
        int newBottom = Math.Max(bBottom, maxY + lineH);
        BitConverter.GetBytes(newTop).CopyTo(emf, 12);
        BitConverter.GetBytes(newBottom).CopyTo(emf, 20);
        BitConverter.GetBytes(fTop - (int)Math.Round((bTop - newTop) * hmmPerPx)).CopyTo(emf, 28);
        BitConverter.GetBytes(fBottom + (int)Math.Round((newBottom - bBottom) * hmmPerPx)).CopyTo(emf, 36);
        return emf;
    }

    private static bool IsBlankText(byte[] emf, int at, int nChars, bool wide)
    {
        int width = wide ? 2 : 1;
        if (nChars <= 0 || at < 0 || at + nChars * width > emf.Length)
        {
            return true;
        }
        for (int i = 0; i < nChars; i++)
        {
            int c = wide ? BitConverter.ToUInt16(emf, at + 2 * i) : emf[at + i];
            if (!char.IsWhiteSpace((char)c))
            {
                return false;
            }
        }
        return true;
    }

    // --- render + trim + save ----------------------------------------------

    // equations (tables go through RenderTable / RenderCropped)
    private static void SaveTrimmedTiff(byte[] emfBytes, string outTif,
                                        out float wMm, out float hMm)
    {
        string tmp = Path.Combine(Path.GetTempPath(), "eqr_" + Guid.NewGuid().ToString("N") + ".emf");
        wMm = hMm = 0;
        try
        {
            File.WriteAllBytes(tmp, emfBytes);
            using (var mf = new Metafile(tmp))
            {
                // physical size of the rendered range (mm)
                float hres = mf.HorizontalResolution;
                float vres = mf.VerticalResolution;
                if (hres <= 0) hres = 96f;
                if (vres <= 0) vres = 96f;
                float origWmm = mf.Width / hres * 25.4f;
                float origHmm = mf.Height / vres * 25.4f;

                int w = Math.Max(1, (int)Math.Ceiling(origWmm / 25.4f * Dpi));
                int h = Math.Max(1, (int)Math.Ceiling(origHmm / 25.4f * Dpi));
                FitWithin(ref w, ref h,
                          MmToPx(MaxWidthMm), MmToPx(MaxHeightMm));

                using (var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb))
                {
                    bmp.SetResolution(Dpi, Dpi);
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.Clear(Color.White);
                        g.SmoothingMode = SmoothingMode.HighQuality;
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.CompositingQuality = CompositingQuality.HighQuality;
                        g.DrawImage(mf, new Rectangle(0, 0, w, h));
                    }
                    Rectangle bounds = FindContentBounds(bmp);
                    if (bounds.IsEmpty)
                    {
                        throw new InvalidOperationException("empty render");
                    }
                    using (Bitmap cropped = bmp.Clone(bounds, bmp.PixelFormat))
                    {
                        using (Bitmap mono = ToMonochrome(cropped))
                        {
                            mono.SetResolution(Dpi, Dpi);
                            SaveGroup4(mono, outTif);
                        }
                        // display size = physical size scaled by trim ratio
                        wMm = origWmm * (float)bounds.Width / w;
                        hMm = origHmm * (float)bounds.Height / h;
                    }
                }
            }
        }
        finally
        {
            try { File.Delete(tmp); } catch { }
        }
    }

    private static Rectangle FindContentBounds(Bitmap bmp)
    {
        BitmapData data = bmp.LockBits(
            new Rectangle(0, 0, bmp.Width, bmp.Height),
            ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        int minX = bmp.Width, minY = bmp.Height, maxX = -1, maxY = -1;
        try
        {
            int stride = Math.Abs(data.Stride);
            byte[] buf = new byte[stride * bmp.Height];
            Marshal.Copy(data.Scan0, buf, 0, buf.Length);
            for (int y = 0; y < bmp.Height; y++)
            {
                int row = y * stride;
                for (int x = 0; x < bmp.Width; x++)
                {
                    int p = row + x * 4;
                    byte b = buf[p], g = buf[p + 1], r = buf[p + 2], a = buf[p + 3];
                    if (a > 5 && !(r > 250 && g > 250 && b > 250))
                    {
                        if (x < minX) minX = x;
                        if (y < minY) minY = y;
                        if (x > maxX) maxX = x;
                        if (y > maxY) maxY = y;
                    }
                }
            }
        }
        finally
        {
            bmp.UnlockBits(data);
        }
        if (maxX < minX || maxY < minY)
        {
            return Rectangle.Empty;
        }
        minX = Math.Max(0, minX - CropPaddingPx);
        minY = Math.Max(0, minY - CropPaddingPx);
        maxX = Math.Min(bmp.Width - 1, maxX + CropPaddingPx);
        maxY = Math.Min(bmp.Height - 1, maxY + CropPaddingPx);
        return Rectangle.FromLTRB(minX, minY, maxX + 1, maxY + 1);
    }

    private static Bitmap ToMonochrome(Bitmap src)
    {
        var mono = new Bitmap(src.Width, src.Height, PixelFormat.Format1bppIndexed);
        ColorPalette pal = mono.Palette;
        pal.Entries[0] = Color.Black;
        pal.Entries[1] = Color.White;
        mono.Palette = pal;

        BitmapData sd = src.LockBits(new Rectangle(0, 0, src.Width, src.Height),
                                     ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        BitmapData md = mono.LockBits(new Rectangle(0, 0, mono.Width, mono.Height),
                                      ImageLockMode.WriteOnly, PixelFormat.Format1bppIndexed);
        try
        {
            int ss = Math.Abs(sd.Stride), ms = Math.Abs(md.Stride);
            byte[] sbuf = new byte[ss * src.Height];
            byte[] mbuf = new byte[ms * mono.Height];
            Marshal.Copy(sd.Scan0, sbuf, 0, sbuf.Length);
            for (int i = 0; i < mbuf.Length; i++) mbuf[i] = 0xFF;
            for (int y = 0; y < src.Height; y++)
            {
                int sr = y * ss, mr = y * ms;
                for (int x = 0; x < src.Width; x++)
                {
                    int p = sr + x * 4;
                    int lum = (sbuf[p + 2] * 299 + sbuf[p + 1] * 587 + sbuf[p] * 114) / 1000;
                    if (lum < 200)
                    {
                        mbuf[mr + (x >> 3)] &= (byte)~(0x80 >> (x & 7));
                    }
                }
            }
            Marshal.Copy(mbuf, 0, md.Scan0, mbuf.Length);
        }
        finally
        {
            src.UnlockBits(sd);
            mono.UnlockBits(md);
        }
        return mono;
    }

    private static void SaveGroup4(Image img, string path)
    {
        ImageCodecInfo codec = ImageCodecInfo.GetImageEncoders()
            .FirstOrDefault(c => c.FormatID == ImageFormat.Tiff.Guid);
        using (var ep = new EncoderParameters(1))
        {
            ep.Param[0] = new EncoderParameter(
                System.Drawing.Imaging.Encoder.Compression,
                Convert.ToInt64(EncoderValue.CompressionCCITT4));
            img.Save(path, codec, ep);
        }
    }

    // color/gray render for docx2hlt's own bilevel step (tables)
    private static void SaveLzw(Image img, string path)
    {
        ImageCodecInfo codec = ImageCodecInfo.GetImageEncoders()
            .FirstOrDefault(c => c.FormatID == ImageFormat.Tiff.Guid);
        using (var ep = new EncoderParameters(1))
        {
            ep.Param[0] = new EncoderParameter(
                System.Drawing.Imaging.Encoder.Compression,
                Convert.ToInt64(EncoderValue.CompressionLZW));
            img.Save(path, codec, ep);
        }
    }

    private static void FitWithin(ref int w, ref int h, int maxW, int maxH)
    {
        if (w <= maxW && h <= maxH) return;
        double s = Math.Min(maxW / (double)w, maxH / (double)h);
        w = Math.Max(1, (int)Math.Floor(w * s));
        h = Math.Max(1, (int)Math.Floor(h * s));
    }

    // Invariant culture: a comma-decimal locale would write "12,5" and break
    // docx2hlt's float() parse of the map files.
    private static string Mm(float mm)
    {
        return mm.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);
    }

    private static int MmToPx(float mm)
    {
        return Math.Max(1, (int)Math.Ceiling(mm / 25.4f * Dpi));
    }

    private static bool ContainsDeletedRevision(dynamic range)
    {
        try
        {
            dynamic revs = range.Revisions;
            int n = revs.Count;
            for (int i = 1; i <= n; i++)
            {
                dynamic rev = revs[i];
                try
                {
                    int t = rev.Type;   // 2=delete,14=movedFrom,17=cellDeletion
                    if (t == 2 || t == 14 || t == 17) return true;
                }
                finally { Release((object)rev); }
            }
            Release((object)revs);
        }
        catch { }
        return false;
    }

    private static void Release(object o)
    {
        if (o != null && Marshal.IsComObject(o))
        {
            Marshal.ReleaseComObject(o);
        }
    }
}
