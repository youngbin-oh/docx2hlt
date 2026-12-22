// DocCmp.exe — compare a source .docx against a converted .rtf and write a
// Word tracked-changes comparison document.
//
//   DocCmp.exe original.docx converted.rtf out.compare.docx
//
// Uses Word COM (late binding — no PIA dependency), same pattern as
// EqRender.cs. CompareDocuments produces a new document where every
// difference between the source and the round-tripped RTF appears as a
// tracked insertion/deletion — exactly what a reviewer needs to see what
// the hlt conversion changed.
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;

public class DocCmp
{
    static object M = Type.Missing;

    static object Call(object obj, string name, params object[] args)
    {
        return obj.GetType().InvokeMember(name,
            BindingFlags.InvokeMethod | BindingFlags.OptionalParamBinding,
            null, obj, args);
    }

    static object Prop(object obj, string name, params object[] args)
    {
        return obj.GetType().InvokeMember(name, BindingFlags.GetProperty,
            null, obj, args.Length > 0 ? args : null);
    }

    static void SetProp(object obj, string name, object val)
    {
        obj.GetType().InvokeMember(name, BindingFlags.SetProperty,
            null, obj, new object[] { val });
    }

    static string ParaText(object rng)
    {
        return ((string)Prop(rng, "Text")).Trim('\r', '\a', '\n', ' ', '\t',
            '\u000b');
    }

    // With CompareTables off, a source table the conversion turned into an
    // image (hlt tables are TIFF) vanishes from the compare doc without a
    // trace: only the image shows up as inserted. With CompareTables on, Word
    // puts that image inside the first cell of the deleted table, untracked,
    // so Accept All would drop the image too. Instead copy each source table
    // that has no table at its spot in the compare doc back in, right after
    // the nearest non-empty paragraph before it (e.g. 【표 1】), and delete it
    // with tracking on — it then reads as a tracked table deletion next to
    // the inserted image.
    // Replace the untracked range `sr` by a copy of itself, inserted tracked.
    static void MarkInserted(object dCmp, object sr)
    {
        int a = (int)Prop(sr, "Start"), b = (int)Prop(sr, "End");
        SetProp(dCmp, "TrackRevisions", true);
        SetProp(Call(dCmp, "Range", a, a), "FormattedText",
                Prop(sr, "FormattedText"));
        SetProp(dCmp, "TrackRevisions", false);
        int len = b - a;
        Call(Call(dCmp, "Range", a + len, b + len), "Delete");
    }

    // Letters with a combining mark in `s`, typed as two chars or as one.
    static int MarkedLetters(string s)
    {
        int n = 0;
        bool on = false;
        foreach (char c in (s ?? "").Normalize(System.Text.NormalizationForm.FormD))
        {
            bool mark = System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c)
                == System.Globalization.UnicodeCategory.NonSpacingMark;
            if (mark && !on) n++;
            on = mark;
        }
        return n;
    }

    // The one untracked inline picture that is exactly [a, a+1), or null.
    static object UntrackedPicture(object dCmp, int a)
    {
        if (a < 0) return null;
        object r = Call(dCmp, "Range", a, a + 1);
        if ((int)Prop(Prop(r, "InlineShapes"), "Count") != 1 ||
            (int)Prop(Prop(r, "Revisions"), "Count") > 0)
            return null;
        return r;
    }

    // docx2hlt puts a typed letter with a combining mark (x + U+0303) in as a
    // small picture. Word's compare shows the letter as deleted but leaves the
    // picture untracked: mark the pictures standing next to such a deletion as
    // inserted, so that accept / reject all give either version whole. Word
    // puts the picture before the deletion, or, when the text before it is
    // struck and rewritten too, after that insertion.
    static int MarkCombiningPictures(object app, object dOrig, object dCmp)
    {
        if (MarkedLetters((string)Prop(Prop(dOrig, "Content"), "Text")) == 0)
            return 0;
        var dels = new System.Collections.Generic.List<int[]>();
        var ins = new System.Collections.Generic.Dictionary<int, int>();
        foreach (object rev in (System.Collections.IEnumerable)
                 Prop(dCmp, "Revisions"))
        {
            int type = (int)Prop(rev, "Type");
            if (type != 1 && type != 2) continue;   // insert, delete
            object r = Prop(rev, "Range");
            int a = (int)Prop(r, "Start"), b = (int)Prop(r, "End");
            if (type == 1) { ins[a] = b; continue; }
            int n = MarkedLetters((string)Prop(r, "Text"));
            if (n > 0) dels.Add(new[] { a, b, n });
        }
        object oldTrack = Prop(dCmp, "TrackRevisions");
        object oldUser = Prop(app, "UserName");
        int done = 0;
        try
        {
            SetProp(app, "UserName", "비교");
            // from the end: marking keeps every earlier position
            for (int i = dels.Count - 1; i >= 0; i--)
            {
                int a = dels[i][0], b = dels[i][1], left = dels[i][2];
                int e;
                while (ins.TryGetValue(b, out e) && e > b) b = e;
                object pic;
                if (b > dels[i][1])
                    for (int at = b + left - 1; at >= b; at--)
                        if ((pic = UntrackedPicture(dCmp, at)) != null)
                        {
                            MarkInserted(dCmp, pic);
                            left--; done++;
                        }
                for (int at = a - 1; left > 0 &&
                     (pic = UntrackedPicture(dCmp, at)) != null; at--)
                {
                    MarkInserted(dCmp, pic);
                    left--; done++;
                }
            }
        }
        finally
        {
            try { SetProp(dCmp, "TrackRevisions", oldTrack); } catch { }
            try { SetProp(app, "UserName", oldUser); } catch { }
        }
        return done;
    }

    // Word's compare leaves the table's replacement image as an untracked run
    // (only its paragraph mark is a revision), so Reject All would keep it.
    // Re-insert each image of the picture-only paragraphs right after `pos`
    // with tracking on and drop the untracked original. A long table is
    // several pictures (cut between rows), each in a paragraph of its own:
    // every picture-only paragraph in a row is taken, up to the first
    // paragraph with text.
    static void MarkImagesInserted(object dCmp, int pos)
    {
        int docEnd = (int)Prop(Prop(dCmp, "Content"), "End");
        object paras = Prop(Call(dCmp, "Range", pos, Math.Min(pos + 1, docEnd)),
                            "Paragraphs");
        if ((int)Prop(paras, "Count") == 0) return;
        object para = Call(paras, "Item", 1);
        bool seen = false;          // a picture paragraph was handled
        int blanks = 0;             // empty paragraphs before the first one
        for (int k = 0; k < 60 && para != null; k++)
        {
            object pr = Prop(para, "Range");
            object shapes = Prop(pr, "InlineShapes");
            int ns = (int)Prop(shapes, "Count");
            string txt = ParaText(pr).Replace("/", "").Replace("\u0001", "");
            if (txt.Length > 0) break;                // text: past the table
            if (ns == 0 && (seen || ++blanks >= 3)) break;
            for (int s = ns; s >= 1; s--)
            {
                object sr = Prop(Call(shapes, "Item", s), "Range");
                if ((int)Prop(Prop(sr, "Revisions"), "Count") > 0) continue;
                MarkInserted(dCmp, sr);
            }
            if (ns > 0) seen = true;
            try { para = Call(para, "Next"); } catch { para = null; }
        }
        SetProp(dCmp, "TrackRevisions", false);
    }

    // The .hlt keeps no fields: a HYPERLINK, REF, SEQ ... field becomes its
    // result text. Compared as is, Word marks every such field in the source
    // as deleted and its (identical) text as inserted, CompareFields off or
    // not - e.g. ClaimMaster's "potentially limiting language" HYPERLINK
    // fields around words such as "necessarily". So the source's fields are
    // turned into their result text first, in this read-only copy only.
    // Fields that carry a picture or an object stay (EMBED, LINK,
    // INCLUDEPICTURE, EQ, or any whose result holds an inline shape).
    static int UnlinkFields(object doc)
    {
        object fields = Prop(Prop(doc, "Content"), "Fields");
        int n = (int)Prop(fields, "Count"), done = 0;
        for (int i = n; i >= 1; i--)
        {
            object f = Call(fields, "Item", i);
            int type = (int)Prop(f, "Type");
            // wdFieldEmbed 58, wdFieldLink 56, wdFieldIncludePicture 67,
            // wdFieldFormula/EQ 49
            if (type == 58 || type == 56 || type == 67 || type == 49)
                continue;
            object res = Prop(f, "Result");
            if (res != null &&
                (int)Prop(Prop(res, "InlineShapes"), "Count") > 0)
                continue;
            Call(f, "Unlink");
            done++;
        }
        return done;
    }

    // 【】 and [] dropped: the PCT form's rtf writes 【표 1】 as [표 1], and
    // the compare doc then holds 【[표 1】] (old brackets deleted, new ones
    // inserted), which the anchor text no longer matches as a whole
    static string NoBrackets(string s)
    {
        return s.Replace("【", "").Replace("】", "").Replace("[", "")
                .Replace("]", "").Trim();
    }

    // Range.Find for `text` in dCmp from `from` on; null when not found
    static object FindFrom(object dCmp, int from, string text)
    {
        int docEnd = (int)Prop(Prop(dCmp, "Content"), "End");
        if (from >= docEnd) return null;
        object rng = Call(dCmp, "Range", from, docEnd);
        object find = Prop(rng, "Find");
        Call(find, "ClearFormatting");
        SetProp(find, "Text", text.Replace("^", "^^"));
        SetProp(find, "Forward", true);
        SetProp(find, "Wrap", 0);            // wdFindStop
        SetProp(find, "MatchWildcards", false);
        SetProp(find, "MatchCase", true);
        return (bool)Call(find, "Execute") ? rng : null;
    }

    // End of the compare-doc paragraph holding `anchor`, or -1. A paragraph
    // that is the anchor and nothing else is taken before one that merely
    // contains it: the anchor is mostly a caption ("Table 3"), and a
    // sentence mentioning the table ("... given by Table 3.") comes first -
    // the table used to be put back after that sentence. Falls back
    // to the bracket-free text when only the brackets differ: that core must
    // then be the whole paragraph, so "표 1" in body text is not taken.
    static int FindAnchorEnd(object dCmp, int from, string anchor)
    {
        int first = -1, at = from;
        for (int tries = 0; tries < 200; tries++)
        {
            object hit = FindFrom(dCmp, at, anchor);
            if (hit == null) break;
            object hp = Prop(Call(Prop(hit, "Paragraphs"), "Item", 1), "Range");
            int end = (int)Prop(hp, "End");
            if (ParaText(hp) == anchor) return end;
            if (first < 0) first = end;
            at = Math.Max((int)Prop(hit, "End"), at + 1);
        }
        if (first >= 0) return first;
        object rng;
        string core = NoBrackets(anchor);
        if (core.Length == 0 || core == anchor) return -1;
        for (int tries = 0; tries < 200; tries++)
        {
            rng = FindFrom(dCmp, from, core);
            if (rng == null) return -1;
            object pr = Prop(Call(Prop(rng, "Paragraphs"), "Item", 1), "Range");
            if (NoBrackets(ParaText(pr)) == core)
                return (int)Prop(pr, "End");
            from = (int)Prop(rng, "End");
        }
        return -1;
    }

    // the table that starts at position `p` of dCmp, or null
    static object TableAt(object dCmp, int p)
    {
        int docEnd = (int)Prop(Prop(dCmp, "Content"), "End");
        if (p >= docEnd) return null;
        object ts = Prop(Call(dCmp, "Range", p, p + 1), "Tables");
        return (int)Prop(ts, "Count") > 0 ? Call(ts, "Item", 1) : null;
    }

    // The table at `p`, or in one of the next two paragraphs when those are
    // short label lines (【표 N】 / [표 N], up to 20 characters); else null.
    static object SurvivingTable(object dCmp, int p, int docEnd)
    {
        object here = Call(dCmp, "Range", p, p);
        if ((bool)Prop(here, "Information", 12))           // wdWithInTable
            return Call(Prop(here, "Tables"), "Item", 1);
        int at = p;
        for (int k = 0; k < 3 && at < docEnd; k++)
        {
            object t = TableAt(dCmp, at);
            if (t != null) return t;
            object para = Call(Prop(Call(dCmp, "Range", at, at), "Paragraphs"), "Item", 1);
            object pr = Prop(para, "Range");
            string s = ParaText(pr);
            if (s.Length > 20) return null;
            int next = (int)Prop(pr, "End");
            if (next <= at) return null;
            at = next;
        }
        return null;
    }

    static int RestoreDeletedTables(object app, object dOrig, object dCmp)
    {
        object tables = Prop(dOrig, "Tables");
        int n = (int)Prop(tables, "Count");
        if (n == 0) return 0;
        string author = "비교";      // Word's Korean compare author
        object revs = Prop(dCmp, "Revisions");
        if ((int)Prop(revs, "Count") > 0)
            author = (string)Prop(Call(revs, "Item", 1), "Author");
        string oldUser = (string)Prop(app, "UserName");
        bool oldTrack = (bool)Prop(dCmp, "TrackRevisions");
        int restored = 0, searchFrom = 0;
        try
        {
            SetProp(app, "UserName", author);
            for (int i = 1; i <= n; i++)
            {
                object tRange = Prop(Call(tables, "Item", i), "Range");
                int tStart = (int)Prop(tRange, "Start");
                // anchor: last non-empty paragraph before the table
                string anchor = null;
                object before = Prop(Call(dOrig, "Range", 0, tStart),
                                     "Paragraphs");
                int pc = (int)Prop(before, "Count");
                for (int k = pc; k >= 1 && k > pc - 6 && anchor == null; k--)
                {
                    string s = ParaText(Prop(Call(before, "Item", k), "Range"));
                    if (s.Length > 0) anchor = s;
                }
                if (anchor == null)
                {
                    Console.WriteLine("WARN table " + i +
                        ": no text before it to place a tracked deletion");
                    continue;
                }
                if (anchor.Length > 200) anchor = anchor.Substring(anchor.Length - 200);
                int docEnd = (int)Prop(Prop(dCmp, "Content"), "End");
                int p = FindAnchorEnd(dCmp, searchFrom, anchor);
                if (p < 0)
                {
                    Console.WriteLine("WARN table " + i + ": anchor '" +
                        (anchor.Length > 30 ? anchor.Substring(0, 30) : anchor) +
                        "' not found in the compare doc");
                    continue;
                }
                searchFrom = p;
                if (p >= docEnd) continue;
                // the table survived the conversion: Word compared it already.
                // It may stand a paragraph or two further down: a table put
                // in as a table gets a 【표 N】 line the docx did not have.
                object kept = SurvivingTable(dCmp, p, docEnd);
                if (kept != null)
                {
                    searchFrom = (int)Prop(Prop(kept, "Range"), "End");
                    continue;
                }
                SetProp(dCmp, "TrackRevisions", false);
                SetProp(Call(dCmp, "Range", p, p), "FormattedText",
                        Prop(tRange, "FormattedText"));
                object ins = Prop(Call(dCmp, "Range", p, p + 1), "Tables");
                if ((int)Prop(ins, "Count") == 0)
                {
                    Console.WriteLine("WARN table " + i + ": copy failed");
                    continue;
                }
                object tbl = Call(ins, "Item", 1);
                int tEnd = (int)Prop(Prop(tbl, "Range"), "End");
                MarkImagesInserted(dCmp, tEnd);
                SetProp(dCmp, "TrackRevisions", true);
                Call(tbl, "Delete");
                SetProp(dCmp, "TrackRevisions", false);
                // Word does not track the deletion of a table with merged
                // cells - the copy is simply gone again (and the next
                // tables' anchors were then searched from a stale position:
                // "anchor not found"). Put it back and strike its text out
                // instead; the empty grid stays when the change is accepted.
                if (TableAt(dCmp, p) == null)
                {
                    SetProp(Call(dCmp, "Range", p, p), "FormattedText",
                            Prop(tRange, "FormattedText"));
                    object again = TableAt(dCmp, p);
                    if (again != null)
                    {
                        SetProp(dCmp, "TrackRevisions", true);
                        Call(Prop(again, "Range"), "Delete");
                        SetProp(dCmp, "TrackRevisions", false);
                        Console.WriteLine("NOTE table " + i +
                            ": merged cells - shown with its text struck out");
                    }
                }
                object now = TableAt(dCmp, p);
                searchFrom = now != null
                    ? (int)Prop(Prop(now, "Range"), "End") : p;
                restored++;
            }
        }
        finally
        {
            try { SetProp(dCmp, "TrackRevisions", oldTrack); } catch { }
            try { SetProp(app, "UserName", oldUser); } catch { }
        }
        return restored;
    }

    // NKEditor's RTF names one font, but Word gives its Normal style that font
    // only for ASCII and East Asian text; the rest (curly quotes, dashes ...)
    // falls to the theme's 맑은 고딕 and looked like a changed character.
    static void UseEditorFont(object dCmp)
    {
        object font = Prop(Call(Prop(dCmp, "Styles"), "Item", -1), "Font"); // wdStyleNormal
        string name = (string)Prop(font, "NameFarEast");
        if (!string.IsNullOrEmpty(name) && name == (string)Prop(font, "NameAscii"))
            SetProp(font, "NameOther", name);
    }

    public static int Main(string[] args)
    {
        if (args.Length < 3)
        {
            Console.Error.WriteLine("usage: DocCmp.exe orig.docx conv.rtf out.docx");
            return 2;
        }
        string orig = Path.GetFullPath(args[0]);
        string rev = Path.GetFullPath(args[1]);
        string outp = Path.GetFullPath(args[2]);

        object app = null, docs = null, dOrig = null, dRev = null, dCmp = null;
        try
        {
            Type t = Type.GetTypeFromProgID("Word.Application");
            app = Activator.CreateInstance(t);
            try { Prop(app, "Visible"); } catch { }
            app.GetType().InvokeMember("Visible", BindingFlags.SetProperty,
                null, app, new object[] { false });
            app.GetType().InvokeMember("DisplayAlerts", BindingFlags.SetProperty,
                null, app, new object[] { 0 });   // wdAlertsNone

            docs = Prop(app, "Documents");
            // Open(FileName, ...15 optional)
            object[] oargs = new object[16];
            oargs[0] = orig;
            for (int i = 1; i < oargs.Length; i++) oargs[i] = M;
            oargs[2] = true;                    // ReadOnly: never saved
            dOrig = Call(docs, "Open", oargs);
            try
            {
                int nf = UnlinkFields(dOrig);
                if (nf > 0)
                    Console.WriteLine("NOTE fields unlinked before compare: " + nf);
            }
            catch (Exception ex)
            {
                Console.WriteLine("WARN field unlink failed: " +
                    (ex.InnerException ?? ex).Message);
            }

            object[] rargs = new object[16];
            rargs[0] = rev;
            for (int i = 1; i < rargs.Length; i++) rargs[i] = M;
            dRev = Call(docs, "Open", rargs);

            // CompareDocuments(Original, Revised, Destination, Granularity,
            //   CompareFormatting, CompareCaseChanges, CompareWhitespace,
            //   CompareTables, CompareHeaders, CompareFooters, CompareFootnotes,
            //   CompareTextboxes, CompareFields, CompareComments, CompareMoves,
            //   RevisedAuthor, IgnoreAllComparisonWarnings)
            // Formatting compare is OFF by default: the rtf round-trip loses
            // fonts/spacing anyway, which buries the character-level changes
            // the reviewer actually cares about. '/fmt' turns it back on.
            bool fmt = Array.IndexOf(args, "/fmt") >= 0;
            try
            {
                // named-parameter binding: correct regardless of the Word
                // version's parameter ordering. Formatting compare OFF by
                // default — the rtf round-trip loses fonts/spacing anyway,
                // which buries the character changes reviewers care about.
                object[] cargs = {
                    dOrig, dRev,
                    2,                 // Destination: new doc
                    fmt,               // CompareFormatting
                    fmt,               // CompareTables
                    false, false, false, false, false, false,
                    true               // IgnoreAllComparisonWarnings
                };
                string[] cnames = {
                    "OriginalDocument", "RevisedDocument",
                    "Destination", "CompareFormatting", "CompareTables",
                    "CompareHeaders", "CompareFootnotes",
                    "CompareTextboxes", "CompareFields", "CompareComments",
                    "CompareMoves", "IgnoreAllComparisonWarnings"
                };
                dCmp = app.GetType().InvokeMember("CompareDocuments",
                    BindingFlags.InvokeMethod, null, app, cargs,
                    null, null, cnames);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("named call failed: " +
                    (ex.InnerException ?? ex).Message);
                // fallback: minimal positional call (defaults everything on)
                object[] c2 = new object[14];
                c2[0] = dOrig; c2[1] = dRev;
                for (int i = 2; i < c2.Length; i++) c2[i] = M;
                dCmp = Call(app, "CompareDocuments", c2);
            }
            if (dCmp == null)
            {
                Console.Error.WriteLine("CompareDocuments returned null");
                return 3;
            }

            if (!fmt)
            {
                try
                {
                    int nt = RestoreDeletedTables(app, dOrig, dCmp);
                    if (nt > 0)
                        Console.WriteLine("tables shown as tracked deletions: " + nt);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("WARN table restore failed: " +
                        (ex.InnerException ?? ex).Message);
                }
            }

            if (!fmt)
            {
                try
                {
                    int np = MarkCombiningPictures(app, dOrig, dCmp);
                    if (np > 0)
                        Console.WriteLine("NOTE combining-mark pictures shown as insertions: " + np);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("WARN combining-mark pictures not marked: " +
                        (ex.InnerException ?? ex).Message);
                }
            }

            try { UseEditorFont(dCmp); }
            catch (Exception ex)
            {
                Console.WriteLine("NOTE editor font not set: " +
                    (ex.InnerException ?? ex).Message);
            }

            // SaveAs2(FileName, FileFormat=16 wdFormatDocumentDefault)
            object[] sargs = new object[17];
            sargs[0] = outp; sargs[1] = 16;
            for (int i = 2; i < sargs.Length; i++) sargs[i] = M;
            Call(dCmp, "SaveAs2", sargs);
            Console.WriteLine("OK -> " + outp);
            return 0;
        }
        catch (Exception e)
        {
            Console.Error.WriteLine("DocCmp failed: " + e);
            return 1;
        }
        finally
        {
            // close docs without saving; compare doc already saved
            foreach (object d in new object[] { dCmp, dRev, dOrig })
            {
                if (d == null) continue;
                try { Call(d, "Close", new object[] { 0 }); } catch { }
            }
            if (app != null)
            {
                try { Call(app, "Quit", new object[] { 0, M, M }); } catch { }
                try { Marshal.FinalReleaseComObject(app); } catch { }
            }
        }
    }
}
