using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Remoting.Messaging;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

public sealed class EditingChangeProbe
{
    public sealed class ParagraphState
    {
        public int Start;
        public int Level;
        public string Text;
        public bool CustomStyle;
        public bool Deleted;
        public int End { get { return Deleted ? Start : Start + Text.Length + 1; } }
    }

    private sealed class Cursor
    {
        public int Start;
        public int End;
        public List<ParagraphState> Selected;
    }

    public readonly List<ParagraphState> Paragraphs = new List<ParagraphState>
    {
        new ParagraphState { Start = 0, Text = "Ordinary introduction" },
        new ParagraphState { Start = 100, Level = 1, Text = "First heading" },
        new ParagraphState { Start = 200, Text = "Ordinary body" },
        new ParagraphState { Start = 300, Text = "Ordinary conclusion" }
    };
    public readonly List<string> TocRows = new List<string> { "First heading\t1", "Second heading\t2" };
    public readonly List<int> TocLevels = new List<int>();
    public int TocParagraphLookups;
    public int[] SelectionIndexes = { 0 };
    public bool HasToc = true;
    public string DocumentFilePath;
    public bool RejectHeadingStyles;
    public bool RejectHeadingFind;
    public int HeadingFindCalls;
    public int TocXmlReads;
    public int ParagraphCountReads;
    public int OrdinaryTextReads;
    public Word.Document Document { get; private set; }
    public Word.Window Window { get; private set; }
    public Word.Range SelectionRange { get { return Range(new Cursor { Selected = SelectionIndexes.Select(i => Paragraphs[i]).ToList() }); } }

    public Word.Range TocSelectionRange(int index)
    {
        Word.Range range = null;
        range = Proxy<Word.Range>(call =>
        {
            if (call.MethodName == "get_Start") return 8000 + index * 80;
            if (call.MethodName == "get_End") return 8000 + index * 80 + TocRows[index].Length + 1;
            if (call.MethodName == "get_StoryType") return Word.WdStoryType.wdMainTextStory;
            if (call.MethodName == "get_Text") return TocRows[index] + "\r";
            if (call.MethodName == "get_Duplicate") return range;
            if (call.MethodName == "get_Paragraphs") return Proxy<Word.Paragraphs>(paragraphs =>
            {
                if (paragraphs.MethodName == "get_First") return Proxy<Word.Paragraph>(paragraph =>
                {
                    if (paragraph.MethodName == "get_Range") return range;
                    throw new NotSupportedException(paragraph.MethodName);
                });
                throw new NotSupportedException(paragraphs.MethodName);
            });
            throw new NotSupportedException(call.MethodName);
        });
        return range;
    }

    private static T Proxy<T>(Func<IMethodCallMessage, object> call)
    {
        return (T)NativeHeadingSearchProbe.CreateProxy(typeof(T), call);
    }

    private static Word.Style Style(int level, bool custom)
    {
        return Proxy<Word.Style>(call =>
        {
            if (call.MethodName == "get_BuiltIn") return !custom;
            if (call.MethodName == "get_NameLocal") return custom ? "Custom heading" : level > 0 ? "Titre " + level : "Normal";
            throw new NotSupportedException(call.MethodName);
        });
    }

    private Word.Paragraph Paragraph(ParagraphState state)
    {
        return Proxy<Word.Paragraph>(call =>
        {
            if (call.MethodName == "get_Style") return Style(state.Level, state.CustomStyle);
            if (call.MethodName == "get_Range") return Range(new Cursor { Selected = new List<ParagraphState> { state } });
            throw new NotSupportedException(call.MethodName);
        });
    }

    private Word.Range Range(Cursor cursor)
    {
        return Proxy<Word.Range>(call =>
        {
            switch (call.MethodName)
            {
                case "get_Start": return cursor.Selected == null ? cursor.Start : cursor.Selected[0].Start;
                case "get_End": return cursor.Selected == null ? cursor.End : cursor.Selected[cursor.Selected.Count - 1].End;
                case "get_StoryType": return Word.WdStoryType.wdMainTextStory;
                case "get_Duplicate": return Range(new Cursor { Start = cursor.Start, End = cursor.End, Selected = cursor.Selected });
                case "Expand": return 0;
                case "SetRange":
                    cursor.Start = Convert.ToInt32(call.Args[0]);
                    cursor.End = Convert.ToInt32(call.Args[1]);
                    cursor.Selected = null;
                    return null;
                case "get_Text":
                    if (cursor.Selected == null) throw new Exception("Reading the entire document is forbidden.");
                    if (cursor.Selected.Any(p => p.Level == 0))
                    {
                        OrdinaryTextReads++;
                        throw new Exception("Ordinary paragraph text must not be scanned.");
                    }
                    return string.Join("\r", cursor.Selected.Select(p => p.Text)) + "\r";
                case "get_Find":
                    int level = 0;
                    return Proxy<Word.Find>(find =>
                    {
                        if (find.MethodName == "ClearFormatting") return null;
                        if (find.MethodName == "set_Style") { level = -Convert.ToInt32(find.Args[0]) - 1; return null; }
                        if (find.MethodName != "Execute") throw new NotSupportedException(find.MethodName);
                        if (RejectHeadingFind) throw new System.Runtime.InteropServices.COMException("Word is busy", unchecked((int)0x8001010A));
                        HeadingFindCalls++;
                        ParagraphState match = Paragraphs.FirstOrDefault(p => !p.Deleted && !p.CustomStyle &&
                            p.Level == level && p.Start >= cursor.Start && p.Start < cursor.End);
                        if (match == null) return false;
                        cursor.Selected = new List<ParagraphState> { match };
                        return true;
                    });
                case "get_Paragraphs":
                    return Proxy<Word.Paragraphs>(paragraphs =>
                    {
                        if (cursor.Selected == null)
                        {
                            ParagraphCountReads++;
                            throw new Exception("The document paragraph collection must not be inspected.");
                        }
                        if (paragraphs.MethodName == "get_First") return Paragraph(cursor.Selected[0]);
                        if (paragraphs.MethodName == "GetEnumerator" || paragraphs.MethodName == "get__NewEnum")
                            return cursor.Selected.Select(Paragraph).ToList().GetEnumerator();
                        throw new NotSupportedException(paragraphs.MethodName);
                    });
                default: throw new NotSupportedException(call.MethodName);
            }
        });
    }

    public EditingChangeProbe()
    {
        Word.Styles styles = Proxy<Word.Styles>(call =>
        {
            if (RejectHeadingStyles) throw new System.Runtime.InteropServices.COMException("Word is busy", unchecked((int)0x8001010A));
            if (call.MethodName == "get_Item") return Style(-Convert.ToInt32(call.Args[0]) - 1, false);
            throw new NotSupportedException(call.MethodName);
        });
        Word.Range tocRange = Proxy<Word.Range>(call =>
        {
            if (call.MethodName == "get_Start") return 8000;
            if (call.MethodName == "get_End") return 8000 + TocRows.Count * 80;
            if (call.MethodName == "get_Paragraphs") return Proxy<Word.Paragraphs>(paragraphs =>
            {
                if (paragraphs.MethodName == "get_Item")
                {
                    TocParagraphLookups++;
                    int index = Convert.ToInt32(paragraphs.Args[0]) - 1;
                    return Proxy<Word.Paragraph>(paragraph =>
                    {
                        if (paragraph.MethodName == "get_Range") return TocSelectionRange(index);
                        throw new NotSupportedException(paragraph.MethodName);
                    });
                }
                throw new NotSupportedException(paragraphs.MethodName);
            });
            if (call.MethodName == "get_Text") return string.Join("\r", TocRows) + "\r";
            if (call.MethodName == "get_WordOpenXML")
            {
                TocXmlReads++;
                XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                return new XElement(w + "document", new XAttribute(XNamespace.Xmlns + "w", w),
                    new XElement(w + "body", TocRows.Select((row, index) => new XElement(w + "p",
                        new XElement(w + "pPr", new XElement(w + "pStyle", new XAttribute(w + "val", "TOC" + (index < TocLevels.Count ? TocLevels[index] : 1)))),
                        new XElement(w + "r", new XElement(w + "t", row.Split('\t')[0]), new XElement(w + "tab"),
                            new XElement(w + "t", row.Split('\t')[1])))))).ToString();
            }
            throw new NotSupportedException(call.MethodName);
        });
        Word.TableOfContents toc = Proxy<Word.TableOfContents>(call =>
        {
            if (call.MethodName == "get_Range") return tocRange;
            throw new NotSupportedException(call.MethodName);
        });
        Word.TablesOfContents tocs = Proxy<Word.TablesOfContents>(call =>
        {
            if (call.MethodName == "get_Count") return HasToc ? 1 : 0;
            if (call.MethodName == "get_Item")
            {
                if (!HasToc) throw new System.Runtime.InteropServices.COMException("TOC removed");
                return toc;
            }
            throw new NotSupportedException(call.MethodName);
        });
        Document = Proxy<Word.Document>(call =>
        {
            if (call.MethodName == "get_Path") return string.IsNullOrEmpty(DocumentFilePath) ? string.Empty : System.IO.Path.GetDirectoryName(DocumentFilePath);
            if (call.MethodName == "get_FullName") return DocumentFilePath;
            if (call.MethodName == "Range")
            {
                int start = Convert.ToInt32(call.Args[0]);
                ParagraphState paragraph = Paragraphs.FirstOrDefault(p => p.Start == start);
                return Range(new Cursor { Start = start, End = Convert.ToInt32(call.Args[1]),
                    Selected = paragraph == null ? null : new List<ParagraphState> { paragraph } });
            }
            if (call.MethodName == "get_Content") return Range(new Cursor { Start = 0, End = 10000 });
            if (call.MethodName == "get_TablesOfContents") return tocs;
            if (call.MethodName == "get_Styles") return styles;
            throw new NotSupportedException(call.MethodName);
        });
        Word.Selection selection = Proxy<Word.Selection>(call =>
        {
            if (call.MethodName == "get_Range") return SelectionRange;
            throw new NotSupportedException(call.MethodName);
        });
        Window = Proxy<Word.Window>(call =>
        {
            if (call.MethodName == "get_Document") return Document;
            if (call.MethodName == "get_Selection") return selection;
            throw new NotSupportedException(call.MethodName);
        });
    }
}
