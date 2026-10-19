using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using System.Threading;
using System.Threading.Tasks;
using Word = Microsoft.Office.Interop.Word;

public static class NativeHeadingSearchProbe
{
    private sealed class InterfaceProxy : RealProxy
    {
        private readonly Func<IMethodCallMessage, object> invoke;

        public InterfaceProxy(Type type, Func<IMethodCallMessage, object> invoke) : base(type)
        {
            this.invoke = invoke;
        }

        public override IMessage Invoke(IMessage message)
        {
            IMethodCallMessage call = (IMethodCallMessage)message;
            try
            {
                if (call.MethodName == "GetType")
                    return new ReturnMessage(GetProxiedType(), null, 0, call.LogicalCallContext, call);
                if (call.MethodName == "ToString")
                    return new ReturnMessage("Native heading search test proxy", null, 0, call.LogicalCallContext, call);
                if (call.MethodName == "GetHashCode")
                    return new ReturnMessage(System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(this), null, 0, call.LogicalCallContext, call);
                if (call.MethodName == "Equals")
                    return new ReturnMessage(ReferenceEquals(GetTransparentProxy(), call.Args[0]), null, 0, call.LogicalCallContext, call);
                return new ReturnMessage(invoke(call), call.Args, call.ArgCount, call.LogicalCallContext, call);
            }
            catch (Exception ex)
            {
                return new ReturnMessage(ex, call);
            }
        }
    }

    private static T Proxy<T>(Func<IMethodCallMessage, object> invoke)
    {
        return (T)new InterfaceProxy(typeof(T), invoke).GetTransparentProxy();
    }

    public static object CreateProxy(Type type, Func<IMethodCallMessage, object> invoke)
    {
        return new InterfaceProxy(type, invoke).GetTransparentProxy();
    }

    private sealed class Heading
    {
        public int Start;
        public int End;
        public int Level;
        public string Text;
    }

    private sealed class Cursor
    {
        public int Start;
        public int End;
        public Heading Selected;
    }

    private static readonly Heading[] headings =
    {
        new Heading { Start = 10, End = 30, Level = 1, Text = "Repeated title\r" },
        new Heading { Start = 1000, End = 1020, Level = 3, Text = "Third level\r" },
        new Heading { Start = 2000, End = 2020, Level = 1, Text = "Repeated title\r" },
        new Heading { Start = 3000, End = 3020, Level = 2, Text = "Second level\r" },
        new Heading { Start = 5000, End = 5020, Level = 1, Text = "Adjacent first\r" },
        new Heading { Start = 5020, End = 5040, Level = 1, Text = "Adjacent second\r" },
        new Heading { Start = 7000, End = 7020, Level = 4, Text = "Fourth level\r" }
    };
    public static int ExecuteCount { get; private set; }
    public static int SelectCount { get; private set; }
    public static int ScrollCount { get; private set; }
    public static int LastScrolledStart { get; private set; }
    public static int LastScrolledEnd { get; private set; }
    public static int LastSelectedEnd { get; private set; }
    public static int ActivateCount { get; private set; }
    private static Action selectAction;

    private static Word.Style HeadingStyle(int level)
    {
        return Proxy<Word.Style>(call =>
        {
            if (call.MethodName == "get_NameLocal") return "Heading " + level;
            if (call.MethodName == "get_BuiltIn") return true;
            throw new NotSupportedException(call.MethodName);
        });
    }

    private static Word.Styles HeadingStyles()
    {
        return Proxy<Word.Styles>(call =>
        {
            if (call.MethodName == "get_Item") return HeadingStyle(-Convert.ToInt32(call.Args[0]) - 1);
            throw new NotSupportedException(call.MethodName);
        });
    }

    private static Word.Range Range(Cursor cursor)
    {
        return Proxy<Word.Range>(call =>
        {
            switch (call.MethodName)
            {
                case "get_Start": return cursor.Start;
                case "get_End": return cursor.End;
                case "get_StoryType": return Word.WdStoryType.wdMainTextStory;
                case "Expand": return 0;
                case "get_Text":
                    if (cursor.Selected == null) throw new Exception("Reading ordinary paragraph text is forbidden.");
                    return cursor.Selected.Text;
                case "get_Duplicate":
                    return Range(new Cursor { Start = cursor.Start, End = cursor.End, Selected = cursor.Selected });
                case "SetRange":
                    cursor.Start = (int)call.Args[0];
                    cursor.End = (int)call.Args[1];
                    cursor.Selected = null;
                    return null;
                case "get_Find": return Find(cursor);
                case "Select":
                    SelectCount++;
                    LastSelectedEnd = cursor.End;
                    if (selectAction != null) selectAction();
                    return null;
                case "get_Paragraphs":
                    if (cursor.Selected == null)
                        return Proxy<Word.Paragraphs>(countCall =>
                        {
                            if (countCall.MethodName == "get_Count") return 400;
                            throw new Exception("Enumerating document paragraphs is forbidden.");
                        });
                    return Proxy<Word.Paragraphs>(paragraphCall =>
                    {
                        Heading heading = cursor.Selected;
                        Word.Paragraph paragraph = Proxy<Word.Paragraph>(rangeCall =>
                        {
                            if (rangeCall.MethodName == "get_Style") return HeadingStyle(heading.Level);
                            if (rangeCall.MethodName != "get_Range") throw new NotSupportedException(rangeCall.MethodName);
                            return Range(new Cursor { Start = heading.Start, End = heading.End, Selected = heading });
                        });
                        if (paragraphCall.MethodName == "get_First") return paragraph;
                        if (paragraphCall.MethodName == "GetEnumerator" || paragraphCall.MethodName == "get__NewEnum")
                            return new[] { paragraph }.GetEnumerator();
                        throw new NotSupportedException(paragraphCall.MethodName);
                    });
                default: throw new NotSupportedException(call.MethodName);
            }
        });
    }

    private static Word.Find Find(Cursor cursor)
    {
        int level = 0;
        return Proxy<Word.Find>(call =>
        {
            if (call.MethodName == "ClearFormatting") return null;
            if (call.MethodName == "set_Style")
            {
                level = -Convert.ToInt32(call.Args[0]) - 1;
                return null;
            }
            if (call.MethodName != "Execute") throw new NotSupportedException(call.MethodName);
            ExecuteCount++;
            if (!Equals(call.Args[0], string.Empty) || !Equals(call.Args[6], true) ||
                Convert.ToInt32(call.Args[7]) != (int)Word.WdFindWrap.wdFindStop || !Equals(call.Args[8], true))
                throw new Exception("Native Find must search formatting forward without wrapping.");
            foreach (Heading heading in headings)
            {
                if (heading.Level != level || heading.Start < cursor.Start || heading.Start >= cursor.End) continue;
                cursor.Start = heading.Start;
                cursor.End = heading.End;
                cursor.Selected = heading;
                foreach (Heading adjacent in headings)
                    if (adjacent.Level == level && adjacent.Start == cursor.End) cursor.End = adjacent.End;
                return true;
            }
            return false;
        });
    }

    public static Word.Document CreateDocument()
    {
        return Proxy<Word.Document>(call =>
        {
            if (call.MethodName == "get_Path") return string.Empty;
            if (call.MethodName == "get_Styles") return HeadingStyles();
            if (call.MethodName != "get_Content") throw new NotSupportedException(call.MethodName);
            return Range(new Cursor { Start = 0, End = 100000 });
        });
    }

    public static int TocReadCount { get; private set; }
    public static int TocParagraphLookupCount { get; private set; }

    public static int ReadEntryStart(object entry)
    {
        Word.Range range = (Word.Range)entry.GetType().GetProperty("Range").GetValue(entry, null);
        return range.Start;
    }

    public static int ReadEntryEnd(object entry)
    {
        Word.Range range = (Word.Range)entry.GetType().GetProperty("Range").GetValue(entry, null);
        return range.End;
    }

    public static Word.Document CreateNavigationDocument()
    {
        List<Word.Paragraph> paragraphs = new List<Word.Paragraph>();
        for (int index = 0; index < 4; index++)
        {
            int level = index + 1;
            Word.Style style = Proxy<Word.Style>(call =>
            {
                if (call.MethodName == "get_NameLocal") return "TOC " + level;
                throw new NotSupportedException(call.MethodName);
            });
            Word.Range range = null;
            range = Proxy<Word.Range>(call =>
            {
                if (call.MethodName == "get_Style") return style;
                if (call.MethodName == "get_Text") return "TOC entry " + level + "\t" + level + "\r";
                if (call.MethodName == "get_Start") return level * 20;
                if (call.MethodName == "get_End") return level * 20 + 10;
                if (call.MethodName == "get_StoryType") return Word.WdStoryType.wdMainTextStory;
                if (call.MethodName == "get_Paragraphs") return Proxy<Word.Paragraphs>(paragraphCall =>
                {
                    if (paragraphCall.MethodName == "get_First") return Proxy<Word.Paragraph>(rangeCall =>
                    {
                        if (rangeCall.MethodName == "get_Range") return range;
                        throw new NotSupportedException(rangeCall.MethodName);
                    });
                    throw new NotSupportedException(paragraphCall.MethodName);
                });
                if (call.MethodName == "get_Duplicate") return range;
                if (call.MethodName == "Select")
                {
                    SelectCount++;
                    LastSelectedEnd = level * 20 + 10;
                    if (selectAction != null) selectAction();
                    return null;
                }
                throw new NotSupportedException(call.MethodName);
            });
            paragraphs.Add(Proxy<Word.Paragraph>(call =>
            {
                if (call.MethodName == "get_Range") return range;
                throw new NotSupportedException(call.MethodName);
            }));
        }
        Word.Paragraphs tocParagraphs = Proxy<Word.Paragraphs>(call =>
        {
            if (call.MethodName == "get_Count") return paragraphs.Count;
            if (call.MethodName == "get_Item")
            {
                TocParagraphLookupCount++;
                return paragraphs[Convert.ToInt32(call.Args[0]) - 1];
            }
            if (call.MethodName == "GetEnumerator" || call.MethodName == "get__NewEnum")
            {
                throw new Exception("Enumerating TOC paragraphs during scanning is forbidden.");
            }
            throw new NotSupportedException(call.MethodName);
        });
        Word.Range tocRange = Proxy<Word.Range>(call =>
        {
            if (call.MethodName == "get_Start") return 20;
            if (call.MethodName == "get_End") return 90;
            if (call.MethodName == "get_Paragraphs") return tocParagraphs;
            if (call.MethodName == "get_Text") return "TOC entry 1\t1\rTOC entry 2\t2\rTOC entry 3\t3\r";
            if (call.MethodName == "get_WordOpenXML")
            {
                TocReadCount++;
                string xml = "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:body>";
                for (int level = 1; level <= 4; level++)
                    xml += "<w:p><w:pPr><w:pStyle w:val='TOC" + level + "'/></w:pPr><w:r><w:t>TOC entry " +
                        level + "</w:t><w:tab/><w:t>" + level + "</w:t></w:r></w:p>";
                return xml + "</w:body></w:document>";
            }
            throw new NotSupportedException(call.MethodName);
        });
        Word.TableOfContents toc = Proxy<Word.TableOfContents>(call =>
        {
            if (call.MethodName == "get_Range") return tocRange;
            throw new NotSupportedException(call.MethodName);
        });
        List<Word.TableOfContents> tables = new List<Word.TableOfContents> { toc };
        Word.TablesOfContents tocs = Proxy<Word.TablesOfContents>(call =>
        {
            if (call.MethodName == "get_Count") return 1;
            if (call.MethodName == "get_Item") return tables[Convert.ToInt32(call.Args[0]) - 1];
            if (call.MethodName == "GetEnumerator" || call.MethodName == "get__NewEnum") return tables.GetEnumerator();
            throw new NotSupportedException(call.MethodName);
        });
        return Proxy<Word.Document>(call =>
        {
            if (call.MethodName == "get_Path") return string.Empty;
            if (call.MethodName == "get_Content") return Range(new Cursor { Start = 0, End = 100000 });
            if (call.MethodName == "get_Styles") return HeadingStyles();
            if (call.MethodName == "get_TablesOfContents") return tocs;
            throw new NotSupportedException(call.MethodName);
        });
    }

    public static Word.Window CreateWindow(object document)
    {
        return Proxy<Word.Window>(call =>
        {
            if (call.MethodName == "get_Document") return document;
            if (call.MethodName == "get_Hwnd") return 404;
            if (call.MethodName == "get_Selection") return Proxy<Word.Selection>(selectionCall =>
            {
                if (selectionCall.MethodName == "get_Range") return Range(new Cursor
                {
                    Start = headings[0].Start, End = headings[0].End, Selected = headings[0]
                });
                throw new NotSupportedException(selectionCall.MethodName);
            });
            if (call.MethodName == "ScrollIntoView")
            {
                ScrollCount++;
                LastScrolledStart = ((Word.Range)call.Args[0]).Start;
                LastScrolledEnd = ((Word.Range)call.Args[0]).End;
                if (!Equals(call.Args[1], true)) throw new Exception("Navigation must reveal the start of the target range.");
                return null;
            }
            throw new NotSupportedException(call.MethodName);
        });
    }

    public static Word.Application CreateNavigationApplication(object window, Action onSelect)
    {
        SelectCount = ScrollCount = ActivateCount = 0;
        LastScrolledStart = -1;
        LastScrolledEnd = LastSelectedEnd = -1;
        selectAction = onSelect;
        return Proxy<Word.Application>(call =>
        {
            if (call.MethodName == "get_ActiveWindow") return window;
            if (call.MethodName == "Activate")
            {
                ActivateCount++;
                return null;
            }
            throw new NotSupportedException(call.MethodName);
        });
    }

    public static Task Start(object view, CancellationToken token)
    {
        ExecuteCount = 0;
        Word.Document document = CreateDocument();
        MethodInfo method = view.GetType().GetMethod("GetHeadingsByStyleAsync", BindingFlags.Instance | BindingFlags.NonPublic);
        return (Task)method.Invoke(view, new object[] { document, token, true });
    }

    public static void Verify(Task task)
    {
        object result = task.GetType().GetProperty("Result").GetValue(task, null);
        List<object> entries = new List<object>();
        foreach (object entry in (System.Collections.IEnumerable)result) entries.Add(entry);
        if (entries.Count != headings.Length) throw new Exception("Missing or duplicate native heading matches.");
        for (int index = 0; index < entries.Count; index++)
        {
            object entry = entries[index];
            Type type = entry.GetType();
            if ((int)type.GetProperty("Level").GetValue(entry, null) != headings[index].Level ||
                (string)type.GetProperty("Text").GetValue(entry, null) != headings[index].Text.TrimEnd('\r'))
                throw new Exception("Native matches must preserve text, levels, and document order.");
            Word.Range range = (Word.Range)type.GetProperty("Range").GetValue(entry, null);
            if (range.Start != headings[index].Start) throw new Exception("Navigation range points to the wrong duplicate heading.");
        }
        if (ExecuteCount != headings.Length + 4) throw new Exception("Native Find should execute once per heading plus once per style for completion.");
    }
}
