using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;

namespace VstoTocNavigation
{
    internal sealed class StoredNavigationEntry
    {
        public string Text;
        public int Level;
        public int Start;
        public int End;
        public int TocIndex;
        public int ParagraphIndex;
    }

    internal sealed class StoredNavigationTree
    {
        public string DocumentPath;
        public bool Headings;
        public readonly List<StoredNavigationEntry> Entries = new List<StoredNavigationEntry>();
        public readonly List<string> TocTexts = new List<string>();
    }

    internal static class NavigationCacheStore
    {
        internal static string GetFilePath(string directory, string documentPath, bool headings)
        {
            return Path.Combine(directory, Path.GetFileName(documentPath) + (headings ? ".heading.xml" : ".toc.xml"));
        }

        internal static Task<StoredNavigationTree> ReadAsync(string directory, string documentPath, bool headings,
            CancellationToken token)
        {
            return Task.Run(() =>
            {
                try
                {
                    token.ThrowIfCancellationRequested();
                    XmlReaderSettings settings = new XmlReaderSettings
                    {
                        DtdProcessing = DtdProcessing.Prohibit,
                        XmlResolver = null,
                        MaxCharactersInDocument = 32 * 1024 * 1024
                    };
                    XDocument xml;
                    using (XmlReader reader = XmlReader.Create(GetFilePath(directory, documentPath, headings), settings))
                        xml = XDocument.Load(reader);
                    XElement root = xml.Root;
                    if (root == null || root.Name != "navigation" || (string)root.Attribute("version") != "1" ||
                        !string.Equals((string)root.Attribute("document"), documentPath, StringComparison.OrdinalIgnoreCase) ||
                        (string)root.Attribute("mode") != (headings ? "headings" : "toc"))
                        return null;
                    StoredNavigationTree result = new StoredNavigationTree { DocumentPath = documentPath, Headings = headings };
                    XElement tocs = root.Element("tocs");
                    XElement entries = root.Element("entries");
                    if (tocs == null || entries == null)
                        return null;
                    foreach (XElement toc in tocs.Elements("toc"))
                        result.TocTexts.Add(ReadText(toc));
                    int previousStart = -1;
                    foreach (XElement entry in entries.Elements("entry"))
                    {
                        token.ThrowIfCancellationRequested();
                        StoredNavigationEntry item = new StoredNavigationEntry
                        {
                            Text = entry.Element("text") == null ? null : ReadText(entry.Element("text")),
                            Level = (int)entry.Attribute("level"),
                            Start = headings ? (int)entry.Attribute("start") : 0,
                            End = headings ? (int)entry.Attribute("end") : 0,
                            TocIndex = headings ? 0 : (int)entry.Attribute("toc"),
                            ParagraphIndex = headings ? 0 : (int)entry.Attribute("paragraph")
                        };
                        if (item.Text == null || item.Level < 1 || item.Level > 4 ||
                            (headings && (item.Start < 0 || item.End < item.Start || item.Start < previousStart)) ||
                            (!headings && (item.TocIndex < 1 || item.TocIndex > result.TocTexts.Count || item.ParagraphIndex < 1)))
                            return null;
                        previousStart = item.Start;
                        result.Entries.Add(item);
                    }
                    token.ThrowIfCancellationRequested();
                    return result;
                }
                catch (Exception error) when (IsCacheError(error))
                {
                    return null;
                }
            }, token);
        }

        internal static Task<bool> WriteAsync(string directory, StoredNavigationTree tree, CancellationToken token)
        {
            return Task.Run(() =>
            {
                string temporary = null;
                try
                {
                    token.ThrowIfCancellationRequested();
                    XElement tocs = new XElement("tocs");
                    foreach (string text in tree.TocTexts)
                        tocs.Add(WriteText("toc", text));
                    XElement entries = new XElement("entries");
                    foreach (StoredNavigationEntry entry in tree.Entries)
                    {
                        token.ThrowIfCancellationRequested();
                        XElement element = new XElement("entry", new XAttribute("level", entry.Level),
                            WriteText("text", entry.Text));
                        if (tree.Headings)
                            element.Add(new XAttribute("start", entry.Start), new XAttribute("end", entry.End));
                        else
                            element.Add(new XAttribute("toc", entry.TocIndex), new XAttribute("paragraph", entry.ParagraphIndex));
                        entries.Add(element);
                    }
                    XDocument xml = new XDocument(new XElement("navigation", new XAttribute("version", "1"),
                        new XAttribute("document", tree.DocumentPath), new XAttribute("mode", tree.Headings ? "headings" : "toc"),
                        new XAttribute("writtenUtc", DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture)), tocs, entries));
                    Directory.CreateDirectory(directory);
                    string path = GetFilePath(directory, tree.DocumentPath, tree.Headings);
                    temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                    using (XmlWriter writer = XmlWriter.Create(temporary, new XmlWriterSettings
                    {
                        Encoding = new UTF8Encoding(false), Indent = true, NewLineHandling = NewLineHandling.Entitize
                    }))
                        xml.Save(writer);
                    token.ThrowIfCancellationRequested();
                    // Never expose a partially written XML file or destroy a valid cache on cancellation.
                    if (File.Exists(path))
                        File.Replace(temporary, path, null);
                    else
                        File.Move(temporary, path);
                    temporary = null;
                    return true;
                }
                catch (Exception error) when (IsCacheError(error))
                {
                    return false;
                }
                finally
                {
                    if (temporary != null)
                        try { File.Delete(temporary); }
                        catch (Exception error) when (IsCacheError(error)) { }
                }
            }, token);
        }

        private static bool IsCacheError(Exception error)
        {
            return error is IOException || error is UnauthorizedAccessException || error is SecurityException ||
                error is XmlException || error is ArgumentException || error is InvalidOperationException ||
                error is FormatException || error is OverflowException;
        }

        private static XElement WriteText(string name, string text)
        {
            try { return new XElement(name, XmlConvert.VerifyXmlChars(text)); }
            catch (XmlException)
            {
                // Word manual line breaks and field characters are not all legal XML 1.0 text.
                return new XElement(name, new XAttribute("encoding", "base64"),
                    Convert.ToBase64String(Encoding.UTF8.GetBytes(text)));
            }
        }

        private static string ReadText(XElement element)
        {
            string encoding = (string)element.Attribute("encoding");
            if (encoding == null)
                return element.Value;
            if (encoding != "base64")
                throw new FormatException("Unknown text encoding in navigation cache.");
            return Encoding.UTF8.GetString(Convert.FromBase64String(element.Value));
        }
    }
}
