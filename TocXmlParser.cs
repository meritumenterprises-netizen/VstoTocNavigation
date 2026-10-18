using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;

namespace VstoTocNavigation
{
    internal sealed class TocXmlEntry
    {
        public string Text;
        public int Level;
        public int ParagraphIndex;
    }

    internal sealed class TocXmlSnapshot
    {
        public readonly List<TocXmlEntry> Entries = new List<TocXmlEntry>();
        public int ParagraphCount;
    }

    internal static class TocXmlParser
    {
        private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static TocXmlSnapshot Parse(string xml, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            XDocument document = XDocument.Parse(xml);
            Dictionary<string, int> levels = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (XElement style in document.Descendants(Word + "style"))
            {
                string id = (string)style.Attribute(Word + "styleId");
                int level = Level((string)style.Element(Word + "name")?.Attribute(Word + "val"));
                if (id != null && level > 0)
                    levels[id] = level;
            }
            TocXmlSnapshot snapshot = new TocXmlSnapshot();
            XElement body = document.Descendants(Word + "body").FirstOrDefault();
            if (body == null)
                return snapshot;
            foreach (XElement paragraph in body.Descendants(Word + "p"))
            {
                token.ThrowIfCancellationRequested();
                if (paragraph.Ancestors(Word + "txbxContent").Any())
                    continue;
                snapshot.ParagraphCount++;
                string id = (string)paragraph.Element(Word + "pPr")?.Element(Word + "pStyle")?.Attribute(Word + "val");
                int level;
                if (id == null || !levels.TryGetValue(id, out level))
                    level = Level(id);
                if (level == 0)
                    continue;
                StringBuilder text = new StringBuilder();
                foreach (XElement element in paragraph.Descendants())
                {
                    if (element.Ancestors(Word + "del").Any() ||
                        !ReferenceEquals(element.Ancestors(Word + "p").FirstOrDefault(), paragraph))
                        continue;
                    if (element.Name == Word + "t")
                        text.Append(element.Value);
                    else if (element.Name == Word + "tab")
                        text.Append('\t');
                    else if (element.Name == Word + "br" || element.Name == Word + "cr")
                        text.Append('\n');
                }
                string value = text.ToString().Trim();
                if (value.Length > 0)
                    snapshot.Entries.Add(new TocXmlEntry
                    {
                        Text = value,
                        Level = level,
                        ParagraphIndex = snapshot.ParagraphCount
                    });
            }
            return snapshot;
        }

        private static int Level(string name)
        {
            string normalized = (name ?? string.Empty).Replace(" ", string.Empty)
                .Replace("_", string.Empty).Replace("-", string.Empty).ToUpperInvariant();
            for (int level = 1; level <= 4; level++)
                if (normalized == "TOC" + level)
                    return level;
            return 0;
        }
    }
}
