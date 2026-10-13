using System;
using Word = Microsoft.Office.Interop.Word;

namespace VstoTocNavigation
{
    internal sealed class NavigationEntry
    {
        private readonly Word.Range range;
        private Func<Word.Range> rangeResolver;
        public NavigationEntry(string text, int level, Word.Range range)
        {
            Text = text;
            Level = level;
            this.range = range;
        }

        public string Text { get; }

        public int Level { get; }

        public Word.Range Range { get { return rangeResolver == null ? range : rangeResolver(); } }

        public static NavigationEntry ForToc(string text, int level, Func<Word.Range> rangeResolver)
        {
            return new NavigationEntry(text, level, null) { rangeResolver = rangeResolver };
        }
    }
}
