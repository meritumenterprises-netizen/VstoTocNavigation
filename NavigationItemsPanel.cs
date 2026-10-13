using System.Windows.Controls;

namespace VstoTocNavigation
{
    public sealed class NavigationItemsPanel : VirtualizingStackPanel
    {
        public void ShowIndex(int index)
        {
            if (index >= 0)
                BringIndexIntoView(index);
        }
    }
}
