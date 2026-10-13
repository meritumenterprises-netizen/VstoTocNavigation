using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;

namespace VstoTocNavigation
{
    internal static class PaneFocusDiagnostics
    {
        private static int records;
        private static readonly Queue<string> pendingRecords = new Queue<string>();
        private static bool writerPending;
        internal static readonly string LogPath = Path.Combine(Path.GetTempPath(),
            "VstoTocNavigation-focus-" + Process.GetCurrentProcess().Id + ".log");

        internal static bool HasNativeFocus(FrameworkElement view)
        {
            HwndSource source = PresentationSource.FromVisual(view) as HwndSource;
            return source != null && !source.IsDisposed && GetFocus() == source.Handle;
        }

        internal static void Record(FrameworkElement view, string action)
        {
            if (Interlocked.Increment(ref records) > 400)
                return;
            try
            {
                HwndSource source = PresentationSource.FromVisual(view) as HwndSource;
                IntPtr focus = GetFocus();
                StringBuilder windowClass = new StringBuilder(128);
                GetClassName(focus, windowClass, windowClass.Capacity);
                string line = string.Format(CultureInfo.InvariantCulture,
                    "{0:O} build={1} thread={2} action={3} nativeFocus={4} class={5} wpfWindow={6} nativeCapture={7} keyboard={8} mouseCapture={9} loaded={10} enabled={11}\r\n",
                    DateTime.UtcNow, typeof(PaneFocusDiagnostics).Module.ModuleVersionId,
                    Thread.CurrentThread.ManagedThreadId, action, focus, windowClass,
                    source == null || source.IsDisposed ? IntPtr.Zero : source.Handle,
                    GetCapture(), Describe(Keyboard.FocusedElement), Describe(Mouse.Captured),
                    view.IsLoaded, view.IsEnabled);
                lock (pendingRecords)
                {
                    pendingRecords.Enqueue(line);
                    if (!writerPending)
                    {
                        writerPending = true;
                        ThreadPool.QueueUserWorkItem(WritePendingRecords);
                    }
                }
            }
            catch
            {
                // Diagnostic failures must never interrupt Office input. No document/query text is logged.
            }
        }

        private static void WritePendingRecords(object state)
        {
            while (true)
            {
                string line;
                lock (pendingRecords)
                {
                    if (pendingRecords.Count == 0)
                    {
                        writerPending = false;
                        return;
                    }
                    line = pendingRecords.Dequeue();
                }
                try { File.AppendAllText(LogPath, line); }
                catch { /* Logging must not interrupt input or crash a background thread. */ }
            }
        }

        private static string Describe(IInputElement element)
        {
            FrameworkElement frameworkElement = element as FrameworkElement;
            return element == null ? "none" : element.GetType().Name + ":" + frameworkElement?.Name;
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetFocus();
        [DllImport("user32.dll")]
        private static extern IntPtr GetCapture();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder name, int count);
    }
}
