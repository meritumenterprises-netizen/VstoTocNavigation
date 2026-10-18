using System;
using System.Collections;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using Word = Microsoft.Office.Interop.Word;

public static class WindowPaneLifecycleProbe
{
    private sealed class Pane
    {
        public object Proxy;
        public object Control;
        public Word.Window Window;
        public bool Visible;
        public bool Disposed;
        public object DockPosition;
        public int Width;
    }

    private static Word.Document Document(bool readOnly)
    {
        return (Word.Document)NativeHeadingSearchProbe.CreateProxy(typeof(Word.Document), call =>
        {
            if (call.MethodName == "get_ReadOnly") return readOnly;
            throw new NotSupportedException(call.MethodName);
        });
    }

    private static Word.Window Window(Word.Document document, int handle, Func<bool> busy = null)
    {
        return (Word.Window)NativeHeadingSearchProbe.CreateProxy(typeof(Word.Window), call =>
        {
            if (call.MethodName == "get_Hwnd") return handle;
            if (call.MethodName == "get_Document")
            {
                if (busy != null && busy()) throw new COMException("Opening window is busy", unchecked((int)0x8001010A));
                return document;
            }
            throw new NotSupportedException(call.MethodName);
        });
    }

    public static void Verify(Assembly assembly)
    {
        Type type = assembly.GetType("VstoTocNavigation.ThisAddIn", true);
        BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        MethodInfo startupPolicy = type.GetMethod("ShouldStartAddIn", BindingFlags.Static | BindingFlags.NonPublic);
        if ((bool)startupPolicy.Invoke(null, new object[] { false, false }) ||
            !(bool)startupPolicy.Invoke(null, new object[] { true, false }) ||
            !(bool)startupPolicy.Invoke(null, new object[] { false, true }) ||
            !(bool)startupPolicy.Invoke(null, new object[] { true, true }))
            throw new Exception("Debug builds must initialize when debugging or ClickOnce-installed, but not from leftover development registration.");
        object standalone = FormatterServices.GetUninitializedObject(type);
        type.GetMethod("ThisAddIn_Startup", flags).Invoke(standalone, new object[] { null, EventArgs.Empty });
        type.GetMethod("ThisAddIn_Shutdown", flags).Invoke(standalone, new object[] { null, EventArgs.Empty });
        if ((bool)type.GetField("started", flags).GetValue(standalone) ||
            type.GetField("paneVisibilityTimer", flags).GetValue(standalone) != null)
            throw new Exception("Standalone startup of a Debug build must not initialize panes, timers or Word events.");
        object addin = FormatterServices.GetUninitializedObject(type);
        FieldInfo panesField = type.GetField("windowPanes", flags);
        panesField.SetValue(addin, Activator.CreateInstance(panesField.FieldType));
        FieldInfo pendingField = type.GetField("documentsToInitialize", flags);
        pendingField.SetValue(addin, Activator.CreateInstance(pendingField.FieldType));
        FieldInfo dockField = type.GetField("paneDockPosition", flags);
        dockField.SetValue(addin, Enum.Parse(dockField.FieldType, "msoCTPDockPositionRight"));
        type.GetField("paneWidth", flags).SetValue(addin, 360);

        Word.Document editable = Document(false);
        Word.Document readOnly = Document(true);
        HashSet<int> busyWindows = new HashSet<int>();
        bool enumerationBusy = false;
        int failWidthForWindow = 0;
        List<Word.Window> windows = new List<Word.Window> { Window(editable, 101) };
        Word.Windows collection = (Word.Windows)NativeHeadingSearchProbe.CreateProxy(typeof(Word.Windows), call =>
        {
            if (call.MethodName == "GetEnumerator" || call.MethodName == "get__NewEnum") return windows.GetEnumerator();
            if (call.MethodName == "get_Count") return windows.Count;
            throw new NotSupportedException(call.MethodName);
        });
        Word.Application application = (Word.Application)NativeHeadingSearchProbe.CreateProxy(typeof(Word.Application), call =>
        {
            if (call.MethodName == "get_Windows")
            {
                if (enumerationBusy) throw new COMException("Windows collection is busy", unchecked((int)0x8001010A));
                return collection;
            }
            throw new NotSupportedException(call.MethodName);
        });
        type.GetField("Application", flags).SetValue(addin, application);

        List<Pane> panes = new List<Pane>();
        int created = 0;
        int removed = 0;
        FieldInfo collectionField = type.GetField("CustomTaskPanes", flags);
        object paneCollection = NativeHeadingSearchProbe.CreateProxy(collectionField.FieldType, call =>
        {
            if (call.MethodName == "Remove")
            {
                Pane pane = panes.Find(item => ReferenceEquals(item.Proxy, call.Args[0]));
                pane.Control.GetType().GetMethod("Dispose", Type.EmptyTypes).Invoke(pane.Control, null);
                panes.Remove(pane);
                removed++;
                return true;
            }
            if (call.MethodName != "Add" || call.ArgCount != 3)
                throw new Exception("Task panes must be attached to an explicit Word window.");
            Pane state = new Pane { Control = call.Args[0], Window = (Word.Window)call.Args[2] };
            Type paneType = ((MethodInfo)call.MethodBase).ReturnType;
            state.Proxy = NativeHeadingSearchProbe.CreateProxy(paneType, paneCall =>
            {
                switch (paneCall.MethodName)
                {
                    case "get_Visible":
                        if (state.Disposed) throw new ObjectDisposedException("CustomTaskPane");
                        return state.Visible;
                    case "set_Visible": state.Visible = (bool)paneCall.Args[0]; return null;
                    case "get_Width": return state.Width;
                    case "set_Width":
                        if (failWidthForWindow == state.Window.Hwnd)
                        {
                            failWidthForWindow = 0;
                            throw new COMException("Window not ready for layout", unchecked((int)0x8001010A));
                        }
                        state.Width = (int)paneCall.Args[0];
                        return null;
                    case "get_DockPosition": return state.DockPosition;
                    case "set_DockPosition": state.DockPosition = paneCall.Args[0]; return null;
                    case "add_DockPositionChanged": return null;
                    default: throw new NotSupportedException(paneCall.MethodName);
                }
            });
            panes.Add(state);
            created++;
            return state.Proxy;
        });
        collectionField.SetValue(addin, paneCollection);
        MethodInfo synchronize = type.GetMethod("SynchronizeWindowPanes", flags);
        try
        {
            synchronize.Invoke(addin, null);
            if (created != 1 || !panes[0].Visible) throw new Exception("First document must show its pane.");
            windows.Add(Window(readOnly, 202, () => busyWindows.Contains(202)));
            synchronize.Invoke(addin, null);
            if (created != 2 || !panes[1].Visible || !readOnly.ReadOnly)
                throw new Exception("Read-only documents must show their own task pane.");
            foreach (Pane pane in panes)
            {
                FieldInfo viewField = pane.Control.GetType().GetField("view", flags);
                object view = viewField.GetValue(pane.Control);
                object document = view.GetType().GetMethod("GetActiveDocument", flags).Invoke(view, null);
                if (!ReferenceEquals(document, pane.Window.Document))
                    throw new Exception("Each pane must read its own window's document.");
            }
            synchronize.Invoke(addin, null);
            if (created != 2) throw new Exception("Repeated activation must not create duplicate panes.");
            panes[1].Visible = false;
            synchronize.Invoke(addin, null);
            if (!panes[1].Visible) throw new Exception("Visibility synchronization must restore a hidden pane.");
            windows.RemoveAt(0);
            synchronize.Invoke(addin, null);
            if (removed != 1 || panes.Count != 1) throw new Exception("Closing a document must remove only its pane.");

            object pending = pendingField.GetValue(addin);
            MethodInfo addPending = pending.GetType().GetMethod("Add");
            MethodInfo containsPending = pending.GetType().GetMethod("Contains");
            Func<Word.Document, bool> isPending = document => (bool)containsPending.Invoke(pending, new object[] { document });
            addPending.Invoke(pending, new object[] { readOnly });
            busyWindows.Add(202);
            windows.Add(Window(editable, 303));
            synchronize.Invoke(addin, null);
            if (panes.Count != 2 || !panes.Exists(item => item.Window.Hwnd == 303 && item.Visible))
                throw new Exception("A busy earlier document must not block the next document's pane.");
            if (!isPending(readOnly) || !panes.Exists(item => item.Window.Hwnd == 202))
                throw new Exception("Busy windows must retain their panes and pending initialization.");
            busyWindows.Clear();
            synchronize.Invoke(addin, null);
            if (isPending(readOnly)) throw new Exception("Successful retry must complete pending initialization.");

            Word.Window activating = Window(readOnly, 404);
            MethodInfo activate = type.GetMethod("Application_WindowActivate", flags);
            enumerationBusy = true;
            activate.Invoke(addin, new object[] { readOnly, activating });
            if (!panes.Exists(item => item.Window.Hwnd == 404 && item.Visible))
                throw new Exception("Window activation must show its pane before the global window list is available.");
            int visiblePanes = panes.Count;
            synchronize.Invoke(addin, null);
            if (panes.Count != visiblePanes)
                throw new Exception("An unavailable window list must not remove live panes.");
            enumerationBusy = false;
            windows.Add(activating);
            activate.Invoke(addin, new object[] { readOnly, activating });
            synchronize.Invoke(addin, null);
            if (panes.Count != visiblePanes) throw new Exception("Activation and timer retries must reuse the same pane.");
            Pane activePane = panes.Find(item => item.Window.Hwnd == 404);
            activePane.Visible = false;
            activate.Invoke(addin, new object[] { readOnly, activating });
            if (!activePane.Visible) throw new Exception("Activating a document must reopen its closed pane immediately.");

            windows.Add(Window(editable, 505));
            failWidthForWindow = 505;
            synchronize.Invoke(addin, null);
            if (panes.Exists(item => item.Window.Hwnd == 505))
                throw new Exception("Failed pane setup must remove its partially created pane.");
            synchronize.Invoke(addin, null);
            if (panes.FindAll(item => item.Window.Hwnd == 505 && item.Visible).Count != 1)
                throw new Exception("Pane setup retry must create exactly one visible pane.");

            activePane.Disposed = true;
            synchronize.Invoke(addin, null);
            Pane replacement = panes.Find(item => item.Window.Hwnd == 404);
            if (ReferenceEquals(activePane, replacement) || !replacement.Visible)
                throw new Exception("A task pane disposed by Word must be recreated for its still-open document.");
            Pane disposedControl = panes.Find(item => item.Window.Hwnd == 303);
            disposedControl.Control.GetType().GetMethod("Dispose", Type.EmptyTypes).Invoke(disposedControl.Control, null);
            synchronize.Invoke(addin, null);
            if (panes.Contains(disposedControl) || !panes.Exists(item => item.Window.Hwnd == 303 && item.Visible))
                throw new Exception("A disposed pane control must be replaced rather than reused.");

            Word.Document opening = Document(false);
            type.GetMethod("Application_DocumentOpened", flags).Invoke(addin, new object[] { opening });
            if (!isPending(opening))
                throw new Exception("A document-open event must remain pending until its window becomes available.");
            windows.Add(Window(opening, 606));
            synchronize.Invoke(addin, null);
            if (isPending(opening) || !panes.Exists(item => item.Window.Hwnd == 606 && item.Visible))
                throw new Exception("A delayed document window must initialize and open its pane on retry.");
        }
        finally
        {
            enumerationBusy = false;
            busyWindows.Clear();
            windows.Clear();
            synchronize.Invoke(addin, null);
        }
    }
}
