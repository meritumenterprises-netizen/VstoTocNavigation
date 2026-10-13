using System;
using System.Collections;
using System.Collections.Generic;
using System.Reflection;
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

    private static Word.Window Window(Word.Document document, int handle)
    {
        return (Word.Window)NativeHeadingSearchProbe.CreateProxy(typeof(Word.Window), call =>
        {
            if (call.MethodName == "get_Hwnd") return handle;
            if (call.MethodName == "get_Document") return document;
            throw new NotSupportedException(call.MethodName);
        });
    }

    public static void Verify(Assembly assembly)
    {
        Type type = assembly.GetType("VstoTocNavigation.ThisAddIn", true);
        BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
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
        List<Word.Window> windows = new List<Word.Window> { Window(editable, 101) };
        Word.Windows collection = (Word.Windows)NativeHeadingSearchProbe.CreateProxy(typeof(Word.Windows), call =>
        {
            if (call.MethodName == "GetEnumerator" || call.MethodName == "get__NewEnum") return windows.GetEnumerator();
            if (call.MethodName == "get_Count") return windows.Count;
            throw new NotSupportedException(call.MethodName);
        });
        Word.Application application = (Word.Application)NativeHeadingSearchProbe.CreateProxy(typeof(Word.Application), call =>
        {
            if (call.MethodName == "get_Windows") return collection;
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
                    case "get_Visible": return state.Visible;
                    case "set_Visible": state.Visible = (bool)paneCall.Args[0]; return null;
                    case "get_Width": return state.Width;
                    case "set_Width": state.Width = (int)paneCall.Args[0]; return null;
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
            windows.Add(Window(readOnly, 202));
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
        }
        finally
        {
            windows.Clear();
            synchronize.Invoke(addin, null);
        }
    }
}
