using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;

namespace ExcelBro.NativeReview
{
    // The measured Excel and WPS viewports are EXCEL7 children filling XLDESK.
    // Reserve a sibling row inside that container: no CTP title row and no grid overlay.
    [ComVisible(false)]
    internal sealed class ViewportStrip : IDisposable
    {
        private readonly IntPtr owner, host, view;
        private readonly int points;
        private WindowHook hostHook, viewHook;
        private bool arranging, disposed, fault, reserved;
        internal StripControl Control { get; private set; }
        internal bool Visible { get { return !disposed && Native.IsWindowVisible(Control.Handle); } }

        internal static ViewportStrip Attach(IntPtr owner, int points, bool after, Action exit)
        {
            var candidates = new List<IntPtr>();
            Native.EnumChildWindows(owner, delegate(IntPtr child, IntPtr unused) {
                if (Native.IsWindowVisible(child) && Native.ClassName(child) == "EXCEL7" &&
                    Native.ClassName(Native.GetParent(child)) == "XLDESK") candidates.Add(child);
                return true;
            }, IntPtr.Zero);
            if (candidates.Count != 1) throw new InvalidOperationException("STRIP_VIEWPORT_UNSUPPORTED");
            return new ViewportStrip(owner, Native.GetParent(candidates[0]), candidates[0], points, after, exit);
        }

        internal ViewportStrip(IntPtr owner, IntPtr host, IntPtr view, int points, bool after, Action exit)
        {
            this.owner = owner; this.host = host; this.view = view; this.points = points;
            try
            {
                using (new Native.DpiScope(host))
                {
                    ValidateHandles();
                    var client = Native.ClientBounds(host);
                    if (Native.ChildBounds(view, host) != client) throw new InvalidOperationException("STRIP_VIEWPORT_UNSUPPORTED");
                    // Create under the native parent directly. WinForms' default parking
                    // window may have a different DPI mode; reparenting it can fail/reset DPI.
                    Control = new StripControl(host);
                    if (Native.GetParent(Control.Handle) != host) throw new InvalidOperationException("STRIP_PARENT_REJECTED");
                    Control.Configure(after, exit);
                    hostHook = new WindowHook(host, OnLayout);
                    viewHook = new WindowHook(view, OnLayout);
                    Layout();
                    Control.Visible = true;
                    Layout();
                }
            }
            catch { Dispose(); throw; }
        }

        private void ValidateHandles()
        {
            foreach (var handle in new[] {owner, host, view})
            {
                uint pid;
                Native.GetWindowThreadProcessId(handle, out pid);
                if (!Native.IsWindow(handle) || pid != Process.GetCurrentProcess().Id || Native.GetAncestor(handle, 2) != owner)
                    throw new InvalidOperationException("STRIP_OWNER_CHANGED");
            }
            if (Native.GetParent(view) != host) throw new InvalidOperationException("STRIP_VIEWPORT_CHANGED");
        }

        private void OnLayout()
        {
            if (disposed || arranging || fault) return;
            try { Layout(); }
            catch { fault = true; } // Never throw through an Office/WPS window procedure.
        }

        private void Layout()
        {
            if (disposed || arranging) return;
            arranging = true;
            try
            {
                using (new Native.DpiScope(host))
                {
                    ValidateHandles();
                    if (Control == null || Control.IsDisposed || Native.GetParent(Control.Handle) != host)
                        throw new InvalidOperationException("STRIP_PARENT_CHANGED");
                    uint dpi = Native.GetDpiForWindow(host);
                    if (dpi == 0) throw new InvalidOperationException("STRIP_DPI_UNAVAILABLE");
                    int height = checked((int)Math.Ceiling(points * dpi / 72.0));
                    var layout = ViewportStripGeometry.Reserve(Native.ClientBounds(host), height);
                    Native.Place(Control.Handle, IntPtr.Zero, layout[0], 0x10); // HWND_TOP, never activate.
                    if (Native.ChildBounds(view, host) != layout[1])
                    {
                        Native.Place(view, IntPtr.Zero, layout[1], 0x14); // SWP_NOACTIVATE | SWP_NOZORDER.
                        reserved = true;
                    }
                    if (Native.ChildBounds(Control.Handle, host) != layout[0] || Native.ChildBounds(view, host) != layout[1])
                        throw new InvalidOperationException("STRIP_SLOT_REJECTED");
                }
            }
            finally { arranging = false; }
        }

        internal void VerifyAndLayout()
        {
            if (disposed || fault) throw new InvalidOperationException("STRIP_VIEWPORT_CHANGED");
            Layout();
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            if (viewHook != null) { viewHook.Dispose(); viewHook = null; }
            if (hostHook != null) { hostHook.Dispose(); hostHook = null; }
            try { if (Control != null) Control.Dispose(); }
            finally
            {
                // Restore only the exact view we reserved. No workbook close/save operations.
                if (reserved && Native.IsWindow(view) && Native.IsWindow(host) && Native.GetParent(view) == host &&
                    Native.GetAncestor(view, 2) == owner)
                {
                    uint pid; Native.GetWindowThreadProcessId(view, out pid);
                    if (pid == Process.GetCurrentProcess().Id)
                        using (new Native.DpiScope(host)) Native.Place(view, IntPtr.Zero, Native.ClientBounds(host), 0x14);
                }
            }
        }

        private sealed class WindowHook : IDisposable
        {
            private static readonly ConcurrentDictionary<IntPtr, WindowHook> Active =
                new ConcurrentDictionary<IntPtr, WindowHook>();
            private static readonly Native.SubclassProc Procedure = Dispatch;
            private static readonly UIntPtr SubclassId = UIntPtr.Zero;
            private readonly IntPtr handle;
            private readonly Action layout;
            private bool disposed;

            internal WindowHook(IntPtr handle, Action layout)
            {
                uint process;
                if (Native.GetWindowThreadProcessId(handle, out process) != Native.GetCurrentThreadId())
                    throw new InvalidOperationException("STRIP_VIEWPORT_UNSUPPORTED");
                this.handle = handle;
                this.layout = layout;
                if (!Active.TryAdd(handle, this)) throw new InvalidOperationException("STRIP_VIEWPORT_UNSUPPORTED");
                if (!Native.SetWindowSubclass(handle, Procedure, SubclassId, UIntPtr.Zero))
                {
                    WindowHook ignored;
                    Active.TryRemove(handle, out ignored);
                    throw new InvalidOperationException("STRIP_VIEWPORT_UNSUPPORTED");
                }
            }

            private static IntPtr Dispatch(IntPtr hwnd, uint message, IntPtr wParam, IntPtr lParam,
                UIntPtr id, UIntPtr reference)
            {
                WindowHook hook;
                Active.TryGetValue(hwnd, out hook);
                if (message == 0x82 && hook != null) hook.Dispose(); // WM_NCDESTROY
                IntPtr result = Native.DefSubclassProc(hwnd, message, wParam, lParam);
                if (hook != null && !hook.disposed && (message == 0x5 || message == 0x47 || message == 0x2E0))
                    hook.layout();
                return result;
            }

            public void Dispose()
            {
                if (disposed) return;
                disposed = true;
                // Remove only our named link. Restoring a saved WndProc directly
                // can remove callbacks that the host installed after this strip.
                Native.RemoveWindowSubclass(handle, Procedure, SubclassId);
                WindowHook ignored;
                Active.TryRemove(handle, out ignored);
            }
        }
    }

    [ComVisible(false)] public static class ViewportStripGeometry
    {
        public static Rectangle[] Reserve(Rectangle client, int height)
        {
            if (client.X != 0 || client.Y != 0 || client.Width <= 0 || height <= 0 || client.Height <= height)
                throw new InvalidOperationException("STRIP_VIEWPORT_TOO_SMALL");
            return new[] {new Rectangle(0,0,client.Width,height), new Rectangle(0,height,client.Width,client.Height-height)};
        }
    }

    internal static partial class Native
    {
        internal delegate bool EnumChildProc(IntPtr window, IntPtr parameter);
        [UnmanagedFunctionPointer(CallingConvention.Winapi)]
        internal delegate IntPtr SubclassProc(IntPtr window, uint message, IntPtr wParam, IntPtr lParam,
            UIntPtr id, UIntPtr reference);
        [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] internal static extern bool EnumChildWindows(IntPtr owner, EnumChildProc callback, IntPtr parameter);
        [DllImport("kernel32.dll")] internal static extern uint GetCurrentThreadId();
        [DllImport("comctl32.dll")] [return: MarshalAs(UnmanagedType.Bool)]
        internal static extern bool SetWindowSubclass(IntPtr window, SubclassProc callback, UIntPtr id, UIntPtr reference);
        [DllImport("comctl32.dll")] [return: MarshalAs(UnmanagedType.Bool)]
        internal static extern bool RemoveWindowSubclass(IntPtr window, SubclassProc callback, UIntPtr id);
        [DllImport("comctl32.dll")] internal static extern IntPtr DefSubclassProc(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] internal static extern IntPtr GetParent(IntPtr window);
        [DllImport("user32.dll")] internal static extern IntPtr GetAncestor(IntPtr window, uint flags);
        [DllImport("user32.dll")] internal static extern uint GetDpiForWindow(IntPtr window);
        [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] internal static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll")] private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
        [DllImport("user32.dll")] private static extern IntPtr GetWindowDpiAwarenessContext(IntPtr window);
        [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetClassName(IntPtr window, StringBuilder name, int capacity);
        [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool GetClientRect(IntPtr window, out Rect rect);
        [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool GetWindowRect(IntPtr window, out Rect rect);
        [DllImport("user32.dll")] private static extern int MapWindowPoints(IntPtr from, IntPtr to, ref Rect rect, uint count);
        [DllImport("user32.dll", SetLastError=true)] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);
        internal static string ClassName(IntPtr window) { var name=new StringBuilder(128); GetClassName(window,name,name.Capacity); return name.ToString(); }
        internal static Rectangle ClientBounds(IntPtr window)
        {
            Rect rect; if (!GetClientRect(window,out rect)) throw new InvalidOperationException("STRIP_VIEWPORT_UNAVAILABLE");
            return Rectangle.FromLTRB(rect.Left,rect.Top,rect.Right,rect.Bottom);
        }
        internal static Rectangle ChildBounds(IntPtr window, IntPtr parent)
        {
            Rect rect; if (!GetWindowRect(window,out rect)) throw new InvalidOperationException("STRIP_VIEWPORT_UNAVAILABLE");
            MapWindowPoints(IntPtr.Zero,parent,ref rect,2);
            return Rectangle.FromLTRB(rect.Left,rect.Top,rect.Right,rect.Bottom);
        }
        internal static void Place(IntPtr window, IntPtr after, Rectangle bounds, uint flags)
        {
            if (!SetWindowPos(window,after,bounds.X,bounds.Y,bounds.Width,bounds.Height,flags))
                throw new InvalidOperationException("STRIP_SLOT_REJECTED");
        }
        internal sealed class DpiScope : IDisposable
        {
            private IntPtr previous;
            internal DpiScope() : this(IntPtr.Zero) { }
            internal DpiScope(IntPtr window)
            {
                IntPtr desired=window==IntPtr.Zero ? new IntPtr(-4) : GetWindowDpiAwarenessContext(window);
                if(desired==IntPtr.Zero) throw new InvalidOperationException("STRIP_DPI_UNAVAILABLE");
                previous=SetThreadDpiAwarenessContext(desired);
                if (previous==IntPtr.Zero) throw new InvalidOperationException("STRIP_DPI_UNAVAILABLE");
            }
            public void Dispose() { if(previous!=IntPtr.Zero){SetThreadDpiAwarenessContext(previous);previous=IntPtr.Zero;} }
        }
    }
}
