using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;

[assembly: System.Reflection.AssemblyVersion("1.0.0.2")]
[assembly: System.Runtime.CompilerServices.InternalsVisibleTo("ControlTests")]
[assembly: ComVisible(false)]

namespace ExcelBro.NativeReview
{
    // Fixed UI-only COM surface. No script, URL, file, cell or plan operations.
    [ComVisible(true), Guid("59E76E45-7182-4788-84ED-F9FB95262D97"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IReviewStrip
    {
        int ProtocolVersion { get; }
        bool FactoryReady { get; }
        string OpenComparison(object beforeWindow, object afterWindow, string nonce, int heightPoints, int leaseSeconds);
        string ReadState(string nonce);
        void CloseComparison(string nonce);
        string ImplementationVersion { get; }
    }

    [ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IAddinLifecycle
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, int connectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object addin,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int removeMode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), Guid("18A068D2-FCA2-43DC-BD24-060F9F63E15F"), ProgId("ExcelBro.ReviewStrip.Connect"), ClassInterface(ClassInterfaceType.None)]
    public sealed class Connect : IReviewStrip, IAddinLifecycle, Office.ICustomTaskPaneConsumer
    {
        private object application;
        private ViewportStrip beforePane, afterPane;
        private StripControl beforeControl, afterControl;
        private string session, state = "closed";
        private object beforeWindow, afterWindow;
        private string beforeIdentity, afterIdentity;
        private int leaseSeconds;
        private long expires;
        private Timer timer;
        private Control dispatcher;
        private bool deleting;
        public int ProtocolVersion { get { return 1; } }
        public string ImplementationVersion { get { return typeof(Connect).Assembly.GetName().Version.ToString(); } }
        public bool FactoryReady { get { return application != null && dispatcher != null && !dispatcher.IsDisposed; } }

        public void OnConnection(object app, int mode, object addin, ref Array custom)
        {
            application = app;
            dispatcher = new Control();
            IntPtr unused = dispatcher.Handle; // Hidden message target on the Office UI STA.
            ((dynamic)addin).Object = this;
        }
        public void CTPFactoryAvailable(Office.ICTPFactory instance) { }
        public void OnDisconnection(int mode, ref Array custom) { DeletePanes(); application = null; if (dispatcher != null) dispatcher.Dispose(); dispatcher = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { DeletePanes(); }

        private static bool SameComObject(object a, object b)
        {
            if (a == null || b == null) return false;
            IntPtr x = IntPtr.Zero, y = IntPtr.Zero;
            try { x = Marshal.GetIUnknownForObject(a); y = Marshal.GetIUnknownForObject(b); return x == y; }
            finally { if (x != IntPtr.Zero) Marshal.Release(x); if (y != IntPtr.Zero) Marshal.Release(y); }
        }
        private static IntPtr Handle(object window)
        {
            long raw = Convert.ToInt64(((dynamic)window).Hwnd);
            IntPtr handle = new IntPtr(raw);
            uint process;
            Native.GetWindowThreadProcessId(handle, out process);
            if (!Native.IsWindow(handle) || process != Process.GetCurrentProcess().Id) throw new InvalidOperationException("STRIP_OWNER_CHANGED");
            // WPS may expose an inner XLMAIN. Separate views in the same outer window
            // still resolve to the same root and are rejected by VerifyPair.
            IntPtr root = Native.GetAncestor(handle, 2);
            Native.GetWindowThreadProcessId(root, out process);
            if (!Native.IsWindow(root) || process != Process.GetCurrentProcess().Id) throw new InvalidOperationException("STRIP_OWNER_CHANGED");
            return root;
        }
        private static string Identity(object window)
        {
            dynamic book = ((dynamic)window).ActiveSheet.Parent;
            string fullName = Convert.ToString(book.FullName), name = Convert.ToString(book.Name);
            // Metadata only. Deliberately does not inspect cells, change Saved, save or activate.
            using (var sha = SHA256.Create())
                return Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(fullName + "\0" + name)));
        }
        private void VerifyPair()
        {
            if (!SameComObject(((dynamic)beforeWindow).Application, application) ||
                !SameComObject(((dynamic)afterWindow).Application, application)) throw new InvalidOperationException("STRIP_OWNER_CHANGED");
            IntPtr left = Handle(beforeWindow), right = Handle(afterWindow);
            if (left == right || !Native.IsWindowVisible(left) || !Native.IsWindowVisible(right) ||
                Identity(beforeWindow) != beforeIdentity || Identity(afterWindow) != afterIdentity)
                throw new InvalidOperationException("STRIP_OWNER_CHANGED");
            Native.Rect l, r;
            // Both DWM rectangles use physical visible edges. GetWindowRect includes invisible
            // resize borders (and is DPI virtualized), which overlap even for perfectly tiled windows.
            if (Native.DwmGetWindowAttribute(left, 9, out l, Marshal.SizeOf(typeof(Native.Rect))) != 0 ||
                Native.DwmGetWindowAttribute(right, 9, out r, Marshal.SizeOf(typeof(Native.Rect))) != 0)
                throw new InvalidOperationException("STRIP_FRAME_UNAVAILABLE");
            if (!ComparisonGeometry.LeftRight(Rectangle.FromLTRB(l.Left,l.Top,l.Right,l.Bottom),
                Rectangle.FromLTRB(r.Left,r.Top,r.Right,r.Bottom)))
                throw new InvalidOperationException("STRIP_PAIR_NOT_LEFT_RIGHT");
        }
        private void RequestExit()
        {
            if (state != "ready") return;
            state = "exit_requested";
            if (afterControl != null) afterControl.SetReturning();
        }
        public string OpenComparison(object before, object after, string nonce, int points, int seconds)
        {
            return OnUI(delegate { return OpenCore(before, after, nonce, points, seconds); });
        }
        private T OnUI<T>(Func<T> action)
        {
            var target = dispatcher;
            if (target == null || target.IsDisposed) throw new InvalidOperationException("STRIP_FACTORY_UNAVAILABLE");
            return target.InvokeRequired ? (T)target.Invoke(action) : action();
        }
        private string OpenCore(object before, object after, string nonce, int points, int seconds)
        {
            if (!FactoryReady) throw new InvalidOperationException("STRIP_FACTORY_UNAVAILABLE");
            Guid parsed;
            if (!Guid.TryParseExact(nonce, "D", out parsed) || points < 24 || points > 80 || seconds < 10 || seconds > 300)
                throw new ArgumentException("STRIP_INVALID_REQUEST");
            if (session != null && state != "closed" && state != "expired" && state != "unavailable") throw new InvalidOperationException("STRIP_BUSY");
            DeletePanes();
            beforeWindow = before; afterWindow = after;
            beforeIdentity = Identity(before); afterIdentity = Identity(after);
            VerifyPair();
            session = nonce; state = "opening"; leaseSeconds = seconds;
            try
            {
                beforePane = ViewportStrip.Attach(Handle(before), points, false, RequestExit);
                afterPane = ViewportStrip.Attach(Handle(after), points, true, RequestExit);
                beforeControl = beforePane.Control;
                afterControl = afterPane.Control;
                VerifyPair();
                if (!beforeControl.FitsContent || !afterControl.FitsContent)
                    throw new InvalidOperationException("STRIP_BUTTON_CLIPPED");
                state = "ready"; expires = Stopwatch.GetTimestamp() + (long)seconds * Stopwatch.Frequency;
                timer = new Timer { Interval = 1000 };
                timer.Tick += delegate {
                    if (Stopwatch.GetTimestamp() > expires) { state = "expired"; DeletePanes(); }
                };
                timer.Start();
                return state;
            }
            catch { state = "unavailable"; DeletePanes(); throw; }
        }
        public string ReadState(string nonce)
        {
            return OnUI(delegate { return ReadCore(nonce); });
        }
        private string ReadCore(string nonce)
        {
            if (nonce != session) throw new InvalidOperationException("STRIP_SESSION_MISMATCH");
            if (state == "ready")
            {
                try
                {
                    VerifyPair();
                    beforePane.VerifyAndLayout(); afterPane.VerifyAndLayout();
                    if (!beforeControl.FitsContent || !afterControl.FitsContent) throw new InvalidOperationException("STRIP_BUTTON_CLIPPED");
                    if (!beforePane.Visible || !afterPane.Visible) RequestExit();
                }
                catch { state = "unavailable"; DeletePanes(); }
            }
            expires = Stopwatch.GetTimestamp() + (long)leaseSeconds * Stopwatch.Frequency;
            return state;
        }
        public void CloseComparison(string nonce)
        {
            OnUI<object>(delegate { CloseCore(nonce); return null; });
        }
        private void CloseCore(string nonce)
        {
            if (nonce != session) throw new InvalidOperationException("STRIP_SESSION_MISMATCH");
            state = "closed"; DeletePanes(); session = null;
        }
        private void DeletePanes()
        {
            if (deleting) return;
            deleting = true;
            try
            {
                if (timer != null) { timer.Stop(); timer.Dispose(); timer = null; }
                foreach (ViewportStrip pane in new[] {beforePane, afterPane})
                    if (pane != null) try { pane.Dispose(); } catch { }
                beforePane = afterPane = null; beforeControl = afterControl = null;
            }
            finally { deleting = false; }
        }
    }

    [ComVisible(true), Guid("47B854FD-87A4-4081-AC26-83DBCC115D76"), ProgId("ExcelBro.ReviewStrip.Control"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class StripControl : UserControl
    {
        private readonly Label caption;
        private readonly ExitButton button;
        private readonly IntPtr nativeParent;
        private Action exit;
        public StripControl() : this(IntPtr.Zero) { }
        internal StripControl(IntPtr parent)
        {
            nativeParent = parent;
            if (parent != IntPtr.Zero) Visible = false;
            BackColor = Color.White; AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Microsoft YaHei UI", 10, FontStyle.Regular);
            caption = new Label { AutoSize = true, Text = "修改前 · 执行前副本", TextAlign = ContentAlignment.MiddleLeft };
            button = new ExitButton { Text = "← 退出双视图", AccessibleName = "退出双视图", FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(33,100,65), ForeColor = Color.White, TabIndex = 0, UseVisualStyleBackColor = false };
            button.FlatAppearance.BorderSize = 0;
            button.Click += delegate { if (button.Enabled && exit != null) { button.Enabled = false; exit(); } };
            Controls.Add(caption); Controls.Add(button);
            Resize += delegate { PlaceControls(); };
            Configure(false, null);
        }
        protected override CreateParams CreateParams
        {
            get
            {
                var parameters = base.CreateParams;
                if (nativeParent != IntPtr.Zero)
                {
                    parameters.Parent = nativeParent;
                    parameters.Style = (parameters.Style | 0x40000000) & 0x7fffffff;
                }
                return parameters;
            }
        }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x21) { m.Result = new IntPtr(1); return; }
            base.WndProc(ref m);
        }
        [ComVisible(false)] public void Configure(bool after, Action action)
        {
            caption.Text = after ? "修改后 · 原工作簿" : "修改前 · 执行前副本";
            caption.Font = new Font(Font, FontStyle.Bold);
            button.Visible = after; button.Enabled = true; exit = action; PlaceControls();
        }
        [ComVisible(false)] public void SetReturning() { button.Enabled = false; button.Text = "正在返回审阅…"; }
        private void PlaceControls()
        {
            float scale;
            using (var graphics = CreateGraphics()) scale = graphics.DpiX / 96f;
            int margin = Math.Max(6, (int)Math.Ceiling(6 * scale));
            int width = (int)Math.Ceiling(152 * scale), height = (int)Math.Ceiling(26 * scale);
            caption.Location = new Point(margin, Math.Max(0, (ClientSize.Height - caption.Height) / 2));
            button.SetBounds(Math.Max(0, ClientSize.Width - width - margin), margin / 2, width, Math.Max(height, ClientSize.Height - margin));
        }
        [ComVisible(false)] public bool FitsContent { get { return ClientSize.Width > 0 && ClientSize.Height > 0 &&
            caption.Bottom <= ClientSize.Height && caption.Right <= ClientSize.Width &&
            (!button.Visible || (button.Bottom <= ClientSize.Height && button.Right <= ClientSize.Width && caption.Right + 6 <= button.Left)); } }
    }
    internal sealed class ExitButton : Button
    {
        protected override void WndProc(ref Message m)
        {
            // MA_ACTIVATE, never MA_ACTIVATEANDEAT: the activating click remains a click.
            if (m.Msg == 0x21) { m.Result = new IntPtr(1); return; }
            base.WndProc(ref m);
        }
    }
    [ComVisible(false)] public static class ComparisonGeometry
    {
        public static bool LeftRight(Rectangle left, Rectangle right)
        {
            return left.Width > 0 && right.Width > 0 && left.Height > 0 && right.Height > 0 &&
                (long)left.Right <= (long)right.Left + 1 && Math.Min(left.Bottom,right.Bottom) > Math.Max(left.Top,right.Top);
        }
    }
    internal static partial class Native
    {
        [StructLayout(LayoutKind.Sequential)] internal struct Rect { public int Left, Top, Right, Bottom; }
        [DllImport("user32.dll")] internal static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint process);
        [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] internal static extern bool IsWindow(IntPtr hwnd);
        [DllImport("dwmapi.dll")] internal static extern int DwmGetWindowAttribute(IntPtr hwnd, int attribute, out Rect rect, int size);
    }
}
