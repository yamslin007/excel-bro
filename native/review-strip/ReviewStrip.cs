using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;

[assembly: System.Reflection.AssemblyVersion("1.0.0.4")]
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
        string ConfigureSheets(string nonce, string names, int selected);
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
        private string[] sheets = new string[0];
        private int selectedSheet, requestedSheet = -1;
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
            sheets = new string[0]; selectedSheet = 0; requestedSheet = -1;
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
            // 用户点了上一张/下一张/下拉里的表：把目标序号交回宿主，**不自己切**。
            // 切表要两侧同时换并逐项复核（`select_copy_sheet` 那条链），组件只会画条。
            // 请求在宿主回执（`ConfigureSheets` 的 selected 等于它）之前一直挂着。
            if (state == "ready" && requestedSheet >= 0) return "navigate:" + requestedSheet.ToString(System.Globalization.CultureInfo.InvariantCulture);
            return state;
        }
        /**
         * 宿主回执：确认两侧已经切到 `selected`，并给出本次对比的完整表清单。
         *
         * `names` 用长度前缀编码（`"<len>:<name>"` 连写）而不是 SafeArray：跨 COM 传数组
         * 在双接口上要额外的 VARIANT 约定，长度前缀是两端都能一眼校验的定长格式，
         * 解析器本身也有用例（`SheetNames.Parse`）。
         */
        public string ConfigureSheets(string nonce, string names, int selected)
        {
            return OnUI(delegate { return ConfigureCore(nonce, names, selected); });
        }
        private string ConfigureCore(string nonce, string names, int selected)
        {
            if (nonce != session) throw new InvalidOperationException("STRIP_SESSION_MISMATCH");
            if (state != "ready") throw new InvalidOperationException("STRIP_NOT_READY");
            var incoming = SheetNames.Parse(names);
            if (selected < 0 || selected >= incoming.Length) throw new ArgumentException("STRIP_INVALID_REQUEST");
            // 清单在一次会话里不许换：换表 ≠ 换清单。
            if (sheets.Length > 0 && !SheetNames.Same(sheets, incoming)) throw new ArgumentException("STRIP_INVALID_REQUEST");
            // 只接受对「用户刚点的那张」的回执；其它回执是旧的，不许把请求抹掉。
            if (requestedSheet >= 0 && selected != requestedSheet) throw new ArgumentException("STRIP_INVALID_REQUEST");
            VerifyPair();
            var previous = sheets; var previousSelected = selectedSheet;
            sheets = incoming; selectedSheet = selected;
            if (afterControl != null) afterControl.ConfigureSheets(sheets, selected, RequestSheet);
            if (afterControl != null && !afterControl.FitsContent)
            {
                sheets = previous; selectedSheet = previousSelected;
                if (afterControl != null) afterControl.ConfigureSheets(sheets, previousSelected, RequestSheet);
                throw new InvalidOperationException("STRIP_BUTTON_CLIPPED");
            }
            requestedSheet = -1;
            return state;
        }
        private void RequestSheet(int index)
        {
            if (state != "ready" || requestedSheet >= 0) return;
            if (index < 0 || index >= sheets.Length || index == selectedSheet) return;
            requestedSheet = index;
            // 停在上一次已核实的表上，等宿主回执；期间导航全部禁用。
            if (afterControl != null) afterControl.SetNavigationPending(true);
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
        private readonly ComboBox picker;
        private readonly Button previous, next;
        private readonly Label counter;
        private readonly IntPtr nativeParent;
        private Action exit;
        // **不要用 `Control.Visible` 做布局判据**：父控件隐藏时 WinForms 报的是"有效可见性"，
        // 于是布局在「条还没显示」的那一刻会把按钮当成不存在的，位置留在 (0,0)。
        private bool hasExit, hasNavigation;
        private Action<int> request;
        private string[] sheets = new string[0];
        private int selected;
        private bool syncing;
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
            // 多表任务里，对比的是哪一张要能当场换 —— 与 WPS 条同一套顺序：
            // [表名 ▾] [‹] [i / n] [›] [退出双视图]，全部靠右排。
            picker = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, AccessibleName = "对比工作表",
                TabIndex = 1, Visible = false, FlatStyle = FlatStyle.Flat };
            previous = new Button { Text = "‹", AccessibleName = "上一张工作表", TabIndex = 2, Visible = false, FlatStyle = FlatStyle.Flat };
            counter = new Label { TextAlign = ContentAlignment.MiddleCenter, Visible = false };
            next = new Button { Text = "›", AccessibleName = "下一张工作表", TabIndex = 3, Visible = false, FlatStyle = FlatStyle.Flat };
            picker.SelectedIndexChanged += delegate
            {
                if (syncing || request == null || picker.SelectedIndex < 0) return;
                request(picker.SelectedIndex);
            };
            previous.Click += delegate { if (request != null && selected > 0) request(selected - 1); };
            next.Click += delegate { if (request != null && selected + 1 < sheets.Length) request(selected + 1); };
            Controls.Add(caption); Controls.Add(button);
            Controls.Add(picker); Controls.Add(previous); Controls.Add(counter); Controls.Add(next);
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
            // 导航只属于右条（原表那一侧）：左条永远只有标题。
            hasExit = after; hasNavigation = hasExit && sheets.Length > 1;
            picker.Visible = previous.Visible = counter.Visible = next.Visible = hasNavigation;
            button.Visible = after; button.Enabled = true; exit = action; PlaceControls();
        }
        [ComVisible(false)] public void ConfigureSheets(string[] names, int selectedIndex, Action<int> requestSheet)
        {
            syncing = true;
            try
            {
                sheets = names ?? new string[0]; selected = selectedIndex; request = requestSheet;
                hasNavigation = hasExit && sheets.Length > 1;
                picker.Visible = previous.Visible = counter.Visible = next.Visible = hasNavigation;
                if (hasNavigation)
                {
                    if (picker.Items.Count != sheets.Length)
                    {
                        picker.Items.Clear();
                        foreach (var name in sheets) picker.Items.Add(name);
                    }
                    for (int i = 0; i < sheets.Length; i++)
                        if (!string.Equals(Convert.ToString(picker.Items[i]), sheets[i], StringComparison.Ordinal)) picker.Items[i] = sheets[i];
                    picker.SelectedIndex = Math.Min(Math.Max(0, selected), sheets.Length - 1);
                    counter.Text = (selected + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + " / " +
                        sheets.Length.ToString(System.Globalization.CultureInfo.InvariantCulture);
                }
            }
            finally { syncing = false; }
            SetNavigationPending(false);
            PlaceControls();
        }
        [ComVisible(false)] public void SetNavigationPending(bool pending)
        {
            bool many = hasNavigation;
            if (pending)
            {
                // 用户点了新的一格，但两侧还没切过去：显示回到已核实的那张，全部禁用。
                syncing = true;
                try { if (picker.SelectedIndex != selected) picker.SelectedIndex = selected; } finally { syncing = false; }
            }
            picker.Enabled = many && !pending;
            previous.Enabled = many && !pending && selected > 0;
            next.Enabled = many && !pending && selected + 1 < sheets.Length;
        }
        [ComVisible(false)] public void SetReturning() { button.Enabled = false; button.Text = "正在返回审阅…"; }
        /** 靠右排的控件，**从右往左**给出：退出、下一张、位置、上一张、表名下拉。
         *
         * 判据一律读 `hasExit`/`hasNavigation` 这两个显式标志，不读 `Control.Visible`：
         * 父控件还没显示时 WinForms 报的是有效可见性，会把已经设好的按钮当成不存在。
         */
        private Control[] RightControls()
        {
            var list = new System.Collections.Generic.List<Control>();
            if (hasExit) list.Add(button);
            if (hasNavigation) { list.Add(next); list.Add(counter); list.Add(previous); list.Add(picker); }
            return list.ToArray();
        }
        private static int BaseWidth(Control control)
        {
            if (control == null) return 0;
            switch (control.AccessibleName)
            {
                case "退出双视图": return 152;
                case "对比工作表": return 90;
                case "下一张工作表": return 58;
                case "上一张工作表": return 58;
                default: return 42; // 位置计数「i / n」
            }
        }
        private void PlaceControls()
        {
            float scale;
            using (var graphics = CreateGraphics()) scale = graphics.DpiX / 96f;
            int margin = Math.Max(6, (int)Math.Ceiling(6 * scale));
            int height = (int)Math.Ceiling(26 * scale);
            int tall = Math.Max(height, ClientSize.Height - margin);
            int top = margin / 2;
            caption.Location = new Point(margin, Math.Max(0, (ClientSize.Height - caption.Height) / 2));
            int right = ClientSize.Width - margin;
            foreach (var control in RightControls())
            {
                int controlWidth = (int)Math.Ceiling(BaseWidth(control) * scale);
                right -= controlWidth;
                control.SetBounds(Math.Max(0, right), top, controlWidth,
                    control == button ? tall : Math.Max(height, (int)Math.Ceiling(24 * scale)));
                right -= Math.Max(3, margin / 2);
            }
        }
        [ComVisible(false)] public bool FitsContent
        {
            get
            {
                if (ClientSize.Width <= 0 || ClientSize.Height <= 0) return false;
                if (caption.Bottom > ClientSize.Height || caption.Right > ClientSize.Width) return false;
                int left = ClientSize.Width;
                foreach (var control in RightControls())
                {
                    if (control.Bottom > ClientSize.Height || control.Right > ClientSize.Width || control.Left < 0) return false;
                    left = Math.Min(left, control.Left);
                }
                return caption.Right + 6 <= left;
            }
        }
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
    /** 表清单的线上格式：`"<len>:<name>"` 连写（`5:汇总表7:会员表6:订单表`）。
     *
     * 不用 SafeArray 传数组：双接口上要额外的 VARIANT 约定，出错时的 HRESULT 又说不清
     * 是哪一段；长度前缀是两端都能一眼校验的定长格式，解析器本身也有用例。
     * 上限与 Excel 一致：最多 8 张、每张 1..31 个字符、不许重名。
     */
    [ComVisible(false)] public static class SheetNames
    {
        public const int Maximum = 8;
        public const int MaximumLength = 31;
        public static string[] Parse(string packet)
        {
            if (string.IsNullOrEmpty(packet)) throw new ArgumentException("STRIP_INVALID_REQUEST");
            var names = new System.Collections.Generic.List<string>();
            int index = 0;
            while (index < packet.Length)
            {
                int colon = packet.IndexOf(':', index);
                if (colon <= index || colon - index > 2) throw new ArgumentException("STRIP_INVALID_REQUEST");
                int length;
                if (!int.TryParse(packet.Substring(index, colon - index), out length) ||
                    length < 1 || length > MaximumLength) throw new ArgumentException("STRIP_INVALID_REQUEST");
                if (colon + 1 + length > packet.Length) throw new ArgumentException("STRIP_INVALID_REQUEST");
                string name = packet.Substring(colon + 1, length);
                if (name.IndexOf('\0') >= 0) throw new ArgumentException("STRIP_INVALID_REQUEST");
                foreach (var existing in names)
                    if (string.Equals(existing, name, StringComparison.Ordinal)) throw new ArgumentException("STRIP_INVALID_REQUEST");
                names.Add(name);
                if (names.Count > Maximum) throw new ArgumentException("STRIP_INVALID_REQUEST");
                index = colon + 1 + length;
            }
            if (names.Count == 0) throw new ArgumentException("STRIP_INVALID_REQUEST");
            return names.ToArray();
        }
        public static string Encode(string[] names)
        {
            var text = new StringBuilder();
            foreach (var name in names)
            {
                if (string.IsNullOrEmpty(name) || name.Length > MaximumLength) throw new ArgumentException("STRIP_INVALID_REQUEST");
                text.Append(name.Length.ToString(System.Globalization.CultureInfo.InvariantCulture)).Append(':').Append(name);
            }
            return text.ToString();
        }
        public static bool Same(string[] left, string[] right)
        {
            if (left == null || right == null || left.Length != right.Length) return false;
            for (int i = 0; i < left.Length; i++)
                if (!string.Equals(left[i], right[i], StringComparison.Ordinal)) return false;
            return true;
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
