using System;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelBro.NativeReview;

internal static class ControlTests
{
    private const uint ProbeMessage = 0x8051;

    [DllImport("user32.dll")]
    private static extern IntPtr SendMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool PrintWindow(IntPtr window, IntPtr device, uint flags);

    private sealed class ViewportProbe : Panel
    {
        internal int Messages;
        protected override void WndProc(ref Message message)
        {
            if (message.Msg == ProbeMessage) Messages++;
            base.WndProc(ref message);
        }
    }

    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int ConnectCall(IntPtr self, [MarshalAs(UnmanagedType.IDispatch)] object app, int mode,
        [MarshalAs(UnmanagedType.IDispatch)] object addin,
        [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int DisconnectCall(IntPtr self, int mode,
        [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);

    private static void VerifyOfficeLifecycleAbi()
    {
        // The installed IDTExtensibility2 typelib declares FDUAL and callbacks at slots 7/8.
        var attribute = (InterfaceTypeAttribute)Attribute.GetCustomAttribute(typeof(IAddinLifecycle), typeof(InterfaceTypeAttribute));
        if (attribute.Value != ComInterfaceType.InterfaceIsDual) throw new Exception("IDTExtensibility2 must expose the Office dual-interface vtable");
        var component = new Connect();
        var addin = new AddinStub();
        IntPtr pointer = Marshal.GetComInterfaceForObject(component, typeof(IAddinLifecycle));
        try
        {
            IntPtr table = Marshal.ReadIntPtr(pointer);
            var connect = (ConnectCall)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(table, 7 * IntPtr.Size), typeof(ConnectCall));
            var disconnect = (DisconnectCall)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(table, 8 * IntPtr.Size), typeof(DisconnectCall));
            Array custom = new object[0];
            Marshal.ThrowExceptionForHR(connect(pointer, new AddinStub(), 0, addin, ref custom));
            if (!Object.ReferenceEquals(addin.Object, component)) throw new Exception("Office lifecycle did not publish the UI component");
            Marshal.ThrowExceptionForHR(disconnect(pointer, 0, ref custom));
        }
        finally { Marshal.Release(pointer); }
    }
    private static void VerifyViewportReservation()
    {
        using (new Native.DpiScope())
        using (var form = new Form { ClientSize = new Size(700,300), ShowInTaskbar = false })
        using (var host = new Panel { Bounds = new Rectangle(0,0,700,300) })
        using (var grid = new ViewportProbe { Bounds = new Rectangle(0,0,700,300) })
        {
            form.Controls.Add(host); host.Controls.Add(grid);
            IntPtr owner = form.Handle, parent = host.Handle, view = grid.Handle;
            using (new Native.DpiScope())
            {
                var initial = Native.ClientBounds(parent);
                Native.Place(view,IntPtr.Zero,initial,0x14);
                using (var strip = new ViewportStrip(owner,parent,view,24,true,delegate {}))
                {
                    int height = (int)Math.Ceiling(24 * Native.GetDpiForWindow(parent) / 72.0);
                    if (Native.ChildBounds(view,parent).Top != height || !strip.Control.FitsContent)
                        throw new Exception("Native row must reserve grid space and fit its button: view=" + Native.ChildBounds(view,parent) +
                            "; expectedHeight="+height+"; bar="+strip.Control.ClientSize+"; label="+
                            strip.Control.Controls.OfType<Label>().Single(control => control.Text.Contains("修改")).Bounds+
                            "; button="+strip.Control.Controls.OfType<Button>().Single(control => control.AccessibleName == "退出双视图").Bounds);
                    Native.Place(parent,IntPtr.Zero,new Rectangle(0,0,800,400),0x14);
                    strip.VerifyAndLayout();
                    var available = Native.ClientBounds(parent);
                    if (Native.ChildBounds(view,parent) != ViewportStripGeometry.Reserve(available,height)[1])
                        throw new Exception("Viewport reservation did not follow its container resize");
                    Native.Place(view,IntPtr.Zero,available,0x14);
                    if (Native.ChildBounds(view,parent).Top != height)
                        throw new Exception("Host relayout covered the reserved native row");
                }
                if (Native.ChildBounds(view,parent) != Native.ClientBounds(parent))
                    throw new Exception("Closing the row must restore the full grid viewport");

                var subclassId = new UIntPtr(1);
                int subclassMessages = 0;
                Native.SubclassProc laterSubclass = delegate(IntPtr window, uint message, IntPtr wParam, IntPtr lParam,
                    UIntPtr id, UIntPtr reference) {
                    if (message == ProbeMessage) subclassMessages++;
                    return Native.DefSubclassProc(window, message, wParam, lParam);
                };
                try
                {
                    using (var strip = new ViewportStrip(owner, parent, view, 24, true, delegate {}))
                    {
                        if (!Native.SetWindowSubclass(view, laterSubclass, subclassId, UIntPtr.Zero))
                            throw new Exception("Synthetic host must be able to add a later subclass");
                        SendMessage(view, ProbeMessage, IntPtr.Zero, IntPtr.Zero);
                    }
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    SendMessage(view, ProbeMessage, IntPtr.Zero, IntPtr.Zero);
                    if (grid.Messages != 2 || subclassMessages != 2)
                        throw new Exception("Closing the strip must preserve the host window and the later subclass");
                }
                finally { Native.RemoveWindowSubclass(view, laterSubclass, subclassId); }

                var unsupported = new Rectangle(0,10,800,390);
                Native.Place(view,IntPtr.Zero,unsupported,0x14);
                bool rejected=false;
                try { using(var strip=new ViewportStrip(owner,parent,view,24,true,delegate {})) {} }
                catch(InvalidOperationException) { rejected=true; }
                if (!rejected || Native.ChildBounds(view,parent) != unsupported)
                    throw new Exception("Unsupported viewport must be rejected without changing it");
            }
        }
        var measured = ViewportStripGeometry.Reserve(new Rectangle(0,0,1436,1423),64);
        if(measured[0].IntersectsWith(measured[1]) || measured[0].Height+measured[1].Height!=1423)
            throw new Exception("Measured Office viewport must have a single row without overlay or loss");
    }
    private static void VerifySheetNavigation(StripControl strip)
    {
        // 与 WPS 条同一套顺序：表名下拉、上一张、位置、下一张、退出，全部靠右排。
        var names = new[] { "汇总表", "会员表", "订单表" };
        float scale;
        using (var graphics = strip.CreateGraphics()) scale = graphics.DpiX / 96f;
        // 条是物理像素：判据与夹具都必须按同一比例放大，否则 200% DPI 下量的是另一回事。
        strip.Size = new Size((int)Math.Ceiling(560 * scale), (int)Math.Ceiling(30 * scale));
        var requests = new System.Collections.Generic.List<int>();
        strip.ConfigureSheets(names, 1, requests.Add);
        var picker = strip.Controls.OfType<ComboBox>().Single();
        var button = strip.Controls.OfType<Button>().Single(control => control.AccessibleName == "退出双视图");
        var previous = strip.Controls.OfType<Button>().Single(control => control.AccessibleName == "上一张工作表");
        var next = strip.Controls.OfType<Button>().Single(control => control.AccessibleName == "下一张工作表");
        var counter = strip.Controls.OfType<Label>().Single(control => control.Text.Contains(" / "));
        if (!picker.Visible || picker.Items.Count != 3 || picker.SelectedIndex != 1 || counter.Text != "2 / 3")
            throw new Exception("Sheet picker must show the verified selection: " + picker.SelectedIndex + "; " + counter.Text);
        if (!previous.Enabled || !next.Enabled) throw new Exception("Both directions were available and must be enabled");
        // 从右往左：表名下拉、上一张、位置、下一张、退出 —— 与 WPS 条同一顺序。
        if (!(picker.Right <= previous.Left && previous.Right <= counter.Left &&
              counter.Right <= next.Left && next.Right <= button.Left && button.Right <= strip.Width))
            throw new Exception("Sheet navigation order must be [picker][previous][counter][next][exit] right-aligned: " +
                "picker=" + picker.Bounds + "; previous=" + previous.Bounds + "; counter=" + counter.Bounds +
                "; next=" + next.Bounds + "; exit=" + button.Bounds);
        if (!strip.FitsContent) throw new Exception("A 700px bar must fit the verified navigation");

        picker.SelectedIndex = 2;
        if (requests.Count != 1 || requests[0] != 2) throw new Exception("Choosing a sheet must hand the index to the host once");
        // 宿主还没回执：显示回到已核实的那张，导航全部禁用 —— 不许抢先切。
        strip.SetNavigationPending(true);
        if (picker.SelectedIndex != 1 || picker.Enabled || previous.Enabled || next.Enabled)
            throw new Exception("A pending request must keep the verified selection and disable navigation");
        strip.ConfigureSheets(names, 2, requests.Add);
        if (picker.SelectedIndex != 2 || counter.Text != "3 / 3" || !previous.Enabled || next.Enabled)
            throw new Exception("The host ack must move the selection and re-enable the reachable direction");
        previous.PerformClick();
        if (requests.Count != 2 || requests[1] != 1) throw new Exception("The previous button must request the neighbouring index");

        strip.Size = new Size((int)Math.Ceiling(200 * scale), (int)Math.Ceiling(30 * scale));
        if (strip.FitsContent) throw new Exception("A narrow bar cannot claim the navigation fits");

        var encoded = SheetNames.Encode(names);
        if (encoded != "3:汇总表3:会员表3:订单表") throw new Exception("Sheet list wire format changed: " + encoded);
        if (!SheetNames.Same(SheetNames.Parse(encoded), names)) throw new Exception("Sheet list must round-trip");
        foreach (var invalid in new[] { "", "0:", "4:汇总表5:", "5:汇总表5:汇总表", "32:" + new string('x', 32) })
        {
            bool rejected = false;
            try { SheetNames.Parse(invalid); } catch (ArgumentException) { rejected = true; }
            if (!rejected) throw new Exception("Invalid sheet list must be rejected: " + invalid);
        }
        bool tooMany = false;
        try { SheetNames.Parse(string.Concat(Enumerable.Repeat("1:a", 9))); } catch (ArgumentException) { tooMany = true; }
        if (!tooMany) throw new Exception("More than eight sheets must be rejected");
        strip.Size = new Size((int)Math.Ceiling(560 * scale), (int)Math.Ceiling(30 * scale));
        strip.ConfigureSheets(names, 0, requests.Add);
    }
    private static void CaptureOnScreen(Control control, string path)
    {
        // 把条放进一个无边框窗口真实显示一帧，再按屏幕矩形抓像素。
        // 抓不到就抛 —— 换成空白截图等于没有证据。
        var size = control.Size;
        using (var form = new Form())
        {
            form.FormBorderStyle = FormBorderStyle.None;
            form.ShowInTaskbar = false;
            form.StartPosition = FormStartPosition.Manual;
            form.Location = new Point(0, 0);
            form.ClientSize = size;
            form.TopMost = true;
            control.Location = Point.Empty;
            form.Controls.Add(control);
            try
            {
                form.Show();
                form.Activate();
                Application.DoEvents();
                var screen = form.RectangleToScreen(form.ClientRectangle);
                using (var strip = new Bitmap(screen.Width, screen.Height))
                {
                    // 屏幕抓取会抓到挡在前面的窗口，PrintWindow 抓的是这个窗口自己的合成结果。
                    using (var graphics = Graphics.FromImage(strip))
                    {
                        var device = graphics.GetHdc();
                        try { if (!PrintWindow(form.Handle, device, 2)) throw new Exception("PrintWindow failed for the strip capture"); }
                        finally { graphics.ReleaseHdc(device); }
                    }
                    // 条本身只有 30 逻辑像素高，直接存下来在缩略图里读不出字：上下各留白再存。
                    using (var canvas = new Bitmap(strip.Width, strip.Height * 3))
                    using (var graphics = Graphics.FromImage(canvas))
                    {
                        graphics.Clear(Color.FromArgb(240, 240, 240));
                        graphics.DrawImageUnscaled(strip, 0, strip.Height);
                        canvas.Save(path);
                    }
                    var seen = new System.Collections.Generic.HashSet<int>();
                    for (var x = 0; x < strip.Width; x += 4)
                        for (var y = 0; y < strip.Height; y += 2) seen.Add(strip.GetPixel(x, y).ToArgb());
                    if (seen.Count < 5) throw new Exception("The captured strip is blank: " + seen.Count + " colours");
                }
            }
            finally
            {
                form.Controls.Remove(control);
                control.Size = size;
            }
        }
    }
    [STAThread] private static int Main(string[] args)    {
        try
        {
            VerifyOfficeLifecycleAbi();
            VerifyViewportReservation();
            if (!ComparisonGeometry.LeftRight(Rectangle.FromLTRB(0,0,1440,1704),Rectangle.FromLTRB(1440,0,2880,1704)))
                throw new Exception("Observed adjacent physical visible frames must be accepted");
            if (ComparisonGeometry.LeftRight(Rectangle.FromLTRB(0,0,1451,1715),Rectangle.FromLTRB(1429,0,2880,1715)))
                throw new Exception("An actual visible overlap must still be rejected");
            if (!ComparisonGeometry.LeftRight(Rectangle.FromLTRB(-2880,0,-1440,1704),Rectangle.FromLTRB(-1440,0,0,1704)))
                throw new Exception("Negative monitor coordinates are valid");
            if (ComparisonGeometry.LeftRight(Rectangle.FromLTRB(0,0,1440,800),Rectangle.FromLTRB(1440,900,2880,1704)) ||
                ComparisonGeometry.LeftRight(Rectangle.Empty,Rectangle.FromLTRB(0,0,1440,1704)))
                throw new Exception("Unrelated or empty visible frames must be rejected");
            using (var strip = new StripControl())
            {
                strip.Size = new Size(700, 44);
                int exits = 0;
                strip.Configure(true, delegate { exits++; });
                var button = strip.Controls.OfType<Button>().Single(control => control.AccessibleName == "退出双视图");
                if (!button.Visible || button.Text != "← 退出双视图" || button.Right > strip.Width || button.Height < 26)
                    throw new Exception("Right strip button is missing or clipped");
                using (var bitmap = new Bitmap(strip.Width, strip.Height))
                { strip.DrawToBitmap(bitmap, strip.ClientRectangle); bitmap.Save(args[0]); }
                object[] message = { Message.Create(IntPtr.Zero, 0x21, IntPtr.Zero, IntPtr.Zero) };
                button.GetType().GetMethod("WndProc", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(button, message);
                if (((Message)message[0]).Result != new IntPtr(1)) throw new Exception("Activating click would be consumed");
                button.PerformClick(); button.PerformClick();
                if (exits != 1) throw new Exception("Exit was not consumed exactly once");
                VerifySheetNavigation(strip);
                var navigationShot = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(System.IO.Path.GetFullPath(args[0])),
                    "native-right-control-navigation.png");
                // DrawToBitmap 走 WM_PRINTCLIENT，主题 ComboBox 不画文字：截图会是一段空白，
                // 看起来像「下拉里没有表名」。这里按真实窗口抓屏 —— 证据要与宿主看到的同源。
                CaptureOnScreen(strip, navigationShot);
                strip.Configure(false, delegate { throw new Exception("Left strip cannot exit"); });
                if (button.Visible) throw new Exception("Duplicate exit button on left strip");
                if (strip.Controls.OfType<ComboBox>().Single().Visible || strip.Controls.OfType<Button>().Count(control => control.Visible) != 0)
                    throw new Exception("Left strip cannot carry sheet navigation");
                using (var bitmap = new Bitmap(strip.Width, strip.Height))
                { strip.DrawToBitmap(bitmap, strip.ClientRectangle); bitmap.Save(args[1]); }
            }
            Console.WriteLine("PASS: Office lifecycle ABI; native row reserves/resizes/restores viewport; unsupported layout unchanged; right button bounded; activating click retained; exit once; no left button; sheet navigation order/handoff/pending/fit. Not host acceptance.");
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}

[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDispatch)]
public sealed class AddinStub { public object Object { get; set; } }
