using System;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelBro.NativeReview;

internal static class ControlTests
{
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
        using (var grid = new Panel { Bounds = new Rectangle(0,0,700,300) })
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
                            "; expectedHeight="+height+"; bar="+strip.Control.ClientSize+"; label="+strip.Control.Controls.OfType<Label>().Single().Bounds+
                            "; button="+strip.Control.Controls.OfType<Button>().Single().Bounds);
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
    [STAThread] private static int Main(string[] args)
    {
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
                var button = strip.Controls.OfType<Button>().Single();
                if (!button.Visible || button.Text != "← 退出双视图" || button.Right > strip.Width || button.Height < 26)
                    throw new Exception("Right strip button is missing or clipped");
                using (var bitmap = new Bitmap(strip.Width, strip.Height))
                { strip.DrawToBitmap(bitmap, strip.ClientRectangle); bitmap.Save(args[0]); }
                object[] message = { Message.Create(IntPtr.Zero, 0x21, IntPtr.Zero, IntPtr.Zero) };
                button.GetType().GetMethod("WndProc", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(button, message);
                if (((Message)message[0]).Result != new IntPtr(1)) throw new Exception("Activating click would be consumed");
                button.PerformClick(); button.PerformClick();
                if (exits != 1) throw new Exception("Exit was not consumed exactly once");
                strip.Configure(false, delegate { throw new Exception("Left strip cannot exit"); });
                if (button.Visible) throw new Exception("Duplicate exit button on left strip");
                using (var bitmap = new Bitmap(strip.Width, strip.Height))
                { strip.DrawToBitmap(bitmap, strip.ClientRectangle); bitmap.Save(args[1]); }
            }
            Console.WriteLine("PASS: Office lifecycle ABI; native row reserves/resizes/restores viewport; unsupported layout unchanged; right button bounded; activating click retained; exit once; no left button. Not host acceptance.");
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}

[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDispatch)]
public sealed class AddinStub { public object Object { get; set; } }
