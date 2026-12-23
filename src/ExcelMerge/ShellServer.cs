using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using ShellDataObject = System.Runtime.InteropServices.ComTypes.IDataObject;
using Timer = System.Windows.Forms.Timer;

namespace ExcelMerge;

internal sealed class ShellServer : ApplicationContext
{
    // Also used by the installer when registering the Explorer verb.
    private static readonly Guid ClassId = new("8D556655-8654-4D34-8B92-68A3AF659E98");
    private static readonly Guid InstallationClassId = new("BC3026D7-8A71-456F-ACE1-329595E4C69F");
    private readonly Control dispatcher = new();
    private readonly Timer idleTimer = new() { Interval = 15_000 };
    private readonly Queue<(string[] Files, MergeMode Mode)> pending = new();
    private bool busy;

    private ShellServer()
    {
        _ = dispatcher.Handle;
        idleTimer.Tick += (_, _) => ExitThread();
        idleTimer.Start();
    }

    public static void Run()
    {
        Application.OleRequired();
        using var server = new ShellServer();
        var standard = server.Register(ClassId, MergeMode.Standard);
        try
        {
            var installation = server.Register(InstallationClassId, MergeMode.InstallationDrawing);
            try { Application.Run(server); }
            finally { CoRevokeClassObject(installation); }
        }
        finally { CoRevokeClassObject(standard); }
    }

    private uint Register(Guid classId, MergeMode mode)
    {
        var factory = new DropTargetFactory(files => Enqueue(files, mode));
        const uint localServer = 4;
        const uint multipleUse = 1;
        Marshal.ThrowExceptionForHR(CoRegisterClassObject(ref classId, factory, localServer, multipleUse, out var cookie));
        return cookie;
    }

    private void Enqueue(string[] files, MergeMode mode)
    {
        pending.Enqueue((files, mode));
        idleTimer.Stop();
        if (!busy)
        {
            busy = true;
            // Return from the COM call before displaying a dialog or reading any files.
            dispatcher.BeginInvoke(ProcessSelection);
        }
    }

    private void ProcessSelection()
    {
        if (pending.Count > 0)
        {
            var (files, mode) = pending.Dequeue();
            var window = Program.CreateMergeWindow(files, mode);
            window.FormClosed += (_, _) => dispatcher.BeginInvoke(ProcessSelection);
            // Surface the window over Explorer when the COM activation has no foreground permission.
            window.TopMost = true;
            window.Show();
            window.Activate();
            window.BeginInvoke(new Action(() => { if (!window.IsDisposed) window.TopMost = false; }));
            return;
        }

        busy = false;
        idleTimer.Start();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            idleTimer.Dispose();
            dispatcher.Dispose();
        }
        base.Dispose(disposing);
    }

    [DllImport("ole32.dll")]
    private static extern int CoRegisterClassObject(ref Guid classId, [MarshalAs(UnmanagedType.Interface)] IClassFactory factory, uint context, uint flags, out uint cookie);

    [DllImport("ole32.dll")]
    private static extern int CoRevokeClassObject(uint cookie);
}

[ComImport, Guid("00000001-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface IClassFactory
{
    [PreserveSig] int CreateInstance(IntPtr outer, ref Guid interfaceId, out IntPtr instance);
    [PreserveSig] int LockServer([MarshalAs(UnmanagedType.Bool)] bool locked);
}

[ComVisible(true), ClassInterface(ClassInterfaceType.None)]
internal sealed class DropTargetFactory : IClassFactory
{
    private readonly Action<string[]> submit;

    public DropTargetFactory(Action<string[]> submit) => this.submit = submit;

    public int CreateInstance(IntPtr outer, ref Guid interfaceId, out IntPtr instance)
    {
        instance = IntPtr.Zero;
        if (outer != IntPtr.Zero)
            return unchecked((int)0x80040110); // CLASS_E_NOAGGREGATION

        var unknown = Marshal.GetIUnknownForObject(new ExplorerDropTarget(submit));
        try { return Marshal.QueryInterface(unknown, ref interfaceId, out instance); }
        finally { Marshal.Release(unknown); }
    }

    public int LockServer(bool locked) => 0;
}

[ComImport, Guid("00000122-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface IDropTarget
{
    [PreserveSig] int DragEnter(ShellDataObject data, uint keys, Point point, ref uint effect);
    [PreserveSig] int DragOver(uint keys, Point point, ref uint effect);
    [PreserveSig] int DragLeave();
    [PreserveSig] int Drop(ShellDataObject data, uint keys, Point point, ref uint effect);
}

[ComVisible(true), ClassInterface(ClassInterfaceType.None)]
internal sealed class ExplorerDropTarget : IDropTarget
{
    private readonly Action<string[]> submit;

    public ExplorerDropTarget(Action<string[]> submit) => this.submit = submit;

    public int DragEnter(ShellDataObject data, uint keys, Point point, ref uint effect) => 0;
    public int DragOver(uint keys, Point point, ref uint effect) => 0;
    public int DragLeave() => 0;

    public int Drop(ShellDataObject data, uint keys, Point point, ref uint effect)
    {
        effect = 0; // The menu command does not perform a shell copy or move.
        var fileList = new FORMATETC
        {
            cfFormat = 15, // CF_HDROP
            dwAspect = DVASPECT.DVASPECT_CONTENT,
            lindex = -1,
            tymed = TYMED.TYMED_HGLOBAL,
        };
        try
        {
            data.GetData(ref fileList, out var medium);
            try
            {
                var count = DragQueryFile(medium.unionmember, uint.MaxValue, null, 0);
                var paths = new string[count];
                for (uint i = 0; i < count; i++)
                {
                    var length = DragQueryFile(medium.unionmember, i, null, 0);
                    var buffer = new StringBuilder(checked((int)length + 1));
                    if (DragQueryFile(medium.unionmember, i, buffer, (uint)buffer.Capacity) == 0)
                        throw new IOException("无法读取资源管理器选中的文件路径。");
                    paths[i] = buffer.ToString();
                }
                submit(paths);
            }
            finally { ReleaseStgMedium(ref medium); }
            return 0;
        }
        catch (Exception error)
        {
            return Marshal.GetHRForException(error);
        }
    }

    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern uint DragQueryFile(IntPtr drop, uint index, StringBuilder? buffer, uint length);

    [DllImport("ole32.dll")]
    private static extern void ReleaseStgMedium(ref STGMEDIUM medium);
}
