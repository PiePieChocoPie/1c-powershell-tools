if (-not ('OneCComActivation' -as [type])) {
Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;

public static class OneCComActivation {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct ACTCTX {
        public int Size, Flags;
        public string Source;
        public ushort Architecture, Language;
        public string AssemblyDirectory, ResourceName, ApplicationName;
        public IntPtr Module;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CreateActCtx(ref ACTCTX context);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool ActivateActCtx(IntPtr context, out UIntPtr cookie);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool DeactivateActCtx(int flags, UIntPtr cookie);
    [DllImport("kernel32.dll")]
    private static extern void ReleaseActCtx(IntPtr context);
    [DllImport("ole32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void CLSIDFromProgID(string progId, out Guid classId);
    [DllImport("ole32.dll", PreserveSig = false)]
    private static extern void CoCreateInstance(ref Guid classId, IntPtr outer, int context,
        ref Guid interfaceId, [MarshalAs(UnmanagedType.IDispatch)] out object result);

    private static IntPtr activeContext;
    private static UIntPtr activeCookie;

    public static void Close() {
        if (activeContext == IntPtr.Zero) return;
        DeactivateActCtx(0, activeCookie);
        ReleaseActCtx(activeContext);
        activeContext = IntPtr.Zero;
    }

    public static object Create(string manifest, string platformBin) {
        var settings = new ACTCTX {
            Size = Marshal.SizeOf(typeof(ACTCTX)),
            Flags = 4,
            Source = manifest,
            AssemblyDirectory = platformBin
        };
        IntPtr context = CreateActCtx(ref settings);
        if (context == new IntPtr(-1)) throw new Win32Exception();
        try {
            UIntPtr cookie;
            if (!ActivateActCtx(context, out cookie)) throw new Win32Exception();
            try {
                Guid classId;
                CLSIDFromProgID("V83.COMConnector", out classId);
                Guid dispatch = new Guid("00020400-0000-0000-C000-000000000046");
                object connector;
                CoCreateInstance(ref classId, IntPtr.Zero, 1, ref dispatch, out connector);
                activeCookie = cookie;
                activeContext = context;
                return connector;
            } finally {
                if (activeContext == IntPtr.Zero) DeactivateActCtx(0, cookie);
            }
        } finally {
            if (activeContext == IntPtr.Zero) ReleaseActCtx(context);
        }
    }
}
'@
}
