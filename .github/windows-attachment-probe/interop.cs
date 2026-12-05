using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

public static class GridGrindAttachmentProbe {
    [ComImport, Guid("73db1241-1e85-4581-8e4f-a81e1d0f8c57"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface Attachment {
        void SetClientTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
        void SetClientGuid(ref Guid client);
        void SetLocalPath([MarshalAs(UnmanagedType.LPWStr)] string path);
        void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
        void SetSource([MarshalAs(UnmanagedType.LPWStr)] string source);
        void SetReferrer([MarshalAs(UnmanagedType.LPWStr)] string referrer);
        [PreserveSig] int CheckPolicy();
        [PreserveSig] int Prompt(IntPtr parent, int prompt, out int action);
    }

    public static int[] Prompt(IntPtr owner, string path, string origin) {
        Type type = Type.GetTypeFromCLSID(new Guid("4125dd96-e03a-4103-8f70-e0597d803b9c"), true);
        Attachment attachment = (Attachment)Activator.CreateInstance(type);
        try {
            attachment.SetLocalPath(path);
            attachment.SetSource(origin);
            int policy = attachment.CheckPolicy();
            int action = 0;
            int result = policy == 1 ? attachment.Prompt(owner, 2, out action) : policy;
            return new int[] { policy, result, action };
        } finally {
            Marshal.ReleaseComObject(attachment);
        }
    }

    private delegate bool EnumCallback(IntPtr hwnd, IntPtr context);
    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumCallback callback, IntPtr context);
    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr hwnd, uint command);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
    [DllImport("user32.dll")] private static extern int GetDlgCtrlID(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hwnd, StringBuilder name, int maximum);
    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr OpenInputDesktop(uint flags, bool inherit, uint access);
    [DllImport("user32.dll")] private static extern bool CloseDesktop(IntPtr desktop);

    public static int InputDesktopError() {
        IntPtr desktop = OpenInputDesktop(0, false, 1);
        if (desktop == IntPtr.Zero) return Marshal.GetLastWin32Error();
        CloseDesktop(desktop);
        return 0;
    }

    public static IntPtr[] OwnedDialogs(int processId, IntPtr owner) {
        uint ownerPid;
        GetWindowThreadProcessId(owner, out ownerPid);
        var matches = new List<IntPtr>();
        if (owner == IntPtr.Zero || ownerPid != (uint)processId) return matches.ToArray();
        EnumWindows(delegate(IntPtr hwnd, IntPtr ignored) {
            uint candidatePid;
            GetWindowThreadProcessId(hwnd, out candidatePid);
            if (candidatePid != (uint)processId || !OwnedBy(hwnd, owner, processId) || !IsWindowVisible(hwnd)) return true;
            var name = new StringBuilder(64);
            if (GetClassName(hwnd, name, name.Capacity) != 0 && name.ToString() == "#32770") matches.Add(hwnd);
            return true;
        }, IntPtr.Zero);
        return matches.ToArray();
    }

    private static bool OwnedBy(IntPtr hwnd, IntPtr owner, int processId) {
        for (int depth = 0; depth < 8; depth++) {
            hwnd = GetWindow(hwnd, 4);
            if (hwnd == IntPtr.Zero) return false;
            uint ownerPid;
            GetWindowThreadProcessId(hwnd, out ownerPid);
            if (ownerPid != (uint)processId) return false;
            if (hwnd == owner) return true;
        }
        return false;
    }

    public static string[] ObservedFixtureClasses(int processId, IntPtr owner) {
        uint ownerPid;
        GetWindowThreadProcessId(owner, out ownerPid);
        var matches = new List<string>();
        if (owner == IntPtr.Zero || ownerPid != (uint)processId) return matches.ToArray();
        EnumWindows(delegate(IntPtr hwnd, IntPtr ignored) {
            uint candidatePid;
            GetWindowThreadProcessId(hwnd, out candidatePid);
            if (candidatePid != (uint)processId || !IsWindowVisible(hwnd)) return true;
            var name = new StringBuilder(64);
            if (matches.Count < 16 && GetClassName(hwnd, name, name.Capacity) != 0) {
                string relation = hwnd == owner ? "owner" : (OwnedBy(hwnd, owner, processId) ? "owned" : "unowned");
                matches.Add(relation + ":" + name.ToString());
            }
            return true;
        }, IntPtr.Zero);
        return matches.ToArray();
    }

    public static int VerifiedControlId(IntPtr dialog, IntPtr control) {
        uint dialogPid;
        uint controlPid;
        GetWindowThreadProcessId(dialog, out dialogPid);
        GetWindowThreadProcessId(control, out controlPid);
        if (dialogPid == 0 || dialogPid != controlPid || !IsChild(dialog, control)) return 0;
        return GetDlgCtrlID(control);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct FileInformation {
        public uint Attributes;
        public System.Runtime.InteropServices.ComTypes.FILETIME Creation, Access, Write;
        public uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
    }
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetFileInformationByHandle(SafeFileHandle file, out FileInformation information);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFile(string path, uint access, uint share, IntPtr security,
        uint disposition, uint flags, IntPtr template);

    public static FileStream OpenZone(string path) {
        SafeFileHandle zone = CreateFile(path + ":Zone.Identifier", 0x80000000, 1, IntPtr.Zero, 3, 0x200000, IntPtr.Zero);
        if (zone.IsInvalid) {
            int error = Marshal.GetLastWin32Error();
            zone.Dispose();
            throw new Win32Exception(error);
        }
        return new FileStream(zone, FileAccess.Read);
    }

    public static string FileIdentity(SafeFileHandle handle) {
        FileInformation info;
        if (!GetFileInformationByHandle(handle, out info)) throw new Win32Exception(Marshal.GetLastWin32Error());
        if (info.Links != 1 || (info.Attributes & 0x410) != 0) throw new InvalidOperationException("Fixture is not a single-link ordinary file.");
        return String.Format("{0:x8}:{1:x8}{2:x8}", info.Volume, info.IndexHigh, info.IndexLow);
    }
}
