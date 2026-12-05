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
    [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumCallback callback, IntPtr context);
    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr hwnd, uint command);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
    [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern int GetDlgCtrlID(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hwnd, StringBuilder name, int maximum);
    [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", CharSet = CharSet.Unicode)]
    private static extern IntPtr ReadText(IntPtr hwnd, uint message, UIntPtr size, StringBuilder value,
        uint flags, uint timeout, out UIntPtr result);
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

    public sealed class ButtonObservation {
        public string[] Classes;
        public int MatchingHWNDs;
        public bool NativeCaptionMatches;
        public bool AccessibleNameMatches;
        public int Role;
        public int State;
        public string DefaultAction;
        public bool Verified;
    }

    [DllImport("oleacc.dll")]
    private static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint identifier, ref Guid iid,
        [MarshalAs(UnmanagedType.Interface)] out object accessible);

    public sealed class ObservedButton {
        public int Id;
        public string Caption;
        public bool Enabled;
        public string AccessibleName;
        public int? Role;
        public int? State;
        public string DefaultAction;
        public string AccessibilityError;
    }

    // Read-only inventory of the exact fixture dialog. Never resolve a global
    // button, a proxy in another process, or an unrelated desktop window.
    public static ObservedButton[] InspectButtons(IntPtr dialog, int processId, IntPtr owner, Type accessibility) {
        var observed = new List<ObservedButton>();
        var windows = OwnedDialogs(processId, owner);
        var iid = new Guid("618736e0-3c3d-11cf-810c-00aa00389b71");
        if (windows.Length != 1 || windows[0] != dialog || accessibility.GUID != iid) return observed.ToArray();
        int visited = 0;
        EnumChildWindows(dialog, delegate(IntPtr child, IntPtr ignored) {
            uint childPid;
            GetWindowThreadProcessId(child, out childPid);
            if (childPid != (uint)processId || !IsWindowVisible(child) || !IsChild(dialog, child)) return true;
            if (++visited > 64) { observed.Clear(); return false; }
            var name = new StringBuilder(64);
            if (GetClassName(child, name, name.Capacity) == 0 || name.ToString() != "Button") return true;
            var button = new ObservedButton { Id = VerifiedControlId(dialog, child), Enabled = IsWindowEnabled(child) };
            observed.Add(button);
            var caption = new StringBuilder(64);
            UIntPtr read;
            if (ReadText(child, 0x000D, (UIntPtr)64, caption, 0x0002, 100, out read) != IntPtr.Zero)
                button.Caption = caption.ToString();
            object accessible;
            int hr = AccessibleObjectFromWindow(child, unchecked((uint)-4), ref iid, out accessible);
            if (hr != 0 || accessible == null) {
                button.AccessibilityError = String.Format("0x{0:x8}", hr);
                return true;
            }
            try {
                var self = new object[] { 0 };
                button.AccessibleName = (string)accessibility.GetProperty("accName").GetValue(accessible, self);
                button.Role = accessibility.GetProperty("accRole").GetValue(accessible, self) as int?;
                button.State = accessibility.GetProperty("accState").GetValue(accessible, self) as int?;
                button.DefaultAction = (string)accessibility.GetProperty("accDefaultAction").GetValue(accessible, self);
            } catch (Exception error) {
                var operation = error.InnerException ?? error;
                button.AccessibilityError = String.Format("0x{0:x8}", operation.HResult);
            } finally { Marshal.ReleaseComObject(accessible); }
            return true;
        }, IntPtr.Zero);
        return observed.ToArray();
    }

    // The calling driver has already established the fixture's exact filename
    // in the actual dialog. Verify the dialog HWND, its owner chain, and the
    // button's native descendant, class, caption and MSAA role again here.
    public static ButtonObservation ScopedButton(IntPtr dialog, int processId, IntPtr owner,
        string expectedCaption, int expectedId, Type accessibility, bool invoke) {
        var result = new ButtonObservation { Classes = new string[0] };
        var windows = OwnedDialogs(processId, owner);
        if (windows.Length != 1 || windows[0] != dialog) return result;

        var classes = new List<string>();
        var buttons = new List<IntPtr>();
        bool complete = true;
        EnumChildWindows(dialog, delegate(IntPtr child, IntPtr ignored) {
            uint childPid;
            GetWindowThreadProcessId(child, out childPid);
            if (childPid != (uint)processId || !IsWindowVisible(child)) return true;
            if (classes.Count >= 64) { complete = false; return false; }
            var name = new StringBuilder(64);
            if (GetClassName(child, name, name.Capacity) == 0) { complete = false; return false; }
            classes.Add(name.ToString());
            if (name.ToString() == "Button" && VerifiedControlId(dialog, child) == expectedId && IsWindowEnabled(child))
                buttons.Add(child);
            return true;
        }, IntPtr.Zero);
        result.Classes = classes.ToArray();
        result.MatchingHWNDs = buttons.Count;
        if (!complete || buttons.Count != 1) return result;

        var caption = new StringBuilder(64);
        UIntPtr read;
        if (ReadText(buttons[0], 0x000D, (UIntPtr)64, caption, 0x0002, 100, out read) == IntPtr.Zero)
            return result;
        result.NativeCaptionMatches = caption.ToString().Replace("&", "") == expectedCaption;
        if (!result.NativeCaptionMatches) return result;

        var iid = new Guid("618736e0-3c3d-11cf-810c-00aa00389b71");
        if (accessibility.GUID != iid) return result;
        object accessible;
        int hr = AccessibleObjectFromWindow(buttons[0], unchecked((uint)-4), ref iid, out accessible);
        if (hr != 0 || accessible == null) return result;
        try {
            var self = new object[] { 0 };
            result.AccessibleNameMatches = (string)accessibility.GetProperty("accName").GetValue(accessible, self) == expectedCaption;
            var role = accessibility.GetProperty("accRole").GetValue(accessible, self);
            var state = accessibility.GetProperty("accState").GetValue(accessible, self);
            if (!(role is int) || !(state is int)) return result;
            result.Role = (int)role;
            result.State = (int)state;
            result.DefaultAction = (string)accessibility.GetProperty("accDefaultAction").GetValue(accessible, self);
            result.Verified = result.AccessibleNameMatches && result.Role == 0x2b &&
                (result.State & 0x18001) == 0 && result.DefaultAction == "Press";
            if (result.Verified && invoke) accessibility.GetMethod("accDoDefaultAction").Invoke(accessible, self);
            return result;
        } finally { Marshal.ReleaseComObject(accessible); }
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
