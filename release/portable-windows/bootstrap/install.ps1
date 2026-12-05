param(
    [switch]$Uninstall,
    [switch]$Help,
    [string]$Archive,
    [string]$InstallDir
)

function Initialize-GridGrindWindows {
    if ('GridGrind.Bootstrap.Windows' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;

namespace GridGrind.Bootstrap {
    public static class Windows {
        [DllImport("kernel32.dll")]
        private static extern IntPtr GetCurrentProcess();

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool IsWow64Process2(IntPtr process, out ushort guest, out ushort host);

        [StructLayout(LayoutKind.Sequential)]
        private struct SecurityAttributes {
            public int Length;
            public IntPtr Descriptor;
            public int InheritHandle;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CreateDirectory(string path, ref SecurityAttributes security);

        [ComImport, Guid("73db1241-1e85-4581-8e4f-a81e1d0f8c57"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface Attachment {
            void SetClientTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
            void SetClientGuid(ref Guid client);
            void SetLocalPath([MarshalAs(UnmanagedType.LPWStr)] string path);
            void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
            void SetSource([MarshalAs(UnmanagedType.LPWStr)] string url);
            void SetReferrer([MarshalAs(UnmanagedType.LPWStr)] string url);
            [PreserveSig] int CheckPolicy();
            void Prompt(IntPtr parent, int prompt, out int action);
            void Save();
        }

        public static ushort[] MachineIds() {
            ushort guest;
            ushort host;
            if (!IsWow64Process2(GetCurrentProcess(), out guest, out host))
                throw new Win32Exception(Marshal.GetLastWin32Error());
            return new ushort[] { guest, host };
        }

        public static void CreatePrivateDirectory(string path, byte[] descriptor) {
            var handle = GCHandle.Alloc(descriptor, GCHandleType.Pinned);
            try {
                var security = new SecurityAttributes {
                    Length = Marshal.SizeOf(typeof(SecurityAttributes)),
                    Descriptor = handle.AddrOfPinnedObject()
                };
                if (!CreateDirectory(path, ref security))
                    throw new Win32Exception(Marshal.GetLastWin32Error());
            } finally {
                handle.Free();
            }
        }

        public static int SaveAttachment(string path, string source, bool executable, bool prompt) {
            var service = Type.GetTypeFromCLSID(new Guid("4125dd96-e03a-4103-8f70-e0597d803b9c"), true);
            var attachment = (Attachment)Activator.CreateInstance(service);
            try {
                attachment.SetLocalPath(path);
                attachment.SetSource(source);
                attachment.Save();
                if (executable) {
                    int policy = attachment.CheckPolicy();
                    if (!prompt)
                        return policy;
                    if (policy == 1) {
                        if (!Environment.UserInteractive)
                            throw new InvalidOperationException("Windows attachment policy requires an interactive decision.");
                        int action;
                        attachment.Prompt(IntPtr.Zero, 2, out action); // ATTACHMENT_PROMPT_EXEC.
                        if (action != 2)
                            throw new InvalidOperationException("The GridGrind attachment was not accepted for execution.");
                    } else if (policy != 0) {
                        throw new InvalidOperationException("Windows attachment policy refused the GridGrind installer.");
                    }
                }
                return 0;
            } finally {
                Marshal.ReleaseComObject(attachment);
            }
        }
    }
}
'@
}

function Get-GridGrindTarget([int]$Machine) {
    switch ($Machine) {
        0x8664 { return 'windows-x64' }
        0xaa64 { return 'windows-arm64' }
        default { throw 'GridGrind requires Windows on x64 or ARM64.' }
    }
}

function New-GridGrindScratch {
    $base = [Environment]::GetFolderPath([Environment+SpecialFolder]::LocalApplicationData)
    if ($base -notmatch '^[A-Za-z]:\\') {
        throw 'GridGrind requires LocalAppData on a local fixed NTFS drive.'
    }
    $drive = [IO.DriveInfo]::new([IO.Path]::GetPathRoot($base))
    if ($drive.DriveType -ne [IO.DriveType]::Fixed -or $drive.DriveFormat -ne 'NTFS') {
        throw 'GridGrind requires LocalAppData on a local fixed NTFS drive.'
    }
    for ($parent = [IO.DirectoryInfo]::new($base); $null -ne $parent; $parent = $parent.Parent) {
        if (!$parent.Exists -or ($parent.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw 'GridGrind requires an ordinary local LocalAppData directory and ancestors.'
        }
    }
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    try { $sid = $identity.User.Value } finally { $identity.Dispose() }
    $security = [Security.AccessControl.DirectorySecurity]::new()
    $security.SetSecurityDescriptorSddlForm("O:${sid}D:P(A;OICI;FA;;;${sid})(A;OICI;FA;;;SY)")
    $scratch = [IO.Path]::Combine($base, 'GridGrind-download-' + [Guid]::NewGuid().ToString('N'))
    [GridGrind.Bootstrap.Windows]::CreatePrivateDirectory($scratch, $security.GetSecurityDescriptorBinaryForm())
    return $scratch
}

function Assert-GridGrindHttps([uri]$Uri) {
    if (!$Uri.IsAbsoluteUri -or $Uri.Scheme -ne 'https' -or $Uri.UserInfo -ne '') {
        throw 'The GridGrind download requires HTTPS without URL credentials.'
    }
}

function Assert-GridGrindDownload([string]$Path, [long]$Length, [string]$Digest) {
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        if ($stream.Length -ne $Length) { throw 'GridGrind download length differs.' }
        $sha = [Security.Cryptography.SHA256]::Create()
        try { $actual = [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '') }
        finally { $sha.Dispose() }
        if ($actual -ne $Digest) { throw 'GridGrind download SHA-256 differs.' }
    } finally { $stream.Dispose() }
}

function Save-GridGrindBody([IO.Stream]$Source, [string]$Path, [long]$Length, [Diagnostics.Stopwatch]$Clock) {
    $destination = [IO.File]::Open($Path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try {
        $buffer = [byte[]]::new(65536)
        $remaining = $Length
        while ($true) {
            if ($Clock.Elapsed.TotalSeconds -ge 300) { throw 'The GridGrind download timed out.' }
            $count = $Source.Read($buffer, 0, [int][Math]::Min($buffer.Length, $remaining + 1))
            if ($count -eq 0) { break }
            if ($count -gt $remaining) { throw 'GridGrind download exceeds the expected length.' }
            $destination.Write($buffer, 0, $count)
            $remaining -= $count
        }
        if ($remaining -ne 0) { throw 'GridGrind download length differs.' }
    } finally { $destination.Dispose() }
}

function Get-GridGrindDownload([uri]$Uri, [string]$Path, [long]$Length, [string]$Digest) {
    $clock = [Diagnostics.Stopwatch]::StartNew()
    for ($redirect = 0; $redirect -le 5; $redirect++) {
        Assert-GridGrindHttps $Uri
        $request = [Net.HttpWebRequest][Net.WebRequest]::Create($Uri)
        $request.AllowAutoRedirect = $false
        $request.Timeout = 15000
        $request.ReadWriteTimeout = 15000
        try { $response = $request.GetResponse() }
        catch [Net.WebException] {
            if ($null -ne $_.Exception.Response) { $_.Exception.Response.Dispose() }
            throw
        }
        try {
            $status = [int]$response.StatusCode
            if ($status -in 301, 302, 303, 307, 308) {
                $location = $response.Headers['Location']
                if (!$location) { throw 'GridGrind download redirect has no destination.' }
                $Uri = [uri]::new($Uri, $location)
                continue
            }
            if ($status -ne 200) { throw "GridGrind download returned HTTP $status." }
            if ($response.ContentLength -ge 0 -and $response.ContentLength -ne $Length) {
                throw 'GridGrind download Content-Length differs.'
            }
            $source = $response.GetResponseStream()
            try { Save-GridGrindBody $source $Path $Length $clock }
            finally { $source.Dispose() }
            Assert-GridGrindDownload $Path $Length $Digest
            return
        } finally { $response.Dispose() }
    }
    throw 'The GridGrind download exceeded its redirect limit.'
}

function Get-GridGrindAssetPlan($Pins, [bool]$Remove, [string]$LocalArchive) {
    $Pins.Helper
    if (!$Remove -and !$LocalArchive) { $Pins.Archive }
}

function Complete-GridGrindAttachment($Asset, [string]$Path, [bool]$Executable) {
    [void][GridGrind.Bootstrap.Windows]::SaveAttachment($Path, $Asset.Url, $Executable, $true)
    # Attachment Services may scan, change or remove the file before it returns.
    Assert-GridGrindDownload $Path $Asset.Bytes $Asset.Sha256
}

function Invoke-GridGrindAssets($Pins, [string]$Scratch, [bool]$Remove, [string]$LocalArchive,
        [string]$Bin, [ref]$InstallerExit) {
    foreach ($asset in @(Get-GridGrindAssetPlan $Pins $Remove $LocalArchive)) {
        $downloaded = Join-Path $Scratch $asset.Name
        Get-GridGrindDownload $asset.Url $downloaded $asset.Bytes $asset.Sha256
        Complete-GridGrindAttachment $asset $downloaded ($asset.Name -eq $Pins.Helper.Name)
    }
    $helper = Join-Path $Scratch $Pins.Helper.Name
    if ($Remove) {
        $installerArguments = @('uninstall')
    } else {
        if (!$LocalArchive) { $LocalArchive = Join-Path $Scratch $Pins.Archive.Name }
        $installerArguments = @('install', '-archive', $LocalArchive)
    }
    if ($Bin) { $installerArguments += @('-install-dir', $Bin) }
    & $helper @installerArguments
    $InstallerExit.Value = $LASTEXITCODE
}

# Dot-sourcing loads the same transport functions for qualification without fetching or executing.
if ($MyInvocation.InvocationName -eq '.') { return }

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2
if ($Help) {
    'GridGrind installer [-Archive FILE | -Uninstall] [-InstallDir ABSOLUTE_DIR]'
    return
}
if ($Uninstall -and $Archive) { throw 'Uninstall does not use a package archive.' }
foreach ($path in @($Archive, $InstallDir)) {
    if ($path -and ($path -notmatch '^[A-Za-z]:\\' -or $path.Contains('"'))) {
        throw 'Pass an absolute drive-letter archive or installation path.'
    }
}
if ($PSVersionTable.PSVersion.Major -ne 5 -or $PSVersionTable.PSVersion.Minor -lt 1 -or
    [Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'Use stock Windows PowerShell 5.1 to install GridGrind.'
}

# RELEASE_PINS
Initialize-GridGrindWindows
$machines = [GridGrind.Bootstrap.Windows]::MachineIds()
$target = Get-GridGrindTarget ($machines[1])
$pins = $releasePins[$target]
$bin = ''
if ($InstallDir) {
    $bin = [IO.Path]::GetFullPath($InstallDir).TrimEnd('\')
    if ($bin -match '^[A-Za-z]:$') { throw 'Choose an installation directory below the drive root.' }
}
$scratch = New-GridGrindScratch
try {
    $installerExit = 0
    Invoke-GridGrindAssets $pins $scratch $Uninstall.IsPresent $Archive $bin ([ref]$installerExit)
} finally {
    Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction Continue
}
# INSTALLER_EXIT
