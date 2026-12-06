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

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct ShellExecution {
            public int Size;
            public uint Mask;
            public IntPtr Owner;
            public string Verb;
            public string File;
            public string Parameters;
            public string Directory;
            public int Show;
            public IntPtr Instance;
            public IntPtr ItemList;
            public string Class;
            public IntPtr ClassKey;
            public uint HotKey;
            public IntPtr IconOrMonitor;
            public IntPtr Process;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool ShellExecuteEx(ref ShellExecution execution);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern uint WaitForSingleObject(IntPtr handle, uint timeout);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetExitCodeProcess(IntPtr process, out int exitCode);

        [DllImport("kernel32.dll")]
        private static extern bool CloseHandle(IntPtr handle);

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

        public static int SaveAttachment(string path, string source, bool executable) {
            var service = Type.GetTypeFromCLSID(new Guid("4125dd96-e03a-4103-8f70-e0597d803b9c"), true);
            var attachment = (Attachment)Activator.CreateInstance(service);
            try {
                attachment.SetLocalPath(path);
                attachment.SetSource(source);
                attachment.Save();
                return executable ? attachment.CheckPolicy() : 0;
            } finally {
                Marshal.ReleaseComObject(attachment);
            }
        }

        public static int RunAttachment(string file, string parameters, string directory) {
            const uint retainProcess = 0x40;
            const uint synchronous = 0x100;
            const uint inheritConsole = 0x8000;
            var execution = new ShellExecution {
                Size = Marshal.SizeOf(typeof(ShellExecution)),
                Mask = retainProcess | synchronous | inheritConsole,
                Verb = "open",
                File = file,
                Parameters = parameters,
                Directory = directory,
                Show = 1
            };
            if (!ShellExecuteEx(ref execution))
                throw new Win32Exception(Marshal.GetLastWin32Error());
            if (execution.Process == IntPtr.Zero)
                throw new InvalidOperationException("Windows returned no GridGrind installer process.");
            try {
                int exitCode;
                if (WaitForSingleObject(execution.Process, UInt32.MaxValue) != 0 ||
                    !GetExitCodeProcess(execution.Process, out exitCode))
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                return exitCode;
            } finally {
                CloseHandle(execution.Process);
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
    [CmdletBinding(SupportsShouldProcess)]
    [OutputType([string])]
    param()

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
    if ($PSCmdlet.ShouldProcess($scratch, 'Create private download directory')) {
        [GridGrind.Bootstrap.Windows]::CreatePrivateDirectory($scratch, $security.GetSecurityDescriptorBinaryForm())
        return $scratch
    }
}

function Assert-GridGrindDownloadUri([uri]$Uri) {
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
        Assert-GridGrindDownloadUri -Uri $Uri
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
            try { Save-GridGrindBody -Source $source -Path $Path -Length $Length -Clock $clock }
            finally { $source.Dispose() }
            Assert-GridGrindDownload -Path $Path -Length $Length -Digest $Digest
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
    $policy = [GridGrind.Bootstrap.Windows]::SaveAttachment($Path, $Asset.Url, $Executable)
    if ($Executable -and $policy -notin 0, 1) { throw 'Windows attachment policy refused the GridGrind installer.' }
    if ($policy -eq 1 -and ![Environment]::UserInteractive) {
        throw 'Windows attachment policy requires an interactive decision.'
    }
    # Attachment Services may scan, change or remove the file before it returns.
    Assert-GridGrindDownload -Path $Path -Length $Asset.Bytes -Digest $Asset.Sha256
}

function Join-GridGrindArgumentList([string[]]$Arguments) {
    $quoted = foreach ($argument in $Arguments) {
        if ($argument.Contains('"') -or $argument.Contains([char]0)) { throw 'Invalid installer argument.' }
        '"' + ($argument -replace '(\\+)$', '$1$1') + '"'
    }
    return ($quoted -join ' ')
}

function Invoke-GridGrindHelper([string]$Path, [string[]]$Arguments) {
    # Keep the ordinary Shell zone checks on the same saved executable.
    return [GridGrind.Bootstrap.Windows]::RunAttachment($Path, (Join-GridGrindArgumentList -Arguments $Arguments),
        $ExecutionContext.SessionState.Path.CurrentFileSystemLocation.Path)
}

function Invoke-GridGrindAssetPlan($Pins, [string]$Scratch, [bool]$Remove, [string]$LocalArchive,
        [string]$DataDirectory, [string]$BinDirectory, [ref]$InstallerExit) {
    foreach ($asset in @(Get-GridGrindAssetPlan -Pins $Pins -Remove $Remove -LocalArchive $LocalArchive)) {
        $downloaded = Join-Path $Scratch $asset.Name
        Get-GridGrindDownload -Uri $asset.Url -Path $downloaded -Length $asset.Bytes -Digest $asset.Sha256
        Complete-GridGrindAttachment -Asset $asset -Path $downloaded -Executable ($asset.Name -eq $Pins.Helper.Name)
    }
    $helper = Join-Path $Scratch $Pins.Helper.Name
    if ($Remove) {
        $installerArguments = @('uninstall')
    } else {
        if (!$LocalArchive) { $LocalArchive = Join-Path $Scratch $Pins.Archive.Name }
        $installerArguments = @('install', '--archive', $LocalArchive)
    }
    if ($DataDirectory) { $installerArguments += @('--data-dir', $DataDirectory) }
    if ($BinDirectory) { $installerArguments += @('--bin-dir', $BinDirectory) }
    $InstallerExit.Value = Invoke-GridGrindHelper -Path $helper -Arguments $installerArguments
}

function Get-GridGrindInvocation([string[]]$ArgumentList) {
    $result = @{ Mode = 'install'; Archive = ''; DataDirectory = ''; BinDirectory = '' }
    if ($ArgumentList.Length -eq 0) { return $result }
    $mode = $ArgumentList[0]
    if ($mode -ceq '--help' -and $ArgumentList.Length -eq 1) {
        $result.Mode = 'help'
        return $result
    }
    if ($mode -cnotin 'install', 'uninstall') { throw 'Specify install or uninstall.' }
    $result.Mode = $mode
    for ($index = 1; $index -lt $ArgumentList.Length; $index += 2) {
        $option = $ArgumentList[$index]
        $field = switch -CaseSensitive ($option) {
            '--data-dir' { 'DataDirectory' }
            '--bin-dir' { 'BinDirectory' }
            '--archive' { 'Archive' }
            default { throw "Unknown bootstrap option: $option" }
        }
        if ($mode -ceq 'uninstall' -and $field -eq 'Archive') { throw "Use $option with install." }
        if ($result[$field]) { throw "Specify $option once." }
        if ($index + 1 -ge $ArgumentList.Length) { throw "Pass a value for $option." }
        $value = $ArgumentList[$index + 1]
        if (!$value -or $value.StartsWith('--', [StringComparison]::Ordinal)) { throw "Pass a value for $option." }
        $result[$field] = $value
    }
    return $result
}

# Dot-sourcing loads the same transport functions for qualification without fetching or executing.
if ($MyInvocation.InvocationName -eq '.') { return }

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2
$invocation = Get-GridGrindInvocation -ArgumentList $args
if ($invocation.Mode -eq 'help') {
    'GridGrind bootstrap [install [--archive FILE] [--data-dir DIR] [--bin-dir DIR] | uninstall [--data-dir DIR] [--bin-dir DIR]]'
    return
}
if ($PSVersionTable.PSVersion.Major -ne 5 -or $PSVersionTable.PSVersion.Minor -lt 1 -or
    [Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'Use stock Windows PowerShell 5.1 to install GridGrind.'
}

# RELEASE_PINS
Initialize-GridGrindWindows
$machines = [GridGrind.Bootstrap.Windows]::MachineIds()
$target = Get-GridGrindTarget ($machines[1])
if (!$releasePins.ContainsKey($target)) { throw "This GridGrind release has no Windows package for $target." }
$pins = $releasePins[$target]
$scratch = New-GridGrindScratch
if (!$scratch) { return }
try {
    $installerExit = 0
    Invoke-GridGrindAssetPlan -Pins $pins -Scratch $scratch -Remove ($invocation.Mode -eq 'uninstall') `
        -LocalArchive $invocation.Archive -DataDirectory $invocation.DataDirectory `
        -BinDirectory $invocation.BinDirectory -InstallerExit ([ref]$installerExit)
} finally {
    Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction Continue
}
# INSTALLER_EXIT
