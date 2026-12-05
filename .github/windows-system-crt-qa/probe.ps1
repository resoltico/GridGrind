$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$native = [Runtime.InteropServices.RuntimeInformation]::OSArchitecture.ToString()
$shell = [Runtime.InteropServices.RuntimeInformation]::ProcessArchitecture.ToString()
if ($native -ne $env:EXPECTED_ARCH -or $shell -ne $native -or (go env GOARCH) -ne $env:EXPECTED_GO_ARCH) {
    throw 'Probe requires a native host and native tools.'
}
$os = Get-CimInstance Win32_OperatingSystem
$buildRoot = Join-Path $env:RUNNER_TEMP 'gridgrind-openjdk'
$minimum = [version](Get-Content -Raw (Join-Path $buildRoot 'msvc-minimum')).Trim()
$names = if ($native -eq 'X64') {
    @('msvcp140.dll', 'vcruntime140.dll', 'vcruntime140_1.dll')
} else {
    @('msvcp140.dll', 'vcruntime140.dll')
}
$machine = if ($native -eq 'X64') { @(0x8664) } else { @(0xaa64, 0xa64e) }
$system = [Environment]::SystemDirectory

function Measure-InstalledCrt([string]$Directory, [int[]]$Machines, [version]$Minimum) {
    foreach ($name in $names) {
        $path = Join-Path $Directory $name
        if (!(Test-Path -LiteralPath $path -PathType Leaf)) { throw "Missing native system prerequisite: $name" }
        $item = Get-Item -LiteralPath $path
        if (($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $item.Length -lt 64 -or
                $item.Length -gt 64MB) { throw "Nonordinary native system prerequisite: $name" }
        $bytes = [IO.File]::ReadAllBytes($path)
        $offset = [BitConverter]::ToInt32($bytes, 60)
        if ([BitConverter]::ToUInt16($bytes, 0) -ne 0x5a4d -or $offset -lt 64 -or $offset -gt $bytes.Length - 6 -or
                [BitConverter]::ToUInt32($bytes, $offset) -ne 0x4550 -or
                [BitConverter]::ToUInt16($bytes, $offset + 4) -notin $Machines) {
            throw "Wrong architecture in native system prerequisite: $name"
        }
        $file = $item.VersionInfo
        $version = [version]::new($file.FileMajorPart, $file.FileMinorPart, $file.FileBuildPart, $file.FilePrivatePart)
        if ($version.Major -ne 14 -or $version -lt $Minimum) { throw "Old native system prerequisite: $name ($version)" }
        $signature = Get-AuthenticodeSignature -LiteralPath $path
        if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Subject -notmatch '(^|,\s*)O=Microsoft Corporation(,|$)') {
            throw "The native witness did not establish a Microsoft signature for $name"
        }
        [pscustomobject]@{name=$name; path=$item.FullName; version=$version.ToString(); signature=[string]$signature.Status}
    }
}

function Assert-Refused([scriptblock]$Run, [string]$Expected) {
    try { $null = & $Run }
    catch {
        if ($_.Exception.Message.Contains($Expected)) { return }
        throw
    }
    throw "The probe did not refuse: $Expected"
}

$root = Join-Path "$env:SystemDrive\" "gridgrind-system-crt-$env:GITHUB_RUN_ID-$env:GITHUB_RUN_ATTEMPT"
New-Item -ItemType Directory -Path $root | Out-Null
try {
    $env:TEMP = $root
    $env:TMP = $root
    $missing = (New-Item -ItemType Directory -Path (Join-Path $root 'missing')).FullName
    Assert-Refused { Measure-InstalledCrt $missing $machine $minimum } 'Missing native system prerequisite'
    if (@(Get-ChildItem -LiteralPath $root).Count -ne 1) { throw 'The missing-prerequisite guard changed lab state.' }

    try { $installed = @(Measure-InstalledCrt $system $machine $minimum) }
    catch {
        if ($_.Exception.Message -notmatch '^(Missing|Old|Wrong architecture|The native witness)') { throw }
        [ordered]@{os=$os.Caption; build=$os.BuildNumber; native=$native
                   result='HOST_PREREQUISITE_NOT_ESTABLISHED'; reason=$_.Exception.Message} | ConvertTo-Json
        throw
    }
    $wrongMachine = if ($native -eq 'X64') { @(0xaa64, 0xa64e) } else { @(0x8664) }
    Assert-Refused { Measure-InstalledCrt $system $wrongMachine $minimum } 'Wrong architecture'
    Assert-Refused { Measure-InstalledCrt $system $machine ([version]'15.0') } 'Old native system prerequisite'

    $stage = Join-Path $PSScriptRoot 'stage.py'
    & python -B $stage stage $root (Join-Path $env:RUNNER_TEMP 'openjdk-workbook-jar') $env:EXPECTED_GO_ARCH $buildRoot
    if ($LASTEXITCODE -ne 0) { throw 'Could not stage the unbundled offline lab package.' }
    $inputs = Get-Content -Raw (Join-Path $root 'paths.json') | ConvertFrom-Json
    $classes = (New-Item -ItemType Directory -Path (Join-Path $root 'classes')).FullName
    & javac --release 17 -d $classes (Join-Path $PSScriptRoot 'RuntimeProbe.java')
    if ($LASTEXITCODE -ne 0) { throw 'Could not compile the Java child witness.' }
    $decoys = (New-Item -ItemType Directory -Path (Join-Path $root 'cwd-with-decoys')).FullName
    foreach ($name in $names) {
        [IO.File]::WriteAllText((Join-Path $decoys $name), 'Inert loader QA decoy')
    }
    $start = [Diagnostics.ProcessStartInfo]::new($inputs.java)
    $start.UseShellExecute = $false
    $start.WorkingDirectory = $decoys
    $start.Environment['Path'] = "$decoys;$system"
    $start.RedirectStandardInput = $true
    $start.RedirectStandardOutput = $true
    $start.RedirectStandardError = $true
    foreach ($arg in @('-Djava.awt.headless=true', '-cp', $classes, 'RuntimeProbe')) {
        $start.ArgumentList.Add($arg)
    }
    $child = [Diagnostics.Process]::Start($start)
    try {
        $diagnostics = $child.StandardError.ReadToEndAsync()
        $ready = $child.StandardOutput.ReadLineAsync()
        if (!$ready.Wait(25000) -or $ready.Result -ne 'READY') {
            if ($child.HasExited) { throw "Private unbundled Java failed: $($child.ExitCode) $($diagnostics.GetAwaiter().GetResult())" }
            throw 'Private unbundled Java did not establish a live AWT process.'
        }
        $loaded = @($child.Modules)
        $awt = @($loaded | Where-Object ModuleName -IEQ 'awt.dll')
        if ($awt.Count -ne 1 -or $awt[0].FileName -ine (Join-Path (Split-Path -Parent $inputs.java) 'awt.dll')) {
            throw 'The child did not load AWT from the exact private runtime.'
        }
        foreach ($row in $installed) {
            $module = @($loaded | Where-Object ModuleName -IEQ $row.name)
            if ($module.Count -ne 1 -or $module[0].FileName -ine $row.path) {
                $observed = $module | ForEach-Object FileName
                throw "Unexpected system module load for $($row.name): $($observed -join ',')"
            }
        }
        $ucrt = @($loaded | Where-Object ModuleName -IEQ 'ucrtbase.dll')
        if ($ucrt.Count -ne 1 -or $ucrt[0].FileName -ine (Join-Path $system 'ucrtbase.dll')) {
            throw 'The process did not use the UCRT from the Windows system directory.'
        }
        $child.StandardInput.WriteLine('verified')
        if (!$child.WaitForExit(15000) -or $child.ExitCode -ne 0) { throw 'Verified Java did not exit cleanly.' }
    } finally {
        if (!$child.HasExited) { $child.Kill(); $child.WaitForExit() }
        $child.Dispose()
    }
    foreach ($name in $names) {
        if ([IO.File]::ReadAllText((Join-Path $decoys $name)) -cne 'Inert loader QA decoy') {
            throw 'A caller-owned search-path decoy changed.'
        }
    }
    & python -B $stage workbook $root
    if ($LASTEXITCODE -ne 0) { throw 'The stripped source-built runtime failed the sealed workbook and uninstall tests.' }
    [ordered]@{os=$os.Caption; build=$os.BuildNumber; native=$native; result='PRIVATE_JVM_USING_PREINSTALLED_SYSTEM_CRT';
        modules=$installed; ucrt=(Join-Path $system 'ucrtbase.dll'); cleanClient=$false; artifactsUploaded=$false} |
        ConvertTo-Json -Depth 4
} finally {
    Remove-Item -LiteralPath $root -Recurse -Force
}
