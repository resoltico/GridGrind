param([string]$ExpectedTarget, [string]$PolicyHelper, [string]$Evidence)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2
. (Join-Path $PSScriptRoot 'install.ps1')

function Assert-Refused([scriptblock]$Action, [string]$Message) {
    try { & $Action }
    catch {
        if ($_.Exception.Message -like "*$Message*") { return }
        throw
    }
    throw "Expected refusal containing $Message."
}

function HexDigest([byte[]]$Body) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { [BitConverter]::ToString($sha.ComputeHash($Body)).Replace('-', '').ToLowerInvariant() }
    finally { $sha.Dispose() }
}

if ((Get-GridGrindTarget 0x8664) -ne 'windows-x64' -or (Get-GridGrindTarget 0xaa64) -ne 'windows-arm64') {
    throw 'Windows native machine constants were routed to the wrong asset targets.'
}
Assert-Refused { Get-GridGrindTarget 0x014c } 'requires Windows on x64 or ARM64'
Assert-Refused { Assert-GridGrindDownloadUri -Uri 'http://example.test/downgrade' } 'requires HTTPS'
Assert-Refused { Assert-GridGrindDownloadUri -Uri 'https://user@example.test/credentials' } 'requires HTTPS'
Assert-GridGrindDownloadUri -Uri 'https://example.test/asset'
if ((Join-GridGrindArgumentList -Arguments @('install', 'C:\directory name\', '')) -cne '"install" "C:\directory name\\" ""') {
    throw 'Windows installer argument framing changed spaces, trailing backslashes or empty arguments.'
}
Assert-Refused { Join-GridGrindArgumentList -Arguments @('invalid"argument') } 'Invalid installer argument'
$selected = Get-GridGrindInvocation -ArgumentList @('install', '--bin-dir', 'C:\owned bin', '--data-dir', 'C:\GridGrind')
if ($selected.Mode -ne 'install' -or $selected.BinDirectory -ne 'C:\owned bin' -or $selected.DataDirectory -ne 'C:\GridGrind') {
    throw 'The Windows bootstrap did not preserve the new installer options.'
}
Assert-Refused { Get-GridGrindInvocation -ArgumentList @('--uninstall') } 'Specify install or uninstall'
Assert-Refused { Get-GridGrindInvocation -ArgumentList @('uninstall', '--archive', 'C:\package.zip') } 'Use --archive with install'
Assert-Refused { Get-GridGrindInvocation -ArgumentList @('install', '--archive', '--data-dir') } 'Pass a value for --archive'
Assert-Refused { Get-GridGrindInvocation -ArgumentList @('install', '--data-dir', 'C:\one', '--data-dir', 'C:\two') } 'Specify --data-dir once'

if ($ExpectedTarget) {
    if ($PSVersionTable.PSVersion.Major -ne 5 -or $PSVersionTable.PSVersion.Minor -lt 1) {
        throw 'The hosted witness must use Windows PowerShell 5.1.'
    }
    Initialize-GridGrindWindows
    $machines = [GridGrind.Bootstrap.Windows]::MachineIds()
    if ((Get-GridGrindTarget ($machines[1])) -ne $ExpectedTarget) { throw 'Unexpected native Windows architecture.' }
    $scratch = New-GridGrindScratch
    try {
        $acl = Get-Acl -LiteralPath $scratch
        if (!$acl.AreAccessRulesProtected) { throw 'The download scratch DACL inherits access.' }
        $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
        try { $sid = $identity.User.Value } finally { $identity.Dispose() }
        if ($acl.GetOwner([Security.Principal.SecurityIdentifier]).Value -ne $sid) {
            throw 'The download scratch owner differs from the current user.'
        }
        $rules = @($acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]))
        $principals = @($rules | ForEach-Object { $_.IdentityReference.Value })
        if ($rules.Count -ne 2 -or $sid -notin $principals -or 'S-1-5-18' -notin $principals -or
                @($rules | Where-Object { $_.IsInherited -or $_.AccessControlType -ne 'Allow' }).Count -ne 0) {
            throw 'The scratch DACL differs from the user and SYSTEM policy.'
        }
        "Windows PowerShell $($PSVersionTable.PSVersion); IsWow64Process2 process=0x{0:x4} native=0x{1:x4}; private NTFS scratch" -f $machines[0], $machines[1]
        $reference = 'https://raw.githubusercontent.com/resoltico/GridGrind/83a5d0c593fce8f922f452eb6e749a38de3e528e/release/container-runtime.properties'
        Get-GridGrindDownload -Uri $reference -Path (Join-Path $scratch 'runtime.properties') -Length 5565 -Digest '1c0b547b7c48713431ea02b6e62e755d8ffb54f7aa7beda6521b46be50725cec'
        if ($PolicyHelper) {
            $candidate = Join-Path $scratch 'installer.exe'
            [IO.File]::Copy($PolicyHelper, $candidate, $false)
            $digest = (Get-FileHash -LiteralPath $candidate -Algorithm SHA256).Hash
            $length = ([IO.FileInfo]::new($candidate)).Length
            $signature = (Get-AuthenticodeSignature -LiteralPath $candidate).Status.ToString()
            if ($signature -ne 'NotSigned') { throw 'The Windows attachment policy witness must be unsigned.' }
            if ((Invoke-GridGrindHelper -Path $candidate -Arguments @('--help')) -ne 0 -or
                    (Invoke-GridGrindHelper -Path $candidate -Arguments @('--unrecognized-test-flag')) -ne 2) {
                throw 'The native Windows Shell path did not preserve the helper exit status.'
            }
            $os = Get-CimInstance Win32_OperatingSystem
            $record = [ordered]@{
                os = $os.Caption
                build = $os.BuildNumber
                powerShell = $PSVersionTable.PSVersion.ToString()
                executionPolicies = @(Get-ExecutionPolicy -List | ForEach-Object { "$( $_.Scope )=$( $_.ExecutionPolicy )" })
                processMachine = '0x{0:x4}' -f $machines[0]
                nativeMachine = '0x{0:x4}' -f $machines[1]
                source = 'Locally built unsigned archive tool with synthetic HTTPS attachment origin'
                authenticode = $signature
                helperSha256 = $digest.ToLowerInvariant()
                attachmentPolicy = $null
                zoneIdentifier = $false
                helperExit = $null
                disposition = 'ATTACHMENT_REFUSED'
            }
            try {
                $origin = 'https://github.com/resoltico/GridGrind/releases/'
                $policy = [GridGrind.Bootstrap.Windows]::SaveAttachment($candidate, $origin, $true)
                Assert-GridGrindDownload -Path $candidate -Length $length -Digest $digest
                $record.attachmentPolicy = '0x{0:x8}' -f $policy
                $record.zoneIdentifier = $null -ne (Get-Item -LiteralPath $candidate -Stream Zone.Identifier -ErrorAction SilentlyContinue)
                if ($policy -eq 1) {
                    $record.disposition = 'PROMPT_REQUIRES_INTERACTIVE_DESKTOP'
                } elseif ($policy -eq 0) {
                    $record.disposition = 'LAUNCH_REFUSED'
                    $record.helperExit = Invoke-GridGrindHelper -Path $candidate -Arguments @('--help')
                    if ($record.helperExit -eq 0) { $record.disposition = 'HELP_EXECUTED' }
                }
            } catch {
                $record.errorType = $_.Exception.GetType().FullName
                $record.errorHResult = '0x{0:x8}' -f $_.Exception.HResult
            } finally {
                $report = ConvertTo-Json $record -Depth 3
                $report
                if ($Evidence) { [IO.File]::WriteAllText($Evidence, $report + "`n") }
            }
        }
    } finally { Remove-Item -LiteralPath $scratch -Recurse -Force }
}

$temp = Join-Path ([IO.Path]::GetTempPath()) ('gridgrind-bootstrap-test-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($temp)
try {
    $online = 'https://example.test/'
    $helperPrefix = '$text = $args -join "|"; [IO.File]::WriteAllText((Join-Path $PSScriptRoot marker), $text); $global:LASTEXITCODE = 37'
    $helperFull = [Text.Encoding]::ASCII.GetBytes($helperPrefix + "`n# Complete fixture`n")
    $archiveBytes = [Text.Encoding]::ASCII.GetBytes('sealed workbook fixture')
    $pins = @{
        Helper = @{Name = 'helper.ps1'; Url = $online + 'helper'; Bytes = $helperFull.Length; Sha256 = (HexDigest $helperFull)}
        Archive = @{Name = 'workbook.zip'; Url = $online + 'archive'; Bytes = $archiveBytes.Length; Sha256 = (HexDigest $archiveBytes)}
    }

    # Reuse the production bounded body writer and SHA check with controlled response streams.
    function Get-GridGrindDownload([uri]$Uri, [string]$Path, [long]$Length, [string]$Digest) {
        $script:requested += $Uri.AbsolutePath
        $source = [IO.MemoryStream]::new($script:bodies[$Uri.AbsolutePath])
        try { Save-GridGrindBody -Source $source -Path $Path -Length $Length -Clock ([Diagnostics.Stopwatch]::StartNew()) }
        finally { $source.Dispose() }
        Assert-GridGrindDownload -Path $Path -Length $Length -Digest $Digest
    }
    function Complete-GridGrindAttachment($Asset, [string]$Path, [bool]$Executable) {
        if ($Executable -and $script:changeAfterVerification) { [IO.File]::AppendAllText($Path, '# Changed') }
        Assert-GridGrindDownload -Path $Path -Length $Asset.Bytes -Digest $Asset.Sha256
    }
    function Invoke-GridGrindHelper([string]$Path, [string[]]$Arguments) {
        & $Path @Arguments
        return $LASTEXITCODE
    }
    function New-Trial {
        [CmdletBinding(SupportsShouldProcess)]
        [OutputType([string])]
        param([string]$Name)

        $path = Join-Path $temp $Name
        if (!$PSCmdlet.ShouldProcess($path, 'Create fixture directory')) { return }
        $script:requested = @()
        $script:changeAfterVerification = $false
        $script:bodies = @{'/helper' = $helperFull; '/archive' = $archiveBytes}
        [void][IO.Directory]::CreateDirectory($path)
        return $path
    }

    $trial = New-Trial 'short-executable-prefix'
    $script:bodies['/helper'] = [Text.Encoding]::ASCII.GetBytes($helperPrefix)
    $exitCode = 0
    Assert-Refused { Invoke-GridGrindAssetPlan -Pins $pins -Scratch $trial -Remove $false -LocalArchive '' -DataDirectory '' -BinDirectory '' -InstallerExit ([ref]$exitCode) } 'download length differs'
    if ((Test-Path -LiteralPath (Join-Path $trial marker)) -or ($script:requested -join ',') -ne '/helper') {
        throw 'A syntactically valid but truncated helper was executed or acquisition continued.'
    }

    $trial = New-Trial 'oversized-body'
    $script:bodies['/archive'] = [byte[]]($archiveBytes + 42)
    Assert-Refused { Invoke-GridGrindAssetPlan -Pins $pins -Scratch $trial -Remove $false -LocalArchive '' -DataDirectory '' -BinDirectory '' -InstallerExit ([ref]$exitCode) } 'exceeds the expected length'
    if (([IO.FileInfo]::new((Join-Path $trial 'workbook.zip'))).Length -gt $archiveBytes.Length -or
            (Test-Path -LiteralPath (Join-Path $trial marker))) {
        throw 'An oversized archive exceeded the staging bound or permitted execution.'
    }

    $trial = New-Trial 'wrong-digest'
    $script:bodies['/helper'] = [byte[]]($helperFull.Clone())
    $script:bodies['/helper'][-2] = 0x61
    Assert-Refused { Invoke-GridGrindAssetPlan -Pins $pins -Scratch $trial -Remove $false -LocalArchive '' -DataDirectory '' -BinDirectory '' -InstallerExit ([ref]$exitCode) } 'SHA-256 differs'
    if (Test-Path -LiteralPath (Join-Path $trial marker)) { throw 'A wrong-digest helper was executed.' }

    $trial = New-Trial 'post-verification-change'
    $script:changeAfterVerification = $true
    Assert-Refused { Invoke-GridGrindAssetPlan -Pins $pins -Scratch $trial -Remove $false -LocalArchive '' -DataDirectory '' -BinDirectory '' -InstallerExit ([ref]$exitCode) } 'download length differs'
    if (Test-Path -LiteralPath (Join-Path $trial marker)) { throw 'A changed helper was executed.' }

    $trial = New-Trial 'occupied-helper'
    $existing = Join-Path $trial $pins.Helper.Name
    [IO.File]::WriteAllText($existing, 'keep')
    Assert-Refused { Invoke-GridGrindAssetPlan -Pins $pins -Scratch $trial -Remove $true -LocalArchive '' -DataDirectory '' -BinDirectory '' -InstallerExit ([ref]$exitCode) } 'exists'
    if ([IO.File]::ReadAllText($existing) -ne 'keep') { throw 'An occupied helper path was overwritten.' }

    $trial = New-Trial 'install'
    $bin = Join-Path $trial 'bin with spaces'
    $data = Join-Path $trial 'data with spaces'
    Invoke-GridGrindAssetPlan -Pins $pins -Scratch $trial -Remove $false -LocalArchive '' -DataDirectory $data -BinDirectory $bin -InstallerExit ([ref]$exitCode)
    $marker = [IO.File]::ReadAllText((Join-Path $trial marker))
    if (($script:requested -join ',') -ne '/helper,/archive' -or $exitCode -ne 37 -or
            $marker -ne "install|--archive|$(Join-Path $trial 'workbook.zip')|--data-dir|$data|--bin-dir|$bin") {
        throw 'Online installation did not forward the verified archive, bin and helper exit.'
    }

    $trial = New-Trial 'uninstall'
    Invoke-GridGrindAssetPlan -Pins $pins -Scratch $trial -Remove $true -LocalArchive '' -DataDirectory $data -BinDirectory '' -InstallerExit ([ref]$exitCode)
    if (($script:requested -join ',') -ne '/helper' -or $exitCode -ne 37 -or
            [IO.File]::ReadAllText((Join-Path $trial marker)) -ne "uninstall|--data-dir|$data") {
        throw 'Online uninstall downloaded an archive or changed the helper arguments or exit code.'
    }

    $trial = New-Trial 'local-archive'
    $local = Join-Path $trial 'chosen archive.zip'
    Invoke-GridGrindAssetPlan -Pins $pins -Scratch $trial -Remove $false -LocalArchive $local -DataDirectory '' -BinDirectory '' -InstallerExit ([ref]$exitCode)
    if (($script:requested -join ',') -ne '/helper' -or $exitCode -ne 37 -or
            [IO.File]::ReadAllText((Join-Path $trial marker)) -ne "install|--archive|$local") {
        throw 'Local archive mode downloaded an archive or changed the helper invocation.'
    }
    'Passed complete-body, architecture routing, exact digest, collision, and installer argument controls.'
} finally { Remove-Item -LiteralPath $temp -Recurse -Force }
