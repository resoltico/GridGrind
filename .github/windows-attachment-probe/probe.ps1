param(
    [Parameter(Mandatory = $true)][string]$Fixture,
    [string]$ExpectedTarget,
    [string]$Evidence,
    [switch]$DescribeButtons,
    [switch]$Child,
    [switch]$Launch,
    [string]$Ready,
    [string]$Outcome
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2
$origin = 'https://github.com/resoltico/GridGrind/releases/'
Add-Type -Path (Join-Path $PSScriptRoot 'interop.cs')

function Write-ProbeJson([string]$Path, $Value) {
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try {
        $bytes = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json $Value -Depth 6) + "`n")
        $stream.Write($bytes, 0, $bytes.Length)
    } finally { $stream.Dispose() }
}

if ($Child -and $Launch) {
    Add-Type -AssemblyName System.Windows.Forms
    $owner = [Windows.Forms.Form]::new()
    try {
        $owner.Text = 'GridGrind Shell test owner'
        $owner.Show()
        Write-ProbeJson $Ready ([ordered]@{ process = $PID; owner = $owner.Handle.ToInt64() })
        $start = [Diagnostics.ProcessStartInfo]::new()
        $start.FileName = $Fixture
        $start.Verb = 'open'
        $start.UseShellExecute = $true
        $start.ErrorDialog = $true
        $start.ErrorDialogParentHandle = $owner.Handle
        $start.WorkingDirectory = [IO.Path]::GetDirectoryName($Fixture)
        try { $helper = [Diagnostics.Process]::Start($start) }
        catch {
            Write-ProbeJson $Outcome ([ordered]@{ status = 'SHELL_REFUSED'; error = $_.Exception.Message })
            return
        }
        try {
            if ($null -eq $helper -or !$helper.WaitForExit(5000)) {
                Write-ProbeJson $Outcome ([ordered]@{ status = 'SHELL_DID_NOT_OBSERVE_EXIT' })
            } else {
                Write-ProbeJson $Outcome ([ordered]@{ status = 'EXITED'; exit = $helper.ExitCode })
            }
        } finally { if ($null -ne $helper) { $helper.Dispose() } }
    } finally { $owner.Dispose() }
    return
}

if ($Child) {
    Add-Type -AssemblyName System.Windows.Forms
    $owner = [Windows.Forms.Form]::new()
    try {
        $owner.Text = 'GridGrind attachment test owner'
        $owner.Show()
        Write-ProbeJson $Ready ([ordered]@{ process = $PID; owner = $owner.Handle.ToInt64() })
        $prompt = [GridGrindAttachmentProbe]::Prompt($owner.Handle, $Fixture, $origin + [IO.Path]::GetFileName($Fixture))
        Write-ProbeJson $Outcome ([ordered]@{
            policy = ('0x{0:x8}' -f $prompt[0]); prompt = ('0x{0:x8}' -f $prompt[1]); action = $prompt[2]
        })
    } finally { $owner.Dispose() }
    return
}

. (Join-Path $PSScriptRoot '../../release/portable-windows/bootstrap/install.ps1')
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
Add-Type -AssemblyName Accessibility
$msaa = [Accessibility.IAccessible]
Initialize-GridGrindWindows

function StreamHash([IO.Stream]$Stream) {
    $Stream.Position = 0
    $hash = [Security.Cryptography.SHA256]::Create()
    try { [BitConverter]::ToString($hash.ComputeHash($Stream)).Replace('-', '').ToLowerInvariant() }
    finally { $hash.Dispose() }
}

function Read-Ready([string]$Path) {
    try {
        if (Test-Path -LiteralPath $Path) { return ConvertFrom-Json ([IO.File]::ReadAllText($Path)) }
    } catch [IO.IOException] { return $null }
    return $null
}

function Wait-FixtureReady([Diagnostics.Process]$Worker, [string]$Path) {
    # On a cold ARM64 image, native Windows PowerShell may need more than the
    # prompt observation budget to compile interop and create the owner window.
    $startup = [Diagnostics.Stopwatch]::StartNew()
    while ($startup.Elapsed.TotalSeconds -lt 65 -and !$Worker.HasExited) {
        $ready = Read-Ready $Path
        if ($null -ne $ready) {
            if ($ready.process -ne $Worker.Id -or $ready.owner -eq 0) { throw 'The ready record did not identify this fixture process.' }
            return $ready
        }
        Start-Sleep -Milliseconds 150
    }
    return $null
}

function Get-FixtureDialog([IntPtr]$Window, [string]$Path, [ref]$Metadata) {
    $dialog = [Windows.Automation.AutomationElement]::FromHandle($Window)
    $Metadata.Value = [ordered]@{ title = $dialog.Current.Name; exactFileMatch = $false; matchingField = $null; buttons = @() }
    if ($dialog.Current.Name -cne 'File Download - Security Warning') { return $null }
    $children = $dialog.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)
    $filename = [IO.Path]::GetFileName($Path)
    $labels = @($Path, $filename, "Name: $Path", "Name: $filename")
    $legacy = 'Windows.Automation.LegacyIAccessiblePattern' -as [type]
    foreach ($child in $children) {
        $type = $child.Current.ControlType
        if ($type -eq [Windows.Automation.ControlType]::Button) {
            $caption = $child.Current.Name
            if ($caption -cin 'Run', 'Cancel') {
                $id = [GridGrindAttachmentProbe]::VerifiedControlId($Window, [IntPtr]$child.Current.NativeWindowHandle)
                $Metadata.Value.buttons += [ordered]@{ caption = $caption; automationId = $child.Current.AutomationId; verifiedNativeID = $id }
            }
            continue
        }
        if ($Metadata.Value.exactFileMatch) { continue }
        $fields = [ordered]@{ Name = $child.Current.Name }
        $pattern = $null
        if ($child.TryGetCurrentPattern([Windows.Automation.ValuePattern]::Pattern, [ref]$pattern)) {
            $fields.Value = $pattern.Current.Value
        }
        $pattern = $null
        if ($null -ne $legacy -and $child.TryGetCurrentPattern($legacy::Pattern, [ref]$pattern)) {
            $fields.LegacyValue = $pattern.Current.Value
        }
        foreach ($field in $fields.Keys) {
            if ($fields[$field] -cin $labels) {
                $Metadata.Value.exactFileMatch = $true
                $Metadata.Value.matchingField = $field
                break
            }
        }
    }
    if (!$Metadata.Value.exactFileMatch) { return $null }
    return $children
}

function Find-FixtureButton([IntPtr]$Window, [IntPtr]$Owner, [int]$Worker, [string]$Path,
        [string]$ButtonName, [int]$ButtonID, [ref]$Metadata) {
    $children = Get-FixtureDialog $Window $Path $Metadata
    if ($null -eq $children) { return $null }
    $inspection = [GridGrindAttachmentProbe]::ScopedButton($Window, $Worker, $Owner, $ButtonName, $ButtonID, $msaa, $false)
    $Metadata.Value.nativeButton = $inspection
    if (!$inspection.Verified) { return $null }
    return $Window
}

function Invoke-PromptProbe([bool]$Accept, [string]$Source, [string]$Digest, [bool]$Describe) {
    $scratch = New-GridGrindScratch
    $name = 'GridGrind-probe-' + [Guid]::NewGuid().ToString('N') + '.exe'
    $candidate = Join-Path $scratch $name
    $marker = Join-Path $scratch 'launched.witness'
    $report = [ordered]@{
        intent = $(if ($Describe) { 'describe-buttons' } elseif ($Accept) { 'accept' } else { 'decline' })
        outcome = 'UNESTABLISHED'
        helperSHA256 = $Digest
        zoneSHA256 = $null
        collisionPreserved = $false
        exactFileAndZonePreserved = $false
        policy = $null
        observedScopedDialog = $false
        promptWorkerReady = $false
        fixtureClasses = @()
        dialogMetadata = $null
        attemptedButton = $null
        button = $null
        nativePrompt = $null
        shellLaunch = $null
        shellObservedScopedPrompt = $false
        launched = $false
        helperExit = $null
    }
    $process = $null
    $launchProcess = $null
    $file = $null
    $zone = $null
    $id = $null
    try {
        [IO.File]::Copy($Source, $candidate, $false)
        try { [IO.File]::Copy($Source, $candidate, $false) }
        catch [IO.IOException] { $report.collisionPreserved = $true }
        if (!$report.collisionPreserved) { throw 'Fixture publication replaced an occupied path.' }
        Assert-GridGrindDownload $candidate ([IO.FileInfo]::new($Source)).Length $Digest
        if ((Get-AuthenticodeSignature -LiteralPath $candidate).Status -ne 'NotSigned') { throw 'Expected an unsigned fixture.' }

        $policy = [GridGrind.Bootstrap.Windows]::SaveAttachment($candidate, ($origin + $name), $true)
        $report.policy = '0x{0:x8}' -f $policy
        if ($policy -ne 1) {
            $report.outcome = $(if ($policy -eq 0) { 'POLICY_DID_NOT_REQUEST_PROMPT' } else { 'POLICY_REFUSED' })
            return $report
        }
        $file = [IO.File]::Open($candidate, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
        $zone = [GridGrindAttachmentProbe]::OpenZone($candidate)
        $id = [GridGrindAttachmentProbe]::FileIdentity($file.SafeFileHandle)
        $report.zoneSHA256 = StreamHash $zone
        if ($file.Length -ne ([IO.FileInfo]::new($Source)).Length -or (StreamHash $file) -ne $Digest -or $zone.Length -eq 0 -or
                [GridGrindAttachmentProbe]::FileIdentity($zone.SafeFileHandle) -ne $id -or (Test-Path -LiteralPath $marker)) {
            throw 'Fixture, zone or absent launch witness did not verify.'
        }

        $readyFile = Join-Path $scratch 'ready.json'
        $outcomeFile = Join-Path $scratch 'outcome.json'
        $arguments = '-NoLogo -NoProfile -STA -File "{0}" -Child -Fixture "{1}" -Ready "{2}" -Outcome "{3}"' -f `
            $PSCommandPath, $candidate, $readyFile, $outcomeFile
        $process = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList $arguments -NoNewWindow -PassThru
        $null = $process.Handle
        $readyRecord = Wait-FixtureReady $process $readyFile
        if ($null -eq $readyRecord) {
            $report.outcome = 'ATTACHMENT_PROMPT_WORKER_NOT_READY'
            if ($process.HasExited) { $report.promptWorkerExit = $process.ExitCode }
            return $report
        }
        $report.promptWorkerReady = $true
        $owner = [IntPtr][long]$readyRecord.owner
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $observed = $null
        $buttonName, $buttonID = if ($Accept) { 'Run', '1' } else { 'Cancel', '2' }
        while ($clock.Elapsed.TotalSeconds -lt 20 -and !$process.HasExited) {
            $report.fixtureClasses = @([GridGrindAttachmentProbe]::ObservedFixtureClasses($process.Id, $owner))
            $windows = @([GridGrindAttachmentProbe]::OwnedDialogs($process.Id, $owner))
            if ($windows.Count -gt 1) { throw 'Multiple fixture-owned security dialog candidates.' }
            if ($windows.Count -eq 1) {
                $report.observedScopedDialog = $true
                $details = $null
                if ($Describe) {
                    $controls = Get-FixtureDialog $windows[0] $candidate ([ref]$details)
                    $report.dialogMetadata = $details
                    if ($null -ne $controls) {
                        $report.nativeButtons = @([GridGrindAttachmentProbe]::InspectButtons($windows[0], $process.Id, $owner, $msaa))
                        $report.outcome = 'NATIVE_BUTTONS_OBSERVED_WITHOUT_ACTION'
                        return $report
                    }
                    Start-Sleep -Milliseconds 150
                    continue
                }
                try { $observed = Find-FixtureButton $windows[0] $owner $process.Id $candidate $buttonName $buttonID ([ref]$details) }
                finally { $report.dialogMetadata = $details }
                if ($null -ne $observed) { break }
            }
            Start-Sleep -Milliseconds 150
        }
        if ($null -eq $observed -or $process.HasExited) {
            $report.nativePrompt = Read-Ready $outcomeFile
            $report.outcome = 'UI_SCOPE_NOT_ESTABLISHED'
            return $report
        }
        # Recheck the nonce immediately before the single native accessibility
        # action. There is no key, mouse, window-class fallback, or retry.
        $details = $null
        if ($null -eq (Get-FixtureDialog $observed $candidate ([ref]$details))) {
            $report.outcome = 'UI_SCOPE_CHANGED_BEFORE_ACTION'
            return $report
        }
        $report.attemptedButton = $buttonName
        $chosen = [GridGrindAttachmentProbe]::ScopedButton($observed, $process.Id, $owner, $buttonName, [int]$buttonID, $msaa, $true)
        if (!$chosen.Verified) {
            $report.outcome = 'CONTROL_SCOPE_CHANGED_BEFORE_ACTION'
            return $report
        }
        $report.button = $buttonName
        if (!$process.WaitForExit(8000)) {
            $report.outcome = 'PROMPT_DID_NOT_RETURN'
            return $report
        }
        $answered = Read-Ready $outcomeFile
        $report.nativePrompt = $answered
        if ($null -eq $answered -or $answered.policy -ne '0x00000001') {
            $report.outcome = 'UNVERIFIED_PROMPT_RESULT'
            return $report
        }
        if (!$Accept) {
            if ($answered.action -eq 0 -and $answered.prompt -in '0x00000000', '0x800704c7' -and !(Test-Path -LiteralPath $marker)) {
                $report.outcome = 'VERIFIED_DECLINE'
            } else { $report.outcome = 'DECLINE_NOT_CONFIRMED' }
            return $report
        }
        if ($answered.action -ne 2 -or $answered.prompt -ne '0x00000000' -or (Test-Path -LiteralPath $marker) -or
                (StreamHash $file) -ne $Digest -or (StreamHash $zone) -ne $report.zoneSHA256) {
            $report.outcome = 'ACCEPT_NOT_CONFIRMED'
            return $report
        }
        # A separate worker uses the normal Windows Shell. If this introduces
        # another prompt, no automation acts on it and the trial is bounded.
        $launchFile = Join-Path $scratch 'launch.json'
        $launchReady = Join-Path $scratch 'shell-ready.json'
        $launchArguments = '-NoLogo -NoProfile -STA -File "{0}" -Child -Launch -Fixture "{1}" -Ready "{2}" -Outcome "{3}"' -f `
            $PSCommandPath, $candidate, $launchReady, $launchFile
        $launchProcess = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList $launchArguments -NoNewWindow -PassThru
        $null = $launchProcess.Handle
        $shellOwner = Wait-FixtureReady $launchProcess $launchReady
        if ($null -eq $shellOwner -and !$launchProcess.HasExited) {
            $report.outcome = 'VERIFIED_ACCEPT_SHELL_WORKER_NOT_READY'
            return $report
        }
        $clock.Restart()
        while ($null -ne $shellOwner -and $clock.Elapsed.TotalSeconds -lt 8 -and !$launchProcess.HasExited) {
            $windows = @([GridGrindAttachmentProbe]::OwnedDialogs($launchProcess.Id, [IntPtr][long]$shellOwner.owner))
            $details = $null
            if ($windows.Count -eq 1 -and $null -ne (Get-FixtureDialog $windows[0] $candidate ([ref]$details))) {
                $report.shellObservedScopedPrompt = $true
                break
            }
            Start-Sleep -Milliseconds 150
        }
        if (!$launchProcess.HasExited) {
            $report.outcome = if ($report.shellObservedScopedPrompt) { 'VERIFIED_ACCEPT_SECOND_SHELL_PROMPT_NO_ACTION' }
                              else { 'VERIFIED_ACCEPT_SHELL_DID_NOT_RETURN' }
            return $report
        }
        $report.shellLaunch = Read-Ready $launchFile
        $report.outcome = 'VERIFIED_ACCEPT_LAUNCH_UNVERIFIED'
        if ($null -ne $report.shellLaunch -and $report.shellLaunch.status -eq 'EXITED') {
            $report.helperExit = $report.shellLaunch.exit
        }
        $report.launched = (Test-Path -LiteralPath $marker) -and [IO.File]::ReadAllText($marker) -ceq "GridGrind attachment fixture ran`n"
        if ($report.launched -and $report.helperExit -eq 37) { $report.outcome = 'VERIFIED_ACCEPT_AND_LAUNCH' }
        return $report
    } catch {
        $report.error = $_.Exception.Message
        return $report
    } finally {
        foreach ($worker in @($process, $launchProcess)) {
            if ($null -eq $worker) { continue }
            try { if (!$worker.HasExited) { $worker.Kill(); $null = $worker.WaitForExit(5000) } }
            finally { $worker.Dispose() }
        }
        if ($null -ne $file -and $null -ne $zone -and $null -ne $id) {
            $report.exactFileAndZonePreserved = (StreamHash $file) -ceq $Digest -and
                (StreamHash $zone) -ceq $report.zoneSHA256 -and [GridGrindAttachmentProbe]::FileIdentity($file.SafeFileHandle) -ceq $id -and
                [GridGrindAttachmentProbe]::FileIdentity($zone.SafeFileHandle) -ceq $id
        }
        if (Test-Path -LiteralPath $marker) {
            $report.launched = [IO.File]::ReadAllText($marker) -ceq "GridGrind attachment fixture ran`n"
        }
        if ($null -ne $zone) { $zone.Dispose() }
        if ($null -ne $file) { $file.Dispose() }
        Remove-Item -LiteralPath $scratch -Recurse -Force
    }
}

$machines = [GridGrind.Bootstrap.Windows]::MachineIds()
if ((Get-GridGrindTarget ($machines[1])) -ne $ExpectedTarget -or $PSVersionTable.PSVersion.Major -ne 5) {
    throw 'The probe requires matching Windows PowerShell 5.1 and Windows target.'
}
$os = Get-CimInstance Win32_OperatingSystem
$session = (Get-Process -Id $PID).SessionId
$desktop = [GridGrindAttachmentProbe]::InputDesktopError()
$explorer = @(Get-Process -Name explorer -ErrorAction SilentlyContinue | Where-Object SessionId -eq $session)
$report = [ordered]@{
    os = $os.Caption; build = $os.BuildNumber; nativeTarget = $ExpectedTarget
    powerShell = $PSVersionTable.PSVersion.ToString(); session = $session
    userInteractive = [Environment]::UserInteractive; explorerInSession = $explorer.Count -gt 0
    inputDesktopError = $desktop; effectiveScriptPolicy = (Get-ExecutionPolicy).ToString()
    scope = 'Hosted session, locally built unsigned fixture, synthetic HTTPS acquisition origin'
    trials = @()
}
if ($report.userInteractive -and $report.explorerInSession -and $desktop -eq 0) {
    $digest = (Get-FileHash -LiteralPath $Fixture -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($DescribeButtons) {
        $report.trials += Invoke-PromptProbe $false $Fixture $digest $true
    } else {
        $decline = Invoke-PromptProbe $false $Fixture $digest $false
        $report.trials += $decline
        if ($decline.outcome -eq 'VERIFIED_DECLINE' -and $decline.exactFileAndZonePreserved) {
            $report.trials += Invoke-PromptProbe $true $Fixture $digest $false
        }
    }
} else { $report.blocker = 'No verified hosted interactive desktop.' }
Write-ProbeJson $Evidence $report
ConvertTo-Json $report -Depth 6
