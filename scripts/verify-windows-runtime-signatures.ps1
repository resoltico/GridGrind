param([Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Runtime)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2
$directory = Get-Item -LiteralPath $Runtime
if (!$directory.PSIsContainer) { throw 'Expected a Windows runtime directory.' }
$verified = 0

foreach ($file in Get-ChildItem -LiteralPath $directory.FullName -Recurse -File -Force) {
    $stream = [System.IO.File]::OpenRead($file.FullName)
    try {
        $first = $stream.ReadByte()
        $second = $stream.ReadByte()
    } finally {
        $stream.Dispose()
    }
    if ($first -ne 0x4d -or $second -ne 0x5a) {
        if ($file.Extension -in '.dll', '.exe') {
            throw "Expected a PE image at $($file.FullName)."
        }
        continue
    }

    $signature = Get-AuthenticodeSignature -LiteralPath $file.FullName
    if ($signature.Status -ne 'Valid') {
        throw "Authenticode status $($signature.Status) for $($file.FullName)."
    }
    $signer = $signature.SignerCertificate.GetNameInfo(
        [System.Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false)
    if (![string]::Equals($signer, 'BELLSOFT', [StringComparison]::OrdinalIgnoreCase)) {
        throw "Unexpected Authenticode signer '$signer' for $($file.FullName)."
    }
    $verified++
    $relative = $file.FullName.Substring($directory.FullName.Length + 1)
    Write-Output "$relative Authenticode Valid ($signer)"
}
if ($verified -eq 0) { throw 'No portable executable files were found in the Windows runtime.' }
Write-Output "Validated $verified BellSoft runtime PE signatures."
