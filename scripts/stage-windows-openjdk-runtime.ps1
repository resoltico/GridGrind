# Verify and exclude the configured app-local Microsoft DLLs from the JRE staging tree.
param([Parameter(Mandatory)][string]$BuildRoot)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$runtime = Join-Path $BuildRoot 'runtime'
$inputsByName = @{}
$inputs = Import-Csv -LiteralPath (Join-Path $BuildRoot 'windows-runtime-inputs.tsv') -Delimiter ([char]9)
foreach ($item in $inputs) {
  if ($item.name -notmatch '^(api-ms-win-[a-zA-Z0-9_-]+|ucrtbase|msvcp140|vcruntime140(_1)?)\.dll$') {
    throw 'Unexpected DLL name in the configured Microsoft inputs.'
  }
  if ($inputsByName.ContainsKey($item.name)) { throw "Duplicate Windows runtime input $($item.name)." }
  $inputsByName[$item.name] = $item
}
foreach ($name in @('msvcp140.dll', 'vcruntime140.dll')) {
  if (-not $inputsByName.ContainsKey($name)) { throw "OpenJDK configure did not record $name." }
}
foreach ($item in $inputs) {
  $outputPath = Join-Path (Join-Path $runtime 'bin') $item.name
  $inputSha = (Get-FileHash -LiteralPath $item.path -Algorithm SHA256).Hash
  $outputSha = (Get-FileHash -LiteralPath $outputPath -Algorithm SHA256).Hash
  if ($inputSha -ne $item.sha256 -or $outputSha -ne $item.sha256) {
    throw "Microsoft runtime input changed or staged bytes differ for $($item.name)."
  }
  $signature = Get-AuthenticodeSignature -LiteralPath $outputPath
  if ($signature.Status -ne 'Valid' -or
      $signature.SignerCertificate.Subject -notmatch '(^|,\s*)O=Microsoft Corporation(,|$)') {
    throw "The toolchain input lacks a verified Microsoft signature: $($item.name)."
  }
}
foreach ($item in $inputs) {
  Remove-Item -LiteralPath (Join-Path (Join-Path $runtime 'bin') $item.name)
}
"Excluded $($inputsByName.Count) Microsoft runtime DLLs from the private JRE staging tree."
