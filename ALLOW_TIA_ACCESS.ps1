# Adds this exe to the TIA Openness AllowList so TIA stops asking for access permission.
# TIA binds the entry to the exe hash, so run it again after every build (DERLE.ps1 does this).
# Needs administrator rights (HKLM).
param([string]$Exe = (Join-Path $PSScriptRoot 'PLCForge.exe'))
$ErrorActionPreference = 'Stop'
$exe = (Resolve-Path -LiteralPath $Exe).Path
$root = 'HKLM:\SOFTWARE\Siemens\Automation\Openness\AllowList\' + (Split-Path $exe -Leaf)
$file = Get-Item -LiteralPath $exe
$sha = [Security.Cryptography.SHA256]::Create()
try { $hash = [Convert]::ToBase64String($sha.ComputeHash([IO.File]::ReadAllBytes($exe))) } finally { $sha.Dispose() }
# Same format TIA writes: UTC, yyyy/MM/dd HH:mm:ss.fff
$date = $file.LastWriteTimeUtc.ToString('yyyy/MM/dd HH:mm:ss.fff', [Globalization.CultureInfo]::InvariantCulture)
if (!(Test-Path $root)) { New-Item $root -Force | Out-Null }
# Old entries for this path have a stale hash; remove only those, leave other folders' entries alone.
Get-ChildItem $root | Where-Object { (Get-ItemProperty $_.PSPath).Path -eq $exe } | Remove-Item -Recurse
$name = 'Entry'; $i = 1
while (Test-Path "$root\$name") { $name = "Entry ($i)"; $i++ }
$key = New-Item "$root\$name"
New-ItemProperty $key.PSPath -Name Path -Value $exe -PropertyType String | Out-Null
New-ItemProperty $key.PSPath -Name DateModified -Value $date -PropertyType String | Out-Null
New-ItemProperty $key.PSPath -Name FileHash -Value $hash -PropertyType String | Out-Null
Write-Host "TIA Openness access granted: $exe"
