$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$programs = [Environment]::GetFolderPath('ProgramFiles')
$apiRoot = Join-Path $programs 'Siemens\Automation\Portal V21\PublicAPI\V21'
$api = Join-Path $apiRoot 'net48'
if (!(Test-Path -LiteralPath $api)) { $api = $apiRoot }
$baseDll = Join-Path $api 'Siemens.Engineering.Base.dll'
$stepDll = Join-Path $api 'Siemens.Engineering.Step7.dll'
if (!(Test-Path -LiteralPath $baseDll) -or !(Test-Path -LiteralPath $stepDll)) {
    throw 'TIA Portal V21 Openness not found. Add the Openness component in the TIA setup.'
}
$compiler = Join-Path ([Environment]::GetFolderPath('Windows')) 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (!(Test-Path -LiteralPath $compiler)) { throw '.NET Framework C# compiler not found.' }
$argsList = @('/nologo','/target:winexe','/platform:x64','/optimize+', '/out:PLCForge.exe',
    '/r:System.dll','/r:System.Core.dll','/r:System.Windows.Forms.dll','/r:System.Drawing.dll',
    '/r:System.Xml.dll','/r:System.Xml.Linq.dll','/r:System.IO.Compression.dll','/r:System.IO.Compression.FileSystem.dll',
    '/win32icon:IT.ico','/resource:IT.ico,TiaWincc.IT.ico','/resource:IT_logo.png,TiaWincc.IT_logo.png','/resource:Weintek_Event_Sablon.tsv,TiaWincc.Weintek_Event_Sablon.tsv',
    "/r:$baseDll", "/r:$stepDll",'Program.cs','Workbook.cs','Tests.cs','StaWorker.cs','Version.cs','HmiAlarms.cs','WeintekAlarms.cs')
& $compiler @argsList
if ($LASTEXITCODE -ne 0) { throw 'Build failed. See the error above.' }
Write-Host 'Ready: PLCForge.exe'
# The new exe has a new hash: add it to the TIA AllowList (one UAC prompt).
$allow = Join-Path $PSScriptRoot 'ALLOW_TIA_ACCESS.ps1'
$admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
try {
    if ($admin) { & $allow }
    else { $p = Start-Process powershell.exe -Verb RunAs -Wait -PassThru -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File',"`"$allow`""; if ($p.ExitCode -ne 0) { throw "ALLOW_TIA_ACCESS.ps1 exit code $($p.ExitCode)" } }
} catch { Write-Warning "TIA access not granted ($($_.Exception.Message)). TIA will ask on first connect; or run ALLOW_TIA_ACCESS.ps1 as administrator." }
