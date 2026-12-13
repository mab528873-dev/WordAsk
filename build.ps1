param([string]$Output = 'WordAsk.exe')
$ErrorActionPreference = 'Stop'
$framework = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319"
Push-Location $PSScriptRoot
try {
    $common = @('/nologo','/utf8output','/codepage:65001','/optimize+','/platform:x64',
        "/reference:$framework\WPF\UIAutomationClient.dll",
        "/reference:$framework\WPF\UIAutomationTypes.dll",
        "/reference:$framework\WPF\WindowsBase.dll",
        '/reference:System.Web.Extensions.dll','Preferences.cs','Backend.cs','Editor.cs','AppServer.cs','Approval.cs','DesktopExport.cs')
    & "$framework\csc.exe" /out:Check.exe @common Check.cs
    if ($LASTEXITCODE) { throw 'Failed to compile tests' }
    if ($Output -ne 'test') {
        & "$framework\csc.exe" /target:winexe "/out:$Output" @common Tray.cs
        if ($LASTEXITCODE) { throw 'Failed to compile WordAsk' }
    }
} finally { Pop-Location }
