$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    $framework = Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319'
    $wpf = Join-Path $framework 'WPF'
    [void](New-Item -ItemType Directory -Path dist -Force)
    & (Join-Path $framework 'csc.exe') /nologo /optimize+ /target:winexe /win32icon:green.ico /out:dist/Voyant.exe /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll "/r:$wpf/UIAutomationClient.dll" "/r:$wpf/UIAutomationTypes.dll" "/r:$wpf/WindowsBase.dll" /resource:green.ico,green.ico /resource:red.ico,red.ico /resource:gray.ico,gray.ico /resource:blue.ico,blue.ico /resource:pulse.ico,pulse.ico Voyant.cs AssemblyInfo.cs
    if ($LASTEXITCODE -ne 0) { throw "Compilation failed ($LASTEXITCODE)" }
} finally {
    Pop-Location
}
