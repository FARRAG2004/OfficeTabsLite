param([switch]$CompileOnly)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$build = Join-Path $root build
New-Item -ItemType Directory -Force $build | Out-Null
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:exe "/out:$build\ExcelSmoke.exe" `
    /r:System.dll /r:System.Core.dll /r:Microsoft.CSharp.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll `
    "/link:$env:windir\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll" `
    "/link:$env:windir\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll" `
    "/link:$env:windir\assembly\GAC_MSIL\Microsoft.Office.Interop.Excel\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.Excel.dll" `
    "$root\src\OfficeTabsLite.cs" "$PSScriptRoot\ExcelSmoke.cs"
if ($LASTEXITCODE) { throw 'Test compilation failed' }
if ($CompileOnly) { return }
# Wait from outside the automation STA so Excel can finish COM shutdown.
$instance = $null
& "$build\ExcelSmoke.exe" | ForEach-Object {
    if ($_ -match '^PASS isolated Excel (\d+)$') { $instance = Get-Process -Id ([int]$Matches[1]) }
    Write-Output $_
}
if ($null -ne $instance) {
    if (!$instance.WaitForExit(15000)) { throw "Test Excel process $($instance.Id) is still running" }
    Write-Output 'PASS Excel test instance exited'
}
if ($LASTEXITCODE) { throw 'Stability tests failed' }
