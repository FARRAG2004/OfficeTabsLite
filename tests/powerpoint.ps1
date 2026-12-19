param([switch]$CompileOnly)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$build = Join-Path $root build
New-Item -ItemType Directory -Force $build | Out-Null
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:exe "/out:$build\PowerPointSmoke.exe" `
    /r:System.dll /r:System.Core.dll /r:Microsoft.CSharp.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll `
    "/link:$env:windir\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\Extensibility.dll" `
    "/link:$env:windir\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\office.dll" `
    "$root\src\OfficeTabsLite.cs" "$PSScriptRoot\PowerPointSmoke.cs"
if ($LASTEXITCODE) { throw 'Test compilation failed' }
if ($CompileOnly) { return }
& "$build\PowerPointSmoke.exe"
if ($LASTEXITCODE) { throw 'Stability tests failed' }
