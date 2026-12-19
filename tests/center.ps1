$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
if (!(Test-Path "$root\build\OfficeTabsLite-Center.exe")) { throw 'Build the Center with src\build.ps1 first.' }
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:exe "/out:$root\build\CenterSmoke.exe" /r:System.Windows.Forms.dll /r:System.Drawing.dll "$PSScriptRoot\CenterSmoke.cs"
if ($LASTEXITCODE) { throw 'Center test compilation failed' }
& "$root\build\CenterSmoke.exe"
if ($LASTEXITCODE) { throw 'Center test failed' }
