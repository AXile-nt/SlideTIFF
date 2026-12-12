# Build with Windows PowerShell or PowerShell 7 on a Windows x64 Office workstation.
$ErrorActionPreference = 'Stop'
$net = Join-Path $env:windir 'Microsoft.NET\Framework64\v4.0.30319'
$compiler = Join-Path $net 'csc.exe'
$gac = Join-Path $env:windir 'assembly'
$refs = @(
    'System.Xaml.dll'
    "$net\WPF\WindowsBase.dll"
    "$net\WPF\PresentationCore.dll"
    "$gac\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL"
    "$gac\GAC_MSIL\Microsoft.Office.Interop.PowerPoint\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.PowerPoint.dll"
    "$gac\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll"
)
$options = @('/nologo','/utf8output','/codepage:65001','/platform:x64','/optimize+')
Push-Location -LiteralPath $PSScriptRoot
try {
    [void][IO.Directory]::CreateDirectory((Join-Path $PSScriptRoot 'dist'))
    $references = $refs | ForEach-Object { "/r:$_" }
    & $compiler $options $references /target:library /out:dist\SlideTIFF.dll 'src\*.cs'
    if ($LASTEXITCODE) { throw 'Could not compile SlideTIFF. Check Office and .NET Framework references.' }
    & $compiler $options /target:winexe /out:dist\SlideTIFF-Setup.exe '/resource:dist\SlideTIFF.dll,SlideTIFF.dll' setup\Setup.cs
    if ($LASTEXITCODE) { throw 'Could not compile setup.' }
} finally { Pop-Location }
