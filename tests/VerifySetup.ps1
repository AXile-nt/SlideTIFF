$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$exe=Join-Path $root 'dist\SlideTIFF-Setup.exe'
if(!(Test-Path -LiteralPath $exe)){ throw 'Standalone installer missing' }
$asm=[Reflection.Assembly]::LoadFrom($exe)
$payload=$asm.GetManifestResourceStream('SlideTIFF.dll')
if(!$payload){throw 'Missing add-in DLL'}
try{
  $hash=[BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($payload)).Replace('-','')
  if($hash -ne (Get-FileHash -LiteralPath (Join-Path $root 'dist\SlideTIFF.dll')).Hash){throw 'Bundled DLL differs from build'}
}finally{$payload.Dispose()}
Write-Output 'Setup payload matches tested DLL'
