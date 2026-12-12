# Exercise real setup in an isolated HKCU subkey. No PowerPoint registration is changed.
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$setup=[Reflection.Assembly]::LoadFrom((Join-Path $root 'dist\SlideTIFF-Setup.exe')).GetType('Setup')
$flags=[Reflection.BindingFlags]'NonPublic,Static'
$id=[Guid]::NewGuid().ToString('N')
$base="Software\SlideTIFF.Test.$id"
$hive=[Microsoft.Win32.Registry]::CurrentUser
$k=$hive.CreateSubKey($base)
$file=[IO.Path]::Combine($env:TEMP,("SlideTIFF-"+$id+"-"+[char]0x56fe),"SlideTIFF.dll")
try {
    $libs=$setup.GetField('OfficeLibraries',$flags).GetValue($null)
    foreach($lib in $libs){ [void][Reflection.Assembly]::Load($lib) }
    $setup.GetMethod('Install',$flags).Invoke($null,@($k,$file))
    if(!(Test-Path -LiteralPath $file)){throw 'Did not install DLL'}
    if(!$setup.GetMethod('OwnRegistration',$flags).Invoke($null,@($k,$file))){throw 'No matching registration'}
    $sub=$k.OpenSubKey('Software\Microsoft\Office\PowerPoint\Addins\SlideTIFF.PowerPoint')
    if($sub.GetValue('LoadBehavior') -ne 3){throw 'Add-in startup disabled'}
    $sub.Close()
    $setup.GetMethod('Remove',$flags).Invoke($null,@($k,$file))
    if(Test-Path -LiteralPath $file){throw 'DLL not removed'}
    if($setup.GetMethod('OwnRegistration',$flags).Invoke($null,@($k,$file))){throw 'Registration not removed'}
    [IO.File]::WriteAllText($file,'preserve me')
    $refused=$false
    try { $setup.GetMethod('Install',$flags).Invoke($null,@($k,$file)) }
    catch { $refused=$true }
    if(!$refused -or [IO.File]::ReadAllText($file) -ne 'preserve me'){throw 'Existing file overwritten'}
    if([IO.Directory]::GetFiles([IO.Path]::GetDirectoryName($file)).Length -ne 1){throw 'Temporary file left behind'}
    $install=$setup.GetMethod('WritePayload',$flags)
    if(!$install){throw 'Setup needs an atomic payload writer'}
    $broken=[IO.MemoryStream]::new()
    $broken.Dispose()
    $refused=$false
    try { $install.Invoke($null,@($broken,($file+'.broken'))) }
    catch { $refused=$true }
    if(!$refused -or [IO.Directory]::GetFiles([IO.Path]::GetDirectoryName($file)).Length -ne 1){throw 'Failed write left files behind'}
    Write-Output 'Isolated install and uninstall passed'
} finally {
    $k.Close()
    $hive.DeleteSubKeyTree($base,$false)
    if([IO.File]::Exists($file)){[IO.File]::Delete($file)}
    if([IO.Directory]::Exists([IO.Path]::GetDirectoryName($file))){[IO.Directory]::Delete([IO.Path]::GetDirectoryName($file),$false)}
}
