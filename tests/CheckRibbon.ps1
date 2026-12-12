$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$asm=[Reflection.Assembly]::LoadFrom((Join-Path $root 'dist\SlideTIFF.dll'))
$type=$asm.GetType('SlideTIFF.PowerPointAddin')
if(!$type){throw 'PowerPoint entry point missing'}
$obj=[Activator]::CreateInstance($type)
[xml]$xml=$obj.GetCustomUI('Microsoft.PowerPoint.Presentation')
if($xml.customUI.ribbon.tabs.tab.idMso -ne 'TabHome'){throw 'Wrong tab'}
$buttons=$xml.customUI.ribbon.tabs.tab.group.button
if($xml.customUI.ribbon.tabs.tab.group.label -ne 'SlideTIFF'){throw 'Missing SlideTIFF brand'}
if($type.GUID.ToString() -ne '71a99119-6cae-472b-8ab7-de44293a8a7b'){throw 'Wrong add-in CLSID'}
if($buttons.Count -ne 2){throw 'Missing TIFF buttons'}
foreach($button in $buttons){
 $method=$type.GetMethod($button.onAction)
 if(!$method -or $method.GetParameters().Count -ne 1){throw 'Broken callback'}
}
Write-Output 'Ribbon actions OK'
