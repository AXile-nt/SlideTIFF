param([string]$Sample)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$dest=Join-Path $env:TEMP ('SCI-Verify-'+[Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($dest)
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
function Assert-Result($valid,$message){if(!$valid){throw $message}}
function Read-Raster([string]$path) {
 $d=[Windows.Media.Imaging.BitmapDecoder]::Create([Uri]$path,[Windows.Media.Imaging.BitmapCreateOptions]::PreservePixelFormat,[Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
 return $d.Frames[0]
}
function Get-RasterHash($frame){
 $bgra=[Windows.Media.Imaging.FormatConvertedBitmap]::new($frame,[Windows.Media.PixelFormats]::Bgra32,$null,0)
 $bytes=[byte[]]::new($bgra.PixelWidth*$bgra.PixelHeight*4)
 $bgra.CopyPixels($bytes,4*$bgra.PixelWidth,0)
 return [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($bytes))
}
function New-Fixture($filename,$alpha){
 $pix=[byte[]]::new(40000)
 for($k=0;$k -lt 40000;$k++){$pix[$k]=255}
 for($i=30;$i -lt 80;$i++){for($j=12;$j -lt 72;$j++){
  $offset=400*$i+4*$j
  $pix[$offset]=25;$pix[$offset+1]=90;$pix[$offset+2]=189;$pix[$offset+3]=$alpha
 }}
 $bm=[Windows.Media.Imaging.BitmapSource]::Create(100,100,300,300,[Windows.Media.PixelFormats]::Bgra32,$null,$pix,400)
 $enc=[Windows.Media.Imaging.TiffBitmapEncoder]::new()
 $enc.Compression=[Windows.Media.Imaging.TiffCompressOption]::None
 $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bm))
 $s=[IO.File]::Create($filename)
 try{$enc.Save($s)}finally{$s.Dispose()}
}
$dll=Join-Path $root 'dist\SlideTIFF.dll'
$plain=Join-Path $dest 'white.tif'
$alpha=Join-Path $dest 'transparent.tif'
New-Fixture $plain 255
New-Fixture $alpha 109
Assert-Result (Test-Path -LiteralPath $dll) 'PowerPoint lossless export is missing'
[void][Reflection.Assembly]::LoadFrom($dll)
foreach($p in @($plain,$alpha,$Sample)){
 if(!$p){continue}
 $before=(Get-FileHash -LiteralPath $p).Hash
 $target=Join-Path $dest ('out-'+[IO.Path]::GetFileName($p))
 $f=[SlideTIFF.Codec]::Save($p,$target,-1,0,0)
 $a=Read-Raster $p
 $b=Read-Raster $f
 Assert-Result ($b.Metadata.GetQuery('/ifd/{ushort=259}') -in 8,32946) 'Missing ZIP compression'
 Assert-Result ([Math]::Abs($a.DpiX-$b.DpiX) -lt 0.1) 'Density changed'
 Assert-Result (($a.PixelWidth -eq $b.PixelWidth) -and ($a.PixelHeight -eq $b.PixelHeight)) 'Resampled'
 Assert-Result ((Get-RasterHash $a) -eq (Get-RasterHash $b)) 'Changed pixel values'
 if($p -ne $Sample){ Assert-Result ((Get-Item -LiteralPath $f).Length -lt (Get-Item -LiteralPath $p).Length) 'Size did not decrease' }
 Assert-Result ($before -eq (Get-FileHash -LiteralPath $p).Hash) 'Input modified'
 Write-Output "Verified: $f"
}
$again=[SlideTIFF.Codec]::Save($plain,$plain,3,600,0)
$c=Read-Raster $again
Assert-Result ($again -ne $plain -and (Read-Raster $plain).PixelWidth -eq 100) 'Overwrite'
Assert-Result ($c.PixelWidth -eq 66 -and $c.PixelHeight -eq 56 -and $c.DpiX -eq 600) 'Crop failed'
Assert-Result (([SlideTIFF.Codec]::Pages('1-3,2,5',4,5) -join ',') -eq '1,2,3,5') 'Slide order'
Assert-Result (([SlideTIFF.Codec]::Pages('0',4,5) -join ',') -eq '4') 'Current slide'
Assert-Result (([SlideTIFF.Codec]::Pages('all',4,5) -join ',') -eq '1,2,3,4,5') 'All slides'
foreach($bad in @('0,2','3-1','6','-3','a')){$caught=$false;try{[void][SlideTIFF.Codec]::Pages($bad,2,5)}catch{$caught=$true}; Assert-Result $caught 'Bad range accepted'}
Write-Output 'Checks passed'
