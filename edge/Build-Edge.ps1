$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression.FileSystem
$browser = Join-Path (Split-Path $PSScriptRoot -Parent) 'Browser'
$dest = Join-Path $PSScriptRoot 'SheetBridge-Edge-4.7.zip'
$staging = Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($staging) | Out-Null
function Write-BridgeIcon([int]$Size,[string]$Path) {
 $bitmap = [Drawing.Bitmap]::new($Size,$Size)
 $canvas = [Drawing.Graphics]::FromImage($bitmap)
 $top = [Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(242,255,247))
 $bottom = [Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(120,246,197))
 try {
  $canvas.SmoothingMode = [Drawing.Drawing2D.SmoothingMode]::AntiAlias
  $canvas.Clear([Drawing.Color]::FromArgb(0,86,75))
  $canvas.ScaleTransform(($Size/100.0),($Size/100.0))
  $points = [Drawing.PointF[]]@(
   [Drawing.PointF]::new(16,28),[Drawing.PointF]::new(58,28),
   [Drawing.PointF]::new(58,16),[Drawing.PointF]::new(84,34),
   [Drawing.PointF]::new(58,52),[Drawing.PointF]::new(58,40),
   [Drawing.PointF]::new(16,40)
  )
  $canvas.FillPolygon($top,$points)
  $canvas.TranslateTransform(100,100)
  $canvas.RotateTransform(180)
  $canvas.FillPolygon($bottom,$points)
  $bitmap.Save($Path,[Drawing.Imaging.ImageFormat]::Png)
 }finally{$canvas.Dispose();$bitmap.Dispose();$top.Dispose();$bottom.Dispose()}
}
$source = @('panel.html','panel.js','worker.js')
$assets = @('manifest.json','icon16.png','icon32.png','icon48.png','icon128.png')
try {
 $manifest = Get-Content -Raw -Encoding UTF8 (Join-Path $browser 'manifest.json') | ConvertFrom-Json
 if ($manifest.version -ne '4.7.0') {throw 'Expected 4.7.0'}
 $manifest.PSObject.Properties.Remove('key')
 $icons = [ordered]@{}
 foreach($s in 16,32,48,128){
  $icons["$s"]="icon$s.png"
  Write-BridgeIcon $s (Join-Path $staging "icon$s.png")
 }
 Write-BridgeIcon 300 (Join-Path $PSScriptRoot 'logo.png')
 $manifest | Add-Member -NotePropertyName icons -NotePropertyValue $icons
 $manifest.action | Add-Member -NotePropertyName default_icon -NotePropertyValue $icons
 [IO.File]::WriteAllText((Join-Path $staging 'manifest.json'),($manifest | ConvertTo-Json -Depth 10),[Text.UTF8Encoding]::new($false))
 foreach($file in $source){Copy-Item -LiteralPath (Join-Path $browser $file) -Destination $staging}
 Compress-Archive -Path (Join-Path $staging '*') -DestinationPath $dest -Force
 $zip=[IO.Compression.ZipFile]::OpenRead($dest)
 try{
  if($zip.Entries.Count -ne ($source+$assets).Count){throw 'ZIP entry count'}
  foreach($file in ($source+$assets)){
   $stream=$zip.GetEntry($file).Open()
   try{
    if((Get-FileHash -InputStream $stream).Hash -ne (Get-FileHash -LiteralPath (Join-Path $staging $file)).Hash){throw "Mismatch $file"}
   }finally{$stream.Dispose()}
  }
 }finally{$zip.Dispose()}
 Write-Output 'OK Edge store ZIP and icon assets'
}finally{
 foreach($file in ($source+$assets)){
  $item=Join-Path $staging $file
  if(Test-Path -LiteralPath $item){Remove-Item -LiteralPath $item}
 }
 [IO.Directory]::Delete($staging,$false)
}
