param([string]$SigningThumbprint='', [string]$TimestampServer='')
$ErrorActionPreference='Stop'
if ($SigningThumbprint -or $TimestampServer) {
 if ($SigningThumbprint -notmatch '^[A-Fa-f0-9]{40}$' -or $TimestampServer -notmatch '^https?://') {throw 'Specify a code signing thumbprint and a timestamp service URL'}
 $cert=Get-Item -LiteralPath ("Cert:\CurrentUser\My\"+$SigningThumbprint)
 if (!$cert.HasPrivateKey -or !$cert.Verify() -or $cert.NotAfter -le (Get-Date)) {throw 'No valid trusted code signing certificate available'}
}
function Invoke-SheetBridgeSigning([string]$FileName) {
 if (!$SigningThumbprint) {return}
 $result=Set-AuthenticodeSignature -LiteralPath (Resolve-Path -LiteralPath $FileName).Path -Certificate $cert -HashAlgorithm SHA256 -TimestampServer $TimestampServer
 $check=Get-AuthenticodeSignature -LiteralPath (Resolve-Path -LiteralPath $FileName).Path
 if ($result.Status -ne 'Valid' -or $check.Status -ne 'Valid' -or !$check.TimeStamperCertificate -or $check.SignerCertificate.Thumbprint -ne $SigningThumbprint) {throw "Signature or timestamp verification failed for $FileName"}
}
Push-Location (Split-Path $PSScriptRoot -Parent)
try {
$compiler="$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (!(Test-Path $compiler)) {$compiler="$env:windir\Microsoft.NET\Framework\v4.0.30319\csc.exe"}
$flags=@('/platform:anycpu','/nologo','/utf8output','/codepage:65001','/r:System.Net.Http.dll,System.Web.dll,System.Web.Extensions.dll,System.Security.dll,System.Windows.Forms.dll,System.Drawing.dll,Microsoft.CSharp.dll,System.IO.Compression.dll,System.Xml.Linq.dll')
$main=@('src\Welcome.cs','src\EdgeStart.cs','src\Common.cs','src\Addin.cs','src\Google.cs','src\Workbook.cs','src\Formula.cs','src\Pack.cs','src\Batch.cs','src\Receive.cs','src\TransferWindow.cs','src\Desk.cs','src\ExcelMenu.cs','src\SheetWindows.cs')
& $compiler @flags /target:library /out:SheetBridge.dll @main src\Version.cs
if ($LASTEXITCODE) {throw 'Addin'}
& $compiler @flags /target:winexe /out:SheetBridgeApp.exe @main src\Version.cs
if ($LASTEXITCODE) {throw 'App'}
& $compiler @flags /target:exe /define:HOST /out:SheetBridgeHost.exe src\Common.cs src\Version.cs
if ($LASTEXITCODE) {throw 'Host'}

& $compiler @flags /target:exe /define:TEST /main:SheetBridge.Test /out:BridgeTests.exe @main src\Test.cs src\WorkbookTest.cs src\MenuTest.cs src\Version.cs
if ($LASTEXITCODE) {throw 'Tests'}
.\BridgeTests.exe
if ($LASTEXITCODE) {throw 'Runtime'}
if (!(Get-Command node -ErrorAction SilentlyContinue)) {throw 'Node.js required for browser tests'}

 node src/restart-test.js
 if ($LASTEXITCODE) {throw 'Restart test'}
 node src/sheets-test.js
 if ($LASTEXITCODE) {throw 'Sheets test'}
 node src/browser-test.js
 if ($LASTEXITCODE) {throw 'Integration test'}
 node src/browser-test.js --chrome-store
 if ($LASTEXITCODE) {throw 'Chrome Web Store host integration test'}

foreach ($component in 'SheetBridge.dll','SheetBridgeApp.exe','SheetBridgeHost.exe'){Invoke-SheetBridgeSigning $component}
$payload=@("SheetBridge.dll","SheetBridgeApp.exe","SheetBridgeHost.exe","Guide.html","Browser\manifest.json","Browser\worker.js","Browser\panel.html","Browser\panel.js","Example.xlsx")
$resources=foreach($file in $payload){"/resource:$file,Payload.$([IO.Path]::GetFileName($file))"}
$setupFiles=@('src\Common.cs','src\Google.cs','src\Setup.cs','src\Welcome.cs','src\SheetWindows.cs','src\EdgeStart.cs')
& $compiler @flags /target:exe /define:SETUP_TEST /main:SheetBridge.SetupTest /out:SetupTests.exe @resources @setupFiles src\SetupTest.cs src\Version.cs
if ($LASTEXITCODE) {throw 'Setup test compilation'}
.\SetupTests.exe
if ($LASTEXITCODE) {throw 'Setup rollback or registration test'}
& $compiler @flags /target:winexe /out:SheetBridge-4.7.1.exe @resources @setupFiles src\Version.cs
if ($LASTEXITCODE) {throw 'Setup'}
Invoke-SheetBridgeSigning 'SheetBridge-4.7.1.exe'
$bundle=[Reflection.Assembly]::Load([IO.File]::ReadAllBytes((Resolve-Path .\SheetBridge-4.7.1.exe)))
foreach($file in $payload){
 $stream=$bundle.GetManifestResourceStream("Payload."+[IO.Path]::GetFileName($file))
 try{if (!$stream -or (Get-FileHash -InputStream $stream).Hash -ne (Get-FileHash -LiteralPath $file).Hash){throw "Embedded file mismatch: $file"}}
 finally{if($stream){$stream.Dispose()}}
}
Write-Output 'OK installed payload byte comparison'
New-Item -ItemType Directory -Force downloads | Out-Null
Copy-Item SheetBridge-4.7.1.exe downloads -Force
$extension=@($payload | Where-Object {$_ -like 'Browser\*'})
Compress-Archive -LiteralPath $extension -DestinationPath downloads\SheetBridge-Browser-4.7.zip -Force
$old=@(Get-Content downloads\SHA256SUMS.txt | Where-Object {$_ -and $_ -notmatch ' (?:SheetBridge-4\.7\.1\.exe|SheetBridge-Browser-4\.7\.zip)$'})
Add-Type -AssemblyName System.IO.Compression.FileSystem
$archive=[IO.Compression.ZipFile]::OpenRead((Resolve-Path downloads\SheetBridge-Browser-4.7.zip))
try{
 if($archive.Entries.Count -ne $extension.Count){throw 'ZIP file count'}
 foreach($f in $extension){
  $stream=$archive.GetEntry([IO.Path]::GetFileName($f)).Open()
  try{if((Get-FileHash -InputStream $stream).Hash -ne (Get-FileHash -LiteralPath $f).Hash){throw "ZIP mismatch $f"}}
  finally{$stream.Dispose()}
 }
}finally{$archive.Dispose()}
Write-Output 'OK extension ZIP byte comparison'
$updated=foreach($name in 'SheetBridge-4.7.1.exe','SheetBridge-Browser-4.7.zip'){
 (Get-FileHash "downloads\$name" -Algorithm SHA256).Hash.ToLowerInvariant()+'  '+$name
}
Set-Content -Encoding ASCII downloads\SHA256SUMS.txt ($old+$updated)
} finally {Pop-Location}
