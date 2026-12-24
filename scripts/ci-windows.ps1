# Used only by the Windows CI runner. Local builds use scripts/build.py directly.
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true
Set-Location (Join-Path $PSScriptRoot '..')

$runtime = 'Microsoft\EdgeWebView\Application\*\msedgewebview2.exe'
if (!(Test-Path (Join-Path ${env:ProgramFiles(x86)} $runtime))) {
  $installer = Join-Path $env:RUNNER_TEMP 'MicrosoftEdgeWebview2Setup.exe'
  Invoke-WebRequest -Uri 'https://go.microsoft.com/fwlink/p/?LinkId=2124703' -OutFile $installer
  $signature = Get-AuthenticodeSignature $installer
  if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
    throw 'WebView2 installer signature failed'
  }
  Start-Process -FilePath $installer -ArgumentList '/silent','/install' -Wait
}

if (!(Test-Path (Join-Path ${env:ProgramFiles(x86)} 'NSIS\makensis.exe'))) {
  choco install nsis -y --no-progress
}

$env:MAILPANEL_STA_TEST = '1'
$env:MAILPANEL_WEBVIEW_TEST = '1'
python scripts/build.py

$version = (Get-Content 'internal/buildinfo/version.json' -Raw | ConvertFrom-Json).app
$package = "dist/MailPanel-$version-Setup.exe"
$expected = ((Get-Content "$package.sha256" -Raw) -split '\s+')[0]
if ((Get-FileHash $package).Hash -ne $expected) { throw 'Installer hash mismatch' }

7z x -y -obuild/verify $package
foreach ($file in 'ZColin.MailPanel.dll', 'LICENSE.txt') {
  $packed = Join-Path 'build/verify/$PLUGINSDIR' $file
  if ((Get-FileHash -LiteralPath $packed).Hash -ne (Get-FileHash "build/payload/$file").Hash) {
    throw "Installer mismatch for $file"
  }
}
Write-Host "Verified packaged DLL $((Get-FileHash 'build/payload/ZColin.MailPanel.dll').Hash)"
