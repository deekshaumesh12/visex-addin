param(
  [Parameter(Mandatory = $true)]
  [string]$BaseUrl
)

$ErrorActionPreference = "Stop"
$projectRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$uri = $null
if (-not [Uri]::TryCreate($BaseUrl, [UriKind]::Absolute, [ref]$uri) -or $uri.Scheme -ne "https") {
  throw "BaseUrl must be the deployed HTTPS address, for example https://account.github.io/vizexcel."
}

$base = $uri.AbsoluteUri.TrimEnd('/')
$origin = $uri.GetLeftPart([UriPartial]::Authority)
$env:VIZEXCEL_BASE_URL = $base

Push-Location $projectRoot
try {
  npm run build
  if ($LASTEXITCODE -ne 0) { throw "The production build failed." }

  $outputRoot = Join-Path $projectRoot "release"
  $webRoot = Join-Path $outputRoot "web"
  if (Test-Path -LiteralPath $outputRoot) {
    $resolvedOutput = (Resolve-Path -LiteralPath $outputRoot).Path
    if (-not $resolvedOutput.StartsWith($projectRoot, [StringComparison]::OrdinalIgnoreCase)) {
      throw "Refusing to clear a release folder outside the project."
    }
    Remove-Item -LiteralPath $resolvedOutput -Recurse -Force
  }
  New-Item -ItemType Directory -Path $webRoot -Force | Out-Null
  Copy-Item -Path (Join-Path $projectRoot "dist\*") -Destination $webRoot -Recurse -Force

  $manifest = Get-Content -Raw -LiteralPath (Join-Path $projectRoot "manifest.xml")
  $manifest = $manifest.Replace("https://localhost:3000", $base)
  $manifest = $manifest.Replace("<AppDomain>$base</AppDomain>", "<AppDomain>$origin</AppDomain>")
  Set-Content -LiteralPath (Join-Path $outputRoot "manifest.xml") -Value $manifest -Encoding utf8

  $install = @"
VIZEXCEL - INSTALL IN EXCEL

This package is configured for the hosted app at:
$base

1. Extract this ZIP file.
2. In Excel, choose Home > Add-ins > More Settings > Upload My Add-in.
3. Select manifest.xml from this extracted folder and upload it.
4. Select your worksheet data and choose Home > VizExcel > Visualize data.

The web folder is the deployed task pane app. It is included for backup or hosting on another HTTPS site. If you host it elsewhere, create a new package with that HTTPS base URL.
"@
  Set-Content -LiteralPath (Join-Path $outputRoot "INSTALL.txt") -Value $install -Encoding utf8

  $archive = Join-Path $outputRoot "VizExcel-Excel-Add-in.zip"
  Compress-Archive -Path (Join-Path $outputRoot "manifest.xml"), (Join-Path $outputRoot "INSTALL.txt"), $webRoot -DestinationPath $archive -Force
  Write-Host "Created $archive"
  Write-Host "The recipient only needs to extract the ZIP and upload manifest.xml in Excel."
} finally {
  Pop-Location
}
