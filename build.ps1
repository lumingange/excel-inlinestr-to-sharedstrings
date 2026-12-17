# Build ExcelFastFix (Chinese + English UI) with the .NET Framework csc compiler.
# Usage:  powershell -ExecutionPolicy Bypass -File build.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $csc)) {
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
}
if (-not (Test-Path -LiteralPath $csc)) {
    throw "csc.exe not found. Install .NET Framework 4.x."
}

$refs = @(
    '/r:System.dll',
    '/r:System.Windows.Forms.dll',
    '/r:System.Drawing.dll',
    '/r:System.IO.Compression.dll',
    '/r:System.IO.Compression.FileSystem.dll',
    '/r:System.Xml.dll',
    '/r:System.Xml.Linq.dll'
)

$dist = Join-Path $root 'dist'
if (-not (Test-Path -LiteralPath $dist)) {
    New-Item -ItemType Directory -Path $dist | Out-Null
}

$core = Join-Path $root 'src\XlsxFixCore.cs'

& $csc /nologo /target:winexe /optimize+ /platform:anycpu "/out:$dist\ExcelFastFix.exe" @refs (Join-Path $root 'src\ExcelFastFix.cs') $core
if ($LASTEXITCODE -ne 0) { throw "build failed (Chinese UI), exit $LASTEXITCODE" }

& $csc /nologo /target:winexe /optimize+ /platform:anycpu "/out:$dist\ExcelFastFix_EN.exe" @refs (Join-Path $root 'src\ExcelFastFix_EN.cs') $core
if ($LASTEXITCODE -ne 0) { throw "build failed (English UI), exit $LASTEXITCODE" }

Write-Host "Build OK:"
Get-ChildItem -LiteralPath $dist -Filter *.exe | ForEach-Object {
    Write-Host ("  {0}  {1:N1} KB" -f $_.Name, ($_.Length / 1KB))
}
