param(
    [Parameter(Mandatory = $true)][string]$ProjectRoot,
    [Parameter(Mandatory = $true)][string]$ProductId
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$productDir = Join-Path $ProjectRoot (Join-Path 'Products' $ProductId)
if (-not (Test-Path -LiteralPath (Join-Path $productDir 'Product.json'))) {
    throw "Unknown product id '$ProductId'."
}

$lines = @(
    '<Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003">',
    '  <PropertyGroup>',
    ('    <SelectedProductId>' + $ProductId + '</SelectedProductId>'),
    '  </PropertyGroup>',
    '</Project>'
)
Set-Content -LiteralPath (Join-Path $ProjectRoot 'Build\CurrentProduct.props') -Value ($lines -join "`r`n") -Encoding UTF8
Write-Host "Selected product set to: $ProductId"
