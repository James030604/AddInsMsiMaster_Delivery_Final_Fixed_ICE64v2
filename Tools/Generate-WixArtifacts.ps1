param(
    [Parameter(Mandatory = $true)][string]$ProjectRoot,
    [Parameter(Mandatory = $true)][string]$ProductId
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function To-Bool([string]$Value) {
    if ([string]::IsNullOrWhiteSpace($Value)) { return $false }
    switch ($Value.Trim().ToLowerInvariant()) {
        '1' { return $true }
        'true' { return $true }
        'yes' { return $true }
        'y' { return $true }
        default { return $false }
    }
}

function Escape-Xml([string]$Value) {
    if ($null -eq $Value) { return '' }
    return [System.Security.SecurityElement]::Escape($Value)
}
function New-StableGuidFromText([string]$Text) {
    $md5 = [System.Security.Cryptography.MD5]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
        $hash = $md5.ComputeHash($bytes)
    }
    finally {
        $md5.Dispose()
    }
    return ([System.Guid]::new([byte[]]$hash)).ToString().ToUpper()
}

function Get-RelativePathSafe([string]$BasePath, [string]$TargetPath) {
    $pathType = [System.IO.Path].GetMethod('GetRelativePath', [Type[]]@([string], [string]))
    if ($null -ne $pathType) {
        return [System.IO.Path]::GetRelativePath($BasePath, $TargetPath)
    }

    $baseFull = [System.IO.Path]::GetFullPath($BasePath)
    $targetFull = [System.IO.Path]::GetFullPath($TargetPath)

    $baseUri = New-Object System.Uri(($baseFull.TrimEnd('\') + '\'))
    $targetUri = New-Object System.Uri(($targetFull.TrimEnd('\') + '\'))
    $relativeUri = $baseUri.MakeRelativeUri($targetUri)
    $relativePath = [System.Uri]::UnescapeDataString($relativeUri.ToString()).Replace('/', '\').TrimEnd('\')
    if ([string]::IsNullOrWhiteSpace($relativePath)) { return '.' }
    return $relativePath
}
function New-ShortId([string]$Prefix, [string]$Text) {
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
    $sha1 = [System.Security.Cryptography.SHA1]::Create()
    try {
        $hashBytes = $sha1.ComputeHash($bytes)
    }
    finally {
        $sha1.Dispose()
    }
    $hashHex = -join ($hashBytes | ForEach-Object { $_.ToString('x2') })
    return ($Prefix + '_' + $hashHex.Substring(0, 16))
}

$productDir = Join-Path $ProjectRoot (Join-Path 'Products' $ProductId)
$configPath = Join-Path $productDir 'Product.json'
$manifestPath = Join-Path $productDir 'Files.csv'
$generatedDir = Join-Path $ProjectRoot 'Generated'

if (-not (Test-Path -LiteralPath $configPath)) {
    throw "Missing product config: $configPath"
}
if (-not (Test-Path -LiteralPath $manifestPath)) {
    throw "Missing product manifest: $manifestPath"
}
if (-not (Test-Path -LiteralPath $generatedDir)) {
    New-Item -ItemType Directory -Path $generatedDir | Out-Null
}

$config = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
$rows = Import-Csv -LiteralPath $manifestPath
$productDisplayName = '{0} ({1} version)' -f $config.ProductBaseName, $config.InstallType

$productConfigLines = @(
    '<?xml version="1.0" encoding="utf-8"?>',
    '<Include>',
    ('  <?define ProductId = "' + (Escape-Xml $config.ProductId) + '" ?>'),
    ('  <?define Manufacturer = "' + (Escape-Xml $config.Manufacturer) + '" ?>'),
    ('  <?define ProductBaseName = "' + (Escape-Xml $config.ProductBaseName) + '" ?>'),
    ('  <?define InstallType = "' + (Escape-Xml $config.InstallType) + '" ?>'),
    ('  <?define ProductVersion = "' + (Escape-Xml $config.ProductVersion) + '" ?>'),
    ('  <?define UpgradeCode = "' + (Escape-Xml $config.UpgradeCode) + '" ?>'),
    ('  <?define ProductCode = "' + (Escape-Xml $config.ProductCode) + '" ?>'),
    ('  <?define ProductDisplayName = "' + (Escape-Xml $productDisplayName) + '" ?>'),
    ('  <?define StartupAddinFile = "' + (Escape-Xml $config.StartupAddinFile) + '" ?>'),
    ('  <?define StartupAddinSource = "' + (Escape-Xml $config.StartupAddinSource) + '" ?>'),
    ('  <?define ManualInstallUrl = "' + (Escape-Xml $config.ManualInstallUrl) + '" ?>'),
    ('  <?define HelpUrl = "' + (Escape-Xml $config.HelpUrl) + '" ?>'),
    ('  <?define ProductRegKey = "' + (Escape-Xml $config.ProductRegKey) + '" ?>'),
    ('  <?define SupportContact = "' + (Escape-Xml $config.SupportContact) + '" ?>'),
    ('  <?define Comments = "' + (Escape-Xml $config.Comments) + '" ?>'),
    '</Include>'
)
Set-Content -LiteralPath (Join-Path $generatedDir 'ProductConfig.generated.wxi') -Value ($productConfigLines -join "`r`n") -Encoding UTF8

$licensePath = switch ($config.InstallType.ToString().ToLowerInvariant()) {
    'free'   { 'Shared\Agreements\FreewareAgreement.rtf' }
    'custom' { 'Shared\Agreements\CustomProgrammingAgreement.rtf' }
    default  { 'Shared\Agreements\LicenseAgreement.rtf' }
}
$licenseLines = @(
    '<?xml version="1.0" encoding="utf-8"?>',
    '<Include>',
    ('  <?define WixUILicenseRtf = "' + (Escape-Xml $licensePath) + '" ?>'),
    '</Include>'
)
Set-Content -LiteralPath (Join-Path $generatedDir 'LicenseConfig.generated.wxi') -Value ($licenseLines -join "`r`n") -Encoding UTF8

$bucketRoots = @{
    'Agreements'             = Join-Path $ProjectRoot 'Shared\Agreements'
    'Common Files'           = Join-Path $ProjectRoot 'Shared\Common Files'
    'Excel Licensed Files'   = Join-Path $ProjectRoot 'Shared\Excel Licensed Files'
    'Excel Evaluation Files' = Join-Path $ProjectRoot 'Shared\Excel Evaluation Files'
    'Excel Custom Files'     = Join-Path $ProjectRoot 'Shared\Excel Custom Files'
    'Help Files'             = Join-Path $ProjectRoot 'Shared\Help Files'
    'Exercise Files'         = Join-Path $ProjectRoot 'Shared\Exercise Files'
    'Product Local Files'    = Join-Path $productDir 'Local Files'
}

$dirMeta = @{}
$dirChildren = @{}
$dirComponents = @{}
$rootComponents = New-Object System.Collections.Generic.List[string]
$componentRefs = New-Object System.Collections.Generic.List[string]
$fileIndex = 0

foreach ($row in $rows) {
    $bucket = $row.SourceBucket.Trim()
    if (-not $bucketRoots.ContainsKey($bucket)) {
        throw "Unknown SourceBucket '$bucket'."
    }

    $bucketRoot = $bucketRoots[$bucket]
    if (-not (Test-Path -LiteralPath $bucketRoot)) {
        throw "Bucket root does not exist: $bucketRoot"
    }

    $sourcePath = $row.SourcePath.Trim()
    $destSubdir = ''
    if ($null -ne $row.DestSubdir) { $destSubdir = $row.DestSubdir.Trim().Trim('\','/') }
    $recurse = To-Bool $row.Recurse
    $preserveTree = To-Bool $row.PreserveTree

    $sourceSpec = Join-Path $bucketRoot $sourcePath
    $isWildcard = $sourcePath.Contains('*') -or $sourcePath.Contains('?')
    $files = @()
    $baseDirectory = ''

    if ($isWildcard) {
        $files = @(Get-ChildItem -Path $sourceSpec -File -Recurse:$recurse | Sort-Object FullName)
        $baseDirectory = Split-Path -Path $sourceSpec -Parent
    }
    elseif (Test-Path -LiteralPath $sourceSpec -PathType Leaf) {
        $files = @((Get-Item -LiteralPath $sourceSpec))
        $baseDirectory = Split-Path -Path $sourceSpec -Parent
    }
    elseif (Test-Path -LiteralPath $sourceSpec -PathType Container) {
        $files = @(Get-ChildItem -LiteralPath $sourceSpec -File -Recurse:$recurse | Sort-Object FullName)
        $baseDirectory = $sourceSpec
    }
    else {
        throw "Manifest row points to a missing file or folder: $sourceSpec"
    }

    if ($files.Count -eq 0) {
        throw "Manifest row did not resolve any files: $bucket / $sourcePath"
    }

    foreach ($file in $files) {
        $targetSubdir = $destSubdir
        if ($preserveTree) {
            $relativeParent = Get-RelativePathSafe -BasePath $baseDirectory -TargetPath $file.DirectoryName
            if ($relativeParent -eq '.') { $relativeParent = '' }
            $relativeParent = $relativeParent.Replace('/', '\').Trim('\')
            if (-not [string]::IsNullOrWhiteSpace($relativeParent)) {
                if ([string]::IsNullOrWhiteSpace($targetSubdir)) {
                    $targetSubdir = $relativeParent
                }
                else {
                    $targetSubdir = ($targetSubdir + '\' + $relativeParent).Trim('\')
                }
            }
        }

        $directoryId = 'INSTALLFOLDER'
        if (-not [string]::IsNullOrWhiteSpace($targetSubdir)) {
            $pathParts = $targetSubdir.Split('\') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
            $builtPath = ''
            foreach ($part in $pathParts) {
                if ([string]::IsNullOrWhiteSpace($builtPath)) { $builtPath = $part } else { $builtPath = $builtPath + '\' + $part }
                if (-not $dirMeta.ContainsKey($builtPath)) {
                    $dirId = New-ShortId -Prefix 'dir' -Text $builtPath
                    $dirMeta[$builtPath] = @{ Id = $dirId; Name = $part }
                    $parentPath = Split-Path -Path $builtPath -Parent
                    if ([string]::IsNullOrWhiteSpace($parentPath)) { $parentPath = '__ROOT__' }
                    if (-not $dirChildren.ContainsKey($parentPath)) {
                        $dirChildren[$parentPath] = New-Object System.Collections.Generic.List[string]
                    }
                    $null = $dirChildren[$parentPath].Add($builtPath)
                }
            }
            $directoryId = $dirMeta[$targetSubdir].Id
        }

        $componentId = New-ShortId -Prefix 'cmp' -Text ($file.FullName + '|' + $targetSubdir + '|' + $fileIndex)
        $fileId = New-ShortId -Prefix 'fil' -Text ($file.FullName + '|' + $fileIndex)
        $componentGuid = New-StableGuidFromText ($ProductId + '|' + $file.FullName.Replace('/','\') + '|' + $targetSubdir)
        $snippetLines = @(
            ('<Component Id="' + $componentId + '" Guid="' + $componentGuid + '">'),
            ('  <File Id="' + $fileId + '" KeyPath="no" Name="' + (Escape-Xml $file.Name) + '" Source="' + (Escape-Xml ($file.FullName.Replace('/','\'))) + '" />'),
            ('  <RegistryValue Root="HKCU" Key="Software\AddInsMsiMaster\Components\' + (Escape-Xml $ProductId) + '" Name="' + $componentId + '" Type="integer" Value="1" KeyPath="yes" />'),
            '</Component>'
        )

        $snippet = $snippetLines -join "`r`n"
        
        if ($directoryId -eq 'INSTALLFOLDER') {
            $null = $rootComponents.Add($snippet)
        }
        else {
            if (-not $dirComponents.ContainsKey($directoryId)) {
                $dirComponents[$directoryId] = New-Object System.Collections.Generic.List[string]
            }
            $null = $dirComponents[$directoryId].Add($snippet)
        }

        $null = $componentRefs.Add($componentId)
        $fileIndex++
    }
}

function Render-Directory([string]$Path, [int]$Indent) {
    $lines = New-Object System.Collections.Generic.List[string]
    $prefix = ' ' * $Indent
    $meta = $dirMeta[$Path]
    $null = $lines.Add($prefix + '<Directory Id="' + $meta.Id + '" Name="' + (Escape-Xml $meta.Name) + '">')

    $cleanupComponentId = New-ShortId -Prefix 'cmpdir' -Text $Path
    $cleanupComponentGuid = New-StableGuidFromText ($ProductId + '|DIR|' + $Path)
    $null = $componentRefs.Add($cleanupComponentId)
    $cleanupLines = @(
        ('<Component Id="' + $cleanupComponentId + '" Guid="' + $cleanupComponentGuid + '">'),
        ('  <RegistryValue Root="HKCU" Key="Software\AddInsMsiMaster\Directories' + (Escape-Xml $ProductId) + '" Name="' + $cleanupComponentId + '" Type="integer" Value="1" KeyPath="yes" />'),
        ('  <RemoveFolder Id="rm_' + $meta.Id + '" On="uninstall" />'),
        '</Component>'
    )
    foreach ($line in $cleanupLines) {
        $null = $lines.Add($prefix + '  ' + $line)
    }

    if ($dirComponents.ContainsKey($meta.Id)) {
        foreach ($snippet in $dirComponents[$meta.Id]) {
            foreach ($line in ($snippet -split "`r?`n")) {
                $null = $lines.Add($prefix + '  ' + $line)
            }
        }
    }

    if ($dirChildren.ContainsKey($Path)) {
        foreach ($child in ($dirChildren[$Path] | Sort-Object)) {
            foreach ($line in (Render-Directory -Path $child -Indent ($Indent + 2))) {
                $null = $lines.Add($line)
            }
        }
    }

    $null = $lines.Add($prefix + '</Directory>')
    return $lines
}

$outputLines = New-Object System.Collections.Generic.List[string]
$null = $outputLines.Add('<?xml version="1.0" encoding="UTF-8"?>')
$null = $outputLines.Add('<Wix xmlns="http://schemas.microsoft.com/wix/2006/wi">')
$null = $outputLines.Add('  <Fragment>')
$null = $outputLines.Add('    <DirectoryRef Id="INSTALLFOLDER">')

foreach ($snippet in $rootComponents) {
    foreach ($line in ($snippet -split "`r?`n")) {
        $null = $outputLines.Add('      ' + $line)
    }
}

if ($dirChildren.ContainsKey('__ROOT__')) {
    foreach ($child in ($dirChildren['__ROOT__'] | Sort-Object)) {
        foreach ($line in (Render-Directory -Path $child -Indent 6)) {
            $null = $outputLines.Add($line)
        }
    }
}

$null = $outputLines.Add('    </DirectoryRef>')
$null = $outputLines.Add('  </Fragment>')
$null = $outputLines.Add('  <Fragment>')
$null = $outputLines.Add('    <ComponentGroup Id="CG_ProductFiles">')
foreach ($componentId in ($componentRefs | Sort-Object -Unique)) {
    $null = $outputLines.Add('      <ComponentRef Id="' + $componentId + '" />')
}
$null = $outputLines.Add('    </ComponentGroup>')
$null = $outputLines.Add('  </Fragment>')
$null = $outputLines.Add('</Wix>')

Set-Content -LiteralPath (Join-Path $generatedDir 'ProductFiles.generated.wxs') -Value ($outputLines -join "`r`n") -Encoding UTF8
Write-Host "Generated WiX artifacts for product: $ProductId"
