# AddInsMsiMaster

This is the centralized WiX project for building multiple MSI installers from one master project.

## Main folders

- `Shared\Agreements` - RTF agreements used by the WiX license dialog
- `Shared\Common Files` - shared Excel/common files
- `Shared\Excel Licensed Files` - licensed product source files
- `Shared\Excel Evaluation Files` - evaluation product source files
- `Shared\Excel Custom Files` - custom product source files
- `Shared\Help Files` - shared help files
- `Shared\Exercise Files` - shared exercise files
- `Products\<ProductId>` - product config + file list + optional local-only files
- `Generated` - WiX fragments regenerated before each build

## Quickest build

Open **PowerShell or Command Prompt in the project folder** and run:

`Build-Product.cmd AddressAssistant_Licensed`

That command will:
- select the product
- regenerate the WiX files locally
- build the MSI

## Creating a new product

1. Copy `Products\_Template` to `Products\YourProductId`
2. Edit `Product.json`
3. Edit `Files.csv`
4. Put the needed source files into the correct `Shared\...` folders
5. Open **PowerShell or Command Prompt in the project folder** and run:
   `Build-Product.cmd YourProductId`

## Visual Studio workflow

If you want to build in Visual Studio:

1. Run `Set-CurrentProduct.cmd YourProductId` once
2. Open `AddInsMsiMaster.wixproj` in Visual Studio
3. Build normally

## Optional manual refresh

`Generate-WixArtifacts.cmd YourProductId`

Use that only if you want to regenerate the generated WiX files without doing a full build.

## Files.csv format

Columns:
- `SourceBucket`
- `SourcePath`
- `DestSubdir`
- `Recurse`
- `PreserveTree`
- `Notes`

### Supported SourceBucket values
- `Common Files`
- `Excel Licensed Files`
- `Excel Evaluation Files`
- `Excel Custom Files`
- `Help Files`
- `Exercise Files`
- `Product Local Files`

### Example rows

`Common Files,Add-In Mgr.xlam,,FALSE,FALSE,Shared startup file`

`Excel Licensed Files,menu images,menu-images,TRUE,TRUE,Folder example`

`Help Files,Address Assistant,Help,TRUE,TRUE,Preserve full tree`
