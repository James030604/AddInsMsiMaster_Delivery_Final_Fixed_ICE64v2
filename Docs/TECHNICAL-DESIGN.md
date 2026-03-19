# Technical design: centralized WiX architecture

## Goal
Replace the clone-the-whole-template workflow with a single master WiX project that builds many products from centralized folders and per-product manifests.

## Shared source buckets
- Shared\Agreements
- Shared\Common Files
- Shared\Excel Licensed Files
- Shared\Excel Evaluation Files
- Shared\Excel Custom Files
- Shared\Help Files
- Shared\Exercise Files

## Per-product folders
- Products\<ProductId>\Product.json
- Products\<ProductId>\Files.csv
- Products\<ProductId>\Local Files (optional)

## Generated layer
Before build, PowerShell generates:
- ProductConfig.generated.wxi
- LicenseConfig.generated.wxi
- ProductFiles.generated.wxs

## Manifest philosophy
The manifest is intentionally close to Inno's [Files] mindset:
- choose a source bucket
- point to a file, folder, or wildcard
- decide destination subfolder
- choose recursion if needed
- choose whether to preserve source tree
