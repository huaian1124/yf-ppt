param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$SdkDll
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName WindowsBase
[void][Reflection.Assembly]::LoadFrom((Resolve-Path -LiteralPath $SdkDll).Path)
$document = [DocumentFormat.OpenXml.Packaging.PresentationDocument]::Open(
    (Resolve-Path -LiteralPath $Pptx).Path, $false
)
try {
    $validator = [DocumentFormat.OpenXml.Validation.OpenXmlValidator]::new(
        [DocumentFormat.OpenXml.FileFormatVersions]::Office2021
    )
    $failures = @($validator.Validate($document))
    foreach ($failure in $failures) {
        [Console]::WriteLine(("{0} {1} {2} {3}" -f $failure.Part.Uri, $failure.Path.XPath,
                              $failure.Id, $failure.Description))
    }
    if ($failures.Count) { exit 1 }
    [Console]::WriteLine("Office 2021: 0 validation errors")
} finally {
    $document.Dispose()
}
