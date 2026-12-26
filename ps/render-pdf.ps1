#requires -Version 5.1
# DeskCap PDF page renderer. Uses the PDF rasterizer built into Windows
# (Windows.Data.Pdf) so visual review needs no extra runtime or npm package.
# Writes PNG files to -OutDir and prints one JSON object on stdout.
# ASCII-only on purpose: Windows PowerShell 5.1 misparses BOM-less UTF-8 source.
param(
    [Parameter(Mandatory = $true)][string]$PdfPath,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [string]$Pages = '',
    [int]$StartPage = 1,
    [int]$MaxPages = 4,
    [int]$Width = 1200
)
$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8

try {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
    [Windows.Storage.StorageFolder, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
    [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime] | Out-Null
    [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime] | Out-Null

    $asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
            $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
        })[0]
    $asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
            $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
        })[0]
    if ($null -eq $asTaskGeneric -or $null -eq $asTaskAction) { throw 'WinRT AsTask helpers were not found.' }

    function Await-Result($operation, [Type]$resultType) {
        $task = $asTaskGeneric.MakeGenericMethod($resultType).Invoke($null, @($operation))
        return $task.GetAwaiter().GetResult()
    }
    function Await-Done($action) {
        $task = $asTaskAction.Invoke($null, @($action))
        [void]$task.GetAwaiter().GetResult()
    }

    if (-not (Test-Path -LiteralPath $PdfPath -PathType Leaf)) { throw ('PDF file not found: ' + $PdfPath) }
    if ($Width -lt 200 -or $Width -gt 3000) { throw 'Width must be between 200 and 3000 pixels.' }
    if (-not (Test-Path -LiteralPath $OutDir)) { [void](New-Item -ItemType Directory -Force -Path $OutDir) }
    $file = Await-Result ([Windows.Storage.StorageFile]::GetFileFromPathAsync($PdfPath)) ([Windows.Storage.StorageFile])
    $doc = Await-Result ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $folder = Await-Result ([Windows.Storage.StorageFolder]::GetFolderFromPathAsync($OutDir)) ([Windows.Storage.StorageFolder])
    $pageCount = [int]$doc.PageCount

    $pageNumbers = New-Object System.Collections.ArrayList
    if ($Pages -ne '') {
        foreach ($part in ($Pages -split ',')) {
            $n = 0
            if (-not [int]::TryParse($part.Trim(), [ref]$n)) { throw ('Invalid page number: ' + $part) }
            [void]$pageNumbers.Add($n)
        }
    } else {
        if ($StartPage -lt 1) { throw 'StartPage must be at least 1.' }
        if ($MaxPages -lt 1) { throw 'MaxPages must be at least 1.' }
        if ($StartPage -gt $pageCount) { throw ('start_page ' + $StartPage + ' is outside the document (1..' + $pageCount + ').') }
        $last = [Math]::Min($pageCount, $StartPage + $MaxPages - 1)
        for ($n = $StartPage; $n -le $last; $n++) { [void]$pageNumbers.Add($n) }
    }
    if ($pageNumbers.Count -eq 0) { throw 'No pages requested.' }
    $rendered = New-Object System.Collections.ArrayList

    foreach ($pageNum in $pageNumbers) {
        if ($pageNum -lt 1 -or $pageNum -gt $pageCount) {
            throw ('Requested page ' + $pageNum + ' is outside the document (1..' + $pageCount + ').')
        }
        $page = $doc.GetPage([uint32]($pageNum - 1))
        try {
            $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
            $srcW = [double]$page.Size.Width
            $srcH = [double]$page.Size.Height
            if ($srcW -le 0 -or $srcH -le 0) { throw 'PDF page reports a zero size.' }
            $opts.DestinationWidth = [uint32]$Width
            $opts.DestinationHeight = [uint32][Math]::Max(1, [Math]::Round($Width * ($srcH / $srcW)))
            $pngName = ('page-{0:D3}.png' -f $pageNum)
            $outFile = Await-Result ($folder.CreateFileAsync($pngName, [Windows.Storage.CreationCollisionOption]::ReplaceExisting)) ([Windows.Storage.StorageFile])
            $stream = Await-Result ($outFile.OpenAsync([Windows.Storage.FileAccessMode]::ReadWrite)) ([Windows.Storage.Streams.IRandomAccessStream])
            try {
                Await-Done ($page.RenderToStreamAsync($stream, $opts))
                [void](Await-Result ($stream.FlushAsync()) ([bool]))
                $size = [long]$stream.Size
            } finally {
                $stream.Dispose()
            }
            $outPath = Join-Path $OutDir $pngName
            [void]$rendered.Add([ordered]@{
                    page = $pageNum
                    width = [int]$opts.DestinationWidth
                    height = [int]$opts.DestinationHeight
                    source_width = [Math]::Round($srcW, 2)
                    source_height = [Math]::Round($srcH, 2)
                    bytes = $size
                    path = $outPath
                })
        } finally {
            $page.Dispose()
        }
    }

    $result = [ordered]@{
        ok = $true
        page_count = $pageCount
        rendered_pages = $rendered
    }
    [Console]::Out.WriteLine(($result | ConvertTo-Json -Depth 8 -Compress))
} catch {
    $err = [ordered]@{ ok = $false; error = [string]$_.Exception.Message }
    [Console]::Out.WriteLine(($err | ConvertTo-Json -Depth 4 -Compress))
    exit 1
}
