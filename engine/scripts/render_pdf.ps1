<#
.SYNOPSIS
  Render pages of a PDF to PNG with the Windows.Data.Pdf WinRT API.

.DESCRIPTION
  Uses Windows.Data.Pdf (the same PDF renderer as the Edge/Reader engine) so no
  external dependency is required on Windows 10/11 and CJK text renders
  correctly.  Two modes:

    -InfoOnly   print {"ok":true,"pageCount":N} and render nothing.
    (default)   render the selected pages to page-NNN.png inside -OutDir.

  -Pages accepts a 1-based subset; missing pages are ignored.  An empty or
  missing -Pages renders every page.  -Width is clamped to 200..3000.

  The script prints exactly one JSON object on stdout (pure ASCII: non-ASCII
  characters are emitted as JSON \uXXXX escapes) and exits with 1 on failure.

.PARAMETER PdfPath
  Absolute path of the PDF file to read.

.PARAMETER OutDir
  Directory for the generated PNG files.  Required unless -InfoOnly is used.

.PARAMETER Width
  Destination width of each rendered page in pixels (200..3000, default 1240).

.PARAMETER Pages
  Optional comma/space separated 1-based page numbers to render, e.g.
  -Pages 1,3,5.  Values outside 1..pageCount are ignored.

.PARAMETER InfoOnly
  Only read the page count; do not render.
#>
param(
  [Parameter(Mandatory = $true)][string]$PdfPath,
  [string]$OutDir = '',
  [int]$Width = 1240,
  [string]$Pages = '',
  [switch]$InfoOnly
)

$ErrorActionPreference = 'Stop'

# Windows PowerShell 5.1 encodes redirected stdout with the console code page.
# Use UTF-8 and emit pure-ASCII JSON so the output decodes unambiguously.
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch {}
try { $OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch {}

$exitCode = 0
$payload = $null
$pdfDocument = $null

function Await($operation, $resultType) {
  $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
  })[0]
  $generic = $asTask.MakeGenericMethod($resultType)
  $task = $generic.Invoke($null, @($operation))
  $task.Wait(-1) | Out-Null
  return $task.Result
}

function AwaitAction($operation) {
  $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
  })[0]
  $task = $asTask.Invoke($null, @($operation))
  $task.Wait(-1) | Out-Null
}

function ConvertTo-AsciiJson([object]$value) {
  $json = $value | ConvertTo-Json -Depth 10 -Compress
  if ([string]::IsNullOrWhiteSpace($json)) { throw 'the result could not be serialised as JSON' }
  return [regex]::Replace($json, '[^\x00-\x7F]', { param($character) '\u{0:x4}' -f [int][char]$character.Value })
}

try {
  if (-not (Test-Path -LiteralPath $PdfPath -PathType Leaf)) {
    throw ('PDF not found: ' + $PdfPath)
  }
  $pdfFull = (Resolve-Path -LiteralPath $PdfPath).ProviderPath
  if ($Width -lt 200) { $Width = 200 }
  if ($Width -gt 3000) { $Width = 3000 }

  Add-Type -AssemblyName System.Runtime.WindowsRuntime
  [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime] | Out-Null
  [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
  [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime] | Out-Null
  [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime] | Out-Null
  [Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType = WindowsRuntime] | Out-Null

  $storageFile = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdfFull)) ([Windows.Storage.StorageFile])
  $pdfDocument = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($storageFile)) ([Windows.Data.Pdf.PdfDocument])
  if ($null -eq $pdfDocument) { throw 'the PDF could not be opened by the Windows PDF renderer' }
  $pageCount = [int]$pdfDocument.PageCount
  if ($pageCount -lt 1) { throw 'the PDF does not contain any pages' }

  if ($InfoOnly) {
    $payload = [ordered]@{ ok = $true; pageCount = $pageCount }
  } else {
    if ([string]::IsNullOrWhiteSpace($OutDir)) {
      throw 'OutDir is required unless -InfoOnly is used'
    }
    $outFull = [System.IO.Path]::GetFullPath($OutDir)
    if (-not (Test-Path -LiteralPath $outFull -PathType Container)) {
      New-Item -ItemType Directory -Force -Path $outFull | Out-Null
    }

    $selectedPages = @()
    $pageTokens = @()
    if (-not [string]::IsNullOrWhiteSpace($Pages)) {
      $pageTokens = @($Pages -split '[,;\s]+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    }
    if ($pageTokens.Count -gt 0) {
      foreach ($token in $pageTokens) {
        $parsedPage = 0
        if ([int]::TryParse([string]$token, [ref]$parsedPage)) {
          if ($parsedPage -ge 1 -and $parsedPage -le $pageCount) { $selectedPages += $parsedPage }
        }
      }
    } else {
      $selectedPages = @(1..$pageCount)
    }

    $rendered = @()
    foreach ($pageNumber in $selectedPages) {
      $imageBytes = $null
      for ($attempt = 1; $attempt -le 2; $attempt++) {
        $imageBytes = $null
        $renderPage = $null
        $stream = $null
        try {
          $renderPage = $pdfDocument.GetPage([uint32]($pageNumber - 1))
          $options = [Windows.Data.Pdf.PdfPageRenderOptions]::new()
          $options.DestinationWidth = [uint32]$Width
          $stream = [Windows.Storage.Streams.InMemoryRandomAccessStream]::new()
          AwaitAction ($renderPage.RenderToStreamAsync($stream, $options))
          $size = [int]$stream.Size
          if ($size -le 0) { throw ('the renderer returned an empty image for page ' + $pageNumber) }
          try { $stream.Seek(0) } catch {}
          $reader = [Windows.Storage.Streams.DataReader]::new($stream)
          try {
            $null = Await ($reader.LoadAsync([uint32]$size)) ([uint32])
            $buffer = [byte[]]::new($size)
            $reader.ReadBytes($buffer)
            $imageBytes = $buffer
          } finally {
            try { $reader.Dispose() } catch {}
          }
        } catch {
          if ($attempt -ge 2) { throw }
        } finally {
          if ($null -ne $stream) { try { $stream.Dispose() } catch {} }
          if ($null -ne $renderPage) { try { $renderPage.Dispose() } catch {} }
        }
        if ($null -ne $imageBytes -and $imageBytes.Length -gt 1024) { break }
        if ($attempt -lt 2) { Start-Sleep -Milliseconds 150 }
      }
      if ($null -eq $imageBytes -or $imageBytes.Length -le 1024) {
        throw ('page ' + $pageNumber + ' produced an empty image')
      }
      $outPath = Join-Path $outFull ('page-{0:D3}.png' -f $pageNumber)
      [System.IO.File]::WriteAllBytes($outPath, $imageBytes)
      $rendered += [pscustomobject]@{ page = [int]$pageNumber; bytes = [int]$imageBytes.Length; path = $outPath }
    }

    $payload = [ordered]@{
      ok        = $true
      pageCount = $pageCount
      width     = $Width
      outDir    = $outFull
      pages     = @($rendered)
    }
  }
} catch {
  $exitCode = 1
  $payload = [ordered]@{
    ok        = $false
    error     = [string]$_.Exception.Message
    errorType = [string]$_.Exception.GetType().FullName
  }
} finally {
  if ($null -ne $pdfDocument) { try { $pdfDocument.Dispose() } catch {} }
  $pdfDocument = $null
}

if ($null -eq $payload) {
  $payload = [ordered]@{ ok = $false; error = 'PDF rendering failed for an unknown reason' }
  $exitCode = 1
}

try {
  $jsonLine = ConvertTo-AsciiJson $payload
} catch {
  $jsonLine = '{"ok":false,"error":"the PDF rendering result could not be serialised"}'
  $exitCode = 1
}
[Console]::Out.WriteLine($jsonLine)
exit $exitCode
