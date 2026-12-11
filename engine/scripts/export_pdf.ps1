<#
.SYNOPSIS
  Export a Word document to PDF through Microsoft Word COM automation.

.DESCRIPTION
  Opens the document read-only and hidden, refreshes fields (main story,
  headers, footers and tables of contents so PAGE / NUMPAGES / TOC results are
  current), computes the page count and exports a PDF with
  ExportAsFixedFormat(ExportFormat = wdExportFormatPDF).

  The script prints exactly one JSON object on stdout (pure ASCII: every
  non-ASCII character is emitted as a JSON \uXXXX escape, so the output
  survives any console code page) and exits with 1 when ok is false.

  Only WINWORD processes that did not exist when the script started are
  considered for cleanup.  An automation instance is force-killed only when
  its command line contains "/Automation"; anything else is reported through
  "leftoverPids" and left alone so a user's own Word is never killed.

.PARAMETER DocxPath
  Absolute path of the source .docx file.  The file is never modified.

.PARAMETER PdfPath
  Absolute path of the PDF to write.  Parent directories are created.

.PARAMETER TimeoutSeconds
  Advisory only: Word COM calls are synchronous and cannot be interrupted from
  inside this script.  The Python caller enforces the real timeout by killing
  this process tree, which also terminates the automation Word instance.
#>
param(
  [Parameter(Mandatory = $true)][string]$DocxPath,
  [Parameter(Mandatory = $true)][string]$PdfPath,
  [int]$TimeoutSeconds = 180
)

$ErrorActionPreference = 'Stop'

# Windows PowerShell 5.1 encodes redirected stdout with the console code page.
# Use UTF-8 anyway and make the JSON itself pure ASCII below, so decoding is
# never ambiguous.
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch {}
try { $OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch {}

$exitCode = 0
$payload = $null
$wordApp = $null
$document = $null
$beforePids = @()
$leftoverPids = @()

function ConvertTo-AsciiJson([object]$value) {
  $json = $value | ConvertTo-Json -Depth 10 -Compress
  if ([string]::IsNullOrWhiteSpace($json)) { throw 'the result could not be serialised as JSON' }
  return [regex]::Replace($json, '[^\x00-\x7F]', { param($character) '\u{0:x4}' -f [int][char]$character.Value })
}

try {
  $beforePids = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

  if (-not (Test-Path -LiteralPath $DocxPath -PathType Leaf)) {
    throw ('document not found: ' + $DocxPath)
  }
  $docxFull = (Resolve-Path -LiteralPath $DocxPath).ProviderPath
  $pdfFull = [System.IO.Path]::GetFullPath($PdfPath)
  if ([string]::Equals($docxFull, $pdfFull, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw 'refusing to export the PDF over the source document'
  }

  $pdfDirectory = [System.IO.Path]::GetDirectoryName($pdfFull)
  if ([string]::IsNullOrWhiteSpace($pdfDirectory)) { $pdfDirectory = (Get-Location).ProviderPath }
  if (-not (Test-Path -LiteralPath $pdfDirectory -PathType Container)) {
    New-Item -ItemType Directory -Force -Path $pdfDirectory | Out-Null
  }
  if (Test-Path -LiteralPath $pdfFull -PathType Leaf) {
    Remove-Item -LiteralPath $pdfFull -Force
  }

  $wordApp = New-Object -ComObject Word.Application
  $wordApp.Visible = $false
  $wordApp.DisplayAlerts = 0
  try { $wordApp.ScreenUpdating = $false } catch {}
  try { $wordApp.AutomationSecurity = 3 } catch {}
  try { $wordApp.Options.SaveNormalPrompt = $false } catch {}
  try { $wordApp.Options.UpdateLinksAtOpen = $false } catch {}
  try { $wordApp.Options.ConfirmConversions = $false } catch {}

  $document = $wordApp.Documents.Open(
    $docxFull, $false, $true, $false, '', '', $true, '', '', 0, 1033, $false, $true, $false
  )

  # Refresh field results so page numbers, NUMPAGES and TOC entries are right
  # in the exported PDF (the .docx itself is opened read-only and never saved).
  try { $document.Fields.Update() | Out-Null } catch {}
  try {
    foreach ($tableOfContents in @($document.TablesOfContents)) {
      try { $tableOfContents.Update() | Out-Null } catch {}
    }
  } catch {}
  try {
    foreach ($section in $document.Sections) {
      try {
        foreach ($footer in $section.Footers) {
          try { $footer.Range.Fields.Update() | Out-Null } catch {}
        }
      } catch {}
      try {
        foreach ($header in $section.Headers) {
          try { $header.Range.Fields.Update() | Out-Null } catch {}
        }
      } catch {}
    }
  } catch {}
  try { $document.Repaginate() } catch {}

  $pageCount = 0
  try { $pageCount = [int]$document.ComputeStatistics(2) } catch { $pageCount = 0 }

  $document.ExportAsFixedFormat(
    $pdfFull, 17, $false, 0, 0, 1, 1, 0, $true, $true, 0, $true, $true, $false
  )

  if (-not (Test-Path -LiteralPath $pdfFull -PathType Leaf)) {
    throw 'Word reported success but produced no PDF file'
  }
  $pdfSize = [int64](Get-Item -LiteralPath $pdfFull).Length
  if ($pdfSize -le 0) { throw 'Word produced an empty PDF file' }

  $payload = [ordered]@{
    ok             = $true
    engine         = 'word'
    pdf            = $pdfFull
    wordPages      = [int]$pageCount
    bytes          = [int64]$pdfSize
    timeoutSeconds = [int]$TimeoutSeconds
  }
} catch {
  $exitCode = 1
  $payload = [ordered]@{
    ok        = $false
    engine    = 'word'
    error     = [string]$_.Exception.Message
    errorType = [string]$_.Exception.GetType().FullName
  }
} finally {
  if ($null -ne $document) {
    try { $document.Close(0) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($document) } catch {}
    $document = $null
  }
  if ($null -ne $wordApp) {
    try { $wordApp.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wordApp) } catch {}
    $wordApp = $null
  }
  try { [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers() } catch {}

  # Clean up only automation Word instances created during this run.  Never
  # touch a Word instance that already existed before we started.
  try {
    $afterPids = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $newPids = @($afterPids | Where-Object { $beforePids -notcontains $_ })
    if ($newPids.Count -gt 0) {
      $deadline = [datetime]::UtcNow.AddSeconds(3)
      do {
        Start-Sleep -Milliseconds 200
        $newPids = @($newPids | Where-Object { $null -ne (Get-Process -Id $_ -ErrorAction SilentlyContinue) })
      } while ($newPids.Count -gt 0 -and [datetime]::UtcNow -lt $deadline)

      foreach ($wordProcessId in $newPids) {
        $isAutomation = $false
        try {
          $processInfo = Get-CimInstance -ClassName Win32_Process -Filter ('ProcessId={0}' -f [int]$wordProcessId) -ErrorAction Stop
          if ($null -ne $processInfo -and [string]$processInfo.CommandLine -match '/Automation') {
            $isAutomation = $true
          }
        } catch {
          # Command line unknown: never kill an unidentified process.
          $isAutomation = $false
        }
        if ($isAutomation) {
          try { $null = & taskkill.exe /F /T /PID ([int]$wordProcessId) 2>&1 } catch {}
          Start-Sleep -Milliseconds 100
          if ($null -ne (Get-Process -Id $wordProcessId -ErrorAction SilentlyContinue)) {
            $leftoverPids += [int]$wordProcessId
          }
        } else {
          $leftoverPids += [int]$wordProcessId
        }
      }
    }
  } catch {}
}

if ($null -eq $payload) {
  $payload = [ordered]@{ ok = $false; engine = 'word'; error = 'Word export failed for an unknown reason' }
  $exitCode = 1
}
if ($leftoverPids.Count -gt 0) {
  try { $payload['leftoverPids'] = @($leftoverPids) } catch {}
}

try {
  $jsonLine = ConvertTo-AsciiJson $payload
} catch {
  $jsonLine = '{"ok":false,"engine":"word","error":"the Word export result could not be serialised"}'
  $exitCode = 1
}
[Console]::Out.WriteLine($jsonLine)
exit $exitCode
