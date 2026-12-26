# convert.ps1: exports every DOCX in "in" to PDF in "out" with Word. It changes no document.
$ErrorActionPreference = "Stop"
$here = $PSScriptRoot
# Word opens local files without Protected View, so the files are copied to a temporary folder.
Write-Host "Folder: $here"
"started" | Set-Content (Join-Path $here "out\started.txt")
$tmp = Join-Path $env:TEMP ("docx2pdf_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory $tmp | Out-Null
Write-Host "Starting Word (if this takes over a minute, look for a Word window that asks something)..."
$word = New-Object -ComObject Word.Application
$word.Visible = $true
Write-Host "Word $($word.Version) is running."
$word.DisplayAlerts = 0
# A printer passed through from the remote computer can block Word, so Word uses a local one.
# This does not change the default printer of Windows.
$names = @(Get-CimInstance Win32_Printer | ForEach-Object { $_.Name })
Write-Host "Printers: $($names -join '; ')"
$local_printer = $names | Where-Object { $_ -match "Print to PDF|XPS Document Writer" } | Select-Object -First 1
if ($local_printer) {
  Write-Host -NoNewline "Setting Word's printer to $local_printer ... "
  try {
    $setup = $word.Dialogs.Item(97)
    $com = [System.__ComObject]
    $set = [Reflection.BindingFlags]::SetProperty
    $call = [Reflection.BindingFlags]::InvokeMethod
    [void]$com.InvokeMember("Printer", $set, $null, $setup, [object[]]@([string]$local_printer))
    [void]$com.InvokeMember("DoNotSetAsSysDefault", $set, $null, $setup, [object[]]@($true))
    [void]$com.InvokeMember("Execute", $call, $null, $setup, $null)
    Write-Host "ok, now: $($word.ActivePrinter)"
  } catch { Write-Host "not possible: $($_.Exception.Message)" }
}
"Word $($word.Version) build $($word.Build)" | Set-Content (Join-Path $here "out\version.txt")
$files = Get-ChildItem (Join-Path $here "in") -Filter *.docx
$n = 0
try {
  foreach ($f in $files) {
    $n++
    $pdf = Join-Path $here ("out\" + $f.BaseName + ".pdf")
    if (Test-Path $pdf) { continue }
    Write-Host -NoNewline "$n/$($files.Count) $($f.Name) ... "
    $local = Join-Path $tmp $f.Name
    $localPdf = Join-Path $tmp ($f.BaseName + ".pdf")
    try {
      Copy-Item $f.FullName $local
      Write-Host -NoNewline "open "
      $doc = $word.Documents.Open($local, $false, $true, $false)
      Write-Host -NoNewline "export "
      $doc.ExportAsFixedFormat($localPdf, 17)
      if ($f.Name -like "*balloons*") {
        # tracked changes: all three balloon settings of Word, then the user's own again.
        $view = $doc.ActiveWindow.View
        $old = $view.MarkupMode
        foreach ($mode in 0, 1, 2) {
          $view.MarkupMode = $mode
          $extra = Join-Path $tmp ($f.BaseName + "_mode$mode.pdf")
          $doc.ExportAsFixedFormat($extra, 17, $false, 0, 0, 1, 1, 7)
          Copy-Item $extra (Join-Path $here "out")
        }
        $view.MarkupMode = $old
        Write-Host -NoNewline "balloon settings (yours: $old) "
      }
      $doc.Close(0)
      Copy-Item $localPdf $pdf
      Write-Host "ok"
    } catch { Write-Host "FAILED $($f.Name): $_" }
  }
} finally { $word.Quit(0) }
Write-Host "Done."
