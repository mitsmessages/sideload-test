# Fix-GrokDoc2: update ONLY our dev add-in's remembered version inside a .docx
# (targets Id 16869670-... ; never touches official add-ins or other webextensions)
function Fix-GrokDoc2 {
  param([string]$Path, [string]$TargetVersion = '1.0.5.0')
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $zip = [System.IO.Compression.ZipFile]::Open($Path, 'Update')
  try {
    $fixed = $false
    foreach ($entry in @($zip.Entries | Where-Object { $_.FullName -match 'webextension\d*\.xml$' })) {
      $reader = New-Object System.IO.StreamReader($entry.Open())
      $xml = $reader.ReadToEnd(); $reader.Close()
      if ($xml -match '16869670-5328-4f30-8416-0afdfc8f55f9' -and $xml -match 'store="developer"') {
        $new = $xml -replace '(<we:reference id="16869670-5328-4f30-8416-0afdfc8f55f9" version=")[^"]*(")', "`${1}$TargetVersion`${2}"
        if ($new -ne $xml) {
          $entry.Delete()
          $e = $zip.CreateEntry($entry.FullName)
          $w = New-Object System.IO.StreamWriter($e.Open())
          $w.Write($new); $w.Close()
          Write-Host "$Path -> $($entry.FullName): version set to $TargetVersion"
          $fixed = $true
        }
      }
    }
    if (-not $fixed) { Write-Host "$Path : nothing to fix (no stale dev reference)" }
  } catch { Write-Host "$Path : ERROR $_" }
  finally { $zip.Dispose() }
}

# usage:
# Fix-GrokDoc2 "C:\Users\BhatiaM\OneDrive - Tata Communications\Desktop\Projects\MUFG\MUFG Cloud POD Architecture.docx"
