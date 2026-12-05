# Builds report/lab3/Lab3_Reka_IN-42-2.docx from report-template.html via Microsoft Word.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$dir  = $PSScriptRoot
$root = Split-Path (Split-Path $dir -Parent) -Parent
function Enc($s) { [System.Net.WebUtility]::HtmlEncode($s) }

$html = [IO.File]::ReadAllText("$dir\report-template.html")
$html = $html.Replace('{{DETAILS}}', (Enc ([IO.File]::ReadAllText("$root\details.html"))))
$html = $html.Replace('{{ABOUT}}', (Enc ([IO.File]::ReadAllText("$root\about.html"))))

$index = [IO.File]::ReadAllText("$root\index.html")
$card = [regex]::Match($index, '(?s)        <li>\s*<article id="game-cs2".*?</article>\s*</li>').Value
$card = [regex]::Replace($card, '(?m)^ {8}', '')
$html = $html.Replace('{{CARD}}', (Enc $card))

$lh = Get-Content "$dir\lighthouse.json" -Raw | ConvertFrom-Json
foreach ($p in 'index', 'details', 'about') { $html = $html.Replace("{{LH_$p}}", [string]$lh."$p.html".score) }

$keys = Get-Content "$dir\keyboard-details.json" -Raw -Encoding UTF8 | ConvertFrom-Json
$items = $keys | ForEach-Object {
  $parts = $_ -split ': ', 2
  $kind = switch -Regex ($parts[0]) { '^a' { 'посилання' } 'search' { 'поле пошуку' } '^button' { 'кнопка' } default { $parts[0] } }
  $label = if ($parts[1] -match 'Наприклад') { '' } else { " «$($parts[1])»" }
  "  <li>$kind$(Enc $label)</li>"
}
$html = $html.Replace('{{KEYBOARD}}', ($items -join "`n"))

$html = [regex]::Replace($html, '\{\{IMG:([^:]+):(\d+)\|([^}]+)\}\}', {
  param($m)
  $file = "$dir\screenshots\$($m.Groups[1].Value)"
  $img = [System.Drawing.Image]::FromFile($file)
  $w = [int]$m.Groups[2].Value
  $h = [int][math]::Round($img.Height * $w / $img.Width)
  $img.Dispose()
  "<p class=`"figure`"><img src=`"screenshots/$($m.Groups[1].Value)`" width=`"$w`" height=`"$h`"></p>`n<p class=`"caption`">$($m.Groups[3].Value)</p>"
})

$tmp  = "$dir\_report-build.html"
[IO.File]::WriteAllText($tmp, $html, (New-Object Text.UTF8Encoding $true))
$out  = "$dir\Lab3_Reka_IN-42-2.docx"
if (Test-Path $out) { Remove-Item $out }

$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
  $doc = $word.Documents.Open($tmp, $false, $true)
  foreach ($s in @($doc.InlineShapes)) {
    if ($s.LinkFormat) { $s.LinkFormat.SavePictureWithDocument = $true; $s.LinkFormat.BreakLink() }
  }
  $ps = $doc.PageSetup
  $ps.PaperSize = 7
  $ps.TopMargin = $word.CentimetersToPoints(2); $ps.BottomMargin = $word.CentimetersToPoints(2)
  $ps.LeftMargin = $word.CentimetersToPoints(2.5); $ps.RightMargin = $word.CentimetersToPoints(1.5)
  $doc.ActiveWindow.View.Type = 3
  $doc.SaveAs2($out, 16)
  $doc.SaveAs2(($out -replace '\.docx$', '.pdf'), 17)
  $doc.Close($false)
} finally {
  $word.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
  Remove-Item $tmp -ErrorAction SilentlyContinue
}
Get-ChildItem "$dir\Lab3_Reka_IN-42-2.*" | Select-Object Name, @{n='KB';e={[int]($_.Length/1KB)}}
