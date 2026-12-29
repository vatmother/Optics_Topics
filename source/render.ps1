# パワポの各スライドをPNGに書き出す(目視点検用)。
# 使い方: powershell -File render.ps1 <pptx> <出力フォルダー>
# 開いているPowerPointがあっても、その資料には触らず終了もさせない。
param([Parameter(Mandatory)][string]$Pptx, [Parameter(Mandatory)][string]$OutDir, [int]$Width = 1600)
$ErrorActionPreference = 'Stop'
$Pptx = (Resolve-Path -LiteralPath $Pptx).Path
New-Item -ItemType Directory -Force $OutDir | Out-Null
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path
$running = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = New-Object -ComObject PowerPoint.Application
$deck = $null
try {
    $deck = $app.Presentations.Open($Pptx, -1, 0, 0)   # 読み取り専用・ウィンドウなし
    foreach ($s in $deck.Slides) {
        $s.Export((Join-Path $OutDir ('slide{0:00}.png' -f $s.SlideIndex)), 'PNG', $Width)
        # 実寸での確認: 表の行は文字量で伸び、文字は枠からはみ出すことがある
        $end = $deck.PageSetup.SlideHeight
        foreach ($h in $s.Shapes) { if ($h.Name -eq '結論') { $end = $h.Top } }
        foreach ($h in $s.Shapes) {
            if ($h.HasTable) {
                if (($h.Top + $h.Height) -gt $end) {
                    Write-Output ("[{0}] warning: table bottom {1:N0}pt overlaps the conclusion box" -f $s.SlideIndex, ($h.Top + $h.Height))
                }
            }
            elseif ($h.HasTextFrame -and $h.TextFrame.HasText) {
                $over = $h.TextFrame.TextRange.BoundHeight - $h.Height
                if ($over -gt 3) {
                    Write-Output ("[{0}] warning: text overflows '{1}' by {2:N0}pt" -f $s.SlideIndex, $h.Name, $over)
                }
            }
        }
    }
    Write-Output ("rendered {0} slides -> {1}" -f $deck.Slides.Count, $OutDir)
}
finally {
    if ($deck) { $deck.Close() }
    if (-not $running -and $app.Presentations.Count -eq 0) { $app.Quit() }
}
