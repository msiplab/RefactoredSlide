param([string]$Pptx, [string]$OutDir, [int]$Width = 1440)
# PowerPoint で .pptx を開き (窓なし・読み取り専用)、各スライドを PNG (<OutDir>\p-<番号>.png) に書き出す。rcs.fitPptx が呼ぶ
# 何本かを 1 回の PowerPoint で: -Pptx "a.pptx|b.pptx" -OutDir "ra|rb" (同じ数を | で区切る。PowerPoint の起動は 1 回)
# PowerPoint がすでに動いていれば、その中で開いて閉じるだけ (利用者の開いている資料には触れない。PowerPoint も終わらせない)。
# PowerPoint とのつながりが切れたら (RPC のエラー。ほかの処理が PowerPoint を終わらせたときなど)、つなぎ直して 1 回だけやり直す
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [Text.Encoding]::UTF8           # 知らせを MATLAB が読める文字コードで
$files = $Pptx -split '\|'; $dirs = $OutDir -split '\|'
$running = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = New-Object -ComObject PowerPoint.Application

function Export-One($app, $file, $dir, $width) {
    $pres = $app.Presentations.Open($file, -1, 0, 0)            # ReadOnly, Untitled = なし, WithWindow = なし
    try {
        New-Item -ItemType Directory -Force $dir | Out-Null
        $h = [int][math]::Round($width * $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth)
        foreach ($s in $pres.Slides) { $s.Export((Join-Path $dir ("p-{0}.png" -f $s.SlideIndex)), "PNG", $width, $h) }
    } finally {
        try { $pres.Close() } catch { }
    }
}

try {
    for ($i = 0; $i -lt $files.Count; $i++) {
        try {
            Export-One $app $files[$i] $dirs[$i] $Width
        } catch [System.Runtime.InteropServices.COMException] {
            $app = New-Object -ComObject PowerPoint.Application   # つなぎ直して 1 回だけ
            Export-One $app $files[$i] $dirs[$i] $Width
        }
    }
    "exported $($files.Count)"
} finally {
    try { if (-not $running -and $app.Presentations.Count -eq 0) { $app.Quit() } } catch { }
}
