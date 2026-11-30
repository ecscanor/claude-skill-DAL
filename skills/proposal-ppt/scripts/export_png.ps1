<#
export_png.ps1 — 把 .pptx 的指定頁匯出成 PNG，供 codex 看圖檢查排版。

安全規則（很重要）：
  · PowerPoint 是「單一實例」COM。使用者自己可能正開著別的檔案，
    所以本腳本只 Close() 自己開的那一份簡報，絕不呼叫 $app.Quit()。
  · 先複製到暫存再開，原檔一個位元都不碰（原檔可能正被使用者開著而鎖住）。
  · 唯讀開啟、不開視窗，不會跳到前景干擾使用者。

用法：
  powershell -ExecutionPolicy Bypass -File export_png.ps1 `
      -Pptx "D:\...\報告.pptx" -OutDir "D:\...\png" -Pages "1,2,15-18"
  -Pages 省略或給 "all" → 全部頁
結束碼：0 成功／2 PowerPoint 不可用／1 其他錯誤
#>
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [string]$Pages = "all",
    [int]$Width = 1600,
    [int]$Height = 900
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $Pptx)) {
    Write-Output "找不到檔案: $Pptx"
    exit 1
}
if (-not (Test-Path -LiteralPath $OutDir)) {
    New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
}
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path

# 複製到暫存再開 —— 原檔可能正被使用者的 PowerPoint 鎖住
$tmp = Join-Path $env:TEMP ("ppt_peek_" + [guid]::NewGuid().ToString("N").Substring(0, 8) + ".pptx")
Copy-Item -LiteralPath $Pptx -Destination $tmp -Force

$app = $null
$pres = $null
try {
    try {
        $app = New-Object -ComObject PowerPoint.Application
    } catch {
        Write-Output "無法啟動 PowerPoint COM（未安裝或被政策擋住）：$($_.Exception.Message)"
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
        exit 2
    }

    # Open(FileName, ReadOnly, Untitled, WithWindow)
    $pres = $app.Presentations.Open($tmp, $true, $false, $false)
    $total = $pres.Slides.Count

    # 解析 -Pages："all" 或 "1,2,15-18"
    $want = New-Object System.Collections.Generic.List[int]
    if ($Pages -eq "all" -or $Pages -eq "") {
        1..$total | ForEach-Object { $want.Add($_) }
    } else {
        foreach ($part in ($Pages -split ",")) {
            $p = $part.Trim()
            if ($p -eq "") { continue }
            if ($p -match "^(\d+)\s*-\s*(\d+)$") {
                [int]$a = $Matches[1]; [int]$b = $Matches[2]
                if ($a -le $b) { $a..$b | ForEach-Object { $want.Add($_) } }
            } elseif ($p -match "^\d+$") {
                $want.Add([int]$p)
            }
        }
    }
    $want = $want | Where-Object { $_ -ge 1 -and $_ -le $total } | Select-Object -Unique | Sort-Object

    $n = 0
    foreach ($i in $want) {
        $fp = Join-Path $OutDir ("p{0:d3}.png" -f $i)
        $pres.Slides($i).Export($fp, "PNG", $Width, $Height)
        $kb = [int]((Get-Item -LiteralPath $fp).Length / 1KB)
        Write-Output ("匯出 第 {0} 頁 -> {1}  {2} KB" -f $i, (Split-Path $fp -Leaf), $kb)
        $n++
    }
    Write-Output "共 $n 頁，輸出於 $OutDir（簡報 $total 頁）"
} catch {
    Write-Output "匯出失敗：$($_.Exception.Message)"
    exit 1
} finally {
    # 只關自己開的這份；絕不 $app.Quit()，那會關掉使用者自己的 PowerPoint 視窗
    if ($pres -ne $null) {
        try { $pres.Close() } catch {}
    }
    Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
}
exit 0
