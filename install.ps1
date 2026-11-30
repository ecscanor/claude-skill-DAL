<#
把 skills\ 底下的每個 skill 以目錄連結（junction）掛到 %USERPROFILE%\.claude\skills，
Claude Code 在這台電腦的所有專案都能使用。之後在這個資料夾 git pull 就會更新，不必重新安裝。

用法：
  powershell -ExecutionPolicy Bypass -File install.ps1               # 安裝 skill，並檢查 Python 套件
  powershell -ExecutionPolicy Bypass -File install.ps1 -InstallDeps  # 同時用 pip 安裝缺少的套件
  powershell -ExecutionPolicy Bypass -File install.ps1 -Target D:\某處  # 改裝到別的資料夾（測試用）

目標位置若已有同名的 skill（資料夾或連結），會先改名為 <名稱>.bak-<時間> 保留，不會刪除。
#>
param(
    [switch]$InstallDeps,
    [string]$Target = (Join-Path $env:USERPROFILE ".claude\skills")
)
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$src = Join-Path $PSScriptRoot "skills"
New-Item -ItemType Directory -Force $Target | Out-Null

foreach ($d in Get-ChildItem $src -Directory) {
    $link = Join-Path $Target $d.Name
    $item = Get-Item $link -Force -ErrorAction SilentlyContinue
    if ($item) {
        if ($item.LinkType -eq "Junction" -and (@($item.Target) -contains $d.FullName)) {
            Write-Output "已安裝（略過）：$($d.Name)"
            continue
        }
        $bak = "$($d.Name).bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
        Rename-Item -LiteralPath $link -NewName $bak
        Write-Output "原有的 $($d.Name) 已改名為 $bak"
    }
    New-Item -ItemType Junction -Path $link -Target $d.FullName | Out-Null
    Write-Output "已安裝：$($d.Name) -> $($d.FullName)"
}

# Python 套件
$py = $null
foreach ($c in "python", "py") {
    if (Get-Command $c -ErrorAction SilentlyContinue) { $py = $c; break }
}
$req = Join-Path $PSScriptRoot "requirements.txt"
if (-not $py) {
    Write-Output "找不到 Python。請先安裝 Python 3，再執行：python -m pip install -r `"$req`""
} elseif ($InstallDeps) {
    & $py -m pip install -r $req
} else {
    $check = "import importlib.util as u; m={'docx':'python-docx','pptx':'python-pptx','PIL':'Pillow','lxml':'lxml','latex2mathml':'latex2mathml'}; print(' '.join(v for k,v in m.items() if u.find_spec(k) is None))"
    $missing = (& $py -c $check).Trim()
    if ($missing) {
        Write-Output "缺少 Python 套件：$missing"
        Write-Output "請執行：$py -m pip install -r `"$req`"（或重跑本腳本加上 -InstallDeps）"
    } else {
        Write-Output "Python 套件齊全"
    }
}

Write-Output ""
Write-Output "完成。請新開一個 Claude Code session，即可使用 /proposal-report 與 /proposal-ppt。"
