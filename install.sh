#!/usr/bin/env bash
# 把 skills/ 底下的每個 skill 以符號連結掛到 ~/.claude/skills（macOS／Linux）。
# 之後在這個資料夾 git pull 就會更新，不必重新安裝。
# 用法：./install.sh [目標資料夾，預設 ~/.claude/skills]
# 目標位置若已有同名的 skill，會先改名為 <名稱>.bak-<時間> 保留，不會刪除。
set -euo pipefail

SRC="$(cd "$(dirname "$0")" && pwd)/skills"
DST="${1:-$HOME/.claude/skills}"
mkdir -p "$DST"

for d in "$SRC"/*/; do
  d="${d%/}"
  name="$(basename "$d")"
  link="$DST/$name"
  if [ -L "$link" ] && [ "$(readlink "$link")" = "$d" ]; then
    echo "已安裝（略過）：$name"
    continue
  fi
  if [ -e "$link" ] || [ -L "$link" ]; then
    bak="$link.bak-$(date +%Y%m%d-%H%M%S)"
    mv "$link" "$bak"
    echo "原有的 $name 已改名為 $(basename "$bak")"
  fi
  ln -s "$d" "$link"
  echo "已安裝：$name -> $d"
done

if command -v python3 >/dev/null 2>&1; then
  missing="$(python3 -c "import importlib.util as u; m={'docx':'python-docx','pptx':'python-pptx','PIL':'Pillow','lxml':'lxml','latex2mathml':'latex2mathml'}; print(' '.join(v for k,v in m.items() if u.find_spec(k) is None))")"
  if [ -n "$missing" ]; then
    echo "缺少 Python 套件：$missing"
    echo "請執行：python3 -m pip install -r \"$(dirname "$SRC")/requirements.txt\""
  else
    echo "Python 套件齊全"
  fi
else
  echo "找不到 python3，請先安裝 Python 3。"
fi

echo
echo "完成。請新開一個 Claude Code session，即可使用 /proposal-report 與 /proposal-ppt。"
echo "（/proposal-ppt 的看圖複查需要 Windows 上的 PowerPoint，其他系統會自動略過，只做機械檢查。）"
