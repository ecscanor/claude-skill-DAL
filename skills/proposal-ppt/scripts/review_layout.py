# -*- coding: utf-8 -*-
"""review_layout.py — 簡報做完後的排版複查：機械檢查 + 呼叫 codex 看圖

三步：
  1. check_layout.py 量座標／字級／重疊／頁碼（抓得到「量得出來」的錯）
  2. export_png.ps1 把要看的頁匯出成 PNG（PowerPoint COM，唯讀、不關使用者視窗）
  3. codex exec 把 PNG 當圖片附件送進去，請它挑出「看得出來」的排版問題
     （文字擠在一起、圖太小看不清、留白失衡、標題折行壓到內文…）

為什麼要兩層：python-pptx 只知道方框座標，不知道算繪後長什麼樣；
codex 看得到算繪結果，但不會去量 EMU。兩邊互補。

用法：
  python review_layout.py --pptx 報告.pptx
  python review_layout.py --pptx 報告.pptx --pages 1,15-18 --max-pages 20
  python review_layout.py --pptx 報告.pptx --no-codex      # 只做機械檢查
結束碼：機械檢查有 FAIL → 1，其餘 → 0（codex 的意見不影響結束碼，請自行閱讀）
"""
import argparse
import json
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import check_layout  # noqa: E402

EXPORT_PS1 = os.path.join(HERE, "export_png.ps1")

SPEC = """\
這份簡報必須符合「DAL 實驗室提案簡報」範本規格：
  版面 16:9（13.33 x 7.5 in）
  頁面標題：紅字 CC0000、28pt、粗體、標楷體，靠左，下方一條深藍漸層細線
  內文：黑字 20pt（放不下才逐級縮到最小 12pt）、頂端對齊、緊接標題下方
  圖說：16pt 粗體置中，置於圖下方
  表格：三線表，標題列粗體
  角標：每一頁右下角都要有 DAL Logo、左下角要有台科大校徽
  頁碼：**底部正中央**（左下校徽與右下 Logo 之間），12pt
  封面／結尾頁用完整版 Logo（長條校徽＋完整 DAL），內容頁用簡版
  字型：中文標楷體、英文與數字 Times New Roman

以下是範本「刻意」這樣做的，看到不要當成問題回報：
  · 封面頁、目錄頁與結尾頁沒有頁碼（章節分隔頁有），正文第一頁就是頁碼 1
  · 頁碼就是放在底部正中央，不是右下角
  · 封面頁與結尾頁左下的長條校徽刻意出血貼齊版面左下角，被切到是正常的
  · 章節分隔頁只有一行置中大標、整頁大量留白，那就是它的設計
  · 結尾頁只有紅色大字 Thanks for Listening 與兩個 Logo
  · 內文一律頂端對齊，所以內容少的頁面下半部本來就會留白；
    只有在「上半擠滿、下半全空」嚴重失衡時才需要提
"""

ASK = """\
請你只當「排版校對」，逐張看我附上的投影片圖片，挑出**視覺上真的有問題**的地方。

要看的：
  · 文字被圖、表格或其他框壓到、互相重疊
  · 文字或圖超出版面、被裁掉
  · 標題折行而擠到內文，或標題壓到下方的藍線
  · 圖片太小導致圖上的標籤看不清楚，或圖被拉伸變形
  · 整頁留白嚴重失衡（例如內容全擠在上半、下半整片空白）
  · 條列文字長短懸殊、行距不一致、對齊跑掉
  · 角標（右下 DAL Logo／左下校徽／頁碼）被遮住或缺漏
  · 圖說與圖沒有對齊、或圖說離圖太遠

不要做的：
  · 不要評論內容的正確性、措辭或簡報技巧，只看排版
  · 不要稱讚、不要寫總結感想、不要建議重新設計整套風格
  · 沒問題的頁就不用提

輸出格式：每個問題一行，格式為
  p<頁碼> | <嚴重度 高/中/低> | <問題> | <建議怎麼改>
如果全部都沒問題，只輸出一行：OK
"""


def pick_pages(stats, findings, max_pages):
    """auto 選頁：有問題的頁優先，再補上每種版型各一張當抽樣。"""
    total = stats["pages"]
    kinds = {int(k): v for k, v in stats["page_kinds"].items()}
    flagged_fail = [x["page"] for x in findings if x["level"] == "FAIL" and x["page"]]
    flagged_warn = [x["page"] for x in findings if x["level"] == "WARN" and x["page"]]

    picked, seen = [], set()

    def take(p):
        if p and 1 <= p <= total and p not in seen:
            seen.add(p)
            picked.append(p)

    for p in flagged_fail:
        take(p)
    for p in flagged_warn:
        take(p)
    take(1)                                     # 封面
    take(total)                                 # 結尾
    # 每種版型抽一張：表格、流程圖、整頁寬配圖、左文右圖、純文字、章節頁
    def first_with(pred):
        for p in sorted(kinds):
            if pred(kinds[p]):
                return p
        return None

    take(first_with(lambda k: "table" in k))
    take(first_with(lambda k: "flow" in k))
    take(first_with(lambda k: "pic" in k and "caption" in k))
    take(first_with(lambda k: "pic" in k and "caption" not in k))
    take(first_with(lambda k: "body" in k and "pic" not in k and "table" not in k))
    take(first_with(lambda k: "pagenum" not in k and "title" in k and "body" not in k))
    return sorted(picked[:max_pages])


def parse_pages(spec, total):
    out = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            out.update(range(int(a), int(b) + 1))
        else:
            out.add(int(part))
    return sorted(p for p in out if 1 <= p <= total)


def export(pptx, outdir, pages):
    """呼叫 export_png.ps1。回傳實際產出的 PNG 路徑清單。"""
    ps = shutil.which("powershell") or shutil.which("pwsh")
    if not ps:
        print("找不到 powershell，跳過看圖檢查")
        return []
    cmd = [ps, "-ExecutionPolicy", "Bypass", "-File", EXPORT_PS1,
           "-Pptx", os.path.abspath(pptx), "-OutDir", outdir,
           "-Pages", ",".join(str(p) for p in pages)]
    r = subprocess.run(cmd, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    if r.returncode == 2:
        print("PowerPoint 不可用（沒安裝或被擋），跳過看圖檢查")
        return []
    if r.returncode != 0:
        print("匯出 PNG 失敗：", (r.stdout or "") + (r.stderr or ""))
        return []
    return [os.path.join(outdir, f"p{p:03d}.png") for p in pages
            if os.path.exists(os.path.join(outdir, f"p{p:03d}.png"))]


def run_codex(pngs, stats, findings, outdir, model=None, timeout=900):
    """把 PNG 丟給 codex 看圖，回傳它的最後一則訊息（失敗回 None）。"""
    if not shutil.which("codex"):
        print("找不到 codex CLI，跳過看圖檢查"
              "（安裝後可用 `codex login` 登入）")
        return None

    titles = {int(k): v for k, v in stats["page_titles"].items()}
    lines = []
    for p in pngs:
        n = int(os.path.basename(p)[1:4])
        t = titles.get(n, "")
        lines.append(f"  p{n:03d}.png = 第 {n} 頁" + (f"（{t}）" if t else ""))
    already = [f"  第 {x['page']} 頁 [{x['level']}] {x['msg']}"
               for x in findings if x["page"]]

    prompt = SPEC + "\n附上的圖片與頁次對照：\n" + "\n".join(lines) + "\n"
    if already:
        prompt += ("\n我已經用程式量過座標，以下是量出來的問題（你不用重複報，"
                   "但可以在圖上確認是不是真的、或補充嚴重度）：\n"
                   + "\n".join(already) + "\n")
    else:
        prompt += "\n程式量過座標，沒有量得出來的問題。請專心看視覺上的問題。\n"
    prompt += "\n" + ASK

    out_md = os.path.join(outdir, "codex_排版檢查.md")
    cmd = ["codex", "exec", "-s", "read-only", "--skip-git-repo-check",
           "-C", outdir, "-o", out_md]
    if model:
        cmd += ["-m", model]
    for p in pngs:
        cmd += ["-i", p]

    print(f"\n呼叫 codex 看圖（{len(pngs)} 張）…")
    try:
        r = subprocess.run(cmd, input=prompt, capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=timeout)
    except subprocess.TimeoutExpired:
        print(f"codex 超過 {timeout}s 沒回應，略過")
        return None
    if r.returncode != 0:
        print("codex 執行失敗：", (r.stderr or r.stdout or "")[-800:])
        return None
    if os.path.exists(out_md):
        with open(out_md, encoding="utf-8") as fh:
            return fh.read().strip()
    return (r.stdout or "").strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--outdir", help="PNG 與報告的輸出目錄（預設 <pptx>_review）")
    ap.add_argument("--pages", default="auto",
                    help="auto（預設，有問題的頁 + 各版型抽樣）／all／1,3-5")
    ap.add_argument("--max-pages", type=int, default=12,
                    help="auto 模式最多送幾張給 codex（預設 12）")
    ap.add_argument("--no-codex", action="store_true", help="只做機械檢查")
    ap.add_argument("--model", help="指定 codex 模型")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    pptx = os.path.abspath(a.pptx)
    outdir = a.outdir or os.path.splitext(pptx)[0] + "_review"
    os.makedirs(outdir, exist_ok=True)

    # ---- 1. 機械檢查 ----
    findings, stats = check_layout.check(pptx)
    fails = [x for x in findings if x["level"] == "FAIL"]
    warns = [x for x in findings if x["level"] == "WARN"]
    print(f"【機械檢查】{os.path.basename(pptx)}　{stats['pages']} 頁"
          f"　FAIL {len(fails)}　WARN {len(warns)}")
    for x in findings:
        print(f"  [{x['level']}][{x['code']}] {x['msg']}")
    if not findings:
        print("  全部通過")

    with open(os.path.join(outdir, "check_layout.json"), "w",
              encoding="utf-8") as fh:
        json.dump({"pptx": pptx, "stats": stats, "findings": findings},
                  fh, ensure_ascii=False, indent=1)

    if a.no_codex:
        print(f"\n（--no-codex）輸出於 {outdir}")
        sys.exit(1 if fails else 0)

    # ---- 2. 匯出 PNG ----
    if a.pages == "auto":
        pages = pick_pages(stats, findings, a.max_pages)
    elif a.pages == "all":
        pages = list(range(1, stats["pages"] + 1))
    else:
        pages = parse_pages(a.pages, stats["pages"])
    print(f"\n【匯出】{len(pages)} 頁：{pages}")
    pngs = export(pptx, outdir, pages)
    if not pngs:
        print("沒有可看的圖，結束")
        sys.exit(1 if fails else 0)

    # ---- 3. codex 看圖 ----
    verdict = run_codex(pngs, stats, findings, outdir, model=a.model)
    if verdict:
        print("\n【codex 排版檢查】")
        print(verdict)
        print(f"\n（完整輸出：{os.path.join(outdir, 'codex_排版檢查.md')}）")
    print(f"\n輸出目錄：{outdir}")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
