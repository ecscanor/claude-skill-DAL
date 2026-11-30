# -*- coding: utf-8 -*-
"""check_layout.py — 檢查 build_ppt.py 產出的 .pptx 排版是否符合範本規格

這一支只做「量得出來」的檢查（座標、字級、重疊、頁碼連號），不看圖。
看圖的部分交給 review_layout.py 呼叫 codex 做。

分級：
  FAIL  違反硬規格，一定要修（缺 Logo、超出版面、物件互相壓到）
  WARN  有風險，請人看一眼（標題過長會折行、文字估計塞不下、空頁）
  OK    通過

用法：
  python check_layout.py --pptx 報告.pptx
  python check_layout.py --pptx 報告.pptx --json 檢查結果.json
結束碼：有 FAIL → 1，其餘 → 0
"""
import argparse
import json
import os
import sys

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_ppt import estimate_text_height_in, _visual_len  # noqa: E402  共用估高邏輯

EMU = 914400.0
SW, SH = 13.333, 7.5

# 角標與頁碼的保留區（build_ppt.add_logo / add_page_number 的實際擺位）
ZONE_DAL = (12.30, 6.95, SW, SH)        # 右下 DAL Logo
ZONE_NTUST = (0.0, 6.85, 1.10, SH)      # 左下 台科大圓徽
# 頁碼現在放底部正中央；舊的簡報放右下角，兩個位置都要認得
ZONE_PAGENUM = (5.95, 6.78, 7.40, 7.30)
ZONE_PAGENUM_CORNER = (11.55, 6.80, 12.45, 7.25)
ZONES_PAGENUM = (ZONE_PAGENUM, ZONE_PAGENUM_CORNER)
# 封面／結尾頁的長條校徽刻意出血到版面左外側（left = -0.28），不算錯
COVER_BLEED_LEFT = -0.40


def inches(v):
    return None if v is None else v / EMU


def rect(sh):
    """回傳 (l, t, r, b)，單位英吋；沒有座標的形狀回 None。"""
    if sh.left is None or sh.top is None:
        return None
    w = sh.width or 0
    h = sh.height or 0
    return (sh.left / EMU, sh.top / EMU,
            (sh.left + w) / EMU, (sh.top + h) / EMU)


def overlap_area(a, b):
    """兩個矩形的交集面積（平方英吋）。"""
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return w * h if (w > 0 and h > 0) else 0.0


def area(r):
    return max(0.0, r[2] - r[0]) * max(0.0, r[3] - r[1])


def runs_of(sh):
    if not sh.has_text_frame:
        return []
    return [r for p in sh.text_frame.paragraphs for r in p.runs]


def para_texts(sh):
    return [p.text for p in sh.text_frame.paragraphs if p.text.strip()]


def body_size(sh):
    """取文字框內最小字級（pt）；抓不到回 None。"""
    sizes = [r.font.size.pt for r in runs_of(sh) if r.font.size]
    return min(sizes) if sizes else None


def text_need_in(sh, width_in):
    """估算文字框實際要用掉的高度（英吋）；估不出來回 None。"""
    paras = para_texts(sh)
    sz = body_size(sh)
    if not paras or not sz:
        return None
    sa = max((p.space_after.pt for p in sh.text_frame.paragraphs
              if p.space_after), default=0)
    bullet = any(p._pPr is not None and p._pPr.find(qn('a:buChar')) is not None
                 for p in sh.text_frame.paragraphs)
    return estimate_text_height_in(paras, width_in, sz, sa, bullet=bullet)


def table_need_in(sh):
    """估算表格算繪後的實際高度（英吋）。

    python-pptx 報的是「宣告高度」，但 PowerPoint 會因為儲存格文字折行而
    自動把列撐高 —— 宣告 0.63 的列，文字折成兩行就變 0.9。表格因此整個
    往下長、最後一列被切在版面外，而座標上完全看不出來。
    所以這裡依欄寬與字級回推每一列真正需要的高度。

    注意：不要拿 shape.height 當「真實高度」來校準這個估算。表格的
    graphicFrame ext cy 不是算繪結果，PowerPoint 每次算繪都會依列高與
    內容重算，存回去的值也未必跟畫面一致 —— 實測有表格 ext 寫 5.28
    但實際畫到 7.4。唯一可信的驗證方式是匯出 PNG 看圖。
    """
    tbl = sh.table
    col_w = [c.width / EMU for c in tbl.columns]
    total = 0.0
    for ri, row in enumerate(tbl.rows):
        declared = (row.height or 0) / EMU
        need = declared
        for ci, cell in enumerate(row.cells):
            txt = cell.text_frame.text.strip()
            if not txt or ci >= len(col_w):
                continue
            sizes = [r.font.size.pt for p in cell.text_frame.paragraphs
                     for r in p.runs if r.font.size]
            if not sizes:
                continue
            sz = max(sizes)
            # build_ppt 的儲存格左右留白各 8pt、上下 3~4pt
            usable = col_w[ci] - 2 * (8 / 72.0)
            per_line = max(1.0, usable / (sz / 72.0))
            lines = max(1, -(-int(_visual_len(txt) * 100) // int(per_line * 100)))
            h = lines * (sz / 72.0) * 1.42 + 2 * (4 / 72.0)
            need = max(need, h)
        total += need
    return total


def visual_rect(kind, sh, r):
    """形狀「看起來」佔的範圍。

    文字框一律頂端對齊，而宣告高度跟實際文字高度常常差很多（內文框為了
    排版方便給了整塊可用高度）。拿宣告高度算重疊會一直假警報；文字溢出時
    又會視覺上長到框外。所以文字框改用估算的文字高度當底部。
    """
    if kind not in ("body", "caption"):
        return r
    need = text_need_in(sh, r[2] - r[0])
    if need is None:
        return r
    return (r[0], r[1], r[2], r[1] + need)


def contained(inner, outer, ratio=0.85):
    """inner 有多少比例落在 outer 裡面。"""
    a = area(inner)
    return a > 0 and overlap_area(inner, outer) / a >= ratio


def marker_on_pic(sh, r, pic_rects):
    """是不是「標在截圖上的標示框」。

    逐步操作、教學類的簡報會在截圖上框出要點選的地方 —— 那是刻意疊上去的
    標示，不是兩塊內容互相壓到。判準取得很窄，才不會順手把真正的碰撞也
    一起放過：形狀要有 85% 以上落在某一張圖片裡，而且本身不超過那張圖的
    一半大。build_ppt 自己產的頁面不會出現這種情形（流程圖與圖片各佔一區），
    所以這條規則不會掩蓋它的錯。
    """
    if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return False
    for p in pic_rects:
        if contained(r, p) and area(r) <= 0.5 * area(p):
            return True
    return False


def inset_pic(r, pic_rects):
    """疊在大圖上的小插圖（放大某個區域）—— 同樣是刻意的。"""
    for p in pic_rects:
        if p == r or area(p) <= area(r):
            continue
        if contained(r, p, 0.60):
            return True
    return False


def classify(sh, r):
    """把形狀分類成 title / pagenum / logo / caption / body / pic / flow / conn / table。

    分類決定後面哪些重疊要算、哪些不算（例如標題框的宣告高度常遠大於實際
    文字，拿它去跟內文算重疊只會一直假警報）。
    """
    if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
        if overlap_area(r, ZONE_DAL) > 0.05 or overlap_area(r, ZONE_NTUST) > 0.05:
            return "logo"
        if r[0] <= COVER_BLEED_LEFT + 0.2 and r[1] > 6.4:
            return "logo"          # 封面/結尾的長條校徽
        return "pic"
    if sh.shape_type == MSO_SHAPE_TYPE.MEDIA:
        return "media"          # 內嵌影片也是內容，不要當成空頁
    if sh.has_table:
        return "table"
    if sh.shape_type == MSO_SHAPE_TYPE.LINE or sh.element.tag.endswith('}cxnSp'):
        return "conn"
    if sh.has_text_frame:
        t = sh.text_frame.text.strip()
        if t.isdigit() and any(overlap_area(r, z) > 0.05
                               for z in ZONES_PAGENUM):
            return "pagenum"
        if r[1] < 0.70:
            return "title"
        if 6.30 <= r[1] <= 6.65 and r[3] - r[1] < 0.75:
            return "caption"
        if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
            return "flow"
        return "body"
    return "other"


def check(path):
    """回傳 (findings, stats)。findings 每筆 = dict(level, page, code, msg)。"""
    prs = Presentation(path)
    f = []                                  # findings
    add = lambda lv, pg, code, msg: f.append(
        {"level": lv, "page": pg, "code": code, "msg": msg})

    # ---- 版面尺寸 ----
    pw, ph = inches(prs.slide_width), inches(prs.slide_height)
    if abs(pw - SW) > 0.02 or abs(ph - SH) > 0.02:
        add("FAIL", 0, "slide-size",
            f"版面 {pw:.2f}x{ph:.2f} in，應為 16:9 的 {SW}x{SH}")

    pagenums = []
    stats = {"pages": 0, "kinds": {}, "page_kinds": {}, "page_titles": {}}
    for i, s in enumerate(prs.slides, 1):
        stats["pages"] = i
        kinds = {}
        shapes = []
        pic_rects = [rect(sh) for sh in s.shapes
                     if sh.shape_type == MSO_SHAPE_TYPE.PICTURE
                     and rect(sh) is not None]
        for sh in s.shapes:
            r = rect(sh)
            if r is None:
                continue
            k = classify(sh, r)
            # 刻意疊在截圖上的標示框／插圖，不列入「內容物件互相重疊」
            if k in ("flow", "body", "conn", "caption") and                     marker_on_pic(sh, r, pic_rects):
                k = "marker"
            elif k == "pic" and inset_pic(r, pic_rects):
                k = "inset"
            kinds.setdefault(k, []).append((sh, r))
            shapes.append((k, sh, r))
        for k, v in kinds.items():
            stats["kinds"][k] = stats["kinds"].get(k, 0) + len(v)

        title = kinds.get("title", [{}])
        title_txt = (title[0][0].text_frame.text.strip()
                     if kinds.get("title") else "")
        tag = f"「{title_txt[:20]}」" if title_txt else ""
        is_cover_like = not kinds.get("pagenum")   # 封面/章節/結尾沒有頁碼
        # 給 review_layout 選頁用：這頁有哪些版型元素、標題是什麼
        stats["page_kinds"][i] = sorted(kinds.keys())
        stats["page_titles"][i] = title_txt

        # ---- 1. 右下 DAL Logo 一定要有（skill 的最高規則）----
        dal = [r for sh, r in kinds.get("logo", [])
               if overlap_area(r, ZONE_DAL) > 0.05]
        if not dal:
            add("FAIL", i, "no-dal-logo", f"第 {i} 頁{tag}右下角沒有 DAL Logo")

        # ---- 2. 頁碼 ----
        for sh, r in kinds.get("pagenum", []):
            pagenums.append((i, int(sh.text_frame.text.strip())))

        # ---- 3. 超出版面 ----
        for k, sh, r in shapes:
            if k in ("logo", "conn"):
                continue
            if r[0] < -0.02 or r[1] < -0.02 or r[2] > SW + 0.02 or r[3] > SH + 0.02:
                add("FAIL", i, "out-of-bounds",
                    f"第 {i} 頁{tag}{k} 超出版面："
                    f"l={r[0]:.2f} t={r[1]:.2f} r={r[2]:.2f} b={r[3]:.2f}")

        # ---- 4. 壓到角標／頁碼保留區 ----
        for k, sh, r in shapes:
            if k in ("logo", "pagenum", "conn", "title"):
                continue
            for zone, name in ((ZONE_DAL, "右下 DAL Logo"),
                               (ZONE_NTUST, "左下校徽"),
                               (ZONE_PAGENUM, "頁碼"),
                               (ZONE_PAGENUM_CORNER, "右下頁碼（舊版位置）")):
                ov = overlap_area(r, zone)
                if ov > 0.08:
                    add("FAIL", i, "covers-chrome",
                        f"第 {i} 頁{tag}{k} 壓到{name}（交疊 {ov:.2f} in²）")

        # ---- 5. 內容物件互相重疊（文字框用估算的文字範圍，見 visual_rect）----
        pool = [(k, sh, visual_rect(k, sh, r)) for k, sh, r in shapes
                if k in ("pic", "table", "caption", "flow", "body")]
        for a in range(len(pool)):
            for b in range(a + 1, len(pool)):
                ka, sa_, ra = pool[a]
                kb, sb_, rb = pool[b]
                ov = overlap_area(ra, rb)
                if ov <= 0.02:
                    continue
                small = min(area(ra), area(rb))
                if small > 0 and ov / small > 0.06:
                    add("FAIL", i, "overlap",
                        f"第 {i} 頁{tag}{ka} 與 {kb} 重疊 {ov:.2f} in²"
                        f"（佔較小者 {ov/small*100:.0f}%）")

        # ---- 6. 內文估高是否塞得下文字框 ----
        for sh, r in kinds.get("body", []):
            need = text_need_in(sh, r[2] - r[0])
            if need is None:
                continue
            sz = body_size(sh)
            have = r[3] - r[1]
            # 文字框底部能往下長到哪（頁碼/圖說之前）
            room = max(have, (6.30 if kinds.get("caption") else 6.75) - r[1])
            if need > room * 1.02:
                add("WARN", i, "text-overflow",
                    f"第 {i} 頁{tag}內文估計需 {need:.2f} in，"
                    f"可用 {room:.2f} in（{sz:.0f}pt，{len(para_texts(sh))} 段）")

        # ---- 6b. 表格折行撐高後是否還在版面內 ----
        for sh, r in kinds.get("table", []):
            need = table_need_in(sh)
            bottom = r[1] + need
            if bottom > 7.05:
                add("FAIL", i, "table-overflow",
                    f"第 {i} 頁{tag}表格文字折行後估計長到 {bottom:.2f} in"
                    f"（座標上的底部才 {r[3]:.2f}），頁面只到 7.0 in"
                    f" → 最後幾列會被切掉")
            elif bottom > 6.85:
                add("WARN", i, "table-tight",
                    f"第 {i} 頁{tag}表格估計長到 {bottom:.2f} in，逼近頁尾角標")

        # ---- 7. 正文字級過小 ----
        for sh, r in kinds.get("body", []) + kinds.get("caption", []):
            sz = body_size(sh)
            if sz is not None and sz < 14:
                add("WARN", i, "font-too-small",
                    f"第 {i} 頁{tag}有 {sz:.0f}pt 的文字（正文下限 14pt）")

        # ---- 8. 標題過長會折行壓到內文 ----
        if title_txt and kinds.get("title"):
            tw = title[0][1][2] - title[0][1][0]
            # 用標題實際的字級算。標題過長時排版會把字級調小讓它放得下一行，
            # 一律當成 28pt 就會對著一個已經解決的問題一直警告。
            tsz = body_size(title[0][0]) or 28
            cap = max(1, int(tw / (tsz / 72.0)))
            vlen = sum(1.0 if ord(c) > 0x2E80 else 0.55 for c in title_txt)
            if vlen > cap:
                add("WARN", i, "title-wrap",
                    f"第 {i} 頁標題{tag}約 {vlen:.0f} 全形字，"
                    f"單行約可放 {cap} 字 → 會折行")

        # ---- 9. 空頁 ----
        if not is_cover_like and not any(
                k in kinds for k in ("body", "pic", "table", "flow",
                                     "media", "inset")):
            add("WARN", i, "empty-page", f"第 {i} 頁{tag}只有標題與角標，沒有內容")

        # ---- 10. 有圖說沒有圖 ----
        if kinds.get("caption") and not (kinds.get("pic") or kinds.get("table")):
            add("WARN", i, "caption-no-image",
                f"第 {i} 頁{tag}有圖說但沒有圖（圖檔路徑可能找不到）")

    # ---- 11. 頁碼連號 ----
    if pagenums:
        seq = [n for _, n in pagenums]
        want = list(range(seq[0], seq[0] + len(seq)))
        if seq != want:
            bad = [f"第{p}頁標{n}" for (p, n), w in zip(pagenums, want) if n != w]
            add("FAIL", 0, "pagenum-seq",
                f"頁碼不連號（{len(bad)} 處）：{'、'.join(bad[:6])}")
        stats["pagenum_range"] = [seq[0], seq[-1]]
        stats["pagenum_count"] = len(seq)

    return f, stats


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--json", help="另存一份 JSON 結果")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")

    findings, stats = check(a.pptx)
    fails = [x for x in findings if x["level"] == "FAIL"]
    warns = [x for x in findings if x["level"] == "WARN"]

    print(f"檢查 {os.path.basename(a.pptx)}　共 {stats['pages']} 頁")
    if stats.get("pagenum_count"):
        print(f"頁碼 {stats['pagenum_count']} 個"
              f"（{stats['pagenum_range'][0]}–{stats['pagenum_range'][1]}）")
    print(f"物件統計：" + "　".join(f"{k} {v}" for k, v in sorted(stats["kinds"].items())))
    print()
    if not findings:
        print("OK　機械檢查全部通過")
    for lv, items in (("FAIL", fails), ("WARN", warns)):
        if not items:
            continue
        print(f"{lv} {len(items)} 項")
        for x in items:
            print(f"  [{x['code']}] {x['msg']}")
        print()

    if a.json:
        with open(a.json, "w", encoding="utf-8") as fh:
            json.dump({"pptx": os.path.abspath(a.pptx), "stats": stats,
                       "findings": findings}, fh, ensure_ascii=False, indent=1)
        print(f"JSON：{os.path.abspath(a.json)}")

    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
