# -*- coding: utf-8 -*-
r"""
build_report.py — 將結構化內容套用「提案報告」標準格式，輸出 .docx

風格規格（從 標準格式文件\提案報告.docx 實測）：
  頁面 A4，邊界 左2.5/右1.5/上3.21/下2.5 cm
  中文 標楷體 / 西文 Times New Roman；內文 14pt，行距1.15，左右對齊，首行縮排1cm
  H1 24pt粗體（壹、貳…）  H2 20pt粗體（1.1/2.1…，段前後6pt）

兩套字級標準（JSON 的 "style"，或命令列 --style；只差字級，其餘版面相同）：
                 report 結案報告（預設）   thesis 論文
  前置／後置標題       24                    26     摘要、目錄、參考文獻、附錄（不編號的 h1）
  h1 章                24                    22
  h2 節                20                    16
  h3 / h4              （沒有，用了會報錯）   14 / 12
  內文、條列、公式     14                    12
  圖說、表說、表格     12                    12
  目錄條目             跟內文                toc1 14、toc2/3 12（目錄收到第 3 層）
  頁碼                 12                    10
  封面 大標/副標/日期  36/20/16              26/26/22
  條列 List Paragraph 行距1.15
  表格：標號置於表格上方；欄位標題列底F2F2F2粗體、資料列統一白底、全12pt
        欄位標題列高寬皆置中；最左欄垂直置中、水平靠左；其餘高寬皆置中
        （最左欄有任何一格含 $公式$ 時，整欄改為高寬置中）
  目錄、圖目錄、表目錄：行距 1.5 倍（toc 1～3、table of figures 樣式）
        列高依文字行數：1行1cm、2行1.5cm、3行2cm，之後每多一行+0.5cm（最小高度）

------------------------------------------------------------------
JSON schema（傳給 --json 的檔案內容）:
{
  "style": "report",                 # 選填，report（預設）或 thesis
  "title": "提案報告",                # 選填，封面大標
  "subtitle": "副標 / 單位",          # 選填
  "blocks": [
    {"type": "h1", "text": "摘要"},     # 不編號 → 前置標題字級
    {"type": "para", "text": "一段內文…"},
    {"type": "h1", "text": "壹、開發內容與方法"},   # 有編號 → 章字級
                                       # 判斷不準時加 "front": true／false 強制指定
    {"type": "h2", "text": "1.1 系統開發架構概述"},
    {"type": "h3", "text": "1.1.1 …"},  # 只有 thesis 有 h3、h4
    {"type": "para", "text": "內文…"},
    {"type": "bullets", "items": ["條列一", "條列二"]},
    {"type": "table",
     "caption": "表 一、xxx",         # 第一列跨欄標題；選填
     "header": ["欄1", "欄2"],         # 欄位標題列（F2F2F2 粗體）
     "rows": [["a","b"], ["c","d"]]}, # 資料列（斑馬紋）
    {"type": "figure",                # 置中插圖 + 圖說
     "path": "C:/abs/path/fig.png",
     "caption": "圖 一、xxx",
     "width_cm": 14},                 # 選填，預設縮到正文寬 17cm 以內
    {"type": "equation",              # Word 原生公式（OMML），非圖片
     "latex": "D = \frac{2|A \cap B|}{|A| + |B|}",
     "number": "(1)"}                 # 選填，靠右的式號
  ]
}
中文數字序號（壹/貳、表一/二）由使用者在 text/caption 自行寫入，本腳本只負責套樣式。

用法:
  python build_report.py --json content.json --out 提案報告_xxx.docx
  python build_report.py --json content.json --out 論文.docx --style thesis
  python build_report.py --demo 示範.docx       # 產生示範文件
  python build_report.py --demo 示範.docx --style thesis
"""
import argparse, copy, json, math, re, sys, os

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import (WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL,
                             WD_ROW_HEIGHT_RULE)
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "..", "assets")
NTUST_LOGO = os.path.join(ASSETS, "ntust_logo.png")

CJK_FONT = "標楷體"
LATIN_FONT = "Times New Roman"

# 兩套字級標準。兩套**只差字級**：行距、邊界、編號格式（壹貳參、1.1、表一、）、
# 粗體與對齊都相同。
#   report：結案報告／提案報告，從 標準格式文件\提案報告.docx 實測。只有兩層標題。
#   thesis：碩士論文，從實驗室學長論文（2026-07 圖書館版本）實測。四層標題。
# front 是不編號的前置／後置標題（摘要、目錄、參考文獻、附錄）；論文裡它比章標題大。
STYLES = {
    "report": {"name": "結案報告",
               "front": 24, "h1": 24, "h2": 20, "h3": None, "h4": None,
               "body": 14, "caption": 12, "table": 12, "page": 12,
               "toc": None,               # 目錄條目字級（toc 1, 2, 3）；None＝跟內文
               "cover": (36, 20, 16)},    # 封面 大標、副標、日期
    "thesis": {"name": "論文",
               "front": 26, "h1": 22, "h2": 16, "h3": 14, "h4": 12,
               "body": 12, "caption": 12, "table": 12, "page": 10,
               "toc": (14, 12, 12),
               "cover": (26, 26, 22)},
}
DEFAULT_STYLE = "report"


def use_style(name=DEFAULT_STYLE):
    """切換字級標準：改寫本模組的 *_PT 常數，之後呼叫的函式都照新字級排。

    build() 開頭會依 content["style"] 呼叫一次。直接 import 本模組、自己呼叫
    add_* 函式的程式，要先呼叫 use_style() 才會換成論文字級。
    """
    global STYLE, FRONT_PT, H1_PT, H2_PT, H3_PT, H4_PT, BODY_PT
    global CAPTION_PT, TABLE_PT, PAGE_PT, TOC_PT, COVER_PT
    if name not in STYLES:
        raise ValueError(f"未知的字級標準 {name!r}，可用：{'、'.join(STYLES)}")
    s = STYLES[name]
    STYLE = name
    FRONT_PT, H1_PT, H2_PT = s["front"], s["h1"], s["h2"]
    H3_PT, H4_PT = s["h3"], s["h4"]
    BODY_PT, CAPTION_PT, TABLE_PT, PAGE_PT = (s["body"], s["caption"],
                                              s["table"], s["page"])
    TOC_PT, COVER_PT = s["toc"], s["cover"]
    return s


use_style(DEFAULT_STYLE)

SHADE = "F2F2F2"
INDENT_CM = 1.0
TABLE_WIDTH_CM = 21.0 - 2.5 - 1.5   # 表格可用的總寬＝正文寬
AFTER_TABLE_PT = 12                 # 表格後面那一段的段前留白


def set_run_fonts(run, latin=LATIN_FONT, cjk=CJK_FONT):
    """同時設定西文與中文(eastAsia)字型。"""
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.append(rfonts)
    rfonts.set(qn('w:ascii'), latin)
    rfonts.set(qn('w:hAnsi'), latin)
    rfonts.set(qn('w:eastAsia'), cjk)


MATH_RE = re.compile(r"\$([^$\n]+)\$")


def add_runs_with_breaks(p, text, *, size=None, bold=None,
                         latin=LATIN_FONT, cjk=CJK_FONT):
    r"""把 text 寫入段落 p，回傳第一個 run。

    兩種標記：
      '\n'       轉成 docx 原生換行 <w:br/>（段落內軟換行，等同 Shift+Enter），
                 而非手打字元或另起段落。
      $...$      轉成行內公式物件（OMML）。內文提到 σ、k×k、10^-6 這類符號時
                 直接寫 LaTeX 即可，不必為了一個符號另起一行排成獨立公式。
                 要輸出錢號本身就在前面加反斜線（\$）。
    """
    def _run(seg):
        r = p.add_run(seg)
        if size is not None:
            r.font.size = Pt(size)
        if bold is not None:
            r.font.bold = bold
        set_run_fonts(r, latin=latin, cjk=cjk)
        return r

    parts = str(text).replace("\\$", "\x00").split("\n")
    first = None
    for i, seg in enumerate(parts):
        pos = 0
        for mt in MATH_RE.finditer(seg):
            if mt.start() > pos:
                # 不可寫成 first = first or _run(...) —— or 會短路，
                # first 有值之後夾在公式之間的文字就不會被寫進去。
                r = _run(seg[pos:mt.start()].replace("\x00", "$"))
                first = r if first is None else first
            # 行內公式跟著所在位置的字級走：表格裡 12pt、內文 14pt。
            # 不傳 size 的話公式會一律用 Normal 的 14pt，在表格裡特別突兀。
            p._p.append(latex_to_omml(mt.group(1), size=size))
            pos = mt.end()
        tail = seg[pos:].replace("\x00", "$")
        if tail or pos == 0:
            r = _run(tail)
            first = r if first is None else first
        if i < len(parts) - 1:
            p.runs[-1].add_break()  # 原生 <w:br/>
    return first


def _disp_len(text):
    """顯示寬度：中日韓與全形標點算 2，其餘算 1。"""
    n = 0
    for ch in str(text):
        n += 2 if (0x1100 <= ord(ch) <= 0x115F or 0x2E80 <= ord(ch) <= 0xA4CF
                   or 0xAC00 <= ord(ch) <= 0xD7A3 or 0xF900 <= ord(ch) <= 0xFAFF
                   or 0xFE30 <= ord(ch) <= 0xFE4F
                   or 0xFF00 <= ord(ch) <= 0xFF60) else 1
    return n


def set_col_widths(tbl, header, rows, total_cm=TABLE_WIDTH_CM,
                   min_cm=1.8):
    """依內容長度分配欄寬。

    權重取該欄所有儲存格顯示寬度的最大值，先夾在 [min_cm, max_cm] 的比例
    範圍內再正規化到 total_cm —— 不夾的話，一欄 60 字、一欄 2 字的表會把
    短欄壓到連欄位標題都排不下。
    """
    ncols = len(header) if header else (len(rows[0]) if rows else 1)
    body = ([header] if header else []) + list(rows)
    raw = []
    for c in range(ncols):
        longest = max((_disp_len(r[c]) for r in body if c < len(r)),
                      default=1)
        raw.append(max(longest, 2))
    # 開平方根壓縮比例：純照字數分配的話，一欄 52 字、一欄 4 字會差 13 倍，
    # 短欄被壓到排不下標題。開根號後差距降到 3.6 倍，仍然長欄寬、短欄窄。
    comp = [x ** 0.5 for x in raw]
    w = [total_cm * x / sum(comp) for x in comp]
    # 最小寬補償：不足的補到 min_cm，缺的寬度只從還高於 min_cm 的欄按比例扣。
    short = sum(min_cm - x for x in w if x < min_cm)
    if short > 0:
        spare = sum(x - min_cm for x in w if x > min_cm)
        if spare > short:
            w = [min_cm if x < min_cm
                 else x - (x - min_cm) * short / spare for x in w]
        else:
            w = [total_cm / len(w)] * len(w)   # 欄太多，只能平均分
    tblpr = tbl._tbl.tblPr
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')      # 固定版面，Word 才會照給的欄寬排
    tblpr.append(layout)
    for ci, cm in enumerate(w):
        for row in tbl.rows:
            row.cells[ci].width = Cm(cm)
    return w


def _row_pr(row):
    trpr = row._tr.get_or_add_trPr()
    return trpr


def set_row_cant_split(row):
    """這一列不可被切成兩頁 —— 一格文字從中間斷開最難讀。"""
    el = OxmlElement('w:cantSplit')
    _row_pr(row).append(el)


def set_row_repeat_header(row):
    """標記為標題列：表格跨頁時，續頁會自動重複這一列。"""
    el = OxmlElement('w:tblHeader')
    _row_pr(row).append(el)


def shade_cell(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    tcpr.append(shd)


def style_cell_text(cell, text, *, bold=False, center=False, size=None,
                    vcenter=True):
    # 預設值不能寫成 size=TABLE_PT：預設參數在定義時就固定，use_style() 換不動
    size = TABLE_PT if size is None else size
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if center
                   else WD_ALIGN_PARAGRAPH.LEFT)
    if vcenter:
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    # 儲存格文字支援 '\n' 原生換行（多行儲存格）
    add_runs_with_breaks(p, text, size=size, bold=bold)


CELL_MARGIN_CM = 0.38      # Word 預設儲存格左右內距（0.19 cm × 2）
PT_PER_CM = 28.35


def _para_segments(p):
    """把段落依硬換行切成幾段文字。

    w:br 不會出現在 p.text 裡，直接拿 p.text 去估寬度會把兩段併成一段、
    少算一行，所以照 XML 順序自己走一遍。
    """
    segs, cur = [], ""
    for node in p._p.iter():
        if node.tag == qn('w:t'):
            cur += node.text or ""
        elif node.tag == qn('w:br'):
            segs.append(cur)
            cur = ""
    segs.append(cur)
    return segs


def _wrapped_lines(text, col_cm, pt=None):
    """估一段文字在該欄寬下會折成幾行。

    _disp_len 以半形為 1、全形為 2，所以一個單位約 pt/2 點寬。欄寬未知
    時當作一行。
    """
    pt = TABLE_PT if pt is None else pt
    if not col_cm:
        return 1
    avail = max((col_cm - CELL_MARGIN_CM) * PT_PER_CM, 1.0)
    return max(1, math.ceil(_disp_len(text) * (pt / 2.0) / avail))


def _cell_lines(cell, col_cm):
    n = 0
    for p in cell.paragraphs:
        segs = _para_segments(p)
        n += (1 if not any(x.strip() for x in segs)
              else sum(_wrapped_lines(x, col_cm) for x in segs))
    return max(1, n)


def _col_widths_cm(tbl):
    try:
        return [(c.cells[0].width.cm if c.cells[0].width else None)
                for c in tbl.columns]
    except Exception:
        return None


def set_row_heights_auto(tbl, widths=None):
    """依該列最多的文字行數設定列高：
       1 行 → 1 cm、2 行 → 1.5 cm、3 行 → 2 cm，之後每多一行 +0.5 cm。

    行數用欄寬估折行（widths 為各欄 cm，set_col_widths 會回傳）；沒給就
    從表格本身讀。規則一律用 AT_LEAST（最小高度）而非固定高度：估少了
    Word 仍會自己把列撐高，字不會被切掉，估多了只是多留一點空白。
    """
    widths = widths or _col_widths_cm(tbl)
    for row in tbl.rows:
        max_lines = 1
        for ci, c in enumerate(row.cells):
            col_cm = widths[ci] if widths and ci < len(widths) else None
            max_lines = max(max_lines, _cell_lines(c, col_cm))
        row.height = Cm(1.0 + 0.5 * (max_lines - 1))
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST


def row_heights_inplace(doc, tables=None):
    """既有 docx 的每一張表都套用列高規則（1 行 1 cm，每多一行 +0.5 cm，最小高度）。

    給「就地修改」用：以 XML 直接插入、從別份文件複製過來、或沿用舊版的表格，
    都不會經過 add_table() → set_row_heights_auto()，列高常是寫死的
    （例如 0.6 cm、0.8 cm），與規則不符。這裡直接讀 XML 估行數：
      欄寬　取儲存格 tcW（dxa），沒有就用 tblGrid 依 gridSpan 加總；
      字級　取段落中第一個 run 的 w:sz，沒有就當 TABLE_PT；
      文字　w:t 與公式的 m:t 都算，w:br 視為硬換行。
    tables 給了就只處理這些 w:tbl（例如只處理剛併入的附錄，不動使用者手調過的表）。
    回傳處理的列數。"""
    M_T = "{http://schemas.openxmlformats.org/officeDocument/2006/math}t"
    n = 0
    for tbl in (tables if tables is not None else doc.element.body.iter(qn('w:tbl'))):
        tg = tbl.find(qn('w:tblGrid'))
        grid = ([int(g.get(qn('w:w'))) / 567.0 for g in tg.findall(qn('w:gridCol'))]
                if tg is not None else [])
        for tr in tbl.findall(qn('w:tr')):
            lines, ci = 1, 0
            for tc in tr.findall(qn('w:tc')):
                tcPr = tc.find(qn('w:tcPr'))
                span, w = 1, None
                if tcPr is not None:
                    gs = tcPr.find(qn('w:gridSpan'))
                    span = int(gs.get(qn('w:val'))) if gs is not None else 1
                    tw = tcPr.find(qn('w:tcW'))
                    if tw is not None and tw.get(qn('w:type')) == 'dxa':
                        w = int(tw.get(qn('w:w'))) / 567.0
                if w is None and grid:
                    w = sum(grid[ci:ci + span])
                ci += span
                cell_lines = 0
                for p in tc.findall(qn('w:p')):
                    sz = p.find('.//' + qn('w:sz'))
                    pt = int(sz.get(qn('w:val'))) / 2.0 if sz is not None else TABLE_PT
                    segs, cur = [], ""
                    for node in p.iter():
                        if node.tag in (qn('w:t'), M_T):
                            cur += node.text or ""
                        elif node.tag == qn('w:br'):
                            segs.append(cur)
                            cur = ""
                    segs.append(cur)
                    cell_lines += (1 if not any(x.strip() for x in segs)
                                   else sum(_wrapped_lines(x, w, pt) for x in segs))
                lines = max(lines, cell_lines)
            trPr = tr.find(qn('w:trPr'))
            if trPr is None:
                trPr = OxmlElement('w:trPr')
                tr.insert(0, trPr)
            th = trPr.find(qn('w:trHeight'))
            if th is None:
                th = OxmlElement('w:trHeight')
                cs = trPr.find(qn('w:cantSplit'))      # 結構順序：cantSplit 之後
                if cs is not None:
                    cs.addnext(th)
                else:
                    trPr.insert(0, th)
            th.set(qn('w:val'), str(round((1.0 + 0.5 * (lines - 1)) * 567)))
            th.set(qn('w:hRule'), 'atLeast')
            n += 1
    return n


def _iter_cells(tbl):
    """逐格走訪表格 XML：yield (tr, tc, 欄寬 cm, 是否標題列)。
    欄寬取 tcW（dxa），沒有就用 tblGrid 依 gridSpan 加總；標題列＝有
    w:tblHeader 的列，沒有任何列標記時視第一列為標題列。"""
    tg = tbl.find(qn('w:tblGrid'))
    grid = ([int(g.get(qn('w:w'))) / 567.0 for g in tg.findall(qn('w:gridCol'))]
            if tg is not None else [])
    rows = tbl.findall(qn('w:tr'))
    marked = [tr for tr in rows if tr.find('.//' + qn('w:tblHeader')) is not None]
    for ri, tr in enumerate(rows):
        is_head = (tr in marked) if marked else ri == 0
        ci = 0
        for tc in tr.findall(qn('w:tc')):
            tcPr = tc.find(qn('w:tcPr'))
            span, w = 1, None
            if tcPr is not None:
                gs = tcPr.find(qn('w:gridSpan'))
                span = int(gs.get(qn('w:val'))) if gs is not None else 1
                tw = tcPr.find(qn('w:tcW'))
                if tw is not None and tw.get(qn('w:type')) == 'dxa':
                    w = int(tw.get(qn('w:w'))) / 567.0
            if w is None and grid:
                w = sum(grid[ci:ci + span])
            ci += span
            yield tr, tc, w, is_head


def _para_lines(p, col_cm):
    """估計一個段落 XML 在欄寬 col_cm 下折成幾行（字級取第一個 run 的 w:sz）。"""
    M_T = "{http://schemas.openxmlformats.org/officeDocument/2006/math}t"
    sz = p.find('.//' + qn('w:sz'))
    pt = int(sz.get(qn('w:val'))) / 2.0 if sz is not None else TABLE_PT
    segs, cur = [], ""
    for node in p.iter():
        if node.tag in (qn('w:t'), M_T):
            cur += node.text or ""
        elif node.tag == qn('w:br'):
            segs.append(cur)
            cur = ""
    segs.append(cur)
    if not any(x.strip() for x in segs):
        return 1
    return sum(_wrapped_lines(x, col_cm, pt) for x in segs)


def _set_jc(p, val):
    pPr = p.find(qn('w:pPr'))
    if pPr is None:
        pPr = OxmlElement('w:pPr')
        p.insert(0, pPr)
    jc = pPr.find(qn('w:jc'))
    if jc is None:
        jc = OxmlElement('w:jc')
        rpr = pPr.find(qn('w:rPr'))          # 結構順序：jc 在 rPr 之前
        if rpr is not None:
            rpr.addprevious(jc)
        else:
            pPr.append(jc)
    jc.set(qn('w:val'), val)


def justify_multiline_cells(tables, include_header=False):
    """表格內超過一行的儲存格內容改為左右對齊（w:jc="both"）。

    單行的儲存格維持原本的置中／靠左；只有會折行的段落才改，折行後每一行
    才對得齊左右兩側。標題列預設不動（維持置中），include_header=True 時一併
    處理。tables 為 w:tbl 元素的序列。回傳改動的段落數。

    例外：第一欄夾有公式的表格，第一欄一律置中、多行也不改（「第一欄置中」規則
    優先；v9 結案報告表二十的「斷點數（breaks）」使用者手動改回置中）。"""
    M_OMATH = "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"
    n = 0
    for tbl in tables:
        firsts = [tr.find(qn('w:tc')) for tr in tbl.findall(qn('w:tr'))]
        formula_first = any(c is not None and c.find('.//' + M_OMATH) is not None
                            for c in firsts[1:])
        for tr, tc, w, is_head in _iter_cells(tbl):
            if is_head and not include_header:
                continue
            if formula_first and tc is tr.find(qn('w:tc')):
                continue
            for p in tc.findall(qn('w:p')):
                if _para_lines(p, w) > 1:
                    _set_jc(p, 'both')
                    n += 1
    return n


def _is_body_para(p_el, doc):
    """需要左右對齊的「內文」段落：排除標題（大綱層級）、目錄、圖說／表標題、
    圖片、獨立公式（含 tab 的公式段）、分節段、空段落，以及置中的封面／標題。"""
    pPr = p_el.find(qn('w:pPr'))
    if pPr is not None and (pPr.find(qn('w:outlineLvl')) is not None
                            or pPr.find(qn('w:sectPr')) is not None):
        return False
    style = Paragraph(p_el, doc).style.name.lower()
    if style.startswith(('toc', 'table of', 'caption', 'heading', 'title')) \
            or style in ('figcaption', 'tblcaption'):
        return False
    if 'code' in style:
        return False                          # 程式碼列（等寬字、靠左，絕不能左右對齊）
    if p_el.find('.//' + qn('w:drawing')) is not None:
        return False
    if any((x.text or "").strip().startswith(("TOC", "PAGEREF"))
           for x in p_el.iter(qn('w:instrText'))):
        return False                          # 目錄功能變數、手動目錄列（PAGEREF 頁碼）
    M_OMATH = "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"
    if p_el.find('.//' + M_OMATH) is not None and p_el.find('.//' + qn('w:tab')) is not None:
        return False                          # 獨立公式：中央定位點＋右側式號
    text = "".join(t.text or "" for t in p_el.iter(qn('w:t'))).strip()
    if not text:
        return False
    jc = pPr.find(qn('w:jc')) if pPr is not None else None
    if jc is not None and jc.get(qn('w:val')) == 'center' and len(text) <= 40:
        return False                          # 置中的短行：封面字、目錄標題、頁說
    if jc is not None and jc.get(qn('w:val')) == 'center' \
            and re.match(r'^附?[圖表]\s*[\d一二三四五六七八九十]', text):
        return False                          # 以一般樣式排的圖說／表標題（如「附圖3-1」）
    return True


def justify_body(doc, start_text=None):
    """所有內文段落（含條列、參考文獻）一律左右對齊。表格內的段落不在此處理
    （見 justify_multiline_cells）。start_text 給了就從該文字的段落開始（略過封面
    與目錄）。回傳改動的段落數。"""
    n, started = 0, start_text is None
    for p in doc.element.body.iterchildren():
        if p.tag != qn('w:p'):
            continue
        if not started:
            t = "".join(x.text or "" for x in p.iter(qn('w:t'))).strip()
            started = (t == start_text)
            if not started:
                continue
        if not _is_body_para(p, doc):
            continue
        pPr = p.find(qn('w:pPr'))
        jc = pPr.find(qn('w:jc')) if pPr is not None else None
        if jc is None or jc.get(qn('w:val')) != 'both':
            _set_jc(p, 'both')
            n += 1
    return n


def _is_blank_para(el):
    """沒有文字、圖片、公式、功能變數與分節的空段落（常被拿來當表後空行）。"""
    if el is None or el.tag != qn('w:p'):
        return False
    if "".join(t.text or "" for t in el.iter(qn('w:t'))).strip():
        return False
    for tag in ('w:drawing', 'w:fldChar', 'w:sectPr', 'w:br', 'w:object'):
        if el.find('.//' + qn(tag)) is not None:
            return False
    return el.find('.//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath') is None


def check_table_spacing(doc, pt=AFTER_TABLE_PT):
    """檢查每張表格後面：不得是空段落（隔板段落除外），下一段的段前留白須 ≥ pt。
    回傳問題清單 [(表格序號, 說明)]，空清單＝全部合格。"""
    problems = []
    for i, tbl in enumerate(doc.element.body.iter(qn('w:tbl')), 1):
        if tbl.getparent() is not doc.element.body:
            continue                          # 巢狀表格不管
        nxt = tbl.getnext()
        if _is_blank_para(nxt) and not _is_spacer(nxt):
            problems.append((i, "表後是空段落（應改用下一段的段前留白）"))
            continue
        if nxt is not None and nxt.tag == qn('w:p') and not _is_spacer(nxt):
            sb = Paragraph(nxt, doc).paragraph_format.space_before
            if sb is None or sb.pt < pt:
                problems.append((i, f"表後段落的段前留白 {0 if sb is None else sb.pt:g}pt < {pt}pt"))
    return problems


def _is_spacer(el):
    """_spacer_para_after() 產生的 1pt 隔板段落（兩張表相鄰時必須保留）。"""
    if not _is_blank_para(el):
        return False
    sz = el.find('./' + qn('w:pPr') + '/' + qn('w:rPr') + '/' + qn('w:sz'))
    return sz is not None and int(sz.get(qn('w:val'))) <= 4


def table_spacing_inplace(doc, pt=AFTER_TABLE_PT):
    """修正既有 docx 的表後留白（就地修改用；新建的文件由 build() 處理）：
    刪掉表格後面的空段落，改設下一段的段前留白 pt；表格後面緊接另一張表、或位於
    文件結尾時補 1pt 隔板段落。回傳 (刪除的空段落數, 調整段前留白的段落數)。"""
    removed = fixed = 0
    for tbl in list(doc.element.body.iter(qn('w:tbl'))):
        if tbl.getparent() is not doc.element.body:
            continue
        while _is_blank_para(tbl.getnext()) and not _is_spacer(tbl.getnext()):
            nx = tbl.getnext()
            after = nx.getnext()
            if after is None or after.tag in (qn('w:tbl'), qn('w:sectPr')):
                break                         # 刪了會讓兩張表相黏或表格變成結尾
            nx.getparent().remove(nx)
            removed += 1
        nxt = tbl.getnext()
        if nxt is None or nxt.tag in (qn('w:sectPr'), qn('w:tbl')):
            nxt = _spacer_para_after(tbl)
        if nxt.tag != qn('w:p') or _is_spacer(nxt):
            continue
        pf = Paragraph(nxt, doc).paragraph_format
        if pf.space_before is None or pf.space_before.pt < pt:
            pf.space_before = Pt(pt)
            fixed += 1
    return removed, fixed


def base_document():
    doc = Document()
    # 頁面
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(1.5)
    sec.top_margin = Cm(3.21)
    sec.bottom_margin = Cm(2.5)

    # Normal 樣式 → 14pt，標楷體/Times
    normal = doc.styles['Normal']
    normal.font.size = Pt(BODY_PT)
    normal.font.name = LATIN_FONT
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts'); rpr.append(rfonts)
    rfonts.set(qn('w:ascii'), LATIN_FONT)
    rfonts.set(qn('w:hAnsi'), LATIN_FONT)
    rfonts.set(qn('w:eastAsia'), CJK_FONT)

    # 開檔時自動更新欄位（讓目錄 TOC 自動產生頁碼）
    settings = doc.settings.element
    upd = settings.find(qn('w:updateFields'))
    if upd is None:
        upd = OxmlElement('w:updateFields'); settings.append(upd)
    upd.set(qn('w:val'), 'true')
    return doc


def add_para(doc, text, indent=True):
    """內文段落，一律左右對齊（使用者規定：所有段落都要左右對齊）。
    indent=False 用於書目條目這種「編號必須對齊左邊界」的段落 —— 只取消
    首行縮排，對齊方式同樣是左右對齊（Word 不會拉開段落的最後一行）。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.line_spacing = 1.15
    pf.first_line_indent = Cm(INDENT_CM if indent else 0)
    if not indent:
        pf.space_after = Pt(4)
    # 內文支援 '\n' 原生換行
    add_runs_with_breaks(p, text, size=BODY_PT)
    if LONG_LATIN_RE.search(MATH_RE.sub("", str(text))):
        allow_latin_break(p)
    return p


# 16 字元以上、中間沒有空白的英數字串（程式檔名、函式名、影片檔名）
LONG_LATIN_RE = re.compile(r"[A-Za-z0-9_.\-]{16,}")


def allow_latin_break(p):
    """開啟 Word 的「允許英文單字中間換行」（w:wordWrap w:val="0"）。

    長檔名（GUI_extract_focused_frames、WIN_20261007_19_41_35_Pro.mp4）中間
    沒有空白，Word 只能整串移到下一行，左右對齊時前一行的字距就會被撐開。
    **不要**改用在底線後插零寬空格（U+200B）的做法：Word 以標楷體顯示時
    那個字元會變成看得見的空隙，複製出去的檔名也會夾帶隱形字元（v8 結案
    報告實際踩過：2.2、8.1、8.8 多處檔名中間出現怪空格）。"""
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn('w:wordWrap')) is not None:
        return
    ww = OxmlElement('w:wordWrap')
    ww.set(qn('w:val'), '0')
    # 結構順序：wordWrap 要在 spacing／ind／jc 之前
    for tag in ('w:spacing', 'w:ind', 'w:jc', 'w:rPr'):
        ref = pPr.find(qn(tag))
        if ref is not None:
            ref.addprevious(ww)
            return
    pPr.append(ww)


def _set_outline_level(p, level):
    """設定段落大綱層級（0=層級1、1=層級2…），使目錄 TOC 能抓到。
    不改用內建 Heading 樣式，避免帶入非預期格式。"""
    pPr = p._p.get_or_add_pPr()
    old = pPr.find(qn('w:outlineLvl'))
    if old is not None:
        pPr.remove(old)
    ol = OxmlElement('w:outlineLvl'); ol.set(qn('w:val'), str(level))
    pPr.append(ol)


# 有編號的章：「壹、」「一、」「第一章」「1 」。其餘的 h1（摘要、目錄、參考文獻、
# 附錄）是不編號的前置／後置標題，字級用 FRONT_PT —— 論文裡它比章標題大。
CHAPTER_RE = re.compile(
    r"^\s*(第\s*[一二三四五六七八九十百\d]+\s*章"
    r"|[壹貳參肆伍陸柒捌玖拾]+\s*[、.．]"
    r"|[一二三四五六七八九十]+\s*、"
    r"|\d+\s*[、.．\s])")


def add_h1(doc, text, front=None):
    """章標題：粗體、置中、段前後 18pt，大綱層級 1。
    字級：有編號的章用 H1_PT，不編號的前置／後置標題用 FRONT_PT；
    front=True／False 可強制指定（預設依 CHAPTER_RE 判斷）。"""
    if front is None:
        front = not CHAPTER_RE.match(str(text))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(18)
    pf.space_after = Pt(18)
    # 每一個大點（章）另起新頁。封面／目錄尾端那個明確的分頁符號會跟這個
    # 疊成一張空白頁，由 dedupe_page_breaks() 在最後清掉。
    pf.page_break_before = True
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.size = Pt(FRONT_PT if front else H1_PT)
    run.font.bold = True
    set_run_fonts(run)
    _set_outline_level(p, 0)
    return p


def add_heading(doc, text, level):
    """第 2～4 層標題（1.1／1.1.1／1.1.1.1）：粗體、靠左、段前 6pt／段後 3pt。
    level=2,3,4 → 大綱層級 2,3,4。字級依目前的字級標準；該標準沒有這一層
    （結案報告只有兩層）就報錯，不要自己挑一個字級。"""
    size = {2: H2_PT, 3: H3_PT, 4: H4_PT}.get(level)
    if size is None:
        raise ValueError(
            f"「{STYLES[STYLE]['name']}」字級標準沒有第 {level} 層標題（{text!r}）。"
            "請改寫成上一層標題或內文小項，或改用 \"style\": \"thesis\"。")
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)
    pf.keep_with_next = True      # 標題不可落在頁底、內文卻在下一頁
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.bold = True
    set_run_fonts(run)
    _set_outline_level(p, level - 1)
    return p


def add_h2(doc, text):
    return add_heading(doc, text, 2)


def add_bullets(doc, items, numbered=True):
    """條列。numbered=True（預設）用阿拉伯數字「1. 2. 3.」（對齊範本的
    decimal 自動編號風格）；False 則用項目符號圓點。"""
    for i, it in enumerate(items):
        p = doc.add_paragraph(style='List Paragraph')
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY      # 條列同樣左右對齊
        pf = p.paragraph_format
        pf.line_spacing = 1.15
        pf.left_indent = Cm(1.0)
        pf.first_line_indent = Cm(-0.5)  # 懸掛縮排，折行對齊文字
        prefix = f"{i+1}. " if numbered else "• "
        # 前綴 + 內容（內容支援 '\n' 原生換行）
        add_runs_with_breaks(p, prefix + it, size=BODY_PT)


def _spacer_para_after(el, pt=1):
    """在 el 之後插一個「隔板」空段落：段落標記字級壓到 pt，它本身幾乎不佔
    高度，留白全部交給段前間距決定。"""
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    rPr = OxmlElement('w:rPr')
    for tag in ('w:sz', 'w:szCs'):
        sz = OxmlElement(tag)
        sz.set(qn('w:val'), str(int(pt * 2)))
        rPr.append(sz)
    pPr.append(rPr)
    p.append(pPr)
    el.addnext(p)
    return p


def set_space_before_after_tables(doc, tables, pt=AFTER_TABLE_PT):
    """表格後面緊接的那一段，段前一律留白。

    不用「表後插一個 14pt 空段落」那招 —— 空段落整行約 0.57cm，比需要的留白
    多，而且分頁時會自己掉到下一頁頂端變成一條孤行。改成直接設下一段的段前
    間距，Word 重排時不會留下殘跡。
    兩種情況要補隔板段落：表格後面緊接另一張表格（Word 會把相鄰的兩張表併成
    一張），以及表格剛好是本文的最後一個元素（表格不能當 body 的結尾）。
    下一段原本的段前間距若已經更大（例如章標題 18pt）就不動它。
    """
    for tbl in tables:
        el = tbl._tbl
        nxt = el.getnext()
        if nxt is None or nxt.tag in (qn('w:sectPr'), qn('w:tbl')):
            nxt = _spacer_para_after(el)
        if nxt.tag != qn('w:p'):
            continue
        pf = Paragraph(nxt, doc).paragraph_format
        if pf.space_before is None or pf.space_before.pt < pt:
            pf.space_before = Pt(pt)


def add_table_caption(doc, caption):
    """表格標號：放在表格『上方』獨立一段、置中、粗體（12pt）。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    # 表標題不能跟表格拆開：Word 的預設會讓標題留在頁底、表格掉到下一頁
    p.paragraph_format.keep_with_next = True
    add_runs_with_breaks(p, caption, size=CAPTION_PT, bold=True)
    return p


def add_table(doc, block):
    header = block.get("header", [])
    rows = block.get("rows", [])
    caption = block.get("caption")
    ncols = len(header) if header else (len(rows[0]) if rows else 1)

    # 標號放表格上方（不再佔表格第一列）
    if caption:
        add_table_caption(doc, caption)

    total = len(rows) + (1 if header else 0)
    tbl = doc.add_table(rows=total, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'

    r = 0
    if header:
        for ci, htext in enumerate(header):
            cell = tbl.rows[r].cells[ci]
            style_cell_text(cell, htext, bold=True, center=True)
            shade_cell(cell, SHADE)
        r += 1
    # 最左欄是項目名稱，靠左才對得齊；其餘欄位置中。
    # 例外：最左欄有任何一格含公式（$...$，如 $T_{sens}$、λ）時整欄置中 ——
    # 公式物件與一般文字標題混在同一欄，靠左時起點對不齊，置中最整齊。
    first_center = any(MATH_RE.search(str(row[0]).replace("\\$", ""))
                       for row in rows if row)
    for di, datarow in enumerate(rows):
        for ci, val in enumerate(datarow):
            cell = tbl.rows[r].cells[ci]
            style_cell_text(cell, str(val), bold=False,
                            center=(ci > 0 or first_center))
            # 範本資料列為統一白底（非斑馬紋）
            shade_cell(cell, "FFFFFF")
        r += 1
    widths = set_col_widths(tbl, header, rows)
    set_row_heights_auto(tbl, widths)  # 1行1cm、2行1.5cm、3行2cm
    justify_multiline_cells([tbl._tbl])  # 超過一行的儲存格改左右對齊
    for row in tbl.rows:
        set_row_cant_split(row)
    if header:
        set_row_repeat_header(tbl.rows[0])
    # 整張表黏成一塊：最後一列以外每一列都「與下段同頁」。Word 沒有
    # 「表格不分頁」這個屬性，這是慣用的等效做法 —— 放不下就整張挪到
    # 下一頁，而不是從中間切開。
    for row in tbl.rows[:-1]:
        for cell in row.cells:
            for para in cell.paragraphs:
                para.paragraph_format.keep_with_next = True
    return tbl


GANTT_FILL = "FFC000"  # 進行中色塊（橘黃），對齊範本時程甘特圖


def add_gantt(doc, block):
    """甘特圖（時程表）。對齊範本「表 四、時程規畫表」樣式：
       caption 跨欄 → 年列 → 月列 → 每個工作項目一列，進行月份填 FFC000。

    JSON:
      {"type": "gantt",
       "caption": "表 X、時程規畫表",          # 選填
       "year": "2026",                          # 年（單一年；跨月）
       "months": ["07","08","09","10","11","12"],
       "tasks": [
         {"name": "工作項目A", "active": [0,1]},  # active = months 索引（0-based）
         {"name": "工作項目B", "active": [2]}
       ]}
    """
    caption = block.get("caption")
    year = block.get("year", "")
    months = block.get("months", [])
    tasks = block.get("tasks", [])
    ncols = 1 + len(months)  # 第一欄工作項目 + 各月

    # 標號放表格上方（不再佔表格列）
    if caption:
        add_table_caption(doc, caption)

    total = len(tasks) + 2  # 年列 + 月列 + 各工作項目列
    tbl = doc.add_table(rows=total, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'

    r = 0
    # 年列：c0「年」、c1.. 合併顯示年份
    yrow = tbl.rows[r].cells
    style_cell_text(yrow[0], "年", bold=True, center=True)
    ya = yrow[1]
    for c in yrow[2:]:
        ya = ya.merge(c)
    style_cell_text(ya, str(year), bold=True, center=True)
    r += 1
    # 月列：c0「月」、c1.. 各月份
    mrow = tbl.rows[r].cells
    style_cell_text(mrow[0], "月", bold=True, center=True)
    for mi, m in enumerate(months):
        style_cell_text(mrow[mi + 1], str(m), bold=False, center=True)
    r += 1
    # 工作項目列
    for task in tasks:
        trow = tbl.rows[r].cells
        style_cell_text(trow[0], task.get("name", ""), bold=True, center=True)
        active = set(task.get("active", []))
        for mi in range(len(months)):
            cell = trow[mi + 1]
            style_cell_text(cell, "", center=True)
            if mi in active:
                shade_cell(cell, GANTT_FILL)
        r += 1
    set_row_heights_auto(tbl)
    return tbl


FLOW_BOX_FILL = "D9E2F3"  # 流程圖方塊底色（淡藍）


def _set_cell_border_all(cell, color="404040", sz=6):
    """為單格設定四周框線（畫流程圖方塊用）。"""
    tcPr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right'):
        e = OxmlElement(f'w:{edge}')
        e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), str(sz))
        e.set(qn('w:space'), '0'); e.set(qn('w:color'), color)
        borders.append(e)
    tcPr.append(borders)


def add_flowchart(doc, block):
    """縱向流程圖（適合 docx）：每個步驟一個方塊（淡藍底、置中、有框），
    方塊之間以置中箭頭「↓」連接；下方放圖標號（如「圖 一、…」）。

    JSON:
      {"type": "flowchart",
       "caption": "圖 一、系統開發架構圖",   # 圖標號（放圖下方）；選填
       "steps": ["方塊一文字", "方塊二文字", ...],
       "box_width_cm": 13}                    # 方塊寬度，選填
    """
    steps = block.get("steps", [])
    caption = block.get("caption")
    box_w = block.get("box_width_cm", 13)
    if not steps:
        return

    for i, st in enumerate(steps):
        # 方塊 = 置中的單格表格
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.rows[0].cells[0]
        cell.width = Cm(box_w)
        shade_cell(cell, FLOW_BOX_FILL)
        _set_cell_border_all(cell)
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        # 方塊文字支援 '\n' 原生換行
        add_runs_with_breaks(p, str(st), size=BODY_PT)
        # 箭頭（最後一個方塊後不加）
        if i < len(steps) - 1:
            ap = doc.add_paragraph()
            ap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            ap.paragraph_format.space_before = Pt(0)
            ap.paragraph_format.space_after = Pt(0)
            ar = ap.add_run("↓")
            ar.font.size = Pt(16)
            ar.font.bold = True
            set_run_fonts(ar)
    # 圖標號（放圖下方，置中粗體）
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(6)
        cr = cp.add_run(caption)
        cr.font.size = Pt(CAPTION_PT)
        cr.font.bold = True
        set_run_fonts(cr)
    doc.add_paragraph()


def _add_field(run, instr, placeholder=""):
    """在 run 裡塞一個 Word 功能變數：begin → instrText → separate →
    佔位文字 → end。目錄與頁碼都走這裡，兩邊的寫法才不會各自飄。"""
    b = OxmlElement('w:fldChar'); b.set(qn('w:fldCharType'), 'begin')
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve')
    it.text = instr
    s = OxmlElement('w:fldChar'); s.set(qn('w:fldCharType'), 'separate')
    txt = OxmlElement('w:t'); txt.text = placeholder
    e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), 'end')
    for el in (b, it, s, txt, e):
        run._r.append(el)


def add_page_numbers(doc, size=None):
    """正文每一頁的頁尾正中央放頁碼；封面與目錄那一節留白不編。

    用 PAGE 功能變數而不是寫死的數字 —— 內容一改頁數就跟著變。
    is_linked_to_previous 要設 False，不然這一節會沿用上一節的頁尾（預設
    就是沿用，於是什麼都不會出現）；封面那一節也要設，才不會反過來被正文
    的頁尾帶著跑。
    """
    secs = list(doc.sections)
    # split_front_matter() 切過才有兩節；沒切成就整份都編，總比一頁都沒有好
    body_from = 1 if len(secs) > 1 else 0
    for i, sec in enumerate(secs):
        footer = sec.footer
        footer.is_linked_to_previous = False
        p = (footer.paragraphs[0] if footer.paragraphs
             else footer.add_paragraph())
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        # Normal 帶 1cm 首行縮排，頁尾繼承下來頁碼會偏右，看起來沒對齊
        pf.first_line_indent = Cm(0)
        if i < body_from:
            continue            # 封面與目錄：頁尾留白
        run = p.add_run()
        _add_field(run, "PAGE", "1")
        run.font.size = Pt(PAGE_PT if size is None else size)
        set_run_fonts(run)


def _insert_in_order(parent, el, before_tags):
    """照 OOXML 規定的子元素順序插入 —— 順序錯了 Word 會說檔案有問題。"""
    anchor = next((c for c in parent.iterchildren() if c.tag in before_tags),
                  None)
    if anchor is None:
        parent.append(el)
    else:
        anchor.addprevious(el)


# sectPr 裡排在 w:type 之後的元素
_AFTER_TYPE = tuple(qn(x) for x in (
    'w:pgSz', 'w:pgMar', 'w:paperSrc', 'w:pgBorders', 'w:lnNumType',
    'w:pgNumType', 'w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote',
    'w:titlePg', 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid',
    'w:printerSettings', 'w:sectPrChange'))
_AFTER_PGNUM = _AFTER_TYPE[6:]          # 排在 w:pgNumType 之後的
_AFTER_SECTPR = (qn('w:pPrChange'),)    # pPr 裡排在 w:sectPr 之後的


def _first_body_para(doc):
    """正文的第一段 = 第一個大點（摘要）。
    目錄項目（style 以 toc 開頭）的文字也像大點，但那是目錄，不算。"""
    for el in doc.element.body.iterchildren():
        if el.tag != qn('w:p'):
            continue
        if Paragraph(el, doc).style.name.lower().startswith('toc'):
            continue
        pPr = el.find(qn('w:pPr'))
        if pPr is None:
            continue
        o = pPr.find(qn('w:outlineLvl'))
        if o is not None and o.get(qn('w:val')) == '0':
            return el
    return None


def split_front_matter(doc):
    """把封面＋目錄切成獨立的一節，正文（摘要）從第 1 頁重新起算。

    分節符號放在一個**新的空段落**裡，不要塞進目錄最後那一段 —— 目錄是
    Word 功能變數，更新時整段結果會被換掉，分節符號會跟著不見。
    分節符號（nextPage）自己就會換頁，所以摘要那一段的「分頁前置」要拿
    掉，不然兩個疊起來會多出一張空白頁。
    """
    first = _first_body_para(doc)
    body = doc.element.body
    body_sect = body.find(qn('w:sectPr'))
    if first is None or body_sect is None:
        return None
    kids = list(body.iterchildren())
    if not any(k.tag == qn('w:p') for k in kids[:kids.index(first)]):
        # 沒有封面也沒有目錄 —— 正文就是第一頁，不需要（也不能）分節，
        # 不然會在最前面插一張空白頁出來
        return None
    front = copy.deepcopy(body_sect)
    # 頁首頁尾的參照與頁碼起算是「這一節自己的事」，複製過去會互相干擾
    for tag in ('w:headerReference', 'w:footerReference', 'w:pgNumType'):
        for e in front.findall(qn(tag)):
            front.remove(e)
    typ = front.find(qn('w:type'))
    if typ is None:
        typ = OxmlElement('w:type')
        _insert_in_order(front, typ, _AFTER_TYPE)
    typ.set(qn('w:val'), 'nextPage')

    holder = OxmlElement('w:p')
    hpPr = OxmlElement('w:pPr')
    holder.append(hpPr)
    _insert_in_order(hpPr, front, _AFTER_SECTPR)
    first.addprevious(holder)
    Paragraph(first, doc).paragraph_format.page_break_before = False

    pgnum = body_sect.find(qn('w:pgNumType'))
    if pgnum is None:
        pgnum = OxmlElement('w:pgNumType')
        _insert_in_order(body_sect, pgnum, _AFTER_PGNUM)
    pgnum.set(qn('w:start'), '1')
    return first


def dedupe_page_breaks(doc):
    """章標題自己會分頁，封面與目錄尾端又各有一個明確的分頁符號 —— 兩個疊
    起來會多出一張空白頁。保留章標題那一邊（它才是規則），把前面那個只為
    了分頁而存在的空段落移掉；那一段若還有字就只拿掉分頁符號。"""
    body = doc.element.body
    kids = list(body.iterchildren())
    removed = 0
    for i, el in enumerate(kids[:-1]):
        if el.tag != qn('w:p'):
            continue
        brs = [b for b in el.findall('.//' + qn('w:br'))
               if b.get(qn('w:type')) == 'page']
        if not brs:
            continue
        nxt = kids[i + 1]
        if nxt.tag != qn('w:p'):
            continue
        if not Paragraph(nxt, doc).paragraph_format.page_break_before:
            continue
        if Paragraph(el, doc).text.strip():
            for b in brs:
                b.getparent().remove(b)
        else:
            body.remove(el)
        removed += 1
    return removed


def add_cover(doc, title, subtitle, date=None):
    """封面：台科大 Logo 置中 + 大標 + 副標（+ 選填日期），自成一頁。"""
    # 上方留白
    for _ in range(3):
        doc.add_paragraph()
    # 台科大 Logo（置中）
    if os.path.exists(NTUST_LOGO):
        lp = doc.add_paragraph()
        lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        lp.add_run().add_picture(NTUST_LOGO, width=Cm(5.0))
    for _ in range(2):
        doc.add_paragraph()
    # 大標
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(title)
    run.font.size = Pt(COVER_PT[0])
    run.font.bold = True
    set_run_fonts(run)
    # 副標
    if subtitle:
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run2 = p2.add_run(subtitle)
        run2.font.size = Pt(COVER_PT[1])
        set_run_fonts(run2)
    # 日期（選填，置於下方）
    if date:
        for _ in range(4):
            doc.add_paragraph()
        pd = doc.add_paragraph()
        pd.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rd = pd.add_run(date)
        rd.font.size = Pt(COVER_PT[2])
        set_run_fonts(rd)
    doc.add_page_break()


TOC_LINE_SPACING = 1.5   # 目錄、圖目錄、表目錄的行距（單行太擠，條目多時不好找）


def set_toc_spacing(doc, line_spacing=TOC_LINE_SPACING):
    """目錄條目的樣式（toc 1～3；圖目錄、表目錄用 TOC \\t 收集時也是 toc 1，用 \\c
    收集時是 table of figures）預先定義好行距，Word 更新目錄時就照這個排。
    樣式名稱必須是 Word 內建的小寫名稱，Word 才認得是目錄樣式。"""
    from docx.enum.style import WD_STYLE_TYPE
    have = {s.name.lower(): s for s in doc.styles}
    for name, level in (("toc 1", 1), ("toc 2", 2), ("toc 3", 3), ("table of figures", 1)):
        st = have.get(name)
        if st is None:
            # builtin=True：不加 w:customStyle。標成自訂樣式的話，Word 更新目錄時
            # 會改用它自己內建的同名樣式，存檔後這裡設的行距與字級全部消失。
            st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH, builtin=True)
            st.base_style = doc.styles['Normal']
            st.hidden = False
            st.unhide_when_used = True
            st.priority = 39
            if level > 1:
                st.paragraph_format.left_indent = Cm(0.85 * (level - 1))
        pf = st.paragraph_format
        pf.line_spacing = line_spacing
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.first_line_indent = Cm(0)      # Normal 的首行縮排不要帶進目錄
        # 目錄條目字級：論文 toc 1＝14、toc 2／3＝12；結案報告不設，跟內文走
        if TOC_PT and name != "table of figures":
            st.font.size = Pt(TOC_PT[level - 1])


def add_toc(doc, title="目錄"):
    """加入 Word 原生目錄欄位（依 Heading 1/2 自動生成）。
    開檔時 Word 會提示更新欄位，或按 F9 更新即可顯示頁碼。"""
    # 目錄標題
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hr = h.add_run(title)
    hr.font.size = Pt(FRONT_PT)
    hr.font.bold = True
    set_run_fonts(hr)
    doc.add_paragraph()
    # TOC 欄位（fldChar）
    p = doc.add_paragraph()
    run = p.add_run()
    # 收到第幾層：字級標準有第三層（論文）就收 1-3，否則 1-2。
    # 超連結、隱藏 webhidden、用 outline level 擷取
    depth = 3 if H3_PT else 2
    _add_field(run, rf'TOC \o "1-{depth}" \h \z \u',
               '請於 Word 中按右鍵→更新功能變數，或 F9 以產生目錄。')
    set_run_fonts(run)
    run.font.size = Pt(BODY_PT)
    # 讓 Word 開檔時自動更新欄位
    doc.add_page_break()


# ---------------------------------------------------------------------------
#  圖片
# ---------------------------------------------------------------------------
TEXT_WIDTH_CM = 21.0 - 2.5 - 1.5      # A4 扣掉左右邊界


def add_figure(doc, block):
    """置中插圖 + 下方圖說。

    width_cm 沒給就按原圖比例縮到正文寬度（17cm）以內 —— 給死寬度的話
    換一張比較高的圖就會爆出頁面。
    """
    path = block["path"]
    if not os.path.isfile(path):
        raise FileNotFoundError(f"找不到圖檔: {path}")
    want = float(block.get("width_cm") or TEXT_WIDTH_CM)
    want = min(want, TEXT_WIDTH_CM)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    # 圖與它的圖說不可分頁
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(path, width=Cm(want))

    if block.get("caption"):
        c = doc.add_paragraph()
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraph_format.first_line_indent = Cm(0)
        c.paragraph_format.space_after = Pt(10)
        add_runs_with_breaks(c, block["caption"], size=CAPTION_PT, bold=True)


# ---------------------------------------------------------------------------
#  數學公式（Word 原生 OMML，不是圖片也不是純文字）
# ---------------------------------------------------------------------------
_MML2OMML_CACHE = []


def _mml2omml_xsl():
    """找 Office 附的 MathML→OMML 轉換表。

    走 Office 自己那份 XSLT，產出的是 Word 原生公式物件（在 Word 裡點兩下
    會開公式編輯器、可以改）。自己拼 OMML 很容易產生 Word 讀得進去但編輯器
    認不出來的半成品。
    """
    if _MML2OMML_CACHE:
        return _MML2OMML_CACHE[0]
    import glob as _glob
    pats = [r"C:\Program Files\Microsoft Office\root\Office*\MML2OMML.XSL",
            r"C:\Program Files (x86)\Microsoft Office\root\Office*\MML2OMML.XSL",
            r"C:\Program Files\Microsoft Office\Office*\MML2OMML.XSL",
            r"C:\Program Files (x86)\Microsoft Office\Office*\MML2OMML.XSL"]
    for pat in pats:
        hit = sorted(_glob.glob(pat))
        if hit:
            _MML2OMML_CACHE.append(hit[-1])
            return hit[-1]
    raise RuntimeError(
        "找不到 MML2OMML.XSL（Office 的 MathML→OMML 轉換表）。"
        "沒有它無法產生 Word 原生公式。")


def set_omml_size(omath, size):
    """把公式裡每個數學 run 的字級設成 size（pt）。

    公式物件不吃段落樣式的字級 —— 不設就一律吃 Normal 的 14pt，於是
    表格裡（12pt）的公式會比同一格的文字明顯大一截。每個 m:r 底下補一個
    w:rPr/w:sz 才會跟著表格字級走。w:sz 的單位是半點，所以要乘 2。
    """
    M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
    half = str(int(round(size * 2)))
    for mr in omath.iter(f"{M}r"):
        rpr = mr.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            # w:rPr 必須排在 m:rPr 之後、m:t 之前，順序錯 Word 會修復檔案
            mpr = mr.find(f"{M}rPr")
            mr.insert(1 if mpr is not None else 0, rpr)
        for tag in ("w:sz", "w:szCs"):
            e = rpr.find(qn(tag))
            if e is None:
                e = OxmlElement(tag)
                rpr.append(e)
            e.set(qn("w:val"), half)
    return omath


def latex_to_omml(latex: str, size=None):
    """LaTeX → <m:oMath> 元素。size 有給就把公式字級鎖成該值（pt）。"""
    from lxml import etree
    import latex2mathml.converter as conv
    mathml = conv.convert(latex)
    tree = etree.fromstring(mathml.encode("utf-8"))
    xslt = etree.XSLT(etree.parse(_mml2omml_xsl()))
    root = xslt(tree).getroot()
    # 轉出來可能是 <m:oMathPara>（含段落設定）或直接是 <m:oMath>。
    # 要塞進既有段落的話取裡面那層 oMath，不然 Word 會把它當另一段。
    M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
    if root.tag == f"{M}oMathPara":
        inner = root.find(f"{M}oMath")
        if inner is not None:
            root = inner
    return set_omml_size(root, size) if size else root


def add_equation(doc, block):
    """獨立一行的置中公式，可選右側編號。

    JSON:
      {"type":"equation", "latex":"...", "number":"(1)"}
      {"type":"equation", "items":[{"latex":"...","number":"(1)"}, ...]}
      多行用 items，排在連續的段落裡，共用同一組定位點。
    """
    items = block.get("items") or [block]
    for it in items:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.space_before = Pt(4)
        pf.space_after = Pt(4)
        # 置中定位點放在正文中線、右對齊定位點放在右邊界 —— 公式本體靠
        # 中線定位，編號靠右，不論公式多寬都不會互相推擠。
        tabs = p.paragraph_format.tab_stops
        from docx.enum.text import WD_TAB_ALIGNMENT
        tabs.add_tab_stop(Cm(TEXT_WIDTH_CM / 2), WD_TAB_ALIGNMENT.CENTER)
        tabs.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)
        p.add_run().add_tab()
        p._p.append(latex_to_omml(it["latex"], size=BODY_PT))
        if it.get("number"):
            r = p.add_run()
            r.add_tab()
            run2 = p.add_run(it["number"])
            run2.font.size = Pt(BODY_PT)
            set_run_fonts(run2)
    if block.get("caption"):
        c = doc.add_paragraph()
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraph_format.first_line_indent = Cm(0)
        add_runs_with_breaks(c, block["caption"], size=CAPTION_PT, bold=True)


def build(content, out_path):
    # 每次建檔都重設一次：同一個行程先後建論文與報告時，字級才不會沿用上一份
    use_style(content.get("style", DEFAULT_STYLE))
    doc = base_document()
    if content.get("title"):
        add_cover(doc, content["title"], content.get("subtitle", ""),
                  content.get("date"))
    # 目錄：預設加入（可用 "toc": false 關閉）
    if content.get("toc", True) and content.get("title"):
        set_toc_spacing(doc)
        add_toc(doc)
    tables = []          # 表格後那一段要補段前留白，最後統一處理
    for blk in content.get("blocks", []):
        t = blk.get("type")
        if t == "h1":
            add_h1(doc, blk["text"], front=blk.get("front"))
        elif t in ("h2", "h3", "h4"):
            add_heading(doc, blk["text"], int(t[1]))
        elif t == "para":
            add_para(doc, blk["text"], indent=blk.get("indent", True))
        elif t == "bullets":
            add_bullets(doc, blk["items"], numbered=blk.get("numbered", True))
        elif t == "table":
            tables.append(add_table(doc, blk))
        elif t == "gantt":
            tables.append(add_gantt(doc, blk))
        elif t == "flowchart":
            add_flowchart(doc, blk)
        elif t == "figure":
            add_figure(doc, blk)
        elif t == "equation":
            add_equation(doc, blk)
        else:
            raise ValueError(f"未知區塊類型: {t}")
    set_space_before_after_tables(doc, tables)
    justify_body(doc)            # 所有內文段落左右對齊（含條列、書目）
    for i, msg in check_table_spacing(doc):
        print(f"⚠ 表 {i}：{msg}")
    dedupe_page_breaks(doc)      # 要在章標題都設好分頁之後才能判斷哪個重複
    split_front_matter(doc)      # 要在 add_page_numbers 之前：它要切出第二節
    add_page_numbers(doc)
    doc.save(out_path)
    return out_path


DEMO = {
    "title": "提案報告",
    "subtitle": "範本風格示範",
    "blocks": [
        {"type": "h1", "text": "摘要"},
        {"type": "para", "text": "本文件為「{name}」字級標準之示範，展示標楷體內文、標題層級、條列與表格之排版風格。內文採 {body}pt、行距 1.15、首行縮排與左右對齊。"},
        {"type": "h1", "text": "壹、開發內容與方法"},
        {"type": "h2", "text": "1.1 系統開發架構概述"},
        {"type": "para", "text": "本段為節內文示範，說明系統架構與方法。"},
        {"type": "h2", "text": "1.2 模型選擇依據"},
        {"type": "para", "text": "採用以下設計，理由如下："},
        {"type": "bullets", "items": ["第一項理由說明。", "第二項理由說明。", "第三項理由說明。"]},
        # 以下兩個只有論文標準有；結案報告的示範會拿掉
        {"type": "h3", "text": "1.2.1 第三層標題示範"},
        {"type": "h4", "text": "1.2.1.1 第四層標題示範"},
        {"type": "para", "text": "第三、四層標題只在論文字級標準中使用。"},
        {"type": "h1", "text": "貳、系統規格"},
        {"type": "para", "text": "需求對應如表 一："},
        {"type": "table",
         "caption": "表 一、開發需求對應表",
         "header": ["項目名稱", "技術需求說明", "對應規劃與成果"],
         "rows": [
             ["人物偵測", "30 公尺內辨識", "YOLOv8，已完成"],
             ["反應時間", "延遲 < 200ms", "實測 45~100ms，符合"],
             ["畫面更新率", "FPS 不低於 25", "平均 40~60 FPS，符合"],
         ]},
        {"type": "h1", "text": "參考文獻"},
        {"type": "para", "indent": False,
         "text": "[1] 作者, 「論文題目」, 期刊名稱, 卷(期), 頁碼, 年份。"},
    ],
}


def demo_content(style=DEFAULT_STYLE):
    """依字級標準產生示範內容：填入字級數字；沒有第三、四層的標準拿掉那幾段。"""
    s = STYLES[style]
    c = copy.deepcopy(DEMO)
    c["style"] = style
    keep = []
    for b in c["blocks"]:
        if b["type"] in ("h3", "h4") and s[b["type"]] is None:
            continue
        if b["type"] == "para" and "第三、四層" in b["text"] and s["h3"] is None:
            continue
        if "text" in b:
            b["text"] = b["text"].format(name=s["name"], body=s["body"])
        keep.append(b)
    c["blocks"] = keep
    return c


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--json", help="內容 JSON 檔路徑")
    ap.add_argument("--out", help="輸出 .docx 路徑")
    ap.add_argument("--demo", help="產生示範文件到指定路徑")
    ap.add_argument("--style", choices=list(STYLES),
                    help="字級標準：report＝結案報告（預設）、thesis＝論文；"
                         "有給就蓋過 JSON 裡的 \"style\"")
    args = ap.parse_args()

    if args.demo:
        path = build(demo_content(args.style or DEFAULT_STYLE), args.demo)
        print("DEMO 產出:", path)
        return
    if not args.json or not args.out:
        ap.error("需要 --json 與 --out（或用 --demo）")
    with open(args.json, encoding="utf-8") as f:
        content = json.load(f)
    if args.style:
        content["style"] = args.style
    path = build(content, args.out)
    print("產出:", path)


if __name__ == "__main__":
    main()
