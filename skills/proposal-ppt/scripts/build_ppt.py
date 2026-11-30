# -*- coding: utf-8 -*-
"""
build_ppt.py — 將結構化內容套用「DAL 實驗室提案簡報」風格，輸出 .pptx

做法：以 assets/template.pptx 為母片（其 slide master / title layout 已內含
右下角 DAL Logo、封面左下台科大校徽、深藍標題橫幅、頁碼版面），複製為新檔後
清空原內容頁，再依 JSON 重新生成投影片。Logo 因內嵌於母片，每頁自動出現於右下角。

風格規格（實測自 標準格式文件\熱像模組應用開發.pptx）：
  版面 16:9 (13.33 x 7.5 in)
  主題色：深藍 212745 / 亮藍 4E67C8,5ECCF3 / 綠 A7EA52
  字型：中文 微軟正黑體（標題標楷體）、西文 Times New Roman
  封面：大標 44pt 置中、日期 24pt；左下台科大校徽、右下完整 DAL Logo
  內容頁：頂部滿版深藍標題橫幅(白字)、內文 20pt、右下頁碼、右下簡版 DAL Logo
  圖說 16pt 粗體置中、參考文獻 16pt
  結尾頁：Thanks for Listening 44pt 紅色粗體

------------------------------------------------------------------
JSON schema:
{
  "title": "熱影像血管辨識系統",          # 封面大標
  "subtitle": "方法測試與初步成果",        # 封面副標（選填）
  "date": "報告日期：2025/06/10",          # 封面日期（選填）
  "toc": ["專案目標", "方法", "成果"],     # 目錄（選填；給了就自動生一頁目錄）
  "toc_title": "Outline",                  # 目錄頁標題（選填，預設「目錄」）
  "slides": [
    {"type": "section", "title": "壹、研究目標"},      # 章節分隔頁（選填）
    {"type": "content", "title": "研究目標",
     "bullets": ["第一點", "第二點"],                   # 條列（選填）
     "body": "一段說明文字",                            # 段落（選填）
     "image": "C:/path/figure.png",                     # 主圖（選填）
     "caption": "圖一、xxx",                             # 圖說（選填）
     "wide": true},                                     # 圖橫跨整頁寬（選填）
    {"type": "table", "title": "經費估價",
     "header": ["類別","金額"], "rows": [["人事費","10萬"]]},
    {"type": "thanks", "text": "Thanks for Listening"}  # 結尾頁（選填）
  ]
}

換行說明：
  - bullets 為「原生項目符號（PPT buChar）」段落，折行會自動懸掛對齊文字起點。
  - 在 body / bullets 文字中插入 "\\n" → 會轉成 PPT 原生換行 <a:br/>（Shift+Enter），
    而非手打符號或靠自動折行。例："第一行\\n第二行" 會在同一段落內原生換行。

用法:
  python build_ppt.py --json content.json --out 報告.pptx
  python build_ppt.py --demo 示範.pptx
"""
import argparse, json, os, copy

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "..", "assets")
TEMPLATE = os.path.join(ASSETS, "template.pptx")

# ---- palette / fonts ----（顏色以 PowerPoint 實際渲染為準）
TITLE_RED = RGBColor(0xCC, 0x00, 0x00)  # 頁面標題、封面大標：紅色 CC0000
LINE_BLUE = RGBColor(0x26, 0x4C, 0x7D)  # 標題下方漸層細線起點色
END_RED = RGBColor(0xFF, 0x00, 0x00)    # 結尾頁 Thanks：FF0000
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
# 內文/條列/目錄/圖說/頁碼：黑色 000000
DARK = RGBColor(0x00, 0x00, 0x00)
# 保留別名以免他處引用
NAVY = LINE_BLUE
RED = END_RED
# 中文一律標楷體、西文/數字一律 Times New Roman（逐頁皆套用）
CJK = "標楷體"
CJK_TITLE = "標楷體"
LATIN = "Times New Roman"

SW = Inches(13.33)
SH = Inches(7.5)

# 角標素材
#   右下 = DAL 實驗室 Logo（內容頁簡版 / 封面結尾完整版）
#   左下 = 台科大校徽（內容頁圓徽 / 封面結尾長條含文字版）
LOGO_SIMPLE = os.path.join(ASSETS, "dal_logo_simple.png")   # DAL 三字
LOGO_FULL = os.path.join(ASSETS, "dal_logo_full.png")       # Design Automation Laboratory
NTUST_EMBLEM = os.path.join(ASSETS, "ntust_emblem.png")     # 台科大圓徽（無文字）
NTUST_FULL = os.path.join(ASSETS, "ntust_logo.png")         # 台科大長條校徽（含文字）


def set_font(run, size=None, bold=None, color=None, cjk=CJK, latin=LATIN):
    f = run.font
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if color is not None:
        f.color.rgb = color
    f.name = latin
    # eastAsia
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn('a:ea'))
    if ea is None:
        ea = rPr.makeelement(qn('a:ea'), {}); rPr.append(ea)
    ea.set('typeface', cjk)
    la = rPr.find(qn('a:latin'))
    if la is None:
        la = rPr.makeelement(qn('a:latin'), {}); rPr.append(la)
    la.set('typeface', latin)


def add_text_with_breaks(p, text, **font_kw):
    """把 text 寫入段落 p，內含的 '\\n' 轉成 PPT 原生換行 <a:br/>（soft line
    break，等同 Shift+Enter），而非靠自動折行或手打符號。每段文字套用相同字型。

    回傳建立的第一個 run（方便呼叫端需要時引用）。
    """
    parts = str(text).split("\n")
    first_run = None
    for i, seg in enumerate(parts):
        if i > 0:
            # 在前一段之後插入原生換行
            br = p._p.makeelement(qn('a:br'), {})
            p._p.append(br)
        r = p.add_run(); r.text = seg
        set_font(r, **font_kw)
        if first_run is None:
            first_run = r
    return first_run


# ---- PPT 原生公式（OMML）----
NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _omml_para_xml(formula, align="ctr", size_pt=24, space_pt=10):
    """產生一段含原生 OMML 公式的 <a:p>（mc:AlternateContent 封裝，Fallback
    放純文字相容舊版）。內容字面與 formula 完全相同。
    size_pt：公式字級（OMML 跟隨 run 字級）；space_pt：段前/段後間距。"""
    from xml.sax.saxutils import escape
    f = escape(str(formula))
    jc = align if align in ("left", "center", "right") else "center"
    sz = int(size_pt * 100)
    sa = int(space_pt * 100)
    # 段前/段後間距 + run 字級（透過 m:rPr 對應的 a:rPr 設定）
    ppr = (f'<a:pPr algn="{align}">'
           f'<a:spcBef><a:spcPts val="{sa}"/></a:spcBef>'
           f'<a:spcAft><a:spcPts val="{sa}"/></a:spcAft>'
           f'</a:pPr>')
    return (
        f'<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:a14="{NS_A14}" '
        f'xmlns:m="{NS_M}" xmlns:a="{NS_A}">'
        f'<mc:Choice Requires="a14">'
        f'<a:p>{ppr}'
        f'<a14:m><m:oMathPara><m:oMathParaPr><m:jc m:val="{jc}"/></m:oMathParaPr>'
        f'<m:oMath><m:r><m:rPr><m:sty m:val="p"/></m:rPr>'
        f'<a:rPr xmlns:a="{NS_A}" sz="{sz}"/>'
        f'<m:t>{f}</m:t></m:r></m:oMath>'
        f'</m:oMathPara></a14:m></a:p>'
        f'</mc:Choice>'
        f'<mc:Fallback>'
        f'<a:p xmlns:a="{NS_A}">{ppr}'
        f'<a:r><a:rPr sz="{sz}"/><a:t>{f}</a:t></a:r></a:p>'
        f'</mc:Fallback>'
        f'</mc:AlternateContent>'
    )


import re as _re

# 數學運算子/結構符號（出現即傾向為公式）
_MATH_SYMBOLS = "∝≥≤≠∫∑∏√∞±×÷·∈∀∃∇∂‖|⟨⟩"
# 數學函數名：要卡字界才算。用子字串比對會誤殺英文書目 ——
# "log" 命中 Radiology / Topological，"exp" 命中 Expert Systems，
# 參考文獻就會被排成原生公式。
_MATH_WORDS = ("log", "ln", "exp", "softmax", "sigmoid", "argmax", "argmin",
               "max", "min", "maxpool", "avgpool", "sup", "inf", "lim")
_MATH_WORD_RE = _re.compile(
    r"(?<![0-9a-z])(?:" + "|".join(_MATH_WORDS) + r")(?![0-9a-z])")
# 下標寫法（E_θ、σ_x）。前面不能接英文字母，否則 baseline_sure、sure_px
# 這類識別字也會被當成數學式。
_MATH_SUB_RE = _re.compile(r"(?<![0-9a-z])[eσμ]_")
# 其餘關鍵字本身就不是英文單字，直接子字串比對不會誤判
_MATH_FUNCS = ("kl[", "kl(", "σ", "μ", "γ", "λ", "π", "θ", "δ",
               "p(o", "p(x", "q(x", "p(動作")
# 書目特徵：帶西元年份的括號。公式不會長這樣，命中就一律當文字。
_CITATION_RE = _re.compile(r"\((?:1[89]|20)\d{2}[a-z]?\)")


def _is_formula(text):
    """自動偵測整行是否為『數學公式』（用原生公式排版）。

    判斷原則：
      - 以 @@...@@ 強制標記者 → 一律視為公式。
      - 否則自動判斷：須含數學運算子/函數，且『不是中文概念等式』。
        概念等式（等號兩邊主要是中文詞，如「G = 實用價值 + 認知價值」、
        「F = 複雜度 − 準確度」）→ 不算公式，維持一般文字。
    """
    t = str(text).strip()
    if t.startswith("@@") and t.endswith("@@") and len(t) > 4:
        return True
    if len(t) < 3:
        return False
    low = t.lower()
    if _CITATION_RE.search(t):          # 參考文獻一律是文字
        return False
    has_sym = any(ch in t for ch in _MATH_SYMBOLS)
    has_func = (any(f in low for f in _MATH_FUNCS)
                or _MATH_WORD_RE.search(low) is not None
                or _MATH_SUB_RE.search(low) is not None)
    if not (has_sym or has_func):
        return False
    # 中文敘述句（含句讀且中文字多）即使夾帶符號，也是說明文字、非公式。
    # 例「觀察與模型不一致時產生『驚訝』（−log P(o)）；…最小化驚訝。」
    cjk_n = len(t) - len(_re.sub(r'[一-鿿]', '', t))
    has_sentence_punct = any(ch in t for ch in "，、。；：")
    if cjk_n >= 10 and has_sentence_punct:
        return False
    # 排除「中文概念等式」：移除中文字後，若幾乎沒剩數學內容，視為概念說明
    non_cjk = _re.sub(r'[一-鿿，、。：；「」（）〈〉？！]', '', t)
    cjk_count = len(t) - len(_re.sub(r'[一-鿿]', '', t))
    math_core = _re.sub(r'\s', '', non_cjk)
    # 概念等式特徵：含等號/加減，但等號兩側都是中文詞（數學核心很短、中文佔比高）
    if '=' in t and cjk_count >= 4 and len(math_core) <= max(4, cjk_count):
        # 例「G = 實用價值 + 認知價值」「F = 複雜度 − 準確度」→ 非公式
        # 但若含真數學結構符號（∝≥∫∑括號變數等）仍算公式
        if not any(ch in t for ch in "∝≥≤∫∑∏√|‖()") and \
           not any(f in low for f in ("log", "exp", "softmax", "kl", "e_", "p(", "q(")):
            return False
    return True


def _formula_text(text):
    """取出公式內容；若有 @@...@@ 標記則去除標記，內容字面保留。"""
    t = str(text).strip()
    if t.startswith("@@") and t.endswith("@@"):
        return t[2:-2].strip()
    return t


def add_formula_para(tf, formula, align="ctr", replace_first=False,
                     size_pt=24, space_pt=10):
    """在文字框 tf 內加入一段「原生 PPT 公式」（置中、可設字級與上下間距）。
    replace_first=True 時取代第一個空段落（建立文字框後的預設段）。"""
    from lxml import etree
    el = etree.fromstring(_omml_para_xml(formula, align, size_pt, space_pt))
    txBody = tf._txBody
    if replace_first:
        first_p = txBody.find(qn('a:p'))
        if first_p is not None:
            txBody.replace(first_p, el)
            return el
    txBody.append(el)
    return el


def set_bullet(p, char="•", size_pct=100, indent_in=0.3, hang_in=0.3,
               color="000000"):
    """為段落 p 套用 PPT 原生項目符號（buChar），並設定縮排/懸掛縮排，
    使折行的第二行自動對齊到文字起點（而非符號）。取代手打的 '• '。
    """
    pPr = p._p.get_or_add_pPr()
    # 縮排：marL = 文字左邊界、indent = 第一行(符號)相對縮排（負值=懸掛）
    # Inches() 回傳 EMU 整數，可直接用
    pPr.set('marL', str(int(Inches(indent_in))))
    pPr.set('indent', str(-int(Inches(hang_in))))
    # 移除既有 bullet 設定
    for tag in ('a:buNone', 'a:buChar', 'a:buAutoNum'):
        e = pPr.find(qn(tag))
        if e is not None:
            pPr.remove(e)
    # buSzPct
    buSz = pPr.makeelement(qn('a:buSzPct'), {}); buSz.set('val', str(int(size_pct*1000)))
    pPr.append(buSz)
    # buFont（用 Arial 顯示圓點較穩）
    buFont = pPr.makeelement(qn('a:buFont'), {}); buFont.set('typeface', 'Arial')
    pPr.append(buFont)
    # buChar
    buChar = pPr.makeelement(qn('a:buChar'), {}); buChar.set('char', char)
    pPr.append(buChar)


# ---------- 溢出偵測與版面自適應 ----------

def _visual_len(s):
    """估算字串寬度（以中文全形字為單位）：中文/全形=1.0，半形 ASCII=0.55。"""
    w = 0.0
    for ch in s:
        w += 1.0 if ord(ch) > 0x2E80 else 0.55
        # \n 不計寬度（在外層另計行數）
    return w


def estimate_text_height_in(paras, width_in, size_pt, space_after_pt,
                            bullet=False):
    """估算一組段落在指定文字框寬度、字級下所佔的總高度（英吋）。

    paras：字串清單（每個元素代表一段；段內可含 '\\n' 硬換行）。
    回傳估算高度（含每段段後距）。寬鬆估計，寧可高估以保守觸發縮放。
    """
    # 每個全形字寬約 = size_pt/72 英吋；可容字數 = 寬度 / 字寬，扣項目符號縮排
    char_w_in = (size_pt / 72.0) * 1.0
    usable_w = width_in - (0.35 if bullet else 0.0)  # 懸掛縮排佔用
    chars_per_line = max(1, int(usable_w / char_w_in))
    line_h_in = (size_pt / 72.0) * 1.42  # 行高約 1.42 倍字級（保守，含中文行距）
    total_lines = 0
    for para in paras:
        for seg in str(para).split("\n"):
            vlen = _visual_len(seg)
            total_lines += max(1, -(-int(vlen * 100) // (chars_per_line * 100)))  # ceil
    space_after_in = (space_after_pt / 72.0)
    return total_lines * line_h_in + len(paras) * space_after_in


def fit_body_style(body, bullets, width_in, avail_h_in):
    """為內容頁挑選 (字級, 段後距)，回傳 (字級, 段後距pt)。

    對齊範本做法：**一律頂端對齊**（內容緊接標題下方往下排，留白集中於
    下方），不做垂直置中——確保每頁「標題與內文之間的前留白」一致。
    視覺呼吸感靠段距控制：內容少→較大段距、內容多→收緊；20pt 放不下才
    逐級縮字級。
    """
    paras = []
    if body:
        paras.append(body)
    paras.extend(bullets or [])

    def total_h(size, sa):
        return estimate_text_height_in(paras, width_in, size, sa,
                                       bullet=bool(bullets))

    # 維持 20pt，挑「塞得下的最大段距」做呼吸感（上限 16pt 避免過鬆）
    for sa in (16, 14, 12, 10, 8, 6):
        if total_h(20, sa) <= avail_h_in:
            return 20, sa
    # 20pt 連最小段距都放不下 → 逐級縮字級
    for size, sa in [(18, 8), (18, 6), (17, 6), (16, 5), (15, 5), (14, 4), (13, 4), (12, 3)]:
        if total_h(size, sa) <= avail_h_in:
            return size, sa
    return 12, 3


def content_layout(prs):
    """內容頁用 layout：含 master 的深藍標題橫幅。"""
    for lay in prs.slide_layouts:
        if "內容" in lay.name or "Content" in lay.name:
            return lay
    return prs.slide_layouts[-1]


def title_layout(prs):
    """封面/章節/結尾頁用 layout：無深藍標題橫幅（置中大標版面）。"""
    for lay in prs.slide_layouts:
        if "Title" in lay.name or "標題投影片" in lay.name:
            return lay
    return prs.slide_layouts[0]


def strip_inherited_placeholders(slide, keep_types=()):
    """移除 layout 帶進來、本 skill 不使用的空 placeholder（避免顯示提示文字
    或殘留版面框）。keep_types 內的型別保留。"""
    for ph in list(slide.placeholders):
        try:
            t = ph.placeholder_format.type
        except Exception:
            continue
        if t in keep_types:
            continue
        if not (ph.has_text_frame and ph.text_frame.text.strip()):
            ph._element.getparent().remove(ph._element)


def clear_slides(prs):
    """刪掉母片帶的所有既有投影片，只保留 master/layout。

    移除 _sldIdLst 的引用後，再 drop presentation→slide 的 relationship，
    使 slide part 脫離 rel graph：儲存時不會被寫入，next_partname 也能重用
    編號（否則新投影片自 slide1 重編會與殘留 part 撞名 Duplicate name）。
    """
    R_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    part = prs.part
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.get(R_ID)
        sldIdLst.remove(sldId)
        try:
            part.drop_rel(rId)
        except Exception:
            pass


def add_logo(slide, full=False):
    """每頁角標：左下台科大校徽 + 右下 DAL Logo（母片已清空，故逐頁補上）。

    full=True（封面/結尾）：左下長條校徽(含文字)、右下完整版 DAL。
    full=False（內容頁）  ：左下圓徽(無文字)、右下簡版 DAL。
    依原範本擺位重現，確保每頁同時有台科大與 DAL。
    """
    if full:
        # 右下 完整版 DAL（約 1.41 x 0.8 in）
        slide.shapes.add_picture(LOGO_FULL, Inches(11.87), Inches(6.65),
                                 width=Inches(1.41), height=Inches(0.8))
        # 左下 台科大長條校徽（依範本 -0.28 / 6.65，寬約 5.07 in）
        if os.path.exists(NTUST_FULL):
            slide.shapes.add_picture(NTUST_FULL, Inches(-0.28), Inches(6.65),
                                     width=Inches(5.07))
    else:
        # 右下 簡版 DAL（約 0.64 x 0.5 in）
        slide.shapes.add_picture(LOGO_SIMPLE, Inches(12.39), Inches(7.0),
                                 width=Inches(0.64), height=Inches(0.5))
        # 左下 台科大圓徽（依範本 0 / 6.83，約 0.65 in 高）
        if os.path.exists(NTUST_EMBLEM):
            slide.shapes.add_picture(NTUST_EMBLEM, Inches(0.1), Inches(6.9),
                                     height=Inches(0.55))


def _has_page_number(slide):
    for sh in slide.shapes:
        if not sh.has_text_frame or sh.top is None:
            continue
        if sh.text_frame.text.strip().isdigit() and sh.top > Inches(6.5):
            return True
    return False


def body_page_no(prs):
    """正文頁碼：封面與目錄不編，正文從 1 起算。

    做法是數「開頭連續幾頁沒有頁碼」，不另外記狀態 —— 之後多一頁封面或
    目錄也不用改這裡，頁碼不會整份跟著位移。呼叫時正在做的那一頁已經加進
    prs.slides 了，所以最後一頁不算在內。
    """
    front = 0
    for s in list(prs.slides)[:-1]:
        if _has_page_number(s):
            break
        front += 1
    return len(prs.slides) - front


def add_page_number(slide, n):
    """頁碼放**底部正中央**（左下校徽與右下 Logo 之間那塊空白）。"""
    w = 1.2
    tb = slide.shapes.add_textbox(Inches((13.333 - w) / 2), Inches(6.83),
                                  Inches(w), Inches(0.4))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = str(n)
    set_font(r, size=12, color=DARK)


def add_title_bar(slide, text):
    """設定頁面標題。

    範本的頁面標題實際是「紅字 28pt 粗體標楷體」，下方有一條深藍漸層細線
    （皆來自 slide master，無實心橫幅底色）。本函式填入 title placeholder
    並明確設成紅字，確保與範本一致；漸層線由 master 自動帶出。
    """
    title_ph = None
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.type == PP_PLACEHOLDER.TITLE or \
               str(ph.placeholder_format.type) == 'TITLE (1)':
                title_ph = ph
                break
        except Exception:
            pass
    if title_ph is None:
        title_ph = slide.shapes.add_textbox(Inches(0), Inches(0), SW, Inches(0.68))

    tf = title_ph.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = ""
    r = p.add_run(); r.text = text
    # 範本標題：28pt 粗體 紅字 CC0000 標楷體
    set_font(r, size=28, bold=True, color=TITLE_RED, cjk=CJK_TITLE)
    return title_ph


# ---------------- slide builders ----------------

def make_cover(prs, c):
    slide = prs.slides.add_slide(title_layout(prs))
    strip_inherited_placeholders(slide)
    title = c.get("title", "")
    subtitle = c.get("subtitle", "")
    date = c.get("date", "")

    # 大標字級依長度自適應，避免過長換太多行
    tlen = _visual_len(title)
    if tlen <= 14:
        t_sz, est_lines = 44, 1
    elif tlen <= 22:
        t_sz, est_lines = 40, 2
    else:
        t_sz, est_lines = 36, 2
    # 大標框：高度依行數，置於畫面上半、垂直置中於自身框
    title_h = est_lines * (t_sz / 72.0) * 1.35 + 0.3
    title_top = 2.35
    tb = slide.shapes.add_textbox(Inches(0.8), Inches(title_top),
                                  Inches(11.7), Inches(title_h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    p.line_spacing = 1.15
    r = p.add_run(); r.text = title
    set_font(r, size=t_sz, bold=True, color=TITLE_RED, cjk=CJK_TITLE)

    # 副標：與大標保留明顯間距（獨立文字框，不擠在一起）
    if subtitle:
        sub_top = title_top + title_h + 0.25
        sb = slide.shapes.add_textbox(Inches(1.0), Inches(sub_top),
                                      Inches(11.3), Inches(0.6))
        stf = sb.text_frame; stf.word_wrap = True
        sp = stf.paragraphs[0]; sp.alignment = PP_ALIGN.CENTER
        sr = sp.add_run(); sr.text = subtitle
        set_font(sr, size=26, color=DARK)

    # 日期：固定置於下方
    if date:
        tbd = slide.shapes.add_textbox(Inches(3.3), Inches(5.75),
                                       Inches(6.7), Inches(0.5))
        pd = tbd.text_frame.paragraphs[0]; pd.alignment = PP_ALIGN.CENTER
        rd = pd.add_run(); rd.text = date
        set_font(rd, size=22, color=DARK)
    # 角標（左下校徽 + 右下 DAL）統一由 add_logo 處理
    add_logo(slide, full=True)
    return slide


def make_toc(prs, items, heading="目錄"):
    """heading 可覆寫 —— 英文簡報的目錄頁不該出現中文標題。"""
    slide = prs.slides.add_slide(content_layout(prs))
    strip_inherited_placeholders(slide, keep_types=(PP_PLACEHOLDER.TITLE,))
    add_title_bar(slide, heading)
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(1.1), Inches(10.3), Inches(5.5))
    tf = tb.text_frame; tf.word_wrap = True
    # 目錄項數多時自動縮小字級與段距，避免溢出
    n = len(items)
    if n <= 8:
        toc_sz, toc_sa = 24, 14
    elif n <= 11:
        toc_sz, toc_sa = 22, 10
    elif n <= 14:
        toc_sz, toc_sa = 20, 7
    else:
        toc_sz, toc_sa = 18, 5
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(toc_sa)
        r = p.add_run(); r.text = f"{i+1}.  {it}"
        set_font(r, size=toc_sz, color=DARK)
    # 目錄頁跟封面一樣不編頁碼（正文第一頁才是 1）
    add_logo(slide, full=False)
    return slide


def make_section(prs, title):
    slide = prs.slides.add_slide(title_layout(prs))
    strip_inherited_placeholders(slide)
    tb = slide.shapes.add_textbox(Inches(1.0), Inches(3.0), Inches(11.3), Inches(1.5))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = title
    set_font(r, size=40, bold=True, color=TITLE_RED, cjk=CJK_TITLE)
    add_page_number(slide, body_page_no(prs))
    add_logo(slide, full=False)
    return slide


def make_content(prs, c):
    slide = prs.slides.add_slide(content_layout(prs))
    strip_inherited_placeholders(slide, keep_types=(PP_PLACEHOLDER.TITLE,))
    add_title_bar(slide, c.get("title", ""))
    # 內容框定位對齊範本：緊接標題下方 top≈0.82、左 0.5（含項目符號縮排後
    # 文字約對齊 0.8）、寬 12.3。下方留白給 logo/頁碼。
    top = 0.82
    left = 0.5
    has_img = c.get("image") and os.path.exists(c["image"])
    # wide=true：圖橫跨整頁寬、文字壓在圖上面。流程圖、並排對照這種
    # 長寬比很扁的圖塞進右半欄只會剩一吋高，標籤完全看不見。
    wide_img = bool(c.get("wide")) and has_img
    text_w = 12.3 if (wide_img or not has_img) else 6.3
    has_caption = bool(c.get("caption"))
    # 可用高度：從 top 到頁尾（保留 caption / logo 空間）
    bottom_limit = 6.25 if has_caption else 6.70
    avail_h = bottom_limit - top
    # body / bullets
    text_h_used = 0.0
    if c.get("body") or c.get("bullets"):
        # 估算並挑選字級與段距（一律頂端對齊，前留白統一）
        text_avail = avail_h * 0.42 if wide_img else avail_h
        body_size, body_sa = fit_body_style(
            c.get("body"), c.get("bullets"), text_w, text_avail)
        if wide_img:
            paras = ([c["body"]] if c.get("body") else []) + list(c.get("bullets") or [])
            text_h_used = estimate_text_height_in(
                paras, text_w, body_size, body_sa, bullet=bool(c.get("bullets")))
            text_h_used = min(text_h_used, text_avail)
        tb = slide.shapes.add_textbox(Inches(left), Inches(top),
                                      Inches(text_w),
                                      Inches(text_h_used if wide_img else avail_h))
        tf = tb.text_frame; tf.word_wrap = True
        # 對齊範本：一律頂端對齊，內容緊接標題下方往下排、留白集中於下方
        tf.vertical_anchor = MSO_ANCHOR.TOP
        first = True
        if c.get("body"):
            body_txt = c["body"]
            if _is_formula(body_txt):
                # body 整段為公式 → 原生 OMML 公式段落（取代預設空段）
                add_formula_para(tf, _formula_text(body_txt), align="ctr",
                                 replace_first=True)
            else:
                p = tf.paragraphs[0]
                p.space_after = Pt(body_sa); p.line_spacing = 1.12
                add_text_with_breaks(p, body_txt, size=body_size, color=DARK)
            first = False
        for b in c.get("bullets", []):
            if _is_formula(b):
                # 整行公式 → 原生公式段落（置中、無項目符號）
                add_formula_para(tf, _formula_text(b), align="ctr",
                                 replace_first=first)
                first = False
                continue
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            # 段距與行距統一：折行行距 1.12，條目間距 body_sa，視覺節奏一致
            p.space_after = Pt(body_sa)
            p.line_spacing = 1.12
            # 原生項目符號 + 段落內 \n 走原生換行（折行自動對齊文字起點）
            add_text_with_breaks(p, b, size=body_size, color=DARK)
            set_bullet(p, indent_in=0.30, hang_in=0.30)
    # image
    if wide_img:
        from PIL import Image as _PILImage
        with _PILImage.open(c["image"]) as _im:
            _w, _h = _im.size
        img_top = top + 0.1 + text_h_used
        avail = (6.25 if c.get("caption") else 6.70) - img_top
        w_in = 12.3
        h_in = w_in * _h / _w
        if h_in > avail:                      # 太高就改以高度為準，置中
            h_in = avail
            w_in = h_in * _w / _h
        pic = slide.shapes.add_picture(
            c["image"], Inches(0.5 + (12.3 - w_in) / 2), Inches(img_top),
            width=Inches(w_in))
        if c.get("caption"):
            # 圖說貼著圖的下緣放，不要固定釘在版面底部 —— 扁長的圖只占一半
            # 高度時，釘在 6.45 會讓圖說離圖一大截，看起來不像同一組。
            cap_top = min(6.45, img_top + h_in + 0.10)
            cap = slide.shapes.add_textbox(Inches(0.5), Inches(cap_top),
                                           Inches(12.3), Inches(0.4))
            tfc = cap.text_frame
            tfc.word_wrap = True
            pc = tfc.paragraphs[0]
            pc.alignment = PP_ALIGN.CENTER
            set_font(pc.add_run(), 16, True, DARK)
            pc.runs[0].text = c["caption"]
    elif has_img:
        pic = slide.shapes.add_picture(c["image"], Inches(7.0), Inches(top+0.1),
                                       width=Inches(5.9))
        # 防超出底部
        if pic.height > Inches(5.0):
            pic.height = Inches(5.0)
            pic.width = int(pic.width * (Inches(5.0)/pic.height)) if pic.height else pic.width
        if c.get("caption"):
            cap_top = min(6.45, (pic.top + pic.height) / 914400 + 0.10)
            cap = slide.shapes.add_textbox(Inches(7.0), Inches(cap_top),
                                           Inches(5.9), Inches(0.4))
            pp = cap.text_frame.paragraphs[0]; pp.alignment = PP_ALIGN.CENTER
            rr = pp.add_run(); rr.text = c["caption"]
            set_font(rr, size=16, bold=True, color=DARK)
    elif c.get("caption"):
        cap = slide.shapes.add_textbox(Inches(2.6), Inches(6.4), Inches(7.8), Inches(0.4))
        pp = cap.text_frame.paragraphs[0]; pp.alignment = PP_ALIGN.CENTER
        rr = pp.add_run(); rr.text = c["caption"]
        set_font(rr, size=16, bold=True, color=DARK)
    add_page_number(slide, body_page_no(prs))
    add_logo(slide, full=False)
    return slide


def _clear_table_style(tbl):
    """移除 PPT 表格預設樣式（套用的色帶/格線），改為乾淨無框，
    以便手動畫三線表的上下橫線。"""
    tblPr = tbl._tbl.find(qn('a:tblPr'))
    if tblPr is not None:
        tblPr.set('firstRow', '0')
        tblPr.set('bandRow', '0')
        # 移除 tableStyleId（內建樣式）
        sid = tblPr.find(qn('a:tableStyleId'))
        if sid is not None:
            tblPr.remove(sid)


def _set_cell_border(cell, edges, color="000000", w_emu=12700):
    """設定儲存格指定邊框線（edges: 'T'/'B' 等），其餘設為無線。
    w_emu 線寬（12700 EMU = 1pt）。"""
    tcPr = cell._tc.get_or_add_tcPr()
    tag_map = {'L': 'a:lnL', 'R': 'a:lnR', 'T': 'a:lnT', 'B': 'a:lnB'}
    for key, tag in tag_map.items():
        # 移除既有
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
        ln = tcPr.makeelement(qn(tag), {})
        if key in edges:
            ln.set('w', str(w_emu)); ln.set('cap', 'flat')
            fill = ln.makeelement(qn('a:solidFill'), {})
            clr = fill.makeelement(qn('a:srgbClr'), {}); clr.set('val', color)
            fill.append(clr); ln.append(fill)
        else:
            ln.append(ln.makeelement(qn('a:noFill'), {}))
        # 邊框元素需在 tcPr 開頭依序（lnL,lnR,lnT,lnB），append 即可被接受
        tcPr.append(ln)


def make_table(prs, c):
    """三線表風格（對齊 PPT 範本）：大字、無底色、僅頂線/標題下線/底線、
    標題列粗體置中。字級依列數自適應但維持較大可讀字。"""
    slide = prs.slides.add_slide(content_layout(prs))
    strip_inherited_placeholders(slide, keep_types=(PP_PLACEHOLDER.TITLE,))
    add_title_bar(slide, c.get("title", ""))
    header = c.get("header", [])
    rows = c.get("rows", [])
    ncol = len(header) if header else (len(rows[0]) if rows else 1)
    nrow = len(rows) + (1 if header else 0)

    # 1.11 而不是 1.35：標題橫幅底在 0.68，內容頁的正文從 0.82 開始，
    # 表格留 0.67 的空隙跟其他頁對不齊，而且擠掉最後一列的空間。
    top_in = 1.11
    avail_h = 6.75 - top_in
    # 三線表字級：常見列數（≤9）統一同一級，避免同份簡報表格字忽大忽小；
    # 真的很多列才降。下限 18pt。
    if nrow <= 9:
        hdr_sz, cell_sz = 24, 22
    elif nrow <= 12:
        hdr_sz, cell_sz = 22, 20
    else:
        hdr_sz, cell_sz = 20, 18
    row_h = min(0.78, avail_h / nrow)

    tbl_w = 11.6
    left = (13.33 - tbl_w) / 2  # 水平置中
    gt = slide.shapes.add_table(nrow, ncol, Inches(left), Inches(top_in),
                                Inches(tbl_w), Inches(row_h * nrow)).table
    _clear_table_style(gt)
    for r in gt.rows:
        r.height = Inches(row_h)

    cell_margin = Pt(8)  # 範本式留白
    r0 = 0
    if header:
        for ci, h in enumerate(header):
            cell = gt.cell(0, ci)
            cell.margin_left = cell_margin; cell.margin_right = cell_margin
            cell.margin_top = Pt(4); cell.margin_bottom = Pt(4)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            para = cell.text_frame.paragraphs[0]
            run = para.add_run(); run.text = str(h)
            set_font(run, size=hdr_sz, bold=True, color=DARK)
            # 標題列：頂線 + 下線
            _set_cell_border(cell, 'TB', w_emu=19050)  # 1.5pt 較粗
        r0 = 1
    for ri, row in enumerate(rows):
        is_last = (ri == len(rows) - 1)
        for ci, val in enumerate(row):
            cell = gt.cell(ri + r0, ci)
            cell.margin_left = cell_margin; cell.margin_right = cell_margin
            cell.margin_top = Pt(3); cell.margin_bottom = Pt(3)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            para = cell.text_frame.paragraphs[0]
            run = para.add_run(); run.text = str(val)
            set_font(run, size=cell_sz, color=DARK)
            # 僅最後一列加底線；其餘資料列無框（三線表）
            _set_cell_border(cell, 'B' if is_last else '', w_emu=19050)
    add_page_number(slide, body_page_no(prs))
    add_logo(slide, full=False)
    return slide


# 流程圖統一風格：白底、黑字、黑框（參考標準格式簡報「主動推論完整流程圖」）
FLOW_BLACK = RGBColor(0x00, 0x00, 0x00)
FLOW_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def _flow_box(slide, text, left, top, w, h, role="step", font_size=16, bold=False):
    """畫流程圖方塊（圓角矩形）：白底、黑字、黑框。role 參數保留但不影響配色。"""
    from pptx.enum.shapes import MSO_SHAPE
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                 Inches(left), Inches(top), Inches(w), Inches(h))
    box.fill.solid(); box.fill.fore_color.rgb = FLOW_WHITE
    box.line.color.rgb = FLOW_BLACK; box.line.width = Pt(1.5)
    box.shadow.inherit = False
    _no_shadow(box)
    tf = box.text_frame; tf.word_wrap = True
    tf.margin_top = Pt(2); tf.margin_bottom = Pt(2)
    tf.margin_left = Pt(8); tf.margin_right = Pt(8)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; p.line_spacing = 1.05
    add_text_with_breaks(p, text, size=font_size, color=FLOW_BLACK, bold=bold)
    return box


def _no_shadow(shape):
    """明確關閉形狀/連接線的陰影（注入空 a:effectLst，覆蓋主題繼承的陰影）。"""
    spPr = shape._element.spPr
    if spPr is None:
        return
    old = spPr.find(qn('a:effectLst'))
    if old is not None:
        spPr.remove(old)
    spPr.append(spPr.makeelement(qn('a:effectLst'), {}))


def _flow_arrow(slide, x1, y1, x2, y2, bent=False):
    """黑色箭頭連接線（無陰影）。bent=True 走直角折線。"""
    kind = 3 if bent else 2  # 3 = bent connector, 2 = straight
    conn = slide.shapes.add_connector(kind, Inches(x1), Inches(y1),
                                      Inches(x2), Inches(y2))
    conn.line.color.rgb = FLOW_BLACK; conn.line.width = Pt(2.0)
    lnEnd = conn.line._get_or_add_ln()
    tail = lnEnd.makeelement(qn('a:tailEnd'), {})
    tail.set('type', 'triangle'); tail.set('w', 'med'); tail.set('len', 'med')
    lnEnd.append(tail)
    _no_shadow(conn)
    return conn


def _plain_line(slide, x1, y1, x2, y2):
    """畫一段無箭頭黑色直線（connector，無陰影）。"""
    conn = slide.shapes.add_connector(2, Inches(x1), Inches(y1),
                                      Inches(x2), Inches(y2))
    conn.line.color.rgb = FLOW_BLACK; conn.line.width = Pt(2.0)
    _no_shadow(conn)
    return conn


def _flow_line(slide, pts):
    """畫多段黑色折線（pts 為 (x,y) 英吋座標清單），最後一段加箭頭。
    以多個直線 connector 組成（可靠，不用 freeform）。
    用於循環回邊（繞過方塊上方或下方）。"""
    if len(pts) < 2:
        return
    for i in range(len(pts) - 1):
        x1, y1 = pts[i]; x2, y2 = pts[i + 1]
        if i == len(pts) - 2:
            _flow_arrow(slide, x1, y1, x2, y2)   # 最後一段帶箭頭
        else:
            _plain_line(slide, x1, y1, x2, y2)


def _step_parts(st):
    """正規化 step：字串 → (text, role)；dict → (text, role)。"""
    if isinstance(st, dict):
        return st.get("text", ""), st.get("role", "step")
    return str(st), "step"


def make_pipeline(prs, c):
    """橫向主流程圖（白底黑字黑框），支援分支並列與循環回邊。
    重現標準格式簡報「主動推論完整流程圖」樣式。

    nodes: 清單，每個元素為
       - 字串：一般方塊
       - {"branch": ["上", "下"]}：上下並列的分支（接續匯合到下一個方塊）
    loopbacks（選填）：[{"from": idx, "to": idx, "side": "top"|"bottom"}]
       依節點索引畫繞行回邊（top 繞上方、bottom 繞下方）。
    """
    slide = prs.slides.add_slide(content_layout(prs))
    strip_inherited_placeholders(slide, keep_types=(PP_PLACEHOLDER.TITLE,))
    add_title_bar(slide, c.get("title", ""))
    nodes = c.get("nodes", [])
    loopbacks = c.get("loopbacks", [])
    n = len(nodes)
    if n == 0:
        add_page_number(slide, body_page_no(prs)); add_logo(slide, full=False)
        return slide

    # 版面：主流程列置於中央，方塊等寬排列
    mid_y = 3.55
    box_h = 1.05
    # 有回邊時，整組的垂直範圍不只是方塊列 —— 回邊會往上或往下多占 0.75in。
    # 只把方塊列置中的話，整組會被擠到版面下半部，標題底下空一大塊。
    # 改成把回邊一起算進去再置中；沒有回邊的頁行為不變。
    if loopbacks:
        up = 0.75 if any(lb.get("side") == "top" for lb in loopbacks) else 0.0
        dn = 0.75 if any(lb.get("side", "bottom") != "top"
                         for lb in loopbacks) else 0.0
        mid_y = (1.05 + 6.55) / 2 - (box_h + up + dn) / 2 + up
    gap = 0.38
    total_w = 12.6
    box_w = (total_w - gap * (n - 1)) / n
    fsz = 20 if n <= 6 else (18 if n <= 8 else 16)
    left0 = (13.33 - total_w) / 2

    centers = []  # 每個主節點的 (cx, cy, 左x, 右x)
    x = left0
    for i, nd in enumerate(nodes):
        cx_i = x + box_w / 2
        if isinstance(nd, dict) and "branch" in nd:
            # 上下並列兩塊
            br = nd["branch"]
            # 0.84 而不是 0.72：兩行 20pt 約 0.58in，加上內距就頂到框線，
            # 一旦折成三行就會掉到框外。
            sub_h = 0.84
            sub_gap = 0.24
            top_y = mid_y + box_h / 2 - sub_h - sub_gap / 2
            bot_y = mid_y + box_h / 2 + sub_gap / 2
            _flow_box(slide, br[0], x, top_y, box_w, sub_h, font_size=fsz)
            _flow_box(slide, br[1], x, bot_y, box_w, sub_h, font_size=fsz)
            centers.append((cx_i, mid_y + box_h / 2, x, x + box_w, "branch",
                            top_y, bot_y, sub_h))
        else:
            text = nd if isinstance(nd, str) else nd.get("text", "")
            _flow_box(slide, text, x, mid_y, box_w, box_h, font_size=fsz)
            centers.append((cx_i, mid_y + box_h / 2, x, x + box_w, "box"))
        x += box_w + gap

    # 主流程箭頭：i → i+1
    for i in range(n - 1):
        a = centers[i]; b = centers[i + 1]
        ax_r = a[3]; bx_l = b[2]; y = mid_y + box_h / 2
        if a[4] == "branch":
            # 分支兩塊各自連到下一塊（匯合）
            ay_t = a[5] + a[7] / 2; ay_b = a[6] + a[7] / 2
            _flow_arrow(slide, ax_r, ay_t, bx_l, y)
            _flow_arrow(slide, ax_r, ay_b, bx_l, y)
        elif b[4] == "branch":
            # 連到分支兩塊
            by_t = b[5] + b[7] / 2; by_b = b[6] + b[7] / 2
            _flow_arrow(slide, ax_r, y, bx_l, by_t)
            _flow_arrow(slide, ax_r, y, bx_l, by_b)
        else:
            _flow_arrow(slide, ax_r, y, bx_l, y)

    # 循環回邊
    for lb in loopbacks:
        fi = lb.get("from"); ti = lb.get("to"); side = lb.get("side", "bottom")
        if fi is None or ti is None: continue
        a = centers[fi]; b = centers[ti]
        if side == "top":
            yy = mid_y - 0.75
            # 從 a 頂部 → 上繞 → 到 b 頂部
            _flow_line(slide, [(a[0], mid_y), (a[0], yy), (b[0], yy), (b[0], mid_y)])
        else:
            yy = mid_y + box_h + 0.75
            _flow_line(slide, [(a[0], mid_y + box_h), (a[0], yy),
                               (b[0], yy), (b[0], mid_y + box_h)])

    add_page_number(slide, body_page_no(prs)); add_logo(slide, full=False)
    return slide


def make_flow(prs, c):
    """流程圖頁，支援多種版式（全部白底黑字黑框）：
      orientation:
        'v'        縱向（預設）——同頁方塊統一大小
        'h'        橫向
        'cycle'    循環圈——方塊環狀排列、箭頭回到起點
        'pipeline' 橫向主流程 + 分支並列 + 循環回邊（見 make_pipeline）
      steps: 字串清單，或 {"text":..}；支援 \\n 換行。
    """
    if c.get("orientation") == "pipeline":
        return make_pipeline(prs, c)
    slide = prs.slides.add_slide(content_layout(prs))
    strip_inherited_placeholders(slide, keep_types=(PP_PLACEHOLDER.TITLE,))
    add_title_bar(slide, c.get("title", ""))
    steps = c.get("steps", [])
    orient = c.get("orientation", "v")
    n = len(steps)
    if n == 0:
        add_page_number(slide, body_page_no(prs)); add_logo(slide, full=False)
        return slide

    area_top, area_bottom = 1.05, 6.55
    area_h = area_bottom - area_top
    cx = 13.33 / 2

    if orient == "cycle":
        # 循環圈：方塊環狀排列於圓周，箭頭沿圓周方向「邊緣到邊緣」連接，
        # 不穿過方塊；最後一個箭頭回到起點形成循環。
        import math
        box_w, box_h = 3.15, 1.2
        # 橢圓而不是正圓。版面是 13.33 x 5.5 的扁長方形，正圓的半徑會被
        # 高度卡在 2.2in 左右，相鄰方塊的圓心只隔 2.2in，而方塊寬 3.15in
        # —— 5 個以上必定互相疊到。沿著 x 把半徑拉開才排得下。
        Ry = max(1.55, area_h / 2 - box_h / 2 - 0.05)
        Rx = min(4.6, (12.6 - box_w) / 2)
        ccx, ccy = cx, area_top + area_h / 2
        fsz = 18 if n <= 6 else 16
        centers = []
        for i in range(n):
            ang = -math.pi / 2 + 2 * math.pi * i / n  # 正上方起，順時針
            bx = ccx + Rx * math.cos(ang)
            by = ccy + Ry * math.sin(ang)
            centers.append((bx, by))
            role = _step_parts(steps[i])[1]
            if role == "step" and i == 0:
                role = "start"
            _flow_box(slide, _step_parts(steps[i])[0],
                      bx - box_w / 2, by - box_h / 2, box_w, box_h,
                      role=role, font_size=fsz)

        def edge_point(cx0, cy0, tx, ty):
            """從方塊中心(cx0,cy0)朝(tx,ty)方向，求與方塊邊框的交點。"""
            dx, dy = tx - cx0, ty - cy0
            if dx == 0 and dy == 0:
                return cx0, cy0
            hw, hh = box_w / 2, box_h / 2
            sx = hw / abs(dx) if dx != 0 else 1e9
            sy = hh / abs(dy) if dy != 0 else 1e9
            s = min(sx, sy)
            return cx0 + dx * s, cy0 + dy * s

        for i in range(n):
            x1c, y1c = centers[i]
            x2c, y2c = centers[(i + 1) % n]
            sx, sy = edge_point(x1c, y1c, x2c, y2c)   # 起方塊朝終方塊的邊緣
            ex, ey = edge_point(x2c, y2c, x1c, y1c)   # 終方塊朝起方塊的邊緣
            _flow_arrow(slide, sx, sy, ex, ey)
        add_page_number(slide, body_page_no(prs)); add_logo(slide, full=False)
        return slide

    if orient == "h":
        gap = 0.3
        box_w = (12.4 - gap * (n - 1)) / n
        box_h = min(1.7, area_h * 0.5)
        top = area_top + (area_h - box_h) / 2
        fsz = 20 if n <= 4 else (17 if n <= 6 else 15)
        x = 0.45
        for i, st in enumerate(steps):
            text, role = _step_parts(st)
            if role == "step" and i == 0: role = "start"
            if role == "step" and i == n - 1: role = "result"
            _flow_box(slide, text, x, top, box_w, box_h, role=role, font_size=fsz)
            if i < n - 1:
                _flow_arrow(slide, x + box_w, top + box_h / 2,
                            x + box_w + gap, top + box_h / 2)
            x += box_w + gap
        add_page_number(slide, body_page_no(prs)); add_logo(slide, full=False)
        return slide

    # 縱向（預設）——同頁方塊統一大小，加大字級與方塊、減少留白
    gap = min(0.38, max(0.18, (area_h - n * 0.9) / max(1, n - 1)))
    box_h = min(1.15, (area_h - gap * (n - 1)) / n)
    box_w = 10.5
    left = cx - box_w / 2
    fsz = 22 if n <= 5 else (19 if n <= 7 else 16)
    total_h = box_h * n + gap * (n - 1)
    y = area_top + max(0, (area_h - total_h) / 2)
    for i, st in enumerate(steps):
        text, role = _step_parts(st)
        if role == "step" and i == 0: role = "start"
        _flow_box(slide, text, left, y, box_w, box_h, role=role, font_size=fsz)
        if i < n - 1:
            _flow_arrow(slide, left + box_w / 2, y + box_h,
                        left + box_w / 2, y + box_h + gap)
        y += box_h + gap

    add_page_number(slide, body_page_no(prs))
    add_logo(slide, full=False)
    return slide


def make_thanks(prs, text):
    slide = prs.slides.add_slide(title_layout(prs))
    strip_inherited_placeholders(slide)
    tb = slide.shapes.add_textbox(Inches(2.3), Inches(3.0), Inches(8.7), Inches(1.3))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = text or "Thanks for Listening"
    set_font(r, size=44, bold=True, color=RED, latin=LATIN)
    add_logo(slide, full=True)
    return slide


def build(content, out_path):
    prs = Presentation(TEMPLATE)
    clear_slides(prs)
    make_cover(prs, content)
    if content.get("toc"):
        make_toc(prs, content["toc"], content.get("toc_title", "目錄"))
    for s in content.get("slides", []):
        t = s.get("type", "content")
        if t == "section":
            make_section(prs, s.get("title", ""))
        elif t == "table":
            make_table(prs, s)
        elif t == "flow":
            make_flow(prs, s)
        elif t == "thanks":
            make_thanks(prs, s.get("text", ""))
        else:
            make_content(prs, s)
    prs.save(out_path)
    return out_path


DEMO = {
    "title": "熱影像血管辨識系統",
    "subtitle": "方法測試與初步成果",
    "date": "報告日期：2025/06/10",
    "toc": ["研究目標", "方法與架構", "初步成果", "經費估價"],
    "slides": [
        {"type": "content", "title": "研究目標",
         "body": "從熱影像中自動辨識血管位置，並串接尺寸與溫度量測。",
         "bullets": ["建立可運作之 Baseline 模型（Dice = 0.705）。",
                     "開發半自動標註工具加速資料準備。",
                     "整合既有量測模組為單一血管辨識系統。"]},
        {"type": "content", "title": "方法一：FCM 對比強化",
         "bullets": ["FCM-based Contrast Enhancement + Frangi。",
                     "以辨識準確度為目標自動搜尋前處理參數。"]},
        {"type": "table", "title": "經費估價",
         "header": ["類別", "細項", "總價"],
         "rows": [["人事費", "演算法工程師 3 人月", "105,000"],
                  ["業務費", "系統整合開發費", "50,000"],
                  ["業務費", "雲端算力 + 雜支", "35,000"],
                  ["合計", "", "190,000（未稅）"]]},
        {"type": "thanks", "text": "Thanks for Listening"},
    ],
}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--json")
    ap.add_argument("--out")
    ap.add_argument("--demo")
    args = ap.parse_args()
    if args.demo:
        print("DEMO 產出:", build(DEMO, args.demo)); return
    if not args.json or not args.out:
        ap.error("需要 --json 與 --out（或 --demo）")
    with open(args.json, encoding="utf-8") as f:
        content = json.load(f)
    print("產出:", build(content, args.out))


if __name__ == "__main__":
    main()
