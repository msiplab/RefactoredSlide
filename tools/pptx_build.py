# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Shogo Muramatsu
"""RefactoredSlide: PDF (と beamer の組版の印) から、半編集可能な PowerPoint (.pptx) を組み立てる

  python pptx_build.py spec.json      (RefactoredSlide の rcs.convert が spec.json を書いて呼ぶ)

spec.json:
  mode   : "tex" … beamer の tex を reconstructedslide.sty で 3 回組版したもの (record / design / deco と印)
           "pdf" … PDF だけ (背景 = 文字を消したページの絵、文字 = PDF の文字)
  out    : 書き出す .pptx
  record : (tex) ふつうに組版した PDF。文字と図の元          pdf : (pdf) 元の PDF
  marks  : (tex) record のときに書いた位置の印 <jobname>.pptx.txt
  design : (tex) テーマのデザインだけの PDF → 背景           deco : (tex) 本文の飾りだけの PDF → 文字の下の透明な絵
  notes  : {"p1": "ノートの文", ...}  (p + ページ番号 → ノート。セリフと @ 行)
  pages  : 書き出すページの番号の並び (省けば全部)
  dpi    : 背景の絵の解像度 (既定 200)                      figdpi : 図の切り抜きの解像度 (既定 300)
  fitinfo: (省略可) 照合 (pptx_fit.py) のために、文字の箱ごとの元の行の位置 (元の絵の字の画素から測る) を書く JSON
  regions: (省略可) {"p<ページ>": [[左, 上, 右, 下], …]} 色の付いた枠 (ブロック・色の箱・図) の範囲 (bp。rcs.panelRegions)。
           枠をまたいで字を 1 行にしたり、行を段落・リストにつないだりしない
  progress: (省略可) 進み具合を書くファイル (「pages 済み 全部」「math 0 数」「save 0 1」。rcs.convert が読んで帯に出す)
  cancel : (省略可) このファイルができたら止める (終わりの番号 3。.pptx は書かない)
  mathocr: (省略可) {"python", "script", "work"}。元の TeX の分からない数式の絵を pix2tex (tools/math_ocr.py) で読み、
           IguanaTeX の印を付ける (PDF だけのときの数式、TeX の元を見つけられなかった数式)
  ocr    : (省略可、pdf) 文字の無いページを OCR で読んだもの (rcs.ocrPages)。{"p<ページ>": {"bg": 字を消した背景の PNG,
           "chars": [{text, x0, x1, top, bottom, base, size, rgb}]}}。そのページは PDF の字の代わりにこれを使う

標準出力の最後の行に、ページごとの数を JSON で書く ({"pages": [{"page", "texts", "figures", ...}]})。
使う部品: python-pptx (MIT)、pdfplumber (MIT。pdfminer.six (MIT)、pypdfium2 (Apache-2.0 / BSD-3) を含む)、pypdf (BSD-3)。
"""
import io, json, os, re, sys, collections, datetime
import pdfplumber
import pypdfium2 as pdfium
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

SP_PER_BP = 65536 * 72.27 / 72      # TeX の sp → PDF の bp
PT_PER_BP = 72.27 / 72
EMU_PER_BP = 12700
FIRST_BASE = 0.75     # 固定の行間のとき、箱の上から最初の基準線まで (行間に対する比。PowerPoint で測った)
FIT = None            # 照合のときの記録 (spec の fitinfo があれば []。箱ごとに元の行の位置)
FIT_DPI = 216         # 照合で字の位置を測る解像度 (pptx_fit.py の PowerPoint の書き出しと同じ。1 bp = 3 画素)
FIT_DIR = None        # 照合の記録 (元の字の画素の絵) を置くフォルダ (fitinfo の横)
MATHOCR = None        # 数式 OCR で読む数式の絵 (spec の mathocr があれば []。{id, png, slide, pic, size, inline})
MATHOCR_DIR = None

# TeX・PDF の字体 → PowerPoint の字体 (latin, 東アジア)。上から順に見る
FONT_MAP = [
    (r"Cursor|Mono|Courier|Consol", ("Courier New", "BIZ UDGothic")),
    (r"BIZ-?UDP?Mincho", ("Times New Roman", "BIZ UDMincho")),
    (r"BIZ-?UDP?Gothic", ("Arial", "BIZ UDGothic")),
    (r"HaranoAjiMincho|IPAexMincho|IPAMincho|NotoSerifCJK|SourceHanSerif|YuMincho|MS-?Mincho", ("Times New Roman", "Yu Mincho")),
    (r"HaranoAjiGothic|IPAexGothic|IPAGothic|NotoSansCJK|SourceHanSans|YuGothic|Meiryo|MS-?Gothic", ("Arial", "Yu Gothic")),
    (r"Heros|Helvetica|Arial|LatinModernSans|LMSans|lmss|CMSS", ("Arial", "BIZ UDGothic")),
    (r"Termes|Times|LatinModernRoman|LMRoman|lmr|CMR|Pagella|Palatino", ("Times New Roman", "Yu Mincho")),
    (r"Math|CMMI|CMSY|CMEX", ("Cambria Math", "BIZ UDGothic")),
]


def font_of(name):
    base = name.split("+", 1)[-1]
    fam = ("Arial", "BIZ UDGothic")
    for pat, f in FONT_MAP:
        if re.search(pat, base, re.I):
            fam = f
            break
    bold = bool(re.search(r"Bold|Heavy|Black|Semibold|Demi|-B$|CMBX", base, re.I))
    italic = bool(re.search(r"Italic|Oblique|CMTI|CMSL", base, re.I))
    return fam, bold, italic


def rgb_of(c):
    if c is None:
        return (0, 0, 0)
    c = tuple(c) if isinstance(c, (list, tuple)) else (c,)
    if len(c) == 1:
        v = round(255 * c[0]); return (v, v, v)
    if len(c) == 3:
        return tuple(round(255 * x) for x in c)
    if len(c) == 4:   # CMYK
        C, M, Y, K = c
        return tuple(round(255 * (1 - min(1, x + K))) for x in (C, M, Y))
    return (0, 0, 0)


def read_marks(path):
    pages = collections.defaultdict(list); colors = {}
    for ln in open(path, encoding="utf-8", errors="replace"):
        ln = ln.rstrip("\n")
        if not ln or ln.startswith("S "):
            continue
        if ln.startswith("C "):
            name, v = ln[2:].split("|"); colors[name] = tuple(int(x) for x in v.split(",")); continue
        t = ln.split(" ", 4)
        try:
            tag, page, x, y = t[0], int(t[1]), int(t[2]) / SP_PER_BP, int(t[3]) / SP_PER_BP
        except (IndexError, ValueError):
            continue
        rest = t[4].split() if len(t) > 4 else []
        pages[page].append(dict(tag=tag, x=x, y=y, rest=rest))
    return colors, pages


def pt_to_bp(s):
    return float(s[:-2]) / PT_PER_BP


# ---------------------------------------------------------------- 文字
def style_of(c, base=None, size=None):
    """字の見た目 (字体, 太字, 斜体, 大きさ, 色, 上下 = PowerPoint の baseline の % (上付き 30・下付き -25・ふつう 0))。
    base・size (行の基準線・字の大きさ) を渡すと、小さくて上下にずれた字 (数式の添字) を上付き・下付きにし、大きさは行の字にそろえる
    (PowerPoint が上付き・下付きを小さく描く)"""
    fam, bold, italic = font_of(c["fontname"])
    sz, bl = c["size"], 0
    if base is not None and c["size"] < 0.85 * size and c["fontname"] != "OCR":   # OCR の語は行ごとに同じ大きさ
        off = base - c["base"]                                         # 上が正
        if abs(off) > 0.12 * size:
            bl, sz = (30 if off > 0 else -25), size
    return (fam, bold, italic, round(sz, 1), rgb_of(c.get("non_stroking_color")), bl)


AMBIG_W = set("°±×÷§¶·′″‰")   # 和欧どちらの幅にもなる字
CJK_FONT = re.compile(r"Gothic|Mincho|Goth|Min|UD|Noto\w*CJK|Hiragino|Yu|Meiryo|IPA|Haranoaji|Source\w*Han", re.I)


def add_text(runs, s, c, base=None, size=None):
    st = style_of(c, base, size)
    if s in AMBIG_W and not CJK_FONT.search(c["fontname"].split("+", 1)[-1]):
        # PDF で欧文の字体の「°」などは、PowerPoint の和文の字体 (ea) も欧文の字体に (0.15.2)。PowerPoint は和欧どちらの幅にも
        # なる字を和文の字体で描き、BIZ UDGothic の「°」は全角の幅なので、「90° 進む」の「°」の後が広く空いていた
        st = ((st[0][0], st[0][0]),) + st[1:]
    if runs and runs[-1][0] == st:
        runs[-1][1] += s
    else:
        runs.append([st, s])


REGIONS = {}         # spec の regions (ページ → 枠の並び)


def region_at(k, cx, cy):
    """ページ k の点 (bp) を含むいちばん小さな枠の番号 (枠の外は -1)"""
    regs = REGIONS.get("p%d" % k) or []
    if regs and not isinstance(regs[0], list):
        regs = [regs]                                                  # 1 つだけ (MATLAB の jsonencode)
    hit = [(abs((r[2] - r[0]) * (r[3] - r[1])), i) for i, r in enumerate(regs) if r[0] <= cx <= r[2] and r[1] <= cy <= r[3]]
    return min(hit)[1] if hit else -1


def assign_regions(chars, k):
    """字に、その字の真ん中を含むいちばん小さな枠の番号 (reg。枠の外は -1) を付ける"""
    for c in chars:
        c["reg"] = region_at(k, (c["x0"] + c["x1"]) / 2, (c["top"] + c["bottom"]) / 2)
    return chars


# 字の名前が無く pdfplumber が (cid:N) と読む字のうち、Dingbats の字体 (pifont の \ding。N = 字の番号) の字。丸数字と印
DINGBATS = {**{172 + i: chr(0x2460 + i) for i in range(10)}, **{182 + i: chr(0x2776 + i) for i in range(10)},
            **{192 + i: chr(0x2780 + i) for i in range(10)}, **{202 + i: chr(0x278A + i) for i in range(10)},
            51: "✓", 52: "✔", 55: "✗", 56: "✘", 72: "★", 108: "●", 110: "■", 115: "▲", 116: "▼", 117: "◆"}
CID = re.compile(r"\(cid:(\d+)\)$")


def map_cid(chars):
    """(cid:N) の字: Dingbats の字体なら Unicode の字に (字体は和文の字体で出す)。分からない字には cid=True を付ける"""
    for c in chars:
        m = CID.match(c["text"])
        if not m:
            continue
        u = DINGBATS.get(int(m.group(1))) if re.search(r"dingbat|D050000L|pzd|uzd", c.get("fontname", ""), re.I) else None
        if u:
            c["text"] = u; c["fontname"] = "Dingbats"
        else:
            c["cid"] = True
    return chars


def keep_cid(chars, bg, full, sc):
    """名前の分からない字 (cid=True) は文字にせず、元の絵をその字の所だけ背景に戻す (絵のまま残す)"""
    out = []
    for c in chars:
        if c.get("cid"):
            box = (int(c["x0"] * sc) - 1, int(c["top"] * sc) - 1, int(c["x1"] * sc) + 2, int(c["bottom"] * sc) + 2)
            bg.paste(full.crop(box), box[:2])
        else:
            out.append(c)
    return out


def with_base(chars, H):
    """字に基準線 (上からの位置) を足す。pdfplumber の bottom は字体の枠の下 (字体ごとに違う下がりを含む) なので、文字の行列の原点を使う"""
    for c in chars:
        m = c.get("matrix")
        c["base"] = H - m[5] if m else c["bottom"]
    return chars


def lines_of(chars, cuts=(), tables=()):
    """文字を行に (基準線のいちばん近い行。上付き・下げた字も同じ行に)。行の中は左から、字の間が開いていれば空白。
    cuts = [(x, 基準線)] の所では行を分ける (文の中の数式の絵の前後。分けた行は fixed = 動かさない 1 行の箱)。
    tables = 表の範囲 [(x0, 上, x1, 下)]: 表の中では列の頭 (table_columns) で分ける (長い列の字が次の列のすぐ前まで来ると
    字の間が語の間と同じになり、列が 1 つの箱につながって、PowerPoint の字の幅で次の列の字が列の位置からずれた)"""
    cols = table_columns(chars, tables)
    rows = []
    for ch in sorted(chars, key=lambda c: (round(c["base"], 0), c["x0"])):
        near = [r for r in rows if abs(r["base"] - ch["base"]) < 0.45 * max(ch["size"], r["size"])]
        if near:
            r = min(near, key=lambda r: abs(r["base"] - ch["base"]))
            r["chars"].append(ch)
            if ch["size"] > r["size"]:                                 # 行の高さは大きい字のもの (上付きの字が先に来ても)
                r["base"], r["size"] = ch["base"], ch["size"]
        else:
            rows.append(dict(base=ch["base"], size=ch["size"], chars=[ch]))
    # 段組みなどで同じ高さに離れて並ぶ文字は、別の行にする (字の幅の 1.5 倍より開いていたら分ける)
    segs = []
    for r in rows:
        cs = sorted(r["chars"], key=lambda c: c["x0"])
        cur = [cs[0]]
        for c in cs[1:]:
            cut = any(cur[-1]["x1"] - 0.5 <= x <= c["x0"] + 0.5 and abs(y - r["base"]) < 0.6 * r["size"] for x, y in cuts) \
                or c.get("reg", -1) != cur[-1].get("reg", -1)              # 枠をまたがない
            cut = cut or (c["x0"] - cur[-1]["x1"] > 0.1 * c["size"] and id(c) in cols)
            if cut or c["x0"] - cur[-1]["x1"] > 1.5 * max(c["size"], cur[-1]["size"]):
                segs.append(dict(base=r["base"], chars=cur)); cur = [c]
            else:
                cur.append(c)
        segs.append(dict(base=r["base"], chars=cur))
    out = []
    for r in segs:
        cs = r["chars"]
        big = sorted(c["base"] for c in cs if c["size"] >= 0.9 * max(x["size"] for x in cs))
        mid = big[len(big) // 2]                                       # 大きい字の基準線 (添字の字に引かれない)
        base = max((c["base"] for c in cs if abs(c["base"] - mid) < 0.2 * c["size"]), default=mid)
        sz = max(c["size"] for c in cs)
        x0, x1 = cs[0]["x0"], max(c["x1"] for c in cs)
        fixed = any(abs(y - base) < 0.6 * sz and x0 - 0.6 * sz <= x <= x1 + 0.6 * sz for x, y in cuts)
        out.append(dict(base=base, top=min(c["top"] for c in cs), x0=x0, x1=x1, size=sz, reg=cs[0].get("reg", -1),
                        runs=runs_of(cs, base, sz), chars=cs, fixed=fixed))
    return sorted(out, key=lambda l: l["base"])


def table_columns(chars, tables):
    """表の中の、列の頭の字 (id の集まり)。列の頭 = 表の行の半分以上 (3 行以上) で、前が空いた字 (か行の頭の字) が始まる x で、
    どの行の字もまたがない所 (左寄せの列。「12 月 10 日」の「月」のようにたまたまそろう字は、行の半分に届かないか、
    ほかの行の字がまたぐので採らない)"""
    out = set()
    TABLE_COLS.clear()
    for t in tables:
        TABLE_COLS[t] = []
        cs = [c for c in chars if t[0] <= (c["x0"] + c["x1"]) / 2 <= t[2] and t[1] <= (c["top"] + c["bottom"]) / 2 <= t[3]]
        rows = collections.defaultdict(list)
        for c in cs:
            rows[round(c["base"])].append(c)
        heads = []                                                     # (x, 字)
        for r in rows.values():
            r.sort(key=lambda c: c["x0"])
            heads += [(c["x0"], c) for j, c in enumerate(r) if j == 0 or c["x0"] - r[j - 1]["x1"] > 0.1 * c["size"]]
        for x, c in heads:
            same = [h for h in heads if abs(h[0] - x) < 0.6]
            nrow = len({round(h[1]["base"]) for h in same})
            if nrow >= max(3, 0.5 * len(rows)) and not any(d["x0"] < x - 0.6 and d["x1"] > x + 0.6 for d in cs):
                out.add(id(c))
                if not any(abs(x - v) < 0.6 for v in TABLE_COLS[t]):
                    TABLE_COLS[t].append(x)
        # どの行の字 (と文の中の数式の絵 TABLE_OBST) もまたがない縦のすき間 (字の 0.5 倍以上) も列の境目に (0.15.4)。
        # 右寄せの数字の列 (「500」「1000」) と数式で始まる列 (「Z_i が高い」) は左がそろわず、列の頭が見つからなかった
        # (前の列とつながって「500 500」、単位の「倍」だけが列になって数字が前の列に入った)
        obst = [o for o in TABLE_OBST if t[0] <= (o["x0"] + o["x1"]) / 2 <= t[2] and t[1] <= (o["top"] + o["bottom"]) / 2 <= t[3]]
        if cs and len(rows) >= 2:
            sz = sorted(c["size"] for c in cs)[len(cs) // 2]
            ivs = sorted((it["x0"], it["x1"]) for it in cs + obst)
            seg = [list(ivs[0])]
            for a, b in ivs[1:]:
                if a <= seg[-1][1]:
                    seg[-1][1] = max(seg[-1][1], b)
                else:
                    seg.append([a, b])
            gaps = [(g0, g1) for (_, g0), (g1, _) in zip(seg, seg[1:]) if g1 - g0 >= 0.5 * sz]
            if gaps and not any(abs(seg[0][0] - v) < 0.6 for v in TABLE_COLS[t]):
                TABLE_COLS[t].append(seg[0][0])                        # いちばん左の列 (数式の絵ばかりで左がそろう字が無いとき)
            for g0, g1 in gaps:
                for r in rows.values():                                # 行ごとに、すき間の右の最初の字を列の頭に
                    c = next((c for c in r if c["x0"] >= g1 - 0.5), None)
                    if c is not None:
                        out.add(id(c))
                if not any(abs(g1 - v) < 0.6 for v in TABLE_COLS[t]):
                    TABLE_COLS[t].append(g1)
        TABLE_COLS[t].sort()
    return out


SHAPES = {}          # spec の shapes (ページ → 文字を囲む枠の四角。rcs.panelShapes)。空なら枠は飾りの絵のまま
TABLES = True        # 表を PowerPoint の表にするか (spec の tables)
TABLE_COLS = {}      # table_columns が見つけた表ごとの列の頭の x (表の範囲 → [x])
TABLE_OBST = []      # table_columns が列の境目を探すときに字と同じに見る箱 (文の中の数式の絵。tex_page が入れる)


def runs_of(cs, base=None, size=None):
    """行の字 (左から) → runs (同じ見た目の字をまとめる)。字の間が開いていれば空白。base・size は style_of へ (上付き・下付き)。
    OCR で読んだ語 (fontname "OCR") は字の画素の端で測るので和文の語の間も開いて見える: 和文の隣には空白を入れない"""
    cjk = lambda t: bool(re.match(r"[　-ヿ一-鿿＀-￯]", t))
    runs, prev = [], None
    for c in cs:
        if prev is not None and c["x0"] - prev["x1"] > 0.22 * c["size"] \
                and not (c["fontname"] == "OCR" and (cjk(prev["text"][-1:]) or cjk(c["text"][:1]))):
            add_text(runs, " ", prev, base, size)
        add_text(runs, c["text"], c, base, size)
        prev = c
    return runs


def drop_lead(ln, n):
    """行の先頭の n 字 (項目の印) を除く"""
    cs = ln["chars"][n:]
    ln.update(chars=cs, runs=runs_of(cs, ln["base"], ln["size"]), x0=cs[0]["x0"])


def join_lines(ls):
    """行をつないで 1 つの段落の runs に。TeX が折り返した行 (右の端まで届いた行) はつなぎ (英数字どうしの間だけ空白)、
    早く終わった行 (\\ など) と等幅の行 (台本の例・コード) の後は改行 [None, "\n"] (PowerPoint で直しても、元の改行の位置が残る)"""
    runs = []
    right = max(l["x1"] for l in ls)
    for j, ln in enumerate(ls):
        if j > 0 and runs and ln["runs"]:
            mono = runs[-1][0] is not None and runs[-1][0][0][0] == "Courier New" and ln["runs"][0][0][0][0] == "Courier New"
            if mono or ls[j - 1]["x1"] < right - 2 * ls[j - 1]["size"]:
                runs.append([None, "\n"])
            else:
                prev, nxt = runs[-1][1][-1:], ln["runs"][0][1][:1]
                if re.match(r"[A-Za-z0-9,.;:)]", prev) and re.match(r"[A-Za-z0-9(]", nxt):
                    runs.append([ln["runs"][0][0], " "])
        runs += [list(r) for r in ln["runs"]]
    return runs


def set_run(run, st):
    (latin, ea), bold, italic, size, rgb, bl = st
    f = run.font
    f.size = Pt(size)
    f.bold = bold; f.italic = italic
    f.color.rgb = RGBColor(*rgb)
    rPr = run._r.get_or_add_rPr()
    for tag, face in (("a:latin", latin), ("a:ea", ea)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)
    if bl:
        rPr.set("baseline", str(bl * 1000))


def bullet(para, b, indent, margin=0.0, level=0):
    """PowerPoint の箇条書き (印の色は beamer の項目の色)。
    margin = 箱の左から印まで、indent = 印から文字まで。marL = 文字の始まり、indent = 印の分だけ左へ。level = 深さ (0 から)"""
    pPr = para._p.get_or_add_pPr()
    indent = max(indent, 0); margin = max(margin, 0)
    pPr.set("marL", str(int((margin + indent) * EMU_PER_BP)))
    pPr.set("indent", str(int(-indent * EMU_PER_BP)))
    if level > 0:
        pPr.set("lvl", str(min(level, 8)))
    for tag in ("a:buClr", "a:buSzPct", "a:buFont", "a:buChar", "a:buNone", "a:buAutoNum"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    clr = etree.SubElement(pPr, qn("a:buClr")); s = etree.SubElement(clr, qn("a:srgbClr"))
    s.set("val", "%02X%02X%02X" % b["rgb"])
    sz = etree.SubElement(pPr, qn("a:buSzPct")); sz.set("val", "100000")
    if b.get("num"):
        # 番号の形と値は元の印の字から (0.15.6。「(2)」が「1.」になり、1 行ずつの箱に分けた項目は番号が 1 から数え直されていた)。
        # 「(n)」→ (n)、「n)」→ n)、「n.」→ n.、数字だけ (beamer の玉の中の番号) → 丸数字。分からなければ数えた番号で n.
        lab = (b.get("label") or "").strip()
        m = re.fullmatch(r"(\(?)(\d{1,2})([.)]?)", lab)
        kind, start = "arabicPeriod", b.get("start", 1)
        if m:
            start = int(m.group(2))
            kind = {("(", ")"): "arabicParenBoth", ("", ")"): "arabicParenR", ("", "."): "arabicPeriod"}.get(
                (m.group(1), m.group(3)), "circleNumDbPlain" if not m.group(1) and not m.group(3) else "arabicPeriod")
        an = etree.SubElement(pPr, qn("a:buAutoNum")); an.set("type", kind)
        if start != 1:
            an.set("startAt", str(start))
    else:
        fnt = etree.SubElement(pPr, qn("a:buFont")); fnt.set("typeface", "Arial")
        ch = etree.SubElement(pPr, qn("a:buChar")); ch.set("char", "●")


def add_box(slide, x0, top, width, height, paras, wrap=True, align=None):
    tb = slide.shapes.add_textbox(Emu(int(x0 * EMU_PER_BP)), Emu(int(top * EMU_PER_BP)),
                                  Emu(int(max(width, 4) * EMU_PER_BP)), Emu(int(max(height, 4) * EMU_PER_BP)))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.auto_size = None
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align is not None:
            para.alignment = align
        for st, s in p["runs"]:
            if st is None:
                para.add_line_break(); continue
            r = para.add_run(); r.text = s; set_run(r, st)
        if p.get("bullet"):
            bullet(para, p["bullet"], p["indent"], p.get("margin", 0.0), p.get("level", 0))
        para.line_spacing = Pt(round(p["pitch"], 2)) if p.get("pitch") else 1.0   # 元の基準線の間隔 (固定の行間)
        if p.get("space_before", 0) > 0.5:
            para.space_before = Pt(round(p["space_before"], 1))
    return tb


def line_pitch(groups, page_pitch=None):
    """行の間隔 (基準線から基準線): 複数行の項目・段落の中の間隔の中央値 → ページの比 (字の大きさに対する) → 字の 1.2 倍"""
    d = [b["base"] - a["base"] for g in groups for a, b in zip(g["lines"], g["lines"][1:])]
    if d:
        return sorted(d)[len(d) // 2]
    size = groups[0]["lines"][0]["size"]
    return (page_pitch if page_pitch and 1.0 < page_pitch < 1.8 else 1.2) * size


def add_picture(slide, img, x0, y0, w, h):
    buf = io.BytesIO(); img.save(buf, "PNG"); buf.seek(0)
    return slide.shapes.add_picture(buf, Emu(int(x0 * EMU_PER_BP)), Emu(int(y0 * EMU_PER_BP)),
                                    Emu(int(w * EMU_PER_BP)), Emu(int(h * EMU_PER_BP)))


def render(doc, i, dpi, transparent=False):
    page = doc[i]
    if transparent:
        return page.render(scale=dpi / 72, fill_color=(255, 255, 255, 0)).to_pil()
    return page.render(scale=dpi / 72).to_pil()


def box_for(ls, W, x0=None, center=False):
    x0 = ls[0]["x0"] if x0 is None else x0
    t0 = min(l["top"] for l in ls); right = max(l["x1"] for l in ls)
    width = right - x0 + 0.3 * ls[0]["size"] + 2
    if center:
        cx = (min(l["x0"] for l in ls) + right) / 2; width = max(width, 40) + 4; x0 = cx - width / 2
    width = min(width, W - x0)
    return x0, t0 - 0.5, width, ls[-1]["base"] - t0 + 2


# ---------------------------------------------------------------- 行 → 項目・段落 → 箱 (tex と PDF で共通)
LABEL = re.compile(r"[(（]([A-Za-z]|\d{1,2}|[ivxIVX]{2,4})[)）]")


def starts_label(ln):
    """行が「(a)」「(1)」「(iv)」などの見出しの字で始まるか (\\item[(a)] や図の説明。前の行の続きにしない)"""
    return LABEL.match("".join(c["text"] for c in ln["chars"][:6])) is not None


def crosses(breaks, y0, y1, right):
    """基準線 y0 と y1 の間に、右端 right より左から始まるブロックの境目があるか"""
    return any(y0 - 1 < y < y1 - 1 and x < right - 3 for y, x in breaks)


def block_breaks(M, top):
    """ブロックの始め・題の終わり・終わりの印から、境目の並び (高さ, そのブロックの左)。KT・KE の左は、対になる KB の左"""
    out, stack = [], []
    for m in M:
        if m["tag"] == "KB":
            stack.append(m["x"]); out.append((top(m["y"]), m["x"]))
        elif m["tag"] in ("KT", "KE"):
            x = stack[-1] if stack else m["x"]
            if m["tag"] == "KE" and stack:
                stack.pop()
            out.append((top(m["y"]), x))
    return out


def group_lines(L, find_item, breaks=(), titlepage=False):
    """行を項目と段落にまとめる。find_item(ln) は項目の印 {tag: I<深さ>/N<深さ>, x, rgb} か None。
    続きの行は、すぐ上の行で終わり左がそろう段落・項目に足す (段組みでは間に別の段の行が入るので、直前だけでなく探す)。
    動かさない行 (fixed: 文の中の数式の絵の前後、表の中) はつながない (1 行の箱にして、元の位置に置く)。
    breaks (ブロックの境目 (高さ, ブロックの左)) は直前の行の基準線に付くので、次の行の基準線の少し上までを境目と見る。
    ブロックが行より右から始まるとき (段組みの右の段のブロック) は、左の段の行の境目にしない"""
    groups = []
    for ln in L:
        it = find_item(ln)
        if it is not None:
            groups.append(dict(item=it, lines=[ln], x0=it["x"]))
            continue
        g = None
        if not titlepage and not ln.get("fixed") and not starts_label(ln):   # 「(b) …」で始まる行は新しい段落
            for c in reversed(groups[-8:]):
                last = c["lines"][-1]
                if last.get("fixed"):
                    continue
                if abs(ln["x0"] - c["lines"][0]["x0"]) < 3 and 0 <= ln["top"] - last["base"] < 0.9 * ln["size"] \
                        and ln.get("reg", -1) == last.get("reg", -1) \
                        and not crosses(breaks, last["base"], ln["base"], max(last["x1"], ln["x1"])):
                    g = c; break
        if g is not None:
            g["lines"].append(ln)
        else:
            groups.append(dict(item=None, lines=[ln], x0=ln["x0"]))
    return groups


def place_groups(slide, groups, W, breaks=(), titlepage=False):
    """項目・段落を文字の箱に置く。続く項目は 1 つのリスト (箱) に (前の項目のすぐ下で、印がリストの左端より右、
    ブロックの境目をまたがない。段組みの左右のリストは、右の初めの項目が左の終わりより上にあるので別のリストになる)。
    行の間隔は元の基準線の間隔 (固定の行間)、箱の上は最初の基準線から 0.75 × 行間。
    置いた箱の並びを返す: [{shape, paras: [段落ごとの行の並び]}] (アニメーションで、どの行がどの箱の何番目の段落かを引く)"""
    steps_ = [(b2["base"] - a["base"]) / a["size"] for g in groups for a, b2 in zip(g["lines"], g["lines"][1:])]   # 字の大きさに対する比
    pitch_page = sorted(steps_)[len(steps_) // 2] if steps_ else None
    blocks = []
    groups.sort(key=lambda g: g["lines"][0]["base"])
    for g in groups:
        # 最初の行が動かさない行 (文の中の数式の絵の前後の断片) の項目は、ほかの項目とリストにまとめず、印つきの 1 行の箱に
        # (0.15.4。「\item $h_{re}=0$：…」の「：」だけの断片などが 1 つの箱の段落になり、行間の合わせ方で数式の絵から
        # 上下にずれ、項目の印も一緒にずれていた)
        fixed_item = bool(g["item"]) and g["lines"][0].get("fixed")
        if g["item"] and not fixed_item:
            hit = None
            for b in reversed(blocks):                                 # 同じ段の、すぐ上で終わるリスト
                if not b["items"] or b.get("fixed"):
                    continue
                prev = b["groups"][-1]
                right = max(l["x1"] for p in b["groups"] for l in p["lines"])
                below = prev["lines"][-1]["base"] < g["lines"][0]["base"]
                near = g["lines"][0]["top"] - prev["lines"][-1]["base"] < 3.5 * g["lines"][0]["size"]   # 目次は項目の間が広い
                inside = b["x0"] - 3 <= g["x0"] < right
                cross = crosses(breaks, prev["lines"][-1]["base"], g["lines"][0]["base"],
                                max(right, max(l["x1"] for l in g["lines"])))
                same = prev["lines"][-1].get("reg", -1) == g["lines"][0].get("reg", -1)   # 枠をまたがない
                if below and near and inside and not cross and same:
                    hit = b; break
            if hit is not None:
                hit["groups"].append(g); continue
        blocks.append(dict(items=bool(g["item"]), groups=[g], x0=g["x0"], fixed=fixed_item))
    boxes = []
    for b in blocks:
        if not b["items"]:
            ls = b["groups"][0]["lines"]
            x0, t0, w, h = box_for(ls, W, center=titlepage)
            pitch = line_pitch([b["groups"][0]], pitch_page) if len(ls) > 1 else None
            if pitch:
                t0 = ls[0]["base"] - FIRST_BASE * pitch
            tb = add_box(slide, x0, t0, w, h, [dict(runs=join_lines(ls), pitch=pitch)], wrap=len(ls) > 1,
                         align=PP_ALIGN.CENTER if titlepage else None)
            boxes.append(dict(shape=tb, paras=[ls]))
            continue
        x0 = min(g["x0"] for g in b["groups"])
        depth0 = min(int(g["item"]["tag"][1:]) for g in b["groups"])
        pitch = line_pitch(b["groups"], pitch_page)
        paras, prev, count = [], None, {}
        for g in b["groups"]:
            ls = g["lines"]; tag = g["item"]["tag"]; lvl = int(tag[1:]) - depth0
            num = tag[0] == "N"
            # 番号は数えて書く (PowerPoint は同じ箱の続く番号でも 1 から数え直すことがあった)
            for d in [d for d in count if d >= lvl and (d > lvl or not num)]:
                del count[d]
            if num:
                count[lvl] = count.get(lvl, 0) + 1
            p = dict(runs=join_lines(ls), bullet=dict(rgb=g["item"]["rgb"], num=num, start=count.get(lvl, 1),
                                                     label=g["item"].get("label", "")),
                     indent=ls[0]["x0"] - g["x0"], margin=g["x0"] - x0, level=lvl, pitch=pitch)
            if prev is not None:                                       # 元の基準線の間隔から 1 行の分を引いた残り
                p["space_before"] = ls[0]["base"] - prev["lines"][-1]["base"] - pitch
            paras.append(p); prev = g
        alll = [l for g in b["groups"] for l in g["lines"]]
        right = max(l["x1"] for l in alll)
        t0 = alll[0]["base"] - FIRST_BASE * pitch + 0.5                 # 最初の基準線を元の位置に (下の add_box で -0.5)
        w = min(right - x0 + 0.6 * alll[0]["size"] + 3, W - x0)       # 1 行の項目が PowerPoint の字の幅で折り返さないよう少し広く
        h = alll[-1]["base"] - t0 + 2
        tb = add_box(slide, x0, t0 - 0.5, w, h, paras, wrap=True)
        boxes.append(dict(shape=tb, paras=[g["lines"] for g in b["groups"]]))
    return boxes


# ---------------------------------------------------------------- tex (beamer)
def build_tex(spec, prs, W, H):
    colors, marks = read_marks(spec["marks"])
    rec = pdfplumber.open(spec["record"])
    docs = dict(rec=pdfium.PdfDocument(spec["record"]), des=pdfium.PdfDocument(spec["design"]),
                deco=pdfium.PdfDocument(spec["deco"]) if spec.get("deco") else None,
                bare=pdfium.PdfDocument(strip_text(spec["record"])))    # 文字を抜いた record (見えている字を確かめる)
    ks = [i + 1 for i in range(len(rec.pages)) if not spec.get("pages") or i + 1 in spec["pages"]]
    report, done = [], 0
    tick(spec, "pages", 0, len(ks))
    for grp in overlay_groups(spec["record"], ks, spec.get("overlays", True)):
        P = [tex_page(spec, rec, docs, colors, marks.get(k, []), k, H) for k in grp]
        report.append(tex_slide(prs, docs, P, spec.get("dpi", 200), W, H))
        set_notes(prs.slides[-1], spec, grp)
        done += len(grp); tick(spec, "pages", done, len(ks))
    return report


def tex_page(spec, rec, docs, colors, M, k, H):
    """record の 1 ページを読む: 飾りの絵・図の切り抜き・題の行・本文の行 (と項目の印・ブロックの境目)"""
    i = k - 1
    dpi, figdpi = spec.get("dpi", 200), spec.get("figdpi", 300)
    item_rgb = colors.get("itemize item", colors.get("structure", (0, 0, 0)))
    ys = lambda tag: [m["y"] for m in M if m["tag"] == tag]           # TeX の y (下から)
    top = lambda y: H - y                                              # → 上からの y
    deco = None                                                        # 飾り (ブロックの箱・枠など) = 透明の絵
    if docs["deco"] is not None:
        d = render(docs["deco"], i, dpi, transparent=True)
        if d.split()[-1].getbbox() is not None:
            deco = d
    shapes = page_shapes(k)
    if deco is not None and shapes:
        erase_shapes(deco, shapes, dpi / 72)
        if deco.split()[-1].getbbox() is None:
            deco = None
    figs = []                                                          # 図 (tikz・画像): record の絵から切り抜く
    hi = None
    for m in M:
        if m["tag"] not in ("P", "G") or len(m["rest"]) < 3:
            continue
        wd, ht, dp = (pt_to_bp(v) for v in m["rest"][:3])
        if wd <= 0 or ht + dp <= 0:
            continue
        hi = hi or render(docs["rec"], i, figdpi); sc = figdpi / 72
        x0, y0, x1, y1 = m["x"], top(m["y"] + ht), m["x"] + wd, top(m["y"] - dp)
        crop = hi.crop((int(x0 * sc), int(y0 * sc), int(x1 * sc + 1), int(y1 * sc + 1)))
        figs.append(dict(box=(x0, y0, x1, y1), img=crop, key=(round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1), crop.tobytes())))

    def in_fig(c):
        cx, cy = (c["x0"] + c["x1"]) / 2, (c["top"] + c["bottom"]) / 2
        return any(f["box"][0] - 1 <= cx <= f["box"][2] + 1 and f["box"][1] - 1 <= cy <= f["box"][3] + 1 for f in figs)

    sc = dpi / 72
    bare = render(docs["bare"], i, dpi).convert("RGB")
    chars = visible_chars([c for c in rec.pages[i].chars if not in_fig(c)], bare, render(docs["rec"], i, dpi).convert("RGB"), sc)
    chars = assign_regions(with_base(chars, H), k)
    B, E, T, U = ys("B"), ys("E"), ys("T"), ys("U")
    title, body = [], []
    if B:
        body_top, body_bot = top(max(B)), top(min(E)) + 2 if E else H
        utop = top(U[0]) if U else 0
        # 本文の範囲の外でも、テーマだけの絵 (design) に無い字は本文の字 (textpos の \begin{textblock*} で
        # 下の方に置いた参考文献など。研究室のスライドのテンプレートの reference。2026-11-03)
        gone = []                                                      # design と record の違い (要るときだけ描く)

        def not_theme(c):
            if not gone:
                from PIL import ImageChops
                gone.append(ImageChops.difference(render(docs["des"], i, dpi).convert("RGB"),
                                                  render(docs["rec"], i, dpi).convert("RGB")).convert("L"))
            box = (int(c["x0"] * sc), int(c["top"] * sc), int(c["x1"] * sc) + 1, int(c["bottom"] * sc) + 1)
            return gone[0].crop(box).getextrema()[1] > 16
        for c in chars:
            if T and U and top(T[0]) - 2 <= c["base"] and c["top"] <= top(U[0]) + 2:
                title.append(c)
            elif body_top - 2 <= c["base"] <= body_bot + 2 and c["top"] >= utop - 1:
                body.append(c)
            elif c["top"] >= utop - 1 and not_theme(c):
                body.append(c)
    # 本文: 行 → 項目・段落 (ブロックの境目では分ける)。項目の印の字 (番号など) は除く
    items = sorted([m for m in M if re.match(r"[IN]\d$", m["tag"])], key=lambda m: -m["y"])
    ends = [m for m in M if m["tag"] == "J"]
    labels = []                                                        # 印の字の範囲 (x0, x1, 基準線)
    label_text = {}                                                    # 番号の項目の印の字 (「(2)」「3.」「4」。0.15.6)
    for m in items:
        j = min((e for e in ends if abs(e["y"] - m["y"]) < 0.5 and e["x"] >= m["x"]), key=lambda e: e["x"] - m["x"], default=None)
        if j is not None and j["x"] > m["x"] + 0.5:
            labels.append((m["x"] - 0.5, j["x"] + 0.5, top(m["y"])))
            label_text[id(m)] = "".join(c["text"] for c in sorted(body, key=lambda c: c["x0"])
                                        if m["x"] - 0.5 <= (c["x0"] + c["x1"]) / 2 <= j["x"] + 0.5
                                        and abs(c["base"] - top(m["y"])) < 0.6 * c["size"]).strip()
    body = [c for c in body if not any(a <= (c["x0"] + c["x1"]) / 2 <= b and abs(c["base"] - y) < 0.6 * c["size"]
                                       for a, b, y in labels)]
    # 文の中の数式: TeX の印 (MB・ME) の間の字を絵に。行をまたぐ式は文字のまま
    inline, cuts = [], []
    mb = {m["rest"][0]: m for m in M if m["tag"] == "MB" and m["rest"]}
    me = {m["rest"][0]: m for m in M if m["tag"] == "ME" and m["rest"]}
    used = set()
    pairs = [(mid, a, me[mid]) for mid, a in mb.items()
             if mid in me and abs(a["y"] - me[mid]["y"]) <= 1 and me[mid]["x"] > a["x"] + 0.5]
    # 入れ物の式 (beamer の columns は段を $\vcenter{…}$ に入れる) は除く: 狭い式から見て、先に採った式の字を含むもの・ほとんど和文のもの
    for mid, a, b in sorted(pairs, key=lambda p: p[2]["x"] - p[1]["x"]):
        y = top(a["y"])
        cs = [c for c in body if a["x"] - 0.3 <= (c["x0"] + c["x1"]) / 2 <= b["x"] + 0.3 and abs(c["base"] - y) < 0.9 * c["size"]]
        if not cs or any(id(c) in used for c in cs) \
                or sum(1 for c in cs if re.match(r"[　-ヿ一-鿿＀-￯]", c["text"])) > 0.5 * len(cs):
            continue
        sz = max(c["size"] for c in cs)
        inline.append(dict(chars=cs, size=sz, padx=0.05 * sz, pady=0.1 * sz, base=y,
                           box=(a["x"], min(c["top"] for c in cs), b["x"], max(c["bottom"] for c in cs))))
        used |= {id(c) for c in cs}
        cuts += [(a["x"], y), (b["x"], y)]
    body = [c for c in body if id(c) not in used]
    tables = []                                                        # 表 (tabular) の範囲。中の行はつながない
    for m in M:
        if m["tag"] == "TAB" and len(m["rest"]) >= 3:
            wd, ht, dp = (pt_to_bp(v) for v in m["rest"][:3])
            tables.append((m["x"] - 1, top(m["y"] + ht) - 1, m["x"] + wd + 1, top(m["y"] - dp) + 1))
    in_tab = lambda c: any(t[0] <= (c["x0"] + c["x1"]) / 2 <= t[2] and t[1] <= (c["top"] + c["bottom"]) / 2 <= t[3] for t in tables)
    # 縦に組んだ数式は絵に (式の元が分かれば IguanaTeX の印)。表の中は見ない。
    # 文の中の数式の横の範囲 (MB〜ME) に入る縦に組んだ塊 (\frac・\dfrac の分子・分母は基準線から離れて文の中の数式の字に
    # 入らず、別の塊になる) は、その文の中の数式の絵に合わせる。合わせた絵の範囲にかかる数式の字体の字 (分母の添字「L」は
    # 基準線が下にずれて次の行の字になる) も取り込み、塊を探し直す (0.15.3。同じ分数が 2 枚の絵に入って地を透明にすると二重に
    # 見え、「L」の入った次の行「L整合のとき，…」が丸ごと数式の絵になっていた)
    is_mf = lambda c: bool(MATH_FONT.search(c["fontname"].split("+", 1)[-1]))
    src = [c for c in body if not in_tab(c)]
    taken = set()
    for _ in range(3):
        blocks, rest = split_math(src)
        keep, gone = [], set()
        for g in blocks:
            host = next((m for m in inline if m["box"][0] - 0.5 <= g["box"][0] and g["box"][2] <= m["box"][2] + 0.5
                         and m["base"] - 2.0 * m["size"] <= g["box"][1] and g["box"][3] <= m["base"] + 1.5 * m["size"]), None)
            if host is None:
                keep.append(g)
                continue
            hb = host["box"]
            host["box"] = (hb[0], min(hb[1], g["box"][1]), hb[2], max(hb[3], g["box"][3]))
            host["chars"] = host["chars"] + g["chars"]
            gone |= {id(c) for c in g["chars"]}
        stray = []
        for c in rest + [c for g in keep for c in g["chars"]]:            # 残した塊の字も (「L整合のとき…」の「L」)
            cx, cyc = (c["x0"] + c["x1"]) / 2, (c["top"] + c["bottom"]) / 2
            host = next((m for m in inline if is_mf(c) and m["box"][0] - 0.3 <= cx <= m["box"][2] + 0.3
                         and m["box"][1] - 0.3 * m["size"] <= cyc <= m["box"][3] + 0.3 * m["size"]), None)
            if host is not None:
                host["chars"] = host["chars"] + [c]
                hb = host["box"]
                host["box"] = (hb[0], min(hb[1], c["top"]), hb[2], max(hb[3], c["bottom"]))
                stray.append(c)
        gone |= {id(c) for c in stray}
        taken |= gone
        if not stray:
            break
        src = [c for c in src if id(c) not in gone]                   # 取り込んだ字を除いて探し直す
    body = [c for c in rest if id(c) not in taken] + [c for c in body if in_tab(c)]
    blocks = inline + keep
    math = []
    if blocks:
        hi = hi or render(docs["rec"], i, figdpi)
        math = math_pictures(blocks, hi.convert("RGB"), figdpi / 72, others=body + title,
                             bare=render(docs["bare"], i, figdpi).convert("RGB"))
        # 数式の中の線 (分数の線・\overline・√ の線) は飾りの絵 (deco) にも描かれる。数式の絵の地を透明にしたので、解像度の違う
        # 2 本の線がずれて二重に見えた (deco の線は record より 2 bp ほどずれることがある)。数式の絵の字の画素のある所を 2.5 bp
        # 太らせた範囲の、飾りの絵の暗い画素だけ消す (0.15.3。文の中の数式の線は sty が deco で描かない。ここは別行立ての式のため)
        if deco is not None:
            from PIL import Image as _I, ImageFilter
            sd = dpi / 72
            for m in math:
                if m["img"].mode != "RGBA":
                    continue
                x0, y0, x1, y1 = m["box"]
                w, h = int(round((x1 - x0) * sd)), int(round((y1 - y0) * sd))
                if w < 1 or h < 1:
                    continue
                at = (int(round(x0 * sd)), int(round(y0 * sd)))
                a = m["img"].split()[3].resize((w, h)).point(lambda v: 255 if v > 40 else 0).filter(ImageFilter.MaxFilter(2 * int(2.5 * sd) + 1))
                dark = deco.crop((at[0], at[1], at[0] + w, at[1] + h)).convert("L").point(lambda v: 255 if v < 160 else 0)
                from PIL import ImageChops as _C
                deco.paste(_I.new("RGBA", (w, h), (0, 0, 0, 0)), at, _C.multiply(a, dark))   # 線 (暗い画素) だけ。地の色は残す
        for m in math:
            m["tex"] = tex_source(spec, k, m)

    def lead_x(ln):
        # 行の頭の左: 行のすぐ左に文の中の数式の絵があれば、その左 (「\item $g_mv_1$：FET」の行は数式の後の「：FET」から
        # 始まり、数式が長いと印から字の 3 倍より離れて項目にならず、印が消えていた)
        # 縦に組んだ数式の絵 (文の中の分数。split_math の塊) も、行の基準線の高さにかかれば同じに (0.15.2。「\item $Y_0=\frac{1}{Z_0}$．…」
        # は分子・分母が文の中の数式の範囲から外れて別の塊の絵になり、その左の「Y_0 =」までたどれず、項目の印が消えていた)
        x, moved = ln["x0"], True
        while moved:
            moved = False
            for m in blocks:
                bx0, bx1 = m["box"][0], m["box"][2]
                at = abs(m["base"] - ln["base"]) < 0.5 * ln["size"] if "base" in m else \
                    m["box"][1] - 0.3 * ln["size"] <= ln["base"] - 0.3 * ln["size"] <= m["box"][3] + 0.3 * ln["size"]
                if at and bx0 < x - 0.5 and x - 0.6 * ln["size"] <= bx1 <= x + 0.5:
                    x, moved = bx0, True
        return x

    def mark_item(ln):
        # 項目の印: 同じ高さで、印のすぐ右 (字の幅の 3 倍まで) に文字 (か文の中の数式) が始まる行
        x = lead_x(ln)
        m = next((m for m in items if abs(top(m["y"]) - ln["base"]) < 0.5 * ln["size"]
                  and 0 <= x - m["x"] < 3 * ln["size"]), None)
        if m is None:
            return None
        key = {"I1": "itemize item", "I2": "itemize subitem", "I3": "itemize subsubitem"}.get(m["tag"], "enumerate item")
        return dict(tag=m["tag"], x=m["x"], rgb=colors.get(key, item_rgb), label=label_text.get(id(m), ""))

    global TABLE_OBST
    TABLE_OBST = [dict(x0=m["box"][0], x1=m["box"][2], top=m["box"][1], bottom=m["box"][3]) for m in inline]
    L = lines_of(body, cuts, tables)
    TABLE_OBST = []
    for ln in L:
        cx, cyy = (ln["x0"] + ln["x1"]) / 2, ln["base"] - 0.3 * ln["size"]
        if any(t[0] <= cx <= t[2] and t[1] <= cyy <= t[3] for t in tables):
            ln["fixed"] = True
    # 表: 列の頭が分かった表の行は、PowerPoint の表のマスにする (place_table。表は表として作り直す)
    grids = []
    for t in tables:
        cols = TABLE_COLS.get(t) or []
        inside = [ln for ln in L if t[0] <= (ln["x0"] + ln["x1"]) / 2 <= t[2] and t[1] <= ln["base"] - 0.3 * ln["size"] <= t[3]]
        if TABLES and len(cols) >= 2 and inside:
            # 1 つのマスに、文の中の数式の絵をはさんで字の断片が 2 つ以上あるときは、最初の断片だけをマスに入れ、残りは表の外の
            # 動かさない 1 行の箱に (0.15.5。マスの中で空白 1 つでつないでいたので、「電力 $P_L$ (W)」の「(W)」が数式の絵に
            # 重なっていた)
            rowid, bases = {}, []
            for ln in sorted(inside, key=lambda l: l["base"]):         # 行 = 基準線が字の 0.5 倍以内 (place_table と同じ)
                if not bases or abs(ln["base"] - bases[-1]) >= 0.5 * ln["size"]:
                    bases.append(ln["base"])
                rowid[id(ln)] = len(bases)
            first = {}
            for ln in sorted(inside, key=lambda l: l["x0"]):
                j = max([0] + [j for j in range(len(cols)) if cols[j] <= ln["x0"] + 0.6])
                first.setdefault((rowid[id(ln)], j), ln)
            inside = [ln for ln in inside if any(v is ln for v in first.values())]
            grids.append(dict(box=t, cols=cols, lines=inside))
    taken = {id(ln) for g in grids for ln in g["lines"]}
    L = [ln for ln in L if id(ln) not in taken]
    # 中身が数式の絵だけの項目 (「\item $g_m = 2.2\,\mathrm{mS}$」) は文字の行が無く、項目の印が出なかった。印の右の数式の
    # 絵の左に、印だけの 1 行 (中身はノーブレークスペース) を置く (0.15.6)
    extra = []
    for m in items:
        y = top(m["y"])
        if any(abs(y - ln["base"]) < 0.5 * ln["size"] and 0 <= lead_x(ln) - m["x"] < 3 * ln["size"] for ln in L):
            continue
        at = lambda b: abs(b["base"] - y) < 0.5 * b["size"] if "base" in b else b["box"][1] <= y <= b["box"][3] + 0.3 * b["size"]
        pic = min((b for b in blocks if at(b) and 0 <= b["box"][0] - m["x"] < 3 * b["size"]), key=lambda b: b["box"][0], default=None)
        if pic is None:
            continue
        sz = pic["size"]
        st = (("Arial", "BIZ UDGothic"), False, False, round(sz, 1), (0, 0, 0), 0)
        extra.append(dict(base=y, top=y - 0.8 * sz, x0=pic["box"][0], x1=pic["box"][0] + 0.3 * sz, size=sz,
                          reg=region_at(k, pic["box"][0] + 1, y - 0.3 * sz), runs=[[st, " "]], chars=[], fixed=True))
    if extra:
        L = sorted(L + extra, key=lambda l: l["base"])
    mark_lines(L)
    # 項目の印の無い行の頭の番号 (目次の番号の玉・「1.」) も PowerPoint の番号に。玉は飾り・背景の絵から消す (tex_slide)
    erased = []
    toc = pdf_items([ln for ln in L if mark_item(ln) is None], bare, sc, kinds=("num", "ball"), erased=erased)
    find_item = lambda ln: mark_item(ln) or toc.get(id(ln))
    if deco is not None:
        from PIL import ImageDraw
        for r in erased:
            ImageDraw.Draw(deco).rectangle(r, fill=(0, 0, 0, 0))
    return dict(k=k, deco=deco, deco_key=deco.tobytes() if deco is not None else None, figs=figs, math=math, erase=erased, grids=grids, shapes=shapes,
                title=lines_of(title) if title else [], L=L, find_item=find_item,
                breaks=block_breaks(M, top), titlepage=bool(ys("L")))


def spans(keys_per_step):
    """段階ごとの鍵の集まり → {鍵: (最初の段階, 消える段階 か None)} (最初に出てから続けて見えている間)"""
    out = {}
    for s, keys in enumerate(keys_per_step):
        for g in keys:
            if g not in out:
                end = next((t for t in range(s + 1, len(keys_per_step)) if g not in keys_per_step[t]), None)
                out[g] = (s, end)
    return out


def stepper():
    """段階のアニメーションを集める: (anim, animate)。anim = {段階: [(形, 段落 か None, 種類, 値)]}。
    段階 0 はスライドを出したとき (クリックなし)。種類: "in" 表示・"out" 非表示・"fade" 透明 (値 = 不透明度)・
    "move" 軌跡 (値 = (前のずれ, 次のずれ) = スライドの幅・高さに対する比の (x, y))。
    animate(形, 段落 か None, 出る段階, 消える段階 か None) は表示・非表示の近道"""
    anim = collections.defaultdict(list)

    def animate(shape, para, s0, end):
        if s0 > 0:
            anim[s0].append((shape, para, "in", None))
        if end is not None:
            anim[end].append((shape, para, "out", None))
    return anim, animate


def faint_of(q, t):
    """q (前の段階の字・色) が t (最後の段階) を薄くしたもの (beamer の transparent) なら、その不透明度。違えば None"""
    if len(q) != len(t) or any(a[1] != b[1] for a, b in zip(q, t)) or q == t:
        return None
    al = []
    for (fc, _), (c, _) in zip(q, t):
        for f, v in zip(fc, c):
            if f < v - 2:                                              # 濃くなっている = 薄くしたものではない
                return None
            if 255 - v > 30:
                al.append((255 - f) / (255 - v))
    return min(0.9, max(0.05, sum(al) / len(al))) if al else None


def place_text(slide, P, W, H, anim, animate):
    """段階のページ P (それぞれ L = 行 (mark_lines の key 付き)、find_item、breaks、titlepage) の文字を箱に置き、
    段階ごとの変化を見分けて PowerPoint のアニメーションにする。
      最後の段階の文字で箱を作る (PowerPoint の編集の画面には、できあがりの形が見える)。
      前の段階のページで、箱の行と同じ字・色の行 (左がそろう) を探し、箱ごとに上下のずれ (中央値) を求める。
        ずれのある段階 = 動く: 箱をスライドを出したときにずらしておき、段階ごとに「軌跡」で動かす。
        ずれを引いて同じ位置の行 = その段階で見えている。前の段階に無い段落 = その段階で「表示」。
        薄い色の同じ字 (transparent) = 「透明」で薄く出しておき、その段階で濃く。
      どの箱の行にもならない前の段階の行 (\\only の入れ替えなど) は、別の箱にして「表示」「非表示」。置いた箱の並びを返す"""
    last, n = P[-1], len(P)
    boxes = place_groups(slide, group_lines(last["L"], last["find_item"], last["breaks"], last["titlepage"]),
                         W, last["breaks"], last["titlepage"])
    used = [set() for _ in P]                                          # 箱の行になった前の段階の行
    for b in boxes:
        b["final"] = True                                              # できあがり (最後の段階) の箱。照合するのはこれだけ
        lines = [ln for ls in b["paras"] for ln in ls]
        offs = [None] * (n - 1) + [0.0]
        state = {}                                                     # (id(行), 段階) → ("on" / "faint", 不透明度)
        for s in range(n - 1):
            cands = []
            for ln in lines:
                base, x0, text = ln["key"]
                best = None
                for q in P[s]["L"]:
                    qb, qx, qt = q["key"]
                    if id(q) in used[s] or abs(qx - x0) >= 2:
                        continue
                    kind = ("on", 1.0) if qt == text else (("faint", faint_of(qt, text)) if faint_of(qt, text) else None)
                    if kind and (best is None or abs(qb - base) < abs(best[1] - base)):
                        best = (q, qb, kind)
                if best:
                    cands.append((ln, best))
            if not cands:
                continue
            d = sorted(qb - ln["key"][0] for ln, (q, qb, kind) in cands)[len(cands) // 2]
            offs[s] = d if abs(d) >= 1 else 0.0
            for ln, (q, qb, kind) in cands:
                if abs(qb - ln["key"][0] - offs[s]) < 2 and id(q) not in used[s]:
                    state[(id(ln), s)] = kind; used[s].add(id(q))
        for s in range(n - 2, -1, -1):                                 # 何も見えていない段階は、次の段階のずれ
            if offs[s] is None:
                offs[s] = offs[s + 1]
        moving = any(abs(o) >= 1 for o in offs)
        for j, ls in enumerate(b["paras"]):
            st = [state.get((id(ls[0]), s)) for s in range(n - 1)] + [("on", 1.0)]
            s_on = next(s for s in range(n) if st[s] and st[s][0] == "on")
            s_vis = next(s for s in range(n) if st[s])
            faint = [st[s][1] for s in range(s_vis, s_on) if st[s] and st[s][0] == "faint"]
            if s_vis > 0:
                anim[s_vis].append((b["shape"], j, "in", None))
            if moving:
                # 軌跡は段落ごと (段落ごとに表示する箱では、形ごとの軌跡が後から出る段落に効かなかった)。
                # 後から出る段落は、出る段階から動かす (最初の効果が「表示」でないと、はじめから見えてしまう)
                if offs[s_vis]:
                    anim[s_vis].append((b["shape"], j, "move", ((0, 0), (0, offs[s_vis] / H))))
                for s in range(s_vis + 1, n):
                    if offs[s] != offs[s - 1]:
                        anim[s].append((b["shape"], j, "move", ((0, offs[s - 1] / H), (0, offs[s] / H))))
            if faint:
                anim[0].append((b["shape"], j, "fade", sorted(faint)[len(faint) // 2]))
                anim[s_on].append((b["shape"], j, "fade", 1.0))
    # どの箱の行にもならなかった行 (最後の段階に無い字・位置の変わる別の字)
    rest = [dict(p, L=[ln for ln in p["L"] if id(ln) not in used[s]]) for s, p in enumerate(P[:-1])]
    assign_sigs(rest)
    seen = spans([p["sigs"] for p in rest] + [set()])
    done = set()
    for s, p in enumerate(rest):
        ex = [ln for ln in p["L"] if ln["sig"] not in done]
        done |= {ln["sig"] for ln in ex}
        if not ex:
            continue
        more = place_groups(slide, group_lines(ex, p["find_item"], p["breaks"], p["titlepage"]), W, p["breaks"], p["titlepage"])
        for b in more:
            for j, ls in enumerate(b["paras"]):
                animate(b["shape"], j, s, seen[ls[0]["sig"]][1])
        boxes += more
    return boxes


def page_shapes(k):
    """ページ k の文字を囲む枠 (rcs.panelShapes の行 [左 上 右 下 R G B 線の太さ 丸み×4]) → [{box, rgb, lw, rad, key}]。
    大きい順 (外の枠が下に来る)"""
    rows = SHAPES.get("p%d" % k) or []
    if rows and not isinstance(rows[0], list):
        rows = [rows]                                                  # 1 つだけ (MATLAB の jsonencode)
    out = []
    for r in rows:
        box = tuple(r[0:4]); rgb = tuple(int(v) for v in r[4:7])
        out.append(dict(box=box, rgb=rgb, lw=r[7], rad=tuple(r[8:12]),
                        key=(tuple(round(v, 1) for v in box), rgb, round(r[7], 1))))
    return sorted(out, key=lambda s: -(s["box"][2] - s["box"][0]) * (s["box"][3] - s["box"][1]))


def erase_shapes(deco, shapes, sc):
    """飾りの絵 (透明の地) から、図形にした枠の画素を消す: 四角の中 (少し広く) で、枠の色に近い画素 (縁のなめらかにした
    画素も、透明の地では同じ色で不透明度だけ低い)。影 (黒の薄い画素) と、枠の中の別の色の飾りは残す"""
    W_, H_ = deco.size
    px = deco.load()
    for s in shapes:
        x0, y0, x1, y1 = s["box"]
        a0, b0 = max(0, int(x0 * sc) - 2), max(0, int(y0 * sc) - 2)
        a1, b1 = min(W_, int(x1 * sc) + 3), min(H_, int(y1 * sc) + 3)
        R, G, B = s["rgb"]
        for y in range(b0, b1):
            for x in range(a0, a1):
                r, g, b, a = px[x, y]
                if a and abs(r - R) + abs(g - G) + abs(b - B) < 60:
                    px[x, y] = (0, 0, 0, 0)


def add_frame(slide, s):
    """文字を囲む枠を PowerPoint の図形に。角の丸みが 4 つとも同じなら角丸四角形、上と下で違えば「上の 2 つの角を丸めた四角形」
    (ブロックの題 = 上だけ丸い、本文 = 下だけ丸い。下だけのときは上下に裏返す)、丸みが無ければ四角形。線の枠は塗り無し"""
    from pptx.enum.shapes import MSO_SHAPE
    x0, y0, x1, y1 = s["box"]
    w, h = x1 - x0, y1 - y0
    tl, tr, br, bl = s["rad"]
    top, bot = (tl + tr) / 2, (br + bl) / 2
    m = max(min(w, h), 1)
    if s["lw"] > 0 or max(top, bot) < 1:
        kind, adj = MSO_SHAPE.RECTANGLE, []
    elif abs(top - bot) < 1.5:
        kind, adj = MSO_SHAPE.ROUNDED_RECTANGLE, [min(0.5, (top + bot) / 2 / m)]
    else:
        kind, adj = MSO_SHAPE.ROUND_2_SAME_RECTANGLE, [min(0.5, max(top, bot) / m), min(0.5, min(top, bot) / m)]
    sh = slide.shapes.add_shape(kind, Emu(int(x0 * EMU_PER_BP)), Emu(int(y0 * EMU_PER_BP)),
                                Emu(int(w * EMU_PER_BP)), Emu(int(h * EMU_PER_BP)))
    for i, v in enumerate(adj):
        sh.adjustments[i] = v
    if kind == MSO_SHAPE.ROUND_2_SAME_RECTANGLE and bot > top:
        sh._element.spPr.get_or_add_xfrm().set("flipV", "1")          # 下だけ丸い
    if s["lw"] > 0:
        sh.fill.background()
        sh.line.color.rgb = RGBColor(*s["rgb"]); sh.line.width = Pt(round(s["lw"], 2))
    else:
        sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor(*s["rgb"])
        sh.line.fill.background()
    sh.shadow.inherit = False
    sh.name = "rcs-frame"
    return sh


NO_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"   # PowerPoint の表のスタイル「スタイルなし、表のグリッドなし」


def place_table(slide, g, W):
    """表 (tabular) を PowerPoint の表に。列 = 列の頭の x (table_columns)、行 = 基準線。罫線と塗りは元の絵 (飾り・背景) に
    残っているので、表は線も塗りも無し。マスの字は元の左の位置 (列の頭からの余白) と基準線に置く。
    文の中の数式の絵は表の上に重ねる (マスには入れない)。1 つのマスに分かれた行 (数式の前後) は空白でつなぐ"""
    ls = sorted(g["lines"], key=lambda l: l["base"])
    rows = []                                                          # [基準線, 字の大きさ, [行]]
    for ln in ls:
        if rows and abs(ln["base"] - rows[-1][0]) < 0.5 * ln["size"]:
            rows[-1][2].append(ln); rows[-1][1] = max(rows[-1][1], ln["size"])
        else:
            rows.append([ln["base"], ln["size"], [ln]])
    cols = g["cols"]
    left = min(cols[0], min(l["x0"] for l in ls))
    right = max(g["box"][2], max(l["x1"] for l in ls) + 2)
    edges = [left] + cols[1:] + [min(right, W)]
    lead = lambda r: 0.9 * r[1]                                        # 行の上から基準線まで (行間 1.2 × 字の 0.75)
    tops = [r[0] - lead(r) for r in rows]
    hs = [tops[i + 1] - tops[i] for i in range(len(rows) - 1)] + [1.25 * rows[-1][1]]
    gf = slide.shapes.add_table(len(rows), len(edges) - 1, Emu(int(left * EMU_PER_BP)), Emu(int(tops[0] * EMU_PER_BP)),
                                Emu(int((edges[-1] - left) * EMU_PER_BP)), Emu(int(sum(hs) * EMU_PER_BP)))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    for a in ("firstRow", "bandRow", "firstCol", "lastRow", "lastCol", "bandCol"):
        tblPr.set(a, "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = etree.SubElement(tblPr, qn("a:tableStyleId"))
    sid.text = NO_STYLE
    for j in range(len(edges) - 1):
        tbl.columns[j].width = Emu(int((edges[j + 1] - edges[j]) * EMU_PER_BP))
    for i, r in enumerate(rows):
        tbl.rows[i].height = Emu(int(hs[i] * EMU_PER_BP))
        cells = collections.defaultdict(list)
        for ln in sorted(r[2], key=lambda l: l["x0"]):
            j = max([0] + [j for j in range(len(edges) - 1) if edges[j] <= ln["x0"] + 0.6])
            cells[j].append(ln)
        for j in range(len(edges) - 1):
            cell = tbl.cell(i, j)
            cell.fill.background()
            cell.margin_top = cell.margin_bottom = cell.margin_right = 0
            cell.margin_left = Emu(int(max(0, (cells[j][0]["x0"] - edges[j]) if cells.get(j) else 0) * EMU_PER_BP))
            cell.vertical_anchor = MSO_ANCHOR.TOP
            para = cell.text_frame.paragraphs[0]
            para.line_spacing = Pt(round(1.2 * r[1], 2))
            if not cells.get(j):
                para.font.size = Pt(round(r[1], 1))                   # 空のマスも行の字の大きさ (行が高くならない)
                continue
            for n, ln in enumerate(cells[j]):
                if n:
                    rr = para.add_run(); rr.text = " "; set_run(rr, ln["runs"][0][0])
                for st, s in ln["runs"]:
                    rr = para.add_run(); rr.text = s; set_run(rr, st)
        # 列をまたぐ字 (\multicolumn など) は、右の空いたマスとつなぐ
        for j in sorted(cells):
            k = j
            x1 = max(l["x1"] for l in cells[j])
            while k + 1 < len(edges) - 1 and x1 > edges[k + 1] + 1 and not cells.get(k + 1):
                k += 1
            if k > j:
                tbl.cell(i, j).merge(tbl.cell(i, k))
    return gf


def tex_slide(prs, docs, P, dpi, W, H):
    """record の 1 組のページ (段階が 1 つならふつうの 1 枚) → スライド 1 枚。背景 = テーマのデザイン、
    飾り・図は段階ごとに違えば別の絵にしてクリックで出す・消す。文字は PDF だけのときと同じ (最後の段階の文字 + 出す・消す)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    des = render(docs["des"], P[0]["k"] - 1, dpi).convert("RGB")
    for p in P:                                                        # 目次の番号の玉 (PowerPoint の番号に置き換えた) を消す
        for r in p["erase"]:
            fill_around(des, r)
    slide.shapes.add_picture(png(des), 0, 0, prs.slide_width, prs.slide_height)
    anim, animate = stepper()
    # 飾り: 図と文字の下 (枠の中の白い塗りが図を隠さないように)。続く段階で同じ絵なら 1 枚
    for key, (s0, end) in spans([{p["deco_key"]} - {None} for p in P]).items():
        d = next(p["deco"] for p in P if p["deco_key"] == key)
        animate(slide.shapes.add_picture(png(d), 0, 0, prs.slide_width, prs.slide_height), None, s0, end)
    # 文字を囲む枠 (PowerPoint の図形): 飾りの絵の上、図の下。続く段階で同じなら 1 つ
    for key, (s0, end) in spans([{sh["key"] for sh in p.get("shapes", [])} for p in P]).items():
        sh = next(sh for sh in P[s0]["shapes"] if sh["key"] == key)
        animate(add_frame(slide, sh), None, s0, end)
    nfig = 0
    for key, (s0, end) in spans([{f["key"] for f in p["figs"]} for p in P]).items():
        f = next(f for f in P[s0]["figs"] if f["key"] == key)
        x0, y0, x1, y1 = f["box"]
        animate(add_picture(slide, f["img"], x0, y0, x1 - x0, y1 - y0), None, s0, end)
        nfig += 1
    for g in P[-1].get("grids", []):                                   # 表 (最後の段階のもの。数式の絵より下)
        place_table(slide, g, W)
    nmath = place_math(slide, P, animate)
    last = P[-1]
    texts = 0
    if last["title"]:
        L = last["title"]
        x0, t0, _, h = box_for(L, W)
        tb = add_box(slide, x0, t0, W - x0 - 4, h + 2, [dict(runs=l["runs"]) for l in L], wrap=False)
        texts += 1
    boxes = place_text(slide, P, W, H, anim, animate)
    if anim:
        add_timing(slide, anim)
    if FIT is not None:
        items = ([(tb, [[l] for l in last["title"]])] if last["title"] else []) + \
                [(b["shape"], b["paras"]) for b in boxes if b.get("final")]
        k = last["k"] - 1
        fit_record(len(prs.slides) - 1, items, render(docs["rec"], k, FIT_DPI).convert("RGB"),
                   render(docs["bare"], k, FIT_DPI).convert("RGB"),
                   holes=[(c["x0"], c["top"], c["x1"], c["bottom"]) for m in last.get("math", []) for c in m["chars"]])
    return dict(page=P[0]["k"], pages=[p["k"] for p in P], texts=texts + len(boxes), figures=nfig,
                title=bool(last["title"]), steps=len(P), math=nmath,
                iguanatex=sum(1 for m in last["math"] if m.get("tex")))


# ---------------------------------------------------------------- PDF だけ
def build_pdf(spec, prs, W, H):
    src = spec["pdf"]
    plumb = pdfplumber.open(src)
    doc = pdfium.PdfDocument(strip_text(src))   # 文字を描く命令を抜いた写しを描く (元のファイルは変えない)
    orig = pdfium.PdfDocument(src)              # 見えている字を確かめる (beamer の \pause などで隠れた字も PDF に残っている)
    dpi = spec.get("dpi", 200)
    ks = [i + 1 for i in range(len(plumb.pages)) if not spec.get("pages") or i + 1 in spec["pages"]]
    report, done = [], 0
    tick(spec, "pages", 0, len(ks))
    for grp in overlay_groups(src, ks, spec.get("overlays", True)):
        report.append(pdf_slide(prs, plumb, doc, orig, grp, dpi, W, H, spec.get("figdpi", 300), spec.get("ocr")))
        set_notes(prs.slides[-1], spec, grp)
        done += len(grp); tick(spec, "pages", done, len(ks))
    return report


def overlay_groups(src, ks, merge=True):
    """続くページで、ページの番号 (PDF のページラベル。beamer はフレームの番号) が同じものを 1 つの組に (beamer の段階 = オーバーレイ)"""
    if not merge:
        return [[k] for k in ks]
    try:
        from pypdf import PdfReader
        labels = list(PdfReader(src).page_labels)
    except Exception:
        return [[k] for k in ks]
    out = []
    for k in ks:
        if out and out[-1][-1] == k - 1 and labels[k - 2] == labels[k - 1]:
            out[-1].append(k)
        else:
            out.append([k])
    return out


MATH_FONT = re.compile(r"Math|CMMI|CMSY|CMEX|CMBSY|MSAM|MSBM|EUFM|EUSM|EUEX|RSFS", re.I)
MATH_NEUTRAL = set("()（）[]［］{}｛｝,，.．:：;；=＝|｜‖-−+＋")
# 字から見た数式らしさ (字体で分からない PDF のため。beamer の既定は数式も本文の字体): ギリシャ文字・数式の記号・矢印・数式の英数字
MATH_CHAR = re.compile("[Ͱ-Ͽ←-⇿∀-⋿⟀-⟯⦀-⫿\U0001d400-\U0001d7ff=+<>^]")
TEXT_CHAR = re.compile("[぀-ヿ㐀-鿿＀-￯]")    # 和文の字は本文
FUNC_WORDS = {"sin", "cos", "tan", "log", "ln", "exp", "max", "min", "arg", "det", "lim", "sup", "inf", "mod", "dB"}


def math_share(cs, is_font_math):
    """行の字のうち数式らしいものの割合 (括弧・句読点・= などは数えない)。数式らしい字 = 数式の字体の字、
    数式の記号・ギリシャ文字、斜体の 1 字 (前後に斜体の字が続かない = 変数)、関数名。
    本文らしい字 = 和文、立体の英字が 3 字以上続く語 (関数名は除く)"""
    core = [c for c in cs if c["text"].strip() and c["text"] not in MATH_NEUTRAL]
    if not core:
        return 0.0
    italic = lambda c: bool(re.search(r"Italic|Oblique|-It\b|CMTI|CMMI", c["fontname"], re.I)) and c["text"].isalpha()
    words, cur = [], []                                                # 立体の英字の語
    for c in cs:
        if c["text"].isascii() and c["text"].isalpha() and not italic(c):
            if cur and c["x0"] - cur[-1]["x1"] > 0.15 * c["size"]:
                words.append(cur); cur = []
            cur.append(c)
        else:
            if cur:
                words.append(cur); cur = []
    if cur:
        words.append(cur)
    func = {id(c) for w in words if "".join(c["text"] for c in w) in FUNC_WORDS for c in w}
    # 単位 (0.15.2): 数字か閉じ括弧のすぐ後 (字の 0.4 倍まで) の 3 字までの立体の英字 (siunitx の「1 mS」「(1+j) mS」。数式の中の単位は本文の字体)。
    # 数えないと、別行立ての式「Y_0 = (1+j) mS」が数式の行に届かず文字の箱になっていた
    unit = set()
    for w in words:
        prev = [d for d in cs if d["x1"] <= w[0]["x0"] + 0.1 and w[0]["x0"] - d["x1"] < 0.4 * w[0]["size"]
                and abs(d.get("base", d["bottom"]) - w[0].get("base", w[0]["bottom"])) < 0.3 * w[0]["size"]]
        last = max(prev, key=lambda d: d["x1"])["text"] if prev else ""
        if len(w) <= 3 and (last.isdigit() or last in ")）]"):
            unit |= {id(c) for c in w}
    textw = {id(c) for w in words if len(w) >= 3 and id(w[0]) not in func and id(w[0]) not in unit for c in w}
    m = 0
    for i, c in enumerate(core):
        if TEXT_CHAR.search(c["text"]) or id(c) in textw:
            continue
        lone = italic(c) and not any(italic(d) and d is not c and abs(d["x0"] - c["x1"]) < 0.15 * c["size"] or
                                     italic(d) and d is not c and abs(c["x0"] - d["x1"]) < 0.15 * c["size"] for d in core)
        if is_font_math(c) or MATH_CHAR.search(c["text"]) or lone or id(c) in func or id(c) in unit:
            m += 1
    return m / len(core)


def stacked_small(seg):
    """行の中に、小さな字 (行の字の 0.85 倍未満) が上下に重なって並ぶ所がある (\\tfrac12 の 1 と 2 など)"""
    sm = [c for c in seg["chars"] if c["size"] < 0.85 * seg["size"] and c["text"].strip()]
    for i, a in enumerate(sm):
        for b in sm[i + 1:]:
            ov = min(a["x1"], b["x1"]) - max(a["x0"], b["x0"])
            if ov > 0.3 * min(a["x1"] - a["x0"], b["x1"] - b["x0"]) and abs(a["base"] - b["base"]) > 0.35 * seg["size"]:
                return True
    return False


def split_math(chars):
    """数式の字体 (unicode-math の …Math、Computer Modern の CMMI・CMSY・CMEX など) の字のうち、縦に組んだもの
    (行列・分数・大きな括弧・何行にもわたる数式) を塊にして返す: (塊の並び [{box (bp), chars, size}], 残りの字)。
    行 (lines_of の 1 区切り) で、数式の字が 6 割以上 (括弧・句読点・= は数えない) のものを「数式の行」とする。
    行どうしをつなぐのは: 上下に近い (字の 0.6 倍まで・左右が字の 0.8 倍まで近い) ほぼ数式だけの行 (8.5 割以上) どうし、
    ふつうの行間より詰まって左右が重なる行 (行の中心の差が字の 0.8 倍未満。行列の行・分数の分子と分母)、
    小さい数式の行 (分数の分子・分母、重なった添字。もう一方の幅の中に収まる短いもの) といちばん近い大きい行。
    数式の字体の字を含み、2 行以上か、大きな字 (字の 1.3 倍) のある数式の行か、1 行でもほぼ数式の字体だけの行 (別行立ての式)
    か、小さな字が上下に重なる行 (\\tfrac12 などの小さな分数。字体によらない) が塊。
    文の中の 1 行の数式 (本文の字に混じるもの) は文字のまま (添字は上付き・下付き)"""
    is_math = lambda c: bool(MATH_FONT.search(c["fontname"].split("+", 1)[-1]))
    segs = []
    for ln in lines_of(chars):
        cs = ln["chars"]
        share = math_share(cs, is_math)                                # 字体と字の両方から
        mathy = any(map(is_math, cs)) or (share >= 0.6 and any(MATH_CHAR.search(c["text"]) for c in cs))
        # 和文の注のある別行立ての式 (0.15.2。「Y_C = jωC = j 1 mS （虚数）」の \text{（虚数）}): 数式の字体の字で始まり、
        # 和文が少ない (数える字の 3 割まで) 行は、和文を除いて割合を見る。文の中の数式は MB・ME の印で先に除いてあるので、
        # ここに来る数式の字体の字で始まる行は別行立ての式
        strong = share >= 0.85
        if mathy and not strong:
            lead = next((c for c in sorted(cs, key=lambda c: c["x0"]) if c["text"].strip()), None)
            core = [c for c in cs if c["text"].strip() and c["text"] not in MATH_NEUTRAL]
            cjk = [c for c in core if TEXT_CHAR.search(c["text"])]
            if lead is not None and is_math(lead) and cjk and len(cjk) <= 0.3 * len(core):
                strong = math_share([c for c in cs if not TEXT_CHAR.search(c["text"])], is_math) >= 0.85
        segs.append(dict(chars=cs, math=mathy, dom=share >= 0.6, strong=strong and mathy,
                         prose=share < 0.4 and sum(1 for c in cs if TEXT_CHAR.search(c["text"])) >= 3,
                         size=sorted(c["size"] for c in cs)[len(cs) // 2],
                         box=(min(c["x0"] for c in cs), min(c["top"] for c in cs), max(c["x1"] for c in cs), max(c["bottom"] for c in cs))))
    parent = list(range(len(segs)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]; i = parent[i]
        return i

    def near(a, b):
        t = max(a["size"], b["size"])
        return a["box"][0] - 0.8 * t < b["box"][2] and b["box"][0] - 0.8 * t < a["box"][2] \
            and a["box"][1] - 0.6 * t < b["box"][3] and b["box"][1] - 0.6 * t < a["box"][3]

    def inner(u, v):
        # 小さい数式の行 (分数の分子・分母、重なった添字) は、大きい行の幅の中に収まる短いものだけ (下の小さな字の注は別)
        t = v["size"]
        return u["dom"] and u["size"] < 0.85 * v["size"] and u["box"][0] >= v["box"][0] - t \
            and u["box"][2] <= v["box"][2] + t and u["box"][2] - u["box"][0] <= 0.6 * (v["box"][2] - v["box"][0])
    cy = lambda g: (g["box"][1] + g["box"][3]) / 2
    prose = lambda g: g["prose"]
    for i, a in enumerate(segs):
        for j in range(i + 1, len(segs)):
            b = segs[j]
            # 両方がほぼ数式だけの行、または、ふつうの行間より詰まって重なる行 (行列の行・分数の分子と分母。字体によらない。
            # beamer の既定は数式の字も本文の字体)
            t = 0.8 * max(a["size"], b["size"])
            stacked = abs(cy(a) - cy(b)) < t and a["box"][0] - t < b["box"][2] and b["box"][0] - t < a["box"][2]
            # 和文の多い文の行 (和文 3 字以上・数式らしさ 4 割未満) は、詰まって重なる行としてつながない (0.15.3。「\item $Y_0=\dfrac{1}{Z_0}$．
            # 4 つの式は…」の分子・分母が右の文の行とつながり、行全体が数式の絵になって項目の印が消えていた)
            if stacked and (prose(a) or prose(b)):
                stacked = False
            if (a["strong"] and b["strong"] and near(a, b)) or stacked:
                parent[find(i)] = find(j)
    for i, u in enumerate(segs):                                       # 小さい行は、いちばん近い大きい行 1 つにだけつなぐ
        cand = [j for j, v in enumerate(segs) if j != i and inner(u, v) and near(u, v)]
        if cand:
            j = min(cand, key=lambda j: abs(cy(segs[j]) - cy(u)))
            parent[find(i)] = find(j)
    # 何行かにまたがる塊の高さの中にあり、すぐ横 (字の 0.8 倍まで) にある行も足す (別行立ての数式の「A =」「, f(x) =」など。
    # 行列・分数の行の間が空くので、行の中でも区切られる)
    changed = True
    while changed:
        changed = False
        members = collections.defaultdict(list)
        for i in range(len(segs)):
            members[find(i)].append(i)
        for r, idx in list(members.items()):
            if len(idx) < 2 or not any(segs[i]["math"] for i in idx):
                continue
            x0 = min(segs[i]["box"][0] for i in idx); x1 = max(segs[i]["box"][2] for i in idx)
            y0 = min(segs[i]["box"][1] for i in idx); y1 = max(segs[i]["box"][3] for i in idx)
            t = 0.8 * max(segs[i]["size"] for i in idx)
            for j, g in enumerate(segs):
                if find(j) == find(r) or not (y0 <= cy(g) <= y1) or prose(g):   # 和文の多い文の行は足さない (0.15.3)
                    continue
                if g["box"][0] - t < x1 and x0 - t < g["box"][2]:
                    parent[find(j)] = find(r); changed = True
            if changed:
                break
    groups = collections.defaultdict(list)
    for i, g in enumerate(segs):
        groups[find(i)].append(g)
    blocks, taken = [], set()
    for g in groups.values():
        if not any(x["math"] for x in g):                              # 数式の字体の字が 1 つも無い塊 (図の中の詰まったラベルなど) は文字のまま
            continue
        big = any(x["dom"] and any(c["size"] > 1.3 * x["size"] or (c["bottom"] - c["top"]) > 1.8 * x["size"] for c in x["chars"])
                  for x in g)
        if len(g) < 2 and not big and not g[0]["strong"] and not stacked_small(g[0]):
            continue
        box = (min(x["box"][0] for x in g), min(x["box"][1] for x in g), max(x["box"][2] for x in g), max(x["box"][3] for x in g))
        # 箱の中の字はすべて絵に (数式の中の \\mathrm の字は本文の字体)
        cs = [c for c in chars if id(c) not in taken and box[0] - 0.5 <= (c["x0"] + c["x1"]) / 2 <= box[2] + 0.5
              and box[1] - 0.5 <= (c["top"] + c["bottom"]) / 2 <= box[3] + 0.5]
        blocks.append(dict(chars=cs, size=max(x["size"] for x in g), box=box))
        taken |= {id(c) for c in cs}
    return blocks, [c for c in chars if id(c) not in taken]


def ink_only(img):
    """数式の絵 → 地を透明にした RGBA (字の色 + 不透明度)。地 = 絵の縁の画素のいちばん多い色で、縁の 6 割以上がその色 (±10) の
    ときだけ (一様でない地 = 図の上・色の境目にかかる絵は、そのまま不透明)。不透明度 = 地との差のいちばん大きなチャンネル
    (絵の中の差の最大で不透明)、字の色 = 地 + (絵 - 地) / 不透明度 (字の無い所の色は地のまま。不透明度を捨てれば元の絵)。
    分数の線・√ の線も地と違う色なので残る。0.15.3: ブロックの箱が PowerPoint の図形 (色を丸めた塗り) になり、地の色ごと
    切り抜いた数式の絵の地が図形の色・縁と合わず、記号の後ろに四角が見えていた"""
    from PIL import Image, ImageChops, ImageMath
    img = img.convert("RGB")
    w, h = img.size
    if w < 3 or h < 3:
        return img
    px = img.load()
    edge = [px[x, y] for x in range(w) for y in (0, h - 1)] + [px[x, y] for y in range(1, h - 1) for x in (0, w - 1)]
    mode = collections.Counter(tuple(v // 4 * 4 for v in p) for p in edge).most_common(1)[0][0]
    near = [p for p in edge if max(abs(a - b) for a, b in zip(p, mode)) <= 10]
    if len(near) < 0.6 * len(edge):
        return img
    bgc = tuple(round(sum(p[i] for p in near) / len(near)) for i in range(3))
    f, g = img.split(), Image.new("RGB", img.size, bgc).split()
    d = ImageChops.lighter(ImageChops.lighter(ImageChops.difference(f[0], g[0]), ImageChops.difference(f[1], g[1])),
                           ImageChops.difference(f[2], g[2]))
    top = d.getextrema()[1]
    if top < 24:                                                       # 字が見えない (地だけ): そのまま
        return img
    k = 255.0 / top
    a = d.point(lambda v: 0 if v < 6 else min(255, int(v * k + 0.5)))
    bands = [ImageMath.lambda_eval(lambda x: x["convert"](x["min"](x["max"](
        x["g"] + (x["f"] - x["g"]) * 255 / x["max"](x["a"], 1), 0), 255), "L"), f=fb, g=gb, a=a) for fb, gb in zip(f, g)]
    return Image.merge("RGBA", bands + [a])


def math_pictures(blocks, full, sc, figsc=None, others=None, bare=None):
    """数式の塊 → 元の絵 (文字のある絵) の切り抜き。箱は字より少し広く (行列の括弧の線などが入るように)。
    others (数式でない字) と bare (字を消した絵、full と同じ解像度) があれば、切り抜きにかかる数式でない字の範囲を bare で塗る
    (0.15.2。数式のすぐ後の「，」「°」「振幅」のかけらが絵に入り、PowerPoint の字と二重に見えていた。数式の字の範囲は残す)"""
    from PIL import Image, ImageDraw
    out = []
    for b in blocks:
        pad = b.get("pady", 0.3 * b["size"])                           # 文の中の数式は字の 0.1 倍 (0.15.3。ブロックの題の帯にかからない)
        px = b.get("padx", pad)
        x0, y0, x1, y1 = b["box"][0] - px, b["box"][1] - pad, b["box"][2] + px, b["box"][3] + pad
        rect = (int(x0 * sc), int(y0 * sc), int(x1 * sc) + 1, int(y1 * sc) + 1)
        crop = full.crop(rect)
        if others and bare is not None:
            near = [c for c in others if c["x0"] < x1 and c["x1"] > x0 and c["top"] < y1 and c["bottom"] > y0]
            if near:
                mask = Image.new("L", crop.size, 0)
                d = ImageDraw.Draw(mask)
                to_px = lambda c: (c["x0"] * sc - rect[0], c["top"] * sc - rect[1], c["x1"] * sc - rect[0], c["bottom"] * sc - rect[1])
                for c in near:
                    d.rectangle(to_px(c), fill=255)
                for c in b["chars"]:
                    d.rectangle(to_px(c), fill=0)
                crop = Image.composite(bare.crop(rect), crop, mask)
            crop = ink_only(crop)
        out.append(dict(box=(x0, y0, x1, y1), img=crop, size=b["size"], chars=b["chars"], inline="padx" in b,
                        key=(round(x0, 1), round(y0, 1), crop.tobytes())))
    return out


def place_math(slide, P, animate, sources=None):
    """数式の絵を置く (段階ごとに同じ絵なら 1 枚、違えば出す・消す)。sources (塊 → TeX の式) があれば IguanaTeX の印を付ける"""
    n = 0
    for key, (s0, end) in spans([{m["key"] for m in p["math"]} for p in P]).items():
        m = next(m for m in P[s0]["math"] if m["key"] == key)
        x0, y0, x1, y1 = m["box"]
        pic = add_picture(slide, m["img"], x0, y0, x1 - x0, y1 - y0)
        if m.get("tex"):
            iguanatex(slide, pic, m["tex"], m["size"])
        elif MATHOCR is not None:                                      # 元の TeX が分からない: あとで数式 OCR で読む
            f = os.path.join(MATHOCR_DIR, "m%d.png" % len(MATHOCR))
            m["img"].save(f)
            MATHOCR.append(dict(id="m%d" % len(MATHOCR), png=f, slide=slide, pic=pic, size=m["size"], inline=m.get("inline", False)))
        animate(pic, None, s0, end)
        n += 1
    return n


def fill_around(img, rect):
    """四角を、そのすぐ外の画素でいちばん多い色で塗る (背景の絵から印を消す)"""
    from PIL import ImageDraw
    x0, y0, x1, y1 = rect
    W, H = img.size
    ring = [img.getpixel((x, y)) for x in range(max(0, x0 - 2), min(W, x1 + 3))
            for y in (max(0, y0 - 2), min(H - 1, y1 + 2))]
    ring += [img.getpixel((x, y)) for y in range(max(0, y0), min(H, y1 + 1)) for x in (max(0, x0 - 2), min(W - 1, x1 + 2))]
    ImageDraw.Draw(img).rectangle(rect, fill=collections.Counter(ring).most_common(1)[0][0])


MATH_ENVS = "equation|align|gather|multline|eqnarray|displaymath|flalign|alignat"
INNER_ENVS = "bmatrix|pmatrix|vmatrix|Vmatrix|Bmatrix|matrix|smallmatrix|cases|array|aligned|gathered|split"
GREEK = {"alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "varepsilon": "ε", "zeta": "ζ", "eta": "η",
         "theta": "θ", "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ",
         "sigma": "σ", "tau": "τ", "phi": "φ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω", "Gamma": "Γ", "Delta": "Δ",
         "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω"}


def math_segments(text):
    """tex の文の数式の範囲 [(始め, 終わり, 種類)]。注釈 (%) は飛ばす。種類: "env" (equation など)・"display" (\\[ \\]・$$)・
    "inline" ($ $・\\( \\))・"inner" (bmatrix などだけ。外の $ が別のファイルのとき)"""
    out, i, n = [], 0, len(text)
    while i < n:
        ch = text[i]
        if ch == "\\" and i + 1 < n:
            m = re.match(r"\\begin\{(" + MATH_ENVS + "|" + INNER_ENVS + r")(\*?)\}", text[i:])
            if m:
                e = text.find("\\end{%s%s}" % (m.group(1), m.group(2)), i)
                if e > 0:
                    e += len("\\end{%s%s}" % (m.group(1), m.group(2)))
                    out.append((i, e, "inner" if re.fullmatch(INNER_ENVS, m.group(1)) else "env")); i = e; continue
            if text[i + 1] in "[(":
                e = text.find("\\" + ("]" if text[i + 1] == "[" else ")"), i + 2)
                if e > 0:
                    out.append((i, e + 2, "display" if text[i + 1] == "[" else "inline")); i = e + 2; continue
            i += 2; continue
        if ch == "%":
            e = text.find("\n", i); i = n if e < 0 else e; continue
        if ch == "$":
            dd = text.startswith("$$", i)
            e = text.find("$$" if dd else "$", i + (2 if dd else 1))
            while e > 0 and text[e - 1] == "\\":
                e = text.find("$", e + 1)
            if e > 0:
                e += 2 if dd else 1
                out.append((i, e, "display" if dd else "inline")); i = e; continue
        i += 1
    return out


_ENSURE = {}


def ensure_macros(folder):
    """tex のフォルダの .sty の、定義に \\ensuremath を含む命令 → 引数の数 (\\elcq{1}{V} のように $ の外で数式を組む命令。0.15.2)"""
    import glob, os
    if not folder:
        return {}
    if folder not in _ENSURE:
        out = {}
        for f in glob.glob(os.path.join(folder, "*.sty")):
            try:
                t = open(f, encoding="utf-8", errors="replace").read()
            except OSError:
                continue
            for m in re.finditer(r"\\(?:newcommand|renewcommand|providecommand)\*?\s*\{?\\([A-Za-z]+)\}?(?:\[(\d)\])?\{(.*)", t):
                if "\\ensuremath" in m.group(3):
                    out[m.group(1)] = int(m.group(2) or 0)
        _ENSURE[folder] = out
    return _ENSURE[folder]


def macro_segments(text, macros, segs):
    """$ の外の、数式を組む命令 (ensure_macros) とその引数 ({…} を数だけ) の範囲 [(始め, 終わり, "inline")]。$ の中のものは除く"""
    out = []
    if not macros:
        return out
    for m in re.finditer(r"\\(%s)(?![A-Za-z])" % "|".join(map(re.escape, macros)), text):
        a = m.start()
        if any(s0 <= a < s1 for s0, s1, _ in segs) or text.rfind("%", text.rfind("\n", 0, a) + 1, a) >= 0:
            continue
        e = m.end()
        for _ in range(macros[m.group(1)]):
            while e < len(text) and text[e] in " \t":
                e += 1
            if e >= len(text) or text[e] != "{":
                break
            d = 0
            for q in range(e, len(text)):
                d += {"{": 1, "}": -1}.get(text[q], 0) if text[q - 1] != "\\" else 0
                if d == 0:
                    e = q + 1
                    break
        out.append((a, e, "inline"))
    return out


def norm_math(t, tex=False):
    """字の比べ方をそろえる: tex なら命令 (\\frac・\\mathrm など) を除き、ギリシャ文字は字に。NFKC (𝑎 → a) で英数字・かな・漢字だけ"""
    import unicodedata
    if tex:
        t = re.sub(r"(?<!\\)%.*", "", t)
        t = re.sub(r"\\(begin|end)\{[^{}]*\}", " ", t)                # 環境の名前 (bmatrix など) は字に数えない
        t = re.sub(r"\\([A-Za-z]+)", lambda m: GREEK.get(m.group(1), " "), t)
    else:
        t = re.sub(r"\(cid:\d+\)", " ", t)                             # 字の名前の無い字体の字 (CMEX の括弧など)
    t = unicodedata.normalize("NFKC", t)
    return collections.Counter(ch for ch in t if ch.isalnum())


def tex_source(spec, k, m):
    """数式の絵の元の TeX。分からなければ ""。SyncTeX で record の PDF の位置 → tex のファイルと行を聞き、その行を含むフレーム
    (beamer はフレームを引数として読むので、SyncTeX の行はフレームの終わりのあたりになる) の中の数式のうち、字がいちばん合うもの
    (続く 4 つまでの数式を、間の文ごと 1 つにしてもよい)。外の $ が別のファイルのとき (\\input した行列など) は \\[ \\] で包む"""
    import subprocess, os
    rec = spec.get("record", "")
    if not spec.get("synctex") or not os.path.isfile(rec):
        return ""
    hits = collections.Counter()
    for c in m["chars"][:: max(1, len(m["chars"]) // 4)]:
        x, y = (c["x0"] + c["x1"]) / 2, (c["top"] + c["bottom"]) / 2
        try:
            out = subprocess.run(["synctex", "edit", "-o", "%d:%.1f:%.1f:%s" % (k, x, y, rec)],
                                 capture_output=True, text=True, timeout=20).stdout
        except Exception:
            return ""
        f = re.search(r"^Input:(.+)$", out, re.M); ln = re.search(r"^Line:(\d+)$", out, re.M)
        if f and ln and int(ln.group(1)) > 0:
            hits[(f.group(1).strip(), int(ln.group(1)))] += 1
    if not hits:
        return ""
    want = norm_math("".join(c["text"] for c in m["chars"]))
    nw = sum(want.values())
    best, score = "", 0.0
    for path, line in {(f, l) for (f, l) in hits}:                    # SyncTeX が返したファイルごと (\input した行列のファイルなど)
        if not os.path.isabs(path):
            path = os.path.join(spec.get("texdir", ""), path)
        try:
            text = open(os.path.normpath(path), encoding="utf-8", errors="replace").read()
        except OSError:
            continue
        pos = sum(len(x) + 1 for x in text.split("\n")[:line - 1])
        lo, hi = 0, len(text)                                          # その行を含むフレーム (無ければファイル全体)
        for fm in re.finditer(r"\\begin\{frame\}.*?\\end\{frame\}", text, re.S):
            if fm.start() <= pos <= fm.end():
                lo, hi = fm.start(), fm.end(); break
        frame = expand_files(text[lo:hi], spec.get("texdir", ""))     # \input・ファイルを読む自分の命令は、中身に置き換える
        text = text[:lo] + frame + text[hi:]
        hi = lo + len(frame)
        segs = math_segments(text[lo:hi])
        segs = sorted(segs + macro_segments(text[lo:hi], ensure_macros(spec.get("texdir", "")), segs))
        for i, (a0, _, kind) in enumerate(segs):
            for j in range(i, min(i + 4, len(segs))):
                if j > i and (kind in ("env", "display") or segs[j][2] in ("env", "display")
                              or re.search(r"\n\s*\n|\\item|\\\\", text[lo + segs[j - 1][1]:lo + segs[j][0]])):
                    break
                src = text[lo + a0:lo + segs[j][1]]
                got = norm_math(src, tex=True)
                common = sum((want & got).values())
                prec, cov = common / max(1, sum(got.values())), common / max(1, nw)
                # 式の字がほとんど絵の中にあり (絵に無い式を足さない)、絵の字の多くが式にある
                if prec >= 0.8 and cov >= 0.6 and 2 * prec * cov / (prec + cov) > score:
                    best = ("\\[" + src + "\\]") if kind == "inner" and j == i else src
                    score = 2 * prec * cov / (prec + cov)
    if not best:
        return ""
    pre = igx_preamble(best, spec.get("texdir", ""), unicode_math=any("Math" in c["fontname"] and not MATH_CM.search(c["fontname"])
                                                                       for c in m["chars"]))
    return "" if pre is None else pre + best


MATH_CM = re.compile(r"CMMI|CMSY|CMEX|CMBSY")
_FILES = {}


def expand_files(text, folder):
    """\\命令{名前} の名前が tex のフォルダの下の .tex なら、その中身 (注釈を除く) に置き換える (\\input・\\viesnippet など)"""
    import os
    if not folder:
        return text
    if folder not in _FILES:
        idx = {}
        for d, _, fs in os.walk(folder):
            if len(idx) > 5000:
                break
            for f in fs:
                if f.endswith(".tex"):
                    idx.setdefault(f[:-4], os.path.join(d, f)); idx.setdefault(os.path.relpath(os.path.join(d, f), folder)[:-4].replace("\\", "/"), os.path.join(d, f))
        _FILES[folder] = idx
    idx = _FILES[folder]

    def sub(mm):
        f = idx.get(mm.group(2).strip().removesuffix(".tex"))
        if not f or mm.group(1) in ("label", "ref", "eqref", "cite", "includegraphics", "begin", "end"):
            return mm.group(0)
        try:
            t = open(f, encoding="utf-8", errors="replace").read()
        except OSError:
            return mm.group(0)
        return re.sub(r"(?<!\\)%.*", "", t).strip()
    return re.sub(r"\\([A-Za-z]+)\{([^{}\\]+)\}", sub, text)
_LOCAL = {}


def local_macros(folder):
    """tex のフォルダの .sty が定義する命令 → (.sty のパス (拡張子なし), beamer なしで読めるか)"""
    import glob, os
    if folder in _LOCAL:
        return _LOCAL[folder]
    out = {}
    for f in sorted(glob.glob(os.path.join(folder, "*.sty"))):
        try:
            t = open(f, encoding="utf-8", errors="replace").read()
        except OSError:
            continue
        t = re.sub(r"(?<!\\)%.*", "", t)                               # 注釈の「beamer」は数えない
        ok = not re.search(r"\\(setbeamer|usebeamer|defbeamer|addtobeamer|usetheme|usecolortheme|useinnertheme|useoutertheme"
                           r"|usefonttheme|insert[a-z]*frame|frametitle|pause\b|only<|beamer@)|\{beamer", t)
        for name in re.findall(r"\\(?:newcommand|renewcommand|providecommand|DeclareMathOperator|NewDocumentCommand|"
                               r"DeclareDocumentCommand|def)\*?\s*\{?\\([A-Za-z@]+)", t):
            if name not in out or (ok and not out[name][1]):
                out[name] = (os.path.splitext(f)[0].replace("\\", "/"), ok)
    _LOCAL[folder] = out
    return out


def igx_preamble(tex, folder, unicode_math=False):
    """IguanaTeX の前置き (\\documentclass から \\begin{document} まで)。式が使う自分の命令を定義した .sty (tex のフォルダ) を
    絶対パスで読む。beamer に頼る .sty にしか無い命令を使う式は None (IguanaTeX で組み直せない)"""
    defs = local_macros(folder) if folder else {}
    pk = []
    for name in sorted(set(re.findall(r"\\([A-Za-z]+)", tex))):
        if name in defs:
            path, ok = defs[name]
            if not ok and name in STD_MACROS:                          # LaTeX・amsmath にある命令を見た目のために定義し直したもの
                continue                                               # (利用者の sty の \text など)。標準のもので組める
            if not ok:
                return None
            if path not in pk:
                pk.append(path)
    pre = "\\documentclass{article}\r\n\\usepackage{amsmath}\r\n"
    if re.search(r"[^\x00-\x7f]", tex):
        pre += "\\usepackage{luatexja}\r\n"
    if unicode_math:
        pre += "\\usepackage{unicode-math}\r\n"
    pre += "".join("\\usepackage{%s}\r\n" % x for x in pk)
    return pre + "\\pagestyle{empty}\r\n\\begin{document}\r\n\r\n"


IGX_POST = "\r\n\r\n\\end{document}"
# LaTeX・amsmath にもともとある命令 (beamer に頼る .sty が定義し直していても、IguanaTeX では標準のもので組める。0.15.2)
STD_MACROS = {"text", "textrm", "textbf", "textit", "mathrm", "mathbf", "mathit", "mathsf", "mathtt", "mathcal", "operatorname",
              "frac", "tfrac", "dfrac", "sqrt", "quad", "qquad", "left", "right", "overline", "underline", "hat", "bar", "vec",
              "dot", "ddot", "tilde", "cdot", "times", "ldots", "cdots", "boldsymbol"}


def math_ocr(spec):
    """集めた数式の絵 (MATHOCR) を pix2tex でまとめて読み、IguanaTeX の印を付ける → 印を付けた数。
    式の前に「pix2tex で読んだ式」の注釈 (読み違いがあるので IguanaTeX で確かめて直す)"""
    import subprocess
    if not MATHOCR:
        return 0
    mo = spec["mathocr"]
    lst = os.path.join(MATHOCR_DIR, "list.json"); res = os.path.join(MATHOCR_DIR, "out.json")
    json.dump([dict(id=m["id"], png=m["png"]) for m in MATHOCR], open(lst, "w", encoding="utf-8"))
    r = subprocess.run([mo["python"], "-I", mo["script"], lst, res], capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0 or not os.path.isfile(res):
        return 0
    got = json.load(open(res, encoding="utf-8"))
    n = 0
    for m in MATHOCR:
        tex = got.get(m["id"], "").strip()
        if not tex:
            continue
        body = ("$%s$" if m["inline"] else "\\[%s\\]") % tex
        pre = igx_preamble(body, "")
        if pre is None:
            continue
        iguanatex(m["slide"], m["pic"], pre + "% pix2tex で読んだ式 (読み違いがあれば直してください)\r\n" + body, m["size"])
        n += 1
    return n


def iguanatex(slide, pic, tex, size):
    """絵に IguanaTeX (PowerPoint のアドイン) の印を付ける: 形のタグ LATEXADDIN = 組版する TeX の全文。
    IguanaTeX でこの絵を選んで［Edit LaTeX display］すると式を直して組み直せる。組版は LuaLaTeX (LATEXENGINEID = 3)。
    tex は前置き (igx_preamble) + 式。式の始まりは \\begin{document} の後"""
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI
    from xml.sax.saxutils import quoteattr
    tags = [("LATEXADDIN", tex + IGX_POST), ("IGUANATEXSIZE", "%d" % round(size)),
            ("IGUANATEXCURSOR", "%d" % len(tex)), ("TRANSPARENCY", "True"), ("LATEXENGINEID", "3")]
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<p:tagLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">%s</p:tagLst>'
           % "".join('<p:tag name="%s" val=%s/>' % (n, quoteattr(v, {"\r": "&#13;", "\n": "&#10;"})) for n, v in tags))
    pkg = slide.part.package
    used = {str(pt.partname) for pt in pkg.iter_parts()}
    i = 1
    while "/ppt/tags/tag%d.xml" % i in used:
        i += 1
    part = Part(PackURI("/ppt/tags/tag%d.xml" % i), "application/vnd.openxmlformats-officedocument.presentationml.tags+xml",
                pkg, xml.encode("utf-8"))
    rid = slide.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags")
    nvPr = pic._element.find(qn("p:nvPicPr")).find(qn("p:nvPr"))
    cd = etree.SubElement(nvPr, qn("p:custDataLst"))
    etree.SubElement(cd, qn("p:tags")).set(qn("r:id"), rid)


def visible_chars(chars, bg, full, sc):
    """文字を抜いた絵 (bg) と元の絵 (full) で違いのある字だけ (見えている字)。
    beamer の \\pause・\\uncover の隠れた字は、描かない範囲に切り抜かれていて PDF の文字としては残る。
    図 (フォーム) の中の字は文字を抜いても絵に残るので、ここで除かれ、絵のまま"""
    from PIL import ImageChops
    diff = ImageChops.difference(bg, full).convert("L")
    out = []
    for c in chars:
        if not c["text"].strip():
            continue
        box = (int(c["x0"] * sc), int(c["top"] * sc), int(c["x1"] * sc) + 1, int(c["bottom"] * sc) + 1)
        if box[2] > box[0] and box[3] > box[1] and diff.crop(box).getextrema()[1] > 16:
            out.append(c)
    return out


def mark_lines(L):
    """行の見分けの元 (位置と、字・色) を行に書いておく (項目の印を除く前に)"""
    for ln in L:
        ln["key"] = (ln["base"], ln["x0"], tuple((st[4], s) for st, s in ln["runs"]))


def assign_sigs(P):
    """段階のページどうしで同じ行に同じ番号 (sig) を付け、ページごとの番号の集まり (sigs) を作る。
    同じ行 = 字と色が同じで、位置の違いが 2 bp 以内 (透明に隠す設定 (transparent) の薄い字は別の行)"""
    seen = collections.defaultdict(list)                               # 字・色 → [(基準線, 左, 番号)]
    n = 0
    for p in P:
        used = set()
        for ln in p["L"]:
            base, x0, text = ln["key"]
            g = next((g for b, x, g in seen[text] if abs(b - base) < 2 and abs(x - x0) < 2 and g not in used), None)
            if g is None:
                g = n; n += 1
                seen[text].append((base, x0, g))
            ln["sig"] = g; used.add(g)
        p["sigs"] = used


def ocr_chars(entry, H):
    """OCR で読んだ語 (rcs.ocrPages) → pdfplumber の字と同じ形 (1 語を 1 つの字として。字体は分からないので既定の字体)"""
    cs = entry.get("chars") or []
    if isinstance(cs, dict):                                           # 1 語だけのとき (MATLAB の jsonencode)
        cs = [cs]
    out = []
    for c in cs:
        out.append(dict(text=str(c["text"]), x0=c["x0"], x1=c["x1"], top=c["top"], bottom=c["bottom"], size=c["size"],
                        fontname="OCR", non_stroking_color=[v / 255 for v in c["rgb"]],
                        matrix=[1, 0, 0, 1, c["x0"], H - c["base"]]))
    return out


def ocr_bg(entry, size):
    """OCR で読んだ字を消した背景の絵 (大きさをそろえる)"""
    from PIL import Image
    return Image.open(entry["bg"]).convert("RGB").resize(size)


def pdf_slide(prs, plumb, doc, orig, grp, dpi, W, H, figdpi=300, ocr=None):
    """PDF の 1 組のページ (段階が 1 つならふつうの 1 枚) → スライド 1 枚。
    背景 = 最初の段階の絵、段階ごとに変わった所の絵を重ねてクリックで出す。文字は place_text (tex と同じ)。
    OCR で読んだページ (ocr["p<ページ>"]) は、その字と字を消した背景を使う (数式は見分けない)"""
    sc = dpi / 72
    ocr = ocr or {}
    P = []
    for k in grp:
        bg = render(doc, k - 1, dpi).convert("RGB")
        if "p%d" % k in ocr:
            bg = ocr_bg(ocr["p%d" % k], bg.size)
            blocks, chars = [], assign_regions(with_base(ocr_chars(ocr["p%d" % k], H), H), k)
        else:
            full = render(orig, k - 1, dpi).convert("RGB")
            chars = visible_chars(plumb.pages[k - 1].chars, bg, full, sc)
            blocks, chars = split_math(assign_regions(with_base(chars, H), k))   # 縦に組んだ数式は絵に
            chars = keep_cid(map_cid(chars), bg, full, sc)               # \ding の丸数字は字に、名前の分からない字は絵のまま
        math = math_pictures(blocks, render(orig, k - 1, figdpi).convert("RGB"), figdpi / 72) if blocks else []
        L = lines_of(chars)
        mark_lines(L)
        # 項目の印は段階のページごとに探して、そのページの絵から消す (\only で上下にずれる段階もある)。
        # ページの画像 (図・写真。印より大きいもの) の中の塊は印にしない
        imgs = [(im["x0"], im["top"], im["x1"], im["bottom"]) for im in plumb.pages[k - 1].images
                if im["x1"] - im["x0"] > 30 and im["bottom"] - im["top"] > 30]
        found = pdf_items(L, bg, sc, k=k, avoid=imgs)
        P.append(dict(k=k, bg=bg, L=L, found=found, math=math,
                      find_item=lambda ln, f=found: f.get(id(ln)), breaks=(), titlepage=False))
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(png(P[0]["bg"]), 0, 0, prs.slide_width, prs.slide_height)
    anim, animate = stepper()
    for s in range(1, len(P)):
        for box in changed_boxes(P[s - 1]["bg"], P[s]["bg"]):
            x0, y0, x1, y1 = box
            animate(add_picture(slide, P[s]["bg"].crop(box), x0 / sc, y0 / sc, (x1 - x0) / sc, (y1 - y0) / sc), None, s, None)
    nmath = place_math(slide, P, animate)
    boxes = place_text(slide, P, W, H, anim, animate)
    if anim:
        add_timing(slide, anim)
    if FIT is not None:
        full = render(orig, grp[-1] - 1, FIT_DPI).convert("RGB")
        bare = ocr_bg(ocr["p%d" % grp[-1]], full.size) if "p%d" % grp[-1] in ocr else render(doc, grp[-1] - 1, FIT_DPI).convert("RGB")
        fit_record(len(prs.slides) - 1, [(b["shape"], b["paras"]) for b in boxes if b.get("final")], full, bare)
    return dict(page=grp[0], pages=grp, texts=len(boxes), figures=0, title=False, items=len(P[-1]["found"]), steps=len(P),
                math=nmath, ocr=sum(1 for k in grp if "p%d" % k in ocr))


def changed_boxes(a, b, pad=2):
    """2 枚の絵で違う所の四角 (画素)。上下に離れた所は別の四角にする"""
    from PIL import Image, ImageChops
    d = ImageChops.difference(a, b).convert("L").point(lambda v: 255 if v > 24 else 0)
    if d.getbbox() is None:
        return []
    W, H = d.size
    rows = d.resize((1, H), Image.BOX).load()
    bands, y = [], 0
    while y < H:
        if rows[0, y] == 0:
            y += 1; continue
        y0 = y
        while y < H and (rows[0, y] > 0 or any(rows[0, t] > 0 for t in range(y + 1, min(H, y + 6)))):
            y += 1
        bands.append((y0, y))
    out = []
    for y0, y1 in bands:
        bb = d.crop((0, y0, W, y1)).getbbox()
        if bb:
            out.append((max(0, bb[0] - pad), max(0, y0 - pad), min(W, bb[2] + pad), min(H, y1 + pad)))
    return out


def add_timing(slide, anim):
    """段階ごとのアニメーション (PowerPoint の p:timing)。anim は stepper の形。
    段階 0 はスライドを出したとき (前の効果の後 = クリックなし)、1 からはクリックごと。
    表示・非表示 = 「表示」(presetID 1、style.visibility)、透明 = 強調の「透明」(presetID 9、style.opacity)、
    軌跡 = 「ユーザー設定の軌跡」(animMotion、形の元の位置からの比)。段落だけは p:txEl/p:pRg"""
    P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
    ids = iter(range(3, 100000))                                       # 1・2 は根と主な流れ
    grp = collections.defaultdict(int)                                 # 形 → 効果の数 (grpId)
    bld = []
    body = ""
    for s in sorted(anim):
        if not anim[s]:
            continue
        outer, inner = next(ids), next(ids)
        effects = []
        for n, (shape, para, kind, val) in enumerate(anim[s]):
            sid = shape.shape_id
            g = grp[sid]; grp[sid] += 1
            if para is not None:
                bld.append('<p:bldP spid="%d" grpId="%d" build="p"/>' % (sid, g))
                tgt = '<p:spTgt spid="%d"><p:txEl><p:pRg st="%d" end="%d"/></p:txEl></p:spTgt>' % (sid, para, para)
            else:
                tgt = '<p:spTgt spid="%d"/>' % sid
                if shape.has_text_frame:                               # 文字の箱を形ごと (軌跡など)。無いと段落ごとの箱で効かなかった
                    bld.append('<p:bldP spid="%d" grpId="%d" animBg="1"/>' % (sid, g))
            node =("afterEffect" if s == 0 else "clickEffect") if n == 0 else "withEffect"
            eid, bid = next(ids), next(ids)
            if kind in ("in", "out"):
                head = 'presetID="1" presetClass="%s" presetSubtype="0"' % ("entr" if kind == "in" else "exit")
                beh = ('<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                       '<p:tgtEl>%s</p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                       '<p:to><p:strVal val="%s"/></p:to></p:set>') % (bid, tgt, "visible" if kind == "in" else "hidden")
            elif kind == "fade":
                head = 'presetID="9" presetClass="emph" presetSubtype="0"'
                beh = ('<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                       '<p:tgtEl>%s</p:tgtEl><p:attrNameLst><p:attrName>style.opacity</p:attrName></p:attrNameLst></p:cBhvr>'
                       '<p:to><p:strVal val="%.3f"/></p:to></p:set>') % (bid, tgt, val)
            else:                                                      # move
                (x0, y0), (x1, y1) = val
                head = 'presetID="0" presetClass="path" presetSubtype="0"'
                beh = ('<p:animMotion origin="layout" path="M %.5f %.5f L %.5f %.5f E" pathEditMode="relative" ptsTypes="AA">'
                       '<p:cBhvr><p:cTn id="%d" dur="1" fill="hold"/><p:tgtEl>%s</p:tgtEl>'
                       '<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>'
                       '<p:rCtr x="0" y="0"/></p:animMotion>') % (x0, y0, x1, y1, bid, tgt)
            effects.append('<p:par><p:cTn id="%d" %s fill="hold" grpId="%d" nodeType="%s">'
                           '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>%s</p:childTnLst></p:cTn></p:par>'
                           % (eid, head, g, node, beh))
        start = '<p:cond delay="indefinite"/>' + ('<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' if s == 0 else "")
        body += ('<p:par><p:cTn id="%d" fill="hold"><p:stCondLst>%s</p:stCondLst><p:childTnLst>'
                 '<p:par><p:cTn id="%d" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>%s'
                 '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>') % (outer, start, inner, "".join(effects))
    xml = ('<p:timing xmlns:p="%s"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
           '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>%s</p:childTnLst></p:cTn>'
           '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
           '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
           '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>%s</p:timing>') % (
        P_NS, body, "<p:bldLst>%s</p:bldLst>" % "".join(bld) if bld else "")
    el = etree.fromstring(xml)
    sld = slide._element
    after = sld.find(qn("p:clrMapOvr"))
    (after if after is not None else sld.find(qn("p:cSld"))).addnext(el)


BULLET_CHARS = set("•●○◦▪■□▫▸▹▶►‣∙⁃・-–—*✓✔➢➤")


def pdf_items(L, bg, sc, kinds=("text", "num", "ball", "shape"), erased=None, k=None, avoid=()):
    """PDF だけのとき、行の頭の項目の印を見つけて {id(行): 項目} を返す (PowerPoint の箇条書きにするため)。
      文字の印 (• ▶ - など、後ろが空いている) と番号 (1. (1) 1) ) は行から除く。
      図形の印 (beamer の玉など。文字を消した背景の絵の、行の左の小さな塊) と、玉の中の番号 (白い数字) は、背景から塗りつぶして消す。
    深さは、ページの中の印の x の順 (近いものは同じ)。印の色はその字・塊の色。
    kinds で探す印を選ぶ (TeX のときは目次の番号だけ)。erased (並び) を渡すと、消した所の四角 (画素) を足す。
    図形の印は、ページの画像 (avoid = [(左, 上, 右, 下)] bp) の中のもの (横の図の「B」の字など) と、行と違う枠 (ページ k の
    regions) のものは採らない"""
    found = {}
    for ln in L:
        cs, size = ln["chars"], ln["size"]

        def accept(x0, y0, x1, y1, ln=ln):
            if any(x0 < a[2] and a[0] < x1 and y0 < a[3] and a[1] < y1 for a in avoid):
                return False
            return k is None or region_at(k, (x0 + x1) / 2, (y0 + y1) / 2) == ln.get("reg", -1)
        c0 = cs[0]
        # 1) 文字の印
        if "text" in kinds and len(cs) > 1 and c0["text"] in BULLET_CHARS and cs[1]["x0"] - c0["x1"] > 0.12 * size:
            found[id(ln)] = dict(kind="I", x=c0["x0"], rgb=rgb_of(c0.get("non_stroking_color")))
            drop_lead(ln, 1)
            continue
        # 2) 番号 (1. / (1) / 1) / 玉の中の 1): 先頭の字のまとまりの後ろが空いている
        n = 1
        while n < len(cs) and cs[n]["x0"] - cs[n - 1]["x1"] <= 0.12 * size:
            n += 1
        lead = "".join(c["text"] for c in cs[:n])
        if "num" in kinds and n < len(cs) and re.fullmatch(r"\(?\d{1,2}[.)]", lead):
            found[id(ln)] = dict(kind="N", x=cs[0]["x0"], rgb=rgb_of(cs[0].get("non_stroking_color")), label=lead)
            drop_lead(ln, n)
            continue
        if "ball" in kinds and n < len(cs) and re.fullmatch(r"\d{1,2}", lead) and cs[n]["x0"] - cs[n - 1]["x1"] > 0.3 * size:
            # 玉は数字より大きい (目次の玉は字の 1.4 倍ほど)。数字のまわりを広めに見る
            cx = (cs[0]["x0"] + cs[n - 1]["x1"]) / 2
            blob = find_blob(bg, sc, cx - 1.0 * size, min(cx + 1.0 * size, cs[n]["x0"] - 0.1 * size),
                             ln["base"] - 1.3 * size, ln["base"] + 0.6 * size, size, inside=True, erased=erased)
            if blob is not None:                                      # 玉の中の番号 (beamer の enumerate の ball)
                found[id(ln)] = dict(kind="N", x=blob["x"], rgb=blob["rgb"], label=lead)
                drop_lead(ln, n)
                continue
        # 3) 図形の印: 行の左の小さな塊 (上下は少し広めに。大きな玉・小さな字の行でも入るように。1 字の行「…」も)
        if "shape" not in kinds or starts_label(ln):                  # 「(a) …」の行は見出しの字が印
            continue
        blob = find_blob(bg, sc, ln["x0"] - 2.2 * size, ln["x0"] - 0.1 * size, ln["base"] - 1.2 * size, ln["base"] + 0.35 * size, size,
                         erased=erased, accept=accept)
        if blob is not None:
            found[id(ln)] = dict(kind="I", x=blob["x"], rgb=blob["rgb"])
    # 深さ: 印の x の順 (3 bp 以内は同じ深さ)
    xs = []
    for it in sorted(found.values(), key=lambda it: it["x"]):
        if not xs or it["x"] - xs[-1] > 3:
            xs.append(it["x"])
    for it in found.values():
        it["tag"] = it["kind"] + str(1 + max(i for i, x in enumerate(xs) if it["x"] >= x - 3))
    return found


def find_blob(bg, sc, x0, x1, y0, y1, size, inside=False, erased=None, accept=None):
    """背景の絵の範囲 (bp) の中の、まわりと違う色の小さな塊 (項目の印) を探し、見つかれば塗りつぶして {x, rgb} を返す。
    塊は字の大きさの 0.2〜1.1 倍で、範囲の左の端に触れない (枠や帯の一部でない)。inside=True は番号の字を囲む玉"""
    from PIL import ImageDraw
    W, H = bg.size
    px0, px1 = max(0, int(x0 * sc)), min(W, int(x1 * sc))
    py0, py1 = max(0, int(y0 * sc)), min(H, int(y1 * sc))
    if px1 - px0 < 3 or py1 - py0 < 3:
        return None
    reg = bg.crop((px0, py0, px1, py1))
    w, h = reg.size
    cols = reg.getcolors(w * h)
    if not cols:
        return None
    back = max(cols)[1]                                               # いちばん多い色 = まわり
    pix = reg.load()
    allpts = [(x, y) for y in range(h) for x in range(w)
              if sum(abs(a - b) for a, b in zip(pix[x, y], back)) > 90]
    if not allpts:
        return None
    # つながった塊に分け (行の頭のキーの枠の線・上下の行の印などと分ける)、行の高さに近く右 (文字に近い方) のものから見る
    rest, comps = set(allpts), []
    while rest:
        seed = rest.pop(); comp, stack = [seed], [seed]
        while stack:
            x, y = stack.pop()
            for dx in (-1, 0, 1):
                for dy in (-1, 0, 1):
                    q = (x + dx, y + dy)
                    if q in rest:
                        rest.discard(q); comp.append(q); stack.append(q)
        comps.append(comp)
    cy = (y0 + y1) / 2 * sc - py0                                     # 行の真ん中 (範囲の中の画素)
    def order(comp):
        ys = [p[1] for p in comp]; xs = [p[0] for p in comp]
        return (abs((min(ys) + max(ys)) / 2 - cy), -max(xs))
    hit = None
    for pts in sorted(comps, key=order):
        bx0 = min(p[0] for p in pts); bx1 = max(p[0] for p in pts)
        by0 = min(p[1] for p in pts); by1 = max(p[1] for p in pts)
        bw, bh = (bx1 - bx0 + 1) / sc, (by1 - by0 + 1) / sc
        big = 1.7 if inside else 1.3                                  # 目次の番号の玉・大きな印も入るように
        if not (0.15 * size <= bw <= big * size and 0.15 * size <= bh <= big * size and 0.5 <= bw / bh <= 2.0):
            continue
        if not inside and (by0 == 0 or by1 == h - 1):                 # 上下の端に触れる = 範囲より大きいもの (枠・帯・図)
            continue
        if len(pts) < 0.3 * (bx1 - bx0 + 1) * (by1 - by0 + 1):        # 中の詰まった塊 (線や文字のかけらは除く)
            continue
        if not inside and bx0 == 0:                                   # 範囲の左に続くもの (枠・帯・図) は印ではない
            continue
        if abs((by0 + by1) / 2 - cy) > 0.45 * size * sc:              # 行の高さに無い塊 (上下の行の印) は使わない
            continue
        if accept is not None and not accept((px0 + bx0) / sc, (py0 + by0) / sc, (px0 + bx1 + 1) / sc, (py0 + by1 + 1) / sc):
            continue                                                  # 画像の中・別の枠の塊
        hit = (pts, bx0, bx1, by0, by1); break
    if hit is None:
        return None
    pts, bx0, bx1, by0, by1 = hit
    rgb = tuple(sorted(pix[p][k] for p in pts)[len(pts) // 2] for k in range(3))
    rect = (px0 + bx0 - 2, py0 + by0 - 2, px0 + bx1 + 2, py0 + by1 + 2)
    ImageDraw.Draw(bg).rectangle(rect, fill=back)
    if erased is not None:
        erased.append(rect)
    return dict(x=(px0 + bx0) / sc, rgb=rgb)


def strip_text(src):
    """PDF のページの内容から文字を描く命令 (Tj・TJ・'・") だけを抜いた写し (bytes)。
    BT…ET の中の色や状態の命令は残す (後の図形の色が変わらないように)。フォームの中の文字は残る"""
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import ContentStream, NameObject
    r = PdfReader(src); w = PdfWriter()
    for p in r.pages:
        c = p.get_contents()
        if c is not None:
            cs = ContentStream(c, r)
            cs.operations = [(a, op) for a, op in cs.operations if op not in (b"Tj", b"TJ", b"'", b'"')]
            p[NameObject("/Contents")] = w._add_object(cs)
        w.add_page(p)
    buf = io.BytesIO(); w.write(buf)
    return buf.getvalue()


def set_notes(slide, spec, k):
    """ノート (k はページの番号か、1 枚にまとめたページの番号の並び。並びのときは各ページのノートを改行でつなぐ)"""
    ks = k if isinstance(k, (list, tuple)) else [k]
    ns = [(spec.get("notes") or {}).get("p%d" % j, "") for j in ks]
    n = "\n".join(dict.fromkeys(x for x in ns if x))
    if n and spec.get("cleannotes"):
        n = clean_notes(n)
    if n:
        slide.notes_slide.notes_text_frame.text = n


def clean_notes(t):
    """ノートのセリフから、ポインタの印と @ の行を外して普通の文に (0.16.0):
    [*語] → 語、[*読み|スライドの語] → 読み、[*@名前]・[*x,y]・[*-] → 消す、@ で始まる行 → 消す"""
    t = "\n".join(ln for ln in t.split("\n") if not ln.lstrip().startswith("@"))
    t = re.sub(r"\[\*@[^\]]*\]", "", t)
    t = re.sub(r"\[\*-?\d*\.?\d+\s*,\s*-?\d*\.?\d+\]", "", t)
    t = re.sub(r"\[\*-\]", "", t)
    t = re.sub(r"\[\*([^\]|]*)\|[^\]]*\]", r"\1", t)
    t = re.sub(r"\[\*([^\]]*)\]", r"\1", t)
    return t.strip()


# ---------------------------------------------------------------- 照合の記録 (rcs.fitPptx が元の字の画素を測り、pptx_fit.py が直す)
def ink_mask(full, bare):
    """文字だけの画素 (元の絵と文字を抜いた絵の差)"""
    from PIL import ImageChops
    return ImageChops.difference(full, bare).convert("L").point(lambda v: 255 if v > 40 else 0)


def fit_record(si, items, full, bare, holes=()):
    """スライド si の文字の箱 (形, 段落ごとの行の並び) に名前を付け、FIT に足す: 行ごとの字の箱 (bp) と、
    元の字の画素の絵 (fit-mask-<スライド>.png。FIT_DPI)。字の画素の範囲は MATLAB (rcs.fitPptx) が測る。
    holes (数式の絵にした字の箱、bp) の画素は絵から除く (0.15.2。文の中の数式のすぐ前後の短い箱「）：」の範囲に後ろの数式の
    字が入り、元の行が長く測られて、字の間隔を詰めるはずが広げていた)"""
    from PIL import ImageDraw
    f = os.path.join(FIT_DIR, "fit-mask-%d.png" % si)
    mask = ink_mask(full, bare)
    s = FIT_DPI / 72
    for x0, y0, x1, y1 in holes:
        ImageDraw.Draw(mask).rectangle((x0 * s, y0 * s, x1 * s, y1 * s), fill=0)
    mask.save(f)
    for shape, paras in items:
        name = "rcs-fit-%d" % len(FIT)
        shape.name = name
        lines = []
        for j, ls in enumerate(paras):
            for ln in ls:
                cs = [c for c in ln["chars"] if c["text"].strip()]
                if not cs:
                    continue
                text = "".join(s for _, s in ln["runs"])
                lines.append(dict(box=[min(c["x0"] for c in cs), min(c["top"] for c in cs), max(c["x1"] for c in cs),
                                       max(c["bottom"] for c in cs)],
                                  para=j, n=len(text), size=ln["size"], runs=[[list(stl), s] for stl, s in ln["runs"]]))
        if lines:
            FIT.append(dict(name=name, slide=si, wrap=bool(shape.text_frame.word_wrap), mask=f, lines=lines,
                            ocr=any(c.get("fontname") == "OCR" for ls in paras for ln in ls for c in ln["chars"])))


def tick(spec, what, done, total):
    """進み具合を spec の progress のファイルに「<何> <済み> <全部>」で書き (rcs.convert が読んで帯に出す)、
    spec の cancel のファイルがあれば止める (終わりの番号 3。.pptx は書かない)"""
    p = spec.get("progress")
    if p:
        try:
            with open(p + ".tmp", "w", encoding="utf-8") as f:
                f.write("%s %d %d" % (what, done, total))
            os.replace(p + ".tmp", p)
        except OSError:
            pass                                                       # MATLAB が読んでいる間は書けないことがある (次で書く)
    c = spec.get("cancel")
    if c and os.path.exists(c):
        sys.exit(3)


def png(img):
    buf = io.BytesIO(); img.save(buf, "PNG"); buf.seek(0)
    return buf


def main():
    spec = json.load(open(sys.argv[1], encoding="utf-8"))
    first = spec["record"] if spec["mode"] == "tex" else spec["pdf"]
    with pdfplumber.open(first) as p:
        W, H = p.pages[0].width, p.pages[0].height
    prs = Presentation()
    prs.slide_width = Emu(int(W * EMU_PER_BP)); prs.slide_height = Emu(int(H * EMU_PER_BP))
    # python-pptx の既定のひな形の文書の情報 (最終更新者・コメント・2013 年の日時) を残さない
    cp = prs.core_properties
    cp.author = cp.last_modified_by = cp.comments = cp.title = ""
    cp.created = cp.modified = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None, microsecond=0)
    cp.revision = 1
    global FIT, FIT_DIR, MATHOCR, MATHOCR_DIR, REGIONS, SHAPES, TABLES
    REGIONS = spec.get("regions") or {}
    SHAPES = spec.get("shapes") or {}
    TABLES = spec.get("tables", True)
    if spec.get("fitinfo"):
        FIT, FIT_DIR = [], os.path.dirname(os.path.abspath(spec["fitinfo"]))
    if spec.get("mathocr"):
        MATHOCR, MATHOCR_DIR = [], spec["mathocr"]["work"]
        os.makedirs(MATHOCR_DIR, exist_ok=True)
    report = build_tex(spec, prs, W, H) if spec["mode"] == "tex" else build_pdf(spec, prs, W, H)
    if MATHOCR:
        tick(spec, "math", 0, len(MATHOCR))
    nocr = math_ocr(spec) if MATHOCR is not None else 0
    tick(spec, "save", 0, 1)
    prs.save(spec["out"])
    if FIT is not None:
        json.dump(FIT, open(spec["fitinfo"], "w", encoding="utf-8"), ensure_ascii=False)
    print(json.dumps(dict(pages=report, mathocr=nocr, mathpics=len(MATHOCR or [])), ensure_ascii=False))


if __name__ == "__main__":
    main()
