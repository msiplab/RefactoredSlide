# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Shogo Muramatsu
"""RefactoredSlide: 書き出した .pptx を PowerPoint で描かせ、元の PDF の字の位置と照合して文字の箱を直す (Windows の PowerPoint)

  python pptx_fit.py probe  fit.json <回>   確かめ用の .pptx を作り、<work>/round<回>/decks.json に書く
  python pptx_fit.py adjust fit.json <回>   <work>/round<回>/measure.json (MATLAB が測った行) で箱を直す
  python pptx_fit.py step   fit.json <回>   adjust <回> と probe <回 + 1> を続けて
  (rcs.fitPptx が 5 回くり返す: probe → PowerPoint で PNG に (pptx_render.ps1) → MATLAB で測る (Image Processing Toolbox) → adjust)

fit.json:
  pptx   : 直す .pptx (最後の回に上書きする)
  info   : pptx_build.py が書いた箱の並び (spec の fitinfo)。行ごとの字の箱と、元の字の画素の絵 (mask)
  stats  : MATLAB が元の字の画素から測った行ごとの範囲 {名前: [[左, 右, 上, 基準線, 字の高さ], …]} (bp)
  work   : 作業用のフォルダ (確かめ用の .pptx・PowerPoint の書き出した絵・回をまたぐ state.json)

確かめ用の .pptx (元のファイルは変えない):
  色分け … 照合する文字の箱だけを残し、黒の背景に箱ごとに別の色 (7 色) で描く (項目の印は黒 = 見えない)。
            1 枚に 7 つより多い箱があれば、別の確かめ用のファイルに分ける。字の画素の色で、どの箱の字かが分かる。
  1 行ずつ … (1 回目だけ) 元の行を 1 行ずつ、折り返さない箱に描く (PowerPoint の字体での行の長さと字の高さ)。
            2 行以上の箱は、最初の行を 2 回、行間 100% で描く (その字体の行の高さ)。
直すこと (5 回描く。毎回、最初の行の左と基準線のずれから箱の位置も):
  1 回目: OCR で読んだ箱は、字の高さの比から字の大きさ。1 行ずつ描いた行の長さと元の行の長さの比から、段落ごとの字の間隔 (spc)。
          行間を倍数 (spcPct) に (PowerPoint は固定の行間を 1 pt 刻みに丸めて描くので、元の 13.5 pt などに合わない)。
  2 回目: 折り返しの位置か行の数が元と違う箱は、2 行以上の段落の元の行の終わりに改行を入れ (行ごとの字の間隔も)、
          もう折り返さない幅に。元より多く折り返した箱は広げる。
  2〜4 回目: 行の数が同じなら、段落の中の行の間隔 (行間) と段落の前の空きを元の基準線に。
  5 回目: 確かめ。残ったずれ・行の数の違い・折り返しの位置の違いを知らせる。
同じ高さに並ぶ行 (表の列など) のある箱は、位置だけ直す。折り返さない箱で上付きの字などが別の行に見えたら、近い行に足す。
数式の絵・図・背景は動かさない (元の位置のまま)。数式は PowerPoint の数式にしない。
adjust の最後の回は、標準出力の最後の行に JSON ({"boxes", "spacing", "size", "moved", "width", "pitch", "breaks_set",
"mismatch": [スライド番号], "breaks": [スライド番号], "residual"})。
"""
import copy, importlib.util, json, os, shutil, sys
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree

_spec = importlib.util.spec_from_file_location("pptx_build", os.path.join(os.path.dirname(os.path.abspath(__file__)), "pptx_build.py"))
B = importlib.util.module_from_spec(_spec); _spec.loader.exec_module(B)

SC = B.FIT_DPI / 72                       # 画素 / bp
PT_PER_BP = 1.0                           # PowerPoint の pt は 1/72 インチ = PDF の bp
ROUNDS = 5                                # 描く回数 (1 回目: 字の間隔、2〜4 回目: 折り返し・行間、5 回目: 確かめ。毎回、位置)
PALETTE = [(255, 0, 0), (0, 255, 0), (0, 0, 255), (255, 255, 0), (0, 255, 255), (255, 0, 255), (255, 255, 255)]
BU_AFTER = ("buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont", "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst")


# ---------------------------------------------------------------- 確かめ用の .pptx
def paint(shape, rgb):
    """箱の字をすべて rgb に、項目の印を黒 (背景と同じ = 見えない。印を消すと字の位置が変わる) に"""
    hexs = "%02X%02X%02X" % rgb
    txBody = shape._element.find(qn("p:txBody"))
    for rPr in txBody.iter(qn("a:rPr"), qn("a:endParaRPr")):
        for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:pattFill", "a:blipFill", "a:grpFill"):
            for el in rPr.findall(qn(tag)):
                rPr.remove(el)
        fill = etree.Element(qn("a:solidFill")); etree.SubElement(fill, qn("a:srgbClr")).set("val", hexs)
        ln = rPr.find(qn("a:ln"))
        rPr.insert(0 if ln is None else list(rPr).index(ln) + 1, fill)
    for pPr in txBody.iter(qn("a:pPr")):
        for el in pPr.findall(qn("a:buClr")):
            pPr.remove(el)
        clr = etree.Element(qn("a:buClr")); etree.SubElement(clr, qn("a:srgbClr")).set("val", "000000")
        after = next((i for i, el in enumerate(pPr) if etree.QName(el).localname in BU_AFTER), len(pPr))
        pPr.insert(after, clr)


def blacken(slide):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(0, 0, 0)
    t = slide._element.find(qn("p:timing"))                           # 消した形を指すアニメーションは PowerPoint が嫌う
    if t is not None:
        slide._element.remove(t)


def chunks(boxes, nslides):
    """スライドごとの照合する箱を 7 つずつに分ける → [{スライド: [(名前, 色の番号)]}] (確かめ用のファイルごと)"""
    per = [[b["name"] for b in boxes if b["slide"] == s] for s in range(nslides)]
    n = max([(len(p) + len(PALETTE) - 1) // len(PALETTE) for p in per] + [1])
    return [{s: [(nm, i) for i, nm in enumerate(p[c * len(PALETTE):(c + 1) * len(PALETTE)])] for s, p in enumerate(per)}
            for c in range(n)]


def probe_decks(pptx, boxes, folder, lines_too):
    """確かめ用の .pptx を作る → [(ファイル, 色分けの表, 1 行ずつの表)]"""
    prs0 = Presentation(pptx)
    groups = chunks(boxes, len(prs0.slides))
    out = []
    for c, g in enumerate(groups):
        prs = prs0 if c == 0 else Presentation(pptx)
        for s, slide in enumerate(prs.slides):
            keep = dict(g.get(s, []))
            for shp in list(slide.shapes):
                if shp.name in keep:
                    paint(shp, PALETTE[keep[shp.name]])
                else:
                    shp._element.getparent().remove(shp._element)
            blacken(slide)
        rows = {}
        if c == 0 and lines_too:
            rows = line_slides(prs, boxes, len(prs.slides))
        f = os.path.join(folder, "probe-%d.pptx" % c)
        prs.save(f)
        out.append((f, g, rows))
    return out


def line_slides(prs, boxes, first):
    """元の行を 1 行ずつ、折り返さない箱に (左にそろえて上から)。表 {スライドの番号 (0 から): [(名前, 行の番号)]}。
    2 行以上の箱は、最初の行を 2 回、行間 100% で描く (名前, "h0") (名前, "h1") → その字体の行の高さ (倍数の行間の元)"""
    W, H = prs.slide_width / B.EMU_PER_BP, prs.slide_height / B.EMU_PER_BP
    rows, slide, y = {}, None, H
    for b in boxes:
        for i, ln in enumerate(b["lines"]):
            sz = ln["size"]
            if slide is None or y + 1.7 * sz > H - 4:
                slide = prs.slides.add_slide(prs.slide_layouts[6]); blacken(slide)
                rows[len(prs.slides) - 1] = []; y = 4
            tb = B.add_box(slide, 4, y, W - 8, 1.3 * sz, [dict(runs=ln["runs"])], wrap=False)
            paint(tb, (255, 255, 255))
            rows[len(prs.slides) - 1].append((b["name"], i))
            y += 1.7 * sz
        if len(b["lines"]) >= 2:
            ln = b["lines"][0]; sz = ln["size"]
            if y + 3.2 * sz > H - 4:
                slide = prs.slides.add_slide(prs.slide_layouts[6]); blacken(slide)
                rows[len(prs.slides) - 1] = []; y = 4
            tb = B.add_box(slide, 4, y, W - 8, 2.6 * sz, [dict(runs=ln["runs"] + [[None, "\n"]] + ln["runs"])], wrap=False)
            paint(tb, (255, 255, 255))
            rows[len(prs.slides) - 1] += [(b["name"], "h0"), (b["name"], "h1")]
            y += 3.2 * sz
    return rows


# ---------------------------------------------------------------- 直す
def median(v):
    v = sorted(v)
    return v[len(v) // 2] if v else 0.0


def shift(shape, dx, dy, home=None, sz=10.0, W=None, H=None):
    """箱を (dx, dy) bp 動かす。home (最初の位置 bp) から字の 2 倍 + 4 bp より遠くへは動かさず、スライドの外にも出さない
    (はみ出して描けなかった字を測り直すと、さらに外へ押し出した)"""
    if home is not None:
        lim = 2 * sz + 4
        x = shape.left / B.EMU_PER_BP + dx; y = shape.top / B.EMU_PER_BP + dy
        x = max(home[0] - lim, min(home[0] + lim, x)); y = max(home[1] - lim, min(home[1] + lim, y))
        if W is not None:
            x = max(0.0, min(W - 10, x)); y = max(0.0, min(H - 4, y))      # 左上はスライドの中
        dx, dy = x - shape.left / B.EMU_PER_BP, y - shape.top / B.EMU_PER_BP
    if abs(dx) >= 0.25:
        shape.left = Emu(int(shape.left + dx * B.EMU_PER_BP))
    if abs(dy) >= 0.25:
        shape.top = Emu(int(shape.top + dy * B.EMU_PER_BP))
    return abs(dx) >= 0.25 or abs(dy) >= 0.25


def set_spacing(p, spc_pt):
    """段落 (a:p) の字の間隔 (pt。字ごとに足す)"""
    for rPr in p.iter(qn("a:rPr")):
        rPr.set("spc", str(int(round(spc_pt * 100))))


def spacing_round(b, shp, L, single):
    """字の間隔 (段落ごと): 1 行ずつ描いた行の長さと元の行の長さの差を、字の間の数で割る → 直した段落の数"""
    paras, n = shp.text_frame.paragraphs, 0
    # 折り返さない 1 行の短い箱 (文の中の数式の絵の間の「）：」など) は 2 字から、字の 0.6 倍まで詰める (0.15.2。luatexja は
    # 続く約物を半角ずつに詰めるが PowerPoint は全角で描き、「（I=0）：V」の「：」が後ろの数式の絵に食い込んでいた)
    short = not b["wrap"] and len(L) == 1
    least, lim = (2, 0.6) if short else (4, 0.12)
    for j in sorted({ln["para"] for ln in L}):
        pl = [(ln, single[(b["name"], i)]) for i, ln in enumerate(L)
              if ln["para"] == j and (b["name"], i) in single and ln["n"] >= least]
        if not pl or j >= len(paras):
            continue
        ratio = median([(ln["r"] - ln["l"]) / max(s[1] - s[0], 1e-3) for ln, s in pl])
        if abs(ratio - 1) <= 0.01:
            continue
        d = median([((ln["r"] - ln["l"]) - (s[1] - s[0])) / (ln["n"] - 1) for ln, s in pl])
        sz = median([ln["size"] for ln, _ in pl])
        set_spacing(paras[j]._p, max(-lim * sz, min(0.12 * sz, d)) * PT_PER_BP); n += 1
    return n


def line_spacings(b, L, single):
    """行ごとの字の間隔 (pt) {(名前, 行): 値} (元と 1% 以上違う行。違わない行は 0)。改行を入れた段落で行ごとに使う"""
    out = {}
    for i, ln in enumerate(L):
        s = single.get((b["name"], i))
        if s is None or ln["n"] < 4:
            continue
        ratio = (ln["r"] - ln["l"]) / max(s[1] - s[0], 1e-3)
        d = ((ln["r"] - ln["l"]) - (s[1] - s[0])) / (ln["n"] - 1)
        out[(b["name"], i)] = 0.0 if abs(ratio - 1) <= 0.01 else max(-0.12 * ln["size"], min(0.12 * ln["size"], d)) * PT_PER_BP
    return out


def merge_rows(rows, n):
    """折り返さない箱で、行が元より多く分かれた (上付き・飾りの字が離れた) とき: いちばん低い行を基準線の近い行に足して n 行に"""
    rows = [list(r) for r in rows]
    while len(rows) > n and len(rows) > 1:
        k = min(range(len(rows)), key=lambda i: rows[i][3] - rows[i][2])
        j = k - 1 if k == len(rows) - 1 or (k > 0 and rows[k][3] - rows[k - 1][3] < rows[k + 1][3] - rows[k][3]) else k + 1
        a, b = rows[k], rows[j]
        tall = b if b[3] - b[2] >= a[3] - a[2] else a
        rows[j] = [min(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), tall[3]]
        del rows[k]
    return [tuple(r) for r in rows]


def same_base(L):
    """同じ高さ (基準線) に並ぶ元の行 (別の段・表の列) をまとめた行の並び。並ぶ行が無ければ None"""
    groups = []
    for ln in sorted(L, key=lambda ln: ln["b"]):
        if groups and abs(ln["b"] - groups[-1][-1]["b"]) < 0.3 * ln["size"]:
            groups[-1].append(ln)
        else:
            groups.append([ln])
    if len(groups) == len(L):
        return None
    return [dict(l=min(x["l"] for x in g), r=max(x["r"] for x in g), b=median([x["b"] for x in g]),
                 size=max(x["size"] for x in g), para=g[0]["para"]) for g in groups]


def orig_pitch(L):
    """元の段落の中の行の間隔 (基準線から基準線。中央値)。2 行以上の段落が無ければ None"""
    d = [L[i + 1]["b"] - L[i]["b"] for i in range(len(L) - 1) if L[i + 1]["para"] == L[i]["para"]]
    return median(d) if d else None


def to_percent(shp, pd, h100):
    """箱の段落の行間を倍数 (spcPct) に: 行の間隔 pd になる倍数 = pd / (行間 100% の行の間隔 h100)。
    PowerPoint は固定の行間 (spcPts) を 1 pt 刻みに丸めて描く (13.4 → 13、13.5 → 14。2026-10-31 に測った) ので、
    元の行の間隔 (13.5 など) に合わない。倍数の行間は刻まずに描く"""
    for p in shp.text_frame.paragraphs:
        p.line_spacing = round(pd / h100, 4)


def lines_round(shp, L, rows):
    """行の数が同じとき: 段落の中の行の間隔 (行間) と段落の前の空きを、元の基準線に合わせる → 行間を直したか"""
    d = [ln["b"] - row[3] for ln, row in zip(L, rows)]
    within = [i for i in range(len(L) - 1) if L[i + 1]["para"] == L[i]["para"]]
    e = sum(d[i + 1] - d[i] for i in within) / len(within) if within else 0.0   # 平均 (画素の刻み 0.5 bp の揺れをならす)
    paras = shp.text_frame.paragraphs
    changed = abs(e) > 0.1                                            # 小さな差も行の数だけたまる
    if changed:
        now = sum(rows[i + 1][3] - rows[i][3] for i in within) / len(within)   # 今の行の間隔
        for p in paras:
            ls = p.line_spacing
            if isinstance(ls, float):
                p.line_spacing = round(ls * (now + e) / now, 4)
            elif ls is not None:
                p.line_spacing = Pt(round(ls.pt + e * PT_PER_BP, 2))
    else:
        e = 0.0
    for i in range(1, len(L)):
        j = L[i]["para"]
        if j != L[i - 1]["para"] and j < len(paras):
            s = (d[i] - d[i - 1]) - e
            if abs(s) > 0.2:
                sb = paras[j].space_before
                sb = sb.pt / PT_PER_BP if sb is not None else 0.0
                want = sb + s
                paras[j].space_before = Pt(round(max(0.0, want) * PT_PER_BP, 1))
                pj = L[i - 1]["para"]
                ls = paras[pj].line_spacing if pj < len(paras) else None
                if want < 0 and isinstance(ls, float):                 # 空きは 0 より小さくできない: 前の段落の行間を詰める
                    P = rows[i][3] - rows[i - 1][3] - sb
                    if P > 1:
                        paras[pj].line_spacing = round(ls * (P + want) / P, 4)
                        changed = True
    return changed


def breaks_differ(L, rows):
    """行の数は同じでも、段落の中の折り返しの位置が違う行がある (元の行の右の端と字の半分以上違う)"""
    return any(L[i + 1]["para"] == L[i]["para"] and abs(L[i]["r"] - rows[i][1]) > 0.5 * L[i]["size"]
               for i in range(min(len(L), len(rows)) - 1))


def hard_breaks(p_el, texts):
    """段落 (a:p) の、元の行の終わりの所に改行 (a:br) を入れる (元の行の字が順に並んでいるはず。違えば何もしない)。
    行をつなぐときに足した空白 (英数字どうしの間) は消す。入れたら True"""
    q = copy.deepcopy(p_el)
    k, pos = 0, 0
    i = 0
    kids = lambda: [el for el in q if etree.QName(el).localname in ("r", "br")]
    items = kids()
    while i < len(items) and k < len(texts) - 1:
        el = items[i]
        if etree.QName(el).localname == "br":
            if pos == len(texts[k]):
                k, pos = k + 1, 0
            i += 1
            continue
        t = el.find(qn("a:t"))
        txt = t.text or ""
        if pos == len(texts[k]):                                       # 前の行がちょうど終わった: ここで改行
            if txt.startswith(" ") and not texts[k + 1].startswith(" "):
                txt = txt[1:]; t.text = txt
            br = etree.Element(qn("a:br"))
            rPr = el.find(qn("a:rPr"))
            if rPr is not None:
                br.append(copy.deepcopy(rPr))
            el.addprevious(br)
            k, pos = k + 1, 0
            if not txt:
                i += 1
            continue
        take = min(len(txt), len(texts[k]) - pos)
        if txt[:take] != texts[k][pos:pos + take]:
            return False
        if take < len(txt):                                            # 行の終わりが字の並び (run) の途中: 分ける
            rest = copy.deepcopy(el)
            rest.find(qn("a:t")).text = txt[take:]
            t.text = txt[:take]
            el.addnext(rest)
            items.insert(i + 1, rest)
        pos += take
        i += 1
    if k < len(texts) - 1:
        return False
    p_el.getparent().replace(p_el, q)
    return True


def break_round(prs, shp, L, name="", lspc=None):
    """折り返しが元と違う箱: 2 行以上の段落に元の行の終わりで改行を入れ、改行した行が折り返さない幅に → 入れた段落の数"""
    n = 0
    paras = shp.text_frame.paragraphs
    multi = [j for j in sorted({ln["para"] for ln in L}) if sum(1 for ln in L if ln["para"] == j) >= 2 and j < len(paras)]
    for j in multi:
        idx = [i for i, ln in enumerate(L) if ln["para"] == j]
        if hard_breaks(paras[j]._p, ["".join(t for _, t in L[i]["runs"]) for i in idx]):
            n += 1
            k = 0                                                      # 改行で分けた行ごとに、その行の字の間隔
            for el in shp.text_frame.paragraphs[j]._p:
                tag = etree.QName(el).localname
                if tag == "br":
                    k += 1
                elif tag == "r" and lspc and k < len(idx) and (name, idx[k]) in lspc:
                    el.get_or_add_rPr().set("spc", str(int(round(lspc[(name, idx[k])] * 100))))
    if n:
        sz = median([ln["size"] for ln in L])
        left = shp.left / B.EMU_PER_BP
        right = prs.slide_width / B.EMU_PER_BP - 2
        if n == len(multi) and all(p.alignment in (None, PP_ALIGN.LEFT) for p in shp.text_frame.paragraphs):
            w = right - left                                           # どの段落も改行したので、もう折り返さなくてよい (左寄せは位置が変わらない)
        else:
            w = max(shp.width / B.EMU_PER_BP, max(ln["r"] for ln in L) - left + 0.6 * sz)
        shp.width = Emu(int(max(sz, min(w, right - left)) * B.EMU_PER_BP))
    return n


def widen(prs, shp, L):
    """元より多く折り返した: 箱を広げる (幅の 4% か字 1 つ分の大きい方)"""
    sz = median([ln["size"] for ln in L])
    W = prs.slide_width - shp.left
    if shp.width >= W:
        return False
    shp.width = Emu(int(min(shp.width + max(0.04 * shp.width, sz * B.EMU_PER_BP), W)))
    return True


def set_size(shp, k):
    """箱の字の大きさを k 倍に (OCR で読んだ箱。字の大きさは字の場所の高さから決めたので、多少ずれる)"""
    for rPr in shp._element.find(qn("p:txBody")).iter(qn("a:rPr"), qn("a:endParaRPr")):
        if rPr.get("sz"):
            rPr.set("sz", str(max(100, int(round(int(rPr.get("sz")) * k)))))


def load(spec):
    """箱の並び (元の行の範囲は MATLAB が測った stats から) と回をまたぐ状態"""
    boxes = json.load(open(spec["info"], encoding="utf-8"))
    stats = json.load(open(spec["stats"], encoding="utf-8"))
    out = []
    for b in boxes:
        st = stats.get(b["name"]) or []
        if isinstance(st, list) and st and not isinstance(st[0], list):
            st = [st]                                                  # 1 行だけ (MATLAB の jsonencode)
        lines = []
        for ln, v in zip(b["lines"], st):
            if v is None or len(v) < 5 or any(x is None for x in v):
                continue
            lines.append(dict(ln, l=v[0], r=v[1], t=v[2], b=v[3], h=v[4]))
        if lines:
            out.append(dict(b, lines=lines))
    f = os.path.join(spec["work"], "state.json")
    state = json.load(open(f, encoding="utf-8")) if os.path.isfile(f) else dict(
        rep=dict(boxes=len(out), spacing=0, size=0, moved=0, width=0, pitch=0, breaks_set=0, mismatch=[], breaks=[], residual=0.0),
        moved=[], widths=[], pitches=[], lspc={}, scale={})
    return out, state


def probe(spec, rnd):
    """確かめ用の .pptx を作る。<work>/round<回>/decks.json = {decks: [{pptx, png, colors: [[スライド, 名前, 色の番号]],
    lines: [[スライド, 名前, 行]]}], width, scale} (スライドは 1 から、色の番号は 0 から、行は番号か "h0"・"h1" の文字)"""
    folder = spec["work"]
    os.makedirs(folder, exist_ok=True)
    cur = os.path.join(folder, "fitting.pptx")                        # 写しを直し、最後に元に (途中で失敗しても元のまま)
    if rnd == 0:
        shutil.copyfile(spec["pptx"], cur)
    boxes, _ = load(spec)
    sub = os.path.join(folder, "round%d" % rnd)
    os.makedirs(sub, exist_ok=True)
    out = []
    for d, (f, g, rows) in enumerate(probe_decks(cur, boxes, sub, lines_too=(rnd == 0))):
        out.append(dict(pptx=f, png=os.path.join(sub, "r%d" % d),
                        colors=[[s + 1, nm, ci] for s, items in g.items() for nm, ci in items],
                        lines=[[s + 1, nm, str(k)] for s, items in rows.items() for nm, k in items]))
    json.dump(dict(decks=out, width=int(round(Presentation(cur).slide_width / B.EMU_PER_BP * SC)), scale=SC),
              open(os.path.join(sub, "decks.json"), "w", encoding="utf-8"), ensure_ascii=False)


def adjust(spec, rnd):
    """MATLAB が測った行 (<work>/round<回>/measure.json = {got: {名前: [[左, 右, 上, 基準線, 高さ]…]}, single: {"名前|行": […]}})
    で箱を直す。最後の回は元の .pptx に書き戻して、まとめを返す"""
    folder = spec["work"]
    cur = os.path.join(folder, "fitting.pptx")
    boxes, state = load(spec)
    m = json.load(open(os.path.join(folder, "round%d" % rnd, "measure.json"), encoding="utf-8"))
    # 測れなかった値 (MATLAB の NaN は JSON で null) を含む行は使わない (0.15.1。基準線が null の行があると、
    # lines_round の引き算で止まって照合が丸ごと無くなっていた)。行が減った箱は、行の数が違う箱として扱う
    rowsof = lambda v: [tuple(r) for r in (v if v and isinstance(v[0], list) else ([v] if v else [])) if None not in r]
    got = {k: rowsof(v) for k, v in (m.get("got") or {}).items()}
    single = {}
    for k, v in (m.get("single") or {}).items():
        nm, key = k.rsplit("|", 1)
        if v and None not in v:
            single[(nm, int(key) if key.isdigit() else key)] = tuple(v)
    poc = {k: v for k, v in (m.get("poc") or {}).items() if v and None not in v}   # 位相限定相関のずれ [dx, dy, 山] (bp)
    rep = state["rep"]
    moved, widths, pitches = set(state["moved"]), set(state["widths"]), set(state["pitches"])
    lspc = {tuple(k.rsplit("|", 1)[:1]) + (int(k.rsplit("|", 1)[1]),): v for k, v in state["lspc"].items()}
    scale = state["scale"]
    last = ROUNDS - 1
    prs = Presentation(cur)
    shapes = {shp.name: shp for slide in prs.slides for shp in slide.shapes if shp.name.startswith("rcs-fit-")}
    resid, mism, brk = [], set(), set()
    for b in boxes:
        shp, rows, L = shapes.get(b["name"]), got.get(b["name"]), b["lines"]
        if shp is None or not rows:
            continue
        flat = same_base(L)
        if flat is not None:                                           # 同じ高さに並ぶ行のある箱: 位置だけ (行どうしは比べられない)
            L = flat
            rows = merge_rows(rows, len(L)) if len(rows) > len(L) else rows
        elif not b["wrap"] and len(rows) > len(L):
            rows = merge_rows(rows, len(L))
        if flat is None and rnd == 0:
            k = 1.0
            if b.get("ocr"):                                           # OCR の箱: 字の高さの比で字の大きさを (4 字以上の行。短い行は「ー」などに引かれる)
                hs = [ln["h"] / single[(b["name"], i)][4] for i, ln in enumerate(L)
                      if (b["name"], i) in single and single[(b["name"], i)][4] > 0 and ln["n"] >= 4]
                if hs and abs(median(hs) - 1) > 0.03:
                    k = max(0.85, min(1.2, median(hs)))
                    set_size(shp, k); scale[b["name"]] = k; rep["size"] += 1
            sk = {key: (v[0] * k, v[1] * k, v[2], v[3], v[4] * k) for key, v in single.items() if key[0] == b["name"]}
            rep["spacing"] += spacing_round(b, shp, L, sk)
            lspc.update(line_spacings(b, L, sk))
            pd, h = orig_pitch(L), (single.get((b["name"], "h0")), single.get((b["name"], "h1")))
            if pd is None:                                             # 1 行の段落だけ: 組み立てたときの行間 (元の基準線の間隔)
                ls = shp.text_frame.paragraphs[0].line_spacing
                pd = ls.pt / PT_PER_BP if ls is not None and not isinstance(ls, float) else None
            if pd and h[0] and h[1] and h[1][3] - h[0][3] > 1:
                to_percent(shp, pd, (h[1][3] - h[0][3]) * k); pitches.add(b["name"])
        elif flat is None and rnd < last:
            if b["wrap"] and rnd == 1 and (len(rows) != len(L) or breaks_differ(L, rows)):
                rep["breaks_set"] += break_round(prs, shp, L, b["name"], lspc)
                widths.add(b["name"])
            elif b["wrap"] and len(rows) > len(L):
                if widen(prs, shp, L):
                    widths.add(b["name"])
            if len(rows) == len(L) and len(L) > 1 and lines_round(shp, L, rows):   # 行の数が同じなら、折り返しを直しても行の高さは測れる
                pitches.add(b["name"])
        dx, dy = L[0]["l"] - rows[0][0], L[0]["b"] - rows[0][3]
        if b["name"] in poc and len(rows) == len(L):                  # 行の数が同じ箱は、字の形全体で測ったずれで動かす (0.15.2)
            # 左端・基準線で測ったずれと大きく違う (横に字の 0.5 倍・縦に 0.3 倍より) ときは使わない (0.15.4。「：」だけの箱は
            # 同じ形の点が縦に並び、POC が上の点と下の点を取り違えて点の間隔だけ下げ、項目の印も下がっていた)
            pdx, pdy = poc[b["name"]][0], poc[b["name"]][1]
            sz = median([ln["size"] for ln in L])
            if abs(pdx - dx) <= 0.5 * sz and abs(pdy - dy) <= 0.3 * sz:
                dx, dy = pdx, pdy
                rep["poc"] = rep.get("poc", 0) + (rnd == last)
        if rnd == last:
            if len(rows) != len(L):
                mism.add(b["slide"] + 1)
            else:
                resid.append(max(abs((ln["b"] - row[3]) - dy) for ln, row in zip(L, rows)))
                if breaks_differ(L, rows):
                    brk.add(b["slide"] + 1)
        home = state.setdefault("home", {}).setdefault(b["name"], [shp.left / B.EMU_PER_BP, shp.top / B.EMU_PER_BP])
        if shift(shp, dx, dy, home, median([ln["size"] for ln in L]), prs.slide_width / B.EMU_PER_BP, prs.slide_height / B.EMU_PER_BP):
            moved.add(b["name"])
    prs.save(cur)
    state.update(moved=sorted(moved), widths=sorted(widths), pitches=sorted(pitches), scale=scale,
                 lspc={"%s|%d" % k: v for k, v in lspc.items()})
    if rnd == last:
        shutil.copyfile(cur, spec["pptx"])
        rep.update(moved=len(moved), width=len(widths), pitch=len(pitches), mismatch=sorted(mism), breaks=sorted(brk),
                   residual=round(max(resid, default=0.0), 1))
    json.dump(state, open(os.path.join(folder, "state.json"), "w", encoding="utf-8"), ensure_ascii=False)
    print(json.dumps(rep, ensure_ascii=False))


def main():
    cmd, spec, rnd = sys.argv[1], json.load(open(sys.argv[2], encoding="utf-8")), int(sys.argv[3])
    if cmd == "probe":
        probe(spec, rnd)
    elif cmd == "step":                                                # 直して、次の回の確かめ用を作る (Python の起動を半分に)
        adjust(spec, rnd)
        probe(spec, rnd + 1)
    else:
        adjust(spec, rnd)


if __name__ == "__main__":
    main()
