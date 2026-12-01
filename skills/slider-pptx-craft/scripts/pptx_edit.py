#!/usr/bin/env python3
"""既存の pptx を、**人が付けた書式（色・太さ・大きさ・改行）を保ったまま**局所的に直す。

    python3 scripts/pptx_edit.py formats <pptx> [--slide N]                  # 直す前に、強調と改行を一覧にする
    python3 scripts/pptx_edit.py text  <pptx> --slide N --find 旧 --replace 新 -o <出力>
    python3 scripts/pptx_edit.py image <pptx> --slide N --pic 1 --file 新.png -o <出力>
    python3 scripts/pptx_edit.py lang  <pptx> -o <出力>                       # 日本語の run の校正言語を ja-JP に
    python3 scripts/pptx_edit.py notes <pptx> --slide N --text-file notes.txt -o <出力>
    python3 scripts/pptx_edit.py shape <pptx> --slide N --kind frame|circle|number|arrow|text --x 2 --y 3 --w 4 --h 1 [--text 1] -o <出力>
    python3 scripts/pptx_edit.py picture <pptx> --slide N --file 画面.png --x 1 --y 2 --w 12 -o <出力>
    python3 scripts/pptx_edit.py body  <pptx> --slide N                       # 本文の領域と、置き方（--area）の一覧
    python3 scripts/pptx_edit.py table <pptx> --slide N --csv 表.csv --area full -o <出力>
    （shape・picture・table は --area full|left|right|half-left|half-right|top|bottom で、本文の領域から位置と大きさを決める）
    python3 scripts/pptx_edit.py frame <pptx> --from-slide K [--after N] --title 見出し [--message 帯の文] -o <出力>
    （位置と大きさは cm。arrow は --x --y から --x2 --y2 へ）

**行と列で比べる・一覧にするものは `table`（PowerPoint の表）で作る。図形を並べて表にしない**
（図形の表は数字を直せず、列もずれる）。図形は流れ・関係・強調に使う。

**新しい枚は `frame` で作る。**器（タイトル・メッセージライン・ロゴ・ページ番号・フッター）だけを写し、
**本文は空**にする。本文は、その枚で伝えたいことに合う形を枚ごとに組む。**前の枚の本文を複製しない。**

**強調の枠・矢印・番号は、画像に焼き込まず、この道具で図形として置く。**
PowerPoint を直接操作するのは、この道具で出来ないときだけ。その前に退避を取り、後で差分を出す
（直接操作は guard_edit を通らない。実績: 図形を足す道具が無く、退避を手で取って進めた）。

**同じ物を slider-pptx-craft と slider-script に置く**（`tools/sync_check.py` で一致を見る）。

## なぜ道具にするか

run 単位で手で書き換えると、**文字が重なり、人が付けた強調が消え、枠から溢れる。**
規約（「書式を保つ」）は書いてあっても、手で XML を触ると壊れる。だから境目を機械で守る。

| 置き換える範囲 | 動き |
|---|---|
| 1つの run の中 | その run の中だけ替える。**書式はそのまま** |
| 書式が同じ run をまたぐ | 先頭の run にまとめる（書式は同じなので失われない） |
| **書式が違う run をまたぐ**（赤太字の境目など） | **止める（終了3）。**どこで書式が切り替わるかを出す。範囲を分けて替える |
| **改行をまたぐ** | **止める（終了3）。**改行は人が入れたもの。消さない |

書き出しの前後:
- `-o` の先に既にファイルがあれば、`--force` が無いと書かない。`--force` でも **`guard_edit.py check` を通す**
- 書き出したら **`guard_edit.py record` で控える**（次に上書きするとき、比べる元になる）
- 書き換えた run に日本語があれば `lang="ja-JP"` を付ける（**赤い波線を出さない**）
"""

import argparse
import copy
import re
import subprocess
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.util import Emu  # noqa: F401

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checked  # noqa: E402

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
JA = re.compile(r"[぀-ヿ㐀-鿿＀-￯]")
HERE = Path(__file__).resolve().parent


# ---------------------------------------------------------------- 走査
def rtext(el):
    """要素の中の文字。**itertext() は使わない**（python-pptx の要素では同じ文字が2回返る）。"""
    return "".join(t.text or "" for t in el.iter(f"{A}t"))


def iter_text_frames(shapes):
    for sh in shapes:
        if sh.shape_type == 6 and hasattr(sh, "shapes"):       # グループ
            yield from iter_text_frames(sh.shapes)
            continue
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            yield sh.name, sh.text_frame
        if getattr(sh, "has_table", False) and sh.has_table:
            for r, row in enumerate(sh.table.rows):
                for c, cell in enumerate(row.cells):
                    yield f"{sh.name}[{r + 1},{c + 1}]", cell.text_frame


def fmt_of(r):
    """run の書式を、人が読める短い形にする。比べるときは rPr の XML そのものを使う。"""
    rpr = r.find(f"{A}rPr")
    if rpr is None:
        return ""
    parts = []
    if rpr.get("b") == "1":
        parts.append("太字")
    if rpr.get("i") == "1":
        parts.append("斜体")
    if rpr.get("u") not in (None, "none"):
        parts.append("下線")
    if rpr.get("sz"):
        parts.append(f"{int(rpr.get('sz')) / 100:g}pt")
    clr = rpr.find(f"{A}solidFill/{A}srgbClr")
    if clr is not None:
        parts.append("色" + clr.get("val"))
    sch = rpr.find(f"{A}solidFill/{A}schemeClr")
    if sch is not None:
        parts.append("色" + sch.get("val"))
    return "・".join(parts)


def rpr_key(r):
    rpr = r.find(f"{A}rPr")
    if rpr is None:
        return b""
    k = copy.deepcopy(rpr)
    for att in ("lang", "altLang", "dirty", "err", "noProof", "smtClean"):   # 書式でないもの
        k.attrib.pop(att, None)
    return etree.tostring(k, method="c14n")


def set_lang(r, lang="ja-JP"):
    rpr = r.find(f"{A}rPr")
    if rpr is None:
        rpr = etree.SubElement(r, f"{A}rPr")
        r.remove(rpr)
        r.insert(0, rpr)
    rpr.set("lang", lang)
    rpr.attrib.pop("err", None)


# ---------------------------------------------------------------- 書き出し
def guard_and_save(prs, out: Path, force: bool):
    if out.exists():
        if not force:
            sys.exit(f"既にある: {out}\n**書かない。**人が直したものかもしれない。"
                     f"確かめる: python3 {HERE / 'guard_edit.py'} check {out}  → 変わっていなければ --force")
        r = subprocess.run([sys.executable, str(HERE / "guard_edit.py"), "check", str(out)])
        if r.returncode != 0:
            sys.exit("**guard_edit が止めた。上書きしない。**変わった枚を利用者に見せて、どうするか決めてもらう")
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    subprocess.run([sys.executable, str(HERE / "guard_edit.py"), "record", str(out)],
                   stdout=subprocess.DEVNULL)
    print(f"書き出した: {out}（控えた。次に上書きするときの比べる元）")


# ---------------------------------------------------------------- formats
def cmd_formats(prs, args):
    print("| 枚 | 枠 | 文字 | 書式 |")
    print("|---|---|---|---|")
    n = 0
    for no, slide in enumerate(prs.slides, 1):
        if args.slide and no != args.slide:
            continue
        for name, tf in iter_text_frames(slide.shapes):
            for p in tf.paragraphs:
                brs = len(p._p.findall(f"{A}br"))
                for r in p._p.findall(f"{A}r"):
                    f = fmt_of(r)
                    t = rtext(r)
                    if t.strip() and any(k in f for k in ("太字", "色", "下線", "斜体")):
                        print(f"| {no} | {name} | {t[:24]} | {f} |"); n += 1
                if brs:
                    txt = rtext(p._p)
                    print(f"| {no} | {name} | {txt[:24]}… | 改行 {brs} 箇所（人が入れたもの。消さない） |"); n += 1
    return checked.summary("pptx_edit formats", len(prs.slides._sldIdLst), "枚", 0,
                           {"強調・改行": f"{n} 箇所"})


# ---------------------------------------------------------------- text
def cmd_text(prs, args):
    slide = prs.slides[args.slide - 1]
    hits, broken = [], []
    for name, tf in iter_text_frames(slide.shapes):
        for p in tf.paragraphs:
            kids = [k for k in p._p if k.tag in (f"{A}r", f"{A}br", f"{A}fld")]
            segs, pos = [], 0
            for k in kids:
                t = "\n" if k.tag == f"{A}br" else rtext(k)
                segs.append((k, pos, pos + len(t)))
                pos += len(t)
            full = "".join("\n" if k.tag == f"{A}br" else rtext(k) for k in kids)
            if args.find not in full and args.find in full.replace("\n", ""):
                broken.append(name)
            start = 0
            while (i := full.find(args.find, start)) >= 0:
                hits.append((name, segs, i, i + len(args.find)))
                start = i + 1
    if not hits and broken:
        print(f"**止めた（改行をまたぐ）**: {', '.join(broken)}。改行は人が入れたもの。改行の前後で2回に分けて替える")
        return 3
    if not hits:
        sys.exit(f"{args.slide}枚目に「{args.find}」が無い。**表記（全角・半角・改行）を `formats` で確かめる**")
    if len(hits) > 1 and not args.nth:
        sys.exit(f"{args.slide}枚目に「{args.find}」が {len(hits)} 箇所ある（"
                 + "、".join(h[0] for h in hits) + "）。`--nth` で何番目かを指定する")
    name, segs, s, e = hits[(args.nth or 1) - 1]
    over = [(k, a, b) for k, a, b in segs if a < e and b > s]
    if any(k.tag == f"{A}br" for k, _, _ in over):
        print(f"**止めた（改行をまたぐ）**: {name}。改行は人が入れたもの。改行の前後で2回に分けて替える")
        return 3
    keys = {rpr_key(k) for k, _, _ in over}
    if len(keys) > 1:
        print(f"**止めた（書式の境目をまたぐ）**: {name}。範囲の中で書式が切り替わる:")
        for k, a, b in over:
            print(f"- 「{rtext(k)}」 {fmt_of(k) or '既定'}")
        print("**範囲を書式ごとに分けて替える。**どちらの書式にするかは、こちらで決めない")
        return 3
    first, fa, _ = over[0]
    last, la, _ = over[-1]
    t_first = rtext(first)
    t_last = rtext(last)
    new = t_first[: s - fa] + args.replace + t_last[e - la:]
    if fmt_of(first) and len(args.replace) > len(args.find) and args.find in args.replace:
        print(f"**注意（書式が広がる）**: 足した文字「{args.replace.replace(args.find, '', 1)}」も {fmt_of(first)} になる。"
              "広げてよいかは修正案の表の「書式への影響」で確かめる。広げないなら、強調の外の文字を `--find` に選んで足す")
    first.find(f"{A}t").text = new
    for k, _, _ in over[1:]:
        k.getparent().remove(k)
    if JA.search(new):
        set_lang(first)
    print(f"替えた: {args.slide}枚目 {name}「{args.find}」→「{args.replace}」（書式: {fmt_of(first) or '既定'}、そのまま）")
    guard_and_save(prs, Path(args.out), args.force)
    return 0


# ---------------------------------------------------------------- image
def cmd_image(prs, args):
    from PIL import Image
    slide = prs.slides[args.slide - 1]
    pics = [sh for sh in slide.shapes if sh.shape_type == 13]
    if not pics or args.pic > len(pics):
        sys.exit(f"{args.slide}枚目の画像は {len(pics)} 枚。--pic は 1〜{len(pics)}")
    pic = pics[args.pic - 1]
    _, rid = pic.part.get_or_add_image_part(args.file)
    pic._element.blipFill.blip.rEmbed = rid               # 枠はそのまま、画像だけ替わる
    w, h = Image.open(args.file).size
    frame, img = pic.width / pic.height, w / h
    pic.crop_left = pic.crop_right = pic.crop_top = pic.crop_bottom = 0
    if img > frame:
        pic.crop_left = pic.crop_right = (1 - frame / img) / 2
        cut = "左右"
    else:
        pic.crop_top = pic.crop_bottom = (1 - img / frame) / 2
        cut = "上下"
    print(f"替えた: {args.slide}枚目 {pic.name}。枠はそのまま、比が違う分は{cut}を中央で切った。"
          "**端の表・凡例が切れていないかを絵で見る**")
    guard_and_save(prs, Path(args.out), args.force)
    return 0


# ---------------------------------------------------------------- lang
def cmd_lang(prs, args):
    n = 0
    for slide in prs.slides:
        for _, tf in iter_text_frames(slide.shapes):
            for r in tf._txBody.iter(f"{A}r"):
                rpr = r.find(f"{A}rPr")
                if JA.search(rtext(r)) and (rpr is None or rpr.get("lang") != args.lang):
                    set_lang(r, args.lang); n += 1
    print(f"校正の言語を {args.lang} にした run: {n} 個")
    guard_and_save(prs, Path(args.out), args.force)
    return 0


# ---------------------------------------------------------------- notes
def cmd_notes(prs, args):
    slide = prs.slides[args.slide - 1]
    lines = [l.rstrip() for l in Path(args.text_file).read_text(encoding="utf-8").splitlines() if l.strip()]
    tf = slide.notes_slide.notes_text_frame
    tf.text = lines[0] if lines else ""
    for l in lines[1:]:
        tf.add_paragraph().text = l
    for r in tf._txBody.iter(f"{A}r"):
        if JA.search(rtext(r)):
            set_lang(r)
    print(f"ノートを書いた: {args.slide}枚目 {len(lines)} 行")
    guard_and_save(prs, Path(args.out), args.force)
    return 0


# ---------------------------------------------------------------- shape / picture
def _cm(v):
    from pptx.util import Cm
    return Cm(float(v))


def _rgb(hexs):
    from pptx.dml.color import RGBColor
    return RGBColor.from_string(hexs.upper())


def cmd_shape(prs, args):
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.util import Pt
    slide = prs.slides[args.slide - 1]
    if args.kind != "arrow":
        apply_area(prs, slide, args)
    color = args.color or "C00000"
    if args.kind == "arrow":
        if args.x2 is None or args.y2 is None:
            sys.exit("arrow は --x2 --y2（矢の先）が要る")
        sh = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, _cm(args.x), _cm(args.y), _cm(args.x2), _cm(args.y2))
        sh.line.color.rgb = _rgb(color)
        sh.line.width = Pt(args.weight)
        ln = sh.line._get_or_add_ln()
        tail = etree.SubElement(ln, f"{A}tailEnd")
        tail.set("type", "triangle"); tail.set("w", "lg"); tail.set("len", "lg")
    else:
        if args.w is None or args.h is None:
            sys.exit(f"{args.kind} は --w --h が要る")
        kind = {"frame": MSO_SHAPE.RECTANGLE, "circle": MSO_SHAPE.OVAL, "number": MSO_SHAPE.OVAL,
                "text": MSO_SHAPE.RECTANGLE}[args.kind]
        sh = slide.shapes.add_shape(kind, _cm(args.x), _cm(args.y), _cm(args.w), _cm(args.h))
        if args.kind in ("frame", "circle") and args.fill:   # 塗りつぶし（画像の個人情報を隠す等）
            sh.fill.solid(); sh.fill.fore_color.rgb = _rgb(args.fill)
            sh.line.fill.background()
        elif args.kind in ("frame", "circle"):          # 枠だけ。下の画像を隠さない
            sh.fill.background()
            sh.line.color.rgb = _rgb(color)
            sh.line.width = Pt(args.weight)
        elif args.kind == "number":                   # 塗った丸に白い番号
            sh.fill.solid(); sh.fill.fore_color.rgb = _rgb(color)
            sh.line.fill.background()
        else:                                         # 文字枠：塗りも線も無し
            sh.fill.background(); sh.line.fill.background()
        if args.text:
            tf = sh.text_frame
            tf.text = args.text
            r = tf.paragraphs[0].runs[0]
            r.font.size = Pt(args.size or (18 if getattr(args, "area", None) else 14))
            r.font.bold = args.kind == "number"
            r.font.color.rgb = _rgb("FFFFFF" if args.kind == "number" else (args.text_color or "000000"))
            if JA.search(args.text):
                set_lang(r._r)
    st = sh._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
    if st is not None:                                # テーマの影・既定の色を付けない（資料の書式から浮く）
        st.getparent().remove(st)
    sh.name = f"追加_{args.kind}_{len(slide.shapes)}"
    print(f"足した: {args.slide}枚目 {sh.name}（{args.kind}・色{color}）。**下の画像と位置が合っているかを絵で見る**")
    guard_and_save(prs, Path(args.out), args.force)
    return 0


def cmd_picture(prs, args):
    from PIL import Image
    if not args.privacy_checked:
        sys.exit("**貼る前に確かめる**：この画像に ID・氏名・メールアドレス・社外に出せない情報が写っていないか。\n"
                 "写っていれば、切り取るか、貼った後に `shape --kind frame` の塗りで隠す。確かめたら --privacy-checked を付けて再実行する")
    slide = prs.slides[args.slide - 1]
    w, h = Image.open(args.file).size
    if apply_area(prs, slide, args):                  # 領域に収まる最大の大きさで、縦横比を保って中央に置く
        bw, bh = _cm(args.w), _cm(args.h)
        scale = min(bw / w, bh / h)
        cw, ch = int(w * scale), int(h * scale)
        pic = slide.shapes.add_picture(args.file, _cm(args.x) + (bw - cw) // 2, _cm(args.y) + (bh - ch) // 2, cw, ch)
        pic.name = f"追加_画像_{Path(args.file).stem}"
        print(f"足した: {args.slide}枚目 {pic.name}（本文の領域 {args.area} に収まる最大の大きさ。縦横比は元のまま）")
        guard_and_save(prs, Path(args.out), args.force)
        return 0
    if args.w is None and args.h is None:
        sys.exit("--w か --h のどちらかが要る（もう片方は縦横比から決める。引き伸ばさない）")
    if args.w is not None:
        cw = _cm(args.w); ch = int(cw * h / w)
    else:
        ch = _cm(args.h); cw = int(ch * w / h)
    pic = slide.shapes.add_picture(args.file, _cm(args.x), _cm(args.y), cw, ch)
    pic.name = f"追加_画像_{Path(args.file).stem}"
    print(f"足した: {args.slide}枚目 {pic.name}（縦横比は元のまま）。出どころの表（55_revise 0-2）に1行足す")
    guard_and_save(prs, Path(args.out), args.force)
    return 0


# ---------------------------------------------------------------- body region
EMU_CM = 360000
AREAS = ("full", "left", "right", "half-left", "half-right", "top", "bottom")


def body_region(prs, slide):
    """本文の領域（EMU の l, t, w, h）。**器（タイトル・帯・ロゴ・ページ番号）を避けた残り。**
    左右はタイトル（無ければ帯）の幅に合わせる。上は帯（無ければタイトル）の下、下は下端の器の上。"""
    sw, shh = prs.slide_width, prs.slide_height
    title = next((sh for sh in slide.shapes if sh.is_placeholder and
                  str(sh.placeholder_format.type).split(".")[-1].split(" ")[0] in ("TITLE", "CENTER_TITLE")), None)
    band = None
    if title is not None:
        for sh in slide.shapes:
            if (sh is not title and getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.width > sw * 0.5
                    and title.top + title.height - 10000 <= sh.top <= title.top + title.height + int(914400 * 0.8)):
                band = sh
    top_ref = band or title
    gap = int(0.5 * EMU_CM)
    t = (top_ref.top + top_ref.height + gap) if top_ref is not None else int(shh * 0.18)
    bottoms = [sh.top for sh in slide.shapes if sh.top > shh * 0.85 and sh is not title and sh is not band]
    b = (min(bottoms) - gap) if bottoms else shh - int(1.0 * EMU_CM)
    ref = band or title
    l = ref.left if ref is not None else int(sw * 0.05)
    w = ref.width if ref is not None else int(sw * 0.9)
    return l, t, w, max(b - t, int(2 * EMU_CM))


def area_box(prs, slide, area):
    l, t, w, h = body_region(prs, slide)
    g = int(0.6 * EMU_CM)
    if area == "full":
        return l, t, w, h
    if area in ("left", "right"):              # 主（6割）と従（4割）。図・表と説明を並べるとき
        lw = int((w - g) * 0.6)
        return (l, t, lw, h) if area == "left" else (l + lw + g, t, w - lw - g, h)
    if area in ("half-left", "half-right"):    # 半分ずつ。2案を並べるとき
        hw = (w - g) // 2
        return (l, t, hw, h) if area == "half-left" else (l + hw + g, t, w - hw - g, h)
    th = int((h - g) * 0.6)                    # 上（6割）と下（4割）
    return (l, t, w, th) if area == "top" else (l, t + th + g, w, h - th - g)


def apply_area(prs, slide, args):
    """--area があれば、x・y・w・h（cm）を本文の領域から決める。**位置と大きさを毎回目分量で決めない。**"""
    if not getattr(args, "area", None):
        if args.x is None or args.y is None:
            sys.exit("--area（本文の領域に置く）か、--x と --y を渡す")
        return False
    l, t, w, h = area_box(prs, slide, args.area)
    args.x, args.y, args.w, args.h = l / EMU_CM, t / EMU_CM, w / EMU_CM, h / EMU_CM
    return True


def cmd_body(prs, args):
    slide = prs.slides[args.slide - 1]
    l, t, w, h = body_region(prs, slide)
    print(f"{args.slide}枚目の本文の領域: 左 {l/EMU_CM:.1f}cm・上 {t/EMU_CM:.1f}cm・幅 {w/EMU_CM:.1f}cm・高さ {h/EMU_CM:.1f}cm")
    print("| --area | 使いどころ |")
    print("|---|---|")
    for a, why in (("full", "表・図・画面を1つ大きく"), ("left / right", "主（6割）の図・表と、従（4割）の説明"),
                   ("half-left / half-right", "2案を同じ重さで並べる"), ("top / bottom", "図と、その下の要点")):
        print(f"| {a} | {why} |")
    return 0


# ---------------------------------------------------------------- table
def cmd_table(prs, args):
    import csv
    from pptx.util import Pt
    slide = prs.slides[args.slide - 1]
    rows = [r for r in csv.reader(open(args.csv, encoding="utf-8-sig")) if any(c.strip() for c in r)]
    if len(rows) < 2:
        sys.exit("表は見出し行と1行以上が要る（CSV の1行目が見出し）")
    nc = max(len(r) for r in rows)
    by_area = apply_area(prs, slide, args)
    if args.size is None:                             # 行が少ないほど大きく（読める大きさを先に決める）
        n = len(rows)
        args.size = 20 if n <= 4 else 18 if n <= 6 else 16 if n <= 9 else 14
    w = _cm(args.w)
    if by_area:                                       # 行の高さは領域の高さから。1.0〜2.0cm に収める
        row_h = min(max(_cm(args.h) // len(rows), int(1.0 * EMU_CM)), int(2.6 * EMU_CM))
        h = row_h * len(rows)
    else:
        h = _cm(args.h) if args.h else _cm(0.9 * len(rows))
    gf = slide.shapes.add_table(len(rows), nc, _cm(args.x), _cm(args.y), w, h)
    tbl = gf.table
    if args.col_widths:
        ws = [float(x) for x in args.col_widths.split(",")]
    else:                                             # 列の中の最長の文字数で配分（全角1・半角0.5）
        ws = []
        for c in range(nc):
            m = max(sum(1 if JA.search(ch) else 0.5 for ch in (r[c] if c < len(r) else "")) for r in rows)
            ws.append(max(m, 5))                      # 短い列も5字ぶんは取る（語の途中で折り返さない）
    tot = sum(ws)
    for i in range(len(rows)):
        tbl.rows[i].height = int(h / len(rows))
    for c in range(nc):
        tbl.columns[c].width = int(w * ws[c] / tot)
    for i, r in enumerate(rows):
        for c in range(nc):
            cell = tbl.cell(i, c)
            cell.text = r[c] if c < len(r) else ""
            from pptx.enum.text import MSO_ANCHOR
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(args.size)
                    run.font.bold = (i == 0)
                    if JA.search(run.text):
                        set_lang(run._r)
            if i == 0 and args.header_fill:
                cell.fill.solid(); cell.fill.fore_color.rgb = _rgb(args.header_fill)
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        run.font.color.rgb = _rgb("FFFFFF")
    gf.name = f"追加_表_{len(slide.shapes)}"
    print(f"足した: {args.slide}枚目 {gf.name}（{len(rows)}行×{nc}列、PowerPoint の表。数字を後から直せる）。**絵で行の高さの育ちを見る**")
    guard_and_save(prs, Path(args.out), args.force)
    return 0


# ---------------------------------------------------------------- frame
_FRAME_PH = ("TITLE", "CENTER_TITLE", "SLIDE_NUMBER", "FOOTER", "DATE")


def _frame_shapes(prs, src):
    """器の部品を選ぶ。**本文は選ばない。**
    器 = タイトル系の枠・ページ番号・フッター・日付、他の枚にも同じ画像がある画像（ロゴ）、
    タイトル直下の横長の帯（メッセージライン）。"""
    import hashlib
    sw = prs.slide_width
    pics_elsewhere = set()
    for i, sl in enumerate(prs.slides):
        if sl is src:
            continue
        for sh in sl.shapes:
            if sh.shape_type == 13:
                pics_elsewhere.add(hashlib.md5(sh.image.blob).hexdigest())
    title = next((sh for sh in src.shapes if sh.is_placeholder and
                  str(sh.placeholder_format.type).split(".")[-1].split(" ")[0] in ("TITLE", "CENTER_TITLE")), None)
    keep, skip = [], []
    for sh in src.shapes:
        kind = str(sh.placeholder_format.type).split(".")[-1].split(" ")[0] if sh.is_placeholder else ""
        if kind in _FRAME_PH:
            keep.append((sh, "タイトル" if "TITLE" in kind else "番号・フッター")); continue
        if sh.shape_type == 13 and hashlib.md5(sh.image.blob).hexdigest() in pics_elsewhere:
            keep.append((sh, "共通の画像（ロゴ等）")); continue
        if (title is not None and getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.width > sw * 0.5
                and title.top + title.height - 10000 <= sh.top <= title.top + title.height + int(914400 * 0.8)):
            keep.append((sh, "メッセージライン")); continue
        skip.append(sh)
    return keep, skip


def cmd_frame(prs, args):
    src = prs.slides[args.from_slide - 1]
    keep, skip = _frame_shapes(prs, src)
    new = prs.slides.add_slide(src.slide_layout)
    for ph in list(new.placeholders):                 # レイアウトの空の枠は使わない（器は元の枚から写す）
        ph._element.getparent().remove(ph._element)
    for sh, why in keep:
        el = copy.deepcopy(sh._element)
        if sh.shape_type == 13:                       # 画像の関係を写す
            rid = sh._element.blipFill.blip.rEmbed
            part = src.part.related_part(rid)
            _, nrid = new.part.get_or_add_image_part(__import__("io").BytesIO(part.blob))
            el.find(f".//{A}blip").set("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed", nrid)
        new.shapes._spTree.append(el)
    for sh in new.shapes:                             # 写した器の文字を入れ替える（書式はそのまま）
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            kind = str(sh.placeholder_format.type).split(".")[-1].split(" ")[0] if sh.is_placeholder else ""
            text = args.title if "TITLE" in kind else (args.message if kind == "" else None)
            if text is None:
                continue
            runs = [r for p in sh.text_frame.paragraphs for r in p.runs]
            if runs:
                runs[0].text = text
                for r in runs[1:]:
                    r._r.getparent().remove(r._r)
                if JA.search(text):
                    set_lang(runs[0]._r)
    if args.after:                                    # 並べる位置
        lst = prs.slides._sldIdLst
        el = lst[-1]
        lst.remove(el)
        lst.insert(args.after, el)
    pos = args.after + 1 if args.after else len(prs.slides._sldIdLst)
    print(f"作った: {pos}枚目（{args.from_slide}枚目の器だけを写した。本文は空）")
    for sh, why in keep:
        print(f"  器として写した: {sh.name}（{why}）")
    print(f"  本文として写さなかった: {len(skip)} 個。**本文は、この枚で伝えたいことに合う形（表・比較・流れ・実画面）で組む**")
    guard_and_save(prs, Path(args.out), args.force)
    return 0


def main():
    ap = argparse.ArgumentParser(description="既存の pptx を、書式を保って局所的に直す")
    sub = ap.add_subparsers(dest="cmd", required=True)
    for name in ("formats", "text", "image", "lang", "notes", "shape", "picture", "table", "frame", "body"):
        s = sub.add_parser(name)
        s.add_argument("pptx")
        s.add_argument("--slide", type=int)
        if name not in ("formats", "body"):
            s.add_argument("-o", "--out", required=True)
            s.add_argument("--force", action="store_true")
            s.add_argument("--force-open", action="store_true", help="ロックファイルが古い残りだと確かめた")
    sp = sub.choices
    sp["text"].add_argument("--find", required=True)
    sp["text"].add_argument("--replace", required=True)
    sp["text"].add_argument("--nth", type=int)
    sp["image"].add_argument("--pic", type=int, default=1)
    sp["image"].add_argument("--file", required=True)
    sp["lang"].add_argument("--lang", default="ja-JP")
    sp["notes"].add_argument("--text-file", required=True)
    for k in ("shape", "picture", "table"):
        for o in ("--x", "--y", "--w", "--h"):
            sp[k].add_argument(o, type=float)
        sp[k].add_argument("--area", choices=AREAS, help="本文の領域に置く（位置と大きさを領域から決める）")
    sp["shape"].add_argument("--kind", choices=["frame", "circle", "number", "arrow", "text"], required=True)
    sp["shape"].add_argument("--x2", type=float)
    sp["shape"].add_argument("--y2", type=float)
    sp["shape"].add_argument("--text")
    sp["shape"].add_argument("--color", help="線・塗りの色（既定 C00000）")
    sp["shape"].add_argument("--text-color")
    sp["shape"].add_argument("--fill", help="塗りつぶす色（例 FFFFFF。画像の ID・氏名を隠すとき）")
    sp["shape"].add_argument("--size", type=float)
    sp["shape"].add_argument("--weight", type=float, default=2.25, help="線の太さ pt")
    sp["picture"].add_argument("--file", required=True)
    sp["picture"].add_argument("--privacy-checked", action="store_true", help="画像に個人情報が写っていないことを確かめた")
    sp["table"].add_argument("--csv", required=True, help="1行目が見出しの CSV")
    sp["table"].add_argument("--col-widths", help="列幅の比（例 3,2,2）。省くと文字数で配分")
    sp["table"].add_argument("--size", type=float, help="文字の大きさ。省くと行数から決める（4行まで20pt…）")
    sp["table"].add_argument("--header-fill", default="1F4E79", help="見出し行の塗り（空にすると塗らない）")
    sp["frame"].add_argument("--from-slide", type=int, required=True, help="器を写す元の枚")
    sp["frame"].add_argument("--after", type=int, help="この枚の後ろに置く（省くと末尾）")
    sp["frame"].add_argument("--title", required=True)
    sp["frame"].add_argument("--message", help="メッセージライン（帯）の文")
    args = ap.parse_args()
    if args.cmd in ("text", "image", "notes", "shape", "picture", "table", "body") and not args.slide:
        ap.error("--slide が要る")
    lock = Path(args.pptx).parent / ("~$" + Path(args.pptx).name)
    if args.cmd not in ("formats", "body") and lock.exists() and not getattr(args, "force_open", False):
        sys.exit(f"**開いている可能性がある**：{lock.name} がある。開いている版と保存済みの版が違うことがある。\n"
                 "利用者に保存して閉じてもらってから読む（古いロックファイルだと確かめたら --force-open）")
    prs = Presentation(args.pptx)
    return {"formats": cmd_formats, "text": cmd_text, "image": cmd_image,
            "lang": cmd_lang, "notes": cmd_notes, "shape": cmd_shape, "picture": cmd_picture,
            "table": cmd_table, "frame": cmd_frame, "body": cmd_body}[args.cmd](prs, args)


if __name__ == "__main__":
    sys.exit(main())
