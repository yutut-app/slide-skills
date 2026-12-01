#!/usr/bin/env python3
"""器の揃いと、図形で組んだ表を見る。**本文の形は揃っていなくてよい（枚ごとに選ぶ）。**

    python3 scripts/frame_check.py <検査する>.pptx

| 見るもの | 区分 | 理由 |
|---|---|---|
| タイトルの位置・大きさ・文字の大きさが、他の枚の多数とずれる | **指摘** | 器は全枚で揃える。ずれると枚をめくるたびに見出しが動く |
| メッセージライン（タイトル直下の横長の帯）の位置・大きさがずれる | **指摘** | 同上 |
| 本文の中ほどに、本文の領域の35%以上の空きが1か所ある | 要確認 | 下端に文を1行置いて「下の空き」を消しても、空きは残っている |
| 本文の下が、本文の領域の4割以上空いている | 要確認 | 本文が上に寄っている。表・図を領域に合わせて大きくするか、枚を統合する（`pptx_edit.py --area`） |
| 文字の入った四角が、縦横 2×2 以上に整列している | **指摘** | **表を図形で組んでいる。**PowerPoint の表で作る（数字を直せず、列もずれる） |

**本文の位置・形・大きさは見ない。**本文はその枚で伝えたいことに合う形を選ぶもので、揃える対象ではない。
表紙（1枚目）はタイトルの位置が違って当然なので、揃いの比較から外す。
"""
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checked  # noqa: E402

TOL = int(914400 * 0.06)     # 0.06 インチまでのずれは同じとみなす


def kind(sh):
    if not sh.is_placeholder:
        return ""
    return str(sh.placeholder_format.type).split(".")[-1].split(" ")[0]


def title_of(sl):
    return next((sh for sh in sl.shapes if kind(sh) in ("TITLE", "CENTER_TITLE")), None)


def band_of(sl, title, sw):
    if title is None:
        return None
    for sh in sl.shapes:
        if sh is title or not (getattr(sh, "has_text_frame", False) and sh.has_text_frame):
            continue
        if sh.width > sw * 0.5 and title.top + title.height - 10000 <= sh.top <= title.top + title.height + int(914400 * 0.8):
            return sh
    return None


def font_pt(sh):
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            if r.font.size:
                return round(r.font.size.pt)
    return None


def geom(sh):
    return (round(sh.left / TOL), round(sh.top / TOL), round(sh.width / TOL), round(sh.height / TOL), font_pt(sh))


def shape_tables(sl):
    """文字入りの四角（表でも画像でもない）を行・列に束ね、2×2 以上の格子を探す。"""
    boxes = [sh for sh in sl.shapes if sh.shape_type == 1 and getattr(sh, "has_text_frame", False)
             and sh.has_text_frame and sh.text_frame.text.strip()]
    rows = {}
    for b in boxes:
        rows.setdefault(round(b.top / TOL), []).append(b)
    rows = {k: v for k, v in rows.items() if len(v) >= 2}
    if len(rows) < 2:
        return 0
    lefts = Counter(round(b.left / TOL) for v in rows.values() for b in v)
    cols = [x for x, n in lefts.items() if n >= 2]
    grid_rows = sum(1 for v in rows.values() if sum(1 for b in v if round(b.left / TOL) in cols) >= 2)
    return grid_rows if (grid_rows >= 2 and len(cols) >= 2) else 0


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    from pptx import Presentation
    prs = Presentation(Path(sys.argv[1]).expanduser().resolve())
    sw = prs.slide_width
    slides = list(enumerate(prs.slides, 1))
    findings = []
    titles = {no: title_of(sl) for no, sl in slides}
    bands = {no: band_of(sl, titles[no], sw) for no, sl in slides}
    for name, d in (("タイトル", titles), ("メッセージライン", bands)):
        gs = {no: geom(sh) for no, sh in d.items() if sh is not None and no != 1}
        if len(gs) < 2:
            continue
        common = Counter(gs.values()).most_common()
        mode, n_mode = common[0]
        if len(common) > 1 and common[1][1] == n_mode:   # 多数が決まらない＝どちらがずれたか言えない
            findings.append((",".join(str(k) for k in sorted(gs)), f"{name}が枚ごとに揃っていない",
                             "多数が決まらないので、どの枚がずれたかは言えない。器の元の枚に合わせる"))
            continue
        for no, g in gs.items():
            if g != mode:
                what = []
                if g[:2] != mode[:2]: what.append("位置")
                if g[2:4] != mode[2:4]: what.append("大きさ")
                if g[4] != mode[4]: what.append(f"文字 {g[4]}pt（多数は {mode[4]}pt）")
                findings.append((no, f"{name}が他の枚とずれる", "・".join(what) + "。器は揃える（本文は揃えなくてよい）"))
    notes = []
    for no, sl in slides:
        if no == 1 or titles[no] is None:
            continue
        frame_ids = {id(titles[no]), id(bands[no]) if bands[no] is not None else 0}
        ref = bands[no] or titles[no]
        top = ref.top + ref.height
        foot = min([sh.top for sh in sl.shapes if sh.top > prs.slide_height * 0.85] or [prs.slide_height])
        body = [sh for sh in sl.shapes if id(sh) not in frame_ids and top <= sh.top < foot]
        if not body or foot - top <= 0:
            continue
        def bottom(sh):
            """文字枠は、枠の高さでなく文字が使う高さで見る（大きな枠に数行だけ、を空きとして拾う）。"""
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.shape_type in (17, 1) \
                    and not (sh.shape_type == 1 and sh.fill.type is not None):
                lines = sum(max(1, -(-len(p.text) * (font_pt(sh) or 18) // max(1, int(sh.width / 12700))))
                            for p in sh.text_frame.paragraphs)
                h = int(lines * (font_pt(sh) or 18) * 1.3 * 12700) + int(914400 * 0.1)
                return sh.top + min(sh.height, h)
            return sh.top + sh.height
        used = max(bottom(sh) for sh in body) - top
        empty = 1 - used / (foot - top)
        if empty >= 0.4:
            notes.append((no, "本文の下が空いている", f"本文の領域の {empty:.0%} が空き。表・図を領域に合わせて大きくするか、枚を統合する"))
        # 中ほどの空き：要素を縦に並べ、隙間の最大を見る（下端に1行置いて「下の空き」を消しても拾う）
        spans = sorted((sh.top, bottom(sh)) for sh in body)
        cur, gap = top, 0
        for a, b in spans:
            gap = max(gap, a - cur)
            cur = max(cur, b)
        gap = max(gap, foot - cur) if empty < 0.4 else gap
        if gap / (foot - top) >= 0.35 and empty < 0.4:
            notes.append((no, "本文の中ほどが空いている", f"本文の領域の {gap / (foot - top):.0%} が1か所で空いている。"
                          "下端に文を置いて空きを埋めない。表・図を大きくするか、形を選び直す"))
    for no, sl in slides:
        n = shape_tables(sl)
        if n:
            findings.append((no, "表を図形で組んでいる", f"文字入りの四角が {n} 行ぶん格子に並ぶ。PowerPoint の表で作り直す（pptx_edit.py table）"))
    if findings or notes:
        print("| 枚 | 種類 | 中身 |")
        print("|---|---|---|")
        for f in findings:
            print(f"| {f[0]} | **指摘**：{f[1]} | {f[2]} |")
        for f in notes:
            print(f"| {f[0]} | 要確認：{f[1]} | {f[2]} |")
    else:
        print("**指摘なし。**（器の揃い・図形の表。本文の形は見ていない）")
    return checked.summary("frame_check", len(slides), "枚", len(findings),
                           {"見たもの": "タイトル・メッセージラインの揃い、図形で組んだ表、本文の空き", "本文の形": "見ない（枚ごとに選ぶ）",
                            "要確認": f"{len(notes)} 件"})


if __name__ == "__main__":
    sys.exit(main())
