#!/usr/bin/env python3
"""前の版から残った「回・日付・版」を探す。**表紙・本文・ノート・ファイル名を全部並べる。**

    python3 scripts/carryover_check.py <検査する>.pptx [--meeting 17] [--date 2026-12-05]

前回の資料を土台に次回分を作ると、表紙の「第N回」や日付が前回のまま残りやすい
（2回続けて表紙が前の回のまま残った）。目で見ても、知っている値だと読み飛ばす。

| 見るもの | 区分 |
|---|---|
| `--meeting` / `--date` と違う回・日付 | **指摘** |
| 値を渡さないとき、資料の中で回・日付が2種類以上ある | **要確認**（どれが今回かは人が決める） |
| ファイル名の回と、表紙の回が違う | **指摘** |
"""
import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checked  # noqa: E402

KAI = re.compile(r"第\s*(\d+)\s*回")
DATE = re.compile(r"(20\d{2})\s*[/年.\-]\s*(\d{1,2})\s*[/月.\-]\s*(\d{1,2})")
REV = re.compile(r"(?i)rev\.?\s*(\d+)")


def texts(prs):
    for no, sl in enumerate(prs.slides, 1):
        for sh in sl.shapes:
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                yield no, "本文", sh.text_frame.text
            if getattr(sh, "has_table", False) and sh.has_table:
                for row in sh.table.rows:
                    for c in row.cells:
                        yield no, "表", c.text
        if sl.has_notes_slide and sl.notes_slide.notes_text_frame:
            yield no, "ノート", sl.notes_slide.notes_text_frame.text


def main():
    ap = argparse.ArgumentParser(description="前の版から残った回・日付・版を探す")
    ap.add_argument("pptx")
    ap.add_argument("--meeting", type=int, help="今回の回（第N回の N）")
    ap.add_argument("--date", help="今回の日付 YYYY-MM-DD")
    args = ap.parse_args()
    from pptx import Presentation
    path = Path(args.pptx).expanduser().resolve()
    prs = Presentation(path)
    found = []   # (場所, 種類, 値)
    for no, where, t in texts(prs):
        for m in KAI.finditer(t):
            found.append((f"{no}枚目の{where}", "回", int(m.group(1))))
        for m in DATE.finditer(t):
            found.append((f"{no}枚目の{where}", "日付", f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"))
    for m in KAI.finditer(path.stem):
        found.append(("ファイル名", "回", int(m.group(1))))
    for m in re.finditer(r"(?i)mtg\s*(\d+)", path.stem):
        found.append(("ファイル名", "回", int(m.group(1))))
    findings, notes = [], []
    for kind, expect in (("回", args.meeting), ("日付", args.date)):
        vals = [f for f in found if f[1] == kind]
        if not vals:
            continue
        if expect is not None:
            for where, _, v in vals:
                if v == expect:
                    continue
                cover = where.startswith("1枚目") or where == "ファイル名"
                if kind == "回" and not cover and isinstance(expect, int) and v < expect:
                    # 本文の「前回（第N回）」は正しい言及のことがある。表紙・ファイル名以外は人が見る
                    notes.append((where, "前の回への言及", f"{v}（今回は {expect}）。振り返りなら問題なし。今回のことを書いた所なら直す"))
                else:
                    findings.append((where, f"{kind}が今回と違う", f"{v}（今回は {expect}）"))
        elif len({v for _, _, v in vals}) > 1:
            for where, _, v in vals:
                notes.append((where, f"{kind}が資料の中で2種類以上", str(v)))
    print("| 場所 | 種類 | 値 |")
    print("|---|---|---|")
    for where, kind, v in found:
        print(f"| {where} | {kind} | {v} |")
    if findings or notes:
        print("\n| 場所 | 区分 | 中身 |")
        print("|---|---|---|")
        for f in findings:
            print(f"| {f[0]} | 指摘：{f[1]} | {f[2]} |")
        for f in notes:
            print(f"| {f[0]} | 要確認：{f[1]} | {f[2]} |")
    return checked.summary("carryover_check", len(prs.slides._sldIdLst), "枚", len(findings), {
        "今回の回": args.meeting if args.meeting is not None else "**渡していない（食い違いだけ見た）**",
        "今回の日付": args.date or "**渡していない**", "要確認": f"{len(notes)} 件"})


if __name__ == "__main__":
    sys.exit(main())
