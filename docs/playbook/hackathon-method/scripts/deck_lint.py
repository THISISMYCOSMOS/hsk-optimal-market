"""Flag AI-default design patterns in a .pptx before it goes on stage.

Usage: python deck_lint.py deck.pptx [--max-round N]
Exit code 1 when anything is flagged. Needs python-pptx.

The list follows the "don't" sections of design-diversity packs
(rounded equal cards, gradients, shadows, circled-number badges,
centered body text, tiny text) plus text ornaments.
"""
import re
import sys
from collections import Counter, defaultdict

from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu

ORNAMENT = re.compile(r"[①-⑳❶-❿←-⇿➡⬅-⬇✅✨▶◀]")
BADGE = re.compile(r"^\s*0?\d{1,2}\s*$")


def lint(path, max_round=0):
    prs = Presentation(path)
    problems = 0
    for no, slide in enumerate(prs.slides, 1):
        found = Counter()
        notes = []
        rows = defaultdict(list)
        bg = slide._element.xml.split("<p:spTree")[0]
        if "gradFill" in bg:
            found["배경 그라데이션"] += 1
        for sh in slide.shapes:
            x = sh._element.xml
            if 'prst="roundRect"' in x:
                found["둥근 사각형"] += 1
            if "outerShdw" in x:
                found["그림자"] += 1
            if "gradFill" in x and sh.shape_type != 13:
                found["도형 그라데이션"] += 1
            if sh.shape_type == 1 and sh.width and sh.height:
                rows[(round(Emu(sh.top).inches, 1), round(Emu(sh.width).inches, 1), round(Emu(sh.height).inches, 1))].append(sh)
            if not sh.has_text_frame:
                continue
            text = sh.text_frame.text
            for ch in set(ORNAMENT.findall(text)):
                notes.append(f"장식 문자 {ch!r}: {text.strip()[:30]}")
            # a filled shape holding only a number is a badge; a bare page number is not
            if BADGE.match(text) and sh.shape_type == 1 and "solidFill" in x and Emu(sh.width).inches < 0.8:
                found["번호 배지"] += 1
            for p in sh.text_frame.paragraphs:
                body = "".join(r.text for r in p.runs).strip()
                if p.alignment == PP_ALIGN.CENTER and len(body) > 40:
                    notes.append(f"가운데 정렬 본문: {body[:30]}")
                for r in p.runs:
                    if r.font.size and r.font.size.pt < 7.5 and r.text.strip():
                        notes.append(f"7.5pt 미만 글자: {r.text.strip()[:20]}")
                        break
        for (_, w, _), shapes in rows.items():
            if len(shapes) in (3, 4) and w > 1.5:
                found[f"같은 크기 카드 {len(shapes)}개 한 줄"] += 1
        if found.get("둥근 사각형", 0) <= max_round:
            found.pop("둥근 사각형", None)
        if found or notes:
            problems += 1
            items = [f"{k} {v}" for k, v in found.items()] + notes
            print(f"{no}장: " + " / ".join(items))
    if not problems:
        print("걸린 항목 없음")
    return problems


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        sys.exit(__doc__)
    limit = 0
    if "--max-round" in args:
        i = args.index("--max-round")
        limit = int(args[i + 1])
        del args[i:i + 2]
    sys.exit(1 if lint(args[0], limit) else 0)
