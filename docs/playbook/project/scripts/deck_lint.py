"""Flag AI-default design patterns in a .pptx before it goes on stage.

Usage: python deck_lint.py deck.pptx [--max-round N]
  --max-round N  allow up to N rounded shapes per slide before flagging them
Exit code: 0 clean, 1 something flagged, 2 bad arguments or unreadable file.
Needs python-pptx.

Checks follow the "don't" sections of design-diversity packs: rounded
shapes, gradients, shadows, circled-number and arrow ornaments, emoji,
filled number badges, rows of three or more same-size cards, centered body
text and text under 7.5pt. Formatting inherited from layouts or masters is
not resolved, except that a master or layout gradient background is reported.
"""
import re
import sys
from collections import Counter, defaultdict

ORNAMENT = re.compile(
    "[①-⑳❶-➓←-⇿➡⬅-⬇"
    "✅✔✖✨▶◀\U0001F300-\U0001FAFF]"
)
BADGE = re.compile(r"^\s*0?\d{1,2}\s*$")
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def walk(shapes):
    for sh in shapes:
        if sh.shape_type == 6:  # group
            yield from walk(sh.shapes)
        else:
            yield sh


def paragraphs(sh):
    if sh.has_text_frame:
        yield from sh.text_frame.paragraphs
    if getattr(sh, "has_table", False) and sh.has_table:
        for row in sh.table.rows:
            for cell in row.cells:
                yield from cell.text_frame.paragraphs


def bg_gradient(part_element):
    bg = part_element.find(f".//{P}cSld/{P}bg")
    return bg is not None and bg.find(f".//{A}gradFill") is not None


def lint(prs, max_round):
    flagged = 0
    for no, slide in enumerate(prs.slides, 1):
        found = Counter()
        notes = []
        rows = defaultdict(list)
        if bg_gradient(slide._element):
            found["배경 그라데이션"] += 1
        elif bg_gradient(slide.slide_layout._element) or bg_gradient(slide.slide_layout.slide_master._element):
            found["배경 그라데이션(레이아웃·마스터)"] += 1
        for sh in walk(slide.shapes):
            el = sh._element
            geom = el.find(f".//{A}prstGeom")
            prst = geom.get("prst", "") if geom is not None else ""
            sppr = el.find(f".//{P}spPr")
            if "round" in prst.lower():
                found["둥근 도형"] += 1
            if el.find(f".//{A}outerShdw") is not None:
                found["그림자"] += 1
            if sppr is not None and sppr.find(f"{A}gradFill") is not None:
                found["도형 그라데이션"] += 1
            shape_fill = sppr is not None and (sppr.find(f"{A}solidFill") is not None or el.find(f".//{P}style/{A}fillRef") is not None)
            text = sh.text_frame.text if sh.has_text_frame else ""
            if sh.shape_type in (1, 17) and sh.width and sh.height:
                w, h = sh.width / 914400, sh.height / 914400
                if w > 1.5 and h > 0.8:
                    rows[(round(sh.top / 914400, 1), round(w, 1), round(h, 1))].append(sh)
            if BADGE.match(text) and shape_fill and prst and sh.width / 914400 < 0.8:
                found["번호 배지"] += 1
            for p in paragraphs(sh):
                body = "".join(r.text for r in p.runs).strip()
                ppr = p._p.pPr
                if ppr is not None and ppr.get("algn") == "ctr" and len(body) > 40:
                    notes.append(f"가운데 정렬 본문: {body[:30]}")
                for ch in sorted(set(ORNAMENT.findall(body))):
                    notes.append(f"장식 문자 {ch!r}: {body[:30]}")
                for r in p.runs:
                    if r.font.size and r.font.size.pt < 7.5 and r.text.strip():
                        notes.append(f"7.5pt 미만 글자: {r.text.strip()[:20]}")
                        break
        for shapes in rows.values():
            if len(shapes) >= 3:
                found[f"같은 크기 카드 {len(shapes)}개 한 줄"] += 1
        if found.get("둥근 도형", 0) <= max_round:
            found.pop("둥근 도형", None)
        if found or notes:
            flagged += 1
            print(f"{no}장: " + " / ".join([f"{k} {v}" for k, v in found.items()] + notes))
    print(f"걸린 장 {flagged} / {len(prs.slides)}")
    return flagged


def main(argv):
    max_round = 0
    if "--max-round" in argv:
        i = argv.index("--max-round")
        try:
            max_round = int(argv[i + 1])
        except (IndexError, ValueError):
            print(__doc__)
            return 2
        del argv[i:i + 2]
    if len(argv) != 1:
        print(__doc__)
        return 2
    try:
        from pptx import Presentation
        prs = Presentation(argv[0])
    except ImportError:
        print("python-pptx가 필요합니다: pip install python-pptx")
        return 2
    except Exception as exc:  # missing or corrupt file
        print(f"파일을 열 수 없습니다: {argv[0]} ({exc})")
        return 2
    return 1 if lint(prs, max_round) else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
