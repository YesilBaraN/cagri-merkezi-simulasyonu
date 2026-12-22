"""Sunumun konuşmacı notlarından kişi kişi konuşma metni (sunum/Konusma_Metni.docx) üretir.

Metin doğrudan sunum dosyasının notlarından okunur; sunum değişince build_pptx.py'den sonra
bu betiği yeniden çalıştırmak yeterlidir.
"""
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Pt, RGBColor, Cm
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import model as M  # noqa: E402

PPTX = M.SUNUM / "Cagri_Merkezi_Simulasyonu_Sunum.pptx"
OUT = M.SUNUM / "Konusma_Metni.docx"
NAVY = RGBColor(0x1C, 0x3A, 0x6B)
GRAY = RGBColor(0x5B, 0x67, 0x70)
NAMES = {"Baran": "Baran Yeşilyurt", "Ertuğrul": "Ertuğrul Kabaoğlu"}


def sec(t):
    m, s = t.split(":")
    return int(m) * 60 + int(s)


def mmss(x):
    return f"{x // 60}:{x % 60:02d}"


# ---------------------------------------------------------------- sunumdan oku
slides = []
for i, s in enumerate(Presentation(PPTX).slides, 1):
    texts = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame]
    who = next(t for t in texts if t.startswith("Anlatan: ")).split(": ", 1)[1]
    title = texts[0] if not texts[0].startswith("Anlatan") else "Kapak"
    note = s.notes_slide.notes_text_frame.text
    m = re.match(r"SÜRE (\d+:\d\d)\.\s*", note)
    slides.append(dict(no=i, who=who, title=title, sure=m.group(1), text=note[m.end():].strip()))

people = list(dict.fromkeys(x["who"] for x in slides))
total = sum(sec(x["sure"]) for x in slides)

# ---------------------------------------------------------------- belge
doc = Document()
sec0 = doc.sections[0]
sec0.left_margin = sec0.right_margin = Cm(2.2)
sec0.top_margin = sec0.bottom_margin = Cm(2)
st = doc.styles["Normal"]
st.font.name = "Calibri"
st.font.size = Pt(14)
st.paragraph_format.space_after = Pt(6)
st.paragraph_format.line_spacing = 1.25


def para(txt="", size=14, bold=False, color=None, after=6, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    r = p.add_run(txt)
    r.font.size, r.bold, r.italic = Pt(size), bold, italic
    if color is not None:
        r.font.color.rgb = color
    return p


para("Çağrı Merkezi Simülasyonu – Konuşma Metni", 22, True, NAVY, 4)
para(f"{len(slides)} slayt · toplam ≈ {mmss(total)}", 13, color=GRAY, after=12)

t = doc.add_table(rows=1, cols=3)
t.style = "Light Grid Accent 1"
for c, h in zip(t.rows[0].cells, ("Konuşmacı", "Slaytlar", "Süre")):
    c.text = h
for who in people:
    mine = [x for x in slides if x["who"] == who]
    row = t.add_row().cells
    row[0].text = NAMES.get(who, who)
    row[1].text = f"{mine[0]['no']}–{mine[-1]['no']}"
    row[2].text = "≈ " + mmss(sum(sec(x["sure"]) for x in mine))
for row in t.rows:
    for c in row.cells:
        for p in c.paragraphs:
            for r in p.runs:
                r.font.size = Pt(13)
para(after=4)
para("Her slaytta önce kalın başlığı, sonra metni okuyun. Metin slayttaki cümlelerle aynı sırada ilerler; "
     "sayılar slaytta da yazılıdır. Süreler hedeftir, birkaç saniye sapma sorun değildir.", 12, color=GRAY, italic=True)

for who in people:
    mine = [x for x in slides if x["who"] == who]
    p = para()
    p.runs[0].add_break(WD_BREAK.PAGE)
    para(f"{NAMES.get(who, who)} – slayt {mine[0]['no']}–{mine[-1]['no']} "
         f"(≈ {mmss(sum(sec(x['sure']) for x in mine))})", 18, True, NAVY, 10)
    for x in mine:
        para(f"Slayt {x['no']} · {x['title']}  ({x['sure']})", 15, True, NAVY, 4)
        para(x["text"], 14, after=14)
    nxt = [y for y in slides if y["no"] == mine[-1]["no"] + 1]
    if nxt:
        para(f"→ Söz {nxt[0]['who']}'a geçer.", 12, italic=True, color=GRAY)

doc.save(OUT)
print("kaydedildi:", OUT, "slayt:", len(slides), "toplam:", mmss(total))
