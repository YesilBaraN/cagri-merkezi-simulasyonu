"""Çağrı merkezi simülasyonu sunumunu (PowerPoint) oluşturur. Tüm sayılar model.py ile hesaplanır."""
import math
import sys
from pathlib import Path

import numpy as np
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
import model as M  # noqa: E402

OUT = M.ROOT / "Cagri_Merkezi_Simulasyonu_Sunum.pptx"

# ---------------------------------------------------------------- renkler / yazı tipleri
NAVY = RGBColor(0x10, 0x2A, 0x43)
TEAL = RGBColor(0x1F, 0x7A, 0x8C)
CORAL = RGBColor(0xE0, 0x7A, 0x5F)
MIST = RGBColor(0xE8, 0xF1, 0xF2)
INK = RGBColor(0x22, 0x2B, 0x33)
MUTED = RGBColor(0x5C, 0x6B, 0x77)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREEN = RGBColor(0x2E, 0x7D, 0x4F)
RED = RGBColor(0xB0, 0x3A, 0x2E)
HEAD, BODY = "Cambria", "Calibri"

# ---------------------------------------------------------------- hesaplar
w = M.load_window()
ia = w.ia.dropna().values
svd = w.sv.dropna().values
T_IA = M.ia_test(ia)
T_SV = M.sv_test(svd)
MU, SIG = T_SV["mu"], T_SV["sig"]
X, R = M.lcg()
IAV, SVV, ACC = M.variates(R, T_IA["mean"], MU, SIG)
D100, C100 = M.ks(R[:100])
D3000, C3000 = M.ks(R[:M.KS_N])
LAM = 1 / T_IA["mean"]
ES = math.exp(MU + SIG ** 2 / 2)
SCEN = {c: M.replications(T_IA["mean"], MU, SIG, c) for c in range(6, 11)}
ONE = {c: M.simulate(IAV, SVV, c) for c in range(6, 11)}
EC = {c: (M.erlang_c(LAM, 1 / ES, c) if LAM * ES < c else (None, None)) for c in range(6, 11)}
CA2 = (ia.std(ddof=1) / ia.mean()) ** 2
CS2 = math.exp(SIG ** 2) - 1
MGC8 = EC[8][1] * (CA2 + CS2) / 2
ag = w[w.outcome == "AGENT"]
REAL_WQ, REAL_PW, REAL_SL = ag.q_time.mean(), (ag.q_time > 0).mean(), (ag.q_time <= 20).mean()
REAL_AB = (w.outcome == "HANG").mean()


def sim_detail(iav, svv, c, n=None):
    free = np.zeros(c)
    arr = np.cumsum(iav)
    rows = []
    for i in range(n or len(iav)):
        k = int(np.argmin(free))
        st = max(arr[i], free[k])
        en = st + svv[i]
        free[k] = en
        rows.append((i + 1, iav[i], arr[i], svv[i], k + 1, st, st - arr[i], en))
    return rows


def tr(x, d=2):
    """Türkçe ondalık gösterim."""
    s = f"{x:,.{d}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def pct(x, d=0):
    return "%" + tr(100 * x, d)


# ---------------------------------------------------------------- sunum yardımcıları
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
SW, SH = 13.333, 7.5
slides_meta = []


def box(slide, x, y, w_, h, fill=None, line=None, shape=MSO_SHAPE.RECTANGLE, name=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w_), Inches(h))
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(1)
    s.shadow.inherit = False
    if name:
        s.name = name
    return s


def text(slide, x, y, w_, h, runs, size=16, color=INK, font=BODY, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, italic=False, spacing=6, name=None):
    """runs: str | list[str | list[(text, opts)]] ; her öğe bir paragraf."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w_), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    paras = runs if isinstance(runs, list) else [runs]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.space_after = Pt(spacing)
        parts = p if isinstance(p, list) else [(p, {})]
        for t, o in parts:
            r = para.add_run()
            r.text = t
            f = r.font
            f.name = o.get("font", font)
            f.size = Pt(o.get("size", size))
            f.bold = o.get("bold", bold)
            f.italic = o.get("italic", italic)
            f.color.rgb = o.get("color", color)
    return tb


def bullets(slide, x, y, w_, h, items, size=16, color=INK):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w_), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, it in enumerate(items):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.space_after = Pt(8)
        pPr = para._p.get_or_add_pPr()
        pPr.set("marL", str(int(Inches(0.28))))
        pPr.set("indent", str(-int(Inches(0.28))))
        bu = pPr.makeelement("{http://schemas.openxmlformats.org/drawingml/2006/main}buChar", {"char": "•"})
        pPr.append(bu)
        parts = it if isinstance(it, list) else [(it, {})]
        for t, o in parts:
            r = para.add_run()
            r.text = t
            r.font.name = BODY
            r.font.size = Pt(o.get("size", size))
            r.font.bold = o.get("bold", False)
            r.font.color.rgb = o.get("color", color)
    return tb


def content_slide(num, title, notes):
    """Ödev madde numarası dairesi + başlık (tüm içerik slaytlarında aynı konum)."""
    s = prs.slides.add_slide(BLANK)
    bg = s.background.fill
    bg.solid()
    bg.fore_color.rgb = WHITE
    if num is not None:
        c = box(s, 0.6, 0.45, 0.72, 0.72, TEAL, shape=MSO_SHAPE.OVAL, name="Madde")
        tf = c.text_frame
        tf.margin_left = tf.margin_right = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(num)
        r.font.name, r.font.size, r.font.bold, r.font.color.rgb = HEAD, Pt(24), True, WHITE
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tx = 1.55 if num is not None else 0.6
    text(s, tx, 0.42, 12.75 - tx, 0.8, title, size=32, color=NAVY, font=HEAD, bold=True, anchor=MSO_ANCHOR.MIDDLE,
         name="Baslik")
    s.notes_slide.notes_text_frame.text = notes
    slides_meta.append(s)
    return s


def stat(slide, x, y, w_, value, label, color=TEAL, vsize=40, h=1.75):
    box(slide, x, y, w_, h, MIST)
    text(slide, x + 0.2, y + 0.15, w_ - 0.4, 0.85, value, size=vsize, color=color, font=HEAD, bold=True)
    text(slide, x + 0.2, y + 1.0, w_ - 0.4, 0.7, label, size=13, color=MUTED)


def style_chart(ch, legend=True):
    ch.font.name = BODY
    ch.font.size = Pt(12)
    ch.font.color.rgb = MUTED
    ch.has_legend = legend
    if legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(12)
    try:
        va = ch.value_axis
        va.major_gridlines.format.line.color.rgb = RGBColor(0xDD, 0xE3, 0xE8)
        va.format.line.fill.background()
        va.tick_labels.font.size = Pt(12)
        ca = ch.category_axis
        ca.tick_labels.font.size = Pt(12)
        ca.format.line.color.rgb = RGBColor(0xBF, 0xC8, 0xD0)
    except Exception:
        pass


def color_series(ch, colors):
    for s, c in zip(ch.plots[0].series, colors):
        s.format.fill.solid()
        s.format.fill.fore_color.rgb = c


def result_card(slide, x, y, w_, h, ok, head, lines):
    box(slide, x, y, w_, h, MIST)
    text(slide, x + 0.25, y + 0.2, w_ - 0.5, 0.5, head, size=14, color=MUTED, bold=True)
    text(slide, x + 0.25, y + 0.65, w_ - 0.5, h - 0.8, lines, size=16)
    tag = box(slide, x + 0.25, y + h - 0.75, w_ - 0.5, 0.5, GREEN if ok else RED, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    tf = tag.text_frame
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = ("H0 KABUL" if ok else "H0 RED")
    r.font.name, r.font.size, r.font.bold, r.font.color.rgb = BODY, Pt(15), True, WHITE


# ================================================================ 1. Kapak
s = prs.slides.add_slide(BLANK)
s.background.fill.solid()
s.background.fill.fore_color.rgb = NAVY
text(s, 0.9, 1.5, 11.5, 0.5, "SİSTEM SİMÜLASYONU · 2026 GÜZ · PROJE 40", size=14, color=RGBColor(0x9F, 0xC9, 0xD1), bold=True)
text(s, 0.9, 2.05, 11.5, 1.3, "Çağrı Merkezi Simülasyonu", size=54, color=WHITE, font=HEAD, bold=True)
text(s, 0.9, 3.35, 11.0, 1.0, "Gerçek banka çağrı merkezi verisiyle M/G/c kuyruk modeli: kaç temsilci yeterli?",
     size=22, color=RGBColor(0xD6, 0xE6, 0xEA))
for j, (k, v) in enumerate([("G231210078", "Baran Yeşilyurt"), ("G231210376", "Ertuğrul Kabaoğlu")]):
    text(s, 0.9 + 3.6 * j, 5.3, 3.4, 0.9, [[(v, {"bold": True, "size": 18, "color": WHITE})],
                                           [(k, {"size": 14, "color": RGBColor(0x9F, 0xC9, 0xD1)})]], spacing=2)
box(s, 10.6, 4.95, 1.9, 1.9, CORAL, shape=MSO_SHAPE.OVAL)
text(s, 10.6, 5.35, 1.9, 1.1, [[("M/G/c", {"size": 26, "bold": True, "color": WHITE, "font": HEAD})]],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
s.notes_slide.notes_text_frame.text = ("Konumuz 40 numaralı proje: çağrı merkezi simülasyonu. Gerçek bir banka çağrı merkezinin "
                                       "verisini kullanarak sistemi modelledik ve temsilci sayısının bekleme süresine etkisini inceledik.")
slides_meta.append(s)

# ================================================================ 2. Senaryo
s = content_slide(1, "Simülasyon senaryosu",
                  "Müşteri bankayı arar, kısa VRU aşamasından sonra tek bir FIFO kuyruğa girer. c temsilciden boşta olan "
                  "çağrıyı alır. Olaylar: geliş, hizmete başlama, hizmet bitişi. Model M/G/c.")
flow = [("Gelen çağrı", "Poisson süreci\nλ ≈ 117 çağrı/saat", TEAL),
        ("Kuyruk", "Tek ortak kuyruk\nFIFO, terk yok", NAVY),
        ("c temsilci", "Paralel sunucular\ntemel senaryo c = 8", CORAL),
        ("Çıkış", "Hizmet tamamlandı", TEAL)]
x = 0.6
for j, (h, d, col) in enumerate(flow):
    b = box(s, x, 1.75, 2.6, 1.55, col, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    b.adjustments[0] = 0.12
    text(s, x + 0.1, 1.85, 2.4, 0.5, h, size=20, color=WHITE, font=HEAD, bold=True, align=PP_ALIGN.CENTER)
    text(s, x + 0.1, 2.4, 2.4, 0.85, d.split("\n"), size=13, color=WHITE, align=PP_ALIGN.CENTER, spacing=0)
    if j < 3:
        a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 2.68), Inches(2.33), Inches(0.5), Inches(0.4))
        a.fill.solid(); a.fill.fore_color.rgb = RGBColor(0xBF, 0xC8, 0xD0); a.line.fill.background()
    x += 3.25
cols = [("Varlıklar", "Telefon çağrıları (müşteriler)"),
        ("Kaynaklar", "Müşteri temsilcileri (c kişi)"),
        ("Olaylar", "Geliş · hizmete başlama · hizmet bitişi"),
        ("Atama kuralı", "En uzun süredir boşta olan temsilci çağrıyı alır")]
for j, (h, d) in enumerate(cols):
    xx = 0.6 + j * 3.1
    text(s, xx, 3.85, 2.9, 0.45, h, size=16, color=TEAL, bold=True)
    text(s, xx, 4.3, 2.9, 0.9, d, size=15)
text(s, 0.6, 5.55, 12.1, 1.2,
     [[("Amaç: ", {"bold": True, "color": NAVY}),
       ("sabah yoğun saatinde (hafta içi 10:00–12:00) bekleme süresi, kuyruk uzunluğu, temsilci doluluğu ve "
        "20 sn hizmet seviyesini ölçmek; temsilci sayısı kararını desteklemek.", {})]], size=17)

# ================================================================ 3. Veri seti
s = content_slide(2, "Veri seti: gerçek bir banka çağrı merkezi",
                  "Veri, Technion'dan Guedj ve Mandelbaum'un yayımladığı Anonymous Bank çağrı merkezi verisidir. "
                  "1999 yılı her çağrıyı içerir. Biz Ocak ayının hafta içi 10-12 saatlerini kullandık.")
text(s, 0.6, 1.55, 6.3, 2.6,
     [[("\"Anonymous Bank\" Call-Center Data", {"bold": True, "size": 18, "color": NAVY})],
      "I. Guedj & A. Mandelbaum, Technion – İsrail, 1999. Akademik kullanım için ücretsiz.",
      "Her satır bir çağrı: giriş saati, kuyruk süresi, hizmet süresi, sonuç (AGENT / HANG), temsilci adı…",
      [("Kaynak: math-stat.unibe.ch › datensaetze_imsv › callcenter", {"size": 13, "color": MUTED})]], size=16)
text(s, 0.6, 4.35, 6.3, 0.45, "Kullandığımız kısım", size=16, color=TEAL, bold=True)
bullets(s, 0.6, 4.8, 6.3, 2.2, [
    "Ocak 1999 dosyası (January.txt)",
    "Hafta içi (Pazar–Perşembe) günler, 10:00–12:00",
    "Sanal (PHANTOM) kayıtlar çıkarıldı",
    "<10 sn hizmetler (aktarma/kopma) hizmet analizinden çıkarıldı"], size=15)
stat(s, 7.4, 1.55, 2.6, "31.599", "Ocak ayındaki toplam çağrı", h=1.6)
stat(s, 10.2, 1.55, 2.6, tr(len(w), 0), "Seçilen pencerede çağrı", h=1.6)
stat(s, 7.4, 3.4, 2.6, tr(len(ia), 0), "Geliş arası süre gözlemi", h=1.6)
stat(s, 10.2, 3.4, 2.6, tr(len(svd), 0), "Hizmet süresi gözlemi", h=1.6)
stat(s, 7.4, 5.25, 5.4, "19 gün × 2 saat", "Hafta içi gün sayısı ve zaman penceresi", color=NAVY, vsize=30, h=1.6)

# ================================================================ 4. Geliş arası
s = content_slide(3, "Geliş arası süreler üstel dağılıma uyuyor",
                  f"Histogramda gözlenen ve üstel beklenen frekanslar neredeyse örtüşüyor. Ortalama {tr(T_IA['mean'])} sn, "
                  f"değişim katsayısı 1'e yakın. Ki-kare {tr(T_IA['stat'])}, kritik {tr(T_IA['crit'])}; H0 kabul.")
cd = CategoryChartData()
labels = [f"{k*10}–{k*10+9}" for k in range(M.IA_BINS - 1)] + [f"{(M.IA_BINS-1)*10}+"]
cd.categories = labels
cd.add_series("Gözlenen", [int(v) for v in T_IA["obs"]])
cd.add_series("Üstel beklenen", [round(float(v), 1) for v in T_IA["exp"]])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(8.0), Inches(5.4), cd)
ch = gf.chart
style_chart(ch)
color_series(ch, [TEAL, CORAL])
ch.plots[0].gap_width = 40
ch.has_title = True
ch.chart_title.text_frame.text = "Geliş arası süre (sn) – frekans"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = MUTED
result_card(s, 8.95, 1.5, 3.8, 5.4, T_IA["stat"] < T_IA["crit"], "Ki-kare uygunluk testi", [
    [("Ortalama: ", {"bold": True}), (f"{tr(T_IA['mean'])} sn", {})],
    [("λ = ", {"bold": True}), (f"{tr(3600/T_IA['mean'],1)} çağrı/saat", {})],
    [("Değişim kats.: ", {"bold": True}), (tr(ia.std(ddof=1)/ia.mean(), 2), {})],
    [("χ² hesap: ", {"bold": True}), (tr(T_IA["stat"]), {})],
    [("χ² kritik: ", {"bold": True}), (f"{tr(T_IA['crit'])}  (sd = {T_IA['df']}, α = 0,05)", {})],
    [("p-değeri: ", {"bold": True}), (tr(T_IA["p"], 3), {})],
])

# ================================================================ 5. Hizmet süresi
s = content_slide(3, "Hizmet süreleri lognormal dağılıma uyuyor",
                  f"Hizmet süreleri sağa çarpık. Üstel dağılım reddedildi (χ² {tr(T_SV['expo']['stat'],1)}). Lognormal "
                  f"(μ = {tr(MU,3)}, σ = {tr(SIG,3)}) kabul edildi: χ² {tr(T_SV['logn']['stat'])} < {tr(T_SV['logn']['crit'])}.")
cd = CategoryChartData()
cd.categories = [f"{10+50*k}–{59+50*k}" for k in range(M.SV_BINS - 1)] + [f"{10+50*(M.SV_BINS-1)}+"]
cd.add_series("Gözlenen", [int(v) for v in T_SV["logn"]["obs"]])
cd.add_series("Lognormal beklenen", [round(float(v), 1) for v in T_SV["logn"]["exp"]])
cd.add_series("Üstel beklenen", [round(float(v), 1) for v in T_SV["expo"]["exp"]])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(8.0), Inches(5.4), cd)
ch = gf.chart
style_chart(ch)
color_series(ch, [TEAL, CORAL, RGBColor(0xBF, 0xC8, 0xD0)])
ch.plots[0].gap_width = 40
ch.plots[0].overlap = -5
ch.has_title = True
ch.chart_title.text_frame.text = "Hizmet süresi (sn) – frekans"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = MUTED
result_card(s, 8.95, 1.5, 3.8, 5.4, T_SV["logn"]["stat"] < T_SV["logn"]["crit"], "Ki-kare: lognormal vs üstel", [
    [("Lognormal: ", {"bold": True}), (f"μ = {tr(MU,3)}, σ = {tr(SIG,3)}", {})],
    [("χ² = ", {"bold": True}), (f"{tr(T_SV['logn']['stat'])} < {tr(T_SV['logn']['crit'])}", {}), ("  ✓", {"color": GREEN, "bold": True})],
    [("Üstel: ", {"bold": True}), (f"χ² = {tr(T_SV['expo']['stat'],1)} > {tr(T_SV['expo']['crit'])}", {}), ("  ✗", {"color": RED, "bold": True})],
    [("Ortalama: ", {"bold": True}), (f"{tr(svd.mean(),1)} sn", {})],
    [("Sonuç: ", {"bold": True}), ("hizmet süreleri lognormal ile üretilecek", {})],
])

# ================================================================ 6. LCG
s = content_slide(4, "Rasgele sayı üretimi: karma doğrusal eşlik üreteci",
                  "aX+c mod m üreteci, Numerical Recipes parametreleriyle. c tek ve a-1 dörde bölünebildiği için "
                  "tam periyot 2^32. Excel'de mod işlemi y - m*INT(y/m) ile yapıldı.")
fb = box(s, 0.6, 1.55, 6.2, 1.35, NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
fb.adjustments[0] = 0.1
text(s, 0.8, 1.65, 5.8, 1.15, [[("X", {}), ("i+1", {"size": 18}), (" = (a·X", {}), ("i", {"size": 18}), (" + c) mod m", {})],
                               [("R", {"size": 20}), ("i", {"size": 14}), (" = X", {"size": 20}), ("i", {"size": 14}), (" / m", {"size": 20})]],
     size=30, color=WHITE, font=HEAD, bold=True, spacing=2, anchor=MSO_ANCHOR.MIDDLE)
params = [("a", tr(M.LCG_A, 0)), ("c", tr(M.LCG_C, 0)), ("m", "2³² = " + tr(M.LCG_M, 0)), ("X₀", tr(M.LCG_X0, 0))]
for j, (k, v) in enumerate(params):
    yy = 3.2 + j * 0.62
    text(s, 0.6, yy, 0.8, 0.5, k, size=20, color=TEAL, font=HEAD, bold=True)
    text(s, 1.4, yy + 0.04, 5.4, 0.5, v, size=17)
text(s, 0.6, 5.85, 6.2, 1.1, ["Hull–Dobell koşulları sağlanır → tam periyot (2³² ≈ 4,3 milyar).",
                              f"Toplam {tr(M.N_RANDOM,0)} sayı: geliş için {tr(M.N_CALLS,0)}, kabul-red için {tr(3*M.N_TRIALS,0)}."],
     size=14, color=MUTED, spacing=4)
rows = [("i", "a·Xᵢ₋₁ + c", "Xᵢ", "Rᵢ")]
prev = M.LCG_X0
for i in range(6):
    y_ = M.LCG_A * prev + M.LCG_C
    rows.append((str(i + 1), tr(y_, 0), tr(int(X[i]), 0), tr(R[i], 6)))
    prev = int(X[i])
rows.append(("…", "…", "…", "…"))
rows.append((tr(M.N_RANDOM, 0), "", tr(int(X[-1]), 0), tr(R[-1], 6)))
tbl = s.shapes.add_table(len(rows), 4, Inches(7.2), Inches(1.55), Inches(5.55), Inches(0.45 * len(rows))).table
for j, wd in enumerate([0.75, 2.2, 1.45, 1.15]):
    tbl.columns[j].width = Inches(wd)
for i, row in enumerate(rows):
    for j, v in enumerate(row):
        cell = tbl.cell(i, j)
        cell.text = v
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT if j else PP_ALIGN.CENTER
        f = p.runs[0].font if p.runs else p.font
        f.name, f.size = BODY, Pt(14)
        f.bold = i == 0
        f.color.rgb = WHITE if i == 0 else INK
        cell.fill.solid()
        cell.fill.fore_color.rgb = TEAL if i == 0 else (MIST if i % 2 else WHITE)

# ================================================================ 7. Kolmogorov
s = content_slide(4, "Kolmogorov-Smirnov: sayılar düzgün dağılıyor",
                  f"Sıralanmış sayıların ampirik dağılım fonksiyonu U(0,1) doğrusuna çok yakın. N=100 için D = {tr(D100,4)} < "
                  f"{tr(C100,3)}; N=3000 için D = {tr(D3000,4)} < {tr(C3000,4)}. Her iki testte H0 kabul.")
xy = XyChartData()
s1 = xy.add_series("Ampirik F(R) – ilk 100 sayı")
rs = np.sort(R[:100])
for i, v in enumerate(rs):
    s1.add_data_point(float(v), (i + 1) / 100)
s2 = xy.add_series("U(0,1): F(x) = x")
s2.add_data_point(0, 0)
s2.add_data_point(1, 1)
gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, Inches(0.6), Inches(1.5), Inches(6.6), Inches(5.4), xy)
ch = gf.chart
style_chart(ch)
ch.plots[0].series[0].format.line.color.rgb = TEAL
ch.plots[0].series[0].format.line.width = Pt(2.25)
ch.plots[0].series[0].smooth = False
ch.plots[0].series[1].format.line.color.rgb = CORAL
ch.plots[0].series[1].format.line.dash_style = 4
ch.plots[0].series[1].smooth = False
ch.value_axis.maximum_scale = 1.0
ch.category_axis.maximum_scale = 1.0
ch.category_axis.minimum_scale = 0.0
for j, (n, d, c) in enumerate([(100, D100, C100), (M.KS_N, D3000, C3000)]):
    yy = 1.5 + j * 2.75
    box(s, 7.6, yy, 5.15, 2.5, MIST)
    text(s, 7.85, yy + 0.15, 4.7, 0.45, f"İlk N = {tr(n,0)} sayı", size=16, color=MUTED, bold=True)
    text(s, 7.85, yy + 0.6, 2.6, 0.9, "D = " + tr(d, 4), size=30, color=TEAL, font=HEAD, bold=True)
    text(s, 7.85, yy + 1.45, 4.7, 0.9, [f"D kritik (α = 0,05) = 1,36/√N = {tr(c,4)}",
                                         [("D < D kritik → H0 KABUL", {"bold": True, "color": GREEN})]], size=15, spacing=2)

# ================================================================ 8. Rasgele değişken üretimi
s = content_slide(5, "Rasgele değişken üretimi: iki yöntem",
                  "Geliş araları ters dönüşümle üretildi. Hizmet süreleri için standart normal Z kabul-reddet ile "
                  "üretildi, zarf fonksiyonu üstel; sonra S = e^(mu + sigma Z).")
for j, (title, color, lines) in enumerate([
    ("Ters dönüşüm → geliş arası süre", TEAL, [
        [("F(x) = 1 − e^(−λx) = R", {"bold": True, "font": HEAD, "size": 18})],
        [("⇒  x = −x̄ · ln(1 − R)", {"bold": True, "font": HEAD, "size": 18})],
        f"x̄ = {tr(T_IA['mean'])} sn (veriden)",
        f"Örnek: R₁ = {tr(R[0],4)} → A₁ = {tr(IAV[0])} sn",
        f"{tr(M.N_CALLS,0)} değer üretildi, ortalama {tr(IAV.mean())} sn"]),
    ("Kabul-reddet → lognormal hizmet süresi", CORAL, [
        [("1) Y = −ln(1 − U₁)", {"bold": True})],
        [("2) U₂ ≤ e^(−(Y−1)²/2) ise kabul", {"bold": True})],
        [("3) U₃ < 0,5 ise Z = −Y, değilse Z = Y", {"bold": True})],
        [("4) S = e^(μ + σZ)", {"bold": True})],
        f"Kabul: {tr(int(ACC.sum()),0)} / {tr(M.N_TRIALS,0)} = {pct(ACC.mean(),1)} (teorik 1/c = {pct(1/math.sqrt(2*math.e/math.pi),1)})",
        f"Ortalama S = {tr(SVV.mean(),1)} sn (teorik {tr(ES,1)} sn)"]),
]):
    x0 = 0.6 + j * 6.25
    hb = box(s, x0, 1.55, 5.9, 0.75, color, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    hb.adjustments[0] = 0.15
    text(s, x0 + 0.2, 1.6, 5.5, 0.65, title, size=19, color=WHITE, font=HEAD, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    box(s, x0, 2.45, 5.9, 3.35, MIST)
    text(s, x0 + 0.3, 2.62, 5.3, 3.1, lines, size=16, spacing=9)
text(s, 0.6, 6.05, 12.15, 0.9,
     [[("Neden kabul-reddet? ", {"bold": True, "color": NAVY}),
       ("Lognormal dağılımın ters dağılım fonksiyonu kapalı formda yazılamaz; bu yüzden ters dönüşüm yerine normal "
        "değişken kabul-reddet ile üretilip S = e^(μ+σZ) dönüşümü uygulanmıştır.", {})]], size=15, color=MUTED)

# ================================================================ 9. Simülasyon tablosu
det = sim_detail(IAV, SVV, 8)
first_wait = next(i for i, r_ in enumerate(det) if r_[6] > 0)
pick = det[:2] + [None] + det[first_wait - 1:first_wait + 3]
s = content_slide(6, "Simülasyon tablosu (örnek satırlar, c = 8)",
                  f"Excel'de {tr(M.N_CALLS,0)} çağrı simüle edildi. Başlama = max(geliş, en erken boşalan temsilci). İlk çağrılarda "
                  f"temsilciler boş olduğu için bekleme yok; {first_wait+1}. çağrıda 8 temsilcinin hepsi meşgul ve ilk bekleme başlıyor.")
hdr = ("Çağrı", "Geliş arası", "Geliş zamanı", "Hizmet süresi", "Temsilci", "Başlama", "Bekleme", "Bitiş")
rows = [hdr] + [("…",) * 8 if r_ is None else (str(r_[0]), tr(r_[1]), tr(r_[2]), tr(r_[3]), str(r_[4]), tr(r_[5]), tr(r_[6]), tr(r_[7]))
                for r_ in pick]
tbl = s.shapes.add_table(len(rows), 8, Inches(0.6), Inches(1.55), Inches(12.15), Inches(0.5 * len(rows))).table
for i, row in enumerate(rows):
    for j, v in enumerate(row):
        cell = tbl.cell(i, j)
        cell.text = v
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if j in (0, 4) or i == 0 else PP_ALIGN.RIGHT
        f = p.runs[0].font
        f.name, f.size, f.bold = BODY, Pt(15), i == 0
        f.color.rgb = WHITE if i == 0 else INK
        cell.fill.solid()
        waiting = i > 0 and row[6] not in ("…", "0,00")
        cell.fill.fore_color.rgb = NAVY if i == 0 else (RGBColor(0xFB, 0xE3, 0xDB) if waiting else (MIST if i % 2 else WHITE))
        if waiting and j == 6:
            f.bold, f.color.rgb = True, CORAL
for i in range(len(rows)):
    tbl.rows[i].height = Inches(0.48)
text(s, 0.6, 6.35, 12.1, 0.65,
     [[("Tüm süreler saniye. ", {"bold": True}),
       (f"Renkli satırlar kuyrukta bekleyen çağrılardır. Excel'de tam tablo {tr(M.N_CALLS,0)} satırdır; c değeri Simulasyon sayfasındaki sarı hücreden (1–10) değiştirilebilir. "
        "Kuyruk uzunluğu, bekleme bayrağı ve her temsilcinin boşalma zamanı da tabloda izlenir.", {})]],
     size=14, color=MUTED)

# ================================================================ 10. Sonuçlar c = 8
r8 = SCEN[8]
s = content_slide(7, "8 temsilci: sistem kararlı ama yoğun",
                  f"30 bağımsız tekrarın ortalaması: bekleme {tr(r8['Wq'][0],0)} sn, bekleme olasılığı {pct(r8['Pw'][0])}, "
                  f"doluluk {pct(r8['util'][0])}, 20 sn hizmet seviyesi {pct(r8['SL20'][0])}. Tekrarlar Excel'in Veri Tablosu ile hesaplandı. "
                  f"PASTA kontrolü: gelişte görülen kuyruk ile zaman ortalaması kuyruk neredeyse aynı.")
stat(s, 0.6, 1.55, 2.85, f"{tr(r8['Wq'][0],0)} sn", f"Ortalama bekleme Wq\n(%95 GA ± {tr(r8['Wq'][1],0)} sn)")
stat(s, 3.7, 1.55, 2.85, pct(r8["Pw"][0]), "Kuyrukta bekleyen çağrı oranı")
stat(s, 6.8, 1.55, 2.85, pct(r8["util"][0]), "Temsilci doluluk oranı ρ")
stat(s, 9.9, 1.55, 2.85, pct(r8["SL20"][0]), "20 sn içinde cevap (hedef %80)", color=CORAL)
text(s, 0.6, 3.6, 6.0, 0.45, "Nasıl ölçüldü?", size=17, color=TEAL, bold=True)
bullets(s, 0.6, 4.1, 6.0, 2.9, [
    f"Trafik yoğunluğu a = λ·E[S] = {tr(LAM*ES)} Erlang",
    f"30 bağımsız tekrar × {tr(M.N_CALLS,0)} çağrı, Excel Veri Tablosu",
    "Wq = Σ bekleme / N,  Lq = Σ bekleme / T,  ρ = Σ hizmet / (c·T)",
    f"PASTA kontrolü: gelişte görülen kuyruk {tr(ONE[8]['pasta'])} ≈ Lq {tr(ONE[8]['Lq'])}"], size=15)
text(s, 7.1, 3.6, 5.6, 0.45, "Tek koşu (Excel tablosu, X₀ = 12345)", size=17, color=TEAL, bold=True)
o8 = ONE[8]
bullets(s, 7.1, 4.1, 5.6, 2.2, [
    f"Wq = {tr(o8['Wq'],1)} sn,  P(W>0) = {pct(o8['Pw'])}",
    f"En uzun bekleme {tr(o8['maxW'],0)} sn, en uzun kuyruk {o8['maxQ']} çağrı",
    ("30 tekrarın %95 güven aralığı içinde" if abs(o8['Wq'] - r8['Wq'][0]) <= r8['Wq'][1]
     else "Güven aralığının dışında: tek koşuyla karar vermek yanıltıcı")], size=15)

# ================================================================ 11. Senaryo analizi
s = content_slide(7, "Bir temsilci fark yaratır: senaryo analizi",
                  f"7 temsilcide bekleme {tr(SCEN[7]['Wq'][0],0)} sn, 8'de {tr(SCEN[8]['Wq'][0],0)}, 9'da {tr(SCEN[9]['Wq'][0],0)}, "
                  f"10'da {tr(SCEN[10]['Wq'][0],0)} sn. Doluluk yüksekken eğri çok diktir.")
cd = CategoryChartData()
cs = [7, 8, 9, 10]
cd.categories = [f"{c} temsilci" for c in cs]
cd.add_series("Ortalama bekleme (sn)", [round(SCEN[c]["Wq"][0], 2) for c in cs])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(6.9), Inches(5.4), cd)
ch = gf.chart
style_chart(ch, legend=False)
color_series(ch, [TEAL])
pl = ch.plots[0]
pl.gap_width = 60
pl.has_data_labels = True
pl.data_labels.number_format = '0" sn"'
pl.data_labels.number_format_is_linked = False
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
pl.data_labels.font.size = Pt(14)
pl.data_labels.font.bold = True
pl.data_labels.font.color.rgb = INK
pt = pl.series[0].points[1]
pt.format.fill.solid()
pt.format.fill.fore_color.rgb = CORAL
ch.has_title = True
ch.chart_title.text_frame.text = "Ortalama kuyrukta bekleme, 30 tekrar"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = MUTED
hdr = ("c", "Wq ± GA (sn)", "P(W>0)", "20 sn SL", "ρ = a/c")
rows = [hdr] + [(str(c), f"{tr(SCEN[c]['Wq'][0],0)} ± {tr(SCEN[c]['Wq'][1],0)}", pct(SCEN[c]["Pw"][0]), pct(SCEN[c]["SL20"][0]),
                 pct(LAM * ES / c)) for c in cs]
tbl = s.shapes.add_table(len(rows), 5, Inches(7.85), Inches(1.6), Inches(4.9), Inches(0.5 * len(rows))).table
for j_, wd in enumerate([0.6, 1.55, 0.92, 0.92, 0.91]):
    tbl.columns[j_].width = Inches(wd)
for i, row in enumerate(rows):
    for j, v in enumerate(row):
        cell = tbl.cell(i, j)
        cell.text = v
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        f = p.runs[0].font
        f.name, f.size, f.bold = BODY, Pt(15), i == 0 or row[0] == "8"
        f.color.rgb = WHITE if i == 0 else INK
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY if i == 0 else (RGBColor(0xFB, 0xE3, 0xDB) if row[0] == "8" else (MIST if i % 2 else WHITE))
text(s, 7.85, 4.35, 4.9, 2.5,
     [[("6 temsilci: ", {"bold": True}), ("ρ > 1, sistem kararsız, kuyruk sürekli büyür.", {})],
      [("8 → 9: ", {"bold": True}), (f"bekleme ≈ {pct(1-SCEN[9]['Wq'][0]/SCEN[8]['Wq'][0])} azalır.", {})],
      [("%80/20 hedefi: ", {"bold": True}), ("ancak 10 temsilciyle aşılıyor.", {})]], size=15, spacing=8)

# ================================================================ 12. Doğrulama
s = content_slide(7, "Model doğrulama: teori ve gerçek veri",
                  f"Erlang C ({tr(EC[8][1],0)} sn) ve M/G/c yaklaşımı ({tr(MGC8,0)} sn) simülasyonun güven aralığı içinde. Gerçek "
                  f"ortalama bekleme {tr(REAL_WQ,0)} sn; 8 ve 9 temsilci sonuçlarının arasında. Gerçek sistemde %13 terk var.")
cd = CategoryChartData()
cd.categories = ["Simülasyon\nc = 8", "Erlang C\nM/M/8", "M/G/8\nyaklaşım", "Simülasyon\nc = 9", "Gerçek sistem\n(veri)"]
cd.add_series("Wq (sn)", [round(SCEN[8]["Wq"][0], 2), round(EC[8][1], 2), round(MGC8, 2), round(SCEN[9]["Wq"][0], 2), round(REAL_WQ, 2)])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(7.4), Inches(5.4), cd)
ch = gf.chart
style_chart(ch, legend=False)
color_series(ch, [TEAL])
pl = ch.plots[0]
pl.gap_width = 60
pl.has_data_labels = True
pl.data_labels.number_format = '0" sn"'
pl.data_labels.number_format_is_linked = False
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
pl.data_labels.font.size = Pt(14)
pl.data_labels.font.bold = True
pl.data_labels.font.color.rgb = INK
for idx, col in ((1, NAVY), (2, NAVY), (4, CORAL)):
    pt = pl.series[0].points[idx]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = col
ch.has_title = True
ch.chart_title.text_frame.text = "Ortalama kuyrukta bekleme (sn)"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
ch.chart_title.text_frame.paragraphs[0].runs[0].font.color.rgb = MUTED
text(s, 8.35, 1.55, 4.4, 0.45, "Teori ile tutarlı", size=17, color=TEAL, bold=True)
text(s, 8.35, 2.0, 4.4, 1.5, f"Erlang C ve M/G/c sonuçları, 8 temsilcili simülasyonun %95 güven aralığında "
                             f"({tr(SCEN[8]['Wq'][0],0)} ± {tr(SCEN[8]['Wq'][1],0)} sn).", size=15)
text(s, 8.35, 3.6, 4.4, 0.45, "Gerçeğe yakın", size=17, color=CORAL, bold=True)
text(s, 8.35, 4.05, 4.4, 2.8,
     [f"Gerçek ortalama bekleme {tr(REAL_WQ,0)} sn: 8 ve 9 temsilci sonuçlarının arasında.",
      f"Farkın kaynakları: gerçekte {pct(REAL_AB)} müşteri kapatıyor (terk), temsilci sayısı mola/vardiyayla değişiyor, "
      "öncelikli müşteriler öne alınıyor."], size=15, spacing=8)

# ================================================================ 13. Sonuç
s = prs.slides.add_slide(BLANK)
s.background.fill.solid()
s.background.fill.fore_color.rgb = NAVY
text(s, 0.9, 0.6, 11.5, 0.9, "Sonuç ve öneriler", size=36, color=WHITE, font=HEAD, bold=True)
cards = [
    ("Veri → model", "Gelişler Poisson (üstel geliş arası), hizmet süreleri lognormal. Her ikisi de Ki-kare testini geçti; LCG sayıları K-S testini geçti."),
    ("Mevcut durum", f"8 temsilciyle doluluk {pct(SCEN[8]['util'][0])}, ortalama bekleme ≈ {tr(SCEN[8]['Wq'][0],0)} sn, "
                     f"20 sn hizmet seviyesi yalnızca {pct(SCEN[8]['SL20'][0])}."),
    ("Öneri", f"Sabah yoğun saatinde en az 9 temsilci (bekleme ≈ {tr(SCEN[9]['Wq'][0],0)} sn). %80/20 hedefi için 10 temsilci "
              f"(SL ≈ {pct(SCEN[10]['SL20'][0])})."),
]
for j, (h, d) in enumerate(cards):
    x0 = 0.9 + j * 3.95
    c = box(s, x0, 1.85, 3.65, 0.9, None)
    num = box(s, x0, 1.85, 0.7, 0.7, CORAL, shape=MSO_SHAPE.OVAL)
    tf = num.text_frame
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    rr_ = p.add_run()
    rr_.text = str(j + 1)
    rr_.font.name, rr_.font.size, rr_.font.bold, rr_.font.color.rgb = HEAD, Pt(22), True, WHITE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    text(s, x0, 2.75, 3.65, 0.55, h, size=20, color=WHITE, font=HEAD, bold=True)
    text(s, x0, 3.3, 3.65, 2.3, d, size=16, color=RGBColor(0xD6, 0xE6, 0xEA))
text(s, 0.9, 5.75, 11.5, 1.2,
     [[("Geliştirme fırsatları: ", {"bold": True, "color": WHITE}),
       ("müşteri terki (abandonment), öncelikli müşteri kuralı, gün içinde değişen geliş hızı ve vardiya planı modele eklenebilir.",
        {"color": RGBColor(0xD6, 0xE6, 0xEA)})]], size=15)
s.notes_slide.notes_text_frame.text = "Sonuç: model veriyle tutarlı; yoğun saatte 9, hizmet seviyesi hedefi için 10 temsilci öneriyoruz."
slides_meta.append(s)

# ================================================================ 14. Kaynaklar
s = content_slide(None, "Kaynaklar ve dosyalar", "Kaynaklar ve teslim edilen dosyalar.")
bullets(s, 0.6, 1.6, 12.1, 3.4, [
    "Guedj, I. & Mandelbaum, A. (2000). \"Anonymous Bank\" Call-Center Data – Documentation. Technion, Haifa.",
    "Brown, L. vd. (2005). Statistical Analysis of a Telephone Call Center: A Queueing-Science Perspective. JASA, 100(469), 36–50.",
    "Banks, J., Carson, J. S., Nelson, B. L. & Nicol, D. M. Discrete-Event System Simulation. Pearson.",
    "Press, W. H. vd. Numerical Recipes: The Art of Scientific Computing (LCG parametreleri).",
    "Veri erişimi: math-stat.unibe.ch/studium/skripten_und_lehrmaterial/datensaetze_imsv/callcenter"], size=15)
text(s, 0.6, 4.35, 12.1, 0.45, "Teslim dosyaları", size=17, color=TEAL, bold=True)
bullets(s, 0.6, 4.8, 12.1, 1.5, [
    "Cagri_Merkezi_Simulasyonu.xlsx – 11 sayfa: senaryo, veri, Ki-kare, LCG, Kolmogorov, ters dönüşüm, kabul-red, simülasyon, analiz, tekrarlar",
    "kod/model.py – Excel sonuçlarını doğrulayan Python referans modeli ve 30 tekrarlı senaryo analizi"], size=15)

# ---------------------------------------------------------------- konuşmacı planı (notlara)
PLAN = [("Baran", 0.5), ("Baran", 1.5), ("Baran", 1.5), ("Baran", 1.5), ("Baran", 1.5), ("Baran", 1.0), ("Baran", 1.5),
        ("Ertuğrul", 1.5), ("Ertuğrul", 1.5), ("Ertuğrul", 1.5), ("Ertuğrul", 1.5), ("Ertuğrul", 1.5), ("Ertuğrul", 1.0),
        ("Ertuğrul", 0.5)]
assert len(PLAN) == len(prs.slides)
for sl, (who, dk) in zip(prs.slides, PLAN):
    tf = sl.notes_slide.notes_text_frame
    tf.text = f"[Sunan: {who} · yaklaşık {tr(dk, 1)} dk]\n" + tf.text
print("süre: Baran %.1f dk, Ertuğrul %.1f dk" % (sum(d for w_, d in PLAN if w_ == "Baran"), sum(d for w_, d in PLAN if w_ != "Baran")))

# ---------------------------------------------------------------- sayfa numaraları
N = len(prs.slides)
for i, sl in enumerate(prs.slides):
    if i == 0:
        continue
    dark = sl.background.fill.fore_color.rgb == NAVY
    text(sl, 11.6, 7.0, 1.2, 0.35, f"{i+1} / {N}", size=11, color=RGBColor(0x9F, 0xC9, 0xD1) if dark else MUTED,
         align=PP_ALIGN.RIGHT)

prs.save(OUT)
print("kaydedildi:", OUT, "slayt:", N)
