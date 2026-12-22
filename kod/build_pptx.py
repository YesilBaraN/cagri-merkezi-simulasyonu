"""Çağrı merkezi simülasyonu sunumu – yazılı (metin ağırlıklı) sunum düzeni.

Düzen, BSM429 veri madenciliği sunumundaki yapıyı izler: iddia biçiminde başlık, lacivert sayı kartları,
başlıklı açık renk metin panoları, sağ üstte süre, sağ altta anlatan kişi ve notlarda tam konuşma metni.
Tüm sayılar model.py ile hesaplanır (Excel ile birebir aynıdır; bkz. verify.py).
"""
import math
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
import model as M  # noqa: E402

OUT = M.SUNUM / "Cagri_Merkezi_Simulasyonu_Sunum.pptx"

NAVY = RGBColor(0x1C, 0x3A, 0x6B)
LIGHT = RGBColor(0xEE, 0xF2, 0xF8)
HILITE = RGBColor(0xDC, 0xE6, 0xF2)
TEXT = RGBColor(0x1F, 0x29, 0x33)
GRAY = RGBColor(0x5B, 0x67, 0x70)
SKY = RGBColor(0x8E, 0xB8, 0xE5)
STONE = RGBColor(0xB8, 0xC2, 0xCC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FONT = "Calibri"

# ---------------------------------------------------------------- hesaplar
raw = pd.read_csv(M.DATA, sep="\t")
raw["t"] = raw.vru_entry.map(M.tosec)
win_raw = raw[raw["day.of.week"].isin(M.WEEKDAYS) & (raw.t >= M.T0) & (raw.t < M.T1)]
w = M.load_window()
ag = w[w.outcome == "AGENT"]
ia = w.ia.dropna().values
svd = w.sv.dropna().values
T_IA = M.ia_test(ia)
T_SV = M.sv_test(svd)
MU, SIG = T_SV["mu"], T_SV["sig"]
X, R = M.lcg()
IAV, SVV, ACC = M.variates(R, T_IA["mean"], MU, SIG)
LAM = 1 / T_IA["mean"]
ES = math.exp(MU + SIG ** 2 / 2)
A_ERL = LAM * ES
CS = list(range(6, 11))
SCEN = {c: M.replications(T_IA["mean"], MU, SIG, c) for c in CS}
ONE = {c: M.simulate(IAV, SVV, c) for c in CS}
EC = {c: (M.erlang_c(LAM, 1 / ES, c) if A_ERL < c else (None, None)) for c in CS}
CA2 = (ia.std(ddof=1) / ia.mean()) ** 2
CS2 = math.exp(SIG ** 2) - 1
MGC8 = EC[8][1] * (CA2 + CS2) / 2
REAL_WQ, REAL_PW, REAL_SL = ag.q_time.mean(), (ag.q_time > 0).mean(), (ag.q_time <= 20).mean()
REAL_AB = (w.outcome == "HANG").mean()
DAILY = w.groupby("date").size()
N_PHANTOM = int((win_raw.outcome == "PHANTOM").sum())
N_HANG = int((w.outcome == "HANG").sum())
N_SHORT = int((ag.ser_time < 10).sum())
SEED_WQ = []
for x0 in M.REP_SEEDS:
    _, RR = M.lcg(x0=x0)
    a_, s_, _ = M.variates(RR, T_IA["mean"], MU, SIG)
    SEED_WQ.append(M.simulate(a_, s_, 8)["Wq"])
SEED_WQ = np.array(SEED_WQ)


def ks_parts(r):
    r = np.sort(r)
    n = len(r)
    i = np.arange(1, n + 1)
    return (i / n - r).max(), (r - (i - 1) / n).max(), 1.36 / math.sqrt(n)


KS100, KS3000 = ks_parts(R[:100]), ks_parts(R[:M.KS_N])


def detail(iav, svv, c):
    free = np.zeros(c)
    arr = np.cumsum(iav)
    rows = []
    for i in range(len(iav)):
        k = int(np.argmin(free))
        st = max(arr[i], free[k])
        free[k] = st + svv[i]
        rows.append((i + 1, iav[i], arr[i], svv[i], k + 1, st, st - arr[i], st + svv[i]))
    return rows


DET = detail(IAV, SVV, 8)
FIRST_WAIT = next(i for i, r_ in enumerate(DET) if r_[6] > 0)


def tr(x, d=2):
    s = f"{x:,.{d}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def pct(x, d=0):
    return "%" + tr(100 * x, d)


# ---------------------------------------------------------------- yardımcılar
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]


def new_slide(title, sure, anlatan, notes):
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = WHITE
    if title:
        text(s, 0.7, 0.3, 10.8, 0.9, title, 32, NAVY, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    if sure:
        text(s, 11.6, 0.12, 1.5, 0.4, sure, 12, GRAY, align=PP_ALIGN.RIGHT)
    text(s, 9.3, 7.0, 3.85, 0.4, f"Anlatan: {anlatan}", 12, GRAY, align=PP_ALIGN.RIGHT)
    s.notes_slide.notes_text_frame.text = f"SÜRE {sure or '0:20'}. " + notes
    return s


def _runs(par, content, size, color, bold=False):
    parts = content if isinstance(content, list) else [(content, {})]
    for t, o in parts:
        r = par.add_run()
        r.text = t
        f = r.font
        f.name = FONT
        f.size = Pt(o.get("size", size))
        f.bold = o.get("bold", bold)
        f.italic = o.get("italic", False)
        f.color.rgb = o.get("color", color)


def text(s, x, y, w_, h, content, size=16, color=TEXT, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, spacing=4):
    """content: str | list[(metin, seçenek)] (tek paragraf) | list[str | list[...]] (çok paragraf)."""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w_), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    if isinstance(content, str) or (content and isinstance(content[0], tuple)):
        paras = [content]
    else:
        paras = content
    for i, p in enumerate(paras):
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        par.alignment = align
        par.space_after = Pt(spacing)
        _runs(par, p, size, color, bold)
    return tb


def rounded(s, x, y, w_, h, fill, radius=0.06):
    sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w_), Inches(h))
    sh.adjustments[0] = radius
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def panel(s, x, y, w_, h, heading, bullets, size=16):
    rounded(s, x, y, w_, h, LIGHT, 0.05)
    text(s, x + 0.25, y + 0.15, w_ - 0.5, 0.45, heading, 17, NAVY, bold=True)
    tb = s.shapes.add_textbox(Inches(x + 0.25), Inches(y + 0.6), Inches(w_ - 0.45), Inches(h - 0.7))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.05)
    for i, b in enumerate(bullets):
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        par.space_after = Pt(5)
        pPr = par._p.get_or_add_pPr()
        pPr.set("marL", str(int(Inches(0.27))))
        pPr.set("indent", str(-int(Inches(0.27))))
        pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "•"}))
        _runs(par, b, size, TEXT)
    return tb


def stat_cards(s, items, y=1.35, h=1.15, x0=0.6, total_w=12.15, gap=0.3, vsize=30):
    n = len(items)
    cw = (total_w - gap * (n - 1)) / n
    for j, (val, lab) in enumerate(items):
        x = x0 + j * (cw + gap)
        rounded(s, x, y, cw, h, NAVY, 0.08)
        text(s, x + 0.1, y + 0.12, cw - 0.2, 0.6, val, vsize, WHITE, bold=True, align=PP_ALIGN.CENTER)
        text(s, x + 0.1, y + 0.7, cw - 0.2, 0.4, lab, 13, WHITE, align=PP_ALIGN.CENTER)


def table(s, x, y, widths, rows, highlight=(), size=15, row_h=0.42, right_from=1, bold_cols=(), left_cols=()):
    tbl = s.shapes.add_table(len(rows), len(widths), Inches(x), Inches(y), Inches(sum(widths)),
                             Inches(row_h * len(rows))).table
    for j, wd in enumerate(widths):
        tbl.columns[j].width = Inches(wd)
    for i, row in enumerate(rows):
        tbl.rows[i].height = Inches(row_h)
        for j, v in enumerate(row):
            cell = tbl.cell(i, j)
            cell.text = str(v)
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if (j >= right_from and i > 0 and j not in left_cols) else PP_ALIGN.LEFT
            f = p.runs[0].font
            f.name, f.size = FONT, Pt(size)
            f.bold = i == 0 or i in highlight or j in bold_cols
            f.color.rgb = WHITE if i == 0 else (NAVY if i in highlight else TEXT)
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY if i == 0 else (HILITE if i in highlight else (LIGHT if i % 2 == 0 else WHITE))
    return tbl


def style_chart(ch, legend=True, title=None):
    ch.font.name = FONT
    ch.font.size = Pt(11)
    ch.font.color.rgb = GRAY
    ch.has_legend = legend
    if legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(11)
    if title:
        ch.has_title = True
        ch.chart_title.text_frame.text = title
        r = ch.chart_title.text_frame.paragraphs[0].runs[0]
        r.font.size, r.font.bold, r.font.color.rgb, r.font.name = Pt(13), True, NAVY, FONT
    va = ch.value_axis
    va.major_gridlines.format.line.color.rgb = RGBColor(0xDD, 0xE3, 0xE8)
    va.format.line.fill.background()
    ch.category_axis.format.line.color.rgb = STONE


def fill_series(ch, colors):
    for se, c in zip(ch.plots[0].series, colors):
        se.format.fill.solid()
        se.format.fill.fore_color.rgb = c


# ================================================================ 1. Kapak
s = new_slide(None, None, "Baran",
              "Merhaba, biz Baran Yeşilyurt ve Ertuğrul Kabaoğlu. Sistem Simülasyonu dersi kapsamında 40 numaralı konu olan "
              "çağrı merkezi simülasyonunu yaptık. Gerçek bir banka çağrı merkezinin verisini kullanarak sistemi M/G/c kuyruk "
              "modeli olarak kurduk ve şu soruya cevap aradık: sabah yoğun saatinde kaç temsilci yeterli? İlk yarıyı ben, yani "
              "senaryo, veri, dağılım testleri ve rasgele sayılar; ikinci yarıyı Ertuğrul, yani simülasyon ve analiz anlatacak.")
text(s, 0.85, 2.2, 11.7, 1.3, "Çağrı Merkezi Simülasyonu", 44, NAVY, bold=True)
text(s, 0.85, 3.5, 11.7, 0.9, "Konu 40 · M/G/c kuyruk modeli ile temsilci planlama", 28, TEXT)
text(s, 0.85, 5.0, 11.7, 1.2, ["Sistem Simülasyonu · Sakarya Üniversitesi · 2026 Güz",
                                "Baran Yeşilyurt (G231210078) · Ertuğrul Kabaoğlu (G231210376)"], 18, GRAY, spacing=8)

# ================================================================ 2. Problem ve senaryo
s = new_slide("Problem: yoğun saatte müşteri ne kadar bekliyor?", "0:50", "Baran",
              "Senaryomuz bir bankanın telefon çağrı merkezi. Müşteri arıyor, tek ortak kuyruğa giriyor ve boş olan temsilci "
              "çağrıyı alıyor; ilk gelen ilk hizmet alır. Sabah 10 ile 12 arasında saatte yaklaşık 117 çağrı geliyor ve bir görüşme "
              f"ortalama {tr(svd.mean(),0)} saniye sürüyor. Veri belgesine göre merkezde 8 temsilci pozisyonu var. Verdiğimiz karar "
              "temsilci sayısı; 6 ile 10 arasını denedik. Ölçütlerimiz ortalama bekleme, beklemek zorunda kalan çağrı oranı, "
              "temsilci doluluğu ve 20 saniye içinde cevaplanan çağrı oranı. Önemli bir varsayım: modelde müşteri kapatmıyor. "
              f"Gerçekte yüzde {tr(100*REAL_AB,0)}'ü kapatıyor; bu yüzden sonuçlarımız temkinli, yani gerçekten biraz kötü.")
stat_cards(s, [("117", "çağrı / saat (hafta içi 10–12)"), (f"{tr(svd.mean(),0)} sn", "ortalama görüşme süresi"),
               ("8", "temsilci pozisyonu (veri belgesi)"), (pct(REAL_AB), "kuyrukta kapatan müşteri (gerçek)")])
panel(s, 0.6, 2.8, 5.95, 4.05, "Senaryo ve karar", [
    "Çağrı gelir, tek ortak kuyruğa girer (FIFO), boş temsilci alır",
    "Varlık: çağrı · Kaynak: c temsilci · Olaylar: geliş, hizmete başlama, hizmet bitişi",
    "Model: M/G/c (Poisson geliş, lognormal hizmet, c paralel sunucu)",
    "Karar: sabah yoğun saatinde kaç temsilci gerekir? (c = 6…10)",
    "Çıktı: Excel simülasyon tablosu ve 30 tekrarlı senaryo karşılaştırması"])
panel(s, 6.8, 2.8, 5.95, 4.05, "Ölçütler ve varsayımlar", [
    "Ölçüt: ortalama bekleme Wq, bekleme olasılığı, doluluk ρ, 20 sn'de cevap (hedef %80)",
    "Terk yok: kapatan müşteri modelde bekler → sonuçlar temkinli",
    "Öncelikli müşteri ve çağrı tipi ayrımı yok; temsilciler aynı hızda",
    f"Boş sistemle başlanır; {tr(M.N_CALLS,0)} çağrı, 30 bağımsız tekrar",
    "Pencere: hafta içi 10–12; bu aralıkta geliş hızı yaklaşık sabit"])

# ================================================================ 3. Veri
s = new_slide("Veri: gerçek banka çağrıları, Ocak 1999", "0:40", "Baran",
              "Verimiz internetten bulduğumuz gerçek bir veri seti: Technion'da Guedj ve Mandelbaum'un yayımladığı Anonymous Bank "
              "çağrı merkezi verisi. 1999'daki tüm çağrılar kayıtlı; biz Ocak ayını kullandık, 31.599 çağrı. Hafta içi sabah 10 ile "
              f"12 arası {tr(len(win_raw),0)} kayıt var. Belgede gerçek çağrı olmadığı söylenen {N_PHANTOM} sanal kaydı çıkardık. "
              f"Kuyrukta kapatan {N_HANG} çağrıyı gelişlerde tuttuk, çünkü onlar da talebin parçası. 10 saniyeden kısa {N_SHORT} "
              "görüşmeyi hizmet analizinden çıkardık; bunlar aktarma ya da hat kopması. Sonuçta "
              f"{tr(len(ia),0)} geliş arası süre ve {tr(len(svd),0)} hizmet süresiyle çalıştık.")
rows = [("Bulgu", "Sayı", "Karar", "Gerekçe"),
        ("Ocak 1999, tüm çağrılar", "31.599", "Tek ay kullanıldı", "Pencere için yeterli gözlem"),
        ("Hafta içi 10:00–12:00", tr(len(win_raw), 0), "Pencere seçildi", "Geliş hızı bu saatlerde yaklaşık sabit"),
        ("PHANTOM (sanal) kayıt", str(N_PHANTOM), "Çıkarıldı", "Belgeye göre gerçek çağrı değil"),
        ("Kuyrukta kapatan (HANG)", str(N_HANG), "Gelişlerde tutuldu", "Talebin parçası; görüşme yok"),
        ("< 10 sn görüşme", str(N_SHORT), "Hizmetten çıkarıldı", "Aktarma / hat kopması kaynaklı")]
table(s, 0.6, 1.35, [3.6, 1.3, 2.9, 4.35], rows, size=15, row_h=0.44, right_from=1, left_cols=(2, 3))
panel(s, 0.6, 4.25, 12.15, 2.6, "Kaynak ve kullanılan alanlar", [
    "\"Anonymous Bank\" Call-Center Data, Guedj & Mandelbaum, Technion (1999): akademik kullanım serbest, kaynak gösterilir",
    "Alanlar: vru_entry (geliş saati), q_time (kuyruk süresi), ser_time (görüşme süresi), outcome (AGENT / HANG)",
    f"Sonuç: {tr(len(ia),0)} geliş arası süre, {tr(len(svd),0)} hizmet süresi · {DAILY.size} gün × 2 saat",
    "Sınırlama: tek ay ve tek banka; temsilci vardiya bilgisi veride yok"])

# ================================================================ 4. Geliş arası
s = new_slide(f"Geliş araları üstel dağılıyor (χ² = {tr(T_IA['stat'])} < {tr(T_IA['crit'])})", "0:50", "Baran",
              "Geliş arası sürelerin histogramı ve üstel dağılımın beklenen frekansları neredeyse üst üste. Ortalama "
              f"{tr(T_IA['mean'])} saniye, yani saatte yaklaşık 117 çağrı; değişim katsayısı {tr(ia.std(ddof=1)/ia.mean())}, üstelde "
              "bu 1 olmalı. 10 saniyelik 15 sınıf kullandık; tek parametre tahmin ettiğimiz için serbestlik derecesi 13. Ki-kare "
              f"değeri {tr(T_IA['stat'])}, kritik değer {tr(T_IA['crit'])}, p değeri {tr(T_IA['p'],3)}: H0 kabul. Süreler saniyeye "
              "yuvarlandığı için sınıf sınırlarını 9,5, 19,5 diye aldık. Bir uyarı: dakikalık çağrı sayısı Poisson testini geçmiyor, "
              f"çünkü günler arasında fark büyük; pencerede en az {DAILY.min()}, en çok {DAILY.max()} çağrı var. Geliş araları yine de üstel.")
cd = CategoryChartData()
cd.categories = [f"{k*10}–{k*10+9}" for k in range(M.IA_BINS - 1)] + [f"{(M.IA_BINS-1)*10}+"]
cd.add_series("Gözlenen", [int(v) for v in T_IA["obs"]])
cd.add_series("Üstel beklenen", [round(float(v), 1) for v in T_IA["exp"]])
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.3), Inches(7.3), Inches(3.6), cd).chart
style_chart(ch, title="Geliş arası süre (sn) – frekans")
fill_series(ch, [NAVY, SKY])
ch.plots[0].gap_width = 40
panel(s, 8.15, 1.35, 4.6, 3.55, "Ki-kare testi", [
    f"x̄ = {tr(T_IA['mean'])} sn → λ = {tr(3600/T_IA['mean'],1)} çağrı/saat",
    "λ en çok olabilirlik tahmini: λ = 1/x̄",
    f"Değişim katsayısı {tr(ia.std(ddof=1)/ia.mean())} (üstelde 1)",
    f"15 sınıf, 10 sn · sd = 15 − 1 − 1 = {T_IA['df']}",
    f"χ² = {tr(T_IA['stat'])} < {tr(T_IA['crit'])} (α = 0,05), p = {tr(T_IA['p'],3)}",
    [("Karar: H0 kabul, üstel", {"bold": True, "color": NAVY})]], size=15)
panel(s, 0.6, 5.1, 6.0, 1.75, "Neden x,5 sınırları?", [
    "Süreler saniyeye yuvarlanmış: 9,5 · 19,5 … sınırları gözlemi doğru sınıfa koyar",
    f"En küçük beklenen frekans {tr(T_IA['min_exp'],1)} ≥ 5"], size=15)
panel(s, 6.85, 5.1, 5.9, 1.75, "Dikkat", [
    "Dakikalık sayım Poisson testini geçmiyor (χ² = 48 > 11,1)",
    f"Neden: günlük yoğunluk {DAILY.min()}–{DAILY.max()} çağrı; aralıklar yine de üstel"], size=15)

# ================================================================ 5. Hizmet süresi
lg, ex = T_SV["logn"], T_SV["expo"]
s = new_slide("Hizmet süreleri lognormal, üstel değil", "0:50", "Baran",
              "Görüşme sürelerinde iki dağılımı aynı sınıflarla test ettik. Üstel dağılım açıkça reddedildi: ki-kare "
              f"{tr(ex['stat'],1)}, kritik değer {tr(ex['crit'])}. Lognormal ise kabul edildi: {tr(lg['stat'])}, kritik {tr(lg['crit'])}. "
              "Grafikte de görüyorsunuz: üstel dağılım çok kısa görüşmeleri fazla, 60 ile 110 saniye arasını az tahmin ediyor. "
              f"Veri sağa çarpık: ortalama {tr(svd.mean(),0)}, medyan {tr(float(np.median(svd)),0)} saniye. Lognormalin parametreleri, "
              f"logaritmanın ortalaması {tr(MU,3)} ve standart sapması {tr(SIG,3)}; bunlardan teorik ortalama {tr(ES,1)} saniye çıkıyor. "
              "Aynı veri setini inceleyen Brown ve arkadaşları da 2005'te lognormal bulmuştu. 10 saniyenin altını çıkardığımız için "
              "beklenen olasılıkları 9,5 saniyeden büyük olma koşuluyla hesapladık.")
cd = CategoryChartData()
cd.categories = [f"{10+50*k}–{59+50*k}" for k in range(M.SV_BINS - 1)] + [f"{10+50*(M.SV_BINS-1)}+"]
cd.add_series("Gözlenen", [int(v) for v in lg["obs"]])
cd.add_series("Lognormal beklenen", [round(float(v), 1) for v in lg["exp"]])
cd.add_series("Üstel beklenen", [round(float(v), 1) for v in ex["exp"]])
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.3), Inches(7.3), Inches(3.6), cd).chart
style_chart(ch, title="Hizmet süresi (sn) – frekans")
fill_series(ch, [NAVY, SKY, STONE])
ch.plots[0].gap_width = 40
table(s, 8.15, 1.35, [1.45, 1.0, 1.05, 1.1], [("Dağılım", "χ²", "Kritik", "Karar"),
                                               ("Lognormal", tr(lg["stat"]), tr(lg["crit"]), "Kabul"),
                                               ("Üstel", tr(ex["stat"]), tr(ex["crit"]), "Red")],
      highlight=(1,), size=15, row_h=0.44, left_cols=(3,))
panel(s, 8.15, 2.85, 4.6, 2.05, "Parametreler", [
    f"μ = {tr(MU,3)} · σ = {tr(SIG,3)} → E[S] = {tr(ES,1)} sn",
    f"Ort. {tr(svd.mean(),1)} · medyan {tr(float(np.median(svd)),0)} · CV {tr(svd.std(ddof=1)/svd.mean())}",
    f"Teorik ort. {tr(ES,1)} ≈ veri {tr(svd.mean(),1)}: uyumlu"], size=15)
panel(s, 0.6, 5.1, 6.0, 1.75, "Neden lognormal?", [
    "Sağa çarpık: çok sayıda kısa, az sayıda çok uzun görüşme",
    "Aynı veride Brown vd. (2005, JASA) de lognormal buldu"], size=15)
panel(s, 6.85, 5.1, 5.9, 1.75, "Kararlar", [
    f"< 10 sn görüşmeler çıkarıldı ({N_SHORT}); olasılıklar X ≥ 9,5 koşullu",
    f"14 sınıf (50 sn) · lognormal sd = {lg['df']}, üstel sd = {ex['df']}"], size=15)

# ================================================================ 6. LCG
s = new_slide("Rasgele sayılar: X(i+1) = (a·X(i) + c) mod m", "0:40", "Baran",
              "Rasgele sayıları karma doğrusal eşlik üreteciyle, yani a çarpı X artı c mod m ile ürettik. Parametreler Numerical "
              "Recipes kitabındaki değerler; m, 2 üzeri 32. c tek sayı ve a eksi 1 dörde bölünebildiği için Hull-Dobell koşulları "
              "sağlanıyor, periyot tam 4,3 milyar. Excel'de MOD fonksiyonu yerine y eksi m çarpı INT(y bölü m) yazdık; a çarpı X artı c "
              "en fazla 7 çarpı 10 üzeri 15 oluyor ve Excel'in tam sayı hassasiyetinin içinde kalıyor. Toplam "
              f"{tr(M.N_RANDOM,0)} sayı ürettik: {tr(M.N_CALLS,0)} tanesi gelişler, {tr(3*M.N_TRIALS,0)} tanesi kabul-reddet için.")
rounded(s, 0.6, 1.35, 6.0, 1.15, NAVY, 0.08)
text(s, 0.85, 1.45, 5.6, 1.0, [[("X(i+1) = (a·X(i) + c) mod m", {"bold": True, "size": 26})],
                                [("R(i) = X(i) / m", {"size": 18})]], 26, WHITE, spacing=2)
table(s, 0.6, 2.75, [1.4, 2.3, 2.3], [("Parametre", "Değer", "Neden"),
                                       ("a", tr(M.LCG_A, 0), "Numerical Recipes"),
                                       ("c", tr(M.LCG_C, 0), "Tek sayı (Hull–Dobell)"),
                                       ("m", "2³² = 4.294.967.296", "Tam periyot"),
                                       ("X₀", tr(M.LCG_X0, 0), "Tohum (değiştirilebilir)")],
      size=15, row_h=0.42, right_from=9, bold_cols=(0,))
rows = [("i", "Xᵢ", "Rᵢ")] + [(str(i + 1), tr(int(X[i]), 0), tr(R[i], 6)) for i in range(5)] + \
       [("…", "…", "…"), (tr(M.N_RANDOM, 0), tr(int(X[-1]), 0), tr(R[-1], 6))]
table(s, 6.95, 1.35, [1.1, 2.6, 2.1], rows, size=15, row_h=0.42)
panel(s, 0.6, 5.05, 12.15, 1.8, "Excel'de nasıl?", [
    "MOD yerine y − m·INT(y/m): a·X + c < 2⁵³, hassasiyet kaybı yok",
    "Hull–Dobell: c tek, a − 1 dörde bölünür, m = 2³² → tam periyot",
    f"{tr(M.N_RANDOM,0)} sayı = {tr(M.N_CALLS,0)} geliş + {tr(3*M.N_TRIALS,0)} kabul-red ({tr(M.N_TRIALS,0)} deneme × 3) · "
    "test için B–D, simülasyon için H sütunu"], size=15)

# ================================================================ 7. Kolmogorov
s = new_slide("Kolmogorov-Smirnov: düzgünlük reddedilmedi", "0:40", "Baran",
              "Ürettiğimiz sayıların düzgün dağılıp dağılmadığını Kolmogorov-Smirnov testiyle sınadık. Sayıları küçükten büyüğe "
              "sıralayıp ampirik dağılım fonksiyonunu y eşittir x doğrusuyla karşılaştırıyoruz; grafikteki çizgi doğrunun etrafında "
              f"kalıyor. En büyük sapma D. İlk 100 sayıda D {tr(max(KS100[:2]),4)}, kritik değer 1,36 bölü kök 100, yani 0,136; "
              f"ilk 3.000 sayıda D {tr(max(KS3000[:2]),4)}, kritik {tr(KS3000[2],4)}. İki testte de D kritik değerin altında, H0 kabul: "
              "sayıların düzgün dağılımdan geldiğini reddedemiyoruz.")
xy = XyChartData()
s1 = xy.add_series("Ampirik F(R) – ilk 100 sayı")
for i, v in enumerate(np.sort(R[:100])):
    s1.add_data_point(float(v), (i + 1) / 100)
s2 = xy.add_series("U(0,1): F(x) = x")
s2.add_data_point(0, 0)
s2.add_data_point(1, 1)
ch = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, Inches(0.6), Inches(1.3), Inches(6.2), Inches(5.0), xy).chart
style_chart(ch, title="Ampirik dağılım fonksiyonu")
ch.plots[0].series[0].format.line.color.rgb = NAVY
ch.plots[0].series[0].format.line.width = Pt(2.25)
ch.plots[0].series[0].smooth = False
ch.plots[0].series[1].format.line.color.rgb = SKY
ch.plots[0].series[1].format.line.dash_style = 4
ch.plots[0].series[1].smooth = False
ch.value_axis.maximum_scale = 1.0
ch.category_axis.minimum_scale = 0.0
ch.category_axis.maximum_scale = 1.0
text(s, 0.6, 6.35, 6.2, 0.5, "Çizgi y = x doğrusunun etrafında: büyük sapma yok.", 14, GRAY)
table(s, 7.1, 1.35, [1.05, 0.95, 0.95, 0.95, 1.05, 0.7],
      [("N", "D+", "D−", "D", "D krit.", "Karar"),
       ("100", tr(KS100[0], 4), tr(KS100[1], 4), tr(max(KS100[:2]), 4), tr(KS100[2], 4), "Kabul"),
       (tr(M.KS_N, 0), tr(KS3000[0], 4), tr(KS3000[1], 4), tr(max(KS3000[:2]), 4), tr(KS3000[2], 4), "Kabul")],
      size=15, row_h=0.44)
panel(s, 7.1, 2.85, 5.65, 4.0, "Nasıl hesaplandı?", [
    "Sayılar küçükten büyüğe sıralanır (Excel: SMALL)",
    "D+ = max(i/N − R(i)) · D− = max(R(i) − (i−1)/N)",
    "D = max(D+, D−); D kritik = 1,36 / √N (α = 0,05)",
    f"İlk 100 sayı ayrıntılı tabloyla, ilk {tr(M.KS_N,0)} sayı toplu test",
    "Bağımsızlık testi istenmedi; sınırlamalar slaytında tartışıyoruz",
    [("Karar: iki testte de D < D kritik → H0 kabul", {"bold": True, "color": NAVY})]], size=15)

# ================================================================ 8. Değişken üretimi
s = new_slide("Değişken üretimi: ters dönüşüm ve kabul-reddet", "0:50", "Ertuğrul",
              "Rasgele sayılardan rasgele değişkenlere geçtik. Geliş araları için ters dönüşüm kullandık: üstel dağılımın dağılım "
              f"fonksiyonunu R'ye eşitleyip x'i çekiyoruz, x eşittir eksi ortalama çarpı ln(1 eksi R). {tr(M.N_CALLS,0)} değer "
              f"ürettik, ortalaması {tr(IAV.mean())} saniye, veride {tr(T_IA['mean'])}. Hizmet süresi lognormal ve onun ters "
              "fonksiyonu kapalı formda yazılamıyor. Bu yüzden önce standart normal Z'yi kabul-reddet ile ürettik: üstel zarftan Y "
              "çekiyoruz, U2 e üzeri eksi (Y eksi 1) kare bölü 2'den küçükse kabul ediyoruz, U3 ile işaret veriyoruz. Sonra S eşittir "
              f"e üzeri mü artı sigma Z. {tr(M.N_TRIALS,0)} denemenin {tr(int(ACC.sum()),0)} tanesi kabul edildi, yüzde "
              f"{tr(100*ACC.mean(),1)}; teorik oran yüzde 76,0.")
stat_cards(s, [(f"{tr(IAV.mean())} sn", f"geliş arası ort. (veri {tr(T_IA['mean'])})"),
               (f"{tr(int(ACC.sum()),0)} / {tr(M.N_TRIALS,0)}", "kabul edilen deneme"),
               (pct(ACC.mean(), 1), f"kabul oranı (teorik {pct(1/math.sqrt(2*math.e/math.pi),1)})"),
               (f"{tr(SVV.mean(),1)} sn", f"üretilen hizmet ort. (teorik {tr(ES,1)})")], vsize=28)
panel(s, 0.6, 2.8, 5.95, 4.05, "Ters dönüşüm → geliş arası süre", [
    "F(x) = 1 − e^(−λx) = R  ⇒  x = −x̄ · ln(1 − R)",
    f"x̄ = {tr(T_IA['mean'])} sn (veriden), her çağrıya bir R",
    f"Örnek: R₁ = {tr(R[0],4)} → A₁ = {tr(IAV[0])} sn",
    f"{tr(M.N_CALLS,0)} değer; ortalama ve std ≈ x̄ (üstel özelliği)",
    "Excel: Ters_Donusum sayfası, =−x̄·LN(1−R)",
    "Neden? Üstelin ters fonksiyonu kapalı formda yazılabiliyor"], size=16)
panel(s, 6.8, 2.8, 5.95, 4.05, "Kabul-reddet → hizmet süresi", [
    "Y = −ln(1 − U₁) (üstel zarf)",
    "U₂ ≤ e^(−(Y−1)²/2) ise kabul, değilse yeni deneme",
    "U₃ < 0,5 ise Z = −Y, değilse Z = Y",
    "S = e^(μ + σZ) → lognormal görüşme süresi",
    "Neden? Lognormalin ters fonksiyonu kapalı formda yok",
    "c = √(2e/π) ≈ 1,32 → teorik kabul oranı 1/c ≈ %76"], size=16)

# ================================================================ 9. Simülasyon tablosu
pick = DET[:1] + [None] + DET[FIRST_WAIT - 1:FIRST_WAIT + 3]
s = new_slide("Simülasyon tablosu: her çağrı bir satır", "0:50", "Ertuğrul",
              "Simülasyon tablosunda her çağrı bir satır. Geliş zamanı, önceki geliş artı geliş arası süre. Hizmete başlama, geliş "
              "zamanı ile en erken boşalacak temsilcinin zamanının büyüğü; bekleme ikisinin farkı; bitiş, başlama artı hizmet süresi. "
              "Sonra o temsilcinin boşalma zamanını güncelliyoruz. Boşta birden fazla temsilci varsa en uzun süredir boşta olan alıyor. "
              f"İlk çağrılarda temsilciler boş, kimse beklemiyor. {FIRST_WAIT+1}. çağrıda 8 temsilcinin hepsi meşgul ve ilk bekleme "
              f"başlıyor; tabloda renkli satırlar. Excel'de tablo {tr(M.N_CALLS,0)} satır ve temsilci sayısı sarı hücreden değiştirilebiliyor.")
rows = [("Çağrı", "Geliş arası", "Geliş", "Hizmet", "Temsilci", "Başlama", "Bekleme", "Bitiş")]
hl = []
for r_ in pick:
    if r_ is None:
        rows.append(("…",) * 8)
    else:
        rows.append((str(r_[0]), tr(r_[1]), tr(r_[2]), tr(r_[3]), str(r_[4]), tr(r_[5]), tr(r_[6]), tr(r_[7])))
        if r_[6] > 0:
            hl.append(len(rows) - 1)
table(s, 0.6, 1.35, [1.1, 1.55, 1.55, 1.5, 1.25, 1.75, 1.6, 1.85], rows, highlight=tuple(hl), size=15, row_h=0.42)
panel(s, 0.6, 4.75, 6.0, 2.1, "Satır formülleri", [
    "Geliş = önceki geliş + geliş arası",
    "Başlama = max(geliş, en erken boşalan temsilci)",
    "Bekleme = başlama − geliş · Bitiş = başlama + hizmet"], size=15)
panel(s, 6.85, 4.75, 5.9, 2.1, "Excel'de", [
    f"{tr(M.N_CALLS,0)} satır; c sarı hücreden 1–10 arası",
    "Atama: en uzun süredir boşta olan temsilci",
    f"{FIRST_WAIT+1}. çağrıda 8 temsilci dolu: ilk bekleme (renkli satırlar)"], size=15)

# ================================================================ 10. Sonuç c = 8
r8, o8 = SCEN[8], ONE[8]
s = new_slide("8 temsilci: sistem kararlı ama yoğun", "0:50", "Ertuğrul",
              "Temel senaryoda 8 temsilci var. Tek bir koşu rasgeleliğe çok bağlı olduğu için modeli 30 kez, her seferinde farklı "
              "tohumla ve 2.000 çağrıyla çalıştırdık; bunu Excel'in Veri Tablosu özelliğiyle yaptık. Ortalama bekleme "
              f"{tr(r8['Wq'][0],0)} saniye, yüzde 95 güven aralığı artı eksi {tr(r8['Wq'][1],0)}. Çağrıların yüzde "
              f"{tr(100*r8['Pw'][0],0)}'ü kuyrukta bekliyor, temsilciler zamanın yüzde {tr(100*r8['util'][0],0)}'ünde meşgul ve "
              f"çağrıların yalnızca yüzde {tr(100*r8['SL20'][0],0)}'ü 20 saniye içinde cevaplanıyor; hedef yüzde 80. Kontrol olarak "
              f"PASTA özelliğine baktık: Poisson gelen çağrıların gördüğü ortalama kuyruk {tr(o8['pasta'])}, zaman ortalaması kuyruk "
              f"{tr(o8['Lq'])}; neredeyse aynı, yani simülasyon mantığı tutarlı.")
stat_cards(s, [(f"{tr(r8['Wq'][0],0)} ± {tr(r8['Wq'][1],0)} sn", "ortalama bekleme Wq (%95 GA)"),
               (pct(r8["Pw"][0]), "kuyrukta bekleyen çağrı"),
               (pct(r8["util"][0]), "temsilci doluluğu ρ"),
               (pct(r8["SL20"][0]), "20 sn'de cevap (hedef %80)")])
panel(s, 0.6, 2.8, 5.95, 4.05, "Nasıl ölçtük?", [
    f"30 bağımsız tekrar × {tr(M.N_CALLS,0)} çağrı; tohum X₀ = 12345 + 7919·r",
    "Excel Veri Tablosu modeli her tohum için yeniden hesaplar (F9)",
    "Wq = Σ bekleme / N · Lq = Σ bekleme / T · ρ = Σ hizmet / (c·T)",
    "%95 GA = t(0,975; 29) · s / √30"], size=16)
panel(s, 6.8, 2.8, 5.95, 4.05, "Tek koşu ve kontrol", [
    f"Excel tablosu (X₀ = 12345): Wq = {tr(o8['Wq'],1)} sn, güven aralığı içinde",
    f"En uzun bekleme {tr(o8['maxW'],0)} sn, en uzun kuyruk {o8['maxQ']} çağrı",
    f"PASTA: gelişte görülen kuyruk {tr(o8['pasta'])} ≈ Lq {tr(o8['Lq'])}",
    "İkisi neredeyse aynı → simülasyon mantığı tutarlı",
    "Little yasası (Lq = λ·Wq) tanım gereği sağlanır; PASTA bağımsız bir kontroldür"], size=16)

# ================================================================ 11. Senaryo analizi
s = new_slide("Bir temsilci fark yaratır: senaryo analizi", "0:55", "Ertuğrul",
              "Aynı 30 tohumla temsilci sayısını 6'dan 10'a kadar değiştirdik. 6 temsilcide yük kapasiteyi aşıyor, doluluk 1'in "
              f"üstünde; kuyruk sürekli büyüyor, sistem kararsız. 7 temsilcide ortalama bekleme {tr(SCEN[7]['Wq'][0],0)} saniye, 8'de "
              f"{tr(SCEN[8]['Wq'][0],0)}, 9'da {tr(SCEN[9]['Wq'][0],0)}, 10'da {tr(SCEN[10]['Wq'][0],0)}. Yani 8'den 9'a geçmek beklemeyi "
              f"yaklaşık yüzde {tr(100*(1-SCEN[9]['Wq'][0]/SCEN[8]['Wq'][0]),0)} azaltıyor. Doluluk yüksekken her temsilci çok büyük fark "
              f"yapıyor; ilişki doğrusal değil. 20 saniyede cevap oranı 9 temsilciyle yüzde {tr(100*SCEN[9]['SL20'][0],0)}; yüzde 80 "
              "hedefini ancak 10 temsilci geçiyor. Erlang C sütunu teoriden gelen değer; ona bir sonraki slaytta döneceğiz.")
rows = [("c", "Wq ± GA (sn)", "P(W>0)", "20 sn SL", "ρ = a/c", "Erlang C Wq")]
for c in CS:
    rows.append((str(c), f"{tr(SCEN[c]['Wq'][0],0)} ± {tr(SCEN[c]['Wq'][1],0)}", pct(SCEN[c]["Pw"][0]), pct(SCEN[c]["SL20"][0]),
                 pct(A_ERL / c), "kararsız" if EC[c][1] is None else tr(EC[c][1], 1)))
table(s, 0.6, 1.35, [0.7, 1.9, 1.15, 1.2, 1.15, 1.45], rows, highlight=(3,), size=15, row_h=0.44)
cd = CategoryChartData()
cd.categories = [f"{c} temsilci" for c in CS[1:]]
cd.add_series("Wq (sn)", [round(SCEN[c]["Wq"][0], 2) for c in CS[1:]])
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(8.45), Inches(1.3), Inches(4.3), Inches(2.9), cd).chart
style_chart(ch, legend=False, title="Ortalama bekleme (sn)")
fill_series(ch, [NAVY])
pl = ch.plots[0]
pl.gap_width = 60
pl.has_data_labels = True
pl.data_labels.number_format = '0" sn"'
pl.data_labels.number_format_is_linked = False
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
pl.data_labels.font.size = Pt(12)
pl.data_labels.font.bold = True
pl.data_labels.font.color.rgb = TEXT
panel(s, 0.6, 4.4, 12.15, 2.45, "Ne gördük?", [
    f"6 temsilci: ρ = {tr(A_ERL/6)} > 1 → kuyruk sürekli büyür, sistem kararsız",
    f"8 → 9 temsilci: bekleme {tr(SCEN[8]['Wq'][0],0)} → {tr(SCEN[9]['Wq'][0],0)} sn "
    f"(≈ %{tr(100*(1-SCEN[9]['Wq'][0]/SCEN[8]['Wq'][0]),0)} azalma); ilişki doğrusal değil",
    f"%80/20 hedefi: 9 temsilciyle {pct(SCEN[9]['SL20'][0])}, ancak 10 temsilciyle {pct(SCEN[10]['SL20'][0])}",
    f"7 temsilcide ρ = {pct(A_ERL/7)}: kararlı ama bekleme {tr(SCEN[7]['Wq'][0],0)} sn, güven aralığı çok geniş",
    "Karar: bekleme için 9 temsilci, hizmet seviyesi hedefi için 10 temsilci"], size=16)

# ================================================================ 12. Doğrulama
s = new_slide("Doğrulama: teori ve gerçek veriyle karşılaştırma", "0:50", "Ertuğrul",
              "Modelimizi iki şeyle karşılaştırdık. Birincisi kuyruk teorisi: Erlang C formülü üstel hizmet varsayımıyla "
              f"{tr(EC[8][1],0)} saniye veriyor; hizmet süresinin değişkenliğini hesaba katan M/G/c yaklaşımı {tr(MGC8,0)} saniye. "
              f"İkisi de simülasyonun güven aralığının, yani {tr(r8['Wq'][0]-r8['Wq'][1],0)} ile {tr(r8['Wq'][0]+r8['Wq'][1],0)} "
              "saniyenin içinde; simülasyon teoriyle tutarlı. İkincisi gerçek veri: aynı saatlerde gerçek ortalama bekleme "
              f"{tr(REAL_WQ,0)} saniye, bizim 8 ve 9 temsilcili sonuçlarımızın arasında. Farkın sebepleri: gerçekte yüzde "
              f"{tr(100*REAL_AB,0)} müşteri kapatıyor ve kuyruk kısalıyor; temsilci sayısı mola ve vardiyayla değişiyor; öncelikli "
              "müşteriler öne alınıyor.")
rows = [("Kaynak", "Wq (sn)", "P(W>0)", "20 sn SL"),
        ("Simülasyon, c = 8 (30 tekrar)", f"{tr(r8['Wq'][0],0)} ± {tr(r8['Wq'][1],0)}", pct(r8["Pw"][0]), pct(r8["SL20"][0])),
        ("Erlang C (M/M/8)", tr(EC[8][1], 0), pct(EC[8][0]), "–"),
        ("M/G/8 yaklaşımı (Allen–Cunneen)", tr(MGC8, 0), "–", "–"),
        ("Simülasyon, c = 9 (30 tekrar)", f"{tr(SCEN[9]['Wq'][0],0)} ± {tr(SCEN[9]['Wq'][1],0)}", pct(SCEN[9]["Pw"][0]),
         pct(SCEN[9]["SL20"][0])),
        ("Gerçek sistem (veri)", tr(REAL_WQ, 0), pct(REAL_PW), pct(REAL_SL))]
table(s, 0.6, 1.35, [5.2, 2.6, 2.1, 2.25], rows, highlight=(1,), size=15, row_h=0.44)
panel(s, 0.6, 4.25, 5.95, 2.6, "Teori ile tutarlı mı?", [
    f"Erlang C ({tr(EC[8][1],0)}) ve M/G/c ({tr(MGC8,0)}) GA içinde: "
    f"{tr(r8['Wq'][0]-r8['Wq'][1],0)}–{tr(r8['Wq'][0]+r8['Wq'][1],0)} sn",
    f"M/G/c hizmet değişkenliğini de katar (Cs² = {tr(CS2)})",
    "Erlang C üstel hizmet varsayar; gerçek görüşmeler daha değişken",
    "Karşılaştırma tek koşu değil, 30 tekrarın ortalaması üzerinden"], size=16)
panel(s, 6.8, 4.25, 5.95, 2.6, "Gerçekle fark neden?", [
    f"Gerçek Wq {tr(REAL_WQ,0)} sn: 8 ile 9 temsilci arasında",
    f"Gerçekte {pct(REAL_AB)} kapatıyor (terk) → kuyruk kısalır",
    "Temsilci sayısı mola ve vardiyayla değişiyor; öncelik kuralı var",
    f"Gerçek P(W>0) {pct(REAL_PW)}: modelden yüksek, anlık kapasite dalgalanıyor"], size=16)

# ================================================================ 13. Neye güvenmiyoruz
s = new_slide("Neye güvenmiyoruz", "0:45", "Ertuğrul",
              "Sonuçlara güvenmediğimiz noktaları da söylemek istiyoruz. Tek bir koşu çok oynuyor: 8 temsilcide 30 tohumun "
              f"bazılarında bekleme {tr(SEED_WQ.min(),0)}, bazılarında {tr(SEED_WQ.max(),0)} saniye çıktı; bu yüzden ortalama ve güven "
              "aralığıyla karar verdik. Modelde terk, öncelik ve farklı çağrı tipleri yok. Geliş hızı günden güne değişiyor; dakikalık "
              "sayım Poisson testini geçmiyor. Veri tek ay, 1999, tek banka; bugüne ya da başka bir merkeze doğrudan taşınmaz. "
              "Simülasyon boş sistemle başlıyor ve ısınma dönemini atmadık; bu, bekleme süresini biraz düşük gösterebilir. Son olarak "
              "rasgele sayılarımız Kolmogorov testini geçti, ama ilk 3.000 sayıda ardışık sayılar arasında küçük bir korelasyon var; "
              "100.000 sayıda kayboluyor.")
text(s, 0.6, 1.3, 5.6, 0.4, "Tek koşu ne kadar oynuyor? (c = 8)", 15, NAVY, bold=True)
rows = [("Tohum X₀", "Wq (sn)")] + [(tr(M.REP_SEEDS[i], 0), tr(SEED_WQ[i], 1)) for i in range(5)] + \
       [("30 tohum aralığı", f"{tr(SEED_WQ.min(),1)} – {tr(SEED_WQ.max(),1)}")]
table(s, 0.6, 1.75, [3.2, 2.4], rows, highlight=(len(rows) - 1,), size=15, row_h=0.4)
panel(s, 0.6, 4.75, 5.6, 2.1, "Model varsayımları", [
    "Terk yok · öncelik yok · tek tip çağrı",
    "Tüm temsilciler aynı hızda, vardiya yok",
    f"Isınma atılmadı; {tr(M.N_CALLS,0)} çağrıda etkisi küçük"], size=15)
panel(s, 6.45, 1.35, 6.3, 5.5, "Neye güvenmiyoruz?", [
    f"Geliş hızı günden güne değişiyor ({DAILY.min()}–{DAILY.max()} çağrı): dakikalık sayım Poisson testini geçmiyor",
    "Tek ay, 1999, tek banka: bugüne ve başka merkeze doğrudan taşınmaz",
    f"Boş sistemle başlanıyor, ısınma atılmadı: ilk {FIRST_WAIT} çağrı hiç beklemiyor → Wq biraz düşük olabilir",
    "LCG: KS geçti ama ilk 3.000 sayıda ardışık korelasyon z = −3,1 (100.000 sayıda yok)",
    "Lognormal ≥ 10 sn veriye uyduruldu; üretimde daha kısa süreler de çıkabiliyor"], size=15)

# ================================================================ 14. Sonuç
s = new_slide("Sonuç ve sorular", "0:30", "Ertuğrul",
              "Özetle: gelişler üstel, görüşme süreleri lognormal; ürettiğimiz rasgele sayılar testleri geçti. Mevcut 8 temsilciyle "
              f"sistem kararlı ama yoğun; ortalama bekleme {tr(SCEN[8]['Wq'][0],0)} saniye ve çağrıların yalnızca yüzde "
              f"{tr(100*SCEN[8]['SL20'][0],0)}'ü 20 saniyede cevaplanıyor. Önerimiz sabah yoğun saatinde en az 9 temsilci; böylece "
              f"bekleme {tr(SCEN[9]['Wq'][0],0)} saniyeye iniyor. Yüzde 80'i 20 saniyede cevaplama hedefi varsa 10 temsilci gerekiyor. "
              "Sonuçlar kuyruk teorisiyle tutarlı ve gerçek veriye yakın. Excel dosyası, bu sunum, kod ve veri teslim paketimizde. "
              "Teşekkür ederiz, sorularınızı alabiliriz.")
stat_cards(s, [(f"{tr(SCEN[8]['Wq'][0],0)} → {tr(SCEN[9]['Wq'][0],0)} sn", "bekleme: 8 → 9 temsilci"),
               (f"{pct(SCEN[8]['SL20'][0])} → {pct(SCEN[10]['SL20'][0])}", "20 sn'de cevap: 8 → 10 temsilci"),
               (pct(SCEN[8]["util"][0]), "8 temsilcide doluluk"),
               (f"30 × {tr(M.N_CALLS,0)}", "tekrar × çağrı (Excel Veri Tablosu)")], vsize=28)
panel(s, 0.6, 2.8, 7.4, 4.05, "Ne bulduk?", [
    "Gelişler üstel (χ² kabul), görüşmeler lognormal (üstel red); LCG sayıları KS'yi geçti",
    f"8 temsilci kararlı ama yoğun: ortalama {tr(SCEN[8]['Wq'][0],0)} sn bekleme",
    "Öneri: yoğun saatte en az 9 temsilci; %80/20 hedefi için 10",
    f"Teoriyle tutarlı; gerçek {tr(REAL_WQ,0)} sn, 8 ile 9 temsilci arasında",
    "Sınırlamalar: terk, öncelik ve değişen geliş hızı modelde yok",
    "Geliştirme: terk (sabır süresi) ve vardiya planı modele eklenebilir"], size=16)
panel(s, 8.25, 2.8, 4.5, 4.05, "Teslim paketi", [
    "Excel çalışma kitabı (11 sayfa, tümü formül)",
    "Bu sunum (konuşma metni notlarda)",
    "Kod ve veri: github.com/YesilBaraN/cagri-merkezi-simulasyonu",
    [("Sorular?", {"bold": True, "color": NAVY})]], size=16)

prs.save(OUT)
tot, per = 0, {}
for sl in prs.slides:
    t = sl.notes_slide.notes_text_frame.text
    m_, s_ = t[5:9].split(":")
    sec = int(m_) * 60 + int(s_)
    tot += sec
print("kaydedildi:", OUT, "slayt:", len(prs.slides), "toplam süre: %d:%02d" % (tot // 60, tot % 60))
