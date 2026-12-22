"""Çağrı merkezi simülasyonu sunumu – kısa (≈ 7 dk, 10 slayt), slayttan okunabilir düzen.

İddia biçiminde başlık, lacivert sayı kartları, tam cümleli açık renk metin panoları, sağ üstte süre,
sağ altta anlatan kişi ve notlarda tam konuşma metni.
Tüm sayılar model.py ile hesaplanır (Excel ile birebir aynıdır; bkz. verify.py).
"""
import math
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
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
EC = {c: (M.erlang_c(LAM, 1 / ES, c) if A_ERL < c else (None, None)) for c in CS}
REAL_WQ = ag.q_time.mean()
REAL_AB = (w.outcome == "HANG").mean()
N_PHANTOM = int((win_raw.outcome == "PHANTOM").sum())
N_SHORT = int((ag.ser_time < 10).sum())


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


# ================================================================ slaytlar
# Kısa sürüm (≈ 7 dk, 10 slayt). Slayttaki cümleler okunarak anlatılabilecek biçimde yazıldı;
# notlar aynı cümlelerin bağlanmış hâlidir. Sunum peş peşe ikiye bölünür: 1–4 Baran (senaryo, veri,
# dağılımlar: kolay kısım), 5–10 Ertuğrul (rasgele sayılar, değişken üretimi, simülasyon, sonuçlar).
r8 = SCEN[8]
LO8, HI8 = r8["Wq"][0] - r8["Wq"][1], r8["Wq"][0] + r8["Wq"][1]
SZ = 20  # pano yazı boyutu: arkadan okunabilir

# ================================================================ 1. Kapak
s = new_slide(None, None, "Baran",
              "Merhaba, biz Baran Yeşilyurt ve Ertuğrul Kabaoğlu. Konumuz bir banka çağrı merkezinin simülasyonu. "
              "Gerçek veriyle şu soruya cevap aradık: sabah yoğun saatinde kaç temsilci yeterli? "
              "Senaryoyu, veriyi ve dağılımları ben; rasgele sayıları, simülasyonu ve sonuçları Ertuğrul anlatacak.")
text(s, 0.85, 2.0, 11.7, 1.3, "Çağrı Merkezi Simülasyonu", 44, NAVY, bold=True)
text(s, 0.85, 3.3, 11.7, 0.9, "Yoğun saatte kaç temsilci yeterli?", 28, TEXT)
text(s, 0.85, 4.6, 11.7, 1.9, ["Sistem Simülasyonu · Sakarya Üniversitesi · 2026 Güz · Konu 40",
                                "Baran Yeşilyurt (G231210078): senaryo, veri, dağılımlar",
                                "Ertuğrul Kabaoğlu (G231210376): rasgele sayılar, simülasyon, sonuçlar"],
     18, GRAY, spacing=8)

# ================================================================ 2. Problem
s = new_slide("Problem: yoğun saatte müşteri ne kadar bekliyor?", "0:45", "Baran",
              "Senaryomuz bir bankanın telefon çağrı merkezi. Müşteri arıyor, tek ortak kuyruğa giriyor ve boş olan temsilci "
              "çağrıyı alıyor. Hafta içi sabah 10 ile 12 arasında saatte yaklaşık 117 çağrı geliyor, bir görüşme ortalama "
              f"{tr(svd.mean(),0)} saniye sürüyor ve merkezde 8 temsilci var. Sorumuz: bu yoğun saatte kaç temsilci yeterli? "
              "Bunun için üç şeye baktık: müşterinin ortalama beklemesi, 20 saniyede cevaplanan çağrı oranı ve temsilcilerin "
              "doluluğu. Modelde kapatan müşteri yok; bu yüzden sonuçlarımız temkinli.")
stat_cards(s, [("117", "çağrı / saat (hafta içi 10–12)"), (f"{tr(svd.mean(),0)} sn", "ortalama görüşme süresi"),
               ("8", "temsilci (bugünkü durum)"), ("6 – 10", "denediğimiz temsilci sayısı")])
panel(s, 0.6, 2.8, 5.95, 4.05, "Senaryo", [
    "Müşteri arar ve tek ortak kuyruğa girer.",
    "Boş olan temsilci çağrıyı alır; ilk gelen ilk hizmet alır.",
    "Soru: sabah yoğun saatinde kaç temsilci yeterli?"], size=SZ)
panel(s, 6.8, 2.8, 5.95, 4.05, "Neye bakıyoruz?", [
    "Müşteri ortalama kaç saniye bekliyor?",
    "Çağrıların ne kadarı 20 saniyede cevaplanıyor? (hedef %80)",
    "Temsilciler zamanın ne kadarında meşgul?",
    "Modelde kapatan müşteri yok → sonuçlar temkinli."], size=SZ)

# ================================================================ 3. Veri
s = new_slide("Veri: gerçek bir bankanın çağrıları (Ocak 1999)", "0:35", "Baran",
              "Verimiz gerçek: Technion'un yayımladığı Anonymous Bank çağrı merkezi verisi. Ocak 1999'da 31.599 çağrı var; "
              f"bunların {tr(len(win_raw),0)} tanesi hafta içi sabah 10 ile 12 arasında. Gerçek çağrı olmayan {N_PHANTOM} sanal "
              f"kaydı ve 10 saniyeden kısa {N_SHORT} görüşmeyi çıkardık. Sonuçta {tr(len(ia),0)} geliş arası süre ve "
              f"{tr(len(svd),0)} görüşme süresiyle çalıştık.")
rows = [("Veri adımı", "Kayıt", "Ne yaptık?"),
        ("Ocak 1999, tüm çağrılar", "31.599", "Tek ay kullandık"),
        ("Hafta içi 10:00–12:00", tr(len(win_raw), 0), "Yoğun saati seçtik"),
        ("Sanal (gerçek olmayan) kayıt", str(N_PHANTOM), "Çıkardık"),
        ("10 sn'den kısa görüşme", str(N_SHORT), "Çıkardık (hat kopması)")]
table(s, 0.6, 1.35, [5.0, 2.0, 5.15], rows, size=17, row_h=0.5, left_cols=(2,))
panel(s, 0.6, 4.25, 12.15, 2.6, "Kısaca", [
    "Kaynak: \"Anonymous Bank\" çağrı merkezi verisi, Technion (1999), akademik kullanım serbest.",
    f"Elimizde {tr(len(ia),0)} geliş arası süre ve {tr(len(svd),0)} görüşme süresi kaldı.",
    "Bu iki süre, simülasyonun girdisi oldu."], size=SZ)

# ================================================================ 4. Dağılımlar
lg, ex = T_SV["logn"], T_SV["expo"]
s = new_slide("Gelişler üstel, görüşme süreleri lognormal", "0:50", "Baran",
              "Önce sürelerin hangi dağılıma uyduğunu Ki-kare testiyle bulduk. Soldaki grafik geliş arası süreler: gözlenen ve "
              f"üstel dağılımın beklediği sütunlar neredeyse aynı; ki-kare {tr(T_IA['stat'])}, kritik değer {tr(T_IA['crit'])}; "
              "ki-kare daha küçük, yani üstel kabul. Sağdaki grafik görüşme süreleri. Burada üstel dağılım reddedildi, lognormal kabul edildi: "
              f"ki-kare {tr(lg['stat'])}, kritik değer {tr(lg['crit'])}. Kural basit: ki-kare kritik değerden küçükse dağılımı kabul ederiz. "
              "Buradan sonrasını, yani rasgele sayıları, simülasyonu ve sonuçları Ertuğrul anlatacak.")
for x0, tt, cats, obs, exp_, lab in [
        (0.6, "Geliş arası süre (sn)", [f"{k*10}" for k in range(M.IA_BINS)], T_IA["obs"], T_IA["exp"], "Üstel beklenen"),
        (6.75, "Görüşme süresi (sn)", [f"{10+50*k}" for k in range(M.SV_BINS)], lg["obs"], lg["exp"], "Lognormal beklenen")]:
    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series("Gözlenen", [int(v) for v in obs])
    cd.add_series(lab, [round(float(v), 1) for v in exp_])
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x0), Inches(1.3), Inches(6.0), Inches(3.1), cd).chart
    style_chart(ch, title=tt)
    fill_series(ch, [NAVY, SKY])
    ch.plots[0].gap_width = 40
rows = [("Süre", "Dağılım", "χ²", "Kritik", "Karar"),
        ("Geliş arası", "Üstel", tr(T_IA["stat"]), tr(T_IA["crit"]), "Kabul"),
        ("Görüşme", "Lognormal", tr(lg["stat"]), tr(lg["crit"]), "Kabul"),
        ("Görüşme", "Üstel", tr(ex["stat"], 1), tr(ex["crit"]), "Red")]
table(s, 0.6, 4.6, [1.6, 1.6, 1.05, 1.05, 1.0], rows, highlight=(1, 2), size=16, row_h=0.56, right_from=2, left_cols=(4,))
panel(s, 7.15, 4.6, 5.6, 2.25, "Kural", [
    "χ² kritik değerden küçükse dağılımı kabul ederiz.",
    f"Ortalama geliş arası {tr(T_IA['mean'])} sn, ortalama görüşme {tr(svd.mean(),0)} sn."], size=17)

# ================================================================ 5. Rasgele sayılar
s = new_slide("Rasgele sayıları kendimiz ürettik ve test ettik", "0:50", "Ertuğrul",
              "Simülasyon için rasgele sayıları Excel'in hazır fonksiyonuyla değil, kendi üretecimizle ürettik: a çarpı X artı c, "
              f"mod m. Toplam {tr(M.N_RANDOM,0)} sayı ürettik. Bu sayıların 0 ile 1 arasında düzgün dağılıp dağılmadığını "
              "Kolmogorov-Smirnov testiyle sınadık. Test, sayıların olması gereken dağılımdan en büyük sapmasına, yani D'ye bakar. "
              f"100 sayıda D {tr(max(KS100[:2]),3)}, kritik değer {tr(KS100[2],3)}; 3.000 sayıda D {tr(max(KS3000[:2]),3)}, kritik "
              f"{tr(KS3000[2],3)}. İkisinde de D kritik değerden küçük, yani sayılarımız düzgün.")
rounded(s, 0.6, 1.35, 6.0, 1.15, NAVY, 0.08)
text(s, 0.85, 1.45, 5.6, 1.0, [[("X(i+1) = (a·X(i) + c) mod m", {"bold": True, "size": 26})],
                                [("R(i) = X(i) / m  →  0 ile 1 arası sayı", {"size": 18})]], 26, WHITE, spacing=2)
table(s, 0.6, 2.75, [1.6, 4.4], [("Parametre", "Değer"),
                                 ("a", tr(M.LCG_A, 0)),
                                 ("c", tr(M.LCG_C, 0)),
                                 ("m", "2³² = 4.294.967.296"),
                                 ("X₀", f"{tr(M.LCG_X0, 0)} (başlangıç tohumu)")],
      size=16, row_h=0.44, right_from=9, bold_cols=(0,))
panel(s, 0.6, 5.15, 6.0, 1.7, "Neden kendimiz?", [
    "Ödev istiyor; ayrıca aynı tohumla aynı sonuç tekrar elde edilir.",
    f"Toplam {tr(M.N_RANDOM,0)} sayı üretildi."], size=17)
table(s, 6.95, 1.35, [1.6, 1.3, 1.6, 1.3], [("Sayı adedi", "D", "D kritik", "Karar"),
                                            ("100", tr(max(KS100[:2]), 3), tr(KS100[2], 3), "Kabul"),
                                            (tr(M.KS_N, 0), tr(max(KS3000[:2]), 3), tr(KS3000[2], 3), "Kabul")],
      size=16, row_h=0.5, left_cols=(3,))
panel(s, 6.95, 3.05, 5.8, 3.8, "Kolmogorov-Smirnov testi", [
    "Soru: sayılar 0 ile 1 arasında eşit dağılmış mı?",
    "D: sayıların olması gereken dağılımdan en büyük sapması.",
    "D kritik değerden küçükse sayılar düzgündür.",
    [("Sonuç: iki testte de geçti.", {"bold": True, "color": NAVY})]], size=SZ)

# ================================================================ 6. Değişken üretimi
s = new_slide("Rasgele sayıdan gerçekçi süreye", "0:40", "Ertuğrul",
              "Sonra bu 0 ile 1 arasındaki sayıları gerçek sürelere çevirdik. Geliş arası süre üstel olduğu için ters dönüşüm "
              f"kullandık: x eşittir eksi {tr(T_IA['mean'])} çarpı ln 1 eksi R. Ürettiğimiz sürelerin ortalaması {tr(IAV.mean())} "
              f"saniye, veride {tr(T_IA['mean'])}. Görüşme süresi lognormal; bunun ters fonksiyonu yazılamadığı için kabul-reddet "
              "yöntemiyle önce normal dağılımlı bir sayı ürettik, sonra onu görüşme süresine çevirdik. Denemelerin yüzde "
              f"{tr(100*ACC.mean(),0)}'sı kabul edildi; teoride de yüzde 76.")
stat_cards(s, [(f"{tr(IAV.mean())} sn", f"üretilen geliş arası ort. (veri {tr(T_IA['mean'])})"),
               (f"{tr(SVV.mean(),0)} sn", f"üretilen görüşme ort. (veri {tr(svd.mean(),0)})"),
               (pct(ACC.mean(), 0), "kabul-reddet kabul oranı (teoride %76)")])
panel(s, 0.6, 2.8, 5.95, 4.05, "Geliş arası: ters dönüşüm", [
    [("x = −" + tr(T_IA["mean"]) + " · ln(1 − R)", {"bold": True})],
    "Üstel dağılımın formülü tersine çevrilebiliyor.",
    "Her çağrı için bir R → bir geliş arası süre."], size=SZ)
panel(s, 6.8, 2.8, 5.95, 4.05, "Görüşme süresi: kabul-reddet", [
    "Lognormalin formülü tersine çevrilemiyor.",
    "Önce normal sayı Z üretilir; uygun değilse atılır, yeniden denenir.",
    [("Görüşme süresi S = e^(μ + σ·Z)", {"bold": True})]], size=SZ)

# ================================================================ 7. Simülasyon tablosu
pick = DET[:1] + [None] + DET[FIRST_WAIT - 1:FIRST_WAIT + 3]
s = new_slide("Simülasyon tablosu: her çağrı bir satır", "0:40", "Ertuğrul",
              "Ürettiğimiz sürelerle Excel'de simülasyon tablosunu kurduk. Her çağrı bir satır: geliş zamanı, hizmete başlama, "
              "bekleme ve bitiş. Çağrı en erken boşalan temsilciye gidiyor; temsilcilerin hepsi doluysa bekliyor. İlk çağrılarda "
              f"kimse beklemiyor; {FIRST_WAIT+1}. çağrıda 8 temsilcinin hepsi dolu ve ilk bekleme başlıyor, tabloda renkli satırlar. "
              f"Tablo {tr(M.N_CALLS,0)} satır ve temsilci sayısı sarı hücreden değiştirilebiliyor. Şimdi sonuçlara bakalım.")
rows = [("Çağrı", "Geliş", "Hizmet", "Temsilci", "Başlama", "Bekleme", "Bitiş")]
hl = []
for r_ in pick:
    if r_ is None:
        rows.append(("…",) * 7)
    else:
        rows.append((str(r_[0]), tr(r_[2]), tr(r_[3]), str(r_[4]), tr(r_[5]), tr(r_[6]), tr(r_[7])))
        if r_[6] > 0:
            hl.append(len(rows) - 1)
table(s, 0.6, 1.35, [1.3, 1.85, 1.65, 1.4, 1.95, 1.75, 2.25], rows, highlight=tuple(hl), size=16, row_h=0.44)
panel(s, 0.6, 4.65, 12.15, 2.2, "Tablo nasıl çalışıyor?", [
    "Çağrı, en erken boşalan temsilciye gider; hepsi doluysa bekler.",
    "Bekleme = hizmete başlama − geliş zamanı.",
    f"{FIRST_WAIT+1}. çağrıda 8 temsilcinin hepsi dolu: ilk bekleme (renkli satırlar)."], size=SZ)

# ================================================================ 8. Sonuç c = 8
s = new_slide(f"Bugünkü 8 temsilciyle ortalama bekleme {tr(r8['Wq'][0],0)} sn", "0:45", "Ertuğrul",
              "Bugünkü durum olan 8 temsilciyle başlayalım. Tek bir koşu şansa bağlı olduğu için simülasyonu 30 kez, her seferinde "
              f"farklı rasgele sayılarla çalıştırdık. Müşteri ortalama {tr(r8['Wq'][0],0)} saniye bekliyor; temsilci doluluğu "
              f"yüzde {tr(100*r8['util'][0],0)}. 20 saniyede cevaplanan çağrı oranı yüzde {tr(100*r8['SL20'][0],0)}; "
              f"hedef yüzde 80. Sonucumuz güvenilir mi? Kuyruk teorisinin formülü {tr(EC[8][1],0)} saniye veriyor, bizim güven "
              f"aralığımızın içinde. Gerçek veride bekleme {tr(REAL_WQ,0)} saniye; gerçekte müşterilerin bir kısmı kapattığı için "
              "kuyruk daha kısa.")
stat_cards(s, [(f"{tr(r8['Wq'][0],0)} sn", "ortalama bekleme"),
               (pct(r8["util"][0]), "temsilci doluluğu"),
               (pct(r8["SL20"][0]), "20 sn'de cevap (hedef %80)"),
               ("30", "tekrar × 2.000 çağrı")])
panel(s, 0.6, 2.8, 5.95, 4.05, "Nasıl ölçtük?", [
    "Simülasyonu 30 kez, her seferinde farklı rasgele sayılarla çalıştırdık.",
    "Sonuç, 30 tekrarın ortalamasıdır.",
    f"%95 güven aralığı: {tr(LO8,0)} – {tr(HI8,0)} sn."], size=SZ)
panel(s, 6.8, 2.8, 5.95, 4.05, "Sonuç güvenilir mi?", [
    f"Kuyruk teorisi formülü (Erlang C): {tr(EC[8][1],0)} sn → aralığın içinde.",
    f"Gerçek veride bekleme {tr(REAL_WQ,0)} sn.",
    f"Fark: gerçekte kapatan müşteriler ({pct(REAL_AB)}) kuyruğu kısaltıyor."], size=SZ)

# ================================================================ 9. Senaryo analizi
s = new_slide("Bir temsilci daha: bekleme üçte birine iniyor", "0:50", "Ertuğrul",
              "Aynı 30 tekrarı 6'dan 10'a kadar her temsilci sayısı için yaptık. 6 temsilci yetmiyor: gelen iş kapasiteden fazla, "
              f"kuyruk sürekli büyüyor. 7 temsilcide bekleme {tr(SCEN[7]['Wq'][0],0)} saniye. 8'den 9'a geçince bekleme "
              f"{tr(SCEN[8]['Wq'][0],0)} saniyeden {tr(SCEN[9]['Wq'][0],0)} saniyeye iniyor; yani tek bir temsilci büyük fark "
              "yaratıyor. Çağrıların yüzde 80'ini 20 saniyede cevaplama hedefini ise ancak 10 temsilci tutturuyor.")
rows = [("Temsilci", "Ort. bekleme", "20 sn'de cevap", "Doluluk")]
for c in CS:
    rows.append((str(c), "yetmiyor" if c == 6 else f"{tr(SCEN[c]['Wq'][0],0)} sn", pct(SCEN[c]["SL20"][0]), pct(SCEN[c]["util"][0])))
table(s, 0.6, 1.35, [1.5, 2.0, 2.1, 1.6], rows, highlight=(3,), size=17, row_h=0.5, left_cols=())
cd = CategoryChartData()
cd.categories = [f"{c} temsilci" for c in CS[2:]]
cd.add_series("Ort. bekleme (sn)", [round(SCEN[c]["Wq"][0], 2) for c in CS[2:]])
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(8.1), Inches(1.3), Inches(4.65), Inches(3.0), cd).chart
style_chart(ch, legend=False, title="Ortalama bekleme (sn)")
fill_series(ch, [NAVY])
pl = ch.plots[0]
pl.gap_width = 60
pl.has_data_labels = True
pl.data_labels.number_format = '0" sn"'
pl.data_labels.number_format_is_linked = False
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
pl.data_labels.font.size = Pt(13)
pl.data_labels.font.bold = True
pl.data_labels.font.color.rgb = TEXT
panel(s, 0.6, 4.6, 12.15, 2.25, "Ne gördük?", [
    "6 temsilci yetmiyor: kuyruk sürekli büyüyor.",
    f"8'den 9'a geçince bekleme {tr(SCEN[8]['Wq'][0],0)} sn'den {tr(SCEN[9]['Wq'][0],0)} sn'ye iniyor.",
    f"%80'i 20 saniyede cevaplama hedefini ancak 10 temsilci tutturuyor ({pct(SCEN[10]['SL20'][0])})."], size=SZ)

# ================================================================ 10. Sonuç
s = new_slide("Sonuç: yoğun saatte en az 9 temsilci", "0:30", "Ertuğrul",
              f"Özetle: bugünkü 8 temsilciyle sistem çalışıyor ama müşteri ortalama {tr(SCEN[8]['Wq'][0],0)} saniye bekliyor. "
              "Önerimiz sabah yoğun saatinde en az 9 temsilci; yüzde 80'i 20 saniyede cevaplama hedefi varsa 10 temsilci. "
              "Modeli geliştirmek için kapatan müşteriler ve vardiyalar eklenebilir. Teşekkür ederiz, sorularınızı alabiliriz.")
panel(s, 0.6, 1.35, 6.55, 5.5, "Ne bulduk?", [
    "Gelişler üstel, görüşme süreleri lognormal dağılıyor.",
    "Kendi ürettiğimiz rasgele sayılar testi geçti.",
    f"8 temsilciyle müşteri ortalama {tr(SCEN[8]['Wq'][0],0)} sn bekliyor.",
    "Eksik: modelde kapatan müşteri ve vardiya yok."], size=SZ)
rounded(s, 7.4, 1.35, 5.35, 5.5, NAVY, 0.05)
text(s, 7.7, 1.6, 4.8, 0.5, "Öneri", 20, WHITE, bold=True)
text(s, 7.7, 2.3, 4.8, 3.2, [[("En az 9 temsilci", {"bold": True, "size": 30})],
                              [(f"bekleme {tr(SCEN[8]['Wq'][0],0)} → {tr(SCEN[9]['Wq'][0],0)} sn", {"size": 18})],
                              [("%80/20 hedefi için 10", {"bold": True, "size": 30})],
                              [(f"20 sn'de cevap {pct(SCEN[10]['SL20'][0])}", {"size": 18})]], 18, WHITE, spacing=10)
text(s, 7.7, 5.7, 4.8, 0.8, "Teşekkürler · Sorular?", 22, WHITE, bold=True)

prs.save(OUT)
tot, per = 0, {}
for sl in prs.slides:
    t = sl.notes_slide.notes_text_frame.text
    m_, s_ = t[5:9].split(":")
    sec = int(m_) * 60 + int(s_)
    tot += sec
print("kaydedildi:", OUT, "slayt:", len(prs.slides), "toplam süre: %d:%02d" % (tot // 60, tot % 60))
