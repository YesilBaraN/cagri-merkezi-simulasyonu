"""Çağrı merkezi simülasyonu Excel çalışma kitabını oluşturur (tüm hesaplar Excel formülüdür)."""
import math
import sys
from pathlib import Path

import numpy as np

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import model as M  # noqa: E402

OUT = M.SUNUM / "Cagri_Merkezi_Simulasyonu.xlsx"

FONT = "Arial"
F_N = Font(name=FONT, size=10)
F_B = Font(name=FONT, size=10, bold=True)
F_T = Font(name=FONT, size=14, bold=True, color="1F3864")
F_S = Font(name=FONT, size=11, bold=True, color="1F3864")
F_IN = Font(name=FONT, size=10, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_NOTE = Font(name=FONT, size=9, italic=True, color="595959")
F_HDR = Font(name=FONT, size=10, bold=True, color="FFFFFF")
FILL_HDR = PatternFill("solid", fgColor="1F3864")
FILL_IN = PatternFill("solid", fgColor="FFFF00")
FILL_RES = PatternFill("solid", fgColor="E2EFDA")
FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

wb = Workbook()
wb._named_styles["Normal"].font = Font(name=FONT, size=10)


def put(ws, ref, value, font=F_N, fmt=None, fill=None, border=False, align=None):
    c = ws[ref]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = BOX
    if align:
        c.alignment = align
    return c


def header(ws, row, col, labels, widths=None):
    for j, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + j, value=lab)
        c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, BOX
        if widths:
            ws.column_dimensions[get_column_letter(col + j)].width = widths[j]
    ws.row_dimensions[row].height = 30


def kv(ws, row, label, formula, fmt=None, font=F_N, fill=None, note=None, lc="A", vc="B", nc="C"):
    put(ws, f"{lc}{row}", label, F_B, border=True)
    put(ws, f"{vc}{row}", formula, font, fmt, fill, border=True)
    if note:
        put(ws, f"{nc}{row}", note, F_NOTE)


def chart_style(ch, title, xt, yt):
    ch.title = title
    ch.x_axis.title = xt
    ch.y_axis.title = yt
    ch.roundedCorners = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.legend.position = "b"
    ch.legend.overlay = False
    for t in (ch.title, ch.x_axis.title, ch.y_axis.title):
        t.overlay = False
    ch.varyColors = False
    ch.height, ch.width = 9, 18


# ---------------------------------------------------------------- veri
w = M.load_window()
NV = len(w)
V0, V1 = 5, 5 + NV - 1
VR = lambda col: f"Veri!${col}${V0}:${col}${V1}"  # noqa: E731

# ================================================================ Senaryo
ws = wb.active
ws.title = "Senaryo"
ws.column_dimensions["A"].width = 34
ws.column_dimensions["B"].width = 18
ws.column_dimensions["C"].width = 80
put(ws, "A1", "ÇAĞRI MERKEZİ SİMÜLASYONU", F_T)
put(ws, "A2", "Sistem Simülasyonu Dersi – 2026 Güz Dönemi Projesi (Konu No: 40)", F_NOTE)

r = 4
put(ws, f"A{r}", "1. Simülasyon Senaryosu", F_S); r += 1
scenario = [
    ("Sistem", "Bir bankanın telefon çağrı merkezi. Müşteriler bankayı arar, kısa bir sesli yanıt sistemi (VRU) "
               "aşamasından sonra canlı temsilciye bağlanmak için kuyruğa girer."),
    ("Varlıklar (entity)", "Gelen telefon çağrıları (müşteriler)."),
    ("Kaynaklar (resource)", "c adet paralel çalışan müşteri temsilcisi (temel senaryo: c = 8 temsilci pozisyonu)."),
    ("Kuyruk disiplini", "Tek ortak kuyruk, İlk Gelen İlk Hizmet Alır (FIFO). Boşta birden fazla temsilci varsa "
                         "en uzun süredir boşta bekleyen temsilci çağrıyı alır."),
    ("Olaylar", "(1) Çağrı gelişi, (2) Hizmete başlama (temsilcinin açması), (3) Hizmet bitişi (temsilcinin boşalması)."),
    ("Kuyruk modeli", "M / G / c : Poisson gelişler (üstel geliş arası süreler), lognormal hizmet süreleri, c paralel sunucu."),
    ("Çalışılan zaman dilimi", "Hafta içi (Pazar–Perşembe) 10:00–12:00 sabah yoğun saatleri; bu aralıkta geliş hızı "
                               "yaklaşık sabittir (saatte ≈117 çağrı)."),
    ("Amaç", "Müşterilerin ortalama bekleme süresini, kuyruk uzunluğunu, temsilci doluluk oranını ve hizmet seviyesini "
             "(20 sn içinde cevaplanan çağrı oranı) ölçmek; temsilci sayısı kararının etkisini incelemek."),
]
for k, v in scenario:
    put(ws, f"A{r}", k, F_B, border=True, align=WRAP)
    ws.merge_cells(f"B{r}:C{r}")
    put(ws, f"B{r}", v, F_N, border=True, align=WRAP)
    ws.row_dimensions[r].height = 30
    r += 1

r += 1
put(ws, f"A{r}", "Varsayımlar", F_S); r += 1
assumptions = [
    "Çağrılar birbirinden bağımsız gelir; çalışılan 2 saatlik pencerede geliş hızı sabittir (durağan Poisson süreci).",
    "Kuyrukta bekleyen müşteri kapatmaz (terk yok) – gerçek verideki %13 terk modele alınmamıştır, bu nedenle model kötümser (temkinli) sonuç verir.",
    "Tüm temsilciler aynı hızda çalışır, öncelikli müşteri ayrımı ve çağrı tipi ayrımı yapılmaz.",
    "10 saniyeden kısa hizmetler (aktarma / hat kopması kaynaklı ölçüm hataları) hizmet süresi analizine alınmamıştır.",
    "Simülasyon boş sistemle başlar (t = 0'da kuyrukta ve temsilcide çağrı yok); " f"{M.N_CALLS} çağrı simüle edilir; sonuçlar 30 bağımsız tekrarla doğrulanır.",
]
for a in assumptions:
    ws.merge_cells(f"A{r}:C{r}")
    put(ws, f"A{r}", "• " + a, F_N, align=WRAP)
    ws.row_dimensions[r].height = 26
    r += 1

r += 1
put(ws, f"A{r}", "2. Veri Seti", F_S); r += 1
ds = [
    ("Kaynak", "\"Anonymous Bank\" Call-Center Data – I. Guedj & A. Mandelbaum, Technion (İsrail Teknoloji Enstitüsü), 1999."),
    ("Erişim", "https://www.math-stat.unibe.ch/studium/skripten_und_lehrmaterial/datensaetze_imsv/callcenter/index_ger.html"),
    ("Kullanılan dosya", "January.txt (Ocak 1999) – 31.599 çağrı kaydı, her kayıtta 17 alan (giriş saati, kuyruk süresi, hizmet süresi, sonuç vb.)."),
    ("Filtre", "Hafta içi günler, 10:00–12:00 arası, PHANTOM (sanal) kayıtlar hariç → Veri sayfası."),
]
for k, v in ds:
    put(ws, f"A{r}", k, F_B, border=True, align=WRAP)
    ws.merge_cells(f"B{r}:C{r}")
    put(ws, f"B{r}", v, F_N, border=True, align=WRAP)
    ws.row_dimensions[r].height = 28
    r += 1
kv(ws, r, "Penceredeki çağrı kaydı", f"=COUNTA({VR('A')})", "#,##0", F_LINK); r += 1
kv(ws, r, "Gün sayısı", "=COUNTIF(" + VR("F") + ",\"\")", "0", F_LINK, note="Her günün ilk çağrısının geliş arası boştur."); r += 1

r += 1
put(ws, f"A{r}", "Model Parametreleri (diğer sayfalardan bağlantılı)", F_S); r += 1
PARAM_ROW = r
kv(ws, r, "Ortalama geliş arası (sn)", "=Gelis_KiKare!B5", "0.00", F_LINK, note="Üstel dağılım, Ki-kare ile test edildi"); r += 1
kv(ws, r, "Geliş hızı λ (çağrı/saat)", "=3600/B" + str(r - 1), "0.0", F_N); r += 1
kv(ws, r, "Hizmet süresi ln-ortalama μ", "=Hizmet_KiKare!B10", "0.0000", F_LINK, note="Lognormal dağılım, Ki-kare ile test edildi"); r += 1
kv(ws, r, "Hizmet süresi ln-std σ", "=Hizmet_KiKare!B11", "0.0000", F_LINK); r += 1
kv(ws, r, "Ortalama hizmet süresi (sn)", "=Hizmet_KiKare!B12", "0.00", F_LINK); r += 1
kv(ws, r, "Temsilci sayısı c", "=Simulasyon!B3", "0", F_LINK, note="Simulasyon sayfasındaki sarı hücreden değiştirilebilir (1–10)"); r += 1

r += 1
put(ws, f"A{r}", "Sayfa Rehberi (ödev maddeleri)", F_S); r += 1
guide = [
    ("Senaryo", "Madde 1 – Senaryo, varsayımlar, veri kaynağı"),
    ("Veri", "Madde 2 – İnternetten alınan veri setinin kullanılan kısmı"),
    ("Gelis_KiKare", "Madde 3 – Geliş arası süre histogramı, üstel dağılım, Ki-kare testi"),
    ("Hizmet_KiKare", "Madde 3 – Hizmet süresi histogramı, lognormal (ve üstel) dağılım, Ki-kare testi"),
    ("LCG", "Madde 4 – Rasgele sayı üretimi: X(i+1) = (a·X(i) + c) mod m"),
    ("Kolmogorov", "Madde 4 – Kolmogorov-Smirnov düzgünlük testi"),
    ("Ters_Donusum", "Madde 5 – Ters dönüşüm yöntemiyle üstel geliş arası süre üretimi"),
    ("Kabul_Red", "Madde 5 – Kabul-Reddet yöntemiyle lognormal hizmet süresi üretimi"),
    ("Simulasyon", f"Madde 6 – Simülasyon tablosu ({M.N_CALLS} çağrı, c temsilci)"),
    ("Tekrarlar", "Madde 7 – 30 bağımsız tekrar ve temsilci senaryoları (Excel Veri Tablosu)"),
    ("Analiz", "Madde 7 – Sistem analizi, teorik karşılaştırma, senaryo analizi"),
]
for k, v in guide:
    put(ws, f"A{r}", k, F_B, border=True)
    ws.merge_cells(f"B{r}:C{r}")
    put(ws, f"B{r}", v, F_N, border=True)
    r += 1
r += 1
put(ws, f"A{r}", "Renk kodu: mavi yazı = sabit girdi, yeşil yazı = başka sayfadan bağlantı, siyah = formül, "
                 "sarı dolgu = değiştirilebilir parametre.", F_NOTE)

# ================================================================ Veri
ws = wb.create_sheet("Veri")
put(ws, "A1", "VERİ SETİ – Anonymous Bank çağrı merkezi, Ocak 1999, hafta içi 10:00–12:00", F_T)
put(ws, "A2", "Kaynak: Guedj & Mandelbaum (Technion), January.txt. Mavi sütunlar ham veridir; siyah sütunlar formüldür.", F_NOTE)
cols = ["Sıra", "Tarih (YYAAGG)", "Gün", "Giriş saati", "Giriş (sn)", "Geliş arası (sn)", "Çağrı tipi",
        "Sonuç", "Kuyruk süresi (sn)", "Hizmet süresi (sn)", "Analiz hizmet süresi (sn)", "ln(hizmet)"]
header(ws, 4, 1, cols, [7, 14, 12, 11, 10, 13, 10, 10, 13, 13, 15, 11])
day_tr = {"sunday": "Pazar", "monday": "Pazartesi", "tuesday": "Salı", "wednesday": "Çarşamba", "thursday": "Perşembe"}
for i, row in enumerate(w.itertuples(index=False)):
    rr = V0 + i
    ws.cell(rr, 1, i + 1).font = F_N
    ws.cell(rr, 2, int(row.date)).font = F_IN
    ws.cell(rr, 3, day_tr[getattr(row, "_17")]).font = F_IN
    ws.cell(rr, 4, row.vru_entry).font = F_IN
    ws.cell(rr, 5, int(row.t)).font = F_IN
    ws.cell(rr, 6, "" if i == 0 else f'=IF(B{rr}=B{rr-1},E{rr}-E{rr-1},"")').font = F_N
    ws.cell(rr, 7, row.type).font = F_IN
    ws.cell(rr, 8, row.outcome).font = F_IN
    ws.cell(rr, 9, int(row.q_time)).font = F_IN
    ws.cell(rr, 10, int(row.ser_time)).font = F_IN
    ws.cell(rr, 11, f'=IF(AND(H{rr}="AGENT",J{rr}>={M.MIN_SERVICE}),J{rr},"")').font = F_N
    ws.cell(rr, 12, f'=IF(K{rr}="","",LN(K{rr}))').font = F_N
    ws.cell(rr, 12).number_format = "0.0000"
ws.freeze_panes = "A5"

# ================================================================ Gelis_KiKare
ws = wb.create_sheet("Gelis_KiKare")
ws.column_dimensions["A"].width = 30
for col, wd in zip("BCDEFGH", [14, 12, 12, 13, 13, 13, 14]):
    ws.column_dimensions[col].width = wd
put(ws, "A1", "GELİŞLER ARASI SÜRE – HİSTOGRAM, ÜSTEL DAĞILIM ve Kİ-KARE TESTİ", F_T)
IA = VR("F")
kv(ws, 3, "Gözlem sayısı n", f"=COUNT({IA})", "#,##0")
kv(ws, 4, "En küçük / en büyük (sn)", f'=MIN({IA})&" / "&MAX({IA})')
kv(ws, 5, "Ortalama x̄ (sn)", f"=AVERAGE({IA})", "0.0000", fill=FILL_RES)
kv(ws, 6, "Standart sapma s (sn)", f"=STDEV({IA})", "0.0000")
kv(ws, 7, "Değişim katsayısı s/x̄", "=B6/B5", "0.000", note="Üstel dağılımda ≈ 1 olmalı")
kv(ws, 8, "Medyan (sn)", f"=MEDIAN({IA})", "0.0", note="Üstelde medyan = x̄·ln2")
kv(ws, 9, "λ = 1/x̄ (çağrı/sn)", "=1/B5", "0.000000", note="Üstel dağılımın tek parametresi (en çok olabilirlik)")
kv(ws, 10, "λ (çağrı/saat)", "=3600*B9", "0.0")
put(ws, "A12", "H0: Geliş arası süreler λ parametreli üstel dağılıma uyar.   H1: Uymaz.   "
                "F(x) = 1 − e^(−λx). Süreler saniyeye yuvarlandığından sınıf sınırları x.5 alınmıştır.", F_NOTE)
H_ROW = 14
header(ws, H_ROW, 1, ["Sınıf (sn)", "Alt sınır", "Üst sınır", "Gözlenen Oi", "Olasılık pi", "Beklenen Ei", "(Oi−Ei)²/Ei"])
r0 = H_ROW + 1
for k in range(M.IA_BINS):
    rr = r0 + k
    lo = 0 if k == 0 else k * M.IA_BIN_W - 0.5
    last = k == M.IA_BINS - 1
    lab = f"{k*M.IA_BIN_W}+" if last else f"{k*M.IA_BIN_W}–{k*M.IA_BIN_W+M.IA_BIN_W-1}"
    put(ws, f"A{rr}", lab, F_N, border=True, align=CENTER)
    put(ws, f"B{rr}", lo, F_IN, "0.0", border=True)
    put(ws, f"C{rr}", "∞" if last else f"=B{rr+1}", F_N, "0.0", border=True, align=Alignment(horizontal="right"))
    if last:
        put(ws, f"D{rr}", f'=COUNTIF({IA},">="&B{rr})', border=True)
        put(ws, f"E{rr}", f"=EXP(-B{rr}/$B$5)", fmt="0.00000", border=True)
    else:
        put(ws, f"D{rr}", f'=COUNTIFS({IA},">="&B{rr},{IA},"<"&C{rr})', border=True)
        put(ws, f"E{rr}", f"=EXP(-B{rr}/$B$5)-EXP(-C{rr}/$B$5)", fmt="0.00000", border=True)
    put(ws, f"F{rr}", f"=$B$3*E{rr}", fmt="0.00", border=True)
    put(ws, f"G{rr}", f"=(D{rr}-F{rr})^2/F{rr}", fmt="0.0000", border=True)
rl = r0 + M.IA_BINS - 1
rt = rl + 1
put(ws, f"A{rt}", "TOPLAM", F_B, border=True)
for col, fmt in (("D", "#,##0"), ("E", "0.0000"), ("F", "#,##0.00"), ("G", "0.0000")):
    put(ws, f"{col}{rt}", f"=SUM({col}{r0}:{col}{rl})", F_B, fmt, FILL_SUB, border=True)
res = rt + 2
put(ws, f"A{res}", "Test Sonucu", F_S)
kv(ws, res + 1, "χ² hesap", f"=G{rt}", "0.0000", fill=FILL_RES)
kv(ws, res + 2, "Sınıf sayısı k", f"=COUNT(B{r0}:B{rl})", "0")
kv(ws, res + 3, "Tahmin edilen parametre sayısı", 1, "0", F_IN, note="λ")
kv(ws, res + 4, "Serbestlik derecesi (k−1−1)", f"=B{res+2}-1-B{res+3}", "0")
kv(ws, res + 5, "Anlamlılık düzeyi α", 0.05, "0.00", F_IN, FILL_IN)
kv(ws, res + 6, "χ² kritik (tablo)", f"=CHIINV(B{res+5},B{res+4})", "0.0000")
kv(ws, res + 7, "p-değeri", f"=CHIDIST(B{res+1},B{res+4})", "0.0000")
kv(ws, res + 8, "En küçük beklenen frekans", f"=MIN(F{r0}:F{rl})", "0.00", note="Tüm Ei ≥ 5 koşulu sağlanmalı")
kv(ws, res + 9, "KARAR", f'=IF(B{res+1}<B{res+6},"H0 KABUL – geliş arası süreler üstel dağılıma uyuyor","H0 RED – üstel dağılım uygun değil")',
   font=F_B, fill=FILL_RES)
ws.merge_cells(f"B{res+9}:G{res+9}")
IA_RES = res
ch = BarChart()
ch.type = "col"
ch.grouping = "clustered"
ch.add_data(Reference(ws, min_col=4, min_row=H_ROW, max_row=rl), titles_from_data=True)
ch.add_data(Reference(ws, min_col=6, min_row=H_ROW, max_row=rl), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=rl))
chart_style(ch, "Geliş arası süre histogramı: gözlenen vs üstel beklenen", "Geliş arası süre (sn)", "Frekans")
ch.gapWidth = 40
ws.add_chart(ch, "I3")

# ================================================================ Hizmet_KiKare
ws = wb.create_sheet("Hizmet_KiKare")
ws.column_dimensions["A"].width = 32
for col in "BCDEFGHIJ":
    ws.column_dimensions[col].width = 13
put(ws, "A1", "HİZMET SÜRESİ – HİSTOGRAM, LOGNORMAL / ÜSTEL DAĞILIM ve Kİ-KARE TESTİ", F_T)
SV, LS = VR("K"), VR("L")
kv(ws, 3, "Gözlem sayısı n", f"=COUNT({SV})", "#,##0", note=f"Temsilciye bağlanan ve ≥ {M.MIN_SERVICE} sn süren çağrılar")
kv(ws, 4, "En küçük / en büyük (sn)", f'=MIN({SV})&" / "&MAX({SV})')
kv(ws, 5, "Ortalama x̄ (sn)", f"=AVERAGE({SV})", "0.00")
kv(ws, 6, "Standart sapma s (sn)", f"=STDEV({SV})", "0.00")
kv(ws, 7, "Değişim katsayısı s/x̄", "=B6/B5", "0.000", note="Üstelde 1; sağa çarpık veride lognormal daha uygundur")
kv(ws, 8, "Medyan (sn)", f"=MEDIAN({SV})", "0.0")
kv(ws, 9, "Alt kesme (sn)", M.MIN_SERVICE - 0.5, "0.0", F_IN, note="Veri ≥10 sn; beklenen olasılıklar X ≥ 9.5 koşullu hesaplanır")
kv(ws, 10, "μ = ortalama(ln x)", f"=AVERAGE({LS})", "0.0000", fill=FILL_RES, note="Lognormal parametresi")
kv(ws, 11, "σ = std(ln x)", f"=STDEV({LS})", "0.0000", fill=FILL_RES, note="Lognormal parametresi")
kv(ws, 12, "Lognormal teorik ortalama e^(μ+σ²/2)", "=EXP(B10+B11^2/2)", "0.00")
put(ws, "A14", "H0: Hizmet süreleri lognormal(μ, σ) dağılımına uyar.  F(x) = Φ((ln x − μ)/σ).  "
                "Karşılaştırma için üstel dağılım (λ = 1/x̄) da test edilmiştir.", F_NOTE)
H_ROW = 16
header(ws, H_ROW, 1, ["Sınıf (sn)", "Alt sınır", "Üst sınır", "Gözlenen Oi",
                      "Lognormal pi", "Lognormal Ei", "LN (Oi−Ei)²/Ei", "Üstel pi", "Üstel Ei", "Üstel (Oi−Ei)²/Ei"])
r0 = H_ROW + 1
BASE_LN = "(1-NORMDIST(LN($B$9),$B$10,$B$11,TRUE))"
BASE_EX = "EXP(-$B$9/$B$5)"
for k in range(M.SV_BINS):
    rr = r0 + k
    lo = M.MIN_SERVICE - 0.5 + k * M.SV_BIN_W
    last = k == M.SV_BINS - 1
    a = M.MIN_SERVICE + k * M.SV_BIN_W
    lab = f"{a}+" if last else f"{a}–{a+M.SV_BIN_W-1}"
    put(ws, f"A{rr}", lab, F_N, border=True, align=CENTER)
    put(ws, f"B{rr}", lo if k == 0 else f"=B{rr-1}+{M.SV_BIN_W}", F_IN if k == 0 else F_N, "0.0", border=True)
    put(ws, f"C{rr}", "∞" if last else f"=B{rr+1}", F_N, "0.0", border=True, align=Alignment(horizontal="right"))
    if last:
        put(ws, f"D{rr}", f'=COUNTIF({SV},">="&B{rr})', border=True)
        put(ws, f"E{rr}", f"=(1-NORMDIST(LN(B{rr}),$B$10,$B$11,TRUE))/{BASE_LN}", fmt="0.00000", border=True)
        put(ws, f"H{rr}", f"=EXP(-B{rr}/$B$5)/{BASE_EX}", fmt="0.00000", border=True)
    else:
        put(ws, f"D{rr}", f'=COUNTIFS({SV},">="&B{rr},{SV},"<"&C{rr})', border=True)
        put(ws, f"E{rr}", f"=(NORMDIST(LN(C{rr}),$B$10,$B$11,TRUE)-NORMDIST(LN(B{rr}),$B$10,$B$11,TRUE))/{BASE_LN}",
            fmt="0.00000", border=True)
        put(ws, f"H{rr}", f"=(EXP(-B{rr}/$B$5)-EXP(-C{rr}/$B$5))/{BASE_EX}", fmt="0.00000", border=True)
    put(ws, f"F{rr}", f"=$B$3*E{rr}", fmt="0.00", border=True)
    put(ws, f"G{rr}", f"=(D{rr}-F{rr})^2/F{rr}", fmt="0.0000", border=True)
    put(ws, f"I{rr}", f"=$B$3*H{rr}", fmt="0.00", border=True)
    put(ws, f"J{rr}", f"=(D{rr}-I{rr})^2/I{rr}", fmt="0.0000", border=True)
rl = r0 + M.SV_BINS - 1
rt = rl + 1
put(ws, f"A{rt}", "TOPLAM", F_B, border=True)
for col, fmt in (("D", "#,##0"), ("E", "0.0000"), ("F", "#,##0.00"), ("G", "0.0000"),
                 ("H", "0.0000"), ("I", "#,##0.00"), ("J", "0.0000")):
    put(ws, f"{col}{rt}", f"=SUM({col}{r0}:{col}{rl})", F_B, fmt, FILL_SUB, border=True)
res = rt + 2
put(ws, f"A{res}", "Test Sonuçları", F_S)
put(ws, f"B{res}", "Lognormal", F_B, align=CENTER)
put(ws, f"C{res}", "Üstel", F_B, align=CENTER)
rows = [
    ("χ² hesap", f"=G{rt}", f"=J{rt}", "0.0000"),
    ("Sınıf sayısı k", f"=COUNT(B{r0}:B{rl})", f"=COUNT(B{r0}:B{rl})", "0"),
    ("Tahmin edilen parametre sayısı", 2, 1, "0"),
    ("Serbestlik derecesi (k−1−p)", None, None, "0"),
    ("Anlamlılık düzeyi α", 0.05, f"=B{res+5}", "0.00"),
    ("χ² kritik (tablo)", None, None, "0.0000"),
    ("p-değeri", None, None, "0.0000"),
    ("En küçük beklenen frekans", f"=MIN(F{r0}:F{rl})", f"=MIN(I{r0}:I{rl})", "0.00"),
]
for j, (lab, b, c, fmt) in enumerate(rows):
    rr = res + 1 + j
    if lab.startswith("Serbestlik"):
        b, c = f"=B{res+2}-1-B{res+3}", f"=C{res+2}-1-C{res+3}"
    if lab.startswith("χ² kritik"):
        b, c = f"=CHIINV(B{res+5},B{res+4})", f"=CHIINV(C{res+5},C{res+4})"
    if lab.startswith("p-değeri"):
        b, c = f"=CHIDIST(B{res+1},B{res+4})", f"=CHIDIST(C{res+1},C{res+4})"
    put(ws, f"A{rr}", lab, F_B, border=True)
    put(ws, f"B{rr}", b, F_IN if isinstance(b, (int, float)) else F_N, fmt,
        FILL_IN if lab.startswith("Anlam") else (FILL_RES if lab.startswith("χ² hesap") else None), border=True)
    put(ws, f"C{rr}", c, F_IN if isinstance(c, (int, float)) else F_N, fmt, border=True)
rr = res + 9
put(ws, f"A{rr}", "KARAR", F_B, border=True)
put(ws, f"B{rr}", f'=IF(B{res+1}<B{res+6},"H0 KABUL – lognormal uygun","H0 RED – lognormal uygun değil")', F_B, fill=FILL_RES, border=True)
put(ws, f"B{rr+1}", f'=IF(C{res+1}<C{res+6},"H0 KABUL – üstel uygun","H0 RED – üstel uygun değil")', F_B, border=True)
ws.merge_cells(f"B{rr}:F{rr}")
ws.merge_cells(f"B{rr+1}:F{rr+1}")
put(ws, f"A{rr+1}", "", F_B)
put(ws, f"A{rr+3}", "Sonuç: Hizmet süreleri sağa çarpıktır (çok sayıda kısa, az sayıda çok uzun görüşme). Üstel dağılım reddedilirken "
                    "lognormal dağılım kabul edilmiştir; simülasyonda hizmet süreleri lognormal(μ, σ) ile üretilir. "
                    "Bu bulgu literatürle uyumludur (Brown vd., 2005, JASA – aynı veri seti).", F_NOTE)
ch = BarChart()
ch.type = "col"
ch.add_data(Reference(ws, min_col=4, min_row=H_ROW, max_row=rl), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=rl))
ch.gapWidth = 30
ln = LineChart()
ln.add_data(Reference(ws, min_col=6, min_row=H_ROW, max_row=rl), titles_from_data=True)
ln.add_data(Reference(ws, min_col=9, min_row=H_ROW, max_row=rl), titles_from_data=True)
for s_ in ln.series:
    s_.smooth = False
ch += ln
chart_style(ch, "Hizmet süresi histogramı ve beklenen frekanslar", "Hizmet süresi (sn)", "Frekans")
ws.add_chart(ch, "L3")
SV_RES = res

# ================================================================ LCG
ws = wb.create_sheet("LCG")
ws.column_dimensions["A"].width = 30
ws.column_dimensions["B"].width = 22
ws.column_dimensions["C"].width = 16
ws.column_dimensions["D"].width = 16
put(ws, "A1", "RASGELE SAYI ÜRETİMİ – Karma Doğrusal Eşlik Üreteci (LCG)", F_T)
kv(ws, 3, "a (çarpan)", M.LCG_A, "0", F_IN, FILL_IN)
kv(ws, 4, "c (artım)", M.LCG_C, "0", F_IN, FILL_IN)
kv(ws, 5, "m (modül) = 2^32", M.LCG_M, "0", F_IN, FILL_IN)
kv(ws, 6, "X0 (tohum)", M.LCG_X0, "0", F_IN, FILL_IN, note="Değiştirilebilir")
kv(ws, 7, "Kullanılan X0", '=IF(Tekrarlar!$C$5="",B6,Tekrarlar!$C$5)', "0", F_N,
   note="Tekrarlar sayfasındaki Veri Tablosu farklı tohumlar denerken burayı geçici olarak değiştirir")
put(ws, "A8", "X(i) = (a·X(i−1) + c) mod m,   R(i) = X(i)/m.   Parametreler Numerical Recipes (Press vd.) önerisidir; "
              "c tek ve a−1 4'e bölünebildiği için tam periyot m = 2^32 elde edilir (Hull–Dobell). "
              "mod işlemi Excel hassasiyeti için  y − m·INT(y/m)  ile yapılmıştır.", F_NOTE)
header(ws, 10, 1, ["i", "a·X(i−1) + c", "X(i)", "R(i)"])
put(ws, "A11", 0, border=True)
put(ws, "C11", "=$B$6", fmt="0", border=True)
header(ws, 10, 6, ["a·X(i−1) + c", "X(i) simülasyon", "R(i) simülasyon"])
put(ws, "G11", "=$B$7", fmt="0", border=True)
for col, wd in (("E", 3), ("F", 22), ("G", 16), ("H", 16)):
    ws.column_dimensions[col].width = wd
put(ws, "F9", "F–H: simülasyonun kullandığı akış (Kullanılan X0). Normalde B–D ile aynıdır; yalnızca Tekrarlar sayfasındaki Veri Tablosu farklı tohum denerken ayrışır, böylece Kolmogorov testi yeniden hesaplanmaz.", F_NOTE)
L0 = 12
for i in range(1, M.N_RANDOM + 1):
    rr = L0 + i - 1
    ws.cell(rr, 1, i).font = F_N
    ws.cell(rr, 2, f"=$B$3*C{rr-1}+$B$4").number_format = "0"
    ws.cell(rr, 3, f"=B{rr}-$B$5*INT(B{rr}/$B$5)").number_format = "0"
    ws.cell(rr, 4, f"=C{rr}/$B$5").number_format = "0.000000"
    ws.cell(rr, 6, f"=$B$3*G{rr-1}+$B$4").number_format = "0"
    ws.cell(rr, 7, f"=F{rr}-$B$5*INT(F{rr}/$B$5)").number_format = "0"
    ws.cell(rr, 8, f"=G{rr}/$B$5").number_format = "0.000000"
ws.freeze_panes = "A11"
LR = lambda i: f"LCG!$D${L0 + i - 1}"  # noqa: E731  (temel akış – Kolmogorov)
LS = lambda i: f"LCG!$H${L0 + i - 1}"  # noqa: E731  (simülasyon akışı)

# ================================================================ Kolmogorov
ws = wb.create_sheet("Kolmogorov")
put(ws, "A1", "KOLMOGOROV-SMIRNOV DÜZGÜNLÜK TESTİ", F_T)
put(ws, "A2", "H0: R(i) sayıları U(0,1) düzgün dağılımına uyar.  D+ = max(i/N − R(i)),  D− = max(R(i) − (i−1)/N),  "
              "D = max(D+, D−).  α = 0.05 için D kritik ≈ 1.36/√N (N > 35).", F_NOTE)
for col, wd in zip("ABCDEFGHIJKLMN", [7, 12, 12, 10, 11, 10, 11, 3, 7, 12, 11, 11, 3, 3]):
    ws.column_dimensions[col].width = wd
put(ws, "A4", "A) İlk N = 100 sayı (ayrıntılı tablo)", F_S)
header(ws, 5, 1, ["i", "R(i)", "Sıralı R(i)", "i/N", "i/N − R(i)", "(i−1)/N", "R(i) − (i−1)/N"])
N1 = 100
k0 = 6
for i in range(1, N1 + 1):
    rr = k0 + i - 1
    ws.cell(rr, 1, i)
    ws.cell(rr, 2, f"={LR(i)}").number_format = "0.0000"
    ws.cell(rr, 3, f"=SMALL($B${k0}:$B${k0+N1-1},A{rr})").number_format = "0.0000"
    ws.cell(rr, 4, f"=A{rr}/{N1}").number_format = "0.00"
    ws.cell(rr, 5, f"=D{rr}-C{rr}").number_format = "0.0000"
    ws.cell(rr, 6, f"=(A{rr}-1)/{N1}").number_format = "0.00"
    ws.cell(rr, 7, f"=C{rr}-F{rr}").number_format = "0.0000"
ke = k0 + N1 - 1
put(ws, "I4", "Sonuç (N = 100)", F_S)
kv(ws, 5, "D+", f"=MAX(E{k0}:E{ke})", "0.0000", lc="I", vc="K", nc="M")
kv(ws, 6, "D−", f"=MAX(G{k0}:G{ke})", "0.0000", lc="I", vc="K", nc="M")
kv(ws, 7, "D", "=MAX(K5,K6)", "0.0000", fill=FILL_RES, lc="I", vc="K", nc="M")
kv(ws, 8, "D kritik", f"=1.36/SQRT({N1})", "0.0000", lc="I", vc="K", nc="M")
kv(ws, 9, "KARAR", '=IF(K7<K8,"H0 KABUL – düzgün","H0 RED")', font=F_B, fill=FILL_RES, lc="I", vc="K", nc="M")
ws.merge_cells("I5:J5"); ws.merge_cells("I6:J6"); ws.merge_cells("I7:J7"); ws.merge_cells("I8:J8"); ws.merge_cells("I9:J9")
ws.merge_cells("K9:N9")
put(ws, "I12", f"B) İlk N = {M.KS_N} sayı", F_S)
header(ws, 13, 9, ["i", "Sıralı R(i)", "i/N − R(i)", "R(i) − (i−1)/N"])
N2 = M.KS_N
for i in range(1, N2 + 1):
    rr = 13 + i
    ws.cell(rr, 9, i)
    ws.cell(rr, 10, f"=SMALL(LCG!$D${L0}:$D${L0+N2-1},I{rr})").number_format = "0.0000"
    ws.cell(rr, 11, f"=I{rr}/{N2}-J{rr}").number_format = "0.0000"
    ws.cell(rr, 12, f"=J{rr}-(I{rr}-1)/{N2}").number_format = "0.0000"
put(ws, "N13", "", F_N)
put(ws, "P4", f"Sonuç (N = {N2})", F_S)
ws.column_dimensions["P"].width = 12
ws.column_dimensions["Q"].width = 26
kv(ws, 5, "D+", f"=MAX(K14:K{13+N2})", "0.0000", lc="P", vc="Q")
kv(ws, 6, "D−", f"=MAX(L14:L{13+N2})", "0.0000", lc="P", vc="Q")
kv(ws, 7, "D", "=MAX(Q5,Q6)", "0.0000", fill=FILL_RES, lc="P", vc="Q")
kv(ws, 8, "D kritik", f"=1.36/SQRT({N2})", "0.0000", lc="P", vc="Q")
kv(ws, 9, "KARAR", '=IF(Q7<Q8,"H0 KABUL – düzgün","H0 RED")', font=F_B, fill=FILL_RES, lc="P", vc="Q")
ws.freeze_panes = "A6"

# ================================================================ Ters_Donusum
ws = wb.create_sheet("Ters_Donusum")
ws.column_dimensions["A"].width = 30
ws.column_dimensions["B"].width = 14
ws.column_dimensions["C"].width = 18
put(ws, "A1", "RASGELE DEĞİŞKEN ÜRETİMİ (1) – TERS DÖNÜŞÜM: ÜSTEL GELİŞ ARASI SÜRE", F_T)
put(ws, "A2", "F(x) = 1 − e^(−λx) = R  ⇒  x = −(1/λ)·ln(1 − R) = −x̄·ln(1 − R).   R sayıları LCG sayfasındaki simülasyon akışının (H sütunu) " f"1.–{M.N_CALLS}. sayılarıdır.", F_NOTE)
kv(ws, 4, "Ortalama geliş arası x̄ = 1/λ (sn)", "=Gelis_KiKare!B5", "0.0000", F_LINK)
kv(ws, 5, "Üretilen değerlerin ortalaması", f"=AVERAGE(C10:C{9+M.N_CALLS})", "0.00")
kv(ws, 6, "Üretilen değerlerin std. sapması", f"=STDEV(C10:C{9+M.N_CALLS})", "0.00", note="Üstelde std ≈ ortalama")
header(ws, 9, 1, ["Çağrı i", "R(i)", "Geliş arası A(i) (sn)"])
for i in range(1, M.N_CALLS + 1):
    rr = 9 + i
    ws.cell(rr, 1, i)
    ws.cell(rr, 2, f"={LS(i)}").number_format = "0.000000"
    ws.cell(rr, 3, f"=-$B$4*LN(1-B{rr})").number_format = "0.00"
ws.freeze_panes = "A10"

# ================================================================ Kabul_Red
ws = wb.create_sheet("Kabul_Red")
for col, wd in zip("ABCDEFGHIJ", [30, 11, 11, 11, 11, 13, 9, 11, 12, 15]):
    ws.column_dimensions[col].width = wd
put(ws, "A1", "RASGELE DEĞİŞKEN ÜRETİMİ (2) – KABUL-REDDET: LOGNORMAL HİZMET SÜRESİ", F_T)
notes = [
    "Amaç: S = e^(μ + σ·Z), Z ~ N(0,1). Z, kabul-reddet yöntemiyle üretilir (Ross yöntemi):",
    "Hedef yoğunluk |Z|: f(y) = (2/√(2π))·e^(−y²/2), y > 0.   Zarf (öneri) yoğunluk: g(y) = e^(−y) (üstel, ters dönüşümle üretilir).",
    "c = max f/g = √(2e/π) ≈ 1.3155.   Kabul koşulu: U2 ≤ f(Y)/(c·g(Y)) = e^(−(Y−1)²/2).   Teorik kabul oranı 1/c ≈ 0.7602.",
    "Adımlar: Y = −ln(1−U1) üret → U2 ≤ e^(−(Y−1)²/2) ise kabul et → U3 < 0.5 ise Z = −Y, değilse Z = Y → S = e^(μ+σZ).",
    f"Her deneme 3 rasgele sayı kullanır: LCG sayfasındaki {M.N_CALLS+1}.–{M.N_CALLS+3*M.N_TRIALS}. sayılar.",
]
for j, t in enumerate(notes):
    put(ws, f"A{2+j}", t, F_NOTE)
kv(ws, 8, "μ (ln-ortalama)", "=Hizmet_KiKare!B10", "0.0000", F_LINK)
kv(ws, 9, "σ (ln-std)", "=Hizmet_KiKare!B11", "0.0000", F_LINK)
kv(ws, 10, "c = √(2e/π)", "=SQRT(2*EXP(1)/PI())", "0.0000")
kv(ws, 11, "Deneme sayısı", f"=COUNT(A16:A{15+M.N_TRIALS})", "0")
kv(ws, 12, "Kabul edilen", f"=SUM(G16:G{15+M.N_TRIALS})", "0", note=f"Simülasyon için en az {M.N_CALLS} gerekir")
kv(ws, 13, "Gerçekleşen kabul oranı (teorik 1/c)", "=B12/B11", "0.0000", fill=FILL_RES)
put(ws, "C13", "=1/B10", F_N, "0.0000")
put(ws, "E8", "Üretilen hizmet sürelerinin ortalaması", F_B)
put(ws, "I8", f"=AVERAGE(J16:J{15+M.N_TRIALS})", F_N, "0.00", border=True)
put(ws, "E9", "Teorik ortalama e^(μ+σ²/2)", F_B)
put(ws, "I9", "=EXP(B8+B9^2/2)", F_N, "0.00", border=True)
header(ws, 15, 1, ["Deneme j", "U1", "U2", "U3", "Y = −ln(1−U1)", "e^(−(Y−1)²/2)", "Kabul?", "Z (±Y)",
                   "Kümülatif kabul", "Hizmet süresi S (sn)"])
for j in range(1, M.N_TRIALS + 1):
    rr = 15 + j
    base = M.N_CALLS + 3 * (j - 1)
    ws.cell(rr, 1, j)
    for k in range(3):
        ws.cell(rr, 2 + k, f"={LS(base + k + 1)}").number_format = "0.0000"
    ws.cell(rr, 5, f"=-LN(1-B{rr})").number_format = "0.0000"
    # Excel'de tekli eksi üs almadan önce uygulanır: -(x)^2 = +x². Bu yüzden -((x)^2) yazılır.
    ws.cell(rr, 6, f"=EXP(-((E{rr}-1)^2)/2)").number_format = "0.0000"
    ws.cell(rr, 7, f"=IF(C{rr}<=F{rr},1,0)")
    ws.cell(rr, 8, f"=IF(D{rr}<0.5,-E{rr},E{rr})").number_format = "0.0000"
    ws.cell(rr, 9, f"=G{rr}" if j == 1 else f"=I{rr-1}+G{rr}")
    ws.cell(rr, 10, f'=IF(G{rr}=1,EXP($B$8+$B$9*H{rr}),"")').number_format = "0.00"
ws.freeze_panes = "A16"
KR_I = f"Kabul_Red!$I$16:$I${15+M.N_TRIALS}"
KR_J = f"Kabul_Red!$J$16:$J${15+M.N_TRIALS}"

# ================================================================ Simulasyon
ws = wb.create_sheet("Simulasyon")
put(ws, "A1", "SİMÜLASYON TABLOSU – M/G/c Çağrı Merkezi (FIFO, en uzun süre boşta kalan temsilciye atama)", F_T)
put(ws, "A3", "Temsilci sayısı c", F_B, border=True)
put(ws, "B3", M.AGENTS, F_IN, "0", FILL_IN, border=True)
ws["B3"].comment = Comment("1 ile 10 arasında değiştirin; tüm tablo ve Analiz sayfası yeniden hesaplanır. "
                           "Temel senaryo: veri dokümantasyonundaki 8 temsilci pozisyonu.", "Model")
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="10", showErrorMessage=True,
                    error="1 ile 10 arasında tam sayı girin")
ws.add_data_validation(dv)
dv.add("B3")
put(ws, "C3", "← değiştirilebilir (1–10)", F_NOTE)
put(ws, "A4", "Kullanılan c", F_B, border=True)
put(ws, "B4", '=IF(Tekrarlar!$C$4="",B3,Tekrarlar!$C$4)', F_N, "0", border=True)
put(ws, "C4", "Tekrarlar sayfasındaki Veri Tablosu senaryo denerken burayı geçici olarak değiştirir", F_NOTE)
put(ws, "E3", "Başlama = max(Geliş, en erken boşalan temsilcinin zamanı);  Bekleme = Başlama − Geliş;  "
              "Bitiş = Başlama + Hizmet.  M–V sütunları her çağrıdan sonra temsilcilerin boşalacağı zamandır ("
              "\"–\" = devre dışı temsilci).", F_NOTE)
S_H = 6
labels = ["Çağrı i", "R (geliş)", "Geliş arası (sn)", "Geliş zamanı (sn)", "Hizmet süresi (sn)", "Atanan temsilci",
          "Hizmete başlama (sn)", "Kuyrukta bekleme (sn)", "Hizmet bitişi (sn)", "Sistemde kalış (sn)",
          "Gelişte kuyruktaki çağrı", "Bekledi mi (1/0)"] + [f"T{k} boşalma" for k in range(1, M.MAX_AGENTS + 1)]
header(ws, S_H, 1, labels, [8, 10, 11, 12, 11, 10, 12, 12, 12, 12, 12, 10] + [10] * M.MAX_AGENTS)
for k in range(1, M.MAX_AGENTS + 1):
    put(ws, f"{get_column_letter(12 + k)}5", k, F_NOTE, align=CENTER)
put(ws, "L5", "temsilci no →", F_NOTE)
FREE_FMT = '[>=1000000000]"–";0.0'
r = S_H + 1
put(ws, f"A{r}", 0, F_NOTE)
put(ws, f"D{r}", 0, F_N, "0.00")
put(ws, f"F{r}", "başlangıç", F_NOTE)
for k in range(1, M.MAX_AGENTS + 1):
    col = get_column_letter(12 + k)
    put(ws, f"{col}{r}", f"=IF({col}$5<=$B$4,0,1E+12)", F_N, FREE_FMT)
S0 = S_H + 2
for i in range(1, M.N_CALLS + 1):
    rr = S0 + i - 1
    p = rr - 1
    f = {
        1: i,
        2: f"=Ters_Donusum!B{9+i}",
        3: f"=Ters_Donusum!C{9+i}",
        4: f"=D{p}+C{rr}",
        # i. kabul edilen değer: kümülatif kabul sayısının i−1 olduğu son satırın bir altı (ikili arama)
        5: f"=INDEX({KR_J},IFERROR(MATCH(A{rr}-1,{KR_I},1),0)+1)",
        6: f"=MATCH(MIN(M{p}:V{p}),M{p}:V{p},0)",
        7: f"=MAX(D{rr},MIN(M{p}:V{p}))",
        8: f"=G{rr}-D{rr}",
        9: f"=G{rr}+E{rr}",
        10: f"=I{rr}-D{rr}",
        # FIFO'da başlama zamanları artan sıradadır: kuyruktaki = önceki çağrı sayısı − gelişten önce başlayanlar
        11: 0 if i == 1 else f"=(A{rr}-1)-IFERROR(MATCH(D{rr},G${S0}:G{p},1),0)",
        12: f"=IF(H{rr}>0,1,0)",
    }
    fm = {2: "0.0000", 3: "0.00", 4: "0.00", 5: "0.00", 7: "0.00", 8: "0.00", 9: "0.00", 10: "0.00"}
    for col, v in f.items():
        c = ws.cell(rr, col, v)
        c.font = F_N
        if col in fm:
            c.number_format = fm[col]
    for k in range(1, M.MAX_AGENTS + 1):
        col = get_column_letter(12 + k)
        c = ws.cell(rr, 12 + k, f"=IF({col}$5=$F{rr},$I{rr},{col}{p})")
        c.number_format = FREE_FMT
SE = S0 + M.N_CALLS - 1
ws.freeze_panes = ws[f"B{S0}"]
SR = lambda col: f"Simulasyon!${col}${S0}:${col}${SE}"  # noqa: E731

# ================================================================ Analiz
ws = wb.create_sheet("Analiz")
ws.column_dimensions["A"].width = 44
for col, wd in zip("BCDEFGHIJ", [16, 16, 16, 16, 16, 16, 16, 14, 14]):
    ws.column_dimensions[col].width = wd
put(ws, "A1", "SİSTEMİN ANALİZİ", F_T)
put(ws, "A3", "A) Simülasyon Sonuçları (Simulasyon sayfası, tek koşu – 30 tekrar için Tekrarlar sayfası)", F_S)
put(ws, "B4", "Değer", F_B, align=CENTER)
put(ws, "C4", "Birim / açıklama", F_B)
A = [
    ("Temsilci sayısı c", "=Simulasyon!B4", "0", "kişi"),
    ("Simüle edilen çağrı sayısı N", f"=COUNT({SR('A')})", "0", "çağrı"),
    ("Simülasyon süresi T (son hizmet bitişi)", f"=MAX({SR('I')})", "#,##0.0", "sn"),
    ("Ortalama geliş arası süre", f"=AVERAGE({SR('C')})", "0.00", "sn"),
    ("Ortalama hizmet süresi", f"=AVERAGE({SR('E')})", "0.00", "sn"),
    ("Ortalama kuyrukta bekleme Wq", f"=AVERAGE({SR('H')})", "0.00", "sn"),
    ("Bekleme olasılığı P(W>0)", f"=AVERAGE({SR('L')})", "0.0%", "bekleyen çağrı oranı"),
    ("Bekleyenlerin ortalama beklemesi", f'=AVERAGEIF({SR("H")},">0")', "0.00", "sn"),
    ("En uzun bekleme", f"=MAX({SR('H')})", "0.00", "sn"),
    ("Ortalama sistemde kalış W", f"=AVERAGE({SR('J')})", "0.00", "sn (bekleme + hizmet)"),
    ("Ortalama kuyruk uzunluğu Lq = ΣWq / T", f"=SUM({SR('H')})/B7", "0.000", "çağrı"),
    ("Ortalama sistemdeki çağrı L = ΣW / T", f"=SUM({SR('J')})/B7", "0.000", "çağrı"),
    ("En uzun kuyruk (gelişte görülen)", f"=MAX({SR('K')})", "0", "çağrı"),
    ("Temsilci doluluk oranı ρ = ΣS / (c·T)", f"=SUM({SR('E')})/(B5*B7)", "0.0%", "ortalama meşguliyet"),
    ("Hizmet seviyesi: 20 sn içinde cevaplanan", f'=COUNTIF({SR("H")},"<=20")/B6', "0.0%", "sektör hedefi tipik olarak %80"),
    ("Kontrol (PASTA): gelişte görülen ort. kuyruk", f"=AVERAGE({SR('K')})", "0.000",
     "Poisson gelişler zaman ortalamasını görür: Lq (B15) ile yakın olmalı"),
]
for j, (lab, fml, fmt, unit) in enumerate(A):
    rr = 5 + j
    kv(ws, rr, lab, fml, fmt, fill=FILL_RES if lab.startswith(("Ortalama kuyrukta", "Temsilci doluluk", "Hizmet seviyesi")) else None)
    put(ws, f"C{rr}", unit, F_NOTE)
AEND = 5 + len(A) - 1

r = AEND + 2
put(ws, f"A{r}", "B) Temsilci Bazında Sonuçlar", F_S)
header(ws, r + 1, 1, ["Temsilci", "Karşıladığı çağrı", "Meşgul süre (sn)", "Doluluk oranı"])
TB0 = r + 2
for k in range(1, M.MAX_AGENTS + 1):
    rr = TB0 + k - 1
    put(ws, f"A{rr}", k, F_N, border=True, align=CENTER)
    put(ws, f"B{rr}", f'=IF(A{rr}<=$B$5,COUNTIF({SR("F")},A{rr}),"–")', border=True, align=Alignment(horizontal="right"))
    put(ws, f"C{rr}", f'=IF(A{rr}<=$B$5,SUMIF({SR("F")},A{rr},{SR("E")}),"–")', fmt="#,##0.0", border=True,
        align=Alignment(horizontal="right"))
    put(ws, f"D{rr}", f'=IF(A{rr}<=$B$5,C{rr}/$B$7,0)', fmt="0.0%", border=True)
TBE = TB0 + M.MAX_AGENTS - 1
ch = BarChart()
ch.add_data(Reference(ws, min_col=4, min_row=TB0 - 1, max_row=TBE), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=TB0, max_row=TBE))
chart_style(ch, "Temsilci doluluk oranları", "Temsilci", "Doluluk")
ch.y_axis.number_format = "0%"
ch.legend = None
ws.add_chart(ch, "F3")

r = TBE + 2
put(ws, f"A{r}", "C) Teorik Karşılaştırma – M/M/c (Erlang C) ve M/G/c yaklaşımı (Allen-Cunneen)", F_S)
TH = r + 1
T = [
    ("λ geliş hızı (çağrı/sn)", "=1/Gelis_KiKare!B5", "0.000000"),
    ("E[S] ortalama hizmet (sn) = e^(μ+σ²/2)", "=Hizmet_KiKare!B12", "0.00"),
    ("μ hizmet hızı (çağrı/sn) = 1/E[S]", f"=1/B{TH+1}", "0.000000"),
    ("Trafik yoğunluğu a = λ/μ (Erlang)", f"=B{TH}/B{TH+2}", "0.0000"),
    ("Kullanım oranı ρ = a/c", f"=B{TH+3}/B5", "0.0%"),
    ("Σ a^k/k!  (k = 0..c−1)", None, "0.0000"),
    ("a^c / (c!·(1−ρ))", f'=IF(B{TH+4}<1,B{TH+3}^B5/FACT(B5)/(1-B{TH+4}),"kararsız")', "0.0000"),
    ("Erlang C: P(W>0)", f'=IF(B{TH+4}<1,B{TH+6}/(B{TH+5}+B{TH+6}),"ρ≥1")', "0.0%"),
    ("M/M/c Wq (sn) = P(W>0)/(cμ−λ)", f'=IF(B{TH+4}<1,B{TH+7}/(B5*B{TH+2}-B{TH}),"∞")', "0.00"),
    ("Ca² (geliş arası değişim kats.²)", "=Gelis_KiKare!B7^2", "0.0000"),
    ("Cs² (lognormal) = e^(σ²) − 1", "=EXP(Hizmet_KiKare!B11^2)-1", "0.0000"),
    ("M/G/c Wq yaklaşık (sn) = Wq·(Ca²+Cs²)/2", f'=IF(B{TH+4}<1,B{TH+8}*(B{TH+9}+B{TH+10})/2,"∞")', "0.00"),
    ("M/G/c Lq = λ·Wq", f'=IF(B{TH+4}<1,B{TH}*B{TH+11},"∞")', "0.000"),
    ("M/G/c W = Wq + E[S] (sn)", f'=IF(B{TH+4}<1,B{TH+11}+B{TH+1},"∞")', "0.00"),
]
put(ws, f"E{TH-1}", "k", F_B, align=CENTER)
put(ws, f"F{TH-1}", "a^k / k!", F_B, align=CENTER)
for k in range(M.MAX_AGENTS):
    rr = TH + k
    put(ws, f"E{rr}", k, F_N, border=True, align=CENTER)
    put(ws, f"F{rr}", f"=IF(E{rr}<$B$5,$B${TH+3}^E{rr}/FACT(E{rr}),0)", fmt="0.0000", border=True)
for j, (lab, fml, fmt) in enumerate(T):
    rr = TH + j
    if fml is None:
        fml = f"=SUM(F{TH}:F{TH+M.MAX_AGENTS-1})"
    kv(ws, rr, lab, fml, fmt, fill=FILL_RES if "Wq" in lab else None)
TE = TH + len(T) - 1

r = TE + 2
put(ws, f"A{r}", "D) Gerçek Sistem (veri seti, aynı zaman penceresi)", F_S)
G0 = r + 1
G = [
    ("Gerçek ortalama kuyruk süresi (hizmet alanlar, sn)", f'=AVERAGEIF({VR("H")},"AGENT",{VR("I")})', "0.00"),
    ("Gerçek P(W>0) (hizmet alanlar)", f'=COUNTIFS({VR("H")},"AGENT",{VR("I")},">0")/COUNTIF({VR("H")},"AGENT")', "0.0%"),
    ("Gerçek terk (kapatma) oranı", f'=COUNTIF({VR("H")},"HANG")/COUNTA({VR("H")})', "0.0%"),
    ("Gerçek 20 sn içinde cevaplanma (hizmet alanlar)", f'=COUNTIFS({VR("H")},"AGENT",{VR("I")},"<=20")/COUNTIF({VR("H")},"AGENT")', "0.0%"),
]
for j, (lab, fml, fmt) in enumerate(G):
    kv(ws, G0 + j, lab, fml, fmt)

# --- senaryo analizi: Tekrarlar sayfasındaki Excel Veri Tablolarından
ia_mean = M.ia_test(w.ia.dropna().values)["mean"]
svv = w.sv.dropna().values
st = M.sv_test(svv)
mu, sig = st["mu"], st["sig"]
_, Rr = M.lcg()
iav, sv_gen, _ = M.variates(Rr, ia_mean, mu, sig)
lam = 1 / ia_mean
mrate = 1 / math.exp(mu + sig ** 2 / 2)
CS = list(range(6, 11))
TK_SUM0 = 87  # Tekrarlar özet tablosunun ilk satırı (c = 6)
r = G0 + len(G) + 1
put(ws, f"A{r}", f"E) Senaryo Analizi – temsilci sayısının etkisi (30 bağımsız tekrar, her biri {M.N_CALLS} çağrı)", F_S)
put(ws, f"A{r+1}", "Değerler Tekrarlar sayfasındaki Excel Veri Tablolarından gelir: model her c ve her tohum (X0 = 12345 + 7919·r) "
                   "için yeniden hesaplanır. ± değerleri %95 güven aralığı yarı genişliğidir. Tek koşu sütunu Simulasyon "
                   "sayfasıyla (X0 = 12345) aynı rasgele sayılardır. Veri Tabloları F9 ile güncellenir.", F_NOTE)
ws.merge_cells(f"A{r+1}:I{r+1}")
ws[f"A{r+1}"].alignment = WRAP
ws.row_dimensions[r + 1].height = 40
SC = r + 2
header(ws, SC, 1, ["Temsilci sayısı c", "Wq ort. (sn)", "Wq ±%95 GA", "P(W>0)", "Doluluk ρ (teorik)",
                   "20 sn hizmet seviyesi", "Tek koşu Wq (sn)", "Erlang C Wq (sn)"])
for j, c in enumerate(CS):
    rr = SC + 1 + j
    tr_ = TK_SUM0 + j
    cells = [("A", f"=Tekrarlar!A{tr_}", "0"), ("B", f"=Tekrarlar!B{tr_}", "0.0"), ("C", f"=Tekrarlar!C{tr_}", "0.0"),
             ("D", f"=Tekrarlar!D{tr_}", "0.0%"), ("E", f"=Tekrarlar!F{tr_}", "0.0%"), ("F", f"=Tekrarlar!E{tr_}", "0.0%"),
             ("G", f"=Tekrarlar!H{tr_}", "0.0"), ("H", f"=Tekrarlar!G{tr_}", "0.0")]
    for col, fml, fm in cells:
        put(ws, f"{col}{rr}", fml, F_LINK, fm, border=True, align=Alignment(horizontal="right"))
scen = []
for c in CS:
    rep_ = M.replications(ia_mean, mu, sig, c)
    one = M.simulate(iav, sv_gen, c)
    ec = M.erlang_c(lam, mrate, c)[1] if lam / mrate < c else None
    scen.append((c, rep_, one, ec))
SCE = SC + 5
ch = BarChart()
ch.add_data(Reference(ws, min_col=2, min_row=SC + 2, max_row=SCE))
ch.set_categories(Reference(ws, min_col=1, min_row=SC + 2, max_row=SCE))
chart_style(ch, "Ortalama bekleme, 30 tekrar (c = 6 kararsız, grafikte yok)", "Temsilci sayısı c", "Wq (sn)")
ch.legend = None
ws.add_chart(ch, f"K{TH-1}")

r = SCE + 2
put(ws, f"A{r}", "F) Değerlendirme", F_S)
c8 = next(s for s in scen if s[0] == 8)
c9 = next(s for s in scen if s[0] == 9)
c7 = next(s for s in scen if s[0] == 7)
ag = w[w.outcome == "AGENT"]
real_wq = ag.q_time.mean()
real_pw = (ag.q_time > 0).mean()
real_sl = (ag.q_time <= 20).mean()
real_ab = (w.outcome == "HANG").mean()
mgc8 = M.erlang_c(lam, mrate, 8)[1] * ((np.std(w.ia.dropna(), ddof=1) / ia_mean) ** 2 + math.exp(sig ** 2) - 1) / 2
comments = [
    f"• 8 temsilci ile trafik yoğunluğu a ≈ {lam/mrate:.2f}".replace(".", ",") + f" Erlang, kullanım oranı ρ ≈ %{100*lam/mrate/8:.0f}. Sistem kararlıdır ancak yoğundur: "
    f"30 tekrarda ortalama bekleme ≈ {c8[1]['Wq'][0]:.0f} ± {c8[1]['Wq'][1]:.0f} sn ve çağrıların yaklaşık %{100*c8[1]['Pw'][0]:.0f} kadarı kuyrukta bekliyor.",
    f"• 20 sn hizmet seviyesi 8 temsilciyle ≈ %{100*c8[1]['SL20'][0]:.0f} düzeyindedir; çağrı merkezlerinde yaygın olan %80/20 hedefinin altında kalır.",
    f"• 9 temsilciye çıkmak ortalama beklemeyi ≈ {c9[1]['Wq'][0]:.0f} sn'ye düşürür (≈ %{100*(1-c9[1]['Wq'][0]/c8[1]['Wq'][0]):.0f} azalma). "
    f"7 temsilcide ise bekleme ≈ {c7[1]['Wq'][0]:.0f} sn'ye fırlar. Doluluk yüksekken tek bir temsilcinin etkisi çok büyüktür.",
    f"• Gerçek ortalama bekleme (≈ {real_wq:.0f} sn) 8 ve 9 temsilcili simülasyon sonuçlarının arasında kalır; model ortalama "
    f"beklemeyi makul ölçüde yakalamaktadır. Buna karşın gerçek sistemde bekleyen çağrı oranı (≈ %{100*real_pw:.0f}) daha yüksek, "
    f"20 sn'de cevaplanma oranı (≈ %{100*real_sl:.0f}) daha düşüktür. Olası nedenler: gün içinde anlık temsilci sayısının "
    f"değişmesi (mola, vardiya), öncelikli müşterilere 1,5 dk avantaj verilmesi ve %{100*real_ab:.0f} terk. Bunlar modelde yoktur.",
    f"• Teorik değerler (Erlang C ≈ {c8[3]:.0f} sn, M/G/c yaklaşımı ≈ {mgc8:.0f} sn) 8 temsilcili simülasyonun %95 güven aralığı içindedir. "
    "Simülasyon ile kuyruk teorisi tutarlıdır.",
    (f"• Simulasyon sayfasındaki tek koşu (Wq ≈ {c8[2]['Wq']:.0f} sn) 30 tekrarın güven aralığı içindedir; yine de tek koşu "
     if abs(c8[2]['Wq'] - c8[1]['Wq'][0]) <= c8[1]['Wq'][1] else
     f"• Simulasyon sayfasındaki tek koşu (Wq ≈ {c8[2]['Wq']:.0f} sn) güven aralığının dışındadır; ")
    + "rasgelelik içerdiğinden kararlar 30 tekrarın ortalamasına ve güven aralığına dayandırılmıştır.",
    f"• Model kontrolü (PASTA): Poisson gelişlerin gördüğü ortalama kuyruk ({c8[2]['pasta']:.2f}".replace(".", ",") + f") zaman ortalaması "
    f"Lq ({c8[2]['Lq']:.2f}".replace(".", ",") + f") ile neredeyse aynıdır; simülasyon mantığı tutarlıdır.",
    "• Öneri: sabah yoğun saatlerinde en az 9 temsilci planlanmalı; %80/20 hizmet seviyesi kesin hedefse 10 temsilci gereklidir.",
]
for j, t in enumerate(comments):
    rr = r + 1 + j
    ws.merge_cells(f"A{rr}:I{rr}")
    put(ws, f"A{rr}", t, F_N, align=WRAP)
    ws.row_dimensions[rr].height = 30

# ================================================================ Tekrarlar (Excel Veri Tabloları)
# Tablolar kod/excel_recalc.ps1 tarafından Excel'de oluşturulur (Range.Table); burada yerleşim ve özetler kurulur.
ws = wb.create_sheet("Tekrarlar")
ws.column_dimensions["A"].width = 16
for k in range(2, 22):
    ws.column_dimensions[get_column_letter(k)].width = 11
put(ws, "A1", "TEKRARLAR ve SENARYO ANALİZİ – Excel Veri Tablosu (Durum Çözümlemesi)", F_T)
put(ws, "A2", f"Excel her satırda tohumu (X0), iki yönlü tablolarda ayrıca temsilci sayısını (c) aşağıdaki boş girdi hücrelerine "
              f"koyup tüm modeli ({M.N_CALLS} çağrı) yeniden hesaplar. Hesap modu 'Veri tabloları dışında otomatik' olduğundan "
              "tablolar F9 ile güncellenir.", F_NOTE)
put(ws, "A4", "c girdisi", F_B, border=True)
put(ws, "B4", "tablo girdisi", F_NOTE)
put(ws, "C4", None, fill=PatternFill("solid", fgColor="EDEDED"), border=True)
put(ws, "D4", "← boş bırakın (Veri Tablosu kullanır)", F_NOTE)
put(ws, "A5", "X0 girdisi", F_B, border=True)
put(ws, "B5", "tablo girdisi", F_NOTE)
put(ws, "C5", None, fill=PatternFill("solid", fgColor="EDEDED"), border=True)
put(ws, "D5", "← boş bırakın (Veri Tablosu kullanır)", F_NOTE)
SEEDS = M.REP_SEEDS
NR = len(SEEDS)

put(ws, "A7", "A) Mevcut c için 30 bağımsız tekrar (c = Simulasyon sayfasındaki değer)", F_S)
header(ws, 8, 1, ["Tekrar r", "X0 (tohum)", "Wq (sn)", "P(W>0)", "Doluluk ρ", "20 sn SL", "Lq", "W (sn)"])
put(ws, "A9", "temel koşu →", F_NOTE)
for col, ref, fm in (("C", "B10", "0.0"), ("D", "B11", "0.0%"), ("E", "B18", "0.0%"), ("F", "B19", "0.0%"),
                     ("G", "B15", "0.000"), ("H", "B14", "0.0")):
    put(ws, f"{col}9", f"=Analiz!{ref}", F_LINK, fm, FILL_SUB, border=True)
for j, x0 in enumerate(SEEDS):
    rr = 10 + j
    put(ws, f"A{rr}", j, F_N, align=CENTER)
    put(ws, f"B{rr}", x0, F_IN, "0", border=True)
    for col, fm in zip("CDEFGH", ["0.0", "0.0%", "0.0%", "0.0%", "0.000", "0.0"]):
        ws[f"{col}{rr}"].number_format = fm
        ws[f"{col}{rr}"].border = BOX
R1A, R1B = 10, 10 + NR - 1
for k, (lab, fn) in enumerate((("Ortalama", "AVERAGE"), ("Std. sapma", "STDEV"))):
    rr = R1B + 2 + k
    put(ws, f"B{rr}", lab, F_B)
    for col, fm in zip("CDEFGH", ["0.0", "0.0%", "0.0%", "0.0%", "0.000", "0.0"]):
        put(ws, f"{col}{rr}", f"={fn}({col}{R1A}:{col}{R1B})", F_B if k == 0 else F_N, fm, FILL_RES if k == 0 else None, border=True)
rr = R1B + 4
put(ws, f"B{rr}", "%95 GA ±", F_B)
for col, fm in zip("CDEFGH", ["0.0", "0.0%", "0.0%", "0.0%", "0.000", "0.0"]):
    put(ws, f"{col}{rr}", f"=TINV(0.05,{NR}-1)*{col}{R1B+3}/SQRT({NR})", F_N, fm, border=True)

# iki yönlü tablolar: satır = tohum, sütun = c
put(ws, "A47", "B) Temsilci sayısı senaryoları – her c için aynı 30 tohum (iki yönlü Veri Tabloları)", F_S)
BLOCKS = [("Wq (sn)", "B", "B10", "0.0"), ("P(W>0)", "I", "B11", "0.0%"), ("20 sn hizmet seviyesi", "P", "B19", "0.0%")]
for title, c0, ref, fm in BLOCKS:
    ci = ws[f"{c0}1"].column
    put(ws, f"{c0}48", title, F_B)
    put(ws, f"{c0}49", f"=Analiz!{ref}", F_LINK, fm, FILL_SUB, border=True)
    for k, c in enumerate(CS):
        put(ws, f"{get_column_letter(ci+1+k)}49", c, F_HDR, "0", FILL_HDR, border=True, align=CENTER)
    for j, x0 in enumerate(SEEDS):
        put(ws, f"{c0}{50+j}", x0, F_IN, "0", border=True)
        for k in range(len(CS)):
            cell = ws[f"{get_column_letter(ci+1+k)}{50+j}"]
            cell.number_format, cell.border = fm, BOX
    for k in range(len(CS)):
        col = get_column_letter(ci + 1 + k)
        put(ws, f"{col}81", f"=AVERAGE({col}50:{col}79)", F_B, fm, FILL_RES, border=True)
        put(ws, f"{col}82", f"=TINV(0.05,{NR}-1)*STDEV({col}50:{col}79)/SQRT({NR})", F_N, fm, border=True)
    put(ws, f"{get_column_letter(ci-1) if ci > 1 else 'A'}81", "Ortalama", F_B)
    put(ws, f"{get_column_letter(ci-1) if ci > 1 else 'A'}82", "%95 GA ±", F_B)

# özet tablo + Erlang C (her c için)
put(ws, "A85", "C) Özet – temsilci sayısına göre performans", F_S)
header(ws, 86, 1, ["Temsilci c", "Wq ort. (sn)", "Wq ±%95 GA", "P(W>0)", "20 sn SL", "Doluluk ρ = a/c",
                   "Erlang C Wq (sn)", "Tek koşu Wq (X0=12345)"])
LAM_, MU_, A_ = f"Analiz!$B${TH}", f"Analiz!$B${TH+2}", f"Analiz!$B${TH+3}"
for k in range(M.MAX_AGENTS):
    put(ws, f"{get_column_letter(10+k)}86", f"k={k}", F_HDR, fill=FILL_HDR, border=True, align=CENTER)
put(ws, "J85", "Erlang C yardımcı tablo: a^k/k! (k < c)", F_NOTE)
for j, c in enumerate(CS):
    rr = 87 + j
    colW, colP, colS = get_column_letter(3 + j), get_column_letter(10 + j), get_column_letter(17 + j)
    put(ws, f"A{rr}", c, F_B, "0", border=True, align=CENTER)
    put(ws, f"B{rr}", f"={colW}81", F_N, "0.0", FILL_RES, border=True)
    put(ws, f"C{rr}", f"={colW}82", F_N, "0.0", border=True)
    put(ws, f"D{rr}", f"={colP}81", F_N, "0.0%", border=True)
    put(ws, f"E{rr}", f"={colS}81", F_N, "0.0%", border=True)
    put(ws, f"F{rr}", f"={A_}/A{rr}", F_N, "0.0%", border=True)
    for k in range(M.MAX_AGENTS):
        put(ws, f"{get_column_letter(10+k)}{rr}", f"=IF({k}<$A{rr},{A_}^{k}/FACT({k}),0)", F_N, "0.000", border=True)
    top = f"{A_}^A{rr}/FACT(A{rr})/(1-F{rr})"
    put(ws, f"G{rr}", f'=IF(F{rr}<1,({top})/(SUM(J{rr}:S{rr})+{top})/(A{rr}*{MU_}-{LAM_}),"kararsız")', F_N, "0.0",
        border=True, align=Alignment(horizontal="right"))
    put(ws, f"H{rr}", f"={colW}50", F_N, "0.0", border=True)
ch = BarChart()
ch.add_data(Reference(ws, min_col=2, min_row=88, max_row=91))
ch.set_categories(Reference(ws, min_col=1, min_row=88, max_row=91))
chart_style(ch, "Ortalama kuyrukta bekleme, 30 tekrar (c = 6 kararsız, grafikte yok)", "Temsilci sayısı c", "Wq (sn)")
ch.legend = None
ws.add_chart(ch, "J3")
ws.freeze_panes = "A6"

# ---------------------------------------------------------------- kaydet
for s in wb.worksheets:
    s.sheet_view.showGridLines = s.title not in ("Senaryo",)
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("kaydedildi:", OUT)
print("IA_RES", IA_RES, "SV_RES", SV_RES, "S0", S0, "SE", SE, "TH", TH, "G0", G0, "SC", SC, "TK_SUM0", TK_SUM0)
