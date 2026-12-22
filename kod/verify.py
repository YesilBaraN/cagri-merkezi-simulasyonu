"""Excel'in hesapladığı değerleri Python referansıyla karşılaştırır ve hata hücrelerini arar."""
import sys
from pathlib import Path

import numpy as np
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import model as M  # noqa: E402

# split_excel.py sonrası: Islemler.xlsx (10 sayfa) + Ham_Veri.xlsx (Veri sayfası)
wb = load_workbook(M.SUNUM / "Islemler.xlsx", data_only=True)
ham = load_workbook(M.SUNUM / "Ham_Veri.xlsx", data_only=True)
errs = []
for ws in wb.worksheets + ham.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("#"):
                errs.append(f"{ws.title}!{c.coordinate}={c.value}")
print("hata hücresi:", len(errs), errs[:10])

w = M.load_window()
ia = w.ia.dropna().values
sv = w.sv.dropna().values
t = M.ia_test(ia)
s = M.sv_test(sv)
X, R = M.lcg()
iav, svv, acc = M.variates(R, t["mean"], s["mu"], s["sig"])
sim = M.simulate(iav, svv, M.AGENTS)


def chk(name, excel, py, tol=1e-6):
    ok = abs(float(excel) - float(py)) <= tol * max(1, abs(float(py)))
    print(("OK  " if ok else "FARK"), name, excel, py)


g = wb["Gelis_KiKare"]
chk("IA ortalama", g["B5"].value, t["mean"])
chk("IA chi2", g["B33"].value, t["stat"])
chk("IA kritik", g["B38"].value, t["crit"])
print("   ", g["B41"].value)
h = wb["Hizmet_KiKare"]
chk("SV mu", h["B10"].value, s["mu"])
chk("SV sigma", h["B11"].value, s["sig"])
chk("LN chi2", h["B34"].value, s["logn"]["stat"])
chk("EXP chi2", h["C34"].value, s["expo"]["stat"])
print("   ", h["B42"].value, "|", h["B43"].value)
L = wb["LCG"]
chk("X(1)", L["C12"].value, X[0], 0)
chk("X(3000)", L["C3011"].value, X[2999], 0)
chk(f"X({M.N_RANDOM})", L[f"C{11 + M.N_RANDOM}"].value, X[-1], 0)
chk("simülasyon akışı = temel akış", sum(L.cell(r, 8).value != L.cell(r, 4).value for r in range(12, 12 + M.N_RANDOM)), 0, 0)
k = wb["Kolmogorov"]
chk("KS D 100", k["K7"].value, M.ks(R[:100])[0])
chk("KS D 3000", k["Q7"].value, M.ks(R[:M.KS_N])[0])
print("   ", k["K9"].value, "|", k["Q9"].value)
kr = wb["Kabul_Red"]
chk("kabul sayısı", kr["B12"].value, acc.sum(), 0)
si = wb["Simulasyon"]
excel_wait = np.array([si.cell(r, 8).value for r in range(8, 8 + M.N_CALLS)], float)
chk("sim ort bekleme", excel_wait.mean(), sim["Wq"])
a = wb["Analiz"]
chk("Analiz Wq", a["B10"].value, sim["Wq"])
chk("Analiz rho", a["B18"].value, sim["util"])
chk("Analiz SL20", a["B19"].value, sim["SL20"])
chk("Analiz Lq", a["B15"].value, sim["Lq"])
chk("Analiz PASTA", a["B20"].value, sim["pasta"])
chk("Erlang C Wq", a["B44"].value, M.erlang_c(1 / t["mean"], 1 / np.exp(s["mu"] + s["sig"] ** 2 / 2), 8)[1])
t_ = wb["Tekrarlar"]
lam = 1 / t["mean"]; mr = 1 / np.exp(s["mu"] + s["sig"] ** 2 / 2)
for j, c in enumerate(range(6, 11)):
    rep = M.replications(t["mean"], s["mu"], s["sig"], c)
    rr = 87 + j
    chk(f"Tekrar c={c} Wq ort", t_[f"B{rr}"].value, rep["Wq"][0])
    chk(f"Tekrar c={c} Wq GA", t_[f"C{rr}"].value, rep["Wq"][1])
    chk(f"Tekrar c={c} P(W>0)", t_[f"D{rr}"].value, rep["Pw"][0])
    chk(f"Tekrar c={c} SL20", t_[f"E{rr}"].value, rep["SL20"][0])
    if lam / mr < c:
        chk(f"Erlang c={c}", t_[f"G{rr}"].value, M.erlang_c(lam, mr, c)[1])
rep8 = M.replications(t["mean"], s["mu"], s["sig"], 8)
chk("Tek yönlü tablo c=8 Wq ort", t_["C41"].value, rep8["Wq"][0])
chk("Tek yönlü tablo c=8 ρ ort", t_["E41"].value, rep8["util"][0])
chk("Tek yönlü tablo c=8 GA", t_["C43"].value, rep8["Wq"][1])
an = wb["Analiz"]
print("Analiz E:", [[an.cell(r, cc).value for cc in range(1, 9)] for r in range(60, 65)])
