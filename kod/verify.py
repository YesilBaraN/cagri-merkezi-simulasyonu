"""Excel'in hesapladığı değerleri Python referansıyla karşılaştırır ve hata hücrelerini arar."""
import sys
from pathlib import Path

import numpy as np
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import model as M  # noqa: E402

wb = load_workbook(M.ROOT / "Cagri_Merkezi_Simulasyonu.xlsx", data_only=True)
errs = []
for ws in wb.worksheets:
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
chk("X(3000)", L["C3011"].value, X[-1], 0)
k = wb["Kolmogorov"]
chk("KS D 100", k["K7"].value, M.ks(R[:100])[0])
chk("KS D 3000", k["Q7"].value, M.ks(R)[0])
print("   ", k["K9"].value, "|", k["Q9"].value)
kr = wb["Kabul_Red"]
chk("kabul sayısı", kr["B12"].value, acc.sum(), 0)
si = wb["Simulasyon"]
excel_wait = np.array([si.cell(r, 8).value for r in range(8, 508)], float)
chk("sim ort bekleme", excel_wait.mean(), sim["Wq"])
a = wb["Analiz"]
chk("Analiz Wq", a["B10"].value, sim["Wq"])
chk("Analiz rho", a["B18"].value, sim["util"])
chk("Analiz SL20", a["B19"].value, sim["SL20"])
chk("Analiz Lq", a["B15"].value, sim["Lq"])
chk("Erlang C Wq", a["B44"].value, M.erlang_c(1 / t["mean"], 1 / np.exp(s["mu"] + s["sig"] ** 2 / 2), 8)[1])
for r in range(5, 21):
    print("   ", a[f"A{r}"].value, "=", a[f"B{r}"].value)
for r in range(36, 56):
    print("   ", a[f"A{r}"].value, "=", a[f"B{r}"].value)
