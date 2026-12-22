"""Çağrı Merkezi Simülasyonu - referans hesaplamalar (Excel çıktısını doğrulamak için).

Veri: "Anonymous Bank" çağrı merkezi, Ocak 1999 (Guedj & Mandelbaum, Technion).
Bu modül Excel çalışma kitabındaki her adımı birebir Python ile hesaplar.
"""
import math
from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "veri" / "January.txt"
SUNUM = ROOT / "sunum"  # sunumda gösterilecek dosyalar (pptx ve xlsx)

WEEKDAYS = ["sunday", "monday", "tuesday", "wednesday", "thursday"]
T0, T1 = 10 * 3600, 12 * 3600          # 10:00 - 12:00 zaman penceresi
MIN_SERVICE = 10                       # <10 sn hizmetler (aktarma/kopma) analiz dışı

# LCG parametreleri (Numerical Recipes): X(i+1) = (a*X(i) + c) mod m
LCG_A, LCG_C, LCG_M, LCG_X0 = 1664525, 1013904223, 2 ** 32, 12345
N_RANDOM = 11000                      # 2000 geliş + 3×2900 kabul-red
KS_N = 3000                            # Kolmogorov B bölümünde test edilen ilk sayı adedi
N_CALLS = 2000
N_TRIALS = 2900                        # kabul-red deneme sayısı (3 rasgele sayı/deneme)
AGENTS = 8
MAX_AGENTS = 10

IA_BIN_W, IA_BINS = 10, 15             # geliş arası: 10 sn genişlik, 15 sınıf
SV_BIN_W, SV_BINS = 50, 14             # hizmet: 50 sn genişlik, 14 sınıf
SAMPLE_N, SAMPLE_SEED = 300, 2026


def tosec(s):
    h, m, x = map(int, s.split(":"))
    return h * 3600 + m * 60 + x


def load_window():
    df = pd.read_csv(DATA, sep="\t")
    df["t"] = df.vru_entry.map(tosec)
    w = df[df["day.of.week"].isin(WEEKDAYS) & (df.outcome != "PHANTOM")
           & (df.t >= T0) & (df.t < T1)].copy()
    w = w.sort_values(["date", "t", "call_id"]).reset_index(drop=True)
    w["ia"] = w.groupby("date").t.diff()
    w["sv"] = np.where((w.outcome == "AGENT") & (w.ser_time >= MIN_SERVICE), w.ser_time, np.nan)
    return w


def chi_table(edges, obs, probs, n, params):
    exp = n * np.asarray(probs)
    contrib = (np.asarray(obs) - exp) ** 2 / exp
    stat = contrib.sum()
    df = len(obs) - 1 - params
    return dict(obs=obs, exp=exp, stat=stat, df=df,
                crit=stats.chi2.ppf(0.95, df), p=stats.chi2.sf(stat, df), min_exp=exp.min())


def ia_test(ia):
    mean = ia.mean()
    lo = np.array([0] + [k * IA_BIN_W - 0.5 for k in range(1, IA_BINS)])
    hi = np.append(lo[1:], np.inf)
    obs = np.array([((ia >= a) & (ia < b)).sum() for a, b in zip(lo, hi)])
    probs = np.exp(-lo / mean) - np.where(np.isinf(hi), 0, np.exp(-hi / mean))
    return chi_table(lo, obs, probs, len(ia), 1) | {"mean": mean}


def sv_test(sv):
    mu, sig = np.log(sv).mean(), np.log(sv).std(ddof=1)
    m = sv.mean()
    lo = np.array([MIN_SERVICE - 0.5 + k * SV_BIN_W for k in range(SV_BINS)])
    hi = np.append(lo[1:], np.inf)
    obs = np.array([((sv >= a) & (sv < b)).sum() for a, b in zip(lo, hi)])
    F = lambda x: stats.norm.cdf((np.log(x) - mu) / sig)
    base = 1 - F(lo[0])
    p_ln = (F(hi) - F(lo)) / base
    p_ln[-1] = (1 - F(lo[-1])) / base
    G = lambda x: np.exp(-x / m)
    p_ex = (G(lo) - np.where(np.isinf(hi), 0, G(hi))) / G(lo[0])
    return dict(mu=mu, sig=sig, mean=m,
                logn=chi_table(lo, obs, p_ln, len(sv), 2),
                expo=chi_table(lo, obs, p_ex, len(sv), 1))


def lcg(n=N_RANDOM, x0=LCG_X0):
    xs, x = [], x0
    for _ in range(n):
        x = (LCG_A * x + LCG_C) % LCG_M
        xs.append(x)
    xs = np.array(xs, dtype=np.int64)
    return xs, xs / LCG_M


def ks(r):
    r = np.sort(r)
    n = len(r)
    i = np.arange(1, n + 1)
    dp = (i / n - r).max()
    dm = (r - (i - 1) / n).max()
    return max(dp, dm), 1.36 / math.sqrt(n)


def variates(R, ia_mean, mu, sig):
    ia = -ia_mean * np.log(1 - R[:N_CALLS])
    U = R[N_CALLS:N_CALLS + 3 * N_TRIALS].reshape(N_TRIALS, 3)
    Y = -np.log(1 - U[:, 0])
    acc = U[:, 1] <= np.exp(-((Y - 1) ** 2) / 2)
    Z = np.where(U[:, 2] < 0.5, -Y, Y)
    S = np.exp(mu + sig * Z)
    return ia, S[acc][:N_CALLS], acc


def simulate(ia, sv, c):
    free = np.zeros(c)
    arr = np.cumsum(ia)
    start = np.empty(len(ia)); end = np.empty(len(ia)); agent = np.empty(len(ia), int)
    for i in range(len(ia)):
        k = int(np.argmin(free))
        start[i] = max(arr[i], free[k])
        end[i] = start[i] + sv[i]
        free[k] = end[i]
        agent[i] = k + 1
    wait = start - arr
    T = end.max()
    qlen = np.array([(start[:i] > arr[i]).sum() for i in range(len(ia))])
    return dict(Wq=wait.mean(), Pw=(wait > 0).mean(), W=(end - arr).mean(),
                Lq=wait.sum() / T, util=sv.sum() / (c * T), SL20=(wait <= 20).mean(),
                maxW=wait.max(), maxQ=qlen.max(), T=T, pasta=qlen.mean())


REP_SEEDS = [12345 + 7919 * r for r in range(30)]


def replications(ia_mean, mu, sig, c, seeds=REP_SEEDS):
    """Farklı LCG başlangıç değerleriyle bağımsız tekrarlar; ortalama ve %95 GA yarı genişliği."""
    res = []
    for x0 in seeds:
        _, R = lcg(x0=x0)
        a, s, _ = variates(R, ia_mean, mu, sig)
        res.append(simulate(a, s, c))
    out = {}
    for k in ("Wq", "Pw", "W", "Lq", "util", "SL20"):
        v = np.array([r[k] for r in res])
        hw = stats.t.ppf(0.975, len(v) - 1) * v.std(ddof=1) / math.sqrt(len(v))
        out[k] = (v.mean(), hw)
    return out


def erlang_c(lam, mu_rate, c):
    a = lam / mu_rate
    rho = a / c
    s = sum(a ** k / math.factorial(k) for k in range(c))
    top = a ** c / math.factorial(c) / (1 - rho)
    pw = top / (s + top)
    return pw, pw / (c * mu_rate - lam)


def main():
    w = load_window()
    ia = w.ia.dropna().values
    sv = w.sv.dropna().values
    print("pencere kayıt", len(w), "geliş arası n", len(ia), "hizmet n", len(sv))
    t = ia_test(ia)
    print("IA mean %.4f chi %.3f df %d crit %.3f p %.4f minE %.1f" % (t["mean"], t["stat"], t["df"], t["crit"], t["p"], t["min_exp"]))
    s = sv_test(sv)
    print("SV mu %.4f sig %.4f mean %.2f" % (s["mu"], s["sig"], s["mean"]))
    for k in ("logn", "expo"):
        r = s[k]; print("  ", k, "chi %.2f df %d crit %.2f p %.5f minE %.1f" % (r["stat"], r["df"], r["crit"], r["p"], r["min_exp"]))
    rng = np.random.default_rng(SAMPLE_SEED)
    samp = rng.choice(sv, SAMPLE_N, replace=False)
    ss = sv_test(samp)
    print("SAMPLE mu %.4f sig %.4f" % (ss["mu"], ss["sig"]))
    for k in ("logn", "expo"):
        r = ss[k]; print("  ", k, "chi %.2f df %d crit %.2f p %.4f minE %.2f" % (r["stat"], r["df"], r["crit"], r["p"], r["min_exp"]))
    acc_ln = acc_ex = 0
    rng2 = np.random.default_rng(7)
    for _ in range(200):
        q = sv_test(rng2.choice(sv, SAMPLE_N, replace=False))
        acc_ln += q["logn"]["p"] > 0.05; acc_ex += q["expo"]["p"] > 0.05
    print("200 alt örneklem kabul oranı: lognormal %d%%, üstel %d%%" % (acc_ln / 2, acc_ex / 2))

    X, R = lcg()
    for n in (100, KS_N):
        d, cr = ks(R[:n]); print("KS n=%d D=%.4f crit=%.4f" % (n, d, cr))
    iav, svv, acc = variates(R, t["mean"], s["mu"], s["sig"])
    print("kabul", acc.sum(), "/", N_TRIALS, "oran %.4f teorik %.4f" % (acc.mean(), math.sqrt(math.pi / (2 * math.e))))
    print("üretilen IA ort %.2f, hizmet ort %.2f (teorik %.2f)" % (iav.mean(), svv.mean(), math.exp(s["mu"] + s["sig"] ** 2 / 2)))
    for c in range(6, 11):
        r = simulate(iav, svv, c)
        lam = 1 / t["mean"]; mrate = 1 / math.exp(s["mu"] + s["sig"] ** 2 / 2)
        pw, wq = erlang_c(lam, mrate, c) if lam / mrate < c else (float("nan"),) * 2
        print(c, {k: round(v, 3) for k, v in r.items()}, "ErlangC Pw %.3f Wq %.2f" % (pw, wq))
    print("gerçek: hizmet alan çağrı ort. kuyruk süresi %.2f, terk oranı %.3f" % (
        w[w.outcome == "AGENT"].q_time.mean(), (w.outcome == "HANG").mean()))


if __name__ == "__main__":
    main()
