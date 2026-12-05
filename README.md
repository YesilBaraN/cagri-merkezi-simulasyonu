# Çağrı Merkezi Simülasyonu

Sistem Simülasyonu dersi, 2026 Güz dönemi projesi (Konu 40). Bir banka çağrı merkezi, gerçek veriyle **M/G/c** kuyruk modeli olarak simüle edilmiştir.

- Baran Yeşilyurt – G231210078
- Ertuğrul Kabaoğlu – G231210376

## Dosyalar

| Dosya | İçerik |
|---|---|
| `Cagri_Merkezi_Simulasyonu.xlsx` | 10 sayfalık çalışma kitabı, tüm hesaplar Excel formülüdür |
| `Cagri_Merkezi_Simulasyonu_Sunum.pptx` | 14 slaytlık sunum (konuşmacı notlarıyla) |
| `veri/January.txt` | Kullanılan ham veri (Ocak 1999) |
| `kod/` | Excel ve sunumu üreten, sonuçları doğrulayan Python/PowerShell betikleri |

## Ödev maddeleri → Excel sayfaları

1. Senaryo → `Senaryo`
2. Veri seti → `Veri`
3. Histogram, dağılım ve Ki-kare testi → `Gelis_KiKare` (üstel), `Hizmet_KiKare` (lognormal)
4. Rasgele sayı üretimi (aX+c mod m) ve Kolmogorov testi → `LCG`, `Kolmogorov`
5. Rasgele değişken üretimi → `Ters_Donusum` (üstel), `Kabul_Red` (lognormal)
6. Simülasyon tablosu → `Simulasyon` (500 çağrı; temsilci sayısı sarı hücreden 1–10 arası değiştirilebilir)
7. Sistem analizi → `Analiz`

## Temel sonuçlar

| | Değer |
|---|---|
| Geliş arası süre | Üstel, ortalama 30,80 sn (χ² = 19,26 < 22,36) |
| Hizmet süresi | Lognormal, μ = 4,916, σ = 0,896 (χ² = 16,68 < 19,68) |
| Kolmogorov-Smirnov | N = 100: D = 0,102 < 0,136 · N = 3000: D = 0,012 < 0,025 |
| 8 temsilci, 30 tekrar | Ortalama bekleme 71 ± 24 sn, doluluk %78, 20 sn hizmet seviyesi %60 |
| Öneri | Yoğun saatte en az 9 temsilci; %80/20 hedefi için 10 temsilci |

## Yeniden üretme

Python 3 (numpy, scipy, pandas, openpyxl, python-pptx) ve Windows'ta Microsoft Excel/PowerPoint gerekir.

```powershell
py kod\build_excel.py
powershell -ExecutionPolicy Bypass -File kod\excel_recalc.ps1 -Path "$PWD\Cagri_Merkezi_Simulasyonu.xlsx"
py kod\verify.py
py kod\build_pptx.py
```

`verify.py`, Excel'in hesapladığı değerleri `model.py` referans hesaplarıyla karşılaştırır.

## Veri kaynağı

"Anonymous Bank" Call-Center Data, I. Guedj & A. Mandelbaum, Technion – İsrail Teknoloji Enstitüsü (1999).
Erişim: [Universität Bern, IMSV](https://www.math-stat.unibe.ch/studium/skripten_und_lehrmaterial/datensaetze_imsv/callcenter/index_ger.html).
Veri, kaynak gösterilmesi koşuluyla akademik kullanım için ücretsizdir.
