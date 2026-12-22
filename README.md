# Çağrı Merkezi Simülasyonu

Sistem Simülasyonu dersi, 2026 Güz dönemi projesi (Konu 40). Bir banka çağrı merkezi, gerçek veriyle **M/G/c** kuyruk modeli olarak simüle edilmiştir.

- Baran Yeşilyurt – G231210078
- Ertuğrul Kabaoğlu – G231210376

## Dosyalar

| Dosya | İçerik |
|---|---|
| `sunum/Cagri_Merkezi_Simulasyonu_Sunum.pptx` | 10 slaytlık kısa sunum, ≈ 7 dk (konuşmacı notlarıyla) |
| `sunum/Konusma_Metni.docx` | Kişi kişi konuşma metni: Baran slayt 1–5, Ertuğrul slayt 6–10 |
| `sunum/Ham_Veri.xlsx` | Ham veri: kullanılan 4.220 çağrı kaydı (`Veri` sayfası) |
| `sunum/Islemler.xlsx` | Excel'de yapılan işlemler: 10 sayfa, tüm hesaplar Excel formülüdür |
| `veri/January.txt` | Kullanılan ham veri (Ocak 1999) |
| `kod/` | Excel ve sunumu üreten, sonuçları doğrulayan Python/PowerShell betikleri |

## Ödev maddeleri → Excel sayfaları

Madde 2 `Ham_Veri.xlsx` içinde, diğerleri `Islemler.xlsx` içindedir.

1. Senaryo → `Senaryo`
2. Veri seti → `Veri` (`Ham_Veri.xlsx`)
3. Histogram, dağılım ve Ki-kare testi → `Gelis_KiKare` (üstel), `Hizmet_KiKare` (lognormal)
4. Rasgele sayı üretimi (aX+c mod m) ve Kolmogorov testi → `LCG`, `Kolmogorov`
5. Rasgele değişken üretimi → `Ters_Donusum` (üstel), `Kabul_Red` (lognormal)
6. Simülasyon tablosu → `Simulasyon` (2.000 çağrı; temsilci sayısı sarı hücreden 1–10 arası değiştirilebilir)
7. Sistem analizi → `Analiz` (tek koşu, teori, gerçek sistem) ve `Tekrarlar` (30 bağımsız tekrar, c = 6–10 senaryoları)

`Tekrarlar` sayfası Excel'in **Veri Tablosu** (Durum Çözümlemesi) özelliğini kullanır: model her tohum ve her temsilci sayısı için yeniden hesaplanır.
Dosyanın hesap modu "veri tabloları dışında otomatik" olarak kaydedilmiştir; bir girdiyi değiştirdikten sonra tabloları güncellemek için **F9**'a basın (yaklaşık 10 saniye sürer).

`Islemler.xlsx`, veriyi `Ham_Veri.xlsx` dosyasından Excel dış bağlantısıyla okur; iki dosyayı aynı klasörde tutun.
Excel açılışta "bağlantıları güncelle" uyarısı verirse **İçeriği Etkinleştir / Güncelleştir** deyin. Ham_Veri.xlsx yanında değilse son kaydedilen değerler görünür.

## Temel sonuçlar

| | Değer |
|---|---|
| Geliş arası süre | Üstel, ortalama 30,80 sn (χ² = 19,26 < 22,36) |
| Hizmet süresi | Lognormal, μ = 4,916, σ = 0,896 (χ² = 16,68 < 19,68) |
| Kolmogorov-Smirnov | N = 100: D = 0,102 < 0,136 · N = 3000: D = 0,012 < 0,025 |
| 8 temsilci, 30 tekrar | Ortalama bekleme 85 ± 13 sn, doluluk %83, 20 sn hizmet seviyesi %53 |
| Model kontrolü (PASTA) | Gelişte görülen ortalama kuyruk 3,11 ≈ zaman ortalaması Lq 3,01 |
| Öneri | Yoğun saatte en az 9 temsilci; %80/20 hedefi için 10 temsilci |

## Sunum planı

| Slaytlar | Sunan | Konu | Süre |
|---|---|---|---|
| 1–5 | Baran | Kapak, problem ve senaryo, veri, Ki-kare testleri, LCG ve Kolmogorov (madde 1–4) | ≈ 3:20 |
| 6–10 | Ertuğrul | Değişken üretimi, simülasyon tablosu, sonuçlar ve öneri (madde 5–7) | ≈ 3:25 |

Toplam ≈ 6:45. Slaytlardaki cümleler okunarak anlatılabilecek biçimde yazılmıştır. Her slaytın sağ üstünde süresi, sağ altında anlatan kişi yazar; konuşmacı notları "SÜRE 0:50." ile başlayan tam konuşma metnini içerir.

## Yeniden üretme

Python 3 (numpy, scipy, pandas, openpyxl, python-pptx) ve Windows'ta Microsoft Excel/PowerPoint gerekir.

```powershell
py kod\build_excel.py
powershell -ExecutionPolicy Bypass -File kod\excel_recalc.ps1 -Path "$PWD\sunum\Cagri_Merkezi_Simulasyonu.xlsx"
py kod\split_excel.py
py kod\verify.py
py kod\build_pptx.py
py kod\build_konusma.py
```

`build_excel.py` 11 sayfalık tam kitabı üretir, `excel_recalc.ps1` Veri Tablolarını oluşturup kitabı Excel'de hesaplatır, `split_excel.py` onu `Ham_Veri.xlsx` ve `Islemler.xlsx` olarak ikiye ayırır. `verify.py`, Excel'in hesapladığı değerleri (30 tekrarlı tablolar dahil) `model.py` referans hesaplarıyla karşılaştırır.

## Veri kaynağı

"Anonymous Bank" Call-Center Data, I. Guedj & A. Mandelbaum, Technion – İsrail Teknoloji Enstitüsü (1999).
Erişim: [Universität Bern, IMSV](https://www.math-stat.unibe.ch/studium/skripten_und_lehrmaterial/datensaetze_imsv/callcenter/index_ger.html).
Veri, kaynak gösterilmesi koşuluyla akademik kullanım için ücretsizdir.
