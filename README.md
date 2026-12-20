# Logo Tiger SQL Kodlarım ve Excel VBA Makrolarım

Logo Tiger ERP için hazırlanmış muhasebe, finans, fatura, KDV, cari kontrol, dış ticaret ve maliyet analizi SQL sorguları ile Excel VBA makroları koleksiyonu.

> **Güvenlik Notu:** `excel-makrolari/` klasöründeki tüm VBA dosyalarında `SERVER`, `FIRMA` / `DB` / `DB_NAME`, `SQLKUL` ve `SQLPASS` alanları bilinçli olarak boş (`""`) bırakılmıştır. Makroları kullanmadan önce bu alanlara kendi SQL Server ve Logo bağlantı bilgilerinizi giriniz.

---

## Yer Tutucular (SQL Dosyaları)

| Yer Tutucu | Açıklama | Örnek |
| --- | --- | --- |
| `{FIRMNR}` | Logo firma numarası (3 haneli) | `100` |
| `{PERIODNRPP}` | Logo dönem numarası (2 haneli) | `01` |
| `{FIILI710}` | `SMM` sorgusunda malzeme maliyeti yöntemi (`0`: reçete, `1`: fiili 710 sarfı) | `0` |
| `'2026-01-01'` / `'20260101'` | Örnek başlangıç/bitiş tarih filtreleri (kendi aralığınıza göre güncelleyin) | `'2026-12-31'` |

---

## SQL Sorguları (Kök Dizin — 32 Dosya)

### Mizan, Muavin ve Mali Tablolar
| Dosya | Açıklama |
| --- | --- |
| [Ayrıntılı Muavin Verir Kİmin Eklediğini ve Değiştirdiğini tarihiyle gösterir.sql](Ayrıntılı%20Muavin%20Verir%20Kİmin%20Eklediğini%20ve%20Değiştirdiğini%20tarihiyle%20gösterir.sql) | Ekleyen/son değiştiren kullanıcı, tarih bilgileri ve yürüyen bakiyeli ayrıntılı muavin |
| [Muavin Defter.sql](Muavin%20Defter.sql) | Adat hesaplamaya uygun yürüyen bakiyeli muavin defter |
| [Mizan.sql](Mizan.sql) | Kapanış fişi dahil/hariç (`TRCODE 7`) genel mizan |
| [Mizan - Sadece Alt Kırılımlar.sql](Mizan%20-%20Sadece%20Alt%20Kırılımlar.sql) | Yalnızca alt kırılım hesaplarını listeleyen mizan |
| [Gelir Tablosu.sql](Gelir%20Tablosu.sql) | 620 SMM ve 621 STMM hesaplamalı otomatik gelir tablosu |
| [Bilanço.sql](Bilanço.sql) | Aktif / pasif karşılaştırmalı bilanço sorgusu |
| [Ters Bakiye Kontrolü.sql](Ters%20Bakiye%20Kontrolü.sql) | 1–5 ana hesap grupları için ters bakiye kontrolü |
| [Hesap Planına Eklenenleri ve Kimin Eklediğini Bulur.sql](Hesap%20Planına%20Eklenenleri%20ve%20Kimin%20Eklediğini%20Bulur.sql) | Hesap planına yeni eklenen hesapları ve ekleyen kullanıcıyı bulur |

### Fatura ve KDV Kontrolleri
| Dosya | Açıklama |
| --- | --- |
| [191 Kdv Oranı Kontrolü.sql](191%20Kdv%20Oranı%20Kontrolü.sql) | 191 İndirilecek KDV oran kontrolü |
| [391 Kdv Oranı Kontrolü.sql](391%20Kdv%20Oranı%20Kontrolü.sql) | 391 Hesaplanan KDV oran kontrolü |
| [KDV Durumu.sql](KDV%20Durumu.sql) | 190/191/391/360 KDV hesap bakiyeleri özeti |
| [Ön Muhasebe Kdv Raporu Fiyat Farkları İçin Özel.sql](Ön%20Muhasebe%20Kdv%20Raporu%20Fiyat%20Farkları%20İçin%20Özel.sql) | Fiyat farkı faturaları için özel ön muhasebe KDV raporu |
| [Ayrıntılı Fatura Dökümü.sql](Ayrıntılı%20Fatura%20Dökümü.sql) | Fatura bazlı özet döküm (tevkifat, muafiyet, iptal durumu) |
| [Fatura Kontrol ve Mükerrer Kontrolü.sql](Fatura%20Kontrol%20ve%20Mükerrer%20Kontrolü.sql) | Yevmiye no ve birleşik kontrol anahtarıyla mükerrer fatura tespiti |
| [SatirAyrintiliFaturaDokumu.sql](SatirAyrintiliFaturaDokumu.sql) | GTIP ve malzeme hacmi (`HACİM`) alanlı satır ayrıntılı fatura dökümü |
| [SatirAyrintiliFaturaDokumu_Sade.sql](SatirAyrintiliFaturaDokumu_Sade.sql) | Sadeleştirilmiş satır ayrıntılı fatura dökümü |
| [Satır Ayrıntılı Fatura Dökümü (Muhasebe Entegrasyonlu).sql](Satır%20Ayrıntılı%20Fatura%20Dökümü%20(Muhasebe%20Entegrasyonlu).sql) | Yevmiye, irsaliye, fiyat farkı bağlantısı ve satır bazlı muhasebe tutarlı döküm |
| [İşlem Dövizli Fatura Dökümü.sql](İşlem%20Dövizli%20Fatura%20Dökümü.sql) | İşlem dövizli fatura dökümü |

### Maliyet Analizi ve Satış Performansı (v2)
| Dosya | Açıklama |
| --- | --- |
| [SMM - Satılan Mamul Maliyeti.sql](SMM%20-%20Satılan%20Mamul%20Maliyeti.sql) | Satılan mamul maliyeti (yansıtma fişlerini ayıran v2) |
| [STMM - Satılan Ticari Mal Maliyeti.sql](STMM%20-%20Satılan%20Ticari%20Mal%20Maliyeti.sql) | Satılan ticari mal maliyeti (`TRCODE` bazlı v2) |
| [Pazarlamacı Satış Performansı.sql](Pazarlamacı%20Satış%20Performansı.sql) | Pencere fonksiyonu ve CTE ile optimize edilmiş pazarlamacı fatura satır raporu |

### Cari, Banka, Çek-Senet ve Bağlantı Kontrolleri
| Dosya | Açıklama |
| --- | --- |
| [Cari Hesap Fişleri.sql](Cari%20Hesap%20Fişleri.sql) | Serbest meslek makbuzu ve kur farkı cari hesap fişleri |
| [Cari Hesaplar Genel Muhasebe Bağlantı Kontrolü.sql](Cari%20Hesaplar%20Genel%20Muhasebe%20Bağlantı%20Kontrolü.sql) | 120/320 muhasebe kodu ile cari kart kodu eşleşme kontrolü |
| [Sabit Kıymetler Genel Muhasebe Bağlantı Kontrolü.sql](Sabit%20Kıymetler%20Genel%20Muhasebe%20Bağlantı%20Kontrolü.sql) | 25x/26x muhasebe kodu ile demirbaş kartı eşleşme kontrolü |
| [Ön Muhasebe ve Genel Muhasebedeki Cariler Arasında Bakiye Farkını Bulur.sql](Ön%20Muhasebe%20ve%20Genel%20Muhasebedeki%20Cariler%20Arasında%20Bakiye%20Farkını%20Bulur.sql) | Ön muhasebe ve genel muhasebe cari bakiye karşılaştırması |
| [Uzun Süre Hareket Görmeyen Carileri Gösterir.sql](Uzun%20Süre%20Hareket%20Görmeyen%20Carileri%20Gösterir.sql) | Uzun süre hareket görmeyen cari hesapların tespiti |
| [Ortaklar ve İlişkili Şirketler Bakiye Durumu - Genel Muhasebe.sql](Ortaklar%20ve%20İlişkili%20Şirketler%20Bakiye%20Durumu%20-%20Genel%20Muhasebe.sql) | 131–133, 231–233, 331–333, 431–433 hesap bakiyeleri |
| [Ortaklar ve İlişkili Şirketler Bakiye Durumu - Ön Muhasebe.sql](Ortaklar%20ve%20İlişkili%20Şirketler%20Bakiye%20Durumu%20-%20Ön%20Muhasebe.sql) | Peşin ödemeler hariç cari bazlı ön muhasebe bakiyesi |
| [Banka Hareketleri Muhasebeleşme Raporu.sql](Banka%20Hareketleri%20Muhasebeleşme%20Raporu.sql) | TL/USD/EUR banka hareketleri ve muhasebeleşme durumu |
| [Müşteri Çek-Senet Raporu.sql](Müşteri%20Çek-Senet%20Raporu.sql) | Çek/senet durum ve muhasebeleşme kontrol raporu |

### Dış Ticaret
| Dosya | Açıklama |
| --- | --- |
| [İhracat Modülü Verilerini Çeker.sql](İhracat%20Modülü%20Verilerini%20Çeker.sql) | GB no, intaç tarihi ve muhasebe tutarlı ihracat raporu |
| [İthalat Raporu Kontrolü.sql](İthalat%20Raporu%20Kontrolü.sql) | GB no, kapanış tarihi ve muhasebe tutarlı ithalat raporu |

---

## Excel VBA Makroları (`excel-makrolari/` — 21 Dosya)

Tüm makrolar şifre/sunucu bilgisi olmadan temizlenmiş `.vba` dosyaları halinde eklenmiştir:

| Dosya | Kapsam |
| --- | --- |
| [Adat Hesapla (Muavin ve TCMB).vba](excel-makrolari/Adat%20Hesapla%20(Muavin%20ve%20TCMB).vba) | Muavin çekme + TCMB avans faiz oranı ile adat hesaplama |
| [Banka Hareketleri Muhasebeleşme Raporu.vba](excel-makrolari/Banka%20Hareketleri%20Muhasebeleşme%20Raporu.vba) | Banka hareketleri ve muhasebeleşme raporu |
| [Cari Hesaplar Genel Muhasebe Bağlantı Kontrolü.vba](excel-makrolari/Cari%20Hesaplar%20Genel%20Muhasebe%20Bağlantı%20Kontrolü.vba) | Cari hesap ↔ muhasebe bağlantısı kontrolü |
| [Fatura Kontrol ve Mükerrer Kontrolü.vba](excel-makrolari/Fatura%20Kontrol%20ve%20Mükerrer%20Kontrolü.vba) | Fatura ve mükerrer fatura kontrolü |
| [Gelir Tablosu - Bilanço - Maliyet Analizi.vba](excel-makrolari/Gelir%20Tablosu%20-%20Bilanço%20-%20Maliyet%20Analizi.vba) | Gelir Tablosu, Bilanço, SMM ve STMM sayfaları |
| [KDV Durumu Tüm Firmalar.vba](excel-makrolari/KDV%20Durumu%20Tüm%20Firmalar.vba) | Çoklu firma KDV durumu tablosu |
| [Mizan.vba](excel-makrolari/Mizan.vba) | Genel mizan |
| [Mizan (Sadece Alt Kırılımlar).vba](excel-makrolari/Mizan%20(Sadece%20Alt%20Kırılımlar).vba) | Sadece alt kırılım hesaplı mizan |
| [Muavin (Ekleyen ve Değiştirenle).vba](excel-makrolari/Muavin%20(Ekleyen%20ve%20Değiştirenle).vba) | Ekleyen/değiştiren kullanıcı bilgili muavin |
| [Müşteri Çek-Senet Raporları.vba](excel-makrolari/Müşteri%20Çek-Senet%20Raporları.vba) | Müşteri çek ve senet raporu |
| [Ortaklar Bakiye Durumu (Genel Muhasebe).vba](excel-makrolari/Ortaklar%20Bakiye%20Durumu%20(Genel%20Muhasebe).vba) | Holding/çoklu firma ve tekli firma ortaklar bakiye raporu |
| [Ortaklar ve İlişkili Şirketler Bakiye Durumu (Ön Muhasebe).vba](excel-makrolari/Ortaklar%20ve%20İlişkili%20Şirketler%20Bakiye%20Durumu%20(Ön%20Muhasebe).vba) | Ön muhasebe ortaklar/ilişkili şirketler bakiye raporu |
| [İlişkili Şirketler Mutabakat (Genel Muhasebe).vba](excel-makrolari/İlişkili%20Şirketler%20Mutabakat%20(Genel%20Muhasebe).vba) | Genel muhasebe ilişkili şirketler mutabakatı |
| [Sabit Kıymetler Genel Muhasebe Bağlantı Kontrolü.vba](excel-makrolari/Sabit%20Kıymetler%20Genel%20Muhasebe%20Bağlantı%20Kontrolü.vba) | Demirbaş ↔ muhasebe bağlantısı kontrolü |
| [Satır Ayrıntılı Fatura Dökümü.vba](excel-makrolari/Satır%20Ayrıntılı%20Fatura%20Dökümü.vba) | Muhasebe entegrasyonlu fatura dökümü ve cari hesap fişleri |
| [Satır Ayrıntılı Fatura Dökümü (Hacim).vba](excel-makrolari/Satır%20Ayrıntılı%20Fatura%20Dökümü%20(Hacim).vba) | Hacim bilgili fatura dökümü ve cari hesap fişleri |
| [TCMB Kurlar.vba](excel-makrolari/TCMB%20Kurlar.vba) | TCMB günlük döviz kurlarını Excel'e çekme makrosu |
| [Ters Bakiye Kontrol.vba](excel-makrolari/Ters%20Bakiye%20Kontrol.vba) | Ters bakiye kontrolü ve mizan |
| [Ön Muhasebe - Genel Muhasebe Karşılaştırma.vba](excel-makrolari/Ön%20Muhasebe%20-%20Genel%20Muhasebe%20Karşılaştırma.vba) | Ön muhasebe–genel muhasebe bakiye karşılaştırması ve mizan |
| [İhracat Raporu Kontrolü.vba](excel-makrolari/İhracat%20Raporu%20Kontrolü.vba) | İhracat raporu ve TCMB intaç kuru kontrolü |
| [İthalat Raporu Kontrolü.vba](excel-makrolari/İthalat%20Raporu%20Kontrolü.vba) | İthalat raporu ve TCMB kur kontrolü |
