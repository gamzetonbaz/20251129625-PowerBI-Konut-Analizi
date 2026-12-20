# Power BI ile Türkiye Konut Satış Analizi (TÜİK Verisi)

| | |
|---|---|
| **Ders** | Sistem Analizi ve Tasarım — Final Uygulaması |
| **Hazırlayan** | Gamze Tonbaz (20251129625) |
| **Öğretim Elemanı** | Doç. Dr. Abdülkadir Koçer |
| **Tarih** | Aralık 2026 |

Bu depo, dönem boyunca araştırdığım **Microsoft Power BI** konusunun uygulamasıdır. TÜİK'in kamuya açık **konut ve iş yeri satış istatistikleri** Excel üzerinden Power BI'a aktarılmış, Power Query ile temizlenmiş, yıldız şema ile modellenmiş, DAX ölçüleriyle hesaplanmış ve üç sayfalık etkileşimli bir rapora dönüştürülmüştür.

![Genel Bakış](gorseller/01_genel_bakis.jpg)

---

## İçindekiler

1. [Amaç](#1-amaç)
2. [Depo içeriği](#2-depo-içeriği)
3. [Veri kaynağı](#3-veri-kaynağı)
4. [Raporu açma](#4-raporu-açma)
5. [Uygulama adımları](#5-uygulama-adımları)
6. [Rapor sayfaları](#6-rapor-sayfaları)
7. [Bulgular](#7-bulgular)
8. [Sınırlılıklar](#8-sınırlılıklar)
9. [Kaynaklar](#9-kaynaklar)

---

## 1. Amaç

Uygulamanın amacı, Power BI'ın temel iş akışını gerçek bir veri üzerinde göstermektir:

**Excel verisi → Power Query (temizleme) → Veri modeli (yıldız şema) → DAX ölçüleri → Etkileşimli rapor**

Analiz soruları:

- Türkiye'de konut satışları 2022–2026 döneminde nasıl bir seyir izledi?
- Satışlarda ilk el ve ikinci el konutların payı nedir?
- İpotekli (kredili) satışların payı yıllara göre nasıl değişti?
- Satışlar iller ve bölgeler arasında nasıl dağılıyor?
- Satışlarda aylara bağlı bir mevsimsellik var mı?

## 2. Depo içeriği

```
├── README.md                         Bu açıklama
├── rapor/
│   └── Konut_Satis_Analizi.pbix      Power BI raporu (asıl uygulama)
├── veri/
│   └── TUIK_Konut_Satis_Veri_Seti.xlsx   TÜİK verisi (Excel)
├── kod/
│   ├── power-query/                  Power Query (M) kodları
│   │   ├── TUIK_Hazirlik.m
│   │   └── Satislar_ve_SatisTurleri.m
│   └── dax/                          DAX kodları
│       ├── Takvim.dax
│       └── Olculer.dax
├── belge/                            Literatür incelemesi ve uygulama raporu (Word + PDF)
└── gorseller/                        Ekran görüntüleri
```

## 3. Veri kaynağı

| | |
|---|---|
| **Kaynak** | Türkiye İstatistik Kurumu (TÜİK) – Konut ve İş Yeri Satış İstatistikleri |
| **Tablo** | Satış Durumuna ve Satış Şekline Göre Satış Sayıları (İl) — `TR,DF_SATIS_SEKLI_DURUMU_ILILCE_V3` |
| **Adres** | https://databrowser2.tuik.gov.tr/#/tr/tuik/TR,DF_SATIS_SEKLI_DURUMU_ILILCE_V3,1.0 |
| **Kapsam** | 81 il, aylık, Ocak 2022 – Ekim 2026 |
| **Satır sayısı** | 54.684 (ham), 35.902 (temizlenmiş) |
| **İndirme tarihi** | 13.12.2026 |

Excel dosyasında üç sayfa vardır:

- **TUIK_Veri** (`tblTUIK`): TÜİK'ten geldiği hâliyle ham veri
- **Iller** (`tblIller`): il kodu, il adı, plaka ve İBBS Düzey 1 bölgesi
- **Aciklama**: kaynak ve kodların açıklaması

![Excel verisi](gorseller/00_excel_veri.png)

Veride iki kırılım vardır:

| Kırılım | Satış türleri |
|---|---|
| Satış durumuna göre | İlk El + İkinci El = Toplam |
| Satış şekline göre | İpotekli + Diğer = Toplam |

> **Önemli:** "Toplam" satırları her iki kırılımda da tekrarlanır. Ham veri doğrudan toplanırsa her satış **dört kez** sayılır. Bu nedenle Power Query'de Toplam satırları çıkarılmış, ölçüler yalnızca tek kırılım üzerinden tanımlanmıştır.

Veri doğrulandı: aylık toplamlar TÜİK haber bültenleriyle birebir aynıdır. Örneğin Ekim 2026 için 23.286 ipotekli ve 107.786 diğer satış vardır, toplam 131.072.

## 4. Raporu açma

1. Depoyu indirin: **Code → Download ZIP**, ardından ZIP'i açın.
2. Power BI Desktop ile `rapor/Konut_Satis_Analizi.pbix` dosyasını açın. Power BI Desktop ücretsizdir ve yalnızca Windows'ta çalışır.
3. Rapor, verinin bir kopyasını içinde taşır; açmak için ek bir işlem gerekmez.
4. **Yenile** düğmesini kullanmak isterseniz Excel dosyasının yolunu kendi bilgisayarınıza göre güncelleyin: **Giriş → Veri dönüştürme → Veri kaynağı ayarları → Kaynağı Değiştir → `veri/TUIK_Konut_Satis_Veri_Seti.xlsx`**.

## 5. Uygulama adımları

### 5.1. Veriyi alma

**Giriş → Veri al → Excel çalışma kitabı** ile Excel dosyası açıldı. Gezgin penceresinde `tblTUIK` ve `tblIller` tabloları seçilip **Verileri Dönüştür** ile Power Query'ye geçildi.

### 5.2. Power Query ile temizleme

`TUIK_Hazirlik` adlı ara sorguda sırasıyla şu adımlar uygulandı:

| Adım | Ne yapıyor? |
|---|---|
| `Secilen` | Gerekli 7 sütunu bırakır, boş meta veri sütunlarını atar |
| `Adlandirilan` | Sütunlara kısa adlar verir (`Gözlem Değeri` → `Adet` vb.) |
| `ToplamHaric` | "Toplam" satırlarını çıkarır (çift sayımı önler) |
| `TarihEkle` | `2022-01` biçimindeki dönemden tarih üretir |
| `GostergeEkle` | `MII_KSS` → Konut, `MII_ISS` → İş Yeri |
| `Turler` | Veri türlerini ayarlar |

Bu sorgudan **Başvuru** ile iki tablo türetildi: `Satislar` (olgu) ve `SatisTurleri` (boyut). `TUIK_Hazirlik` modele yüklenmez. Kodlar: [`kod/power-query/`](kod/power-query/)

![Power Query](gorseller/05_power_query.jpg)

Power Query'de her adım kaydedildiği için TÜİK yeni ay verisini yayımladığında Excel dosyasını güncelleyip **Yenile**'ye basmak yeterlidir; bütün temizlik otomatik olarak tekrarlanır.

### 5.3. Veri modeli (yıldız şema)

Ortada `Satislar` olgu tablosu, çevresinde üç boyut tablosu yer alır. Tüm ilişkiler **bire-çok (1:\*)** ve **tek yönlüdür**.

| Boyut tablosu | Bağlantı sütunu | Olgu tablosu |
|---|---|---|
| `Takvim` | `Date` | `Satislar[Tarih]` |
| `Iller` | `IlKodu` | `Satislar[IlKodu]` |
| `SatisTurleri` | `SatisTuruKod` | `Satislar[SatisTuruKod]` |

![Veri modeli](gorseller/04_veri_modeli.jpg)

`Takvim` tablosu DAX ile oluşturuldu ve **tarih tablosu olarak işaretlendi**. Takvim, verideki son ay olan Ekim 2026'da biter. Böylece eksik olan 2026 yılı, 2025'in tamamıyla değil aynı dönemiyle (Ocak–Ekim) karşılaştırılır. Kod: [`kod/dax/Takvim.dax`](kod/dax/Takvim.dax)

### 5.4. DAX ölçüleri

| Ölçü | Açıklama |
|---|---|
| `Konut Satışı` | Konut satış adedi (tek kırılım üzerinden, çift sayım yok) |
| `İlk El Satış`, `İkinci El Satış` | Satış durumuna göre |
| `İpotekli Satış`, `Diğer Satış` | Satış şekline göre |
| `İş Yeri Satışı` | İş yeri satış adedi |
| `İlk El Payı %`, `İpotekli Payı %` | Konut satışları içindeki pay |
| `Türkiye Payı %` | İlin Türkiye içindeki payı (`REMOVEFILTERS`) |
| `Konut Satışı (Önceki Yıl)` | `SAMEPERIODLASTYEAR` ile geçen yılın aynı dönemi |
| `Yıllık Değişim %` | Önceki yılın aynı dönemine göre değişim |
| `Aylık Ortalama Satış` | Aynı ayın yıllar arası ortalaması (`AVERAGEX`) |

Tüm formüller: [`kod/dax/Olculer.dax`](kod/dax/Olculer.dax)

## 6. Rapor sayfaları

### Sayfa 1 – Genel Bakış

Yıl dilimleyicisi, dört gösterge kartı (konut satışı, yıllık değişim, ilk el payı, ipotekli payı), aylık ilk el / ikinci el yığılmış sütun grafiği, yıllık satış grafiği ve satış şekli halka grafiği. Ekran görüntüsünde 2026 yılı seçilidir.

![Genel Bakış](gorseller/01_genel_bakis.jpg)

### Sayfa 2 – İl ve Bölge

En çok konut satılan 15 il (İlk N filtresi), İBBS Düzey 1 bölgelerine göre satışlar ve il tablosu. Yıl dilimleyicisi ilk sayfayla eşitlenmiştir. Ekran görüntüsünde 2025 yılı seçilidir.

![İl ve Bölge](gorseller/02_il_ve_bolge.jpg)

### Sayfa 3 – Finansman ve Mevsimsellik

Yıllara göre ipotekli satış payı, aylara göre ortalama satış ve yıllık özet tablosu.

![Finansman ve Mevsimsellik](gorseller/03_finansman_ve_mevsimsellik.jpg)

Görseller birbirine bağlıdır: bir grafikte bir öğeye tıklandığında sayfadaki diğer görseller de o seçime göre süzülür.

## 7. Bulgular

| Yıl | Konut satışı | İlk el payı | İpotekli payı | İş yeri satışı |
|---|---:|---:|---:|---:|
| 2022 | 1.625.774 | %33,6 | %18,7 | 208.747 |
| 2023 | 1.330.135 | %33,3 | %14,3 | 173.030 |
| 2024 | 1.549.760 | %33,4 | %10,8 | 193.657 |
| 2025 | 1.760.292 | %32,4 | %14,1 | 216.560 |
| 2026 (Oca–Eki) | 1.223.991 | %33,5 | %19,2 | 152.032 |

- **2025**, incelenen dönemin en yüksek satış yılıdır.
- **2026'nın ilk on ayında** konut satışları 2025'in aynı dönemine göre **%9,2 azalmıştır**. Buna karşın **ipotekli satışlar %20,8 artmıştır**; düşüş kredisiz satışlardan kaynaklanmaktadır.
- Satışların yaklaşık **üçte biri ilk el**, üçte ikisi ikinci el konutlardır.
- Satışlar yoğunlaşmıştır: 2025'te **İstanbul tek başına %17,6**, **ilk beş il %40,5** paya sahiptir.
- Belirgin bir **mevsimsellik** vardır: en yüksek satışlar **Aralık**, en düşük satışlar **Ocak** ayındadır.

## 8. Sınırlılıklar

- TÜİK verisi satış **adedini** içerir; fiyat ve metrekare bilgisi yoktur.
- Satışlar nüfusa oranlanmadığı için il karşılaştırmaları büyük ölçüde nüfus büyüklüğünü yansıtır.
- Bulgular betimleyicidir; ipotekli satışlar ve mevsimsellik için nedensel bir analiz yapılmamıştır.

## 9. Kaynaklar

- TÜİK (2026). *Konut ve iş yeri satış istatistikleri: Satış durumuna ve satış şekline göre satış sayıları (il)* [Veri seti]. https://databrowser2.tuik.gov.tr
- TÜİK (2026). *Konut ve İş Yeri Satış İstatistikleri, Ekim 2026* [Haber bülteni]. https://veriportali.tuik.gov.tr/tr/press/58348
- Microsoft (2024). *Understand star schema and the importance for Power BI*. https://learn.microsoft.com/power-bi/guidance/star-schema
- Microsoft (2024). *DAX overview*. https://learn.microsoft.com/dax/dax-overview
- Microsoft (2024). *What is Power Query?* https://learn.microsoft.com/power-query/power-query-what-is-power-query
- Kimball, R. & Ross, M. (2013). *The Data Warehouse Toolkit* (3rd ed.). Wiley.
- Russo, M. & Ferrari, A. (2019). *The Definitive Guide to DAX* (2nd ed.). Microsoft Press.

Literatür incelemesinin tamamı [`belge/`](belge/) klasöründeki raporda yer almaktadır.

---

**Not:** Power Query adımları ve Takvim tablosu tarafımdan hazırlanmıştır. Veri modeli ilişkileri, DAX ölçüleri ve rapor görsellerinin kurulumunda yapay zekâ asistanı (Claude) desteği alınmıştır.
