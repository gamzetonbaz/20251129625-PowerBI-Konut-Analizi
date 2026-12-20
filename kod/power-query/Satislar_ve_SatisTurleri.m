// Satislar (olgu tablosu) — TUIK_Hazirlik sorgusuna "Başvuru" ile oluşturulur
let
    Kaynak = TUIK_Hazirlik,
    Sutunlar = Table.SelectColumns(Kaynak, {"Tarih", "IlKodu", "SatisTuruKod", "Gosterge", "Adet"})
in
    Sutunlar


// SatisTurleri (boyut tablosu) — TUIK_Hazirlik sorgusuna "Başvuru" ile oluşturulur
// Sonuç 4 satırdır: İpotekli, Diğer (satış şekline göre); İlk El, İkinci El (satış durumuna göre)
let
    Kaynak = TUIK_Hazirlik,
    Sutunlar = Table.SelectColumns(Kaynak, {"SatisTuruKod", "SatisTuru", "Kirilim"}),
    Tekil = Table.Distinct(Sutunlar)
in
    Tekil


// Iller (boyut tablosu) — Excel'deki tblIller tablosu doğrudan yüklenir
// Sütunlar: IlKodu (İBBS Düzey 3), Il, Plaka, BolgeKodu, Bolge (İBBS Düzey 1)
