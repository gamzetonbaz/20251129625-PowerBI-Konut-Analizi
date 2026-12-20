// TUIK_Hazirlik
// TÜİK'ten indirilen ham veriyi temizleyen ara sorgu.
// Power BI'da "Yüklemeyi etkinleştir" kapalıdır; Satislar ve SatisTurleri bu sorgudan türetilir.
// NOT: Dosya yolunu kendi bilgisayarınızdaki konuma göre değiştirin
//      (Power Query > Giriş > Veri kaynağı ayarları > Kaynağı Değiştir).
let
    Kaynak = Excel.Workbook(File.Contents("C:\...\veri\TUIK_Konut_Satis_Veri_Seti.xlsx"), null, true),

    // Excel'deki tblTUIK tablosu (TÜİK'ten geldiği hâliyle 22 sütun)
    Ham = Kaynak{[Item = "tblTUIK", Kind = "Table"]}[Data],

    // Yalnızca gerekli sütunlar; boş meta veri sütunları atılır
    Secilen = Table.SelectColumns(Ham, {
        "SATIS_TURU", "Satış Türü (_T)", "REF_AREA", "Konut ve iş yeri Gösterge (2)",
        "INDICATOR", "Zaman (TIME_PERIOD)", "Gözlem Değeri"}),

    // Kısa ve Türkçe karakter içermeyen sütun adları
    Adlandirilan = Table.RenameColumns(Secilen, {
        {"SATIS_TURU", "SatisTuruKod"}, {"Satış Türü (_T)", "SatisTuru"},
        {"REF_AREA", "IlKodu"}, {"Konut ve iş yeri Gösterge (2)", "Kirilim"},
        {"INDICATOR", "GostergeKod"}, {"Zaman (TIME_PERIOD)", "Donem"},
        {"Gözlem Değeri", "Adet"}}),

    // "Toplam" (_T) satırları iki kırılımda da tekrarlandığı için çıkarılır;
    // aksi hâlde satışlar dört kez sayılır
    ToplamHaric = Table.SelectRows(Adlandirilan, each [SatisTuruKod] <> "_T"),

    // "2022-01" biçimindeki dönemden ayın ilk günü
    TarihEkle = Table.AddColumn(ToplamHaric, "Tarih", each Date.FromText([Donem] & "-01"), type date),

    // Gösterge kodunu okunabilir etikete çevirme
    GostergeEkle = Table.AddColumn(TarihEkle, "Gosterge",
        each if [GostergeKod] = "MII_KSS" then "Konut" else "İş Yeri", type text),

    Turler = Table.TransformColumnTypes(GostergeEkle, {
        {"Adet", Int64.Type}, {"SatisTuruKod", type text}, {"IlKodu", type text}})
in
    Turler
