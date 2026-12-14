# Fare Wizard

**Fare Wizard**, RMGS paketindeki **Ücret Sihirbazı** modülünden ayrıştırılarak bağımsız, kullanıcı girişi / şifre gerektirmeyen tek-modüllü bir Windows masaüstü uygulaması olarak hazırlanmıştır.

## Özellikler

- **Doğrudan Açılış (Girişsiz / Şifresiz):** Herhangi bir kullanıcı adı, şifre veya profil yönetimi olmadan doğrudan çalışma ekranıyla açılır.
- **1. Ücret Çalışma & Analiz Sihirbazı:**
  - Geçmiş (`PAST`) ve ileri tarihli (`FORWARD`) uçuş doluluk/gelir raporlarını (`.xlsx` / `.csv` / `.tsv`) yükleme veya açık Excel Pivot Table üzerinden otomatik çekme (`ExcelPivotAutomator`).
  - **⭐ Eski Talepler (Pusula Series Excel Referansı):** Pusula Series formatındaki eski grup taleplerini (`DEP 1..4`, `ARR 1..4`, `DEP DATE 1/2`, `AGT NAME`, `PAX`, `Base+YR`) tek tıkla manuel yükleme. `Base+YR` sütunu kaç segment olursa olsun tüm yolculuğun **vergisiz toplam ücreti** olarak okunur ve segmentlere mil oranıyla dağıtılır (vergi tekrar düşülmez).
  - **Dönem & Acente Kademesi Koruma:** Geçen yıl aynı acente/parkur ve dönemde (`Oca-Nis`, `May-Ağu`, `Eyl-Ara`) verilen ücret kademeleri (örn. `350–400 USD`) ana referans alınır; seçilebilir yıllık artış (`%` veya `$ Toplam` — örn. `+10$` ➔ `360–410 USD`) ile Peak/Bayram/doluluk etkisi ölçülü şekilde uygulanır.
  - Acente grup taleplerini Excel/CSV, sürükle-bırak, `Ctrl+V` (pano) veya hızlı tekil hesaplayıcı ile ekleme.
  - **Total Base+YR (Vergisiz) Tek Parça Öneri:** Önerilen ücretler one-way (gidiş/dönüş ayrı) bölünmeden, doğrudan tüm yolculuğun **Total Base+YR (vergisiz)** tutarı olarak ana tabloda, KPI kartında, 4 bloklu yorumda ve Excel/Word/PDF raporlarında sunulur.
  - **Düzenli 4 Bloklu Kısa Yorum:** Her talep için tekrarsız, sade 4 numaralı başlık (`1. ÖNERİLEN ÜCRET`, `2. KAPASİTE & DOLULUK`, `3. GEÇMİŞ KIYAS & MANUEL REFERANS`, `4. PEAK, BAYRAM & NOTLAR`).
  - 4 sayfalı Excel (`.xlsx`), etkileşimli linkli Word (`.docx`), PDF (`.pdf`) raporları ve acente talep dosyasına otomatik `Base+YR` doldurma.
- **2. Grup Ücretleri Havuzu (`6`=Seri / `G`=Hac-Umre / Münferit):**
  - Verilen grup ücretlerinin mil prorasyonu, statü ve USD vergi düşümü (`Base+YR`) ile kalıcı havuz yönetimi; **Kaynak filtresi** (`Tümü`, `⭐ Manuel Series Referansları`, `📚 Sadece Genel Havuz`) ile manuel yüklenen Series kayıtlarını tek ekrandan görüntüleme ve yönetme.
  - Excel/CSV, Pusula Series Excel veya `master_all_data.tsv` dosyasından içe aktarma desteği.
- **3. Vergiler (`USD ➔ Base+YR`):**
  - Parkur/meydan bazlı USD vergi tablosu yönetimi ve Excel/CSV yükleme.
- **4. Hat Peak Tarihler & Mil Tablosu:**
  - 2026–2028 kapsamlı Peak tarih kuralları yönetimi ve çoklu bacak mil prorasyon simülatörü.
- **Açık / Koyu Tema:** Üst bardan tek tıkla Açık (Buz Grisi) ve Koyu (Gece Laciverti) tema geçişi.

## Kurulum & Çalıştırma (Windows)

### Seçenek 1 — Taşınabilir Çalıştırma (Kurulumsuz / SmartScreen Dostu)
1. Depoyu indirin veya klonlayın.
2. İlk açılışta **`Tek_Tikla_Kur_ve_Calistir.bat`** dosyasına çift tıklayın (Masaüstüne **Fare Wizard** kısayolu oluşturur ve uygulamayı PowerShell belleğinde derleyerek başlatır).
3. Sonraki açılışlarda doğrudan Masaüstündeki **Fare Wizard** kısayolunu veya **`FareWizard_Baslat.bat`** dosyasını kullanın.
4. Algoritma ve çıktı doğrulaması için **`Derle_EXE.bat`** dosyasını çalıştırabilirsiniz (`--selftest`).

### Seçenek 2 — .NET / Visual Studio ile Derleme
`FareWizard.csproj` (`.NET Framework 4.8`, WinForms) dosyasını Visual Studio veya MSBuild ile doğrudan derleyebilirsiniz:

```powershell
dotnet build FareWizard.csproj -c Release
```

## Proje Yapısı

```text
FareWizard/
├── Program.cs                           # Giriş noktası ve --selftest doğrulama paketi
├── FareWizard.csproj                    # .NET Framework 4.8 WinForms proje dosyası
├── Baslat.ps1                           # Bellek içi (Add-Type) taşınabilir başlatıcı
├── FareWizard_Baslat.bat                # Hızlı başlatıcı
├── Tek_Tikla_Kur_ve_Calistir.bat        # Tek tıkla masaüstü kısayolu + başlatma
├── Derle_EXE.bat                        # Derleme ve --selftest testi
├── Build_Portable_Zip.ps1               # Taşınabilir ZIP paketi oluşturucu
├── Tasinabilir_Paket_Olustur.bat        # ZIP oluşturucu kısayolu
├── config.json                          # Uygulama ayarları (tema, kapasite vb.)
├── data/                                # Kalıcı veri havuzları (TSV / JSON)
│   ├── wizard_past_flights.tsv
│   ├── wizard_future_flights.tsv
│   ├── wizard_past_given_fares.tsv
│   ├── wizard_taxes_usd.tsv
│   ├── wizard_route_peaks.tsv
│   └── wizard_pivot_templates.json
└── src/
    ├── Config/AppConfig.cs
    ├── Excel/
    │   ├── SpreadsheetReader.cs
    │   ├── GroupFareWizardEngine.cs
    │   ├── GroupFareWizardEngine.Part2.cs
    │   ├── GroupFareWizardEngine.Part3.cs
    │   ├── GroupFareWizardEngine.Part4.cs
    │   ├── FareWizardDocumentExporter.cs
    │   ├── ExcelPivotAutomator.cs
    │   └── RouteMileageAndTaxManager.cs
    └── UI/
        ├── BrandRenderer.cs
        ├── MainForm.cs
        ├── MainForm.Theme.cs
        ├── MainForm.FareWizardTab.cs
        ├── MainForm.FareWizardTab.Part2.cs
        └── MainForm.FareWizardTab.Pivot.cs
```
