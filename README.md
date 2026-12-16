# BOM Reference Splitter

**[English](#english) | [Türkçe](#türkçe)**

![Python version with the sample BOM loaded](images/python-gui.png)

---

## English

Expands grouped reference designators in a bill of materials (BOM), such as `R5-R8`, into a full comma-separated list and counts them. It comes as an Excel workbook with VBA macros and as a Python desktop app. Both have a Turkish interface.

### What it does

| Input | Count | Expanded references | Warning |
|---|---|---|---|
| `R1, R2, R5-R8` | 6 | R1, R2, R5, R6, R7, R8 | |
| `C10-13, C20` | 5 | C10, C11, C12, C13, C20 | |
| `R21 - R24` | 4 | R21, R22, R23, R24 | |
| `D8-D5` | 2 | D8, D5 | Kontrol et: D8-D5 |
| `R30-C32` | 2 | R30, C32 | Kontrol et: R30-C32 |

- Each row is processed separately.
- Spaces around the dash and different dash characters (such as `–`) are accepted.
- Reversed or mixed ranges are not expanded. Both ends are listed and the row is marked "Kontrol et" (check).
- Rows without a reference are marked "Referans bulunamadı" (no reference found).

### Excel version

Requires Excel for Windows, 2010 or later.

1. Download `BOM_REF_AYIRICI.xlsm` from **Releases**, open it and enable macros. If Windows blocks them, right-click the file, choose **Properties** and tick **Unblock**.
2. Copy the reference column from your BOM.
3. Click **Veri Ekle** (add data).
4. Click **Referans Çöz** (expand references). Results appear on the `Bom_Ref_Coz` sheet.
5. Copy the results, then clear the workbook with **Sonuçları Temizle** (clear results) and **Giriş Verisini Temizle** (clear input).

If the reference text is split over up to three columns, copy them together; the macro joins them. The macro source is in [`vba/`](vba).

The workbook structure is protected only to prevent accidental changes. You are free to remove the protection and edit it.

### Python version

Requires Python 3.

```
pip install -r requirements.txt
python BOM_LISTREFERANS_AYIRICI.py
```

Paste the reference column and click **Metin Kutusundan İşle** (process text), or load a file with **Excel Dosyası Yükle** (load Excel file). Only column A of the first sheet is read. Results can be copied to the clipboard or saved as `.xlsx`. To try it, load [`sample/sample_bom.xlsx`](sample/sample_bom.xlsx).

### Limitations

- Names with a dash are read as ranges. If `J1-2` is the name of a single connector, it is still expanded to `J1, J2`.
- Trailing letters are dropped. `U1A` becomes `U1`, and `U1A, U1B` is listed twice as `U1, U1`. Ranges that run by letter, such as `U1A-U1D`, are not expanded.
- Leading zeros are dropped. `R01` becomes `R1`.
- None of these three cases gives a warning. If your list has names like these, check the result by hand.
- The Excel version runs only on Windows, because the macro uses Windows components that Excel for Mac does not have.

### Note

All sample data is made up. Check the results before using them in production.

### License

[MIT](LICENSE). You may use, modify and share it.

### Author

Mehmet Çay, Senior Technical Specialist · [mehmetcay.net.tr](https://mehmetcay.net.tr)

---

## Türkçe

Malzeme listesindeki (BOM) `R5-R8` gibi gruplanmış referansları virgülle ayrılmış tam listeye açar ve sayar. VBA makrolu Excel dosyası ve Python masaüstü uygulaması olarak iki sürümü vardır.

### Ne yapar

| Girdi | Adet | Açılmış referanslar | Uyarı |
|---|---|---|---|
| `R1, R2, R5-R8` | 6 | R1, R2, R5, R6, R7, R8 | |
| `C10-13, C20` | 5 | C10, C11, C12, C13, C20 | |
| `R21 - R24` | 4 | R21, R22, R23, R24 | |
| `D8-D5` | 2 | D8, D5 | Kontrol et: D8-D5 |
| `R30-C32` | 2 | R30, C32 | Kontrol et: R30-C32 |

- Her satır ayrı işlenir.
- Tirenin çevresindeki boşluklar ve farklı tire karakterleri (`–` gibi) kabul edilir.
- Ters veya karışık aralıklar açılmaz. İki ucu yazılır ve satıra "Kontrol et" uyarısı eklenir.
- Referans içermeyen satırlara "Referans bulunamadı" yazılır.

### Excel sürümü

Windows için Excel 2010 veya üzeri gerekir.

1. **Releases** sayfasından `BOM_REF_AYIRICI.xlsm` dosyasını indirip açın ve makroları etkinleştirin. Windows engellerse dosyaya sağ tıklayıp **Özellikler** penceresinde **Engellemeyi Kaldır** kutusunu işaretleyin.
2. BOM listenizdeki referans sütununu kopyalayın.
3. **Veri Ekle** düğmesine basın.
4. **Referans Çöz** düğmesine basın. Sonuçlar `Bom_Ref_Coz` sayfasına yazılır.
5. Sonuçları alın, ardından **Sonuçları Temizle** ve **Giriş Verisini Temizle** ile dosyayı boşaltın.

Referans metni en fazla üç sütuna bölünmüşse sütunları birlikte kopyalayın; makro birleştirir. Makro kaynak kodu [`vba/`](vba) klasöründedir.

Çalışma kitabının yapısı yalnızca yanlışlıkla bozulmasın diye korunur. İsteyen korumayı kaldırıp düzenleyebilir.

### Python sürümü

Python 3 gerekir.

```
pip install -r requirements.txt
python BOM_LISTREFERANS_AYIRICI.py
```

Referans sütununu yapıştırıp **Metin Kutusundan İşle** düğmesine basın ya da **Excel Dosyası Yükle** ile dosya seçin. Yalnızca ilk sayfanın A sütunu okunur. Sonuçlar panoya kopyalanabilir veya `.xlsx` olarak kaydedilebilir. Denemek için [`sample/sample_bom.xlsx`](sample/sample_bom.xlsx) dosyasını yükleyin.

### Sınırlar

- Tireli adlar aralık sayılır. `J1-2` tek bir konnektörün adıysa araç onu yine `J1, J2` diye açar.
- Sondaki harf düşer. `U1A` sonuçta `U1` olur, `U1A, U1B` ise `U1, U1` diye iki kez yazılır. `U1A-U1D` gibi harfle ilerleyen aralıklar açılmaz.
- Baştaki sıfır düşer. `R01` sonuçta `R1` olur.
- Bu üç durumda araç uyarı vermez; listenizde böyle adlar varsa sonucu elle kontrol edin.
- Excel sürümü yalnızca Windows'ta çalışır. Makro, Mac'teki Excel'de bulunmayan Windows bileşenlerini kullanır.

### Not

Tüm örnek veriler uydurmadır. Sonuçları üretimde kullanmadan önce kontrol edin.

### Lisans

[MIT](LICENSE). Kullanabilir, değiştirebilir ve paylaşabilirsiniz.

### Hazırlayan

Mehmet Çay, Senior Technical Specialist · [mehmetcay.net.tr](https://mehmetcay.net.tr)
