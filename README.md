<h1 align="center">
  <img src="docs/banner.svg" alt="FocusCell" width="880">
</h1>

<p align="center">
  <a href="https://github.com/fidanci/focuscell/releases/latest"><img src="https://img.shields.io/github/v/release/fidanci/focuscell?label=s%C3%BCr%C3%BCm%20%C2%B7%20release&color=00B24D" alt="Release"></a>
  <a href="https://github.com/fidanci/focuscell/releases"><img src="https://img.shields.io/github/downloads/fidanci/focuscell/total?label=indirme%20%C2%B7%20downloads&color=107C41" alt="Downloads"></a>
  <a href="https://github.com/fidanci/focuscell/actions/workflows/build.yml"><img src="https://img.shields.io/github/actions/workflow/status/fidanci/focuscell/build.yml?branch=main&label=build" alt="Build"></a>
  <a href="LICENSE"><img src="https://img.shields.io/github/license/fidanci/focuscell?color=555" alt="MIT"></a>
</p>

<p align="center">
  <a href="https://github.com/fidanci/focuscell/releases/latest"><b>⬇ İndir · Download</b></a>
  &nbsp;·&nbsp; <a href="#türkçe">Türkçe</a> &nbsp;·&nbsp; <a href="#english">English</a>
</p>

<p align="center">
  <img src="docs/navigate.gif" alt="Moving around an Excel sheet: the row and column of the active cell stay highlighted" width="880">
</p>

---

## Türkçe

FocusCell, Excel'de aktif hücrenin satırını ve sütununu vurgulayan hafif bir eklentidir.
Büyük tablolarda hangi satırda ve sütunda olduğunuzu kaybetmezsiniz.

### Neden FocusCell?

- **Hızlı:** Hücre seçimi ekrana ortalama 12 ms'de yansır. Excel'in kendi Odak Hücresi
  özelliği için bu süre 35 ms'dir (ayrıntılar aşağıda). Boştayken işlemciyi neredeyse hiç kullanmaz.
- **Dosyanıza dokunmaz:** Vurgu, hücrelerin üstünde ayrı bir katmanda çizilir.
  Biçimlendirme, ad veya kural eklenmez; Geri Al (Ctrl+Z) geçmişiniz korunur.
- **Kendiliğinden çalışır:** Excel açılınca açılır, kapanınca kapanır.
- **Kendi sekmesi:** Üstteki "FocusCell" sekmesinden açıp kapatabilir, rengini değiştirebilirsiniz.
- **Kendini günceller:** Yeni sürümler imzaları doğrulanarak kendiliğinden kurulur.
- **Excel'in rengiyle aynı:** Varsayılan renk, Excel 365'in Odak Hücresi rengiyle birebir aynıdır.
- **Açık kaynak:** Kodun tamamı burada, şifresiz.

### Kurulum

1. [Releases](https://github.com/fidanci/focuscell/releases/latest) sayfasından Office'inize uygun dosyayı indirin:
   - `FocusCell64.xll`: 64 bit Office (çoğu kurulum)
   - `FocusCell32.xll`: 32 bit Office

   Hangisi olduğunu bilmiyorsanız: Excel → **Dosya → Hesap → Excel Hakkında**. İlk satırın sonunda "64 bit" veya "32 bit" yazar.
2. Dosyayı kalıcı bir klasöre koyun, örneğin `C:\Users\<adınız>\FocusCell`. Excel her açılışta dosyayı oradan yükler.
3. Dosyaya sağ tıklayın → **Özellikler** → alttaki **Engellemeyi kaldır** kutusunu işaretleyin → **Tamam**.
   Excel, internetten inen eklentileri bu adım yapılmadan yüklemez.
4. Excel'de **Dosya → Seçenekler → Eklentiler**'e gidin. Alttaki **Yönet** listesinden **Excel Eklentileri**'ni seçip **Git**'e basın.
5. **Gözat**'a basın, dosyayı seçin ve **Tamam** deyin.

Üstte **FocusCell** sekmesi belirir. Vurgu hemen açılır ve sonraki açılışlarda kendiliğinden çalışır.

### Kullanım

<p align="center">
  <img src="docs/customize.gif" alt="Renk, opaklık ve gösterim değiştiriliyor, vurgu kapatılıp açılıyor" width="880">
</p>

**FocusCell** sekmesinde:

| Düğme | Ne yapar |
|---|---|
| **Vurgula** | Vurguyu açar veya kapatır. |
| **Renk** | Vurgu rengi. **Diğer Renkler...** ile istediğiniz rengi seçebilirsiniz. |
| **Opaklık** | Hafif, Normal (Excel), Belirgin, Çok belirgin. |
| **Göster** | Satır ve sütun, yalnızca satır veya yalnızca sütun. |
| **Kısayol (Ctrl+Shift+Q)** | Açıkken Ctrl+Shift+Q vurguyu açıp kapatır. Varsayılan olarak kapalıdır. |
| **Varsayılana Dön** | Rengi, opaklığı ve gösterimi ilk hallerine döndürür. |
| **Otomatik güncelle** | Yeni sürümleri kendiliğinden kurar (aşağıya bakın). Varsayılan olarak açıktır. |

Ayarlar `HKEY_CURRENT_USER\Software\FocusCell` altında saklanır.

### Güncellemeler

**Otomatik güncelle** açıkken FocusCell, Excel açıldığında günde en fazla bir kez GitHub'daki son sürüme bakar.
Yeni sürüm varsa indirir ve kurulu dosyanın yerine koyar. Değişiklik, Excel'i bir sonraki açışınızda geçerli olur.
Kurdeledeki onay kutusunun üzerine gelince kurulu sürümü ve bekleyen güncellemeyi görebilirsiniz.

- Her sürüm, yalnızca proje sahibinin bilgisayarında duran bir anahtarla imzalanır. İmzası tutmayan dosya kurulmaz.
  Bu yüzden GitHub hesabı ele geçirilse bile sahte bir güncelleme kurulamaz.
- Eski bir sürüme geri dönülmez; dosya yalnızca daha yeni bir sürümle değiştirilir.
- GitHub'a yalnızca son sürümün numarası sorulur. Sizinle ilgili bir bilgi gönderilmez.
- İnternet yoksa, bir proxy engelliyorsa ya da dosyanın bulunduğu klasöre yazılamıyorsa hiçbir şey değişmez. Ertesi gün yeniden denenir.

İsterseniz güncellemeleri kapatıp yeni sürümleri [Releases](https://github.com/fidanci/focuscell/releases) sayfasından elle indirebilirsiniz.

### Kaldırma

**Dosya → Seçenekler → Eklentiler → Excel Eklentileri → Git** penceresinde FocusCell'in işaretini kaldırın, sonra dosyayı silin.
Ayarları da silmek isterseniz `HKEY_CURRENT_USER\Software\FocusCell` anahtarını silin.

### Uyumluluk

Windows için Microsoft Excel 2007 ve sonrası, 32 ve 64 bit. Mac, Excel Web ve WPS Office desteklenmez.

| Sürüm | Durum |
|---|---|
| Microsoft 365, 64 bit | Test edildi |
| Microsoft 365, 32 bit | Derleniyor, henüz test edilmedi |
| Excel 2007–2021, 2024 | Desteklenecek şekilde yazıldı, henüz test edilmedi |

Farklı bir sürümde denediyseniz, sonucu [Issues](https://github.com/fidanci/focuscell/issues) sayfasında paylaşırsanız tabloya eklenir.

Test edilen durumlar: dondurulmuş ve bölünmüş bölmeler, birleştirilmiş hücreler, yakınlaştırma,
gizli satır ve sütunlar, korumalı sayfalar, sağdan sola sayfalar, aynı kitabın birden fazla penceresi,
hücre düzenleme, makroyla kaydırma ve yakınlaştırma.

**Bilinen sınırlar:** Sayfa Düzeni ve Sayfa Sonu Önizleme görünümlerinde ve grafik sayfalarında vurgu gösterilmez.
Birden fazla monitörde farklı ölçeklendirme henüz test edilmedi.

### Performans

Excel 365 (64 bit) üzerinde ölçülmüştür. Ölçüm, hücre seçildiği andan vurgunun ekranda görüldüğü ana kadar geçen süredir:

<p align="center">
  <img src="docs/speed.svg" alt="Ortanca süre: FocusCell 12 ms, Excel'in Odak Hücresi 35 ms" width="880">
</p>

| | FocusCell | Excel'in Odak Hücresi |
|---|---|---|
| Ortanca | 12 ms | 35 ms |
| En yavaş %10 | 19 ms | 48 ms |

- Boşta işlemci kullanımı: 10 saniyede yaklaşık 16 ms.
- Bellek: Excel'e .NET çalışma zamanının yüklenmesi nedeniyle yaklaşık 65 MB ek kullanım.

### Kaynaktan derleme

Gereken: [.NET SDK 8](https://dotnet.microsoft.com/download) veya üstü.

```powershell
dotnet build -c Release
dotnet test
```

Çıktılar `src\FocusCell\bin\Release\net48\publish\` klasörüne yazılır:
`FocusCell64-packed.xll` (64 bit Office) ve `FocusCell-packed.xll` (32 bit Office).

### Lisans

[MIT](LICENSE)

---

## English

FocusCell is a lightweight Excel add-in that highlights the row and column of the active cell,
so you never lose your place in large sheets.

### Why FocusCell?

- **Fast:** A new selection shows on screen in about 12 ms, compared with 35 ms for Excel's own
  Focus Cell feature (details below). It uses almost no CPU while idle.
- **Leaves your files alone:** The highlight is drawn on a separate layer above the cells.
  No formatting, names or rules are added, and your Undo (Ctrl+Z) history is kept.
- **Always on:** Starts with Excel and stops when Excel closes.
- **Its own tab:** Turn it on or off and change its color from the "FocusCell" ribbon tab.
- **Updates itself:** New versions install automatically after their signature is checked.
- **Matches Excel:** The default color is the same as Excel 365's Focus Cell color.
- **Open source:** All of the code is here, with no password.

### Installation

1. Download the file for your Office from the [Releases](https://github.com/fidanci/focuscell/releases/latest) page:
   - `FocusCell64.xll`: 64-bit Office (most installs)
   - `FocusCell32.xll`: 32-bit Office

   Not sure which one? In Excel, go to **File → Account → About Excel**. The first line ends with "64-bit" or "32-bit".
2. Put the file in a permanent folder, for example `C:\Users\<you>\FocusCell`. Excel loads it from there every time it starts.
3. Right-click the file → **Properties** → check **Unblock** at the bottom → **OK**.
   Excel does not load add-ins downloaded from the internet until you do this.
4. In Excel, go to **File → Options → Add-ins**. In the **Manage** list at the bottom, choose **Excel Add-ins** and click **Go**.
5. Click **Browse**, select the file and click **OK**.

The **FocusCell** tab appears. The highlight is on right away and starts with Excel from then on.

### Usage

<p align="center">
  <img src="docs/customize.gif" alt="Changing the color, opacity and display, then turning the highlight off and on" width="880">
</p>

On the **FocusCell** tab:

| Button | What it does |
|---|---|
| **Highlight** | Turns the highlight on or off. |
| **Color** | The highlight color. **More Colors...** lets you pick any color. |
| **Opacity** | Light, Normal (Excel), Strong, Very strong. |
| **Show** | Row and column, row only, or column only. |
| **Shortcut (Ctrl+Shift+Q)** | When checked, Ctrl+Shift+Q turns the highlight on or off. Off by default. |
| **Reset** | Restores the default color, opacity and display. |
| **Update automatically** | Installs new versions automatically (see below). On by default. |

Settings are stored under `HKEY_CURRENT_USER\Software\FocusCell`.

### Updates

With **Update automatically** on, FocusCell checks GitHub for the latest version at most once a day, when Excel starts.
If there is a new version, it downloads it and puts it in place of the installed file. The change takes effect the next time you start Excel.
Point at the check box on the ribbon to see the installed version and any pending update.

- Every release is signed with a key that is kept only on the maintainer's computer. A file whose signature does not match is not installed,
  so even someone who took over the GitHub account could not push a fake update.
- It never goes back to an older version; the file is only replaced by a newer one.
- The only thing asked of GitHub is the latest version number. Nothing about you is sent.
- If there is no internet, a proxy blocks it, or the add-in's folder cannot be written to, nothing changes. It tries again the next day.

You can turn updates off and download new versions yourself from the [Releases](https://github.com/fidanci/focuscell/releases) page.

### Uninstalling

In **File → Options → Add-ins → Excel Add-ins → Go**, uncheck FocusCell, then delete the file.
To remove the settings too, delete the `HKEY_CURRENT_USER\Software\FocusCell` key.

### Compatibility

Microsoft Excel for Windows 2007 and later, 32-bit and 64-bit. Mac, Excel for the web and WPS Office are not supported.

| Version | Status |
|---|---|
| Microsoft 365, 64-bit | Tested |
| Microsoft 365, 32-bit | Builds, not tested yet |
| Excel 2007–2021, 2024 | Written to support them, not tested yet |

If you have tried it on another version, please share the result on the [Issues](https://github.com/fidanci/focuscell/issues) page so the table can be updated.

Tested cases: frozen and split panes, merged cells, zoom, hidden rows and columns, protected sheets,
right-to-left sheets, several windows of the same workbook, cell editing, scrolling and zooming by macro.

**Known limits:** No highlight in Page Layout and Page Break Preview views or on chart sheets.
Multiple monitors with different scaling have not been tested yet.

### Performance

Measured on Excel 365 (64-bit). The time is from the moment a cell is selected until the highlight is on screen:

<p align="center">
  <img src="docs/speed.svg" alt="Median time: FocusCell 12 ms, Excel's Focus Cell 35 ms" width="880">
</p>

| | FocusCell | Excel's Focus Cell |
|---|---|---|
| Median | 12 ms | 35 ms |
| Slowest 10% | 19 ms | 48 ms |

- CPU while idle: about 16 ms per 10 seconds.
- Memory: about 65 MB more, from loading the .NET runtime into Excel.

### Building from source

Requires the [.NET SDK 8](https://dotnet.microsoft.com/download) or later.

```powershell
dotnet build -c Release
dotnet test
```

Output goes to `src\FocusCell\bin\Release\net48\publish\`:
`FocusCell64-packed.xll` (64-bit Office) and `FocusCell-packed.xll` (32-bit Office).

### License

[MIT](LICENSE)
