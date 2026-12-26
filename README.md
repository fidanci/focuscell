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

FocusCell, Excel'de seçili hücrenin bulunduğu satırı ve sütunu renklendiren hafif bir eklentidir.
Böylece büyük tablolarda hangi satırda ve hangi sütunda olduğunuzu kolayca takip edersiniz.

### Neden FocusCell?

- **Hızlıdır:** Başka bir hücreyi seçtiğinizde vurgu ortalama 12 ms içinde yeni yerine geçer.
  Excel'in kendi Odak Hücresi özelliğinde bu süre 35 ms'dir (ayrıntılar aşağıda).
  Excel boşta beklerken işlemciyi neredeyse hiç kullanmaz.
- **Dosyanızı değiştirmez:** Vurgu, hücrelerin üzerinde ayrı bir katman olarak çizilir.
  Dosyaya biçimlendirme, ad ya da kural eklenmez ve Geri Al (Ctrl+Z) geçmişiniz bozulmaz.
- **Kendiliğinden çalışır:** Excel'i açtığınızda başlar, kapattığınızda kapanır.
- **Kendi sekmesi vardır:** Üstteki "FocusCell" sekmesinden vurguyu açıp kapatabilir ve rengini değiştirebilirsiniz.
- **Kendini günceller:** Yeni sürümler, imzaları doğrulandıktan sonra kendiliğinden kurulur.
- **Rengi Excel'le aynıdır:** Varsayılan renk, Excel 365'in Odak Hücresi rengiyle birebir aynıdır.
- **Açık kaynaklıdır:** Kodun tamamı bu sayfada, herkesin incelemesine açıktır.

### Kurulum

1. [Releases](https://github.com/fidanci/focuscell/releases/latest) sayfasından Office sürümünüze uygun dosyayı indirin:
   - `FocusCell64.xll`: 64 bit Office için (kurulumların çoğu böyledir)
   - `FocusCell32.xll`: 32 bit Office için

   Hangisine ihtiyacınız olduğunu bilmiyorsanız Excel'de **Dosya → Hesap → Excel Hakkında** penceresini açın.
   İlk satırın sonunda "64 bit" ya da "32 bit" yazar.
2. Dosyayı silinmeyecek bir klasöre koyun, örneğin `C:\Users\<kullanıcı adınız>\FocusCell`.
   Excel eklentiyi her açılışta bu klasörden yükler.
3. Dosyaya sağ tıklayıp **Özellikler**'i seçin. Pencerenin altındaki **Engellemeyi kaldır** kutusunu işaretleyip **Tamam**'a basın.
   Bu adımı atlarsanız Excel, internetten indirilen eklentiyi yüklemez.
4. Excel'de **Dosya → Seçenekler → Eklentiler** bölümüne gidin.
   Alttaki **Yönet** listesinden **Excel Eklentileri**'ni seçip **Git** düğmesine basın.
5. **Gözat**'a basın, indirdiğiniz dosyayı seçin ve **Tamam**'a basın.

Kurulum bitince üstte **FocusCell** sekmesi görünür. Vurgu hemen çalışmaya başlar ve Excel'i her açtığınızda kendiliğinden devreye girer.

### Kullanım

<p align="center">
  <img src="docs/customize.gif" alt="Vurgunun rengi, opaklığı ve gösterimi değiştiriliyor; ardından vurgu kapatılıp yeniden açılıyor" width="880">
</p>

**FocusCell** sekmesindeki düğmeler:

| Düğme | Ne işe yarar |
|---|---|
| **Vurgula** | Vurguyu açar ya da kapatır. |
| **Renk** | Vurgunun rengini seçer. Listede olmayan bir renk için **Diğer Renkler...**'i kullanın. |
| **Opaklık** | Vurgunun ne kadar koyu görüneceğini seçer: Hafif, Normal (Excel), Belirgin ya da Çok belirgin. |
| **Göster** | Satırın ve sütunun ikisini birden, yalnızca satırı ya da yalnızca sütunu vurgular. |
| **Kısayol (Ctrl+Shift+Q)** | İşaretlenirse Ctrl+Shift+Q tuşlarıyla vurguyu açıp kapatabilirsiniz. Başlangıçta işaretli değildir. |
| **Varsayılana Dön** | Rengi, opaklığı ve gösterimi ilk ayarlarına döndürür. |
| **Otomatik güncelle** | Yeni sürümlerin kendiliğinden kurulmasını sağlar (ayrıntılar aşağıda). Başlangıçta işaretlidir. |

Ayarlarınız Windows kayıt defterinde, `HKEY_CURRENT_USER\Software\FocusCell` anahtarında saklanır.

### Güncellemeler

**Otomatik güncelle** işaretliyse FocusCell, Excel açılırken GitHub'da yeni bir sürüm olup olmadığına bakar.
Bu kontrolü günde en fazla bir kez yapar. Yeni sürüm bulursa onu indirir ve kurulu dosyanın yerine koyar.
Yeni sürüm, Excel'i bir sonraki açışınızda devreye girer.
Kurulu sürümü ve bekleyen bir güncelleme olup olmadığını görmek için fareyi sekmedeki **Otomatik güncelle** kutusunun üzerine getirin.

- Her sürüm, yalnızca proje sahibinin bilgisayarında bulunan gizli bir anahtarla imzalanır. İmzası doğrulanamayan dosya kurulmaz.
  Bu sayede biri GitHub hesabını ele geçirse bile sahte bir güncelleme yükleyemez.
- Eklenti hiçbir zaman eski bir sürüme dönmez; kurulu dosya yalnızca daha yeni bir sürümle değiştirilir.
- GitHub'dan yalnızca en son sürümün numarası istenir. Size ait hiçbir bilgi gönderilmez.
- İnternet bağlantısı yoksa, bağlantıyı bir proxy engelliyorsa ya da eklentinin bulunduğu klasöre yazılamıyorsa hiçbir şey değişmez.
  Eklenti ertesi gün yeniden dener.

Güncellemeleri kapatıp yeni sürümleri [Releases](https://github.com/fidanci/focuscell/releases) sayfasından kendiniz de indirebilirsiniz.

### Kaldırma

1. Excel'de **Dosya → Seçenekler → Eklentiler** bölümünde **Yönet** listesinden **Excel Eklentileri**'ni seçip **Git**'e basın.
2. Açılan pencerede FocusCell'in işaretini kaldırıp **Tamam**'a basın.
3. Eklenti dosyasını silin.

Ayarlarınızı da silmek isterseniz kayıt defterindeki `HKEY_CURRENT_USER\Software\FocusCell` anahtarını silin.

### Uyumluluk

FocusCell, Windows'taki Microsoft Excel 2007 ve sonraki sürümlerde, 32 ve 64 bit Office'te çalışmak üzere yazıldı.
Mac için Excel, Excel'in web sürümü ve WPS Office desteklenmez.

| Sürüm | Durum |
|---|---|
| Microsoft 365, 64 bit | Test edildi |
| Microsoft 365, 32 bit | Dosyası hazır, henüz test edilmedi |
| Excel 2007–2021 ve 2024 | Bu sürümler için yazıldı, henüz test edilmedi |

FocusCell'i başka bir sürümde denediyseniz sonucu [Issues](https://github.com/fidanci/focuscell/issues) sayfasında paylaşın; tabloya eklenecektir.

Şu durumlarda test edildi: dondurulmuş ve bölünmüş bölmeler, birleştirilmiş hücreler, yakınlaştırma,
gizli satırlar ve sütunlar, korumalı sayfalar, sağdan sola yazılan sayfalar, aynı kitabın birden fazla penceresi,
hücre düzenleme, makroyla yapılan kaydırma ve yakınlaştırma.

**Bilinen sınırlar:** Sayfa Düzeni ve Sayfa Sonu Önizleme görünümlerinde ve grafik sayfalarında vurgu görünmez.
Farklı ölçeklendirme ayarlarına sahip birden fazla monitörle henüz test edilmedi.

### Performans

Ölçümler Excel 365 (64 bit) üzerinde yapıldı. Ölçülen süre, bir hücre seçildiği andan vurgunun ekranda göründüğü ana kadar geçen süredir:

<p align="center">
  <img src="docs/speed.svg" alt="Medyan süre: FocusCell 12 ms, Excel'in Odak Hücresi 35 ms" width="880">
</p>

| | FocusCell | Excel'in Odak Hücresi |
|---|---|---|
| Medyan | 12 ms | 35 ms |
| En yavaş %10'luk dilim | 19 ms | 48 ms |

- Excel boşta beklerken FocusCell 10 saniyede toplam yaklaşık 16 ms işlemci zamanı kullanır.
- FocusCell, Excel'in bellek kullanımını yaklaşık 65 MB artırır. Bunun nedeni, eklentinin çalışması için .NET'in Excel'e yüklenmesidir.

### Kaynak koddan derleme

Derlemek için [.NET SDK 8](https://dotnet.microsoft.com/download) ya da daha yeni bir sürüm gerekir.

```powershell
dotnet build -c Release
dotnet test
```

Derlenen dosyalar `src\FocusCell\bin\Release\net48\publish\` klasörüne yazılır:
64 bit Office için `FocusCell64-packed.xll`, 32 bit Office için `FocusCell-packed.xll`.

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
