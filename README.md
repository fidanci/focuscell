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
  Diğer diller · Other languages:
  <a href="https://fidanci.github.io/focuscell/de/">Deutsch</a> · <a href="https://fidanci.github.io/focuscell/es-es/">Español</a> · <a href="https://fidanci.github.io/focuscell/fr-fr/">Français</a> · <a href="https://fidanci.github.io/focuscell/it/">Italiano</a> · <a href="https://fidanci.github.io/focuscell/pt-br/">Português</a> · <a href="https://fidanci.github.io/focuscell/ru/">Русский</a> · <a href="https://fidanci.github.io/focuscell/pl/">Polski</a> · <a href="https://fidanci.github.io/focuscell/ja/">日本語</a> · <a href="https://fidanci.github.io/focuscell/zh-cn/">中文</a> · <a href="https://fidanci.github.io/focuscell/ko/">한국어</a> · <a href="https://fidanci.github.io/focuscell/ar/">العربية</a> · <a href="https://fidanci.github.io/focuscell/hi/">हिन्दी</a> ·
  <a href="https://fidanci.github.io/focuscell/">+93</a>
</p>

<p align="center">
  <img src="docs/navigate.gif" alt="Moving around an Excel sheet: the row and column of the active cell stay highlighted" width="880">
</p>

---

## Türkçe

FocusCell, Excel'de seçili hücrenin bulunduğu satırı ve sütunu renklendiren hafif bir eklentidir.
Böylece büyük tablolarda hangi satırda ve hangi sütunda olduğunuzu kolayca takip edersiniz.
Ücretsiz ve açık kaynaklıdır. LocalizeXL, ZenCel ya da Kutools'un Okuma Düzeni (Reading Layout) gibi
araçların yerine kullanılabilir.

### Neden FocusCell?

- **Hızlıdır:** Başka bir hücreyi seçtiğinizde vurgu ortalama 12 ms içinde yeni yerine geçer.
  Excel'in kendi Odak Hücresi özelliğinde bu süre 35 ms'dir (ayrıntılar aşağıda).
  Excel boşta beklerken işlemciyi neredeyse hiç kullanmaz.
- **Dosyanızı değiştirmez:** Vurgu, hücrelerin üzerinde ayrı bir katman olarak çizilir.
  Dosyaya biçimlendirme, ad ya da kural eklenmez ve Geri Al (Ctrl+Z) geçmişiniz bozulmaz.
- **Kendiliğinden çalışır:** Excel'i açtığınızda başlar, kapattığınızda kapanır.
- **Size uyar:** Üstteki "FocusCell" sekmesinden satıra ve sütuna ayrı renk verebilir, dolgu yerine ince çizgi seçebilir, vurguyu istediğiniz sayfada ya da dosyada kapatabilir veya yalnızca arama yaparken gösterebilirsiniz.
- **Kendini günceller:** Yeni sürümler, imzaları doğrulandıktan sonra kendiliğinden kurulur.
- **Excel'in dilini konuşur:** Şerit ve pencereler, Excel hangi dildeyse o dilde görünür (105 dil).
- **Rengi Excel'le aynıdır:** Varsayılan renk, Excel 365'in Odak Hücresi rengiyle birebir aynıdır.
- **Açık kaynaklıdır:** Kodun tamamı bu sayfada, herkesin incelemesine açıktır.

### Özellikler

Hepsi **FocusCell** sekmesinde, siz açana kadar kapalı ve vurgu yine aynı hızda.

<table>
<tr><td width="50%" valign="top"><img src="docs/features/column-color.svg" alt="Satır yeşil, sütun mavi vurgulanıyor" width="420"><br><b>Sütun Rengi</b><br>Sütuna ayrı bir renk verin; satır ve sütun birbirine karışmasın.</td><td width="50%" valign="top"><img src="docs/features/lines.svg" alt="Satırın ve sütunun kenarlarında ince çizgiler" width="420"><br><b>Stil: Çizgiler</b><br>Dolgu yerine satırın ve sütunun kenarlarında ince çizgiler. Hücre renkleri okunur kalır.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/cell-border.svg" alt="Etkin hücrenin çevresinde renkli çerçeve" width="420"><br><b>Hücre çerçevesi</b><br>Etkin hücrenin çevresinde ilk bakışta fark edilen renkli bir çerçeve.</td><td width="50%" valign="top"><img src="docs/features/off-here.svg" alt="Q1 sayfasında vurgu var, Q2 sayfasında kapalı" width="420"><br><b>Bu sayfada kapalı</b><br>Vurguyu tek bir sayfada ya da bütün çalışma kitabında kapatın. Kayıtlı dosyalar bunu hatırlar.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/whole-selection.svg" alt="Tek hücreden 3×3 aralığa genişleyen seçim ve vurgusu" width="420"><br><b>Seçimin tamamı</b><br>Bir aralık seçin; içindeki bütün satırlar ve sütunlar vurgulansın.</td><td width="50%" valign="top"><img src="docs/features/search-only.svg" alt="Bul penceresi açıkken vurgu bulunan hücreler arasında geziyor" width="420"><br><b>Yalnızca aramada</b><br>Vurgu yalnızca Bul ve Değiştir açıkken görünür; bulunan her hücre hemen göze çarpar.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/headings.svg" alt="Sütun harfi ve satır numarası da vurgulanıyor" width="420"><br><b>Başlıkları vurgula</b><br>Etkin hücrenin sütun harfi ve satır numarası da vurgulanır.</td></tr>
</table>

### Kurulum

Kurulum yaklaşık iki dakika sürer. Yönetici izni gerekmez.

**1. Doğru dosyayı indirin**

[Son sürüm sayfasını](https://github.com/fidanci/focuscell/releases/latest) açın ve Office'inize uygun dosyayı indirin:

- Office'iniz **64 bit** ise `FocusCell64.xll` (bilgisayarların çoğu böyledir)
- Office'iniz **32 bit** ise `FocusCell32.xll`

Hangisi olduğunu bilmiyorsanız Excel'de **Dosya → Hesap → Excel Hakkında**'ya tıklayın.
Açılan pencerenin en üst satırında "64 bit" ya da "32 bit" yazar.

**2. Dosyayı kalıcı bir klasöre taşıyın**

İndirdiğiniz dosyayı, sonradan silmeyeceğiniz bir klasöre taşıyın. Örneğin `C:\Users\Adınız\FocusCell` adında bir klasör açıp dosyayı oraya koyabilirsiniz.
Excel eklentiyi her açılışta bu klasörden yükler. Dosyayı ileride taşır ya da silerseniz eklenti çalışmaz.

**3. Dosyanın engelini kaldırın**

Windows, internetten indirilen dosyaları engeller. Excel de engelli bir eklentiyi yüklemez.

1. Dosyaya sağ tıklayıp **Özellikler**'i seçin.
2. **Genel** sekmesinin en altındaki **Engellemeyi kaldır** kutusunu işaretleyin.
3. **Tamam**'a basın.

Bu kutu yoksa dosya zaten engelli değildir; bir sonraki adıma geçin.

<p align="center"><img src="docs/install-unblock-tr.png" alt="Dosya Özellikleri penceresinde Engellemeyi kaldır kutusu" width="420"></p>

**4. Eklentiyi Excel'e ekleyin**

1. Excel'de **Dosya → Seçenekler**'e tıklayın. Açılan pencerenin solundan **Eklentiler**'i seçin.
2. Pencerenin en altındaki **Yönet** listesinde **Excel Eklentileri** seçili olsun ve yanındaki **Git** düğmesine basın.
3. Açılan küçük pencerede **Gözat**'a basın. 2. adımda dosyayı koyduğunuz klasöre gidin, dosyayı seçip **Tamam**'a basın.
4. Listede **Focuscell64** (32 bit dosyada **Focuscell32**) adlı satırın yanındaki kutunun işaretli olduğunu kontrol edip **Tamam**'a basın.

<p align="center"><img src="docs/install-addins-tr.png" alt="Eklentiler penceresinde Gözat düğmesi ve işaretli Focuscell64 satırı" width="420"></p>

**Kurulum tamam.** Excel'in üst kısmında **FocusCell** sekmesi görünür ve vurgu hemen çalışmaya başlar.
Bundan sonra Excel'i her açtığınızda FocusCell kendiliğinden yüklenir; bir şey yapmanıza gerek kalmaz.

### Kullanım

<p align="center">
  <img src="docs/customize.gif" alt="Vurgunun rengi, opaklığı ve gösterimi değiştiriliyor; ardından vurgu kapatılıp yeniden açılıyor" width="880">
</p>

**FocusCell** sekmesindeki düğmeler:

| Düğme | Ne işe yarar |
|---|---|
| **Vurgula** | Vurguyu açar ya da kapatır. Düğmenin altındaki okla açılan menüden **Her zaman** ya da **Yalnızca aramada** seçilir. **Yalnızca aramada** seçiliyse vurgu yalnızca Bul ve Değiştir penceresi (Ctrl+F, Ctrl+H) açıkken görünür; böylece bulunan her hücre hemen göze çarpar. |
| **Renk** | Vurgunun rengini seçer. Listede olmayan bir renk için **Diğer Renkler...**'i kullanın. |
| **Sütun Rengi** | Sütuna satırdan farklı bir renk verir. **Satırla aynı** seçiliyse ikisi aynı renktedir. |
| **Opaklık** | Vurgunun ne kadar koyu görüneceğini seçer: Hafif, Normal (Excel), Belirgin ya da Çok belirgin. |
| **Göster** | Satırın ve sütunun ikisini birden, yalnızca satırı ya da yalnızca sütunu vurgular. |
| **Stil** | **Dolgu** satırı ve sütunu boyar. **Çizgiler** yalnızca kenarlarına ince çizgi çeker; hücrelerin rengi değişmez. |
| **Bu sayfada kapalı** | Vurguyu yalnızca bu sayfada kapatır. Dosya kayıtlıysa ayar, Excel kapanıp açılsa da hatırlanır. |
| **Bu çalışma kitabında kapalı** | Vurguyu bu dosyanın bütün sayfalarında kapatır. Diğer dosyalarda vurgu çalışmaya devam eder. |
| **Seçimin tamamı** | Birden çok hücre seçtiğinizde seçimin bütün satırlarını ve sütunlarını vurgular. |
| **Başlıkları vurgula** | Etkin hücrenin üstteki sütun harfini ve soldaki satır numarasını da vurgular. |
| **Hücre çerçevesi** | Etkin hücrenin çevresine renkli bir çerçeve çizer. |
| **Kısayol (Ctrl+Shift+Q)** | İşaretlenirse Ctrl+Shift+Q tuşlarıyla vurguyu açıp kapatabilirsiniz. Başlangıçta işaretli değildir. |
| **Varsayılana Dön** | Vurgunun görünümüyle ilgili bütün ayarları ilk hâline döndürür. Kapattığınız sayfalar ve dosyalar kapalı kalır. |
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
It is free and open source: an alternative to LocalizeXL, ZenCel and the Reading Layout of Kutools for Excel.

<p align="center">
  <img src="docs/navigate-en.gif" alt="Moving around an Excel sheet: the row and column of the active cell stay highlighted" width="880">
</p>

### Why FocusCell?

- **Fast:** A new selection shows on screen in about 12 ms, compared with 35 ms for Excel's own
  Focus Cell feature (details below). It uses almost no CPU while idle.
- **Leaves your files alone:** The highlight is drawn on a separate layer above the cells.
  No formatting, names or rules are added, and your Undo (Ctrl+Z) history is kept.
- **Always on:** Starts with Excel and stops when Excel closes.
- **Yours to adjust:** From the "FocusCell" ribbon tab, give the row and the column their own colors, use thin lines instead of a fill, turn the highlight off on a sheet or in a file, or show it only while you search.
- **Updates itself:** New versions install automatically after their signature is checked.
- **Speaks Excel's language:** The ribbon and dialogs appear in whatever language Excel uses (105 languages).
- **Matches Excel:** The default color is the same as Excel 365's Focus Cell color.
- **Open source:** All of the code is here, with no password.

### Features

All on the **FocusCell** tab, off until you turn them on, and just as fast.

<table>
<tr><td width="50%" valign="top"><img src="docs/features/column-color.svg" alt="The row highlighted in green, the column in blue" width="420"><br><b>Column Color</b><br>Give the column its own color, so the row and the column never blend.</td><td width="50%" valign="top"><img src="docs/features/lines.svg" alt="Thin lines along the edges of the row and the column" width="420"><br><b>Style: Lines</b><br>Thin lines along the row and the column instead of a fill. Cell colors stay readable.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/cell-border.svg" alt="A colored frame around the active cell" width="420"><br><b>Cell border</b><br>A colored frame around the active cell, easy to spot at a glance.</td><td width="50%" valign="top"><img src="docs/features/off-here.svg" alt="Highlight on sheet Q1, turned off on sheet Q2" width="420"><br><b>Off on this sheet</b><br>Turn the highlight off on one sheet or in a whole workbook. Saved files remember it.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/whole-selection.svg" alt="A selection growing from one cell to three by three, with its highlight" width="420"><br><b>Whole selection</b><br>Select a range and every row and column in it lights up.</td><td width="50%" valign="top"><img src="docs/features/search-only.svg" alt="While Find is open the highlight jumps between the matches" width="420"><br><b>Only while searching</b><br>The highlight appears only while Find and Replace is open, so every match stands out.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/headings.svg" alt="The column letter and row number are highlighted too" width="420"><br><b>Highlight headings</b><br>The column letter and row number of the active cell light up too.</td></tr>
</table>

### Installation

Installing takes about two minutes. No administrator rights are needed.

**1. Download the right file**

Open the [latest release page](https://github.com/fidanci/focuscell/releases/latest) and download the file that matches your Office:

- `FocusCell64.xll` if your Office is **64-bit** (most computers)
- `FocusCell32.xll` if your Office is **32-bit**

Not sure which one you have? In Excel, click **File → Account → About Excel**.
The top line of the window that opens ends with "64-bit" or "32-bit".

**2. Move the file to a permanent folder**

Move the downloaded file to a folder you will keep. For example, create a folder named `C:\Users\YourName\FocusCell` and put the file there.
Excel loads the add-in from this folder every time it starts. If you later move or delete the file, the add-in stops working.

**3. Unblock the file**

Windows blocks files downloaded from the internet, and Excel does not load a blocked add-in.

1. Right-click the file and choose **Properties**.
2. At the bottom of the **General** tab, check **Unblock**.
3. Click **OK**.

If there is no **Unblock** check box, the file is not blocked; go on to the next step.

**4. Add the add-in to Excel**

1. In Excel, click **File → Options**. On the left of the window that opens, choose **Add-ins**.
2. At the bottom of the window, make sure **Excel Add-ins** is selected in the **Manage** list, then click **Go**.
3. In the small window that opens, click **Browse**. Go to the folder from step 2, select the file and click **OK**.
4. In the list, make sure the box next to **Focuscell64** (or **Focuscell32** for the 32-bit file) is checked, then click **OK**.

<p align="center"><img src="docs/install-addins-en.png" alt="The Add-ins window with the Browse button and Focuscell64 checked" width="420"></p>

**That's it.** The **FocusCell** tab appears at the top of Excel and the highlight starts working right away.
From now on FocusCell loads by itself every time you open Excel; there is nothing else to do.

### Usage

<p align="center">
  <img src="docs/customize-en.gif" alt="Changing the color, opacity and display, then turning the highlight off and on" width="880">
</p>

On the **FocusCell** tab:

| Button | What it does |
|---|---|
| **Highlight** | Turns the highlight on or off. The arrow under it opens a menu: **Always** or **Only while searching**. With **Only while searching**, the highlight shows only while Find and Replace (Ctrl+F, Ctrl+H) is open, so each cell it finds stands out. |
| **Color** | The highlight color. **More Colors...** lets you pick any color. |
| **Column Color** | Gives the column a different color from the row. **Same as row** uses one color for both. |
| **Opacity** | Light, Normal (Excel), Strong, Very strong. |
| **Show** | Row and column, row only, or column only. |
| **Style** | **Fill** tints the row and the column. **Lines** draws thin lines along their edges and leaves the cells' colors alone. |
| **Off on this sheet** | Turns the highlight off on this sheet only. For a saved file this is remembered after Excel restarts. |
| **Off in this workbook** | Turns the highlight off on every sheet of this file. Other files keep it. |
| **Whole selection** | When you select several cells, highlights all their rows and columns. |
| **Highlight headings** | Also highlights the active cell's column letter and row number in the headings. |
| **Cell border** | Draws a colored border around the active cell. |
| **Shortcut (Ctrl+Shift+Q)** | When checked, Ctrl+Shift+Q turns the highlight on or off. Off by default. |
| **Reset** | Restores every look setting to its default. Sheets and files you turned off stay off. |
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
