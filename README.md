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
<tr><td width="50%" valign="top"><img src="docs/features/headings.svg" alt="Sütun harfi ve satır numarası da vurgulanıyor" width="420"><br><b>Başlıkları vurgula</b><br>Etkin hücrenin sütun harfi ve satır numarası da vurgulanır.</td><td width="50%" valign="top"><img src="docs/features/thickness.svg" alt="Çizgiler inceden kalına geçiyor, ardından Yüksek Görünürlük açılıyor" width="420"><br><b>Kalınlık ve Yüksek Görünürlük</b><br>Çizgiler İnce, Orta ya da Kalın olur. Yüksek Görünürlük tek tıkla en belirgin görünümü açar: güçlü opaklık, kalın hücre çerçevesi ve vurgulu başlıklar.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/sheet-color.svg" alt="Q1 yeşil, Q2 mavi, Q3 turuncu vurgulanıyor" width="420"><br><b>Bu Sayfa İçin Renk</b><br>Her sayfaya kendi rengini verin; sayfa değişince vurgunun rengi de değişir. Ayar çalışma kitabına değil, bu bilgisayara kaydedilir.</td><td width="50%" valign="top"><img src="docs/features/dim.svg" alt="Satır ve sütun dışındaki hücreler karartılıyor" width="420"><br><b>Stil: Gerisini karart</b><br>Satır ve sütun dışındaki her yer kararır; göz yalnızca etkin hücrenin çizgisinde kalır.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/fill-lines.svg" alt="Satır ve sütun hem dolgulu hem kenar çizgili" width="420"><br><b>Stil: Dolgu ve Çizgiler</b><br>Hafif bir dolgu ile kenar çizgileri birlikte çizilir.</td><td width="50%" valign="top"><img src="docs/features/flash.svg" alt="Ctrl+↓ ve Ctrl+→ ile atlayınca hücrenin çevresinde küçülen halka" width="420"><br><b>Atlamada parlat</b><br>Ctrl+ok, Git ya da Bul ile uzağa atlayınca hücrenin çevresinde kısa bir halka çıkar. Normal ok tuşunda çıkmaz.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/hide-editing.svg" alt="Hücreye 125 yazılırken vurgu gizleniyor, Enter'dan sonra geri geliyor" width="420"><br><b>Düzenlerken gizle</b><br>Hücreye yazarken vurgu çekilir, yazdığınız rahatça okunur. Enter ya da Esc'te geri gelir.</td><td width="50%" valign="top"><img src="docs/features/data-only.svg" alt="Bantlar tablonun içinde kalıyor; boş hücrede tam boy oluyor" width="420"><br><b>Yalnızca veri alanında</b><br>Bantlar etkin hücrenin çevresindeki tablonun kenarında durur, veri eklendikçe genişler. Boş bir hücrede tam boy olur.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/shortcuts.svg" alt="Ctrl+Shift+M gösterilen kısmı, Ctrl+Shift+C rengi değiştiriyor, Ctrl+Shift+Q vurguyu kapatıp açıyor" width="420"><br><b>Kısayol</b><br>Vurguyu açıp kapatan tuşları seçin: Ctrl+Shift+Q, H ya da Y. Kısayol seçiliyken Ctrl+Shift+M gösterilen kısmı, Ctrl+Shift+C rengi değiştirir.</td><td width="50%" valign="top"><img src="docs/features/live-preview.svg" alt="Renk penceresinde seçilen renk vurguya hemen geçiyor, İptal eski rengi geri getiriyor" width="420"><br><b>Canlı önizleme</b><br>Renk penceresinde seçtiğiniz renk vurguda hemen görünür. İptal'e basınca eski renk geri gelir.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/keep-on-blur.svg" alt="Excel'in önünde başka bir pencere açıkken vurgu görünür kalıyor" width="420"><br><b>Excel arka plandayken de</b><br>Başka bir pencere öne geldiğinde vurgu kaybolmaz; nerede kaldığınız hep görünür.</td><td width="50%" valign="top"><img src="docs/features/header-labels.svg" alt="Başlıklar ekrandan çıkınca bantların üzerinde sütun başlığı ve satır adı etiketleri beliriyor" width="420"><br><b>Başlık etiketleri</b><br>Aşağı ya da sağa kaydırınca sütun başlığı ve satır adı kaybolmaz; etkin hücrenin bantlarında küçük etiketler olarak görünür.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/history.svg" alt="Ctrl+ok ile uzağa atlanıyor, Alt+Sol ok ve Alt+Sağ ok ile önceki yerlere dönülüyor" width="420"><br><b>Geri / İleri</b><br>Ctrl+ok, Git, Bul ya da başka bir sayfayla uzağa atladıktan sonra Geri bir önceki yere döndürür, İleri yeniden götürür. İsterseniz Alt+Sol ok ve Alt+Sağ ok da çalışır.</td><td width="50%" valign="top"><img src="docs/features/pin.svg" alt="Sabitlenen hücre turuncu çizgilerle işaretli kalırken vurgu başka hücrelere geçiyor" width="420"><br><b>Hücreyi Sabitle</b><br>Bir hücreyi sabitleyin; siz başka yerde gezerken onun satırı ve sütunu turuncu çizgilerle işaretli kalır. Sabitlenen Hücreye Git, sizi tek tıkla o hücreye götürür.</td></tr>
</table>

### Kurulum

**Hızlı kurulum (önerilen)**

Excel'i kapatın. Başlat menüsünde **PowerShell** yazıp açın, aşağıdaki satırı yapıştırıp Enter'a basın:

```powershell
irm https://fidanci.github.io/focuscell/install.ps1 | iex
```

Komut, Office'inize uygun dosyayı indirir ve imzasını doğrular. Dosyayı `%USERPROFILE%\FocusCell` klasörüne koyar ve Excel'e ekler.
Bu yolla indirilen dosya engellenmez; **Engellemeyi kaldır** ya da **Gözat** adımlarına gerek kalmaz. Yönetici izni gerekmez.
Excel'i açtığınızda **FocusCell** sekmesi görünür. Aynı komut eski bir kurulumu da en son sürüme taşır.

**Elle kurulum**

Komut çalıştırmak istemiyorsanız ya da şirketiniz PowerShell'i engelliyorsa aşağıdaki adımları izleyin. Kurulum yaklaşık iki dakika sürer. Yönetici izni gerekmez.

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
| **Renk** | Vurgunun rengini seçer. Listede olmayan bir renk için **Diğer Renkler...**'i kullanın; pencerede seçtiğiniz renk, Tamam'a basmadan vurguda görünür. |
| **Bu Sayfa İçin Renk...** | Renk menüsündedir. Yalnızca bu sayfada kullanılan bir renk seçer. **Sayfa Rengini Kaldır** sayfayı genel renge döndürür. Ayar dosyada değil, bu bilgisayarda saklanır. |
| **Sütun Rengi** | Sütuna satırdan farklı bir renk verir. **Satırla aynı** seçiliyse ikisi aynı renktedir. |
| **Opaklık** | Vurgunun ne kadar koyu görüneceğini seçer: Hafif, Normal (Excel), Belirgin ya da Çok belirgin. |
| **Göster** | Satırın ve sütunun ikisini birden, yalnızca satırı ya da yalnızca sütunu vurgular. |
| **Stil** | **Dolgu** satırı ve sütunu boyar. **Çizgiler** yalnızca kenarlarına ince çizgi çeker; hücrelerin rengi değişmez. **Dolgu ve Çizgiler** ikisini birlikte uygular. **Gerisini karart** satır ve sütun dışındaki her yeri karartır. |
| **Kalınlık** | Çizgilerin ve hücre çerçevesinin kalınlığı: İnce, Orta ya da Kalın. |
| **Yüksek Görünürlük** | Tek tıkla en belirgin görünüm: güçlü opaklık, kalın hücre çerçevesi ve vurgulanmış başlıklar. |
| **Bu sayfada kapalı** | Vurguyu yalnızca bu sayfada kapatır. Dosya kayıtlıysa ayar, Excel kapanıp açılsa da hatırlanır. |
| **Bu çalışma kitabında kapalı** | Vurguyu bu dosyanın bütün sayfalarında kapatır. Diğer dosyalarda vurgu çalışmaya devam eder. |
| **Seçimin tamamı** | Birden çok hücre seçtiğinizde seçimin bütün satırlarını ve sütunlarını vurgular. |
| **Başlıkları vurgula** | Etkin hücrenin üstteki sütun harfini ve soldaki satır numarasını da vurgular. |
| **Başlık etiketleri** | Sütun başlığı ya da satır adı ekrandan çıkınca, etkin hücrenin başlığını ve satır adını bantların üzerinde küçük etiketlerle gösterir. Excel tablolarında sütun başlığını Excel zaten gösterdiği için yalnızca satır adı gösterilir. Başlangıçta kapalıdır. |
| **Hücre çerçevesi** | Etkin hücrenin çevresine renkli bir çerçeve çizer. |
| **Atlamada parlat** | Etkin hücre uzağa atladığında (Ctrl+ok tuşu, Git, Bul) kısa bir halka nereye geldiğini gösterir. |
| **Düzenlerken gizle** | Bir hücreye yazarken vurguyu gizler. |
| **Yalnızca veri alanında** | Şeritler, etkin hücrenin çevresindeki tablonun ya da verinin kenarlarında durur. |
| **Kısayol** | Vurguyu açıp kapatan tuşları seçer: Kapalı, Ctrl+Shift+Q, Ctrl+Shift+H ya da Ctrl+Shift+Y. Bir kısayol seçiliyken Ctrl+Shift+M satır ve sütun, yalnızca satır ve yalnızca sütun arasında geçer; Ctrl+Shift+C sonraki renge geçer. Başlangıçta kapalıdır. |
| **Varsayılana Dön** | Vurgunun görünümüyle ilgili bütün ayarları ilk hâline döndürür. Kapattığınız sayfalar ve dosyalar kapalı kalır. |
| **Otomatik güncelle** | Yeni sürümlerin kendiliğinden kurulmasını sağlar (ayrıntılar aşağıda). Başlangıçta işaretlidir. |
| **Güncellemeleri denetle** | GitHub'da yeni sürüm olup olmadığına hemen bakar ve sonucu gösterir. Yeni sürüm varsa onu indirip kurar. **Otomatik güncelle** kapalıyken de çalışır. |

Ayarlarınız Windows kayıt defterinde, `HKEY_CURRENT_USER\Software\FocusCell` anahtarında saklanır.

### Güncellemeler

**Otomatik güncelle** işaretliyse FocusCell, Excel açılırken GitHub'da yeni bir sürüm olup olmadığına bakar.
Bu kontrolü günde en fazla bir kez yapar. Yeni sürüm bulursa onu indirir ve kurulu dosyanın yerine koyar.
Yeni sürüm, Excel'i bir sonraki açışınızda devreye girer.
Beklemek istemiyorsanız sekmedeki **Güncellemeleri denetle** düğmesine basın; FocusCell hemen bakar ve sonucu bir pencerede gösterir.
Kurulu sürümü ve bekleyen bir güncelleme olup olmadığını görmek için fareyi sekmedeki **Otomatik güncelle** kutusunun üzerine getirin.

- Her sürüm, yalnızca proje sahibinin bilgisayarında bulunan gizli bir anahtarla imzalanır. İmzası doğrulanamayan dosya kurulmaz.
  Bu sayede biri GitHub hesabını ele geçirse bile sahte bir güncelleme yükleyemez.
- Eklenti hiçbir zaman eski bir sürüme dönmez; kurulu dosya yalnızca daha yeni bir sürümle değiştirilir.
- GitHub'dan yalnızca en son sürümün numarası istenir. Size ait hiçbir bilgi gönderilmez.
- İnternet bağlantısı yoksa, bağlantıyı bir proxy engelliyorsa ya da eklentinin bulunduğu klasöre yazılamıyorsa hiçbir şey değişmez.
  Eklenti ertesi gün yeniden dener.

Güncellemeleri kapatıp yeni sürümleri [Releases](https://github.com/fidanci/focuscell/releases) sayfasından kendiniz de indirebilirsiniz.

### Kaldırma

Hızlı kurulumla kurduysanız Excel'i kapatın ve PowerShell'de şu satırı çalıştırın:

```powershell
& ([scriptblock]::Create((irm https://fidanci.github.io/focuscell/install.ps1))) -Uninstall
```

Elle kurduysanız:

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
| Office LTSC 2024 (Excel 2408), 64 bit | Test edildi |
| Excel 2007–2021 | Bu sürümler için yazıldı, henüz test edilmedi |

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
<tr><td width="50%" valign="top"><img src="docs/features/headings.svg" alt="The column letter and row number are highlighted too" width="420"><br><b>Highlight headings</b><br>The column letter and row number of the active cell light up too.</td><td width="50%" valign="top"><img src="docs/features/thickness.svg" alt="The lines go from thin to thick, then High Visibility turns on" width="420"><br><b>Thickness and High Visibility</b><br>Lines come in Thin, Medium or Thick. High Visibility turns on the most visible look in one click: strong opacity, a thick cell border and highlighted headings.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/sheet-color.svg" alt="Q1 highlighted in green, Q2 in blue, Q3 in orange" width="420"><br><b>Color for This Sheet</b><br>Give each sheet its own color; the highlight changes color with the sheet. Saved on this computer, not in the workbook.</td><td width="50%" valign="top"><img src="docs/features/dim.svg" alt="Cells outside the row and the column are dimmed" width="420"><br><b>Style: Dim the rest</b><br>Everything outside the row and the column goes dark, so your eye stays on the active cell.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/fill-lines.svg" alt="The row and the column with both a fill and edge lines" width="420"><br><b>Style: Fill and lines</b><br>A light fill and edge lines, drawn together.</td><td width="50%" valign="top"><img src="docs/features/flash.svg" alt="A shrinking ring around the cell after Ctrl+↓ and Ctrl+→" width="420"><br><b>Flash on jump</b><br>When you jump far with Ctrl+arrow, Go To or Find, a short ring shows where the cell landed. Plain arrow keys don't trigger it.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/hide-editing.svg" alt="The highlight hides while 125 is typed and comes back after Enter" width="420"><br><b>Hide while editing</b><br>The highlight steps aside while you type in a cell and comes back on Enter or Esc.</td><td width="50%" valign="top"><img src="docs/features/data-only.svg" alt="The bands stay inside the table and run full length on an empty cell" width="420"><br><b>Only within the data</b><br>The bands stop at the edges of the table around the active cell and grow as you add data. On an empty cell they run full length.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/shortcuts.svg" alt="Ctrl+Shift+M changes what is shown, Ctrl+Shift+C the color, Ctrl+Shift+Q turns the highlight off and on" width="420"><br><b>Shortcut</b><br>Choose the keys that turn the highlight on and off: Ctrl+Shift+Q, H or Y. While one is chosen, Ctrl+Shift+M switches what is shown and Ctrl+Shift+C changes the color.</td><td width="50%" valign="top"><img src="docs/features/live-preview.svg" alt="The color picked in the dialog shows on the highlight at once; Cancel restores the old color" width="420"><br><b>Live preview</b><br>The color you pick in the color dialog shows on the highlight right away. Cancel brings the old one back.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/keep-on-blur.svg" alt="Another window in front of Excel, the highlight still visible" width="420"><br><b>While Excel is in the background</b><br>The highlight stays when another window comes to the front, so you always see where you left off.</td><td width="50%" valign="top"><img src="docs/features/header-labels.svg" alt="Header and row name labels appear on the bands once the headers are scrolled off screen" width="420"><br><b>Header labels</b><br>Scroll down or right and the column header and row name stay in sight, as small labels on the active cell's bands.</td></tr>
<tr><td width="50%" valign="top"><img src="docs/features/history.svg" alt="Jumping away with Ctrl+arrow, then back and forward with Alt+Left and Alt+Right" width="420"><br><b>Back / Forward</b><br>After a jump with Ctrl+arrow, Go To, Find or another sheet, Back returns to where you were and Forward takes you there again. Alt+Left and Alt+Right work too, if you turn them on.</td><td width="50%" valign="top"><img src="docs/features/pin.svg" alt="The pinned cell stays marked with orange lines while the highlight moves to other cells" width="420"><br><b>Pin Cell</b><br>Pin a cell and its row and column stay marked with orange lines while you work elsewhere. Go to Pinned Cell brings you back in one click.</td></tr>
</table>

### Installation

**Quick install (recommended)**

Close Excel. Type **PowerShell** in the Start menu, open it, paste this line and press Enter:

```powershell
irm https://fidanci.github.io/focuscell/install.ps1 | iex
```

The command downloads the right file for your Office and checks its signature. It puts the file in `%USERPROFILE%\FocusCell` and adds it to Excel.
A file downloaded this way is not blocked, so you skip the **Unblock** and **Browse** steps. No administrator rights are needed.
Open Excel and the **FocusCell** tab is there. The same command also moves an older install to the latest version.

**Manual install**

If you would rather not run a command, or your company blocks PowerShell, follow these steps. Installing takes about two minutes. No administrator rights are needed.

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
| **Color** | The highlight color. **More Colors...** lets you pick any color; the highlight shows it while you choose, before you press OK. |
| **Color for This Sheet...** | In the Color menu. Picks a color used only on this sheet. **Remove Sheet Color** brings the sheet back to the main color. Saved on this computer, not in the file. |
| **Column Color** | Gives the column a different color from the row. **Same as row** uses one color for both. |
| **Opacity** | Light, Normal (Excel), Strong, Very strong. |
| **Show** | Row and column, row only, or column only. |
| **Style** | **Fill** tints the row and the column. **Lines** draws thin lines along their edges and leaves the cells' colors alone. **Fill and lines** does both. **Dim the rest** darkens everything except the row and the column. |
| **Thickness** | The width of the lines and of the cell border: Thin, Medium or Thick. |
| **High Visibility** | The most visible look in one click: strong opacity, a thick cell border and highlighted headings. |
| **Off on this sheet** | Turns the highlight off on this sheet only. For a saved file this is remembered after Excel restarts. |
| **Off in this workbook** | Turns the highlight off on every sheet of this file. Other files keep it. |
| **Whole selection** | When you select several cells, highlights all their rows and columns. |
| **Highlight headings** | Also highlights the active cell's column letter and row number in the headings. |
| **Header labels** | When the column header or the row name is scrolled off screen, shows the active cell's header and row name in small labels on the bands. In Excel tables only the row name is shown, because Excel already shows the column header. Off by default. |
| **Cell border** | Draws a colored border around the active cell. |
| **Flash on jump** | When the active cell jumps far (Ctrl+arrow, Go To, Find), a short ring shows where it landed. |
| **Hide while editing** | Hides the highlight while you type in a cell. |
| **Only within the data** | The bands stop at the edges of the table or data around the active cell. |
| **Shortcut** | The keys that turn the highlight on or off: Off, Ctrl+Shift+Q, Ctrl+Shift+H or Ctrl+Shift+Y. While one is chosen, Ctrl+Shift+M switches between row and column, row only and column only, and Ctrl+Shift+C moves to the next color. Off by default. |
| **Reset** | Restores every look setting to its default. Sheets and files you turned off stay off. |
| **Update automatically** | Installs new versions automatically (see below). On by default. |
| **Check for updates** | Checks GitHub for a new version now and shows the result. If there is one, downloads and installs it. Works even with **Update automatically** off. |

Settings are stored under `HKEY_CURRENT_USER\Software\FocusCell`.

### Updates

With **Update automatically** on, FocusCell checks GitHub for the latest version at most once a day, when Excel starts.
If there is a new version, it downloads it and puts it in place of the installed file. The change takes effect the next time you start Excel.
To check without waiting, click **Check for updates** on the ribbon; FocusCell looks at once and shows the result in a small window.
Point at the check box on the ribbon to see the installed version and any pending update.

- Every release is signed with a key that is kept only on the maintainer's computer. A file whose signature does not match is not installed,
  so even someone who took over the GitHub account could not push a fake update.
- It never goes back to an older version; the file is only replaced by a newer one.
- The only thing asked of GitHub is the latest version number. Nothing about you is sent.
- If there is no internet, a proxy blocks it, or the add-in's folder cannot be written to, nothing changes. It tries again the next day.

You can turn updates off and download new versions yourself from the [Releases](https://github.com/fidanci/focuscell/releases) page.

### Uninstalling

If you used the quick install, close Excel and run this line in PowerShell:

```powershell
& ([scriptblock]::Create((irm https://fidanci.github.io/focuscell/install.ps1))) -Uninstall
```

If you installed by hand: in **File → Options → Add-ins → Excel Add-ins → Go**, uncheck FocusCell, then delete the file.
To remove the settings too, delete the `HKEY_CURRENT_USER\Software\FocusCell` key.

### Compatibility

Microsoft Excel for Windows 2007 and later, 32-bit and 64-bit. Mac, Excel for the web and WPS Office are not supported.

| Version | Status |
|---|---|
| Microsoft 365, 64-bit | Tested |
| Microsoft 365, 32-bit | Builds, not tested yet |
| Office LTSC 2024 (Excel 2408), 64-bit | Tested |
| Excel 2007–2021 | Written to support them, not tested yet |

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
