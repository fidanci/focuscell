# FocusCell

**[Türkçe](#türkçe) · [English](#english)**

---

## Türkçe

FocusCell, Excel'de aktif hücrenin satırını ve sütununu vurgulayan hafif bir eklentidir.
Büyük tablolarda hangi satırda ve sütunda olduğunuzu kaybetmezsiniz.

> **Durum:** Geliştirme aşamasında. İlk sürüm henüz yayınlanmadı.

### Neden FocusCell?

- **Hızlı:** Derlenmiş kod; zamanlayıcı yok, boştayken işlemci kullanmaz.
- **Dosyanıza dokunmaz:** Vurgu, hücrelerin üstünde ayrı bir katmanda çizilir.
  Biçimlendirme, ad veya kural eklenmez; Geri Al (Ctrl+Z) geçmişiniz korunur.
- **Kendiliğinden çalışır:** Excel açılınca açılır, kapanınca kapanır.
- **Kendi sekmesi:** Üstteki "FocusCell" sekmesinden açıp kapatabilir, rengini değiştirebilirsiniz.
- **Açık kaynak:** Kodun tamamı burada, şifresiz.

### Uyumluluk

Windows için Microsoft Excel 2007, 2010, 2013, 2016, 2019, 2021, 2024 ve Microsoft 365 (32 ve 64 bit).
Mac, Excel Web ve WPS Office desteklenmez.

### Kaynaktan derleme

Gereken: [.NET SDK 8](https://dotnet.microsoft.com/download) veya üstü.

```powershell
dotnet build -c Release
```

Çıktılar `src\FocusCell\bin\Release\net48\publish\` klasörüne yazılır:
`FocusCell64-packed.xll` (64 bit Office) ve `FocusCell-packed.xll` (32 bit Office).

### Lisans

[MIT](LICENSE)

---

## English

FocusCell is a lightweight Excel add-in that highlights the row and column of the active cell,
so you never lose your place in large sheets.

> **Status:** In development. No release yet.

### Why FocusCell?

- **Fast:** Compiled code; no timers, no CPU use while idle.
- **Leaves your files alone:** The highlight is drawn on a separate layer above the cells.
  No formatting, names or rules are added, and your Undo (Ctrl+Z) history is kept.
- **Always on:** Starts with Excel and stops when Excel closes.
- **Its own tab:** Turn it on or off and change its color from the "FocusCell" ribbon tab.
- **Open source:** All of the code is here, with no password.

### Compatibility

Microsoft Excel for Windows 2007, 2010, 2013, 2016, 2019, 2021, 2024 and Microsoft 365 (32-bit and 64-bit).
Mac, Excel for the web and WPS Office are not supported.

### Building from source

Requires the [.NET SDK 8](https://dotnet.microsoft.com/download) or later.

```powershell
dotnet build -c Release
```

Output goes to `src\FocusCell\bin\Release\net48\publish\`:
`FocusCell64-packed.xll` (64-bit Office) and `FocusCell-packed.xll` (32-bit Office).

### License

[MIT](LICENSE)
