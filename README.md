# kdv-taslak

Luca Mizan/Muavin çıktıları ile GİB e-Fatura / e-Arşiv XML belgelerini çapraz kontrol ederek **KDV-1 ve KDV-2 taslak beyanname** raporları (`.xlsx` ve `.pdf`) üreten Python CLI aracı.

**[→ Ürün Tanıtım Sayfası (GitHub Pages)](https://taragay-mk.github.io/kdv_taslak/)** · [Kaynak (`docs/index.html`)](docs/index.html)

## Özellikler

- **GİB XML – Mizan Mutabakatı:** Standart `191` / `391` hesapları ile e-Fatura / e-Arşiv XML toplamlarını karşılaştırır, eksik veya hatalı kayıtları raporlar.
- **KDV-2 (7491) Desteği:** Tevkifatlı alış faturalarını (tüzel ve gerçek kişi `cac:Person` satıcılar dahil) ayrıştırarak KDV-2 taslağını hazırlar.
- **503 / 504 / 510 / 511 & İstisna Takibi:** İlave edilecek KDV ve istisna (`201` vb.) satırlarını otomatik sınıflandırır.
- **Binek Araç & 950 KKEG Özeti:** `740/760/770/689` binek gider kısıtlaması ile `950` nazım hesap bakiyelerini denetim sekmesinde özetler.
- **Çift Çıktı:** Tek komutta hem formüllü/düzenlenebilir Excel (`.xlsx`) hem yönetici özeti PDF (`.pdf`) üretir.

---

## Kurulum

### 1. Ön Koşullar (`git` ve `uv`)

#### Linux
**Arch / CachyOS:**
```bash
sudo pacman -S git uv
```

**Ubuntu / Debian / Fedora ve diğerleri:**
```bash
curl -LsSf [https://astral.sh/uv/install.sh](https://astral.sh/uv/install.sh) | sh
```
*(Kurulum sonrası terminali kapatıp açın veya `source ~/.bashrc` / `source ~/.zshrc` çalıştırın.)*

#### Windows 11 (PowerShell)
```powershell
winget install --id Git.Git -e --source winget
powershell -ExecutionPolicy ByPass -c "irm [https://astral.sh/uv/install.ps1](https://astral.sh/uv/install.ps1) | iex"
```
*(Kurulum sonrası PowerShell penceresini kapatıp yeniden açın.)*

---

### 2. Aracı Kurma (Linux & Windows 11)

```bash
uv tool install git+[https://github.com/taragay-mk/kdv_taslak.git](https://github.com/taragay-mk/kdv_taslak.git)
```

Doğrulama:
```bash
kdv-taslak --help
```

*(Komut tanınmazsa `uv tool update-shell` çalıştırıp terminali/PowerShell'i yeniden başlatın.)*

---

## Kullanım

1. Firma ve dönem için tek bir klasör oluşturun (ör. `2026-11_FIRMA/`) ve içine aşağıdaki dosyaları koyun:
   - **Luca Mizan** (`.xlsx` / `.xls`)
   - **Luca Muavin** (`.xlsx` / `.xls`)
   - **GİB e-Fatura / e-Arşiv XML'leri** (`.xml` veya `.zip`)
   - *(Opsiyonel)* Firma özel profil dosyası (`kdv_profil.toml`)

2. Klasöre girip aracı çalıştırın:

   **Linux:**
   ```bash
   cd ~/kdv/2026-11_FIRMA
   kdv-taslak .
   ```

   **Windows 11 (PowerShell):**
   ```powershell
   cd C:\KDV\2026-11_FIRMA
   kdv-taslak .
   ```

3. Aynı klasörde raporlar ve (veri varsa) e-Beyan şablon klasörü oluşur:
   - `{FIRMA}_{DONEM}_KDV1_KDV2_Taslak.xlsx`
   - `{FIRMA}_{DONEM}_KDV1_KDV2_Taslak.pdf`
   - `{FIRMA}_{DONEM}_ebeyan/` — yalnızca veri içeren resmi GİB e-Beyan yükleme şablonları:
     - `TAM_ISTISNA.xlsx`
     - `KISMI_ISTISNA.xlsx`
     - `MATRAH_OZEL_MATRAH_SEKLI_TESPIT_EDILEN_ISLEMLER.xlsx`
     - `KDV_DAGILIMI.xlsx`
     - `DIGER_INDIRIMLER.xlsx`
     - `EK_KISMI_TEVKIFAT.xlsx`

Aylık uygulama adımları, önerilen kaynak dosya seti ve kontrol matrisi (K1–K6) için: [Aylık KDV Kontrol ve Mutabakat SOP](docs/sop.html)

---

## Firma Profili (`kdv_profil.toml`)

Özel hesap eşlemeleri veya firma bazlı ayarlar için profil dosyası iki yerden okunur (klasör içi önceliklidir):

- **Dönem klasörü içi:** `./kdv_profil.toml`
- **Global (Linux):** `~/.config/kdv-taslak/<VKN>.toml`
- **Global (Windows 11):** `%USERPROFILE%\.config\kdv-taslak\<VKN>.toml`

---

## Güncelleme ve Kaldırma

En son sürüme güncellemek için (Linux & Windows 11):
```bash
uv tool install --force --reinstall git+[https://github.com/taragay-mk/kdv_taslak.git](https://github.com/taragay-mk/kdv_taslak.git)
```

Kaldırmak için:
```bash
uv tool uninstall kdv-taslak
```

---

## Geliştirme

```bash
git clone [https://github.com/taragay-mk/kdv_taslak.git](https://github.com/taragay-mk/kdv_taslak.git)
cd kdv_taslak
uv sync
uv run pytest -q
uv run ruff check .
```

Yerel değişiklikleri CLI aracına yansıtmak için:
```bash
uv tool install --force --reinstall .
```

## Lisans

Bu proje [MIT Lisansı](LICENSE) ile lisanslanmıştır.
