# Changelog

Bu projedeki tüm önemli değişiklikler bu dosyada belgelenir.

Format [Keep a Changelog](https://keepachangelog.com/tr/1.1.0/) standardına uygundur ve proje [Semantic Versioning](https://semver.org/lang/tr/) kurallarını takip eder.

## [Unreleased]

## [2.1.1] - 2026-12-24

### Fixed
- **GİB e-Beyan `DIGER_INDIRIMLER` Şablonundan `109` Hariç Tutuldu:** GİB e-Beyan doğrulaması *"109-Sorumlu Sıfatıyla Beyan Edilerek Ödenen KDV"* kaleminin ayrı tablodan girilmesini şart koştuğu için `KDV1_109` satırı `DIGER_INDIRIMLER.xlsx` dışa aktarımından çıkarıldı. `engine.py` ve mevcut özet/denetim Excel ve PDF çıktılarındaki `109` hesaplamasına dokunulmadı; yalnızca `ind_109 > 0` olduğunda boş `DIGER_INDIRIMLER.xlsx` üretilmez.

## [2.1.0] - 2026-12-24

### Added
- **GİB e-Beyan XLSX Şablon Çıktısı (`ebeyan_export.py`):** Mevcut özet/denetim Excel ve PDF çıktılarını bozmadan, `{slug}_{donem}_ebeyan/` alt klasöründe doğrudan GİB e-Beyan sistemine yüklenmeye hazır 6 resmi şablon desteği eklendi (`TAM_ISTISNA`, `KISMI_ISTISNA`, `MATRAH_OZEL_MATRAH_SEKLI_TESPIT_EDILEN_ISLEMLER`, `KDV_DAGILIMI`, `DIGER_INDIRIMLER`, `EK_KISMI_TEVKIFAT`).
- **Dinamik `_enum_*` Eşleştirmesi:** Dropdown değerleri hardcode edilmeden ilgili şablonun Data Validation ve `veryHidden` `_enum_*` sekmelerinden dinamik olarak okunur; `Metadata`, `_GizliReferanslar` ve doğrulama kuralları aynen korunur.
- **Koşullu Üretim & CLI Özeti:** Yalnızca veri içeren şablon dosyaları üretilir (boş şablon/klasör oluşturulmaz) ve üretilen/atlanan şablonlar CLI çıktısında listelenir.
- **Belge Türü (`cbc:ProfileID`) ve `OZELMATRAH` Ayrıştırma:** `parsers.py` üzerinden `EARSIVFATURA` / `E-Fatura` ayrımı için `profile_id`, `engine.py` üzerinden `ozel_matrah_faturalar` bilgisi dışa aktarıma bağlandı.
- **Wheel Paketleme & Birim Testleri:** `templates/ebeyan/*.xlsx` şablonları `pyproject.toml` wheel `force-include` içine dahil edildi ve 6 şablonun tamamı için `tests/test_ebeyan_export.py` eklendi.

## [2.0.1] - 2026-11-19

### Added
- **Mizan Binek Araç & 950 KKEG Özeti (`_audit_mizan_binek_kkeg`):** XML dışı (UTTS / pompa fişi) binek araç giderlerinin de takip edilebilmesi için Mizan'daki `740` / `760` / `770` / `689` binek gider kısıtlaması hesapları ile `950` KKEG nazım hesap bakiyelerinin `6_Mutabakat_ve_Denetim` sayfasında bilgi satırı olarak raporlanması eklendi.
- **Birim Testleri:** Gerçek kişi satıcılı (`cac:Person`) KDV-2 XML ayrıştırma ve Mizan `770`/`950` binek KKEG denetimi için `tests/test_person_and_binek_kkeg.py` eklendi (`9/9 pytest`).
- **CI/CD:** Her `push` ve `pull_request` işleminde `uv` ile `ruff` (lint + format) ve `pytest` çalıştıran `.github/workflows/ci.yml` iş akışı eklendi.
- **Açık Kaynak Altyapısı:** MIT `LICENSE` dosyası, `README.md` durum rozetleri (CI, Python, uv, Ruff, MIT) ve `pyproject.toml` lisans/URL meta verileri eklendi.

### Fixed
- **Gerçek Kişi Satıcı (`cac:Person`) Desteği:** UBL-TR XML faturalarında `PartyName` bulunmayan gerçek kişi satıcıların ad-soyad ve TCKN bilgilerinin `parsers.py` üzerinden `include_person=True` ile okunması sağlandı; KDV-2 tevkifatlı faturalardaki `AttributeError` giderildi.

### Changed
- `pytest` ve `ruff` paketleri `uv.lock` ile kilitli `dev` bağımlılıkları olarak `pyproject.toml` dosyasına eklendi.

## [2.0.0] - 2026-11-18

### Added
- `uv` tabanlı modüler Python paket mimarisi (`src/kdv_taslak`).
- GİB e-Fatura / e-Arşiv XML dosyaları ile Luca Mizan ve Muavin kayıtları arasında çapraz KDV-1 ve KDV-2 mutabakat motoru.
- Excel ve PDF formatında taslak KDV beyanname ve denetim raporları (`6_Mutabakat_ve_Denetim`).
- Binek araç `%70` indirim / `%30` KKEG tutar farkı dedektifi.
- `503` (atık/hurda), `504` (alış iadesi), `201` (istisna) işlemleri ve 7491 sayılı Kanun ödenmeyen KDV-2 tevkifat kuralları.
- `kdv_profil.toml` ile firma bazlı hesap planı profil desteği.
- Çekirdek KDV motoru için `pytest` birim test paketi (`0 Ruff` uyarısı).

[Unreleased]: https://github.com/taragay-mk/kdv_taslak/compare/v2.1.1...HEAD
[2.1.1]: https://github.com/taragay-mk/kdv_taslak/compare/v2.1.0...v2.1.1
[2.1.0]: https://github.com/taragay-mk/kdv_taslak/compare/v2.0.1...v2.1.0
[2.0.1]: https://github.com/taragay-mk/kdv_taslak/compare/v2.0.0...v2.0.1
[2.0.0]: https://github.com/taragay-mk/kdv_taslak/releases/tag/v2.0.0
