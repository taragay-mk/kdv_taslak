# KDV-Taslak (v2.0.0)

[![CI](https://github.com/taragay-mk/kdv_taslak/actions/workflows/ci.yml/badge.svg)](https://github.com/taragay-mk/kdv_taslak/actions/workflows/ci.yml) [![Python](https://img.shields.io/badge/python-3.12%2B-blue?logo=python&logoColor=white)](https://www.python.org/) [![uv](https://img.shields.io/endpoint?url=https://raw.githubusercontent.com/astral-sh/uv/main/assets/badge/v0.json)](https://github.com/astral-sh/uv) [![Ruff](https://img.shields.io/endpoint?url=https://raw.githubusercontent.com/astral-sh/ruff/main/assets/badge/v2.json)](https://github.com/astral-sh/ruff) [![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

GİB e-Fatura/e-Arşiv XML paketleri, ÖKC Z raporları ve mizan/muavin defter verilerini birleştirerek **KDV-1**, **KDV-2** beyannamelerini otomatik taslak halinde oluşturan ve **Luca ERP** uyumlu mahsup fişleri üreten profesyonel Python denetim aracı.

---

## Özellikler

* **Tam Mutabakat & Dedektif:** Giden ve gelen XML faturalarını muhasebe muavin defteriyle belge bazında (`invoice_id`) karşılaştırır.
* **Yasal KKEG Otomasyonu:** Binek araçlara ait KDV indirim kısıtlamalarını (`GVK 40/5` & `KDVK 30/d` gereği %70 indirim, %30 KKEG) otomatik olarak ayrıştırır ve anomali olarak işaretlemez.
* **Mükerrer ve İade Yönetimi:** Aynı e-arşiv numarasına sahip farklı satıcı faturalarını doğru gruplar; iade faturalarını ve tevkifat hesaplarını (391.510/511, 191.109 vb.) kusursuz yönetir.
* **Çift Formatlı Çıktı:** Tek komutla hem ayrıntılı **Excel Denetim Raporu** (`.xlsx`) hem de resmi **e-Beyan Taslak PDF Raporu** üretir.
* **Sıfır Uyarı Kalitesi:** `ruff` kurallarına tam uyumlu (`0` uyarı) ve `pytest` birim testleriyle (`100%`) güvence altına alınmıştır.

---

## Kurulum

Projeyi `uv` kullanarak sisteminize veya geliştirme ortamınıza kolayca kurabilirsiniz:

```bash
git clone git@github.com:taragay-mk/kdv_taslak.git
cd kdv-taslak
uv sync

## Kullanım
Çalışma klasörünüzde (mizan, muavin ve GİB XML/ZIP paketlerinin bulunduğu dizin) aşağıdaki komutu çalıştırmanız yeterlidir:

kdv-taslak --dir /yol/til/calisma/klasoru
doğrudan cli da parametresiz veya çift tıkla da çalışır. o klasörde sadece kaynak dosyalar varsa bu yol da tercih edilebilir.

Belirli bir şirkete özel TDHP / hesap eşleştirme kuralları için klasör altına .kdv-taslak.toml profili yerleştirebilirsiniz.

Lisans & Geliştirici
Bu yazılım TARAGAY BUSINESS SOLUTIONS DOOEL bünyesinde Ahmetcan Tekince tarafından geliştirilmiştir.
EOF
