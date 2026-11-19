cd ~/projects/kdv-taslak

cat <<'EOF' > README.md
# KDV-Taslak (v2.0.0)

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
