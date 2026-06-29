# X (Twitter) Scraper Analizi: `twint`

`twint`, Twitter API kullanmadan Twitter verilerini kazımak (scrape) için asenkron yapıda geliştirilmiş, bir dönemin en popüler açık kaynaklı Python araçlarından biridir.

---

## 📊 Kütüphane Bilgileri ve Durum Değerlendirmesi

| Parametre | Detay / Durum |
| :--- | :--- |
| **Bakım Durumu (Maintenance)** | **ÖLÜ (Tamamen Atıl)** |
| **Son Güncelleme** | ~2021 |
| **Geliştirici / Kaynak** | [twintproject/twint](https://github.com/twintproject/twint) |
| **Çalışma Yöntemi** | X Eski Mobil Web & Arama Sayfası İstek Taklidi |
| **Maliyet** | **Ücretsiz (Açık Kaynak)** |

---

## ⚠️ Kritik Tespit ve Güncel Durum (Haziran 2026)

`twint` kütüphanesi iki ana engel nedeniyle tamamen devre dışıdır:
1. **Python ve asyncio Uyumsuzluğu:** `twint`, Python 3.7-3.8 döneminde geliştirilmiştir. Modern Python sürümlerinde (3.10+) ve asenkron kütüphanelerde yapılan büyük değişiklikler (örn. `asyncio.get_event_loop()` davranışları) nedeniyle doğrudan içe aktarma (`import twint`) aşamasında bile çökebilmektedir.
2. **X API/Arayüz Değişiklikleri:** `twint`'in kullandığı eski X mobil/web arama sayfaları ve konfigürasyonları tamamen kaldırılmış veya erişime kapatılmıştır. Kimlik doğrulamalı (çerezli) oturumları yerleşik olarak desteklememektedir.

Bu nedenlerden dolayı **twint hiçbir şekilde çalışmamakta ve veri toplayamamaktadır**.

---

## 🚀 Yetenekler ve Kapsam (Tarihsel)

*   **Tweet Arama (`twint.run.Search`):** Gelişmiş filtreleme ile tweet arama sorguları çalıştırma (Çalışmıyor).
*   **Profil Kazıma (`twint.run.Profile`):** Bir kullanıcının tweet geçmişini limitsiz çekebilme (Çalışmıyor).
*   **Excel Çıktısı (Raporlama):** Çalışma durumunu ve hata raporunu `twint/twint_results.xlsx` dosyasına yazar.

---

## 💻 Kurulum ve Test Rehberi

### 1. Bağımlılıkları Yükleme
```bash
pip install -r twint/requirements.txt
```

### 2. Test Scriptini Çalıştırma
```bash
python twint/example.py
```

* Program çalıştırıldığında hata veya 0 sonuç durumu tespit edilecek ve `twint/twint_results.xlsx` içerisine sistemin devre dışı olduğuna dair rapor yazılacaktır.
