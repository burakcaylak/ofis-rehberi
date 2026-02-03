# Ofis Rehberi

WordPress siteniz için ofis rehberi tablosunu yönetmenizi ve görüntülemenizi sağlar. Excel içe/dışa aktarma, arama, sıralama ve embed desteği içerir.

![WordPress](https://img.shields.io/badge/WordPress-5.0+-blue?logo=wordpress)
![PHP](https://img.shields.io/badge/PHP-7.4+-777BB4?logo=php)
![License](https://img.shields.io/badge/License-GPL--2.0-green)

## Özellikler

- **Tablo yönetimi:** Admin panelinde satır/sütun ekleme, silme, sürükle-bırak ile sıralama
- **Excel:** XLSX/XLS içe aktarma ve dışa aktarma (PhpSpreadsheet)
- **Shortcode:** Sayfa veya yazıda `[ofis_rehberi]` ile tablo ve arama kutusu
- **Embed:** Harici sayfalara gömülebilir tam sayfa rehber URL’i
- **DataTables:** Frontend’de arama, sıralama, sabit başlık (fixed header)
- **Mobil:** Responsive tablo ve mobil kart görünümü
- **Veri:** Tablo verisi WordPress `option` (JSON) olarak saklanır

## Gereksinimler

- WordPress 5.0+
- PHP 7.4+
- [Composer](https://getcomposer.org/) (PhpSpreadsheet kurulumu için)

## Kurulum

1. Depoyu klonlayın veya indirin:
   ```bash
   git clone https://github.com/burakcaylak/ofis-rehberi.git
   ```
2. Eklenti klasörüne girin ve bağımlılıkları kurun:
   ```bash
   cd ofis-rehberi
   composer install
   ```
3. `ofis-rehberi` klasörünü `wp-content/plugins/` içine kopyalayın (veya klonladığınız yeri oraya taşıyın).
4. Yönetim panelinde **Eklentiler** → **Ofis Rehberi** → **Etkinleştir**.

> **Not:** `composer install` çalıştırılmazsa admin panelinde "PhpSpreadsheet kütüphanesi bulunamadı" uyarısı çıkar; Excel içe/dışa aktarma çalışmaz.

## Kullanım

### Shortcode

Rehber tablosunu bir sayfaya eklemek için:

```
[ofis_rehberi]
```

Tablo, arama kutusu ile birlikte gösterilir; DataTables ile sıralama ve arama yapılır.

### Embed URL

Harici sayfalara (iframe vb.) gömülebilir tam sayfa rehber:

```
https://siteniz.com/?ofis_rehberi_embed=1
```

Admin panelinde **Ofis Rehberi** sayfasında bu URL kopyalanabilir.

### Yönetim paneli

**WordPress Admin** → **Ofis Rehberi**:

- Tabloyu düzenleyin: ilk satır başlık, diğer satırlar veri
- **Satır Ekle / Sütun Ekle** ile yapıyı genişletin
- Sürükle-bırak ile satır ve sütun sırasını değiştirin
- **Tabloyu Kaydet** ile veriyi kaydedin
- **Excel'e Aktar** ile XLSX indirin
- **Excel'den Aktar** ile XLSX/XLS yükleyip mevcut tabloyu güncelleyin

## Dosya yapısı

```
ofis-rehberi/
├── assets/
│   ├── jquery.dataTables.min.js
│   ├── jquery.dataTables.min.css
│   ├── dataTables.fixedHeader.min.js
│   ├── fixedHeader.dataTables.min.css
│   ├── style.css
│   └── index.php
├── vendor/              # composer install ile oluşur (PhpSpreadsheet)
├── composer.json
├── composer.lock
├── ofis-rehberi.php     # Ana eklenti dosyası
├── index.php
└── README.md
```

## Bağımlılıklar

- **phpoffice/phpspreadsheet** (^1.29): Excel okuma/yazma. `composer install` ile kurulur.
- **jQuery** ve **DataTables**: Frontend’de tablo arama/sıralama; eklenti `assets` içinde taşınır.

## Veri saklama

Tablo verisi `get_option('ofis_rehberi_data')` ile JSON string olarak saklanır. İlk satır başlık, sonraki satırlar veri satırlarıdır. Varsayılan örnek: Ofis Adı, Kat Numarası, Telefon.

## Lisans

GPL v2 veya üzeri. Detay için [WordPress License](https://wordpress.org/about/gpl/) sayfasına bakın.

## Katkıda bulunma

1. Bu depoyu fork edin.
2. Yeni bir dal oluşturun: `git checkout -b feature/yeni-ozellik`
3. Değişikliklerinizi commit edin: `git commit -m 'Yeni özellik eklendi'`
4. Dalı push edin: `git push origin feature/yeni-ozellik`
5. Bir Pull Request açın.

## İletişim

**Yazar:** Ahmet Burak Çaylak  
**Depo:** [github.com/burakcaylak/ofis-rehberi](https://github.com/burakcaylak/ofis-rehberi)
