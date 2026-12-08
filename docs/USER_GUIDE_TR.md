# Reconcilia v2.0 Kararlı (2.0.0) — Kullanım Kılavuzu (Türkçe)

## Genel Bakış

**Reconcilia — Aktüeryal Veri Operasyonları**, Windows iş istasyonlarında çevrimdışı çalışır. İki sürüm de `K01`–`K30`, `A1`–`A9`, `R2-CELL-v1` ve `CJSON-R2` standartlarını kullanır. Günlük işlem için [hızlı başlangıç](operations/TEAM_QUICK_START.md), kurulum ve kurtarma için [ekip işletim kılavuzu](operations/TEAM_OPERATIONS.md) bölümlerine bakın.

- **Reconcilia Excel (`Reconcilia_Excel_v2.0.xlsm`):** Harici bağımlılığı olmayan bağımsız native VBA çalışma kitabı motoru.
- **Reconcilia Studio (`reconcilia-studio`).** Windows x64 ve CPython 3.12, 3.13 veya 3.15 (`wheels.zip`) için çevrimdışı masaüstü uygulaması ve komut satırı aracı.

---

## 1. Reconcilia Excel (Bağımsız VBA İş Akışı)

1. **Hazırla (`Yenile`):** Kaynak ve hedef çalışma kitabı/sayfalarını seçin, yazma modunu belirleyin ve **Yenile** makrosunu çalıştırın.
2. **Eşleştir ve doğrula.** Otomatik eşleştirmeleri ve önerileri inceleyin, filtreleri ayarlayın, profil veya set yükleyin ve **Ön Kontrol** çalıştırın. `Kontroller` sayfasında `K01`–`K30` kanıtlarını inceleyin.
3. **Aktar ve Geri Al (`Aktar` / `AktarSecili` / `GeriAl`):** Kesin `Decimal` toplamlar, `R2-CELL-v1` SHA-256 parmak izleri, özel dosya kilidi ve `K29` parmak izi kilidiyle güvenli aktarım ve geri alma yapın.
4. **Denetim ve Analiz (`Denetim` ve `Analiz`):** Tek sayfalık A4 yönetici karnesini ve `A1`–`A9` aktüeryal/operasyonel şablonlarını çalıştırın.

---

## 2. Reconcilia Studio (Masaüstü Arayüzü ve CLI İş Akışı)

### Masaüstü Uygulamasını Başlatma
```powershell
reconcilia-studio --lang tr --workspace .reconcilia gui
```

Günlük işlemlerde kurulu başlatıcıyı kullanın. **Aktarım Çalışma Alanı**’nda kaynak ve hedef dosyaları seçin (mevcut hedef çalışma kitaplarındaki sayfalar gizli/korumalı/boş etiketleriyle otomatik listelenir ve sessiz geri dönüş yapılmaz), eşleştirmeleri, sütun veri tipi tercihlerini ve kuralları inceleyin, ön kontrolü çalıştırın; tarih biçimli sayısal kimlik veya karma sütun uyarısı çıkarsa satır içi çözüm düğmelerini (`Sayısal kimlik olarak kullan`, `Metin olarak koru`, `Tarih olarak yorumla`) kullanın, ardından aktarımı onaylayın ve makbuzu inceleyin. Çalışma kitabı destekleniyorsa **Koruyarak Güncelle** modunu seçin. K17, güncellemeden önce çalışma kitabının yapısını denetler. Eşleştirme ve kurallar bölümünde kod metni koruması, profiller, filtreler (`>3000`, `100..500`, `BOS`, `DOLU`), muhasebe dönemi, değerleme tarihi, gözlem ufku ve tolerans bulunur.

**Set Kütüphanesi**’nden kayıtlı bir düzen kullanabilir veya `.rset.json` dosyasını içe veya dışa aktarabilirsiniz. **Geçmiş ve Kurtarma** işlem ve denetim kanıtlarını, **Zinciri Doğrula** ise denetim bütünlüğünü gösterir. **Analiz** A1–A9 şablonlarını içerir. **Ayarlar ve Tanılama** bölümünde dil, tema, çalışma alanı bilgisi ve dosya değiştirmeyen **Yerel Tanılama ve Sistem Sağlığı** kontrolü yer alır. 7 adımlı isteğe bağlı rehber için **Rehber**, günlük işletim açıklamaları için **Yardım** düğmesini kullanabilirsiniz.

### Günlük iş akışı: dört adım

1. **Dosyalar ve sayfalar** — kaynak ve hedefi seçin, sayfaları açılır listeden belirleyin; *Oluştur* veya *Koru ve Güncelle* modunu seçin. Bu adımda yalnızca sayfa bilgileri okunur.
2. **Eşleştirme** — başlıkları birebir eşleşen sütunlar otomatik onaylanır. Belirsiz öneriler *Öneri — onay bekliyor* olarak işaretlenir; seçili önerileri veya tümünü onaylayın. Roller, dönem, filtreler, veri tipi tercihleri ve tolerans alttaki çekmecededir.
3. **Ön Kontrolü Çalıştır** — tek tıklama, dondurulmuş bir anlık görüntü üzerinde K01–K30 kontrollerini çalıştırır. Gezinme, tema, dil, rehber veya tanılama tercihleri ön kontrolü başlatmaz. Sonrasında bir girdiyi değiştirirseniz sonuç görünür kalır ama **güncel değil** olarak işaretlenir; ön kontrolü yeniden çalıştırana kadar aktarım kilitlidir.
4. **Onayla ve Aktar** — tek ve bilinçli bir onay. Kilit, kimlik ve bütünlük kontrolleri ile yazım sonrası doğrulama otomatik çalışır. Makbuz; okunan, uygun, yazılan ve doğrulanan satırları ve kesin toplamları gösterir; **Geri Al** ve rapor dışa aktarma (TXT/CSV/XLSX) sunar.

Kayıtlı bir sette yalnızca dosya ve sayfaları seçer, ön kontrolü bir kez çalıştırır, varsa uyarıları inceler ve onaylarsınız.

**Durumlar:** `PASS` geçti · `WARN` inceleme gerekli · `BLOCK` devam edilemez · `ERROR` değerlendirilemedi · `NOT_RUN` çalışmadı · `NOT_APPLICABLE` ilgili değil (gerekçesi gösterilir). Yazım sonrası aşamaya ait kontroller ön kontrolde hiçbir zaman başarısız olarak gösterilmez. Kapsam yalnızca uygulanabilir kontrolleri sayar ve onay yerine geçmez.

**Uyarılar:** her `WARN` işaretlenmeli ve kısa bir gerekçe (en az 3 karakter) yazılmalı ya da tek bir açık gerekçeyle toplu onaylanmalıdır. Yalnızca politika gereği onaylanabilir uyarılar onaylanabilir; `BLOCK`, `ERROR` ve zorunlu `NOT_RUN` çözülmelidir. Onay, o ön kontrolün kanıtına bağlıdır ve bir kez kullanılır.

### Komut Satırı (CLI) Kullanımı
```powershell
reconcilia-studio --json inspect kaynak.xlsx
reconcilia-studio --json preflight kaynak.xlsx hedef.xlsx
reconcilia-studio --json transfer kaynak.xlsx hedef.xlsx --ack "ONAYLIYORUM"
reconcilia-studio --json analyze kaynak.xlsx --template A4 --date-col HASAR --dev-col IHBAR --amount-col TUTAR
reconcilia-studio --json audit-verify
reconcilia-studio --json rollback <transaction_id>
```


## Depolama, Onarım, Sorun Giderme ve Sınırlar

- **Yerel Çalışma Alanı Depolama:** Reconcilia Studio setleri, SQLite WAL durumunu (`reconcilia_studio.db`) ve kurtarma yedeklerini yalnızca yerel `workspace/` klasöründe tutar. Aktarım sırasında SQLite veritabanını ağ/SMB veya bulut senkronizasyonlu klasörde tutmayın.
- **Onarım (Repair):** Setlerinizi ve işlem geçmişinizi kaybetmeden `.venv` ortamını onarmak için:
  `& '<onaylı-python.exe>' -B .\Reconcilia.txt --repair --wheelhouse '<onaylı-wheel-klasörü>' --lang tr`
- **Kilitli Hedef Dosya veya İzin Hatası:** Onaylamadan önce hedef `.xlsx`/`.xlsm` dosyasını kullanan Excel pencerelerini kapatın; yazma sonrası doğrulama başarısız olursa Studio atomik geri alma (`ROLLED_BACK_VERIFIED`) uygular.
- **Excel Makroları Engelleniyorsa:** Kurumsal iş istasyonları imzasız `.xlsm` dosyalarını engeller (`RT-25` imzalama bekleniyor). Makro güvenlik ilkelerini devre dışı bırakmayın; [CORPORATE_SIGNING_WORKFLOW.md](operations/CORPORATE_SIGNING_WORKFLOW.md) üzerinden IT onaylı imzalı kopya talep edin.
- **Bilinen Teknik Sınırlar:**
  - Desteklenen Python sürümleri: **CPython 3.12, 3.13 ve 3.15** (`win_amd64`).
  - Excel hassasiyet sınırı: IEEE-754 Double (15 anlamlı basamak) karşısında Studio/Oracle tam `Decimal` (sayfa başına `1.048.576` satır sınırı; OOXML `K17` ön kontrolü).
  - İlgili belgeler: [INSTALLATION_USER.md](operations/INSTALLATION_USER.md), [KNOWN_LIMITATIONS.md](architecture/KNOWN_LIMITATIONS.md), [LICENSE_NOTICE.md](../LICENSE_NOTICE.md), [NOTICE.md](../NOTICE.md), [SECURITY.md](../SECURITY.md).
