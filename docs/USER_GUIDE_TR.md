# Reconcilia v2.0.1 — Kullanım Kılavuzu (Türkçe)

## Genel Bakış

**Reconcilia — Aktüeryal Veri Operasyonları**, Windows iş istasyonlarında çevrimdışı çalışır. İki sürüm de `K01`–`K30`, `A1`–`A9`, `R2-CELL-v1` ve `CJSON-R2` standartlarını kullanır. Günlük işlem için [hızlı başlangıç](operations/TEAM_QUICK_START.md), kurulum ve kurtarma için [ekip işletim kılavuzu](operations/TEAM_OPERATIONS.md) bölümlerine bakın.

- **Reconcilia Excel (`Reconcilia_Excel_v2.0.xlsm`):** Harici bağımlılığı olmayan bağımsız native VBA çalışma kitabı motoru.
- **Reconcilia Studio (`reconcilia-studio`).** Windows x64 ve CPython 3.12, 3.13 veya 3.15 (`wheels.zip`) için çevrimdışı masaüstü uygulaması ve komut satırı aracı. Python 3.14 desteklenmez.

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

Günlük işlemlerde kurulu başlatıcıyı kullanın ([INSTALLATION_USER.md](operations/INSTALLATION_USER.md)). Sol gezinmede **Genel Bakış**, **Aktarım Çalışma Alanı**, **Analiz (A1–A9)**, **Geçmiş ve Kurtarma**, **Set Kütüphanesi** ve **Ayarlar ve Tanılama** bulunur. Dört adımlı iş akışı Aktarım Çalışma Alanı’ndadır. **Set Kütüphanesi**’nden kayıtlı bir düzen kullanabilir veya `.rset.json` dosyasını içe veya dışa aktarabilirsiniz. **Geçmiş ve Kurtarma** işlem ve denetim kanıtlarını, **Zinciri Doğrula** ise denetim bütünlüğünü gösterir. **Ayarlar ve Tanılama** bölümünde dil, tema, çalışma alanı bilgisi ve dosya değiştirmeyen **Yerel Tanılama ve Sistem Sağlığı** kontrolü yer alır. İsteğe bağlı rehber için **Rehber**, günlük işletim açıklamaları için **Yardım** düğmesini kullanabilirsiniz.

### Günlük iş akışı: dört adım

1. **Dosyalar ve sayfalar** — kaynak ve hedefi seçin, sayfaları açılır listeden belirleyin, ardından çıktı modunu seçin. Bu adımda yalnızca sayfa bilgileri okunur.
   - **Yeni çalışma kitabı oluştur**, yepyeni bir dosya yazar. Var olan bir dosyanın üzerine asla yazmaz; seçilen ad doluysa `ad_2.xlsx` gibi boş bir ad önerilir.
   - **Var olan sayfaya satır ekle**, var olan çalışma kitabında seçili sayfanın son satırının altına satır ekler. Doğrulanmış bir yedek tutulur ve **Geri Al** kullanılabilir.
2. **Eşleştirme** — başlıkları birebir eşleşen sütunlar otomatik onaylanır. Belirsiz öneriler *Öneri — onay bekliyor* olarak işaretlenir; seçili önerileri veya tümünü onaylayın. Her eşleştirme satırı `harf · başlık` gösterir; tekrarlanan başlıklar karıştırılmaz. Roller, dönem, filtreler, veri tipi tercihleri ve tolerans alttaki çekmecededir.
3. **Ön Kontrolü Çalıştır** — tek ve açık bir tıklama, dondurulmuş bir anlık görüntü üzerinde K01–K30 kontrollerini çalıştırır. Gezinme, tema, dil, rehber veya tanılama tercihleri ön kontrolü başlatmaz. Sonrasında bir girdiyi değiştirirseniz sonuç görünür kalır ama **Sonuçlar güncel değil** olarak işaretlenir; ön kontrolü yeniden çalıştırana kadar aktarım kilitlidir. Ön kontrol, değişen plan başına bir kez çalıştırılır; her düzeltmeden sonra ayrı ayrı çalışmaz.
4. **Onayla ve Aktar** — tek ve bilinçli bir onay; son onay penceresi modu, dosyayı, sayfayı ve beklenen satır sayısını açıkça yazar. Kilit, kimlik ve bütünlük kontrolleri ile yazım sonrası doğrulama otomatik çalışır. Makbuz; okunan, uygun, yazılan ve doğrulanan satırları ve kesin toplamları gösterir; **Geri Al** ve rapor dışa aktarma (TXT/CSV/XLSX) sunar.

Kayıtlı bir sette yalnızca dosya ve sayfaları seçer, ön kontrolü bir kez çalıştırır, varsa uyarıları inceler ve onaylarsınız.

### Çözüm Merkezi (Ön Kontrol adımı)

Ön kontrol düzeltilecek bir şey bulduğunda **Çözüm Merkezi** tek bir gruplanmış konu listesi gösterir (veri değerleri, sütun eşleştirme, çıktı dosyası, çalışma kitabı uyumu, diğer kontroller, teknik sorunlar). Her konunun sade bir başlığı, konumu (sayfa, sütun, Excel satırı veya hücre) ve **tek bir ana eylemi** vardır. Geçen ve uygulanamaz kontroller ayrıntılar bölümünde toplanır; karar vermeniz gereken hiçbir şey gizlenmez.

| Eylem | Ne yapar |
|---|---|
| **Sütunu şu şekilde yorumla…** | Studio’nun sütunu nasıl okuyacağını seçersiniz: *Metin/kimlik*, *Ondalık* veya *Tarih*. Etkilenen hücrelerin önizlemesi gösterilir. Yalnızca taslak plan değişir; kaynak dosyaya dokunulmaz. |
| **Hücreleri düzelt…** | Yalnızca bu aktarım için tek tek değerleri düzeltirsiniz. Her hücrenin özgün ve önerilen değerini görür, tek bir gerekçe yazar (en az 3 karakter) ve tek bir **Düzeltmeleri uygula** düğmesine basarsınız. Düzeltmeler işlemin çalışma verisinde yaşar; **kaynak dosyaya asla yazılmaz**, onaya bağlıdır ve sonradan kaynak hücre değişirse düzeltme uygulanmaz, reddedilir. |
| **Yeni çıktı dosyası seç** | Çıktı dosyası zaten varsa farklı bir dosya adı seçersiniz. |
| **Bunun yerine yeni bir çıktı dosyasına yaz (ana çalışma kitabı GÜNCELLENMEZ)** | Yalnızca var olan çalışma kitabı güvenle güncellenemiyorsa sunulur (aşağıdaki K17 bölümü). Sadece siz tıkladığınızda uygulanır ve *Yeni çalışma kitabı oluştur* moduna geçer; ana çalışma kitabı değişmez. |
| **Eşleştirmeyi aç** / **Tutar sütunu seç** | Sorunun düzeltildiği yere götürür. |

Tutar sütunu yalnızca *önerilir* (ör. "Önerilen: TUTAR") ve ancak **Kullan** düğmesine tıkladığınızda uygulanır. Tutar sütunu yoksa Studio "Tutar sütunu seçilmedi — kayıt doğrulaması yine de gereklidir" yazar: kayıt sayıları yine mutabık edilir (`K07`), yalnızca tutar toplamları edilmez.

Tüm düzeltmeleri bitirince **Ön Kontrolü Çalıştır** düğmesine bir kez daha basın. Düzeltme veya yorum uygulamak önceki sonucu güncel değil yapar ama ön kontrolü kendiliğinden başlatmaz.

**Operatör durumları:** *Ön kontrole hazır*, *Kontrol ediliyor*, *Aktarıma hazır*, *İnceleme gerekli*, *Düzeltme gerekli*, *Güvenle aktarılamaz*, *Sonuçlar güncel değil*, *Yazılıyor*, *Doğrulanıyor*, *Doğrulanmış aktarım*, *Yazmadan önce durduruldu*, *Başarısız, geri yüklendi ve doğrulandı*, *Kurtarma gerekli*, *İptal edildi* (geri almadan sonra *Geri alma doğrulandı*).

### Bütünlük nasıl denetlenir

- **Önce beklenen çıktı.** Hiçbir şey yazılmadan önce Studio çıktının her hücresini (eşleşen sütunlar, sabitler, tip tercihleriniz ve düzeltmeler) planlar ve bu planı onayınıza bağlar.
- **Bağımsız geri okuma (`K24`).** Yazdıktan sonra Studio kaydedilen dosyayı ayrı bir okuyucuyla yeniden okur ve yazılan her hücreyi (sabitler dahil) plana göre karşılaştırır. Ayrıca satır sayısını ve sırasını, fazladan satır olmadığını, çalışma kitabında önceden var olan satırların değişmediğini ve çalışma kitabının dokunulmayan bölümlerinin aynı kaldığını denetler.
- **Otomatik geri alma.** Herhangi bir kontrol başarısız olursa hedef geri yüklenir (veya yeni dosya silinir) ve doğrulanır. Başarısız makbuz kesin hücre konumlarını (hücre, sütun, başlık, kaynak satır, beklenen ve bulunan tür) listeler ama **hücre değerlerini içermez**; yeniden başlatmadan sonra da görünür. Onay tüketilmiştir ve yeniden kullanılamaz; nedeni giderdikten sonra yeni bir ön kontrol çalıştırmanız gerekir.
- **Kayıt sayıları her zaman mutabık edilir (`K07`).** Tutar sütunu eşleşmişse tutar toplamları da ayrıca mutabık edilir.
- **Değerler nasıl saklanır.** Boş veya boş metin boş olarak saklanır. Metin olduğu gibi saklanır; formüle benzeyen metin (`=`, `+`, `-` veya `@` ile başlayan) Excel’in tırnak öneki ile metin olarak korunur ve değiştirilmez. Sayılar birebir (en kısa gidiş-dönüş biçimiyle) saklanır. 15’ten fazla anlamlı basamaklı sayılar ve 1900-03-01’den önceki tarihler Excel’de birebir tutulamaz; ön kontrol bunları metin olarak saklamayı önerir. Tarih-saat değerleri milisaniyeye kadar korunur. 1904 tarih sistemini kullanan çalışma kitapları desteklenir.

### Ekleme sırasında çalışma kitabı uyumu (`K17`)

Studio, dosyadaki özellik listesine değil, eklemenin gerçekte neyi etkileyeceğine bakar.

- **Engellenenler (güvenlik ve koruma):** güvenli olmayan veya bozuk paketler, dijital imzalar, ActiveX denetimleri, gömülü OLE nesneleri, yazma rezervasyonu parolası, korumalı hedef sayfa, hedef sayfada yenilenebilir sorgu tablosu, ekleme alanına dokunan toplam satırlı veya hesaplanmış sütunlu tablolar ve dokunan bir tablo veya filtrenin dışına düşen yazılan sütunlar.
- **Birebir korunanlar ve yazımdan sonra doğrulananlar:** grafikler, çizimler, özet tablolar (yenilenmez), adlandırılmış aralıklar (başvurular genişletilmez), açıklamalar, dış bağlantılar (asla yenilenmez), makrolar (asla çalıştırılmaz) ve korumalı olanlar dahil diğer tüm sayfalar.
- **Yeni satırlara genişletilenler:** son satırda biten tablo aralıkları ve sayfa filtre aralıkları (gizli filtre adı dahil).
- **Genişletilmeyenler:** koşullu biçimlendirme, veri doğrulama, adlandırılmış aralıklar ve özet tablo kaynakları. Excel hesaplama zinciri parçasını kaldırır ve açılışta yeniden kurar.

Çalışma kitabı güvenle güncellenemiyorsa Çözüm Merkezi yeni bir çıktı dosyasına yazmayı sunar (ana çalışma kitabı güncellenmez). Studio Excel’i kendisi sürmez; Studio’nun güvenle güncelleyemediği çalışma kitapları için Excel sürümünü kullanın. Bkz. [SUPPORTED_CAPABILITIES.md](architecture/SUPPORTED_CAPABILITIES.md) ve [KNOWN_LIMITATIONS.md](architecture/KNOWN_LIMITATIONS.md).

**Durumlar:** `PASS` geçti · `WARN` inceleme gerekli · `BLOCK` devam edilemez · `ERROR` değerlendirilemedi · `NOT_RUN` çalışmadı · `NOT_APPLICABLE` ilgili değil (gerekçesi gösterilir). Yazım sonrası aşamaya ait kontroller ön kontrolde hiçbir zaman başarısız olarak gösterilmez. Kapsam yalnızca uygulanabilir kontrolleri sayar ve onay yerine geçmez.

**Uyarılar:** her `WARN` işaretlenmeli ve kısa bir gerekçe (en az 3 karakter) yazılmalı ya da tek bir açık gerekçeyle toplu onaylanmalıdır. Yalnızca politika gereği onaylanabilir uyarılar onaylanabilir; `BLOCK`, `ERROR` ve zorunlu `NOT_RUN` çözülmelidir. Onay, o ön kontrolün kanıtına bağlıdır ve bir kez kullanılır.

### Raporlar

Her aktarım bir operatör raporu saklar: okunan, dışlanan, uygun, planlanan, yazılan ve doğrulanan satırlar; tutar sütunu başına kesin kaynak toplamları, hedefin önceki/sonraki değeri ve fark; ön kontrol durum sayıları; doğrulanan hücreler ("M hücrenin N tanesi eşleşti"); yazım sonrası kontroller; onaylanan uyarılar; çalışma verisi düzeltmeleri (özgün değer, yeni değer ve gerekçe); aşama süreleri. Başarısız aktarım raporu ayrıca başarısız aşamayı, kök nedeni, hedefin durumunu, başarısız kontrolleri ve değer içermeyen fark konumlarını ekler. TXT, CSV veya XLSX olarak dışa aktarılır.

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
- **Yükseltme ve Onarım:** Yeni sürüme geçmek veya setlerinizi ve işlem geçmişinizi kaybetmeden `.venv` ortamını onarmak için yeni paketi yeni bir klasöre açın ve o klasörden çalıştırın:
  `& '<onaylı-python.exe>' -B .\Reconcilia.txt --repair --wheelhouse '<onaylı-wheel-klasörü>' --lang tr`
  2.0.0 ile yazılmış kayıtlar yükseltmeden sonra da okunabilir ve geri alınabilir kalır.
- **Kilitli Hedef Dosya veya İzin Hatası:** Onaylamadan önce hedef `.xlsx`/`.xlsm` dosyasını kullanan Excel pencerelerini kapatın. Yazma sonrası bir kontrol başarısız olursa Studio hedefi geri alır ve doğrular (`ROLLED_BACK_VERIFIED`); başarısız makbuz kesin konumları gösterir.
- **Excel Makroları Engelleniyorsa:** Kurumsal iş istasyonları imzasız `.xlsm` dosyalarını engeller (`RT-25` imzalama bekleniyor). Makro güvenlik ilkelerini devre dışı bırakmayın; [CORPORATE_SIGNING_WORKFLOW.md](operations/CORPORATE_SIGNING_WORKFLOW.md) üzerinden IT onaylı imzalı kopya talep edin.
- **Bilinen Teknik Sınırlar:**
  - Desteklenen Python sürümleri: **CPython 3.12, 3.13 ve 3.15** (`win_amd64`).
  - Excel hassasiyet sınırı: IEEE-754 Double (15 anlamlı basamak) karşısında Studio/Oracle tam `Decimal` (sayfa başına `1.048.576` satır sınırı; OOXML `K17` ön kontrolü).
  - Yalnızca ekleme: güncelleme modunda Studio son satırın altına satır ekler; var olan satırlara araya ekleme veya yama yapmaz.
  - Yönetilen iş istasyonunda kullanıcı kabul testi (UAT) beklemededir ve yetkili bir kullanıcı tarafından yapılmalıdır.
  - İlgili belgeler: [INSTALLATION_USER.md](operations/INSTALLATION_USER.md), [KNOWN_LIMITATIONS.md](architecture/KNOWN_LIMITATIONS.md), [LICENSE_NOTICE.md](../LICENSE_NOTICE.md), [NOTICE.md](../NOTICE.md), [SECURITY.md](../SECURITY.md).
