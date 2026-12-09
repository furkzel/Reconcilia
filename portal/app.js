(function () {
  "use strict";

  var SUPPORTED_LANGS = ["tr", "en", "fr"];

  var CONTENT = {
    tr: {
      skipLink: "İçeriğe atla",
      brandSub: "Actuarial Data Operations",
      menuLabel: "Menü",
      nav: [
        ["#editions", "Sürümler"],
        ["#capabilities", "Yetenekler"],
        ["#screenshots", "Ekranlar"],
        ["#downloads", "Paketler"],
        ["#docs", "Kılavuz"],
        ["#governance", "Lisans & Güvenlik"]
      ],
      statusCandidate: "Reconcilia v2.0.1 — Kurumsal imza, lisans ve genel yayın onayı bekleniyor (publication_authorized=false).",
      statusQa: "Yerel QA Önizlemesi Aktif — Yalnızca localhost üzerinden doğrulanan .zip/.txt dosyaları etkin.",
      statusPublished: "Reconcilia v2.0.1 — Studio TXT + wheels.zip (CPython 3.12, 3.13, 3.15 x64) indirmeleri etkin.",
      pillCandidate: "! 2.0.1 · Onay Bekliyor",
      pillQa: "✓ 2.0.1 · Yerel QA Önizleme",
      pillPublished: "✓ 2.0.1 · Studio & TXT Etkin",
      heroKicker: "ÇEVRİMDIŞI AKTÜERYAL VERİ OPERASYONLARI · V2.0.1",
      heroTitle: "Çift motorlu, geri alınabilir ve denetlenebilir aktüeryal veri aktarımı.",
      heroLead:
        "Reconcilia; Excel VBA ve çevrimdışı Windows Python Studio sürümlerini ortak sözleşmeler, K01–K30 bütünlük kontrolleri, A1–A9 analitikleri ve doğrulanabilir atomik geri alma (Rollback) ile birleştirir. v2.0.1 ile sorunlar uygulama içindeki Çözüm Merkezi'nde giderilir ve yazılan her hücre önceden planlanan çıktıyla karşılaştırılır.",
      ctaDownloads: "Paketler & SHA-256",
      ctaDocs: "Kurulum Kılavuzu",
      specs: [
        ["Sürüm", "2.0.1"],
        ["Çalışma Modu", "%100 Çevrimdışı / Yerel"],
        ["Desteklenen Python", "CPython 3.12 · 3.13 · 3.15 x64"],
        ["Kontroller & Analitik", "K01–K30 · A1–A9"],
        ["Çapraz Motor Eşitliği", "Oracle == Studio == Excel"],
        ["Dağıtım Modeli", "2 ZIP Kurulum + Tek Komut"]
      ],
      editionsTitle: "İki Bağımsız Sürüm",
      editionsLead: "Kurumsal çalışma şeklinize göre Excel içi VBA eklentisini veya Python Studio masaüstü + CLI uygulamasını bağımsız olarak kullanabilirsiniz.",
      editions: [
        {
          tag: "Excel Native (VBA)",
          title: "Reconcilia Excel",
          body: "Doğrudan Microsoft Excel Desktop içinde çalışan, harici runtime gerektirmeyen .xlsm aktüeryal operasyon çalışma kitabı.",
          bullets: [
            "Tek çalışma kitabı deneyimi; yönetilen kurumlarda imzalı .xlsm (RT-25) gerekir.",
            "Excel IEEE-754 double (15 anlamlı basamak) + VBA Decimal ara toplam hassasiyeti.",
            "Hızlı set çalıştırma, K01–K30 ön kontrol ve çalışma sayfası geri alma."
          ]
        },
        {
          tag: "Offline Python Desktop + CLI",
          title: "Reconcilia Studio",
          body: "Onaylı Windows x64 CPython 3.12, 3.13 veya 3.15 ile yerel .venv içinde çalışan PySide6 masaüstü arayüzü ve headless CLI.",
          bullets: [
            "Exact Decimal hassasiyeti (1000 basamağa kadar) ve yetenek tabanlı K17 çalışma kitabı uyum denetimi.",
            "SQLite WAL günlüğü, hücre hücre K24 doğrulaması ve başarısız denetimde otomatik, doğrulanmış geri alma (ROLLED_BACK_VERIFIED).",
            "Çözüm Merkezi (sütun yorumlama, yalnızca bu aktarıma özel hücre düzeltmeleri), A1–A9 analitiği ve otomasyon CLI'ı."
          ]
        }
      ],
      compareHeaders: ["Özellik", "Reconcilia Excel (VBA)", "Reconcilia Studio (Python)"],
      compareRows: [
        ["Çalışma Ortamı", "Windows x64 + Microsoft Excel Desktop", "Windows x64 + CPython 3.12 / 3.13 / 3.15 + wheels.zip"],
        ["Arayüz", "Excel içi Görev Paneli & Kontroller / Denetim sayfaları", "PySide6 Masaüstü (5+1 sekme) & JSON destekli CLI"],
        ["Hassasiyet", "IEEE-754 Double (15 basamak) + VBA Decimal", "Python Exact Decimal (varsayılan K30 yuvarlama kontrollü)"],
        ["Geri Alma (Undo)", "Sayfa anlık yedeği + denetim kaydı", "SHA-256 doğrulamalı atomik dosya değişimi + hücre hücre K24 doğrulaması + SQLite WAL"],
        ["Makro / Kurum Politikası", "Kurumsal ortamda imzalı .xlsm zorunlu (RT-25)", "Makro gerektirmez; sistem PATH / registry değiştirmez"]
      ],
      capabilitiesTitle: "Temel Operasyonel Yetenekler",
      capabilitiesLead: "Aylık aktüeryal kapanış ve mutabakat akışları için baştan sona deterministik doğrulama.",
      capabilities: [
        {
          tag: "Set & Eşleme",
          title: "Yönlendirilmiş Set ve Filtreler",
          body: "Kaynak/hedef sütun eşlemeleri, .rset.json v2 şeması ve başlık normalizasyonuyla tekrarlanabilir aktarımlar."
        },
        {
          tag: "K01–K30",
          title: "Ön Kontrol, Çözüm Merkezi ve Formül Savunması",
          body: "Tek tıkla ön kontrol; sorunlar Çözüm Merkezi'nde konuma göre gruplanır ve her biri için tek eylem sunulur. K17 yetenek denetimi, K21 formül enjeksiyon koruması ve kilitli hedef uyarısı."
        },
        {
          tag: "Geri Alma",
          title: "Hücre Hücre Doğrulama ve Atomik Rollback",
          body: "Yazılan her hücre önceden planlanan çıktıyla karşılaştırılır; fark varsa hedef otomatik ve doğrulanarak geri yüklenir, başarısız makbuz değer içermeyen hücre konumlarını gösterir."
        },
        {
          tag: "A1–A9",
          title: "Aktüeryal Analitik Paketleri",
          body: "Hasar gelişim üçgenleri, kohort takibi, yoğunlaşma oranları ve büyük sapma ısı haritaları."
        },
        {
          tag: "Mutabakat",
          title: "Deterministik Makbuz ve Eşitlik",
          body: "Referans Oracle, Studio ve Excel motorları arasında sözleşmeli üçlü eşitlik ve JSON/metin makbuzu."
        },
        {
          tag: "Çevrimdışı",
          title: "Sıfır Telemetri, Şeffaf TXT Dağıtımı",
          body: "İnternet, bulut yüklemesi veya gizli binary yok; incelemeye açık .txt kaynak kurulum betiği."
        }
      ],
      screenshotsTitle: "Ürün Ekran Görüntüleri",
      screenshotsLead: "Tüm ekranlar yalnızca sentetik test verileriyle yerel Windows ortamında yakalanmış ve PNG meta verileri temizlenmiştir.",
      filterAll: "Tümü",
      filterExcel: "Reconcilia Excel",
      filterStudio: "Reconcilia Studio",
      screensEmpty: "Bu statik önizlemede henüz paketlenmiş ekran görüntüsü yok. GitHub Pages paket derlemesi sırasında sanitize edilmiş PNG önizlemeleri eklenir.",
      closeLabel: "Kapat",
      downloadsTitle: "Dağıtım Paketleri & SHA-256 Doğrulama",
      downloadsLead: "Düz metin kaynak arşivleri (.zip/.txt) ile ikili üçüncü taraf bağımlılık deposu (wheels.zip) güvenlik ve lisans şeffaflığı için açıkça ayrılır.",
      calloutPending:
        "Yayın Onayı Bekleniyor (publication_authorized=false): Genel GitHub Pages sitesinde indirilebilir arşivler etkin değil. Excel .xlsm imzası (RT-25) ayrıca yönetilir.",
      calloutQa:
        "Yerel QA Önizleme Modu: Aşağıdaki bağlantılar yalnızca localhost üzerindeki doğrulanmış .local/dist çıktısına işaret eder.",
      calloutPublished:
        "Yetkili Studio İkili Wheelhouse + TXT İndirmeleri Etkin (2.0.1): Reconcilia kaynak kodunu içeren TXT arşivleri (All Rights Reserved — değerlendirme amaçlı) ile MIT/BSD/LGPL-3.0-only açık kaynak wheel paketlerini içeren wheels.zip ayrı olarak indirilir. Yönetilen Excel ortamları için kurumsal imzalı .xlsm (RT-25) ayrıdır.",
      summaryPythonLabel: "Desteklenen Python (win_amd64)",
      summaryPythonVal: "CPython 3.12 · 3.13 · 3.15 x64",
      summaryTotalLabel: "Studio Toplam İndirme (TXT + wheels.zip)",
      summaryPackagesLabel: "Dağıtım Modeli",
      summaryPackagesVal: "2 ZIP (reconcilia.zip + wheels.zip)",
      pkgTagTxt: "Düz Metin Kaynak (TXT)",
      pkgTagWheel: "İkili Wheelhouse (MIT / BSD / LGPL-3.0)",
      pkgTagMeta: "Bütünlük & Sürüm Notu",
      pkgDescMap: {
        excel: "Excel VBA kaynak modülleri ve kurulum belgeleri (ikili .xlsm ayrıca RT-25 imzası gerektirir).",
        studio: "Reconcilia Studio Python kaynak kodu ve Reconcilia.txt çevrimdışı kurulum başlatıcısı (sıfır ikili).",
        wheels: "CPython 3.12, 3.13 ve 3.15 x64 için 8 adet SHA-256 kilitli çalışma zamanı wheel dosyası + LGPL-3.0/MIT/BSD lisans metinleri.",
        sums: "Tüm 2.0.1 dağıtım paketlerinin doğrulanmış SHA-256 özet listesi.",
        changelog: "2.0.1 ve önceki sürümler için değişiklik kaydı."
      },
      install2ZipTitle: "PowerShell — 2 ZIP Studio Kurulumu (İnternetsiz)",
      install2ZipCmd:
        "$root = \"$HOME\\Work\"\nGet-FileHash \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\", \"$root\\wheels.zip\" -Algorithm SHA256\nExpand-Archive -LiteralPath \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\" -DestinationPath \"$root\\Reconcilia\"\nExpand-Archive -LiteralPath \"$root\\wheels.zip\" -DestinationPath \"$root\\wheels\"\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --check --wheelhouse \"$root\\wheels\" --lang tr\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --wheelhouse \"$root\\wheels\" --lang tr",
      dailyRunTitle: "PowerShell — Kurulum Sonrası Günlük Başlatma (--wheelhouse gerekmez)",
      dailyRunCmd: "python -B \"$HOME\\Work\\Reconcilia\\Reconcilia.txt\" --lang tr",
      copyHash: "SHA-256 Kopyala",
      copied: "Kopyalandı",
      copyCmd: "Komutu Kopyala",
      pendingBadge: "! Dağıtım onayı bekleniyor",
      downloadBtn: "Paketi İndir",
      bytesSuffix: "bayt",
      hashVerifyTitle: "PowerShell SHA-256 Doğrulama Komutu",
      docsTitle: "Kullanıcı Dokümantasyonu",
      docsLead: "Kurulum önkoşulları, ilk sentetik doğrulama adımı ve bilinen sınırlar tek yerde özetlenmiştir.",
      docTabs: [
        {
          id: "install",
          label: "Kurulum & Önkoşullar",
          cards: [
            {
              title: "Önkoşullar & Güvenlik Sınırları",
              body: "Windows 10/11 x64 üzerinde çalışır. Reconcilia Excel için VBA etkin Excel Desktop; Studio için CPython 3.12, 3.13 veya 3.15 (win_amd64) ile birlikte verilen wheels.zip deposu gerekir. Python 3.14 desteklenmez. Asla makro güvenliğini kapatmayın veya toplu Unblock-File uygulamayın."
            },
            {
              title: "Kaldırma & Onarım (Repair)",
              body: "Studio yalnızca yerel uygulama verisindeki .venv/, workspace/ ve install-logs/ dizinlerini kullanır; global PATH veya kayıt defterine dokunmaz. --repair --wheelhouse ... komutu workspace/ verilerinizi ve geçmişinizi koruyarak ortamı yeniler."
            }
          ],
          cmdLabel: "PowerShell — Studio 2 ZIP Kurulumu, Günlük Başlatma ve Onarım",
          cmd: "# 1) İndirilen iki arşivi açın (reconcilia.zip / Reconcilia-Studio-2.0.1-TXT.zip + wheels.zip)\n$root = \"$HOME\\Work\"\nGet-FileHash \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\", \"$root\\wheels.zip\" -Algorithm SHA256\nExpand-Archive -LiteralPath \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\" -DestinationPath \"$root\\Reconcilia\"\nExpand-Archive -LiteralPath \"$root\\wheels.zip\" -DestinationPath \"$root\\wheels\"\n\n# 2) Ön kontrol ve çevrimdışı ilk kurulum\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --check --wheelhouse \"$root\\wheels\" --lang tr\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --wheelhouse \"$root\\wheels\" --lang tr\n\n# 3) Kurulum sonrası günlük başlatma (--wheelhouse gerekmez) veya workspace koruyarak onarım\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --lang tr\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --repair --wheelhouse \"$root\\wheels\" --lang tr"
        },
        {
          id: "workflow",
          label: "Sentetik İlk Çalıştırma",
          cards: [
            {
              title: "4 Adımda İlk Doğrulama",
              body: "1) Dosyalar ve sayfalar: sentetik dosyaları seçin (gerçek müşteri/sigortalı verisi kullanmayın) ve modu seçin: \"Yeni çalışma kitabı oluştur\" (hiçbir dosyanın üzerine yazmaz) veya \"Var olan sayfaya satır ekle\" (doğrulanmış yedek, geri alma). 2) Eşleştirme. 3) Ön Kontrolü Çalıştır (açık tıklama, değişen plan başına bir kez). 4) Onayla ve Aktar; makbuzu inceleyin, gerekirse Geri Al ile hedefin ilk durumuna döndüğünü teyit edin."
            },
            {
              title: "Headless CLI Kısa Yolu",
              body: "Tekrarlayan denetimli işler için sanal ortam aktifken reconcilia-studio --json preflight / transfer / rollback komutları kullanılabilir."
            },
            {
              title: "Çözüm Merkezi Özeti",
              body: "Ön kontrol tek bir gruplanmış konu listesi gösterir; her konu için bir eylem vardır: \"Sütunu şu şekilde yorumla…\" (Metin/kimlik, Ondalık, Tarih), \"Hücreleri düzelt…\" (gerekçe, özgün ve önerilen değer, tek \"Düzeltmeleri uygula\"; kaynak dosyaya asla yazılmaz, onaya bağlıdır; kaynak hücre değişirse reddedilir), \"Yeni çıktı dosyası seç\" ve çalışma kitabı güvenle güncellenemiyorsa \"Bunun yerine yeni bir çıktı dosyasına yaz (ana çalışma kitabı GÜNCELLENMEZ)\". Tutar sütunu önerilir, ancak yalnızca Kullan'a tıkladığınızda uygulanır. Tüm düzeltmelerden sonra ön kontrolü bir kez yeniden çalıştırın."
            }
          ],
          cmdLabel: "PowerShell — Sentetik Fixture ve CLI Doğrulama",
          cmd: ".\\.venv\\Scripts\\python.exe -B -m reconcilia_studio --json preflight --set .\\workspace\\sample.rset.json\n.\\.venv\\Scripts\\python.exe -B -m reconcilia_studio --json rollback <transaction_id>"
        },
        {
          id: "trouble",
          label: "Sorun Giderme & Sınırlar",
          cards: [
            {
              title: "Sık Karşılaşılan Durumlar",
              body: "Hedef dosya Excel'de açıksa aktarım kilidi uyarısı verilir; pencereyi kapatıp tekrar deneyin. SQLite WAL veritabanı için workspace/ klasörünü ağ (SMB) veya OneDrive yerine yerel diskte tutun. Excel makroları engelleniyorsa kurumsal imzalı .xlsm için IT'ye başvurun."
            },
            {
              title: "Bilinen Teknik Sınırlar",
              body: "Sayfa başına Excel sınırı 1.048.576 satırdır. Excel hesapları 15 anlamlı basamak (IEEE-754 Double) kullanırken Studio/Oracle tam Decimal kullanır; 15'ten fazla basamaklı değerler ve 1900-03-01 öncesi tarihler metin olarak saklanmalıdır. Güncelleme modu yalnızca son satırın altına ekler; koşullu biçimlendirme, veri doğrulama, adlandırılmış aralıklar ve özet tablo kaynakları yeni satırlara genişletilmez ve Excel hesaplama zincirini açılışta yeniden kurar. Studio'ya Excel COM yazıcısı eklenmedi: güvenle güncellenemeyen çalışma kitapları için Excel sürümünü kullanın. Yönetilen iş istasyonunda kullanıcı kabul testi (UAT) beklemededir ve yetkili bir kullanıcı tarafından yapılmalıdır. RT-25 Excel kod imzalama ve kurumsal LGPL-3.0 hukuk incelemesi açık maddelerdir."
            }
          ],
          cmdLabel: "PowerShell — SHA-256 Hızlı Kontrol",
          cmd: "Get-FileHash .\\Reconcilia-Excel-2.0.1-TXT.zip, .\\Reconcilia-Studio-2.0.1-TXT.zip, .\\wheels.zip -Algorithm SHA256\nGet-Content .\\SHA256SUMS.txt"
        }
      ],
      govTitle: "Sürüm Notları, Lisans ve Güvenlik",
      govLead: "v2.0.1 durumu, hak sahipliği bildirimi ve üçüncü taraf bileşen envanteri.",
      govCards: [
        {
          title: "Sürüm 2.0.1 & Lisans Durumu",
          body: "v2.0.1: uygulama içi Çözüm Merkezi, hücre hücre K24 doğrulaması ve yetenek tabanlı K17 çalışma kitabı uyumu. CPython 3.12/3.13/3.15 uyumluluğu ve kendi içinde eksiksiz LGPL/MIT/BSD lisans belgeli wheels.zip içerir. İlk-taraf Reconcilia kaynak kodu 'All Rights Reserved' değerlendirme izni altındadır; yönetilen Excel .xlsm için RT-25 imzalama beklenmektedir."
        },
        {
          title: "Çevrimdışı Güvenlik Taahhüdü",
          body: "Reconcilia hiçbir çalışma anında ağ bağlantısı açmaz, analitik/telemetri göndermez ve kimlik bilgisi saklamaz. Statik web sitesi de aynı şekilde sıfır izleme ve sıfır harici CDN ilkesiyle çalışır."
        }
      ],
      licenseHeaders: ["Bileşen", "Kapsam", "Lisans", "Durum"],
      licenseRows: [
        ["Reconcilia (Excel & Studio)", "Ana uygulama ve şemalar", "All Rights Reserved", "TXT değerlendirme indirmeleri yetkili; genel lisans bekleniyor"],
        ["polars, fastexcel, openpyxl, et-xmlfile", "Studio veri motoru", "MIT", "NOTICE.md içinde atıflı"],
        ["XlsxWriter", "Excel dışa aktarım", "BSD-2-Clause", "NOTICE.md içinde atıflı"],
        ["PySide6-Essentials, shiboken6", "Studio masaüstü UI (Qt)", "LGPL-3.0-only", "wheels.zip içinde LGPL/GPL + kaynak teklifi dahil; kurum politikası onayı önerilir"]
      ],
      footerNote: "Reconcilia v2.0.1 · Tamamen Çevrimdışı · Yalnızca Sentetik Önizleme"
    },
    en: {
      skipLink: "Skip to content",
      brandSub: "Actuarial Data Operations",
      menuLabel: "Menu",
      nav: [
        ["#editions", "Editions"],
        ["#capabilities", "Capabilities"],
        ["#screenshots", "Screenshots"],
        ["#downloads", "Packages"],
        ["#docs", "Documentation"],
        ["#governance", "Governance"]
      ],
      statusCandidate: "Reconcilia v2.0.1 — Corporate signing, licensing, and public release approval pending (publication_authorized=false).",
      statusQa: "Local QA Preview Active — Verified .zip/.txt artifacts enabled strictly over localhost.",
      statusPublished: "Reconcilia v2.0.1 — Authorized Studio TXT + wheels.zip (CPython 3.12, 3.13, 3.15 x64) downloads active.",
      pillCandidate: "! 2.0.1 · Approval Pending",
      pillQa: "✓ 2.0.1 · Local QA Preview",
      pillPublished: "✓ 2.0.1 · Studio & TXT Active",
      heroKicker: "OFFLINE ACTUARIAL DATA OPERATIONS · V2.0.1",
      heroTitle: "Dual-engine, reversible, and auditable actuarial spreadsheet operations.",
      heroLead:
        "Reconcilia pairs native Excel VBA with an offline Windows Python Studio app under shared data contracts, K01–K30 integrity checks, A1–A9 analytics, and verified atomic rollback. v2.0.1 adds an in-app Resolution Center and cell-by-cell verification of every written cell.",
      ctaDownloads: "Packages & Checksums",
      ctaDocs: "Installation Guide",
      specs: [
        ["Version", "2.0.1"],
        ["Execution Mode", "100% Offline / Local"],
        ["Supported Python", "CPython 3.12 · 3.13 · 3.15 x64"],
        ["Controls & Analytics", "K01–K30 · A1–A9"],
        ["Cross-Engine Parity", "Oracle == Studio == Excel"],
        ["Install Experience", "2 ZIPs + 1 PowerShell Command"]
      ],
      editionsTitle: "Two Independent Editions",
      editionsLead: "Deploy Reconcilia Excel inside Microsoft Excel Desktop or run Reconcilia Studio with approved CPython—neither edition requires the other.",
      editions: [
        {
          tag: "Excel Native (VBA)",
          title: "Reconcilia Excel",
          body: "Native .xlsm actuarial task pane running inside Microsoft Excel Desktop with no external runtime.",
          bullets: [
            "Self-contained workbook; managed corporate workstations require signed .xlsm (RT-25).",
            "Excel IEEE-754 double (15 significant digits) with VBA Decimal staging.",
            "Set execution, K01–K30 preflight checks, and worksheet-level Undo."
          ]
        },
        {
          tag: "Offline Python Desktop + CLI",
          title: "Reconcilia Studio",
          body: "Local PySide6 desktop GUI and headless CLI running in an isolated .venv on approved Windows x64 CPython 3.12, 3.13, or 3.15.",
          bullets: [
            "Exact Decimal precision (up to 1000 digits) with a capability-based K17 workbook compatibility check.",
            "SQLite WAL journal, cell-by-cell K24 verification and automatic verified rollback on a failed check (ROLLED_BACK_VERIFIED).",
            "Resolution Center (column interpretation, transaction-local cell corrections), A1–A9 analytics, and automation CLI."
          ]
        }
      ],
      compareHeaders: ["Attribute", "Reconcilia Excel (VBA)", "Reconcilia Studio (Python)"],
      compareRows: [
        ["Runtime", "Windows x64 + Microsoft Excel Desktop", "Windows x64 + CPython 3.12 / 3.13 / 3.15 + wheels.zip"],
        ["Interface", "In-Excel Task Pane + Controls/Audit sheets", "PySide6 Desktop (5+1 tabs) + JSON-capable CLI"],
        ["Numeric Model", "IEEE-754 Double (15 digits) + VBA Decimal", "Python Exact Decimal (contract-governed rounding)"],
        ["Rollback Safety", "Sheet snapshot backup + audit log", "Atomic file replace + SHA-256 pre/post verify + cell-by-cell K24 verification + SQLite WAL"],
        ["Enterprise Policy", "Requires corporate code signing (RT-25)", "No VBA macros; zero global PATH or registry edits"]
      ],
      capabilitiesTitle: "Core Operational Capabilities",
      capabilitiesLead: "Built for repeatable monthly reserving, bordereaux validation, and deterministic reconciliation.",
      capabilities: [
        {
          tag: "Sets & Mapping",
          title: "Structured Mapping & Filters",
          body: "Versioned .rset.json v2 definitions with header normalization and conditional row filtering."
        },
        {
          tag: "K01–K30",
          title: "Preflight, Resolution Center & Formula Defense",
          body: "One-click preflight; issues are grouped by location with one action each in the Resolution Center. Capability-based K17 checks, K21 formula-injection neutralization, and lock detection before write."
        },
        {
          tag: "Rollback",
          title: "Cell-by-Cell Verification & Atomic Recovery",
          body: "Every written cell is compared with the output planned before writing; any difference restores the target automatically and verifiably, and the failed receipt lists exact cell locations without values."
        },
        {
          tag: "A1–A9",
          title: "Actuarial Analytics Views",
          body: "Development triangles, cohort tables, concentration checks, and variance heatmaps."
        },
        {
          tag: "Parity",
          title: "Receipts & Oracle Verification",
          body: "Deterministic receipts backed by automated Oracle == Studio == Excel contract tests."
        },
        {
          tag: "Offline",
          title: "Zero Telemetry & Auditable TXT",
          body: "No cloud upload, accounts, or hidden executables; inspectable plain-text installer workflow."
        }
      ],
      screenshotsTitle: "Product Screenshots",
      screenshotsLead: "Captured locally on Windows using synthetic fixtures only, with non-essential PNG metadata stripped.",
      filterAll: "All",
      filterExcel: "Reconcilia Excel",
      filterStudio: "Reconcilia Studio",
      screensEmpty: "No bundled preview screenshots are present in this static checkout. Sanitized PNG previews are attached during the Pages site build.",
      closeLabel: "Close",
      downloadsTitle: "v2.0.1 Release Packages & SHA-256",
      downloadsLead: "Plain-text Reconcilia source archives (.zip/.txt) and the binary third-party wheelhouse (wheels.zip) are kept explicitly separate for security and license clarity.",
      calloutPending:
        "Publication Pending Approval (publication_authorized=false): Public GitHub Pages does not serve downloadable archives yet. Excel .xlsm signing (RT-25) remains separate.",
      calloutQa:
        "Local QA Preview Mode: Download links below resolve exclusively to verified local .local/dist artifacts over localhost.",
      calloutPublished:
        "Authorized Studio Binary Wheelhouse + TXT Downloads Active (2.0.1): Download Reconcilia Studio source (plain-text .zip, All Rights Reserved — evaluation only) plus wheels.zip (8 hash-locked MIT/BSD/LGPL-3.0-only wheels + full compliance texts). Managed Excel deployments still require an IT-signed .xlsm (RT-25).",
      summaryPythonLabel: "Supported Python (win_amd64)",
      summaryPythonVal: "CPython 3.12 · 3.13 · 3.15 x64",
      summaryTotalLabel: "Studio Total Download (TXT + wheels.zip)",
      summaryPackagesLabel: "Install Workflow",
      summaryPackagesVal: "2 ZIPs (reconcilia.zip + wheels.zip)",
      pkgTagTxt: "Plain-Text Source (TXT)",
      pkgTagWheel: "Binary Wheelhouse (MIT / BSD / LGPL-3.0)",
      pkgTagMeta: "Integrity & Release Notes",
      pkgDescMap: {
        excel: "Excel VBA source modules and setup docs (compiled .xlsm binary requires separate RT-25 signing).",
        studio: "Reconcilia Studio Python source and Reconcilia.txt offline installer (zero binary wheels inside).",
        wheels: "All 8 SHA-256 hash-locked runtime wheels for CPython 3.12, 3.13, and 3.15 x64 plus LGPL-3.0/GPL-3.0/MIT/BSD notices.",
        sums: "Verified SHA-256 checksums for every 2.0.1 archive and document.",
        changelog: "Release notes for 2.0.1 and prior candidates."
      },
      install2ZipTitle: "PowerShell — 2-ZIP Offline Studio Install (CPython 3.12, 3.13, 3.15 x64)",
      install2ZipCmd:
        "$root = \"$HOME\\Work\"\nGet-FileHash \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\", \"$root\\wheels.zip\" -Algorithm SHA256\nExpand-Archive -LiteralPath \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\" -DestinationPath \"$root\\Reconcilia\"\nExpand-Archive -LiteralPath \"$root\\wheels.zip\" -DestinationPath \"$root\\wheels\"\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --check --wheelhouse \"$root\\wheels\" --lang en\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --wheelhouse \"$root\\wheels\" --lang en",
      dailyRunTitle: "PowerShell — Daily Launch After Install (No --wheelhouse needed)",
      dailyRunCmd: "python -B \"$HOME\\Work\\Reconcilia\\Reconcilia.txt\" --lang en",
      copyHash: "Copy SHA-256",
      copied: "Copied",
      copyCmd: "Copy Command",
      pendingBadge: "! Pending release approval",
      downloadBtn: "Download Package",
      bytesSuffix: "bytes",
      hashVerifyTitle: "PowerShell SHA-256 Verification Command",
      docsTitle: "User Documentation",
      docsLead: "Installation prerequisites, synthetic verification workflow, repair, and known boundaries.",
      docTabs: [
        {
          id: "install",
          label: "Install & Prerequisites",
          cards: [
            {
              title: "Prerequisites & Security Boundary",
              body: "Targets Windows 10/11 x64. Excel edition needs VBA-enabled Excel Desktop; Studio needs approved CPython 3.12, 3.13, or 3.15 (win_amd64) paired with wheels.zip. Python 3.14 is unsupported. Never disable global macro security or bypass Mark-of-the-Web."
            },
            {
              title: "Repair & Clean Removal",
              body: "Studio stores .venv/, workspace/, and install-logs/ strictly inside its local installation root with zero global PATH or registry edits. Run --repair --wheelhouse ... to rebuild .venv while keeping sets and history intact."
            }
          ],
          cmdLabel: "PowerShell — 2-ZIP Offline Install, Daily Launch & Repair",
          cmd: "$root = \"$HOME\\Work\"\nGet-FileHash \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\", \"$root\\wheels.zip\" -Algorithm SHA256\nExpand-Archive -LiteralPath \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\" -DestinationPath \"$root\\Reconcilia\"\nExpand-Archive -LiteralPath \"$root\\wheels.zip\" -DestinationPath \"$root\\wheels\"\n\n# 1) Pre-flight check and initial offline setup\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --check --wheelhouse \"$root\\wheels\" --lang en\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --wheelhouse \"$root\\wheels\" --lang en\n\n# 2) Daily launch (--wheelhouse not needed) or repair preserving workspace\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --lang en\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --repair --wheelhouse \"$root\\wheels\" --lang en"
        },
        {
          id: "workflow",
          label: "Synthetic Workflow",
          cards: [
            {
              title: "4-Step First Verification",
              body: "1) Files & sheets: choose synthetic workbooks (never real customer records) and a mode: \"Create new workbook\" (never overwrites a file) or \"Append to existing sheet\" (verified backup, undo available). 2) Mapping. 3) Run Preflight (an explicit click, once per changed plan). 4) Approve & Transfer, inspect the receipt, and run Undo if you want to confirm the target returns to its starting state."
            },
            {
              title: "Headless CLI Execution",
              body: "Run scripted preflight, transfer, analytics, and rollback steps via python -B -m reconcilia_studio --json from the installed .venv."
            },
            {
              title: "Resolution Center Summary",
              body: "Preflight shows one grouped issue list with one action per issue: \"Interpret column as…\" (Text/identifier, Decimal, Date), \"Correct cells…\" (reason, original vs proposed value, a single \"Apply corrections\"; never written to the source file, bound to the approval, rejected if the source cell changes), \"Choose a new output file\", and, when a workbook cannot be updated safely, \"Write to a new output file instead (master NOT updated)\". The amount column is suggested and applied only when you click Use. After all corrections, run preflight once more."
            }
          ],
          cmdLabel: "PowerShell — CLI Preflight & Rollback",
          cmd: ".\\.venv\\Scripts\\python.exe -B -m reconcilia_studio --json preflight --set .\\workspace\\sample.rset.json\n.\\.venv\\Scripts\\python.exe -B -m reconcilia_studio --json rollback <transaction_id>"
        },
        {
          id: "trouble",
          label: "Troubleshooting & Limits",
          cards: [
            {
              title: "Common Operational Fixes",
              body: "Close target workbooks open in Excel before committing writes. Keep Studio's workspace/ SQLite WAL file on a local drive rather than SMB shares or OneDrive. Request an IT-signed .xlsm if Excel blocks unsigned VBA."
            },
            {
              title: "Known Technical Boundaries",
              body: "Maximum 1,048,576 rows per Excel worksheet. Excel uses 15-digit IEEE-754 double while Studio/Oracle use exact Decimal. Supported Python versions: CPython 3.12, 3.13, and 3.15 (win_amd64). Values with more than 15 significant digits and dates before 1900-03-01 must be stored as text. Update mode only appends below the last row; conditional formatting, data validation, defined names and pivot sources are not extended to new rows, and Excel rebuilds the calculation chain on open. No Excel COM writer was added to Studio: use the Excel edition for workbooks Studio cannot update safely. Managed-workstation user acceptance testing (UAT) is pending and must be run by an authorized user. RT-25 signing and internal corporate LGPL policy review remain separate gates."
            }
          ],
          cmdLabel: "PowerShell — Verify Release Archives",
          cmd: "Get-FileHash .\\Reconcilia-Excel-2.0.1-TXT.zip, .\\Reconcilia-Studio-2.0.1-TXT.zip, .\\wheels.zip -Algorithm SHA256\nGet-Content .\\SHA256SUMS.txt"
        }
      ],
      govTitle: "Release Notes, Legal & Security",
      govLead: "Release status for v2.0.1, copyright governance, and third-party dependency inventory.",
      govCards: [
        {
          title: "2.0.1 Highlights & Licensing",
          body: "v2.0.1: in-app Resolution Center, cell-by-cell K24 verification and capability-based K17 workbook compatibility. Verified support covers CPython 3.12, 3.13, and 3.15 x64 using a self-contained wheels.zip bundled with verbatim LGPL-3.0, GPL-3.0, MIT, BSD-2-Clause, and Corresponding Source offer notices. First-party code carries All Rights Reserved evaluation terms; RT-25 Excel signing remains separate."
        },
        {
          title: "Offline Security Guarantee",
          body: "Neither desktop edition performs network I/O, uploads telemetry, or stores external credentials. This static portal likewise operates without cookies, analytics trackers, or third-party CDNs."
        }
      ],
      licenseHeaders: ["Component", "Role", "License", "Status"],
      licenseRows: [
        ["Reconcilia (Excel & Studio)", "Core engines, schemas & UI", "All Rights Reserved", "TXT evaluation downloads authorized; general license pending"],
        ["polars, fastexcel, openpyxl, et-xmlfile", "Studio data pipeline", "MIT", "Attributed in NOTICE.md"],
        ["XlsxWriter", "Workbook writer", "BSD-2-Clause", "Attributed in NOTICE.md"],
        ["PySide6-Essentials, shiboken6", "Studio desktop UI (Qt)", "LGPL-3.0-only", "LGPL/GPL texts + source offer bundled in wheels.zip; corporate legal check optional"]
      ],
      footerNote: "Reconcilia v2.0.1 · 100% Offline · Synthetic Previews Only"
    },
    fr: {
      skipLink: "Aller au contenu",
      brandSub: "Actuarial Data Operations",
      menuLabel: "Menu",
      nav: [
        ["#editions", "Éditions"],
        ["#capabilities", "Capacités"],
        ["#screenshots", "Aperçus"],
        ["#downloads", "Paquets"],
        ["#docs", "Documentation"],
        ["#governance", "Gouvernance"]
      ],
      statusCandidate: "Reconcilia v2.0.1 — Signature d’entreprise, licence et autorisation de publication en attente (publication_authorized=false).",
      statusQa: "Aperçu QA local actif — Archives .zip/.txt vérifiées disponibles uniquement via localhost.",
      statusPublished: "Reconcilia v2.0.1 — Studio TXT + wheels.zip (CPython 3.12, 3.13, 3.15 x64) autorisés.",
      pillCandidate: "! 2.0.1 · En attente",
      pillQa: "✓ 2.0.1 · Aperçu QA local",
      pillPublished: "✓ 2.0.1 · Studio & TXT Actifs",
      heroKicker: "OPÉRATIONS ACTUARIELLES HORS LIGNE · V2.0.1",
      heroTitle: "Transferts de données actuarielles réversibles, auditables et double moteur.",
      heroLead:
        "Reconcilia réunit Excel VBA natif et Reconcilia Studio hors ligne sous des contrats communs, contrôles d’intégrité K01–K30, analyses A1–A9 et retour arrière atomique vérifié. La v2.0.1 ajoute un centre de résolution intégré et la vérification cellule par cellule de chaque cellule écrite.",
      ctaDownloads: "Paquets & SHA-256",
      ctaDocs: "Guide d’installation",
      specs: [
        ["Version", "2.0.1"],
        ["Exécution", "100 % Hors ligne / Local"],
        ["Python supportés", "CPython 3.12 · 3.13 · 3.15 x64"],
        ["Contrôles & Analyses", "K01–K30 · A1–A9"],
        ["Parité inter-moteurs", "Oracle == Studio == Excel"],
        ["Installation", "2 ZIP + 1 commande PowerShell"]
      ],
      editionsTitle: "Deux Éditions Indépendantes",
      editionsLead: "Utilisez Reconcilia Excel dans Microsoft Excel Desktop ou Reconcilia Studio avec CPython approuvé—chacune fonctionne de manière autonome.",
      editions: [
        {
          tag: "Excel Natif (VBA)",
          title: "Reconcilia Excel",
          body: "Classeur .xlsm avec volet applicatif VBA exécuté directement dans Microsoft Excel Desktop sans runtime externe.",
          bullets: [
            "Classeur autonome ; les postes d’entreprise exigent un .xlsm signé (RT-25).",
            "Précision IEEE-754 double (15 chiffres) avec mise en forme VBA Decimal.",
            "Exécution de lots, pré-contrôles K01–K30 et annulation au niveau feuille."
          ]
        },
        {
          tag: "Python Desktop + CLI hors ligne",
          title: "Reconcilia Studio",
          body: "Interface PySide6 et CLI exécutées dans un .venv local isolé sous CPython 3.12, 3.13 ou 3.15 (Windows x64).",
          bullets: [
            "Précision Decimal exacte (jusqu’à 1000 chiffres) et contrôle K17 de compatibilité des classeurs fondé sur les capacités.",
            "Journal SQLite WAL, vérification K24 cellule par cellule et restauration automatique vérifiée en cas d’échec (ROLLED_BACK_VERIFIED).",
            "Centre de résolution (interprétation de colonne, corrections de cellules propres au transfert), analyses A1–A9 et automatisation CLI."
          ]
        }
      ],
      compareHeaders: ["Critère", "Reconcilia Excel (VBA)", "Reconcilia Studio (Python)"],
      compareRows: [
        ["Environnement", "Windows x64 + Microsoft Excel Desktop", "Windows x64 + CPython 3.12 / 3.13 / 3.15 + wheels.zip"],
        ["Interface", "Volet Excel + onglets Contrôles/Audit", "PySide6 Desktop (5+1 onglets) + CLI JSON"],
        ["Calcul numérique", "IEEE-754 Double (15 chiffres) + VBA Decimal", "Python Decimal exact (arrondis encadrés par contrat)"],
        ["Annulation (Rollback)", "Sauvegarde instantanée + journal d’audit", "Remplacement atomique + contrôle SHA-256 + vérification K24 cellule par cellule + SQLite WAL"],
        ["Politique IT", "Signature de code requise (RT-25)", "Aucune macro VBA ; aucune écriture PATH ou registre"]
      ],
      capabilitiesTitle: "Capacités Clés",
      capabilitiesLead: "Conçu pour les clôtures actuarielles mensuelles reproductibles et la réconciliation déterministe.",
      capabilities: [
        {
          tag: "Lots & Mappage",
          title: "Mappage structuré et filtres",
          body: "Définitions .rset.json v2 avec normalisation d’en-têtes et filtrage conditionnel."
        },
        {
          tag: "K01–K30",
          title: "Pré-contrôle, centre de résolution et défense formules",
          body: "Pré-contrôle en un clic ; les problèmes sont regroupés par emplacement avec une action chacun dans le centre de résolution. Contrôle K17 fondé sur les capacités, protection K21 contre l’injection de formules et détection de verrou."
        },
        {
          tag: "Rollback",
          title: "Vérification cellule par cellule et restauration atomique",
          body: "Chaque cellule écrite est comparée à la sortie planifiée avant l’écriture ; au moindre écart, la cible est restaurée automatiquement et de façon vérifiée, et le reçu d’échec liste les emplacements exacts sans valeurs."
        },
        {
          tag: "A1–A9",
          title: "Analyses actuarielles",
          body: "Triangles de développement, cohortes, indices de concentration et cartes thermiques d’écarts."
        },
        {
          tag: "Parité",
          title: "Reçus déterministes & Oracle",
          body: "Reçus horodatés et tests automatisés garantissant Oracle == Studio == Excel."
        },
        {
          tag: "Hors ligne",
          title: "Zéro télémétrie & installation TXT",
          body: "Aucune connexion externe ni binaire opaque ; script d’installation .txt inspectable."
        }
      ],
      screenshotsTitle: "Aperçus du Produit",
      screenshotsLead: "Captures réalisées localement sur Windows à partir de jeux synthétiques uniquement, sans métadonnées PNG.",
      filterAll: "Tout",
      filterExcel: "Reconcilia Excel",
      filterStudio: "Reconcilia Studio",
      screensEmpty: "Aucune capture intégrée dans cette copie brute. Les aperçus PNG nettoyés sont joints lors de la génération GitHub Pages.",
      closeLabel: "Fermer",
      downloadsTitle: "Paquets v2.0.1 & Empreintes SHA-256",
      downloadsLead: "Les archives source texte (.zip/.txt) et le dépôt binaire tiers (wheels.zip) restent séparés pour la transparence des licences et la sécurité.",
      calloutPending:
        "Publication en attente d’approbation (publication_authorized=false) : Aucun téléchargement n’est encore servi publiquement. La signature Excel (.xlsm, RT-25) reste séparée.",
      calloutQa:
        "Mode Aperçu QA local : Les liens ci-dessous pointent uniquement vers les paquets vérifiés dans .local/dist via localhost.",
      calloutPublished:
        "Téléchargements Studio TXT + wheels.zip d’évaluation autorisés (2.0.1) : L’archive texte Studio (All Rights Reserved — évaluation) et le dépôt binaire wheels.zip (8 roues verrouillées SHA-256 sous MIT/BSD/LGPL-3.0-only + licences complètes) sont servis avec empreintes vérifiées. Les postes Excel gérés requièrent toujours un .xlsm signé (RT-25).",
      summaryPythonLabel: "Python pris en charge (win_amd64)",
      summaryPythonVal: "CPython 3.12 · 3.13 · 3.15 x64",
      summaryTotalLabel: "Taille totale Studio (TXT + wheels.zip)",
      summaryPackagesLabel: "Modèle d’installation",
      summaryPackagesVal: "2 ZIP (reconcilia.zip + wheels.zip)",
      pkgTagTxt: "Source texte (TXT)",
      pkgTagWheel: "Wheelhouse binaire (MIT / BSD / LGPL-3.0)",
      pkgTagMeta: "Intégrité & Notes",
      pkgDescMap: {
        excel: "Modules source Excel VBA et guides (le classeur binaire .xlsm requiert la signature RT-25 séparément).",
        studio: "Code source Python de Reconcilia Studio et lanceur hors ligne Reconcilia.txt (zéro binaire).",
        wheels: "8 paquets .whl verrouillés SHA-256 pour CPython 3.12, 3.13 et 3.15 x64 avec textes LGPL-3.0/GPL-3.0/MIT/BSD.",
        sums: "Empreintes SHA-256 vérifiées pour chaque archive 2.0.1.",
        changelog: "Journal des modifications pour 2.0.1 et versions candidates précédentes."
      },
      install2ZipTitle: "PowerShell — Installation hors ligne en 2 ZIP (CPython 3.12, 3.13, 3.15 x64)",
      install2ZipCmd:
        "$root = \"$HOME\\Work\"\nGet-FileHash \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\", \"$root\\wheels.zip\" -Algorithm SHA256\nExpand-Archive -LiteralPath \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\" -DestinationPath \"$root\\Reconcilia\"\nExpand-Archive -LiteralPath \"$root\\wheels.zip\" -DestinationPath \"$root\\wheels\"\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --check --wheelhouse \"$root\\wheels\" --lang fr\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --wheelhouse \"$root\\wheels\" --lang fr",
      dailyRunTitle: "PowerShell — Lancement quotidien après installation (sans --wheelhouse)",
      dailyRunCmd: "python -B \"$HOME\\Work\\Reconcilia\\Reconcilia.txt\" --lang fr",
      copyHash: "Copier SHA-256",
      copied: "Copié",
      copyCmd: "Copier la commande",
      pendingBadge: "! Approbation requise",
      downloadBtn: "Télécharger",
      bytesSuffix: "octets",
      hashVerifyTitle: "Commande PowerShell de vérification SHA-256",
      docsTitle: "Documentation Utilisateur",
      docsLead: "Prérequis d’installation, premier essai synthétique, réparation et limites connues.",
      docTabs: [
        {
          id: "install",
          label: "Installation & Prérequis",
          cards: [
            {
              title: "Prérequis et cadre de sécurité",
              body: "Windows 10/11 x64. Excel requiert Excel Desktop avec VBA autorisé ; Studio requiert CPython 3.12, 3.13 ou 3.15 (win_amd64) et l’archive wheels.zip. Python 3.14 non pris en charge. Ne désactivez jamais les politiques de sécurité des macros."
            },
            {
              title: "Réparation et désinstallation",
              body: "Studio isole .venv/, workspace/ et install-logs/ dans son répertoire local sans toucher au PATH ou au registre. --repair --wheelhouse ... reconstruit .venv en préservant vos lots et historiques."
            }
          ],
          cmdLabel: "PowerShell — Installation 2 ZIP, lancement quotidien et réparation",
          cmd: "$root = \"$HOME\\Work\"\nGet-FileHash \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\", \"$root\\wheels.zip\" -Algorithm SHA256\nExpand-Archive -LiteralPath \"$root\\Reconcilia-Studio-2.0.1-TXT.zip\" -DestinationPath \"$root\\Reconcilia\"\nExpand-Archive -LiteralPath \"$root\\wheels.zip\" -DestinationPath \"$root\\wheels\"\n\n# 1) Contrôle et installation hors ligne\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --check --wheelhouse \"$root\\wheels\" --lang fr\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --wheelhouse \"$root\\wheels\" --lang fr\n\n# 2) Lancement quotidien (sans --wheelhouse) ou réparation avec préservation\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --lang fr\npython -B \"$root\\Reconcilia\\Reconcilia.txt\" --repair --wheelhouse \"$root\\wheels\" --lang fr"
        },
        {
          id: "workflow",
          label: "Premier essai synthétique",
          cards: [
            {
              title: "Vérification en 4 étapes",
              body: "1) Fichiers et feuilles : choisissez des classeurs synthétiques uniquement et un mode : « Créer un nouveau classeur » (n’écrase jamais un fichier) ou « Ajouter à une feuille existante » (sauvegarde vérifiée, annulation possible). 2) Correspondances. 3) Lancez le pré-contrôle (clic explicite, une fois par plan modifié). 4) Approuvez et transférez, consultez le reçu puis annulez pour confirmer le retour de la cible à son état initial."
            },
            {
              title: "Exécution CLI",
              body: "Automatisez pré-contrôle, transfert et rollback via python -B -m reconcilia_studio --json dans le .venv installé."
            },
            {
              title: "Résumé du centre de résolution",
              body: "Le pré-contrôle affiche une liste groupée de problèmes avec une action par problème : « Interpréter la colonne comme… » (Texte/identifiant, Décimal, Date), « Corriger les cellules… » (motif, valeur d’origine et proposée, un seul « Appliquer les corrections » ; jamais écrit dans le fichier source, lié à l’approbation, rejeté si la cellule source change), « Choisir un nouveau fichier de sortie » et, si le classeur ne peut pas être mis à jour en sécurité, « Écrire plutôt dans un nouveau fichier (le classeur maître ne sera PAS mis à jour) ». La colonne de montant est suggérée et appliquée seulement si vous cliquez sur Utiliser. Après toutes les corrections, relancez le pré-contrôle une fois."
            }
          ],
          cmdLabel: "PowerShell — Pré-contrôle et Rollback CLI",
          cmd: ".\\.venv\\Scripts\\python.exe -B -m reconcilia_studio --json preflight --set .\\workspace\\sample.rset.json\n.\\.venv\\Scripts\\python.exe -B -m reconcilia_studio --json rollback <transaction_id>"
        },
        {
          id: "trouble",
          label: "Dépannage & Limites",
          cards: [
            {
              title: "Résolution des incidents courants",
              body: "Fermez le classeur cible dans Excel avant de valider l’écriture. Conservez workspace/ sur disque local plutôt que sur partage réseau SMB ou OneDrive. Demandez un .xlsm signé à l’IT si Excel bloque les macros."
            },
            {
              title: "Limites techniques connues",
              body: "Limite Excel de 1 048 576 lignes par feuille. Excel calcule en double IEEE-754 (15 chiffres) tandis que Studio/Oracle utilisent Decimal exact. Python supportés : CPython 3.12, 3.13 et 3.15 x64. Les valeurs de plus de 15 chiffres significatifs et les dates antérieures au 01/03/1900 doivent être stockées en texte. Le mode de mise à jour ajoute seulement sous la dernière ligne ; mises en forme conditionnelles, validations de données, noms définis et sources de tableaux croisés ne sont pas étendus aux nouvelles lignes, et Excel reconstruit la chaîne de calcul à l’ouverture. Aucun écrivain COM Excel n’a été ajouté à Studio : utilisez l’édition Excel pour les classeurs que Studio ne peut pas mettre à jour en sécurité. Les tests d’acceptation utilisateur (UAT) sur poste géré sont en attente et doivent être menés par un utilisateur habilité. La signature RT-25 reste requise pour .xlsm en entreprise."
            }
          ],
          cmdLabel: "PowerShell — Vérification SHA-256",
          cmd: "Get-FileHash .\\Reconcilia-Excel-2.0.1-TXT.zip, .\\Reconcilia-Studio-2.0.1-TXT.zip, .\\wheels.zip -Algorithm SHA256\nGet-Content .\\SHA256SUMS.txt"
        }
      ],
      govTitle: "Notes de version, Licences & Sécurité",
      govLead: "Statut v2.0.1, propriété intellectuelle et inventaire des composants tiers.",
      govCards: [
        {
          title: "Points clés 2.0.1 & Licence",
          body: "v2.0.1 : centre de résolution intégré, vérification K24 cellule par cellule et compatibilité K17 fondée sur les capacités. Compatibilité CPython 3.12, 3.13 et 3.15 x64 et distribution autonome wheels.zip incluant textes LGPL-3.0, GPL-3.0, MIT, BSD-2-Clause et offre de code source correspondant. Le code propriétaire reste sous All Rights Reserved ; RT-25 .xlsm reste séparé."
        },
        {
          title: "Garantie hors ligne",
          body: "Aucune édition ne réalise d’appel réseau ni ne collecte de télémétrie. Ce site statique fonctionne sans cookies, traceurs ni CDN externes."
        }
      ],
      licenseHeaders: ["Composant", "Rôle", "Licence", "Statut"],
      licenseRows: [
        ["Reconcilia (Excel & Studio)", "Moteurs, schémas & UI", "All Rights Reserved", "Téléchargements TXT d’évaluation autorisés ; licence générale en attente"],
        ["polars, fastexcel, openpyxl, et-xmlfile", "Pipeline de données", "MIT", "Cité dans NOTICE.md"],
        ["XlsxWriter", "Écriture Excel", "BSD-2-Clause", "Cité dans NOTICE.md"],
        ["PySide6-Essentials, shiboken6", "Interface Studio (Qt)", "LGPL-3.0-only", "LGPL/GPL + offre source inclus dans wheels.zip ; revue interne optionnelle"]
      ],
      footerNote: "Reconcilia v2.0.1 · 100 % Hors ligne · Aperçus synthétiques uniquement"
    }
  };

  var state = {
    lang: "tr",
    screenFilter: "all",
    activeDocTab: "install",
    manifest: {
      version: "2.0.1",
      publication_authorized: false,
      packages: [],
      screenshots: []
    },
    qaVerifiedDownloads: {}
  };

  function el(tag, className, text) {
    var node = document.createElement(tag);
    if (className) {
      node.className = className;
    }
    if (typeof text === "string") {
      node.textContent = text;
    }
    return node;
  }

  function isLocalhost() {
    var h = window.location.hostname;
    return h === "localhost" || h === "127.0.0.1" || h === "::1";
  }

  function isPreviewQuery() {
    return new URLSearchParams(window.location.search).get("preview") === "1";
  }

  function isSafeHttpsUrl(url) {
    if (typeof url !== "string") {
      return false;
    }
    try {
      var parsed = new URL(url, window.location.href);
      return parsed.protocol === "https:";
    } catch (_) {
      return false;
    }
  }

  function resolveInitialLang() {
    var q = new URLSearchParams(window.location.search).get("lang");
    if (q && SUPPORTED_LANGS.indexOf(q.toLowerCase()) !== -1) {
      return q.toLowerCase();
    }
    try {
      var stored = window.localStorage.getItem("reconcilia_lang");
      if (stored && SUPPORTED_LANGS.indexOf(stored) !== -1) {
        return stored;
      }
    } catch (_) {}
    var nav = (navigator.language || "tr").slice(0, 2).toLowerCase();
    return SUPPORTED_LANGS.indexOf(nav) !== -1 ? nav : "tr";
  }

  function setText(id, value) {
    var node = document.getElementById(id);
    if (node) {
      node.textContent = value;
    }
  }

  function copyWithFeedback(text, button, labelDefault, labelCopied) {
    function markCopied() {
      button.textContent = labelCopied;
      window.setTimeout(function () {
        button.textContent = labelDefault;
      }, 1500);
    }
    if (navigator.clipboard && window.isSecureContext) {
      navigator.clipboard.writeText(text).then(markCopied, fallbackCopy);
      return;
    }
    fallbackCopy();
    function fallbackCopy() {
      var area = document.createElement("textarea");
      area.value = text;
      area.setAttribute("readonly", "");
      area.style.position = "fixed";
      area.style.opacity = "0";
      document.body.appendChild(area);
      area.select();
      try {
        document.execCommand("copy");
        markCopied();
      } catch (_) {}
      document.body.removeChild(area);
    }
  }

  function makeCodeBlock(label, code, copyLabel, copiedLabel) {
    var wrap = el("div", "code-block-wrap");
    var bar = el("div", "code-block-bar");
    bar.appendChild(el("span", "", label));
    var btn = el("button", "copy-btn", copyLabel);
    btn.type = "button";
    btn.addEventListener("click", function () {
      copyWithFeedback(code, btn, copyLabel, copiedLabel);
    });
    bar.appendChild(btn);
    var pre = el("pre");
    var codeEl = el("code", "", code);
    pre.appendChild(codeEl);
    wrap.appendChild(bar);
    wrap.appendChild(pre);
    return wrap;
  }

  function renderNavAndHeader(t) {
    document.documentElement.lang = state.lang;
    setText("skip-link", t.skipLink);
    setText("menu-toggle", t.menuLabel);

    var dNav = document.getElementById("desktop-nav");
    var mNav = document.getElementById("mobile-nav");
    var fNav = document.getElementById("footer-links");
    [dNav, mNav, fNav].forEach(function (container) {
      container.innerHTML = "";
      t.nav.forEach(function (item) {
        var a = el("a", "", item[1]);
        a.href = item[0];
        if (container === mNav) {
          a.addEventListener("click", function () {
            toggleMobileMenu(false);
          });
        }
        container.appendChild(a);
      });
    });

    document.querySelectorAll("[data-lang-btn]").forEach(function (btn) {
      var active = btn.getAttribute("data-lang-btn") === state.lang;
      btn.setAttribute("aria-pressed", active ? "true" : "false");
    });

    var packages = state.manifest.packages || [];
    var pubActive = state.manifest.publication_authorized === true && packages.some(function (p) {
      return isSafeHttpsUrl(p.approved_url);
    });
    var qaActive = isLocalhost() && isPreviewQuery() && Object.keys(state.qaVerifiedDownloads).length > 0;
    var strip = document.getElementById("status-strip");
    strip.setAttribute("data-mode", (pubActive || qaActive) ? "qa" : "candidate");
    setText("status-strip-text", pubActive ? t.statusPublished : (qaActive ? t.statusQa : t.statusCandidate));
    setText("status-strip-pill", pubActive ? t.pillPublished : (qaActive ? t.pillQa : t.pillCandidate));
  }

  function renderHeroAndEditions(t) {
    setText("hero-kicker", t.heroKicker);
    setText("hero-title", t.heroTitle);
    setText("hero-lead", t.heroLead);
    setText("hero-cta-downloads", t.ctaDownloads);
    setText("hero-cta-docs", t.ctaDocs);

    var specsUl = document.getElementById("hero-specs");
    specsUl.innerHTML = "";
    t.specs.forEach(function (row) {
      var li = el("li", "spec-row");
      li.appendChild(el("span", "spec-label", row[0]));
      li.appendChild(el("span", "spec-val", row[1]));
      specsUl.appendChild(li);
    });

    setText("editions-title", t.editionsTitle);
    setText("editions-lead", t.editionsLead);
    var edGrid = document.getElementById("editions-cards");
    edGrid.innerHTML = "";
    t.editions.forEach(function (ed) {
      var card = el("article", "card");
      card.appendChild(el("span", "card-tag", ed.tag));
      card.appendChild(el("h3", "", ed.title));
      card.appendChild(el("p", "", ed.body));
      var ul = el("ul", "bullet-list");
      ed.bullets.forEach(function (b) {
        ul.appendChild(el("li", "", b));
      });
      card.appendChild(ul);
      edGrid.appendChild(card);
    });

    var tWrap = document.getElementById("editions-table-wrap");
    tWrap.innerHTML = "";
    tWrap.appendChild(buildTable(t.compareHeaders, t.compareRows));

    setText("capabilities-title", t.capabilitiesTitle);
    setText("capabilities-lead", t.capabilitiesLead);
    var capGrid = document.getElementById("capabilities-grid");
    capGrid.innerHTML = "";
    t.capabilities.forEach(function (cap) {
      var card = el("article", "card card-subtle");
      card.appendChild(el("span", "card-tag", cap.tag));
      card.appendChild(el("h3", "", cap.title));
      card.appendChild(el("p", "", cap.body));
      capGrid.appendChild(card);
    });
  }

  function buildTable(headers, rows) {
    var tbl = el("table");
    var thead = el("thead");
    var hr = el("tr");
    headers.forEach(function (h) {
      hr.appendChild(el("th", "", h));
    });
    thead.appendChild(hr);
    tbl.appendChild(thead);

    var tbody = el("tbody");
    rows.forEach(function (r) {
      var tr = el("tr");
      r.forEach(function (cell) {
        tr.appendChild(el("td", "", cell));
      });
      tbody.appendChild(tr);
    });
    tbl.appendChild(tbody);
    return tbl;
  }

  function pickLocalized(obj, key, fallbackKey) {
    if (!obj) {
      return "";
    }
    if (typeof obj[key] === "string") {
      return obj[key];
    }
    if (obj[key] && typeof obj[key] === "object") {
      return obj[key][state.lang] || obj[key].en || obj[key].tr || "";
    }
    return fallbackKey ? String(obj[fallbackKey] || "") : "";
  }

  function openLightbox(shot) {
    var dlg = document.getElementById("screen-lightbox");
    var title = pickLocalized(shot, "title", "id");
    var caption = pickLocalized(shot, "caption", "");
    document.getElementById("lightbox-title").textContent = title;
    document.getElementById("lightbox-close").textContent = CONTENT[state.lang].closeLabel;
    var img = document.getElementById("lightbox-img");
    img.src = "./" + String(shot.src || "").replace(/^\.\//, "");
    img.alt = title;
    document.getElementById("lightbox-caption").textContent = caption;
    if (typeof dlg.showModal === "function") {
      dlg.showModal();
    } else {
      dlg.setAttribute("open", "");
    }
  }

  function renderScreenshots(t) {
    setText("screenshots-title", t.screenshotsTitle);
    setText("screenshots-lead", t.screenshotsLead);

    var filters = document.getElementById("screen-filters");
    filters.innerHTML = "";
    [
      ["all", t.filterAll],
      ["excel", t.filterExcel],
      ["studio", t.filterStudio]
    ].forEach(function (pair) {
      var btn = el("button", "filter-btn", pair[1]);
      btn.type = "button";
      btn.setAttribute("aria-pressed", state.screenFilter === pair[0] ? "true" : "false");
      btn.addEventListener("click", function () {
        state.screenFilter = pair[0];
        renderScreenshots(CONTENT[state.lang]);
      });
      filters.appendChild(btn);
    });

    var grid = document.getElementById("screenshots-grid");
    grid.innerHTML = "";
    var items = (state.manifest.screenshots || []).filter(function (s) {
      return state.screenFilter === "all" || s.edition === state.screenFilter;
    });

    if (!items.length) {
      var note = el("div", "empty-note", t.screensEmpty);
      note.style.gridColumn = "1 / -1";
      grid.appendChild(note);
      return;
    }

    items.forEach(function (shot) {
      var card = el("article", "card screen-card");
      var btn = el("button", "screen-thumb-btn");
      btn.type = "button";
      var title = pickLocalized(shot, "title", "id");
      btn.setAttribute("aria-label", title);
      var img = document.createElement("img");
      img.src = "./" + String(shot.src || "").replace(/^\.\//, "");
      img.alt = title;
      img.loading = "lazy";
      btn.appendChild(img);
      btn.addEventListener("click", function () {
        openLightbox(shot);
      });

      var meta = el("div", "screen-meta");
      meta.appendChild(el("span", "card-tag", shot.edition === "excel" ? "Reconcilia Excel" : "Reconcilia Studio"));
      meta.appendChild(el("h3", "", title));
      meta.appendChild(el("p", "", pickLocalized(shot, "caption", "")));

      card.appendChild(btn);
      card.appendChild(meta);
      grid.appendChild(card);
    });
  }

  function formatBytes(bytes) {
    if (typeof bytes !== "number") {
      return "-";
    }
    var mib = (bytes / 1048576).toFixed(2);
    return (bytes >= 1048576 ? mib + " MiB (" : "") + bytes.toLocaleString(state.lang) + " " + tSuffix() + (bytes >= 1048576 ? ")" : "");
    function tSuffix() {
      return (CONTENT[state.lang] || CONTENT.tr).bytesSuffix;
    }
  }

  function renderDownloads(t) {
    setText("downloads-title", t.downloadsTitle);
    setText("downloads-lead", t.downloadsLead);

    var packages = state.manifest.packages || [];
    var pubActive = state.manifest.publication_authorized === true && packages.some(function (p) {
      return isSafeHttpsUrl(p.approved_url);
    });
    var qaActive = isLocalhost() && isPreviewQuery() && Object.keys(state.qaVerifiedDownloads).length > 0;
    var callout = document.getElementById("downloads-callout");
    callout.setAttribute("data-tone", (pubActive || qaActive) ? "pass" : "warn");
    callout.textContent = pubActive ? t.calloutPublished : (qaActive ? t.calloutQa : t.calloutPending);

    var summary = document.getElementById("downloads-summary");
    summary.innerHTML = "";
    var studioTxtPkg = packages.find(function (p) { return /^Reconcilia-Studio-/.test(p.name || p.filename || ""); });
    var wheelsPkg = packages.find(function (p) { return (p.name || p.filename) === "wheels.zip"; });
    var totalStudioBytes = (studioTxtPkg && typeof studioTxtPkg.bytes === "number" ? studioTxtPkg.bytes : 0) +
      (wheelsPkg && typeof wheelsPkg.bytes === "number" ? wheelsPkg.bytes : 0);
    [
      [t.summaryPythonLabel, t.summaryPythonVal],
      [t.summaryTotalLabel, totalStudioBytes > 0 ? formatBytes(totalStudioBytes) : "-"],
      [t.summaryPackagesLabel, t.summaryPackagesVal]
    ].forEach(function (pair) {
      var tile = el("div", "summary-tile");
      tile.appendChild(el("span", "summary-tile-label", pair[0]));
      tile.appendChild(el("span", "summary-tile-val", pair[1]));
      summary.appendChild(tile);
    });

    var grid = document.getElementById("packages-grid");
    grid.innerHTML = "";

    if (!packages.length) {
      var empty = el("div", "empty-note", t.calloutPending);
      empty.style.gridColumn = "1 / -1";
      grid.appendChild(empty);
    } else {
      packages.forEach(function (pkg) {
        var pkgName = pkg.name || pkg.filename || "package";
        var card = el("article", "card");

        var tagClass = pkgName === "wheels.zip" ? "card-tag pkg-tag-binary" : "card-tag";
        var tagText = pkgName === "wheels.zip" ? t.pkgTagWheel : (pkgName.endsWith(".zip") ? t.pkgTagTxt : t.pkgTagMeta);
        card.appendChild(el("span", tagClass, tagText));

        var head = el("div", "pkg-head");
        head.appendChild(el("h3", "pkg-name", pkgName));
        var sizeText = formatBytes(pkg.bytes);
        head.appendChild(el("span", "pkg-size", sizeText));
        card.appendChild(head);

        var descKey = pkgName === "wheels.zip" ? "wheels" :
          (/^Reconcilia-Excel-/.test(pkgName) ? "excel" :
          (/^Reconcilia-Studio-/.test(pkgName) ? "studio" :
          (pkgName === "SHA256SUMS.txt" ? "sums" : "changelog")));
        if (t.pkgDescMap && t.pkgDescMap[descKey]) {
          card.appendChild(el("p", "pkg-desc", t.pkgDescMap[descKey]));
        }

        var hashBox = el("div", "hash-box");
        var hashVal = pkg.sha256 || "";
        hashBox.appendChild(el("code", "hash-code", hashVal));
        if (hashVal) {
          var copyBtn = el("button", "copy-btn copy-btn-light", t.copyHash);
          copyBtn.type = "button";
          copyBtn.addEventListener("click", function () {
            copyWithFeedback(hashVal, copyBtn, t.copyHash, t.copied);
          });
          hashBox.appendChild(copyBtn);
        }
        card.appendChild(hashBox);

        var actions = el("div", "pkg-actions");
        var approved = state.manifest.publication_authorized === true && isSafeHttpsUrl(pkg.approved_url);
        var localVerified = isLocalhost() && isPreviewQuery() && Boolean(state.qaVerifiedDownloads[pkgName]);

        if (approved) {
          var pubLink = el("a", "btn btn-primary", t.downloadBtn);
          pubLink.href = pkg.approved_url;
          pubLink.rel = "noopener noreferrer";
          actions.appendChild(pubLink);
        } else if (localVerified) {
          var qaLink = el("a", "btn btn-primary", t.downloadBtn);
          qaLink.href = "./downloads/" + encodeURIComponent(pkgName);
          qaLink.setAttribute("download", pkgName);
          actions.appendChild(qaLink);
        } else {
          actions.appendChild(el("span", "status-badge-pending", t.pendingBadge));
        }

        card.appendChild(actions);
        grid.appendChild(card);
      });
    }

    var verifyWrap = document.getElementById("verify-command-wrap");
    verifyWrap.innerHTML = "";
    var ver = state.manifest.version || "2.0.1";
    var verifyCmd =
      "Get-FileHash .\\Reconcilia-Excel-" + ver + "-TXT.zip, .\\Reconcilia-Studio-" + ver + "-TXT.zip, .\\wheels.zip, .\\SHA256SUMS.txt, .\\CHANGELOG.txt -Algorithm SHA256\nGet-Content .\\SHA256SUMS.txt";
    verifyWrap.appendChild(makeCodeBlock(t.install2ZipTitle, t.install2ZipCmd, t.copyCmd, t.copied));
    verifyWrap.appendChild(makeCodeBlock(t.dailyRunTitle, t.dailyRunCmd, t.copyCmd, t.copied));
    verifyWrap.appendChild(makeCodeBlock(t.hashVerifyTitle, verifyCmd, t.copyCmd, t.copied));
  }

  function renderDocs(t) {
    setText("docs-title", t.docsTitle);
    setText("docs-lead", t.docsLead);

    var tablist = document.getElementById("docs-tablist");
    var panels = document.getElementById("docs-panels");
    tablist.innerHTML = "";
    panels.innerHTML = "";

    t.docTabs.forEach(function (tab, idx) {
      var selected = tab.id === state.activeDocTab;
      var btn = el("button", "tab-btn", tab.label);
      btn.type = "button";
      btn.id = "tab-" + tab.id;
      btn.setAttribute("role", "tab");
      btn.setAttribute("aria-selected", selected ? "true" : "false");
      btn.setAttribute("aria-controls", "panel-" + tab.id);
      btn.setAttribute("tabindex", selected ? "0" : "-1");

      btn.addEventListener("click", function () {
        state.activeDocTab = tab.id;
        renderDocs(CONTENT[state.lang]);
      });

      btn.addEventListener("keydown", function (ev) {
        if (ev.key === "ArrowRight" || ev.key === "ArrowLeft") {
          ev.preventDefault();
          var dir = ev.key === "ArrowRight" ? 1 : -1;
          var nextIdx = (idx + dir + t.docTabs.length) % t.docTabs.length;
          state.activeDocTab = t.docTabs[nextIdx].id;
          renderDocs(CONTENT[state.lang]);
          var nextBtn = document.getElementById("tab-" + state.activeDocTab);
          if (nextBtn) {
            nextBtn.focus();
          }
        }
      });
      tablist.appendChild(btn);

      var panel = el("div", "tab-panel");
      panel.id = "panel-" + tab.id;
      panel.setAttribute("role", "tabpanel");
      panel.setAttribute("aria-labelledby", btn.id);
      if (!selected) {
        panel.hidden = true;
      }

      var docGrid = el("div", "card-grid-2");
      tab.cards.forEach(function (c) {
        var card = el("article", "card");
        card.appendChild(el("h3", "", c.title));
        card.appendChild(el("p", "", c.body));
        docGrid.appendChild(card);
      });
      panel.appendChild(docGrid);

      if (tab.cmd) {
        panel.appendChild(makeCodeBlock(tab.cmdLabel, tab.cmd, t.copyCmd, t.copied));
      }
      panels.appendChild(panel);
    });
  }

  function renderGovernance(t) {
    setText("gov-title", t.govTitle);
    setText("gov-lead", t.govLead);

    var cards = document.getElementById("gov-cards");
    cards.innerHTML = "";
    t.govCards.forEach(function (c) {
      var card = el("article", "card");
      card.appendChild(el("h3", "", c.title));
      card.appendChild(el("p", "", c.body));
      cards.appendChild(card);
    });

    var lWrap = document.getElementById("licenses-table-wrap");
    lWrap.innerHTML = "";
    lWrap.appendChild(buildTable(t.licenseHeaders, t.licenseRows));

    setText("footer-note", t.footerNote);
  }

  function renderAll() {
    var t = CONTENT[state.lang] || CONTENT.tr;
    renderNavAndHeader(t);
    renderHeroAndEditions(t);
    renderScreenshots(t);
    renderDownloads(t);
    renderDocs(t);
    renderGovernance(t);
  }

  function toggleMobileMenu(forceState) {
    var toggle = document.getElementById("menu-toggle");
    var drawer = document.getElementById("mobile-drawer");
    var open = typeof forceState === "boolean" ? forceState : drawer.hidden;
    drawer.hidden = !open;
    toggle.setAttribute("aria-expanded", open ? "true" : "false");
  }

  function probeLocalQaDownloads(packages) {
    if (!isLocalhost() || !isPreviewQuery() || !packages.length) {
      return Promise.resolve();
    }
    var checks = packages.map(function (pkg) {
      var pkgName = pkg.name || pkg.filename || "";
      if (!pkgName) {
        return Promise.resolve();
      }
      var url = "./downloads/" + encodeURIComponent(pkgName);
      return fetch(url, { method: "HEAD", cache: "no-store" })
        .then(function (resp) {
          if (resp.ok) {
            state.qaVerifiedDownloads[pkgName] = true;
          }
        })
        .catch(function () {});
    });
    return Promise.all(checks);
  }

  function init() {
    state.lang = resolveInitialLang();

    document.querySelectorAll("[data-lang-btn]").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var next = btn.getAttribute("data-lang-btn");
        if (SUPPORTED_LANGS.indexOf(next) !== -1 && next !== state.lang) {
          state.lang = next;
          try {
            window.localStorage.setItem("reconcilia_lang", next);
          } catch (_) {}
          renderAll();
        }
      });
    });

    document.getElementById("menu-toggle").addEventListener("click", function () {
      toggleMobileMenu();
    });

    var dlg = document.getElementById("screen-lightbox");
    document.getElementById("lightbox-close").addEventListener("click", function () {
      if (typeof dlg.close === "function") {
        dlg.close();
      } else {
        dlg.removeAttribute("open");
      }
    });
    dlg.addEventListener("click", function (ev) {
      if (ev.target === dlg && typeof dlg.close === "function") {
        dlg.close();
      }
    });

    renderAll();

    fetch("./manifest.json", { cache: "no-store" })
      .then(function (resp) {
        return resp.ok ? resp.json() : null;
      })
      .then(function (data) {
        if (!data) {
          return null;
        }
        state.manifest = {
          version: data.version || "2.0.1",
          publication_authorized: data.publication_authorized === true,
          packages: Array.isArray(data.packages) ? data.packages : [],
          screenshots: Array.isArray(data.screenshots) ? data.screenshots : []
        };
        return probeLocalQaDownloads(state.manifest.packages);
      })
      .then(function () {
        renderAll();
        if (window.location.hash) {
          var anchor = document.getElementById(window.location.hash.slice(1));
          if (anchor) {
            anchor.scrollIntoView({ behavior: "auto", block: "start" });
          }
        }
      })
      .catch(function () {});
  }

  document.addEventListener("DOMContentLoaded", init);
})();
