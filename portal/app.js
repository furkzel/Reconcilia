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
      statusCandidate: "Aday Sürüm (2.0.0rc4) — Kurumsal imza, lisans ve genel yayın onayı bekleniyor (publication_authorized=false).",
      statusQa: "Yerel QA Önizlemesi Aktif — Yalnızca localhost üzerinden doğrulanan aday .zip/.txt dosyaları etkin.",
      statusPublished: "Aday Sürüm (2.0.0rc4) — Değerlendirme için yetkili TXT (.zip/.txt) indirmeleri etkin (All Rights Reserved; ayrı kurumsal imza/wheel kanalı).",
      pillCandidate: "! 2.0.0rc4 · Onay Bekliyor",
      pillQa: "✓ 2.0.0rc4 · Yerel QA Önizleme",
      pillPublished: "✓ 2.0.0rc4 · TXT İndirme Etkin",
      heroKicker: "ÇEVRİMDIŞI AKTÜERYAL VERİ OPERASYONLARI · 2.0.0RC4",
      heroTitle: "Çift motorlu, geri alınabilir ve denetlenebilir aktüeryal veri aktarımı.",
      heroLead:
        "Reconcilia; Excel VBA ve çevrimdışı Windows Python Studio sürümlerini ortak sözleşmeler, K01–K30 bütünlük kontrolleri, A1–A9 analitikleri ve doğrulanabilir atomik geri alma (Rollback) ile birleştirir.",
      ctaDownloads: "Paketler & SHA-256",
      ctaDocs: "Kurulum Kılavuzu",
      specs: [
        ["Aday Sürüm", "2.0.0rc4"],
        ["Çalışma Modu", "%100 Çevrimdışı / Yerel"],
        ["Kontroller & Analitik", "K01–K30 · A1–A9"],
        ["Çapraz Motor Eşitliği", "Oracle == Studio == Excel"],
        ["Dağıtım Türü", "Yalnızca .zip / .txt"]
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
          body: "Onaylı Windows x64 CPython 3.12 veya 3.13 ile yerel .venv içinde çalışan PySide6 masaüstü arayüzü ve headless CLI.",
          bullets: [
            "Exact Decimal hassasiyeti (1000 basamağa kadar) ve K17 OOXML ön geçidi.",
            "SQLite WAL günlüğü + SHA-256 yedek doğrulamalı ROLLED_BACK_VERIFIED geri alma.",
            "Büyük veri kümeleri, A1–A9 ısı haritası/üçgen analitiği ve otomasyon CLI'ı."
          ]
        }
      ],
      compareHeaders: ["Özellik", "Reconcilia Excel (VBA)", "Reconcilia Studio (Python)"],
      compareRows: [
        ["Çalışma Ortamı", "Windows x64 + Microsoft Excel Desktop", "Windows x64 + CPython 3.12 / 3.13 + onaylı --wheelhouse"],
        ["Arayüz", "Excel içi Görev Paneli & Kontroller / Denetim sayfaları", "PySide6 Masaüstü (5+1 sekme) & JSON destekli CLI"],
        ["Hassasiyet", "IEEE-754 Double (15 basamak) + VBA Decimal", "Python Exact Decimal (varsayılan K30 yuvarlama kontrollü)"],
        ["Geri Alma (Undo)", "Sayfa anlık yedeği + denetim kaydı", "SHA-256 doğrulamalı atomik dosya değişimi + SQLite WAL"],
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
          title: "Ön Kontrol ve Formül Savunması",
          body: "Aktarım öncesi K17 OOXML kontrolü, K21 formül enjeksiyon koruması ve kilitli hedef uyarısı."
        },
        {
          tag: "Geri Alma",
          title: "Doğrulanmış Atomik Rollback",
          body: "Dosya kilidi altında SHA-256 yedek doğrulaması ve geri yükleme sonrası byte karşılaştırması."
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
      downloadsLead: "GitHub Pages dağıtımında yalnızca incelemeye açık .zip ve .txt manifest bilgileri sunulur; wheel/binary barındırılmaz.",
      calloutPending:
        "Yayın Onayı Bekleniyor (publication_authorized=false): Genel GitHub Pages sitesinde indirilebilir ikili/arşiv barındırılmaz. İki ayrı gereksinim not edilmelidir: (1) Yönetilen kurumlarda Excel çalışma kitabı henüz imzasızdır (RT-25); (2) Studio kurulumu ayrı olarak dağıtılan onaylı CPython 3.12/3.13 ve çevrimdışı --wheelhouse paketlerini gerektirir.",
      calloutQa:
        "Yerel QA Önizleme Modu: Aşağıdaki bağlantılar yalnızca localhost üzerindeki doğrulanmış .local/dist/r02 çıktısına işaret eder. Gerçek yayından önce imza (RT-25) ve lisans onayları gereklidir.",
      calloutPublished:
        "Yetkili TXT Aday İndirmeleri Etkin (2.0.0rc4): Düz metin (.zip/.txt) değerlendirme arşivleri resmi GitHub Release üzerinden SHA-256 doğrulamalı olarak sunulur (All Rights Reserved — değerlendirme amaçlı). Yönetilen kurumsal Excel ortamlarında imzalı .xlsm (RT-25) ve Studio için onaylı CPython 3.12/3.13 + ayrı --wheelhouse gereksinimleri devam eder.",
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
              body: "Windows 10/11 x64 üzerinde çalışır. Reconcilia Excel için VBA etkin Excel Desktop; Studio için CPython 3.12 veya 3.13 (3.14/3.15 desteklenmez) ve ayrı onaylı --wheelhouse dizini gerekir. Asla makro güvenliğini kapatmayın veya toplu Unblock-File uygulamayın."
            },
            {
              title: "Kaldırma & Onarım (Repair)",
              body: "Studio yalnızca çıkarıldığı klasörün içindeki .venv/, workspace/ ve install-logs/ dizinlerini kullanır; global PATH veya kayıt defterine dokunmaz. --repair komutu workspace/ verilerinizi ve geçmişinizi koruyarak ortamı yeniler."
            }
          ],
          cmdLabel: "PowerShell — Studio Kurulum ve Onarım",
          cmd: "# 1) Ortam ve wheel deposu ön kontrolü\n& '<onaylı-python.exe>' -B .\\Reconcilia.txt --check --wheelhouse '<onaylı-wheel-klasörü>'\n\n# 2) Kur ve Studio Masaüstünü aç\n& '<onaylı-python.exe>' -B .\\Reconcilia.txt --wheelhouse '<onaylı-wheel-klasörü>' --lang tr\n\n# 3) Yalnızca kur veya mevcut .venv ortamını onar\n& '<onaylı-python.exe>' -B .\\Reconcilia.txt --install-only --wheelhouse '<onaylı-wheel-klasörü>' --lang tr\n& '<onaylı-python.exe>' -B .\\Reconcilia.txt --repair --wheelhouse '<onaylı-wheel-klasörü>' --lang tr"
        },
        {
          id: "workflow",
          label: "Sentetik İlk Çalıştırma",
          cards: [
            {
              title: "4 Adımda İlk Doğrulama",
              body: "1) Sentetik fixture üretin veya açın (gerçek müşteri/sigortalı verisi kullanmayın). 2) Seti etkinleştirip kaynak/hedef eşlemelerini seçin. 3) Ön Kontrol (Preflight) ile K01–K30 sonucunu doğrulayın. 4) Aktarımı onaylayın ve History üzerinden Geri Al (Undo) ile hedefin ilk durumuna döndüğünü teyit edin."
            },
            {
              title: "Headless CLI Kısa Yolu",
              body: "Tekrarlayan denetimli işler için sanal ortam aktifken reconcilia-studio --json preflight / transfer / rollback komutları kullanılabilir."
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
              body: "Sayfa başına Excel sınırı 1.048.576 satırdır. Excel hesapları 15 anlamlı basamak (IEEE-754 Double) kullanırken Studio/Oracle tam Decimal kullanır. RT-25 kod imzalama ve LGPL-3.0 uyum değerlendirmesi RC4 itibarıyla açık maddelerdir."
            }
          ],
          cmdLabel: "PowerShell — Kurulum ve SHA-256 Hızlı Kontrol",
          cmd: "Get-FileHash .\\Reconcilia-Excel-2.0.0rc4-TXT.zip, .\\Reconcilia-Studio-2.0.0rc4-TXT.zip -Algorithm SHA256\nGet-Content .\\SHA256SUMS.txt"
        }
      ],
      govTitle: "Sürüm Notları, Lisans ve Güvenlik",
      govLead: "Yayın adayı 2.0.0rc4 durumu, hak sahipliği bildirimi ve üçüncü taraf bileşen envanteri.",
      govCards: [
        {
          title: "Sürüm 2.0.0rc4 & Lisans Durumu",
          body: "F01–F06 güvenlik ve geri alma sertleştirmeleri, 5+1 Studio düzeni ve üç dilli (TR/EN/FR) kurulum akışı içerir. Proje şu anda 'All Rights Reserved' statüsündedir; nihai kurumsal/açık kaynak lisans ataması ve RT-25 kod imzalaması onay beklemektedir."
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
        ["PySide6-Essentials, shiboken6", "Studio masaüstü UI (Qt)", "LGPL-3.0-only", "Uyum değerlendirmesi bekleniyor"]
      ],
      footerNote: "Aday Sürüm 2.0.0rc4 · Tamamen Çevrimdışı · Yalnızca Sentetik Önizleme"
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
      statusCandidate: "Release Candidate (2.0.0rc4) — Corporate signing, licensing, and public release approval pending (publication_authorized=false).",
      statusQa: "Local QA Preview Active — Verified .zip/.txt artifacts enabled strictly over localhost.",
      statusPublished: "Release Candidate (2.0.0rc4) — Authorized TXT-only (.zip/.txt) evaluation downloads active (All Rights Reserved; separate binary/wheel prerequisites apply).",
      pillCandidate: "! 2.0.0rc4 · Approval Pending",
      pillQa: "✓ 2.0.0rc4 · Local QA Preview",
      pillPublished: "✓ 2.0.0rc4 · TXT Downloads Active",
      heroKicker: "OFFLINE ACTUARIAL DATA OPERATIONS · 2.0.0RC4",
      heroTitle: "Dual-engine, reversible, and auditable actuarial spreadsheet operations.",
      heroLead:
        "Reconcilia pairs native Excel VBA with an offline Windows Python Studio app under shared data contracts, K01–K30 integrity checks, A1–A9 analytics, and verified atomic rollback.",
      ctaDownloads: "Packages & Checksums",
      ctaDocs: "Installation Guide",
      specs: [
        ["Candidate Build", "2.0.0rc4"],
        ["Execution Mode", "100% Offline / Local"],
        ["Controls & Analytics", "K01–K30 · A1–A9"],
        ["Cross-Engine Parity", "Oracle == Studio == Excel"],
        ["Distribution Format", ".zip and .txt only"]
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
          body: "Local PySide6 desktop GUI and headless CLI running in an isolated .venv on approved Windows x64 CPython 3.12 or 3.13.",
          bullets: [
            "Exact Decimal precision (up to 1000 digits) with K17 OOXML gate.",
            "SQLite WAL transaction journal and SHA-256 verified atomic rollback (ROLLED_BACK_VERIFIED).",
            "High-volume transfers, A1–A9 loss triangles/heatmaps, and automation CLI."
          ]
        }
      ],
      compareHeaders: ["Attribute", "Reconcilia Excel (VBA)", "Reconcilia Studio (Python)"],
      compareRows: [
        ["Runtime", "Windows x64 + Microsoft Excel Desktop", "Windows x64 + CPython 3.12 / 3.13 + approved --wheelhouse"],
        ["Interface", "In-Excel Task Pane + Controls/Audit sheets", "PySide6 Desktop (5+1 tabs) + JSON-capable CLI"],
        ["Numeric Model", "IEEE-754 Double (15 digits) + VBA Decimal", "Python Exact Decimal (contract-governed rounding)"],
        ["Rollback Safety", "Sheet snapshot backup + audit log", "Atomic file replace + SHA-256 pre/post verify + SQLite WAL"],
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
          title: "Preflight & Formula Defense",
          body: "Fail-closed K17 OOXML checks, K21 formula-injection neutralization, and lock detection before write."
        },
        {
          tag: "Rollback",
          title: "Verified Atomic Recovery",
          body: "Lock-protected backup SHA-256 verification and post-restore byte fingerprint confirmation."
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
      downloadsTitle: "Release Candidate Packages & SHA-256",
      downloadsLead: "Only transparent .zip and .txt candidate metadata is published on GitHub Pages—no binary wheels or executables are hosted.",
      calloutPending:
        "Publication Pending Approval (publication_authorized=false): Public GitHub Pages does not serve downloadable archives yet. Keep two prerequisites in mind: (1) Excel .xlsm builds remain unsigned (RT-25) pending corporate signing; (2) Studio requires separately supplied approved CPython 3.12/3.13 and offline --wheelhouse packages.",
      calloutQa:
        "Local QA Preview Mode: Download links below resolve exclusively to verified local .local/dist/r02 artifacts over localhost.",
      calloutPublished:
        "Authorized TXT Evaluation Downloads Active (2.0.0rc4): Official plain-text (.zip/.txt) candidate packages are served from GitHub Releases with SHA-256 verification (All Rights Reserved — inspection/evaluation only). Managed corporate Excel deployments still require an IT-signed .xlsm (RT-25), and Studio requires approved CPython 3.12/3.13 plus the separate offline --wheelhouse.",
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
              body: "Targets Windows 10/11 x64. Excel edition needs VBA-enabled Excel Desktop; Studio needs approved CPython 3.12 or 3.13 (3.14/3.15 unsupported) and the separate offline --wheelhouse folder. Never disable global macro security or bypass Mark-of-the-Web."
            },
            {
              title: "Repair & Clean Removal",
              body: "Studio stores .venv/, workspace/, and install-logs/ strictly inside its extraction folder with zero global PATH or registry changes. Run --repair to rebuild .venv while keeping sets and history intact."
            }
          ],
          cmdLabel: "PowerShell — Studio Check, Install & Repair",
          cmd: "# 1) Non-destructive environment and wheelhouse check\n& '<approved-python.exe>' -B .\\Reconcilia.txt --check --wheelhouse '<approved-wheelhouse>'\n\n# 2) Install into local .venv and launch Studio UI\n& '<approved-python.exe>' -B .\\Reconcilia.txt --wheelhouse '<approved-wheelhouse>' --lang en\n\n# 3) Install only or repair existing installation without losing workspace/\n& '<approved-python.exe>' -B .\\Reconcilia.txt --install-only --wheelhouse '<approved-wheelhouse>' --lang en\n& '<approved-python.exe>' -B .\\Reconcilia.txt --repair --wheelhouse '<approved-wheelhouse>' --lang en"
        },
        {
          id: "workflow",
          label: "Synthetic Workflow",
          cards: [
            {
              title: "4-Step First Verification",
              body: "1) Use synthetic fixture workbooks (never real customer records). 2) Activate the transfer set and review column mappings. 3) Run Preflight and inspect K01–K30 statuses. 4) Confirm transfer, inspect the receipt, and run Undo from History."
            },
            {
              title: "Headless CLI Execution",
              body: "Run scripted preflight, transfer, analytics, and rollback steps via python -B -m reconcilia_studio --json from the installed .venv."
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
              body: "Maximum 1,048,576 rows per Excel worksheet. Excel uses 15-digit IEEE-754 double while Studio/Oracle use exact Decimal. RT-25 signing and LGPL-3.0 compliance sign-off remain open gates before Stable."
            }
          ],
          cmdLabel: "PowerShell — Verify Candidate Archives",
          cmd: "Get-FileHash .\\Reconcilia-Excel-2.0.0rc4-TXT.zip, .\\Reconcilia-Studio-2.0.0rc4-TXT.zip -Algorithm SHA256\nGet-Content .\\SHA256SUMS.txt"
        }
      ],
      govTitle: "Release Notes, Legal & Security",
      govLead: "Candidate status for 2.0.0rc4, copyright governance, and third-party dependency inventory.",
      govCards: [
        {
          title: "2.0.0rc4 Highlights & Licensing",
          body: "Includes F01–F06 rollback/lock hardening, refreshed 5+1 Studio workspace UI, and TR/EN/FR offline installation. Repository code currently carries 'All Rights Reserved' pending formal ownership/license assignment and RT-25 signing."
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
        ["PySide6-Essentials, shiboken6", "Studio desktop UI (Qt)", "LGPL-3.0-only", "Compliance review pending"]
      ],
      footerNote: "Release Candidate 2.0.0rc4 · 100% Offline · Synthetic Previews Only"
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
      statusCandidate: "Version candidate (2.0.0rc4) — Signature d’entreprise, licence et autorisation de publication en attente (publication_authorized=false).",
      statusQa: "Aperçu QA local actif — Archives .zip/.txt vérifiées disponibles uniquement via localhost.",
      statusPublished: "Version candidate (2.0.0rc4) — Téléchargements TXT d’évaluation autorisés actifs (All Rights Reserved ; prérequis binaires séparés).",
      pillCandidate: "! 2.0.0rc4 · En attente",
      pillQa: "✓ 2.0.0rc4 · Aperçu QA local",
      pillPublished: "✓ 2.0.0rc4 · TXT Actifs",
      heroKicker: "OPÉRATIONS ACTUARIELLES HORS LIGNE · 2.0.0RC4",
      heroTitle: "Transferts de données actuarielles réversibles, auditables et double moteur.",
      heroLead:
        "Reconcilia réunit Excel VBA natif et Reconcilia Studio hors ligne sous des contrats communs, contrôles d’intégrité K01–K30, analyses A1–A9 et retour arrière atomique vérifié.",
      ctaDownloads: "Paquets & SHA-256",
      ctaDocs: "Guide d’installation",
      specs: [
        ["Version candidate", "2.0.0rc4"],
        ["Exécution", "100 % Hors ligne / Local"],
        ["Contrôles & Analyses", "K01–K30 · A1–A9"],
        ["Parité inter-moteurs", "Oracle == Studio == Excel"],
        ["Distribution", "Uniquement .zip / .txt"]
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
          body: "Interface PySide6 et CLI exécutées dans un .venv local isolé sous CPython 3.12 ou 3.13 (Windows x64).",
          bullets: [
            "Précision Decimal exacte (jusqu’à 1000 chiffres) et porte OOXML K17.",
            "Journal SQLite WAL et restauration atomique vérifiée par SHA-256 (ROLLED_BACK_VERIFIED).",
            "Gros volumes, matrices/cartes thermiques A1–A9 et automatisation CLI."
          ]
        }
      ],
      compareHeaders: ["Critère", "Reconcilia Excel (VBA)", "Reconcilia Studio (Python)"],
      compareRows: [
        ["Environnement", "Windows x64 + Microsoft Excel Desktop", "Windows x64 + CPython 3.12 / 3.13 + --wheelhouse approuvé"],
        ["Interface", "Volet Excel + onglets Contrôles/Audit", "PySide6 Desktop (5+1 onglets) + CLI JSON"],
        ["Calcul numérique", "IEEE-754 Double (15 chiffres) + VBA Decimal", "Python Decimal exact (arrondis encadrés par contrat)"],
        ["Annulation (Rollback)", "Sauvegarde instantanée + journal d’audit", "Remplacement atomique + contrôle SHA-256 + SQLite WAL"],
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
          title: "Pré-contrôle et défense formules",
          body: "Contrôle OOXML K17 bloquant, protection K21 contre l’injection de formules et détection de verrou."
        },
        {
          tag: "Rollback",
          title: "Restauration atomique vérifiée",
          body: "Vérification SHA-256 sous verrou exclusif et contrôle d’empreinte binaire après restauration."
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
      downloadsTitle: "Paquets Candidats & Empreintes SHA-256",
      downloadsLead: "Seules les métadonnées .zip et .txt sont publiées sur GitHub Pages—aucun binaire wheel ou exécutable hébergé.",
      calloutPending:
        "Publication en attente d’approbation (publication_authorized=false) : Aucun paquet binaire n’est servi publiquement sur GitHub Pages. Deux prérequis distincts : (1) le classeur Excel .xlsm reste non signé (RT-25) ; (2) Studio requiert CPython 3.12/3.13 approuvé et un dossier --wheelhouse hors ligne distribués séparément.",
      calloutQa:
        "Mode Aperçu QA local : Les liens ci-dessous pointent uniquement vers les paquets vérifiés dans .local/dist/r02 via localhost.",
      calloutPublished:
        "Téléchargements TXT d’évaluation autorisés (2.0.0rc4) : Les archives texte (.zip/.txt) officielles sont servies depuis GitHub Releases avec contrôle SHA-256 (All Rights Reserved — évaluation uniquement). Les postes Excel gérés requièrent toujours un .xlsm signé (RT-25) et Studio exige CPython 3.12/3.13 approuvé plus le --wheelhouse hors ligne séparé.",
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
              body: "Windows 10/11 x64. Excel requiert Excel Desktop avec VBA autorisé ; Studio requiert CPython 3.12 ou 3.13 (3.14/3.15 non pris en charge) et le dossier hors ligne --wheelhouse. Ne désactivez jamais les politiques de sécurité des macros."
            },
            {
              title: "Réparation et désinstallation",
              body: "Studio isole .venv/, workspace/ et install-logs/ dans son dossier d’extraction sans toucher au PATH ou au registre. L’option --repair reconstruit .venv en préservant vos lots et historiques."
            }
          ],
          cmdLabel: "PowerShell — Contrôle, installation et réparation Studio",
          cmd: "# 1) Vérification préalable sans modification\n& '<python-approuve.exe>' -B .\\Reconcilia.txt --check --wheelhouse '<dossier-wheelhouse>'\n\n# 2) Installer dans .venv local et lancer l'interface Studio\n& '<python-approuve.exe>' -B .\\Reconcilia.txt --wheelhouse '<dossier-wheelhouse>' --lang fr\n\n# 3) Installer sans lancer ou réparer en conservant workspace/\n& '<python-approuve.exe>' -B .\\Reconcilia.txt --install-only --wheelhouse '<dossier-wheelhouse>' --lang fr\n& '<python-approuve.exe>' -B .\\Reconcilia.txt --repair --wheelhouse '<dossier-wheelhouse>' --lang fr"
        },
        {
          id: "workflow",
          label: "Premier essai synthétique",
          cards: [
            {
              title: "Vérification en 4 étapes",
              body: "1) Utilisez uniquement des classeurs synthétiques. 2) Activez le lot et vérifiez le mappage. 3) Lancez le pré-contrôle K01–K30. 4) Confirmez le transfert, consultez le reçu puis testez Annuler (Undo) depuis l’historique."
            },
            {
              title: "Exécution CLI",
              body: "Automatisez pré-contrôle, transfert et rollback via python -B -m reconcilia_studio --json dans le .venv installé."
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
              body: "Limite Excel de 1 048 576 lignes par feuille. Excel calcule en double IEEE-754 (15 chiffres) tandis que Studio/Oracle utilisent Decimal exact. La signature RT-25 et la revue LGPL-3.0 restent ouvertes avant Stable."
            }
          ],
          cmdLabel: "PowerShell — Vérification SHA-256",
          cmd: "Get-FileHash .\\Reconcilia-Excel-2.0.0rc4-TXT.zip, .\\Reconcilia-Studio-2.0.0rc4-TXT.zip -Algorithm SHA256\nGet-Content .\\SHA256SUMS.txt"
        }
      ],
      govTitle: "Notes de version, Licences & Sécurité",
      govLead: "Statut 2.0.0rc4, propriété intellectuelle et inventaire des composants tiers.",
      govCards: [
        {
          title: "Points clés 2.0.0rc4 & Licence",
          body: "Inclut le durcissement F01–F06, l’interface Studio 5+1 et l’installation trilingue TR/EN/FR. Le code conserve la mention « All Rights Reserved » en attendant l’attribution officielle de licence et la signature RT-25."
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
        ["PySide6-Essentials, shiboken6", "Interface Studio (Qt)", "LGPL-3.0-only", "Revue de conformité en attente"]
      ],
      footerNote: "Version candidate 2.0.0rc4 · 100 % Hors ligne · Aperçus synthétiques uniquement"
    }
  };

  var state = {
    lang: "tr",
    screenFilter: "all",
    activeDocTab: "install",
    manifest: {
      version: "2.0.0rc4",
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
        var head = el("div", "pkg-head");
        head.appendChild(el("h3", "pkg-name", pkgName));
        var sizeText = typeof pkg.bytes === "number" ? pkg.bytes.toLocaleString(state.lang) + " " + t.bytesSuffix : "-";
        head.appendChild(el("span", "pkg-size", sizeText));
        card.appendChild(head);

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
    var verifyCmd =
      "Get-FileHash .\\Reconcilia-Excel-2.0.0rc4-TXT.zip, .\\Reconcilia-Studio-2.0.0rc4-TXT.zip, .\\SHA256SUMS.txt, .\\CHANGELOG.txt -Algorithm SHA256\nGet-Content .\\SHA256SUMS.txt";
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
          version: data.version || "2.0.0rc4",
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
