(function () {
  "use strict";
  const STRINGS = {
    tr: {
      subtitle: "Aktüeryal Veri Operasyonları — Çevrimdışı Dağıtım Portalı",
      secGuaranteesTitle: "Kurumsal Güvenlik ve Çevrimdışı Garanti",
      secGuaranteesBody:
        "Reconcilia Excel ve Reconcilia Studio tamamen çevrimdışı çalışır. Veri yüklemesi, telemetri veya harici API bağlantısı yoktur.",
      cardExcelTitle: "Reconcilia Excel (Bağımsız Native VBA)",
      cardExcelBody:
        "Sıfır harici bağımlılık. Aktif set şeridi, .rset.json v2 uyumu, K01–K30 kontrolleri, kesin Decimal mutabakat, R2-CELL-v1 SHA-256 ve A1–A9 analiz.",
      cardStudioTitle: "Reconcilia Studio (Çevrimdışı Python Masaüstü)",
      cardStudioBody:
        "Polars + fastexcel + PySide6-Essentials ile 5+1 minimal arayüz, Set Kütüphanesi, WAL kurtarma ve Python 3.12/3.13 çevrimdışı wheelhouse kurulumu.",
      secManifestTitle: "Sürüm & Doğrulama Manifestosu",
    },
    en: {
      subtitle: "Actuarial Data Operations — Offline Distribution Portal",
      secGuaranteesTitle: "Enterprise Security & Offline Guarantees",
      secGuaranteesBody:
        "Reconcilia Excel and Reconcilia Studio operate 100% offline with zero data uploads, zero telemetry, and zero external API dependencies.",
      cardExcelTitle: "Reconcilia Excel (Standalone Native VBA)",
      cardExcelBody:
        "Zero runtime dependencies. Active set ribbon, .rset.json v2 portability, K01–K30 controls, exact Decimal reconciliation, R2-CELL-v1 SHA-256, and A1–A9 analytics.",
      cardStudioTitle: "Reconcilia Studio (Offline Python Desktop)",
      cardStudioBody:
        "Polars + fastexcel + PySide6-Essentials with a 5+1 Functional Minimalism workspace, Set Library, recoverable WAL ledger, and Python 3.12/3.13 air-gapped wheelhouse.",
      secManifestTitle: "Release & Verification Manifest",
    },
  };

  function setLang(lang) {
    const d = STRINGS[lang] || STRINGS.tr;
    document.documentElement.lang = lang;
    document.getElementById("subtitle").textContent = d.subtitle;
    document.getElementById("sec-guarantees-title").textContent = d.secGuaranteesTitle;
    document.getElementById("sec-guarantees-body").textContent = d.secGuaranteesBody;
    document.getElementById("card-excel-title").textContent = d.cardExcelTitle;
    document.getElementById("card-excel-body").textContent = d.cardExcelBody;
    document.getElementById("card-studio-title").textContent = d.cardStudioTitle;
    document.getElementById("card-studio-body").textContent = d.cardStudioBody;
    document.getElementById("sec-manifest-title").textContent = d.secManifestTitle;
  }

  document.getElementById("btn-tr").addEventListener("click", function () { setLang("tr"); });
  document.getElementById("btn-en").addEventListener("click", function () { setLang("en"); });

  fetch("manifest.json")
    .then(function (r) { return r.json(); })
    .then(function (data) {
      document.getElementById("manifest-box").innerHTML = "<code>" + JSON.stringify(data, null, 2) + "</code>";
    })
    .catch(function () {
      document.getElementById("manifest-box").textContent = "Offline bundle manifest unavailable over file:// preview.";
    });

  setLang("tr");
})();
