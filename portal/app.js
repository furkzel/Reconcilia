"use strict";

const copy = {
  en: {
    title: "Downloads", intro: "Offline tools for recurring Excel transfers and actuarial reconciliation.",
    pending: "Distribution is pending approval.", unavailable: "Source ZIP unavailable",
    preview: "Local review copy. Distribution is pending approval.", available: "Approved source packages",
    download: "Download TXT source ZIP",
    sections: "On this page", installLink: "Installation", verifyLink: "Verify the archive",
    excel: "Use a saved set, run preflight, reconcile and transfer in desktop Excel with native VBA.",
    excelReq: "Requires approved Microsoft Excel for Windows and a separately supplied signed workbook.",
    studio: "Inspect, transfer and reconcile Excel files in an offline Windows desktop app.",
    studioReq: "Requires approved CPython 3.12 or 3.13 for Windows x64 and a separate verified wheelhouse.",
    setupTitle: "Set up and run a transfer",
    setup: "Extract the source ZIP to a new folder and read the included quick start. Ask your installation contact for the approved workbook or wheelhouse.",
    excelInstall: "Open the approved signed workbook in Microsoft Excel for Windows. Ask your installation contact for help if Excel blocks macros.",
    studioInstall: "Open PowerShell in the extracted Studio folder. Use the paths to your approved interpreter and offline wheelhouse.",
    studioCommand: "& '<approved-python.exe>' -B .\\Reconcilia.txt --wheelhouse '<approved-wheelhouse>' --lang en",
    studioFollowup: "Use the installed shortcut after setup. Keep the wheelhouse available for repair.",
    run: "Activate a saved set, select the current files, review preflight, and approve the transfer. Open History to undo a verified transfer.",
    verifyTitle: "Verify the source archive",
    verifyBody: "Compare the calculated SHA-256 with the value provided by your distribution channel before extracting the archive.",
    checksumLink: "Download SHA-256 list",
    notesTitle: "Candidate notes",
    notes: "RC4 updates the daily Excel and Studio workflows and adds a text-source distribution route. Shared writes require verification in the approved environment.",
  },
  tr: {
    title: "İndirmeler", intro: "Düzenli Excel aktarımları ve aktüeryal mutabakat için çevrimdışı araçlar.",
    pending: "Dağıtım onay bekliyor.", unavailable: "Kaynak ZIP henüz kullanılamıyor",
    preview: "Yerel inceleme kopyası. Dağıtım onay bekliyor.", available: "Onaylı kaynak paketleri",
    download: "TXT kaynak ZIP dosyasını indir",
    sections: "Bu sayfada", installLink: "Kurulum", verifyLink: "Arşivi doğrula",
    excel: "Kayıtlı bir set kullanın, ön kontrolü yapın, mutabakatı inceleyin ve Excel masaüstünde VBA ile aktarın.",
    excelReq: "Onaylı Windows Microsoft Excel ve ayrı olarak sağlanan imzalı çalışma kitabı gerekir.",
    studio: "Çevrimdışı Windows masaüstü uygulamasında Excel dosyalarını inceleyin, aktarın ve mutabakat yapın.",
    studioReq: "Windows x64 için onaylı CPython 3.12 veya 3.13 ve ayrı doğrulanmış wheel deposu gerekir.",
    setupTitle: "Kurulum ve aktarım",
    setup: "Kaynak ZIP dosyasını yeni bir klasöre çıkarıp hızlı başlangıç kılavuzunu okuyun. Onaylı çalışma kitabını veya wheel deposunu kurulum sorumlusundan isteyin.",
    excelInstall: "Onaylı imzalı çalışma kitabını Windows Microsoft Excel'de açın. Excel makroları engelliyorsa kurulum sorumlusuna başvurun.",
    studioInstall: "Studio arşivini çıkardığınız klasörde PowerShell'i açın. Onaylı Python yorumlayıcısının ve çevrimdışı wheel deposunun yollarını kullanın.",
    studioCommand: "& '<onaylı-python.exe>' -B .\\Reconcilia.txt --wheelhouse '<onaylı-wheel-klasörü>' --lang tr",
    studioFollowup: "Günlük kullanım için kurulum kısayolunu kullanın. Onarım için wheel deposunu saklayın.",
    run: "Bir seti etkinleştirin, güncel dosyaları seçin, ön kontrolü inceleyin ve aktarımı onaylayın. Doğrulanmış aktarımı Geçmiş'ten geri alın.",
    verifyTitle: "Kaynak arşivini doğrulayın",
    verifyBody: "Arşivi çıkarmadan önce hesaplanan SHA-256 değerini dağıtım kanalının verdiği değerle karşılaştırın.",
    checksumLink: "SHA-256 listesini indir",
    notesTitle: "Sürüm adayı notları",
    notes: "RC4, Excel ve Studio'daki günlük iş akışlarını yeniler ve TXT kaynak dağıtımı ekler. Paylaşılan konumlara yazmak için onaylı ortamda doğrulama gerekir.",
  },
  fr: {
    title: "Téléchargements", intro: "Outils hors ligne pour les transferts Excel récurrents et le rapprochement actuariel.",
    pending: "La distribution est en attente d’autorisation.", unavailable: "Archive source indisponible",
    preview: "Copie locale pour examen. La distribution est en attente d’autorisation.", available: "Archives sources approuvées",
    download: "Télécharger l’archive source TXT",
    sections: "Sur cette page", installLink: "Installation", verifyLink: "Vérifier l’archive",
    excel: "Utilisez un jeu enregistré, contrôlez, rapprochez et transférez les données dans Excel avec VBA natif.",
    excelReq: "Excel pour Windows approuvé et un classeur signé fourni séparément sont requis.",
    studio: "Examinez, transférez et rapprochez des fichiers Excel dans une application Windows hors ligne.",
    studioReq: "CPython 3.12 ou 3.13 approuvé pour Windows x64 et un dépôt séparé de roues vérifiées sont requis.",
    setupTitle: "Installer et lancer un transfert",
    setup: "Extrayez l’archive source dans un nouveau dossier et lisez le guide de démarrage. Demandez le classeur ou le dépôt de roues approuvé à votre responsable.",
    excelInstall: "Ouvrez le classeur signé dans Microsoft Excel pour Windows. Contactez votre responsable si Excel bloque les macros.",
    studioInstall: "Ouvrez PowerShell dans le dossier où vous avez extrait Studio. Indiquez les chemins de l’interpréteur approuvé et du dépôt de paquets hors ligne.",
    studioCommand: "& '<python-approuvé.exe>' -B .\\Reconcilia.txt --wheelhouse '<dépôt-approuvé>' --lang fr",
    studioFollowup: "Utilisez le raccourci après l’installation. Conservez le dépôt pour la réparation.",
    run: "Activez un jeu, sélectionnez les fichiers, examinez le contrôle préalable et confirmez le transfert. Utilisez l’historique pour annuler un transfert vérifié.",
    verifyTitle: "Vérifier l’archive source",
    verifyBody: "Avant l’extraction, comparez l’empreinte SHA-256 calculée à celle fournie par votre canal de distribution.",
    checksumLink: "Télécharger la liste SHA-256",
    notesTitle: "Notes sur la version candidate",
    notes: "RC4 actualise les opérations quotidiennes dans Excel et Studio et ajoute une distribution des sources au format TXT. L’écriture partagée exige une vérification dans l’environnement approuvé.",
  },
};

const localReview = ["localhost", "127.0.0.1", "[::1]"].includes(location.hostname)
  && new URLSearchParams(location.search).get("preview") === "1";
const buttons = [...document.querySelectorAll("[data-lang]")];
let language = "en";
let manifest;
const localFiles = new Set();

function artifact(edition) {
  if (manifest?.schema_version !== 1 || !Array.isArray(manifest.packages)
      || !/^\d+\.\d+\.\d+rc\d+$/.test(manifest.version)) return undefined;
  const name = `Reconcilia-${edition[0].toUpperCase()}${edition.slice(1)}-${manifest.version}-TXT.zip`;
  return manifest.packages.find(item => item && item.edition === edition && item.filename === name
    && item.path === `downloads/${name}` && /^[a-f0-9]{64}$/.test(item.sha256) && item.bytes > 0);
}

function downloadAddress(item) {
  if (localReview && localFiles.has(item.path)) return `./${item.path}`;
  if (manifest?.publication_authorized === true && typeof item.approved_url === "string") {
    try {
      const url = new URL(item.approved_url);
      if (url.protocol === "https:" && !url.username && !url.password && !url.search && !url.hash) {
        return url.href;
      }
    } catch {
      return undefined;
    }
  }
  return undefined;
}

function render() {
  const strings = copy[language];
  document.documentElement.lang = language;
  document.title = `Reconcilia · ${strings.title}`;
  for (const node of document.querySelectorAll("[data-copy]")) node.textContent = strings[node.dataset.copy];
  document.querySelector("#section-links").setAttribute("aria-label", strings.sections);
  for (const button of buttons) button.setAttribute("aria-pressed", String(button.dataset.lang === language));
  if (localReview) document.querySelector("#status").textContent = strings.preview;
  else if (["excel", "studio"].some(edition => {
    const item = artifact(edition);
    return item && downloadAddress(item);
  })) document.querySelector("#status").textContent = strings.available;
  for (const edition of ["excel", "studio"]) {
    const item = artifact(edition);
    const action = document.querySelector(`#${edition}-download`);
    document.querySelector(`#${edition}-sha`).textContent = item ? `SHA-256 ${item.sha256}` : "";
    action.textContent = strings.unavailable;
    const address = item && downloadAddress(item);
    if (address) {
      const link = document.createElement("a");
      link.href = address;
      link.download = item.filename;
      link.textContent = strings.download;
      action.replaceChildren(link);
    }
  }
  if (artifact("excel") || artifact("studio")) document.querySelector("#version").textContent = manifest.version;
  document.querySelector("#checksum-download").hidden = !localFiles.has("downloads/SHA256SUMS.txt");
}

for (const button of buttons) {
  button.addEventListener("click", () => {
    language = button.dataset.lang;
    render();
  });
}
render();
fetch("./manifest.json").then(response => {
  if (!response.ok) throw new Error("Manifest unavailable");
  return response.json();
}).then(async data => {
  manifest = data;
  if (localReview) {
    const files = ["excel", "studio"].map(artifact).filter(Boolean);
    if (files.length) files.push({ path: "downloads/SHA256SUMS.txt" });
    await Promise.all(files.map(async item => {
      try {
        const response = await fetch(`./${item.path}`, { method: "HEAD" });
        const length = Number(response.headers.get("content-length"));
        if (response.ok && length > 0 && (item.bytes === undefined || length === item.bytes)) {
          localFiles.add(item.path);
        }
      } catch {
        // Keep the unavailable state when the local host cannot serve this archive.
      }
    }));
  }
  render();
}).catch(() => {});
