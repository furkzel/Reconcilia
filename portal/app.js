"use strict";

const copy = {
  en: {
    title: "Downloads", intro: "Offline tools for recurring Excel transfers and actuarial reconciliation.",
    pending: "Distribution is pending approval.", unavailable: "Source ZIP unavailable",
    preview: "Local review copy. Distribution is pending approval.", available: "Approved source packages",
    download: "Download TXT source ZIP",
    excel: "Use a saved set, run preflight, reconcile and transfer in desktop Excel with native VBA.",
    excelReq: "Requires approved Microsoft Excel for Windows and a separately supplied signed workbook.",
    studio: "Inspect, transfer and reconcile Excel files in an offline Windows desktop app.",
    studioReq: "Requires approved CPython 3.12 or 3.13 for Windows x64 and a separate verified wheelhouse.",
    setupTitle: "Set up and run a transfer",
    setup: "Extract the source ZIP to a new folder and read the included quick start. Ask your installation contact for the approved workbook or wheelhouse.",
    run: "Activate a saved set, select the current files, review preflight, and approve the transfer. Open History to undo a verified transfer.",
    notesTitle: "Candidate notes",
    notes: "RC4 updates the daily Excel and Studio workflows and adds a text-source distribution route. Shared writes require verification in the approved environment.",
  },
  tr: {
    title: "İndirmeler", intro: "Düzenli Excel aktarımları ve aktüeryal mutabakat için çevrimdışı araçlar.",
    pending: "Dağıtım onay bekliyor.", unavailable: "Kaynak ZIP henüz kullanılamıyor",
    preview: "Yerel inceleme kopyası. Dağıtım onay bekliyor.", available: "Onaylı kaynak paketleri",
    download: "TXT kaynak ZIP dosyasını indir",
    excel: "Kayıtlı bir set kullanın, ön kontrolü yapın, mutabakatı inceleyin ve Excel masaüstünde VBA ile aktarın.",
    excelReq: "Onaylı Windows Microsoft Excel ve ayrı olarak sağlanan imzalı çalışma kitabı gerekir.",
    studio: "Çevrimdışı Windows masaüstü uygulamasında Excel dosyalarını inceleyin, aktarın ve mutabakat yapın.",
    studioReq: "Windows x64 için onaylı CPython 3.12 veya 3.13 ve ayrı doğrulanmış wheel deposu gerekir.",
    setupTitle: "Kurulum ve aktarım",
    setup: "Kaynak ZIP dosyasını yeni bir klasöre çıkarıp hızlı başlangıç kılavuzunu okuyun. Onaylı çalışma kitabını veya wheel deposunu kurulum sorumlusundan isteyin.",
    run: "Bir seti etkinleştirin, güncel dosyaları seçin, ön kontrolü inceleyin ve aktarımı onaylayın. Doğrulanmış aktarımı Geçmiş'ten geri alın.",
    notesTitle: "Sürüm adayı notları",
    notes: "RC4, Excel ve Studio'daki günlük iş akışlarını yeniler ve TXT kaynak dağıtımı ekler. Paylaşılan konumlara yazmak için onaylı ortamda doğrulama gerekir.",
  },
  fr: {
    title: "Téléchargements", intro: "Outils hors ligne pour les transferts Excel récurrents et le rapprochement actuariel.",
    pending: "La distribution est en attente d’autorisation.", unavailable: "Archive source indisponible",
    preview: "Copie locale pour examen. La distribution est en attente d’autorisation.", available: "Archives sources approuvées",
    download: "Télécharger l’archive source TXT",
    excel: "Utilisez un jeu enregistré, contrôlez, rapprochez et transférez les données dans Excel avec VBA natif.",
    excelReq: "Excel pour Windows approuvé et un classeur signé fourni séparément sont requis.",
    studio: "Examinez, transférez et rapprochez des fichiers Excel dans une application Windows hors ligne.",
    studioReq: "CPython 3.12 ou 3.13 approuvé pour Windows x64 et un dépôt séparé de roues vérifiées sont requis.",
    setupTitle: "Installer et lancer un transfert",
    setup: "Extrayez l’archive source dans un nouveau dossier et lisez le guide de démarrage. Demandez le classeur ou le dépôt de roues approuvé à votre responsable.",
    run: "Activez un jeu, sélectionnez les fichiers, examinez le contrôle préalable et confirmez le transfert. Utilisez l’historique pour annuler un transfert vérifié.",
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
    await Promise.all(["excel", "studio"].map(async edition => {
      const item = artifact(edition);
      if (!item) return;
      try {
        const response = await fetch(`./${item.path}`, { method: "HEAD" });
        if (response.ok && Number(response.headers.get("content-length")) === item.bytes) localFiles.add(item.path);
      } catch {
        // Keep the unavailable state when the local host cannot serve this archive.
      }
    }));
  }
  render();
}).catch(() => {});
