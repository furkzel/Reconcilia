const copy = {
en: [
"Install","Guide","License","Know what reached the ledger.",
"Map actuarial spreadsheets, review exceptions and reconcile what was written. Use local files or approved SMB drives (mapped or UNC), with one writer per target.",
"Get Reconcilia 3.0 →","Studio / Synthetic transfer · 100 rows verified · select to enlarge",
"Use an isolated Windows x64 CPython environment (3.12, 3.13 or 3.15, excluding 3.14). If PyPI is not listed yet, use the offline files below.",
"Offline, extract the Studio TXT kit. Extract the approved binary wheels.zip into a folder named wheels beside the extracted Studio directory. From the Studio directory run",
"Independent VBA source for desktop Excel on Windows. An authorized preparer must compile and test the workbook. Managed use requires RT-25 signing and internal approval. No signed XLSM is supplied.",
"Compare each downloaded file with SHA256SUMS.txt before extracting. Check corporate policy before running any code.",
"Prefer version 2.0.1? Keep your existing installation ↗",
"01   Map and verify","Select sheets and a saved set. Check text identifiers, dates, amounts and currency. Review filters and warnings before approval. Compare eligible, written and verified rows and the reconciliation difference. Export the XLSX receipt for exact values.",
"02   Interpret the evidence","Studio A7 uses verified receipts and A8 uses audit history. Other templates read the source. For a current snapshot, open the closed target separately as a source. Rerun after changes. Historical row profiles are unavailable. Use incremental data and an explicit cutoff for A4. A9 in the GUI has no exposure frequency.",
"03   Protect the workspace","Local App Data / Reconcilia holds separate histories in Studio-v3/workspace (offline) and Workspace-v3 (PyPI). Close Studio before backing up the whole folder. Resolve pending recovery in History. Use --check or --repair with the original offline kit. Never edit the same target concurrently.",
"04   Prepare Excel","In an approved test workbook with a Panel sheet, remove the final .txt extension from VBA source copies. Import Sozluk.cls and the .bas modules. Place the Panel and ThisWorkbook code bodies in their document modules. Compile, run SifirdanKur and save an XLSM. Test on copies.",
"First-party code, brand and documents are proprietary. Official GitHub, PyPI and offline copies may be installed for internal evaluation. Production, modification and redistribution require separate permission.",
"Third-party rights remain intact. The wheelhouse contains MIT, BSD and LGPL components, notices, GPL and LGPL texts and a source offer. LGPL libraries may be replaced or relinked."
],
tr: [
"Kurulum","Kılavuz","Lisans","Hedefe ne yazıldığını görün.",
"Aktüeryal tabloları eşleştirin, uyarıları inceleyin ve yazılan tutarları mutabakatla doğrulayın. Yerel dosyaları veya onaylı SMB paylaşımlarını (eşlenmiş sürücü ya da UNC) kullanın. Her hedefe tek oturum yazsın.",
"Reconcilia 3.0’ı edinin →","Studio / Sentetik aktarım · 100 satır doğrulandı · büyütmek için seçin",
"Yalıtılmış Windows x64 CPython 3.12, 3.13 veya 3.15 kullanın. 3.14 desteklenmez. PyPI kaydı henüz yoksa çevrimdışı dosyaları kullanın.",
"Studio TXT paketini açın. Onaylı ikili wheels.zip paketini Studio klasörünün yanındaki wheels klasörüne çıkarın. Studio dizininde çalıştırın",
"Windows masaüstü Excel için bağımsız VBA kaynağı. Yetkili uzman kitabı derleyip sınamalıdır. Kurumsal kullanım RT-25 imzası ve kurum onayı gerektirir. İmzalı XLSM sunulmaz.",
"Açmadan önce her dosyanın özetini SHA256SUMS.txt ile karşılaştırın. Kurum politikasını izleyin.",
"Mevcut 2.0.1 sürümünü kullanmaya devam edin ↗",
"01   Eşleştirme ve doğrulama","Sayfaları ve seti seçin. Metin kodlarını, tarihleri, tutarı ve para birimini denetleyin. Onaydan önce filtreleri ve uyarıları inceleyin. Uygun, yazılan ve doğrulanan satırlarla mutabakat farkını karşılaştırın. Kesin değerler için XLSX makbuzunu alın.",
"02   Sonuçları yorumlama","Studio A7 doğrulanmış makbuzu, A8 denetim geçmişini kullanır. Diğer şablonlar kaynağı okur. Güncel hedefi kapatıp ayrı kaynak olarak açın. Değişiklikten sonra yineleyin. Geçmiş satır profili yoktur. A4 için artımlı veri ve açık değerleme tarihi gerekir. A9 arayüzünde maruziyet bazlı frekans yoktur.",
"03   Çalışma alanını koruma","Yerel uygulama verilerinde Reconcilia altında Studio-v3/workspace (çevrimdışı) ve Workspace-v3 (PyPI) geçmişleri ayrıdır. Tüm klasörü yedeklemeden önce Studio’yu kapatın. Geçmiş bölümünde kurtarmayı tamamlayın. Özgün paketle --check veya --repair kullanın. Aynı hedefi eşzamanlı düzenlemeyin.",
"04   Excel hazırlığı","Panel sayfası olan onaylı test kitabında VBA kopyalarının son .txt uzantısını kaldırın. Sozluk.cls ve .bas modüllerini içe alın. Panel ve ThisWorkbook kodlarını ilgili belge modüllerine koyun. Derleyin, SifirdanKur çalıştırın ve XLSM olarak kaydedin. Kopyalarda sınayın.",
"Kod, marka ve belgelerin tüm hakları saklıdır. Resmî GitHub, PyPI ve çevrimdışı kopyaları kurum içi değerlendirme için kurulabilir. Üretim, değişiklik ve yeniden dağıtım ayrı izin gerektirir.",
"Üçüncü taraf hakları korunur. Wheel arşivinde MIT, BSD ve LGPL bileşenleri, bildirimler, GPL ve LGPL metinleri ve kaynak teklifi bulunur. LGPL kitaplıkları değiştirilebilir veya yeniden bağlanabilir."
],
fr: [
"Installation","Guide","Licence","Vérifiez chaque transfert.",
"Associez les colonnes, examinez les alertes et rapprochez les montants inscrits. Utilisez des fichiers locaux ou un partage SMB autorisé (lecteur réseau ou UNC), avec un seul rédacteur par cible.",
"Obtenir Reconcilia 3.0 →","Studio / Transfert fictif · 100 lignes vérifiées · agrandir",
"Utilisez un environnement isolé Windows x64 CPython 3.12, 3.13 ou 3.15. La version 3.14 est exclue. Si le projet est absent de PyPI, utilisez les fichiers hors ligne.",
"Extrayez le kit TXT Studio puis les binaires approuvés de wheels.zip dans un dossier wheels à côté du dossier Studio. Depuis le dossier Studio, lancez",
"Sources VBA autonomes pour Excel sous Windows. Une personne autorisée doit compiler et tester le classeur. Le déploiement géré exige la signature RT-25 et une validation interne. Aucun XLSM signé fourni.",
"Comparez les empreintes avec SHA256SUMS.txt avant extraction. Respectez les règles internes.",
"Conserver la version 2.0.1 ↗",
"01   Associer et vérifier","Sélectionnez les feuilles et le profil. Vérifiez les codes texte, dates, montants et devises. Examinez les filtres et alertes avant validation. Comparez les lignes éligibles, écrites et vérifiées ainsi que les écarts. Exportez le reçu XLSX.",
"02   Interpréter les résultats","Studio A7 lit le reçu vérifié et A8 le journal. Les autres modèles lisent la source. Pour un instantané, ouvrez la cible fermée comme source séparée. Relancez après modification. Pas de profil historique des lignes. A4 exige des flux incrémentaux et une date explicite. A9 graphique ne calcule pas la fréquence par exposition.",
"03   Protéger les données","Sous Reconcilia dans les données locales, les historiques sont distincts dans Studio-v3/workspace (hors ligne) et Workspace-v3 (PyPI). Fermez Studio avant de sauvegarder le dossier entier. Terminez la récupération dans l’historique. Utilisez --check ou --repair avec le kit initial. Évitez toute écriture simultanée.",
"04   Préparer Excel","Dans un classeur de test autorisé avec une feuille Panel, retirez le suffixe .txt des copies VBA. Importez Sozluk.cls et les modules .bas. Placez le code de Panel et ThisWorkbook dans les modules correspondants. Compilez, lancez SifirdanKur et enregistrez en XLSM. Testez sur copies.",
"Code, marque et documentation propriétaires. Installation des copies officielles GitHub, PyPI ou hors ligne pour évaluation interne. Production, modification et redistribution sur autorisation distincte.",
"Les droits des tiers sont préservés. L’archive contient des composants MIT, BSD et LGPL, les avis, les textes GPL et LGPL et une offre de sources. Les bibliothèques LGPL peuvent être remplacées ou reliées."
]};
const query = new URLSearchParams(location.search).get("lang");
const lang = Object.hasOwn(copy, query) ? query : "en";
document.documentElement.lang = lang;
const words = copy[lang];
const byId = id => document.getElementById(id);
document.querySelectorAll("[data-i]").forEach(el => el.textContent = words[el.dataset.i]);
document.querySelectorAll("#langs a").forEach(a => {
  if (a.textContent.toLowerCase() === lang) a.setAttribute("aria-current","page");
  a.onclick = () => { a.hash = location.hash; };
});
for(let i=12;i<20;i+=2){
  const row=document.createElement("details");
  row.open=i===12;
  for(const tag of ["summary","p"]){
    const el=document.createElement(tag);
    el.textContent=words[tag==="summary"?i:i+1];
    row.append(el);
  }
  byId("manual").append(row);
}
function repository(url){
  byId("git").href=url;
  byId("legacy").href=url+"/releases/tag/v2.0.1";
  byId("terms").href=url+"/blob/v3.0.1/LICENSE_NOTICE.md";
}
if(location.hostname.endsWith(".github.io")) repository("https://github.com/"+location.hostname.split(".")[0]+"/Reconcilia");
fetch("manifest.json").then(r=>r.json()).then(m=>{
  if(!m.publication_authorized || !m.downloads_enabled || m.version!=="3.0.1") return;
  for(const pkg of m.packages){
    const url=new URL(pkg.approved_url);
    if(url.origin!=="https://github.com" || !url.pathname.endsWith("/Reconcilia/releases/download/v3.0.1/"+pkg.name)) continue;
    repository(url.href.split("/releases/")[0]);
    const a=document.createElement("a");
    a.href=url.href;
    a.textContent=pkg.name;
    byId(pkg.name.includes("Excel")?"excel":pkg.name.endsWith(".zip")?"studio":"checks").append(a);
  }
}).catch(()=>{byId("studio").textContent="Release manifest unavailable";});
