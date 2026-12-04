# Reconcilia 2.0.0rc4 kurulum kılavuzu

[English](#english) · [Français](#français)

## Türkçe

1. Kurulum sorumlusundan edisyonunuzun TXT kaynak ZIP dosyasını, beklenen SHA-256 değerini ve aşağıdaki onaylı önkoşulları alın. İndirdiğiniz arşivin özetini karşılaştırın.

   ```powershell
   Get-FileHash -Algorithm SHA256 -LiteralPath '.\Reconcilia-Studio-2.0.0rc4-TXT.zip'
   ```

2. **Excel:** Onaylı Windows masaüstü Excel’i ve ayrı kanaldan sağlanan imzalı `.xlsm` çalışma kitabını kullanın. Kitabı onaylı yerel klasörden açın. TXT arşivi VBA kaynaklarını içerir. Excel makroları engelliyorsa kurulum sorumlusuna iletin.
3. **Studio:** TXT arşivini boş bir klasöre çıkarın. Onaylı Windows x64 CPython **3.12 veya 3.13** ve ayrı wheel deposuyla, arşivin çıkarıldığı klasörde ilk çalıştırmayı yapın.

   ```powershell
   & '<onaylı-python.exe>' -B .\Reconcilia.txt --wheelhouse '<onaylı-wheel-klasörü>' --lang tr
   ```

   Studio pencereyi açtığında kurulum tamamlanır. Günlük kullanım için kurulum sorumlunuzun sağladığı kısayolu kullanın. Aynı kurulum için PowerShell’den tekrar açarken `--wheelhouse` parametresi isteğe bağlıdır. İlk kurulum ve onarım için wheel deposunu elinizde tutun.
4. İlk denemede sentetik dosyalar kullanın. Kayıtlı seti etkinleştirin, kaynak ve hedefi seçin, ön kontrolü inceleyip aktarımı onaylayın. Excel’de `Yenile → Eşleştir → Ön Kontrol → Aktar` adımlarını izleyin. Doğrulanmış son aktarım için **Geri Al** seçeneğini kullanın.

Dosya özeti uyuşmazsa, onaylı bileşen eksikse veya uygulama kurtarma isterse durun. Destek için edisyonu, sürümü ve ekrandaki uyarıyı iletin. Hedefi ve kurtarma kanıtlarını koruyun. Ayrıntılı günlük işlemler arşivdeki `TEAM_QUICK_START.txt` dosyasında yer alır.

## English

1. Obtain the TXT source ZIP, its expected SHA-256, and the approved prerequisites from your installation contact. Verify the ZIP with PowerShell’s `Get-FileHash -Algorithm SHA256 -LiteralPath '<archive.zip>'`.
2. **Excel:** Use approved Microsoft Excel for Windows and the signed `.xlsm` supplied separately. Open the workbook from the approved local folder. The TXT ZIP contains VBA source. Contact your installer if Excel blocks the macros.
3. **Studio:** Extract the TXT ZIP into an empty folder. From that folder use approved Windows x64 CPython **3.12 or 3.13** and the separate wheelhouse.

   ```powershell
   & '<approved-python.exe>' -B .\Reconcilia.txt --wheelhouse '<approved-wheelhouse>' --lang en
   ```

   Use the shortcut supplied by your installer for routine launches. Subsequent runs against the same installation only need the wheelhouse for repair.
4. Start with synthetic files. Activate a saved set, select the source and target, review preflight and approve Transfer. Use **Undo** for the last verified transfer.

Stop if a digest differs, a prerequisite is missing, or the app requests recovery. Preserve the target and recovery evidence and give support the edition, version and message. See `TEAM_QUICK_START.txt` in the archive.

## Français

1. Demandez à votre responsable l’archive ZIP des sources TXT, son empreinte SHA-256 et les prérequis approuvés. Vérifiez l’archive avec `Get-FileHash -Algorithm SHA256 -LiteralPath '<archive.zip>'` dans PowerShell.
2. **Excel** — utilisez Microsoft Excel pour Windows approuvé et le classeur `.xlsm` signé fourni séparément. Ouvrez le classeur depuis le dossier local approuvé. L’archive TXT contient les sources VBA. Si les macros sont bloquées, contactez votre responsable.
3. **Studio** — extrayez l’archive TXT dans un dossier vide. Depuis ce dossier, lancez le programme d’installation avec CPython **3.12 ou 3.13** approuvé pour Windows x64 et le dépôt de paquets `.whl` fourni séparément.

   ```powershell
   & '<python-approuvé.exe>' -B .\Reconcilia.txt --wheelhouse '<dépôt-approuvé>' --lang fr
   ```

   Utilisez ensuite le raccourci fourni par votre responsable. Le dépôt est nécessaire pour l’installation initiale et la réparation.
4. Commencez avec des fichiers synthétiques. Activez un jeu enregistré, choisissez la source et la cible, examinez le contrôle préalable et confirmez le transfert. Utilisez **Annuler le transfert** pour le dernier transfert vérifié.

Arrêtez si une empreinte diffère, si un prérequis manque ou si une récupération est demandée. Conservez le fichier cible et les preuves de récupération et transmettez à l’assistance l’édition, la version et le message. Le guide figure dans `TEAM_QUICK_START.txt` dans l’archive.
