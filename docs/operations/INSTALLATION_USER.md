# Reconcilia 2.0.0rc4 Kurulum Kılavuzu / Installation Guide / Guide d’installation

> **Aday Sürüm / Release Candidate (`2.0.0rc4`) — Üretim Yayını Onayı Bekliyor (`publication_authorized=false`)**  
> Bu kılavuz **yalnızca yetkili dahili / QA değerlendirmesi** içindir. Excel `.xlsm` çalışma kitabı şu anda **imzasızdır (unsigned)**; kurumsal dağıtımdan önce `RT-25` kod imzalama ve `LICENSE_NOTICE.md` / `LGPL-3.0` onayları tamamlanmalıdır.  
> **Güvenlik sınırı:** Hiçbir durumda Excel makro güvenliğini devre dışı bırakmayın veya `Mark-of-the-Web` (`Unblock-File`) korumasını toplu ya da izinsiz biçimde aşmayın; kurum dışı/imzasız uyarısı alırsanız IT / Bilgi Güvenliği onayını bekleyin.

---

## Türkçe (TR)

### 1. İndirme ve SHA-256 Bütünlük Doğrulaması

Yalnızca yetkili dağıtım kanalınızdan alınan `.zip` ve `.txt` dosyalarını kullanın:

```powershell
Get-FileHash .\Reconcilia-Excel-2.0.0rc4-TXT.zip, .\Reconcilia-Studio-2.0.0rc4-TXT.zip, .\SHA256SUMS.txt, .\CHANGELOG.txt -Algorithm SHA256
Get-Content .\SHA256SUMS.txt
```

Her iki paketin SHA-256 özetinin `SHA256SUMS.txt` ile birebir eşleştiğini doğrulamadan kurulum yapmayın.

### 2. Reconcilia Excel (VBA) Kurulumu ve İlk Kontrol

- **Önkoşullar:** Windows 10/11 x64, onaylı Microsoft Excel Masaüstü (VBA etkin).
- Kurumsal ortamda **imzalı `Reconcilia_Excel_2.0.0rc4.xlsm`** gerekir. İndirilen veya oluşturulan dosya imzasızsa Excel açılışında makroları engeller — bu durumda kurumsal imzalı kopya için IT ekibine başvurun.
- İsteğe bağlı olarak TXT kaynağından derleme yalnızca dahili geliştirme/doğrulama ortamında yapılır; kaynak dosyaları boş bir çalışma klasörüne çıkarın (`Reconcilia-Excel-2.0.0rc4-TXT.zip`) ve `docs/operations/CORPORATE_SIGNING_WORKFLOW.md` prosedürünü izleyin.
- **İlk doğrulama:** İlk kez gerçek veri yerine `scripts/build_operator_fixture.py` ile üretilen sentetik test verisini açın, bir eşleştirme/aktarım deneyin ve **Geri Al (Undo)** adımının hedef sayfayı önceki durumuna döndürdüğünü doğrulayın.

### 3. Reconcilia Studio (Python Desktop + CLI) Kurulumu, Doğrulama ve Onarım

- **Önkoşullar:** Windows x64, onaylı **CPython 3.12 veya 3.13** (`python.org` / kurumsal paket; Python 3.14/3.15 desteklenmez) ve ayrı onaylı **wheel deposu (`--wheelhouse`)** (`PySide6-Essentials`, `polars`, `openpyxl`, `XlsxWriter`, `fastexcel`).
- `Reconcilia-Studio-2.0.0rc4-TXT.zip` arşivini **boş bir kurulum klasörüne** çıkarın (önerilen: yerel disk üzerinde `C:\Tools\ReconciliaStudio` gibi senkronize edilmeyen bir yol; ağ/SMB veya OneDrive klasörü önerilmez).

```powershell
# 1) Ortam ve wheel deposu ön kontrolü (değişiklik yapmaz)
& '<onaylı-python.exe>' -B .\Reconcilia.txt --check --wheelhouse '<onaylı-wheel-klasörü>'

# 2) Kurulumu gerçekleştir ve Desktop arayüzünü başlat
& '<onaylı-python.exe>' -B .\Reconcilia.txt --wheelhouse '<onaylı-wheel-klasörü>' --lang tr

# 3) Başlatmadan yalnızca kurulum veya mevcut kurulumu onarım (workspace/ ve install-logs/ korunur)
& '<onaylı-python.exe>' -B .\Reconcilia.txt --install-only --wheelhouse '<onaylı-wheel-klasörü>' --lang tr
& '<onaylı-python.exe>' -B .\Reconcilia.txt --repair --wheelhouse '<onaylı-wheel-klasörü>' --lang tr
```

- **İlk sentetik test:** Açılan Studio penceresinde gönderilen/üretilen sentetik fixture çalışma kitaplarını seçin -> **Preflight (Ön Kontrol)** çalıştırın -> küçük bir aktarımı onaylayın -> **History / Undo** sekmesinden işlemi geri alıp makbuzu (`receipt`) doğrulayın.
- **Kaldırma (Uninstall):** Studio yalnızca kurulum klasörü içindeki `.venv/`, `workspace/` ve `install-logs/` dizinlerini kullanır; sistem genelinde PATH, kayıt defteri veya global Python ortamını değiştirmez. Kaldırmak için `.venv/` ve uygulama klasörünü silmeniz yeterlidir (`workspace/` yedeğini gerekiyorsa önceden alın).

---

## English (EN)

### 1. Download & SHA-256 Integrity Verification

Use only the `.zip` and `.txt` packages obtained from your authorized distribution channel:

```powershell
Get-FileHash .\Reconcilia-Excel-2.0.0rc4-TXT.zip, .\Reconcilia-Studio-2.0.0rc4-TXT.zip, .\SHA256SUMS.txt, .\CHANGELOG.txt -Algorithm SHA256
Get-Content .\SHA256SUMS.txt
```

Do not proceed if any SHA-256 digest differs from `SHA256SUMS.txt`.

### 2. Reconcilia Excel (VBA) Installation & First Check

- **Prerequisites:** Windows 10/11 x64, approved Microsoft Excel Desktop (VBA enabled).
- Managed corporate workstations require a **signed `Reconcilia_Excel_2.0.0rc4.xlsm`**. If Excel blocks macros because the workbook is unsigned, request an Authenticode/VBE-signed build via IT following `docs/operations/CORPORATE_SIGNING_WORKFLOW.md`. Do not disable global macro policies or bypass Mark-of-the-Web checks.
- **First synthetic check:** Open a synthetic operator fixture first (never production insurer data), run Preflight and a small test transfer, and verify **Undo** restores the target sheet cleanly.

### 3. Reconcilia Studio (Python Desktop + CLI) Install, Repair & Uninstall

- **Prerequisites:** Windows x64, approved **CPython 3.12 or 3.13** (3.14/3.15 unsupported), and the separate offline **`--wheelhouse`** directory containing hash-locked `win_amd64` wheels.
- Extract `Reconcilia-Studio-2.0.0rc4-TXT.zip` into an **empty local directory** (avoid SMB network shares or cloud-sync folders for SQLite WAL safety).

```powershell
# 1) Pre-flight environment & wheelhouse check (read-only)
& '<approved-python.exe>' -B .\Reconcilia.txt --check --wheelhouse '<approved-wheelhouse>'

# 2) Install into local .venv and launch Reconcilia Studio
& '<approved-python.exe>' -B .\Reconcilia.txt --wheelhouse '<approved-wheelhouse>' --lang en

# 3) Install without launching, or repair .venv while preserving workspace/ and install-logs/
& '<approved-python.exe>' -B .\Reconcilia.txt --install-only --wheelhouse '<approved-wheelhouse>' --lang en
& '<approved-python.exe>' -B .\Reconcilia.txt --repair --wheelhouse '<approved-wheelhouse>' --lang en
```

- **First synthetic run:** Load synthetic source/target workbooks -> run **Preflight** -> confirm transfer -> inspect the **Receipt** and verify **Rollback / Undo** from **History**.
- **Uninstall:** Studio stays self-contained inside its extraction folder (`.venv/`, `workspace/`, `install-logs/`) with zero global PATH or registry changes. Back up `workspace/` if needed, then remove the folder.

---

## Français (FR)

### 1. Téléchargement et vérification SHA-256

Utilisez uniquement les fichiers `.zip` et `.txt` provenant de votre canal autorisé :

```powershell
Get-FileHash .\Reconcilia-Excel-2.0.0rc4-TXT.zip, .\Reconcilia-Studio-2.0.0rc4-TXT.zip, .\SHA256SUMS.txt, .\CHANGELOG.txt -Algorithm SHA256
Get-Content .\SHA256SUMS.txt
```

### 2. Reconcilia Excel (VBA) — Installation et premier contrôle

- **Prérequis :** Windows 10/11 x64 et Microsoft Excel Desktop approuvé (VBA autorisé).
- Les postes d’entreprise exigent un classeur **`Reconcilia_Excel_2.0.0rc4.xlsm` signé** (`docs/operations/CORPORATE_SIGNING_WORKFLOW.md`). Ne désactivez jamais la sécurité des macros et ne contournez pas Mark-of-the-Web ; sollicitez le support IT si le classeur n’est pas signé.
- **Premier essai synthétique :** Testez d’abord sur un jeu de données synthétique (jamais sur des données réelles), lancez le pré-contrôle, exécutez un transfert et vérifiez la fonction **Annuler (Undo)**.

### 3. Reconcilia Studio (Python Desktop + CLI) — Installation, réparation et désinstallation

- **Prérequis :** Windows x64, **CPython 3.12 ou 3.13** approuvé (3.14/3.15 non pris en charge) et le dossier hors ligne **`--wheelhouse`** contenant les paquets `.whl` `win_amd64` verrouillés par empreinte.
- Extrayez `Reconcilia-Studio-2.0.0rc4-TXT.zip` dans un **dossier local vide** (évitez les partages réseau SMB pour le journal SQLite WAL).

```powershell
# 1) Vérification préalable de Python et du wheelhouse
& '<python-approuve.exe>' -B .\Reconcilia.txt --check --wheelhouse '<dossier-wheelhouse>'

# 2) Installer dans .venv local et lancer l'interface Desktop
& '<python-approuve.exe>' -B .\Reconcilia.txt --wheelhouse '<dossier-wheelhouse>' --lang fr

# 3) Installer sans lancer ou réparer .venv en conservant workspace/ et install-logs/
& '<python-approuve.exe>' -B .\Reconcilia.txt --install-only --wheelhouse '<dossier-wheelhouse>' --lang fr
& '<python-approuve.exe>' -B .\Reconcilia.txt --repair --wheelhouse '<dossier-wheelhouse>' --lang fr
```

- **Désinstallation :** Tous les fichiers restent isolés dans le dossier d’installation (`.venv/`, `workspace/`, `install-logs/`), sans modification globale du `PATH` ni du registre Windows. Sauvegardez `workspace/` si nécessaire puis supprimez le dossier.
