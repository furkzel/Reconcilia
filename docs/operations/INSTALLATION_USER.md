# Reconcilia 2.0.0rc5 Kurulum Kılavuzu / Installation Guide / Guide d’installation

> **Aday Sürüm / Release Candidate (`2.0.0rc5`)**  
> Reconcilia Studio kaynak arşivi (`Reconcilia-Studio-2.0.0rc5-TXT.zip` — yalnızca düz metin kaynak) ile üçüncü taraf bağımlılık deposu (`wheels.zip` — MIT / BSD-2-Clause / LGPL-3.0-only açık kaynak wheel paketleri ve tam lisans metinleri) birbirinden ayrıdır. Excel `.xlsm` çalışma kitabı yönetilen kurumsal ortamlarda `RT-25` kod imzalama gerektirir.  
> **Güvenlik sınırı:** Hiçbir durumda Excel makro güvenliğini devre dışı bırakmayın veya `Mark-of-the-Web` (`Unblock-File`) korumasını toplu ya da izinsiz biçimde aşmayın; kurum dışı/imzasız uyarısı alırsanız IT / Bilgi Güvenliği onayını bekleyin.

---

## Türkçe (TR)

### 1. İndirme ve SHA-256 Bütünlük Doğrulaması

Yetkili dağıtım kanalından indirilen tüm dosyaların SHA-256 özetini `SHA256SUMS.txt` ile doğrulayın:

```powershell
Get-FileHash .\Reconcilia-Excel-2.0.0rc5-TXT.zip, .\Reconcilia-Studio-2.0.0rc5-TXT.zip, .\wheels.zip, .\SHA256SUMS.txt, .\CHANGELOG.txt -Algorithm SHA256
Get-Content .\SHA256SUMS.txt
```

### 2. Reconcilia Excel (VBA) Kurulumu ve İlk Kontrol

- **Önkoşullar:** Windows 10/11 x64, onaylı Microsoft Excel Masaüstü (VBA etkin).
- Kurumsal ortamda **imzalı `.xlsm`** gerekir (`docs/operations/CORPORATE_SIGNING_WORKFLOW.md`). Excel makroları engellerse küresel makro güvenliğini kapatmayın; IT ekibinden imzalı çalışma kitabı isteyin.
- İlk denemeyi daima `scripts/build_operator_fixture.py` ile üretilen sentetik veriyle yapın ve **Geri Al (Undo)** adımını doğrulayın.

### 3. Reconcilia Studio — 2 ZIP Kurulum, Günlük Başlatma ve Onarım

- **Önkoşullar:** Windows 10/11 x64 ve onaylı **CPython 3.12, 3.13 veya 3.15 (win_amd64)** (Python 3.14 desteklenmez).
- Yalnızca iki arşiv indirmeniz yeterlidir:
  1. `Reconcilia-Studio-2.0.0rc5-TXT.zip` (yerelde `reconcilia.zip` olarak kaydedilebilir)
  2. `wheels.zip` (8 adet SHA-256 kilitli çalışma zamanı wheel dosyası + LGPL-3.0 / GPL-3.0 / MIT / BSD lisans belgeleri)

```powershell
$root = "C:\Work\Reconcilia"

Expand-Archive -LiteralPath "$root\reconcilia.zip" -DestinationPath "$root\Reconcilia"
Expand-Archive -LiteralPath "$root\wheels.zip" -DestinationPath "$root\wheels"
Set-Location "$root\Reconcilia"

# 1) Ortam ve wheel deposu ön kontrolü (değişiklik yapmaz)
python -B .\Reconcilia.txt --check --wheelhouse "$root\wheels" --lang tr

# 2) İnternetsiz kurulum (.venv) ve Studio Masaüstünü başlatma
python -B .\Reconcilia.txt --wheelhouse "$root\wheels" --lang tr
```

- **Günlük başlatma (kurulumdan sonra `--wheelhouse` gerekmez):**

```powershell
python -B "C:\Work\Reconcilia\Reconcilia\Reconcilia.txt" --lang tr
```

- **Onarım (Repair) ve Kaldırma:** Mevcut setleri ve işlem geçmişini (`workspace/`) koruyarak `.venv` ortamını onarmak için `python -B .\Reconcilia.txt --repair --wheelhouse "$root\wheels" --lang tr` çalıştırın. Kurulum sistem `PATH` veya Windows kayıt defterine yazmaz; kaldırmak için kurulum kökünü (`%LOCALAPPDATA%\Reconcilia\Studio`) ve açılan klasörleri silmek yeterlidir.

---

## English (EN)

### 1. Download & SHA-256 Verification

Verify downloaded archives against `SHA256SUMS.txt` before extracting:

```powershell
Get-FileHash .\Reconcilia-Excel-2.0.0rc5-TXT.zip, .\Reconcilia-Studio-2.0.0rc5-TXT.zip, .\wheels.zip, .\SHA256SUMS.txt, .\CHANGELOG.txt -Algorithm SHA256
Get-Content .\SHA256SUMS.txt
```

### 2. Reconcilia Excel (VBA) Prerequisites

- **Prerequisites:** Windows 10/11 x64, approved Microsoft Excel Desktop (VBA enabled). Managed environments require an `RT-25`-signed `.xlsm` workbook (`docs/operations/CORPORATE_SIGNING_WORKFLOW.md`). Never weaken macro security or bulk-bypass Mark-of-the-Web.

### 3. Reconcilia Studio — Two-ZIP Offline Install & Daily Launch

- **Prerequisites:** Windows 10/11 x64 and approved **CPython 3.12, 3.13, or 3.15 (win_amd64)** (Python 3.14 unsupported).
- Download both archives: `Reconcilia-Studio-2.0.0rc5-TXT.zip` (plain-text source, e.g. saved as `reconcilia.zip`) and `wheels.zip` (8 hash-locked offline wheels + GNU LGPL-3.0 / GPL-3.0 / MIT / BSD license notices).

```powershell
$root = "C:\Work\Reconcilia"

Expand-Archive -LiteralPath "$root\reconcilia.zip" -DestinationPath "$root\Reconcilia"
Expand-Archive -LiteralPath "$root\wheels.zip" -DestinationPath "$root\wheels"
Set-Location "$root\Reconcilia"

# 1) Non-destructive environment and wheelhouse check
python -B .\Reconcilia.txt --check --wheelhouse "$root\wheels" --lang en

# 2) Offline install into isolated .venv and launch Desktop UI
python -B .\Reconcilia.txt --wheelhouse "$root\wheels" --lang en
```

- **Daily startup (after initial setup, omit `--wheelhouse`):**

```powershell
python -B "C:\Work\Reconcilia\Reconcilia\Reconcilia.txt" --lang en
```

- **Repair & Removal:** Run `python -B .\Reconcilia.txt --repair --wheelhouse "$root\wheels" --lang en` to rebuild the virtual environment while preserving `workspace/` and transaction history. No global `PATH` or registry changes are made.

---

## Français (FR)

### 1. Téléchargement et vérification SHA-256

```powershell
Get-FileHash .\Reconcilia-Excel-2.0.0rc5-TXT.zip, .\Reconcilia-Studio-2.0.0rc5-TXT.zip, .\wheels.zip, .\SHA256SUMS.txt, .\CHANGELOG.txt -Algorithm SHA256
Get-Content .\SHA256SUMS.txt
```

### 2. Reconcilia Studio — Installation hors ligne en 2 ZIP

- **Prérequis :** Windows 10/11 x64 et **CPython 3.12, 3.13 ou 3.15 (win_amd64)** (Python 3.14 non pris en charge).

```powershell
$root = "C:\Work\Reconcilia"

Expand-Archive -LiteralPath "$root\reconcilia.zip" -DestinationPath "$root\Reconcilia"
Expand-Archive -LiteralPath "$root\wheels.zip" -DestinationPath "$root\wheels"
Set-Location "$root\Reconcilia"

python -B .\Reconcilia.txt --check --wheelhouse "$root\wheels" --lang fr
python -B .\Reconcilia.txt --wheelhouse "$root\wheels" --lang fr
```

- **Lancement quotidien (sans `--wheelhouse`) :**

```powershell
python -B "C:\Work\Reconcilia\Reconcilia\Reconcilia.txt" --lang fr
```

- **Réparation :** Exécutez `python -B .\Reconcilia.txt --repair --wheelhouse "$root\wheels" --lang fr` pour réparer `.venv` tout en conservant `workspace/` et l’historique.
