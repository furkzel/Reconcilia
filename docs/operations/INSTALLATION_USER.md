# Reconcilia v2.0 Stable (2.0.0) — Kurulum Kılavuzu / Installation Guide / Guide d’installation

> Reconcilia Studio kaynak arşivi (`Reconcilia-Studio-2.0.0-TXT.zip`, yalnızca düz metin) ile üçüncü taraf çalışma zamanı deposu (`wheels.zip`, MIT / BSD-2-Clause / LGPL-3.0-only wheel paketleri ve lisans metinleri) ayrı dosyalardır. Excel `.xlsm` çalışma kitabı ayrı, yetkili bir dağıtım kapsamıdır ve yönetilen ortamlarda kurumsal kod imzası (`RT-25`) gerektirir.
> Makro güvenliğini kapatmayın, `Unblock-File` ile toplu engel kaldırmayın, yönetici hakkı, global `pip` veya `PATH` değişikliği kullanmayın.

---

## Türkçe (TR)

### 1. İndirme ve SHA-256 doğrulaması (açmadan önce)

```powershell
$root = "$HOME\Work"
Get-FileHash "$root\Reconcilia-Studio-2.0.0-TXT.zip", "$root\wheels.zip" -Algorithm SHA256
Get-Content "$root\SHA256SUMS.txt"
```

İki özet `SHA256SUMS.txt` içindekiyle birebir aynı olmalıdır. Farklıysa dosyaları açmayın ve yeniden indirin.

### 2. Onaylı Python seçimi

Desteklenen yorumlayıcılar: **Windows x64 CPython 3.12, 3.13 veya 3.15**. Python 3.14 ve diğer sürümler reddedilir. Birden çok Python varsa sürümü açıkça seçin (örnek: `py -3.13 -B ...`) veya onaylı `python.exe` dosyasının tam yolunu kullanın. `python --version` ile kontrol edin.

### 3. İlk kurulum (internetsiz, iki ZIP)

Her sürümü **yeni ve boş** bir klasöre açın:

```powershell
$root = "$HOME\Work"
Expand-Archive -LiteralPath "$root\Reconcilia-Studio-2.0.0-TXT.zip" -DestinationPath "$root\Reconcilia"
Expand-Archive -LiteralPath "$root\wheels.zip" -DestinationPath "$root\wheels"
python -B "$root\Reconcilia\Reconcilia.txt" --check --wheelhouse "$root\wheels" --lang tr
python -B "$root\Reconcilia\Reconcilia.txt" --wheelhouse "$root\wheels" --lang tr
```

`--check` hiçbir şeyi değiştirmez; yalnızca ortamı ve wheel deposunu doğrular. İkinci komut yerel `.venv` ortamını kurar ve uygulamayı açar.

### 4. Günlük başlatma

```powershell
python -B "$HOME\Work\Reconcilia\Reconcilia.txt" --lang tr
```

### 5. Yükseltme (2.0.0rc5 / 2.0.0rc6 → 2.0.0) ve onarım

Yeni paketi yeni bir klasöre açın ve onarım çalıştırın. `workspace/` (setler, işlem geçmişi, denetim kaydı, kurtarma kayıtları) korunur:

```powershell
python -B "$HOME\Work\Reconcilia\Reconcilia.txt" --repair --wheelhouse "$HOME\Work\wheels" --lang tr
```

Bundan sonra günlük başlatmada yeni klasördeki `Reconcilia.txt` dosyasını kullanın; eski paket, kurulu sürüm farklı olduğu için çalışmayı reddeder. Önceki doğrulanmış bir sürüme dönmek gerekirse, o sürümün kendi paketini ve `wheels.zip` dosyasını kullanarak aynı `--repair` komutunu çalıştırın.

### 6. Kaldırma

Kurulum yalnızca `%LOCALAPPDATA%\Reconcilia\Studio` altında çalışır ve kayıt defterine/PATH’e yazmaz. Kaldırmadan önce `workspace` klasörünü yedekleyin; ardından kurulum kökünü ve açtığınız klasörleri silin.

### 7. Excel sürümü

Onaylı Microsoft Excel (Windows) ve ayrı sağlanan imzalı çalışma kitabı gerekir (`docs/operations/CORPORATE_SIGNING_WORKFLOW.md`). İlk denemeyi sentetik veriyle yapın ve Geri Al adımını doğrulayın.

---

## English (EN)

### 1. Download and verify SHA-256 (before extracting)

```powershell
$root = "$HOME\Work"
Get-FileHash "$root\Reconcilia-Studio-2.0.0-TXT.zip", "$root\wheels.zip" -Algorithm SHA256
Get-Content "$root\SHA256SUMS.txt"
```

Both hashes must match `SHA256SUMS.txt` exactly. If not, do not extract; download again.

### 2. Choose the approved Python

Supported: **Windows x64 CPython 3.12, 3.13 or 3.15**. Python 3.14 and other versions are rejected. With several interpreters installed, select one explicitly (for example `py -3.13 -B ...`) or use the full path of the approved `python.exe`; check with `python --version`.

### 3. First installation (offline, two ZIPs)

Always extract into **new, empty** folders:

```powershell
$root = "$HOME\Work"
Expand-Archive -LiteralPath "$root\Reconcilia-Studio-2.0.0-TXT.zip" -DestinationPath "$root\Reconcilia"
Expand-Archive -LiteralPath "$root\wheels.zip" -DestinationPath "$root\wheels"
python -B "$root\Reconcilia\Reconcilia.txt" --check --wheelhouse "$root\wheels" --lang en
python -B "$root\Reconcilia\Reconcilia.txt" --wheelhouse "$root\wheels" --lang en
```

`--check` changes nothing; it only verifies the environment and the wheelhouse. The second command creates the local `.venv` and opens the application.

### 4. Daily start

```powershell
python -B "$HOME\Work\Reconcilia\Reconcilia.txt" --lang en
```

### 5. Upgrade (2.0.0rc5 / 2.0.0rc6 → 2.0.0) and repair

Extract the new package into a new folder and run repair. `workspace/` (sets, transaction history, audit trail, recovery records) is preserved:

```powershell
python -B "$HOME\Work\Reconcilia\Reconcilia.txt" --repair --wheelhouse "$HOME\Work\wheels" --lang en
```

From then on, start the app with the new folder’s `Reconcilia.txt`; the old package refuses to run against the newer installation. To return to an earlier verified build, run the same `--repair` command from that build’s own package and `wheels.zip`.

### 6. Uninstall

The installation lives only under `%LOCALAPPDATA%\Reconcilia\Studio` and writes nothing to the registry or `PATH`. Back up the `workspace` folder first, then delete the installation root and the folders you extracted.

### 7. Excel edition

Requires approved Microsoft Excel for Windows and the separately supplied signed workbook (`docs/operations/CORPORATE_SIGNING_WORKFLOW.md`). Start with synthetic data and verify Undo.

---

## Français (FR)

### 1. Téléchargement et vérification SHA-256 (avant extraction)

```powershell
$root = "$HOME\Work"
Get-FileHash "$root\Reconcilia-Studio-2.0.0-TXT.zip", "$root\wheels.zip" -Algorithm SHA256
Get-Content "$root\SHA256SUMS.txt"
```

Les deux empreintes doivent correspondre exactement à `SHA256SUMS.txt`. Sinon, n’extrayez pas les fichiers et téléchargez-les de nouveau.

### 2. Choix du Python approuvé

Pris en charge : **CPython 3.12, 3.13 ou 3.15 Windows x64**. Python 3.14 et les autres versions sont refusés. Avec plusieurs interpréteurs, choisissez-le explicitement (par exemple `py -3.13 -B ...`) ou utilisez le chemin complet du `python.exe` approuvé ; vérifiez avec `python --version`.

### 3. Première installation (hors ligne, deux ZIP)

Extrayez toujours dans des dossiers **neufs et vides** :

```powershell
$root = "$HOME\Work"
Expand-Archive -LiteralPath "$root\Reconcilia-Studio-2.0.0-TXT.zip" -DestinationPath "$root\Reconcilia"
Expand-Archive -LiteralPath "$root\wheels.zip" -DestinationPath "$root\wheels"
python -B "$root\Reconcilia\Reconcilia.txt" --check --wheelhouse "$root\wheels" --lang fr
python -B "$root\Reconcilia\Reconcilia.txt" --wheelhouse "$root\wheels" --lang fr
```

### 4. Démarrage quotidien

```powershell
python -B "$HOME\Work\Reconcilia\Reconcilia.txt" --lang fr
```

### 5. Mise à niveau (2.0.0rc5 / 2.0.0rc6 → 2.0.0) et réparation

Extrayez le nouveau paquet dans un nouveau dossier puis lancez la réparation ; `workspace/` (jeux, historique, audit, récupération) est conservé :

```powershell
python -B "$HOME\Work\Reconcilia\Reconcilia.txt" --repair --wheelhouse "$HOME\Work\wheels" --lang fr
```

Utilisez ensuite le `Reconcilia.txt` du nouveau dossier pour le démarrage quotidien.

### 6. Désinstallation

L’installation se trouve uniquement sous `%LOCALAPPDATA%\Reconcilia\Studio` et n’écrit ni dans le registre ni dans `PATH`. Sauvegardez d’abord le dossier `workspace`, puis supprimez la racine d’installation et les dossiers extraits.

### 7. Édition Excel

Excel pour Windows approuvé et le classeur signé fourni séparément sont requis (`docs/operations/CORPORATE_SIGNING_WORKFLOW.md`). Commencez avec des données synthétiques et vérifiez l’annulation.
