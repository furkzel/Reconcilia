# Reconcilia v2.0.1 | Hızlı başlangıç · Quick start · Démarrage rapide

## Türkçe

**Başlatma.** Excel için yetkili kanaldan sağlanan yerel `.xlsm` değerlendirme kopyasını masaüstü Excel’de açın. Studio için kurulmuş başlatıcıyı açın. İlk kurulumda onaylı 64 bit Windows Python 3.12, 3.13 veya 3.15 (3.14 desteklenmez) ve onaylı wheel dizini gerekir. TXT kaynak arşivini ve `wheels.zip` dosyasını ayrı klasörlere açtıktan sonra `Reconcilia.txt` dosyasını onaylı Python ile çalıştırın. Günlük başlatmada `--wheelhouse` gerekmez.

```text
<onaylı-python> -B Reconcilia.txt --wheelhouse "<onaylı-wheel-dizini>"
```

**Studio’da dört adım:** Dosyalar ve sayfalar → Eşleştirme → Ön Kontrolü Çalıştır → Onayla ve Aktar.

1. **Dosyalar ve sayfalar.** Güncel kaynak ve hedefi, doğru sayfaları ve çıktı modunu seçin. **Yeni çalışma kitabı oluştur** hiçbir dosyanın üzerine yazmaz (ad doluysa `ad_2.xlsx` gibi boş bir ad önerilir). **Var olan sayfaya satır ekle** son satırın altına ekler, doğrulanmış yedek tutar ve geri almayı destekler. Excel’de **Set Yükle** ile seti etkinleştirip **Yenile** düğmesine basın; yeni veya değişen şemada **Eşleştir** ile sütunları kontrol edin.
2. **Eşleştirme.** Birebir başlıklar otomatik onaylanır; benzerlikle bulunan öneriler siz onaylayana kadar bekler. Tutar sütunu önerilir ama ancak **Kullan** dediğinizde uygulanır. Tutar sütunu seçmezseniz "Tutar sütunu seçilmedi — kayıt doğrulaması yine de gereklidir" görünür; satır sayıları yine doğrulanır.
3. **Ön Kontrolü çalıştırın (açık tıklama, değişen plan başına bir kez).** **Çözüm Merkezi** her konuyu tek eylemle sunar: *Sütunu şu şekilde yorumla…* (Metin/kimlik, Ondalık, Tarih), *Hücreleri düzelt…* (yalnızca bu aktarıma özel; gerekçe, özgün ve önerilen değer, tek **Düzeltmeleri uygula**; kaynak dosyaya asla yazılmaz), *Yeni çıktı dosyası seç*. Çalışma kitabı güvenle güncellenemiyorsa *Bunun yerine yeni bir çıktı dosyasına yaz (ana çalışma kitabı GÜNCELLENMEZ)* seçeneği çıkar. Tüm düzeltmelerden sonra ön kontrolü bir kez daha çalıştırın. Dosya, dönem, set veya kural değişirse sonuç **güncel değil** olur ve yeniden çalıştırmanız gerekir.
4. **Aktarımı onaylayın.** Excel’de **Aktar**, Studio’da **Onayla ve Aktar** düğmesini kullanın; onay penceresindeki modu, dosyayı ve satır sayısını kontrol edin. Studio, yazılan her hücreyi önceden planlanan çıktıyla karşılaştırır; fark varsa hedefi otomatik geri yükler ve hücre konumlarını (değer olmadan) makbuzda gösterir. Makbuzda satırları, tutarları ve farkları kontrol edin. Son doğrulanmış işlem için **Geri Al** düğmesini kullanabilirsiniz.

Durum etiketleri: *Ön kontrole hazır*, *Kontrol ediliyor*, *Aktarıma hazır*, *İnceleme gerekli*, *Düzeltme gerekli*, *Güvenle aktarılamaz*, *Sonuçlar güncel değil*, *Yazılıyor*, *Doğrulanıyor*, *Doğrulanmış aktarım*, *Yazmadan önce durduruldu*, *Başarısız, geri yüklendi ve doğrulandı*, *Kurtarma gerekli*, *İptal edildi*.

Hedef değişmişse veya işlem yarım kalmışsa, dosyaları ve kurtarma kayıtlarını koruyun. İşlem kimliğini ve ekrandaki açıklamayı yetkili operatöre iletin. Excel’de **Kılavuz**, Studio’da **Yardım** bölümünü kullanın.

## English

**Open the application.** For Excel, open the authorized local evaluation `.xlsm` in desktop Microsoft Excel. For Studio, use the installed launcher. Initial setup requires an approved 64-bit Windows Python 3.12, 3.13 or 3.15 (3.14 is not supported) and an approved wheel directory. Extract the text-source archive and `wheels.zip` into separate folders and run `Reconcilia.txt` through the approved interpreter. Daily launches do not need `--wheelhouse`.

```text
<approved-python> -B Reconcilia.txt --wheelhouse "<approved-wheel-directory>"
```

**Studio has four steps:** Files & sheets → Mapping → Run Preflight → Approve & Transfer.

1. **Files & sheets.** Select the current source, target, sheets and output mode. **Create new workbook** never overwrites a file (if the name is taken, a free name such as `name_2.xlsx` is proposed). **Append to existing sheet** adds rows below the last row, keeps a verified backup and supports undo. In Excel, activate a set with **Set Yükle**, click **Yenile**, and use **Eşleştir** to review columns when the schema is new or changed.
2. **Mapping.** Exact headers are approved automatically; similarity suggestions wait until you approve them. The amount column is suggested but applied only when you click **Use**. If you select no amount column, "No amount column selected — record verification still required" is shown; record counts are still verified.
3. **Run Preflight (an explicit click, once per changed plan).** The **Resolution Center** lists each issue with one action: *Interpret column as…* (Text/identifier, Decimal, Date), *Correct cells…* (this transfer only; reason, original and proposed value, a single **Apply corrections**; never written to the source file) and *Choose a new output file*. If the workbook cannot be updated safely, *Write to a new output file instead (master NOT updated)* is offered. After all corrections, run preflight once more. If files, period, set or rules change, the result is marked **out of date** and must be rerun.
4. **Confirm the transfer.** Use **Aktar** in Excel or **Approve & Transfer** in Studio and check the mode, file and row count in the confirmation. Studio compares every written cell with the output planned before writing; on any difference it restores the target automatically and shows the cell locations (without values) in the receipt. Check the resulting rows, amounts and differences. Use **Undo** or **Geri Al** and confirm if you need to reverse the last verified transfer.

Status labels: *Ready for preflight*, *Checking*, *Ready to transfer*, *Review needed*, *Needs correction*, *Cannot safely transfer*, *Results out of date*, *Writing*, *Verifying*, *Transfer verified*, *Stopped before writing*, *Failed, restored and verified*, *Recovery required*, *Cancelled*.

If the target changed or the operation stopped before completion, preserve the files and recovery evidence. Give the authorized operator the transaction ID and the displayed explanation. Use **Kılavuz** in Excel or **Help** in Studio.

## Français

**Ouvrir l’application.** Pour Excel, ouvrez la copie d’évaluation locale `.xlsm` fournie par le canal autorisé dans Microsoft Excel. Pour Studio, utilisez le lanceur installé. L’installation initiale nécessite un Python Windows 64 bits 3.12, 3.13 ou 3.15 (3.14 n’est pas pris en charge) et un dossier de wheels approuvés. Extrayez l’archive des sources texte et `wheels.zip` dans des dossiers distincts, puis exécutez `Reconcilia.txt` avec l’interpréteur approuvé. Le démarrage quotidien n’exige pas `--wheelhouse`.

```text
<python-approuvé> -B Reconcilia.txt --wheelhouse "<dossier-de-wheels-approuvés>"
```

**Studio suit quatre étapes :** Fichiers et feuilles → Correspondances → Lancer le précontrôle → Approuver et transférer.

1. **Fichiers et feuilles.** Sélectionnez la source, la cible, les feuilles et le mode de sortie. **Créer un nouveau classeur** n’écrase jamais un fichier (si le nom est pris, un nom libre comme `nom_2.xlsx` est proposé). **Ajouter à une feuille existante** ajoute les lignes sous la dernière ligne, conserve une sauvegarde vérifiée et permet l’annulation. Dans Excel, activez un jeu avec **Set Yükle**, cliquez sur **Yenile**, puis vérifiez les colonnes avec **Eşleştir** si la structure a changé.
2. **Correspondances.** Les en-têtes identiques sont approuvés automatiquement ; les suggestions par similarité attendent votre approbation. La colonne de montant est suggérée mais appliquée seulement si vous cliquez sur **Utiliser**. Sans colonne de montant, « Aucune colonne de montant sélectionnée — la vérification des enregistrements reste requise » s’affiche ; le nombre de lignes est toujours vérifié.
3. **Lancez le précontrôle (clic explicite, une fois par plan modifié).** Le **centre de résolution** liste chaque problème avec une action : *Interpréter la colonne comme…* (Texte/identifiant, Décimal, Date), *Corriger les cellules…* (ce transfert uniquement ; motif, valeur d’origine et proposée, un seul **Appliquer les corrections** ; jamais écrit dans le fichier source) et *Choisir un nouveau fichier de sortie*. Si le classeur ne peut pas être mis à jour en sécurité, *Écrire plutôt dans un nouveau fichier (le classeur maître ne sera PAS mis à jour)* est proposé. Après toutes les corrections, relancez le précontrôle une fois. Si les fichiers, la période, le jeu ou les règles changent, le résultat est **obsolète** et doit être relancé.
4. **Confirmez le transfert.** Utilisez **Aktar** dans Excel ou **Approuver et transférer** dans Studio et vérifiez le mode, le fichier et le nombre de lignes dans la confirmation. Studio compare chaque cellule écrite avec la sortie planifiée avant l’écriture ; en cas d’écart, il restaure automatiquement la cible et affiche les emplacements (sans valeurs) dans le reçu. Vérifiez le nombre de lignes, les montants et les écarts. Pour le dernier transfert vérifié, utilisez **Annuler le transfert** ou **Geri Al**, puis confirmez.

Si la cible a changé ou si le transfert a été interrompu, conservez les fichiers et les preuves de récupération. Communiquez l’identifiant de transaction et le message affiché à l’opérateur habilité. Consultez **Kılavuz** dans Excel ou **Aide** dans Studio.
