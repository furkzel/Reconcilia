# Reconcilia 2.0.0rc4 | Hızlı başlangıç · Quick start · Démarrage rapide

## Türkçe

**Başlatma.** Excel için yetkili kanaldan sağlanan yerel `.xlsm` değerlendirme kopyasını masaüstü Excel’de açın. Studio için kurulmuş başlatıcıyı açın. İlk kurulumda onaylı 64 bit Windows Python 3.12 veya 3.13 ve onaylı wheel dizini gerekir. TXT kaynak arşivini açtıktan sonra `Reconcilia.txt` dosyasını onaylı Python ile çalıştırın.

```text
<onaylı-python> -B Reconcilia.txt --wheelhouse "<onaylı-wheel-dizini>"
```

1. **Seti etkinleştirin.** Excel’de **Set Yükle**, Studio’da **Set Kütüphanesi → Etkinleştir**. İlk kullanımda eşleştirmeleri gözden geçirip bir set kaydedin. Profil sütun eşleştirmesini, set aktarım düzenini saklar.
2. **Dosyaları seçin.** Güncel kaynak ve hedefi, doğru sayfaları ve dönemi seçin. Excel’de **Yenile** düğmesine basın. Yeni veya değişen şemada **Eşleştir** ile sütunları kontrol edin. Studio’da mevcut çalışma kitabını korumak için desteklenen koruyarak güncelleme modunu seçin.
3. **Ön Kontrolü çalıştırın.** Engelleri giderin. Uyarıları, satır sayısını ve para birimine göre tutarları inceleyin. Dosya, dönem, set veya kural değişirse ön kontrolü tekrarlayın.
4. **Aktarımı onaylayın.** Excel’de **Aktar**, Studio’da **Onayla ve Aktar** düğmesini kullanın. Sonuçta satırları, tutarları ve farkları kontrol edin. Son doğrulanmış işlem için **Geri Al** düğmesini kullanabilir ve onay verebilirsiniz.

Hedef değişmişse veya işlem yarım kalmışsa, dosyaları ve kurtarma kayıtlarını koruyun. İşlem kimliğini ve ekrandaki açıklamayı yetkili operatöre iletin. Excel’de **Kılavuz**, Studio’da **Yardım** bölümünü kullanın.

## English

**Open the application.** For Excel, open the authorized local evaluation `.xlsm` in desktop Microsoft Excel. For Studio, use the installed launcher. Initial setup requires an approved 64-bit Windows Python 3.12 or 3.13 and an approved wheel directory. Extract the text-source archive and run its `Reconcilia.txt` file through the approved interpreter.

```text
<approved-python> -B Reconcilia.txt --wheelhouse "<approved-wheel-directory>"
```

1. **Activate a set.** Use **Set Yükle** in Excel or **Set Library → Activate** in Studio. For a new workflow, review the mappings and save a set. A profile saves column mappings. A set saves the transfer configuration.
2. **Choose files.** Select the current source, target, sheets and period. In Excel, click **Yenile**. Use **Eşleştir** to review columns when the schema is new or changed. In Studio, use the supported preserve-and-update mode to retain the existing workbook.
3. **Run preflight.** Resolve blockers and review warnings, row counts and amounts by currency. Rerun preflight after changing the files, period, set or rules.
4. **Confirm the transfer.** Use **Aktar** in Excel or **Approve & Transfer** in Studio. Check the resulting rows, amounts and differences. Use **Undo** or **Geri Al** and confirm if you need to reverse the last verified transfer.

If the target changed or the operation stopped before completion, preserve the files and recovery evidence. Give the authorized operator the transaction ID and the displayed explanation. Use **Kılavuz** in Excel or **Help** in Studio.

## Français

**Ouvrir l’application.** Pour Excel, ouvrez la copie d’évaluation locale `.xlsm` fournie par le canal autorisé dans Microsoft Excel. Pour Studio, utilisez le lanceur installé. L’installation initiale nécessite un Python Windows 64 bits 3.12 ou 3.13 et un dossier de wheels approuvés. Extrayez l’archive des sources texte, puis exécutez `Reconcilia.txt` avec l’interpréteur approuvé.

```text
<python-approuvé> -B Reconcilia.txt --wheelhouse "<dossier-de-wheels-approuvés>"
```

1. **Activez un jeu.** Utilisez **Set Yükle** dans Excel ou **Bibliothèque de jeux → Activer** dans Studio. Pour un nouveau flux, vérifiez les correspondances et enregistrez un jeu. Un profil conserve les correspondances de colonnes. Un jeu conserve la configuration du transfert.
2. **Choisissez les fichiers.** Sélectionnez la source, la cible, les feuilles et la période. Dans Excel, cliquez sur **Yenile**. Si la structure a changé, vérifiez les colonnes avec **Eşleştir**. Dans Studio, choisissez le mode de mise à jour qui conserve le classeur existant, lorsque ce mode est pris en charge.
3. **Lancez le précontrôle.** Corrigez les blocages. Examinez les avertissements, le nombre de lignes et les montants par devise. Relancez le précontrôle après toute modification des fichiers, de la période, du jeu ou des règles.
4. **Confirmez le transfert.** Utilisez **Aktar** dans Excel ou **Approuver et transférer** dans Studio. Vérifiez le nombre de lignes, les montants et les écarts. Pour le dernier transfert vérifié, utilisez **Annuler le transfert** ou **Geri Al**, puis confirmez.

Si la cible a changé ou si le transfert a été interrompu, conservez les fichiers et les preuves de récupération. Communiquez l’identifiant de transaction et le message affiché à l’opérateur habilité. Consultez **Kılavuz** dans Excel ou **Aide** dans Studio.
