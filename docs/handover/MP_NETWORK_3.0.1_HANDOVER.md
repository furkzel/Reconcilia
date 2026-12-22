# MP-NETWORK-3.0.1 · HOLD

**DO NOT UPLOAD.** Gerçek SMB/UNC kabulü **NOT_RUN — OWNER DEFERRED**. Ürün sahibi uygulamayı kabul etti ve kurumsal ortam doğrulamasını yayın sonrasına bıraktı. Bu karar yayın engelini gerçek ağ denemeleri için kaldırdı. RT-25 imzası ve yönetilen iş istasyonu onayı yok.

**Yayın engeli** [GitHub CI 50993219500](../../../../actions/runs/50993219500) Studio aşamasında başarısız oldu. 193 test geçti, dört test kaldı. İki testte değişen kaynak durduruldu ancak beklenen K14 yerine K16 ApprovalStaleError döndü. Değiştirme hatası testinde os.replace işlevi varsayılan argümana önceden bağlandığı için taklit edilen PermissionError oluşmadı. Hedefin o koşulda korunması bu testle doğrulanamadı. Linux koşusunda Windows UNC örneği için beklenen OSError oluşmadı. Bu son deneme gerçek bir SMB bağlantısı kullanmadı. Ayrıntılar failed-ci.log dosyasında.

Kaynak dalı `fix/v3.0.1-network`, paket commit’i `3df5684dbe1e1077c73b18dd924d0a75db2d940d`. Uzak varsayılan dal v3-final, başlangıç 27652660bbf8e16297f7061d6a23ae3038c80405, sorguda koruma kapalıydı. [v3.0.0](../../../../releases/tag/v3.0.0) e9f6abdbddc424d362e752a2338426a1ed2e6b1c ve [v2.0.1](../../../../releases/tag/v2.0.1) dahil eski etiketler ve varlıklar değiştirilmedi. Paket commit’i uzak bakım dalına gönderildi. Varsayılan dal güncellemesi, v3.0.1 etiketi, GitHub yayını, [Pages](../../../../actions/workflows/pages-deploy.yml) dağıtımı ve PyPI yüklemesi yapılmadı. Ön durum kayıtları tags.txt, releases.json, branch.json, site.json ve pypi.json. Sitede ve PyPI’da görülen sürüm 3.0.0.

## Değişiklik ve sınırlar

Studio readers.py eşlenmiş sürücüyü yerel sayabiliyordu. locking.py ve engine.py hedefe kurulumun sabit disk şartını uyguluyordu. Excel M16 da UNC ve eşlenmiş sürücüyü reddederken M17 ön kontrolde geçirebiliyordu. Aynı kök neden kaynak okuma için kanıtlanmadı. M02 açık kitap eşlemesini, M06 ve M18 disk kimliği, kayıt ve günlük denetimini güncelliyor. M07 geri alma aynı kayıt denetimini kullanıyor.

K26, Studio ve bağımsız referansta yalnız local_ntfs ve smb_unc sınıflarını kabul ediyor. Windows sürücü türü, UNC karşılığı, SMB protokolü ve dosya bilgisi doğrulanmalı. İki uygulama aynı dizinde `.<dosya>.reconcilia-v1.lock` dosyasını paylaşım izni vermeden açıyor. Süre aşımı kilidi kaldırmaz. Kontrol kitabı, kurulum, SQLite, yedekler ve SMB işlem günlükleri yerelde kalır. Studio aynı dizinde hazırlar, amaçlanan SHA-256 değerini değiştirmeden önce kaydeder ve kalıcı sonucu okur. Excel kendi Save işlemini ve diskten açılan doğrulama kopyasını kullanır. Excel'in disk kimliği dosya bilgisi ve aralık izlerine dayanır.

Her hedef için tek yazıcı kullanın. Bulut eşitleme, WebDAV, bağlantı noktaları, ortak düzenleme ve gerekli Windows dosya bilgilerini veya paylaşım kilitlerini sağlamayan sunucular kapsam dışında. Yan kilit başka yazılımları yönetmez. Sunucu genelinde atomiklik garantisi yok. Kesintide yeniden aktarmayın. Günlüğü, kilidi ve yedeği koruyup hedefi doğrulayın. UNCERTAIN_REQUIRES_RECOVERY durumunu yetkili inceleme olmadan kapatmayın.

## Kabul kanıtı

Yollar aksi belirtilmedikçe `.local/v3.0.1/` altındadır.

| Deneme | Sonuç ve kanıt |
|---|---|
| Yerel Studio | PASS · accept.log, kurulu wheel ile üretim ve ekleme. Kaynak aynı, 000201 ve 000202, 10,10 + 0,20 = 10,30. Önceki formül ve biçim korundu. CSV, TXT, JSON, XLSX çıktı. |
| Yerel Excel | PASS · native2.log derleme ve SifirdanKur. transfer3.log, iki satır, üç sütun, fark 0,00. Yeniden açılan hedefte kimlikler, 10,30 toplam, formül ve biçim doğrulandı. Önceki iki denemede panel seçili değildi, yazılmadı. |
| Eşlenmiş → yerel, yerel → eşlenmiş, eşlenmiş → eşlenmiş | NOT_RUN — OWNER DEFERRED · iki sürümde gerçek paylaşım yok. |
| UNC, farklı adlarla kilit, ağda Excel sahipliği ve erişim reddi | NOT_RUN — OWNER DEFERRED · ağda seçim, sürükleme, kayıt, kesinti ve yeniden bağlanma da sınanmadı. |
| Yerel kilit ve parite | PASS · native2.log ve parity-final.log, üç test. Excel'in yazılabilir hedefi, Excel sahibine karşı Studio, iki yönde yan kilit ve üç motorun ortak vektörleri. SMB K26 yalnız Studio ve referans bağlamında sınandı. |
| Hata ve kurtarma | PASS · studio.log, 62 test geçti, üç motor testi ayrıca koşuldu. K14 eski hedefi durdurdu. Yazım sonrası hata doğrulanmış geri alma ile, değiştirme sırasında bağımsız değişim belirsiz durumla sonuçlandı. İkinci durumda yabancı veri korundu. Yerel kilit, CLI, UI, eşitleme ve uzak çalışma alanı retleri dahil. |
| Taşınabilir kontroller | PASS · portable-final.log, kaynak, 26 araç testi, 2 eski model testi, 3 sözleşme ve depo hijyeni. İlk hijyen koşusundaki pytest önbellekleri .local altına taşındı. |
| Paket | PASS · Windows x64 CPython 3.13.17. install.log çevrimdışı kurulum ve kontrol, pip.log temiz wheel ve pip check, cli.log yardım, offgui.log ve wheelgui.log ekran dışı MainWindow. twine-final.log iki strict PASS. 3.12 ve 3.15 yeniden sınanmadı. 3.14 hariç. Mevcut kullanıcı çalışma alanında yükseltme yapılmadı. |

## Dosyalar

İlk altı dosya `final/`, son ikisi `pypi/dist/` altında. `site-candidate/` yerel önizleme. Yaklaşık 1,50 GiB ölçüldü. Mevcut .venv-studio, .venv-excel, v3-final/publish ve önceki sekiz kilitli wheel kullanıldı. Önceki kurulumu korumak için temiz wheel ortamı verify ve kitin oluşturduğu offline çalışma zamanı ayrıldı. İlk çalışma kopyasının satır sonu farkı nedeniyle son paketler Git arşivinden üretildi. Yalnız aşağıdaki özetler geçerlidir. 50 modül iki kurulum ve üç dağıtımda bayt düzeyinde aynı.

```text
4706192f6dcef031c3aa50fdac250f38f3e6128d57f35814371a42c2971e4ae6 Reconcilia-Excel-3.0.1-TXT.zip
8b8cec5c7cf97bb4f94977ac9631b3ec905c56937e58295c508467d65878798d Reconcilia-Studio-3.0.1-TXT.zip
30fdbcccc95eab7184f090c7eca8b7af1e008b9dc38e90d25e1db4cad78164dc CHANGELOG.txt
2b408124dbe63db4fd00414125ff39bb163354787c5ae33ea516abed2593abe4 wheels.zip
5d89c4da3ed63e022caf4521c897c90211efc07e88dff61f8dbe50dbfe585165 VERSION.json
b617c862054939a046c3bdf51d69f2c23e5318c880e966f50f67dcb7d8899b97 SHA256SUMS.txt
0d39761c15e72b8db88e777ae0bdefc309e11879511830224b8e62fe63080fb7 reconcilia_studio-3.0.1-py3-none-any.whl
7355725e7066e31293aebe3735496d456d24c77ecda81bac97e8b05dde9ee9ca reconcilia_studio-3.0.1.tar.gz
```

## Ürün sahibinin yayın sonrası ağ doğrulaması

Yalnız yetkili, boş ve silinebilir test kökünü mevcut eşlenmiş sürücü üzerinde belirleyin. Depo kökünde çalışın. Hazır betik yalnız benzersiz bir alt klasör oluşturur. Ağ yollarını günlüklerle birlikte yayımlamayın.

```powershell
$env:RECONCILIA_SMB_TEST_ROOT = Read-Host 'Onaylı eşlenmiş test kökü'
$d = '.local/v3.0.1'
& "$d/verify/Scripts/python.exe" -B "$d/accept.py" --smb
if ($LASTEXITCODE) { throw 'SMB HOLD' }
$env:PYTHONPATH = "$PWD/editions/studio/src;$PWD"
& .local/.venv-studio/Scripts/python.exe -B "$d/alias.py"
if ($LASTEXITCODE) { throw 'Alias HOLD' }
Get-Content "$d/panel.txt"
```

1. Her denemede yeni sentetik dosyalar kullanın. Panelin yerel kopyasında ve Studio’da fixture/source_2026_01.xlsx (Veri) ile fixture/target.xlsx (Ana) dosyalarının kopyalarını yerel, eşlenmiş ve aynı UNC yollarıyla seçin. Doğrudan giriş, göz atma ve mevcut sürükle bırak akışını deneyin. POLNO anahtar, TUTAR tutar, dönem 2026-01, TRY. Excel'de paneli Evet yapın. Ön kontrol, onay, ekleme ve kapatıp yeniden açma sonunda 3 satır, 215,75 TRY, sıfır fark ve değişmemiş kaynak SHA-256 beklenir.
2. alias.py, test_native_target_lock.py yordamını iki yönde çalıştırır. Yerel panel kopyası kullanır. Excel ve Studio aynı sentetik hedefi eşlenmiş ve UNC adlarından açar. İki yönde ikinci kilit reddedilmeli. Excel tek başına yazabilmeli. Açık Excel hedefinde Studio yazamamalı. Hedef baytları aynı kalmalı. İki ağ betiği gerçek paylaşımda henüz çalıştırılmadı.
3. Salt okunur sentetik kopyada, onaydan sonra değiştirilmiş hedefte ve kontrollü hata enjeksiyonunda başarı verilmediğini kontrol edin. Paylaşımı kesmeyin. Yalnız oluşturulan test dosyalarını doğruladıktan sonra kaldırın. Gerçek SMB sonuçlarını kaydedin. Başarısızlıkta durun.

## Yayın ve PyPI

Sekiz SHA-256 özeti teslim kaydıyla eşleşti. Dosyalar yeniden üretilmedi. Başarısız CI kontrolleri çözümlenmeden bu dosyaları yayımlamayın. Kaynak değişirse mevcut paketler ve özetler yeni commit için geçerli sayılmaz. [Manuel yükleme kılavuzu](../release/PYPI_UPLOAD.md) yalnız onaylı sürüm içindir.
