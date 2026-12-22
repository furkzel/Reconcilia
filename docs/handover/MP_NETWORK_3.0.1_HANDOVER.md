# MP-NETWORK-3.0.1 · Kararlı sürüm yayımlandı

[GitHub v3.0.1](../../../../releases/tag/v3.0.1) en güncel kararlı sürüm. Kaynak ve etiket `5ea18dc1c68be07b9db214fddb3e0da88a5bd0ce`. [Bakım dalı](../../../../actions/runs/50996486985), [v3-final](../../../../actions/runs/50997146999) ve [etiket](../../../../actions/runs/50997448904) CI kontrolleri geçti. [Pages dağıtımı](../../../../actions/runs/50997510333) tamamlandı. Canlı manifestteki beş bağlantı ve indirilen altı dosyanın SHA-256 değerleri doğrulandı. Önceki sürümler, etiketler ve dosyalar korundu. Özel mülkiyet lisansı değişmedi.

**Gerçek SMB/UNC kabulü · NOT_RUN — OWNER DEFERRED.** Ürün sahibi kurumsal ağ doğrulamasını yayın sonrasına bıraktı. RT-25 imzası ve yönetilen iş istasyonu onayı yok.

[İlk CI koşusunda](../../../../actions/runs/50993219500) dört Studio testi başarısız oldu. Kaynak değişimi artık K14 SourceChangedError üretiyor. Dosya değiştirme işlevi çağrı anında seçiliyor. POSIX sistemlerinde UNC yolu mutlak yola dönüştürülmeden önce reddediliyor. Testler değiştirilmedi. Dört test Windows ve Linux CI üzerinde geçti. Kilit protokolü değişmedi.

**PyPI · READY FOR OWNER UPLOAD.** [Yükleme kılavuzu](../release/PYPI_UPLOAD.md) güncel dosyaları ve doğrulama komutlarını içeriyor. Yükleme yapılmadı.

## Değişiklik ve sınırlar

Studio readers.py eşlenmiş sürücüyü yerel sayabiliyordu. locking.py ve engine.py hedefe kurulumun sabit disk şartını uyguluyordu. Excel M16 da UNC ve eşlenmiş sürücüyü reddederken M17 ön kontrolde geçirebiliyordu. Aynı kök neden kaynak okuma için kanıtlanmadı. M02 açık kitap eşlemesini, M06 ve M18 disk kimliği, kayıt ve günlük denetimini güncelliyor. M07 geri alma aynı kayıt denetimini kullanıyor.

K26, Studio ve bağımsız referansta yalnız local_ntfs ve smb_unc sınıflarını kabul ediyor. Windows sürücü türü, UNC karşılığı, SMB protokolü ve dosya bilgisi doğrulanmalı. İki uygulama aynı dizinde `.<dosya>.reconcilia-v1.lock` dosyasını paylaşım izni vermeden açıyor. Süre aşımı kilidi kaldırmaz. Kontrol kitabı, kurulum, SQLite, yedekler ve SMB işlem günlükleri yerelde kalır. Studio aynı dizinde hazırlar, amaçlanan SHA-256 değerini değiştirmeden önce kaydeder ve kalıcı sonucu okur. Excel kendi Save işlemini ve diskten açılan doğrulama kopyasını kullanır. Excel'in disk kimliği dosya bilgisi ve aralık izlerine dayanır.

Her hedef için tek yazıcı kullanın. Bulut eşitleme, WebDAV, bağlantı noktaları, ortak düzenleme ve gerekli Windows dosya bilgilerini veya paylaşım kilitlerini sağlamayan sunucular kapsam dışında. Yan kilit başka yazılımları yönetmez. Sunucu genelinde atomiklik garantisi yok. Kesintide yeniden aktarmayın. Günlüğü, kilidi ve yedeği koruyup hedefi doğrulayın. UNCERTAIN_REQUIRES_RECOVERY durumunu yetkili inceleme olmadan kapatmayın.

## Kabul kanıtı

Yollar aksi belirtilmedikçe `.local/v3.0.1/` altındadır. Yerel Excel ve ilk Studio kabul kayıtları düzeltme öncesine aittir. Son paket ve regresyon kayıtları repaired/ altındadır.

| Deneme | Sonuç ve kanıt |
|---|---|
| Yerel Studio | PASS · accept.log, kurulu wheel ile üretim ve ekleme. Kaynak aynı, 000201 ve 000202, 10,10 + 0,20 = 10,30. Önceki formül ve biçim korundu. CSV, TXT, JSON, XLSX çıktı. |
| Yerel Excel | PASS · native2.log derleme ve SifirdanKur. transfer3.log, iki satır, üç sütun, fark 0,00. Yeniden açılan hedefte kimlikler, 10,30 toplam, formül ve biçim doğrulandı. Önceki iki denemede panel seçili değildi, yazılmadı. |
| Eşlenmiş → yerel, yerel → eşlenmiş, eşlenmiş → eşlenmiş | NOT_RUN — OWNER DEFERRED · iki sürümde gerçek paylaşım yok. |
| UNC, farklı adlarla kilit, ağda Excel sahipliği ve erişim reddi | NOT_RUN — OWNER DEFERRED · ağda seçim, sürükleme, kayıt, kesinti ve yeniden bağlanma da sınanmadı. |
| Yerel kilit ve parite | PASS · native2.log ve parity-final.log, üç test. Excel'in yazılabilir hedefi, Excel sahibine karşı Studio, iki yönde yan kilit ve üç motorun ortak vektörleri. SMB K26 yalnız Studio ve referans bağlamında sınandı. |
| Hata ve kurtarma | PASS · studio.log, 62 test geçti, üç motor testi ayrıca koşuldu. K14 eski hedefi durdurdu. Yazım sonrası hata doğrulanmış geri alma ile, değiştirme sırasında bağımsız değişim belirsiz durumla sonuçlandı. İkinci durumda yabancı veri korundu. Yerel kilit, CLI, UI, eşitleme ve uzak çalışma alanı retleri dahil. |
| Son kontroller | PASS · repaired/regression.log ve repaired/portable.log. Dört regresyon, 26 araç testi, iki eski model testi, üç sözleşme ve depo hijyeni. |
| Son paketler | PASS · Windows x64 CPython 3.13.17. Çevrimdışı kurulum ve kontrol, temiz wheel, pip check, CLI yardımı, iki ekran dışı GUI açılışı ve strict Twine. 3.12 ve 3.15 yeniden sınanmadı. 3.14 hariç. |

## Dosyalar

İlk altı dosya `final/`, son ikisi `pypi/dist/` altında. Paketler etiketlenen kaynaktan üretildi. İki kurulumdaki 50 modül wheel, sdist ve TXT kitiyle eşleşti. Mevcut sekiz kilitli bağımlılık ve yayın araçları kullanıldı. Test kurulumları ve önceki kanıtlarla yaklaşık 2,52 GiB. Yalnız aşağıdaki özetler geçerlidir.

```text
9affcdb6b159dc4c1ed61f66a1f19bb4f9b7e7e5ad7022beebfdc6f261317262 Reconcilia-Excel-3.0.1-TXT.zip
00a400eb3fe0c55709f618301c21458a6516fa8ea1f84c4129d341053723753e Reconcilia-Studio-3.0.1-TXT.zip
30fdbcccc95eab7184f090c7eca8b7af1e008b9dc38e90d25e1db4cad78164dc CHANGELOG.txt
2b408124dbe63db4fd00414125ff39bb163354787c5ae33ea516abed2593abe4 wheels.zip
c50538d173ffe3f0f534dd88de91625ca88d7d04447cdc3985579f9bb2b20325 VERSION.json
31e55426fa3d119a3d4f581d9d51ec3701ee0d5d7da52174f4986852c255af85 SHA256SUMS.txt
6722778770ae90a373228d35bbc8ff6424b628c203cf3c484fcae1cc23b8b6e3 reconcilia_studio-3.0.1-py3-none-any.whl
f6356bc76579687bd9b3a1cad9f62f23745732fd102ff7555531e3252f8e2a9e reconcilia_studio-3.0.1.tar.gz
```

## Ürün sahibinin yayın sonrası ağ doğrulaması

Yalnız yetkili, boş ve silinebilir test kökünü mevcut eşlenmiş sürücü üzerinde belirleyin. Depo kökünde çalışın. Hazır betik yalnız benzersiz bir alt klasör oluşturur. Ağ yollarını günlüklerle birlikte yayımlamayın.

```powershell
$env:RECONCILIA_SMB_TEST_ROOT = Read-Host 'Onaylı eşlenmiş test kökü'
$d = '.local/v3.0.1'
& "$d/repaired/verify/Scripts/python.exe" -B "$d/accept.py" --smb
if ($LASTEXITCODE) { throw 'SMB HOLD' }
$env:PYTHONPATH = "$PWD/editions/studio/src;$PWD"
& .local/.venv-studio/Scripts/python.exe -B "$d/alias.py"
if ($LASTEXITCODE) { throw 'Alias HOLD' }
Get-Content "$d/panel.txt"
```

1. Her denemede yeni sentetik dosyalar kullanın. Panelin yerel kopyasında ve Studio’da fixture/source_2026_01.xlsx (Veri) ile fixture/target.xlsx (Ana) dosyalarının kopyalarını yerel, eşlenmiş ve aynı UNC yollarıyla seçin. Doğrudan giriş, göz atma ve mevcut sürükle bırak akışını deneyin. POLNO anahtar, TUTAR tutar, dönem 2026-01, TRY. Excel'de paneli Evet yapın. Ön kontrol, onay, ekleme ve kapatıp yeniden açma sonunda 3 satır, 215,75 TRY, sıfır fark ve değişmemiş kaynak SHA-256 beklenir.
2. alias.py, test_native_target_lock.py yordamını iki yönde çalıştırır. Yerel panel kopyası kullanır. Excel ve Studio aynı sentetik hedefi eşlenmiş ve UNC adlarından açar. İki yönde ikinci kilit reddedilmeli. Excel tek başına yazabilmeli. Açık Excel hedefinde Studio yazamamalı. Hedef baytları aynı kalmalı. İki ağ betiği gerçek paylaşımda henüz çalıştırılmadı.
3. Salt okunur sentetik kopyada, onaydan sonra değiştirilmiş hedefte ve kontrollü hata enjeksiyonunda başarı verilmediğini kontrol edin. Paylaşımı kesmeyin. Yalnız oluşturulan test dosyalarını doğruladıktan sonra kaldırın. Gerçek SMB sonuçlarını kaydedin. Başarısızlıkta durun.
