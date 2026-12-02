# Reconcilia v2.0 — Kullanım Kılavuzu (Türkçe)

## Genel Bakış

**Reconcilia — Aktüeryal Veri Operasyonları**, aynı sözleşme ve doğrulama standartlarını (`K01`–`K30`, `A1`–`A9`, `R2-CELL-v1`, `CJSON-R2`) paylaşan iki sürüm ile Windows iş istasyonlarında **%100 çevrimdışı** çalışır:

- **Reconcilia Excel (`Reconcilia_Excel_v2.0.xlsm`):** Harici bağımlılığı olmayan bağımsız native VBA çalışma kitabı motoru.
- **Reconcilia Studio (`reconcilia-studio`):** `Polars`, `fastexcel`, `XlsxWriter`, kapsam kontrollü `openpyxl`, `sqlite3` WAL ve `PySide6-Essentials` tabanlı çevrimdışı Python masaüstü uygulaması ve CLI.

---

## 1. Reconcilia Excel (Bağımsız VBA İş Akışı)

1. **Hazırla (`Yenile`):** Kaynak ve hedef çalışma kitabı/sayfalarını seçin, yazma modunu belirleyin ve **Yenile** makrosunu çalıştırın.
2. **Eşleştir ve Doğrula (`OtomatikEslestir` ve `OnKontrol`):** Otomatik eşleştirme ve öneri onayını tamamlayın, `M14` filtrelerini ayarlayın ve **Ön Kontrol** çalıştırın (`K1`–`K14` + `K15`–`K30` onay manifestosu).
3. **Aktar ve Geri Al (`Aktar` / `AktarSecili` / `GeriAl`):** Kesin `Decimal` toplamlar, `R2-CELL-v1` SHA-256 parmak izleri, özel dosya kilidi ve `K29` parmak izi kilidiyle güvenli aktarım ve geri alma yapın.
4. **Denetim ve Analiz (`Denetim` ve `Analiz`):** Tek sayfalık A4 yönetici karnesini ve `A1`–`A9` aktüeryal/operasyonel şablonlarını çalıştırın.

---

## 2. Reconcilia Studio (Masaüstü Arayüzü ve CLI İş Akışı)

### Masaüstü Uygulamasını Başlatma
```powershell
reconcilia-studio gui --lang tr --workspace .reconcilia
```
9 modül sırasıyla tek çalışma alanında yer alır:
1. **Kaynaklar:** Kaynak/hedef seçimi, `Generate (XlsxWriter)` veya `Preserve & Update (K17 kapılı openpyxl)` modu ve `K17` OOXML güvenlik denetimi.
2. **Eşleştirme & Profiller:** Otomatik sütun eşleştirme, uzun kod metin koruması ve şirket profillerini kaydetme/yükleme.
3. **Filtreler & Sabitler:** `M14` filtre ifadeleri (`AXA, MAPFRE`, `>3000`, `100..500`, `BOS`, `DOLU`), dönem, değerleme/ufuk tarihleri ve tolerans.
4. **Ön Kontrol (`K01`–`K30`):** 30 kontrolün tamamını çalıştırma, kalite/kapsam puanları ve onay manifestosu üretimi.
5. **Aktarım & Mutabakat:** Özel `.reconcilia.lock` kilidi altında atomik yazım, yazım sonrası `K07`/`K13`/`K24`/`K30` geri okuma ve hata anında otomatik doğrulanmış geri alma.
6. **Denetim Kaydı:** Kriptografik SHA-256 hash zincirli `AuditEvent` defteri ve **Zinciri Doğrula** aracı.
7. **Geri Al & Kurtarma:** İşlem geçmişi ve `K29` hedef parmak izi denetimli geri alma.
8. **Analiz (`A1`–`A9`):** Sütun profili, aylık Z-skoru, Kırılım x Şirket pivotu, Chain-Ladder üçgeni, Raporlama Gecikmesi, En Büyük Hasarlar, Aktarım Etkisi, Kontrol Eğilimi ve Frekans/Şiddet.
9. **Ayarlar & Yardım:** Canlı `TR` / `EN` dil değişimi ve çevrimdışı çalışma alanı bilgisi.

### Komut Satırı (CLI) Kullanımı
```powershell
reconcilia-studio --json inspect kaynak.xlsx
reconcilia-studio --json preflight kaynak.xlsx hedef.xlsx
reconcilia-studio --json transfer kaynak.xlsx hedef.xlsx --ack "ONAYLIYORUM"
reconcilia-studio --json analyze kaynak.xlsx --template A4 --date-col HASAR --dev-col IHBAR --amount-col TUTAR
reconcilia-studio --json audit-verify
reconcilia-studio --json rollback <transaction_id>
```
