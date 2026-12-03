"""Bilingual (tr-TR / en-US) offline message catalog for Reconcilia Studio CLI & UI."""
from __future__ import annotations

SUPPORTED_LANGS = ("tr", "en")

_CATALOG: dict[str, dict[str, str]] = {
    "app_title": {
        "tr": "Reconcilia Studio — Aktüeryal Veri Operasyonları v2.0",
        "en": "Reconcilia Studio — Actuarial Data Operations v2.0",
    },
    "app_subtitle": {
        "tr": "Çevrimdışı Çift Motorlu Veri Aktarım, Mutabakat ve Denetim Platformu",
        "en": "Offline Dual-Engine Data Transfer, Reconciliation & Audit Platform",
    },
    "nav_overview": {"tr": "Genel Bakış", "en": "Overview"},
    "nav_transfer_ws": {"tr": "Aktarım Çalışma Alanı", "en": "Transfer Workspace"},
    "nav_analytics": {"tr": "Analiz (A1–A9)", "en": "Analytics (A1–A9)"},
    "nav_history": {"tr": "Geçmiş & Kurtarma", "en": "History & Recovery"},
    "nav_sets": {"tr": "Set Kütüphanesi", "en": "Set Library"},
    "nav_settings_diag": {"tr": "Ayarlar & Tanılama", "en": "Settings & Diagnostics"},
    "nav_sources": {"tr": "1. Kaynaklar", "en": "1. Sources"},
    "nav_mapping": {"tr": "2. Eşleştirme & Profiller", "en": "2. Mapping & Profiles"},
    "nav_filters": {"tr": "3. Filtreler & Sabitler", "en": "3. Filters & Constants"},
    "nav_preflight": {"tr": "4. Ön Kontrol (K01–K30)", "en": "4. Preflight (K01–K30)"},
    "nav_transfer": {"tr": "5. Aktarım & Mutabakat", "en": "5. Transfer & Reconcile"},
    "nav_audit": {"tr": "6. Denetim Kaydı", "en": "6. Audit Log"},
    "nav_recovery": {"tr": "7. Geri Al & Kurtarma", "en": "7. Undo & Recovery"},
    "nav_settings": {"tr": "9. Ayarlar & Yardım", "en": "9. Settings & Help"},
    "lbl_theme": {"tr": "Görünüm Teması:", "en": "Appearance Theme:"},
    "theme_light": {"tr": "Açık (Kurumsal)", "en": "Light (Corporate)"},
    "theme_dark": {"tr": "Koyu", "en": "Dark"},
    "lbl_active_set_none": {"tr": "Aktif Set: —", "en": "Active Set: —"},
    "btn_new_transfer": {"tr": "Yeni Aktarım Başlat", "en": "Start New Transfer"},
    "btn_open_sets": {"tr": "Set Kütüphanesini Aç", "en": "Open Set Library"},
    "btn_resume_recovery": {"tr": "Kurtarmayı İncele", "en": "Review Recovery"},
    "btn_export_json": {"tr": "JSON Dışa Aktar", "en": "Export JSON"},
    "btn_export_csv": {"tr": "CSV Dışa Aktar", "en": "Export CSV"},
    "btn_filters_drawer": {"tr": "Filtreler & Dönem Politikası", "en": "Filters & Period Policy"},
    "lbl_chart_empty": {
        "tr": "Bu şablon veya veri seçimi için görselleştirilebilir veri yok.",
        "en": "No chartable data available for this template or selection.",
    },
    "btn_browse": {"tr": "Gözat...", "en": "Browse..."},
    "btn_inspect": {"tr": "İncele", "en": "Inspect"},
    "btn_preflight": {"tr": "Ön Kontrolü Çalıştır", "en": "Run Preflight"},
    "btn_approve_transfer": {"tr": "Onayla ve Aktar", "en": "Approve & Transfer"},
    "btn_rollback": {"tr": "Geri Al", "en": "Rollback"},
    "btn_analyze": {"tr": "Analiz Çalıştır", "en": "Run Analysis"},
    "btn_verify_audit": {"tr": "Zinciri Doğrula", "en": "Verify Chain"},
    "btn_save_profile": {"tr": "Profili Kaydet", "en": "Save Profile"},
    "btn_load_profile": {"tr": "Profili Yükle", "en": "Load Profile"},
    "btn_add_mapping": {"tr": "Eşleştirme Ekle", "en": "Add Mapping"},
    "btn_auto_map": {"tr": "Otomatik Eşleştir", "en": "Auto-Map"},
    "btn_refresh": {"tr": "Yenile", "en": "Refresh"},
    "lbl_language": {"tr": "Dil:", "en": "Language:"},
    "lbl_source_file": {"tr": "Kaynak Dosya:", "en": "Source File:"},
    "lbl_target_file": {"tr": "Hedef Dosya:", "en": "Target File:"},
    "lbl_write_mode": {"tr": "Yazma Modu:", "en": "Write Mode:"},
    "lbl_workspace": {"tr": "Çalışma Alanı (.reconcilia):", "en": "Workspace (.reconcilia):"},
    "lbl_source_sheet": {"tr": "Kaynak Sayfa:", "en": "Source Sheet:"},
    "lbl_target_sheet": {"tr": "Hedef Sayfa:", "en": "Target Sheet:"},
    "lbl_accounting_period": {"tr": "Muhasebe Dönemi (YYYY-AA):", "en": "Accounting Period (YYYY-MM):"},
    "lbl_valuation_date": {"tr": "Değerleme Tarihi:", "en": "Valuation Date:"},
    "lbl_horizon_date": {"tr": "Gözlem Ufku:", "en": "Observation Horizon:"},
    "lbl_dataset_kind": {"tr": "Veri Kümesi Türü:", "en": "Dataset Kind:"},
    "lbl_load_semantics": {"tr": "Yükleme Semantiği:", "en": "Load Semantics:"},
    "lbl_tolerance": {"tr": "Mutabakat Toleransı:", "en": "Reconciliation Tolerance:"},
    "lbl_status_ready": {"tr": "Hazır — Çevrimdışı Güvenli Mod", "en": "Ready — Offline Secure Mode"},
    "status_blocked": {"tr": "ENGEL", "en": "BLOCKED"},
    "status_warn": {"tr": "UYARI", "en": "WARN"},
    "status_pass": {"tr": "GEÇTİ", "en": "PASS"},
    "msg_chain_valid": {"tr": "Denetim zinciri doğrulandı (kurcalama yok).", "en": "Audit chain verified (no tampering)."},
    "msg_chain_broken": {"tr": "Denetim zinciri BÜTÜNLÜK HATASI!", "en": "Audit chain INTEGRITY FAILURE!"},
    "msg_settings_info": {
        "tr": "Reconcilia Studio v2.0 tamamen çevrimdışı çalışır. Telemetri, ağ çağrısı veya bulut bağlantısı yoktur. Tüm finansal toplamlar kesin Decimal aritmetiğiyle hesaplanır.",
        "en": "Reconcilia Studio v2.0 operates 100% offline with zero telemetry, network calls, or cloud dependencies. All financial totals use exact Decimal arithmetic.",
    },
}


def normalize_lang(lang: str | None) -> str:
    if not lang:
        return "tr"
    low = lang.strip().lower()
    if low.startswith("en"):
        return "en"
    return "tr"


def t(key: str, lang: str = "tr", **kwargs: object) -> str:
    lcode = normalize_lang(lang)
    entry = _CATALOG.get(key)
    if entry is None:
        return key
    text = entry.get(lcode) or entry.get("en") or key
    if kwargs:
        try:
            return text.format(**kwargs)
        except Exception:
            return text
    return text
