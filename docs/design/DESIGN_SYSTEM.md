# Reconcilia v2.0 RC3 — Shared Design System Specification

**Version:** `2.0.0-rc3`  
**Design Direction:** **Functional Minimalism** — modern, flat, compact, professional actuarial & financial workspace for both **Reconcilia Excel** and **Reconcilia Studio**.

---

## 1. Unified Color Tokens

| Token Role | Hex | RGB (VBA `Palet()`) | Usage |
| :--- | :--- | :--- | :--- |
| **Primary** (`prMarka`) | `#1D3949` | `RGB(29, 57, 73)` | Primary CTAs, active step indicator, active panel/tab highlight |
| **Accent** (`prVurgu`) | `#267F70` | `RGB(38, 127, 112)` | Active set pill, reconciliation match badge, secondary accent tabs |
| **Canvas** (`prYuzey`) | `#F5F7FA` | `RGB(245, 247, 250)` | Main workspace background, nav rail, alternating/ribbon ground |
| **Surface** (`prZemin`) | `#FFFFFF` | `RGB(255, 255, 255)` | Elevated flat cards, data tables, editable input fields |
| **Border** (`prCizgi`) | `#DCE3E9` | `RGB(220, 227, 233)` | 1px card strokes, subtle table hairlines |
| **Header / Surface Alt** (`prTabloBaslik`) | `#EDF2F7` | `RGB(237, 242, 247)` | Table headers, section headers |
| **Text Primary** (`prMetin`) | `#0F172A` | `RGB(15, 23, 42)` | Primary labels, values, headers |
| **Text Secondary** (`prIkincilMetin`) | `#475569` | `RGB(71, 85, 105)` | Descriptions, axis captions, subtle metadata |

### Accessible Semantic Status Tokens (WCAG AA >= 4.5:1, Always Paired With Symbol/Text)

| State | Foreground Hex | Background Hex | Mandatory Pairing Glyph |
| :--- | :--- | :--- | :--- |
| `PASS` / `OK` (`prOk` / `prOkZemin`) | `#15803D` (`RGB(21,128,61)`) | `#DCFCE7` (`RGB(220,252,231)`) | `✓` + `"OK"` / `"PASS"` / `"TUTUYOR"` |
| `WARN` / `DIKKAT` (`prDikkat` / `prDikkatZemin`) | `#92400E` (`RGB(146,64,14)`) | `#FEF3C7` (`RGB(254,243,199)`) | `!` + `"DIKKAT"` / `"WARN"` |
| `BLOCK` / `ENGEL` / `ERROR` (`prEngel` / `prEngelZemin`) | `#B91C1C` (`RGB(185,28,28)`) | `#FEE2E2` (`RGB(254,226,226)`) | `✕` + `"ENGEL"` / `"BLOCK"` |
| `SUGGESTION` (`prOneriMetin` / `prOneriZemin`) | `#6D28D9` (`RGB(109,40,217)`) | `#EDE9FE` (`RGB(237,233,254)`) | `?` + `"ONERI"` / `"SUGGESTED"` |
| `NOT_RUN` / `NOT_APPLICABLE` (`prPasifMetin`) | `#475569` / `#64748B` | `#F5F7FA` / `#FFFFFF` | `○` / `—` + explicit text |

- **Status Rule:** Color alone NEVER conveys status; every badge, scorecard row, and table pill pairs color with a distinct glyph (`✓`, `!`, `✕`, `○`) and explicit text status.
- **Studio Theme Support:** Studio defaults to **Light (`LIGHT_QSS`)** matching the shared `#1D3949`/`#267F70`/`#F5F7FA`/`#FFFFFF` tokens, with an optional corrected **Dark (`DARK_QSS`)** mode selectable in Settings.
- **Excel Native Theme:** Excel uses an Office-compatible light layout matching the shared tokens (`#1D3949`, `#267F70`, `#F5F7FA`, `#FFFFFF`, `#DCE3E9`) across all visible worksheets.

---

## 2. Typography & Spacing Scale

- **Font Family:** `Segoe UI` (Office/Windows system native; sans-serif fallback in Qt).
- **Scale:**
  - Page / Block Title: **15–16px** (`VBA YZ_BASLIK = 12pt`) Bold
  - Section Header: **13px** (`VBA YZ_BOLUM = 10pt`) SemiBold/Bold
  - Body / Table Cell: **12–13px** (`VBA YZ_GOVDE = 9.5pt`) Regular
  - Footnote / Badge / Axis Caption: **11px** (`VBA YZ_DIPNOT = 8.5pt`)
  - KPI Hero Metric (Denetim / Overview): **20px+** (`VBA YZ_GOSTERGE = 16pt`) Bold
- **Hierarchy & Progressive Disclosure:**
  - Studio primary nav has 5 destinations (`Overview`, `Transfer`, `Analytics`, `History`, `Sets`) plus `Settings & Diagnostics`. Technical JSON manifests, SHA-256 evidence details, and filters live behind clean collapsible panels / expandable drawers.
  - Excel surfaces `K1`–`K14` compactly on `Panel` alongside a live `K15`–`K30` status summary linking to the full `Kontroller` worksheet; technical helper sheets (`Bellek`, `Listeler*`) stay `xlSheetVeryHidden`.
