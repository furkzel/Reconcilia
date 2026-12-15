"""Native QPainter charts for Studio A1-A9 analytics (zero external plotting dependencies)."""
from __future__ import annotations

import math
from typing import Any

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import QWidget

from ...i18n import t


def _fmt_compact(val: float) -> str:
    """Format chart axis, bar, and heatmap numbers concisely without clipping."""
    av = abs(val)
    if av >= 1_000_000_000:
        return f"{val / 1_000_000_000:.2f}B"
    if av >= 1_000_000:
        return f"{val / 1_000_000:.2f}M"
    if av >= 100_000:
        return f"{val / 1_000:.1f}K"
    if av >= 100:
        return f"{val:,.0f}"
    if av >= 1:
        return f"{val:,.2f}"
    if av == 0:
        return "0"
    return f"{val:.3f}"


class ReconciliaChartWidget(QWidget):
    """Renders crisp, theme-aware vector charts via Qt QPainter with honest empty states."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setMinimumHeight(210)
        self.setMaximumHeight(290)
        self.lang = "tr"
        self.theme = "light"
        self.mode = "empty"  # "bar" | "line" | "heatmap" | "empty"
        self.title = ""
        self.labels: list[str] = []
        self.values: list[float | None] = []
        self.tri_origins: list[str] = []
        self.tri_devs: list[int] = []
        self.tri_matrix: dict[tuple[str, int], float | None] = {}
        self.empty_message = ""

    def set_theme(self, theme: str) -> None:
        self.theme = "dark" if str(theme).lower() == "dark" else "light"
        self.update()

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.update()

    def set_empty(self, title: str = "", message: str = "") -> None:
        self.mode = "empty"
        self.title = title
        self.empty_message = message
        self.labels = []
        self.values = []
        self.tri_origins = []
        self.tri_devs = []
        self.tri_matrix = {}
        self.update()

    def set_bar_data(self, title: str, labels: list[str], values: list[float]) -> None:
        clean = [
            (str(lbl), float(v))
            for lbl, v in zip(labels, values)
            if v is not None and math.isfinite(float(v))
        ]
        if not clean:
            self.set_empty(title)
            return
        self.mode = "bar"
        self.title = title
        self.labels = [c[0] for c in clean[:12]]
        self.values = [c[1] for c in clean[:12]]
        self.update()

    def set_line_data(self, title: str, labels: list[str], values: list[float | None]) -> None:
        clean = [
            (str(lbl), (None if v is None else float(v)))
            for lbl, v in zip(labels, values)
            if v is None or math.isfinite(float(v))
        ]
        if not any(v is not None for _, v in clean):
            self.set_empty(title)
            return
        self.mode = "line"
        self.title = title
        self.labels = [c[0] for c in clean[-24:]]
        self.values = [c[1] for c in clean[-24:]]
        self.update()

    def set_heatmap_data(
        self,
        title: str,
        origins: list[str],
        devs: list[int],
        matrix: dict[tuple[str, int], float | None],
    ) -> None:
        observed = [v for v in matrix.values() if v is not None and math.isfinite(v)]
        if not origins or not devs or not observed:
            self.set_empty(title)
            return
        self.mode = "heatmap"
        self.title = title
        self.tri_origins = origins[:10]
        self.tri_devs = devs[:10]
        self.tri_matrix = matrix
        self.update()

    def apply_analytics_result(self, res: dict[str, Any]) -> None:
        tid = str(res.get("template_id") or "")
        title = f"{tid} · {t(f'chart_{tid}', self.lang)}" if tid in {f"A{number}" for number in range(1, 10)} else tid
        cols = [str(c.get("name", "")) for c in (res.get("columns") or [])]
        rows = list(res.get("rows") or [])
        if not rows:
            self.set_empty(title)
            return
        if tid == "A1":
            items = [(str(r[0]), float(r[2])) for r in rows[:12] if len(r) > 2 and r[2] is not None]
            self.set_bar_data(title, [k for k, _ in items], [v for _, v in items])
            return
        if tid == "A2":
            self.set_line_data(
                title,
                [str(r[0]) for r in rows],
                [(float(r[2]) if r[2] is not None else None) for r in rows],
            )
            return
        if tid == "A3":
            items = [(str(r[0]), float(r[-1])) for r in rows[:12] if r and r[-1] is not None]
            self.set_bar_data(title, [k for k, _ in items], [v for _, v in items])
            return
        if tid == "A4":
            devs = [i for i in range(1, len(cols))]
            origins = [str(r[0]) for r in rows]
            mat: dict[tuple[str, int], float | None] = {}
            for r in rows:
                o = str(r[0])
                for d in devs:
                    raw = r[d] if d < len(r) else None
                    mat[(o, d)] = None if raw is None else float(raw)
            self.set_heatmap_data(title, origins, devs, mat)
            return
        if tid == "A5":
            items = [(str(r[0]), float(r[1])) for r in rows if len(r) > 1 and r[1] is not None]
            self.set_bar_data(title, [k for k, _ in items], [v for _, v in items])
            return
        if tid == "A6":
            items = [(str(r[1]), float(r[2])) for r in rows[:12] if len(r) > 2 and r[2] is not None]
            self.set_bar_data(title, [k for k, _ in items], [v for _, v in items])
            return
        if res.get("scope") == "verified_receipt":
            counts = res.get("summary_metrics") or {}
            keys = [k for k in ("read", "excluded_by_filters", "eligible", "written", "verified")
                    if counts.get(k) is not None]
            if keys:
                self.set_bar_data(t("A7", self.lang), [t("rpt_rows_" + k, self.lang) for k in keys],
                                  [float(counts[k]) for k in keys])
            else:
                self.set_empty(title)
            return
        if tid == "A7":
            items = [(f'{t("set_panel", self.lang)} {r[0]}', float(r[2])) for r in rows if len(r) > 2 and r[2] is not None]
            self.set_bar_data(title, [k for k, _ in items], [v for _, v in items])
            return
        if tid == "A8":
            items = []
            for r in rows:
                total = sum(int(x) for x in r[1:] if x is not None)
                if total > 0:
                    items.append((str(r[0]), float(total)))
            self.set_bar_data(title, [k for k, _ in items[:12]], [v for _, v in items[:12]])
            return
        if tid == "A9":
            self.set_line_data(
                title,
                [str(r[0]) for r in rows],
                [(float(r[4]) if len(r) > 4 and r[4] is not None else None) for r in rows],
            )
            return
        self.set_empty(tid)

    def paintEvent(self, event: Any) -> None:  # noqa: N802
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        is_dark = self.theme == "dark"
        bg = QColor("#182530" if is_dark else "#FFFFFF")
        border = QColor("#2B3D4F" if is_dark else "#DCE3E9")
        text_primary = QColor("#E2E8F0" if is_dark else "#1E293B")
        text_muted = QColor("#94A3B8" if is_dark else "#64748B")
        accent = QColor("#2DD4BF" if is_dark else "#267F70")
        neg_amber = QColor("#F59E0B" if is_dark else "#D97706")
        navy = QColor("#38BDF8" if is_dark else "#1D3949")
        grid = QColor("#243647" if is_dark else "#EEF2F6")

        rect = QRectF(1, 1, max(10, self.width() - 2), max(10, self.height() - 2))
        p.setBrush(bg)
        p.setPen(QPen(border, 1))
        p.drawRoundedRect(rect, 8, 8)

        title_font = QFont("Segoe UI", 9, QFont.Weight.DemiBold)
        label_font = QFont("Segoe UI", 8)
        p.setFont(title_font)
        p.setPen(text_primary)
        if self.title:
            p.drawText(QRectF(14, 8, self.width() - 28, 22), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, self.title)

        if self.mode == "empty":
            p.setFont(label_font)
            p.setPen(text_muted)
            msg = self.empty_message or t("lbl_chart_empty", self.lang)
            p.drawText(QRectF(20, 34, self.width() - 40, self.height() - 46), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, msg)
            p.end()
            return

        plot = QRectF(14, 34, max(40, self.width() - 28), max(40, self.height() - 48))

        if self.mode == "bar":
            bar_vals = [float(v) for v in self.values if v is not None]
            has_neg = any(v < 0 for v in bar_vals)
            if has_neg:
                p.setFont(label_font)
                p.setPen(text_muted)
                p.drawText(QRectF(plot.right() - 160, 8, 160, 22), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, "+ Teal   − Amber")
            max_v = max((abs(v) for v in bar_vals), default=1.0) or 1.0
            n = len(bar_vals)
            row_h = min(22.0, plot.height() / max(1, n))
            label_w = min(165.0, plot.width() * 0.32)
            val_w = 88.0
            bar_max_w = max(20.0, plot.width() - label_w - val_w - 8.0)
            p.setFont(label_font)
            for idx, (lbl, val) in enumerate(zip(self.labels, bar_vals)):
                y = plot.top() + idx * row_h
                p.setPen(text_primary)
                elided = lbl if len(lbl) <= 22 else lbl[:21] + "…"
                p.drawText(QRectF(plot.left(), y, label_w - 6, row_h), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, elided)
                bw = max(2.0, bar_max_w * (abs(val) / max_v))
                bar_rect = QRectF(plot.left() + label_w, y + 4, bw, max(6.0, row_h - 8))
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(accent if val >= 0 else neg_amber)
                p.drawRoundedRect(bar_rect, 3, 3)
                p.setPen(text_muted)
                p.drawText(QRectF(plot.left() + label_w + bw + 6, y, val_w, row_h), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, _fmt_compact(val))
        elif self.mode == "line":
            numeric_vals = [v for v in self.values if v is not None]
            vmin = min(numeric_vals)
            vmax = max(numeric_vals)
            span = (vmax - vmin) or 1.0
            pad_l, pad_r, pad_t, pad_b = 68.0, 14.0, 8.0, 24.0
            area = QRectF(plot.left() + pad_l, plot.top() + pad_t, max(20.0, plot.width() - pad_l - pad_r), max(20.0, plot.height() - pad_t - pad_b))
            p.setFont(label_font)
            for step in range(4):
                gy = area.top() + (area.height() * step / 3.0)
                p.setPen(QPen(grid, 1))
                p.drawLine(int(area.left()), int(gy), int(area.right()), int(gy))
                gval = vmax - (span * step / 3.0)
                p.setPen(text_muted)
                p.drawText(QRectF(plot.left(), gy - 8, pad_l - 8, 16), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, _fmt_compact(gval))
            pts: list[tuple[float, float] | None] = []
            cnt = len(self.values)
            for i, v in enumerate(self.values):
                if v is None:
                    pts.append(None)
                    continue
                px = area.left() + (area.width() * (i / max(1, cnt - 1))) if cnt > 1 else area.center().x()
                py = area.bottom() - ((v - vmin) / span) * area.height()
                pts.append((px, py))
            path = QPainterPath()
            started = False
            for pt in pts:
                if pt is None:
                    started = False
                    continue
                if not started:
                    path.moveTo(pt[0], pt[1])
                    started = True
                else:
                    path.lineTo(pt[0], pt[1])
            p.setPen(QPen(navy, 2))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawPath(path)
            p.setBrush(accent)
            p.setPen(Qt.PenStyle.NoPen)
            for pt in pts:
                if pt is not None:
                    p.drawEllipse(int(pt[0] - 3), int(pt[1] - 3), 6, 6)
            p.setPen(text_muted)
            if self.labels:
                if len(self.labels) == 1:
                    p.drawText(QRectF(area.left(), area.bottom() + 4, area.width(), 18), Qt.AlignmentFlag.AlignCenter, self.labels[0])
                else:
                    p.drawText(QRectF(area.left(), area.bottom() + 4, 140, 18), Qt.AlignmentFlag.AlignLeft, self.labels[0])
                    p.drawText(QRectF(area.right() - 140, area.bottom() + 4, 140, 18), Qt.AlignmentFlag.AlignRight, self.labels[-1])
        elif self.mode == "heatmap":
            observed = [v for v in self.tri_matrix.values() if v is not None]
            vmax = max((abs(v) for v in observed), default=1.0) or 1.0
            nrows = len(self.tri_origins)
            ncols = len(self.tri_devs)
            org_w = 56.0
            cell_w = max(24.0, (plot.width() - org_w) / max(1, ncols))
            cell_h = max(14.0, (plot.height() - 20.0) / max(1, nrows))
            p.setFont(label_font)
            for j, d in enumerate(self.tri_devs):
                p.setPen(text_muted)
                p.drawText(QRectF(plot.left() + org_w + j * cell_w, plot.top(), cell_w, 18), Qt.AlignmentFlag.AlignCenter, f"D{d}")
            for i, o in enumerate(self.tri_origins):
                ry = plot.top() + 20.0 + i * cell_h
                p.setPen(text_primary)
                p.drawText(QRectF(plot.left(), ry, org_w - 4, cell_h), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, str(o))
                for j, d in enumerate(self.tri_devs):
                    val = self.tri_matrix.get((o, d))
                    crect = QRectF(plot.left() + org_w + j * cell_w + 1, ry + 1, cell_w - 2, cell_h - 2)
                    if val is None:
                        # Unobserved triangle tail MUST stay blank (not zero)
                        p.setPen(QPen(grid, 1))
                        p.setBrush(Qt.BrushStyle.NoBrush)
                        p.drawRect(crect)
                        continue
                    ratio = min(1.0, abs(val) / vmax)
                    if is_dark:
                        fill = QColor(30, int(65 + 115 * ratio), int(85 + 95 * ratio))
                    else:
                        fill = QColor(int(238 - 175 * ratio), int(247 - 95 * ratio), int(244 - 110 * ratio))
                    p.setPen(QPen(border, 0.5))
                    p.setBrush(fill)
                    p.drawRect(crect)
                    p.setPen(QColor("#FFFFFF") if ratio > 0.6 else text_primary)
                    p.drawText(crect, Qt.AlignmentFlag.AlignCenter, _fmt_compact(val))
        p.end()
