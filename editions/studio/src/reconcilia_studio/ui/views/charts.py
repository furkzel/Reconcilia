"""Native QPainter charts for Studio A1-A9 analytics (zero external plotting dependencies)."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import QWidget

from ...i18n import t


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
        self.values: list[float] = []
        self.tri_origins: list[str] = []
        self.tri_devs: list[int] = []
        self.tri_matrix: dict[tuple[str, int], float | None] = {}
        self.empty_message = ""

    def set_theme(self, theme: str) -> None:
        self.theme = "dark" if str(theme).lower() == "dark" else "light"
        self.update()

    def set_language(self, lang: str) -> None:
        self.lang = "en" if str(lang).lower().startswith("en") else "tr"
        if self.mode == "empty" and not self.empty_message:
            self.update()

    def set_empty(self, title: str = "", message: str = "") -> None:
        self.mode = "empty"
        self.title = title
        self.empty_message = message
        self.labels = []
        self.values = []
        self.tri_matrix = {}
        self.update()

    def set_bar_data(self, title: str, labels: list[str], values: list[float]) -> None:
        clean = [(str(lbl), float(v)) for lbl, v in zip(labels, values) if v is not None]
        if not clean:
            self.set_empty(title)
            return
        self.mode = "bar"
        self.title = title
        self.labels = [c[0] for c in clean[:12]]
        self.values = [c[1] for c in clean[:12]]
        self.update()

    def set_line_data(self, title: str, labels: list[str], values: list[float]) -> None:
        clean = [(str(lbl), float(v)) for lbl, v in zip(labels, values) if v is not None]
        if not clean:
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
        observed = [v for v in matrix.values() if v is not None]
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
        cols = [str(c.get("name", "")) for c in (res.get("columns") or [])]
        rows = list(res.get("rows") or [])
        if not rows:
            self.set_empty(f"{tid}" if tid else "")
            return
        if tid == "A1":
            items = [(str(r[0]), float(r[2])) for r in rows[:12] if len(r) > 2 and r[2] is not None]
            self.set_bar_data("A1 · Column Completeness (%)", [k for k, _ in items], [v for _, v in items])
            return
        if tid == "A2":
            self.set_line_data(
                "A2 · Monthly Sum Trend",
                [str(r[0]) for r in rows],
                [float(r[2]) if r[2] is not None else 0.0 for r in rows],
            )
            return
        if tid == "A3":
            items = [(str(r[0]), float(r[-1])) for r in rows[:12] if r and r[-1] is not None]
            self.set_bar_data("A3 · Category Total Breakdown", [k for k, _ in items], [v for _, v in items])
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
            self.set_heatmap_data("A4 · Cumulative Development Triangle (unobserved blank)", origins, devs, mat)
            return
        if tid == "A5":
            items = [(str(r[0]), float(r[1])) for r in rows if len(r) > 1 and r[1] is not None]
            self.set_bar_data("A5 · Reporting Delay Distribution", [k for k, _ in items], [v for _, v in items])
            return
        if tid == "A6":
            items = [(str(r[1]), float(r[2])) for r in rows[:12] if len(r) > 2 and r[2] is not None]
            self.set_bar_data("A6 · Top-N Large Losses", [k for k, _ in items], [v for _, v in items])
            return
        if tid == "A7":
            items = [(f"Panel {r[0]}", float(r[2])) for r in rows if len(r) > 2 and r[2] is not None]
            self.set_bar_data("A7 · Batch Source Sum Impact", [k for k, _ in items], [v for _, v in items])
            return
        if tid == "A8":
            items = []
            for r in rows:
                total = sum(int(x) for x in r[1:] if x is not None)
                if total > 0:
                    items.append((str(r[0]), float(total)))
            self.set_bar_data("A8 · Control WARN/BLOCK Findings", [k for k, _ in items[:12]], [v for _, v in items[:12]])
            return
        if tid == "A9":
            self.set_line_data(
                "A9 · Monthly Amount Sum",
                [str(r[0]) for r in rows],
                [float(r[4]) if len(r) > 4 and r[4] is not None else 0.0 for r in rows],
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
            max_v = max((abs(v) for v in self.values), default=1.0) or 1.0
            n = len(self.values)
            row_h = min(22.0, plot.height() / max(1, n))
            label_w = min(155.0, plot.width() * 0.34)
            bar_max_w = max(20.0, plot.width() - label_w - 78.0)
            p.setFont(label_font)
            for idx, (lbl, val) in enumerate(zip(self.labels, self.values)):
                y = plot.top() + idx * row_h
                p.setPen(text_primary)
                elided = lbl if len(lbl) <= 20 else lbl[:19] + "…"
                p.drawText(QRectF(plot.left(), y, label_w - 6, row_h), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, elided)
                bw = max(2.0, bar_max_w * (abs(val) / max_v))
                bar_rect = QRectF(plot.left() + label_w, y + 4, bw, max(6.0, row_h - 8))
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(accent if val >= 0 else QColor("#D97706"))
                p.drawRoundedRect(bar_rect, 3, 3)
                p.setPen(text_muted)
                p.drawText(QRectF(plot.left() + label_w + bw + 6, y, 68, row_h), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, f"{val:,.2f}")
        elif self.mode == "line":
            vals = self.values
            vmin = min(vals)
            vmax = max(vals)
            span = (vmax - vmin) or 1.0
            pad_l, pad_r, pad_t, pad_b = 56.0, 14.0, 8.0, 24.0
            area = QRectF(plot.left() + pad_l, plot.top() + pad_t, max(20.0, plot.width() - pad_l - pad_r), max(20.0, plot.height() - pad_t - pad_b))
            p.setFont(label_font)
            for step in range(4):
                gy = area.top() + (area.height() * step / 3.0)
                p.setPen(QPen(grid, 1))
                p.drawLine(int(area.left()), int(gy), int(area.right()), int(gy))
                gval = vmax - (span * step / 3.0)
                p.setPen(text_muted)
                p.drawText(QRectF(plot.left(), gy - 8, pad_l - 6, 16), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, f"{gval:,.0f}")
            pts = []
            cnt = len(vals)
            for i, v in enumerate(vals):
                px = area.left() + (area.width() * (i / max(1, cnt - 1))) if cnt > 1 else area.center().x()
                py = area.bottom() - ((v - vmin) / span) * area.height()
                pts.append((px, py))
            path = QPainterPath()
            for i, (px, py) in enumerate(pts):
                if i == 0:
                    path.moveTo(px, py)
                else:
                    path.lineTo(px, py)
            p.setPen(QPen(navy, 2))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawPath(path)
            p.setBrush(accent)
            p.setPen(Qt.PenStyle.NoPen)
            for px, py in pts:
                p.drawEllipse(int(px - 3), int(py - 3), 6, 6)
            p.setPen(text_muted)
            if self.labels:
                p.drawText(QRectF(area.left(), area.bottom() + 4, 120, 18), Qt.AlignmentFlag.AlignLeft, self.labels[0])
                p.drawText(QRectF(area.right() - 120, area.bottom() + 4, 120, 18), Qt.AlignmentFlag.AlignRight, self.labels[-1])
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
                    p.drawText(crect, Qt.AlignmentFlag.AlignCenter, f"{val:,.0f}")
        p.end()
