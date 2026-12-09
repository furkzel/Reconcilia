"""Lightweight optional 7-step interactive guided workflow overlay for Reconcilia Studio."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Callable

from PySide6.QtCore import QEasingCurve, QPoint, QPropertyAnimation, QRect, Qt, QTimer, Signal
from PySide6.QtGui import QKeyEvent, QKeySequence, QRegion, QShortcut
from PySide6.QtWidgets import (
    QFrame,
    QGraphicsOpacityEffect,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from ..i18n import t


@dataclass(frozen=True)
class GuideStepSpec:
    section: str
    transfer_step: int | None
    title_key: str
    body_key: str
    target_getter: Callable[[], QWidget | None]


class GuidedWorkflowOverlay(QWidget):
    """Non-destructive interactive walkthrough across Reconcilia's 7 operational steps."""

    dismissed = Signal(bool)  # completed=True on Finish, False on Skip

    def __init__(self, parent: QWidget, steps: list[GuideStepSpec], on_navigate: Callable[[str, int | None], None]) -> None:
        super().__init__(parent)
        self.steps = steps
        self.on_navigate = on_navigate
        self.lang = "tr"
        self.current_step = 0
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, False)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setVisible(False)

        self.highlight = QFrame(self)
        self.highlight.setObjectName("GuideHighlight")
        self.highlight.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)

        self.card = QFrame(self)
        self.card.setObjectName("GuideCard")
        self.card.setFixedWidth(400)
        lay = QVBoxLayout(self.card)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)

        hdr = QHBoxLayout()
        self.lbl_counter = QLabel()
        self.lbl_counter.setObjectName("MutedLabel")
        self.btn_close = QPushButton("×")
        self.btn_close.setFixedSize(28, 26)
        self.btn_close.setStyleSheet("padding: 0px; font-weight: 700;")
        hdr.addWidget(self.lbl_counter, 1)
        hdr.addWidget(self.btn_close)
        lay.addLayout(hdr)

        self.lbl_title = QLabel()
        self.lbl_title.setObjectName("SectionHeader")
        self.lbl_title.setWordWrap(True)
        self.lbl_body = QLabel()
        self.lbl_body.setWordWrap(True)
        lay.addWidget(self.lbl_title)
        lay.addWidget(self.lbl_body)

        btns = QHBoxLayout()
        self.btn_skip = QPushButton()
        self.btn_back = QPushButton()
        self.btn_next = QPushButton()
        self.btn_next.setObjectName("PrimaryButton")
        btns.addWidget(self.btn_skip)
        btns.addStretch(1)
        btns.addWidget(self.btn_back)
        btns.addWidget(self.btn_next)
        lay.addLayout(btns)

        self._opacity = QGraphicsOpacityEffect(self.card)
        self.card.setGraphicsEffect(self._opacity)
        self._fade_anim = QPropertyAnimation(self._opacity, b"opacity", self)
        self._fade_anim.setDuration(120)
        self.reduced_motion = False  # persisted preference; when on, steps switch without transitions
        self._fade_anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        # Esc always closes the guide (the shortcut only fires while the overlay is visible).
        self._esc = QShortcut(QKeySequence(Qt.Key.Key_Escape), self)
        self._esc.setContext(Qt.ShortcutContext.WindowShortcut)
        self._esc.activated.connect(lambda: self.stop(completed=False))
        self.btn_close.clicked.connect(lambda: self.stop(completed=False))
        self.btn_skip.clicked.connect(lambda: self.stop(completed=False))
        self.btn_back.clicked.connect(self.prev_step)
        self.btn_next.clicked.connect(self.next_step)

    def start(self, step_index: int = 0) -> None:
        self.current_step = max(0, min(step_index, len(self.steps) - 1))
        if self.parentWidget() is not None:
            self.setGeometry(self.parentWidget().rect())
        self.setVisible(True)
        self.raise_()
        self.setFocus(Qt.FocusReason.PopupFocusReason)
        self._apply_step(animate=True)

    def stop(self, *, completed: bool = False) -> None:
        self.setVisible(False)
        self.dismissed.emit(completed)

    def next_step(self) -> None:
        if self.current_step + 1 >= len(self.steps):
            self.stop(completed=True)
            return
        self.current_step += 1
        self._apply_step(animate=True)

    def prev_step(self) -> None:
        if self.current_step > 0:
            self.current_step -= 1
            self._apply_step(animate=True)

    def retranslate_ui(self, lang: str) -> None:
        self.lang = lang
        if self.isVisible():
            self._render_step_text()
            self.reposition()

    def reposition(self) -> None:
        parent = self.parentWidget()
        if parent is None or not self.isVisible():
            return
        self.setGeometry(parent.rect())
        spec = self.steps[self.current_step]
        target = spec.target_getter()
        card_w = min(400, max(280, self.width() - 32))
        self.card.setFixedWidth(card_w)
        self.lbl_title.setMaximumWidth(card_w - 36)
        self.lbl_body.setMaximumWidth(card_w - 36)
        self.card.setMinimumHeight(165)
        self.card.adjustSize()

        if target is not None and target.isVisible():
            top_left = self.mapFromGlobal(target.mapToGlobal(QPoint(0, 0)))
            hl = QRect(top_left, target.size()).adjusted(-4, -4, 4, 4)
            hl = hl.intersected(self.rect().adjusted(4, 4, -4, -4))
            self.highlight.setGeometry(hl)
            self.highlight.setVisible(True)

            # Place card cleanly below target, above target, or bottom-right inside window
            x = max(16, min(hl.left(), self.width() - self.card.width() - 16))
            y_below = hl.bottom() + 12
            y_above = hl.top() - self.card.height() - 12
            if y_below + self.card.height() <= self.height() - 16:
                y = y_below
            elif y_above >= 16:
                y = y_above
            else:
                x = max(16, self.width() - self.card.width() - 20)
                y = max(16, self.height() - self.card.height() - 28)
            self.card.move(x, y)
        else:
            self.highlight.setVisible(False)
            self.card.move(
                max(16, (self.width() - self.card.width()) // 2),
                max(16, self.height() - self.card.height() - 32),
            )
        self.highlight.raise_()
        self.card.raise_()
        self._update_mask()

    def _update_mask(self) -> None:
        """Only the card and the highlight ring take part in hit-testing: every other click (and the highlighted
        control itself) reaches the application underneath, so the guide never blocks the window."""
        region = QRegion(self.card.geometry())
        if self.highlight.isVisible():
            hl = self.highlight.geometry()
            ring = QRegion(hl).subtracted(QRegion(hl.adjusted(3, 3, -3, -3)))
            region = region.united(ring)
        self.setMask(region)

    def keyPressEvent(self, event: QKeyEvent) -> None:  # noqa: N802
        if event.key() == Qt.Key.Key_Escape:
            self.stop(completed=False)
            return
        super().keyPressEvent(event)

    def _render_step_text(self) -> None:
        spec = self.steps[self.current_step]
        self.lbl_counter.setText(t("guide_step_counter", self.lang, current=self.current_step + 1, total=len(self.steps)))
        self.lbl_title.setText(t(spec.title_key, self.lang))
        self.lbl_body.setText(t(spec.body_key, self.lang))
        self.btn_skip.setText(t("guide_skip", self.lang))
        self.btn_back.setText(t("guide_back", self.lang))
        self.btn_back.setEnabled(self.current_step > 0)
        is_last = self.current_step + 1 >= len(self.steps)
        self.btn_next.setText(t("guide_finish" if is_last else "guide_next", self.lang))

    def _apply_step(self, *, animate: bool = False) -> None:
        spec = self.steps[self.current_step]
        self.on_navigate(spec.section, spec.transfer_step)
        parent = self.parentWidget()
        if parent is not None and parent.layout() is not None:
            parent.layout().activate()
        self._render_step_text()
        self.reposition()
        QTimer.singleShot(0, self.reposition)
        if animate and self.isVisible() and not self.reduced_motion:
            self._fade_anim.stop()
            self._fade_anim.setStartValue(0.35)
            self._fade_anim.setEndValue(1.0)
            self._fade_anim.start()
