"""
Campo de entrada de data flexível: permite digitação livre (com formatação automática
para DD/MM/AAAA ao sair do campo) ou seleção rápida em calendário popup.
"""

from datetime import datetime
from typing import Callable, Optional

from PySide6.QtCore import QDate, QLocale, QSize, Qt, Signal
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (
    QCalendarWidget,
    QFrame,
    QHBoxLayout,
    QLineEdit,
    QPushButton,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from core.config import normalizar_data_flexivel, parse_date
from gui.theme import _resolver_pasta_assets_gui, aplicar_estado_validacao_campo


class CampoDataWidget(QWidget):
    """Campo de data DD/MM/AAAA com digitação flexível e seletor em calendário."""

    textChanged = Signal(str)
    editingFinished = Signal()

    def __init__(
        self,
        placeholder: str = "DD/MM/AAAA",
        permitir_vazio: bool = False,
        parent=None,
    ):
        super().__init__(parent)
        self._permitir_vazio = permitir_vazio
        self._fallback_data_fn: Optional[Callable[[], str]] = None
        self._popup: Optional[QFrame] = None
        self._calendario: Optional[QCalendarWidget] = None

        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(4)

        self.line_edit = QLineEdit()
        self.line_edit.setPlaceholderText(placeholder)
        self.line_edit.textChanged.connect(self.textChanged.emit)
        self.line_edit.editingFinished.connect(self._ao_finalizar_edicao)

        self.btn_calendario = QToolButton()
        self.btn_calendario.setObjectName("CalendarButton")
        self.btn_calendario.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_calendario.setToolTip("Abrir calendário para escolher a data")
        self.btn_calendario.setFixedSize(30, 30)

        ico_path = _resolver_pasta_assets_gui() / "calendar.png"
        if ico_path.exists():
            self.btn_calendario.setIcon(QIcon(str(ico_path)))
            self.btn_calendario.setIconSize(QSize(16, 16))
        else:
            self.btn_calendario.setText("...")

        self.btn_calendario.clicked.connect(self.abrir_calendario)

        layout.addWidget(self.line_edit, 1)
        layout.addWidget(self.btn_calendario)

    def text(self) -> str:
        return self.line_edit.text()

    def setText(self, texto: str) -> None:
        self.line_edit.setText(texto)

    def setPlaceholderText(self, texto: str) -> None:
        self.line_edit.setPlaceholderText(texto)

    def definir_fallback_data(self, fn: Callable[[], str]) -> None:
        """Define função que retorna uma data de referência caso o campo esteja vazio."""
        self._fallback_data_fn = fn

    def definir_estado_validacao(self, estado: str, mensagem: str = "") -> None:
        aplicar_estado_validacao_campo(self.line_edit, estado, mensagem)

    def _ao_finalizar_edicao(self) -> None:
        bruto = self.line_edit.text().strip()
        if bruto:
            try:
                norm = normalizar_data_flexivel(bruto)
                if norm != bruto:
                    self.line_edit.setText(norm)
            except ValueError:
                pass
        self.editingFinished.emit()

    def _garantir_popup(self) -> None:
        if self._popup is not None:
            return

        popup = QFrame(self, Qt.WindowType.Popup)
        popup.setObjectName("CalendarPopup")
        v = QVBoxLayout(popup)
        v.setContentsMargins(6, 6, 6, 6)
        v.setSpacing(6)

        cal = QCalendarWidget(popup)
        cal.setLocale(QLocale(QLocale.Language.Portuguese, QLocale.Country.Brazil))
        cal.setGridVisible(True)
        cal.setVerticalHeaderFormat(QCalendarWidget.VerticalHeaderFormat.NoVerticalHeader)
        assets_dir = _resolver_pasta_assets_gui()
        for obj_name, arq_ico in (("qt_calendar_prevmonth", "cal_prev.png"), ("qt_calendar_nextmonth", "cal_next.png")):
            btn_nav = cal.findChild(QToolButton, obj_name)
            p_ico = assets_dir / arq_ico
            if btn_nav is not None and p_ico.exists():
                btn_nav.setIcon(QIcon(str(p_ico)))
                btn_nav.setIconSize(QSize(14, 14))
        cal.clicked.connect(self._ao_selecionar_no_calendario)
        cal.activated.connect(self._ao_selecionar_no_calendario)
        v.addWidget(cal)

        barra = QHBoxLayout()
        barra.setSpacing(6)
        btn_hoje = QPushButton("Hoje")
        btn_hoje.clicked.connect(lambda: self._ao_selecionar_no_calendario(QDate.currentDate()))
        barra.addWidget(btn_hoje)

        if self._permitir_vazio:
            btn_limpar = QPushButton("Limpar")
            btn_limpar.clicked.connect(self._ao_limpar_data)
            barra.addWidget(btn_limpar)

        barra.addStretch(1)
        v.addLayout(barra)

        self._popup = popup
        self._calendario = cal

    def _resolver_qdate_inicial(self) -> QDate:
        candidatos = [self.line_edit.text().strip()]
        if self._fallback_data_fn is not None:
            candidatos.append(self._fallback_data_fn().strip())

        for cand in candidatos:
            if not cand:
                continue
            try:
                dt = parse_date(normalizar_data_flexivel(cand))
                return QDate(dt.year, dt.month, dt.day)
            except Exception:
                continue
        hoje = datetime.now()
        return QDate(hoje.year, hoje.month, hoje.day)

    def abrir_calendario(self) -> None:
        self._garantir_popup()
        assert self._popup is not None and self._calendario is not None

        qdate = self._resolver_qdate_inicial()
        self._calendario.setSelectedDate(qdate)
        self._calendario.setCurrentPage(qdate.year(), qdate.month())

        pos = self.line_edit.mapToGlobal(self.line_edit.rect().bottomLeft())
        self._popup.adjustSize()
        self._popup.move(pos)
        self._popup.show()

    def _ao_selecionar_no_calendario(self, qdate: QDate) -> None:
        self.line_edit.setText(qdate.toString("dd/MM/yyyy"))
        if self._popup is not None:
            self._popup.hide()
        self.editingFinished.emit()

    def _ao_limpar_data(self) -> None:
        self.line_edit.setText("")
        if self._popup is not None:
            self._popup.hide()
        self.editingFinished.emit()
