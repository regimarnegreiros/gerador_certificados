"""
Campo de entrada de data guiado: bloqueia caracteres estranhos na digitação,
formata automaticamente no padrão DD/MM/AAAA, corrige dias/meses impossíveis
e oferece seletor em calendário popup.
"""

from datetime import datetime, timedelta
from typing import Callable, Optional

from PySide6.QtCore import QDate, QLocale, QSize, Qt, Signal
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (
    QCalendarWidget,
    QFrame,
    QHBoxLayout,
    QPushButton,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from core.config import corrigir_data_automatica, normalizar_data_flexivel, parse_date
from gui.theme import _resolver_pasta_assets_gui
from gui.widgets.controls import aplicar_estado_validacao_campo
from gui.widgets.masked_line_edit import CampoMascaradoBase


class _DataLineEdit(CampoMascaradoBase):
    """QLineEdit guiado para DD/MM/AAAA com bloqueio de letras e ajuste de calendário."""

    def __init__(self, permitir_vazio: bool = False, fallback_fn: Optional[Callable[[], str]] = None, parent=None):
        self._fallback_fn_ext = fallback_fn
        super().__init__(
            separador="/",
            separadores_alternativos=("-", "."),
            max_digitos=8,
            corrigir_fn=self._corrigir_com_fallback,
            permitir_vazio=permitir_vazio,
            passo_fn=self._incrementar_dias,
            parent=parent,
        )

    def definir_fallback_fn(self, fn: Optional[Callable[[], str]]) -> None:
        self._fallback_fn_ext = fn

    def _corrigir_com_fallback(self, texto: str, ultimo_valido: str) -> str:
        fb = ultimo_valido
        if not fb and self._fallback_fn_ext is not None:
            fb = self._fallback_fn_ext().strip()
        return corrigir_data_automatica(texto, fallback=fb)

    def _incrementar_dias(self, direcao: int) -> None:
        atual = self.corrigir_agora()
        if not atual:
            fb = self._fallback_fn_ext().strip() if self._fallback_fn_ext is not None else ""
            base = parse_date(normalizar_data_flexivel(fb)) if fb else datetime.now()
        else:
            base = parse_date(atual) + timedelta(days=direcao)
        novo = base.strftime("%d/%m/%Y")
        self._aplicar_texto_com_cursor(novo, len(novo))
        self.registrar_valor_valido(novo)

    def _formatar_digitos(self, digitos: str, preservar_barra_final: bool = False) -> str:
        d = digitos[:8]
        if not d:
            return ""
        if len(d) == 1:
            return d
        dd = max(1, min(31, int(d[:2])))
        if len(d) == 2:
            return f"{dd:02d}/"
        if len(d) == 3:
            return f"{dd:02d}/{d[2]}"
        mm = max(1, min(12, int(d[2:4])))
        if len(d) == 4:
            return f"{dd:02d}/{mm:02d}/"
        if len(d) < 8:
            return f"{dd:02d}/{mm:02d}/{d[4:]}"
        return self._corrigir_com_fallback(f"{dd:02d}/{mm:02d}/{d[4:8]}", self._ultimo_valido)


class CampoDataWidget(QWidget):
    """Campo de data DD/MM/AAAA com digitação protegida, autocorreção e calendário."""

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
        self._data_minima_fn: Optional[Callable[[], str]] = None
        self._popup: Optional[QFrame] = None
        self._calendario: Optional[QCalendarWidget] = None

        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(4)

        self.line_edit = _DataLineEdit(permitir_vazio=permitir_vazio, parent=self)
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
        self.line_edit.definir_fallback_fn(fn)

    def definir_data_minima(self, fn: Callable[[], str]) -> None:
        """Define data mínima permitida (bloqueia anteriores no calendário e ajusta ao sair)."""
        self._data_minima_fn = fn

    def definir_estado_validacao(self, estado: str, mensagem: str = "") -> None:
        aplicar_estado_validacao_campo(self.line_edit, estado, mensagem)

    def _obter_data_minima_qdate(self) -> Optional[QDate]:
        if self._data_minima_fn is None:
            return None
        raw = self._data_minima_fn().strip()
        if not raw:
            return None
        try:
            dt = parse_date(normalizar_data_flexivel(raw))
            return QDate(dt.year, dt.month, dt.day)
        except Exception:
            return None

    def _aplicar_limite_minimo_texto(self, texto: str) -> str:
        limpo = texto.strip()
        if not limpo:
            return ""
        qmin = self._obter_data_minima_qdate()
        if qmin is None:
            return limpo
        try:
            dt = parse_date(limpo)
            dt_min = datetime(qmin.year(), qmin.month(), qmin.day())
            if dt < dt_min:
                ajustado = dt_min.strftime("%d/%m/%Y")
                self.line_edit.setText(ajustado)
                return ajustado
        except Exception:
            pass
        return limpo

    def _ao_finalizar_edicao(self) -> None:
        corrigido = self.line_edit.corrigir_agora()
        self._aplicar_limite_minimo_texto(corrigido)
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
                q = QDate(dt.year, dt.month, dt.day)
                qmin = self._obter_data_minima_qdate()
                if qmin is not None and q < qmin:
                    return qmin
                return q
            except Exception:
                continue
        hoje = datetime.now()
        q = QDate(hoje.year, hoje.month, hoje.day)
        qmin = self._obter_data_minima_qdate()
        if qmin is not None and q < qmin:
            return qmin
        return q

    def abrir_calendario(self) -> None:
        self._garantir_popup()
        assert self._popup is not None and self._calendario is not None

        qmin = self._obter_data_minima_qdate()
        self._calendario.setMinimumDate(qmin if qmin is not None else QDate(1900, 1, 1))

        qdate = self._resolver_qdate_inicial()
        self._calendario.setSelectedDate(qdate)
        self._calendario.setCurrentPage(qdate.year(), qdate.month())

        pos = self.line_edit.mapToGlobal(self.line_edit.rect().bottomLeft())
        self._popup.adjustSize()
        self._popup.move(pos)
        self._popup.show()

    def _ao_selecionar_no_calendario(self, qdate: QDate) -> None:
        qmin = self._obter_data_minima_qdate()
        if qmin is not None and qdate < qmin:
            qdate = qmin
        texto = qdate.toString("dd/MM/yyyy")
        self.line_edit.setText(texto)
        self.line_edit.registrar_valor_valido(texto)
        if self._popup is not None:
            self._popup.hide()
        self.editingFinished.emit()

    def _ao_limpar_data(self) -> None:
        self.line_edit.setText("")
        self.line_edit.registrar_valor_valido("")
        if self._popup is not None:
            self._popup.hide()
        self.editingFinished.emit()
