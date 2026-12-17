"""
Campos guiados para horários e duração de justificativa ('HH:MM:SS')
com bloqueio de teclas inválidas e correção automática de faixa.
"""

from datetime import datetime, timedelta

from PySide6.QtCore import QSize, QTime, Qt, Signal
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QTimeEdit,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from core.config import corrigir_horario_automatico, parse_time
from gui.theme import _resolver_pasta_assets_gui
from gui.widgets.controls import SemScrollWheelMixin
from gui.widgets.masked_line_edit import CampoMascaradoBase


class CampoHorarioLineEdit(CampoMascaradoBase):
    """Campo guiado HH:MM:SS que ajusta horas, minutos e segundos para a faixa válida."""

    def __init__(
        self,
        placeholder: str = "HH:MM:SS",
        permitir_vazio: bool = True,
        alinhamento: Qt.AlignmentFlag = Qt.AlignmentFlag.AlignLeft,
        parent=None,
    ):
        super().__init__(
            separador=":",
            separadores_alternativos=(".", ",", ";"),
            max_digitos=6,
            corrigir_fn=lambda txt, fb: corrigir_horario_automatico(txt, fallback=fb, permitir_segundos=True),
            permitir_vazio=permitir_vazio,
            passo_fn=self._incrementar_minutos,
            parent=parent,
        )
        self.setPlaceholderText(placeholder)
        self.setAlignment(alinhamento)

    def _incrementar_minutos(self, direcao: int) -> None:
        atual = self.corrigir_agora()
        if not atual:
            base = datetime(2000, 1, 1, 8, 0)
        else:
            t = parse_time(atual)
            base = datetime(2000, 1, 1, t.hour, t.minute, t.second) + timedelta(minutes=15 * direcao)
        min_dt = datetime(2000, 1, 1, 0, 0)
        max_dt = datetime(2000, 1, 1, 23, 59, 59)
        base = max(min_dt, min(max_dt, base))
        novo = base.strftime("%H:%M:%S")
        self._aplicar_texto_com_cursor(novo, len(novo))
        self.registrar_valor_valido(novo)

    def _formatar_digitos(self, digitos: str, preservar_barra_final: bool = False) -> str:
        d = digitos[:6]
        if not d:
            return ""
        if len(d) == 1:
            return f"0{d}:" if int(d) >= 3 else d
        hh = min(23, int(d[:2]))
        if len(d) == 2:
            return f"{hh:02d}:"
        if len(d) == 3:
            return f"{hh:02d}:{d[2]}"
        mm = min(59, int(d[2:4]))
        prefixo = f"{hh:02d}:{mm:02d}"
        if len(d) == 4:
            return prefixo + (":" if preservar_barra_final else "")
        if len(d) == 5:
            return f"{prefixo}:{d[4]}"
        return f"{prefixo}:{min(59, int(d[4:6])):02d}"

    def _formatar_enquanto_digita(self, digitos: str, digitos_antes: int) -> tuple[str, int]:
        if len(digitos) == 1 and int(digitos[0]) >= 3:
            # Hora iniciada com 3..9 só pode ser 03..09: expande imediatamente
            return f"0{digitos}:", 2
        novo = self._formatar_digitos(digitos)
        return novo, digitos_antes


class CampoHorarioWidget(QWidget):
    """Campo HH:MM:SS guiado com setas visíveis ↑/↓ para incremento rápido de 15 min."""

    textChanged = Signal(str)
    editingFinished = Signal()

    def __init__(
        self,
        placeholder: str = "HH:MM:SS",
        permitir_vazio: bool = True,
        alinhamento: Qt.AlignmentFlag = Qt.AlignmentFlag.AlignCenter,
        compacto: bool = False,
        parent=None,
    ):
        super().__init__(parent)
        self._compacto = compacto
        root = QHBoxLayout(self)
        root.setContentsMargins(3, 2, 3, 2) if compacto else root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        box = QFrame(self)
        box.setObjectName("HorarioContainer")
        box.setAutoFillBackground(True)
        hbox = QHBoxLayout(box)
        hbox.setContentsMargins(0, 0, 0, 0)
        hbox.setSpacing(0)

        self.line_edit = CampoHorarioLineEdit(
            placeholder=placeholder,
            permitir_vazio=permitir_vazio,
            alinhamento=alinhamento,
            parent=box,
        )
        self.line_edit.setObjectName("HorarioInnerInput")
        self.line_edit.setMinimumHeight(24 if compacto else 28)
        self.line_edit.textChanged.connect(self.textChanged.emit)
        self.line_edit.editingFinished.connect(self.editingFinished.emit)

        setas = QWidget(box)
        vbox = QVBoxLayout(setas)
        vbox.setContentsMargins(0, 0, 0, 0)
        vbox.setSpacing(0)

        assets = _resolver_pasta_assets_gui()
        self.btn_subir = QToolButton(setas)
        self.btn_subir.setObjectName("HorarioSpinUp")
        self.btn_subir.setFixedSize(17, 13 if compacto else 14)
        self.btn_subir.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_subir.setToolTip("Aumentar 15 minutos")
        self.btn_subir.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.btn_subir.setAutoRepeat(True)
        ico_up = assets / "arrow_up.png"
        if ico_up.exists():
            self.btn_subir.setIcon(QIcon(str(ico_up)))
            self.btn_subir.setIconSize(QSize(8, 8))
        else:
            self.btn_subir.setText("▲")
        self.btn_subir.clicked.connect(lambda: self._ao_clicar_seta(1))

        self.btn_descer = QToolButton(setas)
        self.btn_descer.setObjectName("HorarioSpinDown")
        self.btn_descer.setFixedSize(17, 13 if compacto else 14)
        self.btn_descer.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_descer.setToolTip("Diminuir 15 minutos")
        self.btn_descer.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.btn_descer.setAutoRepeat(True)
        ico_dn = assets / "arrow_down.png"
        if ico_dn.exists():
            self.btn_descer.setIcon(QIcon(str(ico_dn)))
            self.btn_descer.setIconSize(QSize(8, 8))
        else:
            self.btn_descer.setText("▼")
        self.btn_descer.clicked.connect(lambda: self._ao_clicar_seta(-1))

        vbox.addWidget(self.btn_subir)
        vbox.addWidget(self.btn_descer)

        hbox.addWidget(self.line_edit, 1)
        hbox.addWidget(setas)
        root.addWidget(box)

    def _ao_clicar_seta(self, direcao: int) -> None:
        self.line_edit._incrementar_minutos(direcao)
        self.editingFinished.emit()

    def text(self) -> str:
        return self.line_edit.text()

    def setText(self, texto: str) -> None:
        self.line_edit.setText(texto)

    def clear(self) -> None:
        self.line_edit.clear()

    def corrigir_agora(self) -> str:
        return self.line_edit.corrigir_agora()

    def sizeHint(self) -> QSize:
        return QSize(112 if self._compacto else 155, 30 if self._compacto else 32)

    def registrar_valor_valido(self, valor: str) -> None:
        self.line_edit.registrar_valor_valido(valor)


class CampoDuracaoTimeEdit(SemScrollWheelMixin, QTimeEdit):
    """
    Seletor estruturado de duração (HH:MM:SS) para abono de faltas:
    impede caracteres inválidos, ignora scroll do mouse, garante tempo >= 00:00:01 e oferece setas ↑/↓.
    """

    def __init__(self, segundos_iniciais: int = 3600, parent=None):
        super().__init__(parent)
        self.setDisplayFormat("HH:mm:ss")
        self.setMinimumTime(QTime(0, 0, 1))
        self.setMaximumTime(QTime(23, 59, 59))
        self.setWrapping(False)
        self.definir_segundos(segundos_iniciais)

    def definir_segundos(self, segundos: int) -> None:
        seg_lim = max(1, min(86399, int(segundos or 0)))
        h = seg_lim // 3600
        m = (seg_lim % 3600) // 60
        s = seg_lim % 60
        self.setTime(QTime(h, m, s))

    def obter_segundos(self) -> int:
        t = self.time()
        return max(1, t.hour() * 3600 + t.minute() * 60 + t.second())

    def setText(self, texto: str) -> None:
        norm = corrigir_horario_automatico(texto, fallback="00:00:01", permitir_segundos=True)
        if not norm:
            self.setTime(QTime(0, 0, 1))
            return
        t = parse_time(norm)
        qt = QTime(t.hour, t.minute, t.second)
        if qt < self.minimumTime():
            qt = self.minimumTime()
        self.setTime(qt)
