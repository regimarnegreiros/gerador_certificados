"""
Campos guiados para horários ('HH:MM') e duração de justificativa ('HH:MM:SS')
com bloqueio de teclas inválidas e correção automática de faixa.
"""

from datetime import datetime, timedelta

from PySide6.QtCore import QTime, Qt
from PySide6.QtWidgets import QTimeEdit

from core.config import corrigir_horario_automatico, parse_time
from gui.widgets.masked_line_edit import CampoMascaradoBase


class CampoHorarioLineEdit(CampoMascaradoBase):
    """Campo guiado HH:MM que impede letras e ajusta hora/minuto para faixa válida."""

    def __init__(
        self,
        placeholder: str = "HH:MM (ex: 08:30)",
        permitir_vazio: bool = True,
        alinhamento: Qt.AlignmentFlag = Qt.AlignmentFlag.AlignLeft,
        parent=None,
    ):
        super().__init__(
            separador=":",
            separadores_alternativos=(".", ",", ";"),
            max_digitos=4,
            corrigir_fn=lambda txt, fb: corrigir_horario_automatico(txt, fallback=fb),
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
            base = datetime(2000, 1, 1, t.hour, t.minute) + timedelta(minutes=15 * direcao)
        min_dt = datetime(2000, 1, 1, 0, 0)
        max_dt = datetime(2000, 1, 1, 23, 59)
        base = max(min_dt, min(max_dt, base))
        novo = base.strftime("%H:%M")
        self._aplicar_texto_com_cursor(novo, len(novo))
        self.registrar_valor_valido(novo)

    def _formatar_digitos(self, digitos: str, preservar_barra_final: bool = False) -> str:
        d = digitos[:4]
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
        return f"{hh:02d}:{mm:02d}"

    def _formatar_enquanto_digita(self, digitos: str, digitos_antes: int) -> tuple[str, int]:
        if len(digitos) == 1 and int(digitos[0]) >= 3:
            # Hora iniciada com 3..9 só pode ser 03..09: expande imediatamente
            return f"0{digitos}:", 2
        novo = self._formatar_digitos(digitos)
        return novo, digitos_antes


class CampoDuracaoTimeEdit(QTimeEdit):
    """
    Seletor estruturado de duração (HH:MM:SS) para abono de faltas:
    impede caracteres inválidos, garante tempo >= 00:00:01 e oferece setas ↑/↓.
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
