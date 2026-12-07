"""Controles de entrada sem scroll wheel, helpers de validação, botão salvar e banners."""

from typing import Optional

from PySide6.QtCore import QObject, Qt, QTimer, Signal
from PySide6.QtWidgets import (
    QComboBox,
    QDoubleSpinBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)
import shiboken6


class SemScrollWheelMixin:
    """Impede alteração de valores pela roda do mouse, mantendo digitação e setas."""

    def wheelEvent(self, event) -> None:
        if event is not None:
            event.ignore()

class SpinBoxSemScroll(SemScrollWheelMixin, QSpinBox):
    """QSpinBox exclusivo para digitação ou clique/tecla nas setas (sem scroll)."""

class DoubleSpinBoxSemScroll(SemScrollWheelMixin, QDoubleSpinBox):
    """QDoubleSpinBox exclusivo para digitação ou clique/tecla nas setas (sem scroll)."""

class ComboBoxSemScroll(SemScrollWheelMixin, QComboBox):
    """QComboBox que ignora rolagem do mouse para evitar troca acidental da seleção."""

def repolish_widget(widget) -> None:
    """Reaplica o stylesheet do widget após alterar propriedades dinâmicas (ex.: 'nivel', 'invalid')."""
    if widget is None:
        return
    widget.style().unpolish(widget)
    widget.style().polish(widget)

def aplicar_estado_validacao_campo(widget, estado: str, mensagem: str = "") -> None:
    """
    Aplica destaque visual de validação ('invalid', 'warning' ou '') via QSS
    em campos de entrada e atualiza o tooltip explicativo.
    """
    widget.setProperty("invalid", "true" if estado == "invalid" else "false")
    widget.setProperty("warning", "true" if estado == "warning" else "false")
    widget.setToolTip(mensagem or "")
    repolish_widget(widget)

class ControladorBotaoSalvar(QObject):
    """Gerencia o indicativo tradicional de alterações pendentes e confirmação breve ao salvar."""

    def __init__(
        self,
        botao: QPushButton,
        label_status: Optional[QLabel],
        texto_base: str,
        texto_salvo: str = "✓ Salvo!",
        duracao_flash_ms: int = 1200,
        parent: Optional[QObject] = None,
    ):
        super().__init__(parent or botao)
        self.botao = botao
        self.label_status = label_status
        self._texto_base = texto_base
        self._texto_salvo = texto_salvo
        self._alterado = False
        self._em_flash = False
        self._habilitado = True

        self._timer_flash = QTimer(self)
        self._timer_flash.setSingleShot(True)
        self._timer_flash.timeout.connect(self._ao_expirar_flash)
        self._duracao_flash_ms = duracao_flash_ms

        larg_min = max(botao.sizeHint().width() + 14, 155)
        self.botao.setMinimumWidth(larg_min)
        if self.label_status is not None:
            self.label_status.setObjectName("SaveFeedbackLabel")
            self.label_status.setVisible(False)
        self._aplicar_visual()

    def definir_alterado(self, alterado: bool, habilitado: Optional[bool] = None) -> None:
        if habilitado is not None:
            self._habilitado = bool(habilitado)
        self._alterado = bool(alterado)
        if self._alterado and self._em_flash:
            self._timer_flash.stop()
            self._em_flash = False
        self._aplicar_visual()

    def marcar_salvo(self) -> None:
        self._alterado = False
        self._em_flash = True
        self._timer_flash.start(self._duracao_flash_ms)
        self._aplicar_visual()

    def resetar(self, habilitado: Optional[bool] = None) -> None:
        if habilitado is not None:
            self._habilitado = bool(habilitado)
        self._timer_flash.stop()
        self._alterado = False
        self._em_flash = False
        self._aplicar_visual()

    def _ao_expirar_flash(self) -> None:
        if not shiboken6.isValid(self) or not shiboken6.isValid(self.botao):
            return
        self._em_flash = False
        self._aplicar_visual()

    def _aplicar_visual(self) -> None:
        if not shiboken6.isValid(self.botao):
            return
        self.botao.setEnabled(self._habilitado)

        if self._em_flash:
            self.botao.setText(self._texto_salvo)
            self.botao.setObjectName("SuccessSolidButton")
        elif self._alterado:
            self.botao.setText(f"{self._texto_base} *")
            self.botao.setObjectName("SuccessSolidButton")
        else:
            self.botao.setText(self._texto_base)
            self.botao.setObjectName("SuccessOutlineButton")
        repolish_widget(self.botao)

        if self.label_status is not None and shiboken6.isValid(self.label_status):
            if self._alterado:
                self.label_status.setText("● Alterações não salvas")
                self.label_status.setProperty("estado", "sujo")
                self.label_status.setVisible(True)
            else:
                self.label_status.setText("")
                self.label_status.setProperty("estado", "limpo")
                self.label_status.setVisible(False)
            repolish_widget(self.label_status)

class BannerAvisoDesatualizadoWidget(QFrame):
    """Faixa âmbar de alerta quando alterações anteriores exigem nova geração."""

    solicitar_acao = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("BannerDesatualizado")
        self.setVisible(False)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(12, 8, 12, 8)
        layout.setSpacing(12)

        col_txt = QVBoxLayout()
        col_txt.setSpacing(2)

        self.lbl_titulo = QLabel("")
        self.lbl_titulo.setObjectName("BannerDesatualizadoTitulo")
        self.lbl_titulo.setWordWrap(True)

        self.lbl_mensagem = QLabel("")
        self.lbl_mensagem.setObjectName("BannerDesatualizadoMsg")
        self.lbl_mensagem.setWordWrap(True)

        col_txt.addWidget(self.lbl_titulo)
        col_txt.addWidget(self.lbl_mensagem)

        self.btn_acao = QPushButton("")
        self.btn_acao.setProperty("class", "Secondary")
        self.btn_acao.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_acao.setVisible(False)
        self.btn_acao.clicked.connect(self.solicitar_acao.emit)

        layout.addLayout(col_txt, 1)
        layout.addWidget(self.btn_acao, 0, Qt.AlignmentFlag.AlignVCenter)

    def exibir_aviso(
        self,
        titulo: str,
        mensagem: str,
        texto_acao: str = "",
    ) -> None:
        """Exibe a faixa com título, detalhamento das alterações e botão opcional."""
        self.lbl_titulo.setText(f"⚠ {titulo}")
        self.lbl_mensagem.setText(mensagem)
        tem_btn = bool(str(texto_acao or "").strip())
        self.btn_acao.setText(texto_acao)
        self.btn_acao.setVisible(tem_btn)
        self.setVisible(True)

    def ocultar(self) -> None:
        """Oculta a faixa quando os artefatos estiverem sincronizados."""
        self.setVisible(False)
        self.lbl_titulo.setText("")
        self.lbl_mensagem.setText("")
        self.btn_acao.setVisible(False)
