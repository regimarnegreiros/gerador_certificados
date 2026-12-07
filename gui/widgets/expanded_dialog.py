"""Classe base compartilhada para diálogos de visualização ampliada das Abas 3, 4 e 5."""

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)


class DialogVisualizacaoExpandida(QDialog):
    """Janela maximizável/ampliada reutilizável contendo cabeçalho resumo e painel principal."""

    def __init__(
        self,
        titulo_janela: str,
        resumo_texto: str,
        painel: QWidget,
        mostrar_status_extra: bool = False,
        parent=None,
    ):
        super().__init__(parent)
        self.setWindowTitle(titulo_janela)
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMaximizeButtonHint
            | Qt.WindowType.WindowMinimizeButtonHint
        )
        self.resize(1180, 760)
        self.painel = painel
        self._construir_ui(resumo_texto, mostrar_status_extra)

    def _construir_ui(self, resumo_texto: str, mostrar_status_extra: bool) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        card_res = QFrame()
        card_res.setProperty("class", "Card")
        res_h = QHBoxLayout(card_res)
        res_h.setContentsMargins(14, 10, 14, 10)
        res_h.setSpacing(10)

        self.lbl_resumo = QLabel(resumo_texto)
        self.lbl_resumo.setProperty("class", "MutedText")
        self.lbl_resumo.setWordWrap(True)
        res_h.addWidget(self.lbl_resumo, 1)

        if mostrar_status_extra:
            self.lbl_status_proc = QLabel("")
            self.lbl_status_proc.setStyleSheet("color: #1351B4; font-weight: 600; font-size: 9pt;")
            self.lbl_status_proc.setVisible(False)
            res_h.addWidget(self.lbl_status_proc)

        btn_fechar = QPushButton("Fechar Visualização")
        btn_fechar.clicked.connect(self.accept)
        res_h.addWidget(btn_fechar)
        root.addWidget(card_res)

        card_painel = QFrame()
        card_painel.setProperty("class", "Card")
        painel_v = QVBoxLayout(card_painel)
        painel_v.setContentsMargins(14, 12, 14, 12)
        painel_v.addWidget(self.painel, 1)
        root.addWidget(card_painel, 1)
