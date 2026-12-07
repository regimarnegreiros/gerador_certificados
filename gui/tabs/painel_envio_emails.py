"""Editor expansível de corpo de e-mail, painel de auditoria de envio e visão ampliada (Aba 5)."""

import math
from typing import Any, Dict, List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from gui.widgets.controls import ComboBoxSemScroll
from gui.widgets.expanded_dialog import DialogVisualizacaoExpandida
from gui.widgets.tables import TabelaResponsiva, ajustar_colunas_tabela

class _CorpoEmailAutoEdit(QPlainTextEdit):
    """Editor que expande automaticamente em altura conforme o tamanho do texto."""

    def __init__(self, altura_minima: int = 115, parent=None):
        super().__init__(parent)
        self._altura_minima = altura_minima
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
        self.textChanged.connect(self.ajustar_altura)
        self.document().documentLayout().documentSizeChanged.connect(lambda _s: self.ajustar_altura())
        self.ajustar_altura()

    def ajustar_altura(self) -> None:
        doc = self.document()
        doc_layout = doc.documentLayout()
        altura_blocos = 0.0
        bloco = doc.begin()
        while bloco.isValid():
            altura_blocos += float(doc_layout.blockBoundingRect(bloco).height())
            bloco = bloco.next()
        if altura_blocos <= 0.0:
            qtd_linhas = max(1.0, float(doc.size().height()))
            altura_blocos = qtd_linhas * float(self.fontMetrics().lineSpacing())
        margens = self.contentsMargins()
        doc_margin = float(doc.documentMargin()) * 2.0
        altura = int(math.ceil(altura_blocos + doc_margin + margens.top() + margens.bottom() + 12))
        nova_h = max(self._altura_minima, altura)
        if self.height() != nova_h or self.minimumHeight() != nova_h:
            self.setFixedHeight(nova_h)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self.ajustar_altura()

    def wheelEvent(self, event) -> None:
        if abs(event.angleDelta().y()) >= abs(event.angleDelta().x()):
            event.ignore()
            return
        super().wheelEvent(event)

class _PainelTabelaEnvio(QWidget):
    """Painel reutilizável com busca, filtro e tabela de status do disparo em massa."""

    enviar_solicitado = Signal()
    expandir_solicitado = Signal()

    def __init__(self, permitir_expandir: bool = True, parent=None):
        super().__init__(parent)
        self._permitir_expandir = permitir_expandir
        self._registros: List[Dict[str, Any]] = []
        self._bloqueando_estado = False
        self._ajustando_tabela = False
        self._construir_ui()

    def _construir_ui(self) -> None:
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(6)

        topo_env = QHBoxLayout()
        topo_env.setSpacing(8)
        lbl_env = QLabel("3. Disparo em Massa via Microsoft Outlook")
        lbl_env.setProperty("class", "SectionHeader")

        self.lbl_contagem = QLabel("")
        self.lbl_contagem.setProperty("class", "MutedText")

        self.btn_expandir: Optional[QPushButton] = None
        if self._permitir_expandir:
            self.btn_expandir = QPushButton("Expandir Visualização ⤢")
            self.btn_expandir.setToolTip(
                "Abre a lista de destinatários e status de envio em uma janela ampla/maximizada"
            )
            self.btn_expandir.setEnabled(False)
            self.btn_expandir.clicked.connect(self.expandir_solicitado.emit)

        self.btn_enviar_todos = QPushButton("Enviar para Todos os Aptos")
        self.btn_enviar_todos.setObjectName("PrimaryButton")
        self.btn_enviar_todos.clicked.connect(self.enviar_solicitado.emit)

        topo_env.addWidget(lbl_env)
        topo_env.addWidget(self.lbl_contagem, 1)
        if self.btn_expandir is not None:
            topo_env.addWidget(self.btn_expandir)
        topo_env.addWidget(self.btn_enviar_todos)
        v.addLayout(topo_env)

        filtros_env = QHBoxLayout()
        filtros_env.setSpacing(8)
        self.txt_busca = QLineEdit()
        self.txt_busca.setPlaceholderText("Buscar destinatário, e-mail ou detalhe...")
        self.txt_busca.setMinimumWidth(200)
        self.txt_busca.textChanged.connect(self._ao_alterar_filtro)

        self.cmb_filtro = ComboBoxSemScroll()
        self.cmb_filtro.setMinimumWidth(165)
        self.cmb_filtro.addItems(["Todos", "Prontos / Enviados", "Pendências / Falhas"])
        self.cmb_filtro.currentIndexChanged.connect(self._ao_alterar_filtro)

        filtros_env.addWidget(self.txt_busca, 2)
        filtros_env.addWidget(self.cmb_filtro, 1)
        v.addLayout(filtros_env)

        self.lbl_auditoria_envio = QLabel("Gere o relatório e os certificados para habilitar o envio.")
        self.lbl_auditoria_envio.setProperty("class", "MutedText")
        self.lbl_auditoria_envio.setWordWrap(True)
        v.addWidget(self.lbl_auditoria_envio)

        self.tabela_envio = TabelaResponsiva(0, 4)
        self.tabela_envio.setHorizontalHeaderLabels(["Destinatário", "E-mail", "Status", "Detalhe"])
        self.tabela_envio.setAlternatingRowColors(True)
        self.tabela_envio.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabela_envio.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabela_envio.verticalHeader().setVisible(False)
        self.tabela_envio.setMinimumHeight(175)
        self.tabela_envio.redimensionada.connect(self.ajustar_tabela)
        self.ajustar_tabela()
        v.addWidget(self.tabela_envio, 1)

    def ajustar_tabela(self) -> None:
        if self._ajustando_tabela or not shiboken6.isValid(self) or not shiboken6.isValid(self.tabela_envio):
            return
        self._ajustando_tabela = True
        try:
            ajustar_colunas_tabela(
                self.tabela_envio,
                larguras_minimas={0: 200, 1: 190, 2: 112, 3: 200},
                larguras_maximas={2: 145},
                col_expandir=3,
                altura_linha=32,
                esticar_ultima=False,
                pesos_expansao={0: 0.25, 1: 0.25, 3: 0.50},
            )
        finally:
            self._ajustando_tabela = False

    def _ao_alterar_filtro(self, *_args) -> None:
        if not self._bloqueando_estado:
            self.renderizar()

    def obter_estado(self) -> Dict[str, Any]:
        return {
            "busca": self.txt_busca.text(),
            "filtro_idx": self.cmb_filtro.currentIndex(),
        }

    def aplicar_estado(self, estado: Dict[str, Any], renderizar_agora: bool = True) -> None:
        self._bloqueando_estado = True
        try:
            self.txt_busca.blockSignals(True)
            self.cmb_filtro.blockSignals(True)
            self.txt_busca.setText(str(estado.get("busca", "")))
            idx_f = int(estado.get("filtro_idx", 0))
            if 0 <= idx_f < self.cmb_filtro.count():
                self.cmb_filtro.setCurrentIndex(idx_f)
        finally:
            self.txt_busca.blockSignals(False)
            self.cmb_filtro.blockSignals(False)
            self._bloqueando_estado = False
        if renderizar_agora:
            self.renderizar()

    def definir_registros(self, registros: List[Dict[str, Any]], texto_auditoria: Optional[str] = None) -> None:
        self._registros = [dict(r) for r in registros]
        if texto_auditoria is not None:
            self.lbl_auditoria_envio.setText(texto_auditoria)
        self.renderizar()

    def limpar_registros(self, texto_auditoria: Optional[str] = None) -> None:
        self._registros = []
        if texto_auditoria is not None:
            self.lbl_auditoria_envio.setText(texto_auditoria)
        self.renderizar()

    def adicionar_registro(self, reg: Dict[str, Any], ajustar_colunas: bool = True) -> None:
        item_reg = dict(reg)
        self._registros.append(item_reg)
        if self.btn_expandir is not None:
            self.btn_expandir.setEnabled(True)
        if self._passa_filtro(item_reg):
            self._inserir_linha_visual(item_reg)
            if ajustar_colunas:
                self.ajustar_tabela()
                self.tabela_envio.scrollToBottom()
        self._atualizar_contagem()

    def _passa_filtro(self, reg: Dict[str, Any]) -> bool:
        idx_f = self.cmb_filtro.currentIndex()
        status_up = str(reg.get("Status", "")).strip().upper()
        if idx_f == 1 and status_up not in {"PRONTO", "ENVIADO"}:
            return False
        if idx_f == 2 and status_up in {"PRONTO", "ENVIADO"}:
            return False

        termo = self.txt_busca.text().strip().lower()
        if not termo:
            return True
        alvo = f"{reg.get('Nome', '')} {reg.get('Email', '')} {status_up} {reg.get('Erro', '')}".lower()
        return termo in alvo

    def _inserir_linha_visual(self, reg: Dict[str, Any]) -> None:
        row = self.tabela_envio.rowCount()
        self.tabela_envio.insertRow(row)

        status = str(reg.get("Status", ""))
        item_nome = QTableWidgetItem(str(reg.get("Nome", "")))
        item_email = QTableWidgetItem(str(reg.get("Email", "")))
        item_status = QTableWidgetItem(status)
        item_erro = QTableWidgetItem(str(reg.get("Erro", "")))

        item_status.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        negrito = QFont()
        negrito.setBold(True)
        item_status.setFont(negrito)

        status_up = status.upper()
        if status_up == "ENVIADO":
            item_status.setForeground(QColor("#168821"))
            item_status.setBackground(QColor("#E8F5E9"))
        elif status_up == "PRONTO":
            item_status.setForeground(QColor("#1351B4"))
            item_status.setBackground(QColor("#EFF6FF"))
        elif status_up == "SEM E-MAIL":
            item_status.setForeground(QColor("#B45309"))
            item_status.setBackground(QColor("#FFFBEB"))
        else:
            item_status.setForeground(QColor("#C62828"))
            item_status.setBackground(QColor("#FFEBEE"))

        self.tabela_envio.setItem(row, 0, item_nome)
        self.tabela_envio.setItem(row, 1, item_email)
        self.tabela_envio.setItem(row, 2, item_status)
        self.tabela_envio.setItem(row, 3, item_erro)

    def _atualizar_contagem(self) -> None:
        total = len(self._registros)
        exibidos = self.tabela_envio.rowCount()
        if self.btn_expandir is not None:
            self.btn_expandir.setEnabled(total > 0)
        if total == 0:
            self.lbl_contagem.setText("")
        elif exibidos == total:
            self.lbl_contagem.setText(f"({total} destinatário(s))")
        else:
            self.lbl_contagem.setText(f"({exibidos} de {total} exibidos)")

    def renderizar(self) -> None:
        self.tabela_envio.setRowCount(0)
        for reg in self._registros:
            if self._passa_filtro(reg):
                self._inserir_linha_visual(reg)
        self._atualizar_contagem()
        self.ajustar_tabela()

class _DialogEnvioExpandido(DialogVisualizacaoExpandida):
    """Janela maximizada/ampliada para acompanhar e conferir o disparo em massa."""

    def __init__(
        self,
        resumo_texto: str,
        registros: List[Dict[str, Any]],
        texto_auditoria: str,
        pode_enviar: bool,
        tooltip_enviar: str,
        estado_inicial: Dict[str, Any],
        parent=None,
    ):
        painel = _PainelTabelaEnvio(permitir_expandir=False)
        super().__init__(
            "Disparo em Massa e Auditoria de Envio — ANM",
            resumo_texto,
            painel,
            parent=parent,
        )
        self.painel.aplicar_estado(estado_inicial, renderizar_agora=False)
        self.painel.definir_registros(registros, texto_auditoria=texto_auditoria)
        self.definir_habilitacao_envio(pode_enviar, tooltip_enviar)

    def definir_habilitacao_envio(self, pode_enviar: bool, tooltip: str = "") -> None:
        self.painel.btn_enviar_todos.setEnabled(pode_enviar)
        self.painel.btn_enviar_todos.setToolTip(tooltip)

    def atualizar_conteudo(
        self,
        resumo_texto: str,
        registros: List[Dict[str, Any]],
        texto_auditoria: str,
        pode_enviar: bool,
        tooltip: str = "",
    ) -> None:
        self.lbl_resumo.setText(resumo_texto)
        self.painel.definir_registros(registros, texto_auditoria=texto_auditoria)
        self.definir_habilitacao_envio(pode_enviar, tooltip)
