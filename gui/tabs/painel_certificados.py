"""Painel da tabela de certificados individuais e visão ampliada (Aba 4)."""

from pathlib import Path
from typing import Any, Dict, Optional

import pandas as pd
from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from core.caminhos import existe_com_fallback
from core.emails import localizar_certificado_pdf
from gui.widgets.expanded_dialog import DialogVisualizacaoExpandida
from gui.widgets.tables import (
    TabelaResponsiva,
    ajustar_colunas_tabela,
    criar_botoes_acao_tabela,
)

class _PainelTabelaCertificados(QWidget):
    """Painel reutilizável com filtros, busca e tabela de certificados individuais."""

    visualizar_solicitado = Signal(object)
    baixar_solicitado = Signal(object)
    expandir_solicitado = Signal()

    def __init__(self, permitir_expandir: bool = True, parent=None):
        super().__init__(parent)
        self._permitir_expandir = permitir_expandir
        self._pasta_pdf: Optional[Path] = None
        self._df_relatorio: Optional[pd.DataFrame] = None
        self._df_aptos: pd.DataFrame = pd.DataFrame()
        self._df_nao_aptos: pd.DataFrame = pd.DataFrame()
        self._bloqueando_estado = False
        self._ajustando_tabela = False
        self._construir_ui()

    def _construir_ui(self) -> None:
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(8)

        topo_tab = QHBoxLayout()
        lbl_prev = QLabel("Conferência de Participantes e Certificados Individuais")
        lbl_prev.setProperty("class", "SectionHeader")

        self.lbl_contagem = QLabel("")
        self.lbl_contagem.setProperty("class", "MutedText")

        self.btn_expandir: Optional[QPushButton] = None
        if self._permitir_expandir:
            self.btn_expandir = QPushButton("Expandir Visualização ⤢")
            self.btn_expandir.setToolTip(
                "Abre a tabela de conferência e certificados individuais em uma janela ampla/maximizada"
            )
            self.btn_expandir.setEnabled(False)
            self.btn_expandir.clicked.connect(self.expandir_solicitado.emit)

        topo_tab.addWidget(lbl_prev)
        topo_tab.addWidget(self.lbl_contagem, 1)
        if self.btn_expandir is not None:
            topo_tab.addWidget(self.btn_expandir)
        v.addLayout(topo_tab)

        filtros_tab = QHBoxLayout()
        filtros_tab.setSpacing(8)

        self.txt_busca = QLineEdit()
        self.txt_busca.setPlaceholderText("Buscar participante por nome, UORG ou e-mail...")
        self.txt_busca.setMinimumWidth(200)
        self.txt_busca.textChanged.connect(self._ao_alterar_filtro)

        self.cmb_filtro = QComboBox()
        self.cmb_filtro.setMinimumWidth(165)
        self.cmb_filtro.addItems(["Somente Aptos", "Somente Não Aptos", "Todos"])
        self.cmb_filtro.currentIndexChanged.connect(self._ao_alterar_filtro)

        filtros_tab.addWidget(self.txt_busca, 2)
        filtros_tab.addWidget(self.cmb_filtro, 1)
        v.addLayout(filtros_tab)

        lbl_dica = QLabel(
            "Após gerar, clique em 'Ver' (ou dê duplo clique na linha) para abrir o certificado individual "
            "ou em 'Baixar...' para salvar uma cópia."
        )
        lbl_dica.setProperty("class", "MutedText")
        lbl_dica.setWordWrap(True)
        v.addWidget(lbl_dica)

        self.tabela = TabelaResponsiva(0, 7)
        self.tabela.setHorizontalHeaderLabels([
            "Nome",
            "UORG",
            "E-mail",
            "Presenças",
            "CH Total",
            "Situação",
            "Certificado",
        ])
        self.tabela.setAlternatingRowColors(True)
        self.tabela.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabela.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabela.verticalHeader().setVisible(False)
        self.tabela.cellDoubleClicked.connect(self._ao_duplo_clique_linha)
        self.tabela.redimensionada.connect(self.ajustar_tabela)
        self.ajustar_tabela()
        v.addWidget(self.tabela, 1)

    def ajustar_tabela(self) -> None:
        if self._ajustando_tabela or not shiboken6.isValid(self) or not shiboken6.isValid(self.tabela):
            return
        self._ajustando_tabela = True
        try:
            ajustar_colunas_tabela(
                self.tabela,
                larguras_minimas={0: 170, 1: 78, 2: 175, 3: 82, 4: 82, 5: 82, 6: 146},
                larguras_maximas={1: 135, 2: 320, 3: 98, 4: 98, 5: 100, 6: 160},
                col_expandir=0,
                altura_linha=34,
                esticar_ultima=False,
                pesos_expansao={0: 0.55, 2: 0.35, 1: 0.10},
            )
        finally:
            self._ajustando_tabela = False

    def _ao_alterar_filtro(self, *_args) -> None:
        if not self._bloqueando_estado:
            self.renderizar()

    def definir_dados(
        self,
        df_relatorio: Optional[pd.DataFrame],
        df_aptos: pd.DataFrame,
        df_nao_aptos: pd.DataFrame,
        pasta_pdf: Optional[Path],
    ) -> None:
        self._df_relatorio = df_relatorio
        self._df_aptos = df_aptos
        self._df_nao_aptos = df_nao_aptos
        self._pasta_pdf = pasta_pdf
        if self.btn_expandir is not None:
            self.btn_expandir.setEnabled(self._df_relatorio is not None)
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

    def _obter_dataframe_filtrado(self) -> pd.DataFrame:
        if self._df_relatorio is None:
            return pd.DataFrame()
        idx_f = self.cmb_filtro.currentIndex()
        if idx_f == 0:
            df = self._df_aptos
        elif idx_f == 1:
            df = self._df_nao_aptos
        else:
            df = self._df_relatorio

        termo = self.txt_busca.text().strip().lower()
        if not termo or df.empty:
            return df

        mascara = pd.Series(False, index=df.index)
        for col in ("Nome", "UORG", "Email"):
            if col in df.columns:
                serie = df[col].fillna("").astype(str).str.lower()
                mascara = mascara | serie.str.contains(termo, regex=False)
        return df[mascara]

    def renderizar(self) -> None:
        self.tabela.setRowCount(0)

        if self._df_relatorio is None or self._df_relatorio.empty:
            self.lbl_contagem.setText("")
            self.ajustar_tabela()
            return

        df = self._obter_dataframe_filtrado()
        total = len(self._df_relatorio)
        if len(df) == total:
            self.lbl_contagem.setText(f"({total} participante(s))")
        else:
            self.lbl_contagem.setText(f"({len(df)} de {total} exibidos)")

        negrito = QFont()
        negrito.setBold(True)

        for _, row_s in df.iterrows():
            r = self.tabela.rowCount()
            self.tabela.insertRow(r)
            nome = str(row_s.get("Nome", "")).strip()
            apto = str(row_s.get("Apto por CH", "")).strip()
            eh_apto = apto.upper() == "APTO"
            vals = [
                nome,
                str(row_s.get("UORG", "") if pd.notna(row_s.get("UORG")) else ""),
                str(row_s.get("Email", "") if pd.notna(row_s.get("Email")) else ""),
                str(row_s.get("Presenças", "") if pd.notna(row_s.get("Presenças")) else ""),
                str(row_s.get("CH Total", "") if pd.notna(row_s.get("CH Total")) else ""),
                apto,
            ]
            for c_idx, txt in enumerate(vals):
                it = QTableWidgetItem(txt)
                if c_idx >= 3:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if c_idx == 5:
                    it.setFont(negrito)
                    if eh_apto:
                        it.setForeground(QColor("#168821"))
                        it.setBackground(QColor("#E8F5E9"))
                    else:
                        it.setForeground(QColor("#C62828"))
                        it.setBackground(QColor("#FFEBEE"))
                self.tabela.setItem(r, c_idx, it)

            caminho_ind = (
                localizar_certificado_pdf(self._pasta_pdf, nome)
                if eh_apto and self._pasta_pdf is not None and nome
                else None
            )
            tem_pdf = caminho_ind is not None and existe_com_fallback(caminho_ind)

            item_nome = self.tabela.item(r, 0)
            if item_nome is not None:
                item_nome.setData(Qt.ItemDataRole.UserRole, str(caminho_ind) if tem_pdf else "")

            if tem_pdf and caminho_ind is not None:
                acoes_wrap = criar_botoes_acao_tabela(
                    [
                        (
                            "Ver",
                            lambda _chk=False, p=caminho_ind: self.visualizar_solicitado.emit(p),
                            "TablePrimaryButton",
                            f"Abrir certificado PDF de {nome}",
                        ),
                        (
                            "Baixar...",
                            lambda _chk=False, p=caminho_ind: self.baixar_solicitado.emit(p),
                            "TableSecondaryButton",
                            f"Salvar cópia do certificado de {nome}",
                        ),
                    ]
                )
                self.tabela.setCellWidget(r, 6, acoes_wrap)
            else:
                it_cert = QTableWidgetItem("Pendente" if eh_apto else "—")
                it_cert.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                it_cert.setForeground(QColor("#64748B" if eh_apto else "#94A3B8"))
                self.tabela.setItem(r, 6, it_cert)

        self.ajustar_tabela()

    def _ao_duplo_clique_linha(self, row: int, _col: int) -> None:
        item_nome = self.tabela.item(row, 0)
        if item_nome is None:
            return
        caminho_str = str(item_nome.data(Qt.ItemDataRole.UserRole) or "").strip()
        if caminho_str:
            self.visualizar_solicitado.emit(Path(caminho_str))

class _DialogCertificadosExpandido(DialogVisualizacaoExpandida):
    """Janela maximizada/ampliada para conferência ampla de participantes e certificados."""

    def __init__(
        self,
        resumo_texto: str,
        df_relatorio: Optional[pd.DataFrame],
        df_aptos: pd.DataFrame,
        df_nao_aptos: pd.DataFrame,
        pasta_pdf: Optional[Path],
        estado_inicial: Dict[str, Any],
        parent=None,
    ):
        painel = _PainelTabelaCertificados(permitir_expandir=False)
        super().__init__(
            "Conferência Ampliada de Participantes e Certificados — ANM",
            resumo_texto,
            painel,
            parent=parent,
        )
        self.painel.aplicar_estado(estado_inicial, renderizar_agora=False)
        self.painel.definir_dados(df_relatorio, df_aptos, df_nao_aptos, pasta_pdf)

    def atualizar_conteudo(
        self,
        resumo_texto: str,
        df_relatorio: Optional[pd.DataFrame],
        df_aptos: pd.DataFrame,
        df_nao_aptos: pd.DataFrame,
        pasta_pdf: Optional[Path],
    ) -> None:
        self.lbl_resumo.setText(resumo_texto)
        self.painel.definir_dados(df_relatorio, df_aptos, df_nao_aptos, pasta_pdf)
