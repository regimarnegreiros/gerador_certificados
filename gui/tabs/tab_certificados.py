"""
Aba 4: Conferência de participantes aptos, emissão unificada dos certificados
(PDFs individuais + PowerPoint único + PDF único consolidado) e acesso individual.
"""

from pathlib import Path
from typing import Any, Dict, Optional

import pandas as pd
from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from core.app_paths import localizar_modelo_global, obter_pasta_saida_curso
from core.caminhos import (
    LIMITE_CARACTERES_DIRETORIO_CURSO,
    esvaziar_pasta,
    existe_com_fallback,
    obter_nome_arquivo_junto,
    verificar_profundidade_caminho,
)
from core.certificados import (
    carregar_relatorio_presenca,
    filtrar_aptos,
    gerar_todos_certificados,
    juntar_certificados_pdf,
)
from core.config import ConfigValidationError, CursoConfig, obter_configuracao
from core.cursos_repo import registrar_geracao_certificados, verificar_desatualizacao_certificados
from core.diagnostico import (
    RelatorioDiagnosticoAmbiente,
    verificar_powerpoint,
    verificar_recursos_sistema,
)
from core.emails import localizar_certificado_pdf
from core.validator import listar_arquivos_validos
from gui.file_actions import abrir_no_sistema, localizar_primeiro_arquivo, salvar_copia_como
from gui.widgets.controls import BannerAvisoDesatualizadoWidget, repolish_widget
from gui.widgets.tables import (
    TabelaResponsiva,
    ajustar_colunas_tabela,
    criar_botoes_acao_tabela,
)
from gui.widgets.diagnostico_dialog import BannerDiagnosticoWidget, exibir_bloqueios_se_houver
from gui.workers import BaseTaskWorker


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


class _DialogCertificadosExpandido(QDialog):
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
        super().__init__(parent)
        self.setWindowTitle("Conferência Ampliada de Participantes e Certificados — ANM")
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMaximizeButtonHint
            | Qt.WindowType.WindowMinimizeButtonHint
        )
        self.resize(1180, 760)
        self._construir_ui(resumo_texto)
        self.painel.aplicar_estado(estado_inicial, renderizar_agora=False)
        self.painel.definir_dados(df_relatorio, df_aptos, df_nao_aptos, pasta_pdf)

    def _construir_ui(self, resumo_texto: str) -> None:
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

        btn_fechar = QPushButton("Fechar Visualização")
        btn_fechar.clicked.connect(self.accept)

        res_h.addWidget(self.lbl_resumo, 1)
        res_h.addWidget(btn_fechar)
        root.addWidget(card_res)

        card_tab = QFrame()
        card_tab.setProperty("class", "Card")
        tab_v = QVBoxLayout(card_tab)
        tab_v.setContentsMargins(14, 12, 14, 12)
        self.painel = _PainelTabelaCertificados(permitir_expandir=False)
        tab_v.addWidget(self.painel, 1)
        root.addWidget(card_tab, 1)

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


class TabCertificadosWidget(QWidget):
    """Aba 4: Emissão unificada e visualização/download de certificados individuais e consolidados."""

    certificados_atualizados = Signal()
    curso_atualizado = Signal(object)
    ir_para_relatorio_solicitado = Signal()
    log_solicitado = Signal(str, str)
    avancar_solicitado = Signal()
    solicitar_teste_ambiente = Signal(bool)
    solicitar_diagnostico_ambiente = Signal()

    def __init__(self, executar_worker_fn, raiz_dados: Path, parent=None):
        super().__init__(parent)
        self._executar_worker = executar_worker_fn
        self._raiz_dados = raiz_dados
        self._pasta_curso: Optional[Path] = None
        self._cfg: Optional[CursoConfig] = None
        self._df_relatorio: Optional[pd.DataFrame] = None
        self._df_aptos: pd.DataFrame = pd.DataFrame()
        self._df_nao_aptos: pd.DataFrame = pd.DataFrame()
        self._caminho_pdf_junto: Optional[Path] = None
        self._caminho_ppt_junto: Optional[Path] = None
        self._dlg_expandido: Optional[_DialogCertificadosExpandido] = None
        self._construir_ui()

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        self.banner_diagnostico = BannerDiagnosticoWidget(self, ocultar_quando_ok=True)
        self.banner_diagnostico.solicitar_acao.connect(self.solicitar_teste_ambiente.emit)
        self.banner_diagnostico.solicitar_detalhes.connect(self.solicitar_diagnostico_ambiente.emit)
        layout.addWidget(self.banner_diagnostico)

        self.banner_desatualizado = BannerAvisoDesatualizadoWidget(self)
        self.banner_desatualizado.solicitar_acao.connect(self.ir_para_relatorio_solicitado.emit)
        layout.addWidget(self.banner_desatualizado)

        # Card 1: Geração unificada (individuais + PPTX único + PDF único)
        card_op = QFrame()
        card_op.setProperty("class", "Card")
        op_h = QHBoxLayout(card_op)
        op_h.setContentsMargins(14, 9, 14, 9)
        op_h.setSpacing(12)

        op_info = QVBoxLayout()
        op_info.setSpacing(3)
        lbl_op = QLabel("Emissão de Certificados (PDFs Individuais + PowerPoint + PDF Único)")
        lbl_op.setProperty("class", "SectionHeader")
        lbl_desc = QLabel(
            "Gera em uma única etapa os PDFs individuais dos aptos e os arquivos únicos consolidados (.pptx e .pdf)."
        )
        lbl_desc.setProperty("class", "MutedText")
        lbl_desc.setWordWrap(True)
        self.lbl_resumo_aptos = QLabel("Gere o relatório de presenças na Aba 3 para visualizar os aptos.")
        self.lbl_resumo_aptos.setProperty("class", "MutedText")
        op_info.addWidget(lbl_op)
        op_info.addWidget(lbl_desc)
        op_info.addWidget(self.lbl_resumo_aptos)

        self.btn_executar = QPushButton("Gerar Certificados")
        self.btn_executar.setObjectName("PrimaryButton")
        self.btn_executar.clicked.connect(self.acao_executar)

        op_h.addLayout(op_info, 1)
        op_h.addWidget(self.btn_executar, 0, Qt.AlignmentFlag.AlignVCenter)
        layout.addWidget(card_op)

        # Card 2: Conferência de participantes + acesso individual
        card_tab = QFrame()
        card_tab.setProperty("class", "Card")
        tab_v = QVBoxLayout(card_tab)
        tab_v.setContentsMargins(14, 9, 14, 9)
        tab_v.setSpacing(6)

        self.painel_tabela = _PainelTabelaCertificados(permitir_expandir=True)
        self.painel_tabela.visualizar_solicitado.connect(self._visualizar_certificado_individual)
        self.painel_tabela.baixar_solicitado.connect(self._baixar_certificado_individual)
        self.painel_tabela.expandir_solicitado.connect(self._ao_expandir_visualizacao)

        self.cmb_filtro = self.painel_tabela.cmb_filtro
        self.txt_busca = self.painel_tabela.txt_busca
        self.lbl_contagem = self.painel_tabela.lbl_contagem
        self.btn_expandir = self.painel_tabela.btn_expandir
        self.tabela = self.painel_tabela.tabela

        tab_v.addWidget(self.painel_tabela, 1)
        layout.addWidget(card_tab, 1)

        # Card 3: Arquivos consolidados e exportação
        card_saida = QFrame()
        card_saida.setProperty("class", "Card")
        sai_v = QVBoxLayout(card_saida)
        sai_v.setContentsMargins(14, 8, 14, 8)
        sai_v.setSpacing(6)

        topo_sai = QHBoxLayout()
        topo_sai.setSpacing(8)
        self.lbl_saidas = QLabel("Nenhum certificado gerado ainda.")
        self.lbl_saidas.setProperty("class", "MutedText")
        self.lbl_saidas.setWordWrap(True)

        self.chip_pdf_junto = QLabel("PDF único: Pendente")
        self.chip_pdf_junto.setObjectName("OutputStatusChip")
        self.chip_pdf_junto.setProperty("nivel", "PENDENTE")

        self.chip_ppt_junto = QLabel("PPTX único: Pendente")
        self.chip_ppt_junto.setObjectName("OutputStatusChip")
        self.chip_ppt_junto.setProperty("nivel", "PENDENTE")

        topo_sai.addWidget(self.lbl_saidas, 1)
        topo_sai.addWidget(self.chip_pdf_junto)
        topo_sai.addWidget(self.chip_ppt_junto)
        sai_v.addLayout(topo_sai)

        sai_h = QHBoxLayout()
        sai_h.setSpacing(8)

        self.btn_abrir_pdf = QPushButton("Abrir PDF Único")
        self.btn_abrir_pdf.clicked.connect(lambda: self._abrir(self._caminho_pdf_junto))
        self.btn_salvar_pdf = QPushButton("Salvar PDF Único...")
        self.btn_salvar_pdf.clicked.connect(lambda: self._salvar(self._caminho_pdf_junto, "Arquivo PDF (*.pdf)"))

        self.btn_abrir_ppt = QPushButton("Abrir PPTX Único")
        self.btn_abrir_ppt.clicked.connect(lambda: self._abrir(self._caminho_ppt_junto))
        self.btn_salvar_ppt = QPushButton("Salvar PPTX Único...")
        self.btn_salvar_ppt.clicked.connect(lambda: self._salvar(self._caminho_ppt_junto, "PowerPoint (*.pptx *.pptm)"))

        self.btn_avancar = QPushButton("Avançar para E-mails →")
        self.btn_avancar.setObjectName("PrimaryButton")
        self.btn_avancar.clicked.connect(self.avancar_solicitado.emit)

        sai_h.addWidget(self.btn_abrir_pdf)
        sai_h.addWidget(self.btn_salvar_pdf)
        sai_h.addWidget(self.btn_abrir_ppt)
        sai_h.addWidget(self.btn_salvar_ppt)
        sai_h.addStretch(1)
        sai_h.addWidget(self.btn_avancar)
        sai_v.addLayout(sai_h)
        layout.addWidget(card_saida)

    def _ajustar_tabela(self) -> None:
        self.painel_tabela.ajustar_tabela()

    def carregar_curso(self, pasta_curso: Path, cfg: CursoConfig) -> None:
        self._pasta_curso = pasta_curso
        self._cfg = cfg
        self.atualizar_dados()

    def atualizar_dados(self) -> None:
        if self._pasta_curso is None:
            return

        pasta_saida = obter_pasta_saida_curso(self._pasta_curso)
        caminho_rel = localizar_primeiro_arquivo(pasta_saida / "relatorio_presencas", (".xlsx",))

        if caminho_rel is None:
            self._df_relatorio = None
            self._df_aptos = pd.DataFrame()
            self._df_nao_aptos = pd.DataFrame()
            self.lbl_resumo_aptos.setText("Nenhum relatório encontrado. Gere o relatório na Aba 3 primeiro.")
        else:
            try:
                self._df_relatorio = carregar_relatorio_presenca(caminho_rel)
                self._df_aptos, self._df_nao_aptos = filtrar_aptos(self._df_relatorio)
                self.lbl_resumo_aptos.setText(
                    f"Convocados: {len(self._df_relatorio)}  |  "
                    f"Aptos para certificação: {len(self._df_aptos)}  |  "
                    f"Não aptos: {len(self._df_nao_aptos)}"
                )
            except Exception as exc:
                self._df_relatorio = None
                self._df_aptos = pd.DataFrame()
                self._df_nao_aptos = pd.DataFrame()
                self.lbl_resumo_aptos.setText(f"Erro ao carregar relatório: {exc}")

        self._renderizar_tabela()
        self._atualizar_saidas_existentes()

    def _atualizar_saidas_existentes(self) -> None:
        if self._pasta_curso is None:
            return
        pasta_saida = obter_pasta_saida_curso(self._pasta_curso)
        pdfs_ind = listar_arquivos_validos(pasta_saida / "certificados_pdf", (".pdf",))
        self._caminho_pdf_junto = localizar_primeiro_arquivo(pasta_saida / "certificados_juntos_pdf", (".pdf",))
        self._caminho_ppt_junto = localizar_primeiro_arquivo(pasta_saida / "certificados_juntos_ppt", (".pptx", ".pptm"))

        self.btn_abrir_pdf.setEnabled(self._caminho_pdf_junto is not None)
        self.btn_salvar_pdf.setEnabled(self._caminho_pdf_junto is not None)
        self.btn_abrir_ppt.setEnabled(self._caminho_ppt_junto is not None)
        self.btn_salvar_ppt.setEnabled(self._caminho_ppt_junto is not None)

        self.lbl_saidas.setText(f"Arquivos gerados — PDFs individuais: {len(pdfs_ind)}")

        tem_pdf_junto = self._caminho_pdf_junto is not None
        self.chip_pdf_junto.setText("✓ PDF único pronto" if tem_pdf_junto else "PDF único: pendente")
        self.chip_pdf_junto.setProperty("nivel", "OK" if tem_pdf_junto else "PENDENTE")
        repolish_widget(self.chip_pdf_junto)

        tem_ppt_junto = self._caminho_ppt_junto is not None
        self.chip_ppt_junto.setText("✓ PPTX único pronto" if tem_ppt_junto else "PPTX único: pendente")
        self.chip_ppt_junto.setProperty("nivel", "OK" if tem_ppt_junto else "PENDENTE")
        repolish_widget(self.chip_ppt_junto)

        status_desat = verificar_desatualizacao_certificados(
            self._pasta_curso,
            config=self._cfg,
            raiz=self._raiz_dados,
        )
        desatualizado = bool(status_desat["tem_certificados"] and status_desat["desatualizado"])
        self._aplicar_estilo_botao_executar(desatualizado=desatualizado)
        if desatualizado:
            if status_desat["relatorio_desatualizado"]:
                titulo_aviso = "Etapas anteriores alteradas — regere o relatório (Aba 3) e os certificados"
                texto_btn_banner = "Ir para Aba 3 (Relatório) →"
            else:
                titulo_aviso = "Certificados desatualizados — gere os certificados novamente"
                texto_btn_banner = ""
            self.banner_desatualizado.exibir_aviso(
                titulo=titulo_aviso,
                mensagem=status_desat["mensagem"],
                texto_acao=texto_btn_banner,
            )
        else:
            self.banner_desatualizado.ocultar()

    def _aplicar_estilo_botao_executar(self, desatualizado: bool) -> None:
        if desatualizado:
            self.btn_executar.setObjectName("WarningPrimaryButton")
            self.btn_executar.setText("Gerar Certificados Novamente")
        else:
            self.btn_executar.setObjectName("PrimaryButton")
            self.btn_executar.setText("Gerar Certificados")
        repolish_widget(self.btn_executar)

    def _obter_pasta_pdf(self) -> Optional[Path]:
        if self._pasta_curso is None:
            return None
        return obter_pasta_saida_curso(self._pasta_curso) / "certificados_pdf"

    def _sincronizar_dialog_expandido(self) -> None:
        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.atualizar_conteudo(
                resumo_texto=self.lbl_resumo_aptos.text(),
                df_relatorio=self._df_relatorio,
                df_aptos=self._df_aptos,
                df_nao_aptos=self._df_nao_aptos,
                pasta_pdf=self._obter_pasta_pdf(),
            )

    def _renderizar_tabela(self) -> None:
        self.painel_tabela.definir_dados(
            df_relatorio=self._df_relatorio,
            df_aptos=self._df_aptos,
            df_nao_aptos=self._df_nao_aptos,
            pasta_pdf=self._obter_pasta_pdf(),
        )
        self._sincronizar_dialog_expandido()

    def _ao_expandir_visualizacao(self) -> None:
        if self._df_relatorio is None:
            return
        dlg = _DialogCertificadosExpandido(
            resumo_texto=self.lbl_resumo_aptos.text(),
            df_relatorio=self._df_relatorio,
            df_aptos=self._df_aptos,
            df_nao_aptos=self._df_nao_aptos,
            pasta_pdf=self._obter_pasta_pdf(),
            estado_inicial=self.painel_tabela.obter_estado(),
            parent=self,
        )
        dlg.painel.visualizar_solicitado.connect(
            lambda p: self._visualizar_certificado_individual(p, parent_widget=dlg)
        )
        dlg.painel.baixar_solicitado.connect(
            lambda p: self._baixar_certificado_individual(p, parent_widget=dlg)
        )
        self._dlg_expandido = dlg
        dlg.showMaximized()
        try:
            dlg.exec()
        finally:
            if shiboken6.isValid(dlg):
                self.painel_tabela.aplicar_estado(dlg.painel.obter_estado())
            self._dlg_expandido = None

    def _ao_duplo_clique_linha(self, row: int, _col: int) -> None:
        self.painel_tabela._ao_duplo_clique_linha(row, _col)

    def _visualizar_certificado_individual(self, caminho_pdf: Path, parent_widget: Optional[QWidget] = None) -> None:
        self._abrir(caminho_pdf, parent_widget=parent_widget)

    def _baixar_certificado_individual(self, caminho_pdf: Path, parent_widget: Optional[QWidget] = None) -> None:
        self._salvar(caminho_pdf, "Arquivo PDF (*.pdf)", parent_widget=parent_widget)

    def _abrir(self, caminho: Optional[Path], parent_widget: Optional[QWidget] = None) -> None:
        if caminho is not None:
            abrir_no_sistema(parent_widget or self, caminho)

    def _salvar(self, caminho: Optional[Path], filtro: str, parent_widget: Optional[QWidget] = None) -> None:
        if caminho is not None:
            salvar_copia_como(parent_widget or self, caminho, filtro)

    def atualizar_diagnostico(self, relatorio: Optional[RelatorioDiagnosticoAmbiente]) -> None:
        if relatorio is None:
            self.banner_diagnostico.atualizar_de_itens([], rotulo_padrao_ok="Testar Ambiente")
            return
        itens = [it for it in (relatorio.obter("powerpoint"), relatorio.obter("recursos")) if it is not None]
        self.banner_diagnostico.atualizar_de_itens(itens, rotulo_padrao_ok="Testar Ambiente")

    def _verificar_prereq_certificados(self) -> bool:
        """Verifica rapidamente PowerPoint e permissões antes de iniciar worker."""
        itens = [
            verificar_powerpoint(testar_com=False),
            verificar_recursos_sistema(raiz_dados=self._raiz_dados, pasta_curso=self._pasta_curso),
        ]
        return exibir_bloqueios_se_houver(
            parent=self,
            banner=self.banner_diagnostico,
            itens=itens,
            titulo_alerta="PowerPoint / Ambiente necessário",
            prefixo_alerta="Não é possível emitir os certificados no momento:",
            rotulo_padrao_ok="Testar Ambiente",
        )

    def acao_executar(self) -> None:
        """Executa o fluxo completo: PDFs individuais + PPTX consolidado + PDF único consolidado."""
        if self._pasta_curso is None:
            return

        eh_profundo, _, msg_prof = verificar_profundidade_caminho(self._pasta_curso, LIMITE_CARACTERES_DIRETORIO_CURSO)
        if eh_profundo:
            QMessageBox.warning(self, "Caminho longo detectado", msg_prof)
            return

        if self._df_relatorio is None or self._df_aptos.empty:
            QMessageBox.information(
                self,
                "Nenhum participante apto",
                "Não há participantes aptos no relatório de presença para emitir certificados.",
            )
            return

        modelo_ppt = localizar_modelo_global(self._raiz_dados)
        if modelo_ppt is None or not existe_com_fallback(modelo_ppt):
            QMessageBox.warning(
                self,
                "Modelo não cadastrado",
                "Cadastre o modelo de certificado (.pptx/.pptm) nos Recursos Globais na barra lateral.",
            )
            return

        try:
            config = obter_configuracao(self._pasta_curso)
        except ConfigValidationError as exc:
            QMessageBox.warning(self, "Configurações inválidas", "\n".join(exc.errors))
            return

        if not self._verificar_prereq_certificados():
            return

        pasta_saida = obter_pasta_saida_curso(self._pasta_curso)
        pasta_pdf = pasta_saida / "certificados_pdf"
        pasta_juntos_pdf = pasta_saida / "certificados_juntos_pdf"
        pasta_juntos_ppt = pasta_saida / "certificados_juntos_ppt"
        pasta_logs = pasta_saida / "logs"

        nome_curso = config.get("NOME_DO_CURSO", self._pasta_curso.name)
        ext_modelo = modelo_ppt.suffix.lower()
        caminho_ppt_junto = pasta_juntos_ppt / obter_nome_arquivo_junto(nome_curso, pasta_juntos_ppt, ext_modelo)
        caminho_pdf_junto = pasta_juntos_pdf / obter_nome_arquivo_junto(nome_curso, pasta_juntos_pdf, ".pdf")

        estado_exec = {"cancelado": False}

        def _tarefa_certificados(on_log=None, on_progress=None, cancel_event=None):
            esvaziar_pasta(pasta_juntos_pdf, (".pdf",))
            esvaziar_pasta(pasta_juntos_ppt, (".pptx", ".pptm"))
            esvaziar_pasta(pasta_pdf, (".pdf",))

            df_res = gerar_todos_certificados(
                df_aptos=self._df_aptos,
                modelo_powerpoint=modelo_ppt,
                pasta_ppt=None,
                pasta_pdf=pasta_pdf,
                pasta_logs=pasta_logs,
                config=config,
                caminho_ppt_junto=caminho_ppt_junto,
                salvar_ppt_individual=False,
                on_log=on_log,
                on_progress=on_progress,
                cancel_event=cancel_event,
            )

            if not (cancel_event and cancel_event.is_set()):
                juntar_certificados_pdf(
                    pasta_pdf,
                    caminho_pdf_junto,
                    on_log=on_log,
                    on_progress=on_progress,
                    cancel_event=cancel_event,
                )

            estado_exec["cancelado"] = bool(cancel_event and cancel_event.is_set())
            return df_res

        worker = BaseTaskWorker(_tarefa_certificados, usar_com=True)

        def _fim_certs(_res):
            if not estado_exec["cancelado"] and self._pasta_curso is not None:
                pasta_sai = obter_pasta_saida_curso(self._pasta_curso)
                tem_algo = bool(
                    listar_arquivos_validos(pasta_sai / "certificados_pdf", (".pdf",))
                    or localizar_primeiro_arquivo(pasta_sai / "certificados_juntos_pdf", (".pdf",))
                    or localizar_primeiro_arquivo(pasta_sai / "certificados_juntos_ppt", (".pptx", ".pptm"))
                )
                if tem_algo:
                    self._cfg = registrar_geracao_certificados(
                        self._pasta_curso,
                        self._cfg,
                        raiz=self._raiz_dados,
                    )
            self._atualizar_saidas_existentes()
            self._renderizar_tabela()
            if not estado_exec["cancelado"] and self._cfg is not None:
                self.curso_atualizado.emit(self._cfg)
            self.certificados_atualizados.emit()

        self._executar_worker(
            worker,
            titulo_inicio=f"Gerando certificados para {len(self._df_aptos)} participante(s)...",
            titulo_fim="Certificados individuais e consolidados (PPTX + PDF) gerados!",
            cancelavel=True,
            ao_concluir=_fim_certs,
        )
