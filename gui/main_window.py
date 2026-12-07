"""
Janela principal do Gerador de Certificados ANM (DIVCAM / SGP).
Contém o cabeçalho institucional, a sidebar fixa (Recursos Globais + Lista de Cursos)
e a área central com o fluxo em 5 abas.
"""

from pathlib import Path
import threading
from typing import Any, Dict, List, Optional, Union

from PySide6.QtCore import QObject, QRect, QSize, Qt, QTimer, Signal
import shiboken6
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core.app_paths import garantir_estrutura_raiz, obter_caminho_app_config
from core.config import CursoConfig, carregar_app_config, salvar_app_config
from core.cursos_repo import (
    criar_curso,
    definir_modelo_global,
    definir_servidores_global,
    excluir_curso,
    listar_cursos,
    obter_curso,
    obter_status_recursos_globais,
    salvar_curso,
    verificar_desatualizacao_certificados,
    verificar_desatualizacao_relatorio,
)
from gui.tabs.tab_arquivos import TabArquivosWidget
from gui.tabs.tab_certificados import TabCertificadosWidget
from gui.tabs.tab_config import TabConfigWidget
from gui.tabs.tab_emails import TabEmailsWidget
from gui.tabs.tab_relatorio import TabRelatorioWidget
from gui.widgets.drop_zone import DropZoneWidget
from gui.widgets.log_panel import LogPanelWidget
from gui.workers import BaseTaskWorker
from core.diagnostico import (
    RelatorioDiagnosticoAmbiente,
    verificar_ambiente_completo,
    verificar_recursos_sistema,
)
from gui.widgets.controls import repolish_widget
from gui.widgets.diagnostico_dialog import DialogDiagnosticoAmbiente


class _DiagnosticoComBridge(QObject):
    """Ponte thread-safe para entregar o resultado da checagem COM silenciosa à thread da GUI."""

    concluido = Signal(object)


class MainWindow(QMainWindow):
    """Janela principal do aplicativo desktop ANM DIVCAM/SGP."""

    def __init__(
        self,
        raiz_dados: Optional[Union[str, Path]] = None,
        auto_verificar_com: bool = False,
        parent=None,
    ):
        super().__init__(parent)
        self.raiz_dados = garantir_estrutura_raiz(raiz_dados)
        self.curso_atual_id: Optional[str] = None
        self.curso_atual_pasta: Optional[Path] = None
        self.curso_atual_cfg: Optional[CursoConfig] = None
        self._cursos_cache: List[Dict[str, Any]] = []
        self._worker_ativo: Optional[BaseTaskWorker] = None
        self._aba_anterior_idx: int = 0
        self._auto_verificar_com = bool(auto_verificar_com)
        self._diag_stop_event = threading.Event()

        self.setWindowTitle("Gerador de Certificados — ANM (DIVCAM / SGP)")
        self.resize(1220, 780)
        self.setMinimumSize(1040, 680)

        self.relatorio_ambiente: Optional[RelatorioDiagnosticoAmbiente] = None
        self._worker_diagnostico: Optional[BaseTaskWorker] = None
        self._diag_bridge = _DiagnosticoComBridge(self)
        self._diag_bridge.concluido.connect(self._ao_diagnostico_silencioso_concluido)

        self._construir_ui()
        self._atualizar_recursos_globais()
        self._carregar_lista_cursos(selecionar_ultimo=True)

        self._timer_diagnostico = QTimer(self)
        self._timer_diagnostico.setSingleShot(True)
        self._timer_diagnostico.timeout.connect(self._iniciar_diagnostico_inicial)
        self._timer_diagnostico.start(250)

    # ------------------------------------------------------------------
    # CONSTRUÇÃO DA INTERFACE
    # ------------------------------------------------------------------
    def _construir_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)

        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        root_layout.addWidget(self._criar_header())

        corpo = QHBoxLayout()
        corpo.setContentsMargins(0, 0, 0, 0)
        corpo.setSpacing(0)

        self.sidebar = self._criar_sidebar()
        corpo.addWidget(self.sidebar)
        corpo.addWidget(self._criar_area_conteudo(), 1)

        root_layout.addLayout(corpo, 1)

    def _criar_header(self) -> QFrame:
        header = QFrame()
        header.setObjectName("HeaderBar")
        header.setFixedHeight(62)

        layout = QHBoxLayout(header)
        layout.setContentsMargins(18, 8, 18, 8)

        titulos = QVBoxLayout()
        titulos.setSpacing(1)
        lbl_titulo = QLabel("Gerador de Certificados — ANM")
        lbl_titulo.setObjectName("HeaderTitle")
        lbl_sub = QLabel("DIVCAM • Divisão de Capacitação e Movimentação  |  SGP — Superintendência de Gestão de Pessoas")
        lbl_sub.setObjectName("HeaderSubtitle")
        titulos.addWidget(lbl_titulo)
        titulos.addWidget(lbl_sub)

        self.btn_status_ambiente = QPushButton("Ambiente: verificando...")
        self.btn_status_ambiente.setObjectName("EnvStatusButton")
        self.btn_status_ambiente.setProperty("nivel", "CARREGANDO")
        self.btn_status_ambiente.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_status_ambiente.setToolTip(
            "Clique para verificar Microsoft PowerPoint, Outlook Clássico, conta logada e permissões."
        )
        self.btn_status_ambiente.clicked.connect(self.abrir_diagnostico_ambiente)

        layout.addLayout(titulos, 1)
        layout.addWidget(self.btn_status_ambiente, 0, Qt.AlignmentFlag.AlignVCenter)
        return header

    def _criar_sidebar(self) -> QFrame:
        sidebar = QFrame()
        sidebar.setObjectName("SidebarPanel")
        sidebar.setFixedWidth(300)

        layout = QVBoxLayout(sidebar)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # 1. Recursos Globais
        lbl_globais = QLabel("RECURSOS GLOBAIS (ANM)")
        lbl_globais.setObjectName("SidebarSectionTitle")
        layout.addWidget(lbl_globais)

        self.drop_servidores = DropZoneWidget(
            titulo="Lista de Servidores (.xlsx)",
            extensoes=(".xlsx", ".xls"),
            dica="Arraste ou clique para cadastrar",
            multiplos=False,
            compacto=True,
        )
        self.drop_servidores.arquivos_selecionados.connect(self._ao_definir_servidores_global)
        layout.addWidget(self.drop_servidores)

        self.drop_modelo = DropZoneWidget(
            titulo="Modelo de Certificado (.pptx)",
            extensoes=(".pptx", ".pptm"),
            dica="Arraste ou clique para cadastrar",
            multiplos=False,
            compacto=True,
        )
        self.drop_modelo.arquivos_selecionados.connect(self._ao_definir_modelo_global)
        layout.addWidget(self.drop_modelo)

        separador = QFrame()
        separador.setFrameShape(QFrame.Shape.HLine)
        separador.setStyleSheet("color: #D6DEE8;")
        layout.addWidget(separador)

        # 2. Meus Cursos
        topo_cursos = QHBoxLayout()
        lbl_cursos = QLabel("MEUS CURSOS")
        lbl_cursos.setObjectName("SidebarSectionTitle")
        self.btn_novo_curso = QPushButton("+ Novo Curso")
        self.btn_novo_curso.setObjectName("PrimaryButton")
        self.btn_novo_curso.clicked.connect(self.acao_novo_curso)
        topo_cursos.addWidget(lbl_cursos, 1)
        topo_cursos.addWidget(self.btn_novo_curso)
        layout.addLayout(topo_cursos)

        self.txt_busca_curso = QLineEdit()
        self.txt_busca_curso.setPlaceholderText("Filtrar cursos pelo nome...")
        self.txt_busca_curso.textChanged.connect(self._filtrar_lista_cursos)
        layout.addWidget(self.txt_busca_curso)

        self.lista_cursos = QListWidget()
        self.lista_cursos.setObjectName("CourseList")
        self.lista_cursos.setWordWrap(True)
        self.lista_cursos.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.lista_cursos.setSpacing(2)
        self.lista_cursos.currentItemChanged.connect(self._ao_selecionar_item_curso)
        layout.addWidget(self.lista_cursos, 1)

        self.btn_excluir_curso = QPushButton("Excluir curso selecionado")
        self.btn_excluir_curso.setObjectName("DangerButton")
        self.btn_excluir_curso.setEnabled(False)
        self.btn_excluir_curso.clicked.connect(self.acao_excluir_curso)
        layout.addWidget(self.btn_excluir_curso)

        return sidebar

    def _criar_area_conteudo(self) -> QWidget:
        container = QWidget()
        layout = QVBoxLayout(container)
        layout.setContentsMargins(16, 14, 16, 12)
        layout.setSpacing(10)

        self.log_panel = LogPanelWidget()
        self.log_panel.cancelar_solicitado.connect(self._solicitar_cancelamento_worker)

        self.stack_conteudo = QStackedWidget()
        self.pagina_vazia = self._criar_pagina_vazia()
        self.pagina_curso = self._criar_pagina_curso()

        self.stack_conteudo.addWidget(self.pagina_vazia)
        self.stack_conteudo.addWidget(self.pagina_curso)

        layout.addWidget(self.stack_conteudo, 1)
        layout.addWidget(self.log_panel)

        return container

    def _criar_pagina_vazia(self) -> QWidget:
        pag = QWidget()
        layout = QVBoxLayout(pag)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setSpacing(10)

        card = QFrame()
        card.setProperty("class", "Card")
        card.setMaximumWidth(520)
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(24, 24, 24, 24)
        card_layout.setSpacing(10)

        titulo = QLabel("Bem-vindo ao Gerador de Certificados ANM")
        titulo.setProperty("class", "SectionHeader")
        titulo.setAlignment(Qt.AlignmentFlag.AlignCenter)

        desc = QLabel(
            "1. Na barra lateral à esquerda, verifique se a Lista de Servidores (.xlsx) e o Modelo (.pptx) estão cadastrados.\n"
            "2. Clique em \"+ Novo Curso\" para criar um treinamento ou selecione um curso existente na lista."
        )
        desc.setWordWrap(True)
        desc.setProperty("class", "MutedText")

        btn = QPushButton("+ Criar Primeiro Curso")
        btn.setObjectName("PrimaryButton")
        btn.clicked.connect(self.acao_novo_curso)

        card_layout.addWidget(titulo)
        card_layout.addWidget(desc)
        card_layout.addWidget(btn)
        layout.addWidget(card)
        return pag

    def _criar_pagina_curso(self) -> QWidget:
        pag = QWidget()
        layout = QVBoxLayout(pag)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)

        # Cabeçalho do curso selecionado
        cab_card = QFrame()
        cab_card.setProperty("class", "Card")
        cab_layout = QHBoxLayout(cab_card)
        cab_layout.setContentsMargins(14, 10, 14, 10)

        info_box = QVBoxLayout()
        info_box.setSpacing(2)
        self.lbl_curso_titulo = QLabel("Curso")
        self.lbl_curso_titulo.setStyleSheet("font-size: 12pt; font-weight: 700; color: #071D41;")
        self.lbl_curso_meta = QLabel("")
        self.lbl_curso_meta.setProperty("class", "MutedText")
        info_box.addWidget(self.lbl_curso_titulo)
        info_box.addWidget(self.lbl_curso_meta)

        self.lbl_curso_status_badge = QLabel("")
        self.lbl_curso_status_badge.setObjectName("CourseStatusBadge")
        self.lbl_curso_status_badge.setVisible(False)

        cab_layout.addLayout(info_box, 1)
        cab_layout.addWidget(self.lbl_curso_status_badge, 0, Qt.AlignmentFlag.AlignVCenter)

        layout.addWidget(cab_card)

        # Abas principais (5 etapas)
        self.tabs = QTabWidget()
        self.tab_arquivos = TabArquivosWidget()
        self.tab_arquivos.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_arquivos.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_arquivos.avancar_solicitado.connect(lambda: self.tabs.setCurrentIndex(1))

        self.tab_config = TabConfigWidget(raiz_dados=self.raiz_dados)
        self.tab_config.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_config.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_config.avancar_solicitado.connect(lambda: self.tabs.setCurrentIndex(2))

        self.tab_relatorio = TabRelatorioWidget(self._executar_worker, self.raiz_dados)
        self.tab_relatorio.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_relatorio.relatorio_atualizado.connect(self._ao_relatorio_atualizado)
        self.tab_relatorio.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_relatorio.avancar_solicitado.connect(lambda: self.tabs.setCurrentIndex(3))

        self.tab_certificados = TabCertificadosWidget(self._executar_worker, self.raiz_dados)
        self.tab_certificados.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_certificados.ir_para_relatorio_solicitado.connect(lambda: self.tabs.setCurrentIndex(2))
        self.tab_certificados.certificados_atualizados.connect(self._ao_certificados_atualizados)
        self.tab_certificados.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_certificados.avancar_solicitado.connect(lambda: self.tabs.setCurrentIndex(4))
        self.tab_certificados.solicitar_teste_ambiente.connect(self._executar_diagnostico_solicitado)
        self.tab_certificados.solicitar_diagnostico_ambiente.connect(self.abrir_diagnostico_ambiente)

        self.tab_emails = TabEmailsWidget(self._executar_worker)
        self.tab_emails.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_emails.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_emails.solicitar_teste_ambiente.connect(self._executar_diagnostico_solicitado)
        self.tab_emails.solicitar_diagnostico_ambiente.connect(self.abrir_diagnostico_ambiente)

        self.tabs.addTab(self.tab_arquivos, "1. Arquivos e Horários")
        self.tabs.addTab(self.tab_config, "2. Dados e Critérios")
        self.tabs.addTab(self.tab_relatorio, "3. Relatório e Justificativas")
        self.tabs.addTab(self.tab_certificados, "4. Certificados")
        self.tabs.addTab(self.tab_emails, "5. Envio de E-mails")
        self.tabs.currentChanged.connect(self._ao_trocar_aba)

        layout.addWidget(self.tabs, 1)
        return pag

    # ------------------------------------------------------------------
    # RECURSOS GLOBAIS
    # ------------------------------------------------------------------
    def _atualizar_recursos_globais(self) -> None:
        status = obter_status_recursos_globais(raiz=self.raiz_dados)
        if status["servidores_disponivel"]:
            self.drop_servidores.definir_carregado(f"Ativo: {status['servidores_nome']}")
        else:
            self.drop_servidores.definir_pendente("Pendente: arraste servidores (.xlsx)")

        if status["modelo_disponivel"]:
            self.drop_modelo.definir_carregado(f"Ativo: {status['modelo_nome']}")
        else:
            self.drop_modelo.definir_pendente("Pendente: arraste modelo (.pptx/.pptm)")

    def _ao_definir_servidores_global(self, caminhos: List[str]) -> None:
        if not caminhos:
            return
        try:
            definir_servidores_global(caminhos[0], raiz=self.raiz_dados)
            self._atualizar_recursos_globais()
            if self.curso_atual_pasta is not None:
                self.tab_relatorio.atualizar_visao_relatorio()
                self.tab_certificados.atualizar_dados()
                self._atualizar_cabecalho_curso()
            self.log_panel.registrar_log("sucesso", f"Lista global de servidores atualizada: {Path(caminhos[0]).name}")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao importar servidores", str(exc))

    def _ao_definir_modelo_global(self, caminhos: List[str]) -> None:
        if not caminhos:
            return
        try:
            definir_modelo_global(caminhos[0], raiz=self.raiz_dados)
            self._atualizar_recursos_globais()
            if self.curso_atual_pasta is not None:
                self.tab_relatorio.atualizar_visao_relatorio()
                self.tab_certificados.atualizar_dados()
                self._atualizar_cabecalho_curso()
            self.log_panel.registrar_log("sucesso", f"Modelo global de certificado atualizado: {Path(caminhos[0]).name}")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao importar modelo", str(exc))

    # ------------------------------------------------------------------
    # GESTÃO DE CURSOS NA SIDEBAR
    # ------------------------------------------------------------------
    def _formatar_texto_item_curso(self, c: Dict[str, Any]) -> str:
        badges = []
        if c.get("qtd_certificados", 0) > 0:
            badges.append("Certificados OK")
        elif c.get("tem_relatorio"):
            badges.append("Relatório OK")
        elif c.get("qtd_presencas", 0) > 0:
            badges.append(f"{c['qtd_presencas']} lista(s)")
        else:
            badges.append("Novo")

        periodo = ""
        if c.get("data_inicio"):
            periodo = f" • {c['data_inicio']}"
        return f"{c['nome_do_curso']}\n[{badges[0]}]{periodo}"

    def _carregar_lista_cursos(self, selecionar_ultimo: bool = False, id_preferido: Optional[str] = None) -> None:
        self._cursos_cache = listar_cursos(raiz=self.raiz_dados)
        alvo_id = id_preferido
        if not alvo_id and selecionar_ultimo:
            app_cfg = carregar_app_config(obter_caminho_app_config(self.raiz_dados))
            alvo_id = app_cfg.ultimo_curso_id or None

        self._filtrar_lista_cursos(self.txt_busca_curso.text(), id_selecionar=alvo_id)

    def _popular_lista_cursos_widget(self, texto: str = "", id_selecionar: Optional[str] = None) -> Optional[QListWidgetItem]:
        termo = (texto or "").strip().lower()
        alvo = id_selecionar or self.curso_atual_id

        self.lista_cursos.blockSignals(True)
        self.lista_cursos.clear()

        item_para_selecionar: Optional[QListWidgetItem] = None
        fm = self.lista_cursos.fontMetrics()
        larg_util = max(180, (self.lista_cursos.viewport().width() or 256) - 24)
        for c in self._cursos_cache:
            if termo and termo not in c["nome_do_curso"].lower():
                continue
            texto_item = self._formatar_texto_item_curso(c)
            item = QListWidgetItem(texto_item)
            rect_txt = fm.boundingRect(QRect(0, 0, larg_util, 0), Qt.TextFlag.TextWordWrap, texto_item)
            item.setSizeHint(QSize(larg_util, max(50, rect_txt.height() + 18)))
            item.setData(Qt.ItemDataRole.UserRole, c["id_curso"])
            self.lista_cursos.addItem(item)
            if alvo and c["id_curso"] == alvo:
                item_para_selecionar = item

        self.lista_cursos.blockSignals(False)
        return item_para_selecionar

    def _filtrar_lista_cursos(self, texto: str = "", id_selecionar: Optional[str] = None) -> None:
        item_para_selecionar = self._popular_lista_cursos_widget(texto=texto, id_selecionar=id_selecionar)

        if item_para_selecionar is not None:
            self.lista_cursos.setCurrentItem(item_para_selecionar)
            self._carregar_curso_na_tela(item_para_selecionar.data(Qt.ItemDataRole.UserRole))
        elif self.lista_cursos.count() > 0 and self.curso_atual_id is None:
            primeiro = self.lista_cursos.item(0)
            self.lista_cursos.setCurrentItem(primeiro)
            self._carregar_curso_na_tela(primeiro.data(Qt.ItemDataRole.UserRole))
        elif self.lista_cursos.count() == 0:
            self._limpar_selecao_curso()

    def _ao_selecionar_item_curso(self, atual: Optional[QListWidgetItem], _anterior: Optional[QListWidgetItem]) -> None:
        if atual is None:
            self._limpar_selecao_curso()
            return
        id_curso = atual.data(Qt.ItemDataRole.UserRole)
        self._carregar_curso_na_tela(id_curso)

    def _limpar_selecao_curso(self) -> None:
        self.curso_atual_id = None
        self.curso_atual_pasta = None
        self.curso_atual_cfg = None
        self.btn_excluir_curso.setEnabled(False)
        for aba in (self.tab_arquivos, self.tab_config, self.tab_relatorio, self.tab_certificados, self.tab_emails):
            aba._pasta_curso = None
            aba._cfg = None
        self.stack_conteudo.setCurrentWidget(self.pagina_vazia)

    def _salvar_tab_config_se_pendente(self, exibir_alerta_erro: bool = False) -> bool:
        if self.curso_atual_pasta is None or not self.tab_config.tem_alteracoes_nao_salvas():
            return True
        return self.tab_config.salvar_configuracoes(exibir_alerta_erro=exibir_alerta_erro)

    def _salvar_tab_emails_se_pendente(self, exibir_alerta_erro: bool = False) -> bool:
        if self.curso_atual_pasta is None or not self.tab_emails.tem_alteracoes_nao_salvas():
            return True
        return self.tab_emails.salvar_mensagem_email(exibir_alerta_erro=exibir_alerta_erro)

    def _ao_trocar_aba(self, novo_idx: int) -> None:
        """Garante salvamento automático de alterações pendentes nas abas editáveis antes de trocar."""
        anterior = self._aba_anterior_idx
        if anterior == 1 and novo_idx != 1:
            exigir_valido = novo_idx >= 2
            if not self._salvar_tab_config_se_pendente(exibir_alerta_erro=exigir_valido):
                if exigir_valido:
                    self.tabs.blockSignals(True)
                    self.tabs.setCurrentIndex(1)
                    self.tabs.blockSignals(False)
                    self._aba_anterior_idx = 1
                    return
        elif anterior == 4 and novo_idx != 4:
            self._salvar_tab_emails_se_pendente(exibir_alerta_erro=False)
        self._aba_anterior_idx = novo_idx
        if self.curso_atual_pasta is not None:
            if novo_idx == 2:
                self.tab_relatorio.atualizar_visao_relatorio()
                self._atualizar_cabecalho_curso()
            elif novo_idx == 3:
                self.tab_certificados.atualizar_dados()
                self._atualizar_cabecalho_curso()
        if novo_idx in (3, 4):
            self.executar_diagnostico_ambiente(testar_com=False, assincrono=False)

    def _carregar_curso_na_tela(self, id_curso: str) -> None:
        if self.curso_atual_id and self.curso_atual_id != id_curso:
            self._salvar_tab_config_se_pendente(exibir_alerta_erro=False)
            self._salvar_tab_emails_se_pendente(exibir_alerta_erro=False)
        try:
            pasta, cfg = obter_curso(id_curso, raiz=self.raiz_dados)
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao abrir curso", str(exc))
            self._limpar_selecao_curso()
            return

        self.curso_atual_id = id_curso
        self.curso_atual_pasta = pasta
        self.curso_atual_cfg = cfg
        self.btn_excluir_curso.setEnabled(True)

        app_cfg_path = obter_caminho_app_config(self.raiz_dados)
        app_cfg = carregar_app_config(app_cfg_path)
        if app_cfg.ultimo_curso_id != id_curso:
            app_cfg.ultimo_curso_id = id_curso
            salvar_app_config(app_cfg_path, app_cfg)

        self._atualizar_cabecalho_curso()
        self.tab_arquivos.carregar_curso(pasta, cfg)
        self.tab_config.carregar_curso(pasta, cfg)
        self.tab_relatorio.carregar_curso(pasta, cfg)
        self.tab_certificados.carregar_curso(pasta, cfg)
        self.tab_emails.carregar_curso(pasta, cfg)
        self._aba_anterior_idx = self.tabs.currentIndex()
        self.stack_conteudo.setCurrentWidget(self.pagina_curso)

    def _ao_curso_modificado_na_aba(self, cfg_atualizado: CursoConfig) -> None:
        """Sincroniza cabeçalho, abas irmãs e badges da sidebar após edição em uma aba."""
        if self.curso_atual_pasta is None:
            return
        sender = self.sender()
        preservado = False
        if sender is not self.tab_config and self.tab_config._pasta_curso == self.curso_atual_pasta:
            if self.tab_config.preservar_campos_nao_csv_em(cfg_atualizado):
                preservado = True
        if sender is not self.tab_emails and self.tab_emails._pasta_curso == self.curso_atual_pasta:
            if self.tab_emails.preservar_campos_email_em(cfg_atualizado):
                preservado = True
        if preservado:
            salvar_curso(self.curso_atual_pasta, cfg_atualizado)
        self.curso_atual_cfg = cfg_atualizado
        self._atualizar_cabecalho_curso()
        if sender is not self.tab_arquivos:
            self.tab_arquivos.carregar_curso(self.curso_atual_pasta, cfg_atualizado)
        if sender is not self.tab_config:
            self.tab_config.carregar_curso(self.curso_atual_pasta, cfg_atualizado)
        if sender is not self.tab_relatorio:
            self.tab_relatorio.carregar_curso(self.curso_atual_pasta, cfg_atualizado)
        if sender is not self.tab_certificados:
            self.tab_certificados.carregar_curso(self.curso_atual_pasta, cfg_atualizado)
        if sender is not self.tab_emails:
            self.tab_emails.carregar_curso(self.curso_atual_pasta, cfg_atualizado)
        self._atualizar_sidebar_sem_recarregar_abas()

    def _ao_relatorio_atualizado(self) -> None:
        """Atualiza abas dependentes e badge na barra lateral após gerar relatório Excel."""
        self.tab_certificados.atualizar_dados()
        self.tab_emails.atualizar_dados()
        self._atualizar_sidebar_sem_recarregar_abas()
        self._atualizar_cabecalho_curso()

    def _ao_certificados_atualizados(self) -> None:
        """Atualiza aba de e-mails e badge na barra lateral após gerar/juntar certificados."""
        self.tab_emails.atualizar_dados()
        self._atualizar_sidebar_sem_recarregar_abas()
        self._atualizar_cabecalho_curso()

    # ------------------------------------------------------------------
    # DIAGNÓSTICO DO AMBIENTE (POWERPOINT, OUTLOOK CLÁSSICO, RECURSOS)
    # ------------------------------------------------------------------
    def _aplicar_relatorio_ambiente(self, relatorio: RelatorioDiagnosticoAmbiente) -> None:
        """Sincroniza o indicador do Header e os banners das abas com o último diagnóstico."""
        if hasattr(self, "_timer_diagnostico") and self._timer_diagnostico.isActive():
            self._timer_diagnostico.stop()
        self.relatorio_ambiente = relatorio
        nivel = relatorio.nivel_geral

        if relatorio.qtd_erros > 0:
            texto_btn = f"Ambiente: {relatorio.qtd_erros} bloqueio(s)"
        elif relatorio.qtd_avisos > 0:
            texto_btn = f"Ambiente: {relatorio.qtd_avisos} alerta(s)"
        else:
            texto_btn = "Ambiente: OK"

        self.btn_status_ambiente.setText(texto_btn)
        self.btn_status_ambiente.setProperty("nivel", nivel)
        repolish_widget(self.btn_status_ambiente)

        linhas_tip = [f"• {it.nome} [{it.nivel}]: {it.resumo}" for it in relatorio.itens]
        linhas_tip.append("Clique para abrir o Diagnóstico do Ambiente.")
        self.btn_status_ambiente.setToolTip("\n".join(linhas_tip))

        if hasattr(self, "tab_certificados") and hasattr(self.tab_certificados, "atualizar_diagnostico"):
            self.tab_certificados.atualizar_diagnostico(relatorio)
        if hasattr(self, "tab_emails") and hasattr(self.tab_emails, "atualizar_diagnostico"):
            self.tab_emails.atualizar_diagnostico(relatorio)

    def _iniciar_diagnostico_inicial(self) -> None:
        """Executa checagem leve na abertura e, se habilitado, valida COM em thread silenciosa."""
        self.executar_diagnostico_ambiente(testar_com=False, assincrono=False)
        if self._auto_verificar_com:
            self._iniciar_diagnostico_com_silencioso()

    def _iniciar_diagnostico_com_silencioso(self) -> None:
        """Valida PowerPoint e Outlook/conta em segundo plano sem travar abertura ou saída."""
        raiz = self.raiz_dados
        pasta = self.curso_atual_pasta
        stop_ev = self._diag_stop_event
        bridge = self._diag_bridge

        def _tarefa_bg() -> None:
            pythoncom_mod = None
            com_init = False
            try:
                import pythoncom

                pythoncom_mod = pythoncom
                pythoncom_mod.CoInitialize()
                com_init = True
            except Exception:
                pass

            try:
                if stop_ev.is_set():
                    return
                rel = verificar_ambiente_completo(
                    raiz_dados=raiz,
                    pasta_curso=pasta,
                    testar_com=True,
                )
                if not stop_ev.is_set() and shiboken6.isValid(bridge):
                    bridge.concluido.emit(rel)
            except Exception:
                pass
            finally:
                if com_init and pythoncom_mod is not None:
                    try:
                        pythoncom_mod.CoUninitialize()
                    except Exception:
                        pass

        threading.Thread(target=_tarefa_bg, daemon=True, name="diag-ambiente-com").start()

    def _ao_diagnostico_silencioso_concluido(self, relatorio: RelatorioDiagnosticoAmbiente) -> None:
        if self._diag_stop_event.is_set() or not shiboken6.isValid(self):
            return
        self._aplicar_relatorio_ambiente(relatorio)

    def _executar_diagnostico_solicitado(self, testar_com: bool = True) -> None:
        """Executa reverificação leve imediata (arquivos) ou teste completo COM conforme contexto."""
        usar_com = bool(testar_com)
        self.executar_diagnostico_ambiente(testar_com=usar_com, assincrono=usar_com)

    def executar_diagnostico_ambiente(
        self,
        testar_com: bool = False,
        assincrono: bool = False,
    ) -> Optional[RelatorioDiagnosticoAmbiente]:
        """Executa diagnóstico leve ou completo (COM) e atualiza a interface."""
        if not assincrono:
            if (
                not testar_com
                and self.relatorio_ambiente is not None
                and self.relatorio_ambiente.modo_completo
            ):
                rec_atual = verificar_recursos_sistema(
                    raiz_dados=self.raiz_dados,
                    pasta_curso=self.curso_atual_pasta,
                )
                itens_atualizados = [
                    (rec_atual if it.chave == "recursos" else it)
                    for it in self.relatorio_ambiente.itens
                ]
                relatorio = RelatorioDiagnosticoAmbiente(
                    itens=itens_atualizados,
                    executado_em=self.relatorio_ambiente.executado_em,
                    modo_completo=True,
                )
            else:
                relatorio = verificar_ambiente_completo(
                    raiz_dados=self.raiz_dados,
                    pasta_curso=self.curso_atual_pasta,
                    testar_com=testar_com,
                )
            self._aplicar_relatorio_ambiente(relatorio)
            return relatorio

        if self._worker_diagnostico is not None and self._worker_diagnostico.isRunning():
            return None

        self.btn_status_ambiente.setText("Ambiente: testando Office...")
        self.btn_status_ambiente.setProperty("nivel", "CARREGANDO")
        repolish_widget(self.btn_status_ambiente)

        worker = BaseTaskWorker(
            verificar_ambiente_completo,
            kwargs={
                "raiz_dados": self.raiz_dados,
                "pasta_curso": self.curso_atual_pasta,
                "testar_com": testar_com,
            },
            usar_com=True,
            suporta_cancelamento=False,
            suporta_progresso=False,
            suporta_log=False,
            suporta_item_status=False,
            parent=self,
        )
        self._worker_diagnostico = worker
        estado: Dict[str, Any] = {"relatorio": None, "erro": None}
        worker.concluido.connect(lambda res: estado.__setitem__("relatorio", res))
        worker.erro_ocorrido.connect(lambda msg: estado.__setitem__("erro", msg))

        def _finalizar_diag() -> None:
            if worker.isRunning():
                worker.wait(1000)
            self._worker_diagnostico = None
            if estado["relatorio"] is not None:
                self._aplicar_relatorio_ambiente(estado["relatorio"])
            else:
                self.btn_status_ambiente.setText("Ambiente: falha ao verificar")
                self.btn_status_ambiente.setProperty("nivel", "AVISO")
                repolish_widget(self.btn_status_ambiente)
                if estado["erro"]:
                    self.log_panel.registrar_log("aviso", f"Falha no diagnóstico do ambiente: {estado['erro']}")
            worker.deleteLater()

        worker.finished.connect(_finalizar_diag)
        worker.start()
        return None

    def abrir_diagnostico_ambiente(self) -> None:
        """Abre a janela modal detalhada com instruções passo a passo e teste COM."""
        if self.relatorio_ambiente is None:
            self.executar_diagnostico_ambiente(testar_com=False, assincrono=False)
        dlg = DialogDiagnosticoAmbiente(
            self.relatorio_ambiente,
            raiz_dados_getter=lambda: self.raiz_dados,
            pasta_curso_getter=lambda: self.curso_atual_pasta,
            parent=self,
        )
        dlg.relatorio_atualizado.connect(self._aplicar_relatorio_ambiente)
        dlg.exec()

    # ------------------------------------------------------------------
    # EXECUÇÃO ASSÍNCRONA DE TAREFAS (WORKERS QTHREAD)
    # ------------------------------------------------------------------
    def _solicitar_cancelamento_worker(self) -> None:
        if self._worker_ativo is not None and self._worker_ativo.isRunning():
            self._worker_ativo.solicitar_cancelamento()
            self.log_panel.btn_cancelar.setEnabled(False)
            self.log_panel.lbl_status.setText("Cancelamento solicitado — aguardando conclusão da etapa atual...")

    def _executar_worker(
        self,
        worker: BaseTaskWorker,
        titulo_inicio: str,
        titulo_fim: str,
        cancelavel: bool = True,
        ao_concluir=None,
    ) -> None:
        """Executa um BaseTaskWorker mantendo a UI responsiva e conectada ao LogPanelWidget."""
        if self._worker_ativo is not None and self._worker_ativo.isRunning():
            QMessageBox.information(
                self,
                "Tarefa em andamento",
                "Aguarde a conclusão ou cancele a tarefa atual antes de iniciar outra operação.",
            )
            return

        self._worker_ativo = worker
        self.sidebar.setEnabled(False)
        self.tabs.setEnabled(False)
        self.log_panel.iniciar_tarefa(titulo_inicio, cancelavel=cancelavel)

        estado: Dict[str, Any] = {"resultado": None, "erro": None}

        worker.log_emitido.connect(self.log_panel.registrar_log)
        worker.progresso_atualizado.connect(self.log_panel.atualizar_progresso)
        worker.concluido.connect(lambda res: estado.__setitem__("resultado", res))
        worker.erro_ocorrido.connect(lambda msg: estado.__setitem__("erro", msg))

        def _finalizar_worker() -> None:
            if worker.isRunning():
                worker.wait(1000)
            self._worker_ativo = None
            self.sidebar.setEnabled(True)
            self.tabs.setEnabled(True)

            if estado["erro"] is not None:
                msg_erro = str(estado["erro"])
                self.log_panel.registrar_log("erro", msg_erro)
                self.log_panel.finalizar_tarefa("Falha na execução da tarefa.", erro=True)
                QMessageBox.critical(self, "Erro na execução", msg_erro)
            else:
                if ao_concluir is not None:
                    try:
                        ao_concluir(estado["resultado"])
                    except Exception as exc:
                        self.log_panel.registrar_log("erro", f"Erro ao atualizar interface: {exc}")
                cancelado = worker.cancel_event.is_set()
                msg_fim = "Operação cancelada pelo usuário." if cancelado else titulo_fim
                self.log_panel.finalizar_tarefa(msg_fim, erro=False, cancelado=cancelado)

            worker.deleteLater()

        worker.finished.connect(_finalizar_worker)
        worker.start()

    def _atualizar_sidebar_sem_recarregar_abas(self) -> None:
        self._cursos_cache = listar_cursos(raiz=self.raiz_dados)
        item_sel = self._popular_lista_cursos_widget(texto=self.txt_busca_curso.text(), id_selecionar=self.curso_atual_id)
        if item_sel is not None:
            self.lista_cursos.blockSignals(True)
            self.lista_cursos.setCurrentItem(item_sel)
            self.lista_cursos.blockSignals(False)

    def _atualizar_cabecalho_curso(self) -> None:
        if self.curso_atual_cfg is None:
            return
        cfg = self.curso_atual_cfg
        self.lbl_curso_titulo.setText(cfg.nome_do_curso)

        partes_meta = [f"ID: {cfg.id_curso}"]
        if cfg.carga_horaria > 0:
            ch_txt = int(cfg.carga_horaria) if float(cfg.carga_horaria).is_integer() else cfg.carga_horaria
            partes_meta.append(f"CH: {ch_txt}h")
        if cfg.data_inicio:
            if cfg.data_fim and cfg.data_fim != cfg.data_inicio:
                partes_meta.append(f"Período: {cfg.data_inicio} a {cfg.data_fim}")
            else:
                partes_meta.append(f"Data: {cfg.data_inicio}")
        partes_meta.append(f"Encontros: {len(cfg.encontros)}")
        self.lbl_curso_meta.setText("  |  ".join(partes_meta))

        badge_txt = "Novo"
        nivel = "AVISO"
        for c in getattr(self, "_cursos_cache", []):
            if c.get("id_curso") == cfg.id_curso:
                if c.get("qtd_certificados", 0) > 0:
                    badge_txt = "Certificados OK"
                    nivel = "OK"
                    if self.curso_atual_pasta is not None:
                        st_cert = verificar_desatualizacao_certificados(
                            self.curso_atual_pasta,
                            config=cfg,
                            raiz=self.raiz_dados,
                        )
                        if st_cert["desatualizado"]:
                            badge_txt = "Certificados desatualizados"
                            nivel = "AVISO"
                elif c.get("tem_relatorio"):
                    badge_txt = "Relatório OK"
                    nivel = "OK"
                    if self.curso_atual_pasta is not None:
                        st_rel = verificar_desatualizacao_relatorio(
                            self.curso_atual_pasta,
                            config=cfg,
                            raiz=self.raiz_dados,
                        )
                        if st_rel["desatualizado"]:
                            badge_txt = "Relatório desatualizado"
                            nivel = "AVISO"
                elif c.get("qtd_presencas", 0) > 0:
                    badge_txt = f"{c['qtd_presencas']} lista(s)"
                    nivel = "INFO"
                break
        else:
            if len(cfg.encontros) > 0:
                badge_txt = f"{len(cfg.encontros)} lista(s)"
                nivel = "INFO"

        self.lbl_curso_status_badge.setText(badge_txt)
        self.lbl_curso_status_badge.setProperty("nivel", nivel)
        self.lbl_curso_status_badge.setVisible(True)
        repolish_widget(self.lbl_curso_status_badge)

    def acao_novo_curso(self, nome_predefinido: Optional[str] = None) -> Optional[str]:
        """Cria um novo curso (solicitando o nome por diálogo quando não fornecido)."""
        if isinstance(nome_predefinido, bool):
            nome_predefinido = None

        if nome_predefinido is None:
            dlg = QDialog(self)
            dlg.setWindowTitle("Novo Curso — ANM")
            dlg.setMinimumWidth(420)
            v = QVBoxLayout(dlg)
            v.setSpacing(10)

            lbl_prompt = QLabel("Digite o nome oficial do curso (como aparecerá no certificado):")
            lbl_prompt.setWordWrap(True)
            v.addWidget(lbl_prompt)

            txt_nome = QLineEdit()
            txt_nome.setPlaceholderText("Ex: Gestão Estratégica e Integridade na ANM")
            v.addWidget(txt_nome)

            lbl_dica = QLabel("Preencha o nome do curso para habilitar a criação.")
            lbl_dica.setProperty("class", "MutedText")
            v.addWidget(lbl_dica)

            box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
            btn_criar = box.button(QDialogButtonBox.StandardButton.Ok)
            btn_criar.setText("Criar Curso")
            btn_criar.setObjectName("PrimaryButton")
            btn_criar.setEnabled(False)
            box.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
            box.accepted.connect(dlg.accept)
            box.rejected.connect(dlg.reject)
            v.addWidget(box)

            def _ao_digitar_nome(raw: str) -> None:
                limpo_ini = raw.replace("\r", " ").replace("\n", " ").lstrip()
                if limpo_ini != raw:
                    txt_nome.setText(limpo_ini)
                    return
                valido = bool(limpo_ini.strip())
                btn_criar.setEnabled(valido)
                lbl_dica.setText("" if valido else "Preencha o nome do curso para habilitar a criação.")

            txt_nome.textChanged.connect(_ao_digitar_nome)
            txt_nome.setFocus()

            if dlg.exec() != QDialog.DialogCode.Accepted:
                return None
            nome_curso = " ".join(txt_nome.text().split())
        else:
            nome_curso = " ".join(str(nome_predefinido).split())

        if not nome_curso:
            QMessageBox.warning(self, "Nome inválido", "O nome do curso não pode ficar vazio.")
            return None

        try:
            _, cfg = criar_curso(nome_curso, raiz=self.raiz_dados)
            self._carregar_lista_cursos(id_preferido=cfg.id_curso)
            self.log_panel.registrar_log("sucesso", f"Curso criado: {cfg.nome_do_curso} ({cfg.id_curso})")
            return cfg.id_curso
        except Exception as exc:
            QMessageBox.critical(self, "Erro ao criar curso", str(exc))
            return None

    def acao_excluir_curso(self, confirmar: bool = True) -> bool:
        """Exclui o curso atualmente selecionado após confirmação."""
        if self.curso_atual_pasta is None or self.curso_atual_cfg is None:
            return False

        nome = self.curso_atual_cfg.nome_do_curso
        if confirmar:
            resp = QMessageBox.question(
                self,
                "Confirmar exclusão",
                f"Deseja realmente excluir o curso '{nome}' e todos os seus arquivos gerados?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if resp != QMessageBox.StandardButton.Yes:
                return False

        try:
            id_excluido = self.curso_atual_id
            excluir_curso(self.curso_atual_pasta)
            app_cfg_path = obter_caminho_app_config(self.raiz_dados)
            app_cfg = carregar_app_config(app_cfg_path)
            if app_cfg.ultimo_curso_id == id_excluido:
                app_cfg.ultimo_curso_id = ""
                salvar_app_config(app_cfg_path, app_cfg)
            self._limpar_selecao_curso()
            self._carregar_lista_cursos(selecionar_ultimo=False)
            self.log_panel.registrar_log("info", f"Curso excluído: {nome}")
            return True
        except Exception as exc:
            QMessageBox.critical(self, "Erro ao excluir curso", str(exc))
            return False

    def closeEvent(self, event) -> None:
        self._diag_stop_event.set()
        if hasattr(self, "_timer_diagnostico") and self._timer_diagnostico.isActive():
            self._timer_diagnostico.stop()
        if self._worker_diagnostico is not None and self._worker_diagnostico.isRunning():
            self._worker_diagnostico.wait(3000)
        if self._worker_ativo is not None and self._worker_ativo.isRunning():
            resp = QMessageBox.question(
                self,
                "Tarefa em andamento",
                "Há uma operação em andamento. Deseja cancelar e fechar o aplicativo?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if resp != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            self._worker_ativo.solicitar_cancelamento()
            self._worker_ativo.wait(3000)
        self._salvar_tab_config_se_pendente(exibir_alerta_erro=False)
        self._salvar_tab_emails_se_pendente(exibir_alerta_erro=False)
        super().closeEvent(event)
