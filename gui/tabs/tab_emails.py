"""
Aba 5: Edição de assunto e mensagem do e-mail, conferência por rascunho no
Microsoft Outlook e disparo em massa com tabela de status e log de envio.
"""

from pathlib import Path
from typing import Any, Dict, List, Optional

import pandas as pd
from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtWidgets import (
    QDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from core.app_paths import obter_pasta_saida_curso
from core.caminhos import existe_com_fallback
from core.certificados import carregar_relatorio_presenca, filtrar_aptos
from core.config import (
    ConfigValidationError,
    CursoConfig,
    DEFAULT_ASSUNTO_EMAIL,
    carregar_curso_json,
    email_parece_valido,
    obter_configuracao,
)
from core.cursos_repo import salvar_curso
from core.emails import (
    criar_corpo_email,
    enviar_email_teste,
    enviar_todos_emails,
    localizar_certificado_pdf,
)
from core.diagnostico import RelatorioDiagnosticoAmbiente
from core.validator import listar_arquivos_validos
from gui.file_actions import abrir_no_sistema, localizar_primeiro_arquivo, salvar_copia_como
from gui.widgets.controls import (
    ComboBoxSemScroll,
    ControladorBotaoSalvar,
    aplicar_estado_validacao_campo,
)
from gui.widgets.diagnostico_dialog import BannerDiagnosticoWidget
from gui.widgets.email_input import CampoEmailLineEdit
from gui.workers import BaseTaskWorker


from gui.tabs.painel_envio_emails import (
    _CorpoEmailAutoEdit,
    _DialogEnvioExpandido,
    _PainelTabelaEnvio,
)


class TabEmailsWidget(QWidget):
    """Aba 5: Assunto/mensagem, teste de rascunho e disparo em lote via Microsoft Outlook."""

    curso_atualizado = Signal(object)
    log_solicitado = Signal(str, str)
    solicitar_teste_ambiente = Signal(bool)
    solicitar_diagnostico_ambiente = Signal()

    def __init__(self, executar_worker_fn, parent=None):
        super().__init__(parent)
        self._executar_worker = executar_worker_fn
        self._pasta_curso: Optional[Path] = None
        self._cfg: Optional[CursoConfig] = None
        self._df_aptos: pd.DataFrame = pd.DataFrame()
        self._ultimo_log: Optional[Path] = None
        self._carregando_email = False
        self._pode_testar_dest = False
        self._pode_enviar_lote = False
        self._dlg_expandido: Optional[_DialogEnvioExpandido] = None
        self._construir_ui()

    def _construir_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(8)

        self.banner_diagnostico = BannerDiagnosticoWidget(self, ocultar_quando_ok=True)
        self.banner_diagnostico.solicitar_acao.connect(self.solicitar_teste_ambiente.emit)
        self.banner_diagnostico.solicitar_detalhes.connect(self.solicitar_diagnostico_ambiente.emit)
        root.addWidget(self.banner_diagnostico)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setFrameShape(QFrame.Shape.NoFrame)

        conteudo = QWidget()
        conteudo.setObjectName("ScrollAreaContent")
        layout = QVBoxLayout(conteudo)
        layout.setContentsMargins(2, 2, 8, 4)
        layout.setSpacing(8)

        # Card 1: Assunto e Mensagem do E-mail (antes da Conferência Prévia)
        self.card_email = QFrame()
        self.card_email.setProperty("class", "Card")
        em_v = QVBoxLayout(self.card_email)
        em_v.setContentsMargins(14, 9, 14, 9)
        em_v.setSpacing(6)

        topo_em = QHBoxLayout()
        topo_em.setSpacing(6)
        lbl_em = QLabel("1. Assunto e Mensagem do E-mail (Outlook)")
        lbl_em.setProperty("class", "SectionHeader")

        lbl_tags = QLabel("Inserir no texto:")
        lbl_tags.setProperty("class", "MutedText")

        btn_tag_nome = QPushButton("+ {nome}")
        btn_tag_nome.setObjectName("TagChipButton")
        btn_tag_nome.setToolTip("Inserir marcador do nome do participante no corpo")
        btn_tag_nome.clicked.connect(lambda: self._inserir_marcador("{nome}"))

        btn_tag_curso = QPushButton("+ {CURSO}")
        btn_tag_curso.setObjectName("TagChipButton")
        btn_tag_curso.setToolTip("Inserir marcador do nome oficial do curso no corpo")
        btn_tag_curso.clicked.connect(lambda: self._inserir_marcador("{CURSO}"))

        topo_em.addWidget(lbl_em, 1)
        topo_em.addWidget(lbl_tags)
        topo_em.addWidget(btn_tag_nome)
        topo_em.addWidget(btn_tag_curso)
        em_v.addLayout(topo_em)

        form_em = QFormLayout()
        form_em.setSpacing(6)
        self.txt_assunto_email = QLineEdit()
        self.txt_assunto_email.textChanged.connect(self._ao_editar_mensagem_email)
        self.txt_corpo_email = _CorpoEmailAutoEdit(altura_minima=115)
        self.txt_corpo_email.textChanged.connect(self._ao_editar_mensagem_email)
        form_em.addRow("Assunto:", self.txt_assunto_email)
        form_em.addRow("Corpo:", self.txt_corpo_email)
        em_v.addLayout(form_em)

        rodape_em = QHBoxLayout()
        rodape_em.setSpacing(8)
        self.lbl_validacao_email = QLabel("")
        self.lbl_validacao_email.setWordWrap(True)
        self.lbl_validacao_email.setVisible(False)

        btn_preview = QPushButton("Pré-visualizar E-mail")
        btn_preview.clicked.connect(self._ao_previsualizar_email)
        self.lbl_feedback_salvar = QLabel("")
        self.btn_salvar_email = QPushButton("Salvar Mensagem")
        self.btn_salvar_email.setObjectName("SuccessOutlineButton")
        self.btn_salvar_email.clicked.connect(lambda: self.salvar_mensagem_email(exibir_alerta_erro=True))
        self._ctrl_salvar_email = ControladorBotaoSalvar(
            self.btn_salvar_email,
            self.lbl_feedback_salvar,
            texto_base="Salvar Mensagem",
            texto_salvo="✓ Salvo!",
        )

        rodape_em.addWidget(self.lbl_validacao_email)
        rodape_em.addStretch(1)
        rodape_em.addWidget(self.lbl_feedback_salvar)
        rodape_em.addWidget(btn_preview)
        rodape_em.addWidget(self.btn_salvar_email)
        em_v.addLayout(rodape_em)

        layout.addWidget(self.card_email)

        # Card 2: Conferência prévia no Outlook
        self.card_teste = QFrame()
        self.card_teste.setProperty("class", "Card")
        tst_v = QVBoxLayout(self.card_teste)
        tst_v.setContentsMargins(14, 9, 14, 9)
        tst_v.setSpacing(6)

        lbl_tst = QLabel("2. Conferência Prévia (Abrir Rascunho no Outlook)")
        lbl_tst.setProperty("class", "SectionHeader")
        tst_v.addWidget(lbl_tst)

        linha_tst = QHBoxLayout()
        linha_tst.setSpacing(8)
        self.cmb_participante_teste = ComboBoxSemScroll()
        self.cmb_participante_teste.setMinimumWidth(280)
        self.cmb_participante_teste.currentIndexChanged.connect(self._atualizar_estado_teste)

        self.txt_email_manual = CampoEmailLineEdit(placeholder="E-mail alternativo (opcional)")
        self.txt_email_manual.setMinimumWidth(165)
        self.txt_email_manual.textChanged.connect(lambda _t: self._atualizar_estado_teste(finalizado=False))
        self.txt_email_manual.editingFinished.connect(lambda: self._atualizar_estado_teste(finalizado=True))

        self.btn_teste_outlook = QPushButton("Abrir Rascunho de Teste no Outlook")
        self.btn_teste_outlook.clicked.connect(self.acao_teste_outlook)

        linha_tst.addWidget(self.cmb_participante_teste, 3)
        linha_tst.addWidget(self.txt_email_manual, 2)
        linha_tst.addWidget(self.btn_teste_outlook)
        tst_v.addLayout(linha_tst)

        self.lbl_aviso_email_teste = QLabel("")
        self.lbl_aviso_email_teste.setProperty("class", "MutedText")
        self.lbl_aviso_email_teste.setWordWrap(True)
        self.lbl_aviso_email_teste.setVisible(False)
        tst_v.addWidget(self.lbl_aviso_email_teste)
        layout.addWidget(self.card_teste)

        # Card 3: Disparo em massa e auditoria pré-envio
        self.card_envio = QFrame()
        self.card_envio.setProperty("class", "Card")
        env_v = QVBoxLayout(self.card_envio)
        env_v.setContentsMargins(14, 9, 14, 9)
        env_v.setSpacing(6)

        self.painel_envio = _PainelTabelaEnvio(permitir_expandir=True)
        self.painel_envio.enviar_solicitado.connect(self.acao_enviar_todos)
        self.painel_envio.expandir_solicitado.connect(self._ao_expandir_visualizacao)

        self.lbl_contagem_envio = self.painel_envio.lbl_contagem
        self.btn_expandir = self.painel_envio.btn_expandir
        self.btn_enviar_todos = self.painel_envio.btn_enviar_todos
        self.txt_busca_envio = self.painel_envio.txt_busca
        self.cmb_filtro_envio = self.painel_envio.cmb_filtro
        self.lbl_auditoria_envio = self.painel_envio.lbl_auditoria_envio
        self.tabela_envio = self.painel_envio.tabela_envio
        env_v.addWidget(self.painel_envio, 1)

        rodape_log = QHBoxLayout()
        self.lbl_log = QLabel("Nenhum log de envio registrado.")
        self.lbl_log.setProperty("class", "MutedText")
        self.btn_abrir_log = QPushButton("Abrir Último Log (.xlsx)")
        self.btn_abrir_log.clicked.connect(self._ao_abrir_log)
        self.btn_salvar_log = QPushButton("Salvar Log em...")
        self.btn_salvar_log.clicked.connect(self._ao_salvar_log)
        rodape_log.addWidget(self.lbl_log, 1)
        rodape_log.addWidget(self.btn_abrir_log)
        rodape_log.addWidget(self.btn_salvar_log)
        env_v.addLayout(rodape_log)

        layout.addWidget(self.card_envio, 1)

        self.scroll_area.setWidget(conteudo)
        root.addWidget(self.scroll_area, 1)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self.txt_corpo_email.ajustar_altura()
        QTimer.singleShot(0, self.txt_corpo_email.ajustar_altura)

    def carregar_curso(self, pasta_curso: Path, cfg: CursoConfig) -> None:
        trocou_curso = pasta_curso != self._pasta_curso
        self._pasta_curso = pasta_curso
        self._cfg = cfg
        self._carregando_email = True
        try:
            self.txt_assunto_email.blockSignals(True)
            self.txt_corpo_email.blockSignals(True)
            self.txt_assunto_email.setText(cfg.assunto_email or DEFAULT_ASSUNTO_EMAIL)
            self.txt_corpo_email.setPlainText(cfg.corpo_email)
        finally:
            self.txt_assunto_email.blockSignals(False)
            self.txt_corpo_email.blockSignals(False)
            self._carregando_email = False
        if trocou_curso:
            self._ctrl_salvar_email.resetar()
        self.txt_corpo_email.ajustar_altura()
        self.painel_envio.limpar_registros()
        self.atualizar_dados()

    def _inserir_marcador(self, marcador: str) -> None:
        self.txt_corpo_email.insertPlainText(marcador)
        self.txt_corpo_email.setFocus()

    def _ao_previsualizar_email(self) -> None:
        nome_curso = (self._cfg.nome_do_curso.strip() if self._cfg is not None else "") or "Curso Exemplo"
        dados_sel = self.cmb_participante_teste.currentData() or {}
        nome_exemplo = str(dados_sel.get("nome", "") or "").strip() or "Maria da Silva"
        assunto = self.txt_assunto_email.text().strip() or DEFAULT_ASSUNTO_EMAIL
        assunto_render = assunto.replace("{CURSO}", nome_curso).replace("{nome}", nome_exemplo)
        corpo_render = criar_corpo_email(
            nome=nome_exemplo,
            template_corpo=self.txt_corpo_email.toPlainText(),
            nome_curso=nome_curso,
        )

        dlg = QDialog(self)
        dlg.setWindowTitle("Pré-visualização do E-mail")
        dlg.resize(560, 360)
        v = QVBoxLayout(dlg)
        lbl_ass = QLabel(f"Assunto: {assunto_render}")
        lbl_ass.setStyleSheet("font-weight: 700; color: #071D41;")
        lbl_ass.setWordWrap(True)
        txt = QPlainTextEdit(corpo_render)
        txt.setReadOnly(True)
        btn_ok = QPushButton("Fechar")
        btn_ok.clicked.connect(dlg.accept)
        v.addWidget(lbl_ass)
        v.addWidget(txt, 1)
        v.addWidget(btn_ok, 0, Qt.AlignmentFlag.AlignRight)
        dlg.exec()

    def _ao_editar_mensagem_email(self) -> None:
        if self._carregando_email:
            return
        self._atualizar_estado_mensagem()

    def _atualizar_estado_mensagem(self) -> None:
        corpo_valido = bool(self.txt_corpo_email.toPlainText().strip())
        if not corpo_valido:
            aplicar_estado_validacao_campo(self.txt_corpo_email, "invalid", "O corpo do e-mail não pode ficar vazio.")
            self.lbl_validacao_email.setStyleSheet("color: #C62828; font-size: 9pt; font-weight: 600;")
            self.lbl_validacao_email.setText("O corpo do e-mail não pode ficar vazio.")
            self.lbl_validacao_email.setVisible(True)
        else:
            aplicar_estado_validacao_campo(self.txt_corpo_email, "")
            self.lbl_validacao_email.setText("")
            self.lbl_validacao_email.setVisible(False)

        pode_salvar = self._pasta_curso is not None and corpo_valido
        self._ctrl_salvar_email.definir_alterado(self.tem_alteracoes_nao_salvas(), habilitado=pode_salvar)
        self.btn_salvar_email.setToolTip("" if corpo_valido else "Preencha o corpo do e-mail para salvar.")
        self._atualizar_habilitacao_botoes_envio()

    def _atualizar_habilitacao_botoes_envio(self) -> None:
        corpo_valido = bool(self.txt_corpo_email.toPlainText().strip())
        pode_enviar = self._pode_enviar_lote and corpo_valido
        self.btn_teste_outlook.setEnabled(self._pode_testar_dest and corpo_valido)
        self.btn_enviar_todos.setEnabled(pode_enviar)
        if not corpo_valido:
            msg_tip = "Preencha o corpo do e-mail na seção 1 antes de testar ou enviar."
            self.btn_teste_outlook.setToolTip(msg_tip)
            self.btn_enviar_todos.setToolTip(msg_tip)
        else:
            self.btn_teste_outlook.setToolTip("")
            self.btn_enviar_todos.setToolTip("")

        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.definir_habilitacao_envio(pode_enviar, self.btn_enviar_todos.toolTip())

    def tem_alteracoes_nao_salvas(self) -> bool:
        """Retorna True se assunto ou corpo de e-mail diferem do último CursoConfig carregado/salvo."""
        if self._cfg is None or self._pasta_curso is None:
            return False
        assunto_atual = self.txt_assunto_email.text().strip() or DEFAULT_ASSUNTO_EMAIL
        assunto_ref = self._cfg.assunto_email or DEFAULT_ASSUNTO_EMAIL
        return (
            assunto_atual != assunto_ref
            or self.txt_corpo_email.toPlainText() != self._cfg.corpo_email
        )

    def preservar_campos_email_em(self, destino: CursoConfig) -> bool:
        """Mescla alterações não salvas de assunto/corpo sobre um CursoConfig externo."""
        if self._cfg is None or self._pasta_curso is None:
            return False
        if self._cfg.id_curso and destino.id_curso and self._cfg.id_curso != destino.id_curso:
            return False
        assunto = self.txt_assunto_email.text().strip() or DEFAULT_ASSUNTO_EMAIL
        corpo = self.txt_corpo_email.toPlainText()
        alterado = False
        if assunto != destino.assunto_email:
            destino.assunto_email = assunto
            alterado = True
        if corpo != destino.corpo_email:
            destino.corpo_email = corpo
            alterado = True
        return alterado

    def salvar_mensagem_email(self, exibir_alerta_erro: bool = True) -> bool:
        """Valida e persiste assunto e corpo do e-mail em curso.json."""
        if self._pasta_curso is None or self._cfg is None:
            return False

        corpo = self.txt_corpo_email.toPlainText()
        if not corpo.strip():
            self._atualizar_estado_mensagem()
            if exibir_alerta_erro:
                QMessageBox.warning(self, "Mensagem inválida", "O corpo do e-mail não pode ficar vazio.")
            return False

        assunto = self.txt_assunto_email.text().strip() or DEFAULT_ASSUNTO_EMAIL
        arq_json = self._pasta_curso / "curso.json"
        if existe_com_fallback(arq_json):
            candidato = carregar_curso_json(arq_json)
        else:
            candidato = CursoConfig.from_dict(self._cfg.to_dict())

        candidato.assunto_email = assunto
        candidato.corpo_email = corpo
        salvar_curso(self._pasta_curso, candidato)
        self._cfg = candidato

        if self.txt_assunto_email.text().strip() != assunto:
            self._carregando_email = True
            try:
                self.txt_assunto_email.setText(assunto)
            finally:
                self._carregando_email = False

        self._atualizar_estado_mensagem()
        self._ctrl_salvar_email.marcar_salvo()
        self.curso_atualizado.emit(candidato)
        self.log_solicitado.emit("sucesso", "Assunto e mensagem do e-mail salvos.")
        return True

    def atualizar_dados(self, preservar_tabela_envio: bool = False) -> None:
        if self._pasta_curso is None:
            self._pode_testar_dest = False
            self._pode_enviar_lote = False
            self._atualizar_estado_mensagem()
            return

        pasta_saida = obter_pasta_saida_curso(self._pasta_curso)
        pasta_pdf = pasta_saida / "certificados_pdf"
        pasta_logs = pasta_saida / "logs"

        caminho_rel = localizar_primeiro_arquivo(pasta_saida / "relatorio_presencas", (".xlsx",))
        self.cmb_participante_teste.clear()

        if caminho_rel is None:
            self._df_aptos = pd.DataFrame()
            if not preservar_tabela_envio:
                self.painel_envio.limpar_registros("Relatório de presença não encontrado.")
            else:
                self.lbl_auditoria_envio.setText("Relatório de presença não encontrado.")
            self._pode_enviar_lote = False
        else:
            try:
                df_rel = carregar_relatorio_presenca(caminho_rel)
                self._df_aptos, _ = filtrar_aptos(df_rel)
            except Exception as exc:
                self._df_aptos = pd.DataFrame()
                self.lbl_auditoria_envio.setText(f"Erro ao ler relatório: {exc}")

            prontos = 0
            sem_email = 0
            sem_pdf = 0
            registros_prev: List[Dict[str, Any]] = []

            for idx, (_, row_s) in enumerate(self._df_aptos.iterrows()):
                nome = str(row_s.get("Nome", "")).strip()
                email = str(row_s.get("Email", "")).strip() if pd.notna(row_s.get("Email")) else ""
                pdf = localizar_certificado_pdf(pasta_pdf, nome)
                tem_pdf = existe_com_fallback(pdf)

                if not email:
                    sem_email += 1
                    reg_prev = {"Nome": nome, "Email": "—", "Status": "SEM E-MAIL", "Erro": "Cadastre o e-mail na lista para enviar"}
                elif not tem_pdf:
                    sem_pdf += 1
                    reg_prev = {"Nome": nome, "Email": email, "Status": "SEM PDF", "Erro": "Gere o certificado PDF na Aba 4"}
                else:
                    prontos += 1
                    reg_prev = {"Nome": nome, "Email": email, "Status": "PRONTO", "Erro": f"Anexo pronto: {pdf.name}"}

                self.cmb_participante_teste.addItem(
                    f"{nome} ({email or 'sem e-mail'})",
                    userData={"idx": idx, "nome": nome, "email": email},
                )
                registros_prev.append(reg_prev)

            total = len(self._df_aptos)
            texto_aud = (
                f"Aptos: {total}  |  Prontos para envio: {prontos}  |  "
                f"Sem e-mail: {sem_email}  |  Sem PDF gerado: {sem_pdf}"
            )
            if preservar_tabela_envio:
                self.lbl_auditoria_envio.setText(texto_aud)
            else:
                self.painel_envio.definir_registros(registros_prev, texto_auditoria=texto_aud)
            self._pode_enviar_lote = total > 0 and prontos > 0

        self._atualizar_estado_teste(finalizado=False)
        self._atualizar_estado_mensagem()

        logs_envio = sorted(
            [f for f in listar_arquivos_validos(pasta_logs, (".xlsx",)) if f.name.startswith("log_envio_")],
            reverse=True,
        )
        self._ultimo_log = logs_envio[0] if logs_envio else None
        self.btn_abrir_log.setEnabled(self._ultimo_log is not None)
        self.btn_salvar_log.setEnabled(self._ultimo_log is not None)
        self.lbl_log.setText(
            f"Último log: {self._ultimo_log.name}" if self._ultimo_log else "Nenhum log de envio registrado."
        )
        self._sincronizar_dialog_expandido()

    def _sincronizar_dialog_expandido(self) -> None:
        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.atualizar_conteudo(
                resumo_texto=self.lbl_log.text(),
                registros=self.painel_envio._registros,
                texto_auditoria=self.lbl_auditoria_envio.text(),
                pode_enviar=self.btn_enviar_todos.isEnabled(),
                tooltip=self.btn_enviar_todos.toolTip(),
            )

    def _ao_expandir_visualizacao(self) -> None:
        if not self.painel_envio._registros:
            return
        dlg = _DialogEnvioExpandido(
            resumo_texto=self.lbl_log.text(),
            registros=self.painel_envio._registros,
            texto_auditoria=self.lbl_auditoria_envio.text(),
            pode_enviar=self.btn_enviar_todos.isEnabled(),
            tooltip_enviar=self.btn_enviar_todos.toolTip(),
            estado_inicial=self.painel_envio.obter_estado(),
            parent=self,
        )
        dlg.painel.enviar_solicitado.connect(lambda: self.acao_enviar_todos(parent_widget=dlg))
        self._dlg_expandido = dlg
        dlg.showMaximized()
        try:
            dlg.exec()
        finally:
            if shiboken6.isValid(dlg):
                self.painel_envio.aplicar_estado(dlg.painel.obter_estado())
            self._dlg_expandido = None

    def _atualizar_estado_teste(self, *_args, finalizado: bool = False) -> None:
        if self._df_aptos.empty or self.cmb_participante_teste.count() == 0:
            aplicar_estado_validacao_campo(self.txt_email_manual, "")
            self.lbl_aviso_email_teste.setText("")
            self.lbl_aviso_email_teste.setVisible(False)
            self._pode_testar_dest = False
            self._atualizar_habilitacao_botoes_envio()
            return

        manual = self.txt_email_manual.text().strip()
        dados_sel = self.cmb_participante_teste.currentData() or {}
        email_sel = str(dados_sel.get("email", "") or "").strip()

        if manual:
            if email_parece_valido(manual):
                aplicar_estado_validacao_campo(self.txt_email_manual, "")
                self.lbl_aviso_email_teste.setText("")
                self.lbl_aviso_email_teste.setVisible(False)
                self._pode_testar_dest = True
            else:
                estado = "invalid" if finalizado else "warning"
                msg = "Digite um e-mail completo no padrão nome@dominio.com (ou deixe o campo em branco)."
                aplicar_estado_validacao_campo(self.txt_email_manual, estado, msg)
                self.lbl_aviso_email_teste.setStyleSheet("color: #C62828; font-size: 9pt;" if finalizado else "color: #B45309; font-size: 9pt;")
                self.lbl_aviso_email_teste.setText(msg)
                self.lbl_aviso_email_teste.setVisible(True)
                self._pode_testar_dest = False
        else:
            aplicar_estado_validacao_campo(self.txt_email_manual, "")
            if not email_sel:
                self.lbl_aviso_email_teste.setStyleSheet("color: #B45309; font-size: 9pt;")
                self.lbl_aviso_email_teste.setText(
                    "Participante selecionado não possui e-mail cadastrado; preencha o campo alternativo acima para testar."
                )
                self.lbl_aviso_email_teste.setVisible(True)
                self._pode_testar_dest = False
            else:
                self.lbl_aviso_email_teste.setText("")
                self.lbl_aviso_email_teste.setVisible(False)
                self._pode_testar_dest = True
        self._atualizar_habilitacao_botoes_envio()

    def _adicionar_linha_status(self, reg: Dict[str, Any], ajustar_colunas: bool = True) -> None:
        self.painel_envio.adicionar_registro(reg, ajustar_colunas=ajustar_colunas)
        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.painel.adicionar_registro(reg, ajustar_colunas=ajustar_colunas)

    def atualizar_diagnostico(self, relatorio: Optional[RelatorioDiagnosticoAmbiente]) -> None:
        if relatorio is None:
            self.banner_diagnostico.atualizar_de_itens([], rotulo_padrao_ok="Testar Conexão Outlook")
            return
        itens = [it for it in (relatorio.obter("outlook"), relatorio.obter("conta_outlook")) if it is not None]
        self.banner_diagnostico.atualizar_de_itens(itens, rotulo_padrao_ok="Testar Conexão Outlook")

    def _preparar_config_para_envio(self, parent_widget: Optional[QWidget] = None) -> Optional[Dict[str, Any]]:
        if self.tem_alteracoes_nao_salvas() or not self.txt_corpo_email.toPlainText().strip():
            if not self.salvar_mensagem_email(exibir_alerta_erro=True):
                return None
        try:
            return obter_configuracao(self._pasta_curso)
        except ConfigValidationError as exc:
            QMessageBox.warning(parent_widget or self, "Configurações inválidas", "\n".join(exc.errors))
            return None

    def acao_teste_outlook(self) -> None:
        if self._pasta_curso is None or self._df_aptos.empty:
            return
        dados_sel = self.cmb_participante_teste.currentData()
        if not dados_sel:
            return

        nome = dados_sel["nome"]
        email_dest = self.txt_email_manual.text().strip() or dados_sel["email"]
        if not email_dest:
            QMessageBox.warning(self, "E-mail ausente", "Selecione um participante com e-mail ou informe um endereço no campo de teste.")
            return

        pasta_pdf = obter_pasta_saida_curso(self._pasta_curso) / "certificados_pdf"
        caminho_pdf = localizar_certificado_pdf(pasta_pdf, nome)
        if not existe_com_fallback(caminho_pdf):
            QMessageBox.warning(self, "PDF não encontrado", f"Gere o certificado de '{nome}' antes de testar o envio.")
            return

        config = self._preparar_config_para_envio()
        if config is None:
            return

        worker = BaseTaskWorker(
            enviar_email_teste,
            kwargs={
                "caminho_pdf": caminho_pdf,
                "nome": nome,
                "email_destinatario": email_dest,
                "config": config,
                "abrir_no_outlook": True,
            },
            usar_com=True,
            suporta_cancelamento=False,
            suporta_progresso=False,
            suporta_log=True,
        )

        self._executar_worker(
            worker,
            titulo_inicio=f"Abrindo rascunho de teste no Outlook para {nome}...",
            titulo_fim="Rascunho exibido no Microsoft Outlook!",
            cancelavel=False,
        )

    def acao_enviar_todos(self, parent_widget: Optional[QWidget] = None) -> None:
        if isinstance(parent_widget, bool) or parent_widget is None:
            parent_ref: QWidget = self
        else:
            parent_ref = parent_widget

        if self._pasta_curso is None or self._df_aptos.empty:
            return

        config = self._preparar_config_para_envio(parent_widget=parent_ref)
        if config is None:
            return

        total = len(self._df_aptos)
        resp = QMessageBox.question(
            parent_ref,
            "Confirmar envio em massa",
            f"Serão disparados e-mails individuais pelo Microsoft Outlook para até {total} participante(s) apto(s).\n\n"
            "Deseja iniciar o envio definitivo agora?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if resp != QMessageBox.StandardButton.Yes:
            return

        self.painel_envio.limpar_registros()
        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.painel.limpar_registros()
        pasta_saida = obter_pasta_saida_curso(self._pasta_curso)

        worker = BaseTaskWorker(
            enviar_todos_emails,
            kwargs={
                "df_aptos": self._df_aptos,
                "pasta_pdf": pasta_saida / "certificados_pdf",
                "pasta_logs": pasta_saida / "logs",
                "config": config,
            },
            usar_com=True,
            suporta_cancelamento=True,
            suporta_progresso=True,
            suporta_log=True,
            suporta_item_status=True,
        )
        worker.item_status_emitido.connect(self._adicionar_linha_status)

        def _fim_envio(_df_envio):
            self.atualizar_dados(preservar_tabela_envio=True)

        self._executar_worker(
            worker,
            titulo_inicio=f"Enviando certificados via Outlook para {total} participante(s)...",
            titulo_fim="Disparo de e-mails concluído!",
            cancelavel=True,
            ao_concluir=_fim_envio,
        )

    def _ao_abrir_log(self) -> None:
        if self._ultimo_log is not None:
            abrir_no_sistema(self, self._ultimo_log)

    def _ao_salvar_log(self) -> None:
        if self._ultimo_log is not None:
            salvar_copia_como(self, self._ultimo_log, "Planilha Excel (*.xlsx)")
