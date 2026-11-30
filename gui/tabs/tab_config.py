"""
Aba 2: Revisão e edição das variáveis pré-preenchidas do curso,
critérios de aprovação, e-mails ignorados e mensagem do e-mail.
"""

import math
from pathlib import Path
from typing import Dict, List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QDialog,
    QDoubleSpinBox,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from core.config import (
    ConfigValidationError,
    CursoConfig,
    DEFAULT_ASSUNTO_EMAIL,
    DEFAULT_LOCAL_EMISSAO,
    corrigir_data_automatica,
    email_parece_valido,
    normalizar_data_flexivel,
    parse_date,
    validar_curso_config,
)
from core.cursos_repo import (
    listar_participantes_conhecidos_curso,
    salvar_curso,
    sincronizar_encontros_e_autopreencher,
)
from core.emails import criar_corpo_email
from gui.theme import aplicar_estado_validacao_campo
from gui.widgets.date_input import CampoDataWidget
from gui.widgets.email_input import ListaEmailsIgnoradosWidget


class _CorpoEmailAutoEdit(QPlainTextEdit):
    """Editor que expande automaticamente em altura conforme o tamanho do texto."""

    def __init__(self, altura_minima: int = 165, parent=None):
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
        altura = int(math.ceil(altura_blocos + doc_margin + margens.top() + margens.bottom() + 24))
        nova_h = max(self._altura_minima, altura)
        if self.height() != nova_h or self.minimumHeight() != nova_h:
            self.setFixedHeight(nova_h)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self.ajustar_altura()


class TabConfigWidget(QWidget):
    """Aba 2: Formulário estruturado para curso.json com pré-preenchimento automático."""

    curso_atualizado = Signal(object)
    log_solicitado = Signal(str, str)
    avancar_solicitado = Signal()

    def __init__(self, parent=None, raiz_dados: Optional[Path] = None):
        super().__init__(parent)
        self._raiz_dados = raiz_dados
        self._pasta_curso: Optional[Path] = None
        self._cfg: Optional[CursoConfig] = None
        self._valores_carregados: Dict[str, object] = {}
        self._construir_ui()

    def _construir_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(8)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)

        conteudo = QWidget()
        conteudo.setObjectName("ScrollAreaContent")
        layout = QVBoxLayout(conteudo)
        layout.setContentsMargins(6, 6, 8, 6)
        layout.setSpacing(12)

        # Card 1: Dados Gerais e Emissão
        card_gerais = QFrame()
        card_gerais.setProperty("class", "Card")
        gerais_v = QVBoxLayout(card_gerais)
        gerais_v.setContentsMargins(14, 12, 14, 12)
        gerais_v.setSpacing(8)

        topo_g = QHBoxLayout()
        lbl_g = QLabel("Dados Gerais e Emissão do Certificado")
        lbl_g.setProperty("class", "SectionHeader")
        self.btn_recalcular_vars = QPushButton("Recalcular pelos CSVs")
        self.btn_recalcular_vars.clicked.connect(self._ao_recalcular)
        topo_g.addWidget(lbl_g, 1)
        topo_g.addWidget(self.btn_recalcular_vars)
        gerais_v.addLayout(topo_g)

        form_g = QFormLayout()
        form_g.setSpacing(8)

        self.txt_nome_curso = QLineEdit()
        self.spin_carga_horaria = QDoubleSpinBox()
        self.spin_carga_horaria.setRange(0.0, 2000.0)
        self.spin_carga_horaria.setDecimals(2)
        self.spin_carga_horaria.setSingleStep(1.0)
        self.spin_carga_horaria.setSuffix(" h")
        self.spin_carga_horaria.setMinimumWidth(130)

        self.spin_custo_total = QDoubleSpinBox()
        self.spin_custo_total.setRange(0.0, 99999999.99)
        self.spin_custo_total.setDecimals(2)
        self.spin_custo_total.setPrefix("R$ ")
        self.spin_custo_total.setMinimumWidth(145)

        datas_row = QHBoxLayout()
        self.txt_data_inicio = CampoDataWidget("DD/MM/AAAA", permitir_vazio=False)
        self.txt_data_fim = CampoDataWidget("Opcional (1 dia)", permitir_vazio=True)
        self.txt_data_emissao = CampoDataWidget("DD/MM/AAAA", permitir_vazio=False)

        self.txt_data_fim.definir_fallback_data(self.txt_data_inicio.text)
        self.txt_data_fim.definir_data_minima(self.txt_data_inicio.text)
        self.txt_data_emissao.definir_fallback_data(
            lambda: self.txt_data_fim.text().strip() or self.txt_data_inicio.text().strip()
        )
        self.txt_data_inicio.editingFinished.connect(self._ao_finalizar_data_inicio)

        datas_row.addWidget(QLabel("Início:"))
        datas_row.addWidget(self.txt_data_inicio, 1)
        datas_row.addWidget(QLabel("Fim:"))
        datas_row.addWidget(self.txt_data_fim, 1)
        datas_row.addWidget(QLabel("Emissão:"))
        datas_row.addWidget(self.txt_data_emissao, 1)

        self.txt_local_emissao = QLineEdit()

        self.txt_nome_curso.editingFinished.connect(self._ao_finalizar_nome_curso)

        form_g.addRow("Nome oficial do curso:", self.txt_nome_curso)

        linha_ch_custo = QHBoxLayout()
        linha_ch_custo.addWidget(self.spin_carga_horaria)
        linha_ch_custo.addSpacing(14)
        linha_ch_custo.addWidget(QLabel("Custo total do curso:"))
        linha_ch_custo.addWidget(self.spin_custo_total)
        linha_ch_custo.addStretch(1)
        form_g.addRow("Carga horária total:", linha_ch_custo)

        form_g.addRow("Datas (digite ou calendário):", datas_row)
        form_g.addRow("Local de emissão:", self.txt_local_emissao)
        gerais_v.addLayout(form_g)

        self.lbl_validacao_gerais = QLabel("")
        self.lbl_validacao_gerais.setWordWrap(True)
        gerais_v.addWidget(self.lbl_validacao_gerais)

        for sinal_campo in (
            self.txt_nome_curso.textChanged,
            self.spin_carga_horaria.valueChanged,
            self.txt_data_inicio.textChanged,
            self.txt_data_fim.textChanged,
            self.txt_data_emissao.textChanged,
            self.txt_local_emissao.textChanged,
        ):
            sinal_campo.connect(self._atualizar_validacao_campos)

        layout.addWidget(card_gerais)

        # Card 2: Critérios e E-mails Ignorados
        card_criterios = QFrame()
        card_criterios.setProperty("class", "Card")
        crit_v = QVBoxLayout(card_criterios)
        crit_v.setContentsMargins(14, 12, 14, 12)
        crit_v.setSpacing(8)

        lbl_c = QLabel("Critérios de Aprovação e E-mails Ignorados")
        lbl_c.setProperty("class", "SectionHeader")
        crit_v.addWidget(lbl_c)

        criterios_row = QHBoxLayout()
        self.spin_pct_carga = QSpinBox()
        self.spin_pct_carga.setRange(0, 100)
        self.spin_pct_carga.setSuffix("%")
        self.spin_pct_carga.setMinimumWidth(100)

        self.spin_pct_encontros = QSpinBox()
        self.spin_pct_encontros.setRange(0, 100)
        self.spin_pct_encontros.setSuffix("%")
        self.spin_pct_encontros.setMinimumWidth(100)

        self.spin_tempo_min = QSpinBox()
        self.spin_tempo_min.setRange(0, 600)
        self.spin_tempo_min.setSuffix(" min")
        self.spin_tempo_min.setMinimumWidth(115)

        criterios_row.addWidget(QLabel("Carga mínima:"))
        criterios_row.addWidget(self.spin_pct_carga)
        criterios_row.addSpacing(10)
        criterios_row.addWidget(QLabel("Frequência mínima:"))
        criterios_row.addWidget(self.spin_pct_encontros)
        criterios_row.addSpacing(10)
        criterios_row.addWidget(QLabel("Permanência mínima/encontro:"))
        criterios_row.addWidget(self.spin_tempo_min)
        criterios_row.addStretch(1)
        crit_v.addLayout(criterios_row)

        topo_ign = QHBoxLayout()
        lbl_ign = QLabel("E-mails ignorados na apuração (organizadores, instrutores, apoio técnico):")
        lbl_ign.setProperty("class", "MutedText")
        self.lbl_qtd_ignorados = QLabel("0 cadastrado(s)")
        self.lbl_qtd_ignorados.setProperty("class", "MutedText")
        topo_ign.addWidget(lbl_ign, 1)
        topo_ign.addWidget(self.lbl_qtd_ignorados)
        crit_v.addLayout(topo_ign)

        self.txt_ignorar_emails = ListaEmailsIgnoradosWidget()
        self.txt_ignorar_emails.definir_fornecedor_participantes(self._listar_participantes_das_listas)
        self.txt_ignorar_emails.textChanged.connect(self._atualizar_validacao_campos)
        crit_v.addWidget(self.txt_ignorar_emails)
        layout.addWidget(card_criterios)

        # Card 3: Comunicação e E-mail
        card_email = QFrame()
        card_email.setProperty("class", "Card")
        em_v = QVBoxLayout(card_email)
        em_v.setContentsMargins(14, 12, 14, 12)
        em_v.setSpacing(8)

        topo_em = QHBoxLayout()
        lbl_em = QLabel("Assunto e Mensagem do E-mail (Outlook)")
        lbl_em.setProperty("class", "SectionHeader")
        btn_tag_nome = QPushButton("+ Inserir {nome}")
        btn_tag_nome.clicked.connect(lambda: self._inserir_marcador("{nome}"))
        btn_tag_curso = QPushButton("+ Inserir {CURSO}")
        btn_tag_curso.clicked.connect(lambda: self._inserir_marcador("{CURSO}"))
        btn_preview = QPushButton("Pré-visualizar E-mail")
        btn_preview.clicked.connect(self._ao_previsualizar_email)
        topo_em.addWidget(lbl_em, 1)
        topo_em.addWidget(btn_tag_nome)
        topo_em.addWidget(btn_tag_curso)
        topo_em.addWidget(btn_preview)
        em_v.addLayout(topo_em)

        form_em = QFormLayout()
        self.txt_assunto_email = QLineEdit()
        self.txt_corpo_email = _CorpoEmailAutoEdit(altura_minima=165)
        self.txt_corpo_email.textChanged.connect(self._atualizar_validacao_campos)
        form_em.addRow("Assunto:", self.txt_assunto_email)
        form_em.addRow("Corpo:", self.txt_corpo_email)
        em_v.addLayout(form_em)
        layout.addWidget(card_email)

        layout.addStretch(1)
        scroll.setWidget(conteudo)
        root.addWidget(scroll, 1)

        # Rodapé de ações
        rodape = QHBoxLayout()
        rodape.addStretch(1)
        self.btn_salvar = QPushButton("Salvar Configurações")
        self.btn_salvar.setObjectName("PrimaryButton")
        self.btn_salvar.clicked.connect(self.salvar_configuracoes)

        self.btn_avancar = QPushButton("Avançar para Relatório →")
        self.btn_avancar.clicked.connect(self._salvar_e_avancar)

        rodape.addWidget(self.btn_salvar)
        rodape.addWidget(self.btn_avancar)
        root.addLayout(rodape)

    def _listar_participantes_das_listas(self) -> List[Dict[str, object]]:
        return listar_participantes_conhecidos_curso(self._pasta_curso, raiz=self._raiz_dados)

    def carregar_curso(self, pasta_curso: Path, cfg: CursoConfig) -> None:
        self._pasta_curso = pasta_curso
        self._cfg = cfg

        self.txt_nome_curso.setText(cfg.nome_do_curso)
        self.spin_carga_horaria.setValue(float(cfg.carga_horaria or 0.0))
        self.spin_custo_total.setValue(float(cfg.custo_total_em_reais or 0.0))
        self.txt_data_inicio.setText(cfg.data_inicio)
        self.txt_data_fim.setText(cfg.data_fim)
        self.txt_data_emissao.setText(cfg.data_emissao)
        self.txt_local_emissao.setText(cfg.local_emissao or DEFAULT_LOCAL_EMISSAO)

        self.spin_pct_carga.setValue(int(round(float(cfg.percentual_minimo_carga) * 100)))
        self.spin_pct_encontros.setValue(int(round(float(cfg.percentual_minimo_encontros) * 100)))
        self.spin_tempo_min.setValue(int(cfg.tempo_minimo_presenca_minutos))
        self.txt_ignorar_emails.definir_emails(cfg.ignorar_emails, emitir_sinal=False)

        self.txt_assunto_email.setText(cfg.assunto_email or DEFAULT_ASSUNTO_EMAIL)
        self.txt_corpo_email.setPlainText(cfg.corpo_email)

        self._valores_carregados = {
            "carga_horaria": round(float(cfg.carga_horaria or 0.0), 2),
            "data_inicio": cfg.data_inicio.strip(),
            "data_fim": cfg.data_fim.strip(),
            "data_emissao": cfg.data_emissao.strip(),
        }
        self.txt_corpo_email.ajustar_altura()
        self._atualizar_validacao_campos()

    def _atualizar_validacao_campos(self, *_args) -> None:
        """Verifica em tempo real os campos de Dados Gerais e Emissão e destaca pendências."""
        erros: List[str] = []
        avisos: List[str] = []
        tem_encontros = bool(self._cfg and self._cfg.encontros)

        nome = self.txt_nome_curso.text().strip()
        if not nome:
            aplicar_estado_validacao_campo(self.txt_nome_curso, "invalid", "Nome oficial do curso é obrigatório.")
            erros.append("Nome do curso obrigatório")
        else:
            aplicar_estado_validacao_campo(self.txt_nome_curso, "")

        ch = float(self.spin_carga_horaria.value())
        if ch <= 0.0:
            est_ch = "invalid" if tem_encontros else "warning"
            aplicar_estado_validacao_campo(self.spin_carga_horaria, est_ch, "Informe uma carga horária maior que zero.")
            (erros if tem_encontros else avisos).append("Carga horária > 0 h")
        else:
            aplicar_estado_validacao_campo(self.spin_carga_horaria, "")

        dt_ini = None
        s_ini = self.txt_data_inicio.text().strip()
        if not s_ini:
            est_ini = "invalid" if tem_encontros else "warning"
            self.txt_data_inicio.definir_estado_validacao(est_ini, "Informe a data de início (DD/MM/AAAA).")
            (erros if tem_encontros else avisos).append("Data de início")
        else:
            try:
                dt_ini = parse_date(normalizar_data_flexivel(s_ini))
                self.txt_data_inicio.definir_estado_validacao("")
            except Exception:
                self.txt_data_inicio.definir_estado_validacao("invalid", "Data de início inválida. Use DD/MM/AAAA.")
                erros.append("Data de início inválida")

        s_fim = self.txt_data_fim.text().strip()
        if not s_fim:
            self.txt_data_fim.definir_estado_validacao("")
        else:
            try:
                dt_fim = parse_date(normalizar_data_flexivel(s_fim))
                if dt_ini is not None and dt_fim < dt_ini:
                    self.txt_data_fim.definir_estado_validacao(
                        "invalid",
                        f"Data de término ({s_fim}) não pode ser anterior à Data de início ({s_ini}).",
                    )
                    erros.append("Data de término anterior à Data de início")
                else:
                    self.txt_data_fim.definir_estado_validacao("")
            except Exception:
                self.txt_data_fim.definir_estado_validacao("invalid", "Data de término inválida. Use DD/MM/AAAA ou deixe vazio.")
                erros.append("Data de término inválida")

        s_emi = self.txt_data_emissao.text().strip()
        if not s_emi:
            est_emi = "invalid" if tem_encontros else "warning"
            self.txt_data_emissao.definir_estado_validacao(est_emi, "Informe a data de emissão (DD/MM/AAAA).")
            (erros if tem_encontros else avisos).append("Data de emissão")
        else:
            try:
                parse_date(normalizar_data_flexivel(s_emi))
                self.txt_data_emissao.definir_estado_validacao("")
            except Exception:
                self.txt_data_emissao.definir_estado_validacao("invalid", "Data de emissão inválida. Use DD/MM/AAAA.")
                erros.append("Data de emissão inválida")

        if not self.txt_local_emissao.text().strip():
            aplicar_estado_validacao_campo(
                self.txt_local_emissao,
                "warning",
                f"Se ficar em branco, será usado o padrão '{DEFAULT_LOCAL_EMISSAO}'.",
            )
        else:
            aplicar_estado_validacao_campo(self.txt_local_emissao, "")

        if not self.txt_corpo_email.toPlainText().strip():
            aplicar_estado_validacao_campo(self.txt_corpo_email, "invalid", "O corpo do e-mail não pode ficar vazio.")
            erros.append("Corpo do e-mail vazio")
        else:
            aplicar_estado_validacao_campo(self.txt_corpo_email, "")

        emails_ign = self.txt_ignorar_emails.obter_emails()
        self.lbl_qtd_ignorados.setText(f"{len(emails_ign)} cadastrado(s)")
        emails_ruins = [e for e in emails_ign if not email_parece_valido(e)]
        if emails_ruins:
            aplicar_estado_validacao_campo(
                self.txt_ignorar_emails.tabela,
                "warning",
                f"Verifique o formato de e-mail ignorado: {', '.join(emails_ruins[:3])}",
            )
            avisos.append(f"E-mail ignorado incompleto ({emails_ruins[0]})")
        else:
            aplicar_estado_validacao_campo(self.txt_ignorar_emails.tabela, "")

        pode_salvar = not erros and ch > 0.0 and bool(s_ini) and bool(s_emi)
        self.btn_salvar.setEnabled(pode_salvar)
        self.btn_avancar.setEnabled(pode_salvar)

        if erros:
            msg_status = "Corrija: " + " | ".join(erros)
            self.lbl_validacao_gerais.setStyleSheet("color: #C62828; font-size: 9pt; font-weight: 600;")
            self.lbl_validacao_gerais.setText(msg_status)
            self.btn_salvar.setToolTip(msg_status)
            self.btn_avancar.setToolTip(msg_status)
        elif avisos:
            msg_aviso = "Pendente (preenchido ao importar presenças ou manualmente): " + ", ".join(avisos)
            self.lbl_validacao_gerais.setStyleSheet("color: #B45309; font-size: 9pt;")
            self.lbl_validacao_gerais.setText(msg_aviso)
            tip_pend = "Informe carga horária > 0 h e datas válidas (ou importe os CSVs) para salvar." if not pode_salvar else ""
            self.btn_salvar.setToolTip(tip_pend)
            self.btn_avancar.setToolTip(tip_pend)
        else:
            self.lbl_validacao_gerais.setStyleSheet("color: #168821; font-size: 9pt; font-weight: 600;")
            self.lbl_validacao_gerais.setText("✓ Dados gerais e datas válidos.")
            self.btn_salvar.setToolTip("")
            self.btn_avancar.setToolTip("")

    def _ao_finalizar_nome_curso(self) -> None:
        limpo = " ".join(self.txt_nome_curso.text().split())
        if not limpo and self._cfg is not None and self._cfg.nome_do_curso.strip():
            limpo = self._cfg.nome_do_curso.strip()
        if limpo != self.txt_nome_curso.text():
            self.txt_nome_curso.setText(limpo)

    def _ao_finalizar_data_inicio(self) -> None:
        s_ini = self.txt_data_inicio.text().strip()
        s_fim = self.txt_data_fim.text().strip()
        if not s_ini or not s_fim:
            return
        try:
            dt_ini = parse_date(normalizar_data_flexivel(s_ini))
            dt_fim = parse_date(normalizar_data_flexivel(s_fim))
            if dt_fim < dt_ini:
                self.txt_data_fim.setText(dt_ini.strftime("%d/%m/%Y"))
        except Exception:
            pass

    def _inserir_marcador(self, marcador: str) -> None:
        self.txt_corpo_email.insertPlainText(marcador)
        self.txt_corpo_email.setFocus()

    def _ao_previsualizar_email(self) -> None:
        nome_curso = self.txt_nome_curso.text().strip() or "Curso Exemplo"
        assunto = (self.txt_assunto_email.text().strip() or DEFAULT_ASSUNTO_EMAIL)
        assunto_render = assunto.replace("{CURSO}", nome_curso).replace("{nome}", "Maria da Silva")
        corpo_render = criar_corpo_email(
            nome="Maria da Silva",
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

    def _ao_recalcular(self) -> None:
        if self._pasta_curso is None:
            return
        try:
            snap = self._construir_config_do_formulario() if self._cfg is not None else None
            cfg_novo = sincronizar_encontros_e_autopreencher(self._pasta_curso, forcar_recalculo=True)
            if snap is not None and self._aplicar_campos_nao_csv(snap, cfg_novo):
                salvar_curso(self._pasta_curso, cfg_novo)
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit(
                "sucesso",
                "Carga horária, datas e horários recalculados a partir dos CSVs (custo e critérios preservados).",
            )
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao recalcular", str(exc))

    @staticmethod
    def _aplicar_campos_nao_csv(origem: CursoConfig, destino: CursoConfig) -> bool:
        """Preserva no curso recalculado os campos manuais que não vêm dos CSVs (ex.: custo)."""
        alterado = False
        if origem.nome_do_curso.strip() and origem.nome_do_curso != destino.nome_do_curso:
            destino.nome_do_curso = origem.nome_do_curso
            alterado = True
        if abs(float(origem.custo_total_em_reais) - float(destino.custo_total_em_reais or 0.0)) > 1e-6:
            destino.custo_total_em_reais = float(origem.custo_total_em_reais)
            alterado = True
        if origem.local_emissao != destino.local_emissao:
            destino.local_emissao = origem.local_emissao
            alterado = True
        if abs(float(origem.percentual_minimo_carga) - float(destino.percentual_minimo_carga)) > 1e-6:
            destino.percentual_minimo_carga = float(origem.percentual_minimo_carga)
            alterado = True
        if abs(float(origem.percentual_minimo_encontros) - float(destino.percentual_minimo_encontros)) > 1e-6:
            destino.percentual_minimo_encontros = float(origem.percentual_minimo_encontros)
            alterado = True
        if int(origem.tempo_minimo_presenca_minutos) != int(destino.tempo_minimo_presenca_minutos):
            destino.tempo_minimo_presenca_minutos = int(origem.tempo_minimo_presenca_minutos)
            alterado = True
        if list(origem.ignorar_emails) != list(destino.ignorar_emails):
            destino.ignorar_emails = list(origem.ignorar_emails)
            alterado = True
        if origem.assunto_email != destino.assunto_email:
            destino.assunto_email = origem.assunto_email
            alterado = True
        if origem.corpo_email != destino.corpo_email:
            destino.corpo_email = origem.corpo_email
            alterado = True
        return alterado

    def preservar_campos_nao_csv_em(self, destino: CursoConfig) -> bool:
        """Mescla os campos não-CSV atuais do formulário de Aba 2 sobre um CursoConfig externo."""
        if self._cfg is None or self._pasta_curso is None:
            return False
        if self._cfg.id_curso and destino.id_curso and self._cfg.id_curso != destino.id_curso:
            return False
        snap = self._construir_config_do_formulario()
        return self._aplicar_campos_nao_csv(snap, destino)

    @staticmethod
    def _normalizar_data_se_valida(valor: str) -> str:
        limpo = valor.strip()
        if not limpo:
            return ""
        return corrigir_data_automatica(limpo, fallback=limpo)

    def _construir_config_do_formulario(self) -> CursoConfig:
        for spin in (
            self.spin_carga_horaria,
            self.spin_custo_total,
            self.spin_pct_carga,
            self.spin_pct_encontros,
            self.spin_tempo_min,
        ):
            spin.interpretText()

        base = CursoConfig.from_dict(self._cfg.to_dict()) if self._cfg is not None else CursoConfig()

        ch_val = round(float(self.spin_carga_horaria.value()), 2)
        d_ini = self._normalizar_data_se_valida(self.txt_data_inicio.text())
        d_fim = self._normalizar_data_se_valida(self.txt_data_fim.text())
        d_emi = self._normalizar_data_se_valida(self.txt_data_emissao.text())

        editados = set(base.campos_editados_manualmente)
        if abs(ch_val - float(self._valores_carregados.get("carga_horaria", 0.0))) > 1e-6:
            editados.add("carga_horaria")
        if d_ini != self._valores_carregados.get("data_inicio", ""):
            editados.add("data_inicio")
        if d_fim != self._valores_carregados.get("data_fim", ""):
            editados.add("data_fim")
        if d_emi != self._valores_carregados.get("data_emissao", ""):
            editados.add("data_emissao")

        base.nome_do_curso = self.txt_nome_curso.text().strip()
        base.carga_horaria = int(ch_val) if ch_val.is_integer() else ch_val
        base.custo_total_em_reais = round(float(self.spin_custo_total.value()), 2)
        base.data_inicio = d_ini
        base.data_fim = d_fim
        base.data_emissao = d_emi
        base.local_emissao = self.txt_local_emissao.text().strip() or DEFAULT_LOCAL_EMISSAO
        base.percentual_minimo_carga = round(self.spin_pct_carga.value() / 100.0, 4)
        base.percentual_minimo_encontros = round(self.spin_pct_encontros.value() / 100.0, 4)
        base.tempo_minimo_presenca_minutos = int(self.spin_tempo_min.value())
        base.ignorar_emails = self.txt_ignorar_emails.obter_emails()
        base.assunto_email = self.txt_assunto_email.text().strip() or DEFAULT_ASSUNTO_EMAIL
        base.corpo_email = self.txt_corpo_email.toPlainText()
        base.campos_editados_manualmente = sorted(editados)
        return base

    def tem_alteracoes_nao_salvas(self) -> bool:
        """Retorna True se o formulário difere do último CursoConfig carregado/salvo."""
        if self._cfg is None or self._pasta_curso is None:
            return False
        atual = self._construir_config_do_formulario()
        ref = self._cfg
        return any([
            atual.nome_do_curso != ref.nome_do_curso,
            abs(float(atual.carga_horaria) - float(ref.carga_horaria or 0.0)) > 1e-6,
            abs(float(atual.custo_total_em_reais) - float(ref.custo_total_em_reais or 0.0)) > 1e-6,
            atual.data_inicio != ref.data_inicio,
            atual.data_fim != ref.data_fim,
            atual.data_emissao != ref.data_emissao,
            atual.local_emissao != (ref.local_emissao or DEFAULT_LOCAL_EMISSAO),
            abs(float(atual.percentual_minimo_carga) - float(ref.percentual_minimo_carga)) > 1e-6,
            abs(float(atual.percentual_minimo_encontros) - float(ref.percentual_minimo_encontros)) > 1e-6,
            int(atual.tempo_minimo_presenca_minutos) != int(ref.tempo_minimo_presenca_minutos),
            atual.ignorar_emails != list(ref.ignorar_emails),
            atual.assunto_email != (ref.assunto_email or DEFAULT_ASSUNTO_EMAIL),
            atual.corpo_email != ref.corpo_email,
        ])

    def salvar_configuracoes(self, exibir_alerta_erro: bool = True) -> bool:
        """Valida o formulário atual e grava em curso.json."""
        if self._pasta_curso is None or self._cfg is None:
            return False

        candidato = self._construir_config_do_formulario()
        try:
            validar_curso_config(candidato)
        except ConfigValidationError as exc:
            if exibir_alerta_erro:
                QMessageBox.warning(self, "Configurações inválidas", "\n".join(exc.errors))
            return False

        salvar_curso(self._pasta_curso, candidato)
        self.carregar_curso(self._pasta_curso, candidato)
        self.curso_atualizado.emit(candidato)
        self.log_solicitado.emit("sucesso", f"Configurações do curso '{candidato.nome_do_curso}' salvas.")
        return True

    def _salvar_e_avancar(self) -> None:
        if self.salvar_configuracoes():
            self.avancar_solicitado.emit()
