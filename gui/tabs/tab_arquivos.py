"""
Aba 1: Importação de arquivos de entrada (arrastar-e-soltar) e configuração
individual de Horário de Início e Horário de Fim por lista de presença.
"""

from pathlib import Path
from typing import List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QStyledItemDelegate,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.app_paths import obter_pasta_entrada_curso
from core.config import (
    CursoConfig,
    corrigir_horario_automatico,
    corrigir_intervalo_horarios,
    parse_time,
)
from core.cursos_repo import (
    aplicar_horario_para_todos_encontros,
    atualizar_horario_encontro,
    importar_convidados,
    importar_listas_presenca,
    remover_convidados,
    remover_lista_presenca,
    sincronizar_encontros_e_autopreencher,
)
from core.presenca import segundos_em_formato_hh_mm_ss
from core.validator import listar_arquivos_validos
from gui.theme import ajustar_colunas_tabela
from gui.widgets.drop_zone import DropZoneWidget
from gui.widgets.time_input import CampoHorarioLineEdit


class _HorarioItemDelegate(QStyledItemDelegate):
    """Impede caracteres inválidos nas células de horário e ajusta para HH:MM."""

    def createEditor(self, parent, option, index):
        return CampoHorarioLineEdit(
            placeholder="HH:MM",
            permitir_vazio=True,
            alinhamento=Qt.AlignmentFlag.AlignCenter,
            parent=parent,
        )

    def setEditorData(self, editor, index):
        val = str(index.data(Qt.ItemDataRole.EditRole) or "").strip()
        if isinstance(editor, CampoHorarioLineEdit):
            editor.setText(val)
            editor.registrar_valor_valido(val)

    def setModelData(self, editor, model, index):
        anterior = str(index.data(Qt.ItemDataRole.UserRole) or "").strip()
        if isinstance(editor, CampoHorarioLineEdit):
            bruto = editor.text().strip()
            texto = corrigir_horario_automatico(bruto, fallback=anterior) if bruto else ""
        else:
            texto = ""
        model.setData(index, texto, Qt.ItemDataRole.EditRole)


class TabArquivosWidget(QWidget):
    """Aba 1: Convidados, listas de presença e tabela editável de horários por encontro."""

    curso_atualizado = Signal(object)
    log_solicitado = Signal(str, str)
    avancar_solicitado = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._pasta_curso: Optional[Path] = None
        self._cfg: Optional[CursoConfig] = None
        self._preenchendo_tabela = False
        self._construir_ui()

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(10)

        # 1. Áreas de Arrastar e Soltar
        card_entradas = QFrame()
        card_entradas.setProperty("class", "Card")
        ent_layout = QVBoxLayout(card_entradas)
        ent_layout.setContentsMargins(12, 8, 12, 8)
        ent_layout.setSpacing(6)

        lbl_tit = QLabel("Arquivos de Entrada do Curso")
        lbl_tit.setProperty("class", "SectionHeader")
        lbl_sub = QLabel(
            "Arraste os arquivos do Teams para pré-preencher carga horária, datas e horários dos encontros."
        )
        lbl_sub.setProperty("class", "MutedText")
        lbl_sub.setWordWrap(True)
        ent_layout.addWidget(lbl_tit)
        ent_layout.addWidget(lbl_sub)

        drops_row = QHBoxLayout()
        drops_row.setSpacing(10)

        self.drop_convidados = DropZoneWidget(
            titulo="Lista de Convidados (.csv)",
            extensoes=(".csv",),
            dica="Arraste o CSV de convocados do Teams ou clique aqui",
            multiplos=False,
            permitir_limpar=True,
        )
        self.drop_convidados.arquivos_selecionados.connect(self._ao_importar_convidados)
        self.drop_convidados.limpar_solicitado.connect(self._ao_remover_convidados)

        self.drop_presencas = DropZoneWidget(
            titulo="Listas de Presença (.csv / .tsv)",
            extensoes=(".csv", ".tsv", ".txt"),
            dica="Arraste uma ou várias listas de encontros do Teams",
            multiplos=True,
            permitir_limpar=False,
        )
        self.drop_presencas.arquivos_selecionados.connect(self._ao_importar_presencas)

        drops_row.addWidget(self.drop_convidados, 1)
        drops_row.addWidget(self.drop_presencas, 1)
        ent_layout.addLayout(drops_row)
        layout.addWidget(card_entradas)

        # 2. Tabela de encontros e horários individuais
        card_encontros = QFrame()
        card_encontros.setProperty("class", "Card")
        enc_layout = QVBoxLayout(card_encontros)
        enc_layout.setContentsMargins(12, 8, 12, 8)
        enc_layout.setSpacing(6)

        topo_enc = QHBoxLayout()
        lbl_enc = QLabel("Encontros Detectados e Horários Individuais")
        lbl_enc.setProperty("class", "SectionHeader")
        self.btn_recalcular = QPushButton("Recalcular pelos CSVs")
        self.btn_recalcular.clicked.connect(self._ao_recalcular_resumos)
        topo_enc.addWidget(lbl_enc, 1)
        topo_enc.addWidget(self.btn_recalcular)
        enc_layout.addLayout(topo_enc)

        lote_enc = QHBoxLayout()
        lbl_lote = QLabel("Aplicar horário em lote:")
        lbl_lote.setProperty("class", "MutedText")
        self.txt_todos_ini = CampoHorarioLineEdit(placeholder="HH:MM (ex: 08:00)")
        self.txt_todos_ini.setFixedWidth(145)
        self.txt_todos_fim = CampoHorarioLineEdit(placeholder="HH:MM (ex: 12:00)")
        self.txt_todos_fim.setFixedWidth(145)

        self.btn_aplicar_todos = QPushButton("Aplicar a todos")
        self.btn_aplicar_todos.clicked.connect(self._ao_aplicar_todos)

        lote_enc.addWidget(lbl_lote)
        lote_enc.addWidget(self.txt_todos_ini)
        lote_enc.addWidget(self.txt_todos_fim)
        lote_enc.addWidget(self.btn_aplicar_todos)
        lote_enc.addStretch(1)
        enc_layout.addLayout(lote_enc)

        lbl_dica_h = QLabel(
            "Os horários vêm pré-preenchidos da Seção 1 (Resumo). "
            "Digite no padrão HH:MM (ex.: 08:30) ou use as setas ↑/↓ — letras são bloqueadas e intervalos/limites são ajustados automaticamente."
        )
        lbl_dica_h.setProperty("class", "MutedText")
        lbl_dica_h.setWordWrap(True)
        enc_layout.addWidget(lbl_dica_h)

        self.tabela_encontros = QTableWidget(0, 7)
        self.tabela_encontros.setHorizontalHeaderLabels([
            "Encontro",
            "Arquivo",
            "Data",
            "Tempo Médio",
            "Horário Início",
            "Horário Fim",
            "Ação",
        ])
        self.tabela_encontros.setAlternatingRowColors(True)
        self.tabela_encontros.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabela_encontros.verticalHeader().setVisible(False)
        self.tabela_encontros.setMinimumHeight(175)
        delegate_horario = _HorarioItemDelegate(self.tabela_encontros)
        self.tabela_encontros.setItemDelegateForColumn(4, delegate_horario)
        self.tabela_encontros.setItemDelegateForColumn(5, delegate_horario)
        self.tabela_encontros.itemChanged.connect(self._ao_editar_celula_horario)

        enc_layout.addWidget(self.tabela_encontros, 1)
        layout.addWidget(card_encontros, 1)

        # Rodapé de navegação
        rodape = QHBoxLayout()
        rodape.addStretch(1)
        self.btn_avancar = QPushButton("Avançar para Dados e E-mail →")
        self.btn_avancar.setObjectName("PrimaryButton")
        self.btn_avancar.clicked.connect(self.avancar_solicitado.emit)
        rodape.addWidget(self.btn_avancar)
        layout.addLayout(rodape)

    def carregar_curso(self, pasta_curso: Path, cfg: CursoConfig) -> None:
        self._pasta_curso = pasta_curso
        self._cfg = cfg

        # Estado da lista de convidados
        pasta_ent = obter_pasta_entrada_curso(pasta_curso)
        csvs_conv = listar_arquivos_validos(pasta_ent, (".csv",))
        if csvs_conv:
            nome_exibir = cfg.convidados_nome_original or csvs_conv[0].name
            self.drop_convidados.definir_carregado(f"Importado: {nome_exibir}")
        else:
            self.drop_convidados.definir_pendente()

        # Estado das listas de presença
        qtd = len(cfg.encontros)
        if qtd > 0:
            self.drop_presencas.definir_carregado(f"{qtd} lista(s) de presença carregada(s) (arraste mais para incluir)")
        else:
            self.drop_presencas.definir_pendente()

        self.btn_aplicar_todos.setEnabled(qtd > 0)
        self.btn_recalcular.setEnabled(qtd > 0)
        self._preencher_tabela_encontros()

    def _preencher_tabela_encontros(self) -> None:
        self._preenchendo_tabela = True
        try:
            self.tabela_encontros.setRowCount(0)
            if self._cfg is None:
                return

            for idx, enc in enumerate(self._cfg.encontros):
                row = self.tabela_encontros.rowCount()
                self.tabela_encontros.insertRow(row)

                item_enc = QTableWidgetItem(f"Encontro {idx + 1}")
                item_arq = QTableWidgetItem(enc.arquivo)
                item_data = QTableWidgetItem(enc.data_detectada or "-")
                tm_txt = segundos_em_formato_hh_mm_ss(enc.tempo_medio_segundos) if enc.tempo_medio_segundos > 0 else "-"
                item_tm = QTableWidgetItem(tm_txt)

                for item in (item_enc, item_arq, item_data, item_tm):
                    item.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled)
                    if item is not item_arq:
                        item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

                item_ini = QTableWidgetItem(enc.horario_inicio)
                item_ini.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                item_ini.setData(Qt.ItemDataRole.UserRole, enc.horario_inicio)

                item_fim = QTableWidgetItem(enc.horario_fim)
                item_fim.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                item_fim.setData(Qt.ItemDataRole.UserRole, enc.horario_fim)

                self.tabela_encontros.setItem(row, 0, item_enc)
                self.tabela_encontros.setItem(row, 1, item_arq)
                self.tabela_encontros.setItem(row, 2, item_data)
                self.tabela_encontros.setItem(row, 3, item_tm)
                self.tabela_encontros.setItem(row, 4, item_ini)
                self.tabela_encontros.setItem(row, 5, item_fim)

                btn_rem = QPushButton("Remover")
                btn_rem.setObjectName("DangerButton")
                btn_rem.clicked.connect(lambda _chk=False, arq_nome=enc.arquivo: self._ao_remover_presenca(arq_nome))
                self.tabela_encontros.setCellWidget(row, 6, btn_rem)

            ajustar_colunas_tabela(
                self.tabela_encontros,
                larguras_minimas={0: 82, 1: 150, 2: 88, 3: 90, 4: 90, 5: 82, 6: 84},
                larguras_maximas={1: 230},
                col_expandir=1,
                altura_linha=34,
            )
        finally:
            self._preenchendo_tabela = False

    def _ao_importar_convidados(self, caminhos: List[str]) -> None:
        if self._pasta_curso is None or not caminhos:
            return
        try:
            cfg_novo = importar_convidados(self._pasta_curso, caminhos[0])
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit("sucesso", f"Lista de convidados importada: {Path(caminhos[0]).name}")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao importar convidados", str(exc))

    def _ao_remover_convidados(self) -> None:
        if self._pasta_curso is None:
            return
        try:
            cfg_novo = remover_convidados(self._pasta_curso)
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit("info", "Lista de convidados removida.")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao remover convidados", str(exc))

    def _ao_importar_presencas(self, caminhos: List[str]) -> None:
        if self._pasta_curso is None or not caminhos:
            return
        try:
            cfg_novo = importar_listas_presenca(self._pasta_curso, caminhos)
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit(
                "sucesso",
                f"{len(caminhos)} lista(s) de presença importada(s). Dados do curso pré-preenchidos.",
            )
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao importar presenças", str(exc))

    def _ao_remover_presenca(self, nome_arquivo: str) -> None:
        if self._pasta_curso is None:
            return
        try:
            cfg_novo = remover_lista_presenca(self._pasta_curso, nome_arquivo)
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit("info", f"Lista removida: {nome_arquivo}")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao remover lista", str(exc))

    def _ao_editar_celula_horario(self, item: QTableWidgetItem) -> None:
        if self._preenchendo_tabela or self._pasta_curso is None or item.column() not in (4, 5):
            return

        row = item.row()
        arq_item = self.tabela_encontros.item(row, 1)
        ini_item = self.tabela_encontros.item(row, 4)
        fim_item = self.tabela_encontros.item(row, 5)
        if not arq_item or not ini_item or not fim_item:
            return

        nome_arq = arq_item.text().strip()
        ant_ini = str(ini_item.data(Qt.ItemDataRole.UserRole) or "")
        ant_fim = str(fim_item.data(Qt.ItemDataRole.UserRole) or "")
        h_ini_raw = ini_item.text().strip()
        h_fim_raw = fim_item.text().strip()

        h_ini = corrigir_horario_automatico(h_ini_raw, fallback=ant_ini) if h_ini_raw else ""
        h_fim = corrigir_horario_automatico(h_fim_raw, fallback=ant_fim) if h_fim_raw else ""

        duracao_min = 60
        if item.column() == 4 and ant_ini and ant_fim:
            try:
                t1 = parse_time(ant_ini)
                t2 = parse_time(ant_fim)
                diff = (t2.hour * 60 + t2.minute) - (t1.hour * 60 + t1.minute)
                if diff >= 15:
                    duracao_min = diff
            except Exception:
                pass

        h_ini_corr, h_fim_corr = corrigir_intervalo_horarios(h_ini, h_fim, duracao_padrao_min=duracao_min)

        cfg_novo = atualizar_horario_encontro(self._pasta_curso, nome_arq, h_ini_corr, h_fim_corr)
        self._cfg = cfg_novo
        enc_atual = next((e for e in cfg_novo.encontros if e.arquivo == nome_arq), None)
        if enc_atual is not None:
            self._preenchendo_tabela = True
            try:
                ini_item.setText(enc_atual.horario_inicio)
                ini_item.setData(Qt.ItemDataRole.UserRole, enc_atual.horario_inicio)
                fim_item.setText(enc_atual.horario_fim)
                fim_item.setData(Qt.ItemDataRole.UserRole, enc_atual.horario_fim)
            finally:
                self._preenchendo_tabela = False
        self.curso_atualizado.emit(cfg_novo)
        self.log_solicitado.emit(
            "info",
            f"Horário atualizado para '{nome_arq}': {h_ini_corr or '-'} às {h_fim_corr or '-'}",
        )

    def _normalizar_campo_lote(self, campo: CampoHorarioLineEdit) -> None:
        campo.corrigir_agora()

    def _ao_aplicar_todos(self) -> None:
        if self._pasta_curso is None:
            return
        h_ini = self.txt_todos_ini.corrigir_agora()
        h_fim = self.txt_todos_fim.corrigir_agora()
        h_ini_corr, h_fim_corr = corrigir_intervalo_horarios(h_ini, h_fim, duracao_padrao_min=60)
        if h_ini_corr != h_ini:
            self.txt_todos_ini.setText(h_ini_corr)
        if h_fim_corr != h_fim:
            self.txt_todos_fim.setText(h_fim_corr)

        cfg_novo = aplicar_horario_para_todos_encontros(self._pasta_curso, h_ini_corr, h_fim_corr)
        self.carregar_curso(self._pasta_curso, cfg_novo)
        self.curso_atualizado.emit(cfg_novo)
        self.log_solicitado.emit("sucesso", f"Horário ({h_ini_corr or '-'} às {h_fim_corr or '-'}) aplicado a todos os encontros.")

    def _ao_recalcular_resumos(self) -> None:
        if self._pasta_curso is None:
            return
        try:
            cfg_novo = sincronizar_encontros_e_autopreencher(self._pasta_curso, forcar_recalculo=True)
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit("sucesso", "Datas, carga horária e horários recalculados a partir dos CSVs.")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao recalcular", str(exc))
