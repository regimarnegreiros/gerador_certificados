"""
Aba 3: Geração do Relatório de Presenças Excel e matriz interativa para
revisão de ausências e aplicação de justificativas pela interface.
"""

from pathlib import Path
import re
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from core.app_paths import obter_pasta_saida_curso
from core.caminhos import esvaziar_pasta, reduzir_nome_curso_para_arquivo, sanitizar_nome_arquivo
from core.config import ConfigValidationError, CursoConfig, obter_configuracao
from core.cursos_repo import (
    calcular_tempo_sugerido_encontro,
    registrar_geracao_relatorio,
    remover_justificativa,
    salvar_justificativa,
    verificar_desatualizacao_relatorio,
)
from core.presenca import (
    carregar_matriz_presencas,
    gerar_relatorio,
    segundos_em_formato_digital,
    tempo_em_segundos,
)
from core.validator import ValidationError, validar_estrutura_curso
from gui.file_actions import abrir_no_sistema, localizar_primeiro_arquivo, salvar_copia_como
from gui.widgets.controls import BannerAvisoDesatualizadoWidget, repolish_widget
from gui.widgets.tables import TabelaMatrizNomeCongelado, ajustar_colunas_tabela
from gui.widgets.time_input import CampoDuracaoTimeEdit
from gui.workers import BaseTaskWorker


def _formatar_titulo_encontro_compacto(titulo: str, idx: int) -> str:
    m_data = re.search(r"(\d{2}/\d{2})(?:/\d{2,4})?", str(titulo or ""))
    if m_data:
        return f"E{idx + 1} • {m_data.group(1)}"
    return f"E{idx + 1}"


def _formatar_duracao_hh_mm(duracao: str) -> str:
    partes = str(duracao or "").strip().split(":")
    if len(partes) >= 2:
        return f"{partes[0].zfill(2)}:{partes[1].zfill(2)}"
    return str(duracao or "00:00")


class _DialogJustificativa(QDialog):
    """Diálogo simples para informar tempo abonado e motivo opcional de uma falta."""

    def __init__(
        self,
        nome_participante: str,
        titulo_encontro: str,
        tempo_sugerido_seg: int,
        motivo_atual: str = "",
        ja_justificado: bool = False,
        tempo_registrado_seg: int = 0,
        status_atual: str = "AUSENTE",
        parent=None,
    ):
        super().__init__(parent)
        presente_parcial = (not ja_justificado) and str(status_atual or "").strip().upper() == "PRESENTE"
        if ja_justificado:
            titulo_dlg = "Editar / Remover Justificativa"
        elif presente_parcial:
            titulo_dlg = "Abonar Saída / Complementar Carga Horária"
        else:
            titulo_dlg = "Justificar Falta"
        self.setWindowTitle(titulo_dlg)
        self.setMinimumWidth(440)
        self.remover_solicitado = False

        layout = QVBoxLayout(self)
        layout.setSpacing(10)

        linhas_info = [
            f"Participante: <b>{nome_participante}</b>",
            f"Encontro: <b>{titulo_encontro}</b>",
        ]
        if tempo_registrado_seg > 0:
            linhas_info.append(
                f"Presença registrada neste encontro: <b>{segundos_em_formato_digital(tempo_registrado_seg)}</b>"
            )
        lbl_info = QLabel("<br>".join(linhas_info))
        lbl_info.setWordWrap(True)
        layout.addWidget(lbl_info)

        form = QFormLayout()
        tempo_inicial = max(tempo_sugerido_seg, tempo_registrado_seg) if tempo_registrado_seg > 0 else tempo_sugerido_seg
        self.txt_tempo = CampoDuracaoTimeEdit(segundos_iniciais=tempo_inicial)
        self.txt_tempo.setMinimumWidth(140)
        self.txt_motivo = QLineEdit(motivo_atual)
        self.txt_motivo.setPlaceholderText("Opcional (ex: Atestado médico, missão institucional, saída antecipada)")

        rotulo_tempo = "Tempo final do encontro (HH:MM:SS):" if tempo_registrado_seg > 0 else "Tempo a abonar (HH:MM:SS):"
        form.addRow(rotulo_tempo, self.txt_tempo)
        form.addRow("Motivo / Observação:", self.txt_motivo)
        layout.addLayout(form)

        if tempo_registrado_seg > 0:
            dica_txt = (
                "O sistema manterá o maior tempo entre a presença já registrada e o valor final informado acima. "
                "Use apenas dígitos ou as setas ↑/↓ para ajustar."
            )
        else:
            dica_txt = "Use apenas dígitos ou as setas ↑/↓ para ajustar horas, minutos e segundos (mínimo 00:00:01)."
        lbl_dica_tempo = QLabel(dica_txt)
        lbl_dica_tempo.setProperty("class", "MutedText")
        lbl_dica_tempo.setWordWrap(True)
        layout.addWidget(lbl_dica_tempo)

        botoes_box = QHBoxLayout()
        if ja_justificado:
            btn_rem = QPushButton("Remover Justificativa")
            btn_rem.setObjectName("DangerButton")
            btn_rem.clicked.connect(self._ao_remover)
            botoes_box.addWidget(btn_rem)

        botoes_box.addStretch(1)
        box_ok_cancel = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        btn_ok = box_ok_cancel.button(QDialogButtonBox.StandardButton.Ok)
        btn_ok.setText("Aplicar e Recalcular")
        btn_ok.setObjectName("PrimaryButton")
        box_ok_cancel.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        box_ok_cancel.accepted.connect(self._ao_confirmar)
        box_ok_cancel.rejected.connect(self.reject)
        botoes_box.addWidget(box_ok_cancel)
        layout.addLayout(botoes_box)

    def _ao_remover(self) -> None:
        self.remover_solicitado = True
        self.accept()

    def _ao_confirmar(self) -> None:
        self.accept()

    def obter_tempo_segundos(self) -> int:
        return self.txt_tempo.obter_segundos()

    def obter_motivo(self) -> str:
        return self.txt_motivo.text().strip()


class _PainelMatrizPresencas(QWidget):
    """Painel reutilizável com busca, filtros, opções de exibição e matriz com Nome fixo."""

    celula_duplo_clique = Signal(int, int)
    justificar_solicitado = Signal()
    expandir_solicitado = Signal()
    preferencias_alteradas = Signal()

    def __init__(self, permitir_expandir: bool = True, parent=None):
        super().__init__(parent)
        self._permitir_expandir = permitir_expandir
        self._matriz: Dict[str, Any] = {"titulos_encontros": [], "participantes": []}
        self._tem_relatorio = False
        self._bloqueando_prefs = False
        self._construir_ui()

    def _construir_ui(self) -> None:
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(8)

        topo_m = QHBoxLayout()
        lbl_m = QLabel("Revisão de Presenças e Justificativas de Faltas")
        lbl_m.setProperty("class", "SectionHeader")

        self.lbl_contagem = QLabel("")
        self.lbl_contagem.setProperty("class", "MutedText")

        self.btn_expandir: Optional[QPushButton] = None
        if self._permitir_expandir:
            self.btn_expandir = QPushButton("Expandir Visualização ⤢")
            self.btn_expandir.setToolTip(
                "Abre a tabela em uma janela ampla/maximizada mantendo filtros, busca e justificativas"
            )
            self.btn_expandir.setEnabled(False)
            self.btn_expandir.clicked.connect(self.expandir_solicitado.emit)

        self.btn_justificar = QPushButton("Justificar / Editar Falta...")
        self.btn_justificar.setEnabled(False)
        self.btn_justificar.clicked.connect(self.justificar_solicitado.emit)

        topo_m.addWidget(lbl_m)
        topo_m.addWidget(self.lbl_contagem, 1)
        if self.btn_expandir is not None:
            topo_m.addWidget(self.btn_expandir)
        topo_m.addWidget(self.btn_justificar)
        v.addLayout(topo_m)

        filtros_m = QHBoxLayout()
        filtros_m.setSpacing(8)
        self.txt_busca = QLineEdit()
        self.txt_busca.setPlaceholderText("Buscar participante...")
        self.txt_busca.setMinimumWidth(185)
        self.txt_busca.textChanged.connect(self._ao_alterar_filtro)

        self.cmb_filtro = QComboBox()
        self.cmb_filtro.setMinimumWidth(175)
        self.cmb_filtro.addItems([
            "Todos os participantes",
            "Com faltas (Ausente)",
            "Apenas Não Aptos",
            "Com Justificativa",
        ])
        self.cmb_filtro.currentIndexChanged.connect(self._ao_alterar_filtro)

        self.chk_exibir_email = QCheckBox("Exibir E-mail")
        self.chk_exibir_email.setChecked(True)
        self.chk_exibir_email.setToolTip("Oculte a coluna E-mail temporariamente para ganhar largura na tabela")
        self.chk_exibir_email.toggled.connect(self._ao_alterar_filtro)

        self.chk_modo_compacto = QCheckBox("Modo compacto")
        self.chk_modo_compacto.setChecked(False)
        self.chk_modo_compacto.setToolTip(
            "Abrevia cabeçalhos e duração dos encontros para exibir mais colunas simultaneamente"
        )
        self.chk_modo_compacto.toggled.connect(self._ao_alterar_filtro)

        filtros_m.addWidget(self.txt_busca, 2)
        filtros_m.addWidget(self.cmb_filtro, 1)
        filtros_m.addWidget(self.chk_exibir_email)
        filtros_m.addWidget(self.chk_modo_compacto)
        v.addLayout(filtros_m)

        dica_legend_row = QHBoxLayout()
        dica_legend_row.setSpacing(8)
        lbl_dica = QLabel(
            "Dica: dê duplo clique em 'Ausente', 'Presente' parcial ou 'Justificado' para abonar tempo. Coluna Nome fica fixa."
        )
        lbl_dica.setProperty("class", "MutedText")
        lbl_dica.setWordWrap(True)

        legenda_h = QHBoxLayout()
        legenda_h.setSpacing(6)
        for txt_leg, cor_txt, cor_bg, cor_bd in (
            ("● Presente", "#168821", "#F0FDF4", "#BBF7D0"),
            ("● Justificado", "#1351B4", "#EFF6FF", "#BFDBFE"),
            ("● Ausente", "#C62828", "#FEF2F2", "#FECACA"),
        ):
            chip = QLabel(txt_leg)
            chip.setStyleSheet(
                f"color: {cor_txt}; background-color: {cor_bg}; border: 1px solid {cor_bd}; "
                "border-radius: 9px; padding: 1px 7px; font-size: 7.8pt; font-weight: 600;"
            )
            legenda_h.addWidget(chip)

        dica_legend_row.addWidget(lbl_dica, 1)
        dica_legend_row.addLayout(legenda_h)
        v.addLayout(dica_legend_row)

        self.tabela_matriz = TabelaMatrizNomeCongelado(0, 0)
        self.tabela_matriz.setAlternatingRowColors(True)
        self.tabela_matriz.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabela_matriz.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.tabela_matriz.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.tabela_matriz.verticalHeader().setVisible(False)
        self.tabela_matriz.cellDoubleClicked.connect(self.celula_duplo_clique.emit)
        v.addWidget(self.tabela_matriz, 1)

    def _ao_alterar_filtro(self, *_args) -> None:
        self.renderizar()
        if not self._bloqueando_prefs:
            self.preferencias_alteradas.emit()

    def definir_matriz(self, matriz: Dict[str, Any], tem_relatorio: bool) -> None:
        self._matriz = matriz or {"titulos_encontros": [], "participantes": []}
        self._tem_relatorio = bool(tem_relatorio)
        self.btn_justificar.setEnabled(self._tem_relatorio)
        if self.btn_expandir is not None:
            self.btn_expandir.setEnabled(self._tem_relatorio)
        self.renderizar()

    def obter_estado(self) -> Dict[str, Any]:
        return {
            "busca": self.txt_busca.text(),
            "filtro_idx": self.cmb_filtro.currentIndex(),
            "exibir_email": self.chk_exibir_email.isChecked(),
            "modo_compacto": self.chk_modo_compacto.isChecked(),
        }

    def aplicar_estado(self, estado: Dict[str, Any], renderizar_agora: bool = True) -> None:
        self._bloqueando_prefs = True
        try:
            for w in (self.txt_busca, self.cmb_filtro, self.chk_exibir_email, self.chk_modo_compacto):
                w.blockSignals(True)
            self.txt_busca.setText(str(estado.get("busca", "")))
            idx_f = int(estado.get("filtro_idx", 0))
            if 0 <= idx_f < self.cmb_filtro.count():
                self.cmb_filtro.setCurrentIndex(idx_f)
            self.chk_exibir_email.setChecked(bool(estado.get("exibir_email", True)))
            self.chk_modo_compacto.setChecked(bool(estado.get("modo_compacto", False)))
        finally:
            for w in (self.txt_busca, self.cmb_filtro, self.chk_exibir_email, self.chk_modo_compacto):
                w.blockSignals(False)
            self._bloqueando_prefs = False
        if renderizar_agora:
            self.renderizar()

    def _passa_filtro(self, p: Dict[str, Any]) -> bool:
        termo = self.txt_busca.text().strip().lower()
        if termo:
            alvo = f"{p.get('nome', '')} {p.get('email', '')}".lower()
            if termo not in alvo:
                return False

        modo = self.cmb_filtro.currentIndex()
        encontros = p.get("encontros", [])
        if modo == 1:
            return any(e.get("status", "").upper() == "AUSENTE" for e in encontros)
        if modo == 2:
            return str(p.get("apto_ch", "")).upper() != "APTO"
        if modo == 3:
            return any(e.get("status", "").upper() == "JUSTIFICADO" for e in encontros)
        return True

    def renderizar(self) -> None:
        titulos = self._matriz.get("titulos_encontros", [])
        todos = self._matriz.get("participantes", [])
        participantes = [p for p in todos if self._passa_filtro(p)]
        compacto = self.chk_modo_compacto.isChecked()
        exibir_email = self.chk_exibir_email.isChecked()

        if not self._tem_relatorio or not todos:
            self.lbl_contagem.setText("")
        elif len(participantes) == len(todos):
            self.lbl_contagem.setText(f"({len(todos)} participante(s))")
        else:
            self.lbl_contagem.setText(f"({len(participantes)} de {len(todos)} exibidos)")

        titulos_exibidos = (
            [_formatar_titulo_encontro_compacto(t, i) for i, t in enumerate(titulos)]
            if compacto
            else list(titulos)
        )
        col_pres_hdr = "Pres." if compacto else "Presenças"
        colunas = ["Nome", "E-mail"] + titulos_exibidos + [col_pres_hdr, "CH Total", "% CH", "Situação"]

        self.tabela_matriz.clear()
        self.tabela_matriz.setColumnCount(len(colunas))
        self.tabela_matriz.setHorizontalHeaderLabels(colunas)
        self.tabela_matriz.setRowCount(0)

        for idx_t, tit_comp in enumerate(titulos):
            hdr_it = self.tabela_matriz.horizontalHeaderItem(2 + idx_t)
            if hdr_it is not None:
                hdr_it.setToolTip(tit_comp)

        fonte_negrito = QFont()
        fonte_negrito.setBold(True)
        fonte_italico = QFont()
        fonte_italico.setBold(True)
        fonte_italico.setItalic(True)

        for p in participantes:
            row = self.tabela_matriz.rowCount()
            self.tabela_matriz.insertRow(row)

            item_nome = QTableWidgetItem(p["nome"])
            item_nome.setData(Qt.ItemDataRole.UserRole, p)
            item_nome.setToolTip(p["nome"])
            item_email = QTableWidgetItem(p["email"])
            item_email.setToolTip(p["email"])
            self.tabela_matriz.setItem(row, 0, item_nome)
            self.tabela_matriz.setItem(row, 1, item_email)

            encontros = p.get("encontros", [])
            for idx_e in range(len(titulos)):
                col_c = 2 + idx_e
                if idx_e < len(encontros):
                    enc_info = encontros[idx_e]
                    status = enc_info.get("status", "Ausente")
                    dur = enc_info.get("duracao", "00:00:00")
                    st_u = status.upper()
                    if compacto:
                        if st_u == "AUSENTE":
                            texto_cel = f"✕ {_formatar_duracao_hh_mm(dur)}"
                        elif st_u == "JUSTIFICADO":
                            texto_cel = f"Just. {_formatar_duracao_hh_mm(dur)}"
                        else:
                            texto_cel = f"✓ {_formatar_duracao_hh_mm(dur)}"
                    else:
                        texto_cel = f"{status} ({dur})"

                    item_e = QTableWidgetItem(texto_cel)
                    item_e.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    item_e.setData(Qt.ItemDataRole.UserRole, idx_e)
                    item_e.setToolTip(f"{titulos[idx_e]}: {status} ({dur}) — duplo clique para justificar/abonar")

                    if st_u == "AUSENTE":
                        item_e.setForeground(QColor("#C62828"))
                        item_e.setBackground(QColor("#FFEBEE"))
                        item_e.setFont(fonte_negrito)
                    elif st_u == "JUSTIFICADO":
                        item_e.setForeground(QColor("#9C6500"))
                        item_e.setBackground(QColor("#FEF3C7"))
                        item_e.setFont(fonte_italico)
                    else:
                        item_e.setForeground(QColor("#168821"))
                else:
                    item_e = QTableWidgetItem("-")
                    item_e.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.tabela_matriz.setItem(row, col_c, item_e)

            base_col = 2 + len(titulos)
            ch_raw = str(p.get("ch_total", "0:00:00"))
            ch_txt = _formatar_duracao_hh_mm(ch_raw) if compacto else ch_raw
            item_pres = QTableWidgetItem(str(p.get("presencas", 0)))
            item_ch = QTableWidgetItem(ch_txt)
            item_ch.setToolTip(f"Carga horária acumulada: {ch_raw}")
            item_pct = QTableWidgetItem(f"{float(p.get('pct_ch', 0.0)) * 100:.1f}%")
            apto_txt = str(p.get("apto_ch", "NÃO APTO"))
            item_apto = QTableWidgetItem(apto_txt)

            for it in (item_pres, item_ch, item_pct, item_apto):
                it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

            item_apto.setFont(fonte_negrito)
            if apto_txt.upper() == "APTO":
                item_apto.setForeground(QColor("#168821"))
                item_apto.setBackground(QColor("#E8F5E9"))
            else:
                item_apto.setForeground(QColor("#C62828"))
                item_apto.setBackground(QColor("#FFEBEE"))

            self.tabela_matriz.setItem(row, base_col, item_pres)
            self.tabela_matriz.setItem(row, base_col + 1, item_ch)
            self.tabela_matriz.setItem(row, base_col + 2, item_pct)
            self.tabela_matriz.setItem(row, base_col + 3, item_apto)

        self.tabela_matriz.setColumnHidden(1, not exibir_email)

        if len(titulos) == 0:
            larguras_min = {0: 220, 1: 165, 2: 90, 3: 88, 4: 74, 5: 98}
            larguras_max = {0: 260, 1: 195}
        elif compacto:
            larguras_min = {0: 185, 1: 145}
            larguras_max = {0: 215, 1: 170}
            for idx_t in range(len(titulos)):
                larguras_min[2 + idx_t] = 86
                larguras_max[2 + idx_t] = 104
            base_f = 2 + len(titulos)
            larguras_min[base_f] = 54
            larguras_min[base_f + 1] = 66
            larguras_min[base_f + 2] = 60
            larguras_min[base_f + 3] = 84
        else:
            larguras_min = {0: 215, 1: 155}
            for idx_t in range(len(titulos)):
                larguras_min[2 + idx_t] = 152
            base_f = 2 + len(titulos)
            larguras_min[base_f] = 86
            larguras_min[base_f + 1] = 90
            larguras_min[base_f + 2] = 74
            larguras_min[base_f + 3] = 100
            larguras_max = {0: 255, 1: 185}

        ajustar_colunas_tabela(
            self.tabela_matriz,
            larguras_minimas=larguras_min,
            larguras_maximas=larguras_max,
            col_expandir=0,
            altura_linha=32,
        )
        self.tabela_matriz.sincronizar_coluna_congelada()

    def resolver_celula_justificativa_atual(self) -> Optional[Tuple[int, int]]:
        row = self.tabela_matriz.currentRow()
        col = self.tabela_matriz.currentColumn()
        if row < 0:
            QMessageBox.information(self, "Selecione um participante", "Selecione o encontro de um participante na tabela.")
            return None
        titulos = self._matriz.get("titulos_encontros", [])
        if col < 2 or col >= 2 + len(titulos):
            item_nome = self.tabela_matriz.item(row, 0)
            p = item_nome.data(Qt.ItemDataRole.UserRole) if item_nome else None
            idx_alvo = None
            if p:
                for idx_e, enc in enumerate(p.get("encontros", [])):
                    if enc.get("status", "").upper() in ("AUSENTE", "JUSTIFICADO"):
                        idx_alvo = idx_e
                        break
            if idx_alvo is None:
                QMessageBox.information(
                    self,
                    "Selecione o encontro",
                    "Clique diretamente na coluna do encontro que deseja justificar ou abonar.",
                )
                return None
            col = 2 + idx_alvo
        return row, col


class _DialogMatrizExpandida(QDialog):
    """Janela maximizada/ampliada para conferência ampla da matriz de presenças e faltas."""

    def __init__(
        self,
        matriz: Dict[str, Any],
        resumo_texto: str,
        tem_relatorio: bool,
        estado_inicial: Dict[str, Any],
        parent=None,
    ):
        super().__init__(parent)
        self.setWindowTitle("Revisão Ampliada de Presenças e Justificativas — ANM")
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMaximizeButtonHint
            | Qt.WindowType.WindowMinimizeButtonHint
        )
        self.resize(1180, 760)
        self._construir_ui(resumo_texto)
        self.painel.aplicar_estado(estado_inicial, renderizar_agora=False)
        self.painel.definir_matriz(matriz, tem_relatorio=tem_relatorio)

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

        self.lbl_status_proc = QLabel("")
        self.lbl_status_proc.setStyleSheet("color: #1351B4; font-weight: 600; font-size: 9pt;")
        self.lbl_status_proc.setVisible(False)

        btn_fechar = QPushButton("Fechar Visualização")
        btn_fechar.clicked.connect(self.accept)

        res_h.addWidget(self.lbl_resumo, 1)
        res_h.addWidget(self.lbl_status_proc)
        res_h.addWidget(btn_fechar)
        root.addWidget(card_res)

        card_mat = QFrame()
        card_mat.setProperty("class", "Card")
        mat_v = QVBoxLayout(card_mat)
        mat_v.setContentsMargins(14, 12, 14, 12)
        self.painel = _PainelMatrizPresencas(permitir_expandir=False)
        mat_v.addWidget(self.painel, 1)
        root.addWidget(card_mat, 1)

    def atualizar_conteudo(self, matriz: Dict[str, Any], resumo_texto: str, tem_relatorio: bool) -> None:
        self.lbl_resumo.setText(resumo_texto)
        self.painel.definir_matriz(matriz, tem_relatorio=tem_relatorio)

    def definir_ocupado(self, ocupado: bool) -> None:
        self.lbl_status_proc.setText("⏳ Recalculando planilha e atualizando tabela..." if ocupado else "")
        self.lbl_status_proc.setVisible(ocupado)
        self.painel.btn_justificar.setEnabled((not ocupado) and self.painel._tem_relatorio)


class TabRelatorioWidget(QWidget):
    """Aba 3: Geração da planilha Excel e matriz interativa de justificativas."""

    relatorio_atualizado = Signal()
    curso_atualizado = Signal(object)
    log_solicitado = Signal(str, str)
    avancar_solicitado = Signal()

    def __init__(self, executar_worker_fn, raiz_dados: Path, parent=None):
        super().__init__(parent)
        self._executar_worker = executar_worker_fn
        self._raiz_dados = raiz_dados
        self._pasta_curso: Optional[Path] = None
        self._cfg: Optional[CursoConfig] = None
        self._caminho_relatorio: Optional[Path] = None
        self._matriz: Dict[str, Any] = {"titulos_encontros": [], "participantes": []}
        self._dlg_expandido: Optional[_DialogMatrizExpandida] = None
        self._construir_ui()

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        self.banner_desatualizado = BannerAvisoDesatualizadoWidget(self)
        layout.addWidget(self.banner_desatualizado)

        # Card 1: Ações de geração e resumo
        card_top = QFrame()
        card_top.setProperty("class", "Card")
        grid_top = QGridLayout(card_top)
        grid_top.setContentsMargins(14, 9, 14, 9)
        grid_top.setHorizontalSpacing(14)
        grid_top.setVerticalSpacing(4)

        lbl_t = QLabel("Apuração de Presenças e Planilha Excel")
        lbl_t.setProperty("class", "SectionHeader")

        self.lbl_resumo = QLabel("Nenhum relatório gerado ainda para este curso.")
        self.lbl_resumo.setProperty("class", "MutedText")
        self.lbl_resumo.setWordWrap(True)

        self.btn_abrir_excel = QPushButton("Abrir no Excel")
        self.btn_abrir_excel.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.btn_abrir_excel.clicked.connect(self._ao_abrir_excel)

        self.btn_salvar_copia = QPushButton("Salvar Cópia em...")
        self.btn_salvar_copia.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.btn_salvar_copia.clicked.connect(self._ao_salvar_copia)

        self.btn_gerar = QPushButton("Validar e Gerar Relatório de Presenças")
        self.btn_gerar.setObjectName("PrimaryButton")
        self.btn_gerar.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.btn_gerar.clicked.connect(self.acao_gerar_relatorio)

        grid_btns = QGridLayout()
        grid_btns.setContentsMargins(0, 0, 0, 0)
        grid_btns.setHorizontalSpacing(8)
        grid_btns.setVerticalSpacing(5)
        grid_btns.addWidget(self.btn_abrir_excel, 0, 0)
        grid_btns.addWidget(self.btn_salvar_copia, 0, 1)
        grid_btns.addWidget(self.btn_gerar, 1, 0, 1, 2)
        grid_btns.setColumnStretch(0, 1)
        grid_btns.setColumnStretch(1, 1)

        grid_top.addWidget(lbl_t, 0, 0, Qt.AlignmentFlag.AlignVCenter)
        grid_top.addWidget(self.lbl_resumo, 1, 0, Qt.AlignmentFlag.AlignVCenter)
        grid_top.addLayout(grid_btns, 0, 1, 2, 1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        grid_top.setColumnStretch(0, 1)
        layout.addWidget(card_top)

        # Card 2: Matriz Interativa e Justificativas
        card_matriz = QFrame()
        card_matriz.setProperty("class", "Card")
        mat_v = QVBoxLayout(card_matriz)
        mat_v.setContentsMargins(14, 9, 14, 9)
        self.painel_matriz = _PainelMatrizPresencas(permitir_expandir=True)
        self.painel_matriz.celula_duplo_clique.connect(
            lambda r, c: self._ao_duplo_clique_no_painel(self.painel_matriz, r, c, parent_widget=self)
        )
        self.painel_matriz.justificar_solicitado.connect(self._ao_clicar_justificar)
        self.painel_matriz.expandir_solicitado.connect(self._ao_expandir_visualizacao)
        mat_v.addWidget(self.painel_matriz, 1)

        self.txt_busca = self.painel_matriz.txt_busca
        self.cmb_filtro = self.painel_matriz.cmb_filtro
        self.chk_exibir_email = self.painel_matriz.chk_exibir_email
        self.chk_modo_compacto = self.painel_matriz.chk_modo_compacto
        self.btn_expandir = self.painel_matriz.btn_expandir
        self.btn_justificar = self.painel_matriz.btn_justificar
        self.tabela_matriz = self.painel_matriz.tabela_matriz

        layout.addWidget(card_matriz, 1)

        rodape = QHBoxLayout()
        rodape.addStretch(1)
        self.btn_avancar = QPushButton("Avançar para Certificados →")
        self.btn_avancar.setObjectName("PrimaryButton")
        self.btn_avancar.clicked.connect(self.avancar_solicitado.emit)
        rodape.addWidget(self.btn_avancar)
        layout.addLayout(rodape)

    def carregar_curso(self, pasta_curso: Path, cfg: CursoConfig) -> None:
        self._pasta_curso = pasta_curso
        self._cfg = cfg
        self.atualizar_visao_relatorio()

    def atualizar_visao_relatorio(self) -> None:
        if self._pasta_curso is None:
            return
        pasta_rel = obter_pasta_saida_curso(self._pasta_curso) / "relatorio_presencas"
        self._caminho_relatorio = localizar_primeiro_arquivo(pasta_rel, (".xlsx",))

        tem_rel = self._caminho_relatorio is not None
        self.btn_abrir_excel.setEnabled(tem_rel)
        self.btn_salvar_copia.setEnabled(tem_rel)

        if not tem_rel:
            self.banner_desatualizado.ocultar()
            self._aplicar_estilo_botao_gerar(desatualizado=False)
            self.lbl_resumo.setText("Nenhum relatório gerado ainda. Clique em 'Validar e Gerar Relatório de Presenças'.")
            self._matriz = {"titulos_encontros": [], "participantes": []}
            self._sincronizar_paineis_matriz(tem_relatorio=False)
            return

        try:
            self._matriz = carregar_matriz_presencas(self._caminho_relatorio)
        except Exception as exc:
            self.lbl_resumo.setText(f"Erro ao ler relatório '{self._caminho_relatorio.name}': {exc}")
            self._matriz = {"titulos_encontros": [], "participantes": []}

        parts = self._matriz.get("participantes", [])
        titulos = self._matriz.get("titulos_encontros", [])
        total = len(parts)
        aptos = sum(1 for p in parts if str(p.get("apto_ch", "")).upper() == "APTO")
        nao_aptos = total - aptos
        qtd_just = len(self._cfg.justificativas) if self._cfg else 0

        status_desat = verificar_desatualizacao_relatorio(
            self._pasta_curso,
            config=self._cfg,
            raiz=self._raiz_dados,
            qtd_colunas_encontros_relatorio=len(titulos),
        )
        desatualizado = bool(status_desat["desatualizado"])
        self._aplicar_estilo_botao_gerar(desatualizado=desatualizado)
        if desatualizado:
            self.banner_desatualizado.exibir_aviso(
                titulo="Relatório desatualizado — gere o relatório novamente",
                mensagem=status_desat["mensagem"],
            )
            listas_alteradas = self._cfg is not None and len(titulos) != len(self._cfg.encontros)
            aviso_desat = (
                "  |  ⚠ Listas alteradas: gere o relatório novamente"
                if listas_alteradas
                else "  |  ⚠ Etapas anteriores alteradas: gere o relatório novamente"
            )
        else:
            self.banner_desatualizado.ocultar()
            aviso_desat = ""

        self.lbl_resumo.setText(
            f"Arquivo: {self._caminho_relatorio.name}  |  "
            f"Convocados: {total}  |  Aptos: {aptos}  |  Não aptos: {nao_aptos}  |  "
            f"Justificativas aplicadas: {qtd_just}{aviso_desat}"
        )
        self._sincronizar_paineis_matriz(tem_relatorio=True)

    def _aplicar_estilo_botao_gerar(self, desatualizado: bool) -> None:
        if desatualizado:
            self.btn_gerar.setObjectName("WarningPrimaryButton")
            self.btn_gerar.setText("Gerar Relatório Novamente")
        else:
            self.btn_gerar.setObjectName("PrimaryButton")
            self.btn_gerar.setText("Validar e Gerar Relatório de Presenças")
        repolish_widget(self.btn_gerar)

    def _sincronizar_paineis_matriz(self, tem_relatorio: bool) -> None:
        self.painel_matriz.definir_matriz(self._matriz, tem_relatorio=tem_relatorio)
        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.atualizar_conteudo(self._matriz, self.lbl_resumo.text(), tem_relatorio=tem_relatorio)

    def _renderizar_matriz(self) -> None:
        self.painel_matriz.renderizar()

    def _preparar_parametros_relatorio(self) -> Optional[Dict[str, Any]]:
        if self._pasta_curso is None:
            return None

        try:
            auditoria = validar_estrutura_curso(self._pasta_curso, raiz_dados=self._raiz_dados)
        except ValidationError as exc:
            QMessageBox.warning(self, "Estrutura ou arquivos pendentes", "\n".join(exc.erros))
            return None

        if auditoria.get("avisos"):
            msg_avisos = "\n".join(auditoria["avisos"])
            resp = QMessageBox.question(
                self,
                "Avisos detectados",
                f"{msg_avisos}\n\nDeseja continuar mesmo assim?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if resp != QMessageBox.StandardButton.Yes:
                return None

        try:
            config = obter_configuracao(self._pasta_curso)
        except ConfigValidationError as exc:
            QMessageBox.warning(
                self,
                "Configurações inválidas",
                "Corrija os campos na aba '2. Dados e Critérios':\n\n" + "\n".join(exc.errors),
            )
            return None

        arquivos = auditoria["arquivos"]
        nome_seguro_curso = sanitizar_nome_arquivo(config["NOME_DO_CURSO"])
        pasta_saida_rel = obter_pasta_saida_curso(self._pasta_curso) / "relatorio_presencas"
        nome_arq_rel = f"Relatório de Presença - {nome_seguro_curso}.xlsx"
        if len(str(pasta_saida_rel / nome_arq_rel)) > 210 or len(nome_seguro_curso) > 40:
            curso_curto = reduzir_nome_curso_para_arquivo(config["NOME_DO_CURSO"], max_chars=35)
            nome_arq_rel = f"Relatório de Presença - {curso_curto}.xlsx"

        caminho_saida = pasta_saida_rel / nome_arq_rel
        return {
            "auditoria": auditoria,
            "config": config,
            "pasta_saida_rel": pasta_saida_rel,
            "caminho_saida": caminho_saida,
        }

    def acao_gerar_relatorio(self) -> None:
        """Valida entradas/configurações e dispara geração do relatório Excel em thread."""
        params = self._preparar_parametros_relatorio()
        if params is None:
            return

        def _tarefa_relatorio(on_log=None, on_progress=None):
            esvaziar_pasta(params["pasta_saida_rel"], (".xlsx",))
            arquivos = params["auditoria"]["arquivos"]
            config = params["config"]
            return gerar_relatorio(
                caminho_servidores=arquivos["servidores"],
                caminho_convocados=arquivos["convidados"],
                arquivos_presenca=arquivos["presencas"],
                caminho_saida_excel=params["caminho_saida"],
                carga_horaria_horas=config["CARGA_HORARIA"],
                tempo_comparecimento_minutos=config["TEMPO_MINIMO_PRESENCA_MINUTOS"],
                percentual_minimo_carga=config["PERCENTUAL_MINIMO_CARGA"],
                percentual_minimo_encontros=config["PERCENTUAL_MINIMO_ENCONTROS"],
                config=config,
                on_log=on_log,
                on_progress=on_progress,
            )

        worker = BaseTaskWorker(
            _tarefa_relatorio,
            usar_com=False,
            suporta_cancelamento=False,
            suporta_progresso=True,
            suporta_log=True,
        )

        def _liberar_dlg() -> None:
            if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
                self._dlg_expandido.definir_ocupado(False)

        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.definir_ocupado(True)
        worker.finished.connect(_liberar_dlg)

        def _ao_concluir(_df):
            _liberar_dlg()
            if self._pasta_curso is not None:
                self._cfg = registrar_geracao_relatorio(
                    self._pasta_curso,
                    self._cfg,
                    raiz=self._raiz_dados,
                )
            self.atualizar_visao_relatorio()
            if self._cfg is not None:
                self.curso_atualizado.emit(self._cfg)
            self.relatorio_atualizado.emit()

        self._executar_worker(
            worker,
            titulo_inicio="Gerando relatório de presenças Excel...",
            titulo_fim="Relatório de presenças gerado com sucesso!",
            cancelavel=False,
            ao_concluir=_ao_concluir,
        )

    def _ao_abrir_excel(self) -> None:
        if self._caminho_relatorio is not None:
            abrir_no_sistema(self, self._caminho_relatorio)

    def _ao_salvar_copia(self) -> None:
        if self._caminho_relatorio is not None:
            salvar_copia_como(self, self._caminho_relatorio, "Planilha Excel (*.xlsx)")

    def _ao_expandir_visualizacao(self) -> None:
        if self._caminho_relatorio is None:
            return
        dlg = _DialogMatrizExpandida(
            matriz=self._matriz,
            resumo_texto=self.lbl_resumo.text(),
            tem_relatorio=True,
            estado_inicial=self.painel_matriz.obter_estado(),
            parent=self,
        )
        dlg.painel.justificar_solicitado.connect(
            lambda: self._ao_clicar_justificar_no_painel(dlg.painel, parent_widget=dlg)
        )
        dlg.painel.celula_duplo_clique.connect(
            lambda r, c: self._ao_duplo_clique_no_painel(dlg.painel, r, c, parent_widget=dlg)
        )
        self._dlg_expandido = dlg
        dlg.showMaximized()
        try:
            dlg.exec()
        finally:
            if shiboken6.isValid(dlg):
                self.painel_matriz.aplicar_estado(dlg.painel.obter_estado())
            self._dlg_expandido = None

    def _ao_clicar_justificar(self) -> None:
        self._ao_clicar_justificar_no_painel(self.painel_matriz, parent_widget=self)

    def _ao_clicar_justificar_no_painel(self, painel: _PainelMatrizPresencas, parent_widget: QWidget) -> None:
        alvo = painel.resolver_celula_justificativa_atual()
        if alvo is None:
            return
        self._ao_duplo_clique_no_painel(painel, alvo[0], alvo[1], parent_widget=parent_widget)

    def _ao_duplo_clique_celula(self, row: int, col: int) -> None:
        self._ao_duplo_clique_no_painel(self.painel_matriz, row, col, parent_widget=self)

    def _ao_duplo_clique_no_painel(
        self,
        painel: _PainelMatrizPresencas,
        row: int,
        col: int,
        parent_widget: QWidget,
    ) -> None:
        if self._pasta_curso is None or self._cfg is None:
            return
        titulos = self._matriz.get("titulos_encontros", [])
        if len(titulos) != len(self._cfg.encontros):
            QMessageBox.warning(
                parent_widget,
                "Relatório desatualizado",
                "As listas de presença foram alteradas após a geração deste relatório.\n"
                "Clique em 'Validar e Gerar Relatório de Presenças' antes de aplicar justificativas.",
            )
            return
        if col < 2 or col >= 2 + len(titulos):
            return

        item_nome = painel.tabela_matriz.item(row, 0)
        if item_nome is None:
            return
        p = item_nome.data(Qt.ItemDataRole.UserRole)
        idx_enc = col - 2
        if not p or idx_enc >= len(self._cfg.encontros):
            return

        enc_cfg = self._cfg.encontros[idx_enc]
        enc_status = p["encontros"][idx_enc] if idx_enc < len(p.get("encontros", [])) else {}
        status_atual = str(enc_status.get("status", "Ausente")).strip().upper()
        tempo_registrado_seg = tempo_em_segundos(enc_status.get("duracao", "00:00:00"))

        ja_just = status_atual == "JUSTIFICADO"
        just_existente = next(
            (
                j for j in self._cfg.justificativas
                if j.arquivo_encontro == enc_cfg.arquivo
                and (
                    (p.get("email") and j.email.lower() == p["email"].lower())
                    or j.nome.upper() == p["nome"].upper()
                )
            ),
            None,
        )

        tempo_sugerido = (
            just_existente.tempo_abonado_segundos
            if just_existente is not None
            else max(
                calcular_tempo_sugerido_encontro(self._cfg, enc_cfg.arquivo),
                tempo_registrado_seg,
            )
        )

        dlg = _DialogJustificativa(
            nome_participante=p["nome"],
            titulo_encontro=titulos[idx_enc],
            tempo_sugerido_seg=tempo_sugerido,
            motivo_atual=just_existente.motivo if just_existente else "",
            ja_justificado=ja_just,
            tempo_registrado_seg=tempo_registrado_seg if not ja_just else 0,
            status_atual=status_atual,
            parent=parent_widget,
        )
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        if dlg.remover_solicitado:
            cfg_novo = remover_justificativa(
                self._pasta_curso,
                nome=p["nome"],
                email=p.get("email", ""),
                arquivo_encontro=enc_cfg.arquivo,
            )
            self.log_solicitado.emit("info", f"Justificativa removida: {p['nome']} ({enc_cfg.arquivo})")
        else:
            cfg_novo = salvar_justificativa(
                self._pasta_curso,
                nome=p["nome"],
                email=p.get("email", ""),
                arquivo_encontro=enc_cfg.arquivo,
                tempo_abonado_segundos=dlg.obter_tempo_segundos(),
                motivo=dlg.obter_motivo(),
            )
            acao_msg = "Abono complementar aplicado" if status_atual == "PRESENTE" else "Falta justificada"
            self.log_solicitado.emit("sucesso", f"{acao_msg}: {p['nome']} ({enc_cfg.arquivo})")

        self._cfg = cfg_novo
        self.curso_atualizado.emit(cfg_novo)
        self.acao_gerar_relatorio()
