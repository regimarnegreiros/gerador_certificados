"""Painel interativo da matriz de presenças, diálogo de justificativa e visão ampliada (Aba 3)."""

import re
from typing import Any, Dict, Optional, Tuple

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
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.presenca import segundos_em_formato_digital
from gui.widgets.expanded_dialog import DialogVisualizacaoExpandida
from gui.widgets.tables import TabelaMatrizNomeCongelado, ajustar_colunas_tabela
from gui.widgets.time_input import CampoDuracaoTimeEdit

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

class _DialogMatrizExpandida(DialogVisualizacaoExpandida):
    """Janela maximizada/ampliada para conferência ampla da matriz de presenças e faltas."""

    def __init__(
        self,
        matriz: Dict[str, Any],
        resumo_texto: str,
        tem_relatorio: bool,
        estado_inicial: Dict[str, Any],
        parent=None,
    ):
        painel = _PainelMatrizPresencas(permitir_expandir=False)
        super().__init__(
            "Revisão Ampliada de Presenças e Justificativas — ANM",
            resumo_texto,
            painel,
            mostrar_status_extra=True,
            parent=parent,
        )
        self.painel.aplicar_estado(estado_inicial, renderizar_agora=False)
        self.painel.definir_matriz(matriz, tem_relatorio=tem_relatorio)

    def atualizar_conteudo(self, matriz: Dict[str, Any], resumo_texto: str, tem_relatorio: bool) -> None:
        self.lbl_resumo.setText(resumo_texto)
        self.painel.definir_matriz(matriz, tem_relatorio=tem_relatorio)

    def definir_ocupado(self, ocupado: bool) -> None:
        self.lbl_status_proc.setText("⏳ Recalculando planilha e atualizando tabela..." if ocupado else "")
        self.lbl_status_proc.setVisible(ocupado)
        self.painel.btn_justificar.setEnabled((not ocupado) and self.painel._tem_relatorio)
