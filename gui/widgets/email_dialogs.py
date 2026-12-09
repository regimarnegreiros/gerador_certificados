"""
Diálogos auxiliares para seleção e inclusão em lote de e-mails ignorados.
"""

import re
from typing import Any, Dict, List, Sequence, Tuple
import unicodedata

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QTableWidgetItem,
    QVBoxLayout,
)

from core.config import email_parece_valido
from gui.widgets.tables import TabelaResponsiva, ajustar_colunas_tabela


def analisar_lote_emails(
    texto_bruto: str,
    existentes: Sequence[str] = (),
) -> Tuple[List[str], List[str], List[str]]:
    """
    Analisa texto em lote (um por linha ou separados por vírgula/ponto e vírgula) e separa em:
    (novos_validos, ja_cadastrados, invalidos).
    """
    chaves_existentes = {e.strip().lower() for e in existentes if e.strip()}
    vistos_novos = set()
    novos_validos: List[str] = []
    duplicados: List[str] = []
    invalidos: List[str] = []

    for bruto in re.split(r"[,;\n]+", str(texto_bruto or "")):
        item = bruto.strip()
        if not item:
            continue
        m = re.search(r"<([^>]+)>", item)
        cand = (m.group(1).strip() if m else item).lower()
        cand_sem_espacos = "".join(cand.split())
        if not email_parece_valido(cand_sem_espacos):
            invalidos.append(item)
            continue
        if cand_sem_espacos in chaves_existentes or cand_sem_espacos in vistos_novos:
            duplicados.append(cand_sem_espacos)
            continue
        vistos_novos.add(cand_sem_espacos)
        novos_validos.append(cand_sem_espacos)

    return novos_validos, duplicados, invalidos


class _DialogLoteEmails(QDialog):
    """Diálogo opcional para adicionar vários e-mails ignorados separados por linha."""

    def __init__(self, existentes: Sequence[str], parent=None):
        super().__init__(parent)
        self._existentes = list(existentes)
        self.emails_aprovados: List[str] = []

        self.setWindowTitle("Adicionar Vários E-mails — ANM")
        self.setMinimumWidth(480)
        self.setMinimumHeight(320)

        layout = QVBoxLayout(self)
        layout.setSpacing(8)

        lbl = QLabel(
            "Cole ou digite os e-mails separados por linha (ou vírgula). "
            "Apenas endereços válidos e ainda não cadastrados serão adicionados:"
        )
        lbl.setWordWrap(True)
        layout.addWidget(lbl)

        self.txt_lote = QPlainTextEdit()
        self.txt_lote.setPlaceholderText(
            "organizador1@anm.gov.br\n"
            "organizador2@anm.gov.br\n"
            "apoio@anm.gov.br"
        )
        self.txt_lote.textChanged.connect(self._atualizar_previa)
        layout.addWidget(self.txt_lote, 1)

        self.lbl_previa = QLabel("Cole ou digite ao menos um e-mail válido para habilitar.")
        self.lbl_previa.setProperty("class", "MutedText")
        self.lbl_previa.setWordWrap(True)
        layout.addWidget(self.lbl_previa)

        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.btn_confirmar = box.button(QDialogButtonBox.StandardButton.Ok)
        self.btn_confirmar.setText("Adicionar todos")
        self.btn_confirmar.setObjectName("PrimaryButton")
        self.btn_confirmar.setEnabled(False)
        box.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        box.accepted.connect(self._ao_aceitar)
        box.rejected.connect(self.reject)
        layout.addWidget(box)

    def _atualizar_previa(self) -> None:
        novos, dups, invs = analisar_lote_emails(self.txt_lote.toPlainText(), self._existentes)
        self.emails_aprovados = novos

        partes: List[str] = []
        if novos:
            partes.append(f"{len(novos)} novo(s) e-mail(s) válido(s)")
        if dups:
            partes.append(f"{len(dups)} já cadastrado(s)")
        if invs:
            amostra = invs[0][:32]
            partes.append(f"{len(invs)} inválido(s) ignorado(s) (ex.: '{amostra}')")

        self.btn_confirmar.setEnabled(len(novos) > 0)
        self.btn_confirmar.setText(f"Adicionar ({len(novos)})" if novos else "Adicionar todos")

        if not partes:
            self.lbl_previa.setStyleSheet("")
            self.lbl_previa.setText("Cole ou digite ao menos um e-mail válido para habilitar.")
        elif invs and not novos:
            self.lbl_previa.setStyleSheet("color: #C62828; font-size: 9pt;")
            self.lbl_previa.setText("Nenhum e-mail válido detectado. " + " • ".join(partes))
        elif invs:
            self.lbl_previa.setStyleSheet("color: #B45309; font-size: 9pt;")
            self.lbl_previa.setText(" • ".join(partes))
        else:
            self.lbl_previa.setStyleSheet("color: #168821; font-size: 9pt;")
            self.lbl_previa.setText(" • ".join(partes))

    def _ao_aceitar(self) -> None:
        self._atualizar_previa()
        if self.emails_aprovados:
            self.accept()


def _sem_acentos_lower(texto: str) -> str:
    nfkd = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch)).lower().strip()


class _DialogSelecionarDasListas(QDialog):
    """Diálogo com busca e seleção múltipla por nome ou e-mail a partir das listas."""

    def __init__(
        self,
        participantes: Sequence[Dict[str, Any]],
        ignorados_atuais: Sequence[str],
        parent=None,
    ):
        super().__init__(parent)
        self._participantes = list(participantes)
        self._ja_ignorados = {e.strip().lower() for e in ignorados_atuais if e.strip()}
        self._marcados: set[str] = set()
        self._preenchendo = False

        self.setWindowTitle("Selecionar Pessoas das Listas — ANM")
        self.setWindowFlag(Qt.WindowType.WindowMaximizeButtonHint)
        self.resize(700, 470)

        layout = QVBoxLayout(self)
        layout.setSpacing(8)

        lbl_info = QLabel(
            "Se não souber o endereço de e-mail, pesquise pelo nome e marque as pessoas "
            "das listas (Convidados / Presenças / Servidores) que não devem receber certificado:"
        )
        lbl_info.setWordWrap(True)
        layout.addWidget(lbl_info)

        filtros = QHBoxLayout()
        filtros.setSpacing(8)

        self.txt_busca = QLineEdit()
        self.txt_busca.setPlaceholderText("Buscar por nome, e-mail ou origem...")
        self.txt_busca.textChanged.connect(self._renderizar_linhas)

        self.cmb_escopo = QComboBox()
        self.cmb_escopo.addItem("Listas do curso (Convidados / Presenças)", userData="curso")
        self.cmb_escopo.addItem("Todas as fontes (inclui Servidores)", userData="todos")

        tem_do_curso = any(bool(p.get("do_curso")) for p in self._participantes)
        tem_fora_curso = any(not bool(p.get("do_curso")) for p in self._participantes)
        if not tem_do_curso and tem_fora_curso:
            self.cmb_escopo.setCurrentIndex(1)
        self.cmb_escopo.setVisible(tem_fora_curso)
        self.cmb_escopo.currentIndexChanged.connect(self._renderizar_linhas)

        filtros.addWidget(self.txt_busca, 1)
        filtros.addWidget(self.cmb_escopo)
        layout.addLayout(filtros)

        acoes_sel = QHBoxLayout()
        self.btn_marcar_visiveis = QPushButton("Marcar visíveis")
        self.btn_marcar_visiveis.clicked.connect(self._ao_marcar_visiveis)
        self.btn_desmarcar_todos = QPushButton("Limpar seleção")
        self.btn_desmarcar_todos.clicked.connect(self._ao_desmarcar_todos)
        self.lbl_resumo_sel = QLabel("0 selecionada(s)")
        self.lbl_resumo_sel.setProperty("class", "MutedText")

        acoes_sel.addWidget(self.btn_marcar_visiveis)
        acoes_sel.addWidget(self.btn_desmarcar_todos)
        acoes_sel.addStretch(1)
        acoes_sel.addWidget(self.lbl_resumo_sel)
        layout.addLayout(acoes_sel)

        self.lbl_sem_dados = QLabel(
            "Nenhuma pessoa com e-mail válido foi localizada ainda nas listas do curso.\n"
            "Importe a Lista de Convidados (.csv) ou Listas de Presença na Aba 1."
        )
        self.lbl_sem_dados.setProperty("class", "MutedText")
        self.lbl_sem_dados.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_sem_dados.setWordWrap(True)
        layout.addWidget(self.lbl_sem_dados)

        self.tabela_pessoas = TabelaResponsiva(0, 4)
        self.tabela_pessoas.setHorizontalHeaderLabels(["", "Nome", "E-mail", "Origem / Situação"])
        self.tabela_pessoas.setAlternatingRowColors(True)
        self.tabela_pessoas.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabela_pessoas.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabela_pessoas.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.tabela_pessoas.verticalHeader().setVisible(False)
        self.tabela_pessoas.itemChanged.connect(self._ao_alterar_item_tabela)
        self.tabela_pessoas.cellClicked.connect(self._ao_clicar_linha)
        self.tabela_pessoas.redimensionada.connect(self._ajustar_colunas)
        layout.addWidget(self.tabela_pessoas, 1)

        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.btn_confirmar = box.button(QDialogButtonBox.StandardButton.Ok)
        self.btn_confirmar.setText("Adicionar selecionados")
        self.btn_confirmar.setObjectName("PrimaryButton")
        self.btn_confirmar.setEnabled(False)
        box.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        layout.addWidget(box)

        self._renderizar_linhas()

    def _renderizar_linhas(self) -> None:
        termo = _sem_acentos_lower(self.txt_busca.text())
        escopo = self.cmb_escopo.currentData() or "curso"

        filtrados: List[Dict[str, Any]] = []
        for p in self._participantes:
            if escopo == "curso" and not p.get("do_curso"):
                continue
            alvo_busca = _sem_acentos_lower(f"{p.get('nome', '')} {p.get('email', '')} {p.get('origem', '')}")
            if termo and termo not in alvo_busca:
                continue
            filtrados.append(p)

        tem_algum_disponivel = len(self._participantes) > 0
        self.lbl_sem_dados.setVisible(not tem_algum_disponivel)
        self.tabela_pessoas.setVisible(tem_algum_disponivel)
        self.btn_marcar_visiveis.setEnabled(tem_algum_disponivel)
        self.btn_desmarcar_todos.setEnabled(len(self._marcados) > 0)

        self._preenchendo = True
        try:
            self.tabela_pessoas.setRowCount(0)
            for p in filtrados:
                email = str(p.get("email", "")).strip().lower()
                nome = str(p.get("nome", "")).strip()
                origem = str(p.get("origem", "")).strip()
                ja_ign = email in self._ja_ignorados

                row = self.tabela_pessoas.rowCount()
                self.tabela_pessoas.insertRow(row)

                item_chk = QTableWidgetItem("")
                item_chk.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                item_chk.setData(Qt.ItemDataRole.UserRole, email)
                if ja_ign:
                    item_chk.setFlags(Qt.ItemFlag.ItemIsEnabled)
                    item_chk.setCheckState(Qt.CheckState.Checked)
                else:
                    item_chk.setFlags(
                        Qt.ItemFlag.ItemIsEnabled
                        | Qt.ItemFlag.ItemIsSelectable
                        | Qt.ItemFlag.ItemIsUserCheckable
                    )
                    item_chk.setCheckState(
                        Qt.CheckState.Checked if email in self._marcados else Qt.CheckState.Unchecked
                    )

                item_nome = QTableWidgetItem(nome)
                item_email = QTableWidgetItem(email)
                item_origem = QTableWidgetItem(f"{origem} (já ignorado)" if ja_ign else origem)

                for it in (item_nome, item_email, item_origem):
                    it.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
                    if ja_ign:
                        it.setForeground(QColor("#94A3B8"))

                self.tabela_pessoas.setItem(row, 0, item_chk)
                self.tabela_pessoas.setItem(row, 1, item_nome)
                self.tabela_pessoas.setItem(row, 2, item_email)
                self.tabela_pessoas.setItem(row, 3, item_origem)
        finally:
            self._preenchendo = False

        self._ajustar_colunas()
        self._atualizar_contador()

    def _ajustar_colunas(self) -> None:
        ajustar_colunas_tabela(
            self.tabela_pessoas,
            larguras_minimas={0: 36, 1: 210, 2: 205, 3: 135},
            larguras_maximas={0: 44},
            col_expandir=1,
            altura_linha=30,
        )

    def _ao_alterar_item_tabela(self, item: QTableWidgetItem) -> None:
        if self._preenchendo or item.column() != 0:
            return
        email = str(item.data(Qt.ItemDataRole.UserRole) or "").strip().lower()
        if not email or email in self._ja_ignorados:
            return
        if item.checkState() == Qt.CheckState.Checked:
            self._marcados.add(email)
        else:
            self._marcados.discard(email)
        self._atualizar_contador()

    def _ao_clicar_linha(self, row: int, col: int) -> None:
        if col == 0:
            return
        item_chk = self.tabela_pessoas.item(row, 0)
        if item_chk is None or not (item_chk.flags() & Qt.ItemFlag.ItemIsUserCheckable):
            return
        novo = (
            Qt.CheckState.Unchecked
            if item_chk.checkState() == Qt.CheckState.Checked
            else Qt.CheckState.Checked
        )
        item_chk.setCheckState(novo)

    def _ao_marcar_visiveis(self) -> None:
        for row in range(self.tabela_pessoas.rowCount()):
            it = self.tabela_pessoas.item(row, 0)
            if it is not None and (it.flags() & Qt.ItemFlag.ItemIsUserCheckable):
                it.setCheckState(Qt.CheckState.Checked)

    def _ao_desmarcar_todos(self) -> None:
        self._marcados.clear()
        self._preenchendo = True
        try:
            for row in range(self.tabela_pessoas.rowCount()):
                it = self.tabela_pessoas.item(row, 0)
                if it is not None and (it.flags() & Qt.ItemFlag.ItemIsUserCheckable):
                    it.setCheckState(Qt.CheckState.Unchecked)
        finally:
            self._preenchendo = False
        self._atualizar_contador()

    def _atualizar_contador(self) -> None:
        qtd = len(self._marcados)
        self.lbl_resumo_sel.setText(f"{qtd} selecionada(s)")
        self.btn_confirmar.setEnabled(qtd > 0)
        self.btn_confirmar.setText(
            f"Adicionar selecionados ({qtd})" if qtd > 0 else "Adicionar selecionados"
        )
        self.btn_desmarcar_todos.setEnabled(qtd > 0)

    def obter_emails_selecionados(self) -> List[str]:
        ordem = [str(p.get("email", "")).strip().lower() for p in self._participantes]
        return [e for e in ordem if e in self._marcados]
