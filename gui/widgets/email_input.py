"""
Campos de e-mail guiados:
- CampoEmailLineEdit: impede espaços e caracteres inválidos na digitação.
- ListaEmailsIgnoradosWidget: cadastro estruturado pessoa por pessoa (+ Adicionar)
  e opção em lote (Adicionar vários...) com filtro automático de endereços válidos.
"""

import re
from typing import List, Sequence, Tuple

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QKeyEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.config import email_parece_valido, normalizar_lista_emails
from gui.theme import aplicar_estado_validacao_campo


_PERMITIDOS_EMAIL = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789._%+-@")


def _extrair_email_limpo(texto: str) -> str:
    bruto = str(texto or "").strip()
    m = re.search(r"<([^>]+)>", bruto)
    if m:
        bruto = m.group(1).strip()
    bruto = "".join(ch for ch in bruto if ch in _PERMITIDOS_EMAIL)
    return bruto.lower()


class CampoEmailLineEdit(QLineEdit):
    """QLineEdit que impede espaços/caracteres inválidos e normaliza endereços."""

    def __init__(self, placeholder: str = "", parent=None):
        super().__init__(parent)
        if placeholder:
            self.setPlaceholderText(placeholder)
        self.editingFinished.connect(self._ao_finalizar)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            super().keyPressEvent(event)
            return

        if event.key() in (
            Qt.Key.Key_Backspace,
            Qt.Key.Key_Delete,
            Qt.Key.Key_Left,
            Qt.Key.Key_Right,
            Qt.Key.Key_Home,
            Qt.Key.Key_End,
            Qt.Key.Key_Tab,
            Qt.Key.Key_Backtab,
            Qt.Key.Key_Return,
            Qt.Key.Key_Enter,
            Qt.Key.Key_Escape,
        ):
            super().keyPressEvent(event)
            return

        txt = event.text()
        if not txt:
            super().keyPressEvent(event)
            return

        # Permite apenas caracteres válidos de endereço de e-mail (e impede duplo '@')
        if all(ch in _PERMITIDOS_EMAIL for ch in txt):
            if "@" in txt and "@" in self.text() and "@" not in self.selectedText():
                event.ignore()
                return
            super().keyPressEvent(event)
            return

        event.ignore()

    def insertFromMimeData(self, source) -> None:
        if source and source.hasText():
            limpo = _extrair_email_limpo(source.text())
            if limpo:
                self.insert(limpo)
            return
        super().insertFromMimeData(source)

    def _ao_finalizar(self) -> None:
        limpo = _extrair_email_limpo(self.text())
        if limpo != self.text():
            self.setText(limpo)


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


class ListaEmailsIgnoradosWidget(QWidget):
    """Lista guiada de e-mails ignorados com inclusão individual (+ Adicionar) e em lote."""

    textChanged = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._emails: List[str] = []
        self._construir_ui()

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        barra = QHBoxLayout()
        barra.setSpacing(6)

        self.txt_novo_email = CampoEmailLineEdit(placeholder="Ex: organizador@anm.gov.br")
        self.txt_novo_email.textChanged.connect(self._ao_editar_novo)
        self.txt_novo_email.returnPressed.connect(self._ao_clicar_adicionar)

        self.btn_adicionar = QPushButton("+ Adicionar")
        self.btn_adicionar.setEnabled(False)
        self.btn_adicionar.setToolTip("Adiciona o e-mail digitado à lista de ignorados")
        self.btn_adicionar.clicked.connect(self._ao_clicar_adicionar)

        self.btn_adicionar_lote = QPushButton("Adicionar vários...")
        self.btn_adicionar_lote.setToolTip("Abre uma janela para colar vários e-mails separados por linha")
        self.btn_adicionar_lote.clicked.connect(self._ao_clicar_adicionar_lote)

        self.btn_limpar_todos = QPushButton("Limpar")
        self.btn_limpar_todos.setToolTip("Remove todos os e-mails ignorados da lista")
        self.btn_limpar_todos.clicked.connect(self._ao_clicar_limpar)
        self.btn_limpar_todos.setVisible(False)

        barra.addWidget(self.txt_novo_email, 1)
        barra.addWidget(self.btn_adicionar)
        barra.addWidget(self.btn_adicionar_lote)
        barra.addWidget(self.btn_limpar_todos)
        layout.addLayout(barra)

        self.lbl_feedback = QLabel("")
        self.lbl_feedback.setWordWrap(True)
        self.lbl_feedback.setVisible(False)
        layout.addWidget(self.lbl_feedback)

        self.lbl_vazio = QLabel("Nenhum e-mail ignorado cadastrado.")
        self.lbl_vazio.setProperty("class", "MutedText")
        layout.addWidget(self.lbl_vazio)

        self.tabela = QTableWidget(0, 2)
        self.tabela.horizontalHeader().setVisible(False)
        self.tabela.verticalHeader().setVisible(False)
        self.tabela.setAlternatingRowColors(True)
        self.tabela.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabela.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.tabela.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.tabela.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Fixed)
        self.tabela.setColumnWidth(1, 88)
        self.tabela.setVisible(False)
        layout.addWidget(self.tabela)

    def _ao_editar_novo(self, texto: str) -> None:
        limpo = _extrair_email_limpo(texto)
        if not limpo:
            aplicar_estado_validacao_campo(self.txt_novo_email, "")
            self.btn_adicionar.setEnabled(False)
            self._mostrar_feedback("", "")
            return

        valido = email_parece_valido(limpo)
        ja_existe = limpo in {e.lower() for e in self._emails}
        self.btn_adicionar.setEnabled(valido and not ja_existe)

        if ja_existe:
            aplicar_estado_validacao_campo(self.txt_novo_email, "warning", "Este e-mail já está na lista.")
            self._mostrar_feedback("aviso", "Este e-mail já foi adicionado à lista.")
        elif valido:
            aplicar_estado_validacao_campo(self.txt_novo_email, "")
            self._mostrar_feedback("", "")
        else:
            aplicar_estado_validacao_campo(
                self.txt_novo_email,
                "warning",
                "Digite no padrão nome@dominio.com para habilitar o botão Adicionar.",
            )
            self._mostrar_feedback("", "")

    def _mostrar_feedback(self, tipo: str, msg: str) -> None:
        if not msg:
            self.lbl_feedback.setVisible(False)
            self.lbl_feedback.setText("")
            return
        cores = {
            "erro": "color: #C62828; font-size: 9pt;",
            "aviso": "color: #B45309; font-size: 9pt;",
            "ok": "color: #168821; font-size: 9pt;",
        }
        self.lbl_feedback.setStyleSheet(cores.get(tipo, "font-size: 9pt;"))
        self.lbl_feedback.setText(msg)
        self.lbl_feedback.setVisible(True)

    def _ao_clicar_adicionar(self) -> None:
        bruto = self.txt_novo_email.text().strip()
        if not bruto:
            return
        ok = self.adicionar_email(bruto)
        if ok:
            self.txt_novo_email.clear()
            self.txt_novo_email.setFocus()
            self._mostrar_feedback("ok", f"E-mail '{_extrair_email_limpo(bruto)}' adicionado.")
        else:
            limpo = _extrair_email_limpo(bruto)
            if limpo in {e.lower() for e in self._emails}:
                self._mostrar_feedback("aviso", f"O e-mail '{limpo}' já consta na lista.")
            else:
                aplicar_estado_validacao_campo(
                    self.txt_novo_email,
                    "invalid",
                    "Digite um e-mail completo no padrão nome@dominio.com.",
                )
                self._mostrar_feedback("erro", "Digite um e-mail completo no padrão nome@dominio.com.")

    def _ao_clicar_adicionar_lote(self) -> None:
        dlg = _DialogLoteEmails(self._emails, parent=self)
        if dlg.exec() == QDialog.DialogCode.Accepted and dlg.emails_aprovados:
            adicionados, ignorados = self.adicionar_em_lote("\n".join(dlg.emails_aprovados))
            if adicionados > 0:
                self._mostrar_feedback(
                    "ok",
                    f"{adicionados} e-mail(s) adicionado(s) à lista"
                    + (f" ({ignorados} ignorado(s))." if ignorados else "."),
                )

    def _ao_clicar_limpar(self) -> None:
        if not self._emails:
            return
        self.definir_emails([])
        self._mostrar_feedback("", "")

    def adicionar_email(self, email_raw: str) -> bool:
        """Adiciona um único e-mail válido à lista sem permitir duplicidades."""
        limpo = _extrair_email_limpo(email_raw)
        if not email_parece_valido(limpo):
            return False
        if limpo in {e.lower() for e in self._emails}:
            return False
        nova = list(self._emails) + [limpo]
        self.definir_emails(nova)
        return True

    def adicionar_em_lote(self, texto_bruto: str) -> Tuple[int, int]:
        """Adiciona vários e-mails válidos separados por linha/vírgula de uma só vez."""
        novos, dups, invs = analisar_lote_emails(texto_bruto, self._emails)
        if novos:
            self.definir_emails(list(self._emails) + novos)
        return len(novos), len(dups) + len(invs)

    def remover_email(self, email_alvo: str) -> None:
        chave = email_alvo.strip().lower()
        nova = [e for e in self._emails if e.strip().lower() != chave]
        if len(nova) != len(self._emails):
            self.definir_emails(nova)

    def obter_emails(self) -> List[str]:
        return list(self._emails)

    def definir_emails(self, emails: Sequence[str], emitir_sinal: bool = True) -> None:
        norm: List[str] = []
        vistos = set()
        for item in emails or []:
            limpo = _extrair_email_limpo(item)
            if not limpo:
                # Preserva endereços legados caso tenham vindo de JSON externo
                raw = str(item or "").strip()
                limpo = raw.lower() if raw else ""
            if limpo and limpo not in vistos:
                vistos.add(limpo)
                norm.append(limpo)

        mudou = norm != self._emails
        self._emails = norm
        self._renderizar_tabela()
        if emitir_sinal and mudou:
            self.textChanged.emit()

    def _renderizar_tabela(self) -> None:
        qtd = len(self._emails)
        self.tabela.setRowCount(0)
        for email in self._emails:
            row = self.tabela.rowCount()
            self.tabela.insertRow(row)
            self.tabela.setRowHeight(row, 36)

            item_em = QTableWidgetItem(email)
            item_em.setFlags(Qt.ItemFlag.ItemIsEnabled)
            self.tabela.setItem(row, 0, item_em)

            btn_rem = QPushButton("Remover")
            btn_rem.setObjectName("DangerButton")
            btn_rem.setFixedHeight(28)
            btn_rem.clicked.connect(lambda _chk=False, alvo=email: self.remover_email(alvo))
            self.tabela.setCellWidget(row, 1, btn_rem)

        self.lbl_vazio.setVisible(qtd == 0)
        self.tabela.setVisible(qtd > 0)
        self.btn_limpar_todos.setVisible(qtd > 0)
        if qtd > 0:
            alt = min(154, qtd * 36 + 6)
            self.tabela.setMinimumHeight(alt)
            self.tabela.setMaximumHeight(alt)

    # Compatibilidade com leituras/escritas em formato texto (ex.: testes ou integrações)
    def setPlainText(self, texto: str) -> None:
        lista = normalizar_lista_emails(texto)
        self.definir_emails(lista, emitir_sinal=True)

    def toPlainText(self) -> str:
        return "\n".join(self._emails)

    def focusOutEvent(self, event) -> None:
        if event is not None:
            super().focusOutEvent(event)
        self.definir_emails(self._emails, emitir_sinal=False)
