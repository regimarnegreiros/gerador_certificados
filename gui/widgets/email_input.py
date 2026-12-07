"""
Campos de e-mail guiados:
- CampoEmailLineEdit: impede espaços e caracteres inválidos na digitação.
- ListaEmailsIgnoradosWidget: cadastro estruturado pessoa por pessoa (+ Adicionar),
  seleção a partir das listas de participantes e inclusão em lote.
"""

import re
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor, QKeyEvent
from PySide6.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QSizePolicy,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from core.config import email_parece_valido, normalizar_lista_emails
from gui.widgets.controls import aplicar_estado_validacao_campo
from gui.widgets.email_dialogs import (
    _DialogLoteEmails,
    _DialogSelecionarDasListas,
    _sem_acentos_lower,
    analisar_lote_emails,
)
from gui.widgets.tables import (
    TabelaAutoExpansivel,
    ajustar_altura_tabela_por_linhas,
    criar_botao_acao_tabela,
)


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


def _extrair_nome_e_email_mapa(texto_bruto: str) -> Dict[str, str]:
    """Extrai pares email -> nome quando informado no formato 'Nome <email>'."""
    mapa: Dict[str, str] = {}
    for trecho in re.split(r"[,;\n]+", str(texto_bruto or "")):
        m = re.search(r"^(.*?)\s*<([^>]+)>", trecho.strip())
        if m:
            nome = " ".join(m.group(1).split()).strip(" \"'")
            email = _extrair_email_limpo(m.group(2))
            if nome and email_parece_valido(email):
                mapa[email] = nome
    return mapa


class ListaEmailsIgnoradosWidget(QWidget):
    """Lista guiada de e-mails ignorados com inclusão individual, por listas e em lote."""

    textChanged = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._emails: List[str] = []
        self._nomes_cache: Dict[str, str] = {}
        self._fornecedor_participantes: Optional[Callable[[], List[Dict[str, Any]]]] = None
        self._construir_ui()

    def definir_fornecedor_participantes(
        self,
        fn: Optional[Callable[[], List[Dict[str, Any]]]],
    ) -> None:
        """Define callback que lista nome/e-mail conhecidos para o seletor de pessoas."""
        self._fornecedor_participantes = fn

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        barra = QHBoxLayout()
        barra.setSpacing(6)

        self.txt_novo_email = CampoEmailLineEdit(placeholder="Ex: organizador@anm.gov.br")
        self.txt_novo_email.setMinimumWidth(190)
        self.txt_novo_email.textChanged.connect(self._ao_editar_novo)
        self.txt_novo_email.returnPressed.connect(self._ao_clicar_adicionar)

        self.btn_adicionar = QPushButton("+ Adicionar")
        self.btn_adicionar.setEnabled(False)
        self.btn_adicionar.setToolTip("Adiciona o e-mail digitado à lista de ignorados")
        self.btn_adicionar.clicked.connect(self._ao_clicar_adicionar)

        self.btn_selecionar_listas = QPushButton("Selecionar das listas...")
        self.btn_selecionar_listas.setToolTip(
            "Busca pelo nome ou e-mail nas listas importadas para ignorar sem precisar digitar"
        )
        self.btn_selecionar_listas.clicked.connect(self._ao_clicar_selecionar_listas)

        self.btn_adicionar_lote = QPushButton("Adicionar vários...")
        self.btn_adicionar_lote.setToolTip("Abre uma janela para colar vários e-mails separados por linha")
        self.btn_adicionar_lote.clicked.connect(self._ao_clicar_adicionar_lote)

        self.btn_limpar_todos = QPushButton("Limpar")
        self.btn_limpar_todos.setObjectName("TableDangerHoverButton")
        self.btn_limpar_todos.setToolTip("Remove todos os e-mails ignorados da lista")
        self.btn_limpar_todos.clicked.connect(self._ao_clicar_limpar)
        self.btn_limpar_todos.setVisible(False)

        barra.addWidget(self.txt_novo_email, 1)
        barra.addWidget(self.btn_adicionar)
        barra.addWidget(self.btn_selecionar_listas)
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

        self.tabela = TabelaAutoExpansivel(0, 3)
        self.tabela.setHorizontalHeaderLabels(["Nome", "E-mail", "Ação"])
        self.tabela.horizontalHeader().setVisible(True)
        self.tabela.verticalHeader().setVisible(False)
        self.tabela.verticalHeader().setDefaultSectionSize(38)
        self.tabela.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.tabela.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.tabela.setAlternatingRowColors(True)
        self.tabela.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabela.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.tabela.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.tabela.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.tabela.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Fixed)
        self.tabela.setColumnWidth(2, 96)
        self.tabela.redimensionada.connect(self._ajustar_altura_tabela)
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

    def _ao_clicar_selecionar_listas(self) -> None:
        participantes = (
            self._fornecedor_participantes()
            if self._fornecedor_participantes is not None
            else []
        )
        for p in participantes:
            em = str(p.get("email", "")).strip().lower()
            nm = str(p.get("nome", "")).strip()
            if em and nm:
                self._nomes_cache[em] = nm
        dlg = _DialogSelecionarDasListas(participantes, self._emails, parent=self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            selecionados = dlg.obter_emails_selecionados()
            if selecionados:
                adicionados, _ = self.adicionar_em_lote("\n".join(selecionados))
                if adicionados > 0:
                    self._mostrar_feedback(
                        "ok",
                        f"{adicionados} pessoa(s) das listas adicionada(s) aos e-mails ignorados.",
                    )

    def _ao_clicar_limpar(self) -> None:
        if not self._emails:
            return
        self.definir_emails([])
        self._mostrar_feedback("", "")

    def adicionar_email(self, email_raw: str) -> bool:
        """Adiciona um único e-mail válido à lista sem permitir duplicidades."""
        self._nomes_cache.update(_extrair_nome_e_email_mapa(email_raw))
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
        self._nomes_cache.update(_extrair_nome_e_email_mapa(texto_bruto))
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

    def _resolver_mapa_nomes(self) -> Dict[str, str]:
        nomes = dict(self._nomes_cache)
        if self._fornecedor_participantes is not None:
            try:
                for p in self._fornecedor_participantes() or []:
                    em = str(p.get("email", "")).strip().lower()
                    nm = str(p.get("nome", "")).strip()
                    if em and nm:
                        nomes[em] = nm
            except Exception:
                pass
        return nomes

    def _renderizar_tabela(self) -> None:
        qtd = len(self._emails)
        nomes = self._resolver_mapa_nomes() if qtd > 0 else {}
        self.tabela.setRowCount(0)
        for email in self._emails:
            row = self.tabela.rowCount()
            self.tabela.insertRow(row)
            self.tabela.setRowHeight(row, 38)

            nome_exibir = nomes.get(email.lower(), "")
            item_nome = QTableWidgetItem(nome_exibir or "— (não encontrado nas listas)")
            item_nome.setFlags(Qt.ItemFlag.ItemIsEnabled)
            if not nome_exibir:
                item_nome.setForeground(QColor("#64748B"))

            item_em = QTableWidgetItem(email)
            item_em.setFlags(Qt.ItemFlag.ItemIsEnabled)

            self.tabela.setItem(row, 0, item_nome)
            self.tabela.setItem(row, 1, item_em)

            btn_wrap = criar_botao_acao_tabela(
                "Remover",
                lambda _chk=False, alvo=email: self.remover_email(alvo),
                object_name="TableDangerHoverButton",
            )
            self.tabela.setCellWidget(row, 2, btn_wrap)

        self.lbl_vazio.setVisible(qtd == 0)
        self.tabela.setVisible(qtd > 0)
        self.btn_limpar_todos.setVisible(qtd > 0)
        self._ajustar_altura_tabela()
        if qtd > 0:
            QTimer.singleShot(0, self._ajustar_altura_tabela)

    def _ajustar_altura_tabela(self) -> None:
        if not shiboken6.isValid(self) or not hasattr(self, "tabela"):
            return
        if self.tabela.rowCount() > 0:
            ajustar_altura_tabela_por_linhas(self.tabela, altura_linha=38, min_linhas_vazias=1)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self._ajustar_altura_tabela()
        if self.tabela.rowCount() > 0:
            QTimer.singleShot(0, self._ajustar_altura_tabela)

    # Compatibilidade com leituras/escritas em formato texto (ex.: testes ou integrações)
    def setPlainText(self, texto: str) -> None:
        self._nomes_cache.update(_extrair_nome_e_email_mapa(texto))
        lista = normalizar_lista_emails(texto)
        self.definir_emails(lista, emitir_sinal=True)

    def toPlainText(self) -> str:
        return "\n".join(self._emails)

    def focusOutEvent(self, event) -> None:
        if event is not None:
            super().focusOutEvent(event)
        self.definir_emails(self._emails, emitir_sinal=False)
