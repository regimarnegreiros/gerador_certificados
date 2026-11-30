"""
Campo de e-mail guiado: impede espaços e caracteres inválidos na digitação
e normaliza endereços (incluindo 'Nome <email>') ao colar ou sair do campo.
"""

import re

from PySide6.QtCore import Qt
from PySide6.QtGui import QKeyEvent
from PySide6.QtWidgets import QLineEdit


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
