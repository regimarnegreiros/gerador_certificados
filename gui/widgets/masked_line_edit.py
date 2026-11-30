"""
Base compartilhada para campos QLineEdit com máscara dinâmica, bloqueio de caracteres
inválidos na digitação e auto-correção ao colar ou concluir a edição.
"""

from typing import Callable, Optional, Sequence

from PySide6.QtCore import Qt
from PySide6.QtGui import QKeyEvent
from PySide6.QtWidgets import QLineEdit


class CampoMascaradoBase(QLineEdit):
    """QLineEdit guiado que impede caracteres fora do padrão e formata em tempo real."""

    def __init__(
        self,
        *,
        separador: str,
        separadores_alternativos: Sequence[str],
        max_digitos: int,
        corrigir_fn: Callable[[str, str], str],
        permitir_vazio: bool = True,
        passo_fn: Optional[Callable[[int], None]] = None,
        parent=None,
    ):
        super().__init__(parent)
        self._separador = separador
        self._seps_alternativos = tuple(separadores_alternativos)
        self._max_digitos = max_digitos
        self._corrigir_fn = corrigir_fn
        self._permitir_vazio = permitir_vazio
        self._passo_fn = passo_fn
        self._apagando = False
        self._bloqueando_edicao = False
        self._ultimo_valido = ""

        self.textEdited.connect(self._ao_editar_texto)
        self.editingFinished.connect(self._ao_finalizar_edicao)

    def registrar_valor_valido(self, valor: str) -> None:
        """Atualiza o último valor válido conhecido (usado para restauração segura)."""
        self._ultimo_valido = valor.strip()

    def setText(self, text: str) -> None:
        texto = str(text or "")
        super().setText(texto)
        limpo = texto.strip()
        if limpo:
            try:
                norm = self._corrigir_fn(limpo, self._ultimo_valido)
                if norm == limpo:
                    self._ultimo_valido = norm
            except Exception:
                pass
        else:
            self._ultimo_valido = ""

    def keyPressEvent(self, event: QKeyEvent) -> None:
        key = event.key()
        mods = event.modifiers()

        if mods & Qt.KeyboardModifier.ControlModifier:
            self._apagando = False
            super().keyPressEvent(event)
            return

        if key in (Qt.Key.Key_Up, Qt.Key.Key_Down) and self._passo_fn is not None:
            self._passo_fn(1 if key == Qt.Key.Key_Up else -1)
            event.accept()
            return

        if key in (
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
            self._apagando = key in (Qt.Key.Key_Backspace, Qt.Key.Key_Delete)
            super().keyPressEvent(event)
            return

        self._apagando = False
        txt = event.text()
        if not txt:
            super().keyPressEvent(event)
            return

        if txt == self._separador or txt in self._seps_alternativos:
            self._ao_teclar_separador()
            event.accept()
            return

        if txt.isdigit():
            super().keyPressEvent(event)
            return

        # Bloqueia letras, acentos, espaços e símbolos estranhos na hora da digitação
        event.ignore()

    def insertFromMimeData(self, source) -> None:
        if source and source.hasText():
            colado = source.text().strip()
            corrigido = self._corrigir_fn(colado, self._ultimo_valido)
            if corrigido:
                self._bloqueando_edicao = True
                try:
                    super().setText(corrigido)
                    self.setCursorPosition(len(corrigido))
                finally:
                    self._bloqueando_edicao = False
                self._ultimo_valido = corrigido
                self.textEdited.emit(corrigido)
            return
        super().insertFromMimeData(source)

    def _ao_teclar_separador(self) -> None:
        """Padroniza segmento parcial antes de um separador (ex.: '8:' -> '08:', '2/' -> '02/')."""
        pos = self.cursorPosition()
        atual = self.text()
        antes = atual[:pos]
        if antes.endswith(self._separador):
            return
        partes = antes.split(self._separador)
        ultima = "".join(ch for ch in partes[-1] if ch.isdigit())
        if not ultima:
            return
        if len(ultima) == 1:
            partes[-1] = "0" + ultima
        antes_norm = self._separador.join(partes) + self._separador
        novo = self._formatar_digitos("".join(ch for ch in (antes_norm + atual[pos:]) if ch.isdigit()), preservar_barra_final=True)
        self._aplicar_texto_com_cursor(novo, len(antes_norm))

    def _ao_editar_texto(self, texto_bruto: str) -> None:
        if self._bloqueando_edicao or self._apagando:
            return
        pos = self.cursorPosition()
        digitos_antes = sum(1 for ch in texto_bruto[:pos] if ch.isdigit())
        digitos = "".join(ch for ch in texto_bruto if ch.isdigit())[: self._max_digitos]
        novo, extra_antes = self._formatar_enquanto_digita(digitos, digitos_antes)
        novo_cursor = self._cursor_apos_digitos(novo, extra_antes)
        if novo != texto_bruto:
            self._aplicar_texto_com_cursor(novo, novo_cursor)

    def _aplicar_texto_com_cursor(self, texto: str, pos_cursor: int) -> None:
        self._bloqueando_edicao = True
        try:
            super().setText(texto)
            self.setCursorPosition(max(0, min(len(texto), pos_cursor)))
        finally:
            self._bloqueando_edicao = False

    @staticmethod
    def _cursor_apos_digitos(texto: str, qtd_digitos: int) -> int:
        if qtd_digitos <= 0:
            return 0
        cont = 0
        for idx, ch in enumerate(texto):
            if ch.isdigit():
                cont += 1
                if cont >= qtd_digitos:
                    pos = idx + 1
                    while pos < len(texto) and not texto[pos].isdigit():
                        pos += 1
                    return pos
        return len(texto)

    def _formatar_digitos(self, digitos: str, preservar_barra_final: bool = False) -> str:
        raise NotImplementedError

    def _formatar_enquanto_digita(self, digitos: str, digitos_antes: int) -> tuple[str, int]:
        return self._formatar_digitos(digitos), digitos_antes

    def corrigir_agora(self) -> str:
        """Força normalização/correção automática imediata do valor atual."""
        bruto = self.text().strip()
        if not bruto:
            if self._permitir_vazio:
                self._ultimo_valido = ""
                return ""
            if self._ultimo_valido:
                self._aplicar_texto_com_cursor(self._ultimo_valido, len(self._ultimo_valido))
            return self.text().strip()

        corrigido = self._corrigir_fn(bruto, self._ultimo_valido)
        if corrigido:
            if corrigido != bruto:
                self._aplicar_texto_com_cursor(corrigido, len(corrigido))
            self._ultimo_valido = corrigido
            return corrigido

        if self._permitir_vazio:
            self._aplicar_texto_com_cursor("", 0)
            self._ultimo_valido = ""
            return ""
        if self._ultimo_valido:
            self._aplicar_texto_com_cursor(self._ultimo_valido, len(self._ultimo_valido))
        return self.text().strip()

    def _ao_finalizar_edicao(self) -> None:
        self.corrigir_agora()
