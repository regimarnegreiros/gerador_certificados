"""Widgets e utilitários reutilizáveis de tabela com suporte a coluna congelada e autoexpansão."""

from typing import Dict, Optional

from PySide6.QtCore import QEvent, Qt, QTimer, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QPushButton,
    QSizePolicy,
    QTableView,
    QTableWidget,
    QWidget,
)
import shiboken6


def ajustar_colunas_tabela(
    tabela: QTableWidget,
    larguras_minimas: Optional[Dict[int, int]] = None,
    larguras_maximas: Optional[Dict[int, int]] = None,
    min_padrao: int = 95,
    col_expandir: int = 0,
    altura_linha: int = 32,
    esticar_ultima: bool = False,
    pesos_expansao: Optional[Dict[int, float]] = None,
) -> None:
    """
    Ajusta colunas de QTableWidget preservando larguras mínimas legíveis (evita coluna
    principal esmagada por Stretch em tabelas largas) e distribui largura excedente no viewport.
    """
    qtd_cols = tabela.columnCount()
    if qtd_cols <= 0:
        return

    mins = larguras_minimas or {}
    maxs = larguras_maximas or {}

    tabela.setWordWrap(False)
    tabela.setTextElideMode(Qt.TextElideMode.ElideRight)
    tabela.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
    tabela.verticalHeader().setDefaultSectionSize(altura_linha)

    hdr = tabela.horizontalHeader()
    hdr.setStretchLastSection(esticar_ultima)
    for c in range(qtd_cols):
        hdr.setSectionResizeMode(c, QHeaderView.ResizeMode.Interactive)

    tabela.resizeColumnsToContents()

    total_larg = 0
    larguras: Dict[int, int] = {}
    for c in range(qtd_cols):
        w = tabela.columnWidth(c) + 22
        w = max(mins.get(c, min_padrao), w)
        if c in maxs:
            w = min(maxs[c], w)
        larguras[c] = w
        total_larg += w

    def _aplicar_preenchimento_viewport() -> None:
        if not shiboken6.isValid(tabela) or esticar_ultima:
            return
        larg_vp = tabela.viewport().width()
        total_atual = sum(larguras.values())
        if larg_vp <= total_atual:
            for c, w in larguras.items():
                if tabela.columnWidth(c) != w:
                    tabela.setColumnWidth(c, w)
            return

        extra = larg_vp - total_atual
        pesos = {
            c: float(p)
            for c, p in (pesos_expansao or {col_expandir: 1.0}).items()
            if 0 <= c < qtd_cols and float(p) > 0.0
        }
        if not pesos and 0 <= col_expandir < qtd_cols:
            pesos = {col_expandir: 1.0}
        soma_pesos = sum(pesos.values()) or 1.0

        distribuido = 0
        novas = dict(larguras)
        cols_peso = list(pesos.keys())
        for c in cols_peso:
            parcela = int(extra * (pesos[c] / soma_pesos))
            novas[c] = larguras[c] + parcela
            distribuido += parcela
        if cols_peso and extra > distribuido:
            novas[cols_peso[0]] += extra - distribuido

        for c, w in novas.items():
            if tabela.columnWidth(c) != w:
                tabela.setColumnWidth(c, w)

    for c, w in larguras.items():
        tabela.setColumnWidth(c, w)

    if not esticar_ultima:
        if tabela.isVisible() and tabela.viewport().width() > total_larg:
            _aplicar_preenchimento_viewport()
        else:
            QTimer.singleShot(0, _aplicar_preenchimento_viewport)

class TabelaResponsiva(QTableWidget):
    """QTableWidget que emite sinal após exibida ou redimensionada horizontalmente."""

    redimensionada = Signal()

    def showEvent(self, event) -> None:
        super().showEvent(event)
        QTimer.singleShot(0, self.redimensionada.emit)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        if event is None or event.oldSize().width() != event.size().width():
            QTimer.singleShot(0, self.redimensionada.emit)

class TabelaAutoExpansivel(QTableWidget):
    """QTableWidget que cresce por linhas, repassa rolagem vertical à aba e notifica mudança de largura."""

    redimensionada = Signal()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        if event is not None and event.oldSize().width() != event.size().width():
            QTimer.singleShot(0, self.redimensionada.emit)

    def wheelEvent(self, event) -> None:
        if (
            event is not None
            and self.verticalScrollBarPolicy() == Qt.ScrollBarPolicy.ScrollBarAlwaysOff
            and abs(event.angleDelta().y()) >= abs(event.angleDelta().x())
        ):
            event.ignore()
            return
        super().wheelEvent(event)

class TabelaMatrizNomeCongelado(QTableWidget):
    """QTableWidget com a coluna 0 (Nome) congelada à esquerda durante a rolagem horizontal."""

    def __init__(self, rows: int = 0, cols: int = 0, parent=None):
        super().__init__(rows, cols, parent)
        self._sincronizando_secao = False
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)

        self.view_congelada = QTableView(self)
        self.view_congelada.setObjectName("FrozenTableColumn")
        self.view_congelada.setFrameShape(QFrame.Shape.NoFrame)
        self.view_congelada.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.view_congelada.setAlternatingRowColors(True)
        self.view_congelada.setWordWrap(False)
        self.view_congelada.setTextElideMode(Qt.TextElideMode.ElideRight)
        self.view_congelada.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.view_congelada.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.view_congelada.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.view_congelada.verticalHeader().setVisible(False)
        self.view_congelada.verticalHeader().setDefaultSectionSize(32)
        self.view_congelada.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.view_congelada.setModel(self.model())
        self.view_congelada.setSelectionModel(self.selectionModel())
        self.view_congelada.viewport().installEventFilter(self)
        self.view_congelada.doubleClicked.connect(
            lambda idx: self.cellDoubleClicked.emit(idx.row(), idx.column())
        )
        self.view_congelada.setVisible(False)
        self.viewport().stackUnder(self.view_congelada)

        self.horizontalHeader().sectionResized.connect(self._ao_redimensionar_secao_h)
        self.view_congelada.horizontalHeader().sectionResized.connect(self._ao_redimensionar_congelada_h)
        self.verticalHeader().sectionResized.connect(self._ao_redimensionar_secao_v)
        self.verticalScrollBar().valueChanged.connect(self.view_congelada.verticalScrollBar().setValue)
        self.view_congelada.verticalScrollBar().valueChanged.connect(self.verticalScrollBar().setValue)
        self.horizontalScrollBar().rangeChanged.connect(lambda *_: self._atualizar_geometria_congelada())
        self.verticalScrollBar().rangeChanged.connect(lambda *_: self._atualizar_geometria_congelada())
        self.currentCellChanged.connect(self._garantir_celula_visivel_apos_fixa)

    def eventFilter(self, obj, event) -> bool:
        if (
            shiboken6.isValid(self)
            and shiboken6.isValid(self.view_congelada)
            and obj is self.view_congelada.viewport()
            and event is not None
            and event.type() == QEvent.Type.Wheel
        ):
            self.wheelEvent(event)
            return True
        return super().eventFilter(obj, event)

    def _ao_redimensionar_secao_h(self, indice: int, _antigo: int, novo: int) -> None:
        if indice != 0 or self._sincronizando_secao or not shiboken6.isValid(self.view_congelada):
            return
        self._sincronizando_secao = True
        try:
            self.view_congelada.setColumnWidth(0, max(0, novo))
        finally:
            self._sincronizando_secao = False
        self._atualizar_geometria_congelada()

    def _ao_redimensionar_congelada_h(self, indice: int, _antigo: int, novo: int) -> None:
        if indice != 0 or self._sincronizando_secao:
            return
        self._sincronizando_secao = True
        try:
            self.setColumnWidth(0, max(0, novo))
        finally:
            self._sincronizando_secao = False
        self._atualizar_geometria_congelada()

    def _ao_redimensionar_secao_v(self, linha: int, _antigo: int, novo: int) -> None:
        if shiboken6.isValid(self.view_congelada):
            self.view_congelada.setRowHeight(linha, novo)

    def _garantir_celula_visivel_apos_fixa(self, row: int, col: int, _prev_r: int, _prev_c: int) -> None:
        if col < 1 or row < 0 or self.isColumnHidden(0):
            return
        idx = self.model().index(row, col)
        vr = self.visualRect(idx)
        col0_w = self.columnWidth(0)
        if vr.isValid() and vr.left() < col0_w:
            hsb = self.horizontalScrollBar()
            if hsb is not None and hsb.maximum() > 0:
                hsb.setValue(max(0, hsb.value() - (col0_w - vr.left())))

    def sincronizar_coluna_congelada(self) -> None:
        if not shiboken6.isValid(self) or not shiboken6.isValid(self.view_congelada):
            return
        cols = self.columnCount()
        if cols <= 0:
            self.view_congelada.setVisible(False)
            return

        self.view_congelada.setSelectionBehavior(self.selectionBehavior())
        self.view_congelada.setSelectionMode(self.selectionMode())
        self.view_congelada.setColumnHidden(0, self.isColumnHidden(0))
        for c in range(1, cols):
            self.view_congelada.setColumnHidden(c, True)

        hdr_c = self.view_congelada.horizontalHeader()
        hdr_c.setStretchLastSection(False)
        hdr_c.setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        self.view_congelada.verticalHeader().setDefaultSectionSize(self.verticalHeader().defaultSectionSize())
        for r in range(self.rowCount()):
            h_r = self.rowHeight(r)
            if h_r > 0:
                self.view_congelada.setRowHeight(r, h_r)

        self._sincronizando_secao = True
        try:
            self.view_congelada.setColumnWidth(0, self.columnWidth(0))
        finally:
            self._sincronizando_secao = False

        self._atualizar_geometria_congelada()
        QTimer.singleShot(0, self._atualizar_geometria_congelada)

    def _atualizar_geometria_congelada(self) -> None:
        if not shiboken6.isValid(self) or not shiboken6.isValid(self.view_congelada):
            return
        if self.columnCount() <= 0 or self.isColumnHidden(0):
            self.view_congelada.setVisible(False)
            return

        col0_w = self.columnWidth(0)
        vp_h = self.viewport().height()
        if col0_w <= 0 or vp_h <= 0:
            self.view_congelada.setVisible(False)
            return

        fw = self.frameWidth()
        hdr = self.horizontalHeader()
        hdr_h = hdr.height() if hdr.isVisible() and hdr.height() > 0 else max(30, hdr.sizeHint().height())
        if hdr_h > 0:
            self.view_congelada.horizontalHeader().setFixedHeight(hdr_h)
        # Mantém a borda direita de 2 px exatamente no limite da coluna 0 sem invadir a coluna 1
        self.view_congelada.setGeometry(fw, fw, col0_w, hdr_h + vp_h)
        self.view_congelada.setVisible(True)
        self.view_congelada.raise_()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._atualizar_geometria_congelada()

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self._atualizar_geometria_congelada()
        QTimer.singleShot(0, self._atualizar_geometria_congelada)

def ajustar_altura_tabela_por_linhas(
    tabela: QTableWidget,
    altura_linha: int = 38,
    min_linhas_vazias: int = 2,
) -> int:
    """
    Ajusta a altura fixa da QTableWidget conforme a quantidade de linhas para
    exibir todos os registros sem barra de rolagem vertical interna.
    """
    if not shiboken6.isValid(tabela):
        return 0

    tabela.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
    tabela.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

    hdr = tabela.horizontalHeader()
    alt_hdr = hdr.height() if hdr.isVisible() and hdr.height() > 0 else max(30, hdr.sizeHint().height())

    qtd = tabela.rowCount()
    if qtd > 0:
        alt_linhas = sum(
            tabela.rowHeight(r) if tabela.rowHeight(r) > 0 else altura_linha
            for r in range(qtd)
        )
    else:
        alt_linhas = max(1, min_linhas_vazias) * altura_linha

    hsb = tabela.horizontalScrollBar()
    larg_vp = tabela.viewport().width()
    if hsb is not None and tabela.horizontalScrollBarPolicy() != Qt.ScrollBarPolicy.ScrollBarAlwaysOff:
        if larg_vp > 0 and tabela.columnCount() > 0:
            total_cols = sum(tabela.columnWidth(c) for c in range(tabela.columnCount()))
            precisa_hsb = total_cols > larg_vp
        else:
            precisa_hsb = hsb.isVisible()
    else:
        precisa_hsb = False
    alt_hsb = hsb.sizeHint().height() if precisa_hsb else 0
    moldura = tabela.frameWidth() * 2 + 2
    alt_total = alt_hdr + alt_linhas + alt_hsb + moldura
    if (
        tabela.minimumHeight() != alt_total
        or tabela.maximumHeight() != alt_total
        or tabela.height() != alt_total
    ):
        tabela.setFixedHeight(alt_total)
    return alt_total

def criar_botoes_acao_tabela(
    acoes: list,
    altura_btn: int = 26,
) -> QWidget:
    """Retorna container transparente centralizado para 1 ou mais botões dentro de células."""
    wrap = QWidget()
    wrap.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
    lay = QHBoxLayout(wrap)
    lay.setContentsMargins(6, 2, 6, 2)
    lay.setSpacing(6)
    lay.setAlignment(Qt.AlignmentFlag.AlignCenter)

    botoes = []
    for item in acoes:
        texto, callback = item[0], item[1]
        object_name = item[2] if len(item) > 2 else "TableDangerButton"
        tooltip = item[3] if len(item) > 3 else ""
        btn = QPushButton(texto, wrap)
        btn.setObjectName(object_name)
        btn.setFixedHeight(altura_btn)
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        if tooltip:
            btn.setToolTip(tooltip)
        btn.clicked.connect(callback)
        lay.addWidget(btn)
        botoes.append(btn)

    wrap.botoes = botoes
    if botoes:
        wrap.botao = botoes[0]
    return wrap

def criar_botao_acao_tabela(
    texto: str,
    callback,
    object_name: str = "TableDangerButton",
    altura_btn: int = 26,
) -> QWidget:
    """Retorna container transparente centralizado para um botão dentro de célula de tabela."""
    return criar_botoes_acao_tabela([(texto, callback, object_name)], altura_btn=altura_btn)
