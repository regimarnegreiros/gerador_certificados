"""
Tema visual institucional da Agência Nacional de Mineração (ANM) - DIVCAM/SGP.
Estilo QSS plano e leve (sem animações, sombras ou transparências pesadas)
forçando esquema claro independente do tema escuro do Windows 10/11.
"""

from pathlib import Path
import sys
from typing import Dict

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication

from gui.widgets.controls import (
    BannerAvisoDesatualizadoWidget,
    ComboBoxSemScroll,
    ControladorBotaoSalvar,
    DoubleSpinBoxSemScroll,
    SemScrollWheelMixin,
    SpinBoxSemScroll,
    aplicar_estado_validacao_campo,
    repolish_widget,
)
from gui.widgets.tables import (
    TabelaAutoExpansivel,
    TabelaMatrizNomeCongelado,
    TabelaResponsiva,
    ajustar_altura_tabela_por_linhas,
    ajustar_colunas_tabela,
    criar_botao_acao_tabela,
    criar_botoes_acao_tabela,
)


COR_AZUL_MARINHO = "#071D41"
COR_AZUL_EXCEL = "#1F4E78"
COR_AZUL_PRIMARIO = "#1351B4"
COR_AZUL_PRIMARIO_HOVER = "#0C3D8A"
COR_AMBAR_ANM = "#D97706"
COR_OURO_GOV = "#FFD000"
COR_FUNDO_GERAL = "#F4F6F9"
COR_SUPERFICIE = "#FFFFFF"
COR_BORDA = "#D6DEE8"
COR_TEXTO = "#1E293B"
COR_TEXTO_SUAVE = "#5A6B7F"
COR_SUCESSO = "#168821"
COR_SUCESSO_FUNDO = "#E8F5E9"
COR_AVISO = "#B45309"
COR_AVISO_FUNDO = "#FEF3C7"
COR_ERRO = "#C62828"
COR_ERRO_FUNDO = "#FFEBEE"

_TOKENS_CORES_QSS: Dict[str, str] = {
    "@COR_AZUL_MARINHO@": COR_AZUL_MARINHO,
    "@COR_AZUL_EXCEL@": COR_AZUL_EXCEL,
    "@COR_AZUL_PRIMARIO@": COR_AZUL_PRIMARIO,
    "@COR_AZUL_PRIMARIO_HOVER@": COR_AZUL_PRIMARIO_HOVER,
    "@COR_AMBAR_ANM@": COR_AMBAR_ANM,
    "@COR_OURO_GOV@": COR_OURO_GOV,
    "@COR_FUNDO_GERAL@": COR_FUNDO_GERAL,
    "@COR_SUPERFICIE@": COR_SUPERFICIE,
    "@COR_BORDA@": COR_BORDA,
    "@COR_TEXTO@": COR_TEXTO,
    "@COR_TEXTO_SUAVE@": COR_TEXTO_SUAVE,
    "@COR_SUCESSO@": COR_SUCESSO,
    "@COR_SUCESSO_FUNDO@": COR_SUCESSO_FUNDO,
    "@COR_AVISO@": COR_AVISO,
    "@COR_AVISO_FUNDO@": COR_AVISO_FUNDO,
    "@COR_ERRO@": COR_ERRO,
    "@COR_ERRO_FUNDO@": COR_ERRO_FUNDO,
}


def _resolver_pasta_assets_gui() -> Path:
    if getattr(sys, "frozen", False):
        base = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
        candidato = base / "gui" / "assets"
        if candidato.exists():
            return candidato
    return Path(__file__).resolve().parent / "assets"


def _url_icone(nome: str) -> str:
    caminho = _resolver_pasta_assets_gui() / nome
    return caminho.resolve().as_posix()


def construir_qss_anm() -> str:
    """Carrega a folha de estilo institucional (anm.qss) com tokens e ícones resolvidos."""
    qss_path = _resolver_pasta_assets_gui() / "anm.qss"
    qss = qss_path.read_text(encoding="utf-8")
    substituicoes = {
        "@URL_SETA_CIMA@": _url_icone("arrow_up.png"),
        "@URL_SETA_BAIXO@": _url_icone("arrow_down.png"),
        **_TOKENS_CORES_QSS,
    }
    for token, valor in substituicoes.items():
        qss = qss.replace(token, valor)
    return qss


QSS_ANM = construir_qss_anm()


def _criar_paleta_clara() -> QPalette:
    """Constroi QPalette clara explícita para impedir herança de tema escuro do Windows."""
    pal = QPalette()
    pal.setColor(QPalette.ColorRole.Window, QColor(COR_FUNDO_GERAL))
    pal.setColor(QPalette.ColorRole.WindowText, QColor(COR_TEXTO))
    pal.setColor(QPalette.ColorRole.Base, QColor(COR_SUPERFICIE))
    pal.setColor(QPalette.ColorRole.AlternateBase, QColor("#F8FAFC"))
    pal.setColor(QPalette.ColorRole.ToolTipBase, QColor(COR_SUPERFICIE))
    pal.setColor(QPalette.ColorRole.ToolTipText, QColor(COR_TEXTO))
    pal.setColor(QPalette.ColorRole.Text, QColor(COR_TEXTO))
    pal.setColor(QPalette.ColorRole.Button, QColor("#F1F5F9"))
    pal.setColor(QPalette.ColorRole.ButtonText, QColor(COR_TEXTO))
    pal.setColor(QPalette.ColorRole.BrightText, QColor("#FFFFFF"))
    pal.setColor(QPalette.ColorRole.Highlight, QColor(COR_AZUL_PRIMARIO))
    pal.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFFFFF"))
    pal.setColor(QPalette.ColorRole.PlaceholderText, QColor("#94A3B8"))
    return pal


def aplicar_tema_anm(app: QApplication) -> None:
    """Aplica esquema claro forçado e estilo plano institucional ANM/DIVCAM na aplicação Qt."""
    try:
        hints = app.styleHints()
        if hasattr(hints, "setColorScheme"):
            hints.setColorScheme(Qt.ColorScheme.Light)
    except Exception:
        pass
    app.setStyle("Fusion")
    app.setPalette(_criar_paleta_clara())
    app.setStyleSheet(construir_qss_anm())


__all__ = [
    "COR_AMBAR_ANM",
    "COR_AVISO",
    "COR_AVISO_FUNDO",
    "COR_AZUL_EXCEL",
    "COR_AZUL_MARINHO",
    "COR_AZUL_PRIMARIO",
    "COR_AZUL_PRIMARIO_HOVER",
    "COR_BORDA",
    "COR_ERRO",
    "COR_ERRO_FUNDO",
    "COR_FUNDO_GERAL",
    "COR_OURO_GOV",
    "COR_SUCESSO",
    "COR_SUCESSO_FUNDO",
    "COR_SUPERFICIE",
    "COR_TEXTO",
    "COR_TEXTO_SUAVE",
    "QSS_ANM",
    "aplicar_tema_anm",
    "construir_qss_anm",
    "_criar_paleta_clara",
    "_resolver_pasta_assets_gui",
    "_url_icone",
    # Re-exports retrocompatíveis de gui.widgets.tables e gui.widgets.controls
    "BannerAvisoDesatualizadoWidget",
    "ComboBoxSemScroll",
    "ControladorBotaoSalvar",
    "DoubleSpinBoxSemScroll",
    "SemScrollWheelMixin",
    "SpinBoxSemScroll",
    "TabelaAutoExpansivel",
    "TabelaMatrizNomeCongelado",
    "TabelaResponsiva",
    "ajustar_altura_tabela_por_linhas",
    "ajustar_colunas_tabela",
    "aplicar_estado_validacao_campo",
    "criar_botao_acao_tabela",
    "criar_botoes_acao_tabela",
    "repolish_widget",
]
