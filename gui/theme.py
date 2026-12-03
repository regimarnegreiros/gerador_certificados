"""
Tema visual institucional da Agência Nacional de Mineração (ANM) - DIVCAM/SGP.
Estilo QSS plano e leve (sem animações, sombras ou transparências pesadas)
forçando esquema claro independente do tema escuro do Windows 10/11.
"""

from pathlib import Path
import sys
from typing import Dict, Optional

from PySide6.QtCore import QEvent, QObject, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QDoubleSpinBox,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QTableView,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)
import shiboken6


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
    """Gera a folha de estilo institucional com URLs resolvidas para ícones locais."""
    seta_cima = _url_icone("arrow_up.png")
    seta_baixo = _url_icone("arrow_down.png")

    return f"""
QWidget {{
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 10pt;
    color: {COR_TEXTO};
}}

QMainWindow, QDialog {{
    background-color: {COR_FUNDO_GERAL};
}}

/* Menus contextuais e dicas sempre em modo claro */
QMenu {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid {COR_BORDA};
    color: {COR_TEXTO};
    padding: 4px;
}}
QMenu::item {{
    padding: 6px 18px;
    border-radius: 3px;
}}
QMenu::item:selected {{
    background-color: #E8F0FE;
    color: {COR_AZUL_MARINHO};
}}
QToolTip {{
    background-color: {COR_SUPERFICIE};
    color: {COR_TEXTO};
    border: 1px solid {COR_BORDA};
    padding: 4px 6px;
}}

/* Cabeçalho institucional */
#HeaderBar {{
    background-color: {COR_AZUL_MARINHO};
    border-bottom: 3px solid {COR_OURO_GOV};
}}
#HeaderTitle {{
    color: #FFFFFF;
    font-size: 13pt;
    font-weight: 700;
}}
#HeaderSubtitle {{
    color: #CBD5E1;
    font-size: 9pt;
}}

/* Sidebar */
#SidebarPanel {{
    background-color: {COR_SUPERFICIE};
    border-right: 1px solid {COR_BORDA};
}}
#SidebarSectionTitle {{
    color: {COR_AZUL_MARINHO};
    font-size: 9.5pt;
    font-weight: 700;
    padding-top: 4px;
}}

/* Lista de cursos na sidebar */
QListWidget#CourseList {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid {COR_BORDA};
    border-radius: 4px;
    outline: none;
}}
QListWidget#CourseList::item {{
    padding: 7px 10px;
    border-bottom: 1px solid #EEF2F6;
    color: {COR_TEXTO};
}}
QListWidget#CourseList::item:selected {{
    background-color: #E8F0FE;
    color: {COR_AZUL_MARINHO};
    border-left: 3px solid {COR_AZUL_PRIMARIO};
    font-weight: 600;
}}
QListWidget#CourseList::item:hover:!selected {{
    background-color: #F8FAFC;
}}

/* Cards, ScrollAreas e painéis */
QScrollArea {{
    background-color: transparent;
    border: none;
}}
QScrollArea > QWidget > QWidget, #ScrollAreaContent {{
    background-color: {COR_FUNDO_GERAL};
}}
QAbstractScrollArea::corner {{
    background-color: #F1F5F9;
    border: none;
}}
QFrame.Card {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid {COR_BORDA};
    border-radius: 6px;
}}
QLabel.SectionHeader {{
    color: {COR_AZUL_EXCEL};
    font-size: 11pt;
    font-weight: 700;
}}
QLabel.MutedText {{
    color: {COR_TEXTO_SUAVE};
    font-size: 9pt;
}}

/* Barras de rolagem claras e discretas */
QScrollBar:vertical {{
    background-color: #F1F5F9;
    width: 11px;
    margin: 0px;
    border-radius: 5px;
}}
QScrollBar::handle:vertical {{
    background-color: #CBD5E1;
    min-height: 28px;
    margin: 2px;
    border-radius: 4px;
}}
QScrollBar::handle:vertical:hover {{
    background-color: #94A3B8;
}}
QScrollBar::handle:vertical:pressed {{
    background-color: #64748B;
}}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical,
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{
    background: transparent;
    height: 0px;
    border: none;
}}

QScrollBar:horizontal {{
    background-color: #F1F5F9;
    height: 11px;
    margin: 0px;
    border-radius: 5px;
}}
QScrollBar::handle:horizontal {{
    background-color: #CBD5E1;
    min-width: 28px;
    margin: 2px;
    border-radius: 4px;
}}
QScrollBar::handle:horizontal:hover {{
    background-color: #94A3B8;
}}
QScrollBar::handle:horizontal:pressed {{
    background-color: #64748B;
}}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal,
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{
    background: transparent;
    width: 0px;
    border: none;
}}

/* Inputs */
QLineEdit, QPlainTextEdit, QTextEdit, QSpinBox, QDoubleSpinBox, QTimeEdit, QComboBox {{
    background-color: {COR_SUPERFICIE};
    color: {COR_TEXTO};
    border: 1px solid {COR_BORDA};
    border-radius: 4px;
    padding: 5px 8px;
    selection-background-color: {COR_AZUL_PRIMARIO};
    selection-color: #FFFFFF;
}}
QSpinBox, QDoubleSpinBox, QTimeEdit {{
    padding-right: 20px;
}}
QLineEdit:focus, QPlainTextEdit:focus, QTextEdit:focus, QSpinBox:focus, QDoubleSpinBox:focus, QTimeEdit:focus, QComboBox:focus {{
    border: 1px solid {COR_AZUL_PRIMARIO};
}}
QLineEdit[invalid="true"], QPlainTextEdit[invalid="true"], QSpinBox[invalid="true"], QDoubleSpinBox[invalid="true"], QTimeEdit[invalid="true"] {{
    border: 1.5px solid {COR_ERRO};
    background-color: #FFF5F5;
}}
QLineEdit[warning="true"], QPlainTextEdit[warning="true"], QSpinBox[warning="true"], QDoubleSpinBox[warning="true"], QTimeEdit[warning="true"] {{
    border: 1.5px solid {COR_AMBAR_ANM};
    background-color: #FFFBEB;
}}

/* Botão de calendário e popup QCalendarWidget */
QToolButton#CalendarButton {{
    background-color: #F1F5F9;
    border: 1px solid {COR_BORDA};
    border-radius: 4px;
    padding: 4px;
}}
QToolButton#CalendarButton:hover {{
    background-color: #E2E8F0;
    border-color: #B6C4D4;
}}
QFrame#HorarioContainer {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid {COR_BORDA};
    border-radius: 4px;
}}
QFrame#HorarioContainer:focus-within {{
    border: 1px solid {COR_AZUL_PRIMARIO};
}}
QLineEdit#HorarioInnerInput {{
    border: none;
    background: transparent;
    padding: 2px 6px;
}}
QToolButton#HorarioSpinUp, QToolButton#HorarioSpinDown {{
    background-color: #F1F5F9;
    border: none;
    border-left: 1px solid {COR_BORDA};
    padding: 0px;
}}
QToolButton#HorarioSpinUp {{
    border-bottom: 1px solid {COR_BORDA};
    border-top-right-radius: 3px;
}}
QToolButton#HorarioSpinDown {{
    border-bottom-right-radius: 3px;
}}
QToolButton#HorarioSpinUp:hover, QToolButton#HorarioSpinDown:hover {{
    background-color: #E2E8F0;
}}
QToolButton#HorarioSpinUp:pressed, QToolButton#HorarioSpinDown:pressed {{
    background-color: #CBD5E1;
}}
QFrame#CalendarPopup {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid #94A3B8;
    border-radius: 6px;
}}
QCalendarWidget QWidget {{
    alternate-background-color: #F8FAFC;
    background-color: {COR_SUPERFICIE};
    color: {COR_TEXTO};
}}
QCalendarWidget QWidget#qt_calendar_navigationbar {{
    background-color: {COR_AZUL_MARINHO};
    padding: 4px;
}}
QCalendarWidget QToolButton {{
    color: #FFFFFF;
    background-color: transparent;
    border: none;
    border-radius: 4px;
    padding: 4px 8px;
    font-weight: 600;
}}
QCalendarWidget QToolButton:hover {{
    background-color: #1F4E78;
}}
QCalendarWidget QToolButton::menu-indicator {{
    image: none;
}}
QCalendarWidget QSpinBox {{
    color: #FFFFFF;
    background-color: #1F4E78;
    border: 1px solid #3B6E9C;
    border-radius: 3px;
    padding: 2px 6px;
}}
QCalendarWidget QAbstractItemView:enabled {{
    background-color: {COR_SUPERFICIE};
    color: {COR_TEXTO};
    selection-background-color: {COR_AZUL_PRIMARIO};
    selection-color: #FFFFFF;
    outline: none;
}}
QCalendarWidget QAbstractItemView:disabled {{
    color: #94A3B8;
}}

/* Botões e setas dos SpinBox */
QSpinBox::up-button, QDoubleSpinBox::up-button, QTimeEdit::up-button {{
    subcontrol-origin: border;
    subcontrol-position: top right;
    width: 18px;
    background-color: #F1F5F9;
    border-left: 1px solid {COR_BORDA};
    border-bottom: 1px solid {COR_BORDA};
    border-top-right-radius: 3px;
}}
QSpinBox::up-button:hover, QDoubleSpinBox::up-button:hover, QTimeEdit::up-button:hover {{
    background-color: #E2E8F0;
}}
QSpinBox::up-button:pressed, QDoubleSpinBox::up-button:pressed, QTimeEdit::up-button:pressed {{
    background-color: #CBD5E1;
}}
QSpinBox::down-button, QDoubleSpinBox::down-button, QTimeEdit::down-button {{
    subcontrol-origin: border;
    subcontrol-position: bottom right;
    width: 18px;
    background-color: #F1F5F9;
    border-left: 1px solid {COR_BORDA};
    border-bottom-right-radius: 3px;
}}
QSpinBox::down-button:hover, QDoubleSpinBox::down-button:hover, QTimeEdit::down-button:hover {{
    background-color: #E2E8F0;
}}
QSpinBox::down-button:pressed, QDoubleSpinBox::down-button:pressed, QTimeEdit::down-button:pressed {{
    background-color: #CBD5E1;
}}
QSpinBox::up-arrow, QDoubleSpinBox::up-arrow, QTimeEdit::up-arrow {{
    image: url("{seta_cima}");
    width: 8px;
    height: 8px;
}}
QSpinBox::down-arrow, QDoubleSpinBox::down-arrow, QTimeEdit::down-arrow {{
    image: url("{seta_baixo}");
    width: 8px;
    height: 8px;
}}

/* ComboBox seta e lista suspensa */
QComboBox::drop-down {{
    subcontrol-origin: padding;
    subcontrol-position: top right;
    width: 24px;
    border-left: 1px solid {COR_BORDA};
    background-color: #F1F5F9;
    border-top-right-radius: 3px;
    border-bottom-right-radius: 3px;
}}
QComboBox::drop-down:hover {{
    background-color: #E2E8F0;
}}
QComboBox::down-arrow {{
    image: url("{seta_baixo}");
    width: 10px;
    height: 10px;
}}
QComboBox QAbstractItemView {{
    background-color: {COR_SUPERFICIE};
    color: {COR_TEXTO};
    border: 1px solid {COR_BORDA};
    selection-background-color: #E8F0FE;
    selection-color: {COR_AZUL_MARINHO};
    outline: none;
}}

/* RadioButtons */
QRadioButton {{
    spacing: 8px;
    color: {COR_TEXTO};
    background-color: transparent;
}}
QRadioButton::indicator {{
    width: 14px;
    height: 14px;
    border-radius: 8px;
    border: 1px solid #94A3B8;
    background-color: {COR_SUPERFICIE};
}}
QRadioButton::indicator:hover {{
    border-color: {COR_AZUL_PRIMARIO};
}}
QRadioButton::indicator:checked {{
    width: 6px;
    height: 6px;
    border-radius: 8px;
    border: 5px solid {COR_AZUL_PRIMARIO};
    background-color: {COR_SUPERFICIE};
}}

/* Botões */
QPushButton {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid {COR_BORDA};
    border-radius: 4px;
    padding: 6px 12px;
    font-weight: 600;
    color: {COR_TEXTO};
}}
QPushButton:hover {{
    background-color: #F1F5F9;
    border-color: #B6C4D4;
}}
QPushButton:disabled {{
    color: #94A3B8;
    background-color: #F8FAFC;
    border-color: #E2E8F0;
}}
QPushButton#PrimaryButton {{
    background-color: {COR_AZUL_PRIMARIO};
    border: 1px solid {COR_AZUL_PRIMARIO};
    color: #FFFFFF;
}}
QPushButton#PrimaryButton:hover {{
    background-color: {COR_AZUL_PRIMARIO_HOVER};
}}
QPushButton#PrimaryButton:disabled {{
    background-color: #CBD5E1;
    border-color: #CBD5E1;
    color: #64748B;
}}
QPushButton#SuccessOutlineButton {{
    background-color: #ECFDF5;
    border: 1px solid {COR_SUCESSO};
    color: {COR_SUCESSO};
}}
QPushButton#SuccessOutlineButton:hover {{
    background-color: #D1FAE5;
}}
QPushButton#SuccessOutlineButton:disabled {{
    background-color: #F8FAFC;
    border-color: #E2E8F0;
    color: #94A3B8;
}}
QPushButton#SuccessSolidButton {{
    background-color: {COR_SUCESSO};
    border: 1px solid {COR_SUCESSO};
    color: #FFFFFF;
}}
QPushButton#SuccessSolidButton:hover {{
    background-color: #13701C;
    border-color: #13701C;
}}
QPushButton#WarningPrimaryButton {{
    background-color: {COR_AMBAR_ANM};
    border: 1px solid #B45309;
    color: #FFFFFF;
}}
QPushButton#WarningPrimaryButton:hover {{
    background-color: #B45309;
    border-color: #92400E;
}}
QPushButton#WarningPrimaryButton:disabled {{
    background-color: #CBD5E1;
    border-color: #CBD5E1;
    color: #64748B;
}}
QPushButton#SuccessSolidButton:disabled {{
    background-color: #CBD5E1;
    border-color: #CBD5E1;
    color: #64748B;
}}
QLabel#SaveFeedbackLabel {{
    border-radius: 10px;
    padding: 3px 10px;
    font-size: 8.5pt;
    font-weight: 600;
}}
QLabel#SaveFeedbackLabel[estado="salvo"] {{
    background-color: {COR_SUCESSO_FUNDO};
    color: {COR_SUCESSO};
    border: 1px solid #9AE6B4;
}}
QLabel#SaveFeedbackLabel[estado="sujo"] {{
    background-color: {COR_AVISO_FUNDO};
    color: {COR_AVISO};
    border: 1px solid #F6AD55;
}}
QLabel#SaveFeedbackLabel[estado="limpo"] {{
    background-color: #F1F5F9;
    color: {COR_TEXTO_SUAVE};
    border: 1px solid {COR_BORDA};
}}
QPushButton#TagChipButton {{
    background-color: #EFF6FF;
    border: 1px solid #BFDBFE;
    border-radius: 11px;
    color: {COR_AZUL_PRIMARIO};
    padding: 3px 10px;
    font-size: 8.5pt;
    font-weight: 600;
}}
QPushButton#TagChipButton:hover {{
    background-color: #DBEAFE;
    border-color: #93C5FD;
}}
QPushButton#DangerButton {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid #FCA5A5;
    color: {COR_ERRO};
}}
QPushButton#DangerButton:hover {{
    background-color: {COR_ERRO_FUNDO};
}}
QPushButton#TableDangerButton {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid #FCA5A5;
    border-radius: 4px;
    color: {COR_ERRO};
    padding: 2px 10px;
    font-size: 9pt;
    font-weight: 600;
}}
QPushButton#TableDangerButton:hover {{
    background-color: {COR_ERRO_FUNDO};
}}
QPushButton#TableDangerHoverButton {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid {COR_BORDA};
    border-radius: 4px;
    color: {COR_TEXTO_SUAVE};
    padding: 2px 10px;
    font-size: 8.5pt;
    font-weight: 600;
}}
QPushButton#TableDangerHoverButton:hover {{
    background-color: {COR_ERRO_FUNDO};
    border-color: #FCA5A5;
    color: {COR_ERRO};
}}
QPushButton#TablePrimaryButton {{
    background-color: #EFF6FF;
    border: 1px solid #93C5FD;
    border-radius: 4px;
    color: {COR_AZUL_PRIMARIO};
    padding: 2px 10px;
    font-size: 9pt;
    font-weight: 600;
}}
QPushButton#TablePrimaryButton:hover {{
    background-color: #DBEAFE;
}}
QPushButton#TableSecondaryButton {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid {COR_BORDA};
    border-radius: 4px;
    color: {COR_TEXTO};
    padding: 2px 10px;
    font-size: 9pt;
    font-weight: 600;
}}
QPushButton#TableSecondaryButton:hover {{
    background-color: #F1F5F9;
    border-color: #B6C4D4;
}}

/* Abas principais */
QTabWidget::pane {{
    border: 1px solid {COR_BORDA};
    background-color: {COR_SUPERFICIE};
    border-radius: 4px;
}}
QTabBar::tab {{
    background-color: #E9EFF6;
    color: {COR_TEXTO_SUAVE};
    padding: 7px 9px;
    font-size: 9.5pt;
    margin-right: 2px;
    border-top-left-radius: 4px;
    border-top-right-radius: 4px;
    border: 1px solid {COR_BORDA};
    border-bottom: none;
    font-weight: 600;
}}
QTabBar::tab:selected {{
    background-color: {COR_SUPERFICIE};
    color: {COR_AZUL_PRIMARIO};
    border-top: 3px solid {COR_AZUL_PRIMARIO};
}}
QTabBar::tab:hover:!selected {{
    background-color: #DDE7F3;
}}

/* Tabelas */
QTableWidget, QTableView {{
    background-color: {COR_SUPERFICIE};
    alternate-background-color: #F8FAFC;
    border: 1px solid {COR_BORDA};
    gridline-color: #E2E8F0;
    selection-background-color: #DCE8FA;
    selection-color: {COR_AZUL_MARINHO};
    color: {COR_TEXTO};
}}
QTableWidget::item, QTableView::item {{
    padding: 2px 10px;
}}
QTableView#FrozenTableColumn {{
    border: none;
    border-right: 2px solid #94A3B8;
}}
QCheckBox {{
    color: {COR_TEXTO};
    spacing: 6px;
}}
QHeaderView::section {{
    background-color: {COR_AZUL_EXCEL};
    color: #FFFFFF;
    padding: 7px 10px;
    border: none;
    border-right: 1px solid #2C6291;
    font-weight: 600;
}}

/* DropZone */
QFrame#DropZone {{
    background-color: #F8FAFC;
    border: 1px dashed #94A3B8;
    border-radius: 6px;
}}
QFrame#DropZone[state="loaded"] {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid #BBF7D0;
    border-left: 4px solid {COR_SUCESSO};
}}
QFrame#DropZone[dragging="true"] {{
    background-color: #E8F0FE;
    border: 2px dashed {COR_AZUL_PRIMARIO};
}}

/* Barra de progresso */
QProgressBar {{
    border: 1px solid {COR_BORDA};
    border-radius: 4px;
    background-color: #E2E8F0;
    text-align: center;
    height: 18px;
    font-size: 8.5pt;
    font-weight: 600;
    color: {COR_TEXTO};
}}
QProgressBar::chunk {{
    background-color: {COR_AZUL_PRIMARIO};
    border-radius: 3px;
}}

/* =========================================================================
   INDICADOR DE AMBIENTE (HEADER), BANNERS E MODAL DE DIAGNÓSTICO
   ========================================================================= */
#EnvStatusButton {{
    border-radius: 14px;
    padding: 5px 14px;
    font-weight: 600;
    font-size: 8.5pt;
    border: 1px solid #60A5FA;
    background-color: #132C57;
    color: #E2E8F0;
}}
#EnvStatusButton:hover {{
    background-color: #1C3E7A;
}}
#EnvStatusButton[nivel="OK"] {{
    background-color: #0E3A36;
    border: 1px solid #34D399;
    color: #ECFDF5;
}}
#EnvStatusButton[nivel="OK"]:hover {{
    background-color: #14524C;
    border-color: #6EE7B7;
    color: #FFFFFF;
}}
#EnvStatusButton[nivel="AVISO"] {{
    background-color: #452708;
    border: 1px solid #FBBF24;
    color: #FEF3C7;
}}
#EnvStatusButton[nivel="AVISO"]:hover {{
    background-color: #5C350B;
}}
#EnvStatusButton[nivel="ERRO"] {{
    background-color: #5C1418;
    border: 1px solid #F87171;
    color: #FEE2E2;
}}
#EnvStatusButton[nivel="ERRO"]:hover {{
    background-color: #7A1A20;
}}

QFrame#BannerDiagnostico {{
    border-radius: 6px;
    border: 1px solid {COR_BORDA};
    background-color: {COR_SUPERFICIE};
}}
QFrame#BannerDiagnostico[nivel="OK"] {{
    background-color: #F8FAFC;
    border: 1px solid {COR_BORDA};
}}
QFrame#BannerDiagnostico[nivel="AVISO"] {{
    background-color: {COR_AVISO_FUNDO};
    border: 1px solid #F6AD55;
}}
QFrame#BannerDiagnostico[nivel="ERRO"] {{
    background-color: {COR_ERRO_FUNDO};
    border: 1px solid #FC8181;
}}
QFrame#BannerDesatualizado {{
    background-color: {COR_AVISO_FUNDO};
    border: 1px solid #F6AD55;
    border-left: 4px solid {COR_AMBAR_ANM};
    border-radius: 6px;
}}
QLabel#BannerDesatualizadoTitulo {{
    color: {COR_AVISO};
    font-weight: 700;
    font-size: 9.5pt;
    background: transparent;
    border: none;
}}
QLabel#BannerDesatualizadoMsg {{
    color: {COR_TEXTO};
    font-size: 9pt;
    background: transparent;
    border: none;
}}

QFrame#DiagItemCard {{
    background-color: {COR_SUPERFICIE};
    border: 1px solid {COR_BORDA};
    border-radius: 6px;
}}
QFrame#DiagItemCard[nivel="OK"] {{
    border-left: 4px solid {COR_SUCESSO};
}}
QFrame#DiagItemCard[nivel="AVISO"] {{
    border-left: 4px solid {COR_AMBAR_ANM};
}}
QFrame#DiagItemCard[nivel="ERRO"] {{
    border-left: 4px solid {COR_ERRO};
}}

QLabel#DiagBadge, QLabel#TaskStatusBadge, QLabel#CourseStatusBadge, QLabel#OutputStatusChip {{
    border-radius: 10px;
    padding: 3px 10px;
    font-weight: 700;
    font-size: 8pt;
}}
QLabel#DiagBadge[nivel="OK"], QLabel#TaskStatusBadge[nivel="OK"], QLabel#CourseStatusBadge[nivel="OK"], QLabel#OutputStatusChip[nivel="OK"] {{
    background-color: {COR_SUCESSO_FUNDO};
    color: {COR_SUCESSO};
    border: 1px solid #9AE6B4;
}}
QLabel#DiagBadge[nivel="AVISO"], QLabel#TaskStatusBadge[nivel="AVISO"], QLabel#CourseStatusBadge[nivel="AVISO"] {{
    background-color: {COR_AVISO_FUNDO};
    color: {COR_AVISO};
    border: 1px solid #F6AD55;
}}
QLabel#DiagBadge[nivel="ERRO"], QLabel#TaskStatusBadge[nivel="ERRO"] {{
    background-color: {COR_ERRO_FUNDO};
    color: {COR_ERRO};
    border: 1px solid #FC8181;
}}
QLabel#CourseStatusBadge[nivel="INFO"] {{
    background-color: #EFF6FF;
    color: {COR_AZUL_PRIMARIO};
    border: 1px solid #BFDBFE;
}}
QLabel#OutputStatusChip[nivel="PENDENTE"] {{
    background-color: #F1F5F9;
    color: {COR_TEXTO_SUAVE};
    border: 1px solid {COR_BORDA};
}}
"""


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


class SemScrollWheelMixin:
    """Impede alteração de valores pela roda do mouse, mantendo digitação e setas."""

    def wheelEvent(self, event) -> None:
        if event is not None:
            event.ignore()


class SpinBoxSemScroll(SemScrollWheelMixin, QSpinBox):
    """QSpinBox exclusivo para digitação ou clique/tecla nas setas (sem scroll)."""


class DoubleSpinBoxSemScroll(SemScrollWheelMixin, QDoubleSpinBox):
    """QDoubleSpinBox exclusivo para digitação ou clique/tecla nas setas (sem scroll)."""


class ComboBoxSemScroll(SemScrollWheelMixin, QComboBox):
    """QComboBox que ignora rolagem do mouse para evitar troca acidental da seleção."""


def repolish_widget(widget) -> None:
    """Reaplica o stylesheet do widget após alterar propriedades dinâmicas (ex.: 'nivel', 'invalid')."""
    if widget is None:
        return
    widget.style().unpolish(widget)
    widget.style().polish(widget)


def aplicar_estado_validacao_campo(widget, estado: str, mensagem: str = "") -> None:
    """
    Aplica destaque visual de validação ('invalid', 'warning' ou '') via QSS
    em campos de entrada e atualiza o tooltip explicativo.
    """
    widget.setProperty("invalid", "true" if estado == "invalid" else "false")
    widget.setProperty("warning", "true" if estado == "warning" else "false")
    widget.setToolTip(mensagem or "")
    repolish_widget(widget)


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


class ControladorBotaoSalvar(QObject):
    """Gerencia o indicativo tradicional de alterações pendentes e confirmação breve ao salvar."""

    def __init__(
        self,
        botao: QPushButton,
        label_status: Optional[QLabel],
        texto_base: str,
        texto_salvo: str = "✓ Salvo!",
        duracao_flash_ms: int = 1200,
        parent: Optional[QObject] = None,
    ):
        super().__init__(parent or botao)
        self.botao = botao
        self.label_status = label_status
        self._texto_base = texto_base
        self._texto_salvo = texto_salvo
        self._alterado = False
        self._em_flash = False
        self._habilitado = True

        self._timer_flash = QTimer(self)
        self._timer_flash.setSingleShot(True)
        self._timer_flash.timeout.connect(self._ao_expirar_flash)
        self._duracao_flash_ms = duracao_flash_ms

        larg_min = max(botao.sizeHint().width() + 14, 155)
        self.botao.setMinimumWidth(larg_min)
        if self.label_status is not None:
            self.label_status.setObjectName("SaveFeedbackLabel")
            self.label_status.setVisible(False)
        self._aplicar_visual()

    def definir_alterado(self, alterado: bool, habilitado: Optional[bool] = None) -> None:
        if habilitado is not None:
            self._habilitado = bool(habilitado)
        self._alterado = bool(alterado)
        if self._alterado and self._em_flash:
            self._timer_flash.stop()
            self._em_flash = False
        self._aplicar_visual()

    def marcar_salvo(self) -> None:
        self._alterado = False
        self._em_flash = True
        self._timer_flash.start(self._duracao_flash_ms)
        self._aplicar_visual()

    def resetar(self, habilitado: Optional[bool] = None) -> None:
        if habilitado is not None:
            self._habilitado = bool(habilitado)
        self._timer_flash.stop()
        self._alterado = False
        self._em_flash = False
        self._aplicar_visual()

    def _ao_expirar_flash(self) -> None:
        if not shiboken6.isValid(self) or not shiboken6.isValid(self.botao):
            return
        self._em_flash = False
        self._aplicar_visual()

    def _aplicar_visual(self) -> None:
        if not shiboken6.isValid(self.botao):
            return
        self.botao.setEnabled(self._habilitado)

        if self._em_flash:
            self.botao.setText(self._texto_salvo)
            self.botao.setObjectName("SuccessSolidButton")
        elif self._alterado:
            self.botao.setText(f"{self._texto_base} *")
            self.botao.setObjectName("SuccessSolidButton")
        else:
            self.botao.setText(self._texto_base)
            self.botao.setObjectName("SuccessOutlineButton")
        repolish_widget(self.botao)

        if self.label_status is not None and shiboken6.isValid(self.label_status):
            if self._alterado:
                self.label_status.setText("● Alterações não salvas")
                self.label_status.setProperty("estado", "sujo")
                self.label_status.setVisible(True)
            else:
                self.label_status.setText("")
                self.label_status.setProperty("estado", "limpo")
                self.label_status.setVisible(False)
            repolish_widget(self.label_status)


class BannerAvisoDesatualizadoWidget(QFrame):
    """Faixa âmbar de alerta quando alterações anteriores exigem nova geração."""

    solicitar_acao = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("BannerDesatualizado")
        self.setVisible(False)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(12, 8, 12, 8)
        layout.setSpacing(12)

        col_txt = QVBoxLayout()
        col_txt.setSpacing(2)

        self.lbl_titulo = QLabel("")
        self.lbl_titulo.setObjectName("BannerDesatualizadoTitulo")
        self.lbl_titulo.setWordWrap(True)

        self.lbl_mensagem = QLabel("")
        self.lbl_mensagem.setObjectName("BannerDesatualizadoMsg")
        self.lbl_mensagem.setWordWrap(True)

        col_txt.addWidget(self.lbl_titulo)
        col_txt.addWidget(self.lbl_mensagem)

        self.btn_acao = QPushButton("")
        self.btn_acao.setProperty("class", "Secondary")
        self.btn_acao.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_acao.setVisible(False)
        self.btn_acao.clicked.connect(self.solicitar_acao.emit)

        layout.addLayout(col_txt, 1)
        layout.addWidget(self.btn_acao, 0, Qt.AlignmentFlag.AlignVCenter)

    def exibir_aviso(
        self,
        titulo: str,
        mensagem: str,
        texto_acao: str = "",
    ) -> None:
        """Exibe a faixa com título, detalhamento das alterações e botão opcional."""
        self.lbl_titulo.setText(f"⚠ {titulo}")
        self.lbl_mensagem.setText(mensagem)
        tem_btn = bool(str(texto_acao or "").strip())
        self.btn_acao.setText(texto_acao)
        self.btn_acao.setVisible(tem_btn)
        self.setVisible(True)

    def ocultar(self) -> None:
        """Oculta a faixa quando os artefatos estiverem sincronizados."""
        self.setVisible(False)
        self.lbl_titulo.setText("")
        self.lbl_mensagem.setText("")
        self.btn_acao.setVisible(False)
