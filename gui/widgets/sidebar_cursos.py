"""Widgets da barra lateral de recursos globais / lista de cursos e diálogo de criação de curso."""

from typing import Any, Dict, List, Optional

from PySide6.QtCore import QRect, QSize, Qt, Signal
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QVBoxLayout,
)

from gui.widgets.drop_zone import DropZoneWidget


class DialogNovoCurso(QDialog):
    """Diálogo modal para informar o nome oficial ao criar um novo curso."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Novo Curso — ANM")
        self.setMinimumWidth(420)
        self._construir_ui()

    def _construir_ui(self) -> None:
        v = QVBoxLayout(self)
        v.setSpacing(10)

        lbl_prompt = QLabel("Digite o nome oficial do curso (como aparecerá no certificado):")
        lbl_prompt.setWordWrap(True)
        v.addWidget(lbl_prompt)

        self.txt_nome = QLineEdit()
        self.txt_nome.setPlaceholderText("Ex: Gestão Estratégica e Integridade na ANM")
        v.addWidget(self.txt_nome)

        self.lbl_dica = QLabel("Preencha o nome do curso para habilitar a criação.")
        self.lbl_dica.setProperty("class", "MutedText")
        v.addWidget(self.lbl_dica)

        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.btn_criar = box.button(QDialogButtonBox.StandardButton.Ok)
        self.btn_criar.setText("Criar Curso")
        self.btn_criar.setObjectName("PrimaryButton")
        self.btn_criar.setEnabled(False)
        box.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        v.addWidget(box)

        self.txt_nome.textChanged.connect(self._ao_digitar_nome)
        self.txt_nome.setFocus()

    def _ao_digitar_nome(self, raw: str) -> None:
        limpo_ini = raw.replace("\r", " ").replace("\n", " ").lstrip()
        if limpo_ini != raw:
            self.txt_nome.setText(limpo_ini)
            return
        valido = bool(limpo_ini.strip())
        self.btn_criar.setEnabled(valido)
        self.lbl_dica.setText("" if valido else "Preencha o nome do curso para habilitar a criação.")

    def obter_nome_curso(self) -> str:
        """Retorna o nome do curso normalizado sem espaços duplicados."""
        return " ".join(self.txt_nome.text().split())


class SidebarCursosWidget(QFrame):
    """Barra lateral fixa contendo recursos globais compartilhados e lista filtrável de cursos."""

    servidores_selecionados = Signal(list)
    modelo_selecionado = Signal(list)
    novo_curso_solicitado = Signal()
    excluir_curso_solicitado = Signal()
    busca_alterada = Signal(str)
    curso_selecionado = Signal(object, object)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("SidebarPanel")
        self.setFixedWidth(300)
        self._construir_ui()

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        lbl_globais = QLabel("RECURSOS GLOBAIS (ANM)")
        lbl_globais.setObjectName("SidebarSectionTitle")
        layout.addWidget(lbl_globais)

        self.drop_servidores = DropZoneWidget(
            titulo="Lista de Servidores (.xlsx)",
            extensoes=(".xlsx", ".xls"),
            dica="Arraste ou clique para cadastrar",
            multiplos=False,
            compacto=True,
        )
        self.drop_servidores.arquivos_selecionados.connect(self.servidores_selecionados.emit)
        layout.addWidget(self.drop_servidores)

        self.drop_modelo = DropZoneWidget(
            titulo="Modelo de Certificado (.pptx)",
            extensoes=(".pptx", ".pptm"),
            dica="Arraste ou clique para cadastrar",
            multiplos=False,
            compacto=True,
        )
        self.drop_modelo.arquivos_selecionados.connect(self.modelo_selecionado.emit)
        layout.addWidget(self.drop_modelo)

        separador = QFrame()
        separador.setFrameShape(QFrame.Shape.HLine)
        separador.setStyleSheet("color: #D6DEE8;")
        layout.addWidget(separador)

        topo_cursos = QHBoxLayout()
        lbl_cursos = QLabel("MEUS CURSOS")
        lbl_cursos.setObjectName("SidebarSectionTitle")
        self.btn_novo_curso = QPushButton("+ Novo Curso")
        self.btn_novo_curso.setObjectName("PrimaryButton")
        self.btn_novo_curso.clicked.connect(self.novo_curso_solicitado.emit)
        topo_cursos.addWidget(lbl_cursos, 1)
        topo_cursos.addWidget(self.btn_novo_curso)
        layout.addLayout(topo_cursos)

        self.txt_busca_curso = QLineEdit()
        self.txt_busca_curso.setPlaceholderText("Filtrar cursos pelo nome...")
        self.txt_busca_curso.textChanged.connect(self.busca_alterada.emit)
        layout.addWidget(self.txt_busca_curso)

        self.lista_cursos = QListWidget()
        self.lista_cursos.setObjectName("CourseList")
        self.lista_cursos.setWordWrap(True)
        self.lista_cursos.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.lista_cursos.setSpacing(2)
        self.lista_cursos.currentItemChanged.connect(self.curso_selecionado.emit)
        layout.addWidget(self.lista_cursos, 1)

        self.btn_excluir_curso = QPushButton("Excluir curso selecionado")
        self.btn_excluir_curso.setObjectName("DangerButton")
        self.btn_excluir_curso.setEnabled(False)
        self.btn_excluir_curso.clicked.connect(self.excluir_curso_solicitado.emit)
        layout.addWidget(self.btn_excluir_curso)

    def atualizar_recursos_globais(self, status: Dict[str, Any]) -> None:
        """Atualiza os cartões de status de servidores e modelo global."""
        if status["servidores_disponivel"]:
            self.drop_servidores.definir_carregado(f"Ativo: {status['servidores_nome']}")
        else:
            self.drop_servidores.definir_pendente("Pendente: arraste servidores (.xlsx)")

        if status["modelo_disponivel"]:
            self.drop_modelo.definir_carregado(f"Ativo: {status['modelo_nome']}")
        else:
            self.drop_modelo.definir_pendente("Pendente: arraste modelo (.pptx/.pptm)")

    @staticmethod
    def formatar_texto_item_curso(c: Dict[str, Any]) -> str:
        """Formata rótulo multi-linha do curso para exibição na lista lateral."""
        if c.get("qtd_certificados", 0) > 0:
            badge = "Certificados OK"
        elif c.get("tem_relatorio"):
            badge = "Relatório OK"
        elif c.get("qtd_presencas", 0) > 0:
            badge = f"{c['qtd_presencas']} lista(s)"
        else:
            badge = "Novo"

        periodo = f" • {c['data_inicio']}" if c.get("data_inicio") else ""
        return f"{c['nome_do_curso']}\n[{badge}]{periodo}"

    def popular_lista(
        self,
        cursos: List[Dict[str, Any]],
        texto: str = "",
        id_alvo: Optional[str] = None,
    ) -> Optional[QListWidgetItem]:
        """Repovoa a QListWidget aplicando filtro textual e retorna o item correspondente a `id_alvo`."""
        termo = (texto or "").strip().lower()
        self.lista_cursos.blockSignals(True)
        self.lista_cursos.clear()

        item_para_selecionar: Optional[QListWidgetItem] = None
        fm = self.lista_cursos.fontMetrics()
        larg_util = max(180, (self.lista_cursos.viewport().width() or 256) - 24)
        for c in cursos:
            if termo and termo not in c["nome_do_curso"].lower():
                continue
            texto_item = self.formatar_texto_item_curso(c)
            item = QListWidgetItem(texto_item)
            rect_txt = fm.boundingRect(QRect(0, 0, larg_util, 0), Qt.TextFlag.TextWordWrap, texto_item)
            item.setSizeHint(QSize(larg_util, max(50, rect_txt.height() + 18)))
            item.setData(Qt.ItemDataRole.UserRole, c["id_curso"])
            self.lista_cursos.addItem(item)
            if id_alvo and c["id_curso"] == id_alvo:
                item_para_selecionar = item

        self.lista_cursos.blockSignals(False)
        return item_para_selecionar
