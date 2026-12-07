"""Fixture base para testes da interface gráfica em modo headless."""

import os
from pathlib import Path
import sys

os.environ.setdefault("QT_OPENGL", "software")
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

from tests._fixtures import TempDirTestCase, aguardar_worker, obter_qapp


class GuiTestCase(TempDirTestCase):
    """Caso de teste base com QApplication inicializada e suporte a workers assíncronos."""

    @classmethod
    def setUpClass(cls):
        cls.app = obter_qapp()

    def _aguardar_worker(self, janela, timeout_ms: int = 15000) -> None:
        if not aguardar_worker(self.app, janela, timeout_ms=timeout_ms):
            self.fail("Timeout aguardando conclusão de worker na MainWindow.")
