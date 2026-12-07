"""Infraestrutura compartilhada entre os módulos de teste (sem imports Qt no topo)."""

import os
from pathlib import Path
import shutil
import sys
import tempfile
import time
import unittest

DIRETORIO_RAIZ = Path(__file__).resolve().parent.parent
if str(DIRETORIO_RAIZ) not in sys.path:
    sys.path.insert(0, str(DIRETORIO_RAIZ))


class TempDirTestCase(unittest.TestCase):
    """Caso de teste base com diretório temporário isolado por método."""

    def setUp(self):
        self.temp_dir = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.temp_dir, ignore_errors=True)


def obter_qapp():
    """Retorna a instância QApplication configurada com o tema ANM em modo headless."""
    os.environ.setdefault("QT_OPENGL", "software")
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from gui.theme import aplicar_tema_anm

    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    aplicar_tema_anm(app)
    return app


def aguardar_worker(app, janela, timeout_ms: int = 15000) -> bool:
    """Aguarda a conclusão do worker ativo na MainWindow, retornando False em timeout."""
    deadline = time.monotonic() + (timeout_ms / 1000.0)
    while time.monotonic() < deadline:
        app.processEvents()
        w = janela._worker_ativo
        if w is None:
            app.processEvents()
            return True
        if w.isRunning():
            w.wait(50)
        else:
            app.processEvents()
            time.sleep(0.01)
    return False
