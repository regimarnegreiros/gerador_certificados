"""Infraestrutura compartilhada entre os módulos de teste (sem dependências Qt)."""

from pathlib import Path
import shutil
import sys
import tempfile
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
