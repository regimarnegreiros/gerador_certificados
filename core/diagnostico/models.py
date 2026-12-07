"""
Modelos e constantes de diagnóstico do ambiente Windows/Office.
"""

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Dict, List, Optional


OL_CONNECTION_OFFLINE = 100
OL_CONNECTION_DISCONNECTED = 200
_OL_CONNECTION_OFFLINE = OL_CONNECTION_OFFLINE
_OL_CONNECTION_DISCONNECTED = OL_CONNECTION_DISCONNECTED
_VERSOES_OFFICE = ("16.0", "15.0", "14.0")

ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO = (
    "1ª opção (recomendada): Abra o 'Outlook (clássico)' pelo Menu Iniciar e faça login "
    "— geralmente isso já basta, sem precisar desativar o Novo Outlook.\n"
    "2ª opção: Caso prefira, desligue a chave 'Novo Outlook' no canto superior direito."
)


@dataclass
class StatusItemDiagnostico:
    """Resultado individual de uma verificação de pré-requisito."""

    chave: str
    nome: str
    nivel: str  # "OK" | "AVISO" | "ERRO"
    resumo: str
    orientacao: str = ""
    detalhes: Dict[str, Any] = field(default_factory=dict)


@dataclass
class RelatorioDiagnosticoAmbiente:
    """Relatório consolidado do ambiente operacional e recursos do aplicativo."""

    itens: List[StatusItemDiagnostico]
    executado_em: str = field(default_factory=lambda: datetime.now().strftime("%H:%M:%S"))
    modo_completo: bool = False

    @property
    def qtd_erros(self) -> int:
        return sum(1 for item in self.itens if item.nivel == "ERRO")

    @property
    def qtd_avisos(self) -> int:
        return sum(1 for item in self.itens if item.nivel == "AVISO")

    @property
    def nivel_geral(self) -> str:
        if self.qtd_erros > 0:
            return "ERRO"
        if self.qtd_avisos > 0:
            return "AVISO"
        return "OK"

    def obter(self, chave: str) -> Optional[StatusItemDiagnostico]:
        for item in self.itens:
            if item.chave == chave:
                return item
        return None
