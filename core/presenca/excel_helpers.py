"""Helpers compartilhados de formatação, mapeamento de células e cache de fórmulas OpenPyXL."""

from typing import Any, Dict, List, Optional, Tuple

from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter


def borda_fina_cinza() -> Border:
    """Retorna borda fina cinza (#D9D9D9) nos quatro lados."""
    lado = Side(style="thin", color="D9D9D9")
    return Border(left=lado, right=lado, top=lado, bottom=lado)


def alinhamento_central() -> Alignment:
    """Retorna alinhamento centralizado horizontal e verticalmente."""
    return Alignment(horizontal="center", vertical="center")


def alinhamento_esquerda(wrap_text: bool = False) -> Alignment:
    """Retorna alinhamento à esquerda centralizado verticalmente."""
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap_text)


def atribuir_formula_com_cache(
    planilha,
    celula,
    formula: str,
    mapa_cacheados: Optional[Dict[str, Dict[str, Any]]] = None,
    number_format: Optional[str] = None,
    centralizar: bool = False,
) -> None:
    """Preserva o valor pré-calculado em `mapa_cacheados` e injeta a fórmula na célula."""
    if mapa_cacheados is not None and celula.value is not None:
        mapa_cacheados.setdefault(planilha.title, {})[celula.coordinate] = celula.value
    celula.value = formula
    if number_format is not None:
        celula.number_format = number_format
    if centralizar:
        celula.alignment = alinhamento_central()


def mapear_linhas_por_rotulo(planilha, coluna: int = 1) -> Dict[str, int]:
    """Mapeia o rótulo textual de uma coluna (linhas >= 2) para o respectivo número da linha."""
    mapa: Dict[str, int] = {}
    for num_linha in range(2, planilha.max_row + 1):
        rotulo = str(planilha.cell(row=num_linha, column=coluna).value or "").strip()
        mapa[rotulo] = num_linha
    return mapa


def listar_cabecalhos(planilha) -> List[Tuple[str, str]]:
    """Retorna pares (letra_coluna, texto_cabecalho) da linha 1."""
    return [
        (get_column_letter(col_idx), str(planilha.cell(row=1, column=col_idx).value or "").strip())
        for col_idx in range(1, planilha.max_column + 1)
    ]


def encontrar_coluna(
    cabecalhos: List[Tuple[str, str]],
    exatos: Tuple[str, ...] = (),
    prefixos: Tuple[str, ...] = (),
    case_insensitive: bool = False,
    default: Optional[str] = None,
    primeiro: bool = False,
) -> Optional[str]:
    """Localiza a letra da coluna pelos critérios exatos ou por prefixo."""
    exatos_cmp = tuple(e.lower() for e in exatos) if case_insensitive else exatos
    prefixos_cmp = tuple(p.lower() for p in prefixos) if case_insensitive else prefixos
    encontrada = default
    for letra, cab in cabecalhos:
        cab_cmp = cab.lower() if case_insensitive else cab
        if cab_cmp in exatos_cmp or (prefixos_cmp and cab_cmp.startswith(prefixos_cmp)):
            encontrada = letra
            if primeiro:
                break
    return encontrada


def converter_valor_numerico(valor: Any, tokens_remover: Tuple[str, ...] = ()) -> Optional[float]:
    """Converte string formatada (ex.: percentual ou moeda) em float, ou None se inválido."""
    texto = str(valor or "")
    for token in tokens_remover:
        texto = texto.replace(token, "")
    texto = texto.strip().replace(",", ".")
    try:
        return float(texto)
    except (ValueError, TypeError):
        return None


def aplicar_estilo_linha_chave_valor(cel_chave, cel_valor, cor_fundo, borda: Border) -> None:
    """Aplica estilo padrão de tabelas chave-valor (Indicadores / Custos)."""
    for cel in (cel_chave, cel_valor):
        cel.fill = cor_fundo
        cel.border = borda
    cel_chave.font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    cel_chave.alignment = alinhamento_esquerda()
    cel_valor.alignment = alinhamento_central()
