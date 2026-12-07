"""
Verificação de recursos globais, permissões de pasta, profundidade e bloqueios (~$).
"""

from pathlib import Path
from typing import List, Optional, Tuple

from core.app_paths import (
    diretorio_gravavel,
    localizar_modelo_global,
    obter_caminho_servidores_global,
    obter_pasta_global,
    obter_raiz_dados,
)
from core.caminhos import (
    LIMITE_CARACTERES_DIRETORIO_CURSO,
    existe_com_fallback,
    verificar_profundidade_caminho,
)
from core.diagnostico.models import StatusItemDiagnostico
from core.validator import detectar_arquivos_temporarios


def _descrever_temporarios_office(temps: List[Path]) -> Tuple[str, str]:
    """Gera resumo e orientação consistentes com o tipo de arquivo aberto no Office."""
    nomes_t = ", ".join(t.name for t in temps[:3])
    sufs = {t.suffix.lower() for t in temps}
    tem_excel = bool(sufs & {".xlsx", ".xlsm", ".xls", ".xlsb", ".csv"})
    tem_ppt = bool(sufs & {".pptx", ".pptm", ".ppt"})

    if tem_excel and not tem_ppt:
        return (
            f"Planilha Excel aberta detectada ({nomes_t}). Feche-a antes de continuar.",
            "Salve e feche a planilha aberta no Excel e clique em 'Reverificar Arquivos'.",
        )
    if tem_ppt and not tem_excel:
        return (
            f"Apresentação PowerPoint aberta detectada ({nomes_t}). Feche-a antes de gerar.",
            "Feche o arquivo aberto no PowerPoint e clique em 'Reverificar Arquivos'.",
        )
    return (
        f"Arquivo(s) aberto(s) no Excel/PowerPoint detectado(s): {nomes_t}. Feche-os antes de gerar.",
        "Feche os arquivos abertos no Excel e no PowerPoint e clique em 'Reverificar Arquivos'.",
    )


def verificar_recursos_sistema(
    raiz_dados: Optional[Path] = None,
    pasta_curso: Optional[Path] = None,
) -> StatusItemDiagnostico:
    """Verifica permissão de escrita, recursos globais, arquivos temporários (~$) e profundidade."""
    raiz = Path(raiz_dados) if raiz_dados is not None else obter_raiz_dados()
    problemas: List[str] = []
    avisos: List[str] = []
    orientacoes_aviso: List[str] = []

    if not diretorio_gravavel(raiz):
        problemas.append(f"Sem permissão de escrita na pasta de dados: {raiz}")

    serv_ok = existe_com_fallback(obter_caminho_servidores_global(raiz))
    mod_path = localizar_modelo_global(raiz)
    faltam_globais = False
    if not serv_ok:
        avisos.append("Lista global de servidores (.xlsx) ainda não cadastrada.")
        faltam_globais = True
    if mod_path is None or not existe_com_fallback(mod_path):
        avisos.append("Modelo global de certificado (.pptx/.pptm) ainda não cadastrado.")
        faltam_globais = True
    if faltam_globais:
        orientacoes_aviso.append("Cadastre os recursos globais faltantes nos quadros da barra lateral esquerda.")

    pasta_global = obter_pasta_global(raiz)
    temps = detectar_arquivos_temporarios(pasta_global)
    if pasta_curso is not None and existe_com_fallback(Path(pasta_curso)):
        temps.extend(detectar_arquivos_temporarios(Path(pasta_curso)))
        profundo, _, msg_prof = verificar_profundidade_caminho(
            Path(pasta_curso), LIMITE_CARACTERES_DIRETORIO_CURSO
        )
        if profundo:
            problemas.append(msg_prof)

    if temps:
        aviso_temp, ori_temp = _descrever_temporarios_office(temps)
        avisos.append(aviso_temp)
        orientacoes_aviso.append(ori_temp)

    if problemas:
        return StatusItemDiagnostico(
            chave="recursos",
            nome="Recursos Globais e Pastas",
            nivel="ERRO",
            resumo=problemas[0],
            orientacao="\n".join(problemas + avisos),
            detalhes={"servidores": serv_ok, "modelo": bool(mod_path), "temporarios": [t.name for t in temps]},
        )

    if avisos:
        return StatusItemDiagnostico(
            chave="recursos",
            nome="Recursos Globais e Pastas",
            nivel="AVISO",
            resumo=" | ".join(avisos),
            orientacao="\n".join(orientacoes_aviso),
            detalhes={"servidores": serv_ok, "modelo": bool(mod_path), "temporarios": [t.name for t in temps]},
        )

    return StatusItemDiagnostico(
        chave="recursos",
        nome="Recursos Globais e Pastas",
        nivel="OK",
        resumo="Pasta gravável, servidores e modelo prontos (sem bloqueios).",
        detalhes={"servidores": True, "modelo": True, "temporarios": []},
    )
