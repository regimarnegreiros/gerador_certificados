"""Gerenciamento de recursos globais compartilhados e CRUD de cursos."""

from datetime import datetime
from pathlib import Path
import shutil
from typing import Any, Dict, List, Optional, Tuple, Union

from core.app_paths import (
    garantir_estrutura_curso,
    garantir_estrutura_raiz,
    localizar_modelo_global,
    obter_caminho_app_config,
    obter_caminho_curso_json,
    obter_caminho_servidores_global,
    obter_pasta_convidados_curso,
    obter_pasta_cursos,
    obter_pasta_global,
    obter_pasta_presencas_curso,
    obter_pasta_saida_curso,
)
from core.caminhos import (
    caminho_estendido,
    copiar_arquivo_com_fallback,
    existe_com_fallback,
    listar_diretorio_com_fallback,
)
from core.config import (
    CursoConfig,
    carregar_app_config,
    carregar_curso_json,
    salvar_app_config,
    salvar_curso_json,
)
from core.validator import listar_arquivos_validos


def _resolver_raiz(raiz: Optional[Union[str, Path]] = None) -> Path:
    return garantir_estrutura_raiz(raiz)


def _limpar_arquivo(caminho: Path) -> None:
    try:
        caminho.unlink()
    except PermissionError:
        raise PermissionError(
            f"Não foi possível remover '{caminho.name}'. "
            "Verifique se o arquivo não está aberto no Excel ou PowerPoint."
        )
    except FileNotFoundError:
        pass
    except OSError:
        try:
            Path(caminho_estendido(caminho)).unlink()
        except FileNotFoundError:
            pass


def obter_status_recursos_globais(raiz: Optional[Union[str, Path]] = None) -> Dict[str, Any]:
    """Retorna o estado atual da planilha global de servidores e do modelo de certificado."""
    raiz_path = _resolver_raiz(raiz)
    app_cfg = carregar_app_config(obter_caminho_app_config(raiz_path))

    caminho_serv = obter_caminho_servidores_global(raiz_path)
    tem_serv = existe_com_fallback(caminho_serv) and caminho_serv.is_file()

    caminho_modelo = localizar_modelo_global(raiz_path)
    tem_modelo = caminho_modelo is not None

    return {
        "raiz": raiz_path,
        "servidores_disponivel": tem_serv,
        "servidores_caminho": caminho_serv if tem_serv else None,
        "servidores_nome": app_cfg.servidores_nome_original or (caminho_serv.name if tem_serv else ""),
        "modelo_disponivel": tem_modelo,
        "modelo_caminho": caminho_modelo,
        "modelo_nome": app_cfg.modelo_nome_original or (caminho_modelo.name if caminho_modelo else ""),
    }


def definir_servidores_global(
    origem: Union[str, Path],
    raiz: Optional[Union[str, Path]] = None,
) -> Path:
    """Copia a planilha global de servidores (.xlsx/.xls) para global/servidores.xlsx."""
    origem_path = Path(origem)
    if not existe_com_fallback(origem_path) or not origem_path.is_file():
        raise FileNotFoundError(f"Arquivo de servidores não encontrado: {origem_path}")
    if origem_path.name.startswith("~$"):
        raise ValueError("O arquivo selecionado é um arquivo temporário do Excel (~$). Feche o Excel e selecione o arquivo original.")
    if origem_path.suffix.lower() not in (".xlsx", ".xls"):
        raise ValueError("A lista de servidores deve estar no formato Excel (.xlsx ou .xls).")

    raiz_path = _resolver_raiz(raiz)
    destino = obter_caminho_servidores_global(raiz_path)
    copiar_arquivo_com_fallback(origem_path, destino)

    app_cfg = carregar_app_config(obter_caminho_app_config(raiz_path))
    app_cfg.servidores_nome_original = origem_path.name
    salvar_app_config(obter_caminho_app_config(raiz_path), app_cfg)
    return destino


def definir_modelo_global(
    origem: Union[str, Path],
    raiz: Optional[Union[str, Path]] = None,
) -> Path:
    """Copia o modelo global de certificado (.pptx/.pptm) para global/modelo_certificado.<ext>."""
    origem_path = Path(origem)
    if not existe_com_fallback(origem_path) or not origem_path.is_file():
        raise FileNotFoundError(f"Arquivo de modelo PowerPoint não encontrado: {origem_path}")
    if origem_path.name.startswith("~$"):
        raise ValueError("O arquivo selecionado é um arquivo temporário do PowerPoint (~$). Feche o PowerPoint e selecione o arquivo original.")

    ext = origem_path.suffix.lower()
    if ext not in (".pptx", ".pptm"):
        raise ValueError("O modelo de certificado deve ser uma apresentação PowerPoint (.pptx ou .pptm).")

    raiz_path = _resolver_raiz(raiz)
    pasta_global = obter_pasta_global(raiz_path)
    for ext_ant in (".pptx", ".pptm"):
        antigo = pasta_global / f"modelo_certificado{ext_ant}"
        if existe_com_fallback(antigo):
            _limpar_arquivo(antigo)

    destino = pasta_global / f"modelo_certificado{ext}"
    copiar_arquivo_com_fallback(origem_path, destino)

    app_cfg = carregar_app_config(obter_caminho_app_config(raiz_path))
    app_cfg.modelo_nome_original = origem_path.name
    app_cfg.modelo_arquivo = destino.name
    salvar_app_config(obter_caminho_app_config(raiz_path), app_cfg)
    return destino


def remover_recurso_global(tipo: str, raiz: Optional[Union[str, Path]] = None) -> None:
    """Remove um recurso global ('servidores' ou 'modelo')."""
    raiz_path = _resolver_raiz(raiz)
    app_cfg_path = obter_caminho_app_config(raiz_path)
    app_cfg = carregar_app_config(app_cfg_path)

    if tipo == "servidores":
        caminho = obter_caminho_servidores_global(raiz_path)
        if existe_com_fallback(caminho):
            _limpar_arquivo(caminho)
        app_cfg.servidores_nome_original = ""
    elif tipo == "modelo":
        modelo = localizar_modelo_global(raiz_path)
        if modelo is not None:
            _limpar_arquivo(modelo)
        app_cfg.modelo_nome_original = ""
        app_cfg.modelo_arquivo = ""
    else:
        raise ValueError(f"Tipo de recurso global inválido: {tipo}")

    salvar_app_config(app_cfg_path, app_cfg)


def gerar_proximo_id_curso(raiz: Optional[Union[str, Path]] = None) -> str:
    """Gera o próximo identificador curto sequencial de curso (ex: c_2026_001)."""
    raiz_path = _resolver_raiz(raiz)
    pasta_cursos = obter_pasta_cursos(raiz_path)
    ano = datetime.now().year
    prefixo = f"c_{ano}_"

    maior_seq = 0
    if existe_com_fallback(pasta_cursos):
        for item in listar_diretorio_com_fallback(pasta_cursos):
            if item.is_dir() and item.name.startswith(prefixo):
                sufixo = item.name[len(prefixo):]
                if sufixo.isdigit():
                    maior_seq = max(maior_seq, int(sufixo))

    return f"{prefixo}{maior_seq + 1:03d}"


def criar_curso(
    nome_do_curso: str,
    raiz: Optional[Union[str, Path]] = None,
) -> Tuple[Path, CursoConfig]:
    """Cria a pasta isolada de um novo curso com estrutura completa e curso.json inicial."""
    nome_limpo = str(nome_do_curso or "").strip()
    if not nome_limpo:
        raise ValueError("O nome do curso não pode estar vazio.")

    raiz_path = _resolver_raiz(raiz)
    id_curso = gerar_proximo_id_curso(raiz_path)
    pasta_curso = obter_pasta_cursos(raiz_path) / id_curso
    garantir_estrutura_curso(pasta_curso)

    cfg = CursoConfig(
        id_curso=id_curso,
        nome_do_curso=nome_limpo,
    )
    salvar_curso_json(obter_caminho_curso_json(pasta_curso), cfg)

    app_cfg_path = obter_caminho_app_config(raiz_path)
    app_cfg = carregar_app_config(app_cfg_path)
    app_cfg.ultimo_curso_id = id_curso
    salvar_app_config(app_cfg_path, app_cfg)

    return pasta_curso, cfg


def obter_curso(
    id_curso: str,
    raiz: Optional[Union[str, Path]] = None,
) -> Tuple[Path, CursoConfig]:
    """Carrega um curso pelo seu ID."""
    raiz_path = _resolver_raiz(raiz)
    pasta_curso = obter_pasta_cursos(raiz_path) / id_curso
    if not existe_com_fallback(pasta_curso):
        raise FileNotFoundError(f"Curso não encontrado: {id_curso}")
    cfg = carregar_curso_json(obter_caminho_curso_json(pasta_curso))
    if not cfg.id_curso:
        cfg.id_curso = id_curso
    return pasta_curso, cfg


def salvar_curso(diretorio_curso: Path, config: CursoConfig) -> Path:
    """Persiste alterações de um CursoConfig em curso.json."""
    return salvar_curso_json(obter_caminho_curso_json(diretorio_curso), config)


def listar_cursos(raiz: Optional[Union[str, Path]] = None) -> List[Dict[str, Any]]:
    """Lista todos os cursos cadastrados com metadados e indicadores de progresso."""
    raiz_path = _resolver_raiz(raiz)
    pasta_cursos = obter_pasta_cursos(raiz_path)
    if not existe_com_fallback(pasta_cursos):
        return []

    cursos: List[Dict[str, Any]] = []
    for item in listar_diretorio_com_fallback(pasta_cursos):
        if not item.is_dir():
            continue
        caminho_json = obter_caminho_curso_json(item)
        if not existe_com_fallback(caminho_json):
            continue
        try:
            cfg = carregar_curso_json(caminho_json)
        except Exception:
            continue

        pasta_conv = obter_pasta_convidados_curso(item)
        pasta_pres = obter_pasta_presencas_curso(item)
        pasta_saida = obter_pasta_saida_curso(item)

        convidados = listar_arquivos_validos(pasta_conv, (".csv",))
        presencas = listar_arquivos_validos(pasta_pres, (".csv", ".tsv", ".txt"))
        relatorios = listar_arquivos_validos(pasta_saida / "relatorio_presencas", (".xlsx",))
        pdfs = listar_arquivos_validos(pasta_saida / "certificados_pdf", (".pdf",))

        cursos.append({
            "id_curso": cfg.id_curso or item.name,
            "nome_do_curso": cfg.nome_do_curso or item.name,
            "pasta": item,
            "data_inicio": cfg.data_inicio,
            "data_fim": cfg.data_fim,
            "carga_horaria": cfg.carga_horaria,
            "tem_convidados": len(convidados) > 0,
            "qtd_presencas": len(presencas),
            "tem_relatorio": len(relatorios) > 0,
            "qtd_certificados": len(pdfs),
            "atualizado_em": cfg.atualizado_em,
        })

    cursos.sort(key=lambda c: c.get("atualizado_em") or c.get("id_curso"), reverse=True)
    return cursos


def excluir_curso(diretorio_curso: Path) -> None:
    """Remove completamente a pasta do curso informado."""
    pasta = Path(diretorio_curso)
    if not existe_com_fallback(pasta):
        return
    try:
        shutil.rmtree(pasta)
    except PermissionError:
        raise PermissionError(
            f"Não foi possível excluir o curso '{pasta.name}'. "
            "Feche qualquer planilha, PDF ou PowerPoint aberto desta pasta e tente novamente."
        )
    except OSError:
        shutil.rmtree(caminho_estendido(pasta))
