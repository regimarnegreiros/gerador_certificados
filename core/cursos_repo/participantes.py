"""Gerenciamento de justificativas de faltas e coleta de participantes conhecidos do curso."""

from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from core.app_paths import (
    obter_caminho_curso_json,
    obter_caminho_servidores_global,
    obter_pasta_convidados_curso,
    obter_pasta_presencas_curso,
)
from core.caminhos import caminho_estendido, existe_com_fallback
from core.config import (
    CursoConfig,
    JustificativaConfig,
    carregar_curso_json,
    email_parece_valido,
    parse_time,
    salvar_curso_json,
)
from core.validator import listar_arquivos_validos


def calcular_tempo_sugerido_encontro(config: CursoConfig, arquivo_encontro: str) -> int:
    """
    Calcula o tempo padrão sugerido (em segundos) para abonar uma falta justificada:
    1. Diferença entre horario_fim e horario_inicio do encontro
    2. Duração da reunião lida de '1. Resumo'
    3. Carga horária total dividida pela quantidade de encontros
    """
    enc = next((e for e in config.encontros if e.arquivo == arquivo_encontro), None)
    if enc is not None:
        if enc.horario_inicio and enc.horario_fim:
            try:
                t_ini = parse_time(enc.horario_inicio)
                t_fim = parse_time(enc.horario_fim)
                dt_base = datetime(2000, 1, 1)
                diff = int((datetime.combine(dt_base.date(), t_fim) - datetime.combine(dt_base.date(), t_ini)).total_seconds())
                if diff > 0:
                    return diff
            except Exception:
                pass
        if enc.duracao_segundos > 0:
            return int(enc.duracao_segundos)

    qtd = len(config.encontros)
    if config.carga_horaria > 0 and qtd > 0:
        return int(round((float(config.carga_horaria) * 3600.0) / qtd))

    return 0


def _chave_participante_justificativa(nome: str, email: str, arquivo_encontro: str) -> Tuple[str, str]:
    id_part = email.strip().lower() if email and email.strip() else nome.strip().upper()
    return id_part, arquivo_encontro.strip()


def salvar_justificativa(
    diretorio_curso: Path,
    nome: str,
    email: str,
    arquivo_encontro: str,
    tempo_abonado_segundos: int,
    motivo: str = "",
) -> CursoConfig:
    """Adiciona ou atualiza uma justificativa de falta no curso.json."""
    if tempo_abonado_segundos < 0:
        raise ValueError("O tempo abonado não pode ser negativo.")

    caminho_json = obter_caminho_curso_json(diretorio_curso)
    cfg = carregar_curso_json(caminho_json)
    chave_alvo = _chave_participante_justificativa(nome, email, arquivo_encontro)

    nova = JustificativaConfig(
        nome=nome.strip(),
        email=email.strip(),
        arquivo_encontro=arquivo_encontro.strip(),
        tempo_abonado_segundos=int(tempo_abonado_segundos),
        motivo=motivo.strip(),
    )

    cfg.justificativas = [
        j for j in cfg.justificativas
        if _chave_participante_justificativa(j.nome, j.email, j.arquivo_encontro) != chave_alvo
    ]
    cfg.justificativas.append(nova)
    salvar_curso_json(caminho_json, cfg)
    return cfg


def remover_justificativa(
    diretorio_curso: Path,
    nome: str,
    email: str,
    arquivo_encontro: str,
) -> CursoConfig:
    """Remove uma justificativa registrada em curso.json."""
    caminho_json = obter_caminho_curso_json(diretorio_curso)
    cfg = carregar_curso_json(caminho_json)
    chave_alvo = _chave_participante_justificativa(nome, email, arquivo_encontro)

    cfg.justificativas = [
        j for j in cfg.justificativas
        if _chave_participante_justificativa(j.nome, j.email, j.arquivo_encontro) != chave_alvo
    ]
    salvar_curso_json(caminho_json, cfg)
    return cfg


def _achar_coluna_email(colunas: Any) -> Any:
    """Localiza a coluna de e-mail priorizando correspondência exata antes de parcial."""
    for c in colunas:
        if str(c).strip().upper() in ("EMAIL", "E-MAIL", "CORREIO", "EMAIL PARTICIPANTE"):
            return c
    for c in colunas:
        up = str(c).strip().upper()
        if "EMAIL" in up or "E-MAIL" in up or "CORREIO" in up:
            return c
    return None


def _registrar_participante(
    por_email: Dict[str, Dict[str, Any]],
    nome_raw: Any,
    email_raw: Any,
    origem: str,
    do_curso: bool,
    normalizar_texto_fn,
    isna_fn,
) -> None:
    """Adiciona ou mescla um participante conhecido no mapa deduplicado por e-mail."""
    if email_raw is None or (isinstance(email_raw, float) and isna_fn(email_raw)):
        return
    email = str(email_raw).strip().lower()
    if not email_parece_valido(email):
        return

    nome = ""
    if nome_raw is not None and not (isinstance(nome_raw, float) and isna_fn(nome_raw)):
        nome = normalizar_texto_fn(str(nome_raw))
    if not nome or nome.upper() == "NAN":
        nome = email.split("@", 1)[0].upper()

    reg = por_email.get(email)
    if reg is None:
        por_email[email] = {
            "nome": nome,
            "email": email,
            "origens": [origem],
            "do_curso": do_curso,
        }
        return

    if origem not in reg["origens"]:
        reg["origens"].append(origem)
    if do_curso:
        reg["do_curso"] = True
    if len(nome) > len(reg["nome"]) and nome != email.split("@", 1)[0].upper():
        reg["nome"] = nome


def _coletar_participantes_convidados(curso_path: Path, registrar_fn, ler_convocados_fn) -> None:
    """Coleta participantes das listas de convidados (.csv) do curso."""
    pasta_conv = obter_pasta_convidados_curso(curso_path)
    for arq_conv in listar_arquivos_validos(pasta_conv, (".csv",)):
        try:
            df_conv = ler_convocados_fn(arq_conv)
            for _, row in df_conv.iterrows():
                registrar_fn(row.get("Nome"), row.get("Email"), "Convidados", True)
        except Exception:
            continue


def _coletar_participantes_presencas(
    curso_path: Path,
    registrar_fn,
    ler_presenca_fn,
    ler_atividades_fn,
    localizar_col_serv_fn,
) -> None:
    """Coleta participantes das Seções 2 e 3 das listas de presença do curso."""
    pasta_pres = obter_pasta_presencas_curso(curso_path)
    for arq_pres in listar_arquivos_validos(pasta_pres, (".csv", ".tsv", ".txt")):
        try:
            df_pres = ler_presenca_fn(arq_pres)
            col_em = _achar_coluna_email(df_pres.columns)
            if col_em is not None:
                for _, row in df_pres.iterrows():
                    registrar_fn(row.get("Nome"), row.get(col_em), "Presenças", True)
        except Exception:
            pass
        try:
            df_ativ = ler_atividades_fn(arq_pres)
            if df_ativ is not None and not df_ativ.empty:
                col_n = localizar_col_serv_fn(df_ativ.columns) or ("Nome" if "Nome" in df_ativ.columns else None)
                col_em = _achar_coluna_email(df_ativ.columns)
                if col_em is not None:
                    for _, row in df_ativ.iterrows():
                        registrar_fn(row.get(col_n) if col_n else "", row.get(col_em), "Presenças", True)
        except Exception:
            pass


def _coletar_participantes_servidores(raiz_alvo: Path, registrar_fn, localizar_col_serv_fn, read_excel_fn) -> None:
    """Coleta participantes da planilha global de servidores, quando houver coluna de e-mail."""
    arq_serv = obter_caminho_servidores_global(raiz_alvo)
    if not (existe_com_fallback(arq_serv) and arq_serv.is_file()):
        return
    try:
        try:
            df_serv = read_excel_fn(arq_serv)
        except (FileNotFoundError, OSError):
            df_serv = read_excel_fn(caminho_estendido(arq_serv))
        col_nome = localizar_col_serv_fn(df_serv.columns)
        col_em = _achar_coluna_email(df_serv.columns)
        if col_nome is not None and col_em is not None:
            for _, row in df_serv.iterrows():
                registrar_fn(row.get(col_nome), row.get(col_em), "Servidores", False)
    except Exception:
        pass


def listar_participantes_conhecidos_curso(
    diretorio_curso: Optional[Path] = None,
    raiz: Optional[Union[str, Path]] = None,
) -> List[Dict[str, Any]]:
    """
    Coleta nomes e e-mails conhecidos das listas de convidados (.csv), listas de presença
    e (quando houver coluna de e-mail) da planilha global de servidores para seleção rápida.
    """
    import pandas as pd
    from core.presenca import (
        ler_atividades_reuniao,
        ler_convocados,
        ler_presenca,
        localizar_coluna_servidor,
        normalizar_texto,
    )

    por_email: Dict[str, Dict[str, Any]] = {}

    def _registrar(nome_raw: Any, email_raw: Any, origem: str, do_curso: bool) -> None:
        _registrar_participante(por_email, nome_raw, email_raw, origem, do_curso, normalizar_texto, pd.isna)

    if diretorio_curso is not None and existe_com_fallback(Path(diretorio_curso)):
        curso_path = Path(diretorio_curso)
        _coletar_participantes_convidados(curso_path, _registrar, ler_convocados)
        _coletar_participantes_presencas(
            curso_path,
            _registrar,
            ler_presenca,
            ler_atividades_reuniao,
            localizar_coluna_servidor,
        )

    raiz_alvo: Optional[Path] = Path(raiz) if raiz is not None else None
    if raiz_alvo is None and diretorio_curso is not None:
        candidato = Path(diretorio_curso).parent.parent
        if (candidato / "global").exists():
            raiz_alvo = candidato

    if raiz_alvo is not None:
        _coletar_participantes_servidores(raiz_alvo, _registrar, localizar_coluna_servidor, pd.read_excel)

    resultado = [
        {
            "nome": item["nome"],
            "email": item["email"],
            "origem": ", ".join(item["origens"]),
            "do_curso": bool(item["do_curso"]),
        }
        for item in por_email.values()
    ]
    resultado.sort(key=lambda r: (r["nome"].upper(), r["email"]))
    return resultado
