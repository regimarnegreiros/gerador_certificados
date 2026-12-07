"""Orquestração do pipeline de geração do relatório Excel e leitura da matriz para a interface."""

import re
from datetime import time, timedelta
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

import pandas as pd

from core.caminhos import (
    caminho_estendido,
    existe_com_fallback,
    garantir_diretorio,
    ler_excel_com_fallback,
    sanitizar_nome_arquivo,
)
from core.eventos import emitir_log as _emitir_log, emitir_progresso as _emitir_progresso
from core.presenca.abas_indicadores import (
    criar_aba_custos,
    criar_aba_indicadores,
    criar_aba_informacoes_curso,
)
from core.presenca.abas_participacao import (
    criar_aba_interacoes_encontro,
    criar_aba_interacoes_participante,
    criar_aba_presencas,
    organizar_colunas,
)
from core.presenca.excel_styles import exportar_excel
from core.presenca.regras import (
    adicionar_aptidao,
    adicionar_carga_horaria,
    adicionar_encontros_presenca,
    adicionar_total_presencas,
    aplicar_justificativas,
    preparar_convocados,
    processar_encontro,
)
from core.presenca.teams_parser import (
    ler_atividades_reuniao,
    ler_resumo_reuniao,
    parse_datetime_atividade,
)
from core.presenca.teams_presenca_io import (
    ler_presenca,
    obter_chave_ordenacao_arquivo,
    ordenar_arquivos_presenca,
    processar_interacoes_participantes,
)
from core.presenca.tempo_texto import (
    filtrar_emails_ignorados,
    normalizar_email,
    normalizar_texto,
    segundos_em_formato_digital,
    segundos_em_tempo,
    tempo_em_segundos,
)


def _resolver_janela_encontro(
    arquivo: Path,
    config: Optional[Dict[str, Any]],
    fallback_ini: Any,
    fallback_fim: Any,
) -> Tuple[Any, Any]:
    """Resolve (horario_inicio, horario_fim) específicos de um encontro ou usa o padrão global."""
    if config and config.get("ENCONTROS"):
        for enc in config["ENCONTROS"]:
            if str(enc.get("arquivo", "")).strip() == arquivo.name:
                ini = str(enc.get("horario_inicio", "")).strip() or None
                fim = str(enc.get("horario_fim", "")).strip() or None
                if ini is not None or fim is not None:
                    return ini, fim
                if fallback_ini is None and fallback_fim is None:
                    return None, None
                return fallback_ini, fallback_fim
    return fallback_ini, fallback_fim


def _formatar_duracao_celula_matriz(val_dur: Any) -> str:
    """Converte o valor bruto da célula de duração da aba 'Presenças' para 'H:MM:SS'."""
    if isinstance(val_dur, (int, float)):
        return segundos_em_formato_digital(int(round(float(val_dur) * 86400)))
    if isinstance(val_dur, time):
        return val_dur.strftime("%H:%M:%S")
    if isinstance(val_dur, timedelta):
        return segundos_em_formato_digital(int(val_dur.total_seconds()))
    return str(val_dur or "00:00:00")


def _ler_aba_presencas_matriz(wb) -> Tuple[List[str], Dict[str, List[Dict[str, str]]]]:
    """Extrai os títulos de encontros e presenças por participante da aba 'Presenças'."""
    titulos_encontros: List[str] = []
    mapa_presencas: Dict[str, List[Dict[str, str]]] = {}
    if "Presenças" not in wb.sheetnames:
        return titulos_encontros, mapa_presencas

    rows = list(wb["Presenças"].iter_rows(values_only=True))
    if not rows:
        return titulos_encontros, mapa_presencas

    cab = rows[0]
    num_enc = (len(cab) - 1) // 2
    titulos_encontros = [str(cab[2 * idx - 1] or f"Encontro {idx}").strip() for idx in range(1, num_enc + 1)]

    for row in rows[1:]:
        nome = str(row[0] or "").strip()
        if not nome:
            continue
        itens = []
        for idx in range(1, num_enc + 1):
            val_dur = row[2 * idx - 1] if 2 * idx - 1 < len(row) else ""
            val_comp = row[2 * idx] if 2 * idx < len(row) else "Ausente"
            itens.append({
                "numero": idx,
                "titulo": titulos_encontros[idx - 1],
                "duracao": _formatar_duracao_celula_matriz(val_dur),
                "status": str(val_comp or "Ausente").strip(),
            })
        mapa_presencas[normalizar_texto(nome)] = itens

    return titulos_encontros, mapa_presencas


def carregar_matriz_presencas(caminho_relatorio: Path) -> Dict[str, Any]:
    """
    Lê as abas 'Certificação' e 'Presenças' de um relatório Excel gerado
    para exibição interativa de faltas e justificativas na interface.
    """
    from openpyxl import load_workbook
    from core.certificados import carregar_relatorio_presenca

    if not existe_com_fallback(caminho_relatorio):
        raise FileNotFoundError(f"Relatório de presenças não encontrado: {caminho_relatorio}")

    df_cert = carregar_relatorio_presenca(caminho_relatorio)
    try:
        wb = load_workbook(caminho_relatorio, data_only=True, read_only=True)
    except (FileNotFoundError, OSError):
        wb = load_workbook(caminho_estendido(caminho_relatorio), data_only=True, read_only=True)

    try:
        titulos_encontros, mapa_presencas = _ler_aba_presencas_matriz(wb)
    finally:
        wb.close()

    linhas: List[Dict[str, Any]] = []
    for _, row in df_cert.iterrows():
        nome = str(row.get("Nome", "")).strip()
        email = str(row.get("Email", "")).strip() if pd.notna(row.get("Email")) else ""
        uorg = str(row.get("UORG", "")).strip() if pd.notna(row.get("UORG")) else ""
        pct_raw = row.get("% da CH Total", 0.0)
        try:
            pct_val = float(pct_raw) if pd.notna(pct_raw) else 0.0
        except (ValueError, TypeError):
            pct_val = 0.0

        linhas.append({
            "nome": nome,
            "email": email,
            "uorg": uorg,
            "presencas": int(row.get("Presenças", 0) or 0) if pd.notna(row.get("Presenças")) else 0,
            "ch_total": str(row.get("CH Total", "0:00:00") or "0:00:00"),
            "pct_ch": pct_val,
            "apto_ch": str(row.get("Apto por CH", "")).strip(),
            "apto_presenca": str(row.get("Apto por Presença", "")).strip(),
            "apto_ambos": str(row.get("Apto em Ambos", "")).strip(),
            "encontros": mapa_presencas.get(normalizar_texto(nome), []),
        })

    return {
        "titulos_encontros": titulos_encontros,
        "participantes": linhas,
    }


def _resolver_config_fallback(
    caminho_saida_excel: Path,
    caminho_convocados: Path,
    carga_horaria_horas: float,
    tempo_comparecimento_minutos: int,
    percentual_minimo_carga: float,
    percentual_minimo_encontros: float,
) -> Dict[str, Any]:
    """Localiza `curso.json` próximo às pastas do curso ou constrói configuração padrão."""
    candidatos_var = []
    if len(caminho_saida_excel.parents) > 2:
        candidatos_var.append(caminho_saida_excel.parents[2] / "curso.json")
    if len(caminho_convocados.parents) > 1:
        candidatos_var.append(caminho_convocados.parents[1] / "curso.json")
    candidatos_var.append(caminho_convocados.parent / "curso.json")
    candidatos_var.append(Path.cwd() / "curso.json")

    for cand in candidatos_var:
        if not (cand and existe_com_fallback(cand)):
            continue
        try:
            from core.config import obter_configuracao
            return obter_configuracao(cand.parent)
        except Exception:
            try:
                from core.config import carregar_curso_json, validar_curso_config
                return validar_curso_config(carregar_curso_json(cand))
            except Exception:
                pass

    nome_curso_estimado = (
        caminho_saida_excel.stem.replace("Relatório de Presença - ", "").replace("Relatorio", "").strip()
    )
    return {
        "NOME_DO_CURSO": nome_curso_estimado or "Curso",
        "CARGA_HORARIA": carga_horaria_horas,
        "CUSTO_TOTAL_EM_REAIS": 0.0,
        "DATA_INICIO": "",
        "DATA_FIM": "",
        "LOCAL_EMISSAO": "Brasília — DF",
        "DATA_EMISSAO": "",
        "PERCENTUAL_MINIMO_CARGA": percentual_minimo_carga,
        "PERCENTUAL_MINIMO_ENCONTROS": percentual_minimo_encontros,
        "TEMPO_MINIMO_PRESENCA_MINUTOS": tempo_comparecimento_minutos,
        "HORARIO_INICIO": "",
        "HORARIO_FIM": "",
        "TM_INICIO": None,
        "TM_FIM": None,
        "IGNORAR_EMAILS": [],
        "ENCONTROS": [],
        "JUSTIFICATIVAS": [],
    }


def _extrair_filtros_config(
    config: Optional[Dict[str, Any]],
    on_log: Optional[Callable[[str, str], None]],
) -> Tuple[Set[str], Any, Any]:
    """Extrai e-mails ignorados e janela global de horários de início/término da configuração."""
    emails_ignorados: Set[str] = set()
    horario_inicio_cfg = None
    horario_fim_cfg = None
    if not config:
        return emails_ignorados, horario_inicio_cfg, horario_fim_cfg

    raw_ign = config.get("IGNORAR_EMAILS") or []
    if isinstance(raw_ign, str):
        raw_ign = [p.strip() for p in re.split(r"[,;\n]", raw_ign) if p.strip()]
    emails_ignorados = {normalizar_email(e) for e in raw_ign if normalizar_email(e)}
    if emails_ignorados:
        _emitir_log(on_log, "info", f"E-mails configurados para ignorar: {len(emails_ignorados)}")

    horario_inicio_cfg = config.get("TM_INICIO") if config.get("TM_INICIO") is not None else config.get("HORARIO_INICIO")
    horario_fim_cfg = config.get("TM_FIM") if config.get("TM_FIM") is not None else config.get("HORARIO_FIM")
    if isinstance(horario_inicio_cfg, str) and not horario_inicio_cfg.strip():
        horario_inicio_cfg = None
    if isinstance(horario_fim_cfg, str) and not horario_fim_cfg.strip():
        horario_fim_cfg = None
    return emails_ignorados, horario_inicio_cfg, horario_fim_cfg


def _processar_encontros_lote(
    arquivos_presenca: List[Path],
    servidores: pd.DataFrame,
    config: Dict[str, Any],
    tempo_comparecimento_minutos: int,
    emails_ignorados: Set[str],
    horario_inicio_cfg: Any,
    horario_fim_cfg: Any,
    total_etapas: int,
    on_log: Optional[Callable[[str, str], None]],
    on_progress: Optional[Callable[[int, int, str], None]],
) -> Tuple[List[pd.DataFrame], List[pd.DataFrame], List[Dict[str, Any]], List[pd.DataFrame]]:
    """Processa presença, resumo e interações para cada arquivo de encontro."""
    resultados: List[pd.DataFrame] = []
    encontros_presenca: List[pd.DataFrame] = []
    lista_resumos: List[Dict[str, Any]] = []
    lista_interacoes: List[pd.DataFrame] = []

    _emitir_log(on_log, "info", f"Processando {len(arquivos_presenca)} lista(s) de presença...")
    for num_encontro, arq in enumerate(arquivos_presenca, start=1):
        _emitir_progresso(on_progress, num_encontro, total_etapas, f"Processando Encontro {num_encontro}: {arq.name}")
        _emitir_log(on_log, "info", f"[Encontro {num_encontro}] Processando: {arq.name}")

        h_ini_enc, h_fim_enc = _resolver_janela_encontro(arq, config, horario_inicio_cfg, horario_fim_cfg)
        recorte_enc_ativo = h_ini_enc is not None or h_fim_enc is not None

        resultado, encontro, _ = processar_encontro(
            arquivo=arq,
            servidores=servidores,
            numero_encontro=num_encontro,
            tempo_comparecimento_minutos=tempo_comparecimento_minutos,
            emails_ignorados=emails_ignorados,
            horario_inicio=h_ini_enc,
            horario_fim=h_fim_enc,
        )
        resumo = ler_resumo_reuniao(arq)
        dados_atividades = ler_atividades_reuniao(arq)
        resumo["usou_secao3"] = dados_atividades is not None
        resumo["recorte_aplicado"] = bool(recorte_enc_ativo and dados_atividades is not None)
        if not resumo.get("data") and dados_atividades is not None and not dados_atividades.empty:
            datas_s3 = [
                dt.date() for dt in (parse_datetime_atividade(v) for v in dados_atividades["Horário de entrada"])
                if dt is not None
            ]
            if datas_s3:
                resumo["data"] = min(datas_s3).strftime("%d/%m/%Y")

        try:
            dados_brutos = ler_presenca(arq)
            if emails_ignorados:
                dados_brutos = filtrar_emails_ignorados(dados_brutos, emails_ignorados)
            interacoes = processar_interacoes_participantes(dados_brutos)
        except ValueError:
            interacoes = pd.DataFrame(columns=[
                "Nome", "Email", "camera_qtd", "camera_ligou",
                "microfone_qtd", "microfone_ligou", "maos_qtd", "reacoes_qtd"
            ])

        resultados.append(resultado)
        encontros_presenca.append(encontro)
        lista_resumos.append(resumo)
        lista_interacoes.append(interacoes)

    return resultados, encontros_presenca, lista_resumos, lista_interacoes


def _recalcular_tempo_medio_recortado(lista_resumos: List[Dict[str, Any]], relatorio: pd.DataFrame) -> None:
    """Atualiza o Tempo Médio nos resumos cujos encontros tiveram recorte de horário ativo."""
    for idx_enc, resumo in enumerate(lista_resumos, start=1):
        if not resumo.get("recorte_aplicado"):
            continue
        col_enc = f"Encontro {idx_enc}"
        if col_enc not in relatorio.columns:
            continue
        tempos_validos = [tempo_em_segundos(v) for v in relatorio[col_enc] if tempo_em_segundos(v) > 0]
        tm_recortado = int(round(sum(tempos_validos) / len(tempos_validos))) if tempos_validos else 0
        resumo["tempo_medio_recortado_calculado"] = True
        resumo["tempo_medio_recortado_segundos"] = tm_recortado
        resumo["tempo_medio_segundos"] = tm_recortado
        resumo["tempo_medio_str"] = segundos_em_tempo(tm_recortado)
        resumo["tempo_medio_participacao_segundos"] = tm_recortado
        resumo["tempo_medio_participacao_str"] = segundos_em_tempo(tm_recortado)


def _coletar_datas_encontros(
    arquivos_presenca: List[Path],
    lista_resumos: List[Dict[str, Any]],
    config: Optional[Dict[str, Any]],
) -> List[str]:
    """Resolve a data de exibição (DD/MM/AAAA) para cada encontro processado."""
    datas_encontros: List[str] = []
    for arq, resumo in zip(arquivos_presenca, lista_resumos):
        dt_res = resumo.get("data")
        if not dt_res:
            try:
                dt, _ = obter_chave_ordenacao_arquivo(arq)
                if dt and dt.year not in (1970, 9999):
                    dt_res = dt.strftime("%d/%m/%Y")
            except Exception:
                pass
        if not dt_res and config and config.get("DATA_INICIO"):
            dt_res = str(config["DATA_INICIO"])
        datas_encontros.append(dt_res or "")
    return datas_encontros


def gerar_relatorio(
    caminho_servidores: Path,
    caminho_convocados: Path,
    arquivos_presenca: List[Path],
    caminho_saida_excel: Path,
    carga_horaria_horas: float,
    tempo_comparecimento_minutos: int,
    percentual_minimo_carga: float = 0.75,
    percentual_minimo_encontros: float = 0.75,
    config: Optional[Dict[str, Any]] = None,
    on_log: Optional[Callable[[str, str], None]] = None,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
) -> pd.DataFrame:
    """Executa o pipeline completo de geração de relatório de presenças."""
    caminho_saida_excel = Path(caminho_saida_excel)
    caminho_convocados = Path(caminho_convocados)
    caminho_servidores = Path(caminho_servidores)

    if config is None:
        config = _resolver_config_fallback(
            caminho_saida_excel=caminho_saida_excel,
            caminho_convocados=caminho_convocados,
            carga_horaria_horas=carga_horaria_horas,
            tempo_comparecimento_minutos=tempo_comparecimento_minutos,
            percentual_minimo_carga=percentual_minimo_carga,
            percentual_minimo_encontros=percentual_minimo_encontros,
        )

    emails_ignorados, horario_inicio_cfg, horario_fim_cfg = _extrair_filtros_config(config, on_log)

    _emitir_log(on_log, "info", "Carregando lista global de servidores...")
    servidores = ler_excel_com_fallback(caminho_servidores)

    arquivos_presenca = ordenar_arquivos_presenca(arquivos_presenca)
    quantidade_encontros = len(arquivos_presenca)
    if quantidade_encontros == 0:
        raise ValueError("Nenhum arquivo de presença foi fornecido.")

    total_etapas = quantidade_encontros + 4
    resultados, encontros_presenca, lista_resumos, lista_interacoes = _processar_encontros_lote(
        arquivos_presenca=arquivos_presenca,
        servidores=servidores,
        config=config,
        tempo_comparecimento_minutos=tempo_comparecimento_minutos,
        emails_ignorados=emails_ignorados,
        horario_inicio_cfg=horario_inicio_cfg,
        horario_fim_cfg=horario_fim_cfg,
        total_etapas=total_etapas,
        on_log=on_log,
        on_progress=on_progress,
    )

    todos_resultados = pd.concat(resultados, ignore_index=True)

    _emitir_progresso(on_progress, quantidade_encontros + 1, total_etapas, "Cruzando dados com a lista de convocados...")
    _emitir_log(on_log, "info", "Cruzando dados com a lista de convocados...")
    convocados = preparar_convocados(caminho_convocados, servidores, emails_ignorados=emails_ignorados)

    relatorio = adicionar_total_presencas(convocados, todos_resultados)
    relatorio = adicionar_encontros_presenca(relatorio, encontros_presenca)

    justificativas = config.get("JUSTIFICATIVAS", []) if config else []
    if justificativas:
        _emitir_log(on_log, "info", f"Aplicando {len(justificativas)} justificativa(s) registrada(s)...")
        relatorio = aplicar_justificativas(relatorio, arquivos_presenca, justificativas=justificativas)

    _recalcular_tempo_medio_recortado(lista_resumos, relatorio)

    _emitir_progresso(on_progress, quantidade_encontros + 2, total_etapas, "Calculando carga horária e critérios de aptidão...")
    _emitir_log(on_log, "info", "Calculando carga horária e critérios de aptidão...")
    relatorio, carga_segundos = adicionar_carga_horaria(
        relatorio=relatorio,
        quantidade_encontros=quantidade_encontros,
        carga_horaria_horas=carga_horaria_horas,
    )
    relatorio = adicionar_aptidao(
        relatorio=relatorio,
        carga_segundos=carga_segundos,
        quantidade_encontros=quantidade_encontros,
        carga_horaria_horas=carga_horaria_horas,
        percentual_minimo_carga=percentual_minimo_carga,
        percentual_minimo_encontros=percentual_minimo_encontros,
    )

    _emitir_progresso(on_progress, quantidade_encontros + 3, total_etapas, "Organizando abas e fórmulas da planilha...")
    _emitir_log(on_log, "info", "Organizando abas e fórmulas da planilha...")
    if "Nome" in relatorio.columns:
        relatorio = relatorio.sort_values(
            by="Nome",
            ascending=True,
            key=lambda col: col.astype(str).str.strip().str.lower(),
        ).reset_index(drop=True)
    elif "Presenças" in relatorio.columns:
        relatorio = relatorio.sort_values(by="Presenças", ascending=False).reset_index(drop=True)

    df_presencas = criar_aba_presencas(relatorio, quantidade_encontros)
    df_certificacao = organizar_colunas(relatorio, quantidade_encontros)
    df_interacoes_participante = criar_aba_interacoes_participante(relatorio, lista_interacoes, resultados)
    df_interacoes_encontro = criar_aba_interacoes_encontro(len(convocados), lista_resumos, lista_interacoes, resultados, config=config)
    df_indicadores = criar_aba_indicadores(len(convocados), relatorio, df_interacoes_participante, df_interacoes_encontro, lista_resumos, resultados)
    df_custos = criar_aba_custos(
        total_convidados=len(convocados),
        relatorio=relatorio,
        quantidade_encontros=quantidade_encontros,
        carga_horaria_horas=carga_horaria_horas,
        lista_resumos=lista_resumos,
        lista_resultados_encontros=resultados,
        config=config,
    )
    df_informacoes = criar_aba_informacoes_curso(config)

    nome_arquivo_seguro = sanitizar_nome_arquivo(caminho_saida_excel.stem) + caminho_saida_excel.suffix
    caminho_saida_excel = caminho_saida_excel.parent / nome_arquivo_seguro
    datas_encontros = _coletar_datas_encontros(arquivos_presenca, lista_resumos, config)

    _emitir_progresso(on_progress, total_etapas, total_etapas, f"Salvando planilha em {caminho_saida_excel.name}...")
    _emitir_log(on_log, "info", f"Formatando e salvando planilha em: {caminho_saida_excel.name}...")
    garantir_diretorio(caminho_saida_excel.parent)
    exportar_excel(
        df_certificacao,
        caminho_saida_excel,
        df_presencas=df_presencas,
        df_informacoes=df_informacoes,
        df_interacoes_participante=df_interacoes_participante,
        df_interacoes_encontro=df_interacoes_encontro,
        df_indicadores=df_indicadores,
        df_custos=df_custos,
        datas_encontros=datas_encontros,
    )

    total_aptos = int((df_certificacao["Apto por CH"] == "APTO").sum())
    total_participantes = len(df_certificacao)
    _emitir_log(
        on_log,
        "sucesso",
        f"Relatório gerado! Convocados: {total_participantes} | Aptos: {total_aptos}",
    )

    return df_certificacao
