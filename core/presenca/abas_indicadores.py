"""Construção dos DataFrames das abas Indicadores, Custos e Informações do Curso."""

from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from core.presenca.abas_participacao import _calcular_tempo_medio_encontro_seg
from core.presenca.tempo_texto import segundos_em_formato_hh_mm_ss, tempo_em_segundos


def criar_aba_indicadores(
    total_convidados: int,
    relatorio: pd.DataFrame,
    df_interacoes_participante: pd.DataFrame,
    df_interacoes_encontro: pd.DataFrame,
    lista_resumos: List[Dict[str, Any]],
    lista_resultados_encontros: List[pd.DataFrame],
) -> pd.DataFrame:
    """
    Cria a Aba 3: 'Indicadores'.
    Colunas: 'Indicador', 'Resultado'
    Linhas:
    - Convidados a participar
    - Participantes totais
    - Participantes certificados
    - Carga horária realizada
    - Tempo médio de participação
    - Taxa de certificação
    - Participações com Câmera
    - Participações com Microfone
    - Total de reações
    - Total de mãos levantadas
    """
    # 1. Convidados a participar
    convidados_val = total_convidados

    # 2. Participantes totais (presentes em pelo menos 1 encontro)
    if "Presenças" in relatorio.columns:
        participantes_totais = int((relatorio["Presenças"] >= 1).sum())
    elif "Qtd Presenças" in df_interacoes_participante.columns:
        participantes_totais = int((df_interacoes_participante["Qtd Presenças"] >= 1).sum())
    elif "Quantidade de presenças" in df_interacoes_participante.columns:
        participantes_totais = int((df_interacoes_participante["Quantidade de presenças"] >= 1).sum())
    else:
        participantes_totais = 0

    # 3. Participantes certificados (por CH)
    if "Apto por CH" in relatorio.columns:
        participantes_certificados = int((relatorio["Apto por CH"] == "APTO").sum())
    elif "Apto ao Certificado" in relatorio.columns:
        participantes_certificados = int((relatorio["Apto ao Certificado"].astype(str).str.upper().isin(["SIM", "APTO"])).sum())
    else:
        participantes_certificados = 0

    # 4. Carga horária realizada (soma duração de reunião de todos os encontros no formato 00:00:00)
    total_segundos_encontros = 0
    total_segundos_tempo_medio = 0
    for idx, (resumo, df_res) in enumerate(zip(lista_resumos, lista_resultados_encontros)):
        seg = resumo.get("duracao_segundos", 0)
        if seg == 0 and "Duração da Reunião" in df_res.columns:
            seg = max([tempo_em_segundos(t) for t in df_res["Duração da Reunião"]], default=0)
        total_segundos_encontros += seg

        seg_tm = _calcular_tempo_medio_encontro_seg(resumo, df_res)
        total_segundos_tempo_medio += seg_tm

    carga_realizada_str = segundos_em_formato_hh_mm_ss(total_segundos_encontros)
    tempo_medio_realizado_str = segundos_em_formato_hh_mm_ss(total_segundos_tempo_medio)

    # 5. Taxa de certificação (certificados / convidados)
    taxa_certificacao = (
        participantes_certificados / convidados_val
        if convidados_val > 0 else 0.0
    )

    # 6. Participações com Câmera (% de pessoas que ligaram câmera ao menos 1 vez sobre Participantes Totais)
    col_cam = (
        "Câmera" if "Câmera" in df_interacoes_participante.columns
        else ("Presenças com câmera" if "Presenças com câmera" in df_interacoes_participante.columns else None)
    )
    pessoas_camera = int((df_interacoes_participante[col_cam] >= 1).sum()) if col_cam else 0
    participacoes_camera = (
        pessoas_camera / participantes_totais
        if participantes_totais > 0 else 0.0
    )

    # 7. Participações com Microfone (% de pessoas que ligaram microfone ao menos 1 vez sobre Participantes Totais)
    col_mic = (
        "Microfone" if "Microfone" in df_interacoes_participante.columns
        else ("Presenças com microfone" if "Presenças com microfone" in df_interacoes_participante.columns else None)
    )
    pessoas_microfone = int((df_interacoes_participante[col_mic] >= 1).sum()) if col_mic else 0
    participacoes_microfone = (
        pessoas_microfone / participantes_totais
        if participantes_totais > 0 else 0.0
    )

    # 8. Total de reações (soma de todos os encontros e participantes)
    col_reac = (
        "Total Reações" if "Total Reações" in df_interacoes_participante.columns
        else ("Quantidade de reações" if "Quantidade de reações" in df_interacoes_participante.columns else None)
    )
    total_reacoes = int(df_interacoes_participante[col_reac].sum()) if col_reac else 0

    # 9. Total de mãos levantadas (soma de todos os encontros e participantes)
    col_maos = "Mãos levantadas" if "Mãos levantadas" in df_interacoes_participante.columns else None
    total_maos = int(df_interacoes_participante[col_maos].sum()) if col_maos else 0

    linhas = [
        {"Indicador": "Convidados a participar", "Resultado": convidados_val},
        {"Indicador": "Participantes totais", "Resultado": participantes_totais},
        {"Indicador": "Participantes certificados", "Resultado": participantes_certificados},
        {"Indicador": "Carga horária realizada", "Resultado": carga_realizada_str},
        {"Indicador": "Tempo médio de participação", "Resultado": tempo_medio_realizado_str},
        {"Indicador": "Taxa de certificação", "Resultado": taxa_certificacao},
        {"Indicador": "Participações com Câmera", "Resultado": participacoes_camera},
        {"Indicador": "Participações com Microfone", "Resultado": participacoes_microfone},
        {"Indicador": "Total de reações", "Resultado": total_reacoes},
        {"Indicador": "Total de mãos levantadas", "Resultado": total_maos},
    ]

    return pd.DataFrame(linhas)


def criar_aba_custos(
    total_convidados: int,
    relatorio: pd.DataFrame,
    quantidade_encontros: int,
    carga_horaria_horas: float,
    lista_resumos: List[Dict[str, Any]],
    lista_resultados_encontros: List[pd.DataFrame],
    config: Optional[Dict[str, Any]] = None,
) -> pd.DataFrame:
    """
    Cria a Aba 'Custos'.
    Colunas: 'Item', 'Valor'
    Linhas:
    - Convidados a participar
    - Participantes totais
    - Participantes certificados
    - Custo total
    - Quantidade de encontros
    - Carga horária
    - Carga horária realizada
    - Tempo médio de participação realizado
    - Custo por convidado
    - Custo por participante
    - Custo por certificado
    - Custo por encontro
    - Custo por hora prevista
    - Custo por hora realizada
    - Custo por hora de participação média
    """
    convidados_val = int(total_convidados)

    # Participantes totais (presentes em pelo menos 1 encontro)
    if "Presenças" in relatorio.columns:
        participantes_totais = int((relatorio["Presenças"] >= 1).sum())
    elif "Qtd Presenças" in relatorio.columns:
        participantes_totais = int((relatorio["Qtd Presenças"] >= 1).sum())
    elif "Quantidade de presenças" in relatorio.columns:
        participantes_totais = int((relatorio["Quantidade de presenças"] >= 1).sum())
    else:
        participantes_totais = 0

    # Participantes certificados
    if "Apto por CH" in relatorio.columns:
        participantes_certificados = int((relatorio["Apto por CH"] == "APTO").sum())
    elif "Apto ao Certificado" in relatorio.columns:
        participantes_certificados = int((relatorio["Apto ao Certificado"].astype(str).str.upper().isin(["SIM", "APTO"])).sum())
    else:
        participantes_certificados = 0

    # Custo total
    if config and ("CUSTO_TOTAL_EM_REAIS" in config or "CUSTO_TOTAL_REAIS" in config or "CUSTO_TOTAL" in config):
        custo_raw = config.get("CUSTO_TOTAL_EM_REAIS", config.get("CUSTO_TOTAL_REAIS", config.get("CUSTO_TOTAL", 0.0)))
        try:
            if isinstance(custo_raw, str):
                limpo = custo_raw.replace("R$", "").replace("r$", "").strip()
                if "," in limpo and "." in limpo:
                    limpo = limpo.replace(".", "").replace(",", ".")
                elif "," in limpo:
                    limpo = limpo.replace(",", ".")
                custo_total = float(limpo)
            else:
                custo_total = float(custo_raw)
        except (ValueError, TypeError):
            custo_total = 0.0
    else:
        custo_total = 0.0

    qtd_encontros = int(quantidade_encontros)

    # Carga horária prevista (formato HH:MM:SS)
    try:
        ch_segundos = int(float(carga_horaria_horas or 0.0) * 3600)
    except (ValueError, TypeError):
        ch_segundos = 0
    carga_horaria_str = segundos_em_formato_hh_mm_ss(ch_segundos)

    # Carga horária realizada (soma duração real dos encontros no formato HH:MM:SS)
    total_segundos_encontros = 0
    total_segundos_tempo_medio = 0
    for resumo, df_res in zip(lista_resumos, lista_resultados_encontros):
        seg = resumo.get("duracao_segundos", 0)
        if seg == 0 and "Duração da Reunião" in df_res.columns:
            seg = max([tempo_em_segundos(t) for t in df_res["Duração da Reunião"]], default=0)
        total_segundos_encontros += seg

        seg_tm = _calcular_tempo_medio_encontro_seg(resumo, df_res, config=config)
        total_segundos_tempo_medio += seg_tm

    carga_realizada_str = segundos_em_formato_hh_mm_ss(total_segundos_encontros)
    tempo_medio_realizado_str = segundos_em_formato_hh_mm_ss(total_segundos_tempo_medio)

    # Métricas derivadas de custo
    custo_por_convidado = (custo_total / convidados_val) if convidados_val > 0 else 0.0
    custo_por_participante = (custo_total / participantes_totais) if participantes_totais > 0 else 0.0
    custo_por_certificado = (custo_total / participantes_certificados) if participantes_certificados > 0 else 0.0
    custo_por_encontro = (custo_total / qtd_encontros) if qtd_encontros > 0 else 0.0

    # Custo por hora prevista: Custo total / Carga Horária Prevista
    horas_previstas = float(carga_horaria_horas or 0.0)
    if horas_previstas > 0:
        custo_por_hora_prevista = custo_total / horas_previstas
    else:
        custo_por_hora_prevista = 0.0

    # Custo por hora realizada: Custo total / Carga Horária Realizada (com fallback para prevista)
    horas_realizadas = total_segundos_encontros / 3600.0
    if horas_realizadas > 0:
        custo_por_hora_realizada = custo_total / horas_realizadas
    elif horas_previstas > 0:
        custo_por_hora_realizada = custo_por_hora_prevista
    else:
        custo_por_hora_realizada = 0.0

    # Custo por hora de participação média: Custo total / Tempo Médio Acumulado
    horas_tempo_medio = total_segundos_tempo_medio / 3600.0
    if horas_tempo_medio > 0:
        custo_por_hora_participacao = custo_total / horas_tempo_medio
    else:
        custo_por_hora_participacao = 0.0

    linhas = [
        {"Item": "Convidados a participar", "Valor": convidados_val},
        {"Item": "Participantes totais", "Valor": participantes_totais},
        {"Item": "Participantes certificados", "Valor": participantes_certificados},
        {"Item": "Custo total", "Valor": custo_total},
        {"Item": "Quantidade de encontros", "Valor": qtd_encontros},
        {"Item": "Carga horária", "Valor": carga_horaria_str},
        {"Item": "Carga horária realizada", "Valor": carga_realizada_str},
        {"Item": "Tempo médio de participação realizado", "Valor": tempo_medio_realizado_str},
        {"Item": "Custo por convidado", "Valor": custo_por_convidado},
        {"Item": "Custo por participante", "Valor": custo_por_participante},
        {"Item": "Custo por certificado", "Valor": custo_por_certificado},
        {"Item": "Custo por encontro", "Valor": custo_por_encontro},
        {"Item": "Custo por hora prevista", "Valor": custo_por_hora_prevista},
        {"Item": "Custo por hora realizada", "Valor": custo_por_hora_realizada},
        {"Item": "Custo por hora de participação média", "Valor": custo_por_hora_participacao},
    ]

    return pd.DataFrame(linhas)


def formatar_valor_configuracao(chave: str, valor: Any, config: Dict[str, Any]) -> str:
    """Formata valores das variáveis para exibição amigável e não técnica."""
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        if chave == "DATA_FIM":
            dt_inicio = config.get("DATA_INICIO", "")
            return f"{dt_inicio} (Curso de 1 dia)" if dt_inicio else "Curso de 1 dia"
        if chave == "LOCAL_EMISSAO":
            return "Brasília — DF"
        if chave in ("HORARIO_INICIO", "HORARIO_FIM"):
            return "Sem recorte"
        return "-"

    val_str = str(valor).strip()

    if chave in ("HORARIO_INICIO", "HORARIO_FIM"):
        if hasattr(valor, "strftime"):
            return valor.strftime("%H:%M:%S") if valor.second else valor.strftime("%H:%M")
        return val_str

    if chave == "CARGA_HORARIA":
        try:
            num = float(val_str.replace(",", "."))
            if num.is_integer():
                return f"{int(num)} horas" if int(num) != 1 else "1 hora"
            return f"{num} horas"
        except (ValueError, TypeError):
            return f"{val_str} horas"

    elif chave in ("PERCENTUAL_MINIMO_CARGA", "PERCENTUAL_MINIMO_ENCONTROS"):
        try:
            pct_num = float(str(val_str).replace("%", "").replace(",", "."))
            if pct_num > 1.0:
                pct_num = pct_num / 100.0
            pct_100 = pct_num * 100.0
            if pct_100.is_integer():
                return f"{int(pct_100)}%"
            return f"{pct_100:.1f}%"
        except (ValueError, TypeError):
            return f"{val_str}%"

    elif chave == "TEMPO_MINIMO_PRESENCA_MINUTOS":
        try:
            minutos = int(float(str(val_str).replace(",", ".")))
            return f"{minutos} minutos" if minutos != 1 else "1 minuto"
        except (ValueError, TypeError):
            return f"{val_str} minutos"

    elif chave == "DATA_FIM":
        if not val_str or val_str == config.get("DATA_INICIO"):
            dt_inicio = config.get("DATA_INICIO", "")
            return f"{dt_inicio} (Curso de 1 dia)" if dt_inicio else "Curso de 1 dia"
        return val_str

    elif chave == "ASSUNTO_EMAIL":
        nome_curso = config.get("NOME_DO_CURSO", "")
        return val_str.replace("{CURSO}", nome_curso).replace("{curso}", nome_curso)

    elif chave in ("CUSTO_TOTAL_EM_REAIS", "CUSTO_TOTAL_REAIS", "CUSTO_TOTAL"):
        try:
            val_limpo = str(val_str).replace("R$", "").replace("r$", "").strip()
            if "," in val_limpo and "." in val_limpo:
                val_limpo = val_limpo.replace(".", "").replace(",", ".")
            elif "," in val_limpo:
                val_limpo = val_limpo.replace(",", ".")
            val_f = float(val_limpo)
            return f"R$ {val_f:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        except (ValueError, TypeError):
            return f"R$ {val_str}"

    return val_str


def _resumir_horarios_encontros(config: Dict[str, Any]) -> Tuple[str, str, str, str]:
    """
    Retorna (val_inicio, val_fim, obs_inicio, obs_fim) para a aba 'Informações do Curso'.
    Se todos os encontros compartilham a mesma janela ou se há apenas horário global, exibe o valor único.
    Se os encontros possuem horários distintos, indica 'Variável por encontro' e detalha nas observações.
    """
    obs_padrao_ini = "Horário inicial considerado para contabilizar a permanência em cada encontro."
    obs_padrao_fim = "Horário final considerado para contabilizar a permanência em cada encontro."

    encontros = config.get("ENCONTROS") or []
    pares = [(str(e.get("horario_inicio", "")).strip(), str(e.get("horario_fim", "")).strip()) for e in encontros]
    pares_preenchidos = [(i, f) for i, f in pares if i or f]

    if not pares_preenchidos:
        return (
            formatar_valor_configuracao("HORARIO_INICIO", config.get("HORARIO_INICIO", ""), config),
            formatar_valor_configuracao("HORARIO_FIM", config.get("HORARIO_FIM", ""), config),
            obs_padrao_ini,
            obs_padrao_fim,
        )

    unicos = set(pares)
    if len(unicos) == 1:
        ini_u, fim_u = next(iter(unicos))
        return (
            formatar_valor_configuracao("HORARIO_INICIO", ini_u, config),
            formatar_valor_configuracao("HORARIO_FIM", fim_u, config),
            obs_padrao_ini,
            obs_padrao_fim,
        )

    detalhes_ini = " | ".join(
        f"Enc. {idx}: {ini or '-'}" for idx, (ini, _) in enumerate(pares, start=1)
    )
    detalhes_fim = " | ".join(
        f"Enc. {idx}: {fim or '-'}" for idx, (_, fim) in enumerate(pares, start=1)
    )
    return (
        "Variável por encontro",
        "Variável por encontro",
        f"Por encontro: {detalhes_ini}",
        f"Por encontro: {detalhes_fim}",
    )


def criar_aba_informacoes_curso(config: Optional[Dict[str, Any]] = None) -> pd.DataFrame:
    """
    Cria DataFrame para a aba 'Informações do Curso'.
    Contém 3 colunas amigáveis:
    - 'Item': Nome descritivo da informação do curso
    - 'Configuração': Valor formatado de modo acessível e não técnico (ex: '75%', '30 minutos')
    - 'Observação': Breve explicação sobre a finalidade da informação
    """
    if not config:
        config = {}

    pct_encontros = config.get("PERCENTUAL_MINIMO_ENCONTROS", 0.75)
    try:
        pct_encontros_num = float(str(pct_encontros).replace("%", "").replace(",", "."))
        if pct_encontros_num > 1.0:
            pct_encontros_num = pct_encontros_num / 100.0
    except (ValueError, TypeError):
        pct_encontros_num = 0.75

    pct_carga = config.get("PERCENTUAL_MINIMO_CARGA", 0.75)
    try:
        pct_carga_num = float(str(pct_carga).replace("%", "").replace(",", "."))
        if pct_carga_num > 1.0:
            pct_carga_num = pct_carga_num / 100.0
    except (ValueError, TypeError):
        pct_carga_num = 0.75

    data_emissao = config.get("DATA_EMISSAO")
    if not data_emissao:
        data_emissao = config.get("DATA_FIM") or config.get("DATA_INICIO") or ""

    val_h_ini, val_h_fim, obs_h_ini, obs_h_fim = _resumir_horarios_encontros(config)

    linhas = [
        {
            "Item": "Nome do Curso",
            "Configuração": formatar_valor_configuracao("NOME_DO_CURSO", config.get("NOME_DO_CURSO", ""), config),
            "Observação": "Nome oficial da capacitação que será impresso no certificado.",
        },
        {
            "Item": "Carga Horária",
            "Configuração": formatar_valor_configuracao("CARGA_HORARIA", config.get("CARGA_HORARIA", ""), config),
            "Observação": "Carga horária total prevista para o curso, utilizada para o cálculo de frequência.",
        },
        {
            "Item": "Data de Início",
            "Configuração": formatar_valor_configuracao("DATA_INICIO", config.get("DATA_INICIO", ""), config),
            "Observação": "Data do primeiro encontro ou início das atividades do treinamento.",
        },
        {
            "Item": "Data de Fim",
            "Configuração": formatar_valor_configuracao("DATA_FIM", config.get("DATA_FIM", ""), config),
            "Observação": "Data de encerramento das atividades.",
        },
        {
            "Item": "Local de Emissão",
            "Configuração": formatar_valor_configuracao("LOCAL_EMISSAO", config.get("LOCAL_EMISSAO", "Brasília — DF"), config),
            "Observação": "Cidade e UF do órgão emissor exibidas no certificado.",
        },
        {
            "Item": "Data de Emissão",
            "Configuração": formatar_valor_configuracao("DATA_EMISSAO", data_emissao, config),
            "Observação": "Data oficial de registro e expedição impressa no certificado.",
        },
        {
            "Item": "Percentual Mínimo de Carga Horária",
            "Configuração": pct_carga_num,
            "Observação": "Percentual mínimo da carga horária exigido para que o participante seja aprovado.",
        },
        {
            "Item": "Percentual Mínimo de Presença em Encontros",
            "Configuração": pct_encontros_num,
            "Observação": "Percentual mínimo de encontros/aulas em que o participante deve comparecer.",
        },
        {
            "Item": "Tempo Mínimo de Permanência na Reunião",
            "Configuração": formatar_valor_configuracao("TEMPO_MINIMO_PRESENCA_MINUTOS", config.get("TEMPO_MINIMO_PRESENCA_MINUTOS", 30), config),
            "Observação": "Tempo mínimo exigido em cada reunião para validação da presença no encontro.",
        },
        {
            "Item": "Horário de Início",
            "Configuração": val_h_ini,
            "Observação": obs_h_ini,
        },
        {
            "Item": "Horário de Fim",
            "Configuração": val_h_fim,
            "Observação": obs_h_fim,
        },
    ]

    return pd.DataFrame(linhas)
