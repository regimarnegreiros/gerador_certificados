"""Cruzamento com servidores/UORG, processamento de encontros, justificativas, carga horária e aptidão."""

import math
from pathlib import Path
from typing import Any, Collection, Dict, List, Optional, Tuple

import pandas as pd

from core.presenca.teams_parser import (
    ler_atividades_reuniao,
    ler_resumo_reuniao,
    processar_atividades_reuniao,
    resolver_data_encontro_consistente,
)
from core.presenca.teams_presenca_io import ler_convocados, ler_presenca
from core.presenca.tempo_texto import (
    filtrar_emails_ignorados,
    normalizar_email,
    normalizar_texto,
    segundos_em_formato_digital,
    tempo_em_segundos,
)


def localizar_coluna_servidor(colunas: Any) -> Any:
    """Localiza a coluna do nome do servidor, priorizando correspondência exata."""
    for col in colunas:
        nome = str(col).strip().upper()
        if nome in ["SERVIDOR", "NOME", "NOME SERVIDOR", "NOME DO SERVIDOR"]:
            return col

    for col in colunas:
        nome = str(col).strip().upper()
        if "SERVIDOR" in nome or "NOME" in nome:
            return col

    return None


def localizar_coluna_uorg(colunas: Any) -> Any:
    """
    Localiza a coluna correspondente a UORG na base de servidores.
    Prioriza correspondência exata para a coluna chamada exatamente 'UORG'
    (ignorando maiúsculas/minúsculas e espaços em branco nas extremidades),
    evitando selecionar colunas auxiliares de código (ex: 'COD UORG' ou 'CÓD UORG').
    """
    # 1. Prioridade absoluta: nome exatamente 'UORG'
    for col in colunas:
        if str(col).strip().upper() == "UORG":
            return col

    # 2. Busca exata por termos equivalentes conhecidos
    for col in colunas:
        nome = str(col).strip().upper()
        if nome in ["LOTACAO", "LOTAÇÃO", "UNIDADE"]:
            return col

    # 3. Busca parcial, descartando explicitamente códigos/IDs (ex: COD UORG, CÓDIGO)
    for col in colunas:
        nome = str(col).strip().upper()
        if any(cod in nome for cod in ["COD", "CÓD", "ID"]):
            continue
        if "UORG" in nome or "LOTACAO" in nome or "LOTAÇÃO" in nome or "UNIDADE" in nome:
            return col

    return None


def juntar_servidor_presenca(servidores: pd.DataFrame, presenca: pd.DataFrame) -> pd.DataFrame:
    """Cruza a presença com os servidores da ANM para obter UORG."""
    servidores = servidores.copy()
    presenca = presenca.copy()

    # Localiza coluna de servidor
    col_servidor = localizar_coluna_servidor(servidores.columns)
    if col_servidor is None:
        col_servidor = servidores.columns[0]

    # Localiza coluna UORG garantindo prioridade para o nome exato "UORG"
    col_uorg = localizar_coluna_uorg(servidores.columns)
    if col_uorg is None:
        col_uorg = servidores.columns[1] if len(servidores.columns) > 1 else col_servidor

    servidores["NOME_NORM"] = servidores[col_servidor].apply(normalizar_texto)
    presenca["Nome"] = presenca["Nome"].apply(normalizar_texto)
    presenca["NOME_NORM"] = presenca["Nome"]

    uorg_map = servidores.drop_duplicates(subset=["NOME_NORM"])[["NOME_NORM", col_uorg]].rename(columns={col_uorg: "UORG"})

    presentes = presenca.merge(
        uorg_map,
        on="NOME_NORM",
        how="left"
    )

    col_duracao = "Duração da Reunião" if "Duração da Reunião" in presentes.columns else None
    if col_duracao is None:
        for c in presentes.columns:
            if "DURA" in str(c).upper() or "PERMANENCIA" in str(c).upper() or "TEMPO" in str(c).upper():
                col_duracao = c
                break
    if col_duracao is None:
        col_duracao = "Duração da Reunião"
        presentes[col_duracao] = "00:00:00"

    col_email = "Email" if "Email" in presentes.columns else None
    if col_email is None:
        for c in presentes.columns:
            if "EMAIL" in str(c).upper() or "CORREIO" in str(c).upper():
                col_email = c
                break
    if col_email is None:
        col_email = "Email"
        presentes[col_email] = ""

    presentes = presentes.rename(columns={col_duracao: "Duração da Reunião", col_email: "Email"})
    return presentes[["Nome", "UORG", "Email", "Duração da Reunião"]]


def marcar_comparecimento(resultado: pd.DataFrame, tempo_comparecimento_minutos: int) -> pd.DataFrame:
    """Marca comparecimento como Presente ou Ausente com base no tempo mínimo."""
    tempo_minimo_segundos = tempo_comparecimento_minutos * 60
    resultado = resultado.copy()

    resultado["Compareceu"] = resultado["Duração da Reunião"].apply(
        lambda tempo: (
            "Presente"
            if (pd.notna(tempo) and tempo_em_segundos(tempo) >= tempo_minimo_segundos)
            else "Ausente"
        )
    )
    return resultado


def criar_dados_do_encontro(resultado: pd.DataFrame, numero_encontro: int) -> pd.DataFrame:
    """Formata colunas do encontro para consolidação."""
    encontro = resultado[["Nome", "Email", "Duração da Reunião", "Compareceu"]].copy()

    encontro["Duração da Reunião"] = encontro["Duração da Reunião"].apply(
        lambda tempo: (
            segundos_em_formato_digital(tempo_em_segundos(tempo))
            if pd.notna(tempo)
            else "00:00:00"
        )
    )

    encontro = encontro.rename(
        columns={
            "Duração da Reunião": f"Encontro {numero_encontro}",
            "Compareceu": f"Comparecimento {numero_encontro}",
        }
    )
    return encontro


def calcular_presenca_por_uorg(resultado: pd.DataFrame) -> pd.DataFrame:
    """Calcula quantidade de servidores presentes por UORG no encontro."""
    presentes = resultado[resultado["Compareceu"] == "Presente"]
    if "UORG" in presentes.columns:
        contagem = presentes.groupby("UORG").size().reset_index(name="PRESENTES")
    else:
        contagem = pd.DataFrame(columns=["UORG", "PRESENTES"])
    return contagem


def processar_encontro(
    arquivo: Path,
    servidores: pd.DataFrame,
    numero_encontro: int,
    tempo_comparecimento_minutos: int,
    emails_ignorados: Optional[Collection[str]] = None,
    horario_inicio: Optional[Any] = None,
    horario_fim: Optional[Any] = None,
):
    """Processa um arquivo individual de presença de um encontro."""
    dados_atividades = ler_atividades_reuniao(arquivo)
    if dados_atividades is not None:
        if emails_ignorados:
            dados_atividades = filtrar_emails_ignorados(dados_atividades, emails_ignorados)
        resumo = ler_resumo_reuniao(arquivo)
        data_ref = resolver_data_encontro_consistente(resumo, dados_atividades)
        dados = processar_atividades_reuniao(
            dados_atividades,
            horario_inicio=horario_inicio,
            horario_fim=horario_fim,
            data_referencia=data_ref,
        )
    else:
        dados = ler_presenca(arquivo)
        if emails_ignorados:
            dados = filtrar_emails_ignorados(dados, emails_ignorados)

    resultado = juntar_servidor_presenca(servidores, dados)
    resultado = marcar_comparecimento(resultado, tempo_comparecimento_minutos)
    encontro = criar_dados_do_encontro(resultado, numero_encontro)
    por_uorg = calcular_presenca_por_uorg(resultado)
    return resultado, encontro, por_uorg


def preparar_convocados(
    caminho_convocados: Path,
    servidores: pd.DataFrame,
    emails_ignorados: Optional[Collection[str]] = None,
) -> pd.DataFrame:
    """Carrega convocados e anexa o UORG a partir da base de servidores."""
    convocados = ler_convocados(caminho_convocados)
    if emails_ignorados:
        convocados = filtrar_emails_ignorados(convocados, emails_ignorados)
    servidores = servidores.copy()

    col_servidor = localizar_coluna_servidor(servidores.columns)
    if col_servidor is None:
        col_servidor = servidores.columns[0]

    col_uorg = localizar_coluna_uorg(servidores.columns)
    if col_uorg is None:
        col_uorg = servidores.columns[1] if len(servidores.columns) > 1 else col_servidor

    servidores["NOME_NORM"] = servidores[col_servidor].apply(normalizar_texto)
    convocados["NOME_NORM"] = convocados["Nome"].apply(normalizar_texto)

    uorg_servidores = servidores[["NOME_NORM", col_uorg]].drop_duplicates(subset=["NOME_NORM"]).rename(columns={col_uorg: "UORG"})
    convocados = convocados.merge(uorg_servidores, on="NOME_NORM", how="left").drop(columns=["NOME_NORM"])
    return convocados


def _indexar_participantes_por_email_e_nome(df: pd.DataFrame) -> Tuple[Dict[str, pd.Series], Dict[str, pd.Series], Dict[str, pd.Series]]:
    """Indexa registros de participantes por e-mail normalizado e nome normalizado."""
    por_email: Dict[str, pd.Series] = {}
    por_nome_geral: Dict[str, pd.Series] = {}
    por_nome_sem_email: Dict[str, pd.Series] = {}

    if df is None or df.empty:
        return por_email, por_nome_geral, por_nome_sem_email

    for _, row in df.iterrows():
        email_k = normalizar_email(row.get("Email", "")) if "Email" in df.columns else ""
        nome_k = normalizar_texto(row.get("Nome", "")) if "Nome" in df.columns else ""
        if email_k and email_k not in por_email:
            por_email[email_k] = row
        if nome_k and nome_k not in por_nome_geral:
            por_nome_geral[nome_k] = row
        if not email_k and nome_k and nome_k not in por_nome_sem_email:
            por_nome_sem_email[nome_k] = row

    return por_email, por_nome_geral, por_nome_sem_email


def _buscar_registro_participante(
    nome: Any,
    email: Any,
    por_email: Dict[str, pd.Series],
    por_nome_geral: Dict[str, pd.Series],
    por_nome_sem_email: Dict[str, pd.Series],
) -> Optional[pd.Series]:
    """Localiza participante priorizando Email normalizado e usando Nome como fallback quando Email estiver vazio."""
    email_k = normalizar_email(email)
    nome_k = normalizar_texto(nome)

    if email_k and email_k in por_email:
        return por_email[email_k]
    if not email_k and nome_k and nome_k in por_nome_geral:
        return por_nome_geral[nome_k]
    if email_k and nome_k and nome_k in por_nome_sem_email:
        return por_nome_sem_email[nome_k]
    return None


def calcular_total_presencas(resultados: pd.DataFrame) -> pd.DataFrame:
    """Calcula quantidade total de encontros em que o participante esteve 'Presente'."""
    if resultados is None or resultados.empty:
        return pd.DataFrame(columns=["Nome", "Email", "Presenças"])

    presentes = resultados[resultados["Compareceu"] == "Presente"]
    if presentes.empty:
        return pd.DataFrame(columns=["Nome", "Email", "Presenças"])

    contagem: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for _, row in presentes.iterrows():
        nome_raw = row.get("Nome", "")
        email_raw = row.get("Email", "") if "Email" in presentes.columns else ""
        email_k = normalizar_email(email_raw)
        nome_k = normalizar_texto(nome_raw)
        chave = ("EMAIL", email_k) if email_k else ("NOME", nome_k)
        if chave not in contagem:
            contagem[chave] = {
                "Nome": nome_raw,
                "Email": email_k if email_k else "",
                "Presenças": 0,
            }
        contagem[chave]["Presenças"] += 1

    return pd.DataFrame(list(contagem.values()), columns=["Nome", "Email", "Presenças"])


def adicionar_total_presencas(convocados: pd.DataFrame, resultados: pd.DataFrame) -> pd.DataFrame:
    """Adiciona a contagem de presenças aos convocados (cruzando por Email e fallback por Nome)."""
    relatorio = convocados.copy()
    totais = calcular_total_presencas(resultados)
    por_email, por_nome_geral, por_nome_sem_email = _indexar_participantes_por_email_e_nome(totais)

    presencas_list: List[int] = []
    for _, row in relatorio.iterrows():
        email_k = normalizar_email(row.get("Email", "")) if "Email" in relatorio.columns else ""
        nome_k = normalizar_texto(row.get("Nome", ""))
        if email_k:
            total_p = 0
            if email_k in por_email:
                total_p += int(por_email[email_k]["Presenças"])
            if nome_k and nome_k in por_nome_sem_email:
                total_p += int(por_nome_sem_email[nome_k]["Presenças"])
            presencas_list.append(total_p)
        else:
            encontrado = por_nome_geral.get(nome_k) if nome_k else None
            presencas_list.append(int(encontrado["Presenças"]) if encontrado is not None else 0)

    relatorio["Presenças"] = presencas_list
    return relatorio


def adicionar_encontros_presenca(relatorio: pd.DataFrame, encontros_presenca: List[pd.DataFrame]) -> pd.DataFrame:
    """Adiciona colunas dos encontros (Encontro X e Comparecimento X) ao relatório."""
    relatorio = relatorio.copy()
    for encontro in encontros_presenca:
        if encontro is None or encontro.empty:
            for col in encontro.columns if encontro is not None else []:
                if col not in ("Nome", "Email") and col not in relatorio.columns:
                    relatorio[col] = None
            continue

        colunas_dados = [c for c in encontro.columns if c not in ("Nome", "Email")]
        por_email, por_nome_geral, por_nome_sem_email = _indexar_participantes_por_email_e_nome(encontro)

        valores_por_col: Dict[str, List[Any]] = {c: [] for c in colunas_dados}
        for _, row in relatorio.iterrows():
            encontrado = _buscar_registro_participante(
                row.get("Nome", ""),
                row.get("Email", "") if "Email" in relatorio.columns else "",
                por_email,
                por_nome_geral,
                por_nome_sem_email,
            )
            for c in colunas_dados:
                valores_por_col[c].append(encontrado[c] if encontrado is not None else None)

        for c in colunas_dados:
            relatorio[c] = valores_por_col[c]

    qtd_encontros = len(encontros_presenca)
    for num in range(1, qtd_encontros + 1):
        col_encontro = f"Encontro {num}"
        if col_encontro in relatorio.columns:
            relatorio[col_encontro] = relatorio[col_encontro].fillna("00:00:00")

        col_comp = f"Comparecimento {num}"
        if col_comp in relatorio.columns:
            relatorio[col_comp] = relatorio[col_comp].fillna("Ausente")

    return relatorio


def aplicar_justificativas(
    relatorio: pd.DataFrame,
    arquivos_presenca: List[Path],
    justificativas: Optional[List[Dict[str, Any]]] = None,
) -> pd.DataFrame:
    """
    Aplica justificativas/abonos registrados no curso:
    para cada registro correspondente no curso (seja 'Ausente' ou 'Presente' com
    saída antecipada/parcial), define Comparecimento N = 'Justificado', garante o
    maior tempo entre o registrado e o abonado em Encontro N e recalcula 'Presenças'.
    """
    if relatorio is None or relatorio.empty or not justificativas:
        return relatorio

    relatorio = relatorio.copy()
    mapa_arquivo_para_num = {Path(arq).name: idx for idx, arq in enumerate(arquivos_presenca, start=1)}

    por_email: Dict[str, int] = {}
    por_nome: Dict[str, int] = {}
    for idx_row, row in relatorio.iterrows():
        email_k = normalizar_email(row.get("Email", "")) if "Email" in relatorio.columns else ""
        nome_k = normalizar_texto(row.get("Nome", ""))
        if email_k and email_k not in por_email:
            por_email[email_k] = idx_row
        if nome_k and nome_k not in por_nome:
            por_nome[nome_k] = idx_row

    for just in justificativas:
        arq_nome = str(just.get("arquivo_encontro", "")).strip()
        num_encontro = mapa_arquivo_para_num.get(arq_nome)
        if num_encontro is None:
            continue

        col_enc = f"Encontro {num_encontro}"
        col_comp = f"Comparecimento {num_encontro}"
        if col_enc not in relatorio.columns or col_comp not in relatorio.columns:
            continue

        email_j = normalizar_email(just.get("email", ""))
        nome_j = normalizar_texto(just.get("nome", ""))
        idx_alvo = por_email.get(email_j) if email_j else None
        if idx_alvo is None and nome_j:
            idx_alvo = por_nome.get(nome_j)
        if idx_alvo is None:
            continue

        tempo_abonado = max(0, int(just.get("tempo_abonado_segundos", 0) or 0))
        tempo_atual_seg = tempo_em_segundos(relatorio.at[idx_alvo, col_enc])
        tempo_final_seg = max(tempo_atual_seg, tempo_abonado)

        relatorio.at[idx_alvo, col_comp] = "Justificado"
        relatorio.at[idx_alvo, col_enc] = segundos_em_formato_digital(tempo_final_seg)

    # Recalcula 'Presenças' de forma idêntica à fórmula Excel (=COUNTIFS(..., "<>Ausente"))
    qtd_encontros = len(arquivos_presenca)
    novas_presencas: List[int] = []
    for _, row in relatorio.iterrows():
        total_p = 0
        for num in range(1, qtd_encontros + 1):
            col_comp = f"Comparecimento {num}"
            if col_comp in relatorio.columns:
                val = str(row.get(col_comp, "")).strip()
                if val and val.upper() != "AUSENTE":
                    total_p += 1
        novas_presencas.append(total_p)
    relatorio["Presenças"] = novas_presencas

    return relatorio


def calcular_carga_participada(linha: pd.Series, quantidade_encontros: int) -> int:
    """Soma tempo total participado em todos os encontros em segundos."""
    total = 0
    for num in range(1, quantidade_encontros + 1):
        tempo = linha.get(f"Encontro {num}")
        if pd.notna(tempo):
            total += tempo_em_segundos(tempo)
    return total


def adicionar_carga_horaria(relatorio: pd.DataFrame, quantidade_encontros: int, carga_horaria_horas: float) -> Tuple[pd.DataFrame, pd.Series]:
    """Calcula carga horária participada e percentual em relação à carga total."""
    relatorio = relatorio.copy()
    carga_segundos = relatorio.apply(lambda linha: calcular_carga_participada(linha, quantidade_encontros), axis=1)

    relatorio["CH Total"] = carga_segundos.apply(segundos_em_formato_digital)

    total_segundos_esperado = int(carga_horaria_horas * 3600)
    if total_segundos_esperado > 0:
        relatorio["% da CH Total"] = carga_segundos / total_segundos_esperado
    else:
        relatorio["% da CH Total"] = 0.0

    return relatorio, carga_segundos


def calcular_encontros_minimos(quantidade_encontros: int, percentual_minimo: float) -> int:
    """
    Calcula quantidade mínima de encontros de presença exigidos.
    Usa arredondamento para cima (math.ceil) para garantir que, caso haja
    exigência de presença (percentual > 0), seja necessário pelo menos 1 encontro.
    Evita que cursos de 1 encontro com 75% resultem em 0 encontros mínimos (o que aprovava todos).
    """
    if quantidade_encontros <= 0 or percentual_minimo <= 0:
        return 0
    encontros = math.ceil(round(quantidade_encontros * percentual_minimo, 6))
    return max(1, min(quantidade_encontros, encontros))


def adicionar_aptidao(
    relatorio: pd.DataFrame,
    carga_segundos: pd.Series,
    quantidade_encontros: int = 0,
    carga_horaria_horas: float = 0.0,
    percentual_minimo_carga: float = 0.75,
    percentual_minimo_encontros: float = 0.75,
) -> pd.DataFrame:
    """Calcula critérios de aprovação / aptidão."""
    relatorio = relatorio.copy()

    carga_total_seg = int(carga_horaria_horas * 3600)
    carga_minima_seg = int(carga_total_seg * percentual_minimo_carga)
    encontros_minimos = calcular_encontros_minimos(quantidade_encontros, percentual_minimo_encontros)

    status_presenca = (relatorio["Presenças"] >= encontros_minimos).map({True: "APTO", False: "NÃO APTO"})
    relatorio["Apto por CH"] = (carga_segundos >= carga_minima_seg).map({True: "APTO", False: "NÃO APTO"})
    relatorio["Apto por Presença"] = status_presenca
    relatorio["Apto por Encontros"] = status_presenca
    relatorio["Apto em Ambos"] = (
        (relatorio["Apto por CH"] == "APTO") & (status_presenca == "APTO")
    ).map({True: "APTO", False: "NÃO APTO"})

    return relatorio
