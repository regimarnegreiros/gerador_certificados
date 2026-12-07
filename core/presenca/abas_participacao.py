"""Construção dos DataFrames de presenças, certificação e interações (participante/encontro)."""

from datetime import datetime
from typing import Any, Dict, List, Optional

import pandas as pd

from core.presenca.regras import (
    _buscar_registro_participante,
    _indexar_participantes_por_email_e_nome,
)
from core.presenca.tempo_texto import (
    normalizar_email,
    normalizar_texto,
    segundos_em_formato_hh_mm_ss,
    tempo_em_segundos,
)


def criar_aba_presencas(relatorio: pd.DataFrame, quantidade_encontros: int) -> pd.DataFrame:
    """
    Cria DataFrame para a aba 'Presenças'.
    Contém apenas a coluna 'Nome' e as colunas 'Encontro n' e 'Comparecimento n'.
    """
    colunas_presencas = ["Nome"]
    for num in range(1, quantidade_encontros + 1):
        col_encontro = f"Encontro {num}"
        col_comp = f"Comparecimento {num}"
        if col_encontro in relatorio.columns:
            colunas_presencas.append(col_encontro)
        if col_comp in relatorio.columns:
            colunas_presencas.append(col_comp)

    colunas_existentes = [c for c in colunas_presencas if c in relatorio.columns]
    return relatorio[colunas_existentes].copy()


def organizar_colunas(relatorio: pd.DataFrame, quantidade_encontros: int = 0) -> pd.DataFrame:
    """
    Ordena as colunas da aba principal 'Certificação' de forma limpa e objetiva.
    Remove as colunas 'Encontro n' e 'Comparecimento n' (que agora ficam na aba 'Presenças').
    """
    colunas_principais = ["Nome", "UORG", "Email"]
    colunas_finais = [
        "Presenças",
        "CH Total",
        "% da CH Total",
        "Apto por CH",
        "Apto por Presença" if "Apto por Presença" in relatorio.columns else "Apto por Encontros",
        "Apto em Ambos",
    ]

    colunas_existentes = [c for c in colunas_principais + colunas_finais if c in relatorio.columns]
    return relatorio[colunas_existentes].copy()


def criar_aba_interacoes_participante(
    relatorio: pd.DataFrame,
    lista_interacoes_encontros: List[pd.DataFrame],
    lista_resultados_encontros: List[pd.DataFrame],
) -> pd.DataFrame:
    """
    Cria a Aba 1: 'Interações por participante'.
    Colunas:
    - Participante
    - Qtd Presenças
    - Câmera
    - % Câmera
    - Microfone
    - % Microfone
    - Mãos levantadas
    - Total Reações
    """
    col_nome = "Nome"
    col_email = "Email" if "Email" in relatorio.columns else None

    # Base de participantes a partir do relatório consolidado
    df_base = relatorio[[col_nome]].copy()
    if col_email:
        df_base["Email"] = relatorio[col_email]

    if "Presenças" in relatorio.columns:
        df_base["Presenças"] = relatorio["Presenças"]
    else:
        df_base["Presenças"] = 0

    mapas_encontros = [
        (
            _indexar_participantes_por_email_e_nome(df_int),
            _indexar_participantes_por_email_e_nome(df_res),
        )
        for df_int, df_res in zip(lista_interacoes_encontros, lista_resultados_encontros)
    ]

    dados_participantes = []

    for _, part in df_base.iterrows():
        nome = normalizar_texto(part[col_nome])
        email = part["Email"] if col_email else ""
        qtd_presencas = int(part["Presenças"])

        presencas_com_camera = 0
        presencas_com_microfone = 0
        total_maos = 0
        total_reacoes = 0

        for mapas_int, mapas_res in mapas_encontros:
            # Verifica comparecimento no encontro
            row_res = _buscar_registro_participante(nome, email, *mapas_res)
            compareceu = bool(row_res is not None and row_res.get("Compareceu") == "Presente")

            # Localiza dados de interação do participante no encontro
            row_int = _buscar_registro_participante(nome, email, *mapas_int)
            if row_int is not None:
                cam_ligou = int(row_int.get("camera_ligou", 0))
                mic_ligou = int(row_int.get("microfone_ligou", 0))
                maos = int(row_int.get("maos_qtd", 0))
                reac = int(row_int.get("reacoes_qtd", 0))

                total_maos += maos
                total_reacoes += reac

                # Se compareceu ao encontro e ligou a câmera, contabiliza 1 presença com câmera
                if compareceu and cam_ligou >= 1:
                    presencas_com_camera += 1
                elif cam_ligou >= 1 and qtd_presencas > 0:
                    presencas_com_camera += 1

                # Se compareceu ao encontro e desativou mudo, contabiliza 1 presença com microfone
                if compareceu and mic_ligou >= 1:
                    presencas_com_microfone += 1
                elif mic_ligou >= 1 and qtd_presencas > 0:
                    presencas_com_microfone += 1

        if qtd_presencas > 0:
            presencas_com_camera = min(presencas_com_camera, qtd_presencas)
            presencas_com_microfone = min(presencas_com_microfone, qtd_presencas)
            cobertura_cam = presencas_com_camera / qtd_presencas
            cobertura_mic = presencas_com_microfone / qtd_presencas
        else:
            presencas_com_camera = 0
            presencas_com_microfone = 0
            cobertura_cam = 0.0
            cobertura_mic = 0.0

        dados_participantes.append({
            "Participante": nome,
            "Qtd Presenças": qtd_presencas,
            "Câmera": presencas_com_camera,
            "% Câmera": cobertura_cam,
            "Microfone": presencas_com_microfone,
            "% Microfone": cobertura_mic,
            "Mãos levantadas": total_maos,
            "Total Reações": total_reacoes,
        })

    df_aba1 = pd.DataFrame(dados_participantes)
    if "Participante" in df_aba1.columns:
        df_aba1 = df_aba1.sort_values(
            by="Participante",
            ascending=True,
            key=lambda col: col.astype(str).str.strip().str.lower()
        ).reset_index(drop=True)
    return df_aba1


def _calcular_tempo_medio_encontro_seg(
    resumo: Dict[str, Any],
    df_res: pd.DataFrame,
    config: Optional[Dict[str, Any]] = None,
) -> int:
    """Calcula o tempo médio de participação do encontro (priorizando tempos recortados quando aplicável)."""
    if resumo.get("tempo_medio_recortado_segundos") is not None:
        return int(resumo["tempo_medio_recortado_segundos"])
    if resumo.get("tempo_medio_recortado_calculado"):
        return int(resumo.get("tempo_medio_segundos", 0) or 0)

    recorte_ativo = bool(resumo.get("recorte_aplicado")) or bool(
        config
        and (
            config.get("TM_INICIO") is not None
            or config.get("TM_FIM") is not None
            or str(config.get("HORARIO_INICIO", "")).strip()
            or str(config.get("HORARIO_FIM", "")).strip()
        )
    )
    if recorte_ativo and df_res is not None and "Duração da Reunião" in df_res.columns:
        tempos_presentes = [
            tempo_em_segundos(t) for t in df_res["Duração da Reunião"]
            if tempo_em_segundos(t) > 0
        ]
        return int(round(sum(tempos_presentes) / len(tempos_presentes))) if tempos_presentes else 0

    seg_tm = resumo.get("tempo_medio_segundos", 0)
    if seg_tm == 0:
        seg_tm_raw = resumo.get("tempo_medio_str", "")
        if seg_tm_raw:
            seg_tm = tempo_em_segundos(seg_tm_raw)
    if seg_tm == 0 and df_res is not None and "Duração da Reunião" in df_res.columns:
        tempos = [tempo_em_segundos(t) for t in df_res["Duração da Reunião"] if tempo_em_segundos(t) > 0]
        seg_tm = int(round(sum(tempos) / len(tempos))) if tempos else 0
    return int(seg_tm)


def criar_aba_interacoes_encontro(
    total_convocados: int,
    lista_resumos: List[Dict[str, Any]],
    lista_interacoes_encontros: List[pd.DataFrame],
    lista_resultados_encontros: List[pd.DataFrame],
    config: Optional[Dict[str, Any]] = None,
) -> pd.DataFrame:
    """
    Cria a Aba 2: 'Interações por encontro'.
    Colunas:
    - ID
    - Data
    - CH Realizada
    - Tempo Médio
    - Presentes
    - Ligou a câmera
    - Ligou o microfone
    - Levantou a mão
    - Reações
    """
    linhas = []
    data_inicio_cfg = config.get("DATA_INICIO", "") if config else ""

    for idx, (resumo, df_int, df_res) in enumerate(
        zip(lista_resumos, lista_interacoes_encontros, lista_resultados_encontros),
        start=1
    ):
        data_enc = resumo.get("data") or data_inicio_cfg or ""

        # Duração da reunião em formato digital 00:00:00
        dur_seg = resumo.get("duracao_segundos", 0)
        if dur_seg == 0:
            dur_str_raw = resumo.get("duracao_str", "")
            if dur_str_raw:
                dur_seg = tempo_em_segundos(dur_str_raw)
        if dur_seg == 0 and "Duração da Reunião" in df_res.columns:
            dur_seg = max([tempo_em_segundos(t) for t in df_res["Duração da Reunião"]], default=0)

        dur_str = segundos_em_formato_hh_mm_ss(dur_seg)

        # Tempo médio de participação em formato digital 00:00:00
        tempo_medio_seg = _calcular_tempo_medio_encontro_seg(resumo, df_res, config=config)

        tempo_medio_str = segundos_em_formato_hh_mm_ss(tempo_medio_seg)

        # Presentes em formato 'X de Y' para eliminar aviso de heurística de data do Excel
        presentes_count = int((df_res["Compareceu"] == "Presente").sum()) if "Compareceu" in df_res.columns else 0
        txt_presentes = f"{presentes_count} de {total_convocados}"

        # Ligou a câmera e Ligou o microfone (usuários presentes naquele dia)
        if "Compareceu" in df_res.columns and not df_int.empty:
            df_pres_dia = df_res[df_res["Compareceu"] == "Presente"]
            emails_pres = (
                {normalizar_email(e) for e in df_pres_dia["Email"] if normalizar_email(e)}
                if "Email" in df_pres_dia.columns
                else set()
            )
            nomes_pres = {normalizar_texto(n) for n in df_pres_dia["Nome"] if normalizar_texto(n)}

            def _esta_presente(row_int):
                em = normalizar_email(row_int.get("Email", ""))
                if em and em in emails_pres:
                    return True
                nm = normalizar_texto(row_int.get("Nome", ""))
                return nm in nomes_pres

            df_int_presentes = df_int[df_int.apply(_esta_presente, axis=1)]
            camera_count = int((df_int_presentes["camera_ligou"] >= 1).sum()) if not df_int_presentes.empty else 0
            microfone_count = int((df_int_presentes["microfone_ligou"] >= 1).sum()) if not df_int_presentes.empty else 0
        else:
            camera_count = int((df_int["camera_ligou"] >= 1).sum()) if not df_int.empty else 0
            microfone_count = int((df_int["microfone_ligou"] >= 1).sum()) if not df_int.empty else 0

        txt_camera = f"{camera_count} de {presentes_count}"
        txt_microfone = f"{microfone_count} de {presentes_count}"

        # Mãos levantadas no encontro
        maos_count = int(df_int["maos_qtd"].sum()) if not df_int.empty else 0

        # Reações no encontro
        reacoes_count = int(df_int["reacoes_qtd"].sum()) if not df_int.empty else 0

        linhas.append({
            "ID": idx,
            "Data": data_enc,
            "CH Realizada": dur_str,
            "Tempo Médio": tempo_medio_str,
            "Presentes": txt_presentes,
            "Ligou a câmera": txt_camera,
            "Ligou o microfone": txt_microfone,
            "Levantou a mão": maos_count,
            "Reações": reacoes_count,
        })

    def _parse_data_para_sort(d_str: str) -> datetime:
        if not d_str:
            return datetime(9999, 12, 31)
        try:
            return datetime.strptime(d_str, "%d/%m/%Y")
        except Exception:
            return datetime(9999, 12, 31)

    linhas.sort(key=lambda r: _parse_data_para_sort(r.get("Data", "")))
    for idx_novo, r in enumerate(linhas, start=1):
        r["ID"] = idx_novo

    return pd.DataFrame(linhas)
