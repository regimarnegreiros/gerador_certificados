"""Formatação específica e injeção de fórmulas dinâmicas por aba no workbook OpenPyXL."""

import math
from typing import Any, Dict, List, Optional

from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from core.presenca.tempo_texto import tempo_em_segundos


def formatar_aba_certificacao(planilha, estilos, workbook=None, mapa_cacheados=None):
    """
    Aplica formatação específica e refinada para a aba 'Certificação',
    injetando fórmulas dinâmicas e regras de formatação condicional para as colunas de Aptidão.
    """
    if workbook is None:
        return

    # 1. Identifica colunas pelo cabeçalho (linha 1)
    col_nome = "A"
    col_pres = None
    col_ch = None
    col_pct_ch = None
    col_apto_ch = None
    col_apto_pres = None
    col_apto_ambos = None

    for col_idx in range(1, planilha.max_column + 1):
        val_cab = str(planilha.cell(row=1, column=col_idx).value or "").strip()
        letra = get_column_letter(col_idx)
        if val_cab.lower() in ("nome", "participante", "servidor"):
            col_nome = letra
        elif val_cab == "Presenças":
            col_pres = letra
        elif val_cab == "CH Total":
            col_ch = letra
        elif val_cab == "% da CH Total":
            col_pct_ch = letra
        elif val_cab in ("Apto por CH", "Apto ao Certificado"):
            col_apto_ch = letra
        elif val_cab.startswith("Apto por Presença") or val_cab.startswith("Apto por Encontros"):
            col_apto_pres = letra
        elif val_cab == "Apto em Ambos":
            col_apto_ambos = letra

    # 2. Localiza parâmetros na aba 'Informações do Curso'
    r_ch_info = 3
    r_pct_ch_info = 8
    r_pct_enc_info = 9
    if "Informações do Curso" in workbook.sheetnames:
        ws_info = workbook["Informações do Curso"]
        for r in range(2, ws_info.max_row + 1):
            item_txt = str(ws_info.cell(row=r, column=1).value or "").strip()
            if item_txt == "Carga Horária":
                r_ch_info = r
            elif item_txt == "Percentual Mínimo de Carga Horária":
                r_pct_ch_info = r
            elif item_txt == "Percentual Mínimo de Presença em Encontros":
                r_pct_enc_info = r

    # 3. Localiza 'Quantidade de encontros' na aba 'Custos'
    r_enc_custos = 6
    if "Custos" in workbook.sheetnames:
        ws_custos = workbook["Custos"]
        for r in range(2, ws_custos.max_row + 1):
            item_txt = str(ws_custos.cell(row=r, column=1).value or "").strip()
            if item_txt == "Quantidade de encontros":
                r_enc_custos = r
                break

    # 4. Mapeia colunas de duração e comparecimento na aba 'Presenças'
    cols_comp_pres = []
    cols_dur_pres = []
    if "Presenças" in workbook.sheetnames:
        ws_pres = workbook["Presenças"]
        num_enc = (ws_pres.max_column - 1) // 2
        for idx in range(1, num_enc + 1):
            col_dur_idx = 2 * idx
            col_comp_idx = 2 * idx + 1
            if col_comp_idx <= ws_pres.max_column:
                cols_dur_pres.append(get_column_letter(col_dur_idx))
                cols_comp_pres.append(get_column_letter(col_comp_idx))

    # 5. Injeta fórmulas linha a linha para cada participante
    for num_linha in range(2, planilha.max_row + 1):
        # A. Presenças (conta presenças não 'Ausente' via COUNTIFS em intervalo contínuo)
        if col_pres and cols_comp_pres:
            cel_pres = planilha[f"{col_pres}{num_linha}"]
            if mapa_cacheados is not None and cel_pres.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_pres.coordinate] = cel_pres.value
            col_fim = cols_comp_pres[-1] if cols_comp_pres else cols_dur_pres[-1]
            cel_pres.value = f'=COUNTIFS(\'Presenças\'!B{num_linha}:{col_fim}{num_linha}, "?*", \'Presenças\'!B{num_linha}:{col_fim}{num_linha}, "<>Ausente")'
            cel_pres.number_format = "0"
            cel_pres.alignment = Alignment(horizontal="center", vertical="center")

        # B. CH Total (soma durações via SUMIF filtrando apenas colunas de Encontro no cabeçalho)
        # Isso pula de forma 100% segura as células de comparecimento/justificativa mesmo se contiverem números
        if col_ch and cols_dur_pres:
            cel_ch = planilha[f"{col_ch}{num_linha}"]
            if mapa_cacheados is not None and cel_ch.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_ch.coordinate] = cel_ch.value
            col_fim = cols_comp_pres[-1] if cols_comp_pres else cols_dur_pres[-1]
            cel_ch.value = f"=SUMIF('Presenças'!$B$1:${col_fim}$1, \"Encontro*\", 'Presenças'!B{num_linha}:{col_fim}{num_linha})"
            cel_ch.number_format = "[h]:mm:ss"
            cel_ch.alignment = Alignment(horizontal="center", vertical="center")

        # C. % da CH Total
        if col_pct_ch and col_ch:
            cel_pct = planilha[f"{col_pct_ch}{num_linha}"]
            if mapa_cacheados is not None and cel_pct.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_pct.coordinate] = cel_pct.value
            cel_pct.value = f"=IF('Informações do Curso'!$B${r_ch_info}>0, ({col_ch}{num_linha}*24)/'Informações do Curso'!$B${r_ch_info}, 0)"
            cel_pct.number_format = "0.0%"
            cel_pct.alignment = Alignment(horizontal="center", vertical="center")

        # D. Apto por CH
        if col_apto_ch and col_pct_ch:
            cel_apto_ch_cell = planilha[f"{col_apto_ch}{num_linha}"]
            if mapa_cacheados is not None and cel_apto_ch_cell.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_apto_ch_cell.coordinate] = cel_apto_ch_cell.value
            cel_apto_ch_cell.value = f'=IF({col_pct_ch}{num_linha}>=\'Informações do Curso\'!$B${r_pct_ch_info}, "APTO", "NÃO APTO")'
            cel_apto_ch_cell.alignment = Alignment(horizontal="center", vertical="center")

        # E. Apto por Presença
        if col_apto_pres and col_pres:
            cel_apto_pres_cell = planilha[f"{col_apto_pres}{num_linha}"]
            if mapa_cacheados is not None and cel_apto_pres_cell.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_apto_pres_cell.coordinate] = cel_apto_pres_cell.value
            cel_apto_pres_cell.value = (
                f"=IF({col_pres}{num_linha}>=MAX(1, ROUNDUP('Custos'!$B${r_enc_custos} * 'Informações do Curso'!$B${r_pct_enc_info}, 0)), "
                f'"APTO", "NÃO APTO")'
            )
            cel_apto_pres_cell.alignment = Alignment(horizontal="center", vertical="center")

        # F. Apto em Ambos
        if col_apto_ambos and col_apto_ch and col_apto_pres:
            cel_ambos = planilha[f"{col_apto_ambos}{num_linha}"]
            if mapa_cacheados is not None and cel_ambos.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_ambos.coordinate] = cel_ambos.value
            cel_ambos.value = f'=IF(AND({col_apto_ch}{num_linha}="APTO", {col_apto_pres}{num_linha}="APTO"), "APTO", "NÃO APTO")'
            cel_ambos.alignment = Alignment(horizontal="center", vertical="center")

    # 6. Formatação Condicional para colunas de Aptidão
    if col_apto_ch and col_apto_ambos and planilha.max_row >= 2:
        rule_apto = CellIsRule(
            operator="equal",
            formula=['"APTO"'],
            stopIfTrue=True,
            fill=estilos["apto_fill"],
            font=estilos["apto_font"],
        )
        rule_nao_apto = CellIsRule(
            operator="equal",
            formula=['"NÃO APTO"'],
            stopIfTrue=True,
            fill=estilos["nao_apto_fill"],
            font=estilos["nao_apto_font"],
        )
        faixa = f"{col_apto_ch}2:{col_apto_ambos}{planilha.max_row}"
        planilha.conditional_formatting.add(faixa, rule_apto)
        planilha.conditional_formatting.add(faixa, rule_nao_apto)


def formatar_aba_interacoes_participante(planilha, estilos, workbook=None, mapa_cacheados=None):
    """
    Aplica formatação específica e refinada para a aba 'Interações por participante',
    injetando fórmulas dinâmicas para 'Qtd Presenças', '% Câmera' e '% Microfone'.
    """
    if workbook is None:
        return

    # 1. Identifica colunas pelo cabeçalho
    col_pres = None
    col_cam = None
    col_pct_cam = None
    col_mic = None
    col_pct_mic = None

    for col_idx in range(1, planilha.max_column + 1):
        val_cab = str(planilha.cell(row=1, column=col_idx).value or "").strip()
        letra = get_column_letter(col_idx)
        if val_cab in ("Qtd Presenças", "Quantidade de presenças", "Presenças"):
            col_pres = letra
        elif val_cab in ("Câmera", "Presenças com câmera"):
            col_cam = letra
        elif val_cab in ("% Câmera", "Percentual Câmera"):
            col_pct_cam = letra
        elif val_cab in ("Microfone", "Presenças com microfone"):
            col_mic = letra
        elif val_cab in ("% Microfone", "Percentual Microfone"):
            col_pct_mic = letra

    # 2. Localiza coluna de presenças na aba 'Certificação'
    col_pres_cert = "D"
    if "Certificação" in workbook.sheetnames:
        ws_cert = workbook["Certificação"]
        for col_idx in range(1, ws_cert.max_column + 1):
            if str(ws_cert.cell(row=1, column=col_idx).value or "").strip() == "Presenças":
                col_pres_cert = get_column_letter(col_idx)
                break

    # 3. Injeta fórmulas
    for num_linha in range(2, planilha.max_row + 1):
        # A. Qtd Presenças vinculada à aba Certificação
        if col_pres:
            cel_pres = planilha[f"{col_pres}{num_linha}"]
            if mapa_cacheados is not None and cel_pres.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_pres.coordinate] = cel_pres.value
            cel_pres.value = f"='Certificação'!{col_pres_cert}{num_linha}"
            cel_pres.number_format = "0"
            cel_pres.alignment = Alignment(horizontal="center", vertical="center")

        # B. % Câmera
        if col_pct_cam and col_cam and col_pres:
            cel_pct_cam = planilha[f"{col_pct_cam}{num_linha}"]
            if mapa_cacheados is not None and cel_pct_cam.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_pct_cam.coordinate] = cel_pct_cam.value
            cel_pct_cam.value = f"=IF({col_pres}{num_linha}>0, {col_cam}{num_linha}/{col_pres}{num_linha}, 0)"
            cel_pct_cam.number_format = "0.0%"
            cel_pct_cam.alignment = Alignment(horizontal="center", vertical="center")

        # C. % Microfone
        if col_pct_mic and col_mic and col_pres:
            cel_pct_mic = planilha[f"{col_pct_mic}{num_linha}"]
            if mapa_cacheados is not None and cel_pct_mic.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_pct_mic.coordinate] = cel_pct_mic.value
            cel_pct_mic.value = f"=IF({col_pres}{num_linha}>0, {col_mic}{num_linha}/{col_pres}{num_linha}, 0)"
            cel_pct_mic.number_format = "0.0%"
            cel_pct_mic.alignment = Alignment(horizontal="center", vertical="center")


def formatar_aba_interacoes_encontro(planilha, estilos, workbook=None, mapa_cacheados=None):
    """
    Aplica formatação específica e refinada para a aba 'Interações por encontro',
    injetando fórmulas dinâmicas para 'Tempo Médio' e 'Presentes' (formato 'x de y').
    """
    if workbook is None:
        return

    # 1. Identifica colunas
    col_tm = None
    col_presentes = None

    for col_idx in range(1, planilha.max_column + 1):
        val_cab = str(planilha.cell(row=1, column=col_idx).value or "").strip()
        letra = get_column_letter(col_idx)
        if val_cab in ("Tempo Médio", "Tempo médio"):
            col_tm = letra
        elif val_cab == "Presentes":
            col_presentes = letra

    # 2. Localiza linha 'Convidados a participar' na aba 'Indicadores'
    r_conv = 2
    if "Indicadores" in workbook.sheetnames:
        ws_ind = workbook["Indicadores"]
        for r in range(2, ws_ind.max_row + 1):
            if str(ws_ind.cell(row=r, column=1).value or "").strip() == "Convidados a participar":
                r_conv = r
                break

    # 3. Injeta fórmulas para cada encontro
    # Na aba 'Interações por encontro', a linha r = idx + 1 corresponde ao Encontro idx
    for num_linha in range(2, planilha.max_row + 1):
        idx_encontro = num_linha - 1
        col_dur_letter = get_column_letter(2 * idx_encontro)
        col_comp_letter = get_column_letter(2 * idx_encontro + 1)

        # Tempo Médio
        if col_tm:
            cel_tm = planilha[f"{col_tm}{num_linha}"]
            if mapa_cacheados is not None and cel_tm.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_tm.coordinate] = cel_tm.value
            cel_tm.value = f"=IFERROR(AVERAGEIF('Presenças'!{col_dur_letter}:{col_dur_letter}, \">0\"), 0)"
            cel_tm.number_format = "hh:mm:ss"
            cel_tm.alignment = Alignment(horizontal="center", vertical="center")

        # Presentes ('x de y')
        if col_presentes:
            cel_pres = planilha[f"{col_presentes}{num_linha}"]
            if mapa_cacheados is not None and cel_pres.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_pres.coordinate] = cel_pres.value
            cel_pres.value = (
                f"=COUNTIFS('Presenças'!{col_comp_letter}:{col_comp_letter}, \"<>Ausente\", "
                f"'Presenças'!{col_comp_letter}:{col_comp_letter}, \"<>\") & \" de \" & Indicadores!$B${r_conv}"
            )
            cel_pres.alignment = Alignment(horizontal="center", vertical="center")


def formatar_aba_indicadores(planilha, estilos, workbook=None, mapa_cacheados=None):
    """Aplica formatação específica e refinada para a aba 'Indicadores', injetando fórmulas dinâmicas."""
    borda_celula = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    planilha.row_dimensions[1].height = 28

    # Mapeia linhas pelos nomes dos indicadores
    mapa_linhas = {}
    for num_linha in range(2, planilha.max_row + 1):
        ind_nome = str(planilha.cell(row=num_linha, column=1).value or "").strip()
        mapa_linhas[ind_nome] = num_linha

    r_conv = mapa_linhas.get("Convidados a participar", 2)
    r_tot = mapa_linhas.get("Participantes totais", 3)
    r_cert = mapa_linhas.get("Participantes certificados", 4)
    r_tm = mapa_linhas.get("Tempo médio de participação", 6)
    r_taxa = mapa_linhas.get("Taxa de certificação", 7)
    r_cam = mapa_linhas.get("Participações com Câmera", 8)
    r_mic = mapa_linhas.get("Participações com Microfone", 9)
    r_reac = mapa_linhas.get("Total de reações", 10)
    r_maos = mapa_linhas.get("Total de mãos levantadas", 11)

    # Injeção de fórmulas dinâmicas caso workbook fornecido
    if workbook is not None:
        # 1. Certificação: Convidados a participar, Participantes totais, Participantes certificados e Tempo médio
        if "Certificação" in workbook.sheetnames:
            ws_cert = workbook["Certificação"]

            col_nome = "A"
            col_pres = None
            col_ch = None
            col_apto = None
            for col_idx in range(1, ws_cert.max_column + 1):
                val_cab = str(ws_cert.cell(row=1, column=col_idx).value or "").strip()
                if val_cab.lower() in ("nome", "participante", "servidor"):
                    col_nome = get_column_letter(col_idx)
                elif val_cab == "Presenças":
                    col_pres = get_column_letter(col_idx)
                elif val_cab == "CH Total":
                    col_ch = get_column_letter(col_idx)
                elif val_cab in ("Apto por CH", "Apto ao Certificado"):
                    col_apto = get_column_letter(col_idx)

            if "Convidados a participar" in mapa_linhas:
                cel = planilha.cell(row=r_conv, column=2)
                if mapa_cacheados is not None and cel.value is not None:
                    mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
                cel.value = f"=MAX(0, COUNTA('Certificação'!{col_nome}:{col_nome}) - 1)"
            if col_pres and "Participantes totais" in mapa_linhas:
                cel = planilha.cell(row=r_tot, column=2)
                if mapa_cacheados is not None and cel.value is not None:
                    mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
                cel.value = f'=COUNTIF(\'Certificação\'!{col_pres}:{col_pres}, ">=1")'
            if col_apto and "Participantes certificados" in mapa_linhas:
                cel = planilha.cell(row=r_cert, column=2)
                if mapa_cacheados is not None and cel.value is not None:
                    mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
                cel.value = f'=COUNTIF(\'Certificação\'!{col_apto}:{col_apto}, "APTO")'
            if col_ch and "Tempo médio de participação" in mapa_linhas:
                cel = planilha.cell(row=r_tm, column=2)
                if mapa_cacheados is not None and cel.value is not None:
                    mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
                cel.value = f'=IFERROR(AVERAGEIF(\'Certificação\'!{col_ch}:{col_ch}, ">0"), 0)'

        # 2. Taxa de certificação: Certificados (B4) / Convidados (B2)
        if "Taxa de certificação" in mapa_linhas and "Convidados a participar" in mapa_linhas and "Participantes certificados" in mapa_linhas:
            cel = planilha.cell(row=r_taxa, column=2)
            if mapa_cacheados is not None and cel.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
            cel.value = f"=IF(B{r_conv}>0, B{r_cert}/B{r_conv}, 0)"

        # 3. Interações por participante: Câmera, Microfone, Reações, Mãos
        if "Interações por participante" in workbook.sheetnames:
            ws_part = workbook["Interações por participante"]

            col_cam = None
            col_mic = None
            col_reac = None
            col_maos = None

            for col_idx in range(1, ws_part.max_column + 1):
                val_cab = str(ws_part.cell(row=1, column=col_idx).value or "").strip()
                if val_cab in ("Câmera", "Presenças com câmera"):
                    col_cam = get_column_letter(col_idx)
                elif val_cab in ("Microfone", "Presenças com microfone"):
                    col_mic = get_column_letter(col_idx)
                elif val_cab in ("Total Reações", "Quantidade de reações"):
                    col_reac = get_column_letter(col_idx)
                elif val_cab in ("Mãos levantadas", "Mãos"):
                    col_maos = get_column_letter(col_idx)

            if col_cam and "Participações com Câmera" in mapa_linhas and "Participantes totais" in mapa_linhas:
                cel = planilha.cell(row=r_cam, column=2)
                if mapa_cacheados is not None and cel.value is not None:
                    mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
                cel.value = f'=IF(B{r_tot}>0, COUNTIF(\'Interações por participante\'!{col_cam}:{col_cam}, ">=1")/B{r_tot}, 0)'
            if col_mic and "Participações com Microfone" in mapa_linhas and "Participantes totais" in mapa_linhas:
                cel = planilha.cell(row=r_mic, column=2)
                if mapa_cacheados is not None and cel.value is not None:
                    mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
                cel.value = f'=IF(B{r_tot}>0, COUNTIF(\'Interações por participante\'!{col_mic}:{col_mic}, ">=1")/B{r_tot}, 0)'
            if col_reac and "Total de reações" in mapa_linhas:
                cel = planilha.cell(row=r_reac, column=2)
                if mapa_cacheados is not None and cel.value is not None:
                    mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
                cel.value = f"=SUM('Interações por participante'!{col_reac}:{col_reac})"
            if col_maos and "Total de mãos levantadas" in mapa_linhas:
                cel = planilha.cell(row=r_maos, column=2)
                if mapa_cacheados is not None and cel.value is not None:
                    mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
                cel.value = f"=SUM('Interações por participante'!{col_maos}:{col_maos})"

    for num_linha in range(2, planilha.max_row + 1):
        planilha.row_dimensions[num_linha].height = 24
        cor_fundo = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]

        cel_ind = planilha.cell(row=num_linha, column=1)
        cel_res = planilha.cell(row=num_linha, column=2)

        for cel in (cel_ind, cel_res):
            cel.fill = cor_fundo
            cel.border = borda_celula

        cel_ind.font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
        cel_ind.alignment = Alignment(horizontal="left", vertical="center")

        ind_nome = str(cel_ind.value or "")

        # Formata porcentagens como número nativo do Excel com formatação percentual ("0%" ou "0.0%")
        if any(termo in ind_nome for termo in ["Taxa", "Participações", "Porcentagem", "%"]):
            if not str(cel_res.value or "").startswith("="):
                try:
                    val_limpo = str(cel_res.value or "").replace("%", "").strip().replace(",", ".")
                    num_pct = float(val_limpo)
                    if num_pct > 1.0:
                        num_pct = num_pct / 100.0
                    cel_res.value = num_pct
                except (ValueError, TypeError):
                    pass
            cel_res.number_format = "0.0%"
            cel_res.alignment = Alignment(horizontal="center", vertical="center")
            cel_res.font = Font(name="Calibri", size=11, bold=True, color="000000")
        elif "Tempo médio" in ind_nome:
            cel_res.number_format = "hh:mm:ss"
            cel_res.alignment = Alignment(horizontal="center", vertical="center")
            cel_res.font = Font(name="Calibri", size=11, bold=False, color="000000")
        else:
            cel_res.alignment = Alignment(horizontal="center", vertical="center")
            cel_res.font = Font(name="Calibri", size=11, bold=False, color="000000")


def formatar_aba_custos(planilha, estilos, workbook=None, mapa_cacheados=None):
    """Aplica formatação específica e refinada para a aba 'Custos', injetando fórmulas dinâmicas."""
    borda_celula = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    planilha.row_dimensions[1].height = 28

    # Mapeia linhas pelos nomes dos itens
    mapa_linhas = {}
    for num_linha in range(2, planilha.max_row + 1):
        item_nome = str(planilha.cell(row=num_linha, column=1).value or "").strip()
        mapa_linhas[item_nome] = num_linha

    r_conv = mapa_linhas.get("Convidados a participar", 2)
    r_tot = mapa_linhas.get("Participantes totais", 3)
    r_cert = mapa_linhas.get("Participantes certificados", 4)
    r_custo = mapa_linhas.get("Custo total", 5)
    r_encontros = mapa_linhas.get("Quantidade de encontros", 6)
    r_ch_prev = mapa_linhas.get("Carga horária", 7)
    r_ch_real = mapa_linhas.get("Carga horária realizada", 8)
    r_tm_real = mapa_linhas.get("Tempo médio de participação realizado", mapa_linhas.get("Tempo médio de participação", 9))

    # Se workbook fornecido e contém a aba Indicadores, vincula convidados, totais, certificados e tempo médio
    if workbook is not None and "Indicadores" in workbook.sheetnames:
        ws_ind = workbook["Indicadores"]
        mapa_ind_linhas = {}
        for r in range(2, ws_ind.max_row + 1):
            ind_nome = str(ws_ind.cell(row=r, column=1).value or "").strip()
            mapa_ind_linhas[ind_nome] = r

        r_ind_conv = mapa_ind_linhas.get("Convidados a participar", 2)
        r_ind_tot = mapa_ind_linhas.get("Participantes totais", 3)
        r_ind_cert = mapa_ind_linhas.get("Participantes certificados", 4)
        r_ind_tm = mapa_ind_linhas.get("Tempo médio de participação", 6)

        if "Convidados a participar" in mapa_linhas:
            cel = planilha.cell(row=r_conv, column=2)
            if mapa_cacheados is not None and cel.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
            cel.value = f"=Indicadores!B{r_ind_conv}"
        if "Participantes totais" in mapa_linhas:
            cel = planilha.cell(row=r_tot, column=2)
            if mapa_cacheados is not None and cel.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
            cel.value = f"=Indicadores!B{r_ind_tot}"
        if "Participantes certificados" in mapa_linhas:
            cel = planilha.cell(row=r_cert, column=2)
            if mapa_cacheados is not None and cel.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
            cel.value = f"=Indicadores!B{r_ind_cert}"
        if "Tempo médio de participação realizado" in mapa_linhas:
            cel = planilha.cell(row=r_tm_real, column=2)
            if mapa_cacheados is not None and cel.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
            cel.value = f"=Indicadores!B{r_ind_tm}"
    elif workbook is not None and "Certificação" in workbook.sheetnames:
        ws_cert = workbook["Certificação"]
        col_nome = "A"
        for col_idx in range(1, ws_cert.max_column + 1):
            val_cab = str(ws_cert.cell(row=1, column=col_idx).value or "").strip()
            if val_cab.lower() in ("nome", "participante", "servidor"):
                col_nome = get_column_letter(col_idx)
                break
        if "Convidados a participar" in mapa_linhas:
            cel = planilha.cell(row=r_conv, column=2)
            if mapa_cacheados is not None and cel.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
            cel.value = f"=MAX(0, COUNTA('Certificação'!{col_nome}:{col_nome}) - 1)"

    # Se workbook fornecido e contém a aba Interações por encontro, vincula Quantidade de encontros
    if workbook is not None and "Interações por encontro" in workbook.sheetnames:
        ws_enc = workbook["Interações por encontro"]
        col_id = "A"
        for col_idx in range(1, ws_enc.max_column + 1):
            val_cab = str(ws_enc.cell(row=1, column=col_idx).value or "").strip()
            if val_cab.lower() in ("id", "encontro", "data"):
                col_id = get_column_letter(col_idx)
                break
        if "Quantidade de encontros" in mapa_linhas:
            cel = planilha.cell(row=r_encontros, column=2)
            if mapa_cacheados is not None and cel.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
            cel.value = f"=MAX(0, COUNTA('Interações por encontro'!{col_id}:{col_id}) - 1)"

    # Se workbook fornecido e contém a aba Informações do Curso, vincula Carga horária
    if workbook is not None and "Informações do Curso" in workbook.sheetnames:
        ws_info = workbook["Informações do Curso"]
        r_ch_info = 3
        for r in range(2, ws_info.max_row + 1):
            if str(ws_info.cell(row=r, column=1).value or "").strip() == "Carga Horária":
                r_ch_info = r
                break
        if "Carga horária" in mapa_linhas:
            cel = planilha.cell(row=r_ch_prev, column=2)
            if mapa_cacheados is not None and cel.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel.coordinate] = cel.value
            cel.value = f"='Informações do Curso'!$B${r_ch_info}/24"

    # Fórmulas de custos derivados
    formulas_custos = {
        "Custo por convidado": f"=IF(B{r_conv}>0, B{r_custo}/B{r_conv}, 0)",
        "Custo por participante": f"=IF(B{r_tot}>0, B{r_custo}/B{r_tot}, 0)",
        "Custo por certificado": f"=IF(B{r_cert}>0, B{r_custo}/B{r_cert}, 0)",
        "Custo por encontro": f"=IF(B{r_encontros}>0, B{r_custo}/B{r_encontros}, 0)",
        "Custo por hora prevista": f"=IF(B{r_ch_prev}*24>0, B{r_custo}/(B{r_ch_prev}*24), 0)",
        "Custo por hora realizada": f"=IF(B{r_ch_real}*24>0, B{r_custo}/(B{r_ch_real}*24), IF(B{r_ch_prev}*24>0, B{r_custo}/(B{r_ch_prev}*24), 0))",
        "Custo por hora de participação média": f"=IF(B{r_tm_real}*24>0, B{r_custo}/(B{r_tm_real}*24), 0)",
    }

    for num_linha in range(2, planilha.max_row + 1):
        planilha.row_dimensions[num_linha].height = 24
        cor_fundo = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]

        cel_item = planilha.cell(row=num_linha, column=1)
        cel_val = planilha.cell(row=num_linha, column=2)

        for cel in (cel_item, cel_val):
            cel.fill = cor_fundo
            cel.border = borda_celula

        cel_item.font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
        cel_item.alignment = Alignment(horizontal="left", vertical="center")

        item_nome = str(cel_item.value or "").strip()

        # Injeta fórmula caso seja métrica derivada
        if item_nome in formulas_custos:
            if mapa_cacheados is not None and cel_val.value is not None:
                mapa_cacheados.setdefault(planilha.title, {})[cel_val.coordinate] = cel_val.value
            cel_val.value = formulas_custos[item_nome]

        # Formata custos como moeda brasileira nativa do Excel ("R$" #,##0.00)
        if "Custo" in item_nome:
            if not str(cel_val.value or "").startswith("="):
                try:
                    val_limpo = str(cel_val.value or "").replace("R$", "").replace("r$", "").strip().replace(",", ".")
                    num_moeda = float(val_limpo)
                    cel_val.value = num_moeda
                except (ValueError, TypeError):
                    pass
            cel_val.number_format = '"R$" #,##0.00'
            cel_val.alignment = Alignment(horizontal="center", vertical="center")
            cel_val.font = Font(name="Calibri", size=11, bold=(item_nome == "Custo total"), color="000000")
        elif "Carga horária" in item_nome or "Tempo médio" in item_nome:
            cel_val.number_format = "hh:mm:ss"
            cel_val.alignment = Alignment(horizontal="center", vertical="center")
            cel_val.font = Font(name="Calibri", size=11, bold=False, color="000000")
        else:
            cel_val.alignment = Alignment(horizontal="center", vertical="center")
            cel_val.font = Font(name="Calibri", size=11, bold=False, color="000000")


def formatar_aba_presencas(
    planilha,
    workbook,
    estilos: Dict[str, Any],
    datas_encontros: Optional[List[str]] = None,
):
    """
    Aplica formatação específica e refinada para a aba 'Presenças':
    - Mescla os títulos 'Encontro n' e 'Comparecimento n' em um título único por encontro contendo ID e data (ex: 'Encontro 1 — 14/09/2026').
    - Centraliza as colunas de duração e comparecimento.
    - Aplica negrito nas faltas ('Ausente') e tempo zerado ('00:00:00').
    - Converte durações em tempo nativo do Excel ('hh:mm:ss').
    - Define larguras balanceadas para as colunas.
    """
    if datas_encontros is None and "Interações por encontro" in workbook.sheetnames:
        sheet_int = workbook["Interações por encontro"]
        col_data_idx = None
        for col_idx in range(1, sheet_int.max_column + 1):
            if str(sheet_int.cell(row=1, column=col_idx).value).strip() == "Data":
                col_data_idx = col_idx
                break
        if col_data_idx is not None:
            datas_encontros = []
            for r in range(2, sheet_int.max_row + 1):
                val = sheet_int.cell(row=r, column=col_data_idx).value
                datas_encontros.append(str(val).strip() if val is not None else "")

    num_encontros = (planilha.max_column - 1) // 2
    if num_encontros < 1:
        return

    # 1. Mescla os cabeçalhos dos encontros com ID e data
    for idx in range(1, num_encontros + 1):
        col_inicio = 2 * idx
        col_fim = 2 * idx + 1
        if col_fim > planilha.max_column:
            break

        data_str = ""
        if datas_encontros and idx - 1 < len(datas_encontros):
            data_str = str(datas_encontros[idx - 1] or "").strip()

        titulo = f"Encontro {idx} — {data_str}" if data_str else f"Encontro {idx}"

        planilha.cell(row=1, column=col_inicio, value=titulo)
        planilha.cell(row=1, column=col_fim, value=None)

        faixa = f"{get_column_letter(col_inicio)}1:{get_column_letter(col_fim)}1"
        ja_mesclado = any(str(r) == faixa for r in planilha.merged_cells.ranges)
        if not ja_mesclado:
            planilha.merge_cells(start_row=1, start_column=col_inicio, end_row=1, end_column=col_fim)

    # 2. Estilização do cabeçalho
    for col_idx in range(1, planilha.max_column + 1):
        cel = planilha.cell(row=1, column=col_idx)
        cel.fill = estilos["cabecalho_fill"]
        cel.font = estilos["cabecalho_font"]
        cel.alignment = Alignment(horizontal="center", vertical="center")

    # 3. Formatação das linhas de dados (zebra, alinhamento e destaque de 'Ausente')
    for num_linha in range(2, planilha.max_row + 1):
        cor_linha = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]

        for col_idx in range(1, planilha.max_column + 1):
            cel = planilha.cell(row=num_linha, column=col_idx)
            cel.fill = cor_linha
            if col_idx == 1:
                cel.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cel.alignment = Alignment(horizontal="center", vertical="center")

        for idx in range(1, num_encontros + 1):
            col_dur = 2 * idx
            col_comp = 2 * idx + 1
            if col_comp <= planilha.max_column:
                cel_dur = planilha.cell(row=num_linha, column=col_dur)
                cel_comp = planilha.cell(row=num_linha, column=col_comp)

                if cel_dur.value is not None:
                    if isinstance(cel_dur.value, str) and ":" in cel_dur.value:
                        seg = tempo_em_segundos(cel_dur.value)
                        cel_dur.value = seg / 86400.0
                    cel_dur.number_format = "hh:mm:ss"

                status_comp_u = str(cel_comp.value).strip().upper()
                if status_comp_u == "AUSENTE":
                    cel_comp.font = Font(name="Calibri", size=11, bold=True, color="000000")
                    cel_dur.font = Font(name="Calibri", size=11, bold=True, color="000000")
                elif status_comp_u == "JUSTIFICADO":
                    cel_comp.font = Font(name="Calibri", size=11, italic=True, bold=True, color="9C6500")
                    cel_dur.font = Font(name="Calibri", size=11, italic=True, color="9C6500")
                else:
                    cel_comp.font = Font(name="Calibri", size=11, bold=False, color="000000")
                    cel_dur.font = Font(name="Calibri", size=11, bold=False, color="000000")

    # 4. Largura das colunas ajustada proporcionalmente ao tamanho do título mesclado
    maior_nome = max((len(str(c.value)) for c in planilha["A"] if c.value is not None), default=0)
    planilha.column_dimensions["A"].width = min(max(maior_nome + 3, 12), 50)

    for idx in range(1, num_encontros + 1):
        col_dur = 2 * idx
        col_comp = 2 * idx + 1
        if col_comp > planilha.max_column:
            break

        titulo = str(planilha.cell(row=1, column=col_dur).value or "")
        tam_titulo = len(titulo)

        def _tam_dur(val):
            if isinstance(val, (int, float)):
                return 8
            return len(str(val or ""))

        maior_dur = max(
            (_tam_dur(planilha.cell(row=r, column=col_dur).value) for r in range(2, planilha.max_row + 1)),
            default=8,
        )
        maior_comp = max(
            (len(str(planilha.cell(row=r, column=col_comp).value or "")) for r in range(2, planilha.max_row + 1)),
            default=8,
        )

        min_w_dur = max(maior_dur + 3, 10)
        min_w_comp = max(maior_comp + 3, 11)

        w_titulo_total = tam_titulo + 3
        w_total = max(w_titulo_total, min_w_dur + min_w_comp)

        w_dur = max(min_w_dur, math.ceil(w_total / 2))
        w_comp = max(min_w_comp, w_total - w_dur)

        letra_dur = get_column_letter(col_dur)
        letra_comp = get_column_letter(col_comp)

        planilha.column_dimensions[letra_dur].width = w_dur
        planilha.column_dimensions[letra_comp].width = w_comp
