"""Conversão de formatos de tempo, normalização de texto/e-mail e helpers básicos."""

import math
import re
import unicodedata
from typing import Any, Collection, Optional

import pandas as pd


def tempo_em_segundos(tempo: Any) -> int:
    """Converte strings de tempo (HH:MM:SS ou 1h 30m 20s) em segundos."""
    if pd.isna(tempo):
        return 0

    tempo = str(tempo).strip()

    # Formato HH:MM:SS ou MM:SS
    if ":" in tempo:
        partes = tempo.split(":")
        if len(partes) == 3:
            horas, minutos, segundos = map(int, partes)
            return horas * 3600 + minutos * 60 + segundos
        elif len(partes) == 2:
            minutos, segundos = map(int, partes)
            return minutos * 60 + segundos

    # Formato 1h 30m 20s
    valores = {
        unidade: int(valor)
        for valor, unidade in re.findall(r"(\d+)([hms])", tempo)
    }

    return (
        valores.get("h", 0) * 3600 +
        valores.get("m", 0) * 60 +
        valores.get("s", 0)
    )


def segundos_em_tempo(segundos: int) -> str:
    """Formata segundos em 'Xh Ym Zs'."""
    horas = segundos // 3600
    segundos %= 3600
    minutos = segundos // 60
    segundos %= 60

    partes = []
    if horas:
        partes.append(f"{horas}h")
    if minutos:
        partes.append(f"{minutos}m")
    if segundos:
        partes.append(f"{segundos}s")

    return " ".join(partes) if partes else "0s"


def segundos_em_formato_digital(segundos: int) -> str:
    """Formata segundos em 'H:MM:SS'."""
    horas = segundos // 3600
    minutos = (segundos % 3600) // 60
    segundos = segundos % 60
    return f"{horas}:{minutos:02d}:{segundos:02d}"


def segundos_em_formato_hh_mm_ss(segundos: int) -> str:
    """Formata segundos em 'HH:MM:SS' (ex: 3665 -> '01:01:05', 0 -> '00:00:00')."""
    if segundos is None or segundos < 0:
        return "00:00:00"
    horas = segundos // 3600
    minutos = (segundos % 3600) // 60
    segs = segundos % 60
    return f"{horas:02d}:{minutos:02d}:{segs:02d}"


def normalizar_texto(texto: Any) -> str:
    """Normaliza texto removendo acentos, apóstrofos e espaços duplicados em maiúsculas."""
    if not isinstance(texto, str):
        return ""
    texto = texto.strip().upper()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = texto.replace("'", " ")
    texto = " ".join(texto.split())
    return texto


def normalizar_email(email: Any) -> str:
    """Normaliza e-mail removendo tags <...>, espaços e convertendo para minúsculas."""
    if email is None or pd.isna(email):
        return ""
    txt = str(email).strip().lower()
    m = re.search(r"<([^>]+)>", txt)
    if m:
        return m.group(1).strip().lower()
    return txt


def filtrar_emails_ignorados(df: pd.DataFrame, emails_ignorados: Optional[Collection[str]] = None) -> pd.DataFrame:
    """
    Filtra e remove registros de participantes cujos e-mails constam na lista de ignorados.
    Verifica tanto colunas de e-mail quanto a coluna Nome (caso contenha Nome <email>).
    """
    if not emails_ignorados or df is None or df.empty:
        return df

    emails_set = {normalizar_email(e) for e in emails_ignorados if normalizar_email(e)}
    if not emails_set:
        return df

    col_email = None
    for c in df.columns:
        c_upper = str(c).strip().upper()
        if c_upper in ["EMAIL", "E-MAIL", "CORREIO", "E-MAIL ADDRESS", "EMAIL ADDRESS"]:
            col_email = c
            break
    if col_email is None:
        for c in df.columns:
            c_upper = str(c).strip().upper()
            if "EMAIL" in c_upper or "CORREIO" in c_upper:
                col_email = c
                break

    mascara = pd.Series(True, index=df.index)
    if col_email is not None:
        serie_emails = df[col_email].apply(normalizar_email)
        mascara = mascara & ~serie_emails.isin(emails_set)

    if "Nome" in df.columns:
        serie_nome_email = df["Nome"].apply(normalizar_email)
        mascara = mascara & ~serie_nome_email.isin(emails_set)

    return df[mascara].copy().reset_index(drop=True)


def converter_para_inteiro(val: Any) -> int:
    """Converte valor para inteiro de forma segura, tratando NaN, nulos e strings vazias."""
    if pd.isna(val) or val is None:
        return 0
    if isinstance(val, (int, float)):
        return int(val) if not math.isnan(val) else 0
    val_str = str(val).strip()
    if not val_str:
        return 0
    try:
        return int(float(val_str.replace(",", ".")))
    except (ValueError, TypeError):
        return 0
