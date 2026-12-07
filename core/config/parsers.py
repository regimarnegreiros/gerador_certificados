"""
Parsers, normalizadores e autocorreção guiada de datas, horários, e-mails e valores.
"""

import calendar
from datetime import datetime, time, timedelta
import re
from typing import Any, List, Tuple


def parse_date(date_str: str) -> datetime:
    """Valida e converte string de data DD/MM/AAAA para objeto datetime."""
    clean = str(date_str).strip()
    return datetime.strptime(clean, "%d/%m/%Y")


def normalizar_data_flexivel(date_str: str) -> str:
    """
    Normaliza entradas comuns de data ('21/9/26', '21092026', '210926', '21-09-2026',
    '2026-09-21') para o padrão oficial 'DD/MM/AAAA'.
    """
    clean = str(date_str or "").strip()
    if not clean:
        return ""

    if re.fullmatch(r"\d{8}", clean):
        dt = datetime.strptime(clean, "%d%m%Y")
        return dt.strftime("%d/%m/%Y")

    if re.fullmatch(r"\d{6}", clean):
        dt = datetime.strptime(clean, "%d%m%y")
        return dt.strftime("%d/%m/%Y")

    m_iso = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", clean)
    if m_iso:
        ano, mes, dia = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        return datetime(ano, mes, dia).strftime("%d/%m/%Y")

    m_br = re.fullmatch(r"(\d{1,2})[/\-.\s](\d{1,2})[/\-.\s](\d{2}|\d{4})", clean)
    if m_br:
        dia, mes = int(m_br.group(1)), int(m_br.group(2))
        ano_str = m_br.group(3)
        ano = int(ano_str)
        if len(ano_str) == 2:
            ano += 2000 if ano < 80 else 1900
        return datetime(ano, mes, dia).strftime("%d/%m/%Y")

    raise ValueError(f"Data inválida: '{date_str}'. Use DD/MM/AAAA.")


def parse_time(time_str: str) -> time:
    """
    Converte horário em formatos variados ('08:00', '8', '830', '8h30', '14.30',
    '8:05:30', '2:15 PM') para datetime.time.
    """
    clean = str(time_str or "").strip()
    if not clean:
        raise ValueError("Horário vazio.")

    # Extrai sufixo AM/PM opcional
    ampm = None
    m_ampm = re.match(r"^(.*?)\s*(AM|PM)$", clean, re.IGNORECASE)
    if m_ampm:
        clean_base = m_ampm.group(1).strip()
        ampm = m_ampm.group(2).upper()
    else:
        clean_base = clean

    h = mi = s = 0
    encontrou = False

    # Formato '8h30', '08h05', '14h', '8 h 30 m'
    m_h = re.fullmatch(r"(\d{1,2})\s*h(?:\s*(\d{2})\s*m?)?", clean_base, re.IGNORECASE)
    if m_h:
        h = int(m_h.group(1))
        mi = int(m_h.group(2) or 0)
        encontrou = True
    else:
        # Formatos com separador explícito: '08:30', '8.30', '14,30', '8 30', '8:05:30'
        m_sep = re.fullmatch(r"(\d{1,2})\s*[:.;,\s]\s*(\d{2})(?:\s*[:.;,\s]\s*(\d{2}))?", clean_base)
        if m_sep:
            h = int(m_sep.group(1))
            mi = int(m_sep.group(2))
            s = int(m_sep.group(3) or 0)
            encontrou = True
        elif re.fullmatch(r"\d{1,6}", clean_base):
            tam = len(clean_base)
            if tam in (1, 2):
                h, mi = int(clean_base), 0
                encontrou = True
            elif tam == 3:
                h, mi = int(clean_base[0]), int(clean_base[1:3])
                encontrou = True
            elif tam == 4:
                h, mi = int(clean_base[0:2]), int(clean_base[2:4])
                encontrou = True
            elif tam == 6:
                h, mi, s = int(clean_base[0:2]), int(clean_base[2:4]), int(clean_base[4:6])
                encontrou = True

    if not encontrou:
        raise ValueError(f"Horário inválido: '{time_str}'. Use formatos como 08:00, 8, 830 ou 8h30.")

    if ampm:
        if not (1 <= h <= 12):
            raise ValueError(f"Hora inválida no formato 12h: '{time_str}'.")
        if ampm == "AM" and h == 12:
            h = 0
        elif ampm == "PM" and h < 12:
            h += 12
    elif not (0 <= h <= 23):
        raise ValueError(f"Hora inválida: '{time_str}'.")

    if not (0 <= mi <= 59) or not (0 <= s <= 59):
        raise ValueError(f"Minutos ou segundos inválidos: '{time_str}'.")
    return time(h, mi, s)


def format_time_str(t: Optional[time]) -> str:
    """Formata datetime.time para 'HH:MM' (ou 'HH:MM:SS' se houver segundos)."""
    if t is None:
        return ""
    return t.strftime("%H:%M:%S") if t.second else t.strftime("%H:%M")


def corrigir_data_automatica(date_str: str, fallback: str = "") -> str:
    """
    Normaliza uma data e corrige automaticamente dia/mês fora do calendário
    (ex.: '31/02/2026' -> '28/02/2026', '35/15/2026' -> '31/12/2026') para 'DD/MM/AAAA'.
    Retorna fallback quando não houver dígitos suficientes.
    """
    clean = str(date_str or "").strip()
    if not clean:
        return ""
    try:
        return normalizar_data_flexivel(clean)
    except ValueError:
        pass

    fallback_ano = datetime.now().year
    if fallback:
        try:
            fallback_ano = parse_date(normalizar_data_flexivel(fallback)).year
        except Exception:
            pass

    somente_digitos = re.sub(r"\D", "", clean)
    partes = re.findall(r"\d+", clean)

    if not re.search(r"[/\-.\s]", clean):
        if len(somente_digitos) >= 8:
            dia = int(somente_digitos[:2])
            mes = int(somente_digitos[2:4])
            ano = int(somente_digitos[4:8])
        elif len(somente_digitos) == 6:
            dia = int(somente_digitos[:2])
            mes = int(somente_digitos[2:4])
            ano_curto = int(somente_digitos[4:6])
            ano = ano_curto + (2000 if ano_curto < 80 else 1900)
        elif len(somente_digitos) == 4:
            dia = int(somente_digitos[:2])
            mes = int(somente_digitos[2:4])
            ano = fallback_ano
        else:
            return fallback
    elif len(partes) >= 3:
        if len(partes[0]) == 4:
            ano, mes, dia = int(partes[0]), int(partes[1]), int(partes[2])
        else:
            dia, mes = int(partes[0]), int(partes[1])
            ano_txt = partes[2][:4]
            ano = int(ano_txt) if ano_txt else fallback_ano
            if len(ano_txt) == 2:
                ano += 2000 if ano < 80 else 1900
            elif len(ano_txt) in (1, 3) and ano == 0:
                ano = fallback_ano
    elif len(partes) == 2:
        dia, mes = int(partes[0]), int(partes[1])
        ano = fallback_ano
    else:
        return fallback

    ano = max(1900, min(2100, ano))
    mes = max(1, min(12, mes))
    max_dia = calendar.monthrange(ano, mes)[1]
    dia = max(1, min(max_dia, dia))
    return f"{dia:02d}/{mes:02d}/{ano:04d}"


def corrigir_horario_automatico(
    time_str: str,
    fallback: str = "",
    permitir_segundos: bool = False,
) -> str:
    """
    Normaliza e corrige automaticamente horários digitados com valores fora de faixa
    (ex.: '25:75' -> '23:59', '8' -> '08:00', '08:' -> '08:00', '9999' -> '23:59').
    Retorna fallback quando não houver dígitos aproveitáveis.
    """
    clean = str(time_str or "").strip()
    if not clean:
        return ""

    try:
        t = parse_time(clean)
        return format_time_str(t) if permitir_segundos else t.strftime("%H:%M")
    except ValueError:
        pass

    ampm = None
    m_ampm = re.match(r"^(.*?)\s*(AM|PM)$", clean, re.IGNORECASE)
    if m_ampm:
        clean_base = m_ampm.group(1).strip()
        ampm = m_ampm.group(2).upper()
    else:
        clean_base = clean

    partes = re.findall(r"\d+", clean_base)
    if not partes:
        return fallback

    h = mi = s = 0
    if len(partes) == 1 and re.fullmatch(r"\d+", clean_base):
        dig = partes[0]
        if len(dig) <= 2:
            h, mi = int(dig), 0
        elif len(dig) == 3:
            h, mi = int(dig[0]), int(dig[1:3])
        else:
            if permitir_segundos and len(dig) >= 6:
                h, mi, s = int(dig[:2]), int(dig[2:4]), int(dig[4:6])
            else:
                h, mi = int(dig[:2]), int(dig[2:4])
    else:
        h = int(partes[0][:2])
        if len(partes) >= 2:
            mi_raw = partes[1][:2]
            mi = int(mi_raw.ljust(2, "0")) if len(mi_raw) == 1 else int(mi_raw)
        if len(partes) >= 3 and permitir_segundos:
            s_raw = partes[2][:2]
            s = int(s_raw.ljust(2, "0")) if len(s_raw) == 1 else int(s_raw)

    if ampm == "PM" and 1 <= h < 12:
        h += 12
    elif ampm == "AM" and h == 12:
        h = 0

    h = max(0, min(23, h))
    mi = max(0, min(59, mi))
    s = max(0, min(59, s))
    t = time(h, mi, s if permitir_segundos else 0)
    return format_time_str(t) if permitir_segundos else t.strftime("%H:%M")


def corrigir_intervalo_horarios(
    h_ini: str,
    h_fim: str,
    duracao_padrao_min: int = 60,
) -> Tuple[str, str]:
    """
    Normaliza par (início, fim) e, se ambos estiverem preenchidos com fim <= início,
    ajusta automaticamente o horário de término mantendo o intervalo válido.
    """
    ini_norm = corrigir_horario_automatico(h_ini, fallback="") if str(h_ini or "").strip() else ""
    fim_norm = corrigir_horario_automatico(h_fim, fallback="") if str(h_fim or "").strip() else ""
    if not ini_norm or not fim_norm:
        return ini_norm, fim_norm

    t_ini = parse_time(ini_norm)
    t_fim = parse_time(fim_norm)
    if t_fim > t_ini:
        return ini_norm, fim_norm

    dt_base = datetime(2000, 1, 1, t_ini.hour, t_ini.minute, t_ini.second)
    dur_min = max(15, int(duracao_padrao_min or 60))
    dt_fim = dt_base + timedelta(minutes=dur_min)
    limite = datetime(2000, 1, 1, 23, 59, 0)
    if dt_fim > limite:
        dt_fim = limite
    if dt_fim <= dt_base:
        dt_base = datetime(2000, 1, 1, 23, 0, 0)
        dt_fim = limite
    return dt_base.strftime("%H:%M"), dt_fim.strftime("%H:%M")


_RE_EMAIL_BASICO = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")


def email_parece_valido(email: str) -> bool:
    """Verifica formato mínimo 'usuario@dominio.ext' sem espaços."""
    return bool(_RE_EMAIL_BASICO.fullmatch(str(email or "").strip()))


def parse_percentage(val: Any) -> float:
    """Converte valores como 0.75, 75, '75%' ou '0,75' para float entre 0 e 1."""
    if isinstance(val, (int, float)):
        num = float(val)
    else:
        clean = str(val).strip().replace("%", "").replace(",", ".")
        num = float(clean)
    if num > 1.0:
        num = num / 100.0
    if not (0.0 <= num <= 1.0):
        raise ValueError(f"Percentual deve estar entre 0 e 1 (ou 0% e 100%), recebido: {val}")
    return num


def parse_custo(val: Any) -> float:
    """Converte custo informado como número ou texto monetário em float."""
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        num = float(val)
    else:
        limpo = str(val).replace("R$", "").replace("r$", "").strip()
        if not limpo:
            return 0.0
        if "," in limpo and "." in limpo:
            limpo = limpo.replace(".", "").replace(",", ".")
        elif "," in limpo:
            limpo = limpo.replace(",", ".")
        num = float(limpo)
    return num


def normalizar_lista_emails(emails_raw: Any) -> List[str]:
    """Normaliza lista ou texto de e-mails para lista limpa sem duplicidades."""
    if not emails_raw:
        return []
    if isinstance(emails_raw, str):
        itens = [p.strip() for p in re.split(r"[,;\n]", emails_raw) if p.strip()]
    elif isinstance(emails_raw, (list, tuple, set)):
        itens = [str(p).strip() for p in emails_raw if str(p).strip()]
    else:
        return []

    resultado: List[str] = []
    vistos = set()
    for item in itens:
        m = re.search(r"<([^>]+)>", item)
        email = m.group(1).strip() if m else item
        chave = email.lower()
        if email and chave not in vistos:
            vistos.add(chave)
            resultado.append(email)
    return resultado
