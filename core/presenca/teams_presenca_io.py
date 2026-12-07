"""Ordenação cronológica de arquivos de presença, leitura da Seção 2 (Participantes), interações e convocados."""

import io
import re
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Tuple

import pandas as pd

from core.caminhos import abrir_arquivo, caminho_estendido
from core.presenca.teams_parser import (
    _eh_marcador_secao3,
    extrair_datetime_resumo,
    ler_atividades_reuniao,
    ler_resumo_reuniao,
    parse_datetime_atividade,
)
from core.presenca.tempo_texto import (
    converter_para_inteiro,
    normalizar_texto,
)


def _chave_natural(texto: str) -> List[Any]:
    """Chave para ordenação natural alfanumérica (ex: 'dia_2' antes de 'dia_10')."""
    return [int(c) if c.isdigit() else c.lower() for c in re.split(r"(\d+)", str(texto))]


def obter_chave_ordenacao_arquivo(caminho: Path) -> Tuple[datetime, List[Any]]:
    """
    Retorna uma tupla (datetime, natural_sort_key) para ordenação cronológica precisa dos encontros.
    Prioridades:
    1. Seção 1 (Resumo da Reunião): 'Hora de início'
    2. Data encontrada no nome do arquivo (YYYY-MM-DD, DD-MM-YYYY, etc.)
    3. Número do dia/encontro no nome do arquivo (ex: dia_1, encontro_2)
    4. Data encontrada dentro das primeiras linhas do arquivo
    5. Fallback com desempate por ordenação natural do nome.
    """
    caminho = Path(caminho)

    # 1. Tenta ler resumo da reunião
    try:
        resumo = ler_resumo_reuniao(caminho)
        if resumo.get("datetime"):
            return (resumo["datetime"], _chave_natural(caminho.name))
        if resumo.get("data"):
            try:
                dt = datetime.strptime(resumo["data"], "%d/%m/%Y")
                return (dt, _chave_natural(caminho.name))
            except Exception:
                pass
    except Exception:
        pass

    nome = caminho.stem

    # 2. Data no nome do arquivo: YYYY-MM-DD ou YYYYMMDD
    m_ano = re.search(r"(\d{4})[-_]?(\d{2})[-_]?(\d{2})", nome)
    if m_ano:
        try:
            ano, mes, dia = int(m_ano.group(1)), int(m_ano.group(2)), int(m_ano.group(3))
            return (datetime(ano, mes, dia), _chave_natural(caminho.name))
        except ValueError:
            pass

    # Data no nome do arquivo: DD-MM-YYYY ou DD_MM_YYYY ou DD.MM.YYYY
    m_dia = re.search(r"(\d{1,2})[-_.](\d{1,2})[-_.](\d{4})", nome)
    if m_dia:
        try:
            dia, mes, ano = int(m_dia.group(1)), int(m_dia.group(2)), int(m_dia.group(3))
            return (datetime(ano, mes, dia), _chave_natural(caminho.name))
        except ValueError:
            pass

    # 3. Número no nome do arquivo (ex: dia_1, encontro_2, aula 3)
    m_num = re.search(r"(?:dia|encontro|aula|reuni[aã]o|modulo|m[oó]dulo)[_\s-]*(\d+)", nome, re.IGNORECASE)
    if m_num:
        num = int(m_num.group(1))
        return (datetime(1970, 1, 1) + timedelta(days=num), _chave_natural(caminho.name))

    # Número isolado no nome (ex: "1.csv", "02 - Presença.csv")
    m_num_iso = re.search(r"^\s*(\d+)", nome)
    if m_num_iso:
        num = int(m_num_iso.group(1))
        return (datetime(1970, 1, 1) + timedelta(days=num), _chave_natural(caminho.name))

    # 4. Tenta encontrar qualquer data nas primeiras 30 linhas do arquivo
    encodings = ["utf-16", "utf-8-sig", "utf-8", "latin1"]
    for enc in encodings:
        try:
            with abrir_arquivo(caminho, mode="r", encoding=enc, errors="replace") as f:
                for _ in range(30):
                    linha = f.readline()
                    if not linha:
                        break
                    dt = extrair_datetime_resumo(linha)
                    if dt:
                        return (dt, _chave_natural(caminho.name))
            break
        except Exception:
            continue

    # 5. Fallback final: tenta ler data na Seção 3 antes de retornar datetime máximo
    try:
        df_s3 = ler_atividades_reuniao(caminho)
        if df_s3 is not None and not df_s3.empty and "Horário de entrada" in df_s3.columns:
            for val in df_s3["Horário de entrada"]:
                dt = parse_datetime_atividade(val)
                if dt is not None:
                    return (dt, _chave_natural(caminho.name))
    except Exception:
        pass

    return (datetime(9999, 12, 31), _chave_natural(caminho.name))


def ordenar_arquivos_presenca(arquivos: List[Path]) -> List[Path]:
    """Ordena uma lista de arquivos de presença estritamente por data do encontro."""
    if not arquivos:
        return []
    return sorted(arquivos, key=obter_chave_ordenacao_arquivo)


def identificar_colunas_metricas(colunas: List[str]) -> Dict[str, List[str]]:
    """
    Identifica colunas de engajamento e compromisso no Teams:
    - Câmera Ligada
    - Desativar Mudo (Microfone)
    - Levantar as Mãos
    - Reações (Aplauso, Gargalhada, Curtir, Amor, Surpreso, etc.)
    """
    cols_camera = []
    cols_microfone = []
    cols_maos = []
    cols_reacoes = []

    for col in colunas:
        c_norm = normalizar_texto(col)

        # Câmera Ligada
        if "CAMERA LIGADA" in c_norm or ("CAMERA" in c_norm and "COMPROMISSO" in c_norm):
            cols_camera.append(col)
            continue

        # Desativar Mudo (Microfone)
        if "DESATIVAR MUDO" in c_norm or ("MUDO" in c_norm and "COMPROMISSO" in c_norm):
            cols_microfone.append(col)
            continue

        # Levantar as Mãos
        if ("LEVANTAR" in c_norm and "MAO" in c_norm) or ("MAOS" in c_norm and "COMPROMISSO" in c_norm):
            cols_maos.append(col)
            continue

        # Reações
        if (
            "ENVOLVIMENTO: REACAO" in c_norm
            or "REACAO -" in c_norm
            or any(r in c_norm for r in ["APLAUSO", "GARGALHADA", "CURTIR", "AMOR", "SURPRESO"])
            and ("ENVOLVIMENTO" in c_norm or "REACAO" in c_norm)
        ):
            cols_reacoes.append(col)
            continue

    return {
        "camera": cols_camera,
        "microfone": cols_microfone,
        "maos": cols_maos,
        "reacoes": cols_reacoes,
    }


def processar_interacoes_participantes(df_presenca: pd.DataFrame) -> pd.DataFrame:
    """
    Extrai as métricas de interação de cada participante em um único encontro.
    Calcula:
    - camera_qtd: quantidade total de vezes que ligou a câmera
    - camera_ligou: 1 se ligou pelo menos uma vez, 0 caso contrário
    - microfone_qtd: quantidade total de vezes que desativou o mudo
    - microfone_ligou: 1 se desativou mudo pelo menos uma vez, 0 caso contrário
    - maos_qtd: total de vezes que levantou a mão
    - reacoes_qtd: total de reações enviadas
    """
    cols_map = identificar_colunas_metricas(list(df_presenca.columns))

    col_nome = "Nome"
    col_email = "Email" if "Email" in df_presenca.columns else None
    if col_email is None:
        for c in df_presenca.columns:
            if "EMAIL" in str(c).upper() or "CORREIO" in str(c).upper():
                col_email = c
                break

    registros = []
    for _, row in df_presenca.iterrows():
        nome = normalizar_texto(row.get(col_nome, ""))
        if not nome:
            continue
        email = str(row.get(col_email, "")).strip() if col_email else ""
        if email.lower() == "nan":
            email = ""

        cam_val = sum(converter_para_inteiro(row.get(c)) for c in cols_map["camera"])
        mic_val = sum(converter_para_inteiro(row.get(c)) for c in cols_map["microfone"])
        mao_val = sum(converter_para_inteiro(row.get(c)) for c in cols_map["maos"])
        reac_val = sum(converter_para_inteiro(row.get(c)) for c in cols_map["reacoes"])

        registros.append({
            "Nome": nome,
            "Email": email,
            "camera_qtd": cam_val,
            "camera_ligou": 1 if cam_val > 0 else 0,
            "microfone_qtd": mic_val,
            "microfone_ligou": 1 if mic_val > 0 else 0,
            "maos_qtd": mao_val,
            "reacoes_qtd": reac_val,
        })

    df_res = pd.DataFrame(registros)
    if df_res.empty:
        return pd.DataFrame(columns=[
            "Nome", "Email", "camera_qtd", "camera_ligou",
            "microfone_qtd", "microfone_ligou", "maos_qtd", "reacoes_qtd"
        ])

    df_agrupado = df_res.groupby(["Nome", "Email"], as_index=False).agg({
        "camera_qtd": "sum",
        "camera_ligou": lambda s: 1 if (s > 0).any() else 0,
        "microfone_qtd": "sum",
        "microfone_ligou": lambda s: 1 if (s > 0).any() else 0,
        "maos_qtd": "sum",
        "reacoes_qtd": "sum",
    })
    return df_agrupado


def ler_presenca(caminho: Path) -> pd.DataFrame:
    """
    Lê a lista de presença do Teams pulando os cabeçalhos de resumo
    e recortando na seção '3. Atividades em Reunião'.
    Tolerante a diferentes codificações (utf-16, utf-8, latin1) e caminhos longos no Windows.
    """
    encodings = ["utf-16", "utf-8-sig", "utf-8", "latin1"]
    df = None

    for enc in encodings:
        try:
            # Localiza a linha com '2. Participantes' para definir o início dos dados
            skiprows = None
            err_mode = "replace" if enc == "latin1" else "strict"
            with abrir_arquivo(caminho, mode="r", encoding=enc, errors=err_mode) as f:
                linhas_arquivo = f.readlines()
                for idx, linha in enumerate(linhas_arquivo):
                    linha_limpa = linha.strip().strip('"\'').lower()
                    if linha_limpa.startswith("2. participantes") or "2. participantes" in linha_limpa:
                        # Pula até a primeira linha com conteúdo logo abaixo de '2. Participantes'
                        proximo = idx + 1
                        while proximo < len(linhas_arquivo) and not linhas_arquivo[proximo].strip():
                            proximo += 1
                        skiprows = proximo
                        break

            if skiprows is not None:
                linhas_secao2 = []
                for l in linhas_arquivo[skiprows:]:
                    if _eh_marcador_secao3(l):
                        break
                    linhas_secao2.append(l)
                conteudo_secao2 = "".join(linhas_secao2)
                if conteudo_secao2.strip():
                    for sep in ["\t", ",", ";"]:
                        try:
                            candidato = pd.read_csv(io.StringIO(conteudo_secao2), sep=sep)
                            if "Nome" in candidato.columns:
                                df = candidato
                                break
                        except Exception:
                            continue
                if df is not None and "Nome" in df.columns:
                    break
            else:
                # Fallback: tenta com o padrão fixo de 9 linhas caso não haja o marcador '2. Participantes'
                for sep in ["\t", ",", ";"]:
                    try:
                        candidato = pd.read_csv(caminho, skiprows=9, encoding=enc, sep=sep)
                        if "Nome" in candidato.columns:
                            df = candidato
                            break
                    except (FileNotFoundError, OSError):
                        try:
                            candidato = pd.read_csv(caminho_estendido(caminho), skiprows=9, encoding=enc, sep=sep)
                            if "Nome" in candidato.columns:
                                df = candidato
                                break
                        except Exception:
                            continue
                    except Exception:
                        continue
                if df is not None and "Nome" in df.columns:
                    break
        except Exception:
            continue

    if df is None or "Nome" not in df.columns:
        # Tenta sem skiprows
        for enc in encodings:
            try:
                candidato = pd.read_csv(caminho, encoding=enc, sep=None, engine="python")
                if "Nome" in candidato.columns:
                    df = candidato
                    break
            except (FileNotFoundError, OSError):
                try:
                    candidato = pd.read_csv(caminho_estendido(caminho), encoding=enc, sep=None, engine="python")
                    if "Nome" in candidato.columns:
                        df = candidato
                        break
                except Exception:
                    continue
            except Exception:
                continue

    if df is None or "Nome" not in df.columns:
        raise ValueError(f"Não foi possível identificar a coluna 'Nome' no arquivo de presença: {Path(caminho).name}")

    inicio_segunda_tabela = df[
        df["Nome"].astype(str).str.strip().str.startswith("3. Atividades em Reuni")
    ].index

    if len(inicio_segunda_tabela) > 0:
        df = df.iloc[:inicio_segunda_tabela[0]]

    # Limpa linhas vazias
    df = df.dropna(subset=["Nome"])
    return df


def ler_convocados(caminho: Path) -> pd.DataFrame:
    """Lê a lista de convocados exportada do Teams (formato 'Nome <email>')."""
    encodings = ["utf-8-sig", "utf-8", "latin1", "utf-16"]
    df = None

    for enc in encodings:
        try:
            with abrir_arquivo(caminho, mode="r", encoding=enc, errors="replace") as f:
                df = pd.read_csv(f, skiprows=2)
            if len(df.columns) > 0:
                break
        except Exception:
            continue

    if df is None:
        for enc in encodings:
            try:
                with abrir_arquivo(caminho, mode="r", encoding=enc, errors="replace") as f:
                    df = pd.read_csv(f)
                if len(df.columns) > 0:
                    break
            except Exception:
                continue

    col_nome = df.columns[0]
    convocados = pd.DataFrame()

    # Extrai Nome e Email
    extraidos = df[col_nome].astype(str).str.extract(r"^(.*?)\s*<([^>]+)>$")
    if extraidos[0].notna().any():
        convocados["Nome"] = extraidos[0].str.strip().apply(normalizar_texto)
        convocados["Email"] = extraidos[1].str.strip()
    else:
        # Se já estiver em colunas separadas
        convocados["Nome"] = df[col_nome].astype(str).str.strip().apply(normalizar_texto)
        if len(df.columns) > 1:
            convocados["Email"] = df[df.columns[1]].astype(str).str.strip()
        else:
            convocados["Email"] = ""

    convocados = convocados.dropna(subset=["Nome"])
    convocados = convocados[convocados["Nome"] != ""]
    return convocados
