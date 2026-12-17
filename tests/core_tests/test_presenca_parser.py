"""Testes unitários de parsing de listas Teams, normalização e cálculos de encontro."""

import sys
from pathlib import Path

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

from datetime import date, datetime, time
import unittest

import pandas as pd

from tests._fixtures import TempDirTestCase
from core.presenca import (
    tempo_em_segundos,
    segundos_em_tempo,
    segundos_em_formato_digital,
    segundos_em_formato_hh_mm_ss,
    normalizar_texto,
    localizar_coluna_uorg,
    juntar_servidor_presenca,
    ler_presenca,
    preparar_convocados,
    processar_encontro,
    extrair_data_resumo,
    ler_resumo_reuniao,
    parse_datetime_atividade,
    ler_atividades_reuniao,
    calcular_duracao_recortada_segundos,
    processar_atividades_reuniao,
    resolver_data_encontro_consistente,
    ordenar_arquivos_presenca,
    processar_interacoes_participantes,
    filtrar_emails_ignorados,
)


class TestPresencaParser(TempDirTestCase):

    def test_normalizar_texto(self):
        self.assertEqual(normalizar_texto("  João D'Ávila  "), "JOAO D AVILA")
        self.assertEqual(normalizar_texto("Ana Carolina  Soares"), "ANA CAROLINA SOARES")

    def test_conversao_tempo(self):
        self.assertEqual(tempo_em_segundos("01:30:00"), 5400)
        self.assertEqual(tempo_em_segundos("45:15"), 2715)
        self.assertEqual(tempo_em_segundos("1h 20m 10s"), 4810)
        self.assertEqual(segundos_em_formato_digital(3665), "1:01:05")
        self.assertEqual(segundos_em_tempo(3665), "1h 1m 5s")

    def test_localizar_coluna_uorg(self):
        # Quando 'COD UORG' vem antes de 'UORG'
        colunas1 = ["COD UORG", "UORG", "NOME SERVIDOR"]
        self.assertEqual(localizar_coluna_uorg(colunas1), "UORG")

        # Quando case varia ou há espaços extras
        colunas2 = ["COD_UORG", "  uorg  ", "NOME"]
        self.assertEqual(localizar_coluna_uorg(colunas2), "  uorg  ")

        # Quando não tem UORG, mas tem LOTACAO
        colunas3 = ["COD UORG", "LOTACAO", "SERVIDOR"]
        self.assertEqual(localizar_coluna_uorg(colunas3), "LOTACAO")

    def test_juntar_servidor_com_cod_uorg_e_uorg(self):
        df_servidores = pd.DataFrame({
            "COD UORG": ["12345", "67890"],
            "UORG": ["SGP/ANM", "DITEC/ANM"],
            "NOME SERVIDOR": ["ALICE SILVA", "BRUNO SOUZA"],
        })
        df_presenca = pd.DataFrame({
            "Nome": ["Alice Silva", "Bruno Souza"],
            "Duração da Reunião": ["01:00:00", "02:00:00"],
            "Email": ["alice@anm.gov.br", "bruno@anm.gov.br"],
        })

        resultado = juntar_servidor_presenca(df_servidores, df_presenca)
        # Garante que pegou 'SGP/ANM' e não '12345'
        self.assertListEqual(resultado["UORG"].tolist(), ["SGP/ANM", "DITEC/ANM"])

    def test_ler_presenca_linhas_variaveis_antes_participantes(self):
        # Caso 1: Apenas 3 linhas antes de "2. Participantes" (menos que 9)
        linhas_curtas = [
            "1. Resumo da Reunião",
            "Total de participantes\t2",
            "2. Participantes",
            "Nome\tEmail\tDuração da Reunião",
            "Alice Silva\talice@anm.gov.br\t2h 00m",
            "Bruno Souza\tbruno@anm.gov.br\t1h 30m",
            "3. Atividades em Reunião",
            "Outro Dado\tValor",
        ]
        arq_curto = self.temp_dir / "presenca_curta.csv"
        arq_curto.write_text("\n".join(linhas_curtas), encoding="utf-16")

        df_curto = ler_presenca(arq_curto)
        self.assertEqual(len(df_curto), 2)
        self.assertListEqual(df_curto["Nome"].tolist(), ["Alice Silva", "Bruno Souza"])

        # Caso 2: 15 linhas antes de "2. Participantes" (mais que 9)
        linhas_longas = [f"Metadado {i}\tValor {i}" for i in range(1, 16)]
        linhas_longas.append("2. Participantes")
        linhas_longas.append("Nome\tEmail\tDuração da Reunião")
        linhas_longas.append("Carlos Pereira\tcarlos@anm.gov.br\t3h 00m")
        linhas_longas.append("Daniela Lima\tdaniela@anm.gov.br\t3h 00m")
        linhas_longas.append("3. Atividades em Reunião")
        linhas_longas.append("Info\tX")
        arq_longo = self.temp_dir / "presenca_longa.csv"
        arq_longo.write_text("\n".join(linhas_longas), encoding="utf-8")

        df_longo = ler_presenca(arq_longo)
        self.assertEqual(len(df_longo), 2)
        self.assertListEqual(df_longo["Nome"].tolist(), ["Carlos Pereira", "Daniela Lima"])

    def test_ler_presenca_formatos_variados(self):
        # Linha com aspas e espaços: "2. Participantes" e separador vírgula
        conteudo = (
            '"1. Resumo da Reunião"\n'
            '"Info","Val"\n'
            '"2. Participantes"\n'
            'Nome,Email,Duração da Reunião\n'
            'Eduardo Rocha,eduardo@anm.gov.br,2h\n'
        )
        arq_aspas = self.temp_dir / "presenca_aspas.csv"
        arq_aspas.write_text(conteudo, encoding="utf-8")

        df_aspas = ler_presenca(arq_aspas)
        self.assertEqual(len(df_aspas), 1)
        self.assertEqual(df_aspas.iloc[0]["Nome"], "Eduardo Rocha")

    def test_ler_presenca_fallback_sem_skiprows(self):
        # Arquivo CSV direto, sem cabeçalhos do Teams (começa direto na coluna Nome)
        conteudo = "Nome,Email,Duração da Reunião\nFernanda Costa,fernanda@anm.gov.br,1h\n"
        arq_direto = self.temp_dir / "presenca_direto.csv"
        arq_direto.write_text(conteudo, encoding="utf-8")

        df_direto = ler_presenca(arq_direto)
        self.assertEqual(len(df_direto), 1)
        self.assertEqual(df_direto.iloc[0]["Nome"], "Fernanda Costa")

    def test_extrair_data_resumo_e_duracao(self):
        # 1. Testes de extração e conversão de datas da Seção 1 (Resumo)
        # Formato informado pelo usuário: "9/14/26,8:01:54 AM" -> "14/09/2026"
        self.assertEqual(extrair_data_resumo("9/14/26,8:01:54 AM"), "14/09/2026")
        self.assertEqual(extrair_data_resumo("9/14/26, 8:01:54 AM"), "14/09/2026")
        self.assertEqual(extrair_data_resumo("14/09/2026, 08:01:54"), "14/09/2026")
        self.assertEqual(extrair_data_resumo("14/09/2026"), "14/09/2026")
        self.assertEqual(extrair_data_resumo("2026-09-14 08:01:54"), "14/09/2026")
        self.assertEqual(extrair_data_resumo(""), "")
        self.assertEqual(extrair_data_resumo(None), "")

        # 2. Testes de conversão de tempo da Seção 1 (Resumo)
        # Formato informado pelo usuário: "4h 2m 32s"
        duracao_seg = tempo_em_segundos("4h 2m 32s")
        self.assertEqual(duracao_seg, 4 * 3600 + 2 * 60 + 32)
        self.assertEqual(segundos_em_tempo(duracao_seg), "4h 2m 32s")
        self.assertEqual(segundos_em_formato_hh_mm_ss(duracao_seg), "04:02:32")
        # Soma de durações de dois encontros (4h 2m 32s + 4h 2m 32s)
        total_seg = duracao_seg * 2
        self.assertEqual(segundos_em_tempo(total_seg), "8h 5m 4s")
        self.assertEqual(segundos_em_formato_hh_mm_ss(total_seg), "08:05:04")

    def test_ler_resumo_reuniao_formatos(self):
        # Caso 1: TSV com Hora de início, Duração da reunião e Tempo médio de participação
        conteudo_tsv = (
            "1. Resumo da Reunião\n"
            "Total de participantes\t10\n"
            "Hora de início\t9/14/26,8:01:54 AM\n"
            "Duração da reunião\t4h 2m 32s\n"
            "Tempo médio de participação\t2h 30m 15s\n"
            "2. Participantes\n"
            "Nome\tEmail\n"
        )
        arq_tsv = self.temp_dir / "resumo_tsv.csv"
        arq_tsv.write_text(conteudo_tsv, encoding="utf-16")
        res_tsv = ler_resumo_reuniao(arq_tsv)
        self.assertEqual(res_tsv["data"], "14/09/2026")
        self.assertEqual(res_tsv["duracao_str"], "4h 2m 32s")
        self.assertEqual(res_tsv["duracao_segundos"], 14552)
        self.assertEqual(res_tsv["tempo_medio_str"], "2h 30m 15s")
        self.assertEqual(res_tsv["tempo_medio_segundos"], 2 * 3600 + 30 * 60 + 15)

        # Caso 2: CSV com aspas e vírgulas (em inglês: Average attendance time)
        conteudo_csv = (
            '"1. Resumo da Reunião"\n'
            '"Total de participantes","5"\n'
            '"Hora de início","9/14/26,8:01:54 AM"\n'
            '"Duração da reunião","3h 15m 0s"\n'
            '"Average attendance time","1h 45m 0s"\n'
            '"2. Participantes"\n'
        )
        arq_csv = self.temp_dir / "resumo_csv.csv"
        arq_csv.write_text(conteudo_csv, encoding="utf-8")
        res_csv = ler_resumo_reuniao(arq_csv)
        self.assertEqual(res_csv["data"], "14/09/2026")
        self.assertEqual(res_csv["duracao_str"], "3h 15m 0s")
        self.assertEqual(res_csv["duracao_segundos"], 3 * 3600 + 15 * 60)
        self.assertEqual(res_csv["tempo_medio_str"], "1h 45m 0s")
        self.assertEqual(res_csv["tempo_medio_segundos"], 1 * 3600 + 45 * 60)

        # Caso 3: Arquivo sem Seção 1 (Resumo ausente)
        arq_vazio = self.temp_dir / "resumo_vazio.csv"
        arq_vazio.write_text("Nome,Email\n", encoding="utf-8")
        res_vazio = ler_resumo_reuniao(arq_vazio)
        self.assertEqual(res_vazio["data"], "")
        self.assertEqual(res_vazio["duracao_str"], "")
        self.assertEqual(res_vazio["duracao_segundos"], 0)
        self.assertEqual(res_vazio["tempo_medio_str"], "")
        self.assertEqual(res_vazio["tempo_medio_segundos"], 0)

    def test_ordenar_arquivos_presenca_cronologico(self):
        # 1. Arquivos com Seção 1 (Resumo) fora de ordem
        arq1 = self.temp_dir / "arquivo_b.csv"
        arq1.write_text("1. Resumo\nHora de início\t9/15/26,8:01:54 AM\nDuração da reunião\t1h\n2. Participantes\nNome\tEmail\n", encoding="utf-16")
        arq2 = self.temp_dir / "arquivo_a.csv"
        arq2.write_text("1. Resumo\nHora de início\t9/14/26,8:01:54 AM\nDuração da reunião\t1h\n2. Participantes\nNome\tEmail\n", encoding="utf-16")
        arq3 = self.temp_dir / "arquivo_c.csv"
        arq3.write_text("1. Resumo\nHora de início\t9/16/26,8:01:54 AM\nDuração da reunião\t1h\n2. Participantes\nNome\tEmail\n", encoding="utf-16")

        ordenados = ordenar_arquivos_presenca([arq3, arq1, arq2])
        self.assertEqual([f.name for f in ordenados], ["arquivo_a.csv", "arquivo_b.csv", "arquivo_c.csv"])

        # 2. Arquivos sem Seção 1, com datas nos nomes fora de ordem
        arq_d1 = self.temp_dir / "Reunião_2026-09-14.csv"
        arq_d2 = self.temp_dir / "Reunião_2026-09-15.csv"
        arq_d3 = self.temp_dir / "Reunião_2026-09-18.csv"
        for a in (arq_d1, arq_d2, arq_d3):
            a.write_text("Nome,Email\n", encoding="utf-8")

        ordenados_nome = ordenar_arquivos_presenca([arq_d3, arq_d1, arq_d2])
        self.assertEqual([f.name for f in ordenados_nome], ["Reunião_2026-09-14.csv", "Reunião_2026-09-15.csv", "Reunião_2026-09-18.csv"])

        # 3. Arquivos numerados (ordenação natural: dia_1, dia_2, dia_10)
        arq_num1 = self.temp_dir / "dia_1.csv"
        arq_num2 = self.temp_dir / "dia_2.csv"
        arq_num10 = self.temp_dir / "dia_10.csv"
        for a in (arq_num1, arq_num2, arq_num10):
            a.write_text("Nome,Email\n", encoding="utf-8")

        ordenados_num = ordenar_arquivos_presenca([arq_num10, arq_num2, arq_num1])
        self.assertEqual([f.name for f in ordenados_num], ["dia_1.csv", "dia_2.csv", "dia_10.csv"])

    def test_processar_interacoes_participantes_com_colunas_faltantes_e_nan(self):
        # Valida que colunas ausentes ou células com NaN/vazio são tratadas como 0
        # E que todas as reações são agrupadas/somadas corretamente
        df_dados = pd.DataFrame({
            "Nome": ["Alice Silva", "Bruno Souza", "Carlos Pereira"],
            "Email": ["alice@anm.gov.br", "bruno@anm.gov.br", "carlos@anm.gov.br"],
            "Compromisso: Câmera Ligada": [2, None, "1"],
            "Compromisso: Desativar Mudo": [3, "", None],
            "Compromisso: Levantar as mãos": [1, None, 4],
            "Envolvimento: Reação - Aplauso": [5, None, 1],
            "Envolvimento: Reação - Gargalhada": [2, None, None],
            "Envolvimento: Reação - Curtir": [1, 2, None],
            # As colunas 'Amor' e 'Surpreso' não existem no DF (simulando coluna inexistente)
        })

        df_int = processar_interacoes_participantes(df_dados)
        self.assertEqual(len(df_int), 3)

        alice = df_int[df_int["Nome"] == "ALICE SILVA"].iloc[0]
        self.assertEqual(alice["camera_qtd"], 2)
        self.assertEqual(alice["camera_ligou"], 1)
        self.assertEqual(alice["microfone_qtd"], 3)
        self.assertEqual(alice["microfone_ligou"], 1)
        self.assertEqual(alice["maos_qtd"], 1)
        self.assertEqual(alice["reacoes_qtd"], 8)  # 5 aplausos + 2 gargalhadas + 1 curtir

        bruno = df_int[df_int["Nome"] == "BRUNO SOUZA"].iloc[0]
        self.assertEqual(bruno["camera_qtd"], 0)
        self.assertEqual(bruno["camera_ligou"], 0)
        self.assertEqual(bruno["microfone_qtd"], 0)
        self.assertEqual(bruno["microfone_ligou"], 0)
        self.assertEqual(bruno["maos_qtd"], 0)
        self.assertEqual(bruno["reacoes_qtd"], 2)  # 2 curtir

        carlos = df_int[df_int["Nome"] == "CARLOS PEREIRA"].iloc[0]
        self.assertEqual(carlos["camera_qtd"], 1)
        self.assertEqual(carlos["camera_ligou"], 1)
        self.assertEqual(carlos["microfone_qtd"], 0)
        self.assertEqual(carlos["microfone_ligou"], 0)
        self.assertEqual(carlos["maos_qtd"], 4)
        self.assertEqual(carlos["reacoes_qtd"], 1)

    def test_filtrar_emails_ignorados(self):
        """Testa função filtrar_emails_ignorados com diferentes maiúsculas/minúsculas e formatos."""
        df = pd.DataFrame({
            "Nome": ["Alice", "Organizador Um", "Bruno", "Organizador Dois"],
            "Email": [
                "alice@anm.gov.br",
                "organizador1@exemplo.gov.br",
                "bruno@anm.gov.br",
                "organizador2@exemplo.gov.br",
            ],
            "Duracao": ["1h", "2h", "1h", "2h"],
        })
        ignorados = ["organizador1@exemplo.gov.br", "organizador2@exemplo.gov.br"]

        filtrado = filtrar_emails_ignorados(df, ignorados)
        self.assertEqual(len(filtrado), 2)
        self.assertEqual(list(filtrado["Nome"]), ["Alice", "Bruno"])
        self.assertEqual(list(filtrado["Email"]), ["alice@anm.gov.br", "bruno@anm.gov.br"])

    def test_preparar_convocados_com_emails_ignorados(self):
        """Testa se pessoas com e-mails ignorados são excluídas da lista de convocados."""
        csv_convocados = self.temp_dir / "convocados_teste.csv"
        csv_convocados.write_text(
            "Relatório\nData\nNome\n"
            "Alice Silva <alice@anm.gov.br>\n"
            "Organizador Um <organizador1@exemplo.gov.br>\n"
            "Bruno Souza <bruno@anm.gov.br>\n",
            encoding="utf-8"
        )
        servidores = pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "ORGANIZADOR UM", "BRUNO SOUZA"],
            "UORG": ["SGP", "DIR", "DITEC"],
        })
        ignorados = ["organizador1@exemplo.gov.br"]

        df_conv = preparar_convocados(csv_convocados, servidores, emails_ignorados=ignorados)
        self.assertEqual(len(df_conv), 2)
        self.assertNotIn("ORGANIZADOR UM", list(df_conv["Nome"]))
        self.assertNotIn("organizador1@exemplo.gov.br", list(df_conv["Email"]))

    def test_parse_datetime_atividade_mm_dd_aa_e_12h(self):
        # Formato MM/DD/AA sem zero à esquerda
        self.assertEqual(
            parse_datetime_atividade("8/02/26, 8:01:06 AM"),
            datetime(2026, 8, 2, 8, 1, 6),
        )
        self.assertEqual(
            parse_datetime_atividade("8/2/26, 9:05:00 AM"),
            datetime(2026, 8, 2, 9, 5, 0),
        )
        # Casos críticos de 12:xx AM e 12:xx PM
        self.assertEqual(
            parse_datetime_atividade("8/02/26, 12:00:00 AM"),
            datetime(2026, 8, 2, 0, 0, 0),
        )
        self.assertEqual(
            parse_datetime_atividade("8/02/26, 12:30:15 AM"),
            datetime(2026, 8, 2, 0, 30, 15),
        )
        self.assertEqual(
            parse_datetime_atividade("8/02/26, 12:00:00 PM"),
            datetime(2026, 8, 2, 12, 0, 0),
        )
        self.assertEqual(
            parse_datetime_atividade("8/02/26, 12:45:10 PM"),
            datetime(2026, 8, 2, 12, 45, 10),
        )
        self.assertEqual(
            parse_datetime_atividade("8/02/26, 1:15:20 PM"),
            datetime(2026, 8, 2, 13, 15, 20),
        )
        self.assertIsNone(parse_datetime_atividade(""))
        self.assertIsNone(parse_datetime_atividade("8/02/26, 13:00:00 AM"))

    def test_calcular_duracao_recortada_regras_intersecao(self):
        # Janela 08:00 às 12:00
        h_ini, h_fim = time(8, 0), time(12, 0)

        # 1. Entrou antes (07:30) e saiu depois (12:30) -> 08:00 às 12:00 = 4h (14400s)
        self.assertEqual(
            calcular_duracao_recortada_segundos(
                datetime(2026, 8, 2, 7, 30, 0),
                datetime(2026, 8, 2, 12, 30, 0),
                h_ini,
                h_fim,
            ),
            4 * 3600,
        )
        # 2. Entrou antes (07:45) e saiu dentro (09:30) -> 08:00 às 09:30 = 1h30m (5400s)
        self.assertEqual(
            calcular_duracao_recortada_segundos(
                datetime(2026, 8, 2, 7, 45, 0),
                datetime(2026, 8, 2, 9, 30, 0),
                h_ini,
                h_fim,
            ),
            5400,
        )
        # 3. Entrou dentro (10:00) e saiu depois (12:45) -> 10:00 às 12:00 = 2h (7200s)
        self.assertEqual(
            calcular_duracao_recortada_segundos(
                datetime(2026, 8, 2, 10, 0, 0),
                datetime(2026, 8, 2, 12, 45, 0),
                h_ini,
                h_fim,
            ),
            7200,
        )
        # 4. Totalmente antes (07:00 às 07:59) -> 0s
        self.assertEqual(
            calcular_duracao_recortada_segundos(
                datetime(2026, 8, 2, 7, 0, 0),
                datetime(2026, 8, 2, 7, 59, 0),
                h_ini,
                h_fim,
            ),
            0,
        )
        # 5. Totalmente depois (12:01 às 13:00) -> 0s
        self.assertEqual(
            calcular_duracao_recortada_segundos(
                datetime(2026, 8, 2, 12, 1, 0),
                datetime(2026, 8, 2, 13, 0, 0),
                h_ini,
                h_fim,
            ),
            0,
        )
        # 6. Sem janela configurada -> contabiliza intervalo completo (5h = 18000s)
        self.assertEqual(
            calcular_duracao_recortada_segundos(
                datetime(2026, 8, 2, 7, 30, 0),
                datetime(2026, 8, 2, 12, 30, 0),
                None,
                None,
            ),
            5 * 3600,
        )

    def test_ler_e_processar_atividades_reuniao_agrupamento_email_e_nome(self):
        conteudo = (
            "1. Resumo da Reunião\n"
            "Total de participantes\t3\n"
            "Hora de início\t8/02/26, 8:00:00 AM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 30m 0s\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de Saída\tDuração\tEmail\tFunção\n"
            "Alice Silva\t8/02/26, 7:45:00 AM\t8/02/26, 9:00:00 AM\t1h 15m 0s\tALICE@ANM.GOV.BR\tParticipante\n"
            "Alice S.\t8/02/26, 10:00:00 AM\t8/02/26, 12:30:00 PM\t2h 30m 0s\talice@anm.gov.br\tParticipante\n"
            "Bruno Sem Email\t8/02/26, 8:30:00 AM\t8/02/26, 9:30:00 AM\t1h 0m 0s\t\tParticipante\n"
            "Bruno Sem Email\t8/02/26, 11:00:00 AM\t8/02/26, 12:15:00 PM\t1h 15m 0s\t\tParticipante\n"
            "Carlos Fora\t8/02/26, 7:00:00 AM\t8/02/26, 7:50:00 AM\t50m 0s\tcarlos@anm.gov.br\tParticipante\n"
            "Diana Dia Errado\t8/01/26, 9:00:00 AM\t8/01/26, 10:00:00 AM\t1h 0m 0s\tdiana@anm.gov.br\tParticipante\n"
        )
        arq = self.temp_dir / "presenca_secao3.csv"
        arq.write_text(conteudo, encoding="utf-16")

        df_ativ = ler_atividades_reuniao(arq)
        self.assertIsNotNone(df_ativ)
        self.assertEqual(len(df_ativ), 6)

        resumo = ler_resumo_reuniao(arq)
        data_ref = resolver_data_encontro_consistente(resumo, df_ativ)
        self.assertEqual(data_ref, date(2026, 8, 2))

        df_proc = processar_atividades_reuniao(
            df_ativ,
            horario_inicio="08:00",
            horario_fim="12:00",
            data_referencia=data_ref,
        )
        # Alice: [08:00-09:00] (1h) + [10:00-12:00] (2h) = 3h = 03:00:00
        alice = df_proc[df_proc["Email"] == "alice@anm.gov.br"].iloc[0]
        self.assertEqual(alice["Duração da Reunião"], "03:00:00")

        # Bruno (sem email, agrupado por Nome): [08:30-09:30] (1h) + [11:00-12:00] (1h) = 2h = 02:00:00
        bruno = df_proc[df_proc["Nome"] == "BRUNO SEM EMAIL"].iloc[0]
        self.assertEqual(bruno["Duração da Reunião"], "02:00:00")

        # Carlos (fora da janela): 00:00:00
        carlos = df_proc[df_proc["Email"] == "carlos@anm.gov.br"].iloc[0]
        self.assertEqual(carlos["Duração da Reunião"], "00:00:00")

        # Diana (dia anterior à reunião da Seção 1): 00:00:00
        diana = df_proc[df_proc["Email"] == "diana@anm.gov.br"].iloc[0]
        self.assertEqual(diana["Duração da Reunião"], "00:00:00")

    def test_processar_encontro_prioriza_secao3_com_fallback_secao2(self):
        servidores = pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA"],
            "UORG": ["SGP/ANM"],
        })
        # Com Seção 3 presente -> usa Seção 3 com recorte (08:00-10:00 = 2h, mesmo Seção 2 dizendo 4h)
        arq_s3 = self.temp_dir / "com_s3.csv"
        arq_s3.write_text(
            "1. Resumo\n"
            "Hora de início\t8/02/26, 8:00:00 AM\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de Saída\tDuração\tEmail\tFunção\n"
            "Alice Silva\t8/02/26, 7:30:00 AM\t8/02/26, 10:00:00 AM\t2h 30m 0s\talice@anm.gov.br\tParticipante\n",
            encoding="utf-16",
        )
        res_s3, _, _ = processar_encontro(
            arq_s3, servidores, 1, 30, horario_inicio="08:00", horario_fim="12:00"
        )
        self.assertEqual(res_s3.iloc[0]["Duração da Reunião"], "02:00:00")
        self.assertEqual(res_s3.iloc[0]["Compareceu"], "Presente")

        # Sem Seção 3 -> fallback para Seção 2
        arq_s2 = self.temp_dir / "sem_s3.csv"
        arq_s2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/02/26, 8:00:00 AM\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t3h 0m 0s\n",
            encoding="utf-16",
        )
        res_s2, _, _ = processar_encontro(
            arq_s2, servidores, 1, 30, horario_inicio="08:00", horario_fim="12:00"
        )
        self.assertEqual(res_s2.iloc[0]["Duração da Reunião"], "3h 0m 0s")
        self.assertEqual(res_s2.iloc[0]["Compareceu"], "Presente")

    def test_ler_atividades_reuniao_csv_virgula_aspas(self):
        conteudo = (
            '"1. Resumo"\n'
            '"Hora de início","8/02/26, 8:00:00 AM"\n'
            '"2. Participantes"\n'
            '"Nome","Email","Duração da Reunião"\n'
            '"Alice Silva","alice@anm.gov.br","2h 0m 0s"\n'
            '"3. Atividades em Reunião"\n'
            '"Nome","Horário de entrada","Horário de Saída","Duração","Email","Função"\n'
            '"Alice Silva","8/02/26, 7:45:00 AM","8/02/26, 9:30:00 AM","1h 45m 0s","alice@anm.gov.br","Participante"\n'
        )
        arq = self.temp_dir / "secao3_virgula.csv"
        arq.write_text(conteudo, encoding="utf-8")

        df_ativ = ler_atividades_reuniao(arq)
        self.assertIsNotNone(df_ativ)
        self.assertEqual(len(df_ativ), 1)
        df_proc = processar_atividades_reuniao(df_ativ, horario_inicio="08:00", horario_fim="12:00")
        self.assertEqual(df_proc.iloc[0]["Duração da Reunião"], "01:30:00")

    def test_ler_resumo_reuniao_hora_termino_e_ampm(self):
        arq = self.temp_dir / "resumo_termino.csv"
        arq.write_text(
            "1. Resumo da Reunião\n"
            "Total de participantes\t10\n"
            "Hora de início\t8/02/26, 8:05:10 a.m.\n"
            "Hora de término\t8/02/26, 12:10:00 p.m.\n"
            "Duração da reunião\t4h 4m 50s\n"
            "Tempo médio de participação\t3h 20m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )
        resumo = ler_resumo_reuniao(arq)
        self.assertEqual(resumo["data"], "02/08/2026")
        self.assertEqual(resumo["horario_inicio"], "08:05:10")
        self.assertEqual(resumo["horario_fim"], "12:10:00")
        self.assertEqual(resumo["tempo_medio_segundos"], 12000)


if __name__ == "__main__":
    unittest.main()
