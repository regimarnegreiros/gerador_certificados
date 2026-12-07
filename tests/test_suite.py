"""
Suite de testes automatizados para validação do Gerador de Certificados.
"""

import unittest
from pathlib import Path
import shutil
import tempfile
import pandas as pd
from datetime import datetime, time, date
from pypdf import PdfWriter

import sys
diretorio_raiz = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(diretorio_raiz))

from core.config import (
    CursoConfig,
    EncontroConfig,
    DEFAULT_CORPO_EMAIL,
    carregar_curso_json,
    salvar_curso_json,
    validar_curso_config,
    migrar_curso_dict,
    parse_time,
    ConfigValidationError,
)
from core.cursos_repo import (
    aplicar_horario_para_todos_encontros,
    atualizar_horario_encontro,
    calcular_tempo_sugerido_encontro,
    criar_curso,
    definir_modelo_global,
    definir_servidores_global,
    excluir_curso,
    importar_convidados,
    importar_listas_presenca,
    listar_cursos,
    obter_status_recursos_globais,
    remover_convidados,
    remover_justificativa,
    remover_lista_presenca,
    salvar_justificativa,
)
from core.validator import validar_estrutura_curso, ValidationError, detectar_arquivos_temporarios
from core.certificados import (
    periodo_por_extenso,
    data_por_extenso,
    converter_data,
    nome_seguro_arquivo,
    juntar_certificados_pdf,
    carregar_relatorio_presenca,
)
from core.emails import criar_corpo_email
from core.presenca import (
    tempo_em_segundos,
    segundos_em_tempo,
    segundos_em_formato_digital,
    segundos_em_formato_hh_mm_ss,
    normalizar_texto,
    sanitizar_nome_arquivo,
    localizar_coluna_uorg,
    juntar_servidor_presenca,
    aplicar_justificativas,
    carregar_matriz_presencas,
    gerar_relatorio,
    calcular_encontros_minimos,
    criar_dados_do_encontro,
    adicionar_encontros_presenca,
    criar_aba_presencas,
    organizar_colunas,
    adicionar_aptidao,
    ler_presenca,
    preparar_convocados,
    processar_encontro,
    encurtar_caminho_se_necessario,
    converter_para_inteiro,
    extrair_datetime_resumo,
    extrair_data_resumo,
    ler_resumo_reuniao,
    parse_datetime_atividade,
    ler_atividades_reuniao,
    calcular_duracao_recortada_segundos,
    processar_atividades_reuniao,
    resolver_data_encontro_consistente,
    ordenar_arquivos_presenca,
    identificar_colunas_metricas,
    processar_interacoes_participantes,
    criar_aba_interacoes_participante,
    criar_aba_interacoes_encontro,
    criar_aba_indicadores,
    criar_aba_custos,
    formatar_aba_custos,
    normalizar_email,
    filtrar_emails_ignorados,
    exportar_excel,
    formatar_workbook,
)
from core.caminhos import (
    caminho_estendido,
    garantir_diretorio,
    abrir_arquivo,
    copiar_arquivo_com_fallback,
    existe_com_fallback,
    listar_diretorio_com_fallback,
    ler_excel_com_fallback,
    verificar_profundidade_caminho,
    obter_mensagem_orientacao_caminho_profundo,
    LIMITE_CARACTERES_DIRETORIO_CURSO,
    LIMITE_CARACTERES_CAMINHO_FINAL,
    esvaziar_pasta,
)


class TestGeradorCertificados(unittest.TestCase):

    def setUp(self):
        self.temp_dir = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.temp_dir, ignore_errors=True)

    def test_normalizar_texto(self):
        self.assertEqual(normalizar_texto("  João D'Ávila  "), "JOAO D AVILA")
        self.assertEqual(normalizar_texto("Ana Carolina  Soares"), "ANA CAROLINA SOARES")

    def test_conversao_tempo(self):
        self.assertEqual(tempo_em_segundos("01:30:00"), 5400)
        self.assertEqual(tempo_em_segundos("45:15"), 2715)
        self.assertEqual(tempo_em_segundos("1h 20m 10s"), 4810)
        self.assertEqual(segundos_em_formato_digital(3665), "1:01:05")
        self.assertEqual(segundos_em_tempo(3665), "1h 1m 5s")

    def test_periodo_por_extenso(self):
        tipo, texto = periodo_por_extenso("24/08/2026", "27/08/2026")
        self.assertEqual(tipo, "período")
        self.assertEqual(texto, "24 a 27 de agosto de 2026")

        tipo_dia, texto_dia = periodo_por_extenso("24/08/2026", None)
        self.assertEqual(tipo_dia, "dia")
        self.assertEqual(texto_dia, "24 de agosto de 2026")

    def test_nome_seguro_arquivo(self):
        self.assertEqual(nome_seguro_arquivo('José da Silva / "Diretor"'), "JOSÉ_DA_SILVA_DIRETOR")

    def test_sanitizar_nome_arquivo(self):
        # Caso com dois-pontos (exatamente o do erro reportado)
        self.assertEqual(
            sanitizar_nome_arquivo("Ambientação TAM Módulo: Transparência e Ética: Corregedoria"),
            "Ambientação TAM Módulo - Transparência e Ética - Corregedoria",
        )
        # Casos com outros caracteres proibidos no Windows (/ \ * ? " < > |)
        self.assertEqual(sanitizar_nome_arquivo('Curso "Gestão" / Módulo 1'), "Curso Gestão - Módulo 1")
        self.assertEqual(sanitizar_nome_arquivo("Como Liderar? Princípios: Guia"), "Como Liderar Princípios - Guia")
        self.assertEqual(sanitizar_nome_arquivo("Área | Subárea <Principal>"), "Área - Subárea Principal")
        self.assertEqual(sanitizar_nome_arquivo("  Curso com pontos e espaços...  "), "Curso com pontos e espaços")
        self.assertEqual(sanitizar_nome_arquivo(":::"), "arquivo")
        self.assertEqual(sanitizar_nome_arquivo(""), "arquivo")

    def test_calcular_encontros_minimos(self):
        # Curso de 1 encontro com 75% deve exigir 1 encontro de presença (não 0!)
        self.assertEqual(calcular_encontros_minimos(1, 0.75), 1)
        # Curso de 2 encontros com 75% exige 2 encontros (1.5 arredonda para cima)
        self.assertEqual(calcular_encontros_minimos(2, 0.75), 2)
        # Curso de 4 encontros com 75% exige 3 encontros
        self.assertEqual(calcular_encontros_minimos(4, 0.75), 3)
        # Curso de 5 encontros com 75% exige 4 encontros (3.75 arredonda para cima)
        self.assertEqual(calcular_encontros_minimos(5, 0.75), 4)
        # Sem exigência de presença
        self.assertEqual(calcular_encontros_minimos(1, 0.0), 0)

    def test_aptidao_encontros_curso_um_dia(self):
        # Simula relatório com 1 encontro de curso:
        # Pessoa A esteve presente (Presenças = 1)
        # Pessoa B esteve ausente (Presenças = 0)
        df_simulado = pd.DataFrame({
            "Nome": ["Pessoa A", "Pessoa B"],
            "Presenças": [1, 0],
        })
        carga_segundos = pd.Series([7200, 0])  # 2h e 0h
        resultado = adicionar_aptidao(
            relatorio=df_simulado,
            carga_segundos=carga_segundos,
            quantidade_encontros=1,
            carga_horaria_horas=2.0,
            percentual_minimo_carga=0.75,
            percentual_minimo_encontros=0.75,
        )

        apto_a = resultado[resultado["Nome"] == "Pessoa A"].iloc[0]
        apto_b = resultado[resultado["Nome"] == "Pessoa B"].iloc[0]

        # Pessoa A esteve presente no único encontro -> APTO
        self.assertEqual(apto_a["Apto por Presença"], "APTO")
        self.assertEqual(apto_a["Apto por Encontros"], "APTO")
        self.assertEqual(apto_a["Apto em Ambos"], "APTO")

        # Pessoa B NÃO esteve presente -> NÃO APTO
        self.assertEqual(apto_b["Apto por Presença"], "NÃO APTO")
        self.assertEqual(apto_b["Apto por Encontros"], "NÃO APTO")
        self.assertEqual(apto_b["Apto em Ambos"], "NÃO APTO")

    def test_colunas_encontros_e_organizar_colunas(self):
        df_res = pd.DataFrame({
            "Nome": ["Alice"],
            "Email": ["alice@anm.gov.br"],
            "Duração da Reunião": ["01:30:00"],
            "Compareceu": ["Presente"],
        })
        encontro1 = criar_dados_do_encontro(df_res, 1)
        self.assertIn("Encontro 1", encontro1.columns)
        self.assertIn("Comparecimento 1", encontro1.columns)

        convocados = pd.DataFrame({"Nome": ["Alice"], "UORG": ["SGP"], "Email": ["alice@anm.gov.br"], "Presenças": [1]})
        rel = adicionar_encontros_presenca(convocados, [encontro1])
        self.assertEqual(rel.iloc[0]["Encontro 1"], "1:30:00")
        self.assertEqual(rel.iloc[0]["Comparecimento 1"], "Presente")

        rel["CH Total"] = "01:30:00"
        rel["% da CH Total"] = 1.0
        rel["Apto por CH"] = "APTO"
        rel["Apto por Presença"] = "APTO"
        rel["Apto em Ambos"] = "APTO"

        organizado = organizar_colunas(rel, 1)
        self.assertEqual(
            list(organizado.columns),
            ["Nome", "UORG", "Email", "Presenças", "CH Total", "% da CH Total", "Apto por CH", "Apto por Presença", "Apto em Ambos"]
        )
        self.assertNotIn("Encontro 1", organizado.columns)
        self.assertNotIn("Comparecimento 1", organizado.columns)

        aba_presencas = criar_aba_presencas(rel, 1)
        self.assertEqual(
            list(aba_presencas.columns),
            ["Nome", "Encontro 1", "Comparecimento 1"]
        )

    def test_config_json_valido_e_salvar_carregar(self):
        caminho_json = self.temp_dir / "curso.json"
        cfg_obj = CursoConfig(
            id_curso="c_2026_001",
            nome_do_curso="Curso Teste ANM",
            carga_horaria=16,
            data_inicio="10/08/2026",
            data_fim="14/08/2026",
            data_emissao="14/08/2026",
            percentual_minimo_carga=0.75,
            percentual_minimo_encontros=0.75,
            tempo_minimo_presenca_minutos=30,
            assunto_email="Certificado - {CURSO}",
            corpo_email="Olá {nome}, segue certificado do curso {CURSO}.",
        )
        salvar_curso_json(caminho_json, cfg_obj)
        carregado = carregar_curso_json(caminho_json)
        config = validar_curso_config(carregado)

        self.assertEqual(config["NOME_DO_CURSO"], "Curso Teste ANM")
        self.assertEqual(config["CARGA_HORARIA"], 16)
        self.assertEqual(config["PERCENTUAL_MINIMO_CARGA"], 0.75)
        self.assertEqual(config["PERCENTUAL_MINIMO_ENCONTROS"], 0.75)
        self.assertIn("Olá {nome}", config["CORPO_EMAIL"])

    def test_corpo_email_padrao_divcam_e_limpeza(self):
        self.assertIn("DIVCAM", DEFAULT_CORPO_EMAIL)
        self.assertIn("SGP/ANM", DEFAULT_CORPO_EMAIL)
        self.assertTrue(DEFAULT_CORPO_EMAIL.startswith("Prezada(o) {nome},"))

        texto_final = criar_corpo_email(
            nome="João",
            template_corpo="# ------------------------------------------------------------\nOlá {nome}, curso {CURSO}!",
            nome_curso="Direito",
        )
        self.assertEqual(texto_final, "Olá João, curso Direito!")

    def test_config_json_erros_validacao(self):
        raw_invalido = {
            "nome_do_curso": "",
            "carga_horaria": "abc",
            "data_inicio": "data_errada",
        }
        with self.assertRaises(ConfigValidationError) as ctx:
            validar_curso_config(raw_invalido)
        erros = ctx.exception.errors
        self.assertTrue(any("Nome do curso" in e for e in erros))
        self.assertTrue(any("Carga horária" in e for e in erros))
        self.assertTrue(any("Data de início" in e for e in erros))

    def test_validador_pastas_faltantes(self):
        # Pasta vazia sem estrutura nova (curso.json e entrada/{convidados,presencas})
        with self.assertRaises(ValidationError) as ctx:
            validar_estrutura_curso(self.temp_dir)
        self.assertTrue(any("curso.json" in e for e in ctx.exception.erros))
        self.assertTrue(any("entrada" in e for e in ctx.exception.erros))
        self.assertTrue(any("entrada/convidados" in e for e in ctx.exception.erros))
        self.assertTrue(any("entrada/presencas" in e for e in ctx.exception.erros))

    def test_validador_detecta_arquivos_office_temporarios(self):
        temp_office = self.temp_dir / "~$planilha.xlsx"
        temp_office.write_text("dummy")
        temps = detectar_arquivos_temporarios(self.temp_dir)
        self.assertEqual(len(temps), 1)
        self.assertEqual(temps[0].name, "~$planilha.xlsx")

    def test_juntar_pdfs_separado(self):
        pasta_pdf = self.temp_dir / "pdfs"
        pasta_pdf.mkdir()

        # Cria 2 PDFs mínimos válidos com pypdf
        for i in range(1, 3):
            writer = PdfWriter()
            writer.add_blank_page(width=200, height=200)
            with open(pasta_pdf / f"cert_{i}.pdf", "wb") as f:
                writer.write(f)

        saida_junto = self.temp_dir / "juntos" / "todos.pdf"
        res = juntar_certificados_pdf(pasta_pdf, saida_junto)
        self.assertTrue(res.exists())
        self.assertGreater(res.stat().st_size, 0)

    def test_juntar_pdfs_com_caracteres_especiais(self):
        pasta_pdf = self.temp_dir / "pdfs_esp"
        pasta_pdf.mkdir()

        for i in range(1, 3):
            writer = PdfWriter()
            writer.add_blank_page(width=200, height=200)
            with open(pasta_pdf / f"cert_{i}.pdf", "wb") as f:
                writer.write(f)

        saida_invalida = self.temp_dir / "juntos_esp" / "certificados_Ambientação: Transparência: Corregedoria.pdf"
        res = juntar_certificados_pdf(pasta_pdf, saida_invalida)
        self.assertTrue(res.exists())
        self.assertEqual(res.name, "certificados_Ambientação - Transparência - Corregedoria.pdf")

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

    def test_carregar_relatorio_presenca_sucesso_e_abas(self):
        # Arquivo com aba 'Certificação'
        caminho = self.temp_dir / "relatorio_certificacao.xlsx"
        df_dados = pd.DataFrame({
            "Nome": ["Alice Silva", "Bruno Souza"],
            "Apto por CH": ["APTO", "NÃO APTO"],
        })
        with pd.ExcelWriter(caminho) as writer:
            df_dados.to_excel(writer, sheet_name="Certificação", index=False)

        carregado = carregar_relatorio_presenca(caminho)
        self.assertEqual(len(carregado), 2)
        self.assertIn("Apto por CH", carregado.columns)

        # Arquivo com aba legada 'Relatório Geral'
        caminho_legado = self.temp_dir / "relatorio_legado.xlsx"
        with pd.ExcelWriter(caminho_legado) as writer:
            df_dados.to_excel(writer, sheet_name="Relatório Geral", index=False)
        carregado_legado = carregar_relatorio_presenca(caminho_legado)
        self.assertEqual(len(carregado_legado), 2)

        # Arquivo sem a aba nomeada (fallback para a primeira aba)
        caminho_sem_aba = self.temp_dir / "relatorio_sem_aba.xlsx"
        df_dados.to_excel(caminho_sem_aba, sheet_name="OutraAba", index=False)
        carregado_fallback = carregar_relatorio_presenca(caminho_sem_aba)
        self.assertEqual(len(carregado_fallback), 2)

    def test_carregar_relatorio_presenca_colunas_faltantes(self):
        caminho = self.temp_dir / "relatorio_incompleto.xlsx"
        df_incompleto = pd.DataFrame({"Nome": ["Alice"]})
        df_incompleto.to_excel(caminho, index=False)
        with self.assertRaises(ValueError) as ctx:
            carregar_relatorio_presenca(caminho)
        self.assertIn("Apto por CH", str(ctx.exception))

    def test_encurtar_caminho_se_necessario(self):
        # Caminho curto não deve sofrer alteração
        caminho_curto = Path("C:/Cursos/curso1/saida/relatorio_presencas/Relatorio.xlsx")
        self.assertEqual(encurtar_caminho_se_necessario(caminho_curto, max_len=245), caminho_curto)

        # Caminho longo deve ser encurtado mantendo o sufixo e respeitando max_len
        pasta_longa = Path("C:/" + "a" * 150 + "/saida/relatorio_presencas")
        nome_longo = "Relatório de Presença - " + "X" * 80 + ".xlsx"
        caminho_longo = pasta_longa / nome_longo
        encurtado = encurtar_caminho_se_necessario(caminho_longo, max_len=220)
        self.assertLessEqual(len(str(encurtado)), 220)
        self.assertTrue(encurtado.name.endswith(".xlsx"))
        self.assertTrue(encurtado.name.startswith("Relatório de Presença - "))

    def test_caminho_estendido_formatacao(self):
        import os
        caminho_simples = "C:/pastateste/arquivo.txt"
        res = caminho_estendido(caminho_simples)
        if os.name == "nt":
            self.assertTrue(res.startswith("\\\\?\\"))
            self.assertNotIn("/", res[4:])
            # Idempotência
            self.assertEqual(caminho_estendido(res), res)

    def test_garantir_diretorio_e_abrir_arquivo(self):
        nova_pasta = self.temp_dir / "sub1" / "sub2" / "sub3"
        garantir_diretorio(nova_pasta)
        self.assertTrue(existe_com_fallback(nova_pasta))

        arq_teste = nova_pasta / "teste_escrita.txt"
        with abrir_arquivo(arq_teste, "w", encoding="utf-8") as f:
            f.write("Conteúdo gravado com sucesso!")

        self.assertTrue(existe_com_fallback(arq_teste))

        with abrir_arquivo(arq_teste, "r", encoding="utf-8") as f:
            conteudo = f.read()
        self.assertEqual(conteudo, "Conteúdo gravado com sucesso!")

    def test_copiar_arquivo_com_fallback(self):
        origem = self.temp_dir / "origem.txt"
        with abrir_arquivo(origem, "w", encoding="utf-8") as f:
            f.write("Arquivo original")

        destino = self.temp_dir / "copia" / "destino.txt"
        garantir_diretorio(destino.parent)
        copiar_arquivo_com_fallback(origem, destino)

        self.assertTrue(existe_com_fallback(destino))
        with abrir_arquivo(destino, "r", encoding="utf-8") as f:
            self.assertEqual(f.read(), "Arquivo original")

    def test_caminho_longo_estendido(self):
        # Cria estrutura de pastas aninhada para testar caminhos longos (>260 caracteres)
        pasta_profunda = self.temp_dir
        for i in range(5):
            pasta_profunda = pasta_profunda / f"pasta_com_nome_longo_nivel_{i}_{'x' * 25}"

        garantir_diretorio(pasta_profunda)
        self.assertTrue(existe_com_fallback(pasta_profunda))

        arq_profundo = pasta_profunda / "curso.json"
        with abrir_arquivo(arq_profundo, "w", encoding="utf-8") as f:
            f.write('{"nome_do_curso": "Teste Longo", "carga_horaria": 20}\n')

        self.assertTrue(existe_com_fallback(arq_profundo))
        with abrir_arquivo(arq_profundo, "r", encoding="utf-8") as f:
            self.assertIn("nome_do_curso", f.read())

    def test_verificar_profundidade_caminho(self):
        caminho_curto = "C:/Cursos/curso_anm"
        eh_profundo, tam, msg = verificar_profundidade_caminho(caminho_curto, limite=130)
        self.assertFalse(eh_profundo)
        self.assertEqual(msg, "")

        caminho_longo = "C:/" + "subpasta_muito_profunda/" * 10
        eh_profundo_l, tam_l, msg_l = verificar_profundidade_caminho(caminho_longo, limite=130)
        self.assertTrue(eh_profundo_l)
        self.assertGreater(tam_l, 130)
        self.assertIn("ORIENTAÇÃO", msg_l)
        self.assertIn("C:\\Cursos\\", msg_l)

    def test_validador_bloqueia_pasta_profunda(self):
        # Cria uma pasta com caminho longo (>130 caracteres)
        sub_longa = self.temp_dir / ("a" * 80) / ("b" * 60)
        sub_longa.mkdir(parents=True, exist_ok=True)
        self.assertGreater(len(str(sub_longa.resolve())), LIMITE_CARACTERES_DIRETORIO_CURSO)

        with self.assertRaises(ValidationError) as ctx:
            validar_estrutura_curso(sub_longa)
        
        erro_str = str(ctx.exception)
        self.assertIn("DIRETÓRIO MUITO PROFUNDO", erro_str)
        self.assertIn("ORIENTAÇÃO", erro_str)
        self.assertIn("C:\\Cursos\\", erro_str)

    def test_ausencia_de_tempfile_e_temp_em_modulos_core(self):
        import inspect
        import core.certificados as cert_mod
        import core.emails as email_mod

        # Verifica se tempfile não foi importado pelos módulos
        self.assertNotIn("tempfile", dir(cert_mod), "core.certificados não deve importar tempfile")
        self.assertNotIn("tempfile", dir(email_mod), "core.emails não deve importar tempfile")

        # Verifica se o código-fonte de ambos não contém chamadas a gettempdir()
        codigo_cert = inspect.getsource(cert_mod)
        codigo_email = inspect.getsource(email_mod)

        self.assertNotIn("gettempdir", codigo_cert, "core.certificados não deve chamar gettempdir")
        self.assertNotIn("gettempdir", codigo_email, "core.emails não deve chamar gettempdir")
        self.assertNotIn("%temp%", codigo_email.lower(), "core.emails não deve referenciar %temp%")

    def test_gerar_todos_certificados_detecta_caminho_excessivo_preventivamente(self):
        from core.certificados import gerar_todos_certificados

        df_aptos = pd.DataFrame([{"Nome": "João da Silva", "Email": "joao@anm.gov.br"}])
        modelo = self.temp_dir / "modelo.pptx"
        modelo.touch()

        # Cria caminhos onde a pasta do PDF é excessivamente longa (> 230 chars ao somar o nome do arquivo)
        pasta_excessiva = self.temp_dir / ("sub_" * 50)
        
        with self.assertRaises(ValueError) as ctx:
            gerar_todos_certificados(
                df_aptos=df_aptos,
                modelo_powerpoint=modelo,
                pasta_ppt=pasta_excessiva / "ppt",
                pasta_pdf=pasta_excessiva / "pdf",
                pasta_logs=pasta_excessiva / "logs",
                config={"NOME_DO_CURSO": "Curso Teste"},
            )

        self.assertIn("ORIENTAÇÃO", str(ctx.exception))
        self.assertIn("C:\\Cursos\\", str(ctx.exception))

    def test_esvaziar_pasta_completo_e_filtrado(self):
        pasta = self.temp_dir / "teste_esvaziar"
        pasta.mkdir()

        (pasta / "cert_1.pdf").write_text("dummy pdf 1")
        (pasta / "cert_2.pdf").write_text("dummy pdf 2")
        (pasta / "apresentacao.pptx").write_text("dummy pptx")
        (pasta / "anotacoes.txt").write_text("dummy txt")

        # 1. Limpa apenas .pdf
        removidos_pdf = esvaziar_pasta(pasta, (".pdf",))
        self.assertEqual(removidos_pdf, 2)
        self.assertFalse((pasta / "cert_1.pdf").exists())
        self.assertFalse((pasta / "cert_2.pdf").exists())
        self.assertTrue((pasta / "apresentacao.pptx").exists())
        self.assertTrue((pasta / "anotacoes.txt").exists())

        # 2. Limpa tudo (sem filtro de extensões)
        removidos_todos = esvaziar_pasta(pasta)
        self.assertEqual(removidos_todos, 2)
        self.assertFalse((pasta / "apresentacao.pptx").exists())
        self.assertFalse((pasta / "anotacoes.txt").exists())
        self.assertEqual(len(list(pasta.iterdir())), 0)

    def test_esvaziar_pasta_previne_certificado_usuario_removido(self):
        # Simula pasta com certificados anteriores
        pasta_pdf = self.temp_dir / "saida_certificados_pdf"
        pasta_pdf.mkdir()

        # Certificado antigo de usuário que foi removido do relatório
        cert_antigo = pasta_pdf / "CERT_USUARIO_REMOVIDO.pdf"
        cert_antigo.write_text("conteudo antigo")
        self.assertTrue(cert_antigo.exists())

        # Ao gerar novos arquivos, esvaziamos a pasta
        removidos = esvaziar_pasta(pasta_pdf, (".pdf",))
        self.assertEqual(removidos, 1)
        self.assertFalse(cert_antigo.exists())

        # Agora cria os certificados dos participantes atualmente aptos
        writer = PdfWriter()
        writer.add_blank_page(width=200, height=200)
        cert_atual = pasta_pdf / "CERT_USUARIO_ATUAL.pdf"
        with open(cert_atual, "wb") as f:
            writer.write(f)

        # Junta os certificados e verifica que apenas o atual foi incluído
        saida_junto = self.temp_dir / "saida_juntos" / "todos.pdf"
        juntar_certificados_pdf(pasta_pdf, saida_junto)
        self.assertTrue(saida_junto.exists())
        
        # Garante que na pasta só existe o arquivo atual
        arquivos_na_pasta = [f.name for f in pasta_pdf.iterdir()]
        self.assertNotIn("CERT_USUARIO_REMOVIDO.pdf", arquivos_na_pasta)
        self.assertIn("CERT_USUARIO_ATUAL.pdf", arquivos_na_pasta)

    def test_validador_subpastas_saida_novas_pastas(self):
        from core.validator import SUBPASTAS_SAIDA
        self.assertIn("certificados_juntos_pdf", SUBPASTAS_SAIDA)
        self.assertIn("certificados_juntos_ppt", SUBPASTAS_SAIDA)
        self.assertIn("certificados_pdf", SUBPASTAS_SAIDA)
        self.assertNotIn("certificados_ppt", SUBPASTAS_SAIDA)
        self.assertNotIn("certificados_juntos", SUBPASTAS_SAIDA)

    def test_gerar_powerpoint_consolidado_multiplos_slides(self):
        from pptx import Presentation
        from pptx.util import Inches
        from core.certificados import gerar_powerpoint_consolidado

        # 1. Cria modelo com 2 slides (frente e verso)
        caminho_modelo = self.temp_dir / "modelo_teste.pptx"
        prs = Presentation()
        # Slide 1 (Frente)
        slide1 = prs.slides.add_slide(prs.slide_layouts[6])
        tx_box1 = slide1.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        tx_box1.text_frame.text = "Certificado de <<NOME>> no curso <<CURSO>>"

        # Slide 2 (Verso / Ementa)
        slide2 = prs.slides.add_slide(prs.slide_layouts[6])
        tx_box2 = slide2.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        tx_box2.text_frame.text = "Ementa de <<CURSO>>: Concluinte <<NOME>>"
        prs.save(caminho_modelo)

        # 2. DataFrame de aptos com 2 pessoas
        df_aptos = pd.DataFrame([
            {"Nome": "Alice Silva", "Email": "alice@anm.gov.br"},
            {"Nome": "Bruno Souza", "Email": "bruno@anm.gov.br"},
        ])

        config = {
            "NOME_DO_CURSO": "Segurança de Barragens",
            "CARGA_HORARIA": "20",
        }

        saida_ppt_junto = self.temp_dir / "saida" / "certificados_juntos_ppt" / "todos.pptx"
        res = gerar_powerpoint_consolidado(
            df_aptos=df_aptos,
            modelo_powerpoint=caminho_modelo,
            caminho_ppt_junto=saida_ppt_junto,
            config=config,
        )

        self.assertTrue(res.exists())
        self.assertGreater(res.stat().st_size, 0)

        # 3. Valida a apresentação consolidada gerada
        prs_resultado = Presentation(saida_ppt_junto)
        # 2 participantes x 2 slides = 4 slides
        self.assertEqual(len(prs_resultado.slides), 4)

        # Slide 1: Alice Frente
        texto_s1 = prs_resultado.slides[0].shapes[0].text_frame.text
        self.assertIn("Alice Silva", texto_s1)
        self.assertIn("Segurança de Barragens", texto_s1)

        # Slide 2: Alice Verso
        texto_s2 = prs_resultado.slides[1].shapes[0].text_frame.text
        self.assertIn("Alice Silva", texto_s2)

        # Slide 3: Bruno Frente
        texto_s3 = prs_resultado.slides[2].shapes[0].text_frame.text
        self.assertIn("Bruno Souza", texto_s3)
        self.assertIn("Segurança de Barragens", texto_s3)

        # Slide 4: Bruno Verso
        texto_s4 = prs_resultado.slides[3].shapes[0].text_frame.text
        self.assertIn("Bruno Souza", texto_s4)

    def test_gerar_todos_certificados_e2e_sem_ppt_individual(self):
        from pptx import Presentation
        from pptx.util import Inches
        from core.certificados import gerar_todos_certificados

        # Cria modelo com 1 slide
        caminho_modelo = self.temp_dir / "modelo_e2e.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tx_box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        tx_box.text_frame.text = "Certificado de <<NOME>> - <<CURSO>>"
        prs.save(caminho_modelo)

        df_aptos = pd.DataFrame([
            {"Nome": "Carla Dias", "Email": "carla@anm.gov.br"},
            {"Nome": "Daniel Lima", "Email": "daniel@anm.gov.br"},
        ])

        pasta_pdf = self.temp_dir / "saida" / "certificados_pdf"
        pasta_logs = self.temp_dir / "saida" / "logs"
        pasta_ppt = self.temp_dir / "saida" / "certificados_ppt"
        saida_ppt_junto = self.temp_dir / "saida" / "certificados_juntos_ppt" / "todos.pptx"

        config = {"NOME_DO_CURSO": "Fiscalização de Minas"}

        df_res = gerar_todos_certificados(
            df_aptos=df_aptos,
            modelo_powerpoint=caminho_modelo,
            pasta_ppt=pasta_ppt,
            pasta_pdf=pasta_pdf,
            pasta_logs=pasta_logs,
            config=config,
            caminho_ppt_junto=saida_ppt_junto,
            salvar_ppt_individual=False,
        )

        self.assertEqual(len(df_res), 2)

        # 1. Verifica que os PDFs individuais foram gerados com o prefixo compacto CERT_
        self.assertTrue((pasta_pdf / "CERT_CARLA_DIAS.pdf").exists())
        self.assertTrue((pasta_pdf / "CERT_DANIEL_LIMA.pdf").exists())

        # 2. Verifica que NÃO foram criados arquivos PPT individuais
        if pasta_ppt.exists():
            ppts_individuais = list(pasta_ppt.glob("*.pptx"))
            self.assertEqual(len(ppts_individuais), 0)

        # 3. Verifica que o PowerPoint consolidado foi gerado com os 2 participantes
        self.assertTrue(saida_ppt_junto.exists())
        prs_resultado = Presentation(saida_ppt_junto)
        self.assertEqual(len(prs_resultado.slides), 2)
        self.assertIn("Carla Dias", prs_resultado.slides[0].shapes[0].text_frame.text)
        self.assertIn("Daniel Lima", prs_resultado.slides[1].shapes[0].text_frame.text)

    def test_import_core_emails_e_simbolos(self):
        import core.emails as core_emails
        self.assertTrue(hasattr(core_emails, "enviar_email_teste"))
        self.assertTrue(callable(core_emails.enviar_email_teste))
        self.assertTrue(hasattr(core_emails, "enviar_todos_emails"))
        self.assertTrue(callable(core_emails.enviar_todos_emails))
        self.assertTrue(hasattr(core_emails, "localizar_certificado_pdf"))
        self.assertTrue(callable(core_emails.localizar_certificado_pdf))

    def test_reduzir_nome_curso_para_arquivo(self):
        from core.caminhos import reduzir_nome_curso_para_arquivo
        # Remove preposições e respeita o tamanho máximo
        nome_longo = "Hidrologia Aplicada à Segurança de Barragens e Pilhas de Mineração"
        res = reduzir_nome_curso_para_arquivo(nome_longo, max_chars=30)
        self.assertLessEqual(len(res), 30)
        self.assertIn("Hidrologia", res)
        self.assertIn("Seguranca", res)
        self.assertNotIn("de", res.split("_"))

    def test_obter_nome_arquivo_junto_evita_estouro(self):
        from core.caminhos import obter_nome_arquivo_junto
        # Simula pasta com 140 caracteres
        pasta_simulada = Path("C:\\" + "a" * 137)
        nome_longo = "Hidrologia Aplicada à Segurança de Barragens e Pilhas de Mineração"
        nome_arq = obter_nome_arquivo_junto(nome_longo, pasta_simulada, ".pptm", max_caminho_total=215)
        caminho_total = str(pasta_simulada / nome_arq)
        self.assertLessEqual(len(caminho_total), 215)
        self.assertTrue(nome_arq.startswith("cert_"))
        self.assertTrue(nome_arq.endswith("_todos_juntos.pptm"))

    def test_localizar_certificado_pdf_padrao_cert(self):
        from core.emails import localizar_certificado_pdf
        pasta_pdf = self.temp_dir / "teste_localizar"
        pasta_pdf.mkdir()

        (pasta_pdf / "CERT_MARCOS_SOUZA.pdf").write_text("pdf novo")
        res_novo = localizar_certificado_pdf(pasta_pdf, "Marcos Souza")
        self.assertEqual(res_novo.name, "CERT_MARCOS_SOUZA.pdf")

        # Não faz mais fallback para prefixo legado CERTIFICADO_
        (pasta_pdf / "CERTIFICADO_BEATRIZ_LIMA.pdf").write_text("pdf legado")
        res_sem_legado = localizar_certificado_pdf(pasta_pdf, "Beatriz Lima")
        self.assertEqual(res_sem_legado.name, "CERT_BEATRIZ_LIMA.pdf")


    def test_formatar_valor_configuracao(self):
        from core.presenca import formatar_valor_configuracao

        config = {
            "NOME_DO_CURSO": "Segurança de Barragens",
            "DATA_INICIO": "17/08/2026",
            "DATA_FIM": "",
        }

        # Carga horária
        self.assertEqual(formatar_valor_configuracao("CARGA_HORARIA", 20, config), "20 horas")
        self.assertEqual(formatar_valor_configuracao("CARGA_HORARIA", 1, config), "1 hora")
        self.assertEqual(formatar_valor_configuracao("CARGA_HORARIA", "16,5", config), "16.5 horas")

        # Percentuais
        self.assertEqual(formatar_valor_configuracao("PERCENTUAL_MINIMO_CARGA", 0.75, config), "75%")
        self.assertEqual(formatar_valor_configuracao("PERCENTUAL_MINIMO_ENCONTROS", "75%", config), "75%")
        self.assertEqual(formatar_valor_configuracao("PERCENTUAL_MINIMO_CARGA", 0.8, config), "80%")

        # Tempo de permanência
        self.assertEqual(formatar_valor_configuracao("TEMPO_MINIMO_PRESENCA_MINUTOS", 30, config), "30 minutos")
        self.assertEqual(formatar_valor_configuracao("TEMPO_MINIMO_PRESENCA_MINUTOS", 1, config), "1 minuto")

        # Data de fim vazia (curso de 1 dia)
        self.assertIn("Curso de 1 dia", formatar_valor_configuracao("DATA_FIM", "", config))

        # Assunto do email com substituição de {CURSO}
        self.assertEqual(
            formatar_valor_configuracao("ASSUNTO_EMAIL", "Certificado - Curso {CURSO}", config),
            "Certificado - Curso Segurança de Barragens"
        )

    def test_criar_aba_informacoes_curso_estrutura(self):
        from core.presenca import criar_aba_informacoes_curso

        config = {
            "NOME_DO_CURSO": "Ambientação ANM",
            "CARGA_HORARIA": 24,
            "DATA_INICIO": "01/09/2026",
            "DATA_FIM": "05/09/2026",
            "LOCAL_EMISSAO": "Brasília — DF",
            "DATA_EMISSAO": "05/09/2026",
            "PERCENTUAL_MINIMO_CARGA": 0.75,
            "PERCENTUAL_MINIMO_ENCONTROS": 0.75,
            "TEMPO_MINIMO_PRESENCA_MINUTOS": 45,
        }

        df_info = criar_aba_informacoes_curso(config)

        # 3 colunas amigáveis: Item, Configuração, Observação
        self.assertEqual(list(df_info.columns), ["Item", "Configuração", "Observação"])
        self.assertEqual(len(df_info), 11)

        # Todas as observações devem estar preenchidas com explicações
        for obs in df_info["Observação"]:
            self.assertTrue(len(obs) > 10)

        # Valores e itens devem estar devidamente formatados e amigáveis (sem parênteses com tags)
        for item in df_info["Item"]:
            self.assertNotIn("(", item)
            self.assertNotIn(")", item)
            self.assertNotIn("EMAIL", item.upper())

        mapa = dict(zip(df_info["Item"], df_info["Configuração"]))
        self.assertEqual(mapa["Carga Horária"], "24 horas")
        self.assertEqual(mapa["Tempo Mínimo de Permanência na Reunião"], "45 minutos")
        self.assertIn(mapa["Percentual Mínimo de Carga Horária"], (0.75, "75%"))

    def test_largura_dinamica_e_porcentagem_nativa_excel(self):
        import openpyxl
        from core.presenca import criar_aba_informacoes_curso, formatar_workbook

        config = {
            "NOME_DO_CURSO": "Curso com Nome Extremamente Longo para Teste de Largura da Coluna de Configuração no Excel",
            "CARGA_HORARIA": 40,
            "PERCENTUAL_MINIMO_CARGA": 0.75,
            "PERCENTUAL_MINIMO_ENCONTROS": "75%",
            "TEMPO_MINIMO_PRESENCA_MINUTOS": 30,
        }

        df_info = criar_aba_informacoes_curso(config)
        saida_teste = self.temp_dir / "teste_largura.xlsx"

        with pd.ExcelWriter(saida_teste, engine="openpyxl") as writer:
            df_info.to_excel(writer, sheet_name="Informações do Curso", index=False)
            formatar_workbook(writer.book)

        wb = openpyxl.load_workbook(saida_teste)
        ws = wb["Informações do Curso"]

        # 1. Verifica se a largura da coluna B adaptou ao nome longo do curso (muito maior que 35)
        largura_b = ws.column_dimensions["B"].width
        self.assertGreater(largura_b, 70)

        # 2. Verifica se as células de porcentagem foram gravadas como número float com formato nativo 0%
        # evitando o erro de "número armazenado como texto"
        for row in range(2, ws.max_row + 1):
            item = str(ws.cell(row=row, column=1).value or "")
            if "Percentual" in item:
                cel_conf = ws.cell(row=row, column=2)
                self.assertIsInstance(cel_conf.value, float)
                self.assertEqual(cel_conf.value, 0.75)
                self.assertIn("%", cel_conf.number_format)
        # 3. Verifica se o nome do curso e demais configurações estão centralizados
        for row in range(2, ws.max_row + 1):
            cel_conf = ws.cell(row=row, column=2)
            self.assertEqual(cel_conf.alignment.horizontal, "center")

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

    def test_construcao_e_calculos_das_tres_novas_abas(self):
        # 1. Base consolidada
        relatorio = pd.DataFrame({
            "Nome": ["ALICE SILVA", "BRUNO SOUZA", "CARLOS PEREIRA", "DANIEL LIMA"],
            "Email": ["alice@anm.gov.br", "bruno@anm.gov.br", "carlos@anm.gov.br", "daniel@anm.gov.br"],
            "Presenças": [2, 1, 1, 0],
            "Apto por CH": ["APTO", "NÃO APTO", "NÃO APTO", "NÃO APTO"],
        })

        # Encontro 1
        res_e1 = pd.DataFrame({
            "Nome": ["ALICE SILVA", "BRUNO SOUZA", "CARLOS PEREIRA", "DANIEL LIMA"],
            "Compareceu": ["Presente", "Presente", "Ausente", "Ausente"],
            "Duração da Reunião": ["04:00:00", "04:00:00", "00:00:00", "00:00:00"],
        })
        int_e1 = pd.DataFrame({
            "Nome": ["ALICE SILVA", "BRUNO SOUZA"],
            "Email": ["alice@anm.gov.br", "bruno@anm.gov.br"],
            "camera_qtd": [1, 0],
            "camera_ligou": [1, 0],
            "microfone_qtd": [2, 0],
            "microfone_ligou": [1, 0],
            "maos_qtd": [1, 0],
            "reacoes_qtd": [4, 0],
        })
        resumo_e1 = {
            "data": "14/09/2026",
            "duracao_str": "4h 2m 32s",
            "duracao_segundos": 14552,
            "tempo_medio_str": "3h 0m 0s",
            "tempo_medio_segundos": 10800,
        }

        # Encontro 2
        res_e2 = pd.DataFrame({
            "Nome": ["ALICE SILVA", "BRUNO SOUZA", "CARLOS PEREIRA", "DANIEL LIMA"],
            "Compareceu": ["Presente", "Ausente", "Presente", "Ausente"],
            "Duração da Reunião": ["04:00:00", "00:00:00", "04:00:00", "00:00:00"],
        })
        int_e2 = pd.DataFrame({
            "Nome": ["ALICE SILVA", "CARLOS PEREIRA"],
            "Email": ["alice@anm.gov.br", "carlos@anm.gov.br"],
            "camera_qtd": [1, 1],
            "camera_ligou": [1, 1],
            "microfone_qtd": [1, 0],
            "microfone_ligou": [1, 0],
            "maos_qtd": [2, 0],
            "reacoes_qtd": [3, 1],
        })
        resumo_e2 = {
            "data": "15/09/2026",
            "duracao_str": "4h 2m 32s",
            "duracao_segundos": 14552,
            "tempo_medio_str": "3h 0m 0s",
            "tempo_medio_segundos": 10800,
        }

        lista_int = [int_e1, int_e2]
        lista_res = [res_e1, res_e2]
        lista_resumos = [resumo_e1, resumo_e2]

        # Geração da Aba 1 (Interações por participante)
        df_aba1 = criar_aba_interacoes_participante(relatorio, lista_int, lista_res)
        self.assertEqual(
            list(df_aba1.columns),
            [
                "Participante",
                "Qtd Presenças",
                "Câmera",
                "% Câmera",
                "Microfone",
                "% Microfone",
                "Mãos levantadas",
                "Total Reações",
            ]
        )
        # Alice: 2 presenças, ligou câmera nos 2 (100%), ligou mic nos 2 (100%), 3 mãos, 7 reações
        alice_aba1 = df_aba1[df_aba1["Participante"] == "ALICE SILVA"].iloc[0]
        self.assertEqual(alice_aba1["Qtd Presenças"], 2)
        self.assertEqual(alice_aba1["Câmera"], 2)
        self.assertEqual(alice_aba1["% Câmera"], 1.0)
        self.assertEqual(alice_aba1["Microfone"], 2)
        self.assertEqual(alice_aba1["% Microfone"], 1.0)
        self.assertEqual(alice_aba1["Mãos levantadas"], 3)
        self.assertEqual(alice_aba1["Total Reações"], 7)

        # Daniel: 0 presenças -> cobertura 0.0 sem ZeroDivisionError
        daniel_aba1 = df_aba1[df_aba1["Participante"] == "DANIEL LIMA"].iloc[0]
        self.assertEqual(daniel_aba1["Qtd Presenças"], 0)
        self.assertEqual(daniel_aba1["Câmera"], 0)
        self.assertEqual(daniel_aba1["% Câmera"], 0.0)

        # Geração da Aba 2 (Interações por encontro)
        df_aba2 = criar_aba_interacoes_encontro(4, lista_resumos, lista_int, lista_res)
        self.assertEqual(
            list(df_aba2.columns),
            ["ID", "Data", "CH Realizada", "Tempo Médio", "Presentes", "Ligou a câmera", "Ligou o microfone", "Levantou a mão", "Reações"]
        )
        self.assertEqual(len(df_aba2), 2)
        e1 = df_aba2.iloc[0]
        self.assertEqual(e1["ID"], 1)
        self.assertEqual(e1["Data"], "14/09/2026")
        self.assertEqual(e1["CH Realizada"], "04:02:32")
        self.assertEqual(e1["Tempo Médio"], "03:00:00")
        self.assertEqual(e1["Presentes"], "2 de 4")
        self.assertEqual(e1["Ligou a câmera"], "1 de 2")
        self.assertEqual(e1["Ligou o microfone"], "1 de 2")
        self.assertEqual(e1["Levantou a mão"], 1)
        self.assertEqual(e1["Reações"], 4)

        # Geração da Aba 3 (Indicadores)
        df_aba3 = criar_aba_indicadores(4, relatorio, df_aba1, df_aba2, lista_resumos, lista_res)
        self.assertEqual(list(df_aba3.columns), ["Indicador", "Resultado"])
        mapa_ind = dict(zip(df_aba3["Indicador"], df_aba3["Resultado"]))
        self.assertEqual(mapa_ind["Convidados a participar"], 4)
        self.assertEqual(mapa_ind["Participantes totais"], 3)  # Alice, Bruno, Carlos
        self.assertEqual(mapa_ind["Participantes certificados"], 1)  # Alice
        self.assertEqual(mapa_ind["Carga horária realizada"], "08:05:04")
        self.assertEqual(mapa_ind["Tempo médio de participação"], "06:00:00")
        self.assertEqual(mapa_ind["Taxa de certificação"], 1 / 4)
        self.assertEqual(mapa_ind["Participações com Câmera"], 2 / 3)  # Alice e Carlos
        self.assertEqual(mapa_ind["Participações com Microfone"], 1 / 3)  # Alice
        self.assertEqual(mapa_ind["Total de reações"], 8)
        self.assertEqual(mapa_ind["Total de mãos levantadas"], 3)

    def test_exportacao_e_formatacao_estilos_openpyxl(self):
        import openpyxl
        relatorio = pd.DataFrame({
            "Nome": ["ALICE SILVA"],
            "Presenças": [1],
            "Apto por CH": ["APTO"],
        })
        df_aba1 = pd.DataFrame({
            "Participante": ["ALICE SILVA"],
            "Qtd Presenças": [1],
            "Câmera": [1],
            "% Câmera": [1.0],
            "Microfone": [1],
            "% Microfone": [1.0],
            "Mãos levantadas": [2],
            "Total Reações": [5],
        })
        df_aba2 = pd.DataFrame({
            "ID": [1],
            "Data": ["14/09/2026"],
            "Carga horária": ["04:00:00"],
            "Presentes": ["1 de 1"],
            "Ligou a câmera": ["1 de 1"],
            "Ligou o microfone": ["1 de 1"],
            "Levantou a mão": [2],
            "Reações": [5],
        })
        df_aba3 = pd.DataFrame([
            {"Indicador": "Convidados a participar", "Resultado": 1},
            {"Indicador": "Taxa de certificação", "Resultado": 1.0},
        ])

        saida = self.temp_dir / "teste_formatacao_completa.xlsx"
        exportar_excel(
            relatorio=relatorio,
            caminho_saida=saida,
            df_interacoes_participante=df_aba1,
            df_interacoes_encontro=df_aba2,
            df_indicadores=df_aba3,
        )

        wb = openpyxl.load_workbook(saida)
        self.assertIn("Interações por participante", wb.sheetnames)
        self.assertIn("Interações por encontro", wb.sheetnames)
        self.assertIn("Indicadores", wb.sheetnames)

        # Valida formatação de porcentagem na Aba 1
        ws1 = wb["Interações por participante"]
        cel_cob_cam = ws1.cell(row=2, column=4)
        self.assertIn("%", cel_cob_cam.number_format)
        self.assertEqual(cel_cob_cam.value, "=IF(B2>0, C2/B2, 0)")

        # Valida formatação de porcentagem na Aba 3
        ws3 = wb["Indicadores"]
        cel_taxa = ws3.cell(row=3, column=2)
        self.assertIn("%", cel_taxa.number_format)
        self.assertEqual(cel_taxa.value, 1.0)

    def test_criar_aba_custos_e_formatacao(self):
        """Testa geração da aba Custos e sua formatação no Excel."""
        import openpyxl

        relatorio = pd.DataFrame({
            "Nome": ["Alice", "Bruno", "Carlos", "Diana", "Eduardo"],
            "Presenças": [2, 1, 0, 2, 1],
            "Apto por CH": ["APTO", "APTO", "NÃO APTO", "APTO", "NÃO APTO"],
        })
        lista_resumos = [
            {"duracao_segundos": 7200, "tempo_medio_segundos": 3600},  # 2 horas duracao, 1 hora tempo medio
            {"duracao_segundos": 7200, "tempo_medio_segundos": 3600},  # 2 horas -> total 4h duracao, 2h tempo medio
        ]
        lista_resultados = [
            pd.DataFrame({"Nome": ["Alice", "Bruno"]}),
            pd.DataFrame({"Nome": ["Alice", "Diana"]}),
        ]
        config = {
            "CUSTO_TOTAL_EM_REAIS": 4000.0,
            "CARGA_HORARIA": 10.0,
        }

        df_custos = criar_aba_custos(
            total_convidados=5,
            relatorio=relatorio,
            quantidade_encontros=2,
            carga_horaria_horas=10.0,
            lista_resumos=lista_resumos,
            lista_resultados_encontros=lista_resultados,
            config=config,
        )

        self.assertEqual(len(df_custos), 15)
        mapa = dict(zip(df_custos["Item"], df_custos["Valor"]))
        self.assertEqual(mapa["Convidados a participar"], 5)
        self.assertEqual(mapa["Participantes totais"], 4)  # Alice, Bruno, Diana, Eduardo
        self.assertEqual(mapa["Participantes certificados"], 3)  # Alice, Bruno, Diana
        self.assertEqual(mapa["Custo total"], 4000.0)
        self.assertEqual(mapa["Quantidade de encontros"], 2)
        self.assertEqual(mapa["Carga horária"], "10:00:00")
        self.assertEqual(mapa["Carga horária realizada"], "04:00:00")
        self.assertEqual(mapa["Tempo médio de participação realizado"], "02:00:00")
        self.assertEqual(mapa["Custo por convidado"], 800.0)
        self.assertEqual(mapa["Custo por participante"], 1000.0)
        self.assertAlmostEqual(mapa["Custo por certificado"], 4000.0 / 3)
        self.assertEqual(mapa["Custo por encontro"], 2000.0)
        self.assertEqual(mapa["Custo por hora prevista"], 400.0)  # 4000 / 10h previstas
        self.assertEqual(mapa["Custo por hora realizada"], 1000.0)  # 4000 / 4h realizadas
        self.assertEqual(mapa["Custo por hora de participação média"], 2000.0)  # 4000 / 2h tempo medio

        # Valida exportação e openpyxl
        saida = self.temp_dir / "teste_aba_custos.xlsx"
        exportar_excel(
            relatorio=relatorio,
            caminho_saida=saida,
            df_custos=df_custos,
        )

        wb = openpyxl.load_workbook(saida)
        self.assertIn("Custos", wb.sheetnames)
        ws = wb["Custos"]
        self.assertGreaterEqual(ws.column_dimensions["A"].width, 36)
        self.assertEqual(ws.column_dimensions["B"].width, 24)

        # Checa células de custo com formatação de moeda R$ #,##0.00
        for r in range(2, ws.max_row + 1):
            item = str(ws.cell(row=r, column=1).value)
            cel = ws.cell(row=r, column=2)
            if "Custo" in item:
                self.assertIn("R$", cel.number_format)
                if item == "Custo total":
                    self.assertIsInstance(cel.value, (int, float))
                else:
                    self.assertTrue(str(cel.value).startswith("=IF("))

    def test_config_ignorar_emails_e_migracao_schema(self):
        """Testa normalização de ignorar_emails e migração encadeada de schema_version."""
        raw_v1 = {
            "schema_version": 1,
            "nome_do_curso": "Curso Teste",
            "carga_horaria": 20,
            "data_inicio": "01/08/2026",
            "data_fim": "05/08/2026",
            "data_emissao": "05/08/2026",
            "ignorar_emails": [
                "Organizador Um <organizador1@exemplo.gov.br>",
                "organizador2@exemplo.gov.br",
                "ORGANIZADOR1@EXEMPLO.GOV.BR",
            ],
            "corpo_email": "Corpo teste",
        }
        cfg = validar_curso_config(raw_v1)
        self.assertEqual(
            cfg["IGNORAR_EMAILS"],
            ["organizador1@exemplo.gov.br", "organizador2@exemplo.gov.br"],
        )

        # Testa motor de migração em cadeia v1 -> v2 -> v3
        registro_teste = {
            1: lambda d: {**d, "modalidade": "Online"},
            2: lambda d: {**d, "codigo_sigepe": "ANM-01"},
        }
        migrado, flag = migrar_curso_dict(raw_v1, versao_alvo=3, registro_migracoes=registro_teste)
        self.assertTrue(flag)
        self.assertEqual(migrado["schema_version"], 3)
        self.assertEqual(migrado["modalidade"], "Online")
        self.assertEqual(migrado["codigo_sigepe"], "ANM-01")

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

    def test_gerar_relatorio_com_emails_ignorados(self):
        """Testa se gerar_relatorio exclui integralmente os e-mails ignorados de todas as abas."""
        from core.presenca import gerar_relatorio
        import openpyxl

        # 1. Servidores
        caminho_servidores = self.temp_dir / "servidores_ign.xlsx"
        df_serv = pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "ORGANIZADOR UM", "BRUNO SOUZA"],
            "UORG": ["SGP", "DIR", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "organizador1@exemplo.gov.br", "bruno@anm.gov.br"],
        })
        df_serv.to_excel(caminho_servidores, index=False)

        # 2. Convocados
        caminho_conv = self.temp_dir / "convocados_ign.csv"
        caminho_conv.write_text(
            "Relatório de Convocados\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "ORGANIZADOR UM <organizador1@exemplo.gov.br>\n"
            "BRUNO SOUZA <bruno@anm.gov.br>\n",
            encoding="utf-8"
        )

        # 3. Presença Teams
        caminho_pres = self.temp_dir / "presenca_ign.csv"
        caminho_pres.write_text(
            "1. Resumo da Reunião\n"
            "Total de participantes\t3\n"
            "Hora de início\t9/14/26,8:01:54 AM\n"
            "Duração da reunião\t2h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\tPapel\tCompromisso: Câmera Ligada\tCompromisso: Desativar Mudo\tCompromisso: Levantar as mãos\tEnvolvimento: Reação - Aplauso\n"
            "ALICE SILVA\talice@anm.gov.br\t2h 0m 0s\tParticipante\t1\t1\t1\t1\n"
            "ORGANIZADOR UM\torganizador1@exemplo.gov.br\t2h 0m 0s\tParticipante\t1\t1\t1\t1\n"
            "BRUNO SOUZA\tbruno@anm.gov.br\t2h 0m 0s\tParticipante\t0\t0\t0\t0\n"
            "3. Atividades em Reunião\n",
            encoding="utf-8"
        )

        caminho_saida = self.temp_dir / "Relatorio_Ignorados.xlsx"
        config = {
            "NOME_DO_CURSO": "Curso Teste Ignorados",
            "CARGA_HORARIA": 2.0,
            "CUSTO_TOTAL_EM_REAIS": 1000.0,
            "DATA_INICIO": "14/09/2026",
            "DATA_FIM": "14/09/2026",
            "DATA_EMISSAO": "14/09/2026",
            "PERCENTUAL_MINIMO_CARGA": 0.75,
            "PERCENTUAL_MINIMO_ENCONTROS": 0.75,
            "TEMPO_MINIMO_PRESENCA_MINUTOS": 30,
            "IGNORAR_EMAILS": ["organizador1@exemplo.gov.br"],
        }

        df_rel = gerar_relatorio(
            caminho_servidores=caminho_servidores,
            caminho_convocados=caminho_conv,
            arquivos_presenca=[caminho_pres],
            caminho_saida_excel=caminho_saida,
            carga_horaria_horas=2.0,
            tempo_comparecimento_minutos=30,
            config=config,
        )

        # Organizador Um não deve constar no relatório principal
        self.assertEqual(len(df_rel), 2)
        self.assertNotIn("ORGANIZADOR UM", list(df_rel["Nome"]))

        # Verifica as abas do Excel
        wb = openpyxl.load_workbook(caminho_saida)
        for sname in ["Certificação", "Presenças", "Interações por participante"]:
            ws = wb[sname]
            nomes_na_aba = [str(ws.cell(row=r, column=1).value) for r in range(2, ws.max_row + 1)]
            self.assertNotIn("ORGANIZADOR UM", nomes_na_aba)

        # Aba Custos: total_convidados deve ser 2 e não 3
        ws_custos = wb["Custos"]
        mapa_c = {str(ws_custos.cell(row=r, column=1).value): ws_custos.cell(row=r, column=2).value for r in range(2, ws_custos.max_row + 1)}
        self.assertEqual(mapa_c["Convidados a participar"], "=Indicadores!B2")
        self.assertEqual(wb["Indicadores"]["B2"].value, "=MAX(0, COUNTA('Certificação'!A:A) - 1)")
        self.assertEqual(mapa_c["Custo por convidado"], "=IF(B2>0, B5/B2, 0)")

    def test_formatar_aba_presencas_mesclagem_titulos(self):
        """Testa mesclagem de títulos 'Encontro n' e 'Comparecimento n' com ID e data na aba Presenças."""
        import openpyxl
        from core.presenca import formatar_aba_presencas, criar_estilos

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Presenças"
        ws.append(["Nome", "Encontro 1", "Comparecimento 1", "Encontro 2", "Comparecimento 2"])
        ws.append(["Alice Silva", "04:00:00", "Presente", "04:00:00", "Presente"])
        ws.append(["Carlos Pereira", "00:00:00", "Ausente", "04:00:00", "Presente"])

        estilos = criar_estilos()
        datas = ["14/09/2026", "15/09/2026"]
        formatar_aba_presencas(ws, wb, estilos, datas_encontros=datas)

        # Valida faixas mescladas
        merged = {str(r) for r in ws.merged_cells.ranges}
        self.assertIn("B1:C1", merged)
        self.assertIn("D1:E1", merged)

        # Valida novos títulos unificados com ID e data
        self.assertEqual(ws["B1"].value, "Encontro 1 — 14/09/2026")
        self.assertIsNone(ws["C1"].value)
        self.assertEqual(ws["D1"].value, "Encontro 2 — 15/09/2026")
        self.assertIsNone(ws["E1"].value)

        # Valida alinhamento e formatação de 'Ausente'
        self.assertEqual(ws["B2"].alignment.horizontal, "center")
        self.assertEqual(ws["C2"].alignment.horizontal, "center")
        self.assertTrue(ws["B3"].font.bold)
        self.assertTrue(ws["C3"].font.bold)
        self.assertFalse(ws["B2"].font.bold)

        # Valida largura das colunas calculada com base no título mesclado
        self.assertEqual(ws.column_dimensions["B"].width + ws.column_dimensions["C"].width, 26)
        self.assertEqual(ws.column_dimensions["B"].width, 13)
        self.assertEqual(ws.column_dimensions["C"].width, 13)
        self.assertEqual(ws.column_dimensions["A"].width, 17)


    def test_formulas_dinamicas_indicadores_e_custos(self):
        """Testa a injeção correta de fórmulas dinâmicas do Excel nas abas Indicadores e Custos."""
        import openpyxl
        from core.presenca import (
            criar_aba_indicadores,
            criar_aba_custos,
            exportar_excel,
        )

        relatorio = pd.DataFrame({
            "Nome": ["Alice Silva", "Bruno Santos", "Carlos Souza"],
            "Presenças": [2, 1, 0],
            "Apto por CH": ["APTO", "APTO", "NÃO APTO"],
        })
        df_part = pd.DataFrame({
            "Participante": ["Alice Silva", "Bruno Santos", "Carlos Souza"],
            "Qtd Presenças": [2, 1, 0],
            "Câmera": [2, 0, 0],
            "Microfone": [1, 1, 0],
            "Total Reações": [5, 2, 0],
            "Mãos levantadas": [1, 2, 0],
        })
        df_enc = pd.DataFrame({
            "ID": [1, 2],
            "Data": ["14/09/2026", "15/09/2026"],
            "CH Realizada": ["04:00:00", "04:00:00"],
            "Tempo Médio": ["03:00:00", "03:00:00"],
        })
        lista_resumos = [
            {"duracao_segundos": 14400, "tempo_medio_segundos": 10800},
            {"duracao_segundos": 14400, "tempo_medio_segundos": 10800},
        ]
        lista_res = [
            pd.DataFrame({"Nome": ["Alice Silva", "Bruno Santos"]}),
            pd.DataFrame({"Nome": ["Alice Silva", "Bruno Santos"]}),
        ]
        df_ind = criar_aba_indicadores(3, relatorio, df_part, df_enc, lista_resumos, lista_res)
        df_custos = criar_aba_custos(
            total_convidados=3,
            relatorio=relatorio,
            quantidade_encontros=2,
            carga_horaria_horas=10.0,
            lista_resumos=lista_resumos,
            lista_resultados_encontros=lista_res,
            config={"CUSTO_TOTAL_EM_REAIS": 3000.0},
        )

        saida = self.temp_dir / "teste_formulas_dinamicas.xlsx"
        exportar_excel(
            relatorio=relatorio,
            caminho_saida=saida,
            df_interacoes_participante=df_part,
            df_interacoes_encontro=df_enc,
            df_indicadores=df_ind,
            df_custos=df_custos,
        )

        wb = openpyxl.load_workbook(saida)
        ws_ind = wb["Indicadores"]
        mapa_ind = {str(ws_ind.cell(row=r, column=1).value): ws_ind.cell(row=r, column=2).value for r in range(2, ws_ind.max_row + 1)}

        # Fórmulas na aba Indicadores
        self.assertEqual(mapa_ind["Convidados a participar"], "=MAX(0, COUNTA('Certificação'!A:A) - 1)")
        self.assertEqual(mapa_ind["Participantes totais"], '=COUNTIF(\'Certificação\'!B:B, ">=1")')
        self.assertEqual(mapa_ind["Participantes certificados"], '=COUNTIF(\'Certificação\'!C:C, "APTO")')
        self.assertEqual(mapa_ind["Carga horária realizada"], "08:00:00")
        self.assertEqual(mapa_ind["Tempo médio de participação"], "06:00:00")
        self.assertEqual(mapa_ind["Taxa de certificação"], "=IF(B2>0, B4/B2, 0)")
        self.assertEqual(mapa_ind["Participações com Câmera"], '=IF(B3>0, COUNTIF(\'Interações por participante\'!C:C, ">=1")/B3, 0)')
        self.assertEqual(mapa_ind["Participações com Microfone"], '=IF(B3>0, COUNTIF(\'Interações por participante\'!D:D, ">=1")/B3, 0)')
        self.assertEqual(mapa_ind["Total de reações"], "=SUM('Interações por participante'!E:E)")
        self.assertEqual(mapa_ind["Total de mãos levantadas"], "=SUM('Interações por participante'!F:F)")

        # Fórmulas na aba Custos
        ws_custos = wb["Custos"]
        mapa_custos = {str(ws_custos.cell(row=r, column=1).value): ws_custos.cell(row=r, column=2).value for r in range(2, ws_custos.max_row + 1)}

        self.assertEqual(mapa_custos["Convidados a participar"], "=Indicadores!B2")
        self.assertEqual(mapa_custos["Participantes totais"], "=Indicadores!B3")
        self.assertEqual(mapa_custos["Participantes certificados"], "=Indicadores!B4")
        self.assertEqual(mapa_custos["Custo total"], 3000.0)
        self.assertEqual(mapa_custos["Quantidade de encontros"], "=MAX(0, COUNTA('Interações por encontro'!A:A) - 1)")
        self.assertEqual(mapa_custos["Carga horária"], "10:00:00")
        self.assertEqual(mapa_custos["Carga horária realizada"], "08:00:00")
        self.assertEqual(mapa_custos["Tempo médio de participação realizado"], "=Indicadores!B6")
        self.assertEqual(mapa_custos["Custo por convidado"], "=IF(B2>0, B5/B2, 0)")
        self.assertEqual(mapa_custos["Custo por participante"], "=IF(B3>0, B5/B3, 0)")
        self.assertEqual(mapa_custos["Custo por certificado"], "=IF(B4>0, B5/B4, 0)")
        self.assertEqual(mapa_custos["Custo por encontro"], "=IF(B6>0, B5/B6, 0)")
        self.assertEqual(mapa_custos["Custo por hora prevista"], "=IF(B7*24>0, B5/(B7*24), 0)")
        self.assertEqual(mapa_custos["Custo por hora realizada"], "=IF(B8*24>0, B5/(B8*24), IF(B7*24>0, B5/(B7*24), 0))")
        self.assertEqual(mapa_custos["Custo por hora de participação média"], "=IF(B9*24>0, B5/(B9*24), 0)")

    def test_parse_time_e_variaveis_horario(self):
        self.assertEqual(parse_time("08:00"), time(8, 0, 0))
        self.assertEqual(parse_time("8:05:30"), time(8, 5, 30))
        self.assertEqual(parse_time("12:00 AM"), time(0, 0, 0))
        self.assertEqual(parse_time("12:30 PM"), time(12, 30, 0))
        self.assertEqual(parse_time("2:15 PM"), time(14, 15, 0))

        with self.assertRaises(ValueError):
            parse_time("25:00")
        with self.assertRaises(ValueError):
            parse_time("08:60")

        cfg_obj = CursoConfig(
            id_curso="c_2026_001",
            nome_do_curso="Curso Horário",
            carga_horaria=8,
            data_inicio="02/08/2026",
            data_emissao="02/08/2026",
            encontros=[
                EncontroConfig(arquivo="dia1.csv", horario_inicio="08:00", horario_fim="12:00"),
                EncontroConfig(arquivo="dia2.csv", horario_inicio="14:00", horario_fim="18:00"),
            ],
        )
        cfg = validar_curso_config(cfg_obj)
        self.assertEqual(len(cfg["ENCONTROS"]), 2)
        self.assertEqual(cfg["ENCONTROS"][0]["horario_inicio"], "08:00")
        self.assertEqual(cfg["ENCONTROS"][1]["horario_fim"], "18:00")

        # Horário de fim anterior ou igual ao início deve falhar
        raw_inv = {
            "nome_do_curso": "Teste",
            "carga_horaria": 4,
            "data_inicio": "02/08/2026",
            "data_emissao": "02/08/2026",
            "encontros": [
                {"arquivo": "dia1.csv", "horario_inicio": "14:00", "horario_fim": "12:00"},
            ],
            "corpo_email": "Olá",
        }
        with self.assertRaises(ConfigValidationError) as ctx:
            validar_curso_config(raw_inv)
        self.assertTrue(any("Horário de fim" in e for e in ctx.exception.errors))

    def test_cursos_repo_globais_autopreenchimento_e_justificativas(self):
        raiz = self.temp_dir / "raiz_app"
        staging = self.temp_dir / "staging_repo"
        staging.mkdir(parents=True)

        # 1. Recursos globais
        arq_serv = staging / "Servidores_ANM_2026.xlsx"
        pd.DataFrame({"NOME SERVIDOR": ["ALICE"], "UORG": ["SGP"]}).to_excel(arq_serv, index=False)
        definir_servidores_global(arq_serv, raiz=raiz)

        from pptx import Presentation
        arq_mod = staging / "Certificado_Modelo.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[0])
        prs.save(arq_mod)
        definir_modelo_global(arq_mod, raiz=raiz)

        status_g = obter_status_recursos_globais(raiz=raiz)
        self.assertTrue(status_g["servidores_disponivel"])
        self.assertEqual(status_g["servidores_nome"], "Servidores_ANM_2026.xlsx")
        self.assertTrue(status_g["modelo_disponivel"])
        self.assertEqual(status_g["modelo_nome"], "Certificado_Modelo.pptx")

        # 2. Cria curso e verifica árvore completa incluindo entrada/convidados e entrada/presencas
        pasta_curso, cfg_ini = criar_curso("Curso de Capacitação ANM", raiz=raiz)
        self.assertEqual(cfg_ini.id_curso, f"c_{datetime.now().year}_001")
        self.assertTrue((pasta_curso / "entrada" / "convidados").is_dir())
        self.assertTrue((pasta_curso / "entrada" / "presencas").is_dir())

        arq_conv = staging / "convidados_oficiais.csv"
        arq_conv.write_text("Relatório\nData\nNome\nALICE <alice@anm.gov.br>\n", encoding="utf-8")
        importar_convidados(pasta_curso, arq_conv)
        self.assertTrue((pasta_curso / "entrada" / "convidados" / "convidados.csv").is_file())
        self.assertFalse((pasta_curso / "entrada" / "convidados.csv").exists())

        csv1 = staging / "encontro_a.csv"
        csv1.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t3h 30m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )
        csv2 = staging / "encontro_b.csv"
        csv2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/12/26, 2:00:00 PM\n"
            "Hora de término\t8/12/26, 6:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 30m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )
        cfg_pos = importar_listas_presenca(pasta_curso, [csv2, csv1])

        # Soma dos tempos médios: 3h30m + 4h30m = 8h; datas 10/08/2026 a 12/08/2026
        self.assertEqual(cfg_pos.carga_horaria, 8)
        self.assertEqual(cfg_pos.data_inicio, "10/08/2026")
        self.assertEqual(cfg_pos.data_fim, "12/08/2026")
        self.assertEqual(cfg_pos.data_emissao, "12/08/2026")
        self.assertEqual(len(cfg_pos.encontros), 2)
        self.assertEqual(cfg_pos.encontros[0].arquivo, "encontro_a.csv")
        self.assertEqual(cfg_pos.encontros[0].horario_inicio, "08:00")
        self.assertEqual(cfg_pos.encontros[0].horario_fim, "12:00")
        self.assertEqual(cfg_pos.encontros[1].arquivo, "encontro_b.csv")
        self.assertEqual(cfg_pos.encontros[1].horario_inicio, "14:00")
        self.assertEqual(cfg_pos.encontros[1].horario_fim, "18:00")

        # 3. Atualiza horário individual e aplica em todos
        cfg_h = atualizar_horario_encontro(pasta_curso, "encontro_a.csv", "08:30", "11:30")
        self.assertEqual(cfg_h.encontros[0].horario_inicio, "08:30")
        self.assertEqual(calcular_tempo_sugerido_encontro(cfg_h, "encontro_a.csv"), 10800)

        cfg_todos = aplicar_horario_para_todos_encontros(pasta_curso, "09:00", "12:00")
        self.assertTrue(all(e.horario_inicio == "09:00" and e.horario_fim == "12:00" for e in cfg_todos.encontros))

        # 4. Justificativas: salvar, listar e remover
        cfg_j = salvar_justificativa(pasta_curso, "ALICE", "alice@anm.gov.br", "encontro_a.csv", 10800, "Atestado")
        self.assertEqual(len(cfg_j.justificativas), 1)
        cfg_rem_enc = remover_lista_presenca(pasta_curso, "encontro_a.csv")
        self.assertEqual(len(cfg_rem_enc.encontros), 1)
        self.assertEqual(len(cfg_rem_enc.justificativas), 0)

        cfg_j2 = salvar_justificativa(pasta_curso, "ALICE", "alice@anm.gov.br", "encontro_b.csv", 14400)
        self.assertEqual(len(cfg_j2.justificativas), 1)
        cfg_sem_j = remover_justificativa(pasta_curso, "ALICE", "alice@anm.gov.br", "encontro_b.csv")
        self.assertEqual(len(cfg_sem_j.justificativas), 0)

        # 5. Listagem, remoção de convidados e exclusão de curso
        cursos = listar_cursos(raiz=raiz)
        self.assertEqual(len(cursos), 1)
        self.assertTrue(cursos[0]["tem_convidados"])
        self.assertEqual(cursos[0]["qtd_presencas"], 1)
        cfg_sem_conv = remover_convidados(pasta_curso)
        self.assertEqual(cfg_sem_conv.convidados_nome_original, "")
        self.assertFalse((pasta_curso / "entrada" / "convidados" / "convidados.csv").exists())
        cursos_apos_rem = listar_cursos(raiz=raiz)
        self.assertFalse(cursos_apos_rem[0]["tem_convidados"])
        excluir_curso(pasta_curso)
        self.assertEqual(len(listar_cursos(raiz=raiz)), 0)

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
        self.assertEqual(resumo["horario_fim"], "12:10")
        self.assertEqual(resumo["tempo_medio_segundos"], 12000)

    def test_horarios_individuais_justificativas_callbacks_e_matriz(self):
        from core.config import obter_configuracao
        from core.validator import validar_estrutura_curso

        raiz = self.temp_dir / "raiz_just"
        staging = self.temp_dir / "staging_just"
        staging.mkdir(parents=True)

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "BRUNO SOUZA"],
            "UORG": ["SGP", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "bruno@anm.gov.br"],
        }).to_excel(arq_serv, index=False)
        definir_servidores_global(arq_serv, raiz=raiz)

        from pptx import Presentation
        arq_mod = staging / "modelo.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[0])
        prs.save(arq_mod)
        definir_modelo_global(arq_mod, raiz=raiz)

        pasta_curso, _ = criar_curso("Curso Horários Variáveis", raiz=raiz)
        arq_conv = staging / "convidados.csv"
        arq_conv.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "BRUNO SOUZA <bruno@anm.gov.br>\n",
            encoding="utf-8",
        )
        importar_convidados(pasta_curso, arq_conv)

        # Encontro 1 (manhã: 08:00 - 12:00), Encontro 2 (tarde: 14:00 - 18:00)
        enc1 = staging / "enc_1.csv"
        enc1.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n"
            "Bruno Souza\tbruno@anm.gov.br\t4h 0m 0s\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de Saída\tDuração\tEmail\tFunção\n"
            "Alice Silva\t8/10/26, 8:00:00 AM\t8/10/26, 12:00:00 PM\t4h 0m 0s\talice@anm.gov.br\tParticipante\n"
            "Bruno Souza\t8/10/26, 8:00:00 AM\t8/10/26, 12:00:00 PM\t4h 0m 0s\tbruno@anm.gov.br\tParticipante\n",
            encoding="utf-16",
        )
        enc2 = staging / "enc_2.csv"
        enc2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/11/26, 2:00:00 PM\n"
            "Hora de término\t8/11/26, 6:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de Saída\tDuração\tEmail\tFunção\n"
            "Alice Silva\t8/11/26, 2:00:00 PM\t8/11/26, 6:00:00 PM\t4h 0m 0s\talice@anm.gov.br\tParticipante\n",
            encoding="utf-16",
        )
        importar_listas_presenca(pasta_curso, [enc1, enc2])

        # Bruno faltou no Encontro 2 -> inicialmente NÃO APTO; após justificativa -> APTO
        salvar_justificativa(
            pasta_curso,
            nome="BRUNO SOUZA",
            email="bruno@anm.gov.br",
            arquivo_encontro="enc_2.csv",
            tempo_abonado_segundos=14400,
            motivo="Missão institucional",
        )

        auditoria = validar_estrutura_curso(pasta_curso)
        config = obter_configuracao(pasta_curso)
        logs = []
        progressos = []

        saida_excel = pasta_curso / "saida" / "relatorio_presencas" / "Relatorio_Just.xlsx"
        df_cert = gerar_relatorio(
            caminho_servidores=auditoria["arquivos"]["servidores"],
            caminho_convocados=auditoria["arquivos"]["convidados"],
            arquivos_presenca=auditoria["arquivos"]["presencas"],
            caminho_saida_excel=saida_excel,
            carga_horaria_horas=config["CARGA_HORARIA"],
            tempo_comparecimento_minutos=config["TEMPO_MINIMO_PRESENCA_MINUTOS"],
            percentual_minimo_carga=config["PERCENTUAL_MINIMO_CARGA"],
            percentual_minimo_encontros=config["PERCENTUAL_MINIMO_ENCONTROS"],
            config=config,
            on_log=lambda nivel, msg: logs.append((nivel, msg)),
            on_progress=lambda a, t, d: progressos.append((a, t, d)),
        )

        self.assertGreater(len(logs), 0)
        self.assertGreater(len(progressos), 0)
        self.assertEqual(progressos[-1][0], progressos[-1][1])

        # Ambos aptos na leitura sem abrir Excel
        df_lido = carregar_relatorio_presenca(saida_excel)
        bruno_lido = df_lido[df_lido["Nome"] == "BRUNO SOUZA"].iloc[0]
        self.assertEqual(bruno_lido["Presenças"], 2)
        self.assertEqual(bruno_lido["Apto por CH"], "APTO")
        self.assertEqual(bruno_lido["Apto em Ambos"], "APTO")

        # Matriz interativa para GUI
        matriz = carregar_matriz_presencas(saida_excel)
        self.assertEqual(len(matriz["titulos_encontros"]), 2)
        bruno_m = next(p for p in matriz["participantes"] if p["nome"] == "BRUNO SOUZA")
        self.assertEqual(bruno_m["encontros"][0]["status"], "Presente")
        self.assertEqual(bruno_m["encontros"][1]["status"], "Justificado")
        self.assertEqual(bruno_m["encontros"][1]["duracao"], "04:00:00")

        # Aba Informações do Curso preserva 11 linhas e indica horários variáveis
        df_info = pd.read_excel(saida_excel, sheet_name="Informações do Curso")
        self.assertEqual(len(df_info), 11)
        mapa_info = dict(zip(df_info["Item"], df_info["Configuração"]))
        self.assertEqual(mapa_info["Horário de Início"], "Variável por encontro")
        self.assertEqual(mapa_info["Horário de Fim"], "Variável por encontro")

    def test_abonar_complementar_carga_em_encontro_com_presenca_parcial(self):
        """Permite abonar tempo adicional em encontro onde o servidor já consta 'Presente' (saída parcial)."""
        df = pd.DataFrame([
            {
                "Nome": "SERVIDORA PARCIAL",
                "Email": "parcial@anm.gov.br",
                "UORG": "SGP",
                "Encontro 1": "01:00:00",
                "Comparecimento 1": "Presente",
                "Presenças": 1,
            }
        ])
        res = aplicar_justificativas(
            df,
            [Path("dia_1.csv")],
            justificativas=[
                {
                    "nome": "SERVIDORA PARCIAL",
                    "email": "parcial@anm.gov.br",
                    "arquivo_encontro": "dia_1.csv",
                    "tempo_abonado_segundos": 14400,
                    "motivo": "Saída antecipada em demanda urgente",
                }
            ],
        )
        self.assertEqual(res.at[0, "Comparecimento 1"], "Justificado")
        self.assertEqual(res.at[0, "Encontro 1"], "4:00:00")
        self.assertEqual(res.at[0, "Presenças"], 1)

        # Mesmo com tempo informado menor que a presença real, preserva a presença registrada
        res_menor = aplicar_justificativas(
            df,
            [Path("dia_1.csv")],
            justificativas=[
                {
                    "nome": "SERVIDORA PARCIAL",
                    "email": "parcial@anm.gov.br",
                    "arquivo_encontro": "dia_1.csv",
                    "tempo_abonado_segundos": 1800,
                }
            ],
        )
        self.assertEqual(res_menor.at[0, "Comparecimento 1"], "Justificado")
        self.assertEqual(res_menor.at[0, "Encontro 1"], "1:00:00")

    def test_ausencia_de_core_ui_e_callbacks_certificados_emails(self):
        import threading
        from unittest.mock import MagicMock, patch
        import core.certificados as cert_mod
        import core.emails as email_mod

        # 1. Garante que core/ui.py foi removido e nenhum módulo core/ o referencia
        self.assertFalse((diretorio_raiz / "core" / "ui.py").exists())
        for py_arq in (diretorio_raiz / "core").rglob("*.py"):
            conteudo = py_arq.read_text(encoding="utf-8")
            self.assertNotIn("core.ui", conteudo)
            self.assertNotIn("seguro_print", conteudo)

        # 2. Testa callbacks e cancelamento em gerar_todos_certificados (mock PowerPoint)
        pasta_pdf = self.temp_dir / "cert_cancel_pdf"
        pasta_logs = self.temp_dir / "cert_cancel_logs"
        modelo = self.temp_dir / "modelo_cancel.pptx"
        modelo.write_text("dummy")

        df_aptos = pd.DataFrame([
            {"Nome": "Ana Silva", "Email": "ana@anm.gov.br"},
            {"Nome": "Bruno Souza", "Email": "bruno@anm.gov.br"},
        ])

        ev_cancel = threading.Event()
        logs_cert = []
        progs_cert = []

        def fake_gerar_pdf(linha, **kwargs):
            out = kwargs["pasta_pdf"] / f"CERT_{nome_seguro_arquivo(linha['Nome'])}.pdf"
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text("pdf")
            ev_cancel.set()  # Cancela logo após o 1º certificado
            return out

        fake_ppt = MagicMock()
        with patch.object(cert_mod.win32, "Dispatch", return_value=fake_ppt), \
             patch.object(cert_mod, "gerar_pdf_pessoa", side_effect=fake_gerar_pdf):
            df_res = cert_mod.gerar_todos_certificados(
                df_aptos=df_aptos,
                modelo_powerpoint=modelo,
                pasta_ppt=None,
                pasta_pdf=pasta_pdf,
                pasta_logs=pasta_logs,
                config={"NOME_DO_CURSO": "Teste"},
                on_log=lambda n, m: logs_cert.append((n, m)),
                on_progress=lambda a, t, d: progs_cert.append((a, t, d)),
                cancel_event=ev_cancel,
            )

        self.assertEqual(len(df_res), 1)
        self.assertTrue(any(n == "aviso" and "cancelada" in m.lower() for n, m in logs_cert))
        fake_ppt.Quit.assert_called_once()

        # 3. Testa callbacks e cancelamento em juntar_certificados_pdf
        writer = PdfWriter()
        writer.add_blank_page(width=100, height=100)
        with open(pasta_pdf / "CERT_EXTRA.pdf", "wb") as f:
            writer.write(f)
        ev_pdf = threading.Event()
        ev_pdf.set()
        with self.assertRaises(InterruptedError):
            cert_mod.juntar_certificados_pdf(
                pasta_pdf,
                self.temp_dir / "saida_cancel" / "junto.pdf",
                cancel_event=ev_pdf,
            )
        self.assertFalse((self.temp_dir / "saida_cancel" / "junto.pdf").exists())

        # 4. Testa callbacks, on_item_status e cancelamento em enviar_todos_emails (mock Outlook)
        pasta_pdf_em = self.temp_dir / "email_cancel_pdf"
        pasta_logs_em = self.temp_dir / "email_cancel_logs"
        pasta_pdf_em.mkdir()
        (pasta_pdf_em / "CERT_ANA_SILVA.pdf").write_text("pdf")
        (pasta_pdf_em / "CERT_BRUNO_SOUZA.pdf").write_text("pdf")

        ev_email = threading.Event()
        itens_status = []
        logs_em = []
        progs_em = []

        def on_item(reg):
            itens_status.append(reg)
            ev_email.set()  # Cancela logo após o 1º envio

        fake_outlook = MagicMock()
        fake_outlook.CreateItem.return_value = MagicMock()
        with patch.object(email_mod, "conectar_outlook", return_value=fake_outlook):
            df_env = email_mod.enviar_todos_emails(
                df_aptos=df_aptos,
                pasta_pdf=pasta_pdf_em,
                pasta_logs=pasta_logs_em,
                config={"NOME_DO_CURSO": "Teste", "CORPO_EMAIL": "Olá {nome}"},
                on_log=lambda n, m: logs_em.append((n, m)),
                on_progress=lambda a, t, d: progs_em.append((a, t, d)),
                on_item_status=on_item,
                cancel_event=ev_email,
                intervalo_segundos=0.0,
            )

        self.assertEqual(len(df_env), 1)
        self.assertEqual(len(itens_status), 1)
        self.assertEqual(itens_status[0]["Status"], "ENVIADO")
        self.assertTrue(any(pasta_logs_em.glob("log_envio_*.xlsx")))

    def test_diagnostico_powerpoint_estados_e_traducao_com(self):
        from unittest.mock import MagicMock, patch
        import core.diagnostico as diag_mod
        import core.certificados as cert_mod

        # 1. Ausência de PowerPoint Desktop (nem executável nem ProgID)
        with patch.object(diag_mod, "_localizar_executavel_office", return_value=None), \
             patch.object(diag_mod, "_progid_registrado", return_value=False):
            item = diag_mod.verificar_powerpoint(testar_com=False)
        self.assertEqual(item.nivel, "ERRO")
        self.assertIn("powerpoint", item.resumo.lower())
        self.assertIn("desktop", item.orientacao.lower())

        # 2. Tradução de HRESULTs técnicos para português legível
        self.assertIn("não está instalado", diag_mod.traduzir_erro_powerpoint(Exception("(-2147221005, 'Cadeia de classe inválida')")).lower())
        self.assertIn("aguardando resposta", diag_mod.traduzir_erro_powerpoint(Exception("-2147417846 message filter")).lower())

        # 3. Falha ao conectar COM via testar_com=True
        with patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/POWERPNT.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", side_effect=Exception("sem instancia")), \
             patch.object(diag_mod.win32, "Dispatch", side_effect=Exception("-2147221164 Classe não registrada")):
            item_com = diag_mod.verificar_powerpoint(testar_com=True)
        self.assertEqual(item_com.nivel, "ERRO")
        self.assertIn("desabilitada", item_com.orientacao.lower())

        # 4. _iniciar_powerpoint_com em core/certificados propaga mensagem amigável
        with patch.object(cert_mod.win32, "Dispatch", side_effect=Exception("-2147221005 Invalid class string")):
            with self.assertRaises(RuntimeError) as ctx:
                cert_mod._iniciar_powerpoint_com()
        self.assertIn("não está instalado", str(ctx.exception).lower())

    def test_diagnostico_outlook_classic_novo_outlook_sem_conta_offline_e_conectado(self):
        from unittest.mock import MagicMock, patch
        import core.diagnostico as diag_mod
        import core.emails as email_mod

        # 1a. Checagem leve com Outlook instalado e fechado -> OK discreto sem obrigar abrir Outlook
        for uso_novo in (False, True):
            with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=uso_novo), \
                 patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"olk.exe"} if uso_novo else set()), \
                 patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
                 patch.object(diag_mod, "_progid_registrado", return_value=True), \
                 patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=[]):
                app_pass, conta_pass = diag_mod.verificar_outlook_classic(testar_com=False)
            self.assertEqual(app_pass.nivel, "OK")
            self.assertEqual(conta_pass.nivel, "OK")
            self.assertIn("conexão automática", conta_pass.resumo.lower())

        # 1b. Quando testar_com=True tenta conectar automaticamente via COM e Novo Outlook falha -> ERRO com 1a e 2a opcao
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", side_effect=Exception("fechado")), \
             patch.object(diag_mod.win32, "Dispatch", side_effect=Exception("CO_E_SERVER_EXEC_FAILURE")):
            app_it, conta_it = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_it.nivel, "ERRO")
        self.assertIn("novo outlook", app_it.resumo.lower())
        ori_low = app_it.orientacao.lower()
        self.assertIn("1ª opção", ori_low)
        self.assertIn("2ª opção", ori_low)
        self.assertIn("outlook (clássico)", ori_low)
        self.assertIn("sem precisar desativar", ori_low)
        self.assertLess(ori_low.index("outlook (clássico)"), ori_low.index("novo outlook"))
        self.assertEqual(conta_it.nivel, "AVISO")

        # 1c. Sem Outlook Clássico encontrado no computador -> ERRO claro mesmo em checagem passiva
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=None), \
             patch.object(diag_mod, "_progid_registrado", return_value=False):
            app_sem, conta_sem = diag_mod.verificar_outlook_classic(testar_com=False)
        self.assertEqual(app_sem.nivel, "ERRO")
        self.assertEqual(conta_sem.nivel, "AVISO")

        # 2. Se testar_com=True conectar automaticamente via Dispatch mesmo com Outlook fechado (e Novo Outlook no registro), valida conta online -> OK!
        fake_outlook_ok = MagicMock()
        fake_outlook_ok.Explorers.Count = 0
        ns_ok = fake_outlook_ok.GetNamespace.return_value
        ns_ok.Accounts.Count = 1
        acc_ok = MagicMock()
        acc_ok.SmtpAddress = "auto@anm.gov.br"
        ns_ok.Accounts.Item.return_value = acc_ok
        ns_ok.Offline = False
        ns_ok.ExchangeConnectionMode = 700
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", side_effect=Exception("fechado")), \
             patch.object(diag_mod.win32, "Dispatch", return_value=fake_outlook_ok):
            app_auto, conta_auto = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_auto.nivel, "OK")
        self.assertEqual(conta_auto.nivel, "OK")
        self.assertIn("auto@anm.gov.br", conta_auto.resumo)
        fake_outlook_ok.Quit.assert_called_once()

        # 3. Outlook Clássico ativo (COM) sem conta logada (Accounts.Count == 0)
        fake_outlook_vazio = MagicMock()
        ns_vazio = fake_outlook_vazio.GetNamespace.return_value
        ns_vazio.Accounts.Count = 0
        ns_vazio.Offline = False
        ns_vazio.ExchangeConnectionMode = 700
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", return_value=fake_outlook_vazio):
            app_it, conta_it = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_it.nivel, "OK")
        self.assertEqual(conta_it.nivel, "ERRO")
        self.assertIn("nenhuma conta", conta_it.resumo.lower())

        # 4. Outlook Clássico logado, porém em modo Offline
        fake_outlook_off = MagicMock()
        ns_off = fake_outlook_off.GetNamespace.return_value
        ns_off.Accounts.Count = 1
        acc_off = MagicMock()
        acc_off.SmtpAddress = "ana.silva@anm.gov.br"
        ns_off.Accounts.Item.return_value = acc_off
        ns_off.Offline = True
        ns_off.ExchangeConnectionMode = 700
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", return_value=fake_outlook_off):
            app_it, conta_it = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_it.nivel, "OK")
        self.assertEqual(conta_it.nivel, "ERRO")
        self.assertIn("offline", conta_it.resumo.lower())

        # 5. Outlook Clássico conectado e online
        ns_off.Offline = False
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", return_value=fake_outlook_off):
            app_it, conta_it = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_it.nivel, "OK")
        self.assertEqual(conta_it.nivel, "OK")
        self.assertIn("ana.silva@anm.gov.br", conta_it.resumo)

        # 5b. Mesmo com chave UseNewOutlook=1 e olk.exe aberto, se o Outlook Clássico estiver aberto e logado -> OK!
        ns_off.Offline = False
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe", "olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", return_value=fake_outlook_off):
            app_side, conta_side = diag_mod.verificar_outlook_classic(testar_com=False)
            self.assertEqual(app_side.nivel, "OK")
            self.assertEqual(conta_side.nivel, "OK")
            self.assertIs(email_mod.conectar_outlook(), fake_outlook_off)

        # 6. conectar_outlook bloqueia Offline / Accounts==0 / Novo Outlook e aceita MagicMock legado
        with patch.object(email_mod.win32, "GetActiveObject", return_value=fake_outlook_vazio):
            with self.assertRaises(RuntimeError) as ctx_v:
                email_mod.conectar_outlook()
        self.assertIn("nenhuma conta", str(ctx_v.exception).lower())

        ns_off.Offline = True
        with patch.object(email_mod.win32, "GetActiveObject", return_value=fake_outlook_off):
            with self.assertRaises(RuntimeError) as ctx_o:
                email_mod.conectar_outlook()
        self.assertIn("offline", str(ctx_o.exception).lower())

        # 6b. conectar_outlook tenta Dispatch automatico mesmo com Outlook fechado e Novo Outlook ativo,
        # e só orienta abrir/desativar se Dispatch falhar; se Dispatch funcionar, envia sem pedir ao usuário abrir antes!
        with patch.object(email_mod.win32, "GetActiveObject", side_effect=Exception("fechado")), \
             patch.object(email_mod.win32, "Dispatch", return_value=fake_outlook_ok), \
             patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()):
            self.assertIs(email_mod.conectar_outlook(), fake_outlook_ok)

        with patch.object(email_mod.win32, "GetActiveObject", side_effect=Exception("fechado")), \
             patch.object(email_mod.win32, "Dispatch", side_effect=Exception("falha COM")), \
             patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()):
            with self.assertRaises(RuntimeError) as ctx_n:
                email_mod.conectar_outlook()
        msg_n = str(ctx_n.exception).lower()
        self.assertIn("novo outlook", msg_n)
        self.assertLess(msg_n.index("1ª opção"), msg_n.index("2ª opção"))
        self.assertLess(msg_n.index("outlook (clássico)"), msg_n.index("desligue a chave 'novo outlook'"))

        # Compatibilidade com MagicMock puro sem campos tipados em testes legados
        fake_outlook_legado = MagicMock()
        with patch.object(email_mod.win32, "GetActiveObject", return_value=fake_outlook_legado):
            self.assertIs(email_mod.conectar_outlook(), fake_outlook_legado)

    def test_diagnostico_recursos_e_arquivos_temporarios_office(self):
        from pptx import Presentation
        import core.diagnostico as diag_mod

        raiz = self.temp_dir / "dados"
        curso = raiz / "cursos" / "c_2026_001"
        staging = self.temp_dir / "staging_rec"
        staging.mkdir(parents=True, exist_ok=True)
        curso.mkdir(parents=True, exist_ok=True)

        arq_serv = staging / "serv.xlsx"
        pd.DataFrame({"NOME SERVIDOR": ["ANA"], "UORG": ["SGP"], "EMAIL": ["ana@anm.gov.br"]}).to_excel(arq_serv, index=False)
        arq_mod = staging / "mod.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(arq_mod)
        definir_servidores_global(arq_serv, raiz=raiz)
        definir_modelo_global(arq_mod, raiz=raiz)

        (curso / "~$modelo_certificado.pptx").write_text("lock")
        item_aviso_ppt = diag_mod.verificar_recursos_sistema(raiz_dados=raiz, pasta_curso=curso)
        self.assertEqual(item_aviso_ppt.nivel, "AVISO")
        self.assertIn("~$modelo_certificado.pptx", item_aviso_ppt.resumo)
        self.assertIn("powerpoint", item_aviso_ppt.resumo.lower())
        self.assertNotIn("cadastre os recursos globais", item_aviso_ppt.orientacao.lower())
        (curso / "~$modelo_certificado.pptx").unlink()

        (curso / "~$relatorio_presenca.xlsx").write_text("lock")
        item_aviso_xls = diag_mod.verificar_recursos_sistema(raiz_dados=raiz, pasta_curso=curso)
        self.assertEqual(item_aviso_xls.nivel, "AVISO")
        self.assertIn("planilha excel", item_aviso_xls.resumo.lower())
        self.assertNotIn("powerpoint", item_aviso_xls.resumo.lower())
        self.assertIn("reverificar arquivos", item_aviso_xls.orientacao.lower())

        (curso / "~$relatorio_presenca.xlsx").unlink()
        item_ok = diag_mod.verificar_recursos_sistema(raiz_dados=raiz, pasta_curso=curso)
        self.assertEqual(item_ok.nivel, "OK")


if __name__ == "__main__":
    unittest.main()