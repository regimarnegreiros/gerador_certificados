"""Testes unitários de caminhos longos, sistema de arquivos e validação de estrutura."""

import sys
from pathlib import Path

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

import unittest

from pypdf import PdfWriter

from tests._fixtures import TempDirTestCase
from core.validator import validar_estrutura_curso, ValidationError, detectar_arquivos_temporarios
from core.certificados import juntar_certificados_pdf
from core.presenca import sanitizar_nome_arquivo, encurtar_caminho_se_necessario
from core.caminhos import (
    caminho_estendido,
    garantir_diretorio,
    abrir_arquivo,
    copiar_arquivo_com_fallback,
    existe_com_fallback,
    verificar_profundidade_caminho,
    LIMITE_CARACTERES_DIRETORIO_CURSO,
    esvaziar_pasta,
)


class TestCaminhosValidator(TempDirTestCase):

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


if __name__ == "__main__":
    unittest.main()
