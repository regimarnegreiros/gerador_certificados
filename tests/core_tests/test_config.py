"""Testes unitários de configuração, schema JSON e parsing de horários."""

import sys
from pathlib import Path

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

from datetime import time
import unittest

from tests._fixtures import TempDirTestCase
from core.config import (
    CursoConfig,
    EncontroConfig,
    carregar_curso_json,
    salvar_curso_json,
    validar_curso_config,
    migrar_curso_dict,
    parse_time,
    ConfigValidationError,
)


class TestConfig(TempDirTestCase):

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
            assunto_email="Certificado - {nome_curso}",
            corpo_email="Olá {nome_participante}, segue certificado do curso {nome_curso}.",
        )
        salvar_curso_json(caminho_json, cfg_obj)
        carregado = carregar_curso_json(caminho_json)
        config = validar_curso_config(carregado)

        self.assertEqual(config["NOME_DO_CURSO"], "Curso Teste ANM")
        self.assertEqual(config["CARGA_HORARIA"], 16)
        self.assertEqual(config["PERCENTUAL_MINIMO_CARGA"], 0.75)
        self.assertEqual(config["PERCENTUAL_MINIMO_ENCONTROS"], 0.75)
        self.assertIn("Olá {nome_participante}", config["CORPO_EMAIL"])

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
        self.assertEqual(cfg["ENCONTROS"][0]["horario_inicio"], "08:00:00")
        self.assertEqual(cfg["ENCONTROS"][1]["horario_fim"], "18:00:00")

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


if __name__ == "__main__":
    unittest.main()
