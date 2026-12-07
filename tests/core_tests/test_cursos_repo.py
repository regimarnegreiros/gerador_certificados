"""Testes unitários do repositório de cursos, recursos globais e justificativas."""

import sys
from pathlib import Path

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

from datetime import datetime
import unittest

import pandas as pd

from tests._fixtures import TempDirTestCase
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


class TestCursosRepo(TempDirTestCase):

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


if __name__ == "__main__":
    unittest.main()
