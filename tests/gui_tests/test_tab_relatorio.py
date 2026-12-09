"""Testes de interface para a Aba 3 (Relatório, matriz, justificativas e invalidação)."""

from pathlib import Path
import sys

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

from tests.gui_tests._gui_fixtures import GuiTestCase

import unittest
from unittest.mock import MagicMock, patch

import pandas as pd
from PySide6.QtWidgets import QApplication

from gui.main_window import MainWindow


class TestTabRelatorio(GuiTestCase):

    def test_dialog_justificativa_validacao_e_remocao(self):
        from PySide6.QtWidgets import QDialog
        from gui.tabs.tab_relatorio import _DialogJustificativa

        dlg = _DialogJustificativa(
            nome_participante="BRUNO SOUZA",
            titulo_encontro="Encontro 2 (11/08/2026)",
            tempo_sugerido_seg=4 * 3600,
            motivo_atual="",
            ja_justificado=False,
        )
        self.assertEqual(dlg.txt_tempo.text(), "04:00:00")
        dlg.txt_tempo.setText("03:30:00")
        dlg.txt_motivo.setText("Missão institucional")
        dlg._ao_confirmar()
        self.assertEqual(dlg.result(), QDialog.DialogCode.Accepted)
        self.assertFalse(dlg.remover_solicitado)
        self.assertEqual(dlg.obter_tempo_segundos(), 3 * 3600 + 30 * 60)
        self.assertEqual(dlg.obter_motivo(), "Missão institucional")

        # Tentativa de definir tempo zero ou letras é automaticamente ajustada para >= 00:00:01
        dlg.txt_tempo.setText("00:00:00")
        self.assertGreaterEqual(dlg.obter_tempo_segundos(), 1)
        dlg.txt_tempo.setText("abc")
        self.assertGreaterEqual(dlg.obter_tempo_segundos(), 1)

        dlg_rem = _DialogJustificativa(
            nome_participante="BRUNO SOUZA",
            titulo_encontro="Encontro 2",
            tempo_sugerido_seg=3600,
            motivo_atual="Anterior",
            ja_justificado=True,
        )
        dlg_rem._ao_remover()
        self.assertTrue(dlg_rem.remover_solicitado)
        self.assertEqual(dlg_rem.result(), QDialog.DialogCode.Accepted)

    def test_tab_relatorio_coluna_nome_congelada_modo_compacto_ocultar_email_e_expandir(self):
        from gui.tabs.tab_relatorio import TabRelatorioWidget, _DialogMatrizExpandida

        tab = TabRelatorioWidget(lambda *_a, **_k: None, self.temp_dir)
        tab.resize(1100, 620)
        titulos = [f"Encontro {i} — {10 + i:02d}/09/2026" for i in range(1, 7)]
        parts = [
            {
                "nome": f"SERVIDOR TESTE {idx:02d}",
                "email": f"servidor{idx}@anm.gov.br",
                "encontros": [
                    {"status": "Ausente" if (idx + j) % 3 == 0 else "Presente", "duracao": "00:00:00" if (idx + j) % 3 == 0 else "03:45:00"}
                    for j in range(6)
                ],
                "presencas": 4,
                "ch_total": "15:00:00",
                "pct_ch": 0.75,
                "apto_ch": "APTO",
            }
            for idx in range(1, 15)
        ]
        tab._matriz = {"titulos_encontros": titulos, "participantes": parts}
        tab._sincronizar_paineis_matriz(tem_relatorio=True)
        tab.show()
        for _ in range(4):
            QApplication.processEvents()

        tbl = tab.tabela_matriz
        # 1. Coluna Nome congelada visível apenas para col 0 e alinhada ao rolar horizontalmente
        self.assertTrue(tbl.view_congelada.isVisibleTo(tbl))
        self.assertFalse(tbl.view_congelada.isColumnHidden(0))
        self.assertTrue(tbl.view_congelada.isColumnHidden(1))
        self.assertGreaterEqual(tbl.view_congelada.width(), tbl.columnWidth(0))

        tbl.horizontalScrollBar().setValue(tbl.horizontalScrollBar().maximum())
        tbl.verticalScrollBar().setValue(120)
        QApplication.processEvents()
        self.assertEqual(tbl.view_congelada.verticalScrollBar().value(), tbl.verticalScrollBar().value())
        self.assertGreaterEqual(tbl.view_congelada.x(), 0)

        # 2. Alternar Exibir E-mail e Modo compacto reduz largura e abrevia cabeçalhos/células
        self.assertFalse(tbl.isColumnHidden(1))
        tab.chk_exibir_email.setChecked(False)
        QApplication.processEvents()
        self.assertTrue(tbl.isColumnHidden(1))

        larg_enc_normal = tbl.columnWidth(2)
        tab.chk_modo_compacto.setChecked(True)
        QApplication.processEvents()
        self.assertEqual(tbl.horizontalHeaderItem(2).text(), "E1 • 11/09")
        self.assertLess(tbl.columnWidth(2), larg_enc_normal)
        self.assertEqual(tbl.item(0, 2).text(), "✓ 03:45")
        self.assertEqual(tbl.item(0, 4).text(), "✕ 00:00")
        self.assertEqual(tbl.item(0, 4).foreground().color().name().lower(), "#c62828")
        self.assertTrue(tbl.view_congelada.isVisibleTo(tbl))

        # 3. Janela expandida herda filtros/opções, mantém Nome congelado e sincroniza de volta ao fechar
        tab._caminho_relatorio = self.temp_dir / "rel.xlsx"
        tab.txt_busca.setText("05")

        def _fake_exec_exp(dlg_self):
            QApplication.processEvents()
            self.assertEqual(dlg_self.painel.txt_busca.text(), "05")
            self.assertFalse(dlg_self.painel.chk_exibir_email.isChecked())
            self.assertTrue(dlg_self.painel.chk_modo_compacto.isChecked())
            self.assertEqual(dlg_self.painel.tabela_matriz.rowCount(), 1)
            self.assertTrue(dlg_self.painel.tabela_matriz.view_congelada.isVisible())
            dlg_self.painel.chk_exibir_email.setChecked(True)
            dlg_self.painel.txt_busca.setText("")
            return 1

        with patch.object(_DialogMatrizExpandida, "exec", _fake_exec_exp):
            tab.btn_expandir.click()

        self.assertTrue(tab.chk_exibir_email.isChecked())
        self.assertEqual(tab.txt_busca.text(), "")
        self.assertEqual(tbl.rowCount(), 14)
        self.assertIsNone(tab._dlg_expandido)
        tab.close()

    def test_tab_relatorio_abonar_saida_em_encontro_presente_parcial(self):
        from pptx import Presentation
        from PySide6.QtWidgets import QMessageBox
        from core.cursos_repo import obter_curso
        from gui.tabs.tab_relatorio import _DialogJustificativa

        raiz = self.temp_dir / "dados_presente_parcial"
        staging = self.temp_dir / "staging_pp"
        staging.mkdir(parents=True, exist_ok=True)

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["CARLOS ALMEIDA"],
            "UORG": ["SGP"],
            "EMAIL": ["carlos@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_mod = staging / "modelo.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(arq_mod)

        arq_conv = staging / "conv.csv"
        arq_conv.write_text("Relatório\nData\nNome\nCARLOS ALMEIDA <carlos@anm.gov.br>\n", encoding="utf-8")

        arq_pres = staging / "dia_1.csv"
        arq_pres.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Carlos Almeida\tcarlos@anm.gov.br\t1h 0m 0s\n",
            encoding="utf-16",
        )

        janela = MainWindow(raiz_dados=raiz)
        janela._ao_definir_servidores_global([str(arq_serv)])
        janela._ao_definir_modelo_global([str(arq_mod)])
        id_curso = janela.acao_novo_curso("Curso Presença Parcial")
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])
        janela.tab_arquivos._ao_importar_presencas([str(arq_pres)])

        with patch.object(QMessageBox, "warning", side_effect=lambda _p, t, m: self.fail(f"WARN: {t}: {m}")), \
             patch.object(QMessageBox, "critical", side_effect=lambda _p, t, m: self.fail(f"CRIT: {t}: {m}")):
            janela.tab_relatorio.acao_gerar_relatorio()
            self._aguardar_worker(janela)

            tbl = janela.tab_relatorio.tabela_matriz
            self.assertEqual(tbl.item(0, 2).text(), "Presente (01:00:00)")
            self.assertEqual(tbl.item(0, 6).text(), "NÃO APTO")

            # Duplo clique na célula 'Presente (01:00:00)' abre diálogo de abono complementar
            def _fake_exec_pp(dlg_self):
                self.assertIn("Abonar Saída", dlg_self.windowTitle())
                self.assertEqual(dlg_self.txt_tempo.time().toString("HH:mm:ss"), "04:00:00")
                dlg_self.txt_motivo.setText("Saiu no meio do encontro por demanda urgente")
                dlg_self._ao_confirmar()
                return dlg_self.result()

            with patch.object(_DialogJustificativa, "exec", _fake_exec_pp):
                janela.tab_relatorio._ao_duplo_clique_celula(0, 2)
                self._aguardar_worker(janela)

            self.assertEqual(tbl.item(0, 2).text(), "Justificado (04:00:00)")
            self.assertEqual(tbl.item(0, 6).text(), "APTO")
            _, cfg_j = obter_curso(id_curso, raiz=raiz)
            self.assertEqual(len(cfg_j.justificativas), 1)
            self.assertEqual(cfg_j.justificativas[0].tempo_abonado_segundos, 14400)

            # Ao remover justificativa, restaura presença parcial original de 01:00:00
            def _fake_exec_rem(dlg_self):
                dlg_self._ao_remover()
                return dlg_self.result()

            with patch.object(_DialogJustificativa, "exec", _fake_exec_rem):
                janela.tab_relatorio._ao_duplo_clique_celula(0, 2)
                self._aguardar_worker(janela)

            self.assertEqual(tbl.item(0, 2).text(), "Presente (01:00:00)")
            self.assertEqual(tbl.item(0, 6).text(), "NÃO APTO")

        janela.close()

    def test_deteccao_alteracoes_etapas_anteriores_abas_3_e_4(self):
        from pypdf import PdfWriter
        from pptx import Presentation
        from pptx.util import Inches
        import core.certificados as cert_mod
        import core.diagnostico as diag_mod
        from core.cursos_repo import obter_curso

        raiz = self.temp_dir / "raiz_stale"
        staging = self.temp_dir / "staging_stale"
        staging.mkdir()

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "BRUNO SOUZA"],
            "UORG": ["SGP", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "bruno@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_modelo = staging / "modelo_v1.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1)).text_frame.text = "V1 <<NOME>> <<CURSO>>"
        prs.save(arq_modelo)

        arq_conv = staging / "convocados.csv"
        arq_conv.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "BRUNO SOUZA <bruno@anm.gov.br>\n",
            encoding="utf-8",
        )
        arq_d1 = staging / "dia_1.csv"
        arq_d1.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n"
            "Bruno Souza\tbruno@anm.gov.br\t4h 0m 0s\n",
            encoding="utf-16",
        )
        arq_d2 = staging / "dia_2.csv"
        arq_d2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/11/26, 8:00:00 AM\n"
            "Hora de término\t8/11/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n",
            encoding="utf-16",
        )

        def _fake_gerar_pdf_pessoa(linha, **kwargs):
            out = Path(kwargs["pasta_pdf"]) / f"CERT_{cert_mod.nome_seguro_arquivo(linha['Nome'])}.pdf"
            out.parent.mkdir(parents=True, exist_ok=True)
            wr = PdfWriter()
            wr.add_blank_page(width=200, height=140)
            with open(out, "wb") as fp:
                wr.write(fp)
            return out

        def _mock_exec_certificados(janela_ref):
            fake_ppt = MagicMock()
            fake_pres = MagicMock()
            fake_pres.Slides.Count = 1

            def _fake_save_as(caminho_dest, _fmt=24):
                p = Presentation()
                p.slides.add_slide(p.slide_layouts[6])
                p.save(caminho_dest)

            fake_pres.SaveAs.side_effect = _fake_save_as
            fake_ppt.Presentations.Open.return_value = fake_pres
            ok_ppt = diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "Pronto.")
            ok_rec = diag_mod.StatusItemDiagnostico("recursos", "Arquivos e Permissões", "OK", "Pronto.")
            with patch.object(cert_mod.win32, "Dispatch", return_value=fake_ppt), \
                 patch.object(cert_mod, "gerar_pdf_pessoa", side_effect=_fake_gerar_pdf_pessoa), \
                 patch("gui.tabs.tab_certificados.verificar_powerpoint", return_value=ok_ppt), \
                 patch("gui.tabs.tab_certificados.verificar_recursos_sistema", return_value=ok_rec):
                janela_ref.tab_certificados.acao_executar()
                self._aguardar_worker(janela_ref)

        janela = MainWindow(raiz_dados=raiz)
        janela._ao_definir_servidores_global([str(arq_serv)])
        janela._ao_definir_modelo_global([str(arq_modelo)])
        id_curso = janela.acao_novo_curso("Curso Rastreamento")
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])
        janela.tab_arquivos._ao_importar_presencas([str(arq_d1), str(arq_d2)])

        # 1. Gera relatório e certificados: ambas as abas devem estar limpas
        janela.tab_relatorio.acao_gerar_relatorio()
        self._aguardar_worker(janela)
        self.assertTrue(janela.tab_relatorio.banner_desatualizado.isHidden())
        self.assertEqual(janela.tab_relatorio.btn_gerar.objectName(), "PrimaryButton")

        _mock_exec_certificados(janela)
        self.assertTrue(janela.tab_certificados.banner_desatualizado.isHidden())
        self.assertEqual(janela.tab_certificados.btn_executar.objectName(), "PrimaryButton")
        self.assertEqual(janela.tab_certificados.btn_executar.text(), "Gerar Certificados")
        self.assertEqual(janela.lbl_curso_status_badge.text(), "Certificados OK")
        self.assertEqual(janela.lbl_curso_status_badge.property("nivel"), "OK")

        _, cfg_ok = obter_curso(id_curso, raiz=raiz)
        self.assertTrue(cfg_ok.assinatura_relatorio.startswith("v1|"))
        self.assertTrue(cfg_ok.assinatura_certificados.startswith("v1|"))

        # 2. Alterar mensagem de e-mail na Aba 5 NÃO invalida Aba 3 nem Aba 4
        janela.tab_emails.txt_assunto_email.setText("Novo Assunto - {nome_curso}")
        janela.tab_emails.salvar_mensagem_email()
        self.assertTrue(janela.tab_relatorio.banner_desatualizado.isHidden())
        self.assertTrue(janela.tab_certificados.banner_desatualizado.isHidden())

        # 3. Alterar modelo global (.pptx) alerta SOMENTE Aba 4 (Aba 3 permanece limpa)
        arq_modelo_v2 = staging / "modelo_v2.pptx"
        prs2 = Presentation()
        s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
        s2.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1)).text_frame.text = "V2 <<NOME>> <<CURSO>>"
        prs2.save(arq_modelo_v2)

        janela._ao_definir_modelo_global([str(arq_modelo_v2)])
        self.assertTrue(janela.tab_relatorio.banner_desatualizado.isHidden())
        self.assertFalse(janela.tab_certificados.banner_desatualizado.isHidden())
        self.assertIn("modelo", janela.tab_certificados.banner_desatualizado.lbl_mensagem.text().lower())
        self.assertTrue(janela.tab_certificados.banner_desatualizado.btn_acao.isHidden())
        self.assertEqual(janela.tab_certificados.btn_executar.objectName(), "WarningPrimaryButton")
        self.assertEqual(janela.tab_certificados.btn_executar.text(), "Gerar Certificados Novamente")
        self.assertEqual(janela.lbl_curso_status_badge.text(), "Certificados desatualizados")
        self.assertEqual(janela.lbl_curso_status_badge.property("nivel"), "AVISO")

        # Regerar certificados limpa o aviso da Aba 4
        _mock_exec_certificados(janela)
        self.assertTrue(janela.tab_certificados.banner_desatualizado.isHidden())
        self.assertEqual(janela.tab_certificados.btn_executar.objectName(), "PrimaryButton")

        # 4. Aplicar justificativa na Aba 3 regera planilha -> Aba 3 limpa e Aba 4 detecta relatório alterado
        from gui.tabs.tab_relatorio import _DialogJustificativa

        def _fake_exec_just(dlg_self):
            dlg_self.txt_motivo.setText("Falta abonada")
            dlg_self._ao_confirmar()
            return dlg_self.result()

        with patch.object(_DialogJustificativa, "exec", _fake_exec_just):
            janela.tab_relatorio.tabela_matriz.setCurrentCell(1, 3)
            janela.tab_relatorio._ao_clicar_justificar()
            self._aguardar_worker(janela)

        self.assertTrue(janela.tab_relatorio.banner_desatualizado.isHidden())
        self.assertFalse(janela.tab_certificados.banner_desatualizado.isHidden())
        self.assertIn("relatório", janela.tab_certificados.banner_desatualizado.lbl_mensagem.text().lower())
        _mock_exec_certificados(janela)
        self.assertTrue(janela.tab_certificados.banner_desatualizado.isHidden())

        # 5. Alterar dados/critérios na Aba 2 alerta Aba 3 e Aba 4 (com atalho para Aba 3 na Aba 4)
        janela.tabs.setCurrentIndex(1)
        janela.tab_config.spin_custo_total.setValue(4500.0)
        janela.tab_config.txt_local_emissao.setText("Rio de Janeiro — RJ")
        janela.tab_config.salvar_configuracoes()

        self.assertFalse(janela.tab_relatorio.banner_desatualizado.isHidden())
        self.assertIn("aba 2", janela.tab_relatorio.banner_desatualizado.lbl_mensagem.text().lower())
        self.assertEqual(janela.tab_relatorio.btn_gerar.objectName(), "WarningPrimaryButton")

        self.assertFalse(janela.tab_certificados.banner_desatualizado.isHidden())
        self.assertFalse(janela.tab_certificados.banner_desatualizado.btn_acao.isHidden())
        self.assertIn("aba 3", janela.tab_certificados.banner_desatualizado.lbl_mensagem.text().lower())
        janela.tabs.setCurrentIndex(3)
        janela.tab_certificados.banner_desatualizado.btn_acao.click()
        self.assertEqual(janela.tabs.currentIndex(), 2)

        # Regerar Aba 3 limpa Aba 3, mas Aba 4 continua alertando que certificados ainda precisam ser regerados
        janela.tab_relatorio.acao_gerar_relatorio()
        self._aguardar_worker(janela)
        self.assertTrue(janela.tab_relatorio.banner_desatualizado.isHidden())
        self.assertFalse(janela.tab_certificados.banner_desatualizado.isHidden())
        self.assertTrue(janela.tab_certificados.banner_desatualizado.btn_acao.isHidden())

        _mock_exec_certificados(janela)
        self.assertTrue(janela.tab_certificados.banner_desatualizado.isHidden())

        # 6. Alterar horário na Aba 1 ou servidores globais persiste alerta mesmo ao reabrir a janela
        janela.tab_arquivos.tabela_encontros.cellWidget(0, 4).setText("08:30")
        janela.tab_arquivos.tabela_encontros.cellWidget(0, 5).setText("12:30")
        arq_enc_0 = janela.tab_arquivos.tabela_encontros.item(0, 1).text()
        janela.tab_arquivos._ao_editar_widget_horario(arq_enc_0, 4)
        self.assertFalse(janela.tab_relatorio.banner_desatualizado.isHidden())
        self.assertFalse(janela.tab_certificados.banner_desatualizado.isHidden())
        janela.close()

        # Simula reabertura do sistema: alertas permanecem ativos para Aba 3 e Aba 4
        janela_reaberta = MainWindow(raiz_dados=raiz)
        self.assertFalse(janela_reaberta.tab_relatorio.banner_desatualizado.isHidden())
        self.assertFalse(janela_reaberta.tab_certificados.banner_desatualizado.isHidden())

        janela_reaberta.tab_relatorio.acao_gerar_relatorio()
        self._aguardar_worker(janela_reaberta)
        _mock_exec_certificados(janela_reaberta)
        self.assertTrue(janela_reaberta.tab_relatorio.banner_desatualizado.isHidden())
        self.assertTrue(janela_reaberta.tab_certificados.banner_desatualizado.isHidden())

        # Substituir lista de convidados na Aba 1 invalida relatório e certificados
        arq_conv_v2 = staging / "convocados_v2.csv"
        arq_conv_v2.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "BRUNO SOUZA <bruno@anm.gov.br>\n"
            "CARLA DIAS <carla@anm.gov.br>\n",
            encoding="utf-8",
        )
        janela_reaberta.tab_arquivos._ao_importar_convidados([str(arq_conv_v2)])
        self.assertFalse(janela_reaberta.tab_relatorio.banner_desatualizado.isHidden())
        self.assertFalse(janela_reaberta.tab_certificados.banner_desatualizado.isHidden())

        janela_reaberta.tab_relatorio.acao_gerar_relatorio()
        self._aguardar_worker(janela_reaberta)
        _mock_exec_certificados(janela_reaberta)
        self.assertTrue(janela_reaberta.tab_relatorio.banner_desatualizado.isHidden())
        self.assertTrue(janela_reaberta.tab_certificados.banner_desatualizado.isHidden())

        # Alterar servidores globais invalida relatório (Aba 3) e certificados (Aba 4)
        arq_serv_v2 = staging / "servidores_v2.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "BRUNO SOUZA"],
            "UORG": ["SGP-NOVO", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "bruno@anm.gov.br"],
        }).to_excel(arq_serv_v2, index=False)
        janela_reaberta._ao_definir_servidores_global([str(arq_serv_v2)])
        self.assertFalse(janela_reaberta.tab_relatorio.banner_desatualizado.isHidden())
        self.assertIn("servidores", janela_reaberta.tab_relatorio.banner_desatualizado.lbl_mensagem.text().lower())
        self.assertFalse(janela_reaberta.tab_certificados.banner_desatualizado.isHidden())
        janela_reaberta.close()

    def test_legenda_justificado_usa_paleta_amarela_alinhada_as_celulas(self):
        from PySide6.QtWidgets import QLabel
        from gui.tabs.tab_relatorio import TabRelatorioWidget, _DialogMatrizExpandida

        tab = TabRelatorioWidget(lambda *_a, **_k: None, self.temp_dir)
        matriz = {
            "titulos_encontros": ["Encontro 1 — 10/09/2026"],
            "participantes": [
                {
                    "nome": "SERVIDOR JUSTIFICADO",
                    "email": "servidor@anm.gov.br",
                    "encontros": [{"status": "Justificado", "duracao": "04:00:00"}],
                    "presencas": 1,
                    "ch_total": "04:00:00",
                    "pct_ch": 1.0,
                    "apto_ch": "APTO",
                }
            ],
        }
        tab._matriz = matriz
        tab._sincronizar_paineis_matriz(tem_relatorio=True)

        chips_tab = [lbl for lbl in tab.painel_matriz.findChildren(QLabel) if lbl.text() == "● Justificado"]
        self.assertEqual(len(chips_tab), 1)
        qss_chip = chips_tab[0].styleSheet().lower()
        self.assertIn("#9c6500", qss_chip)
        self.assertIn("#fef3c7", qss_chip)
        self.assertIn("#fde68a", qss_chip)
        for cor_azul_antiga in ("#1351b4", "#eff6ff", "#bfdbfe"):
            self.assertNotIn(cor_azul_antiga, qss_chip)

        celula_just = tab.tabela_matriz.item(0, 2)
        self.assertEqual(celula_just.foreground().color().name().lower(), "#9c6500")
        self.assertEqual(celula_just.background().color().name().lower(), "#fef3c7")

        dlg = _DialogMatrizExpandida(
            matriz=matriz,
            resumo_texto="Resumo",
            tem_relatorio=True,
            estado_inicial=tab.painel_matriz.obter_estado(),
        )
        chips_dlg = [lbl for lbl in dlg.painel.findChildren(QLabel) if lbl.text() == "● Justificado"]
        self.assertEqual(len(chips_dlg), 1)
        qss_dlg = chips_dlg[0].styleSheet().lower()
        self.assertIn("#9c6500", qss_dlg)
        self.assertIn("#fef3c7", qss_dlg)
        self.assertIn("#fde68a", qss_dlg)

        dlg.close()
        tab.close()


if __name__ == "__main__":
    unittest.main()
