"""
Testes automatizados da base da interface gráfica (Etapa 5):
tema ANM, DropZoneWidget, LogPanelWidget, BaseTaskWorker e MainWindow.
"""

import os
from pathlib import Path
import shutil
import tempfile
import time
import unittest
from unittest.mock import MagicMock, patch

os.environ.setdefault("QT_OPENGL", "software")
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pandas as pd
from PySide6.QtCore import QMimeData, QPointF, Qt, QUrl
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import QApplication

import sys

diretorio_raiz = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(diretorio_raiz))

from gui.main_window import MainWindow
from gui.theme import aplicar_tema_anm
from gui.widgets.drop_zone import DropZoneWidget
from gui.widgets.log_panel import LogPanelWidget
from gui.workers import BaseTaskWorker


def _obter_qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    aplicar_tema_anm(app)
    return app


class TestGuiBase(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.app = _obter_qapp()

    def setUp(self):
        self.temp_dir = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.temp_dir, ignore_errors=True)

    def test_drop_zone_drag_and_drop_e_estados(self):
        dz = DropZoneWidget(
            titulo="Servidores",
            extensoes=(".xlsx", ".xls"),
            multiplos=False,
        )
        recebidos = []
        dz.arquivos_selecionados.connect(lambda lst: recebidos.append(lst))

        # Arquivo inválido (.txt) deve ser ignorado
        arq_txt = self.temp_dir / "invalido.txt"
        arq_txt.write_text("x")
        mime_inv = QMimeData()
        mime_inv.setUrls([QUrl.fromLocalFile(str(arq_txt))])
        ev_enter_inv = QDragEnterEvent(QPointF(5, 5), Qt.DropAction.CopyAction, mime_inv, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
        dz.dragEnterEvent(ev_enter_inv)
        self.assertFalse(ev_enter_inv.isAccepted())

        # Arquivo válido (.xlsx) deve ser aceito no drop
        arq_xlsx = self.temp_dir / "servidores.xlsx"
        arq_xlsx.write_text("dummy")
        mime_ok = QMimeData()
        mime_ok.setUrls([QUrl.fromLocalFile(str(arq_xlsx))])

        ev_enter_ok = QDragEnterEvent(QPointF(5, 5), Qt.DropAction.CopyAction, mime_ok, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
        dz.dragEnterEvent(ev_enter_ok)
        self.assertTrue(ev_enter_ok.isAccepted())

        ev_drop = QDropEvent(QPointF(5, 5), Qt.DropAction.CopyAction, mime_ok, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
        dz.dropEvent(ev_drop)
        self.assertTrue(ev_drop.isAccepted())
        self.assertEqual(len(recebidos), 1)
        self.assertEqual(Path(recebidos[0][0]).name, "servidores.xlsx")

        dz.definir_carregado("Ativo: servidores.xlsx")
        self.assertEqual(dz.property("state"), "loaded")
        dz.definir_pendente()
        self.assertEqual(dz.property("state"), "empty")

    def test_log_panel_fluxo(self):
        painel = LogPanelWidget()
        cancelado = []
        painel.cancelar_solicitado.connect(lambda: cancelado.append(True))

        painel.iniciar_tarefa("Executando...", cancelavel=True)
        self.assertTrue(painel.progress_bar.isVisibleTo(painel) or not painel.isVisible())
        painel.atualizar_progresso(2, 4, "Etapa 2/4")
        self.assertEqual(painel.progress_bar.value(), 50)
        painel.registrar_log("sucesso", "Tudo certo")
        self.assertIn("[OK] Tudo certo", painel.txt_logs.toPlainText())

        painel.btn_cancelar.click()
        self.assertEqual(cancelado, [True])

        painel.finalizar_tarefa("Concluído", erro=False)
        self.assertEqual(painel.progress_bar.value(), 100)
        self.assertTrue(painel.progress_bar.isHidden())
        self.assertFalse(painel.lbl_conclusao.isHidden())
        self.assertEqual(painel.lbl_conclusao.property("nivel"), "OK")
        self.assertIn("Concluído", painel.lbl_conclusao.text())

        painel.finalizar_tarefa("Operação cancelada", erro=False, cancelado=True)
        self.assertTrue(painel.progress_bar.isHidden())
        self.assertEqual(painel.lbl_conclusao.property("nivel"), "AVISO")
        self.assertIn("Cancelado", painel.lbl_conclusao.text())

        painel.finalizar_tarefa("Falha", erro=True)
        self.assertTrue(painel.progress_bar.isHidden())
        self.assertEqual(painel.lbl_conclusao.property("nivel"), "ERRO")
        self.assertIn("Falha", painel.lbl_conclusao.text())

        painel.limpar_logs()
        self.assertTrue(painel.lbl_conclusao.isHidden())
        self.assertTrue(painel.progress_bar.isHidden())

    def test_worker_com_callbacks_e_cancelamento(self):
        logs = []
        progs = []
        resultados = []

        def tarefa(on_log=None, on_progress=None, cancel_event=None):
            on_log("info", "Iniciado")
            on_progress(1, 2, "Metade")
            on_progress(2, 2, "Fim")
            return {"ok": True, "cancelado": cancel_event.is_set()}

        worker = BaseTaskWorker(tarefa, usar_com=True)
        worker.log_emitido.connect(lambda n, m: logs.append((n, m)))
        worker.progresso_atualizado.connect(lambda a, t, d: progs.append((a, t, d)))
        worker.concluido.connect(lambda res: resultados.append(res))

        worker.start()
        self.assertTrue(worker.wait(5000))
        self.app.processEvents()

        self.assertEqual(logs, [("info", "Iniciado")])
        self.assertEqual(progs[-1], (2, 2, "Fim"))
        self.assertEqual(resultados, [{"ok": True, "cancelado": False}])

    def test_main_window_cursos_e_recursos_globais(self):
        raiz = self.temp_dir / "raiz_anm"
        staging = self.temp_dir / "staging"
        staging.mkdir()

        janela = MainWindow(raiz_dados=raiz)
        self.assertIn("ANM", janela.windowTitle())
        self.assertEqual(janela.stack_conteudo.currentWidget(), janela.pagina_vazia)

        # Cadastra recursos globais via handlers da janela
        arq_serv = staging / "Servidores_2026.xlsx"
        pd.DataFrame({"NOME SERVIDOR": ["ALICE"], "UORG": ["SGP"]}).to_excel(arq_serv, index=False)
        janela._ao_definir_servidores_global([str(arq_serv)])
        self.assertEqual(janela.drop_servidores.property("state"), "loaded")

        from pptx import Presentation
        arq_mod = staging / "Modelo_ANM.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[0])
        prs.save(arq_mod)
        janela._ao_definir_modelo_global([str(arq_mod)])
        self.assertEqual(janela.drop_modelo.property("state"), "loaded")

        # Cria dois cursos e testa seleção, filtro e 5 abas
        id1 = janela.acao_novo_curso("Curso Segurança de Barragens")
        id2 = janela.acao_novo_curso("Curso Gestão SGP")
        self.assertIsNotNone(id1)
        self.assertIsNotNone(id2)
        self.assertEqual(janela.stack_conteudo.currentWidget(), janela.pagina_curso)
        self.assertEqual(janela.tabs.count(), 5)
        self.assertEqual(janela.curso_atual_id, id2)

        # Filtro na sidebar
        janela.txt_busca_curso.setText("Barragens")
        self.assertEqual(janela.lista_cursos.count(), 1)
        janela.txt_busca_curso.setText("")
        self.assertEqual(janela.lista_cursos.count(), 2)

        # Exclui curso selecionado
        self.assertTrue(janela.acao_excluir_curso(confirmar=False))
        self.assertEqual(janela.lista_cursos.count(), 1)

        janela.close()

    def test_tab_arquivos_e_tab_config_autopreenchimento_e_edicao(self):
        from core.cursos_repo import obter_curso

        raiz = self.temp_dir / "raiz_etapa6"
        staging = self.temp_dir / "staging_etapa6"
        staging.mkdir()

        janela = MainWindow(raiz_dados=raiz)
        id_curso = janela.acao_novo_curso("Capacitação Licitações ANM")
        self.assertIsNotNone(id_curso)

        # 1. Importa lista de convidados e 2 listas de presença na Aba 1
        arq_conv = staging / "convocados_licitacoes.csv"
        arq_conv.write_text("Relatório\nData\nNome\nALICE <alice@anm.gov.br>\n", encoding="utf-8")
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])
        self.assertEqual(janela.tab_arquivos.drop_convidados.property("state"), "loaded")

        arq_d1 = staging / "dia_1.csv"
        arq_d1.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t3h 30m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )
        arq_d2 = staging / "dia_2.csv"
        arq_d2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/11/26, 2:00:00 PM\n"
            "Hora de término\t8/11/26, 6:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 30m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )
        janela.tab_arquivos._ao_importar_presencas([str(arq_d2), str(arq_d1)])

        # 2. Tabela de encontros ordenada cronologicamente com horários extraídos do 1. Resumo
        tbl = janela.tab_arquivos.tabela_encontros
        self.assertEqual(tbl.rowCount(), 2)
        self.assertEqual(tbl.item(0, 1).text(), "dia_1.csv")
        self.assertEqual(tbl.item(0, 4).text(), "08:00")
        self.assertEqual(tbl.item(0, 5).text(), "12:00")
        self.assertEqual(tbl.item(1, 1).text(), "dia_2.csv")
        self.assertEqual(tbl.item(1, 4).text(), "14:00")
        self.assertEqual(tbl.item(1, 5).text(), "18:00")

        # 3. Aba 2 recebeu automaticamente soma de tempos médios (8h) e datas (10/08 a 11/08)
        self.assertEqual(janela.tab_config.spin_carga_horaria.value(), 8.0)
        self.assertEqual(janela.tab_config.txt_data_inicio.text(), "10/08/2026")
        self.assertEqual(janela.tab_config.txt_data_fim.text(), "11/08/2026")
        self.assertEqual(janela.tab_config.txt_data_emissao.text(), "11/08/2026")

        # 4. Edição individual de horário na célula da tabela persiste no curso.json
        tbl.item(0, 4).setText("08:30")
        _, cfg_pos_h = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_pos_h.encontros[0].horario_inicio, "08:30")

        # 5. Aplicar horário para todos
        janela.tab_arquivos.txt_todos_ini.setText("09:00")
        janela.tab_arquivos.txt_todos_fim.setText("12:00")
        janela.tab_arquivos._ao_aplicar_todos()
        self.assertEqual(tbl.item(1, 4).text(), "09:00")
        self.assertEqual(tbl.item(1, 5).text(), "12:00")

        # 6. Salvar custo/e-mails ignorados na Aba 2 NÃO trava campos auto-preenchidos
        janela.tab_config.spin_custo_total.setValue(4500.0)
        janela.tab_config.txt_ignorar_emails.setPlainText("apoio@anm.gov.br")
        self.assertTrue(janela.tab_config.salvar_configuracoes())
        _, cfg_salvo = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_salvo.custo_total_em_reais, 4500.0)
        self.assertEqual(cfg_salvo.ignorar_emails, ["apoio@anm.gov.br"])
        self.assertEqual(cfg_salvo.campos_editados_manualmente, [])

        # 7. Alterar carga horária manualmente marca campo e Recalcular pelos CSVs restaura
        janela.tab_config.spin_carga_horaria.setValue(12.0)
        self.assertTrue(janela.tab_config.salvar_configuracoes())
        _, cfg_manual = obter_curso(id_curso, raiz=raiz)
        self.assertIn("carga_horaria", cfg_manual.campos_editados_manualmente)

        janela.tab_config._ao_recalcular()
        self.assertEqual(janela.tab_config.spin_carga_horaria.value(), 8.0)

        # 8. Remover uma lista atualiza tabela e campos derivados
        janela.tab_arquivos._ao_remover_presenca("dia_1.csv")
        self.assertEqual(tbl.rowCount(), 1)
        self.assertEqual(janela.tab_config.spin_carga_horaria.value(), 4.5)
        self.assertEqual(janela.tab_config.txt_data_inicio.text(), "11/08/2026")

        janela.close()

    def _aguardar_worker(self, janela: MainWindow, timeout_ms: int = 15000) -> None:
        deadline = time.monotonic() + (timeout_ms / 1000.0)
        while time.monotonic() < deadline:
            self.app.processEvents()
            w = janela._worker_ativo
            if w is None:
                self.app.processEvents()
                return
            if w.isRunning():
                w.wait(50)
            else:
                self.app.processEvents()
                time.sleep(0.01)
        self.fail("Timeout aguardando conclusão de worker na MainWindow.")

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

    def test_etapa7_fluxo_completo_relatorio_justificativa_certificados_e_emails(self):
        from pypdf import PdfWriter
        from pptx import Presentation
        from pptx.util import Inches
        from PySide6.QtWidgets import QDialog, QMessageBox
        import core.certificados as cert_mod
        from core.cursos_repo import obter_curso
        import core.emails as email_mod
        from gui.tabs.tab_relatorio import _DialogJustificativa

        raiz = self.temp_dir / "raiz_etapa7"
        staging = self.temp_dir / "staging_etapa7"
        staging.mkdir()

        # Prepara recursos globais: servidores.xlsx e modelo.pptx
        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "BRUNO SOUZA"],
            "UORG": ["SGP", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "bruno@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_modelo = staging / "modelo_anm.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        tb.text_frame.text = "Certificado <<NOME>> - <<CURSO>>"
        prs.save(arq_modelo)

        janela = MainWindow(raiz_dados=raiz)
        self.assertEqual(janela.tabs.count(), 5)

        janela._ao_definir_servidores_global([str(arq_serv)])
        janela._ao_definir_modelo_global([str(arq_modelo)])

        id_curso = janela.acao_novo_curso("Treinamento Segurança de Barragens")
        self.assertIsNotNone(id_curso)

        # Importa convidados + 2 presenças (Alice presente nos 2 dias, Bruno ausente no dia 2)
        arq_conv = staging / "convocados.csv"
        arq_conv.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "BRUNO SOUZA <bruno@anm.gov.br>\n",
            encoding="utf-8",
        )
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])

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
        janela.tab_arquivos._ao_importar_presencas([str(arq_d1), str(arq_d2)])

        # 1. Aba 3: Gera relatório inicial (Alice APTO, Bruno Ausente dia 2 / NÃO APTO)
        janela.tab_relatorio.acao_gerar_relatorio()
        with patch.object(QMessageBox, "critical", side_effect=lambda _p, t, m: self.fail(f"CRIT: {t}: {m}")), \
             patch.object(QMessageBox, "warning", side_effect=lambda _p, t, m: self.fail(f"WARN: {t}: {m}")):
            self._aguardar_worker(janela)

            self.assertTrue(janela.tab_relatorio.btn_abrir_excel.isEnabled())
            self.assertIn("Aptos: 1", janela.tab_relatorio.lbl_resumo.text())
            self.assertIn("Não aptos: 1", janela.tab_relatorio.lbl_resumo.text())

            tbl_m = janela.tab_relatorio.tabela_matriz
            self.assertEqual(tbl_m.rowCount(), 2)
            self.assertEqual(tbl_m.item(0, 0).text(), "ALICE SILVA")
            self.assertIn("APTO", tbl_m.item(0, 7).text())
            self.assertEqual(tbl_m.item(1, 0).text(), "BRUNO SOUZA")
            self.assertIn("Ausente", tbl_m.item(1, 3).text())
            self.assertIn("NÃO APTO", tbl_m.item(1, 7).text())

            # Aba 4 já recebeu atualização automática (somente Alice apta)
            self.assertEqual(janela.tab_certificados.tabela.rowCount(), 1)
            self.assertEqual(janela.tab_certificados.tabela.item(0, 0).text(), "ALICE SILVA")

            # 2. Aba 3: Justifica falta do Bruno no encontro 2 via duplo clique simulando diálogo
            def _fake_exec_just(dlg_self):
                dlg_self.txt_motivo.setText("Atestado médico")
                dlg_self._ao_confirmar()
                return dlg_self.result()

            with patch.object(_DialogJustificativa, "exec", _fake_exec_just):
                janela.tab_relatorio.tabela_matriz.setCurrentCell(1, 3)
                janela.tab_relatorio._ao_clicar_justificar()
                self._aguardar_worker(janela)

            _, cfg_just = obter_curso(id_curso, raiz=raiz)
            self.assertEqual(len(cfg_just.justificativas), 1)
            self.assertEqual(cfg_just.justificativas[0].arquivo_encontro, "dia_2.csv")
            self.assertEqual(cfg_just.justificativas[0].tempo_abonado_segundos, 4 * 3600)

            self.assertIn("Aptos: 2", janela.tab_relatorio.lbl_resumo.text())
            self.assertIn("Justificado", tbl_m.item(1, 3).text())
            self.assertIn("APTO", tbl_m.item(1, 7).text())
            self.assertEqual(janela.tab_certificados.tabela.rowCount(), 2)

            # 3. Aba 4: Emissão unificada sem 3 rádios + visualização/download individual por pessoa
            self.assertFalse(hasattr(janela.tab_certificados, "rb_completo"))
            self.assertFalse(hasattr(janela.tab_certificados, "rb_individuais"))
            self.assertFalse(hasattr(janela.tab_certificados, "rb_juntar"))
            self.assertEqual(janela.tab_certificados.tabela.item(0, 6).text(), "Pendente")

            def _fake_gerar_pdf_pessoa(linha, **kwargs):
                out = Path(kwargs["pasta_pdf"]) / f"CERT_{cert_mod.nome_seguro_arquivo(linha['Nome'])}.pdf"
                out.parent.mkdir(parents=True, exist_ok=True)
                wr = PdfWriter()
                wr.add_blank_page(width=200, height=140)
                with open(out, "wb") as f:
                    wr.write(f)
                return out

            fake_ppt = MagicMock()
            fake_pres = MagicMock()
            fake_pres.Slides.Count = 1

            def _fake_save_as(caminho_dest, _fmt=24):
                p = Presentation()
                p.slides.add_slide(p.slide_layouts[6])
                p.save(caminho_dest)

            fake_pres.SaveAs.side_effect = _fake_save_as
            fake_ppt.Presentations.Open.return_value = fake_pres

            import core.diagnostico as diag_mod
            ok_ppt = diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "Pronto.")
            ok_rec = diag_mod.StatusItemDiagnostico("recursos", "Arquivos e Permissões", "OK", "Pronto.")
            with patch.object(cert_mod.win32, "Dispatch", return_value=fake_ppt), \
                 patch.object(cert_mod, "gerar_pdf_pessoa", side_effect=_fake_gerar_pdf_pessoa), \
                 patch("gui.tabs.tab_certificados.verificar_powerpoint", return_value=ok_ppt), \
                 patch("gui.tabs.tab_certificados.verificar_recursos_sistema", return_value=ok_rec):
                janela.tab_certificados.acao_executar()
                self._aguardar_worker(janela)

            self.assertTrue(janela.tab_certificados.btn_abrir_pdf.isEnabled())
            self.assertTrue(janela.tab_certificados.btn_abrir_ppt.isEnabled())
            self.assertTrue(janela.tab_certificados._caminho_pdf_junto.exists())
            self.assertTrue(janela.tab_certificados._caminho_ppt_junto.exists())

            acoes_alice = janela.tab_certificados.tabela.cellWidget(0, 6)
            self.assertIsNotNone(acoes_alice)
            self.assertEqual([b.text() for b in acoes_alice.botoes], ["Ver", "Baixar..."])

            import gui.tabs.tab_certificados as tab_cert_mod
            with patch.object(tab_cert_mod, "abrir_no_sistema") as mock_abrir, \
                 patch.object(tab_cert_mod, "salvar_copia_como") as mock_salvar:
                acoes_alice.botoes[0].click()
                janela.tab_certificados._ao_duplo_clique_linha(0, 0)
                acoes_alice.botoes[1].click()
                self.assertEqual(mock_abrir.call_count, 2)
                self.assertIn("CERT_ALICE_SILVA.pdf", str(mock_abrir.call_args[0][1]))
                mock_salvar.assert_called_once()
                self.assertIn("CERT_ALICE_SILVA.pdf", str(mock_salvar.call_args[0][1]))

            # 4. Aba 5: Teste Outlook + Disparo em Lote com mock COM Outlook
            self.assertEqual(janela.tab_emails.cmb_participante_teste.count(), 2)
            self.assertEqual(janela.tab_emails.tabela_envio.rowCount(), 2)
            self.assertEqual(janela.tab_emails.tabela_envio.item(0, 2).text(), "PRONTO")
            self.assertTrue(janela.tab_emails.btn_enviar_todos.isEnabled())
            self.assertTrue(janela.tab_emails.btn_teste_outlook.isEnabled())

            fake_outlook = MagicMock()
            fake_mail_itens = []

            def _criar_item(_tipo):
                m = MagicMock()
                fake_mail_itens.append(m)
                return m

            fake_outlook.CreateItem.side_effect = _criar_item

            with patch.object(email_mod, "conectar_outlook", return_value=fake_outlook):
                janela.tab_emails.acao_teste_outlook()
                self._aguardar_worker(janela)
                self.assertEqual(len(fake_mail_itens), 1)
                fake_mail_itens[0].Display.assert_called_once()

                with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
                    janela.tab_emails.acao_enviar_todos()
                    self._aguardar_worker(janela)

            # 1 teste Display + 2 envios em lote
            self.assertEqual(len(fake_mail_itens), 3)
            fake_mail_itens[1].Send.assert_called_once()
            fake_mail_itens[2].Send.assert_called_once()
            self.assertEqual(janela.tab_emails.tabela_envio.rowCount(), 2)
            self.assertEqual(janela.tab_emails.tabela_envio.item(0, 2).text(), "ENVIADO")
            self.assertEqual(janela.tab_emails.tabela_envio.item(1, 2).text(), "ENVIADO")
            self.assertTrue(janela.tab_emails.btn_abrir_log.isEnabled())

        janela.close()

    def test_integracao_borda_troca_abas_exclusao_ultimo_curso_e_relatorio_desatualizado(self):
        from pptx import Presentation
        from PySide6.QtWidgets import QMessageBox
        from core.app_paths import obter_caminho_app_config
        from core.config import carregar_app_config
        from core.cursos_repo import extrair_metadados_resumo_presenca, obter_curso

        raiz = self.temp_dir / "raiz_bordas"
        staging = self.temp_dir / "staging_bordas"
        staging.mkdir()

        # 1. CSV curto com início/término no mesmo minuto (08:00) não gera janela inválida (fim <= ini)
        arq_curto = staging / "dia_1_curto.csv"
        arq_curto.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 8:00:00 AM\n"
            "Duração da reunião\t0s\n"
            "Tempo médio de participação\t1h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t1h 0m 0s\n",
            encoding="utf-16",
        )
        meta_curta = extrair_metadados_resumo_presenca(arq_curto)
        self.assertEqual(meta_curta.horario_inicio, "08:00")
        self.assertEqual(meta_curta.horario_fim, "")

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA"],
            "UORG": ["SGP"],
            "EMAIL": ["alice@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_mod = staging / "modelo.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(arq_mod)

        arq_conv = staging / "conv.csv"
        arq_conv.write_text("Relatório\nData\nNome\nALICE SILVA <alice@anm.gov.br>\n", encoding="utf-8")

        janela = MainWindow(raiz_dados=raiz)
        janela._ao_definir_servidores_global([str(arq_serv)])
        janela._ao_definir_modelo_global([str(arq_mod)])
        id_curso = janela.acao_novo_curso("Curso Bordas")
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])
        janela.tab_arquivos._ao_importar_presencas([str(arq_curto)])

        # 2. Editar Aba 2 e trocar direto para Aba 3 salva automaticamente sem perder alterações
        janela.tabs.setCurrentIndex(1)
        janela.tab_config.spin_custo_total.setValue(3200.0)
        self.assertTrue(janela.tab_config.tem_alteracoes_nao_salvas())
        janela.tabs.setCurrentIndex(2)
        _, cfg_auto = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_auto.custo_total_em_reais, 3200.0)

        with patch.object(QMessageBox, "critical", side_effect=lambda _p, t, m: self.fail(f"CRIT: {t}: {m}")):
            janela.tab_relatorio.acao_gerar_relatorio()
            self._aguardar_worker(janela)

        # 3. Adicionar nova lista após relatório alerta relatório desatualizado e bloqueia justificativa antiga
        arq_d2 = staging / "dia_2.csv"
        arq_d2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/11/26, 8:00:00 AM\n"
            "Hora de término\t8/11/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )
        janela.tab_arquivos._ao_importar_presencas([str(arq_d2)])
        self.assertIn("Listas alteradas", janela.tab_relatorio.lbl_resumo.text())

        with patch.object(QMessageBox, "warning") as mock_warn:
            janela.tab_relatorio._ao_duplo_clique_celula(0, 2)
            mock_warn.assert_called_once()
            self.assertIn("desatualizado", mock_warn.call_args[0][1].lower())

        # 4. Excluir único curso limpa último ID persistido e referências das abas
        self.assertTrue(janela.acao_excluir_curso(confirmar=False))
        self.assertEqual(carregar_app_config(obter_caminho_app_config(raiz)).ultimo_curso_id, "")
        self.assertIsNone(janela.tab_relatorio._pasta_curso)
        self.assertIsNone(janela.tab_emails._pasta_curso)

        janela.close()

    def test_tema_claro_icones_spinbox_e_largura_minima_colunas_tabela(self):
        from PySide6.QtWidgets import QTableWidget, QTableWidgetItem
        from gui.theme import ajustar_colunas_tabela, construir_qss_anm, _resolver_pasta_assets_gui

        assets_dir = _resolver_pasta_assets_gui()
        self.assertTrue((assets_dir / "arrow_up.png").exists())
        self.assertTrue((assets_dir / "arrow_down.png").exists())

        qss = construir_qss_anm()
        self.assertIn("arrow_up.png", qss)
        self.assertIn("arrow_down.png", qss)
        self.assertIn("QScrollBar:vertical", qss)
        self.assertIn("#ScrollAreaContent", qss)

        # Tabela simulando Aba 3 com 6 encontros em janela estreita (980px): Nome não é esmagado
        tbl = QTableWidget(1, 12)
        tbl.setFixedWidth(700)
        tbl.setHorizontalHeaderLabels(
            ["Nome", "E-mail"] + [f"Encontro {i} — 2{i}/09/2026" for i in range(1, 7)] + ["Presenças", "CH Total", "% CH", "Situação"]
        )
        tbl.setItem(0, 0, QTableWidgetItem("JOAO PEDRO VASCONCELOS ALBUQUERQUE"))
        tbl.setItem(0, 1, QTableWidgetItem("joao.albuquerque@anm.gov.br"))
        mins = {0: 250, 1: 200}
        for i in range(2, 8):
            mins[i] = 175
        ajustar_colunas_tabela(tbl, larguras_minimas=mins, col_expandir=0)
        self.assertGreaterEqual(tbl.columnWidth(0), 250)
        self.assertGreaterEqual(tbl.columnWidth(2), 175)

        from gui.tabs.tab_relatorio import TabRelatorioWidget
        tab_rel = TabRelatorioWidget(lambda *_a, **_k: None, self.temp_dir)
        tab_rel.resize(900, 420)
        tab_rel.show()
        QApplication.processEvents()
        self.assertEqual(tab_rel.btn_gerar.geometry().left(), tab_rel.btn_abrir_excel.geometry().left())
        self.assertEqual(tab_rel.btn_gerar.geometry().right(), tab_rel.btn_salvar_copia.geometry().right())
        tab_rel.close()

    def test_melhorias_horarios_flexiveis_calendario_validacao_e_corpo_expansivel(self):
        from datetime import time as dt_time
        from PySide6.QtCore import QDate
        from core.config import normalizar_data_flexivel, parse_time
        from core.cursos_repo import obter_curso

        # 1. Parsing flexível de horários e datas
        self.assertEqual(parse_time("8"), dt_time(8, 0))
        self.assertEqual(parse_time("14"), dt_time(14, 0))
        self.assertEqual(parse_time("830"), dt_time(8, 30))
        self.assertEqual(parse_time("0830"), dt_time(8, 30))
        self.assertEqual(parse_time("8h30"), dt_time(8, 30))
        self.assertEqual(parse_time("18h"), dt_time(18, 0))
        self.assertEqual(parse_time("14.45"), dt_time(14, 45))
        self.assertEqual(parse_time("8 AM"), dt_time(8, 0))
        self.assertEqual(parse_time("2 PM"), dt_time(14, 0))
        for inv in ("25:00", "08:60", "9999", "abc", ""):
            with self.assertRaises(ValueError):
                parse_time(inv)

        self.assertEqual(normalizar_data_flexivel("21092026"), "21/09/2026")
        self.assertEqual(normalizar_data_flexivel("21/9/26"), "21/09/2026")
        self.assertEqual(normalizar_data_flexivel("2026-09-21"), "21/09/2026")
        self.assertEqual(normalizar_data_flexivel(""), "")
        with self.assertRaises(ValueError):
            normalizar_data_flexivel("32/13/2026")

        raiz = self.temp_dir / "raiz_ux"
        staging = self.temp_dir / "staging_ux"
        staging.mkdir()
        arq_d1 = staging / "dia_1.csv"
        arq_d1.write_text(
            "1. Resumo\n"
            "Hora de início\t9/21/26, 8:00:00 AM\n"
            "Hora de término\t9/21/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )

        janela = MainWindow(raiz_dados=raiz)
        id_curso = janela.acao_novo_curso("Curso Melhorias UX")
        janela.tab_arquivos._ao_importar_presencas([str(arq_d1)])

        # 2. Aba 1: campos em lote e tabela formatam horários naturais automaticamente
        janela.tab_arquivos.txt_todos_ini.setText("830")
        janela.tab_arquivos._normalizar_campo_lote(janela.tab_arquivos.txt_todos_ini)
        janela.tab_arquivos.txt_todos_fim.setText("12h")
        janela.tab_arquivos._normalizar_campo_lote(janela.tab_arquivos.txt_todos_fim)
        self.assertEqual(janela.tab_arquivos.txt_todos_ini.text(), "08:30")
        self.assertEqual(janela.tab_arquivos.txt_todos_fim.text(), "12:00")

        tbl = janela.tab_arquivos.tabela_encontros
        tbl.item(0, 4).setText("9")
        tbl.item(0, 5).setText("1730")
        self.assertEqual(tbl.item(0, 4).text(), "09:00")
        self.assertEqual(tbl.item(0, 5).text(), "17:30")
        _, cfg_h = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_h.encontros[0].horario_inicio, "09:00")
        self.assertEqual(cfg_h.encontros[0].horario_fim, "17:30")

        # 3. Aba 2: calendário popup, digitação flexível de data e validação em tempo real
        janela.tabs.setCurrentIndex(1)
        janela.show()
        self.app.processEvents()

        janela.tab_config.txt_data_inicio.abrir_calendario()
        self.assertIsNotNone(janela.tab_config.txt_data_inicio._popup)
        self.assertTrue(janela.tab_config.txt_data_inicio._popup.isVisible())
        janela.tab_config.txt_data_inicio._ao_selecionar_no_calendario(QDate(2026, 9, 20))
        self.assertEqual(janela.tab_config.txt_data_inicio.text(), "20/09/2026")

        # Data Fim anterior a Data Início deve marcar erro visual em tempo real
        janela.tab_config.txt_data_fim.setText("15/09/2026")
        self.app.processEvents()
        self.assertEqual(janela.tab_config.txt_data_fim.line_edit.property("invalid"), "true")
        self.assertIn("anterior", janela.tab_config.lbl_validacao_gerais.text().lower())

        # Corrigindo via formato compacto e limpando via botão do calendário
        janela.tab_config.txt_data_fim.setText("25092026")
        janela.tab_config.txt_data_fim._ao_finalizar_edicao()
        self.assertEqual(janela.tab_config.txt_data_fim.text(), "25/09/2026")
        self.assertEqual(janela.tab_config.txt_data_fim.line_edit.property("invalid"), "false")
        self.assertIn("válidos", janela.tab_config.lbl_validacao_gerais.text().lower())

        janela.tab_config.txt_data_fim.abrir_calendario()
        janela.tab_config.txt_data_fim._ao_limpar_data()
        self.assertEqual(janela.tab_config.txt_data_fim.text(), "")

        # 4. Aba 2 agora foca em Dados e Critérios; Corpo do e-mail fica na Aba 5 e cresce dinamicamente
        self.assertEqual(janela.tabs.tabText(1), "2. Dados e Critérios")
        self.assertFalse(hasattr(janela.tab_config, "txt_corpo_email"))
        janela.tabs.setCurrentIndex(4)
        self.app.processEvents()
        h_inicial = janela.tab_emails.txt_corpo_email.height()
        texto_longo = "\n".join([f"Linha complementar {i} sobre o certificado do curso." for i in range(1, 25)])
        janela.tab_emails.txt_corpo_email.setPlainText(texto_longo)
        self.app.processEvents()
        h_expandido = janela.tab_emails.txt_corpo_email.height()
        self.assertGreater(h_expandido, h_inicial + 150)

        janela.close()

    def test_campos_guiados_impedem_digitacao_invalida_e_autocorrigem(self):
        from PySide6.QtCore import QDate, QEvent
        from PySide6.QtGui import QFocusEvent
        from PySide6.QtTest import QTest
        from PySide6.QtWidgets import QMessageBox
        from core.config import (
            corrigir_data_automatica,
            corrigir_horario_automatico,
            corrigir_intervalo_horarios,
        )
        from gui.tabs.tab_relatorio import _DialogJustificativa
        from gui.widgets.date_input import CampoDataWidget
        from gui.widgets.email_input import CampoEmailLineEdit
        from gui.widgets.time_input import CampoHorarioLineEdit

        # 1. Regras de autocorreção pura
        self.assertEqual(corrigir_data_automatica("35/15/2026"), "31/12/2026")
        self.assertEqual(corrigir_data_automatica("31/02/2026"), "28/02/2026")
        self.assertEqual(corrigir_data_automatica("29/02/2024"), "29/02/2024")
        self.assertEqual(corrigir_data_automatica("00/00/2026"), "01/01/2026")
        self.assertEqual(corrigir_data_automatica("abc", fallback="10/08/2026"), "10/08/2026")

        self.assertEqual(corrigir_horario_automatico("25:75"), "23:59")
        self.assertEqual(corrigir_horario_automatico("9999"), "23:59")
        self.assertEqual(corrigir_horario_automatico("08:"), "08:00")
        self.assertEqual(corrigir_horario_automatico("830"), "08:30")
        self.assertEqual(corrigir_horario_automatico("abc", fallback="08:00"), "08:00")
        self.assertEqual(corrigir_intervalo_horarios("14:00", "12:00", duracao_padrao_min=240), ("14:00", "18:00"))

        # 2. Simulação de digitação humana com letras e valores absurdos
        campo_hora = CampoHorarioLineEdit()
        campo_hora.show()
        self.app.processEvents()
        QTest.keyClicks(campo_hora, "abc830")
        self.assertEqual(campo_hora.text(), "08:30")
        campo_hora.clear()
        QTest.keyClicks(campo_hora, "xyz2590")
        campo_hora.corrigir_agora()
        self.assertEqual(campo_hora.text(), "23:59")
        campo_hora.close()

        campo_data = CampoDataWidget()
        campo_data.show()
        self.app.processEvents()
        QTest.keyClicks(campo_data.line_edit, "abc31022026")
        self.assertEqual(campo_data.text(), "28/02/2026")
        campo_data.close()

        campo_email = CampoEmailLineEdit()
        campo_email.show()
        self.app.processEvents()
        QTest.keyClicks(campo_email, "joao silva!@anm.gov.br")
        self.assertEqual(campo_email.text(), "joaosilva@anm.gov.br")
        campo_email.close()

        dlg_just = _DialogJustificativa("ALICE", "Dia 1", tempo_sugerido_seg=3600)
        dlg_just.show()
        self.app.processEvents()
        QTest.keyClicks(dlg_just.txt_tempo, "abcdef")
        self.assertEqual(dlg_just.obter_tempo_segundos(), 3600)
        dlg_just.close()

        # 3. Fluxo integrado na janela sem exibir QMessageBox.warning ao editar errado
        raiz = self.temp_dir / "raiz_guiado"
        staging = self.temp_dir / "staging_guiado"
        staging.mkdir()
        arq_d1 = staging / "dia_1.csv"
        arq_d1.write_text(
            "1. Resumo\n"
            "Hora de início\t9/21/26, 8:00:00 AM\n"
            "Hora de término\t9/21/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )

        janela = MainWindow(raiz_dados=raiz)
        janela.acao_novo_curso("Curso Guiado ANM")
        janela.tab_arquivos._ao_importar_presencas([str(arq_d1)])

        with patch.object(QMessageBox, "warning", side_effect=lambda _p, t, m: self.fail(f"WARN inesperado: {t}: {m}")):
            # Setas visíveis na Aba 1 (tabela e lote) incrementam 15 min e sincronizam com item/JSON
            tbl = janela.tab_arquivos.tabela_encontros
            w_ini = tbl.cellWidget(0, 4)
            w_fim = tbl.cellWidget(0, 5)
            self.assertIsNotNone(w_ini)
            self.assertTrue(w_ini.btn_subir.isVisibleTo(tbl) or w_ini.btn_subir.isEnabled())
            w_ini.btn_subir.click()
            self.assertEqual(tbl.item(0, 4).text(), "08:15")
            w_fim.btn_descer.click()
            self.assertEqual(tbl.item(0, 5).text(), "11:45")

            # Ao mudar início de 08:15 para 14:00 (com fim em 11:45), ajusta intervalo automaticamente
            tbl.item(0, 4).setText("14:00")
            self.assertEqual(tbl.item(0, 4).text(), "14:00")
            self.assertEqual(tbl.item(0, 5).text(), "17:30")

            # Lote com campos vazios ou apenas um preenchido NÃO habilita e NÃO apaga horários da tabela
            janela.tab_arquivos.txt_todos_ini.clear()
            janela.tab_arquivos.txt_todos_fim.clear()
            self.assertFalse(janela.tab_arquivos.btn_aplicar_todos.isEnabled())
            janela.tab_arquivos._ao_aplicar_todos()
            self.assertEqual(tbl.item(0, 4).text(), "14:00")
            self.assertEqual(tbl.item(0, 5).text(), "17:30")

            janela.tab_arquivos.txt_todos_ini.setText("08:00")
            self.assertFalse(janela.tab_arquivos.btn_aplicar_todos.isEnabled())
            janela.tab_arquivos._ao_aplicar_todos()
            self.assertEqual(tbl.item(0, 4).text(), "14:00")

            # Em lote invertido, ajusta fim automaticamente para manter intervalo válido
            janela.tab_arquivos.txt_todos_ini.setText("25:70")
            janela.tab_arquivos.txt_todos_fim.setText("09:00")
            janela.tab_arquivos._ao_aplicar_todos()
            self.assertEqual(janela.tab_arquivos.txt_todos_ini.text(), "23:00")
            self.assertEqual(janela.tab_arquivos.txt_todos_fim.text(), "23:59")

            # Recalcular pelos CSVs na Aba 2 e na Aba 1 NÃO apaga Custo total do curso alterado pelo usuário
            janela.tab_config.spin_custo_total.setValue(4500.0)
            janela.tab_config.spin_carga_horaria.setValue(12.0)
            janela.tab_config._ao_recalcular()
            self.assertEqual(janela.tab_config.spin_custo_total.value(), 4500.0)
            self.assertEqual(janela.tab_config.spin_carga_horaria.value(), 4.0)

            janela.tab_config.spin_custo_total.setValue(5250.0)
            janela.tab_arquivos._ao_recalcular_resumos()
            self.assertEqual(janela.tab_config.spin_custo_total.value(), 5250.0)

            # Na Aba 2: calendário de Data Fim bloqueia anteriores à Data Início e corrigir ao sair ajusta para Início
            janela.tab_config.txt_data_inicio.setText("20/09/2026")
            janela.tab_config.txt_data_fim.abrir_calendario()
            self.assertEqual(janela.tab_config.txt_data_fim._calendario.minimumDate(), QDate(2026, 9, 20))
            janela.tab_config.txt_data_fim._popup.hide()

            janela.tab_config.txt_data_fim.setText("10/09/2026")
            janela.tab_config.txt_data_fim._ao_finalizar_edicao()
            self.assertEqual(janela.tab_config.txt_data_fim.text(), "20/09/2026")

            # E-mails ignorados: adição individual, opção em lote (vários), remoção e contador
            from PySide6.QtCore import QMimeData
            ign = janela.tab_config.txt_ignorar_emails
            ign.setPlainText("")
            self.assertEqual(ign.obter_emails(), [])
            self.assertFalse(ign.btn_adicionar.isEnabled())

            QTest.keyClicks(ign.txt_novo_email, "incompleto")
            self.assertFalse(ign.btn_adicionar.isEnabled())
            ign.txt_novo_email.clear()
            QTest.keyClicks(ign.txt_novo_email, "ins trutor!@anm.gov.br")
            self.assertEqual(ign.txt_novo_email.text(), "instrutor@anm.gov.br")
            self.assertTrue(ign.btn_adicionar.isEnabled())
            ign.btn_adicionar.click()
            self.assertEqual(ign.obter_emails(), ["instrutor@anm.gov.br"])
            self.assertEqual(ign.txt_novo_email.text(), "")

            mime = QMimeData()
            mime.setText("Instrutor 2 <instrutor2@anm.gov.br>")
            ign.txt_novo_email.insertFromMimeData(mime)
            self.assertEqual(ign.txt_novo_email.text(), "instrutor2@anm.gov.br")
            ign.txt_novo_email.clear()

            from gui.widgets.email_input import _DialogLoteEmails
            dlg_lote = _DialogLoteEmails(ign.obter_emails())
            dlg_lote.txt_lote.setPlainText(
                "instrutor@anm.gov.br\n"
                "organizador1@anm.gov.br\n"
                "linha_invalida\n"
                "Apoio <apoio@anm.gov.br>"
            )
            self.assertTrue(dlg_lote.btn_confirmar.isEnabled())
            self.assertEqual(dlg_lote.emails_aprovados, ["organizador1@anm.gov.br", "apoio@anm.gov.br"])
            add_qtd, ign_qtd = ign.adicionar_em_lote(dlg_lote.txt_lote.toPlainText())
            self.assertEqual(add_qtd, 2)
            self.assertEqual(ign_qtd, 2)
            self.assertEqual(
                ign.obter_emails(),
                ["instrutor@anm.gov.br", "organizador1@anm.gov.br", "apoio@anm.gov.br"],
            )
            self.assertEqual(janela.tab_config.lbl_qtd_ignorados.text(), "3 cadastrado(s)")
            dlg_lote.close()

            ign.remover_email("organizador1@anm.gov.br")
            self.assertEqual(ign.obter_emails(), ["instrutor@anm.gov.br", "apoio@anm.gov.br"])

            # Compatibilidade de texto + persistência mesmo após recalcular CSVs
            ign.setPlainText("Apoio <apoio@anm.gov.br>, apoio@anm.gov.br")
            ign.focusOutEvent(QFocusEvent(QEvent.Type.FocusOut))
            self.assertEqual(ign.toPlainText(), "apoio@anm.gov.br")

            janela.tab_emails.txt_corpo_email.setPlainText("")
            self.assertFalse(janela.tab_emails.btn_salvar_email.isEnabled())
            janela.tab_emails.txt_corpo_email.setPlainText("Mensagem restaurada.")

            # Selecionar pessoas das listas (Convidados, Presenças e Servidores) sem digitar e-mail
            arq_conv_sel = staging / "conv_sel.csv"
            arq_conv_sel.write_text(
                "Relatório\nData\nNome\n"
                "MÁRCIA ALVES <marcia@anm.gov.br>\n"
                "APOIO TÉCNICO <apoio@anm.gov.br>\n",
                encoding="utf-8",
            )
            janela.tab_arquivos._ao_importar_convidados([str(arq_conv_sel)])
            arq_pres_sel = staging / "dia_sel.csv"
            arq_pres_sel.write_text(
                "1. Resumo\nHora de início\t9/22/26, 8:00:00 AM\nHora de término\t9/22/26, 12:00:00 PM\n"
                "2. Participantes\nNome\tEmail\tDuração da Reunião\n"
                "João Pedro\tjoao.pedro@anm.gov.br\t4h 0m 0s\n",
                encoding="utf-16",
            )
            janela.tab_arquivos._ao_importar_presencas([str(arq_pres_sel)])

            arq_serv_sel = staging / "serv_sel.xlsx"
            pd.DataFrame({
                "NOME SERVIDOR": ["CARLOS PEREIRA"],
                "UORG": ["SGP"],
                "EMAIL": ["carlos.pereira@anm.gov.br"],
            }).to_excel(arq_serv_sel, index=False)
            janela._ao_definir_servidores_global([str(arq_serv_sel)])

            participantes = janela.tab_config._listar_participantes_das_listas()
            emails_disp = {p["email"] for p in participantes}
            self.assertIn("marcia@anm.gov.br", emails_disp)
            self.assertIn("joao.pedro@anm.gov.br", emails_disp)
            self.assertIn("carlos.pereira@anm.gov.br", emails_disp)

            from PySide6.QtWidgets import QDialog
            from gui.widgets.email_input import _DialogSelecionarDasListas

            dlg_sel = _DialogSelecionarDasListas(participantes, ign.obter_emails())
            dlg_sel.txt_busca.setText("marcia")
            self.assertEqual(dlg_sel.tabela_pessoas.rowCount(), 1)
            dlg_sel._ao_clicar_linha(0, 1)
            self.assertEqual(dlg_sel.obter_emails_selecionados(), ["marcia@anm.gov.br"])

            # Trocar filtro/escopo preserva seleção anterior e já-ignorado fica bloqueado
            dlg_sel.txt_busca.setText("")
            dlg_sel.cmb_escopo.setCurrentIndex(1)
            dlg_sel.txt_busca.setText("carlos")
            dlg_sel._ao_clicar_linha(0, 1)
            selecionados = set(dlg_sel.obter_emails_selecionados())
            self.assertEqual(selecionados, {"marcia@anm.gov.br", "carlos.pereira@anm.gov.br"})
            dlg_sel.close()

            with patch.object(_DialogSelecionarDasListas, "exec", return_value=QDialog.DialogCode.Accepted), \
                 patch.object(_DialogSelecionarDasListas, "obter_emails_selecionados", return_value=["marcia@anm.gov.br", "carlos.pereira@anm.gov.br"]):
                ign._ao_clicar_selecionar_listas()

            self.assertEqual(
                ign.obter_emails(),
                ["apoio@anm.gov.br", "marcia@anm.gov.br", "carlos.pereira@anm.gov.br"],
            )
            # Tabela de ignorados exibe coluna Nome e E-mail juntos
            self.assertEqual(ign.tabela.columnCount(), 3)
            self.assertEqual(ign.tabela.item(1, 0).text(), "MARCIA ALVES")
            self.assertEqual(ign.tabela.item(1, 1).text(), "marcia@anm.gov.br")
            self.assertEqual(ign.tabela.item(2, 0).text(), "CARLOS PEREIRA")
            self.assertEqual(ign.tabela.item(2, 1).text(), "carlos.pereira@anm.gov.br")
            ign.adicionar_email("visitante@externo.org")
            self.assertIn("não encontrado", ign.tabela.item(3, 0).text().lower())
            self.assertEqual(ign.tabela.item(3, 1).text(), "visitante@externo.org")

            # Botões 'Remover' em tabelas usam container centralizado compacto (não colado nas bordas)
            btn_wrap_tab1 = tbl.cellWidget(0, 6)
            self.assertTrue(hasattr(btn_wrap_tab1, "botao"))
            self.assertEqual(btn_wrap_tab1.botao.height(), 26)
            btn_wrap_ign = ign.tabela.cellWidget(0, 2)
            self.assertTrue(hasattr(btn_wrap_ign, "botao"))
            self.assertEqual(btn_wrap_ign.botao.height(), 26)

        janela.close()

    def test_diagnostico_header_modal_e_bloqueios_abas_4_e_5(self):
        from PySide6.QtWidgets import QMessageBox
        from pptx import Presentation
        import core.diagnostico as diag_mod
        from core.cursos_repo import definir_modelo_global, obter_pasta_saida_curso
        from gui.widgets.diagnostico_dialog import DialogDiagnosticoAmbiente

        raiz = self.temp_dir / "dados_diag"
        staging = self.temp_dir / "staging_diag"
        staging.mkdir(parents=True, exist_ok=True)

        relatorio_erro = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico(
                    chave="powerpoint",
                    nome="Microsoft PowerPoint",
                    nivel="ERRO",
                    resumo="Microsoft PowerPoint Desktop não encontrado.",
                    orientacao="Instale o Microsoft PowerPoint Desktop.",
                ),
                diag_mod.StatusItemDiagnostico(
                    chave="outlook",
                    nome="Microsoft Outlook Clássico",
                    nivel="ERRO",
                    resumo="O 'Novo Outlook' está ativo.",
                    orientacao=diag_mod.ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO,
                ),
                diag_mod.StatusItemDiagnostico(
                    chave="conta_outlook",
                    nome="Conta / Login do Outlook",
                    nivel="ERRO",
                    resumo="Conta em modo Offline.",
                    orientacao="Desative 'Trabalhar Offline'.",
                ),
                diag_mod.StatusItemDiagnostico(
                    chave="recursos",
                    nome="Arquivos e Permissões",
                    nivel="OK",
                    resumo="Pasta gravável.",
                ),
            ],
            executado_em="30/11/2026 12:00:00",
            modo_completo=False,
        )

        relatorio_ok = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint ativo."),
                diag_mod.StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Outlook Clássico ativo."),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook",
                    "Conta / Login do Outlook",
                    "OK",
                    "Conectado e logado como: servidor@anm.gov.br",
                    detalhes={"contas": ["servidor@anm.gov.br"]},
                ),
                diag_mod.StatusItemDiagnostico("recursos", "Arquivos e Permissões", "OK", "Pasta gravável."),
            ],
            executado_em="30/11/2026 12:01:00",
            modo_completo=True,
        )

        with patch("gui.main_window.verificar_ambiente_completo", return_value=relatorio_erro):
            janela = MainWindow(raiz_dados=raiz)
            janela.show()
            QApplication.processEvents()

            # Cria curso mínimo + modelo global + participante apto simulado para acionar Abas 4 e 5
            arq_mod = staging / "modelo.pptx"
            prs = Presentation()
            prs.slides.add_slide(prs.slide_layouts[6])
            prs.save(arq_mod)
            definir_modelo_global(arq_mod, raiz=raiz)
            janela._atualizar_recursos_globais()

            from core.config import carregar_curso_json, salvar_curso_json
            janela.acao_novo_curso("Curso Diagnostico")
            cfg_diag = carregar_curso_json(janela.curso_atual_pasta / "curso.json")
            cfg_diag.carga_horaria = 10.0
            cfg_diag.data_inicio = "01/10/2026"
            cfg_diag.data_fim = "02/10/2026"
            cfg_diag.data_emissao = "05/10/2026"
            salvar_curso_json(janela.curso_atual_pasta / "curso.json", cfg_diag)
            janela.executar_diagnostico_ambiente(testar_com=False, assincrono=False)
            QApplication.processEvents()

            # 1. Header pill e banners sincronizados em estado ERRO
            self.assertEqual(janela.btn_status_ambiente.property("nivel"), "ERRO")
            self.assertIn("bloqueio", janela.btn_status_ambiente.text().lower())
            self.assertEqual(janela.tab_certificados.banner_diagnostico.nivel_atual, "ERRO")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.btn_testar.text(), "Testar PowerPoint")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.btn_detalhes.text(), "Como Resolver")
            self.assertIn("PowerPoint", janela.tab_certificados.banner_diagnostico.lbl_titulo.text())
            self.assertFalse(janela.tab_certificados.banner_diagnostico.lbl_orientacao.isHidden())
            self.assertEqual(janela.tab_emails.banner_diagnostico.nivel_atual, "ERRO")
            self.assertEqual(janela.tab_emails.banner_diagnostico.btn_testar.text(), "Testar Conexão Outlook")
            self.assertIn("Novo Outlook", janela.tab_emails.banner_diagnostico.lbl_titulo.text())
            janela.tabs.setCurrentIndex(3)
            QApplication.processEvents()
            self.assertTrue(janela.tab_certificados.banner_diagnostico.lbl_orientacao.isVisible())

            # 2. Pre-flight bloqueia emissão na Aba 4 sem iniciar worker quebrado
            df_aptos = pd.DataFrame([
                {"Nome": "ALICE SILVA", "UORG": "SGP", "Email": "alice@anm.gov.br", "Apto_Certificado": True}
            ])
            janela.tab_certificados._df_relatorio = df_aptos
            janela.tab_certificados._df_aptos = df_aptos

            with patch("gui.tabs.tab_certificados.verificar_powerpoint", return_value=relatorio_erro.obter("powerpoint")), \
                 patch("gui.tabs.tab_certificados.verificar_recursos_sistema", return_value=relatorio_erro.obter("recursos")), \
                 patch.object(QMessageBox, "warning") as mock_warn_ppt:
                janela.tab_certificados.acao_executar()
                mock_warn_ppt.assert_called_once()
                self.assertIn("PowerPoint", mock_warn_ppt.call_args[0][2])
            self.assertIsNone(janela._worker_ativo)

            # 3. Falha na conexão automática do Outlook durante o worker exibe orientação legível em PT-BR
            import core.emails as email_mod
            pasta_pdf = obter_pasta_saida_curso(janela.curso_atual_pasta) / "certificados_pdf"
            pasta_pdf.mkdir(parents=True, exist_ok=True)
            (pasta_pdf / "CERT_ALICE_SILVA.pdf").write_text("pdf")
            janela.tab_emails._df_aptos = df_aptos
            janela.tab_emails.cmb_participante_teste.clear()
            janela.tab_emails.cmb_participante_teste.addItem(
                "ALICE SILVA <alice@anm.gov.br>",
                {"nome": "ALICE SILVA", "email": "alice@anm.gov.br"},
            )

            with patch.object(
                email_mod,
                "conectar_outlook",
                side_effect=RuntimeError("Não foi possível conectar automaticamente porque o 'Novo Outlook' está ativo."),
            ), patch.object(QMessageBox, "critical") as mock_crit_out:
                janela.tab_emails.acao_teste_outlook()
                self._aguardar_worker(janela)
                mock_crit_out.assert_called_once()
                self.assertIn("Novo Outlook", mock_crit_out.call_args[0][2])
            self.assertIsNone(janela._worker_ativo)

            # 4. Modal de Diagnóstico: renderiza cards, executa teste COM OK e sincroniza toda a janela
            dlg = DialogDiagnosticoAmbiente(
                relatorio_erro,
                raiz_dados_getter=lambda: janela.raiz_dados,
                pasta_curso_getter=lambda: janela.curso_atual_pasta,
                parent=janela,
            )
            dlg.relatorio_atualizado.connect(janela._aplicar_relatorio_ambiente)
            dlg.show()
            QApplication.processEvents()

            self.assertIn("bloqueio", dlg.lbl_resumo_geral.text().lower())
            dlg.acao_copiar()
            self.assertIn("Novo Outlook", QApplication.clipboard().text())

            with patch("gui.widgets.diagnostico_dialog.verificar_ambiente_completo", return_value=relatorio_ok):
                dlg.executar_teste_com()
                prazo = time.monotonic() + 5.0
                while dlg._worker_com is not None and time.monotonic() < prazo:
                    QApplication.processEvents()
                    time.sleep(0.02)
                QApplication.processEvents()

            self.assertEqual(dlg.lbl_badge_geral.text(), "OK")
            self.assertEqual(janela.btn_status_ambiente.property("nivel"), "OK")
            self.assertEqual(janela.btn_status_ambiente.text(), "Ambiente: OK")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.nivel_atual, "OK")
            self.assertTrue(janela.tab_certificados.banner_diagnostico.isHidden())
            self.assertEqual(janela.tab_emails.banner_diagnostico.nivel_atual, "OK")
            self.assertTrue(janela.tab_emails.banner_diagnostico.isHidden())

            # 5. Semântica consistente quando apenas uma planilha Excel está aberta
            relatorio_excel_aberto = diag_mod.RelatorioDiagnosticoAmbiente(
                itens=[
                    diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint pronto."),
                    diag_mod.StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Outlook pronto."),
                    diag_mod.StatusItemDiagnostico("conta_outlook", "Conta / Login do Outlook", "OK", "Conectado."),
                    diag_mod.StatusItemDiagnostico(
                        "recursos",
                        "Recursos Globais e Pastas",
                        "AVISO",
                        "Planilha Excel aberta detectada (~$relatorio.xlsx). Feche-a antes de continuar.",
                        orientacao="Salve e feche a planilha aberta no Excel e clique em 'Reverificar Arquivos'.",
                        detalhes={"temporarios": ["~$relatorio.xlsx"]},
                    ),
                ],
                executado_em="30/11/2026 12:55:00",
                modo_completo=False,
            )
            janela._aplicar_relatorio_ambiente(relatorio_excel_aberto)
            self.assertEqual(janela.tab_certificados.banner_diagnostico.nivel_atual, "AVISO")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.btn_testar.text(), "Reverificar Arquivos")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.btn_detalhes.text(), "Ver Detalhes")
            self.assertFalse(janela.tab_certificados.banner_diagnostico._proximo_testar_com)
            with patch.object(janela, "executar_diagnostico_ambiente") as mock_diag_leve:
                janela.tab_certificados.banner_diagnostico.btn_testar.click()
                mock_diag_leve.assert_called_once_with(testar_com=False, assincrono=False)

            dlg.close()

        janela.close()

        # 6. Abertura interativa (auto_verificar_com=True) executa checagem COM automática silenciosa sem travar UI
        def _fake_check(raiz_dados=None, pasta_curso=None, testar_com=False):
            return relatorio_ok if testar_com else relatorio_excel_aberto

        with patch("gui.main_window.verificar_ambiente_completo", side_effect=_fake_check):
            janela_auto = MainWindow(raiz_dados=raiz, auto_verificar_com=True)
            prazo_auto = time.monotonic() + 3.0
            while (
                (janela_auto.relatorio_ambiente is None or not janela_auto.relatorio_ambiente.modo_completo)
                and time.monotonic() < prazo_auto
            ):
                QApplication.processEvents()
                time.sleep(0.02)
            QApplication.processEvents()

            self.assertIsNotNone(janela_auto.relatorio_ambiente)
            self.assertTrue(janela_auto.relatorio_ambiente.modo_completo)
            self.assertEqual(janela_auto.btn_status_ambiente.text(), "Ambiente: OK")
            self.assertIn("servidor@anm.gov.br", janela_auto.relatorio_ambiente.obter("conta_outlook").resumo)

            # Trocar de aba preserva o resultado COM já validado e só atualiza recursos locais
            with patch("gui.main_window.verificar_recursos_sistema", return_value=relatorio_ok.obter("recursos")):
                janela_auto.executar_diagnostico_ambiente(testar_com=False, assincrono=False)
            self.assertTrue(janela_auto.relatorio_ambiente.modo_completo)
            self.assertIn("servidor@anm.gov.br", janela_auto.relatorio_ambiente.obter("conta_outlook").resumo)
            janela_auto.close()

    def test_tab_arquivos_tabela_cresce_com_encontros_sem_scroll_interno(self):
        raiz = self.temp_dir / "dados_aba1_auto_altura"
        pasta_csvs = self.temp_dir / "csvs_encontros"
        pasta_csvs.mkdir(parents=True, exist_ok=True)

        caminhos = []
        for idx in range(1, 11):
            arq = pasta_csvs / f"encontro_{idx:02d}.csv"
            arq.write_text(
                "1. Resumo\n"
                f"Hora de início\t9/{idx}/26, 8:00:00 AM\n"
                f"Hora de término\t9/{idx}/26, 12:00:00 PM\n"
                "Duração da reunião\t4h 0m 0s\n"
                "Tempo médio de participação\t3h 40m 0s\n"
                "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
                encoding="utf-16",
            )
            caminhos.append(arq)

        janela = MainWindow(raiz_dados=raiz)
        janela.resize(1160, 740)
        janela.acao_novo_curso("Curso Tabela Expansível")
        janela.show()
        QApplication.processEvents()

        tbl = janela.tab_arquivos.tabela_encontros
        self.assertEqual(tbl.verticalScrollBarPolicy(), Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.assertFalse(tbl.verticalScrollBar().isVisible())

        janela.tab_arquivos._ao_importar_presencas([str(caminhos[0])])
        QApplication.processEvents()
        self.assertEqual(tbl.rowCount(), 1)
        alt_1 = tbl.height()

        janela.tab_arquivos._ao_importar_presencas([str(c) for c in caminhos[1:]])
        QApplication.processEvents()
        self.assertEqual(tbl.rowCount(), 10)
        alt_10 = tbl.height()

        soma_linhas = sum(tbl.rowHeight(r) for r in range(10))
        self.assertGreater(alt_10, alt_1 + 7 * 38)
        self.assertGreaterEqual(tbl.viewport().height(), soma_linhas)
        self.assertEqual(tbl.verticalScrollBar().maximum(), 0)
        self.assertFalse(tbl.verticalScrollBar().isVisible())
        self.assertTrue(janela.tab_arquivos.btn_avancar.isVisibleTo(janela.tab_arquivos))
        janela.close()

    def test_aba5_assunto_e_mensagem_antes_de_conferencia_previa_e_persiste_no_rascunho(self):
        from pptx import Presentation
        from PySide6.QtWidgets import QMessageBox
        from pypdf import PdfWriter
        import core.emails as email_mod
        from core.app_paths import obter_pasta_saida_curso
        from core.cursos_repo import obter_curso

        raiz = self.temp_dir / "dados_aba5_email"
        staging = self.temp_dir / "staging_aba5"
        staging.mkdir(parents=True, exist_ok=True)

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA"],
            "UORG": ["SGP"],
            "EMAIL": ["alice@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_mod = staging / "modelo.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(arq_mod)

        arq_conv = staging / "conv.csv"
        arq_conv.write_text("Relatório\nData\nNome\nALICE SILVA <alice@anm.gov.br>\n", encoding="utf-8")

        arq_pres = staging / "dia_1.csv"
        arq_pres.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n",
            encoding="utf-16",
        )

        janela = MainWindow(raiz_dados=raiz)
        janela.resize(1180, 780)
        janela._ao_definir_servidores_global([str(arq_serv)])
        janela._ao_definir_modelo_global([str(arq_mod)])
        id_curso = janela.acao_novo_curso("Curso Mensagem na Aba 5")
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])
        janela.tab_arquivos._ao_importar_presencas([str(arq_pres)])
        with patch.object(QMessageBox, "warning", side_effect=lambda _p, t, m: self.fail(f"WARN: {t}: {m}")), \
             patch.object(QMessageBox, "critical", side_effect=lambda _p, t, m: self.fail(f"CRIT: {t}: {m}")):
            janela.tab_relatorio.acao_gerar_relatorio()
            self._aguardar_worker(janela)

        pasta_pdf = obter_pasta_saida_curso(janela.curso_atual_pasta) / "certificados_pdf"
        pasta_pdf.mkdir(parents=True, exist_ok=True)
        pdf_alice = pasta_pdf / "CERT_ALICE_SILVA.pdf"
        wr = PdfWriter()
        wr.add_blank_page(width=200, height=140)
        with open(pdf_alice, "wb") as f:
            wr.write(f)
        janela.tab_emails.atualizar_dados()

        janela.tabs.setCurrentIndex(4)
        janela.show()
        QApplication.processEvents()

        self.assertEqual(janela.tabs.tabText(1), "2. Dados e Critérios")
        self.assertEqual(janela.tab_arquivos.btn_avancar.text(), "Avançar para Dados e Critérios →")
        self.assertLess(janela.tab_emails.card_email.y(), janela.tab_emails.card_teste.y())
        self.assertLess(janela.tab_emails.card_teste.y(), janela.tab_emails.card_envio.y())

        # Corpo vazio bloqueia envio e conferência
        janela.tab_emails.txt_corpo_email.setPlainText("")
        self.assertFalse(janela.tab_emails.btn_salvar_email.isEnabled())
        self.assertFalse(janela.tab_emails.btn_teste_outlook.isEnabled())
        self.assertFalse(janela.tab_emails.btn_enviar_todos.isEnabled())
        self.assertTrue(janela.tab_emails.lbl_validacao_email.isVisibleTo(janela.tab_emails))

        # Edição direta na Aba 5 persiste automaticamente ao abrir rascunho de teste no Outlook
        janela.tab_emails.txt_assunto_email.setText("Certificado ANM - {CURSO}")
        janela.tab_emails.txt_corpo_email.setPlainText("Prezado(a) {nome}, segue seu certificado do {CURSO}.")
        self.assertTrue(janela.tab_emails.btn_salvar_email.isEnabled())
        self.assertTrue(janela.tab_emails.btn_teste_outlook.isEnabled())
        self.assertTrue(janela.tab_emails.btn_enviar_todos.isEnabled())

        fake_outlook = MagicMock()
        fake_mail = MagicMock()
        fake_outlook.CreateItem.return_value = fake_mail
        with patch.object(email_mod, "conectar_outlook", return_value=fake_outlook):
            janela.tab_emails.acao_teste_outlook()
            self._aguardar_worker(janela)

        self.assertEqual(fake_mail.Subject, "Certificado ANM - Curso Mensagem na Aba 5")
        self.assertEqual(fake_mail.Body, "Prezado(a) ALICE SILVA, segue seu certificado do Curso Mensagem na Aba 5.")
        _, cfg_salva = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_salva.assunto_email, "Certificado ANM - {CURSO}")
        self.assertEqual(cfg_salva.corpo_email, "Prezado(a) {nome}, segue seu certificado do {CURSO}.")

        # Alteração na Aba 5 também salva automaticamente ao trocar de aba
        janela.tab_emails.txt_assunto_email.setText("Assunto Atualizado - {CURSO}")
        janela.tabs.setCurrentIndex(0)
        _, cfg_troca = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_troca.assunto_email, "Assunto Atualizado - {CURSO}")
        janela.close()

    def test_tab_config_separa_criterios_e_emails_ignorados_e_bloqueia_scroll_campos(self):
        from PySide6.QtCore import QPoint
        from PySide6.QtGui import QWheelEvent
        from PySide6.QtTest import QTest
        from gui.tabs.tab_config import TabConfigWidget
        from gui.widgets.time_input import CampoDuracaoTimeEdit

        tab = TabConfigWidget()
        tab.resize(900, 720)
        tab.show()
        QApplication.processEvents()

        # 1. Critérios de Aprovação e E-mails Ignorados ficam em cards distintos na mesma aba
        self.assertIsNot(tab.card_criterios, tab.card_ignorados)
        self.assertIs(tab.spin_pct_carga.parentWidget(), tab.card_criterios)
        for lbl_exp, trecho in (
            (tab.lbl_exp_carga, "carga horária"),
            (tab.lbl_exp_freq, "encontros"),
            (tab.lbl_exp_perm, "reunião"),
        ):
            self.assertIs(lbl_exp.parentWidget(), tab.card_criterios)
            self.assertTrue(lbl_exp.isVisibleTo(tab.card_criterios))
            self.assertIn(trecho, lbl_exp.text().lower())
        self.assertLess(tab.spin_pct_carga.y(), tab.lbl_exp_carga.y())
        self.assertLess(tab.spin_pct_encontros.y(), tab.lbl_exp_freq.y())
        self.assertLess(tab.spin_tempo_min.y(), tab.lbl_exp_perm.y())
        self.assertIs(tab.txt_ignorar_emails.parentWidget(), tab.card_ignorados)
        self.assertLess(tab.card_gerais.y(), tab.card_criterios.y())
        self.assertLess(tab.card_criterios.y(), tab.card_ignorados.y())

        # 2. Roda do mouse NÃO altera nenhum campo numérico nem duração, mas setas/teclas continuam funcionando
        tab.spin_carga_horaria.setValue(20.0)
        tab.spin_custo_total.setValue(1000.0)
        tab.spin_pct_carga.setValue(75)
        tab.spin_pct_encontros.setValue(80)
        tab.spin_tempo_min.setValue(30)

        campos_numericos = [
            (tab.spin_carga_horaria, 20.0, 21.0),
            (tab.spin_custo_total, 1000.0, 1001.0),
            (tab.spin_pct_carga, 75, 76),
            (tab.spin_pct_encontros, 80, 81),
            (tab.spin_tempo_min, 30, 31),
        ]
        for campo, val_ini, val_esperado_seta in campos_numericos:
            campo.setFocus()
            ev_wheel = QWheelEvent(
                QPointF(10, 10),
                QPointF(10, 10),
                QPoint(0, 120),
                QPoint(0, 120),
                Qt.MouseButton.NoButton,
                Qt.KeyboardModifier.NoModifier,
                Qt.ScrollPhase.NoScrollPhase,
                False,
            )
            QApplication.sendEvent(campo, ev_wheel)
            self.assertFalse(ev_wheel.isAccepted())
            self.assertEqual(campo.value(), val_ini)

            QTest.keyClick(campo, Qt.Key.Key_Up)
            self.assertEqual(campo.value(), val_esperado_seta)

        duracao = CampoDuracaoTimeEdit(segundos_iniciais=3600)
        duracao.show()
        duracao.setFocus()
        ev_wheel_dur = QWheelEvent(
            QPointF(10, 10),
            QPointF(10, 10),
            QPoint(0, 120),
            QPoint(0, 120),
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
            Qt.ScrollPhase.NoScrollPhase,
            False,
        )
        QApplication.sendEvent(duracao, ev_wheel_dur)
        self.assertFalse(ev_wheel_dur.isAccepted())
        self.assertEqual(duracao.obter_segundos(), 3600)
        duracao.stepUp()
        self.assertGreater(duracao.obter_segundos(), 3600)

        # 3. Card E-mails Ignorados cresce conforme a quantidade de pessoas, sem scroll na tabela
        ign_w = tab.txt_ignorar_emails
        self.assertEqual(ign_w.tabela.verticalScrollBarPolicy(), Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        ign_w.definir_emails(["pessoa1@anm.gov.br"])
        for _ in range(4):
            QApplication.processEvents()
        alt_card_1 = tab.card_ignorados.height()
        alt_tbl_1 = ign_w.tabela.height()

        ign_w.definir_emails([f"pessoa{i}@anm.gov.br" for i in range(1, 9)])
        for _ in range(4):
            QApplication.processEvents()
        alt_card_8 = tab.card_ignorados.height()
        alt_tbl_8 = ign_w.tabela.height()

        soma_linhas_ign = sum(ign_w.tabela.rowHeight(r) for r in range(8))
        self.assertGreater(alt_tbl_8, alt_tbl_1 + 5 * 38)
        self.assertGreater(alt_card_8, alt_card_1 + 5 * 38)
        self.assertGreaterEqual(ign_w.tabela.viewport().height(), soma_linhas_ign)
        self.assertEqual(ign_w.tabela.verticalScrollBar().maximum(), 0)
        self.assertFalse(ign_w.tabela.verticalScrollBar().isVisible())

        duracao.close()
        tab.close()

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

    def test_tab_certificados_expandir_visualizacao_e_busca(self):
        from core.app_paths import obter_pasta_saida_curso
        from core.cursos_repo import criar_curso
        from gui.tabs.tab_certificados import TabCertificadosWidget, _DialogCertificadosExpandido

        raiz = self.temp_dir / "dados_certs_expandido"
        pasta_curso, cfg = criar_curso("Curso Certificados Ampliado", raiz=raiz)
        pasta_saida = obter_pasta_saida_curso(pasta_curso)
        pasta_rel = pasta_saida / "relatorio_presencas"
        pasta_pdf = pasta_saida / "certificados_pdf"
        pasta_rel.mkdir(parents=True, exist_ok=True)
        pasta_pdf.mkdir(parents=True, exist_ok=True)

        nomes = [f"Servidor Teste {i:02d}" for i in range(1, 13)]
        emails = [f"servidor{i:02d}@anm.gov.br" for i in range(1, 13)]
        aptos = ["APTO" if i <= 9 else "NÃO APTO" for i in range(1, 13)]
        df_rel = pd.DataFrame({
            "Nome": nomes,
            "UORG": ["SGP" if i % 2 == 0 else "DIF" for i in range(1, 13)],
            "Email": emails,
            "Presenças": ["3 de 3" if i <= 9 else "1 de 3" for i in range(1, 13)],
            "CH Total": ["12h 00m 00s" if i <= 9 else "04h 00m 00s" for i in range(1, 13)],
            "Apto por CH": aptos,
        })
        df_rel.to_excel(pasta_rel / "relatorio.xlsx", index=False)
        (pasta_pdf / "CERT_SERVIDOR_TESTE_01.pdf").write_text("pdf", encoding="utf-8")

        tab = TabCertificadosWidget(executar_worker_fn=lambda *a, **k: None, raiz_dados=raiz)
        self.assertFalse(tab.btn_expandir.isEnabled())
        tab.carregar_curso(pasta_curso, cfg)
        self.assertTrue(tab.btn_expandir.isEnabled())
        self.assertEqual(tab.cmb_filtro.currentIndex(), 0)
        self.assertEqual(tab.tabela.rowCount(), 9)
        self.assertEqual(tab.lbl_contagem.text(), "(9 de 12 exibidos)")

        # Aplica filtro "Todos" e busca específica antes de expandir
        tab.cmb_filtro.setCurrentIndex(2)
        self.assertEqual(tab.tabela.rowCount(), 12)
        self.assertEqual(tab.lbl_contagem.text(), "(12 participante(s))")
        tab.txt_busca.setText("Teste 01")
        self.assertEqual(tab.tabela.rowCount(), 1)
        self.assertEqual(tab.lbl_contagem.text(), "(1 de 12 exibidos)")

        import gui.tabs.tab_certificados as tab_cert_mod

        def _fake_exec_exp(dlg_self):
            self.assertEqual(dlg_self.painel.cmb_filtro.currentIndex(), 2)
            self.assertEqual(dlg_self.painel.txt_busca.text(), "Teste 01")
            self.assertEqual(dlg_self.painel.tabela.rowCount(), 1)
            acoes = dlg_self.painel.tabela.cellWidget(0, 6)
            self.assertIsNotNone(acoes)
            with patch.object(tab_cert_mod, "abrir_no_sistema") as mock_abrir, \
                 patch.object(tab_cert_mod, "salvar_copia_como") as mock_salvar:
                acoes.botoes[0].click()
                acoes.botoes[1].click()
                mock_abrir.assert_called_once()
                self.assertIs(mock_abrir.call_args[0][0], dlg_self)
                self.assertIn("CERT_SERVIDOR_TESTE_01.pdf", str(mock_abrir.call_args[0][1]))
                mock_salvar.assert_called_once()
                self.assertIs(mock_salvar.call_args[0][0], dlg_self)
                self.assertIn("CERT_SERVIDOR_TESTE_01.pdf", str(mock_salvar.call_args[0][1]))
            # Altera filtro/busca no diálogo expandido e confirma sincronização ao fechar
            dlg_self.painel.cmb_filtro.setCurrentIndex(1)
            dlg_self.painel.txt_busca.setText("")
            return 1

        with patch.object(_DialogCertificadosExpandido, "exec", _fake_exec_exp):
            tab.btn_expandir.click()

        self.assertEqual(tab.cmb_filtro.currentIndex(), 1)
        self.assertEqual(tab.txt_busca.text(), "")
        self.assertEqual(tab.tabela.rowCount(), 3)
        self.assertEqual(tab.lbl_contagem.text(), "(3 de 12 exibidos)")
        self.assertIsNone(tab._dlg_expandido)

        # Em janelas largas/maximizadas, a soma das colunas preenche toda a largura útil sem sobra à direita
        tab.resize(1560, 760)
        tab.show()
        self.app.processEvents()
        self.app.processEvents()
        soma_cols = sum(tab.tabela.columnWidth(c) for c in range(tab.tabela.columnCount()))
        self.assertGreaterEqual(soma_cols, tab.tabela.viewport().width() - 2)
        tab.close()

    def test_tab_emails_expandir_visualizacao_e_busca_disparo_massa(self):
        from core.app_paths import obter_pasta_saida_curso
        from core.cursos_repo import criar_curso
        from gui.tabs.tab_emails import TabEmailsWidget, _DialogEnvioExpandido

        raiz = self.temp_dir / "dados_emails_expandido"
        pasta_curso, cfg = criar_curso("Curso Envio Ampliado", raiz=raiz)
        pasta_saida = obter_pasta_saida_curso(pasta_curso)
        pasta_rel = pasta_saida / "relatorio_presencas"
        pasta_pdf = pasta_saida / "certificados_pdf"
        pasta_rel.mkdir(parents=True, exist_ok=True)
        pasta_pdf.mkdir(parents=True, exist_ok=True)

        pd.DataFrame({
            "Nome": ["Alice Oliveira", "Bruno Santos", "Camila Costa"],
            "UORG": ["SGP", "DIF", "SRM"],
            "Email": ["alice@anm.gov.br", "", "camila@anm.gov.br"],
            "Presenças": ["4", "4", "4"],
            "CH Total": ["16h", "16h", "16h"],
            "Apto por CH": ["APTO", "APTO", "APTO"],
        }).to_excel(pasta_rel / "relatorio.xlsx", index=False)
        (pasta_pdf / "CERT_ALICE_OLIVEIRA.pdf").write_text("pdf", encoding="utf-8")

        tab = TabEmailsWidget(executar_worker_fn=lambda *a, **k: None)
        self.assertFalse(tab.btn_expandir.isEnabled())
        tab.carregar_curso(pasta_curso, cfg)
        self.assertTrue(tab.btn_expandir.isEnabled())
        self.assertEqual(tab.tabela_envio.rowCount(), 3)
        self.assertEqual(tab.lbl_contagem_envio.text(), "(3 destinatário(s))")
        self.assertEqual(tab.tabela_envio.item(0, 2).text(), "PRONTO")
        self.assertEqual(tab.tabela_envio.item(1, 2).text(), "SEM E-MAIL")
        self.assertEqual(tab.tabela_envio.item(2, 2).text(), "SEM PDF")

        # Filtra "Pendências / Falhas" e busca "Bruno" antes de expandir
        tab.cmb_filtro_envio.setCurrentIndex(2)
        self.assertEqual(tab.tabela_envio.rowCount(), 2)
        tab.txt_busca_envio.setText("Bruno")
        self.assertEqual(tab.tabela_envio.rowCount(), 1)
        self.assertEqual(tab.lbl_contagem_envio.text(), "(1 de 3 exibidos)")

        def _fake_exec_exp(dlg_self):
            self.assertEqual(dlg_self.painel.cmb_filtro.currentIndex(), 2)
            self.assertEqual(dlg_self.painel.txt_busca.text(), "Bruno")
            self.assertEqual(dlg_self.painel.tabela_envio.rowCount(), 1)
            self.assertTrue(dlg_self.painel.btn_enviar_todos.isEnabled())
            dlg_self.painel.cmb_filtro.setCurrentIndex(1)
            dlg_self.painel.txt_busca.setText("")
            return 1

        with patch.object(_DialogEnvioExpandido, "exec", _fake_exec_exp):
            tab.btn_expandir.click()

        self.assertEqual(tab.cmb_filtro_envio.currentIndex(), 1)
        self.assertEqual(tab.txt_busca_envio.text(), "")
        self.assertEqual(tab.tabela_envio.rowCount(), 1)
        self.assertEqual(tab.tabela_envio.item(0, 0).text(), "Alice Oliveira")
        self.assertIsNone(tab._dlg_expandido)
        tab.close()

    def test_botoes_salvar_feedback_visual_tab_config_e_tab_emails(self):
        from core.cursos_repo import criar_curso, salvar_curso

        raiz = self.temp_dir / "dados_save_feedback"
        pasta_curso, cfg = criar_curso("Curso Teste Feedback Salvar", raiz=raiz)
        cfg.carga_horaria = 12
        cfg.data_inicio = "10/08/2026"
        cfg.data_fim = "12/08/2026"
        cfg.data_emissao = "12/08/2026"
        salvar_curso(pasta_curso, cfg)

        janela = MainWindow(raiz_dados=raiz, auto_verificar_com=False)
        janela._carregar_lista_cursos(id_preferido=pasta_curso.name)
        janela.show()
        self.app.processEvents()

        # Estado inicial limpo na Aba 2
        cfg_tab = janela.tab_config
        self.assertEqual(cfg_tab.btn_salvar.objectName(), "SuccessOutlineButton")
        self.assertEqual(cfg_tab.btn_salvar.text(), "Salvar Configurações")
        self.assertTrue(cfg_tab.lbl_feedback_salvar.isHidden())

        # Ao editar campo de critérios ou custo, acende pendente ('sujo')
        cfg_tab.spin_pct_carga.setValue(80)
        self.assertEqual(cfg_tab.btn_salvar.objectName(), "SuccessSolidButton")
        self.assertIn("*", cfg_tab.btn_salvar.text())
        self.assertFalse(cfg_tab.lbl_feedback_salvar.isHidden())
        self.assertEqual(cfg_tab.lbl_feedback_salvar.property("estado"), "sujo")
        self.assertIn("Alterações não salvas", cfg_tab.lbl_feedback_salvar.text())

        # Ao clicar em salvar, o indicativo de pendência some imediatamente e exibe confirmação breve '✓ Salvo!'
        cfg_tab.btn_salvar.click()
        self.assertEqual(cfg_tab.btn_salvar.text(), "✓ Salvo!")
        self.assertEqual(cfg_tab.btn_salvar.objectName(), "SuccessSolidButton")
        self.assertTrue(cfg_tab.lbl_feedback_salvar.isHidden())
        self.assertIn("salvas", janela.log_panel.lbl_status.text().lower())

        # Ao expirar flash temporário, volta ao estado limpo tradicional sem horário ou badge residual
        cfg_tab._ctrl_salvar._ao_expirar_flash()
        self.assertEqual(cfg_tab.btn_salvar.text(), "Salvar Configurações")
        self.assertEqual(cfg_tab.btn_salvar.objectName(), "SuccessOutlineButton")
        self.assertTrue(cfg_tab.lbl_feedback_salvar.isHidden())

        # Mesmo comportamento na Aba 5 (Salvar Mensagem)
        em_tab = janela.tab_emails
        janela.tabs.setCurrentIndex(4)
        self.assertEqual(em_tab.btn_salvar_email.objectName(), "SuccessOutlineButton")
        self.assertTrue(em_tab.lbl_feedback_salvar.isHidden())

        em_tab.txt_assunto_email.setText("Certificado Especial - {CURSO}")
        self.assertEqual(em_tab.btn_salvar_email.objectName(), "SuccessSolidButton")
        self.assertEqual(em_tab.lbl_feedback_salvar.property("estado"), "sujo")
        self.assertIn("Alterações não salvas", em_tab.lbl_feedback_salvar.text())

        em_tab.btn_salvar_email.click()
        self.assertEqual(em_tab.btn_salvar_email.text(), "✓ Salvo!")
        self.assertTrue(em_tab.lbl_feedback_salvar.isHidden())
        self.assertIn("salvos", janela.log_panel.lbl_status.text().lower())

        em_tab._ctrl_salvar_email._ao_expirar_flash()
        self.assertEqual(em_tab.btn_salvar_email.text(), "Salvar Mensagem")
        self.assertEqual(em_tab.btn_salvar_email.objectName(), "SuccessOutlineButton")
        self.assertTrue(em_tab.lbl_feedback_salvar.isHidden())

        # Em Conferência Prévia, roda do mouse NÃO altera o destinatário selecionado
        from PySide6.QtCore import QPoint
        from PySide6.QtGui import QWheelEvent
        from PySide6.QtTest import QTest

        em_tab.cmb_participante_teste.addItem("Alice <alice@anm.gov.br>", {"nome": "Alice", "email": "alice@anm.gov.br"})
        em_tab.cmb_participante_teste.addItem("Bruno <bruno@anm.gov.br>", {"nome": "Bruno", "email": "bruno@anm.gov.br"})
        em_tab.cmb_participante_teste.setCurrentIndex(0)
        em_tab.cmb_participante_teste.setFocus()
        ev_wheel = QWheelEvent(
            QPointF(10, 10),
            QPointF(10, 10),
            QPoint(0, -120),
            QPoint(0, -120),
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
            Qt.ScrollPhase.NoScrollPhase,
            False,
        )
        em_tab.cmb_participante_teste.wheelEvent(ev_wheel)
        self.assertFalse(ev_wheel.isAccepted())
        self.assertEqual(em_tab.cmb_participante_teste.currentIndex(), 0)
        QTest.keyClick(em_tab.cmb_participante_teste, Qt.Key.Key_Down)
        self.assertEqual(em_tab.cmb_participante_teste.currentIndex(), 1)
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
        janela.tab_emails.txt_assunto_email.setText("Novo Assunto - {CURSO}")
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


if __name__ == "__main__":
    unittest.main()
