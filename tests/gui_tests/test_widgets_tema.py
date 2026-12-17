"""Testes de interface para widgets base, tema claro e campos guiados."""

from pathlib import Path
import sys

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

from tests.gui_tests._gui_fixtures import GuiTestCase

import unittest
from unittest.mock import patch

import pandas as pd
from PySide6.QtCore import QMimeData, QPointF, Qt, QUrl
from PySide6.QtGui import QDragEnterEvent, QDropEvent
from PySide6.QtWidgets import QApplication, QDialog

from gui.main_window import MainWindow
from gui.widgets.drop_zone import DropZoneWidget
from gui.widgets.email_dialogs import _DialogSelecionarDasListas
from gui.widgets.log_panel import LogPanelWidget
from gui.workers import BaseTaskWorker


class TestWidgetsTema(GuiTestCase):
    def test_dialogo_selecionar_das_listas_redimensiona_tabela_e_controles(self):
        dialogo = _DialogSelecionarDasListas(
            [{"nome": "Maria Alves", "email": "maria@anm.gov.br", "do_curso": True}],
            [],
        )
        self.addCleanup(dialogo.close)
        self.assertTrue(dialogo.windowFlags() & Qt.WindowType.WindowMaximizeButtonHint)
        self.assertFalse(dialogo.windowFlags() & Qt.WindowType.WindowMinimizeButtonHint)
        dialogo.show()
        self.app.processEvents()
        dialogo.btn_marcar_visiveis.click()

        tabela = dialogo.tabela_pessoas
        tamanho_inicial = tabela.size()
        largura_nome_inicial = tabela.columnWidth(1)
        largura_busca_inicial = dialogo.txt_busca.width()

        dialogo.resize(dialogo.width() + 200, dialogo.height() + 120)
        self.app.processEvents()

        self.assertGreater(tabela.width(), tamanho_inicial.width())
        self.assertGreater(tabela.height(), tamanho_inicial.height())
        self.assertGreater(tabela.columnWidth(1), largura_nome_inicial)
        self.assertGreater(dialogo.txt_busca.width(), largura_busca_inicial)
        self.assertTrue(dialogo.btn_confirmar.isVisible())
        self.assertEqual(dialogo.obter_emails_selecionados(), ["maria@anm.gov.br"])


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
        self.assertEqual(corrigir_intervalo_horarios("14:00", "12:00", duracao_padrao_min=240), ("14:00:00", "18:00:00"))

        # 2. Simulação de digitação humana com letras e valores absurdos
        campo_hora = CampoHorarioLineEdit()
        campo_hora.show()
        self.app.processEvents()
        QTest.keyClicks(campo_hora, "abc830")
        self.assertEqual(campo_hora.text(), "08:30")
        campo_hora.clear()
        QTest.keyClicks(campo_hora, "xyz2590")
        campo_hora.corrigir_agora()
        self.assertEqual(campo_hora.text(), "23:59:00")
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
            self.assertEqual(tbl.item(0, 4).text(), "08:15:00")
            w_fim.btn_descer.click()
            self.assertEqual(tbl.item(0, 5).text(), "11:45:00")

            # Ao mudar início de 08:15 para 14:00 (com fim em 11:45), ajusta intervalo automaticamente
            tbl.item(0, 4).setText("14:00")
            self.assertEqual(tbl.item(0, 4).text(), "14:00:00")
            self.assertEqual(tbl.item(0, 5).text(), "17:30:00")

            # Lote com campos vazios ou apenas um preenchido NÃO habilita e NÃO apaga horários da tabela
            janela.tab_arquivos.txt_todos_ini.clear()
            janela.tab_arquivos.txt_todos_fim.clear()
            self.assertFalse(janela.tab_arquivos.btn_aplicar_todos.isEnabled())
            janela.tab_arquivos._ao_aplicar_todos()
            self.assertEqual(tbl.item(0, 4).text(), "14:00:00")
            self.assertEqual(tbl.item(0, 5).text(), "17:30:00")

            janela.tab_arquivos.txt_todos_ini.setText("08:00")
            self.assertFalse(janela.tab_arquivos.btn_aplicar_todos.isEnabled())
            janela.tab_arquivos._ao_aplicar_todos()
            self.assertEqual(tbl.item(0, 4).text(), "14:00:00")

            # Em lote invertido, ajusta fim automaticamente para manter intervalo válido
            janela.tab_arquivos.txt_todos_ini.setText("25:70")
            janela.tab_arquivos.txt_todos_fim.setText("09:00")
            janela.tab_arquivos._ao_aplicar_todos()
            self.assertEqual(janela.tab_arquivos.txt_todos_ini.text(), "23:59:00")
            self.assertEqual(janela.tab_arquivos.txt_todos_fim.text(), "23:59:59")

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


if __name__ == "__main__":
    unittest.main()
