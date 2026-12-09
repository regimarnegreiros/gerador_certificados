"""Testes unitários para o script de build e configuração PyInstaller."""

from contextlib import redirect_stderr, redirect_stdout
import io
import os
from pathlib import Path
import zipfile
from unittest.mock import MagicMock, patch
import unittest

from tests._fixtures import DIRETORIO_RAIZ, TempDirTestCase
import build_executavel


class TestParseArgsBuild(unittest.TestCase):
    """Testa interpretação das flags CLI de build_executavel."""

    def test_padrao_sem_argumentos_usa_onedir(self):
        args = build_executavel.parse_args([])
        self.assertEqual(args.modo, "onedir")
        self.assertFalse(args.no_clean)

    def test_flag_onedir(self):
        args = build_executavel.parse_args(["--onedir"])
        self.assertEqual(args.modo, "onedir")
        self.assertFalse(args.no_clean)

    def test_flag_onefile(self):
        args = build_executavel.parse_args(["--onefile"])
        self.assertEqual(args.modo, "onefile")
        self.assertFalse(args.no_clean)

    def test_flag_onefile_com_no_clean(self):
        args = build_executavel.parse_args(["--onefile", "--no-clean"])
        self.assertEqual(args.modo, "onefile")
        self.assertTrue(args.no_clean)

    def test_flags_mutuamente_exclusivas(self):
        buf_err = io.StringIO()
        with redirect_stderr(buf_err):
            with self.assertRaises(SystemExit):
                build_executavel.parse_args(["--onedir", "--onefile"])

    def test_flag_all(self):
        args = build_executavel.parse_args(["--all"])
        self.assertEqual(args.modo, "all")
        self.assertFalse(args.no_clean)

    def test_flag_all_com_no_clean(self):
        args = build_executavel.parse_args(["--all", "--no-clean"])
        self.assertEqual(args.modo, "all")
        self.assertTrue(args.no_clean)

    def test_flag_all_mutuamente_exclusiva_com_onedir_e_onefile(self):
        for outra in ("--onedir", "--onefile"):
            with self.subTest(outra=outra):
                with redirect_stderr(io.StringIO()):
                    with self.assertRaises(SystemExit):
                        build_executavel.parse_args(["--all", outra])


class TestCaminhosELimpezaBuild(TempDirTestCase):
    """Testa geração de caminhos e limpeza isolada entre modos."""

    def test_obter_caminhos_build_onedir(self):
        caminhos = build_executavel.obter_caminhos_build("onedir", self.temp_dir)
        self.assertEqual(caminhos["workpath"], self.temp_dir / "build" / "gerador_certificados_onedir")
        self.assertEqual(caminhos["distpath"], self.temp_dir / "dist")
        self.assertEqual(caminhos["saida"], self.temp_dir / "dist" / "GeradorCertificadosANM")
        self.assertEqual(
            caminhos["exe_destino"],
            self.temp_dir / "dist" / "GeradorCertificadosANM" / "GeradorCertificadosANM.exe",
        )

    def test_obter_caminhos_build_onefile(self):
        caminhos = build_executavel.obter_caminhos_build("onefile", self.temp_dir)
        self.assertEqual(caminhos["workpath"], self.temp_dir / "build" / "gerador_certificados_onefile")
        self.assertEqual(caminhos["distpath"], self.temp_dir / "dist")
        self.assertEqual(caminhos["saida"], self.temp_dir / "dist" / "GeradorCertificadosANM.exe")
        self.assertEqual(caminhos["exe_destino"], self.temp_dir / "dist" / "GeradorCertificadosANM.exe")

    def test_compactar_pasta_onedir_gera_zip_com_pasta_raiz(self):
        pasta = self.temp_dir / "dist" / "GeradorCertificadosANM"
        (pasta / "_internal").mkdir(parents=True)
        (pasta / "GeradorCertificadosANM.exe").write_bytes(b"exe")
        (pasta / "_internal" / "dep.dll").write_bytes(b"dll")
        zip_dest = build_executavel.obter_caminho_zip_onedir(self.temp_dir)

        res = build_executavel.compactar_pasta_onedir(pasta, zip_dest)

        self.assertEqual(res, zip_dest)
        self.assertTrue(pasta.is_dir())
        with zipfile.ZipFile(zip_dest) as zf:
            nomes = zf.namelist()
            self.assertIn("GeradorCertificadosANM/GeradorCertificadosANM.exe", nomes)
            self.assertIn("GeradorCertificadosANM/_internal/dep.dll", nomes)
            self.assertEqual(zf.getinfo(nomes[0]).compress_type, zipfile.ZIP_DEFLATED)

    def test_obter_caminhos_build_modo_invalido_levanta_erro(self):
        with self.assertRaises(ValueError):
            build_executavel.obter_caminhos_build("invalido", self.temp_dir)

    def _criar_artefatos_ambos_modos(self):
        caminhos_dir = build_executavel.obter_caminhos_build("onedir", self.temp_dir)
        caminhos_file = build_executavel.obter_caminhos_build("onefile", self.temp_dir)

        caminhos_dir["workpath"].mkdir(parents=True, exist_ok=True)
        (caminhos_dir["workpath"] / "cache.txt").write_text("dir", encoding="utf-8")
        caminhos_dir["saida"].mkdir(parents=True, exist_ok=True)
        caminhos_dir["exe_destino"].write_bytes(b"exe-dir")

        caminhos_file["workpath"].mkdir(parents=True, exist_ok=True)
        (caminhos_file["workpath"] / "cache.txt").write_text("file", encoding="utf-8")
        caminhos_file["distpath"].mkdir(parents=True, exist_ok=True)
        caminhos_file["exe_destino"].write_bytes(b"exe-file")

        return caminhos_dir, caminhos_file

    def test_limpar_onedir_preserva_onefile(self):
        caminhos_dir, caminhos_file = self._criar_artefatos_ambos_modos()

        build_executavel.limpar_artefatos_modo(caminhos_dir["workpath"], caminhos_dir["saida"])

        self.assertFalse(caminhos_dir["workpath"].exists())
        self.assertFalse(caminhos_dir["saida"].exists())
        self.assertTrue(caminhos_file["workpath"].exists())
        self.assertTrue(caminhos_file["exe_destino"].exists())

    def test_limpar_onefile_preserva_onedir(self):
        caminhos_dir, caminhos_file = self._criar_artefatos_ambos_modos()

        build_executavel.limpar_artefatos_modo(caminhos_file["workpath"], caminhos_file["saida"])

        self.assertFalse(caminhos_file["workpath"].exists())
        self.assertFalse(caminhos_file["exe_destino"].exists())
        self.assertTrue(caminhos_dir["workpath"].exists())
        self.assertTrue(caminhos_dir["exe_destino"].exists())


class TestMainBuildExecutavel(TempDirTestCase):
    """Testa orquestração da função main com PyInstaller mockado."""

    def test_main_onedir_e_onefile_passam_env_e_paths_corretos(self):
        spec_fake = self.temp_dir / "gerador_certificados.spec"
        spec_fake.write_text("# spec fake\n", encoding="utf-8")

        for modo in ("onedir", "onefile"):
            with self.subTest(modo=modo):
                caminhos = build_executavel.obter_caminhos_build(modo, self.temp_dir)
                capturado = {}

                def fake_run(cmd, cwd=None, env=None):
                    capturado["cmd"] = cmd
                    capturado["cwd"] = cwd
                    capturado["env"] = env
                    caminhos["exe_destino"].parent.mkdir(parents=True, exist_ok=True)
                    caminhos["exe_destino"].write_bytes(b"MZ-fake")
                    return MagicMock(returncode=0)

                buf_out = io.StringIO()
                with (
                    patch.object(build_executavel, "DIRETORIO_RAIZ", self.temp_dir),
                    patch.object(build_executavel, "SPEC_PATH", spec_fake),
                    patch.object(build_executavel.subprocess, "run", side_effect=fake_run),
                    redirect_stdout(buf_out),
                ):
                    rc = build_executavel.main([f"--{modo}"])

                self.assertEqual(rc, 0)
                self.assertEqual(capturado["cwd"], str(self.temp_dir))
                self.assertEqual(capturado["env"]["PYINSTALLER_MODE"], modo)
                self.assertIn("--workpath", capturado["cmd"])
                idx_work = capturado["cmd"].index("--workpath")
                self.assertEqual(capturado["cmd"][idx_work + 1], str(caminhos["workpath"]))
                idx_dist = capturado["cmd"].index("--distpath")
                self.assertEqual(capturado["cmd"][idx_dist + 1], str(caminhos["distpath"]))
                self.assertIn("--clean", capturado["cmd"])
                self.assertEqual(capturado["cmd"][-1], str(spec_fake))
                self.assertTrue(caminhos["exe_destino"].exists())
                self.assertFalse((self.temp_dir / "dist" / "GeradorCertificadosANM.zip").exists())

    def test_main_all_compila_onedir_e_onefile_em_sequencia(self):
        spec_fake = self.temp_dir / "gerador_certificados.spec"
        spec_fake.write_text("# spec fake\n", encoding="utf-8")
        chamadas = []

        def fake_run(cmd, cwd=None, env=None):
            modo = env["PYINSTALLER_MODE"]
            caminhos = build_executavel.obter_caminhos_build(modo, self.temp_dir)
            chamadas.append((modo, cmd))
            caminhos["exe_destino"].parent.mkdir(parents=True, exist_ok=True)
            caminhos["exe_destino"].write_bytes(b"MZ-fake")
            return MagicMock(returncode=0)

        with (
            patch.object(build_executavel, "DIRETORIO_RAIZ", self.temp_dir),
            patch.object(build_executavel, "SPEC_PATH", spec_fake),
            patch.object(build_executavel.subprocess, "run", side_effect=fake_run),
            redirect_stdout(io.StringIO()),
        ):
            rc = build_executavel.main(["--all"])

        self.assertEqual(rc, 0)
        self.assertEqual([m for m, _ in chamadas], ["onedir", "onefile"])
        for modo, cmd in chamadas:
            caminhos = build_executavel.obter_caminhos_build(modo, self.temp_dir)
            idx_work = cmd.index("--workpath")
            self.assertEqual(cmd[idx_work + 1], str(caminhos["workpath"]))
            self.assertTrue(caminhos["exe_destino"].exists())

        dist = self.temp_dir / "dist"
        self.assertTrue((dist / "GeradorCertificadosANM").is_dir())
        self.assertTrue((dist / "GeradorCertificadosANM.exe").is_file())
        zip_path = dist / "GeradorCertificadosANM.zip"
        self.assertTrue(zip_path.is_file())
        with zipfile.ZipFile(zip_path) as zf:
            self.assertIn("GeradorCertificadosANM/GeradorCertificadosANM.exe", zf.namelist())

    def test_main_all_aborta_se_onedir_falhar(self):
        spec_fake = self.temp_dir / "gerador_certificados.spec"
        spec_fake.write_text("# spec fake\n", encoding="utf-8")
        modos_executados = []

        def fake_run(cmd, cwd=None, env=None):
            modos_executados.append(env["PYINSTALLER_MODE"])
            return MagicMock(returncode=3)

        with (
            patch.object(build_executavel, "DIRETORIO_RAIZ", self.temp_dir),
            patch.object(build_executavel, "SPEC_PATH", spec_fake),
            patch.object(build_executavel.subprocess, "run", side_effect=fake_run),
            redirect_stdout(io.StringIO()),
        ):
            rc = build_executavel.main(["--all"])

        self.assertEqual(rc, 3)
        self.assertEqual(modos_executados, ["onedir"])
        self.assertFalse((self.temp_dir / "dist" / "GeradorCertificadosANM.zip").exists())


class TestGeradorCertificadosSpec(unittest.TestCase):
    """Valida a lógica condicional de gerador_certificados.spec."""

    SPEC_FILE = DIRETORIO_RAIZ / "gerador_certificados.spec"

    def _executar_spec(self, modo: str | None):
        analysis_inst = MagicMock()
        analysis_inst.pure = []
        analysis_inst.scripts = ["app.py"]
        analysis_inst.binaries = [("Qt6Core.dll", "x", "BINARY")]
        analysis_inst.datas = [("assets/anm.ico", "y", "DATA")]

        mock_analysis = MagicMock(return_value=analysis_inst)
        mock_pyz = MagicMock(return_value="PYZ_OBJ")
        mock_exe = MagicMock(return_value="EXE_OBJ")
        mock_collect = MagicMock(return_value="COLLECT_OBJ")

        ns = {
            "SPECPATH": str(DIRETORIO_RAIZ),
            "Analysis": mock_analysis,
            "PYZ": mock_pyz,
            "EXE": mock_exe,
            "COLLECT": mock_collect,
        }
        codigo = self.SPEC_FILE.read_text(encoding="utf-8")

        env_patch = {}
        if modo is not None:
            env_patch["PYINSTALLER_MODE"] = modo

        with patch.dict(os.environ, env_patch, clear=False):
            if modo is None:
                os.environ.pop("PYINSTALLER_MODE", None)
            exec(compile(codigo, str(self.SPEC_FILE), "exec"), ns)

        return mock_exe, mock_collect, analysis_inst

    def test_spec_modo_onedir_chama_collect_e_exclude_binaries(self):
        mock_exe, mock_collect, _ = self._executar_spec("onedir")
        mock_exe.assert_called_once()
        mock_collect.assert_called_once()
        self.assertTrue(mock_exe.call_args.kwargs.get("exclude_binaries"))

    def test_spec_modo_onefile_nao_chama_collect(self):
        mock_exe, mock_collect, analysis_inst = self._executar_spec("onefile")
        mock_exe.assert_called_once()
        mock_collect.assert_not_called()
        self.assertNotIn("exclude_binaries", mock_exe.call_args.kwargs)
        args_pos = mock_exe.call_args.args
        self.assertIn(analysis_inst.binaries, args_pos)
        self.assertIn(analysis_inst.datas, args_pos)

    def test_spec_modo_invalido_levanta_value_error(self):
        with self.assertRaises(ValueError):
            self._executar_spec("modo_desconhecido")


if __name__ == "__main__":
    unittest.main()
