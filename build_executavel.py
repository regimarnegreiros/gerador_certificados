"""
Script de automação para gerar o executável desktop do Gerador de Certificados ANM
nos modos em pasta (--onedir --noupx) ou arquivo único (--onefile --noupx)
usando gerador_certificados.spec.
"""

import argparse
import os
from pathlib import Path
import shutil
import subprocess
import sys
import zipfile

if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if sys.stderr and hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

DIRETORIO_RAIZ = Path(__file__).resolve().parent
SPEC_PATH = DIRETORIO_RAIZ / "gerador_certificados.spec"
PASTA_BUILD = DIRETORIO_RAIZ / "build"
PASTA_DIST = DIRETORIO_RAIZ / "dist"
NOME_APP = "GeradorCertificadosANM"
MODOS_VALIDOS = ("onedir", "onefile")


def _calcular_tamanho_pasta_mb(pasta: Path) -> float:
    """Retorna o tamanho total dos arquivos dentro de uma pasta em MB."""
    total = sum(f.stat().st_size for f in pasta.rglob("*") if f.is_file())
    return total / (1024 * 1024)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Interpreta os argumentos de linha de comando do script de build."""
    parser = argparse.ArgumentParser(
        description=(
            "Compila o Gerador de Certificados ANM (GUI PySide6) "
            "em modo pasta (--onedir --noupx), arquivo único (--onefile --noupx) "
            "ou ambos em sequência com .zip da pasta (--all)."
        )
    )
    grupo_modo = parser.add_mutually_exclusive_group()
    grupo_modo.add_argument(
        "--onedir",
        dest="modo",
        action="store_const",
        const="onedir",
        help="Compila a versão em pasta distribuível em dist/GeradorCertificadosANM/ (padrão).",
    )
    grupo_modo.add_argument(
        "--onefile",
        dest="modo",
        action="store_const",
        const="onefile",
        help="Compila a versão em arquivo único em dist/GeradorCertificadosANM.exe.",
    )
    grupo_modo.add_argument(
        "--all",
        dest="modo",
        action="store_const",
        const="all",
        help="Compila --onedir, gera o .zip da pasta e compila --onefile em sequência.",
    )
    parser.set_defaults(modo="onedir")
    parser.add_argument(
        "--no-clean",
        action="store_true",
        help="Reutiliza cache de build/ quando possível sem limpar antes.",
    )
    return parser.parse_args(argv)


def obter_caminhos_build(
    modo: str,
    diretorio_raiz: Path = DIRETORIO_RAIZ,
) -> dict[str, Path]:
    """Retorna os caminhos de trabalho e saída para o modo selecionado."""
    if modo not in MODOS_VALIDOS:
        raise ValueError(f"Modo inválido: {modo!r}. Use um de {MODOS_VALIDOS}.")

    workpath = diretorio_raiz / "build" / f"gerador_certificados_{modo}"
    distpath = diretorio_raiz / "dist"
    if modo == "onedir":
        saida = distpath / NOME_APP
        exe_destino = saida / f"{NOME_APP}.exe"
    else:
        saida = distpath / f"{NOME_APP}.exe"
        exe_destino = saida

    return {
        "workpath": workpath,
        "distpath": distpath,
        "saida": saida,
        "exe_destino": exe_destino,
    }


def montar_comando_pyinstaller(
    spec_path: Path,
    workpath: Path,
    distpath: Path,
    no_clean: bool = False,
) -> list[str]:
    """Monta a linha de comando do PyInstaller isolando workpath e distpath."""
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--workpath",
        str(workpath),
        "--distpath",
        str(distpath),
    ]
    if not no_clean:
        cmd.append("--clean")
    cmd.append(str(spec_path))
    return cmd


def limpar_artefatos_modo(workpath: Path, saida: Path) -> None:
    """Remove apenas os artefatos de build/dist correspondentes ao modo atual."""
    if workpath.exists():
        shutil.rmtree(workpath)
    if saida.exists():
        if saida.is_dir():
            shutil.rmtree(saida)
        else:
            saida.unlink()


def obter_caminho_zip_onedir(diretorio_raiz: Path = DIRETORIO_RAIZ) -> Path:
    """Retorna o caminho do .zip gerado a partir da versão em pasta."""
    return diretorio_raiz / "dist" / f"{NOME_APP}.zip"


def compactar_pasta_onedir(pasta_onedir: Path, zip_destino: Path) -> Path:
    """Compacta a pasta onedir em .zip mantendo a pasta raiz dentro do arquivo."""
    if not pasta_onedir.is_dir():
        raise FileNotFoundError(f"Pasta onedir não encontrada: {pasta_onedir}")
    if zip_destino.exists():
        zip_destino.unlink()
    zip_destino.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_destino, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for arquivo in sorted(pasta_onedir.rglob("*")):
            if arquivo.is_file():
                zf.write(arquivo, arcname=str(arquivo.relative_to(pasta_onedir.parent)))
    return zip_destino


def compilar_modo(modo: str, no_clean: bool = False) -> int:
    """Compila um único modo (onedir ou onefile) e imprime o resumo da saída."""
    caminhos = obter_caminhos_build(modo, DIRETORIO_RAIZ)
    workpath = caminhos["workpath"]
    distpath = caminhos["distpath"]
    saida = caminhos["saida"]
    exe_destino = caminhos["exe_destino"]

    if not no_clean:
        try:
            limpar_artefatos_modo(workpath, saida)
        except OSError as exc:
            print(
                f"[ERRO] Não foi possível limpar os artefatos anteriores ({exc}). "
                "Feche o executável caso esteja em execução e tente novamente."
            )
            return 1

    print("=" * 64)
    print(f"COMPILANDO GERADOR DE CERTIFICADOS ANM (--{modo} --noupx)...")
    print("=" * 64)

    cmd = montar_comando_pyinstaller(
        spec_path=SPEC_PATH,
        workpath=workpath,
        distpath=distpath,
        no_clean=no_clean,
    )
    env = os.environ.copy()
    env["PYINSTALLER_MODE"] = modo

    res = subprocess.run(cmd, cwd=str(DIRETORIO_RAIZ), env=env)
    if res.returncode != 0:
        print(f"[ERRO] PyInstaller retornou código {res.returncode}.")
        return res.returncode

    if not exe_destino.exists():
        print(f"[ERRO] Executável esperado não foi encontrado em: {exe_destino}")
        return 1

    tam_exe_mb = exe_destino.stat().st_size / (1024 * 1024)

    print("\n" + "=" * 64)
    print("[OK] COMPILAÇÃO CONCLUÍDA COM SUCESSO!")
    print("=" * 64)
    if modo == "onedir":
        tam_pasta_mb = _calcular_tamanho_pasta_mb(saida)
        qtd_arquivos = sum(1 for f in saida.rglob("*") if f.is_file())
        print(f"Pasta distribuível : {saida}")
        print(f"Executável         : {exe_destino} ({tam_exe_mb:.2f} MB)")
        print(f"Tamanho total      : {tam_pasta_mb:.1f} MB ({qtd_arquivos} arquivo(s))")
        print(
            "\nPara distribuir aos usuários finais, compacte a pasta "
            "dist/GeradorCertificadosANM/"
        )
    else:
        print(f"Executável único   : {exe_destino} ({tam_exe_mb:.2f} MB)")
        print(
            "\nPara distribuir aos usuários finais, compartilhe diretamente o "
            "arquivo dist/GeradorCertificadosANM.exe"
        )
    return 0


def main(argv: list[str] | None = None) -> int:
    """Ponto de entrada do script de compilação do executável."""
    args = parse_args(argv)

    if not SPEC_PATH.exists():
        print(f"[ERRO] Arquivo spec não encontrado: {SPEC_PATH}")
        return 1

    if args.modo != "all":
        return compilar_modo(args.modo, no_clean=args.no_clean)

    codigo = compilar_modo("onedir", no_clean=args.no_clean)
    if codigo != 0:
        return codigo

    caminhos_dir = obter_caminhos_build("onedir", DIRETORIO_RAIZ)
    zip_destino = obter_caminho_zip_onedir(DIRETORIO_RAIZ)
    try:
        compactar_pasta_onedir(caminhos_dir["saida"], zip_destino)
    except OSError as exc:
        print(f"[ERRO] Não foi possível gerar o .zip da versão em pasta ({exc}).")
        return 1
    print(f"[OK] Pasta compactada: {zip_destino} ({zip_destino.stat().st_size / (1024 * 1024):.2f} MB)")

    codigo = compilar_modo("onefile", no_clean=args.no_clean)
    if codigo != 0:
        return codigo

    caminhos_file = obter_caminhos_build("onefile", DIRETORIO_RAIZ)
    print("\n" + "=" * 64)
    print("[OK] TODAS AS VERSÕES FORAM GERADAS EM dist/!")
    print("=" * 64)
    print(f"Versão em pasta            : {caminhos_dir['saida']}")
    print(f"Versão em pasta compactada : {zip_destino}")
    print(f"Versão arquivo único       : {caminhos_file['exe_destino']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
