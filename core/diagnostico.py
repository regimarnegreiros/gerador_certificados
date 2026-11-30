"""
Módulo de diagnóstico preventivo do ambiente Windows/Office para o Gerador de Certificados ANM.
Verifica Microsoft PowerPoint, Outlook Clássico (vs. Novo Outlook), perfil/conta logada,
estado Offline, permissões e integridade dos recursos sem dependências de interface gráfica.
"""

import ctypes
from ctypes import wintypes
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
import re
import subprocess
import sys
from typing import Any, Dict, List, Optional, Set, Tuple

try:
    import winreg
except ImportError:  # pragma: no cover - fallback fora do Windows
    winreg = None  # type: ignore[assignment]

try:
    import pythoncom
    import win32com.client as win32
except ImportError:  # pragma: no cover
    pythoncom = None  # type: ignore[assignment]
    win32 = None  # type: ignore[assignment]

from core.app_paths import (
    diretorio_gravavel,
    localizar_modelo_global,
    obter_caminho_servidores_global,
    obter_pasta_global,
    obter_raiz_dados,
)
from core.caminhos import (
    LIMITE_CARACTERES_DIRETORIO_CURSO,
    existe_com_fallback,
    verificar_profundidade_caminho,
)
from core.validator import detectar_arquivos_temporarios


_OL_CONNECTION_OFFLINE = 100
_OL_CONNECTION_DISCONNECTED = 200
_VERSOES_OFFICE = ("16.0", "15.0", "14.0")

ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO = (
    "1ª opção (recomendada): Abra o 'Outlook (clássico)' pelo Menu Iniciar e faça login "
    "— geralmente isso já basta, sem precisar desativar o Novo Outlook.\n"
    "2ª opção: Caso prefira, desligue a chave 'Novo Outlook' no canto superior direito."
)


@dataclass
class StatusItemDiagnostico:
    """Resultado individual de uma verificação de pré-requisito."""

    chave: str
    nome: str
    nivel: str  # "OK" | "AVISO" | "ERRO"
    resumo: str
    orientacao: str = ""
    detalhes: Dict[str, Any] = field(default_factory=dict)


@dataclass
class RelatorioDiagnosticoAmbiente:
    """Relatório consolidado do ambiente operacional e recursos do aplicativo."""

    itens: List[StatusItemDiagnostico]
    executado_em: str = field(default_factory=lambda: datetime.now().strftime("%H:%M:%S"))
    modo_completo: bool = False

    @property
    def qtd_erros(self) -> int:
        return sum(1 for item in self.itens if item.nivel == "ERRO")

    @property
    def qtd_avisos(self) -> int:
        return sum(1 for item in self.itens if item.nivel == "AVISO")

    @property
    def nivel_geral(self) -> str:
        if self.qtd_erros > 0:
            return "ERRO"
        if self.qtd_avisos > 0:
            return "AVISO"
        return "OK"

    def obter(self, chave: str) -> Optional[StatusItemDiagnostico]:
        for item in self.itens:
            if item.chave == chave:
                return item
        return None


# ----------------------------------------------------------------------
# PRIMITIVAS DE SISTEMA / REGISTRO / PROCESSOS
# ----------------------------------------------------------------------
def _ler_valor_registro(raiz_reg: Any, subchave: str, nome_valor: Optional[str] = None) -> Any:
    """Lê um valor do Registro do Windows de forma segura; retorna None se ausente."""
    if winreg is None:
        return None
    for view_flag in (0, getattr(winreg, "KEY_WOW64_64KEY", 0), getattr(winreg, "KEY_WOW64_32KEY", 0)):
        try:
            acesso = winreg.KEY_READ | view_flag
            with winreg.OpenKey(raiz_reg, subchave, 0, acesso) as key:
                val, _tipo = winreg.QueryValueEx(key, nome_valor)
                return val
        except OSError:
            continue
    return None


def _listar_subchaves_registro(raiz_reg: Any, subchave: str) -> List[str]:
    """Lista nomes de subchaves no Registro do Windows; retorna lista vazia se não existir."""
    if winreg is None:
        return []
    nomes: List[str] = []
    try:
        with winreg.OpenKey(raiz_reg, subchave, 0, winreg.KEY_READ) as key:
            idx = 0
            while True:
                try:
                    nomes.append(winreg.EnumKey(key, idx))
                    idx += 1
                except OSError:
                    break
    except OSError:
        return []
    return nomes


def _progid_registrado(progid: str) -> bool:
    """Verifica se o ProgID COM (ex.: 'PowerPoint.Application') possui CLSID registrado."""
    if winreg is None:
        return False
    clsid = _ler_valor_registro(winreg.HKEY_CLASSES_ROOT, f"{progid}\\CLSID", None)
    return bool(clsid)


def _localizar_executavel_office(nome_exe: str) -> Optional[Path]:
    """Procura o executável em App Paths do Registro (64/32 bits e HKCU/HKLM)."""
    if winreg is None:
        return None
    sub = f"SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\{nome_exe}"
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        val = _ler_valor_registro(hive, sub, None)
        if val:
            limpo = str(val).strip().strip('"')
            if limpo:
                p = Path(limpo)
                if p.exists():
                    return p
    return None


class _PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("cntUsage", wintypes.DWORD),
        ("th32ProcessID", wintypes.DWORD),
        ("th32DefaultHeapID", ctypes.c_size_t),
        ("th32ModuleID", wintypes.DWORD),
        ("cntThreads", wintypes.DWORD),
        ("th32ParentProcessID", wintypes.DWORD),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", wintypes.DWORD),
        ("szExeFile", wintypes.WCHAR * 260),
    ]


def _listar_processos_em_execucao() -> Set[str]:
    """Retorna conjunto de nomes de executáveis em execução (em minúsculas) no Windows."""
    if sys.platform != "win32":
        return set()

    ativos: Set[str] = set()
    try:
        k32 = ctypes.windll.kernel32
        snap = k32.CreateToolhelp32Snapshot(0x00000002, 0)  # TH32CS_SNAPPROCESS
        invalid_handle = ctypes.c_void_p(-1).value
        if snap and snap != invalid_handle:
            try:
                entry = _PROCESSENTRY32W()
                entry.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
                ok = k32.Process32FirstW(snap, ctypes.byref(entry))
                while ok:
                    if entry.szExeFile:
                        ativos.add(Path(entry.szExeFile).name.lower())
                    ok = k32.Process32NextW(snap, ctypes.byref(entry))
            finally:
                k32.CloseHandle(snap)
        return ativos
    except Exception:
        pass

    try:
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        res = subprocess.run(
            ["tasklist", "/FO", "CSV", "/NH"],
            capture_output=True,
            text=True,
            timeout=3,
            creationflags=flags,
        )
        for linha in res.stdout.splitlines():
            m = re.match(r'^"([^"]+)"', linha.strip())
            if m:
                ativos.add(m.group(1).strip().lower())
    except Exception:
        pass
    return ativos


def _novo_outlook_ativado_registro() -> bool:
    """Detecta se a preferência do Office 'UseNewOutlook' está marcada para o usuário atual."""
    if winreg is None:
        return False
    for ver in _VERSOES_OFFICE:
        val = _ler_valor_registro(
            winreg.HKEY_CURRENT_USER,
            f"Software\\Microsoft\\Office\\{ver}\\Outlook\\Preferences",
            "UseNewOutlook",
        )
        if val in (1, "1", True):
            return True
    return False


def _listar_perfis_mapi_outlook() -> List[str]:
    """Lista perfis configurados do Outlook Clássico no Registro do usuário."""
    if winreg is None:
        return []
    perfis: List[str] = []
    chaves_base = [f"Software\\Microsoft\\Office\\{ver}\\Outlook\\Profiles" for ver in _VERSOES_OFFICE]
    chaves_base.append("Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows Messaging Subsystem\\Profiles")
    for ch in chaves_base:
        for nome in _listar_subchaves_registro(winreg.HKEY_CURRENT_USER, ch):
            if nome not in perfis:
                perfis.append(nome)
    return perfis


def _inicializar_com_se_preciso() -> bool:
    """Inicializa COM na thread atual se ainda não houver sido inicializado."""
    if pythoncom is None:
        return False
    try:
        pythoncom.CoInitialize()
        return True
    except Exception:
        return False


def _finalizar_com_seguro(inicializado: bool) -> None:
    if inicializado and pythoncom is not None:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


# ----------------------------------------------------------------------
# TRADUÇÃO DE ERROS COM PARA PORTUGUÊS CLARO
# ----------------------------------------------------------------------
def _extrair_hresult_texto(exc: Exception) -> str:
    texto = str(exc or "")
    hresult = getattr(exc, "hresult", None)
    if hresult is None and hasattr(exc, "args") and exc.args:
        if isinstance(exc.args[0], int):
            hresult = exc.args[0]
    if isinstance(hresult, int):
        return f"{hresult} {texto}".lower()
    return texto.lower()


def traduzir_erro_powerpoint(exc: Exception) -> str:
    """Converte exceções técnicas COM do Microsoft PowerPoint em mensagem clara."""
    info = _extrair_hresult_texto(exc)
    if "-2147221005" in info or "cadeia de classe inválida" in info or "invalid class string" in info:
        return (
            "Microsoft PowerPoint Desktop não está instalado ou registrado neste computador.\n"
            "• O aplicativo precisa do Microsoft PowerPoint instalado localmente (versões Web ou LibreOffice não funcionam)."
        )
    if "-2147221164" in info or "classe não registrada" in info or "class not registered" in info:
        return (
            "A integração automática (COM) do Microsoft PowerPoint está desabilitada ou corrompida.\n"
            "• Abra o PowerPoint manualmente para concluir a ativação ou execute o 'Reparo Rápido' do Microsoft Office."
        )
    if "-2147417846" in info or "-2147418111" in info or "rejeitada pelo receptor" in info or "ocupado" in info:
        return (
            "O Microsoft PowerPoint está aguardando resposta de uma janela aberta (ex.: aviso de licença, ativação ou arquivo protegido).\n"
            "• Feche janelas/alertas pendentes no PowerPoint e tente novamente."
        )
    if "acesso negado" in info or "permission" in info or "-2147024891" in info:
        return (
            "Sem permissão para salvar ou abrir arquivos no PowerPoint.\n"
            "• Verifique se o modelo ou algum certificado PDF já está aberto e tente novamente."
        )
    return (
        "Não foi possível usar o Microsoft PowerPoint para gerar os certificados.\n"
        "• Verifique se o PowerPoint Desktop está instalado, ativado e sem janelas de alerta abertas.\n"
        f"Detalhe técnico: {exc}"
    )


def traduzir_erro_outlook(exc: Exception) -> str:
    """Converte exceções técnicas COM do Microsoft Outlook em orientação objetiva."""
    info = _extrair_hresult_texto(exc)
    if "-2147221005" in info or "cadeia de classe inválida" in info or "invalid class string" in info:
        return (
            "Microsoft Outlook Clássico não está instalado ou apenas o 'Novo Outlook' está ativo.\n"
            f"{ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO}\n"
            "• Caso não esteja instalado, solicite o Microsoft Outlook Clássico (Microsoft 365 / Office Desktop)."
        )
    if "-2147221164" in info or "classe não registrada" in info or "class not registered" in info:
        return (
            "A integração automática (COM) do Outlook Clássico não está registrada no Windows.\n"
            f"{ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO}\n"
            "• Se já estiver no Outlook Clássico, execute o 'Reparo Rápido' do Microsoft Office."
        )
    if "-2146959355" in info or "-2147467259" in info or "servidor de execução" in info or "server execution failed" in info:
        return (
            "Não foi possível conectar ao Outlook Clássico (conflito de sessão ou Outlook travado em janela inicial).\n"
            "• Abra o 'Outlook (clássico)' manualmente, aguarde sua caixa de entrada carregar por completo e tente novamente."
        )
    if "não há nenhuma conta" in info or "sem conta" in info:
        return str(exc)
    return (
        "Não foi possível se conectar ao Microsoft Outlook Clássico.\n"
        f"{ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO}\n"
        "• Confirme também que sua conta institucional está conectada e online.\n"
        f"Detalhe técnico: {exc}"
    )


# ----------------------------------------------------------------------
# VERIFICAÇÕES INDIVIDUAIS E CONSOLIDADAS
# ----------------------------------------------------------------------
def verificar_powerpoint(testar_com: bool = False) -> StatusItemDiagnostico:
    """
    Verifica disponibilidade do Microsoft PowerPoint Desktop.
    - testar_com=False: checa Registro (ProgID + POWERPNT.EXE) e processo já em execução.
    - testar_com=True: valida abertura/resposta COM real em thread segura.
    """
    progid_ok = _progid_registrado("PowerPoint.Application")
    exe_path = _localizar_executavel_office("POWERPNT.EXE")
    processos = _listar_processos_em_execucao()
    em_execucao = "powerpnt.exe" in processos

    if not progid_ok and exe_path is None:
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="ERRO",
            resumo="Microsoft PowerPoint Desktop não encontrado neste computador.",
            orientacao=(
                "Instale o Microsoft PowerPoint Desktop (Microsoft 365 / Office). "
                "Sem ele não é possível gerar os certificados em PPTX e PDF."
            ),
            detalhes={"progid_ok": False, "exe_path": "", "em_execucao": False},
        )

    if not progid_ok and exe_path is not None:
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="ERRO",
            resumo="PowerPoint localizado, mas sem registro de automação (COM) ativo.",
            orientacao=(
                "Abra o PowerPoint manualmente uma vez para concluir a ativação ou "
                "execute o 'Reparo Rápido' do Microsoft Office em Aplicativos do Windows."
            ),
            detalhes={"progid_ok": False, "exe_path": str(exe_path), "em_execucao": em_execucao},
        )

    if not testar_com and not em_execucao:
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="OK",
            resumo="Microsoft PowerPoint Desktop instalado e pronto.",
            orientacao="",
            detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "em_execucao": False},
        )

    if win32 is None:
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="ERRO",
            resumo="Biblioteca pywin32 indisponível no ambiente Python.",
            orientacao="Reinstale o aplicativo ou o pacote pywin32.",
            detalhes={"progid_ok": progid_ok, "exe_path": str(exe_path or "")},
        )

    com_local = _inicializar_com_se_preciso()
    ppt = None
    criado_local = False
    try:
        try:
            ppt = win32.GetActiveObject("PowerPoint.Application")
        except Exception:
            if testar_com:
                ppt = win32.DispatchEx("PowerPoint.Application")
                criado_local = True
            else:
                return StatusItemDiagnostico(
                    chave="powerpoint",
                    nome="Microsoft PowerPoint",
                    nivel="OK",
                    resumo="Microsoft PowerPoint Desktop instalado (em execução).",
                    detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "em_execucao": em_execucao},
                )

        versao = str(getattr(ppt, "Version", "") or "")
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="OK",
            resumo=f"PowerPoint respondendo normalmente{f' (versão {versao})' if versao else ''}.",
            detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "versao": versao, "em_execucao": True},
        )
    except Exception as exc:
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="ERRO",
            resumo="Falha ao testar a comunicação com o Microsoft PowerPoint.",
            orientacao=traduzir_erro_powerpoint(exc),
            detalhes={"progid_ok": progid_ok, "exe_path": str(exe_path or "")},
        )
    finally:
        if criado_local and ppt is not None:
            try:
                ppt.Quit()
            except Exception:
                pass
        _finalizar_com_seguro(com_local)


def _inspecionar_sessao_outlook(outlook: Any) -> Dict[str, Any]:
    """Lê namespace MAPI, contas logadas, usuário atual e estado Offline."""
    ns = outlook.GetNamespace("MAPI")
    contas: List[str] = []
    contas_inspecionadas = False
    try:
        accounts = ns.Accounts
        qtd_raw = getattr(accounts, "Count", None)
        if isinstance(qtd_raw, int) and not isinstance(qtd_raw, bool):
            contas_inspecionadas = True
            for idx in range(1, max(0, qtd_raw) + 1):
                acc = accounts.Item(idx)
                smtp = str(getattr(acc, "SmtpAddress", "") or "").strip()
                disp = str(getattr(acc, "DisplayName", "") or "").strip()
                ident = smtp or disp
                if ident and ident not in contas:
                    contas.append(ident)
    except Exception:
        pass

    current_user = ""
    try:
        cu = ns.CurrentUser
        if cu is not None:
            addr = getattr(cu, "Address", None)
            name = getattr(cu, "Name", None)
            val = addr if isinstance(addr, str) and addr.strip() else name
            if isinstance(val, str):
                current_user = val.strip()
    except Exception:
        pass

    offline = False
    try:
        raw_off = getattr(ns, "Offline", None)
        if isinstance(raw_off, bool):
            offline = raw_off
        elif isinstance(raw_off, int):
            offline = bool(raw_off)
    except Exception:
        pass

    conn_mode = None
    try:
        raw_mode = getattr(ns, "ExchangeConnectionMode", None)
        if isinstance(raw_mode, int) and not isinstance(raw_mode, bool):
            conn_mode = raw_mode
    except Exception:
        pass

    return {
        "contas": contas,
        "qtd_contas": len(contas),
        "contas_inspecionadas": contas_inspecionadas,
        "current_user": current_user,
        "offline": offline,
        "exchange_connection_mode": conn_mode,
    }


def verificar_outlook_classic(testar_com: bool = False) -> Tuple[StatusItemDiagnostico, StatusItemDiagnostico]:
    """
    Verifica instalação do Microsoft Outlook Clássico (vs. Novo Outlook) e estado de login/conta.
    Retorna tupla (item_aplicativo, item_conta_login).
    """
    progid_ok = _progid_registrado("Outlook.Application")
    exe_path = _localizar_executavel_office("OUTLOOK.EXE")
    novo_outlook_reg = _novo_outlook_ativado_registro()
    processos = _listar_processos_em_execucao()
    proc_classic = "outlook.exe" in processos
    proc_novo = "olk.exe" in processos
    perfis_mapi = _listar_perfis_mapi_outlook()

    # 1. Caso crítico: Novo Outlook ativo e Outlook Clássico ainda fechado
    if (novo_outlook_reg or proc_novo) and not proc_classic:
        classico_presente = progid_ok or exe_path is not None
        if classico_presente:
            app_item = StatusItemDiagnostico(
                chave="outlook",
                nome="Microsoft Outlook Clássico",
                nivel="ERRO",
                resumo="O 'Novo Outlook' está ativo e o Outlook Clássico está fechado.",
                orientacao=ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO,
                detalhes={
                    "progid_ok": progid_ok,
                    "exe_path": str(exe_path or ""),
                    "novo_outlook": True,
                    "proc_classic": False,
                    "proc_novo": proc_novo,
                },
            )
            conta_item = StatusItemDiagnostico(
                chave="conta_outlook",
                nome="Conta / Login do Outlook",
                nivel="AVISO",
                resumo="Aguardando abertura do 'Outlook (clássico)' para validar seu login.",
                orientacao="Após abrir e logar no Outlook Clássico, clique em 'Testar Conexão Outlook'.",
                detalhes={},
            )
            return app_item, conta_item

        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="ERRO",
            resumo="O 'Novo Outlook' está ativo; ele não suporta envio automático.",
            orientacao=ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO,
            detalhes={"progid_ok": False, "novo_outlook": True, "proc_classic": False, "proc_novo": proc_novo},
        )
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="ERRO",
            resumo="Validação de login pendente até abrir ou instalar o Outlook Clássico.",
            orientacao="Após abrir o Outlook Clássico, confirme que sua conta institucional está conectada.",
            detalhes={},
        )
        return app_item, conta_item

    # 2. Caso crítico: Outlook Clássico não instalado
    if not progid_ok and exe_path is None:
        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="ERRO",
            resumo="Outlook Clássico (OUTLOOK.EXE) não encontrado neste computador.",
            orientacao="Instale o Microsoft Outlook Clássico (Office/Microsoft 365 Desktop) antes de enviar e-mails.",
            detalhes={"progid_ok": False, "exe_path": ""},
        )
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="ERRO",
            resumo="Não é possível verificar conta sem o Outlook Clássico instalado.",
            orientacao="",
            detalhes={},
        )
        return app_item, conta_item

    # 3. COM ausente mesmo com OUTLOOK.EXE presente
    if not progid_ok and exe_path is not None:
        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="ERRO",
            resumo="Outlook Clássico localizado, mas registro COM está ausente.",
            orientacao="Execute o 'Reparo Rápido' do Microsoft Office ou abra o Outlook Clássico manualmente.",
            detalhes={"progid_ok": False, "exe_path": str(exe_path)},
        )
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="AVISO",
            resumo="Aguardando reparo do Outlook Clássico.",
            detalhes={},
        )
        return app_item, conta_item

    # 4. Instalado, mas nunca teve perfil configurado
    if not perfis_mapi and not proc_classic and not testar_com:
        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="OK",
            resumo="Outlook Clássico instalado.",
            detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "perfis": []},
        )
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="ERRO",
            resumo="Nenhuma conta ou perfil configurado no Outlook Clássico.",
            orientacao=(
                "Abra o 'Outlook (clássico)' no Menu Iniciar e faça login com seu e-mail "
                "institucional para criar o perfil antes de enviar."
            ),
            detalhes={"perfis": []},
        )
        return app_item, conta_item

    # 5. Leve e fechado no momento (não lança processo em background sem o usuário pedir)
    if not proc_classic and not testar_com:
        perfil_txt = perfis_mapi[0] if perfis_mapi else "padrão"
        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="OK",
            resumo="Outlook Clássico instalado (atualmente fechado).",
            detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "proc_classic": False},
        )
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="AVISO",
            resumo=f"Perfil '{perfil_txt}' detectado, mas o Outlook Clássico está fechado para conferir o login.",
            orientacao="Abra o Outlook Clássico ou clique em 'Testar Conexão' antes de disparar os e-mails.",
            detalhes={"perfis": perfis_mapi, "proc_classic": False},
        )
        return app_item, conta_item

    # 6. Sessão ativa (proc_classic já rodando ou testar_com=True)
    if win32 is None:
        return (
            StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "ERRO", "pywin32 indisponível."),
            StatusItemDiagnostico("conta_outlook", "Conta / Login do Outlook", "ERRO", "Não verificado."),
        )

    com_local = _inicializar_com_se_preciso()
    try:
        try:
            outlook = win32.GetActiveObject("Outlook.Application")
        except Exception:
            if not testar_com:
                return (
                    StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Outlook Clássico instalado (em execução)."),
                    StatusItemDiagnostico(
                        "conta_outlook",
                        "Conta / Login do Outlook",
                        "AVISO",
                        "Outlook aberto, aguardando teste de sessão MAPI.",
                        "Clique em 'Testar Conexão' para validar sua conta conectada.",
                    ),
                )
            outlook = win32.Dispatch("Outlook.Application")

        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="OK",
            resumo="Outlook Clássico ativo e respondendo.",
            detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "proc_classic": True},
        )

        sessao = _inspecionar_sessao_outlook(outlook)
        contas = sessao["contas"]
        if sessao["qtd_contas"] == 0:
            conta_item = StatusItemDiagnostico(
                chave="conta_outlook",
                nome="Conta / Login do Outlook",
                nivel="ERRO",
                resumo="Nenhuma conta de e-mail conectada no Outlook Clássico.",
                orientacao="No Outlook Clássico, entre com sua conta institucional e aguarde a sincronização antes de enviar.",
                detalhes=sessao,
            )
            return app_item, conta_item

        principal = contas[0]
        if sessao["offline"] or sessao["exchange_connection_mode"] in (_OL_CONNECTION_OFFLINE, _OL_CONNECTION_DISCONNECTED):
            conta_item = StatusItemDiagnostico(
                chave="conta_outlook",
                nome="Conta / Login do Outlook",
                nivel="ERRO",
                resumo=f"Conta '{principal}' está em modo Offline / Desconectado.",
                orientacao=(
                    "No Outlook Clássico, acesse a aba 'Enviar/Receber' e desative 'Trabalhar Offline' "
                    "(e verifique se não há pedido de senha/MFA pendente)."
                ),
                detalhes=sessao,
            )
            return app_item, conta_item

        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="OK",
            resumo=f"Conectado e logado como: {principal}",
            detalhes=sessao,
        )
        return app_item, conta_item
    except Exception as exc:
        return (
            StatusItemDiagnostico(
                chave="outlook",
                nome="Microsoft Outlook Clássico",
                nivel="ERRO",
                resumo="Falha ao conectar ao Outlook Clássico.",
                orientacao=traduzir_erro_outlook(exc),
            ),
            StatusItemDiagnostico(
                chave="conta_outlook",
                nome="Conta / Login do Outlook",
                nivel="ERRO",
                resumo="Não foi possível validar sua conta por erro de conexão com o Outlook.",
                orientacao="Abra o 'Outlook (clássico)' manualmente, conclua seu login e tente novamente.",
            ),
        )
    finally:
        _finalizar_com_seguro(com_local)


def _descrever_temporarios_office(temps: List[Path]) -> Tuple[str, str]:
    """Gera resumo e orientação consistentes com o tipo de arquivo aberto no Office."""
    nomes_t = ", ".join(t.name for t in temps[:3])
    sufs = {t.suffix.lower() for t in temps}
    tem_excel = bool(sufs & {".xlsx", ".xlsm", ".xls", ".xlsb", ".csv"})
    tem_ppt = bool(sufs & {".pptx", ".pptm", ".ppt"})

    if tem_excel and not tem_ppt:
        return (
            f"Planilha Excel aberta detectada ({nomes_t}). Feche-a antes de continuar.",
            "Salve e feche a planilha aberta no Excel e clique em 'Reverificar Arquivos'.",
        )
    if tem_ppt and not tem_excel:
        return (
            f"Apresentação PowerPoint aberta detectada ({nomes_t}). Feche-a antes de gerar.",
            "Feche o arquivo aberto no PowerPoint e clique em 'Reverificar Arquivos'.",
        )
    return (
        f"Arquivo(s) aberto(s) no Excel/PowerPoint detectado(s): {nomes_t}. Feche-os antes de gerar.",
        "Feche os arquivos abertos no Excel e no PowerPoint e clique em 'Reverificar Arquivos'.",
    )


def verificar_recursos_sistema(
    raiz_dados: Optional[Path] = None,
    pasta_curso: Optional[Path] = None,
) -> StatusItemDiagnostico:
    """Verifica permissão de escrita, recursos globais, arquivos temporários (~$) e profundidade."""
    raiz = Path(raiz_dados) if raiz_dados is not None else obter_raiz_dados()
    problemas: List[str] = []
    avisos: List[str] = []
    orientacoes_aviso: List[str] = []

    if not diretorio_gravavel(raiz):
        problemas.append(f"Sem permissão de escrita na pasta de dados: {raiz}")

    serv_ok = existe_com_fallback(obter_caminho_servidores_global(raiz))
    mod_path = localizar_modelo_global(raiz)
    faltam_globais = False
    if not serv_ok:
        avisos.append("Lista global de servidores (.xlsx) ainda não cadastrada.")
        faltam_globais = True
    if mod_path is None or not existe_com_fallback(mod_path):
        avisos.append("Modelo global de certificado (.pptx/.pptm) ainda não cadastrado.")
        faltam_globais = True
    if faltam_globais:
        orientacoes_aviso.append("Cadastre os recursos globais faltantes nos quadros da barra lateral esquerda.")

    pasta_global = obter_pasta_global(raiz)
    temps = detectar_arquivos_temporarios(pasta_global)
    if pasta_curso is not None and existe_com_fallback(Path(pasta_curso)):
        temps.extend(detectar_arquivos_temporarios(Path(pasta_curso)))
        profundo, _, msg_prof = verificar_profundidade_caminho(
            Path(pasta_curso), LIMITE_CARACTERES_DIRETORIO_CURSO
        )
        if profundo:
            problemas.append(msg_prof)

    if temps:
        aviso_temp, ori_temp = _descrever_temporarios_office(temps)
        avisos.append(aviso_temp)
        orientacoes_aviso.append(ori_temp)

    if problemas:
        return StatusItemDiagnostico(
            chave="recursos",
            nome="Recursos Globais e Pastas",
            nivel="ERRO",
            resumo=problemas[0],
            orientacao="\n".join(problemas + avisos),
            detalhes={"servidores": serv_ok, "modelo": bool(mod_path), "temporarios": [t.name for t in temps]},
        )

    if avisos:
        return StatusItemDiagnostico(
            chave="recursos",
            nome="Recursos Globais e Pastas",
            nivel="AVISO",
            resumo=" | ".join(avisos),
            orientacao="\n".join(orientacoes_aviso),
            detalhes={"servidores": serv_ok, "modelo": bool(mod_path), "temporarios": [t.name for t in temps]},
        )

    return StatusItemDiagnostico(
        chave="recursos",
        nome="Recursos Globais e Pastas",
        nivel="OK",
        resumo="Pasta gravável, servidores e modelo prontos (sem bloqueios).",
        detalhes={"servidores": True, "modelo": True, "temporarios": []},
    )


def verificar_ambiente_completo(
    raiz_dados: Optional[Path] = None,
    pasta_curso: Optional[Path] = None,
    testar_com: bool = False,
) -> RelatorioDiagnosticoAmbiente:
    """Executa o diagnóstico completo de PowerPoint, Outlook Clássico, Login e Recursos."""
    ppt_item = verificar_powerpoint(testar_com=testar_com)
    out_app, out_conta = verificar_outlook_classic(testar_com=testar_com)
    rec_item = verificar_recursos_sistema(raiz_dados=raiz_dados, pasta_curso=pasta_curso)
    return RelatorioDiagnosticoAmbiente(
        itens=[ppt_item, out_app, out_conta, rec_item],
        modo_completo=testar_com,
    )
