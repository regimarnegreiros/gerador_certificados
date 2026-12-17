# Gerador de Certificados — ANM (DIVCAM / SGP)

Aplicativo desktop em Python/PySide6 para gerenciamento de capacitações da **Agência Nacional de Mineração (ANM — DIVCAM / SGP)**: apuração de presenças do Microsoft Teams, aplicação de justificativas de faltas, consolidação de indicadores em Excel, emissão de certificados individuais e unificados (PowerPoint/PDF) e envio automatizado via Microsoft Outlook.

---

## Principais Recursos

- **Interface Desktop Unificada (5 etapas):**
  1. **Arquivos e Horários** permite importar as listas de convidados e de presença do Teams por arrastar e soltar. A tabela ordena os encontros por data e mostra a **Duração do intervalo** entre o início e o fim de cada encontro. Ajuste os horários em `HH:MM:SS` por encontro ou em lote. Para recuperar um horário da Seção 1 (Resumo), apague o valor na tabela e confirme com Enter ou Tab. Esses ajustes preservam a carga horária da Aba 2.
  2. **Dados e E-mail:** pré-preenchimento automático da carga horária (soma do *Tempo médio de participação* da Seção `1. Resumo`), datas de início/término/emissão, percentuais mínimos, lista de e-mails ignorados e editor do texto de e-mail com pré-visualização.
  3. **Relatório e Justificativas:** geração assíncrona da planilha Excel completa e matriz interativa para abonar ausências (*Justificado*) diretamente pela interface com recálculo automático.
  4. **Certificados:** conferência final de participantes aptos e geração em lote de PDFs individuais e arquivo único consolidado (`.pptx`/`.pptm` e `.pdf`) via PowerPoint COM.
  5. **Envio de E-mails:** abertura de rascunho de conferência no Outlook, disparo em massa com tabela de status em tempo real e exportação do log em `.xlsx`.
- **Recursos Globais Compartilhados:** cadastro único da lista oficial de servidores (`.xlsx`) e do modelo institucional de certificado (`.pptx`/`.pptm`) válidos para todos os cursos.
- **Armazenamento Seguro e Compatível com EDR corporativo (TrendAI Vision One):**
  - Diretório curto gerenciado automaticamente em `C:\ANM_Certificados\` (com fallback automático para `%LOCALAPPDATA%\ANM_Certificados\` se sem permissão em `C:\`).
  - Persistência versionada em JSON (`curso.json` e `app_config.json` com `schema_version = 1`).
  - Empacotamento em modo pasta (`--onedir --windowed --noupx`, recomendado para EDR por não extrair binários em `%TEMP%`) ou arquivo único (`--onefile --windowed --noupx`).

---

## Estrutura do Projeto

```text
gerador_certificados/
│
├── app.py                        # Ponto de entrada da aplicação GUI (QT_OPENGL=software)
├── core/                         # Regras de negócio desacopladas de UI
│   ├── app_paths.py              # Gerenciamento do diretório curto C:\ANM_Certificados\
│   ├── caminhos.py               # Tratamento de caminhos longos Windows (MAX_PATH / \\?\)
│   ├── certificados.py           # Preenchimento de PPTX, conversão e junção de PDFs
│   ├── config/                   # Modelos dataclass, parsers, validações e curso.json versionado
│   ├── cursos_repo/              # CRUD de cursos, encontros, participantes e justificativas
│   ├── diagnostico/              # Diagnóstico preventivo Office (PowerPoint, Outlook Clássico e recursos)
│   ├── emails.py                 # Automação COM com o Microsoft Outlook
│   ├── eventos.py                # Contratos de log, progresso e cancelamento cooperativo
│   ├── presenca/                 # Parser Teams (1. Resumo / 2 / 3), recorte, indicadores e Excel
│   └── validator.py              # Auditoria de arquivos e prevenção de caminhos profundos
│
├── gui/                          # Interface gráfica em PySide6-Essentials (QSS institucional ANM)
│   ├── assets/                   # Folha de estilo anm.qss e ícones institucionais
│   ├── controllers/              # Controladores desacoplados (diagnóstico do ambiente)
│   ├── file_actions.py           # Abertura no sistema e "Salvar cópia em..."
│   ├── main_window.py            # Janela principal, workers e log recolhível
│   ├── theme.py                  # Paleta institucional ANM/Gov.br e carregamento de anm.qss
│   ├── workers.py                # QThread com CoInitialize/CoUninitialize seguro
│   ├── tabs/                     # 5 abas e painéis especializados (matriz, certificados e e-mails)
│   └── widgets/                  # DropZone, sidebar, tabelas, controles, inputs guiados e diálogos
│
├── tests/                        # Suíte de testes automatizados (125 testes)
│   ├── _fixtures.py              # Fixtures compartilhadas (TempDirTestCase, helpers Qt preguiçosos)
│   ├── core_tests/               # 8 módulos de testes unitários e de integração do core/
│   ├── gui_tests/                # 5 módulos de testes headless da interface PySide6
│   ├── test_build_executavel.py  # Testes unitários dos modos de build (--onedir e --onefile)
│   ├── test_e2e_pipeline.py      # Fluxo ponta a ponta da geração de relatórios
│   └── test_formulas_completas.py# Validação das fórmulas dinâmicas e estilos Excel
│
├── gerador_certificados.spec     # Configuração PyInstaller enxuta (--onedir / --onefile --noupx)
├── build_executavel.py           # Script de automação do build (pasta e arquivo único)
├── version_info.txt              # Metadados de versão Windows ANM
└── requirements.txt              # Dependências Python
```

---

## Instalação e Execução em Desenvolvimento

### Pré-requisitos
- Windows 10 ou Windows 11 (64 bits)
- Python 3.10 ou superior
- Microsoft PowerPoint e Microsoft Outlook instalados (necessários na máquina para conversão de certificados em PDF e disparo de e-mails)

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

---

## Testes Automatizados

```bash
python -m unittest discover tests
```

---

## Empacotamento do Aplicativo (`dist/`)

O script `build_executavel.py` usa `PySide6-Essentials` enxuto (`--windowed --noupx`) e oferece um comando dedicado para cada formato de distribuição, permitindo que ambos coexistam na pasta `dist/` sem sobrescrever um ao outro:

- **Versão em pasta (`--onedir`, padrão):** gera `dist/GeradorCertificadosANM/GeradorCertificadosANM.exe`. Recomendada para ambientes corporativos com EDR por não extrair binários em `%TEMP%` (também é o modo padrão ao executar `python build_executavel.py` sem flags).

```bash
python build_executavel.py --onedir
```

- **Versão de arquivo único (`--onefile`):** gera um executável portátil único em `dist/GeradorCertificadosANM.exe`.

```bash
python build_executavel.py --onefile
```

- **Todas as versões de uma vez (`--all`):** compila a versão em pasta, gera o `.zip` dela e compila a versão de arquivo único (interrompe caso uma etapa falhe). Ao final, `dist/` conterá:
  - `dist/GeradorCertificadosANM/` (versão em pasta);
  - `dist/GeradorCertificadosANM.zip` (versão em pasta compactada);
  - `dist/GeradorCertificadosANM.exe` (versão de arquivo único).

```bash
python build_executavel.py --all
```

Todos os comandos aceitam `--no-clean` para reutilizar o cache isolado em `build/` (`build/gerador_certificados_onedir` e `build/gerador_certificados_onefile`). Os artefatos de `build/` e `dist/` permanecem ignorados pelo `.gitignore`.

---

## Licença

Este projeto está sob a licença MIT. Consulte o arquivo [LICENSE](LICENSE) para mais detalhes.
