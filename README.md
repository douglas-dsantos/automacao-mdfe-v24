<div align="center">

# 🚛 Automação MDF-e (`V2.4`)

**Emissão assistida de Manifesto Eletrônico de Documentos Fiscais (MDF-e) sobre Sessão Remota (`mstsc.exe`), com OCR de CPF em tempo real, auto-ajuste multi-DPI, controle por lotes anti-duplicação e parada imediata.**

[![CI](https://github.com/douglas-dsantos/automacao-mdfe-v24/actions/workflows/ci.yml/badge.svg)](https://github.com/douglas-dsantos/automacao-mdfe-v24/actions/workflows/ci.yml)
![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white)
![OpenCV](https://img.shields.io/badge/Vision%20%26%20OCR-OpenCV%20%2B%20Pillow-5C3EE8?logo=opencv&logoColor=white)
![Windows RDP](https://img.shields.io/badge/Desktop%20RPA-RDP%20%7C%20DPAPI-0078D6?logo=windows&logoColor=white)
![AI-Assisted](https://img.shields.io/badge/Co--Developed%20with-AI%20Assistance-8A2BE2?logo=openai&logoColor=white)

</div>

> [!NOTE]
> **Transparência sobre autoria e IA:** Este projeto foi concebido e validado com **desenvolvimento assistido por Inteligência Artificial (AI-Assisted Engineering)** — o autor definiu todo o fluxo fiscal/operacional real, regras anti-duplicação, validações de motorista/CPF e calibrações no emissor remoto, utilizando IA como acelerador de engenharia, visão computacional e documentação.

---

## 🎯 O que o projeto faz

Automatiza o preenchimento e a transmissão de MDF-es dentro de uma janela de Área de Trabalho Remota (`mstsc.exe`), protegendo a operação contra erros de homônimos, travamentos de rede RDP e duplicidade de notas:

| Capacidade | Mecanismo Implementado | Benefício Operacional |
| :--- | :--- | :--- |
| **Conexão Segura RDP** | `mstsc.exe` + **Windows DPAPI** + `CREDENTIALW` | Salva credenciais cifradas localmente e abre a sessão remota direto pelo painel. |
| **Parser & Auditoria Prévia** | `identify_header` + `build_data` + `cpf_is_valid` | Valida colunas, série fixa `880`, notas de 6 dígitos, duplicidades e CPFs da aba `MOTORISTAS`. |
| **Motoristas com OCR Real** | Captura GDI + **OpenCV** + templates embutidos | Lê o CPF exibido na tela remota para confirmar o condutor antes de emitir (`SkipVehicle` se divergir). |
| **Lotes Anti-Duplicação** | `MAX_NOTAS_POR_INCLUSAO = 14` + `clear_text_field_verified` | Quebra por município em lotes de até 14 NFs, limpa e verifica visualmente o campo entre lotes. |
| **Auto-Ajuste Multi-Monitor** | `detect_mdfe_window_transform` | Recalcula escala e deslocamento dos pontos calibrados automaticamente ao mudar monitor/DPI. |
| **Parada em Milissegundos** | `_watchdog_loop` a cada `25ms` | Aborta instantaneamente por **`ESC`**, **movimento do mouse (`>30px`)**, **`Ctrl+Alt+F10`** ou **Parar**. |

---

## 🗺️ Fluxo Passo a Passo da Automação

```mermaid
flowchart TD
    A["1. Tela Conexão RDP (DPAPI + Credential Manager) -> Abrir Painel"] --> B["2. Parser da Planilha + Validação aba MOTORISTAS + Plano (lotes <= 14 NFs)"]
    B --> C["3. Iniciar Watchdog 25ms (ESC / Mouse > 30px / Ctrl+Alt+F10) + Auto-Ajuste DPI"]
    C --> D["4. Aba Emitente: Preencher CNPJ (14 dígitos) + Pesquisar CD (+ confirmação opcional)"]
    D --> E["5. Aba Dados: UF, Não Prestador, ETC, Município de Carregamento e UF Descarga"]
    E --> F["6. Aba Rodoviário: UF, Baú, Toco, Tara 5000, Placa + Combo Motorista (SendInput)"]
    F --> G{"7. OCR OpenCV confirma CPF na tela?"}
    G -- "Não confirmado após variações/inicial" --> S["SkipVehicle: Pula veículo e registra motivo no CSV"]
    G -- "Confirmado" --> H["8. Aba Documentos -> Incluir todos os Municípios de Descarregamento"]
    H --> I["9. Aba Nota Fiscal -> Enviar lotes (<= 14 NFs, série 880) + Limpeza visual anti-duplicação"]
    I --> J["10. Aba Info Adicionais -> Preencher rota/veículo"]
    J --> K{"11. Salvar e Transmitir habilitado?"}
    K -- "Sim" --> L["Clicar SALVAR -> Fechar msg -> Clicar TRANSMITIR -> Fechar msg -> Evidências PNG"]
    K -- "Não" --> M["Registrar como preenchido sem transmitir"]
    L --> N{"Próximo veículo?"}
    M --> N
    S --> N
    N -- "Sim (Auto-reinício)" --> D1["Fechar janela MDF-e -> Duplo clique atalho -> Próximo"]
    D1 --> D
    N -- "Não ou Parada" --> Z["12. Gerar relatório de placas feitas x faltantes e repopular pendentes"]
```

<details>
<summary><strong>📖 Detalhamento técnico passo a passo (clique para expandir)</strong></summary>

1. **Conexão & Credenciais (`connect_and_continue`):**
   - Valida IP/hostname, cifra a senha com `CryptProtectData` (**DPAPI**) em `config_mdfe_v24.json`, grava no Gerenciador de Credenciais do Windows e abre `mstsc.exe /v:<host>`.
2. **Validação da Planilha & Plano (`build_data`):**
   - Localiza `PLACA`, `MOTORISTA`, `MUNICIPIO`, `NF_NUMERO` (e opcionais `VEICULO`, `ROTA`, `SERIE`) nas primeiras 15 linhas.
   - Garante notas com 6 dígitos e série fixa `880`, barra notas duplicadas no mesmo lote, cruza com a aba `MOTORISTAS` (aceitando validação de dígito verificador de CPF) e gera `plano_mdfe_v24.csv`.
3. **Execução Segura & Watchdog (`_watchdog_loop` / `refresh_mdfe_transform`):**
   - Se `auto_adjust_screen` estiver ativo, localiza visualmente elementos âncora da janela MDF-e para ajustar escala e offset em múltiplos monitores.
   - O watchdog roda em thread dedicada checando `VK_ESCAPE`, `Ctrl+Alt+F10` e deslocamento manual do cursor `> 30 px`.
4. **Seleção de Motorista com Visão Computacional (`select_driver`):**
   - Tenta busca pelo **nome completo**, **dois primeiros nomes** e **primeiro nome**.
   - Captura a região do campo cinza de CPF via GDI (`capture_rgb_region`) e executa `recognize_cpf_cv2()` (OpenCV + templates de dígitos).
   - Se detectar homônimos ou salto para `'A'` (configurável via `first_driver_sentinel_cpf`), itera candidatos com `Down + Enter` e fallback pela inicial (`35` candidatos). Sem confirmação exata do CPF, aciona `SkipVehicle`.
5. **Inclusão de Municípios e Lotes de Notas (`process_vehicle`):**
   - Confirma troca de abas (`click_tab_verified`) e de combos (`fill_combo` com `_capture_combo_crop`) para resistir à latência de tela RDP.
   - Mantém conjunto em memória `seen_notes_in_vehicle`, envia até 14 notas por lote, aguarda tempo dinâmico (`include_base + include_per_note * N`) e confirma limpeza do campo (`clear_text_field_verified`) antes do próximo lote.
6. **Finalização, Retomada e Supervisor IA:**
   - Salva evidências visuais em `EVIDENCIAS_MDFE_V24/`, grava `relatorio_execucao_mdfe_v24.csv` e `resumo_placas_mdfe_v24.txt`. Se houver interrupção por `ESC`/mouse, preenche automaticamente apenas as placas restantes no campo `Veículos a emitir`.
   - Botões **🤖 Supervisor IA** e **💡 Chat Ajuda (IA)** permitem diagnóstico local (Ollama via `preparar_pasta_ia.py`) ou remoto via Worker (`ia_supervisor.py` / `hotpatch_engine.py`).

</details>

---

## ⚙️ Configuração, Calibração e Build

### 1. Arquivo `config_mdfe_v24.json` e Variáveis de Ambiente

```powershell
copy config_mdfe_v24.example.json config_mdfe_v24.json
```

<details>
<summary><strong>🔑 Parâmetros principais e ferramentas de calibração</strong></summary>

| Chave JSON | Variável de Ambiente | Finalidade |
| :--- | :--- | :--- |
| `cnpj_cd` | `MDFE_CNPJ_CD` | CNPJ (14 dígitos) do CD emitente |
| `municipio_carga` | `MDFE_MUNICIPIO_CARGA` | Município padrão na aba *Dados* |
| `first_driver_sentinel_cpf` | `MDFE_FIRST_DRIVER_SENTINEL_CPF` | CPF sentinela opcional do 1º item `'A'` da lista |
| `url_servidor_nuvem` | `CLOUD_SUPERVISOR_URL` | Endpoint opcional de IA / hot-patch |
| `worker_auth_secret` | `OTA_AUTH_SECRET` | Segredo enviado em `X-OTA-Secret` |

**Calibração em nova tela:** no painel principal, use **Auto-ajuste**, **Calibrar (`Ctrl+Alt+F8`)**, **Testar Ler CPF**, **Testar Seleção CD** e **Testar Salvar/Transmitir** antes da primeira emissão em lote.

</details>

### 2. Instalação e Empacotamento Windows

```powershell
python -m pip install -r requirements.txt
python AutomacaoMDFe_V2_4.py

# Gerar executável independente via PyInstaller:
CRIAR_EXE_MDFE_V2_4.bat
```

---

## 📂 Estrutura do Repositório

| Caminho | Papel |
| :--- | :--- |
| `AutomacaoMDFe_V2_4.py` | Aplicação principal (GUI Tkinter, RDP/DPAPI, parser XLSX/XLSB, ajuste multi-DPI, OCR OpenCV de CPF, automação das abas e watchdog). |
| `ia_supervisor.py` / `hotpatch_engine.py` | Diagnóstico técnico assistido por IA, chat operacional e cliente OTA opcional. |
| `preparar_pasta_ia.py` / `.bat` | Download opcional sob demanda de Ollama portátil + modelo local (`IA/`). |
| `config_mdfe_v24.example.json` | Template sanitizado de pontos de calibração, esperas e flags. |
| `AutomacaoMDFe_V2_4.spec` / `.bat` | Build PyInstaller para Windows (`AutomacaoMDFe_V2_4.exe`). |
| `COMO_EXECUTAR_MDFE_V2_4.txt` | Guia rápido para operadores finais. |

---

## 🤖 Desenvolvimento Assistido por IA & Papel do Autor

Este repositório foi desenvolvido com **engenharia assistida por Inteligência Artificial (AI-Assisted Software Engineering)**:
- **Papel humano (Autor):** mapeamento do fluxo real do emissor no RDP, regras de validação cadastral de motoristas, definição dos guardrails de segurança (`ESC`/mouse, proteção anti-duplicação, confirmação de CPF e saltos de tela), calibrações e validação prática em campo.
- **Papel da IA:** implementação do pipeline em Python/OpenCV/Win32, lógica de auto-ajuste de coordenadas multi-DPI, interface gráfica, integração de diagnósticos e documentação.
