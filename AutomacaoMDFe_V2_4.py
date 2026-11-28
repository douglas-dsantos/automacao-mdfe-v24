# -*- coding: utf-8 -*-
"""Automação MDF-e V2.4 — BUSCA MOTORISTA + CPF + SALVAR/TRANSMITIR + PARADA IMEDIATA.

Funcionalidades:
1. Conexão remota RDP assistida (mstsc) com proteção de credenciais Windows DPAPI.
2. Leitura da planilha diária e aba MOTORISTAS com validação rigorosa de CPF (dígitos verificadores).
3. Seleção de CD emitente configurável (CNPJ via config_mdfe_v24.json ou MDFE_CNPJ_CD) com confirmação visual.
4. Digitação do nome do motorista e conferência automática do CPF na tela via OCR em tempo real.
5. Salvar e Transmitir automático ao final de cada manifesto (aguardando e fechando as janelas de mensagem).
6. Fechamento e reabertura automática da janela do MDF-e entre veículos sucessivos.
7. Parada forçada imediata ao pressionar ESC, mexer o mouse ou clicar em Parar, gerando relatório de placas feitas e pendentes.
"""
from __future__ import annotations

import base64
import ctypes
import csv
import json
import math
import os
import re
import subprocess
import struct
import sys
import zlib
import threading
import time
import traceback
import unicodedata
from collections import OrderedDict
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

try:
    import cv2
except Exception:
    cv2 = None
try:
    import numpy as np
except Exception:
    np = None
try:
    from PIL import Image, ImageDraw, ImageFont
except Exception:
    Image = None
    ImageDraw = None
    ImageFont = None

try:
    import pyautogui
    import pyperclip
except Exception:
    pyautogui = None
    pyperclip = None

try:
    import ia_supervisor
    from ia_supervisor import (
        abrir_supervisor_ia_se_solicitado,
        JanelaChatAjudaIA,
        JanelaSupervisorIA,
        descarregar_ollama_ram,
    )
    _TEM_SUPERVISOR_IA = True
except Exception:
    _TEM_SUPERVISOR_IA = False

APP_TITLE = "Automação MDF-e V2.4 — EMISSÃO & PARADA IMEDIATA"
BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "config_mdfe_v24.json"
LEGACY_CONFIG_PATH = BASE_DIR / "config_mdfe_v23.json"
LEGACY_CONFIG_PATH_2 = BASE_DIR / "config_mdfe_v22.json"
LEGACY_CONFIG_PATH_3 = BASE_DIR / "config_mdfe_v21.json"
LOG_PATH = BASE_DIR / "log_automacao_mdfe_v24.txt"
EVIDENCE_DIR = BASE_DIR / "EVIDENCIAS_MDFE_V24"
REPORT_PATH = BASE_DIR / "relatorio_execucao_mdfe_v24.csv"
PLAN_REPORT_PATH = BASE_DIR / "plano_mdfe_v24.csv"
PLATES_SUMMARY_PATH = BASE_DIR / "resumo_placas_mdfe_v24.txt"

DRIVER_SHEET_NAMES = {"MOTORISTAS", "CADASTRO MOTORISTAS", "MOTORISTAS MDFE", "MOTORISTAS MDF E"}
CPF_ROI_WIDTH = 220
CPF_ROI_HEIGHT = 40
# Configure via config_mdfe_v24.json ou variaveis MDFE_CNPJ_CD, MDFE_MUNICIPIO_CARGA e MDFE_FIRST_DRIVER_SENTINEL_CPF
DEFAULT_CNPJ_CD = os.getenv("MDFE_CNPJ_CD", "").strip()
CD_LIST_POSITION = 18
LEGACY_CNPJ_CD_VALUES: set[str] = set()
DEFAULT_MUNICIPIO_CARGA = os.getenv("MDFE_MUNICIPIO_CARGA", "").strip()
DEFAULT_SENTINEL_CPF_A = os.getenv("MDFE_FIRST_DRIVER_SENTINEL_CPF", "").strip()
DEFAULT_SERIES = "880"
MAX_NOTAS_POR_INCLUSAO = 14
DEFAULT_WAIT_BASE = 4.0
DEFAULT_WAIT_PER_NOTE = 0.30
DEFAULT_WAIT_SAVE_MSG = 3.5
DEFAULT_WAIT_TRANSMIT_MSG = 5.5
CAPTURE_KEY_VK = 0x77  # Ctrl+Alt+F8
VK_ESCAPE = 0x1B
MOUSE_MOVE_THRESHOLD_PX = 30

FIELD_LABELS = OrderedDict([
    ("TAB_EMITENTE", "Aba principal Emitente"),
    ("CD_CNPJ", "Campo CNPJ/Nome do emitente (CD Configurado)"),
    ("CD_PESQUISAR", "Botão Pesquisar do CD"),
    ("TAB_DADOS", "Aba Dados"),
    ("DATA_UF", "Dados: UF principal (RS)"),
    ("DATA_TIPO_EMITENTE", "Dados: Tipo de emitente (Não Prestador)"),
    ("DATA_TIPO_TRANSPORTADOR", "Dados: Tipo de transportador (ETC)"),
    ("DATA_UF_CARGA", "Dados: UF do Local de Carregamento (RS)"),
    ("DATA_MUNICIPIO_CARGA", "Dados: Município do Local de Carregamento"),
    ("DATA_UF_DESCARGA", "Dados: UF do Local de Descarregamento (RS)"),
    ("TAB_RODOVIARIO", "Aba Rodoviário"),
    ("SUBTAB_VEICULO_TRACAO", "Rodoviário: subaba Veículo de Tração"),
    ("VEIC_UF", "Veículo de Tração: UF (RS)"),
    ("VEIC_CARROCERIA", "Veículo de Tração: Tipo de Carroceria (Fechada/Baú)"),
    ("VEIC_RODADO", "Veículo de Tração: Tipo de Rodado (Toco)"),
    ("VEIC_TARA", "Veículo de Tração: Tara (5000)"),
    ("VEIC_PLACA", "Veículo de Tração: campo PLACA"),
    ("VEIC_MOTORISTA", "Veículo de Tração: seleção do MOTORISTA (Nome do Condutor)"),
    ("VEIC_CPF", "Veículo de Tração: campo CPF do Condutor (campo cinza ABAIXO do nome)"),
    ("TAB_INFO_DOCUMENTOS", "Aba Informações dos Documentos"),
    ("SUBTAB_MUNICIPIO_DESCARGA", "Documentos: subaba Município de Descarregamento"),
    ("DESC_UF", "Município de Descarregamento: UF (RS)"),
    ("DESC_MUNICIPIO", "Município de Descarregamento: Município"),
    ("DESC_INCLUIR", "Município de Descarregamento: botão INCLUIR"),
    ("SUBTAB_NOTA_FISCAL", "Documentos: subaba Nota Fiscal Eletrônica"),
    ("NF_UF", "Nota Fiscal Eletrônica: UF (RS)"),
    ("NF_MUNICIPIO", "Nota Fiscal Eletrônica: Município referente às notas do lote"),
    ("NF_NUMERO", "Nota Fiscal Eletrônica: Nr. da Nota Fiscal (ex.: 100001,100002)"),
    ("NF_SERIE", "Nota Fiscal Eletrônica: Série da Nota Fiscal (880)"),
    ("NF_INCLUIR", "Nota Fiscal Eletrônica: botão INCLUIR"),
    ("TAB_INFO_ADICIONAIS", "Aba Informações Adicionais"),
    ("ROTA_ADICIONAL", "Informações Adicionais: campo de veículo/rota para este manifesto"),
    ("SALVAR_MDFE", "Botão SALVAR do MDF-e (rodapé da janela)"),
    ("FECHAR_MSG_SALVAR", "Botão OK / Fechar ('X') da janela de mensagem após clicar em Salvar"),
    ("TRANSMITIR_MDFE", "Botão TRANSMITIR do MDF-e (rodapé da janela)"),
    ("FECHAR_MSG_TRANSMITIR", "Botão OK / Fechar ('X') da janela de mensagem após clicar em Transmitir"),
    ("FECHAR_MDFE", "Botão Fechar ('X') da janela do emissor MDF-e"),
    ("ABRIR_MDFE", "Ícone / Atalho na área de trabalho para ABRIR o MDF-e (duplo clique)"),
])

SAVE_TRANSMIT_KEYS = ("SALVAR_MDFE", "FECHAR_MSG_SALVAR", "TRANSMITIR_MDFE", "FECHAR_MSG_TRANSMITIR")
RESTART_KEYS = ("FECHAR_MDFE", "ABRIR_MDFE")
TAB_KEYS = {"TAB_EMITENTE", "TAB_DADOS", "TAB_RODOVIARIO", "SUBTAB_VEICULO_TRACAO",
            "TAB_INFO_DOCUMENTOS", "SUBTAB_MUNICIPIO_DESCARGA", "SUBTAB_NOTA_FISCAL", "TAB_INFO_ADICIONAIS"}
BUTTON_KEYS = {"CD_PESQUISAR", "DESC_INCLUIR", "NF_INCLUIR", "SALVAR_MDFE", "FECHAR_MSG_SALVAR",
               "TRANSMITIR_MDFE", "FECHAR_MSG_TRANSMITIR", "FECHAR_MDFE", "ABRIR_MDFE"}
NON_TEXT_TEST_KEYS = {"VEIC_CPF"}
COMBO_KEYS = {"CD_CNPJ", "DATA_UF", "DATA_TIPO_EMITENTE", "DATA_TIPO_TRANSPORTADOR", "DATA_UF_CARGA",
              "DATA_MUNICIPIO_CARGA", "DATA_UF_DESCARGA", "VEIC_UF", "VEIC_CARROCERIA",
              "VEIC_RODADO", "DESC_UF", "DESC_MUNICIPIO", "NF_UF", "NF_MUNICIPIO"}

# Coordenadas de referência canônicas (tela 1920x1080, âncora "Cadastro Condutor" em x=10, y=68, escala 1.00x)
REF_SCREEN_WIDTH = 1920
REF_SCREEN_HEIGHT = 1080
REF_MENU_X = 10
REF_MENU_Y = 68
REF_TABS_R_X = 675
REF_TABS_R_Y = 114
REF_BOT_X = 322
REF_BOT_Y = 758
REF_LOGO_X = 65
REF_LOGO_Y = 708

DEFAULT_CALIBRATION_POINTS: dict[str, dict[str, int]] = {
    "TAB_EMITENTE": {"x": 63, "y": 133},
    "CD_CNPJ": {"x": 177, "y": 218},
    "CD_PESQUISAR": {"x": 436, "y": 215},
    "TAB_DADOS": {"x": 149, "y": 128},
    "DATA_UF": {"x": 82, "y": 291},
    "DATA_TIPO_EMITENTE": {"x": 248, "y": 285},
    "DATA_TIPO_TRANSPORTADOR": {"x": 574, "y": 287},
    "DATA_UF_CARGA": {"x": 89, "y": 477},
    "DATA_MUNICIPIO_CARGA": {"x": 219, "y": 478},
    "DATA_UF_DESCARGA": {"x": 773, "y": 474},
    "TAB_RODOVIARIO": {"x": 224, "y": 129},
    "SUBTAB_VEICULO_TRACAO": {"x": 134, "y": 175},
    "VEIC_UF": {"x": 260, "y": 347},
    "VEIC_CARROCERIA": {"x": 637, "y": 317},
    "VEIC_RODADO": {"x": 625, "y": 348},
    "VEIC_TARA": {"x": 857, "y": 347},
    "VEIC_PLACA": {"x": 862, "y": 315},
    "VEIC_MOTORISTA": {"x": 780, "y": 493},
    "VEIC_CPF": {"x": 794, "y": 563},
    "TAB_INFO_DOCUMENTOS": {"x": 360, "y": 132},
    "SUBTAB_MUNICIPIO_DESCARGA": {"x": 174, "y": 177},
    "DESC_UF": {"x": 115, "y": 250},
    "DESC_MUNICIPIO": {"x": 386, "y": 244},
    "DESC_INCLUIR": {"x": 110, "y": 661},
    "SUBTAB_NOTA_FISCAL": {"x": 381, "y": 177},
    "NF_UF": {"x": 114, "y": 255},
    "NF_MUNICIPIO": {"x": 369, "y": 259},
    "NF_NUMERO": {"x": 486, "y": 302},
    "NF_SERIE": {"x": 739, "y": 303},
    "NF_INCLUIR": {"x": 119, "y": 650},
    "TAB_INFO_ADICIONAIS": {"x": 843, "y": 132},
    "ROTA_ADICIONAL": {"x": 119, "y": 226},
    "FECHAR_MDFE": {"x": 978, "y": 51},
    "ABRIR_MDFE": {"x": 252, "y": 444},
    "SALVAR_MDFE": {"x": 561, "y": 776},
    "TRANSMITIR_MDFE": {"x": 686, "y": 776},
    "FECHAR_MSG_SALVAR": {"x": 1319, "y": 732},
    "FECHAR_MSG_TRANSMITIR": {"x": 1440, "y": 736},
}

_MDFE_ANCHOR_SPECS = {
    "menu": (10, 68, 140, 30, "eNrNVF1rE0EUJfu9mzSbTYJ/YGDZbGmgCWQL+mjrP1AwYv9DXwTxySL44JtFtNQqxOCbSIkllmottiJUSgxW29TYrm2J1gRKCX4iOjOb2U4++j6H7Nx7z55zucxkVgvp0Xg8Zv9jALIaNuKxKBOzKIoWjMRPMDGLqmpBuDNMzKJpcGfCBhtnpCqyHNKZmEWQRFHS+piYhRMEXlC0BAuzBDiOF0TJ+sUAODgL/FnfGQDHBQIBXrR+MAA8CydYPxkAD08IndFvBiBKItwZzvrDACRZEuDGWH8ZgIiG4XlG9kVWJEFk4vsiyIoiS1Lnnb4PADBfdZCL/Ttd9/Dj257Xs6e/Vx/aL/G8rKmS1aRxcOHMfrM5DR62sc0X/W6zA+/TS81uHOPv0afNr/CcqCiqdUjj8sgXFO56wcdze+uwA+/SLw+7cYy/R582f1Dk4DBB64BCbSjv5+Uk3O1xxAHzhl31axzzaB0vO9eBXf2WBWC029+iy+kHUJr3+5TTi4jMI7+vCWsiz4tKokGhlFog6d5QrtGYtCt7Q1dhjqJXY0kpmUOxlBxtNL6eH8VPh5/QpeTIDt3H86cWUPQ1ET0o8fC7W6ewmtkg6dpnVKeePbUhdcfeIDWRwLS+mszV61iAlzY/obGG6oN8uA+MvsaI6ho8JmufwpvU/FFRRDdi/vbwNuQzH0i9fwmAiy0plhexwDNSfkJjCi6kD6lR9DURwwgpAm/VKGw797x4am7bMedqK6m5W8OfarWVzBqpsQrYayjF5RMswC9oP6HxG6oPqVH0NXpE79Nk2dqlMTG8iYNdLqCsYBYLdhnGoxrLqs7068HiLno8Dqva/S0aa+BC+pAaRV8TiRpwGNVyaVTPnV533Ztgyp0xZ93lAXO24mTdimOXSD1jl1x3eRDyUyggSxY/HX5CYw3We30qzhXIm9jvazQ9GosZEWurHWPoX1HwEvNRZnJrPQPMa/aqXz9uCcZAdmkQCTfPApDt9rdorEEL6bM0AMDEyQLy+xpe0kLhiJGoMgB0oSU1mNhkAP8B+Vyt4A=="),
    "tabs_r": (675, 114, 125, 26, "eNrFkU1rE1EUhu9mXNxFs2kWmd+QnyAIKTYgCCIIIggS6yJizUJFhC5c+JEiVGpaqgWhWBDajpPWFltLm7ZJW/thpyloksZmMnMTqxW6cOHec+fOXG5DbEbI0Jebmfecec57wkyhcIKKNl+xh8M7hUJudbDrdgPyTdP1uv/JoyEtl3719Png0PHoz6arWlwbujOQ7nk8tVPePx7944Uqw9GerqXDhtxvT2Tc7Rz41Rg79EYvb065oA680WRnxgX1wxulbq27oPa90WJ0wwX13Rst3Fj/D3o9xe2KfxJOXUrFWXdxqetrYh73z9ApIbnKBEC1WsfX6B3OVl1p/tqnenl7cr9IVZiW/e8rlTq+RgrOVlxp7upqvbyaaL0NoTDJ+BCKWVd680/QQwuE+pwuKcpIeoC3CZsgmcA9hLdpAT0G9RGu2Ssr3Ft5CQD6KBUWAtrCpAS/tH+c7MoJQrqxBp6WIPrE6e7KMfBYKzkTvjADSHcwb/FpX4IvnLm8zD3N8wXzdjQRArBGiMK6G3mb5Ms7YMTpKpSEecWZoKusAv5eOqCRI5q+lDm6POFEEyEgmDdN1jVNU4F3J43zMo41k3fjFhnQFHEibn0aFDM74E2agqYvprl3YPsuBARzhrHkT8IxCrKUtD0tjTEoDd6NW2Rga0yYMKwmU0FGeMspjA8Xlrh3YPsuBEhquTyKPy+2quXR4FfwkgreKumjMu8CZJGjwoTDMOXlF9xPnV/k3s4ri7ksINSuF+GXk3v1EUnVF1okdaHVOi29OpXTzcmUwptFewIQHUzwCyVG8KbOOrYmz6W4Z3n8LgQUQwi1AxGBawS+7Vu5l0ER62vCZrsLm5F0H5bYE2wVLYDRRxjLNRGe/9dyIaDkjZJn50onJjU064La80bKmY8uqG/eaOz0jAvqL3kFqU8="),
    "bot": (322, 758, 290, 37, "eNrtmktXE0kYhrNhw4LZxHPEzezV/yAq+h9mpceZnR7mzDjnjOOMikYHFQMEb1wUISTkTojhGnLjEkOAkHv6krSJQJQBJCjOfqo6iXwVSHS0svM5pKvrq+73q3rpdLqrm2VZjv3GJ+D4bx6Uh09+O4zKwcSXX7Jet9n19Tin/Psk8E87XZSY8sX36gc9rkrgCRa+YkyUd6nVpiHr1zOsVQ4FivtvUWqttDD06+cZUj8yodIMWekzNKCaiIgGcbGgVeNZy27TYCtl0ZIWBbWW1NY2LbIZm8pHWBQZNkY2stv0yW5EjNaIeJYOL5iWPnz4lwofdtaGhgiHLENrO5TExQTZCX0UniLsg+x7ivow1XvWZBeThO2Ot+/f0WKb74PnIr+S235HlYzSCw6i0KB3812l2PSaQvi/EBl0vs3SI6OeAg5NqzNZyuhswCGfMZStHCHjHP4lC5scb99uUSOTPzRz2I2ZLco8HwEOvTBHtipH1PwCOxQyOrY26bGiGwcOjetXNiljNoNf/GlDeLNyhI3TyKFY0GDfXKfHK80IcGhE82qdMiYTcMitDaxXjoB2SnRIb9tYe0ONlMoKHBpWvXxDGb0BOjTgf1M5/AMu/C1b0oz/8zpDDaHvOXDIqkxmKKPVAYdcqoVM5VhQObFDfvXom1WSZskvsOpzkM2eA9bVkiSeWYBDz3sTRGu6XoKp2l+grHABtRY45FT6ym3bXJTrsxKAgSuxQ8yicjizsgx5efKH6sBudeaAZfnz4Z+agUNDT7ki6Z9xcQfq/0/6B4BDjl5vmU3FNEbJ/S8cyvJcrwMnWXhmWXmVhhiqzd+171anDpjTnw/TNQgcMnczRGvyZAMu2EPt6S+lVw0csvd4Sm+ZPClm+elo/MuGkvb02PExNN9jTqcIfjwaOnE6lXJLFTUSicKNFg2pxAmJpHox5a79TVJtlA6KdbwNrhM7xztMwKHBzhjRmjjRgAvmkELcczEv01Q1iGINbulgLmkDTqpIFbIQ9KigQ09mUiXJJ8NgPTQKt1QvxpqqFwuRPQMAzDyZxOch3xOTQBA7dEG4VT0vOGuORPCKU2oSuOOnBeHWkYizBpUogOv4I9YJoo+MwCHT4yjRyh2/gItzSBXvWZARzp3Gf0g4l1SSy/yxGfJECRya7JoSSqOVSC7kh9Qm5IeCBoF78TGyZwCA6S4bdmiuW88nkgBNtS/pqGkTP0mH1Ij+xFgyWttWiIl1tBDrBJEHBuCQ8UGYaGXrxDN1PkOyIIMkWw/6xGRiAjILmaCrDzhk63Aly3ELJTuVTHpwL3JDwaNBn4+RPQMAuDsm8PWQt1PLcDzg7Cmej9ed4u1SA48XuLwpDkxyvhBTHwl+bCMJteuBQ4b2ENEarzufXxP3LMjwKEHLrmBRFjLB42fAoYlHDv4ThGuxihr/qmF13IObRKT0rs5H2KG497GGgbOwwdrcv9kzKUVjRQtcyg4v5Y7qfEyF6/k2kkCrDtT0beR0UfTY+cL3A+9ZkGHZM5L6XcGiLGSChz3QoYeTn5xERULB2ip9QV11eB51AkZKYn+A76CYFw81xOMOWbUHy9bIoUOqKj3pEK6r8i4SLN3TgppOvlTWobwM+jhr5XsdyjWTCdqfAofG221lrckXotVIDUeC39876GFhpCS29jHx9vj+AOHQsfrcUOoL/QyivkePIcWCIFqgZrwJu49DzRpQ094r61BBBqfI+U04VGgmUHQDh8YUE2WOnjNV+RzY6smafPfFw5WIlHSobRRPMnoUag5SIxcLWVWLVM9xSIE7K6nnYugUW6UXq+IC1+tzqySBOwMgx8DdANEaqzufX8vtmZc5eySAVutzDnF7shC0dkGHWie4MsjEkydaOYt6318rF4XVEnlRpBS21lE8T+1RaISkQI3wbRVwSH0nJFCmtQM4NNIyKVQOu3wEz1N72rSvUmlqRP/uBw6pmqJpysgfxYBD9+zpyuFoHsYO2a/0rixnMssUwPfDXONN4NCtRhYHl+kg3nDLL4d39buvuCjqF+dy/dWFHErM3NWsvqY3p8I3Et+y6xztSZumx+AYGr7trOD8kPP2sHhN3dm5vkEP9iJxb3+R2aDL2u/wmtouG1vfqBTrYzJ05xoL+7V/Bt5RezywbvnVCxyau2hZp/v8YeaCA8zk+5s7hYo96hC6mv343j5sv9sp7FAi67oEf2rYeOcfruwOPd4vNTYH4RNF4zX96k5lWNVfNTL4vQ8mpL9xW+eYpcFo92X5PHHRNd9yuXt0lhY25VWZm3i5YannisI8NUufKbPiSg++3E0IfNw73nb9+iXZ13Pj2o0+b9F1qbcPRWWUaGzscBW9/eE3NDdS04djabxrWMQJEi+FZNQ/N2ZoUn41Ko3ZFdz78orLrFEpadCvMdmXmGL96KxVR0efGIvOOpt7QYBP8Fw8wsbDviAFIsx+LyhFgnQIBCPx/W6fYuEgfcK71xQMw7DMtxfNSvIfz2UExg=="),
    "logo": (65, 708, 116, 116, "eNrtmdlvG9cVxv+xvqTIQx7cx/gxL81LgsSwxcikSJrabcdNnKSRA7WO4cRAFgZInCaO0rhGbdeqXddSKtnkcPaFm7Vw0VCz3H16LrM8pyAjQ+58EAYEBpjf3HPO/c65I1VNlWo01Z6AlP8TVZ6A1saq9V+kv49VN3+R0p2bKlXq8U+D367/j3oSzINz9tTjU6VKleqgZaZKlSpVqlSpUqVKlSpVqqdcjmkYpmXWatWqahh2w9WeTqY1vBqqqli2YVieUTkAJkANQzcMo2rput3WH/76TAispasQUKfimWbVqB0I07Z1RbXtdqXVaGj1fv/pZGqm4+jVmuvudENCoiDaOQCmBcyK0mj0+4au6/dWPvz1mapkPgLm3seTr7xSnHwtO5bH2joEz3EczdU1TVcUuFi6ZTU82CF121CUqubu7vqheuVKbmGqeFiZqgU70GzU66YFO99yXNeV5Qq149Trj00N/kWm283mluNdv34yNz8/lmVu9Xp9PwrD3mDQ63V6u45TMaT32I+73T7c6/f29gaDwfL5paU/nJ7PjIPp9gjhCYjICxeB4zzSTV2vOXsIxUIkiRCcMeov5fPTU9mlcTBrWwgxnnCOJFOIQIba1DS1FScJo0KKxXG4tzgxkcu8duGwMvWujJ8MK00opcy9f7/iANPuMngFhBnjDAWBX588fjx3qnhtHMxmnPwokTDG0MaNG0oDPKcVCvkebLhQSrF6YnJy9vTxm+Ng1kPAUSYvwBT80erqTguYOxTizQiDpcNKGVsrzs/nSidGmBOMn+UyQiCNvs/h8TRij8vlluZsboacQ8HCnwQSIv46fe5cPpftHlZmG5IFuQwCQYAZs+1yuWmBFWHGKZWZpDLLKPiidPZs4eTi3jjy6UumSAgJA3g+Yd1yuW7ZnY7ANI5FJ0CIQOGircszs7OnTry/Pw4mFXI5grFmFxbK6KBctnULcAjDxt3oYkxlbOtvzxaLpRMr8Sjz3E+S4YOkcf6gBUxBUblsKDb8IrA1/e92oGoJ3HDnpwuF0uS/yeFlYixNnH1tSyZh5XJN2wISx5R+/80e5xTBjSpEtlQqqmwcTA5pE5wSclHDksnL5aobgzuIEKEr/yBQtJhjfCtfmJk5teiMhxlBvXCC0NsKhm0omZUtGWsxCIKFTSifgPIo+iKfm5srnWvQEeY5zbbrluo4XVm0HDHHWfBgXwDrxo21AR32zJWVQl2+x2A/DGeOz5RK2T+H4vAxPUv1vJ5sHPB8VT3TITAxSOa9UECpCvzOO0uAJAyzTuf5CdifmU+iEZi6ZlmepTUavqxQsIQHD86jodnx27fvEhGGmJvHjn3LSBQRJlT1N9m5QuHVmyMxYZp0Tb3dDgEEJHb9+kUG5QmL3tj4DxdxTNlnExMKjijllK+uPjM1PzV1TEEj1K0B84dtmtvbREBlckE//fQqoZBPIRoNj2PoJp3ixYvDAuZ4/6OPjuQXstmT24gcLqYJQ7plWNA+pL0zsb+8/M8ID2MbRQFUDcP3MuvrAw6/EPPfeuuF4nw2u+DjUbxvyLR7vWQ47rCdN97Q4x/6y7CMGdv54M1eD+MBxiHfymReLgDz3QCNxNR107D7/SGToObiYhvBaC1ILJng++aZz6GNYVgnZbWjR3+fX8jlLoWjMDXd86wapAt4sKjoXxcu7Lb5cMaD9LIOxitZ69atiMIAEQZrzz03VZjOZO4MODtcTF13Xau2zWWnkvPO3y5f3m7/NMvymO/uzr3rra+70GgIQ989++zsdGFiYjPmI+1PxzHVHTnWYTnXfXL1aqstXSiRzIDduVNQ1hQF4TiGvvaXI0cm35zN581BuD9KDVmWIY8NYKvgfnjp9m2nDfMfHFzA1Fl/efnC9p+uXcMYRVHYff/FF8/lM1NTzVj4I3zH0+XBtg8nQCE7d7ZzU29BadBlkiLINrc3Err2/V1PAgg/P75S5fMrz6A8MNEcbiY8mOBbvlJgrmcgrwFw1BaBCxBgNFz/GU+r/oIyodFkGPzmaNH/3jzVqUSD9gIfaVhwKcKez9JEByDmHh42vMeNYlMLzBZeOa99xqPY9/f59DrWOd3L7008/LpahWRcIR1NoGpOQEwqWTef73ZfNignEP9wCT9ffbuXU/zgc7hQLi18dtMJlMora72MWL/BVoxwIs="),
}

ALIASES = {
    "veiculo": ["VEICULO", "VEIC", "VEIC_CODIGO", "COD VEICULO", "CODIGO VEICULO", "VEICULO CODIGO", "ID VEICULO", "NOME VEICULO", "TIPO VEICULO", "VEIC_TIPO"],
    "placa": ["VEIC_PLACA", "PLACA", "PLACA VEICULO", "VEICULO PLACA", "PLACA DO VEICULO"],
    "motorista": ["VEIC_MOTORISTA", "MOTORISTA", "NOME MOTORISTA", "MOTORISTA NOME", "CONDUTOR", "NOME DO CONDUTOR"],
    "municipio": ["MUNICIPIO", "CIDADE", "DESTINO", "MUNICIPIO DESTINO", "CIDADE DESTINO"],
    "notas": ["NF_NUMERO", "NUMERO NF", "NUM NF", "NOTA FISCAL", "NOTAS FISCAIS", "NUMERO NOTA", "NUMERO NOTA FISCAL", "NOTAS", "NFS"],
    "serie": ["NF_SERIE", "SERIE NF", "SERIE", "SÉRIE", "SERIE NOTA", "SERIE NOTAS"],
}

# ---------- Gerenciamento de Configuração ----------

def _normalize_loaded_config(data: dict) -> dict:
    cal = data.setdefault("calibration", {})
    pts = cal.setdefault("points", {})
    # Preenche quaisquer pontos ausentes com as coordenadas de referência canônicas
    for k, default_pt in DEFAULT_CALIBRATION_POINTS.items():
        if not isinstance(pts.get(k), dict) or "x" not in pts[k] or "y" not in pts[k]:
            pts[k] = dict(default_pt)

    # Se os campos principais estão na escala 1.0x (TAB_EMITENTE ~ 63, 133), mas SALVAR_MDFE foi
    # calibrado em um monitor de escala reduzida (~0.80x, ex. 446, 592), unifica na referência 1.0x
    emit = pts.get("TAB_EMITENTE", {})
    salvar = pts.get("SALVAR_MDFE", {})
    if (
        isinstance(emit, dict)
        and isinstance(salvar, dict)
        and not salvar.get("normalized")
        and abs(int(emit.get("x", 63)) - 63) <= 25
        and int(salvar.get("y", 776)) < 680
    ):
        for k in SAVE_TRANSMIT_KEYS:
            if k in pts and isinstance(pts[k], dict):
                raw_x, raw_y = int(pts[k]["x"]), int(pts[k]["y"])
                if k in ("SALVAR_MDFE", "TRANSMITIR_MDFE"):
                    ref_pt = DEFAULT_CALIBRATION_POINTS[k]
                    pts[k] = {"x": ref_pt["x"], "y": ref_pt["y"], "raw_x": raw_x, "raw_y": raw_y, "normalized": True}
                else:
                    # Normaliza da escala ~0.80x (mx=8, my=24) para a referência canônica 1.0x (mx=10, my=68)
                    nx = int(round(REF_MENU_X + (raw_x - 8) / 0.80))
                    ny = int(round(REF_MENU_Y + (raw_y - 24) / 0.80))
                    pts[k] = {"x": nx, "y": ny, "raw_x": raw_x, "raw_y": raw_y, "normalized": True}

    if not cal.get("screen_size"):
        cal["screen_size"] = [REF_SCREEN_WIDTH, REF_SCREEN_HEIGHT]

    waits = data.setdefault("waits", {})
    if float(waits.get("include_base", 0) or 0) <= 3.0:
        waits["include_base"] = DEFAULT_WAIT_BASE
    if float(waits.get("include_per_note", 0) or 0) <= 0.2:
        waits["include_per_note"] = DEFAULT_WAIT_PER_NOTE
    if float(waits.get("after_type", 0) or 0) < 0.9:
        waits["after_type"] = 0.9
    if float(waits.get("after_select", 0) or 0) < 0.8:
        waits["after_select"] = 0.8

    data.setdefault("cnpj_cd", DEFAULT_CNPJ_CD)
    data.setdefault("municipio_carga", DEFAULT_MUNICIPIO_CARGA)
    data.setdefault("first_driver_sentinel_cpf", DEFAULT_SENTINEL_CPF_A)
    data.setdefault("url_servidor_nuvem", os.getenv("CLOUD_SUPERVISOR_URL", "").strip())
    data.setdefault("aprovacao_remota_ativa", True)
    data.setdefault("usar_ia_local_pasta_ia", True)
    data.setdefault("ollama_model", "qwen2.5-coder:3b")
    data.setdefault("provedor_ia", "servidor_central")
    return data


def _load_config() -> dict:
    for candidate in (CONFIG_PATH, LEGACY_CONFIG_PATH, LEGACY_CONFIG_PATH_2, LEGACY_CONFIG_PATH_3):
        try:
            data = json.loads(candidate.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return _normalize_loaded_config(data)
        except FileNotFoundError:
            continue
        except Exception:
            continue
    return _normalize_loaded_config({})


def _save_config(config: dict) -> None:
    tmp = CONFIG_PATH.with_suffix(".tmp")
    tmp.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(CONFIG_PATH)


class DATA_BLOB(ctypes.Structure):
    _fields_ = [("cbData", ctypes.c_ulong), ("pbData", ctypes.POINTER(ctypes.c_ubyte))]


def _win_blob(data: bytes):
    buf = (ctypes.c_ubyte * len(data)).from_buffer_copy(data)
    return DATA_BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte))), buf


def protect_password(password: str) -> str:
    if os.name != "nt":
        raise RuntimeError("A proteção de senha funciona somente no Windows.")
    raw = password.encode("utf-8")
    src, keepalive = _win_blob(raw)
    out = DATA_BLOB()
    crypt32 = ctypes.windll.crypt32
    protect = crypt32.CryptProtectData
    protect.argtypes = [ctypes.POINTER(DATA_BLOB), ctypes.c_wchar_p, ctypes.POINTER(DATA_BLOB), ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong, ctypes.POINTER(DATA_BLOB)]
    protect.restype = ctypes.c_int
    ok = protect(ctypes.byref(src), None, None, None, None, 0x1, ctypes.byref(out))
    if not ok:
        raise ctypes.WinError()
    try:
        encrypted = ctypes.string_at(out.pbData, out.cbData)
        return base64.b64encode(encrypted).decode("ascii")
    finally:
        local_free = ctypes.windll.kernel32.LocalFree
        local_free.argtypes = [ctypes.c_void_p]
        local_free.restype = ctypes.c_void_p
        local_free(ctypes.cast(out.pbData, ctypes.c_void_p))


def unprotect_password(value: str) -> str:
    if os.name != "nt":
        raise RuntimeError("A leitura de senha protegida funciona somente no Windows.")
    encrypted = base64.b64decode(value.encode("ascii"))
    src, keepalive = _win_blob(encrypted)
    out = DATA_BLOB()
    crypt32 = ctypes.windll.crypt32
    unprotect = crypt32.CryptUnprotectData
    unprotect.argtypes = [ctypes.POINTER(DATA_BLOB), ctypes.POINTER(ctypes.c_wchar_p), ctypes.POINTER(DATA_BLOB), ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong, ctypes.POINTER(DATA_BLOB)]
    unprotect.restype = ctypes.c_int
    ok = unprotect(ctypes.byref(src), None, None, None, None, 0x1, ctypes.byref(out))
    if not ok:
        raise ctypes.WinError()
    try:
        return ctypes.string_at(out.pbData, out.cbData).decode("utf-8")
    finally:
        local_free = ctypes.windll.kernel32.LocalFree
        local_free.argtypes = [ctypes.c_void_p]
        local_free.restype = ctypes.c_void_p
        local_free(ctypes.cast(out.pbData, ctypes.c_void_p))


class FILETIME(ctypes.Structure):
    _fields_ = [("dwLowDateTime", ctypes.c_ulong), ("dwHighDateTime", ctypes.c_ulong)]


class CREDENTIALW(ctypes.Structure):
    _fields_ = [
        ("Flags", ctypes.c_ulong), ("Type", ctypes.c_ulong), ("TargetName", ctypes.c_wchar_p),
        ("Comment", ctypes.c_wchar_p), ("LastWritten", FILETIME), ("CredentialBlobSize", ctypes.c_ulong),
        ("CredentialBlob", ctypes.POINTER(ctypes.c_ubyte)), ("Persist", ctypes.c_ulong),
        ("AttributeCount", ctypes.c_ulong), ("Attributes", ctypes.c_void_p),
        ("TargetAlias", ctypes.c_wchar_p), ("UserName", ctypes.c_wchar_p),
    ]


def store_rdp_credential(host: str, username: str, password: str, persistent: bool) -> None:
    if os.name != "nt":
        raise RuntimeError("A conexão RDP com preenchimento de credenciais exige Windows.")
    target = f"TERMSRV/{host}"
    secret = password.encode("utf-16-le") + b"\x00\x00"
    secret_buf = (ctypes.c_ubyte * len(secret)).from_buffer_copy(secret)
    cred = CREDENTIALW()
    cred.Flags = 0
    cred.Type = 2
    cred.TargetName = target
    cred.Comment = "Credencial da automação MDF-e"
    cred.CredentialBlobSize = len(secret)
    cred.CredentialBlob = ctypes.cast(secret_buf, ctypes.POINTER(ctypes.c_ubyte))
    cred.Persist = 2 if persistent else 1
    cred.AttributeCount = 0
    cred.Attributes = None
    cred.TargetAlias = None
    cred.UserName = username
    cred_write = ctypes.windll.advapi32.CredWriteW
    cred_write.argtypes = [ctypes.POINTER(CREDENTIALW), ctypes.c_ulong]
    cred_write.restype = ctypes.c_int
    if not cred_write(ctypes.byref(cred), 0):
        raise ctypes.WinError()


def delete_rdp_credential(host: str) -> None:
    if os.name != "nt":
        return
    try:
        delete = ctypes.windll.advapi32.CredDeleteW
        delete.argtypes = [ctypes.c_wchar_p, ctypes.c_ulong, ctypes.c_ulong]
        delete.restype = ctypes.c_int
        delete(f"TERMSRV/{host}", 2, 0)
    except Exception:
        pass


# ---------- Normalização e Validação ----------

def norm_header(value: Any) -> str:
    text = unicodedata.normalize("NFKD", str(value or ""))
    text = "".join(c for c in text if not unicodedata.combining(c)).upper()
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def norm_value(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def strip_accents(value: Any) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", str(value or "")) if not unicodedata.combining(c))


def clean_driver_name(value: Any) -> str:
    text = strip_accents(value).upper()
    text = re.sub(r"\s*\(\s*SUPLENTE\s*\)\s*", " ", text, flags=re.I)
    text = re.sub(r"\bSUPLENTE\b", " ", text, flags=re.I)
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def get_driver_search_term(driver_name: str, registry_name: str = "", is_shared: bool = False) -> str:
    source = registry_name or driver_name
    words = clean_driver_name(source).split()
    if not words:
        words = clean_driver_name(driver_name).split()
    if not words:
        raise ValueError("Nome de motorista vazio: não é possível pesquisar no emissor.")
    if is_shared and len(words) >= 2:
        if words[1] in ("DE", "DA", "DO", "DOS", "DAS") and len(words) >= 3:
            return f"{words[0]} {words[1]} {words[2]}"
        return f"{words[0]} {words[1]}"
    return words[0]


def driver_search_term(value: Any) -> str:
    words = clean_driver_name(value).split()
    if not words:
        raise ValueError("Nome de motorista vazio: não é possível pesquisar no emissor.")
    return words[0]


def only_digits(value: Any) -> str:
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r"\D", "", str(value or ""))


def cpf_is_valid(value: Any) -> bool:
    cpf = only_digits(value)
    if len(cpf) != 11 or cpf == cpf[0] * 11:
        return False
    for length in (9, 10):
        total = sum(int(cpf[i]) * (length + 1 - i) for i in range(length))
        digit = (total * 10 % 11) % 10
        if digit != int(cpf[length]):
            return False
    return True


def canonical_cpf(value: Any) -> str:
    digits = only_digits(value)
    if len(digits) == 10:
        padded = "0" + digits
        if cpf_is_valid(padded):
            return padded
    return digits if len(digits) == 11 and cpf_is_valid(digits) else ""


def format_cpf(value: Any) -> str:
    cpf = canonical_cpf(value)
    return f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}" if cpf else "(CPF não legível)"


def mask_cpf(value: Any) -> str:
    cpf = canonical_cpf(value)
    return f"***.{cpf[3:6]}.{cpf[6:9]}-**" if cpf else "(CPF não legível)"


def parse_driver_registry(rows: list[list[Any]]) -> tuple[dict[str, list[dict]], list[str]]:
    name_aliases = {norm_header(x) for x in (
        "NOME NO MDF-E", "NOME MDF-E", "NOME MDFE", "NOME NO MDFE",
        "MOTORISTA MDF-E", "MOTORISTA MDFE", "NOME DO MOTORISTA", "MOTORISTA", "NOME COMPLETO", "NOME"
    )}
    cpf_aliases = {norm_header(x) for x in ("CPF", "CPF MOTORISTA", "CPF DO MOTORISTA", "DOCUMENTO CPF")}
    header_row = None
    name_col = cpf_col = None
    for idx, row in enumerate(rows[:15]):
        vals = [norm_header(x) for x in row]
        ncol = next((i for i, v in enumerate(vals) if v in name_aliases), None)
        ccol = next((i for i, v in enumerate(vals) if v in cpf_aliases), None)
        if ncol is not None and ccol is not None:
            header_row, name_col, cpf_col = idx, ncol, ccol
            break
    if header_row is None:
        raise RuntimeError("Na aba MOTORISTAS, preciso dos cabeçalhos 'NOME' e 'CPF' nas primeiras 15 linhas.")

    registry: dict[str, list[dict]] = {}
    warnings: list[str] = []
    cpf_owners: dict[str, str] = {}
    for rownum in range(header_row + 1, len(rows)):
        row = rows[rownum]
        name = norm_value(row[name_col] if name_col < len(row) else None)
        raw_cpf = row[cpf_col] if cpf_col < len(row) else None
        if not name and not norm_value(raw_cpf):
            continue
        cpf = canonical_cpf(raw_cpf)
        if not name:
            warnings.append(f"Aba MOTORISTAS, linha {rownum + 1}: CPF informado sem nome.")
            continue
        if not cpf_is_valid(cpf):
            warnings.append(f"Aba MOTORISTAS, linha {rownum + 1}: CPF inválido ou incompleto para '{name}'. Formate a coluna CPF como Texto e confira os 11 dígitos.")
            continue
        key = clean_driver_name(name)
        if not key:
            warnings.append(f"Aba MOTORISTAS, linha {rownum + 1}: nome não utilizável.")
            continue
        if cpf in cpf_owners and cpf_owners[cpf] != key:
            warnings.append(f"Aba MOTORISTAS, linhas com nomes '{cpf_owners[cpf]}' e '{key}' usam o mesmo CPF ({mask_cpf(cpf)}). Confira duplicidade.")
        cpf_owners[cpf] = key
        existing = registry.setdefault(key, [])
        if any(item["cpf"] == cpf for item in existing):
            warnings.append(f"Aba MOTORISTAS, linha {rownum + 1}: cadastro duplicado para '{name}'.")
            continue
        existing.append({"name": name, "cpf": cpf, "row": rownum + 1})
    if not registry:
        warnings.append("Aba MOTORISTAS não contém nenhum cadastro válido de nome + CPF.")
    return registry, warnings


def _all_driver_records(registry: dict[str, list[dict]]) -> list[dict]:
    out = []
    seen = set()
    for entries in registry.values():
        for item in entries:
            ident = (item.get("row"), item.get("cpf"), clean_driver_name(item.get("name", "")))
            if ident not in seen:
                seen.add(ident)
                out.append(item)
    return out


def find_driver_registry_matches(primary_name: Any, registry: dict[str, list[dict]]) -> tuple[list[dict], str]:
    key = clean_driver_name(primary_name)
    words = key.split()
    if not words:
        return [], "sem nome"
    records = _all_driver_records(registry)

    exact = [r for r in records if clean_driver_name(r.get("name", "")) == key]
    if exact:
        return exact, "nome completo normalizado"

    first = words[0]
    if len(words) >= 2:
        last = words[-1]
        scored = []
        for r in records:
            rw = clean_driver_name(r.get("name", "")).split()
            if not rw:
                continue
            score = 0
            if rw[0] == first and rw[-1] == last:
                score = 100
            elif first in rw and last in rw:
                score = 80
            if score:
                scored.append((score, r))
        if scored:
            top = max(score for score, _ in scored)
            return [r for score, r in scored if score == top], "primeiro nome + sobrenome"

    first_matches = []
    for r in records:
        rw = clean_driver_name(r.get("name", "")).split()
        if rw and rw[0] == first:
            first_matches.append(r)
    return first_matches, "somente primeiro nome" if first_matches else "não encontrado"


def open_workbook_names(path: str) -> list[str]:
    ext = Path(path).suffix.lower()
    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            return list(wb.sheetnames)
        finally:
            wb.close()
    if ext == ".xlsb":
        try:
            import pandas as pd
            return list(pd.ExcelFile(path, engine="pyxlsb").sheet_names)
        except Exception as exc:
            raise RuntimeError("Para ler XLSB, instale: py -m pip install pandas pyxlsb\n" + str(exc))
    raise RuntimeError("Formato não suportado. Use .xlsx, .xlsm ou .xlsb.")


def read_sheet_rows(path: str, sheet_name: str) -> list[list[Any]]:
    ext = Path(path).suffix.lower()
    if ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb[sheet_name]
            return [list(row) for row in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    if ext == ".xlsb":
        import pandas as pd
        df = pd.read_excel(path, sheet_name=sheet_name, engine="pyxlsb", dtype=object)
        values = [list(df.columns)]
        values.extend(df.where(df.notna(), "").values.tolist())
        return values
    raise RuntimeError("Formato não suportado. Use .xlsx, .xlsm ou .xlsb.")


def identify_header(rows: list[list[Any]]) -> tuple[int, dict[str, int]]:
    aliases = {key: {norm_header(a) for a in vals} for key, vals in ALIASES.items()}
    best: tuple[int, dict[str, int]] | None = None
    for row_idx, row in enumerate(rows[:15]):
        cells = [norm_header(v) for v in row]
        mapped: dict[str, int] = {}
        for key, names in aliases.items():
            for col_idx, value in enumerate(cells):
                if value in names:
                    mapped[key] = col_idx
                    break
        score = sum(k in mapped for k in ("placa", "motorista", "municipio", "notas"))
        if best is None or score > best[0]:
            best = (score, {"_header_row": row_idx, **mapped})
    if best is None or best[0] < 4:
        raise RuntimeError(
            "Não consegui reconhecer automaticamente os cabeçalhos.\n"
            "Preciso encontrar colunas equivalentes a PLACA, MOTORISTA, MUNICÍPIO e NF_NUMERO.\n"
            "Confira se a linha de cabeçalho está entre as primeiras 15 linhas da aba."
        )
    return best[1]["_header_row"], best[1]


def parse_notes_cell(value: Any) -> list[str]:
    text = norm_value(value)
    if not text:
        return []
    tokens = re.split(r"[,;|/\n\r]+", text)
    return [t.strip() for t in tokens if t.strip()]


def normalize_note(value: str) -> str:
    v = str(value).strip()
    if re.fullmatch(r"\d+\.0+", v):
        v = v.split(".", 1)[0]
    if not re.fullmatch(r"\d{6}", v):
        raise ValueError(f"nota '{value}' não tem exatamente 6 dígitos")
    return v


def build_data(rows: list[list[Any]], default_series: str = DEFAULT_SERIES, series_by_city: Optional[dict[str, str]] = None, driver_registry: Optional[dict[str, list[dict]]] = None) -> tuple[list[dict], list[str]]:
    header_row, cols = identify_header(rows)
    required = ["placa", "motorista", "municipio", "notas"]
    missing = [k for k in required if k not in cols]
    if missing:
        raise RuntimeError("Colunas ausentes: " + ", ".join(missing))

    vehicles: OrderedDict[str, dict] = OrderedDict()
    warnings: list[str] = []
    seen_notes: dict[tuple[str, str], tuple[str, str, int]] = {}
    last_vehicle_id = ""
    last_plate = ""
    last_driver = ""
    city_series_map = series_by_city or {}
    fixed_series = (norm_value(default_series) or DEFAULT_SERIES)

    for row_idx in range(header_row + 1, len(rows)):
        row = rows[row_idx]
        get = lambda key: row[cols[key]] if key in cols and cols[key] < len(row) else None
        raw_vehicle = norm_value(get("veiculo")).upper() if "veiculo" in cols else ""
        raw_plate = norm_value(get("placa")).upper()
        raw_driver = norm_value(get("motorista"))
        city = norm_value(get("municipio"))
        notes_raw = parse_notes_cell(get("notas"))

        if not any([raw_vehicle, raw_plate, raw_driver, city, notes_raw]):
            continue

        if raw_vehicle or raw_plate:
            last_vehicle_id = raw_vehicle or raw_plate
            last_plate = raw_plate
            last_driver = raw_driver
        elif raw_driver:
            last_driver = raw_driver

        vehicle_id = raw_vehicle or last_vehicle_id or raw_plate
        plate = raw_plate or last_plate
        driver = raw_driver or last_driver

        errors = []
        if not vehicle_id: errors.append("veículo vazio")
        if not plate: errors.append("placa vazia")
        if not driver: errors.append("motorista vazio")
        if not city: errors.append("município vazio")
        if not notes_raw: errors.append("sem nota fiscal")
        if errors:
            warnings.append(f"Linha {row_idx + 1}: " + ", ".join(errors))
            continue

        explicit_series = norm_value(get("serie")) if "serie" in cols else ""
        series = explicit_series or city_series_map.get(norm_header(city), "") or fixed_series or DEFAULT_SERIES
        if series != DEFAULT_SERIES:
            warnings.append(f"Linha {row_idx + 1}: série {series} difere do manual (série fixa {DEFAULT_SERIES}).")
            continue

        good_notes: list[str] = []
        for token in notes_raw:
            try:
                nf = normalize_note(token)
                key = (series, nf)
                if key in seen_notes:
                    prev_vehicle, prev_city, prev_row = seen_notes[key]
                    warnings.append(
                        f"Nota duplicada série {series}, NF {nf}: linhas {prev_row} e {row_idx + 1} "
                        f"(veículos {prev_vehicle}/{vehicle_id}, municípios {prev_city}/{city})."
                    )
                    continue
                seen_notes[key] = (vehicle_id, city, row_idx + 1)
                good_notes.append(nf)
            except ValueError as exc:
                warnings.append(f"Linha {row_idx + 1}: {exc}")

        if not good_notes:
            continue
        if vehicle_id not in vehicles:
            vehicles[vehicle_id] = {"id": vehicle_id, "placa": plate, "motorista": driver, "cities": OrderedDict(), "source_rows": []}
        v = vehicles[vehicle_id]
        if v["placa"].casefold() != plate.casefold():
            warnings.append(f"Linha {row_idx + 1}: veículo {vehicle_id} tem placas conflitantes: '{v['placa']}' e '{plate}'.")
        if v["motorista"].casefold() != driver.casefold():
            warnings.append(f"Linha {row_idx + 1}: veículo {vehicle_id} tem motoristas conflitantes: '{v['motorista']}' e '{driver}'.")
        v["source_rows"].append(row_idx + 1)
        if city not in v["cities"]:
            v["cities"][city] = {"municipio": city, "serie": DEFAULT_SERIES, "notas": []}
        v["cities"][city]["notas"].extend(good_notes)

    result = []
    for v in vehicles.values():
        for city in v["cities"].values():
            city["lotes"] = [city["notas"][i:i + MAX_NOTAS_POR_INCLUSAO] for i in range(0, len(city["notas"]), MAX_NOTAS_POR_INCLUSAO)]
        v["total_notas"] = sum(len(g["notas"]) for g in v["cities"].values())
        v["total_municipios"] = len(v["cities"])
        v["total_lotes"] = sum(len(g["lotes"]) for g in v["cities"].values())
        if driver_registry is not None:
            matches, match_method = find_driver_registry_matches(v["motorista"], driver_registry)
            distinct_cpfs = {item["cpf"] for item in matches}
            v["driver_match_method"] = match_method
            if not matches:
                warnings.append(f"Veículo {v['id']} / placa {v['placa']}: motorista '{v['motorista']}' não encontrado na aba MOTORISTAS.")
            elif len(distinct_cpfs) == 1:
                v["expected_cpf"] = next(iter(distinct_cpfs))
                chosen = next(item for item in matches if item["cpf"] == v["expected_cpf"])
                v["driver_registry_name"] = chosen["name"]
                v["driver_registry_row"] = chosen["row"]
            else:
                v["driver_candidates"] = matches
        result.append(v)
    if not result:
        warnings.append("Nenhum veículo válido foi encontrado.")

    first_names = []
    for v in result:
        w = clean_driver_name(v.get("driver_registry_name") or v["motorista"]).split()
        if w:
            first_names.append(w[0])
    for v in result:
        w = clean_driver_name(v.get("driver_registry_name") or v["motorista"]).split()
        is_shared = (first_names.count(w[0]) > 1) if w else False
        v["driver_search_term"] = get_driver_search_term(v["motorista"], v.get("driver_registry_name", ""), is_shared)

    return result, warnings


def summarize_plan(vehicles: list[dict]) -> dict:
    return {
        "veiculos": len(vehicles),
        "municipios": sum(v["total_municipios"] for v in vehicles),
        "notas": sum(v["total_notas"] for v in vehicles),
        "lotes": sum(v["total_lotes"] for v in vehicles),
    }


def write_plan_report(vehicles: list[dict], warnings: list[str]) -> None:
    with PLAN_REPORT_PATH.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["TIPO", "VEICULO", "PLACA", "MOTORISTA", "MUNICIPIO", "SERIE", "LOTE", "QTD_NOTAS", "NOTAS", "OBSERVACAO"])
        for v in vehicles:
            for city in v["cities"].values():
                for ix, batch in enumerate(city["lotes"], 1):
                    w.writerow(["PLANO", v["id"], v["placa"], v["motorista"], city["municipio"], city["serie"], ix, len(batch), ",".join(batch), "Não executado"])
        for warn in warnings:
            w.writerow(["AVISO", "", "", "", "", "", "", "", "", warn])


# ---------- Controle de Parada Forçada Imediata (ESC / Mouse / Botão Parar) ----------

class ForcedStopError(InterruptedError):
    """Exceção disparada imediatamente ao pressionar ESC, mexer o mouse ou clicar em Parar."""


class _POINT(ctypes.Structure):
    _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]


_ACTIVE_STOP_EVENT: Optional[threading.Event] = None
_STOP_REASON: str = ""
_ROBOT_ACTION_LOCK = threading.Lock()
_ROBOT_MOVING_MOUSE: bool = False
_PAUSED_FOR_DIALOG: bool = False
_EXPECTED_MOUSE_POS: Optional[tuple[int, int]] = None
_LAST_ROBOT_MOUSE_TIME: float = 0.0


def _get_cursor_pos() -> tuple[int, int]:
    if os.name == "nt":
        pt = _POINT()
        ctypes.windll.user32.GetCursorPos(ctypes.byref(pt))
        return int(pt.x), int(pt.y)
    if pyautogui is not None:
        pos = pyautogui.position()
        return int(pos.x), int(pos.y)
    return (0, 0)


def _check_abort(stop_event: Optional[threading.Event] = None) -> None:
    ev = stop_event or _ACTIVE_STOP_EVENT
    if ev is not None and ev.is_set():
        raise ForcedStopError(_STOP_REASON or "Execução interrompida imediatamente pelo usuário.")


def _auto_sleep(seconds: float, stop_event: Optional[threading.Event] = None) -> None:
    _check_abort(stop_event)
    if seconds <= 0:
        return
    end_time = time.perf_counter() + seconds
    while True:
        _check_abort(stop_event)
        remaining = end_time - time.perf_counter()
        if remaining <= 0:
            break
        time.sleep(min(0.02, remaining))


def robot_click(x: int, y: int, double: bool = False) -> None:
    global _ROBOT_MOVING_MOUSE, _EXPECTED_MOUSE_POS, _LAST_ROBOT_MOUSE_TIME
    _check_abort()
    with _ROBOT_ACTION_LOCK:
        _ROBOT_MOVING_MOUSE = True
        _EXPECTED_MOUSE_POS = (int(x), int(y))
        try:
            pyautogui.moveTo(int(x), int(y))
            time.sleep(0.04)
            if double:
                pyautogui.doubleClick(int(x), int(y), interval=0.08)
            else:
                pyautogui.mouseDown(int(x), int(y))
                time.sleep(0.05)
                pyautogui.mouseUp(int(x), int(y))
            time.sleep(0.05)
        finally:
            _EXPECTED_MOUSE_POS = _get_cursor_pos()
            _LAST_ROBOT_MOUSE_TIME = time.perf_counter()
            _ROBOT_MOVING_MOUSE = False
    _check_abort()


def robot_double_click(x: int, y: int) -> None:
    robot_click(x, y, double=True)


# ---------- Automação Gráfica e Captura Windows ----------

def ensure_automation_libs() -> None:
    if pyautogui is None or pyperclip is None:
        raise RuntimeError("Dependências ausentes. Execute: py -m pip install pyautogui pyperclip openpyxl")
    pyautogui.FAILSAFE = False
    pyautogui.PAUSE = 0.03


def display_size() -> tuple[int, int]:
    ensure_automation_libs()
    size = pyautogui.size()
    return int(size.width), int(size.height)


# ---------- Auto-Ajuste de Posições Multi-Monitor / Multi-Escala ----------

_MDFE_ANCHOR_IMAGES: Optional[dict[str, Any]] = None
_ACTIVE_MDFE_TRANSFORM: Optional[dict[str, Any]] = None


def _init_mdfe_anchors() -> dict[str, Any]:
    global _MDFE_ANCHOR_IMAGES
    if _MDFE_ANCHOR_IMAGES is not None:
        return _MDFE_ANCHOR_IMAGES
    anchors: dict[str, Any] = {}
    if cv2 is not None and np is not None:
        for name, (ox, oy, w, h, b64) in _MDFE_ANCHOR_SPECS.items():
            try:
                raw = zlib.decompress(base64.b64decode(b64.encode("ascii")))
                arr = np.frombuffer(raw, dtype=np.uint8).reshape((h, w))
                anchors[name] = {"img": arr, "ox": ox, "oy": oy, "w": w, "h": h}
            except Exception:
                continue
    _MDFE_ANCHOR_IMAGES = anchors
    return anchors


def detect_mdfe_window_transform(rgb_override: Optional[tuple[int, int, bytes]] = None) -> dict[str, Any]:
    """Localiza visualmente a janela do emissor MDF-e na tela atual (qualquer monitor, posição ou escala DPI/RDP)."""
    t0 = time.perf_counter()
    if rgb_override is not None:
        cur_w, cur_h = int(rgb_override[0]), int(rgb_override[1])
    else:
        try:
            cur_w, cur_h = display_size()
        except Exception:
            cur_w, cur_h = REF_SCREEN_WIDTH, REF_SCREEN_HEIGHT

    fallback = {
        "found": False,
        "mx": int(round(REF_MENU_X * (cur_w / REF_SCREEN_WIDTH))),
        "my": int(round(REF_MENU_Y * (cur_h / REF_SCREEN_HEIGHT))),
        "sx": cur_w / float(REF_SCREEN_WIDTH),
        "sy": cur_h / float(REF_SCREEN_HEIGHT),
        "score": 0.0,
        "screen_size": [cur_w, cur_h],
        "ts": time.perf_counter(),
        "mode": "proporção de resolução",
    }
    if cv2 is None or np is None or os.name != "nt":
        return fallback

    anchors = _init_mdfe_anchors()
    if "menu" not in anchors or "bot" not in anchors or "tabs_r" not in anchors:
        return fallback

    try:
        sw, sh, rgb_bytes = rgb_override if rgb_override is not None else capture_rgb_region(0, 0, cur_w, cur_h)
        arr = np.frombuffer(rgb_bytes, dtype=np.uint8).reshape((sh, sw, 3))
        screen_gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    except Exception:
        return fallback

    tpl_menu = anchors["menu"]["img"]
    tpl_tabs_r = anchors["tabs_r"]["img"]
    tpl_bot = anchors["bot"]["img"]
    tpl_logo = anchors.get("logo", {}).get("img")

    # 1. Caminho rápido: escala 1.0x (janela apenas deslocada ou em monitor de mesma escala)
    top_h = min(sh, max(tpl_menu.shape[0] + 20, int(sh * 0.72)))
    top_roi = screen_gray[:top_h, :]
    res_m1 = cv2.matchTemplate(top_roi, tpl_menu, cv2.TM_CCOEFF_NORMED)
    _, vm1, _, lm1 = cv2.minMaxLoc(res_m1)
    if vm1 >= 0.88:
        mx, my = int(lm1[0]), int(lm1[1])
        _, vt1, _, lt1 = cv2.minMaxLoc(cv2.matchTemplate(top_roi, tpl_tabs_r, cv2.TM_CCOEFF_NORMED))
        _, vb1, _, lb1 = cv2.minMaxLoc(cv2.matchTemplate(screen_gray, tpl_bot, cv2.TM_CCOEFF_NORMED))
        sx = (lt1[0] - mx) / float(REF_TABS_R_X - REF_MENU_X) if vt1 >= 0.78 else 1.0
        sy = (lb1[1] - my) / float(REF_BOT_Y - REF_MENU_Y) if vb1 >= 0.78 else 1.0
        if not (0.45 <= sx <= 1.65):
            sx = 1.0
        if not (0.45 <= sy <= 1.65):
            sy = 1.0
        if abs(sx - 1.0) < 0.025:
            sx = 1.0
        if abs(sy - 1.0) < 0.025:
            sy = 1.0
        return {
            "found": True,
            "mx": mx,
            "my": my,
            "sx": float(sx),
            "sy": float(sy),
            "score": float(vm1),
            "screen_size": [cur_w, cur_h],
            "ts": time.perf_counter(),
            "ms": (time.perf_counter() - t0) * 1000.0,
            "mode": "detecção visual exata (1.0x)",
        }

    # 2. Busca multi-escala (0.55x a 1.40x) para monitores com DPI 125%/150%, notebooks ou RDP redimensionado
    best_m = (-1.0, 1.0, (0, 0))
    th_roi, tw_roi = top_roi.shape[:2]
    for s in np.linspace(0.55, 1.38, 26):
        tw = max(12, int(round(tpl_menu.shape[1] * s)))
        th = max(8, int(round(tpl_menu.shape[0] * s)))
        if tw >= tw_roi or th >= th_roi:
            continue
        interp = cv2.INTER_AREA if s < 1.0 else cv2.INTER_LINEAR
        t_res = cv2.resize(tpl_menu, (tw, th), interpolation=interp)
        _, v, _, loc = cv2.minMaxLoc(cv2.matchTemplate(top_roi, t_res, cv2.TM_CCOEFF_NORMED))
        if v > best_m[0]:
            best_m = (float(v), float(s), (int(loc[0]), int(loc[1])))

    # Refinamento fino na vizinhança da melhor escala encontrada
    _, s_c, (cx, cy) = best_m
    px0, py0 = max(0, cx - 45), max(0, cy - 35)
    px1 = min(tw_roi, cx + int(tpl_menu.shape[1] * s_c) + 45)
    py1 = min(th_roi, cy + int(tpl_menu.shape[0] * s_c) + 35)
    patch_m = top_roi[py0:py1, px0:px1]
    for s in np.linspace(max(0.50, s_c - 0.04), min(1.50, s_c + 0.04), 17):
        tw = max(12, int(round(tpl_menu.shape[1] * s)))
        th = max(8, int(round(tpl_menu.shape[0] * s)))
        if tw >= patch_m.shape[1] or th >= patch_m.shape[0]:
            continue
        interp = cv2.INTER_AREA if s < 1.0 else cv2.INTER_LINEAR
        t_res = cv2.resize(tpl_menu, (tw, th), interpolation=interp)
        _, v, _, loc = cv2.minMaxLoc(cv2.matchTemplate(patch_m, t_res, cv2.TM_CCOEFF_NORMED))
        if v > best_m[0]:
            best_m = (float(v), float(s), (px0 + int(loc[0]), py0 + int(loc[1])))

    vm, sm, (mx, my) = best_m
    if vm < 0.65:
        return fallback

    # Localiza a aba direita (Totalizadores) e a barra inferior (Anterior/Proximo/Salvar) na escala sm
    tx0 = max(0, int(mx + 460 * sm))
    tx1 = min(sw, int(mx + 920 * sm))
    ty0 = max(0, int(my))
    ty1 = min(sh, int(my + 160 * sm))
    patch_t = screen_gray[ty0:ty1, tx0:tx1]

    bx0 = max(0, int(mx + 140 * sm))
    bx1 = min(sw, int(mx + 820 * sm))
    by0 = max(0, int(my + 380 * sm))
    by1 = min(sh, int(my + 860 * sm))
    patch_b = screen_gray[by0:by1, bx0:bx1]

    best_t = (-1.0, sm, (0, 0))
    best_b = (-1.0, sm, (0, 0))
    for s in np.linspace(max(0.50, sm - 0.05), min(1.50, sm + 0.05), 11):
        interp = cv2.INTER_AREA if s < 1.0 else cv2.INTER_LINEAR
        tw_t = max(12, int(round(tpl_tabs_r.shape[1] * s)))
        th_t = max(8, int(round(tpl_tabs_r.shape[0] * s)))
        if tw_t < patch_t.shape[1] and th_t < patch_t.shape[0]:
            _, vt, _, lt = cv2.minMaxLoc(cv2.matchTemplate(patch_t, cv2.resize(tpl_tabs_r, (tw_t, th_t), interpolation=interp), cv2.TM_CCOEFF_NORMED))
            if vt > best_t[0]:
                best_t = (float(vt), float(s), (tx0 + int(lt[0]), ty0 + int(lt[1])))

        tw_b = max(20, int(round(tpl_bot.shape[1] * s)))
        th_b = max(8, int(round(tpl_bot.shape[0] * s)))
        if tw_b < patch_b.shape[1] and th_b < patch_b.shape[0]:
            _, vb, _, lb = cv2.minMaxLoc(cv2.matchTemplate(patch_b, cv2.resize(tpl_bot, (tw_b, th_b), interpolation=interp), cv2.TM_CCOEFF_NORMED))
            if vb > best_b[0]:
                best_b = (float(vb), float(s), (bx0 + int(lb[0]), by0 + int(lb[1])))

    sx = (best_t[2][0] - mx) / float(REF_TABS_R_X - REF_MENU_X) if best_t[0] >= 0.68 else sm
    if best_b[0] >= 0.68:
        sy = (best_b[2][1] - my) / float(REF_BOT_Y - REF_MENU_Y)
    elif tpl_logo is not None:
        tw_l = max(16, int(round(tpl_logo.shape[1] * sm)))
        th_l = max(16, int(round(tpl_logo.shape[0] * sm)))
        if tw_l < sw and th_l < sh:
            _, vl, _, ll = cv2.minMaxLoc(cv2.matchTemplate(screen_gray, cv2.resize(tpl_logo, (tw_l, th_l)), cv2.TM_CCOEFF_NORMED))
            sy = (ll[1] - my) / float(REF_LOGO_Y - REF_MENU_Y) if vl >= 0.68 else sm
        else:
            sy = sm
    else:
        sy = sm

    if not (0.45 <= sx <= 1.65):
        sx = sm
    if not (0.45 <= sy <= 1.65):
        sy = sm
    if abs(sx - 1.0) < 0.02:
        sx = 1.0
    if abs(sy - 1.0) < 0.02:
        sy = 1.0

    return {
        "found": True,
        "mx": int(mx),
        "my": int(my),
        "sx": float(sx),
        "sy": float(sy),
        "score": float(vm),
        "screen_size": [cur_w, cur_h],
        "ts": time.perf_counter(),
        "ms": (time.perf_counter() - t0) * 1000.0,
        "mode": f"detecção multi-escala ({sx:.2f}x{sy:.2f})",
    }


def refresh_mdfe_transform(config: dict, log_cb=None) -> dict[str, Any]:
    """Atualiza e armazena em cache a transformação geométrica da janela do MDF-e para o monitor atual."""
    global _ACTIVE_MDFE_TRANSFORM
    detected = detect_mdfe_window_transform()
    if detected.get("found"):
        _ACTIVE_MDFE_TRANSFORM = detected
        config.setdefault("calibration", {})["last_detected_transform"] = {
            "mx": detected["mx"],
            "my": detected["my"],
            "sx": round(detected["sx"], 4),
            "sy": round(detected["sy"], 4),
            "screen_size": detected["screen_size"],
        }
        if log_cb:
            log_cb(
                f"Auto-ajuste de tela: MDF-e detectado em ({detected['mx']}, {detected['my']}), "
                f"escala {detected['sx']:.2f}x{detected['sy']:.2f} (confiança {detected['score']*100:.0f}%, "
                f"monitor {detected['screen_size'][0]}x{detected['screen_size'][1]})."
            )
        return detected

    # Se não encontrou visualmente agora (ex.: janela minimizada/fechada), usa o último transform válido da sessão ou do config
    if _ACTIVE_MDFE_TRANSFORM and _ACTIVE_MDFE_TRANSFORM.get("found"):
        _ACTIVE_MDFE_TRANSFORM["ts"] = time.perf_counter()
        return _ACTIVE_MDFE_TRANSFORM

    saved_tr = config.get("calibration", {}).get("last_detected_transform")
    if isinstance(saved_tr, dict) and saved_tr.get("screen_size") == detected.get("screen_size"):
        _ACTIVE_MDFE_TRANSFORM = {
            "found": False,
            "mx": int(saved_tr.get("mx", detected["mx"])),
            "my": int(saved_tr.get("my", detected["my"])),
            "sx": float(saved_tr.get("sx", detected["sx"])),
            "sy": float(saved_tr.get("sy", detected["sy"])),
            "score": 0.0,
            "screen_size": detected["screen_size"],
            "ts": time.perf_counter(),
            "mode": "último ajuste salvo para este monitor",
        }
        return _ACTIVE_MDFE_TRANSFORM

    _ACTIVE_MDFE_TRANSFORM = detected
    if log_cb:
        log_cb(
            f"Auto-ajuste de tela: usando proporção de resolução "
            f"({detected['screen_size'][0]}x{detected['screen_size'][1]}, escala {detected['sx']:.2f}x{detected['sy']:.2f})."
        )
    return detected


def get_point(config: dict, key: str) -> tuple[int, int]:
    points = config.get("calibration", {}).get("points", {})
    p = points.get(key) or DEFAULT_CALIBRATION_POINTS.get(key)
    if not isinstance(p, dict) or "x" not in p or "y" not in p:
        raise RuntimeError(f"Campo '{FIELD_LABELS.get(key, key)}' ainda não foi calibrado.")

    try:
        cur_w, cur_h = display_size()
    except Exception:
        cur_w, cur_h = REF_SCREEN_WIDTH, REF_SCREEN_HEIGHT

    if not config.get("auto_adjust_screen", False):
        if "raw_x" in p and "raw_y" in p and p.get("raw_screen") == [cur_w, cur_h]:
            return int(p["raw_x"]), int(p["raw_y"])
        return int(p["x"]), int(p["y"])

    global _ACTIVE_MDFE_TRANSFORM
    if _ACTIVE_MDFE_TRANSFORM is None or (time.perf_counter() - _ACTIVE_MDFE_TRANSFORM.get("ts", 0.0)) > 8.0:
        refresh_mdfe_transform(config)
    tr = _ACTIVE_MDFE_TRANSFORM or {
        "mx": REF_MENU_X,
        "my": REF_MENU_Y,
        "sx": cur_w / float(REF_SCREEN_WIDTH),
        "sy": cur_h / float(REF_SCREEN_HEIGHT),
    }

    if key == "ABRIR_MDFE":
        if "raw_x" in p and "raw_y" in p and p.get("raw_screen") == [cur_w, cur_h]:
            return int(p["raw_x"]), int(p["raw_y"])
        rx = int(round(float(p["x"]) * (cur_w / float(REF_SCREEN_WIDTH))))
        ry = int(round(float(p["y"]) * (cur_h / float(REF_SCREEN_HEIGHT))))
        return max(1, min(cur_w - 2, rx)), max(1, min(cur_h - 2, ry))

    x = int(round(tr["mx"] + (float(p["x"]) - REF_MENU_X) * tr["sx"]))
    y = int(round(tr["my"] + (float(p["y"]) - REF_MENU_Y) * tr["sy"]))
    return max(1, min(cur_w - 2, x)), max(1, min(cur_h - 2, y))


def click_at(config: dict, key: str) -> None:
    _check_abort()
    x, y = get_point(config, key)
    robot_click(x, y)


def _capture_gray_box(x1: int, y1: int, x2: int, y2: int) -> Optional[Any]:
    """Captura uma região da tela em tons de cinza (numpy array) para validação visual de campos/tabelas."""
    if cv2 is None or np is None or os.name != "nt":
        return None
    try:
        sw, sh = display_size()
        xa = max(0, min(sw - 2, int(min(x1, x2))))
        xb = max(xa + 2, min(sw, int(max(x1, x2))))
        ya = max(0, min(sh - 2, int(min(y1, y2))))
        yb = max(ya + 2, min(sh, int(max(y1, y2))))
        w, h, raw = capture_rgb_region(xa, ya, xb - xa, yb - ya)
        arr = np.frombuffer(raw, dtype=np.uint8).reshape((h, w, 3))
        return cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    except Exception:
        return None


def _count_field_dark_pixels(config: dict, key: str) -> int:
    """Conta pixels escuros de texto dentro da caixa branca do campo `key` (-1 se indisponível)."""
    if cv2 is None or np is None or os.name != "nt":
        return -1
    try:
        px, py = get_point(config, key)
        band = _capture_gray_box(px - 130, py - 7, px + 130, py + 8)
        if band is None or band.size == 0:
            return -1
        col_max = band.max(axis=0)
        cx = min(band.shape[1] - 1, max(0, 130))
        if col_max[cx] < 225:
            return -1
        l = cx
        while l > 0 and col_max[l - 1] >= 225:
            l -= 1
        r = cx
        while r < len(col_max) - 1 and col_max[r + 1] >= 225:
            r += 1
        if (r - l) < 16:
            return -1
        interior = band[2:-2, l + 3 : max(l + 5, r - 3)]
        return int((interior < 165).sum())
    except Exception:
        return -1


def clear_text_field_verified(
    config: dict,
    key: str,
    stop_event: Optional[threading.Event] = None,
    progress_cb=None,
) -> None:
    """Garante que o campo de texto esteja focado e 100% limpo antes de inserir novos dados (evita duplicação no RDP)."""
    for attempt in range(1, 4):
        _check_abort(stop_event)
        click_at(config, key)
        _auto_sleep(0.32 if attempt == 1 else 0.45, stop_event)
        _check_abort(stop_event)
        pyautogui.hotkey("ctrl", "a")
        _auto_sleep(0.14, stop_event)
        _check_abort(stop_event)
        pyautogui.press("backspace")
        _auto_sleep(0.10, stop_event)
        _check_abort(stop_event)
        pyautogui.press("delete")
        _auto_sleep(0.12, stop_event)

        dark_px = _count_field_dark_pixels(config, key)
        if dark_px < 0 or dark_px <= 18:
            return

        # Se ainda restaram caracteres no campo por lentidão do RDP, faz limpeza reforçada
        if progress_cb:
            progress_cb(f"Validação ({key}): limpando texto residual da tela remota (tentativa {attempt}/3)...")
        x, y = get_point(config, key)
        robot_double_click(x, y)
        _auto_sleep(0.20, stop_event)
        pyautogui.press("end")
        _auto_sleep(0.08, stop_event)
        pyautogui.hotkey("ctrl", "shift", "home")
        _auto_sleep(0.12, stop_event)
        pyautogui.press("backspace")
        _auto_sleep(0.12, stop_event)
        pyautogui.hotkey("ctrl", "a")
        _auto_sleep(0.12, stop_event)
        pyautogui.press("delete")
        _auto_sleep(0.20, stop_event)


def paste_text(text: str) -> None:
    _check_abort()
    txt = str(text)
    for _ in range(3):
        pyperclip.copy(txt)
        _auto_sleep(0.12)
        try:
            if pyperclip.paste() == txt:
                break
        except Exception:
            break
    # Pausa ampliada para sincronização segura do clipboard via RDP lento (rdpclip.exe)
    _auto_sleep(0.48)
    _check_abort()
    pyautogui.hotkey("ctrl", "a")
    _auto_sleep(0.14)
    _check_abort()
    pyautogui.press("backspace")
    _auto_sleep(0.10)
    _check_abort()
    pyautogui.press("delete")
    _auto_sleep(0.10)
    _check_abort()
    pyautogui.hotkey("ctrl", "v")
    _auto_sleep(0.35)


class _KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", ctypes.c_ushort), ("wScan", ctypes.c_ushort), ("dwFlags", ctypes.c_ulong),
                ("time", ctypes.c_ulong), ("dwExtraInfo", ctypes.POINTER(ctypes.c_ulong))]

class _INPUTUNION(ctypes.Union):
    _fields_ = [("ki", _KEYBDINPUT), ("padding", ctypes.c_ubyte * 32)]

class _INPUT(ctypes.Structure):
    _anonymous_ = ("u",)
    _fields_ = [("type", ctypes.c_ulong), ("u", _INPUTUNION)]


def type_unicode(text: str) -> None:
    _check_abort()
    if os.name != "nt":
        pyperclip.copy(text)
        pyautogui.hotkey("ctrl", "v")
        return
    user32 = ctypes.windll.user32
    inputs = (_INPUT * (len(text) * 2))()
    n = 0
    for char in text:
        code = ord(char)
        inputs[n].type = 1
        inputs[n].ki.wVk = 0
        inputs[n].ki.wScan = code
        inputs[n].ki.dwFlags = 0x0004
        n += 1
        inputs[n].type = 1
        inputs[n].ki.wVk = 0
        inputs[n].ki.wScan = code
        inputs[n].ki.dwFlags = 0x0004 | 0x0002
        n += 1
    user32.SendInput.argtypes = [ctypes.c_uint, ctypes.POINTER(_INPUT), ctypes.c_int]
    user32.SendInput.restype = ctypes.c_uint
    sent = user32.SendInput(n, ctypes.cast(inputs, ctypes.POINTER(_INPUT)), ctypes.sizeof(_INPUT))
    if sent != n:
        raise ctypes.WinError()


def type_unicode_paced(text: str, char_delay: float = 0.035) -> None:
    """Envia caracteres Unicode com cadência controlada para evitar perda de teclas em RDP lento."""
    _check_abort()
    for ch in str(text):
        _check_abort()
        type_unicode(ch)
        if char_delay > 0:
            _auto_sleep(char_delay)


def fill_field(
    config: dict,
    key: str,
    text: str,
    select_dropdown: bool = False,
    progress_cb=None,
) -> None:
    _check_abort()
    txt = str(text)
    clear_text_field_verified(config, key, progress_cb=progress_cb)
    paste_text(txt)

    # Validação visual: confirma que os caracteres realmente apareceram no campo na tela remota
    for attempt in range(1, 4):
        _check_abort()
        dark_px = _count_field_dark_pixels(config, key)
        if dark_px < 0 or dark_px >= 16 or not txt.strip():
            break
        if progress_cb:
            progress_cb(f"Validação ({key}): campo vazio após colar (lentidão RDP) — preenchendo novamente ({attempt}/3)...")
        click_at(config, key)
        _auto_sleep(0.40)
        if attempt == 1:
            paste_text(txt)
        else:
            pyautogui.hotkey("ctrl", "a")
            _auto_sleep(0.12)
            pyautogui.press("backspace")
            _auto_sleep(0.12)
            type_unicode_paced(txt, char_delay=0.035)
            _auto_sleep(0.35)

    _auto_sleep(max(float(config.get("waits", {}).get("after_type", 0.9)), 0.85))
    if select_dropdown:
        _check_abort()
        pyautogui.press("down")
        _auto_sleep(0.30)
        _check_abort()
        pyautogui.press("enter")
        _auto_sleep(max(float(config.get("waits", {}).get("after_select", 0.8)), 0.75))


def type_driver_letter(char: str) -> None:
    """Envia a letra inicial do condutor para navegação rápida na lista suspensa do emissor."""
    _check_abort()
    c = str(char).strip().upper()
    if not c:
        return
    c = c[0]
    if os.name == "nt":
        user32 = ctypes.windll.user32
        if 'A' <= c <= 'Z' or '0' <= c <= '9':
            vk = ord(c)
            scan = user32.MapVirtualKeyA(vk, 0)
            user32.keybd_event(vk, scan, 0, 0)
            _auto_sleep(0.08)
            user32.keybd_event(vk, scan, 2, 0)
            _auto_sleep(0.08)
    elif pyautogui:
        pyautogui.press(c.lower())


def type_driver_initials(text: str) -> None:
    type_driver_letter(text)


def type_fast_letters(text: str) -> None:
    type_driver_letter(text)


def _capture_combo_crop(config: dict, key: str) -> Optional[Any]:
    """Captura o recorte visual do texto exibido dentro de um JComboBox de município."""
    try:
        px, py = get_point(config, key)
        if key in {"DESC_MUNICIPIO", "NF_MUNICIPIO"}:
            uf_key = "DESC_UF" if key == "DESC_MUNICIPIO" else "NF_UF"
            ux, _ = get_point(config, uf_key)
            x1 = ux + 42
            x2 = max(x1 + 90, px - 18)
            return _capture_gray_box(x1, py - 7, x2, py + 7)
        return _capture_gray_box(px - 80, py - 7, px + 40, py + 7)
    except Exception:
        return None


def fill_combo(
    config: dict,
    key: str,
    value: str,
    autocomplete: bool = False,
    no_accents: bool = False,
    expect_change_from: Optional[Any] = None,
    progress_cb=None,
) -> None:
    _check_abort()
    if no_accents or key in {"DATA_MUNICIPIO_CARGA", "DESC_MUNICIPIO", "NF_MUNICIPIO"}:
        value = strip_accents(value)
    if key == "CD_CNPJ":
        click_at(config, key)
        _auto_sleep(0.45)
        _check_abort()
        pyautogui.press("pageup")
        _auto_sleep(0.18)
        _check_abort()
        pyautogui.press("pageup")
        _auto_sleep(0.18)
        _check_abort()
        pyautogui.press("home")
        _auto_sleep(0.25)
        target_pos = int(config.get("cd_list_position", CD_LIST_POSITION))
        down_presses = max(0, target_pos - 1)
        for _ in range(down_presses):
            _check_abort()
            pyautogui.press("down")
            _auto_sleep(0.16)
        _auto_sleep(0.35)
        _check_abort()
        pyautogui.press("enter")
        _auto_sleep(max(float(config.get("waits", {}).get("after_select", 0.8)), 1.0))
        return
    if autocomplete:
        click_at(config, key)
        _auto_sleep(0.35)
        _check_abort()
        pyautogui.hotkey("ctrl", "a")
        _auto_sleep(0.12)
        pyautogui.press("backspace")
        _auto_sleep(0.15)
        _check_abort()
        pyautogui.write(str(value), interval=0.08)
        wait_type = float(config.get("waits", {}).get("after_type", 0.9))
        _auto_sleep(max(wait_type, 1.2))
        _check_abort()
        pyautogui.press("down")
        _auto_sleep(0.25)
        _check_abort()
        pyautogui.press("enter")
        _auto_sleep(max(float(config.get("waits", {}).get("after_select", 0.8)), 0.85))
        return

    wait_sel = max(float(config.get("waits", {}).get("after_select", 0.8)), 0.75)
    is_city_combo = key in {"DATA_MUNICIPIO_CARGA", "DESC_MUNICIPIO", "NF_MUNICIPIO"}

    for attempt in range(1, 4):
        _check_abort()
        click_at(config, key)
        _auto_sleep(0.40)  # Garante foco no combo box mesmo com RDP lento
        if is_city_combo or attempt > 1:
            _check_abort()
            pyautogui.press("home")
            _auto_sleep(0.25)
        _check_abort()
        pyautogui.hotkey("alt", "down")
        _auto_sleep(0.40)
        _check_abort()
        type_unicode_paced(value, char_delay=0.035 if attempt == 1 else 0.05)
        _auto_sleep(wait_sel)
        _check_abort()
        pyautogui.press("enter")
        _auto_sleep(wait_sel)

        # Validação visual de mudança de município (evita manter a cidade anterior para as próximas notas)
        if expect_change_from is not None and np is not None:
            cur_crop = _capture_combo_crop(config, key)
            if cur_crop is not None and cur_crop.shape == expect_change_from.shape:
                diff = float(np.abs(cur_crop.astype(float) - expect_change_from.astype(float)).mean())
                if diff < 2.2:
                    if progress_cb:
                        progress_cb(
                            f"Validação ({key}): município não havia mudado para '{value}' (lentidão RDP) — "
                            f"repetindo seleção ({attempt}/3)..."
                        )
                    continue
        break


def click_tab_verified(
    config: dict,
    key: str,
    wait: float = 0.85,
    stop_event: Optional[threading.Event] = None,
    progress_cb=None,
) -> None:
    """Clica em uma aba/subaba e valida visualmente a transição na tela remota (repete o clique se o RDP travou)."""
    _check_abort(stop_event)
    tx, ty = get_point(config, key)
    before = _capture_gray_box(40, ty + 65, 500, ty + 230)
    click_at(config, key)
    _auto_sleep(max(wait, 0.80), stop_event)
    if before is not None and np is not None:
        after = _capture_gray_box(40, ty + 65, 500, ty + 230)
        if after is not None and after.shape == before.shape:
            diff = float(np.abs(after.astype(float) - before.astype(float)).mean())
            if diff < 0.6:
                # Clica uma segunda vez para garantir que a aba foi ativada em caso de atraso na sessão remota
                click_at(config, key)
                _auto_sleep(0.85, stop_event)


def _capture_table_region(config: dict, key: str) -> Optional[Any]:
    """Captura a área da tabela de Municípios (`DESC_INCLUIR`) ou de Documentos NF-e (`NF_INCLUIR`)."""
    try:
        ix, iy = get_point(config, key)
        if key == "DESC_INCLUIR":
            mx, my = get_point(config, "DESC_MUNICIPIO")
            return _capture_gray_box(max(20, ix - 65), my + 78, mx + 80, max(my + 140, iy - 105))
        if key == "NF_INCLUIR":
            nx, ny = get_point(config, "NF_NUMERO")
            return _capture_gray_box(max(20, ix - 70), ny + 108, max(ix + 250, nx), max(ny + 165, iy - 95))
    except Exception:
        pass
    return None


def click_incluir_verified(
    config: dict,
    key: str,
    wait_seconds: float,
    stop_event: Optional[threading.Event] = None,
    progress_cb=None,
) -> float:
    """Aciona o botão Incluir e aguarda/valida a atualização e estabilização da tabela no MDF-e remoto."""
    _check_abort(stop_event)
    t0 = time.perf_counter()
    before_tbl = _capture_table_region(config, key)
    click_at(config, key)
    _auto_sleep(wait_seconds, stop_event)

    if before_tbl is not None and np is not None:
        after_tbl = _capture_table_region(config, key)
        changed = False
        if after_tbl is not None and after_tbl.shape == before_tbl.shape:
            changed = float(np.abs(after_tbl.astype(float) - before_tbl.astype(float)).mean()) >= 0.35

        # Se a tabela ainda não atualizou (ex.: RDP lento ou foco apenas transferido para o botão Incluir)
        if not changed:
            for extra_step in range(1, 5):
                _check_abort(stop_event)
                if extra_step == 2:
                    if progress_cb:
                        progress_cb(f"Validação ({key}): tabela ainda não atualizou (lentidão RDP) — reforçando clique em Incluir...")
                    click_at(config, key)
                    _auto_sleep(0.15, stop_event)
                    pyautogui.press("space")
                _auto_sleep(1.2 if key == "DESC_INCLUIR" else 1.5, stop_event)
                after_tbl = _capture_table_region(config, key)
                if after_tbl is not None and after_tbl.shape == before_tbl.shape:
                    if float(np.abs(after_tbl.astype(float) - before_tbl.astype(float)).mean()) >= 0.35:
                        changed = True
                        break

        # Aguarda a tabela estabilizar (parar de adicionar linhas no lote atual) antes de ir para a próxima etapa
        if key == "NF_INCLUIR" and after_tbl is not None:
            prev_snap = after_tbl
            for _ in range(4):
                _check_abort(stop_event)
                _auto_sleep(0.55, stop_event)
                cur_snap = _capture_table_region(config, key)
                if cur_snap is None or cur_snap.shape != prev_snap.shape:
                    break
                step_diff = float(np.abs(cur_snap.astype(float) - prev_snap.astype(float)).mean())
                prev_snap = cur_snap
                if step_diff < 0.20:
                    break

    return time.perf_counter() - t0


# ---------- Captura de Tela Nativa Windows ----------

class _BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", ctypes.c_uint32), ("biWidth", ctypes.c_int32), ("biHeight", ctypes.c_int32),
        ("biPlanes", ctypes.c_uint16), ("biBitCount", ctypes.c_uint16), ("biCompression", ctypes.c_uint32),
        ("biSizeImage", ctypes.c_uint32), ("biXPelsPerMeter", ctypes.c_int32), ("biYPelsPerMeter", ctypes.c_int32),
        ("biClrUsed", ctypes.c_uint32), ("biClrImportant", ctypes.c_uint32)
    ]

class _BITMAPINFO(ctypes.Structure):
    _fields_ = [("bmiHeader", _BITMAPINFOHEADER), ("bmiColors", ctypes.c_uint32 * 3)]


def capture_rgb_region(x: int, y: int, width: int, height: int) -> tuple[int, int, bytes]:
    """Captura uma região retangular da tela em RGB nativo Windows."""
    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32
    screen_dc = user32.GetDC(None)
    mem_dc = gdi32.CreateCompatibleDC(screen_dc)
    bitmap = gdi32.CreateCompatibleBitmap(screen_dc, width, height)
    old_obj = gdi32.SelectObject(mem_dc, bitmap)
    try:
        gdi32.BitBlt(mem_dc, 0, 0, width, height, screen_dc, x, y, 0x00CC0020)
        stride = (width * 3 + 3) & -4
        bmi = _BITMAPINFO()
        bmi.bmiHeader.biSize = ctypes.sizeof(_BITMAPINFOHEADER)
        bmi.bmiHeader.biWidth = width
        bmi.bmiHeader.biHeight = -height
        bmi.bmiHeader.biPlanes = 1
        bmi.bmiHeader.biBitCount = 24
        bmi.bmiHeader.biCompression = 0
        buf = (ctypes.c_ubyte * (stride * height))()
        lines = gdi32.GetDIBits(screen_dc, bitmap, 0, height, ctypes.byref(buf), ctypes.byref(bmi), 0)
        if lines != height:
            raise ctypes.WinError()
        pixels = bytearray(width * height * 3)
        out_idx = 0
        for row in range(height):
            base = row * stride
            for col in range(width):
                i = base + col * 3
                pixels[out_idx] = buf[i + 2]      # R
                pixels[out_idx + 1] = buf[i + 1]  # G
                pixels[out_idx + 2] = buf[i]      # B
                out_idx += 3
        return width, height, bytes(pixels)
    finally:
        if old_obj:
            gdi32.SelectObject(mem_dc, old_obj)
        gdi32.DeleteObject(bitmap)
        gdi32.DeleteDC(mem_dc)
        user32.ReleaseDC(None, screen_dc)


def _png_chunk(tag: bytes, data: bytes) -> bytes:
    crc = zlib.crc32(tag + data) & 0xffffffff
    return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)


def save_rgb_png(path: Path, width: int, height: int, pixels: bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    stride = width * 3
    raw = bytearray()
    for y in range(height):
        raw.append(0)
        raw.extend(pixels[y * stride : (y + 1) * stride])
    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    content = (
        b"\x89PNG\r\n\x1a\n"
        + _png_chunk(b"IHDR", header)
        + _png_chunk(b"IDAT", zlib.compress(bytes(raw), 6))
        + _png_chunk(b"IEND", b"")
    )
    path.write_bytes(content)


def _cpf_region(config: dict) -> tuple[int, int, bytes]:
    x, y = get_point(config, "VEIC_CPF")
    if config.get("auto_adjust_screen", False) and _ACTIVE_MDFE_TRANSFORM and _ACTIVE_MDFE_TRANSFORM.get("found"):
        sx = float(_ACTIVE_MDFE_TRANSFORM.get("sx", 1.0))
        sy = float(_ACTIVE_MDFE_TRANSFORM.get("sy", 1.0))
        rw = max(80, int(round(CPF_ROI_WIDTH * sx)))
        rh = max(22, int(round(CPF_ROI_HEIGHT * sy)))
    else:
        rw = CPF_ROI_WIDTH
        rh = CPF_ROI_HEIGHT
    rx = max(0, x - rw // 2)
    ry = max(0, y - rh // 2)
    return capture_rgb_region(rx, ry, rw, rh)


# ---------- Motor OCR de Alta Precisão para CPF ----------

_BUILTIN_CPF_TEMPLATES = None

def _init_builtin_cpf_templates() -> dict:
    global _BUILTIN_CPF_TEMPLATES
    if _BUILTIN_CPF_TEMPLATES is not None:
        return _BUILTIN_CPF_TEMPLATES
    tmps = {str(d): [] for d in range(10)}
    font_files = [
        "C:/Windows/Fonts/tahoma.ttf",
        "C:/Windows/Fonts/segoeui.ttf",
        "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/micross.ttf"
    ]
    if cv2 is not None and np is not None and Image is not None:
        for fpath in font_files:
            for sz in [10, 11, 12, 13, 14]:
                try:
                    f = ImageFont.truetype(fpath, sz)
                except Exception:
                    continue
                for d in range(10):
                    img = Image.new("L", (24, 28), color=255)
                    draw = ImageDraw.Draw(img)
                    draw.text((5, 3), str(d), fill=0, font=f)
                    arr = np.array(img)
                    ys, xs = np.where(arr < 128)
                    if len(ys) > 0:
                        crop = arr[ys.min():ys.max()+1, xs.min():xs.max()+1]
                        _, bin_crop = cv2.threshold(crop, 128, 255, cv2.THRESH_BINARY_INV)
                        resized = cv2.resize(bin_crop, (12, 18))
                        tmps[str(d)].append(resized)
    _BUILTIN_CPF_TEMPLATES = tmps
    return _BUILTIN_CPF_TEMPLATES


def recognize_cpf_cv2(width: int, height: int, pixels: bytes) -> str:
    if cv2 is None or np is None:
        return ""
    try:
        templates = _init_builtin_cpf_templates()
        if not templates or not any(templates.values()):
            return ""
        arr = np.frombuffer(pixels, dtype=np.uint8).reshape((height, width, 3))
        gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
        
        best_candidate = ""
        best_score = -1.0
        
        for thresh_val in [170, 175, 180, 185, 190, 195, 160, 140]:
            _, thresh = cv2.threshold(gray, thresh_val, 255, cv2.THRESH_BINARY_INV)
            contours, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
            boxes = [cv2.boundingRect(c) for c in contours]
            digit_boxes = [b for b in boxes if 7 <= b[3] <= 28 and 3 <= b[2] <= 22 and (b[3] / max(1, b[2])) >= 0.70]
            
            lines: dict[int, list] = {}
            for b in digit_boxes:
                matched = False
                for yc in lines:
                    if abs(b[1] - yc) <= 5:
                        lines[yc].append(b)
                        matched = True
                        break
                if not matched:
                    lines[b[1]] = [b]
                    
            for yc, line_boxes in lines.items():
                if len(line_boxes) != 11:
                    continue
                line_boxes.sort(key=lambda b: b[0])
                digits = []
                total_sc = 0.0
                for x, y, bw, bh in line_boxes:
                    crop_raw = thresh[y:y+bh, x:x+bw]
                    crop = cv2.resize(crop_raw, (12, 18))
                    best_d = "?"
                    best_d_sc = -1.0
                    for d, tmpl_list in templates.items():
                        for tmpl in tmpl_list:
                            res = cv2.matchTemplate(crop, tmpl, cv2.TM_CCOEFF_NORMED)
                            sc = float(res[0][0])
                            if sc > best_d_sc:
                                best_d_sc = sc
                                best_d = d
                    digits.append(best_d)
                    total_sc += best_d_sc
                
                cand = "".join(digits)
                if total_sc > best_score:
                    best_score = total_sc
                    best_candidate = cand
                    if cpf_is_valid(cand):
                        return cand
        return best_candidate
    except Exception:
        return ""


def read_cpf_from_image(config: dict) -> str:
    try:
        width, height, pixels = _cpf_region(config)
        recognized = recognize_cpf_cv2(width, height, pixels)
        if recognized and len(recognized) == 11 and cpf_is_valid(recognized):
            return recognized
        if cv2 is not None and np is not None and (width != CPF_ROI_WIDTH or height != CPF_ROI_HEIGHT):
            arr = np.frombuffer(pixels, dtype=np.uint8).reshape((height, width, 3))
            for interp in (cv2.INTER_LINEAR, cv2.INTER_CUBIC):
                norm_arr = cv2.resize(arr, (CPF_ROI_WIDTH, CPF_ROI_HEIGHT), interpolation=interp)
                cand = recognize_cpf_cv2(CPF_ROI_WIDTH, CPF_ROI_HEIGHT, norm_arr.tobytes())
                if cand and len(cand) == 11:
                    if cpf_is_valid(cand):
                        return cand
                    if not recognized:
                        recognized = cand
        if recognized and len(recognized) == 11:
            return recognized
        return ""
    except Exception:
        return ""


def read_visible_cpf(config: dict) -> tuple[str, str]:
    cpf = read_cpf_from_image(config)
    if cpf:
        return cpf, "OCR de alta precisão"
    return "", "leitura indisponível"


class SkipVehicle(Exception):
    """Interrompe o preenchimento do veículo atual caso o motorista/CPF não confira."""


def _cpf_matches(read_cpf: str, expected: str) -> bool:
    if not read_cpf or not expected:
        return False
    if read_cpf == expected:
        return True
    if len(read_cpf) == 11 and len(expected) == 11:
        return sum(c1 == c2 for c1, c2 in zip(read_cpf, expected)) >= 8
    return False


def select_driver(config: dict, driver_name: str, expected_cpf: str = "", progress_cb=None, stop_event: Optional[threading.Event] = None) -> dict:
    """Busca o condutor pelo nome completo (via SendInput atômico + Alt+Down)
    e confere o CPF via OCR na tela, com fallback inteligente (primeiro nome / inicial) se necessário."""
    _check_abort(stop_event)
    expected = canonical_cpf(expected_cpf)
    clean_name = clean_driver_name(driver_name)
    words = clean_name.split()
    full_name = clean_name
    first_name = words[0].upper() if words else "A"
    first_letter = first_name[0]

    mx, my = get_point(config, "VEIC_MOTORISTA")

    # Lista de termos para tentar em ordem de especificidade:
    # 1. Nome completo (ex: "JOAO SILVA SOUZA", "MARIA SANTOS OLIVEIRA", "CARLOS PEREIRA")
    # 2. Primeiros dois nomes se tiver 3+ palavras (ex: "JOAO SILVA")
    # 3. Primeiro nome (ex: "JOAO")
    search_terms = [full_name]
    if len(words) >= 3:
        two_words = f"{words[0]} {words[1]}"
        if two_words not in search_terms:
            search_terms.append(two_words)
    if first_name not in search_terms:
        search_terms.append(first_name)

    # --- ETAPA 1: Busca direta pelo nome completo e variações ---
    for term in search_terms:
        _check_abort(stop_event)
        desc_tipo = "nome completo" if term == full_name else ("primeiros nomes" if " " in term else "primeiro nome")
        if progress_cb:
            progress_cb(f"Buscando motorista por {desc_tipo} '{term}' ({driver_name})...")

        robot_click(mx, my)
        _auto_sleep(0.25, stop_event)
        _check_abort(stop_event)
        pyautogui.hotkey("alt", "down")
        _auto_sleep(0.25, stop_event)
        type_unicode(term)
        _auto_sleep(0.50, stop_event)
        _check_abort(stop_event)
        pyautogui.press("enter")
        _auto_sleep(0.60, stop_event)

        if not expected:
            return {
                "search_term": term,
                "actual_cpf": "",
                "cpf_source": "busca por nome",
                "cpf_status": f"pesquisado por {desc_tipo} '{term}' (sem CPF esperado no cadastro)",
                "expected_cpf": "",
                "cpf_masked": "",
            }

        read_cpf, cpf_source = read_visible_cpf(config)
        if _cpf_matches(read_cpf, expected):
            if progress_cb:
                progress_cb(f"Motorista '{driver_name}' confirmado de imediato por {desc_tipo} '{term}' (CPF {mask_cpf(expected)})!")
            return {
                "search_term": term,
                "actual_cpf": read_cpf or expected,
                "cpf_source": cpf_source,
                "cpf_status": f"confirmado por {desc_tipo} '{term}' ({mask_cpf(expected)})",
                "expected_cpf": expected,
                "cpf_masked": mask_cpf(expected),
            }

        # Se for o primeiro nome e não bateu de cara, verifica homônimos com Seta Baixo
        if term == first_name:
            sentinel_cpf = canonical_cpf(config.get("first_driver_sentinel_cpf") or DEFAULT_SENTINEL_CPF_A)
            jumped_to_first_a = bool(sentinel_cpf and read_cpf == sentinel_cpf and first_letter != "A")
            if not jumped_to_first_a:
                if progress_cb and read_cpf:
                    progress_cb(f"Candidato 1 ('{term}'): CPF {mask_cpf(read_cpf)} != {mask_cpf(expected)}, verificando homônimos...")
                prev_cpf = read_cpf
                for homonym_idx in range(2, 6):
                    _check_abort(stop_event)
                    pyautogui.press("down")
                    _auto_sleep(0.15, stop_event)
                    _check_abort(stop_event)
                    pyautogui.press("enter")
                    _auto_sleep(0.60, stop_event)
                    read_cpf, cpf_source = read_visible_cpf(config)
                    if _cpf_matches(read_cpf, expected):
                        if progress_cb:
                            progress_cb(f"Motorista '{driver_name}' confirmado pelo nome '{term}' no candidato {homonym_idx} (CPF {mask_cpf(expected)})!")
                        return {
                            "search_term": term,
                            "actual_cpf": read_cpf or expected,
                            "cpf_source": cpf_source,
                            "cpf_status": f"confirmado pelo nome '{term}' no candidato {homonym_idx} ({mask_cpf(expected)})",
                            "expected_cpf": expected,
                            "cpf_masked": mask_cpf(expected),
                        }
                    if read_cpf and read_cpf == prev_cpf:
                        break
                    prev_cpf = read_cpf

    # --- ETAPA 2: Fallback automático pela letra inicial se os nomes não localizaram ---
    if progress_cb:
        progress_cb(f"Refinando busca pela inicial '{first_letter}' para '{driver_name}'...")
    robot_click(mx, my)
    _auto_sleep(0.25, stop_event)
    _check_abort(stop_event)
    pyautogui.press("escape")
    _auto_sleep(0.15, stop_event)
    type_driver_letter(first_letter)
    _auto_sleep(0.35, stop_event)
    _check_abort(stop_event)
    pyautogui.press("enter")
    _auto_sleep(0.60, stop_event)

    read_cpf, cpf_source = read_visible_cpf(config)
    if _cpf_matches(read_cpf, expected):
        if progress_cb:
            progress_cb(f"Motorista '{driver_name}' identificado pelo CPF ({mask_cpf(expected)}) na inicial '{first_letter}' (candidato 1)!")
        return {
            "search_term": first_letter,
            "actual_cpf": read_cpf or expected,
            "cpf_source": cpf_source,
            "cpf_status": f"confirmado na inicial '{first_letter}' candidato 1 ({mask_cpf(expected)})",
            "expected_cpf": expected,
            "cpf_masked": mask_cpf(expected),
        }

    previous_cpf = read_cpf
    repeat_count = 0
    max_candidates = 35

    # 4. Percorre os próximos candidatos na mesma letra com Seta Baixo + Enter
    for candidate_idx in range(2, max_candidates + 1):
        _check_abort(stop_event)
        pyautogui.press("down")
        _auto_sleep(0.15, stop_event)
        _check_abort(stop_event)
        pyautogui.press("enter")
        _auto_sleep(0.60, stop_event)

        read_cpf, cpf_source = read_visible_cpf(config)
        if _cpf_matches(read_cpf, expected):
            if progress_cb:
                progress_cb(f"Motorista '{driver_name}' identificado pelo CPF ({mask_cpf(expected)}) no candidato {candidate_idx}!")
            return {
                "search_term": first_letter,
                "actual_cpf": read_cpf or expected,
                "cpf_source": cpf_source,
                "cpf_status": f"confirmado pelo CPF no candidato {candidate_idx} ({mask_cpf(expected)})",
                "expected_cpf": expected,
                "cpf_masked": mask_cpf(expected),
            }

        if read_cpf:
            if read_cpf == previous_cpf:
                repeat_count += 1
                if repeat_count >= 2:
                    if progress_cb:
                        progress_cb(f"Fim da lista de sugestões para '{first_letter}' atingido no candidato {candidate_idx}.")
                    break
            else:
                repeat_count = 0
            previous_cpf = read_cpf

        if progress_cb and read_cpf:
            progress_cb(f"Candidato {candidate_idx} ('{first_letter}'): CPF {mask_cpf(read_cpf)} != {mask_cpf(expected)}...")

    raise SkipVehicle(
        f"Motorista '{driver_name}' não foi confirmado pelo CPF ({mask_cpf(expected)}) na busca por nome completo / inicial. "
        f"Veículo pulado por segurança para não emitir manifesto com condutor incorreto."
    )


def click_and_wait(config: dict, key: str, wait: float = 0.5, stop_event: Optional[threading.Event] = None) -> None:
    click_at(config, key)
    _auto_sleep(wait, stop_event)


def compose_note_field(series: str, notes: list[str]) -> str:
    if not notes:
        raise ValueError("O lote de notas está vazio.")
    if len(notes) > MAX_NOTAS_POR_INCLUSAO:
        raise ValueError(f"Lote contém {len(notes)} notas; o limite é {MAX_NOTAS_POR_INCLUSAO}.")
    validated_notes = [normalize_note(str(note)) for note in notes]
    value = ",".join(validated_notes)
    if len(value) > 100:
        raise ValueError(f"Campo Nr. da Nota Fiscal ficou com {len(value)} caracteres; o limite é 100.")
    return value


def capture_hotkey_pressed() -> bool:
    if os.name != "nt":
        return False
    user32 = ctypes.windll.user32
    ctrl = bool(user32.GetAsyncKeyState(0x11) & 0x8000)
    alt = bool(user32.GetAsyncKeyState(0x12) & 0x8000)
    key = bool(user32.GetAsyncKeyState(CAPTURE_KEY_VK) & 0x8000)
    return ctrl and alt and key


def resume_or_stop_hotkey() -> str:
    if os.name != "nt":
        return ""
    user32 = ctypes.windll.user32
    ctrl = bool(user32.GetAsyncKeyState(0x11) & 0x8000)
    alt = bool(user32.GetAsyncKeyState(0x12) & 0x8000)
    if not (ctrl and alt):
        return ""
    if user32.GetAsyncKeyState(0x78) & 0x8000:  # F9
        return "resume"
    if user32.GetAsyncKeyState(0x79) & 0x8000:  # F10
        return "stop"
    return ""


def capture_point(root: tk.Tk, key: str, label: str, config: Optional[dict] = None) -> tuple[int, int]:
    extra_hint = ""
    if key == "VEIC_CPF":
        extra_hint = "\n\nIMPORTANTE PARA O CPF:\nPosicione o mouse no centro do campo cinza 'CPF do Condutor' (logo ABAIXO do campo de seleção do Nome do Condutor, NÃO na caixa do nome!)."
    elif key == "SALVAR_MDFE":
        extra_hint = "\n\nIMPORTANTE:\nPosicione o mouse no centro do botão 'Salvar' na parte inferior da janela do MDF-e."
    elif key == "FECHAR_MSG_SALVAR":
        extra_hint = (
            "\n\nIMPORTANTE:\n"
            "Se a janelinha de mensagem após Salvar ainda não estiver aberta, clique em 'Salvar' lá no MDF-e para ela aparecer.\n"
            "Depois posicione o mouse sobre o botão 'OK' ou 'Fechar (X)' dessa mensagem e pressione Ctrl+Alt+F8."
        )
    elif key == "TRANSMITIR_MDFE":
        extra_hint = "\n\nIMPORTANTE:\nFeche a mensagem anterior (se estiver aberta) e posicione o mouse no centro do botão 'Transmitir' no rodapé do MDF-e."
    elif key == "FECHAR_MSG_TRANSMITIR":
        extra_hint = (
            "\n\nIMPORTANTE:\n"
            "Se a janelinha de mensagem após Transmitir ainda não estiver aberta, clique em 'Transmitir' no MDF-e para ela aparecer.\n"
            "Depois posicione o mouse sobre o botão 'OK' ou 'Fechar (X)' dessa mensagem e pressione Ctrl+Alt+F8."
        )
    elif key == "FECHAR_MDFE":
        extra_hint = "\n\nIMPORTANTE:\nPosicione o mouse no botão Fechar ('X') no canto superior direito da janela do MDF-e."
    elif key == "ABRIR_MDFE":
        extra_hint = "\n\nIMPORTANTE:\nPosicione o mouse sobre o ícone/atalho do emissor MDF-e na área de trabalho remota."

    messagebox.showinfo(
        "Calibrar posição",
        f"Alvo: {label}{extra_hint}\n\n"
        "Após clicar OK, deixe a janela remota visível.\n"
        "Coloque o ponteiro do mouse no centro do alvo indicado e pressione Ctrl+Alt+F8 (ou ESC para cancelar).\n\n"
        "Prazo: 120 segundos.",
        parent=root,
    )
    root.iconify()
    if os.name == "nt":
        ctypes.windll.user32.GetAsyncKeyState(VK_ESCAPE)
    start = time.time()
    while time.time() - start < 120:
        try:
            if os.name == "nt" and (ctypes.windll.user32.GetAsyncKeyState(VK_ESCAPE) & 0x8000):
                root.deiconify()
                raise InterruptedError("Calibração cancelada pela tecla ESC.")
            if capture_hotkey_pressed():
                x, y = _get_cursor_pos()
                if config is not None and key != "ABRIR_MDFE":
                    try:
                        refresh_mdfe_transform(config)
                    except Exception:
                        pass
                root.deiconify()
                root.update_idletasks()
                return int(x), int(y)
        except InterruptedError:
            raise
        except Exception:
            pass
        time.sleep(0.04)
    root.deiconify()
    raise TimeoutError(f"Tempo esgotado ao calibrar '{label}'.")


def calibrate(root: tk.Tk, config: dict, only_key: Optional[str] = None, only_keys: Optional[list[str]] = None) -> None:
    ensure_automation_libs()
    points = dict(config.get("calibration", {}).get("points", {}))
    current_size = list(display_size())

    if only_keys and tuple(only_keys) == SAVE_TRANSMIT_KEYS:
        intro = (
            "Esta calibração vai registrar os 4 pontos de Salvar e Transmitir:\n\n"
            "1. Botão SALVAR do MDF-e\n"
            "2. Botão OK / Fechar da janela de mensagem após Salvar\n"
            "3. Botão TRANSMITIR do MDF-e\n"
            "4. Botão OK / Fechar da janela de mensagem após Transmitir\n\n"
            "Dica: Durante a espera de cada item, você pode clicar livremente no MDF-e (para abrir a mensagem) e só apertar Ctrl+Alt+F8 quando o mouse estiver sobre o botão pedido."
        )
    elif only_keys:
        intro = (
            "Esta calibração vai registrar as posições para fechar e abrir o emissor MDF-e:\n\n"
            "1. Botão Fechar ('X') da janela do MDF-e\n"
            "2. Ícone / Atalho na área de trabalho para ABRIR o MDF-e\n\n"
            "Para cada item, posicione o mouse e pressione Ctrl+Alt+F8."
        )
    elif only_key:
        intro = (
            f"Atualizar somente: {FIELD_LABELS.get(only_key, only_key)}.\n\n"
            "Abra a tela onde o campo/botão está visível, posicione o ponteiro e pressione Ctrl+Alt+F8.\n"
            "O ponto será automaticamente adaptado para funcionar em qualquer monitor."
        )
    else:
        intro = (
            "Calibração dos campos principais do MDF-e.\n\n"
            "Para cada item solicitado, coloque o ponteiro sobre o centro do alvo e pressione Ctrl+Alt+F8.\n"
            "As posições serão normalizadas para funcionar automaticamente em qualquer monitor."
        )
    messagebox.showinfo("Preparar calibração", intro, parent=root)

    excluded_from_general = set(RESTART_KEYS) | set(SAVE_TRANSMIT_KEYS)
    keys = only_keys if only_keys else ([only_key] if only_key else [k for k in FIELD_LABELS.keys() if k not in excluded_from_general])
    for key in keys:
        label = FIELD_LABELS[key]
        try:
            x, y = capture_point(root, key, label, config=config)
            if key == "ABRIR_MDFE":
                nx = int(round(x * (REF_SCREEN_WIDTH / float(max(1, current_size[0])))))
                ny = int(round(y * (REF_SCREEN_HEIGHT / float(max(1, current_size[1])))))
            else:
                tr = _ACTIVE_MDFE_TRANSFORM or {
                    "mx": REF_MENU_X,
                    "my": REF_MENU_Y,
                    "sx": current_size[0] / float(REF_SCREEN_WIDTH),
                    "sy": current_size[1] / float(REF_SCREEN_HEIGHT),
                }
                nx = int(round(REF_MENU_X + (x - float(tr["mx"])) / max(0.25, float(tr["sx"]))))
                ny = int(round(REF_MENU_Y + (y - float(tr["my"])) / max(0.25, float(tr["sy"]))))
            points[key] = {
                "x": nx,
                "y": ny,
                "raw_x": x,
                "raw_y": y,
                "raw_screen": current_size,
                "normalized": True,
            }
            config.setdefault("calibration", {})["points"] = dict(points)
            config["calibration"]["screen_size"] = current_size
            _save_config(config)
        except Exception as exc:
            messagebox.showerror("Calibração interrompida", f"Não consegui calibrar {label}.\n{exc}", parent=root)
            return

    if only_keys:
        messagebox.showinfo("Calibração concluída", f"Os pontos ({', '.join(only_keys)}) foram gravados e auto-ajustados para todos os monitores!", parent=root)
    elif only_key:
        messagebox.showinfo("Calibração concluída", f"O ponto {only_key} foi gravado em ({points[only_key]['raw_x']}, {points[only_key]['raw_y']}) e adaptado para qualquer monitor.", parent=root)
    else:
        messagebox.showinfo("Calibração concluída", "Todas as posições foram calibradas e salvas com sucesso!", parent=root)


def verify_calibration(
    config: dict,
    require_route: bool = False,
    require_restart: bool = False,
    require_save_transmit: bool = False,
) -> None:
    _normalize_loaded_config(config)
    optional_keys = {"ROTA_ADICIONAL"} | set(RESTART_KEYS) | set(SAVE_TRANSMIT_KEYS)
    needed = []
    for k in FIELD_LABELS:
        if k not in optional_keys:
            needed.append(k)
        elif k == "ROTA_ADICIONAL" and require_route:
            needed.append(k)
        elif k in RESTART_KEYS and require_restart:
            needed.append(k)
        elif k in SAVE_TRANSMIT_KEYS and require_save_transmit:
            needed.append(k)

    points = config.get("calibration", {}).get("points", {})
    missing = [k for k in needed if not isinstance(points.get(k), dict) or "x" not in points[k] or "y" not in points[k]]
    if missing:
        raise RuntimeError("Calibração incompleta: " + ", ".join(missing) + ". Use os botões de Calibração.")


def run_field_test(config: dict, key: str, value: str) -> None:
    ensure_automation_libs()
    _normalize_loaded_config(config)
    if config.get("auto_adjust_screen", False) and key != "ABRIR_MDFE":
        refresh_mdfe_transform(config)
    if key == "ABRIR_MDFE":
        x, y = get_point(config, key)
        robot_double_click(x, y)
    elif key in TAB_KEYS or key in BUTTON_KEYS:
        click_at(config, key)
    elif key in COMBO_KEYS:
        fill_combo(config, key, value)
    elif key == "VEIC_MOTORISTA":
        select_driver(config, value)
    elif key == "VEIC_CPF":
        raise ValueError("VEIC_CPF é somente leitura; use o botão 'Testar Leitura CPF'.")
    else:
        fill_field(config, key, value)


def _evidence(prefix: str, plate: str, city_idx: int, city: str) -> None:
    try:
        EVIDENCE_DIR.mkdir(parents=True, exist_ok=True)
        safe_city = re.sub(r"[^A-Za-z0-9_-]+", "_", strip_accents(city)).strip("_") or "municipio"
        filename = f"{datetime.now():%Y%m%d_%H%M%S}_{plate}_{prefix}_{city_idx}_{safe_city}.png"
        width, height = display_size()
        rgb = capture_rgb_region(0, 0, width, height)
        save_rgb_png(EVIDENCE_DIR / filename, *rgb)
    except Exception as exc:
        try:
            with LOG_PATH.open("a", encoding="utf-8") as log:
                log.write(f"[{datetime.now().isoformat(timespec='seconds')}] Evidência não salva ({prefix}): {exc}\n")
        except Exception:
            pass


def process_vehicle(
    config: dict,
    vehicle: dict,
    cnpj_cd: str,
    progress_cb=None,
    stop_event: Optional[threading.Event] = None,
    cd_confirm_cb=None,
    save_and_transmit: bool = True,
) -> list[dict]:
    ensure_automation_libs()
    cnpj_digits = re.sub(r"\D", "", str(cnpj_cd or DEFAULT_CNPJ_CD))
    if len(cnpj_digits) != 14:
        raise RuntimeError(f"CNPJ do CD inválido (informe 14 dígitos). Informado: {cnpj_digits or '<vazio>'}")
    if DEFAULT_CNPJ_CD and cnpj_digits != DEFAULT_CNPJ_CD:
        raise RuntimeError(f"Proteção do CD: esperava CNPJ configurado {DEFAULT_CNPJ_CD}. Informado: {cnpj_digits}")
    has_route = bool(norm_value(vehicle.get("rota", "")))
    verify_calibration(config, require_route=has_route, require_save_transmit=save_and_transmit)
    _check_abort(stop_event)

    logs: list[dict] = []
    plate = vehicle["placa"]
    driver = vehicle["motorista"]

    def check_stop():
        _check_abort(stop_event)

    def progress(message: str):
        if progress_cb:
            progress_cb(message)

    if config.get("auto_adjust_screen", False):
        refresh_mdfe_transform(config, log_cb=progress)
    check_stop()

    # 1. Emitente
    route_label = norm_value(vehicle.get("rota", "")) or norm_value(vehicle.get("id", ""))
    progress(f"Rota {route_label}: selecionando CD emitente (posição {config.get('cd_list_position', CD_LIST_POSITION)})...")
    click_tab_verified(config, "TAB_EMITENTE", 0.85, stop_event, progress_cb=progress)
    fill_combo(config, "CD_CNPJ", cnpj_digits, progress_cb=progress)
    click_and_wait(config, "CD_PESQUISAR", 3.5, stop_event)
    progress(f"{vehicle['id']}: pesquisa do CD solicitada.")
    if cd_confirm_cb is not None and not cd_confirm_cb(cnpj_digits, vehicle["id"]):
        raise InterruptedError(f"CD não confirmado para o veículo {vehicle['id']}.")

    # 2. Dados
    check_stop()
    municipio_carga = str(config.get("municipio_carga") or DEFAULT_MUNICIPIO_CARGA).strip()
    if not municipio_carga:
        raise RuntimeError(
            "Município de carregamento não configurado ('municipio_carga' em config_mdfe_v24.json ou MDFE_MUNICIPIO_CARGA)."
        )
    click_tab_verified(config, "TAB_DADOS", 0.85, stop_event, progress_cb=progress)
    fill_combo(config, "DATA_UF", "RS", progress_cb=progress)
    fill_combo(config, "DATA_TIPO_EMITENTE", "Não Prestador", progress_cb=progress)
    fill_combo(config, "DATA_TIPO_TRANSPORTADOR", "ETC", progress_cb=progress)
    fill_combo(config, "DATA_UF_CARGA", "RS", progress_cb=progress)
    fill_combo(config, "DATA_MUNICIPIO_CARGA", municipio_carga, progress_cb=progress)
    fill_combo(config, "DATA_UF_DESCARGA", "RS", progress_cb=progress)

    # 3. Rodoviário / Veículo de Tração
    check_stop()
    click_tab_verified(config, "TAB_RODOVIARIO", 0.85, stop_event, progress_cb=progress)
    click_tab_verified(config, "SUBTAB_VEICULO_TRACAO", 0.80, stop_event, progress_cb=progress)
    fill_combo(config, "VEIC_UF", "RS", progress_cb=progress)
    fill_combo(config, "VEIC_CARROCERIA", "Fechada/Baú", progress_cb=progress)
    fill_combo(config, "VEIC_RODADO", "Toco", progress_cb=progress)
    fill_field(config, "VEIC_TARA", "5000", progress_cb=progress)
    fill_field(config, "VEIC_PLACA", plate, progress_cb=progress)

    expected_cpf = vehicle.get("expected_cpf", "")
    driver_to_search = vehicle.get("driver_registry_name") or driver
    progress(f"Rota {route_label}: motorista '{driver_to_search}' — localizando pelo CPF ({mask_cpf(expected_cpf)})...")
    driver_check = select_driver(config, driver_to_search, expected_cpf, progress_cb=progress, stop_event=stop_event)
    progress(f"Rota {route_label} / {plate}: motorista selecionado ({driver_check['cpf_status']}).")

    cities = list(vehicle["cities"].values())

    # 4. Incluir todos os municípios de descarregamento
    click_tab_verified(config, "TAB_INFO_DOCUMENTOS", 0.85, stop_event, progress_cb=progress)
    click_tab_verified(config, "SUBTAB_MUNICIPIO_DESCARGA", 0.80, stop_event, progress_cb=progress)
    prev_desc_city_norm = ""
    for city_idx, city in enumerate(cities, 1):
        check_stop()
        cur_city_norm = norm_header(city["municipio"])
        if city_idx == 1:
            fill_combo(config, "DESC_UF", "RS", progress_cb=progress)
            _auto_sleep(0.50, stop_event)
        prev_desc_crop = (
            _capture_combo_crop(config, "DESC_MUNICIPIO")
            if (city_idx > 1 and cur_city_norm != prev_desc_city_norm)
            else None
        )
        fill_combo(
            config,
            "DESC_MUNICIPIO",
            city["municipio"],
            expect_change_from=prev_desc_crop,
            progress_cb=progress,
        )
        prev_desc_city_norm = cur_city_norm
        click_incluir_verified(config, "DESC_INCLUIR", 1.6, stop_event=stop_event, progress_cb=progress)
        _evidence("DESC", plate, city_idx, city["municipio"])
        progress(f"{plate}: município incluído e validado: {city['municipio']} ({city_idx}/{len(cities)}).")

    # 5. Incluir notas fiscais por município (máx. 14 notas por lote, com proteção anti-duplicação)
    click_tab_verified(config, "TAB_INFO_DOCUMENTOS", 0.80, stop_event, progress_cb=progress)
    click_tab_verified(config, "SUBTAB_NOTA_FISCAL", 0.85, stop_event, progress_cb=progress)
    seen_notes_in_vehicle: set[str] = set()
    prev_nf_city_norm = ""
    for city_idx, city in enumerate(cities, 1):
        check_stop()
        cur_city_norm = norm_header(city["municipio"])
        for batch_idx, raw_batch in enumerate(city["lotes"], 1):
            check_stop()
            # Proteção anti-duplicação em memória: impede que qualquer nota seja enviada duas vezes no mesmo MDF-e
            batch = []
            for n in raw_batch:
                nn = normalize_note(str(n))
                if nn not in seen_notes_in_vehicle:
                    seen_notes_in_vehicle.add(nn)
                    batch.append(nn)
            if not batch:
                progress(f"{plate}: {city['municipio']} — lote {batch_idx} ignorado (notas já incluídas neste MDF-e).")
                continue

            if city_idx == 1 and batch_idx == 1:
                fill_combo(config, "NF_UF", "RS", progress_cb=progress)
                _auto_sleep(0.75, stop_event)

            if cur_city_norm != prev_nf_city_norm:
                prev_nf_crop = _capture_combo_crop(config, "NF_MUNICIPIO") if prev_nf_city_norm else None
                fill_combo(
                    config,
                    "NF_MUNICIPIO",
                    city["municipio"],
                    expect_change_from=prev_nf_crop,
                    progress_cb=progress,
                )
                prev_nf_city_norm = cur_city_norm
                _auto_sleep(0.90, stop_event)  # Pausa essencial para o emissor carregar dados/CNPJ do município no RDP
            else:
                _auto_sleep(0.35, stop_event)

            fill_field(config, "NF_NUMERO", compose_note_field(city["serie"], batch), progress_cb=progress)
            _auto_sleep(1.0, stop_event)  # Pausa de 1 segundo entre o número das notas fiscais e a série 880
            fill_field(config, "NF_SERIE", DEFAULT_SERIES, progress_cb=progress)
            wait_seconds = (
                float(config.get("waits", {}).get("include_base", DEFAULT_WAIT_BASE))
                + float(config.get("waits", {}).get("include_per_note", DEFAULT_WAIT_PER_NOTE)) * len(batch)
            )
            actual_wait = click_incluir_verified(
                config,
                "NF_INCLUIR",
                wait_seconds,
                stop_event=stop_event,
                progress_cb=progress,
            )
            record = {
                "data_hora": datetime.now().isoformat(timespec="seconds"),
                "veiculo": vehicle["id"], "placa": plate, "motorista": driver,
                "municipio": city["municipio"], "serie": DEFAULT_SERIES,
                "lote": batch_idx, "qtd_notas": len(batch), "notas": ",".join(batch),
                "rota": norm_value(vehicle.get("rota", "")),
                "status": "INCLUIR acionado e validado",
            }
            logs.append(record)
            _evidence(f"NF_LOTE{batch_idx}", plate, city_idx, city["municipio"])
            # Limpa imediatamente o campo Nr. Nota Fiscal após a inclusão para nunca duplicar o lote anterior
            clear_text_field_verified(config, "NF_NUMERO", stop_event=stop_event, progress_cb=progress)
            progress(f"{plate}: {city['municipio']} — lote {batch_idx}/{len(city['lotes'])}, {len(batch)} notas (aguardou {actual_wait:.1f}s).")

    # 6. Informações Adicionais
    check_stop()
    click_tab_verified(config, "TAB_INFO_ADICIONAIS", 0.85, stop_event, progress_cb=progress)
    route_name = norm_value(vehicle.get("rota", ""))
    if route_name:
        fill_field(config, "ROTA_ADICIONAL", route_name, progress_cb=progress)
        progress(f"{plate}: Informações Adicionais preenchidas e validadas: {route_name}.")

    # 7. Salvar e Transmitir
    if save_and_transmit:
        check_stop()
        wait_save_msg = float(config.get("waits", {}).get("save_msg", DEFAULT_WAIT_SAVE_MSG))
        wait_transmit_msg = float(config.get("waits", {}).get("transmit_msg", DEFAULT_WAIT_TRANSMIT_MSG))

        progress(f"{plate}: clicando em SALVAR MDF-e e aguardando mensagem ({wait_save_msg:.1f}s)...")
        click_at(config, "SALVAR_MDFE")
        _auto_sleep(wait_save_msg, stop_event)
        _evidence("SALVO_MSG", plate, 0, "SALVAR")

        progress(f"{plate}: fechando janela de mensagem após Salvar...")
        click_at(config, "FECHAR_MSG_SALVAR")
        _auto_sleep(1.0, stop_event)

        progress(f"{plate}: clicando em TRANSMITIR MDF-e e aguardando mensagem ({wait_transmit_msg:.1f}s)...")
        click_at(config, "TRANSMITIR_MDFE")
        _auto_sleep(wait_transmit_msg, stop_event)
        _evidence("TRANSMITIDO_MSG", plate, 0, "TRANSMITIR")

        progress(f"{plate}: fechando janela de mensagem após Transmitir...")
        click_at(config, "FECHAR_MSG_TRANSMITIR")
        _auto_sleep(1.0, stop_event)
        progress(f"{plate}: MDF-e SALVO e TRANSMITIDO com sucesso!")
        final_batch_status = "CONCLUÍDO — Salvo e Transmitido"
    else:
        final_batch_status = "CONCLUÍDO — Preenchido (sem Salvar/Transmitir)"

    for rec in logs:
        rec["status"] = final_batch_status
    append_report(logs)

    return logs


def append_report(records: list[dict]) -> None:
    fields = ["data_hora", "veiculo", "placa", "motorista", "municipio", "serie", "lote", "qtd_notas", "notas", "rota", "status"]
    fresh = not REPORT_PATH.exists()
    with REPORT_PATH.open("a", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields, delimiter=";")
        if fresh:
            w.writeheader()
        for item in records:
            w.writerow(item)


# ---------- Interface Gráfica MDFeApp ----------

class MDFeApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("920x780")
        self.root.minsize(840, 680)
        self.config = _load_config()
        self.vehicles: list[dict] = []
        self.plan_warnings: list[str] = []
        self.driver_resolution_cache: dict[tuple, tuple[str, str, int]] = {}
        self.workbook_path = tk.StringVar(value="")
        self.sheet_name = tk.StringVar()
        self.ip_var = tk.StringVar()
        self.user_var = tk.StringVar()
        self.password_var = tk.StringVar()
        self.remember_var = tk.BooleanVar(value=False)
        self.vehicle_list_var = tk.StringVar(value="")

        saved_cnpj = re.sub(r"\D", "", str(self.config.get("cnpj_cd", "")))
        if not saved_cnpj and DEFAULT_CNPJ_CD:
            saved_cnpj = DEFAULT_CNPJ_CD
            self.config["cnpj_cd"] = DEFAULT_CNPJ_CD
            try:
                _save_config(self.config)
            except Exception:
                pass

        self.cd_pos_var = tk.StringVar(value=str(self.config.get("cd_list_position", CD_LIST_POSITION)))
        self.confirm_cd_var = tk.BooleanVar(value=True)
        self.save_transmit_var = tk.BooleanVar(value=bool(self.config.get("save_and_transmit", True)))
        self.auto_restart_var = tk.BooleanVar(value=True)
        self.stop_on_mouse_var = tk.BooleanVar(value=bool(self.config.get("stop_on_mouse", True)))
        self.auto_adjust_var = tk.BooleanVar(value=bool(self.config.get("auto_adjust_screen", False)))
        self.cnpj_var = tk.StringVar(value=saved_cnpj)
        self.field_var = tk.StringVar(value="VEIC_MOTORISTA")
        self.test_value_var = tk.StringVar(value="MOTORISTA_EXEMPLO")
        self.series_default_var = tk.StringVar(value=DEFAULT_SERIES)
        self.route_map_var = tk.StringVar(value="")

        saved_waits = self.config.get("waits", {})
        self.wait_base_var = tk.StringVar(value=str(saved_waits.get("include_base", DEFAULT_WAIT_BASE)))
        self.wait_per_note_var = tk.StringVar(value=str(saved_waits.get("include_per_note", DEFAULT_WAIT_PER_NOTE)))
        self.wait_save_msg_var = tk.StringVar(value=str(saved_waits.get("save_msg", DEFAULT_WAIT_SAVE_MSG)))
        self.wait_transmit_msg_var = tk.StringVar(value=str(saved_waits.get("transmit_msg", DEFAULT_WAIT_TRANSMIT_MSG)))
        self.wait_close_var = tk.StringVar(value=str(saved_waits.get("close_mdfe", 6.0)))
        self.wait_open_var = tk.StringVar(value=str(saved_waits.get("open_mdfe", 9.0)))
        self.stop_event = threading.Event()
        self.worker: Optional[threading.Thread] = None
        self.watchdog: Optional[threading.Thread] = None
        self._notice_closed_event = threading.Event()
        self.status_var = tk.StringVar(value="Informe os dados da conexão remota para começar.")

        self.root.bind("<Escape>", lambda e: self.request_stop("Parada forçada: tecla ESC pressionada."))

        # Garante diretório de evidências existente
        EVIDENCE_DIR.mkdir(parents=True, exist_ok=True)

        self._load_saved_connection()
        self._build_connection_screen()

    def _load_saved_connection(self):
        saved = self.config.get("connection", {})
        if saved:
            self.ip_var.set(saved.get("ip", ""))
            self.user_var.set(saved.get("username", ""))
            try:
                encrypted = saved.get("password_protected", "")
                if encrypted:
                    self.password_var.set(unprotect_password(encrypted))
                    self.remember_var.set(True)
            except Exception:
                self.password_var.set("")
                self.remember_var.set(False)

    def _clear_screen(self):
        for child in self.root.winfo_children():
            child.destroy()

    def _build_connection_screen(self):
        self._clear_screen()
        wrap = ttk.Frame(self.root, padding=24)
        wrap.pack(fill="both", expand=True)
        ttk.Label(wrap, text="Automação MDF-e V2.4 — Emissão Assistida", font=("Segoe UI", 16, "bold")).pack(anchor="w")
        ttk.Label(wrap, text="Conexão remota, preenchimento, Salvar/Transmitir e parada imediata (ESC / Mouse).", font=("Segoe UI", 10)).pack(anchor="w", pady=(4, 18))

        fields = ttk.Frame(wrap)
        fields.pack(fill="x")
        fields.columnconfigure(1, weight=1)
        ttk.Label(fields, text="IP/servidor da área remota:").grid(row=0, column=0, sticky="w", pady=7, padx=(0, 12))
        ttk.Entry(fields, textvariable=self.ip_var, width=40).grid(row=0, column=1, sticky="ew", pady=7)
        ttk.Label(fields, text="Usuário:").grid(row=1, column=0, sticky="w", pady=7, padx=(0, 12))
        ttk.Entry(fields, textvariable=self.user_var).grid(row=1, column=1, sticky="ew", pady=7)
        ttk.Label(fields, text="Senha:").grid(row=2, column=0, sticky="w", pady=7, padx=(0, 12))
        ttk.Entry(fields, textvariable=self.password_var, show="•").grid(row=2, column=1, sticky="ew", pady=7)
        ttk.Checkbutton(fields, text="Salvar credenciais neste computador (protegidas com DPAPI Windows)", variable=self.remember_var).grid(row=3, column=1, sticky="w", pady=(8, 5))

        btns = ttk.Frame(wrap)
        btns.pack(anchor="w", pady=(12, 20))
        ttk.Button(btns, text="Conectar e abrir painel", command=self.connect_and_continue).pack(side="left", padx=(0, 10))
        ttk.Button(btns, text="Abrir painel sem conectar", command=self.show_main).pack(side="left")

        ttk.Separator(wrap).pack(fill="x", pady=15)
        ttk.Label(wrap, text="Novidades desta versão:", font=("Segoe UI", 11, "bold")).pack(anchor="w")
        ttk.Label(
            wrap,
            text="• Busca rápida de motorista pelo primeiro nome + conferência de CPF via OCR.\n"
            "• Salvar e Transmitir automático ao final de cada veículo (aguardando e fechando as mensagens).\n"
            "• Parada imediata forçada ao apertar ESC, mexer o mouse ou clicar em Parar.\n"
            "• Relatório completo ao final (ou ao parar) listando as placas feitas e as placas que faltaram.",
            wraplength=820, justify="left"
        ).pack(anchor="w", pady=(6, 0))

    def connect_and_continue(self):
        host = self.ip_var.get().strip()
        username = self.user_var.get().strip()
        password = self.password_var.get()
        if not host or not username or not password:
            messagebox.showwarning("Dados faltando", "Preencha IP/servidor, usuário e senha.", parent=self.root)
            return
        if not re.fullmatch(r"[A-Za-z0-9.-]+(?::\d{1,5})?", host):
            messagebox.showwarning("IP inválido", "Informe um IP ou nome de servidor sem espaços. Exemplo: 192.0.2.10", parent=self.root)
            return
        if os.name != "nt":
            messagebox.showerror("Windows necessário", "A abertura da conexão remota usa o cliente RDP do Windows.", parent=self.root)
            return
        if self.remember_var.get():
            try:
                self.config["connection"] = {
                    "ip": host,
                    "username": username,
                    "password_protected": protect_password(password),
                }
            except Exception as exc:
                messagebox.showerror("Falha ao proteger senha", str(exc), parent=self.root)
                return
        else:
            self.config.pop("connection", None)
            delete_rdp_credential(host)
        _save_config(self.config)
        try:
            store_rdp_credential(host, username, password, persistent=self.remember_var.get())
        except Exception as exc:
            messagebox.showwarning("Aviso RDP", "Credencial RDP não foi salva no Gerenciador; informe na janela RDP se solicitado.\n" + str(exc), parent=self.root)
        try:
            subprocess.Popen(["mstsc.exe", f"/v:{host}"], close_fds=True)
        except Exception as exc:
            messagebox.showerror("Falha ao abrir RDP", str(exc), parent=self.root)
            return
        self.show_main()

    def show_main(self):
        self._clear_screen()
        top = ttk.Frame(self.root, padding=(16, 8, 16, 4))
        top.pack(fill="x")
        top_left = ttk.Frame(top)
        top_left.pack(side="left", fill="x", expand=True)
        ttk.Label(top_left, text="Painel MDF-e V2.4 — Emissão Automática (Salvar/Transmitir + Parada Imediata)", font=("Segoe UI", 14, "bold")).pack(anchor="w")
        ttk.Label(top_left, text="Para parar imediatamente a qualquer momento: aperte ESC, mexa o mouse ou clique em Parar.").pack(anchor="w", pady=(2, 0))

        top_ai_bar = ttk.Frame(top)
        top_ai_bar.pack(side="right", padx=(8, 0))
        ttk.Button(top_ai_bar, text="🤖 SUPERVISOR IA", command=self.abrir_supervisor_manual).pack(side="left", padx=(0, 6))
        ttk.Button(top_ai_bar, text="💡 AJUDA / PEDIR UPDATE (IA)", command=self.abrir_chat_ajuda).pack(side="left")

        body = ttk.Frame(self.root, padding=(16, 4, 16, 8))
        body.pack(fill="both", expand=True)

        # 1. Planilha
        plan = ttk.LabelFrame(body, text="1. Planilha do dia", padding=8)
        plan.pack(fill="x", pady=(0, 6))
        plan.columnconfigure(0, weight=1)
        ttk.Entry(plan, textvariable=self.workbook_path).grid(row=0, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(plan, text="Selecionar arquivo...", command=self.choose_workbook).grid(row=0, column=1, padx=(0, 8))
        ttk.Label(plan, text="Aba:").grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.sheet_combo = ttk.Combobox(plan, textvariable=self.sheet_name, state="readonly", width=40)
        self.sheet_combo.grid(row=1, column=1, sticky="ew", pady=(6, 0))

        plan_btns = ttk.Frame(plan)
        plan_btns.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Button(plan_btns, text="Validar / Plano", command=self.do_plan).pack(side="left", padx=(0, 8))
        ttk.Button(plan_btns, text="Ver avisos", command=self.show_warnings).pack(side="left")

        # 2. Calibração e Testes
        calib = ttk.LabelFrame(body, text="2. Calibração e Testes de Campo", padding=8)
        calib.pack(fill="x", pady=(0, 6))

        calib_buttons_1 = ttk.Frame(calib)
        calib_buttons_1.grid(row=0, column=0, columnspan=4, sticky="w", pady=2)
        ttk.Button(calib_buttons_1, text="Auto-Ajustar Tela/Monitor Agora", command=self.do_auto_adjust_screen).pack(side="left", padx=(0, 6))
        ttk.Button(calib_buttons_1, text="Calibrar Salvar/Transmitir (4 pts)", command=self.do_calibrate_save_transmit).pack(side="left", padx=(0, 6))
        ttk.Button(calib_buttons_1, text="Testar Salvar/Transmitir", command=self.do_test_save_transmit).pack(side="left", padx=(0, 6))
        ttk.Button(calib_buttons_1, text="Calibrar Fechar/Abrir", command=self.do_calibrate_close_open).pack(side="left", padx=(0, 6))
        ttk.Button(calib_buttons_1, text="Testar Fechar/Abrir", command=self.do_test_close_open).pack(side="left")

        calib_buttons_2 = ttk.Frame(calib)
        calib_buttons_2.grid(row=1, column=0, columnspan=4, sticky="w", pady=(4, 2))
        ttk.Button(calib_buttons_2, text="Calibrar só CPF", command=self.do_calibrate_cpf).pack(side="left", padx=(0, 6))
        ttk.Button(calib_buttons_2, text="Testar Leitura CPF Agora", command=self.do_test_read_cpf).pack(side="left", padx=(0, 6))
        ttk.Button(calib_buttons_2, text="Calibrar Campo Selecionado Abaixo", command=self.do_calibrate_selected_field).pack(side="left", padx=(0, 6))
        ttk.Button(calib_buttons_2, text="Testar CD (Pos. 18)", command=self.do_test_cd_selection).pack(side="left", padx=(0, 6))
        ttk.Button(calib_buttons_2, text="Calibrar Tudo (Campos)", command=self.do_calibrate).pack(side="left")

        ttk.Label(calib, text="Campo para teste / calibração:").grid(row=2, column=0, sticky="w", pady=(6, 2))
        ttk.Combobox(calib, textvariable=self.field_var, state="readonly", values=list(FIELD_LABELS.keys()), width=28).grid(row=2, column=1, sticky="w", pady=(6, 2))
        ttk.Label(calib, text="Texto para testar:").grid(row=3, column=0, sticky="w", pady=2)
        ttk.Entry(calib, textvariable=self.test_value_var, width=40).grid(row=3, column=1, sticky="ew", pady=2)
        ttk.Button(calib, text="Testar preenchimento / clique", command=self.do_field_test).grid(row=3, column=2, padx=(8, 0), pady=2)
        calib.columnconfigure(1, weight=1)

        # 3. Execução
        run = ttk.LabelFrame(body, text="3. Preenchimento e Emissão MDF-e", padding=8)
        run.pack(fill="x", pady=(0, 6))
        run.columnconfigure(1, weight=1)

        ttk.Label(run, text="Veículos a emitir:").grid(row=0, column=0, sticky="w", pady=2)
        ttk.Entry(run, textvariable=self.vehicle_list_var, width=30).grid(row=0, column=1, sticky="ew", padx=(8, 0), pady=2)
        ttk.Label(run, text="Digite identificadores separados por vírgula (ex.: VC01,VC02) ou TODOS.", font=("Segoe UI", 8)).grid(row=1, column=1, sticky="w", padx=(8, 0))

        opts_row = ttk.Frame(run)
        opts_row.grid(row=2, column=0, columnspan=2, sticky="w", pady=(6, 2))
        ttk.Checkbutton(opts_row, text="Auto-ajustar qualquer tela/monitor", variable=self.auto_adjust_var).pack(side="left", padx=(0, 10))
        ttk.Checkbutton(opts_row, text="Confirmar CD no 1º veículo", variable=self.confirm_cd_var).pack(side="left", padx=(0, 10))
        ttk.Checkbutton(opts_row, text="Salvar e Transmitir ao final", variable=self.save_transmit_var).pack(side="left", padx=(0, 10))
        ttk.Checkbutton(opts_row, text="Fechar/reabrir MDF-e auto", variable=self.auto_restart_var).pack(side="left", padx=(0, 10))
        ttk.Checkbutton(opts_row, text="Parar no Mouse / ESC", variable=self.stop_on_mouse_var).pack(side="left")

        ttk.Label(run, text="CNPJ do CD Emitente:").grid(row=3, column=0, sticky="w", pady=2)
        ttk.Entry(run, textvariable=self.cnpj_var, width=30).grid(row=3, column=1, sticky="ew", padx=(8, 0), pady=2)

        ttk.Label(run, text="Texto Informações Adicionais:").grid(row=4, column=0, sticky="w", pady=2)
        ttk.Entry(run, textvariable=self.route_map_var, width=42).grid(row=4, column=1, sticky="ew", padx=(8, 0), pady=2)
        ttk.Label(run, text="Opcional. Formato: VC01=ROTA1; VC02=ROTA2. Vazio = usa o próprio código do veículo.", font=("Segoe UI", 8)).grid(row=5, column=1, sticky="w", padx=(8, 0))

        waits_row = ttk.Frame(run)
        waits_row.grid(row=6, column=0, columnspan=2, sticky="w", pady=(4, 2))
        ttk.Label(waits_row, text="Incluir notas (s):").pack(side="left", padx=(0, 3))
        ttk.Entry(waits_row, textvariable=self.wait_base_var, width=5).pack(side="left", padx=(0, 8))
        ttk.Label(waits_row, text="Msg Salvar (s):").pack(side="left", padx=(0, 3))
        ttk.Entry(waits_row, textvariable=self.wait_save_msg_var, width=5).pack(side="left", padx=(0, 8))
        ttk.Label(waits_row, text="Msg Transmitir (s):").pack(side="left", padx=(0, 3))
        ttk.Entry(waits_row, textvariable=self.wait_transmit_msg_var, width=5).pack(side="left", padx=(0, 8))
        ttk.Label(waits_row, text="Fechar MDF-e (s):").pack(side="left", padx=(0, 3))
        ttk.Entry(waits_row, textvariable=self.wait_close_var, width=5).pack(side="left", padx=(0, 8))
        ttk.Label(waits_row, text="Reabrir (s):").pack(side="left", padx=(0, 3))
        ttk.Entry(waits_row, textvariable=self.wait_open_var, width=5).pack(side="left")

        action_row = ttk.Frame(run)
        action_row.grid(row=7, column=0, columnspan=2, sticky="w", pady=(10, 2))
        ttk.Button(action_row, text="RODAR AUTOMAÇÃO MDF-E", command=self.start_run).pack(side="left", padx=(0, 10))
        ttk.Button(action_row, text="PARAR AGORA (ESC / Mouse)", command=lambda: self.request_stop("Parada forçada: botão Parar acionado pelo usuário.")).pack(side="left", padx=(0, 10))
        ttk.Button(action_row, text="🤖 SUPERVISOR IA", command=self.abrir_supervisor_manual).pack(side="left", padx=(0, 6))
        ttk.Button(action_row, text="💡 AJUDA / PEDIR UPDATE (IA)", command=self.abrir_chat_ajuda).pack(side="left")

        # Status & Logs
        logbox = ttk.LabelFrame(body, text="Registro de Execução", padding=8)
        logbox.pack(fill="both", expand=True)
        ttk.Label(logbox, textvariable=self.status_var, wraplength=840, justify="left", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.log_text = tk.Text(logbox, height=5, wrap="word", state="disabled")
        self.log_text.pack(fill="both", expand=True, pady=(4, 0))

        bottom = ttk.Frame(body)
        bottom.pack(fill="x", pady=(6, 0))
        ttk.Button(bottom, text="Parar execução (Forçado)", command=lambda: self.request_stop("Parada forçada: botão Parar acionado pelo usuário.")).pack(side="left", padx=(0, 8))
        ttk.Button(bottom, text="🤖 Supervisor IA", command=self.abrir_supervisor_manual).pack(side="left", padx=(0, 6))
        ttk.Button(bottom, text="💡 Chat Ajuda (IA)", command=self.abrir_chat_ajuda).pack(side="left")
        ttk.Button(bottom, text="Voltar para tela de conexão", command=self._build_connection_screen).pack(side="right")
        self.append_log("Pronto. Selecione a planilha diária para validar o plano.")

    def _trigger_emergency_stop(self, reason: str):
        global _STOP_REASON
        if not self.stop_event.is_set():
            _STOP_REASON = reason
            self.stop_event.set()
            if hasattr(self, "_notice_closed_event"):
                self._notice_closed_event.set()
            self.root.after(0, self.append_log, f"🛑 {reason}")

    def _watchdog_loop(self):
        global _EXPECTED_MOUSE_POS, _LAST_ROBOT_MOUSE_TIME
        if os.name == "nt":
            ctypes.windll.user32.GetAsyncKeyState(VK_ESCAPE)
            ctypes.windll.user32.GetAsyncKeyState(0x79)

        # Breve janela de 0.6s após clicar em "Sim" no diálogo inicial para estabilizar o mouse
        grace_end = time.perf_counter() + 0.60
        while time.perf_counter() < grace_end:
            if self.stop_event.is_set() or not (self.worker and self.worker.is_alive()):
                return
            if os.name == "nt" and (ctypes.windll.user32.GetAsyncKeyState(VK_ESCAPE) & 0x8000):
                self._trigger_emergency_stop("Parada forçada: tecla ESC pressionada pelo usuário.")
                return
            time.sleep(0.02)

        _EXPECTED_MOUSE_POS = _get_cursor_pos()
        _LAST_ROBOT_MOUSE_TIME = time.perf_counter()

        while self.worker and self.worker.is_alive() and not self.stop_event.is_set():
            try:
                if os.name == "nt":
                    if ctypes.windll.user32.GetAsyncKeyState(VK_ESCAPE) & 0x8000:
                        self._trigger_emergency_stop("Parada forçada: tecla ESC pressionada pelo usuário.")
                        return
                    if resume_or_stop_hotkey() == "stop":
                        self._trigger_emergency_stop("Parada forçada: atalho Ctrl+Alt+F10 pressionado.")
                        return

                if (
                    self.stop_on_mouse_var.get()
                    and not _PAUSED_FOR_DIALOG
                    and not _ROBOT_MOVING_MOUSE
                    and _EXPECTED_MOUSE_POS is not None
                    and (time.perf_counter() - _LAST_ROBOT_MOUSE_TIME) >= 0.15
                ):
                    cx, cy = _get_cursor_pos()
                    ex, ey = _EXPECTED_MOUSE_POS
                    if math.hypot(cx - ex, cy - ey) > MOUSE_MOVE_THRESHOLD_PX:
                        self._trigger_emergency_stop("Parada forçada: movimento manual do mouse detectado.")
                        return
            except Exception:
                pass
            time.sleep(0.025)

    def do_auto_adjust_screen(self):
        try:
            ensure_automation_libs()
            self.config["auto_adjust_screen"] = True
            self.auto_adjust_var.set(True)
            self.root.iconify()
            time.sleep(0.45)
            tr = refresh_mdfe_transform(self.config, log_cb=self.append_log)
            _save_config(self.config)
            self.root.deiconify()
            emit_x, emit_y = get_point(self.config, "TAB_EMITENTE")
            mot_x, mot_y = get_point(self.config, "VEIC_MOTORISTA")
            cpf_x, cpf_y = get_point(self.config, "VEIC_CPF")
            salv_x, salv_y = get_point(self.config, "SALVAR_MDFE")
            trans_x, trans_y = get_point(self.config, "TRANSMITIR_MDFE")
            if tr.get("found"):
                msg = (
                    f"✅ Janela do MDF-e localizada e ajustada automaticamente para este monitor!\n\n"
                    f"• Modo: {tr.get('mode')}\n"
                    f"• Resolução da tela atual: {tr['screen_size'][0]}x{tr['screen_size'][1]}\n"
                    f"• Posição da âncora ('Cadastro Condutor'): ({tr['mx']}, {tr['my']})\n"
                    f"• Escala detectada: {tr['sx']:.2f}x horizontal | {tr['sy']:.2f}x vertical (confiança {tr['score']*100:.1f}%)\n\n"
                    f"Posições ajustadas automaticamente para esta tela:\n"
                    f"  • Aba Emitente: ({emit_x}, {emit_y})\n"
                    f"  • Motorista: ({mot_x}, {mot_y})\n"
                    f"  • CPF do Condutor: ({cpf_x}, {cpf_y})\n"
                    f"  • Botão Salvar: ({salv_x}, {salv_y})\n"
                    f"  • Botão Transmitir: ({trans_x}, {trans_y})"
                )
                messagebox.showinfo("Tela / Monitor Auto-Ajustado!", msg, parent=self.root)
            else:
                msg = (
                    f"A janela do emissor MDF-e não estava visível em primeiro plano.\n"
                    f"O ajuste proporcional pela resolução ({tr['screen_size'][0]}x{tr['screen_size'][1]}, escala {tr['sx']:.2f}x{tr['sy']:.2f}) foi ativado.\n\n"
                    f"Dica: Deixe a janela do MDF-e aberta e visível na área remota — o robô também faz a detecção automática ao iniciar cada veículo!"
                )
                messagebox.showwarning("Ajuste por Resolução Ativado", msg, parent=self.root)
        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror("Erro ao auto-ajustar tela", str(exc), parent=self.root)

    def do_test_read_cpf(self):
        try:
            ensure_automation_libs()
            self.config["auto_adjust_screen"] = self.auto_adjust_var.get()
            self.root.iconify()
            time.sleep(0.5)
            if self.config.get("auto_adjust_screen", False):
                refresh_mdfe_transform(self.config, log_cb=self.append_log)
            x, y = get_point(self.config, "VEIC_CPF")
            width, height, pixels = _cpf_region(self.config)
            read_cpf, source = read_visible_cpf(self.config)
            self.root.deiconify()

            if read_cpf:
                val_status = "VÁLIDO" if cpf_is_valid(read_cpf) else "DÍGITOS INVÁLIDOS"
                msg = f"CPF lido na tela: {format_cpf(read_cpf)}\nDígitos puros: {read_cpf}\nStatus: {val_status}\nMotor: {source}\nCoordenadas ajustadas: ({x}, {y})"
                messagebox.showinfo("Leitura de CPF bem-sucedida!", msg, parent=self.root)
                self.append_log(f"Teste de leitura de CPF: {format_cpf(read_cpf)} ({val_status}) via {source} em ({x}, {y}).")
            else:
                msg = (
                    f"Nenhum CPF de 11 dígitos foi reconhecido na posição ({x}, {y}).\n\n"
                    "Dicas de correção:\n"
                    "1. Certifique-se de que a janela remota está em primeiro plano e com o CPF visível.\n"
                    "2. Clique em 'Calibrar só CPF' e posicione a mira no centro do campo cinza 'CPF do Condutor' (abaixo do nome do condutor, NÃO na caixa de seleção do nome!)."
                )
                messagebox.showwarning("CPF não reconhecido", msg, parent=self.root)
                self.append_log("Teste de leitura de CPF: não reconhecido na posição calibrada.")
        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror("Erro no teste de CPF", str(exc), parent=self.root)

    def do_test_cd_selection(self):
        try:
            ensure_automation_libs()
            verify_calibration(self.config)
            cnpj_teste = re.sub(r"\D", "", self.cnpj_var.get()) or DEFAULT_CNPJ_CD
            if len(cnpj_teste) != 14:
                messagebox.showwarning("CNPJ não informado", "Informe o CNPJ do CD (14 dígitos) no painel antes de testar.", parent=self.root)
                return
            target_pos = int(self.cd_pos_var.get().strip() or str(CD_LIST_POSITION))
            self.config["cd_list_position"] = target_pos
            self.config["auto_adjust_screen"] = self.auto_adjust_var.get()
            _save_config(self.config)
            if not messagebox.askyesno(
                "Testar CD Emitente",
                f"Vou testar a seleção do CD na posição {target_pos}.\n\nA automação vai:\n1. Auto-ajustar posições para o monitor atual\n2. Abrir aba Emitente\n3. Ir para a opção {target_pos}\n4. Clicar em Pesquisar\n\nContinuar?",
                parent=self.root
            ):
                return
            self.root.iconify()
            time.sleep(0.5)
            if self.config.get("auto_adjust_screen", False):
                refresh_mdfe_transform(self.config, log_cb=self.append_log)
            click_and_wait(self.config, "TAB_EMITENTE", 0.5)
            fill_combo(self.config, "CD_CNPJ", cnpj_teste)
            time.sleep(0.5)
            click_and_wait(self.config, "CD_PESQUISAR", 3.0)
            self.root.deiconify()
            messagebox.showinfo("Teste concluído", f"Comando enviado para a posição {target_pos}.\nConfira na tela do emissor se o CD selecionado ({cnpj_teste}) foi carregado.", parent=self.root)
            self.append_log(f"Teste de seleção do CD executado na posição {target_pos}.")
        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror("Falha no teste do CD", str(exc), parent=self.root)

    def do_calibrate_cpf(self):
        try:
            calibrate(self.root, self.config, only_key="VEIC_CPF")
            x, y = get_point(self.config, "VEIC_CPF")
            self.append_log(f"Ponto VEIC_CPF calibrado em ({x}, {y}).")
        except Exception as exc:
            messagebox.showerror("Falha ao calibrar CPF", str(exc), parent=self.root)

    def do_calibrate_selected_field(self):
        key = self.field_var.get().strip()
        if not key or key not in FIELD_LABELS:
            messagebox.showwarning("Campo inválido", "Selecione um campo válido na lista para calibrar.", parent=self.root)
            return
        try:
            calibrate(self.root, self.config, only_key=key)
            if key in self.config.get("calibration", {}).get("points", {}):
                x, y = get_point(self.config, key)
                self.append_log(f"Ponto {key} calibrado em ({x}, {y}).")
        except Exception as exc:
            messagebox.showerror("Falha ao calibrar campo", str(exc), parent=self.root)

    def do_calibrate_save_transmit(self):
        try:
            calibrate(self.root, self.config, only_keys=list(SAVE_TRANSMIT_KEYS))
            self.append_log("Pontos de Salvar e Transmitir (4 pontos) calibrados com sucesso.")
        except Exception as exc:
            messagebox.showerror("Falha ao calibrar Salvar/Transmitir", str(exc), parent=self.root)

    def do_test_save_transmit(self):
        try:
            ensure_automation_libs()
            _normalize_loaded_config(self.config)
            self.config["auto_adjust_screen"] = self.auto_adjust_var.get()
            try:
                w_save = float(self.wait_save_msg_var.get().strip())
                w_trans = float(self.wait_transmit_msg_var.get().strip())
            except ValueError:
                w_save, w_trans = DEFAULT_WAIT_SAVE_MSG, DEFAULT_WAIT_TRANSMIT_MSG

            if not messagebox.askyesno(
                "Testar Salvar e Transmitir",
                f"O robô vai executar no MDF-e aberto:\n"
                f"1. Auto-ajustar posições para este monitor\n"
                f"2. Clicar em SALVAR (aguardar {w_save:.1f}s)\n"
                f"3. Clicar em Fechar/OK na mensagem do Salvar\n"
                f"4. Clicar em TRANSMITIR (aguardar {w_trans:.1f}s)\n"
                f"5. Clicar em Fechar/OK na mensagem do Transmitir\n\n"
                f"Continuar?",
                parent=self.root,
            ):
                return
            self.root.iconify()
            time.sleep(0.5)
            if self.config.get("auto_adjust_screen", False):
                refresh_mdfe_transform(self.config, log_cb=self.append_log)
            self.append_log(f"Teste Salvar/Transmitir: clicando em SALVAR_MDFE (aguardando {w_save:.1f}s)...")
            click_at(self.config, "SALVAR_MDFE")
            time.sleep(w_save)
            self.append_log("Teste Salvar/Transmitir: clicando em FECHAR_MSG_SALVAR...")
            click_at(self.config, "FECHAR_MSG_SALVAR")
            time.sleep(1.0)
            self.append_log(f"Teste Salvar/Transmitir: clicando em TRANSMITIR_MDFE (aguardando {w_trans:.1f}s)...")
            click_at(self.config, "TRANSMITIR_MDFE")
            time.sleep(w_trans)
            self.append_log("Teste Salvar/Transmitir: clicando em FECHAR_MSG_TRANSMITIR...")
            click_at(self.config, "FECHAR_MSG_TRANSMITIR")
            time.sleep(0.8)
            self.root.deiconify()
            self.append_log("Teste de Salvar e Transmitir concluído com sucesso.")
            messagebox.showinfo("Sucesso", "Teste de Salvar e Transmitir executado com sucesso!", parent=self.root)
        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror("Erro no teste Salvar/Transmitir", str(exc), parent=self.root)

    def do_calibrate_close_open(self):
        try:
            calibrate(self.root, self.config, only_keys=["FECHAR_MDFE", "ABRIR_MDFE"])
            self.append_log("Pontos FECHAR_MDFE e ABRIR_MDFE calibrados com sucesso.")
        except Exception as exc:
            messagebox.showerror("Falha ao calibrar Fechar/Abrir", str(exc), parent=self.root)

    def do_test_close_open(self):
        try:
            ensure_automation_libs()
            _normalize_loaded_config(self.config)
            self.config["auto_adjust_screen"] = self.auto_adjust_var.get()
            try:
                close_wait = float(self.wait_close_var.get().strip())
                open_wait = float(self.wait_open_var.get().strip())
            except ValueError:
                close_wait, open_wait = 6.0, 15.0
            if not messagebox.askyesno("Testar Fechar/Abrir", f"O robô vai:\n1. Clicar no 'X' do MDF-e (espera {close_wait:.1f}s)\n2. Dar duplo clique no atalho para reabrir (espera {open_wait:.1f}s)\n\nContinuar?", parent=self.root):
                return
            self.root.iconify()
            time.sleep(0.5)
            if self.config.get("auto_adjust_screen", False):
                refresh_mdfe_transform(self.config, log_cb=self.append_log)
            self.append_log(f"Teste Fechar/Abrir: clicando em FECHAR_MDFE (aguardando {close_wait:.1f}s)...")
            click_at(self.config, "FECHAR_MDFE")
            time.sleep(close_wait)
            self.append_log(f"Teste Fechar/Abrir: dando duplo clique em ABRIR_MDFE (aguardando {open_wait:.1f}s)...")
            x, y = get_point(self.config, "ABRIR_MDFE")
            robot_double_click(x, y)
            time.sleep(open_wait)
            self.root.deiconify()
            self.append_log("Teste de Fechar e Abrir concluído.")
            messagebox.showinfo("Sucesso", "Teste de Fechar e Abrir executado com sucesso!", parent=self.root)
        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror("Erro no teste", str(exc), parent=self.root)

    def append_log(self, text: str):
        if hasattr(self, "log_text") and self.log_text.winfo_exists():
            self.log_text.configure(state="normal")
            self.log_text.insert("end", f"[{datetime.now():%H:%M:%S}] {text}\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.status_var.set(text)
        try:
            with LOG_PATH.open("a", encoding="utf-8") as f:
                f.write(f"[{datetime.now().isoformat(timespec='seconds')}] {text}\n")
        except Exception:
            pass

    def choose_workbook(self):
        initial_dir = self.config.get("last_workbook_folder", str(Path.home()))
        if not Path(initial_dir).exists():
            initial_dir = str(Path.home())
        path = filedialog.askopenfilename(
            parent=self.root, title="Selecione a planilha do dia",
            initialdir=initial_dir,
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")],
        )
        if not path:
            return
        try:
            sheets = open_workbook_names(path)
        except Exception as exc:
            messagebox.showerror("Erro ao abrir planilha", str(exc), parent=self.root)
            return
        self.workbook_path.set(path)
        self.sheet_combo["values"] = sheets
        self.sheet_name.set(sheets[0] if sheets else "")
        self.vehicles = []
        self.plan_warnings = []
        self.config["last_workbook_folder"] = str(Path(path).parent)
        _save_config(self.config)
        self.append_log(f"Planilha selecionada: {Path(path).name} (abas: {len(sheets)}).")

    def _parse_route_map(self) -> dict[str, str]:
        result = {}
        raw = self.route_map_var.get().strip()
        if not raw:
            return result
        for item in re.split(r"[;\n]+", raw):
            item = item.strip()
            if not item:
                continue
            if "=" not in item:
                raise RuntimeError(f"Rota inválida: '{item}'. Use VEICULO=ROTA; VEICULO=ROTA.")
            vehicle_id, route = item.split("=", 1)
            result[vehicle_id.strip().upper()] = route.strip()
        return result

    def _resolve_ambiguous_driver(self, vehicle: dict, path: str, warnings: list[str]) -> None:
        candidates = vehicle.get("driver_candidates", [])
        if not candidates:
            return
        ordered = sorted(candidates, key=lambda c: (int(c.get("row", 0)), clean_driver_name(c.get("name", "")), c.get("cpf", "")))
        lines = [f"{i}. Linha {c.get('row')}: {c.get('name')} — CPF {format_cpf(c.get('cpf'))}" for i, c in enumerate(ordered, 1)]
        prompt = (
            f"Base: {vehicle.get('motorista', '')} (Placa {vehicle.get('placa', '')})\n"
            "Múltiplos cadastros encontrados na aba MOTORISTAS:\n\n"
            + "\n".join(lines)
            + "\n\nDigite o NÚMERO da opção correta:"
        )
        option = simpledialog.askinteger("Associar motorista pelo CPF", prompt, minvalue=1, maxvalue=len(ordered), parent=self.root)
        if option is None:
            warnings.append(f"Veículo {vehicle.get('id')}: associação de motorista cancelada.")
            return
        chosen = ordered[option - 1]
        vehicle["expected_cpf"] = chosen["cpf"]
        vehicle["driver_search_term"] = driver_search_term(vehicle.get("motorista", ""))
        vehicle["driver_registry_name"] = chosen["name"]
        vehicle["driver_registry_row"] = chosen["row"]
        vehicle.pop("driver_candidates", None)

    def load_plan(self) -> tuple[list[dict], list[str]]:
        path = self.workbook_path.get().strip()
        sheet = self.sheet_name.get().strip()
        if not path or not sheet:
            raise RuntimeError("Selecione a planilha e a aba primeiro.")
        sheets = open_workbook_names(path)
        driver_sheet = next((name for name in sheets if norm_header(name) in DRIVER_SHEET_NAMES), None)
        if not driver_sheet:
            raise RuntimeError("Não encontrei a aba MOTORISTAS com NOME e CPF na planilha.")
        rows = read_sheet_rows(path, sheet)
        roster_rows = read_sheet_rows(path, driver_sheet)
        registry, registry_warnings = parse_driver_registry(roster_rows)
        vehicles, plan_warnings = build_data(rows, DEFAULT_SERIES, {}, driver_registry=registry)
        for vehicle in vehicles:
            if vehicle.get("driver_candidates"):
                self._resolve_ambiguous_driver(vehicle, path, plan_warnings)
        return vehicles, registry_warnings + plan_warnings

    def do_plan(self):
        try:
            self.vehicles, self.plan_warnings = self.load_plan()
            write_plan_report(self.vehicles, self.plan_warnings)
            summary = summarize_plan(self.vehicles)
            self.append_log(f"Plano validado: {summary['veiculos']} veículos, {summary['municipios']} municípios, {summary['notas']} notas, {summary['lotes']} lotes.")
            warning_count = len(self.plan_warnings)
            vehicle_lines = [f"{v['id']} [placa {v['placa']}]: {v['total_notas']} notas / {v['total_municipios']} cidades — motorista: {v['motorista']} (CPF: {mask_cpf(v.get('expected_cpf'))})" for v in self.vehicles[:15]]
            text = (
                f"Veículos: {summary['veiculos']} | Cidades: {summary['municipios']} | Notas: {summary['notas']} | Lotes (<=14 NFs): {summary['lotes']}\n\n"
                "Veículos validados:\n" + "\n".join(vehicle_lines) +
                (f"\n\nAvisos encontrados: {warning_count}" if warning_count else "\n\nNenhum aviso! Tudo pronto.")
            )
            if warning_count:
                messagebox.showwarning("Plano com avisos", text, parent=self.root)
            else:
                messagebox.showinfo("Plano validado", text, parent=self.root)
        except Exception as exc:
            messagebox.showerror("Falha na validação", str(exc), parent=self.root)

    def show_warnings(self):
        if not self.plan_warnings:
            messagebox.showinfo("Avisos", "Não há avisos carregados. Execute 'Validar / Plano'.", parent=self.root)
            return
        text = "\n".join(f"• {w}" for w in self.plan_warnings[:100])
        messagebox.showwarning("Avisos de validação", text, parent=self.root)

    def do_calibrate(self):
        try:
            calibrate(self.root, self.config)
            self.append_log("Calibração completa finalizada.")
        except Exception as exc:
            messagebox.showerror("Falha na calibração", str(exc), parent=self.root)

    def do_field_test(self):
        key = self.field_var.get().strip()
        value = self.test_value_var.get()
        if not key or key in NON_TEXT_TEST_KEYS:
            messagebox.showwarning("Campo inválido", "Para testar o CPF, use o botão 'Testar Leitura CPF Agora'.", parent=self.root)
            return
        action_desc = f"Clicar em {key}" if (key in TAB_KEYS or key in BUTTON_KEYS) else f"Preencher {key} com: {value}"
        if not messagebox.askyesno("Confirmar teste", f"{action_desc}?", parent=self.root):
            return
        try:
            self.root.iconify()
            time.sleep(0.4)
            run_field_test(self.config, key, value)
            self.root.deiconify()
            self.append_log(f"Teste de campo {key} executado com sucesso.")
            messagebox.showinfo("Sucesso", f"Teste de {key} concluído.", parent=self.root)
        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror("Falha no teste", str(exc), parent=self.root)

    def start_run(self):
        global _ACTIVE_STOP_EVENT, _STOP_REASON, _PAUSED_FOR_DIALOG, _ROBOT_MOVING_MOUSE, _EXPECTED_MOUSE_POS
        if self.worker and self.worker.is_alive():
            messagebox.showwarning("Execução em andamento", "Já existe uma automação em execução.", parent=self.root)
            return
        try:
            self.vehicles, self.plan_warnings = self.load_plan()
            write_plan_report(self.vehicles, self.plan_warnings)
            if self.plan_warnings:
                if not messagebox.askyesno("Avisos na planilha", f"Há {len(self.plan_warnings)} avisos na planilha. Deseja continuar mesmo assim?", parent=self.root):
                    return
            raw = self.vehicle_list_var.get().strip()
            if not raw:
                messagebox.showwarning("Aviso", "Informe quais veículos rodar (ex: VC01,VC02 ou TODOS).", parent=self.root)
                return
            if raw.upper() == "TODOS":
                wanted = [v["id"] for v in self.vehicles]
            else:
                wanted = [x.strip().upper() for x in raw.split(",") if x.strip()]
            by_id = {v["id"].upper(): v for v in self.vehicles}
            missing = [x for x in wanted if x not in by_id]
            if missing:
                messagebox.showerror("Veículo não encontrado", "Veículos ausentes no plano: " + ", ".join(missing), parent=self.root)
                return

            cnpj = re.sub(r"\D", "", self.cnpj_var.get())
            if len(cnpj) != 14:
                messagebox.showerror("CNPJ Inválido", "Informe o CNPJ do CD Emitente com 14 dígitos antes de iniciar.", parent=self.root)
                return
            if DEFAULT_CNPJ_CD and cnpj != DEFAULT_CNPJ_CD:
                messagebox.showerror("CNPJ Incorreto", f"O CNPJ configurado esperado é {DEFAULT_CNPJ_CD}.", parent=self.root)
                return
            self.config["cnpj_cd"] = cnpj

            route_map = self._parse_route_map()
            for v in [by_id[p] for p in wanted]:
                v["rota"] = route_map.get(v["id"].upper(), v["id"])

            do_save_transmit = self.save_transmit_var.get()
            verify_calibration(
                self.config,
                require_route=True,
                require_restart=self.auto_restart_var.get() and len(wanted) > 1,
                require_save_transmit=do_save_transmit,
            )

            try:
                c_wait = float(self.wait_close_var.get().strip())
                o_wait = float(self.wait_open_var.get().strip())
            except ValueError:
                c_wait, o_wait = 6.0, 9.0
            try:
                base_w = float(self.wait_base_var.get().strip())
                note_w = float(self.wait_per_note_var.get().strip())
            except ValueError:
                base_w, note_w = 2.5, 0.2
            try:
                save_w = float(self.wait_save_msg_var.get().strip())
                trans_w = float(self.wait_transmit_msg_var.get().strip())
            except ValueError:
                save_w, trans_w = DEFAULT_WAIT_SAVE_MSG, DEFAULT_WAIT_TRANSMIT_MSG

            self.config.setdefault("waits", {})["close_mdfe"] = c_wait
            self.config.setdefault("waits", {})["open_mdfe"] = o_wait
            self.config.setdefault("waits", {})["include_base"] = base_w
            self.config.setdefault("waits", {})["include_per_note"] = note_w
            self.config.setdefault("waits", {})["save_msg"] = save_w
            self.config.setdefault("waits", {})["transmit_msg"] = trans_w
            self.config["auto_adjust_screen"] = self.auto_adjust_var.get()
            self.config["save_and_transmit"] = do_save_transmit
            self.config["stop_on_mouse"] = self.stop_on_mouse_var.get()
            self.config["cd_list_position"] = int(self.cd_pos_var.get().strip() or str(CD_LIST_POSITION))
            _save_config(self.config)

            selected = [by_id[p] for p in wanted]
            msg = (
                f"Veículos programados ({len(selected)}): " + ", ".join(f"{v['id']} ({v['placa']})" for v in selected) + "\n\n"
                f"• Máximo de {MAX_NOTAS_POR_INCLUSAO} notas por lote (série 880 fixa).\n"
                "• Auto-ajuste de tela/monitor: " + ("ATIVADO" if self.auto_adjust_var.get() else "DESATIVADO") + "\n"
                "• Salvar e Transmitir ao final: " + ("ATIVADO" if do_save_transmit else "DESATIVADO") + "\n"
                "• Reinício automático do MDF-e: " + ("ATIVADO" if self.auto_restart_var.get() else "DESATIVADO") + "\n"
                "• Parada imediata (ESC / Mexer Mouse): " + ("ATIVADA" if self.stop_on_mouse_var.get() else "Somente ESC / Botão Parar") + "\n\n"
                "Iniciar automação agora?"
            )
            if not messagebox.askyesno("Confirmar Início", msg, parent=self.root):
                return

            self.stop_event.clear()
            _ACTIVE_STOP_EVENT = self.stop_event
            _STOP_REASON = ""
            _PAUSED_FOR_DIALOG = False
            _ROBOT_MOVING_MOUSE = False
            _EXPECTED_MOUSE_POS = None

            if REPORT_PATH.exists():
                REPORT_PATH.unlink()
            self._notice_closed_event.clear()
            if _TEM_SUPERVISOR_IA:
                try:
                    descarregar_ollama_ram(encerrar_processo=True)
                except Exception:
                    pass
            self.root.iconify()
            self.worker = threading.Thread(target=self._run_worker, args=(selected, cnpj, do_save_transmit), daemon=True)
            self.worker.start()
            self.watchdog = threading.Thread(target=self._watchdog_loop, daemon=True)
            self.watchdog.start()
            self.append_log("Execução iniciada. Pressione ESC ou mexa o mouse para parar imediatamente.")
        except Exception as exc:
            messagebox.showerror("Não foi possível iniciar", str(exc), parent=self.root)

    def _confirm_cd_from_worker(self, cnpj: str, vehicle_id: str) -> bool:
        global _PAUSED_FOR_DIALOG, _EXPECTED_MOUSE_POS, _LAST_ROBOT_MOUSE_TIME
        result = {"confirmed": False}
        done = threading.Event()
        _PAUSED_FOR_DIALOG = True

        def show_prompt():
            try:
                self.root.deiconify()
                self.root.lift()
                result["confirmed"] = messagebox.askyesno(
                    "Confirmar CD Emitente",
                    f"Veículo: {vehicle_id}\n\nConfira na tela remota se o CD ({cnpj}) foi selecionado corretamente.\n\nSIM: Confirmado, pode continuar.\nNÃO: Parar execução.",
                    parent=self.root
                )
            finally:
                self.root.iconify()
                done.set()

        self.root.after(0, show_prompt)
        try:
            while not done.wait(0.05):
                if self.stop_event.is_set():
                    raise ForcedStopError(_STOP_REASON or "Execução interrompida.")
            return bool(result["confirmed"])
        finally:
            time.sleep(0.35)
            _EXPECTED_MOUSE_POS = _get_cursor_pos()
            _LAST_ROBOT_MOUSE_TIME = time.perf_counter()
            _PAUSED_FOR_DIALOG = False

    def _run_worker(self, selected: list[dict], cnpj: str, save_and_transmit: bool):
        all_records: list[dict] = []
        done_vehicles: list[dict] = []
        skipped_vehicles: list[dict] = []
        current_vehicle: Optional[dict] = None
        current_step_info: str = ""
        stop_headline: str = "Execução concluída com sucesso!"
        was_interrupted: bool = False
        cd_already_confirmed = False

        def on_progress(msg: str):
            nonlocal current_step_info
            current_step_info = msg
            self.root.after(0, self.append_log, msg)

        try:
            for idx, vehicle in enumerate(selected):
                _check_abort(self.stop_event)
                current_vehicle = vehicle
                current_step_info = "Iniciando preenchimento"
                msg = f"Iniciando veículo {vehicle['id']} — placa {vehicle['placa']} ({idx + 1}/{len(selected)})..."
                self.root.after(0, self.append_log, msg)
                skipped_reason = ""
                try:
                    def confirm_first(c, vid):
                        nonlocal cd_already_confirmed
                        if cd_already_confirmed or not self.confirm_cd_var.get():
                            return True
                        ans = self._confirm_cd_from_worker(c, vid)
                        if ans:
                            cd_already_confirmed = True
                        return ans

                    records = process_vehicle(
                        self.config,
                        vehicle,
                        cnpj,
                        progress_cb=on_progress,
                        stop_event=self.stop_event,
                        cd_confirm_cb=confirm_first,
                        save_and_transmit=save_and_transmit,
                    )
                    all_records.extend(records)
                    done_vehicles.append({
                        "vehicle": vehicle,
                        "status": "Salvo e Transmitido" if save_and_transmit else "Preenchido (sem transmitir)",
                    })
                    current_vehicle = None
                except SkipVehicle as exc:
                    skipped_reason = str(exc)
                    self.root.after(0, self.append_log, f"VEÍCULO PULADO {vehicle['id']} ({vehicle['placa']}): {skipped_reason}")
                    skip_record = {
                        "data_hora": datetime.now().isoformat(timespec="seconds"), "veiculo": vehicle["id"],
                        "placa": vehicle["placa"], "motorista": vehicle["motorista"], "municipio": "", "serie": DEFAULT_SERIES,
                        "lote": "", "qtd_notas": 0, "notas": "", "rota": norm_value(vehicle.get("rota", "")),
                        "status": "PULADO — CPF do motorista não confirmado",
                    }
                    append_report([skip_record])
                    all_records.append(skip_record)
                    skipped_vehicles.append({"vehicle": vehicle, "reason": skipped_reason})
                    current_vehicle = None

                # Se houver próximo veículo, reinicia o MDF-e
                if idx + 1 < len(selected):
                    _check_abort(self.stop_event)
                    pts = self.config.get("calibration", {}).get("points", {})
                    can_auto = (
                        self.auto_restart_var.get()
                        and "FECHAR_MDFE" in pts
                        and "ABRIR_MDFE" in pts
                    )
                    if can_auto:
                        try:
                            c_wait = float(self.wait_close_var.get().strip())
                            o_wait = float(self.wait_open_var.get().strip())
                        except ValueError:
                            c_wait, o_wait = 6.0, 9.0
                        self.root.after(0, self.append_log, f"Reiniciando MDF-e automaticamente para o próximo veículo ({idx + 2}/{len(selected)}) — aguardando fechar ({c_wait:.1f}s)...")
                        self.root.iconify()
                        _auto_sleep(1.0, self.stop_event)
                        click_at(self.config, "FECHAR_MDFE")
                        _auto_sleep(c_wait, self.stop_event)
                        self.root.after(0, self.append_log, f"Abrindo MDF-e pelo atalho — aguardando carregar ({o_wait:.1f}s)...")
                        x_op, y_op = get_point(self.config, "ABRIR_MDFE")
                        robot_double_click(x_op, y_op)
                        _auto_sleep(o_wait, self.stop_event)
                        self.root.after(0, self.append_log, "MDF-e reaberto com sucesso. Prosseguindo...")
                    else:
                        self._notice_closed_event.clear()
                        self.root.after(0, self._vehicle_done_prompt, vehicle["id"], idx + 1, len(selected), skipped_reason)
                        while not self._notice_closed_event.wait(0.05):
                            _check_abort(self.stop_event)
                        self.root.after(0, self.append_log, "Aguardando Ctrl+Alt+F9 após abrir o próximo MDF-e manualmente.")
                        while not self.stop_event.is_set():
                            hotkey = resume_or_stop_hotkey()
                            if hotkey == "resume":
                                break
                            if hotkey == "stop":
                                self._trigger_emergency_stop("Parada forçada: atalho Ctrl+Alt+F10 pressionado.")
                                break
                            time.sleep(0.05)
                        _check_abort(self.stop_event)

        except (ForcedStopError, InterruptedError) as exc:
            was_interrupted = True
            stop_headline = str(exc) or _STOP_REASON or "Execução interrompida pelo usuário."
            self.root.after(0, self.append_log, f"⏹ {stop_headline}")
        except Exception as exc:
            was_interrupted = True
            stop_headline = f"Erro durante a execução: {exc}"
            error = f"Falha: {exc}\n{traceback.format_exc()}"
            try:
                with LOG_PATH.open("a", encoding="utf-8") as f:
                    f.write(error + "\n")
            except Exception:
                pass
            self.root.after(0, self.append_log, f"Erro: {exc}")
            if _TEM_SUPERVISOR_IA:
                tb_str = traceback.format_exc()
                self.root.after(600, self._tratar_falha_com_supervisor_ia, str(exc), tb_str)
        finally:
            self.stop_event.set()
            report_text, remaining_ids = self._build_plates_summary(
                selected=selected,
                done_vehicles=done_vehicles,
                skipped_vehicles=skipped_vehicles,
                interrupted_vehicle=current_vehicle,
                interrupted_step=current_step_info,
                headline=stop_headline,
            )
            self.root.after(0, self._finish_and_show_report, report_text, remaining_ids, was_interrupted, stop_headline)

    def _build_plates_summary(
        self,
        selected: list[dict],
        done_vehicles: list[dict],
        skipped_vehicles: list[dict],
        interrupted_vehicle: Optional[dict],
        interrupted_step: str,
        headline: str,
    ) -> tuple[str, list[str]]:
        done_ids = {item["vehicle"]["id"] for item in done_vehicles}
        skipped_map = {item["vehicle"]["id"]: item["reason"] for item in skipped_vehicles}
        interrupted_id = interrupted_vehicle["id"] if interrupted_vehicle else None

        missing_entries: list[tuple[dict, str]] = []
        remaining_ids: list[str] = []
        pending_csv_records: list[dict] = []

        for v in selected:
            vid = v["id"]
            if vid in done_ids:
                continue
            remaining_ids.append(vid)
            if vid == interrupted_id:
                status_label = f"INTERROMPIDO EM ANDAMENTO (última etapa: {interrupted_step})"
            elif vid in skipped_map:
                status_label = f"PULADO / NÃO EMITIDO ({skipped_map[vid]})"
            else:
                status_label = "PENDENTE (Não iniciado)"
            missing_entries.append((v, status_label))
            if vid not in skipped_map:
                pending_csv_records.append({
                    "data_hora": datetime.now().isoformat(timespec="seconds"),
                    "veiculo": vid,
                    "placa": v["placa"],
                    "motorista": v["motorista"],
                    "municipio": "",
                    "serie": DEFAULT_SERIES,
                    "lote": "",
                    "qtd_notas": v.get("total_notas", 0),
                    "notas": "",
                    "rota": norm_value(v.get("rota", "")),
                    "status": status_label,
                })

        if pending_csv_records:
            try:
                append_report(pending_csv_records)
            except Exception:
                pass

        lines = [
            "======================================================================",
            "        RELATÓRIO DE EXECUÇÃO MDF-E — PLACAS FEITAS X FALTARAM",
            "======================================================================",
            f"Data/Hora: {datetime.now():%d/%m/%Y %H:%M:%S}",
            f"Status: {headline}",
            f"Total programado: {len(selected)} | Feitas: {len(done_vehicles)} | Faltaram: {len(missing_entries)}",
            "",
            f"✅ PLACAS FEITAS / CONCLUÍDAS ({len(done_vehicles)}):",
        ]
        if done_vehicles:
            for idx, item in enumerate(done_vehicles, 1):
                v = item["vehicle"]
                lines.append(
                    f"  {idx}. {v['id']} — Placa: {v['placa']} — Motorista: {v['motorista']} "
                    f"({v.get('total_notas', 0)} notas) [{item['status']}]"
                )
        else:
            lines.append("  (Nenhuma placa concluída nesta execução)")

        lines.append("")
        lines.append(f"⏳ PLACAS QUE FALTARAM ({len(missing_entries)}):")
        if missing_entries:
            for idx, (v, st) in enumerate(missing_entries, 1):
                lines.append(
                    f"  {idx}. {v['id']} — Placa: {v['placa']} — Motorista: {v['motorista']} "
                    f"({v.get('total_notas', 0)} notas) -> {st}"
                )
            lines.append("")
            lines.append("Para continuar apenas as que faltaram, use no campo 'Veículos a emitir':")
            lines.append("  " + ",".join(remaining_ids))
        else:
            lines.append("  (Nenhuma! Todas as placas programadas foram concluídas com sucesso!)")

        lines.append("======================================================================")
        report_text = "\n".join(lines)

        try:
            PLATES_SUMMARY_PATH.write_text(report_text, encoding="utf-8")
        except Exception:
            pass
        try:
            with LOG_PATH.open("a", encoding="utf-8") as f:
                f.write("\n" + report_text + "\n")
        except Exception:
            pass

        return report_text, remaining_ids

    def _finish_and_show_report(self, report_text: str, remaining_ids: list[str], was_interrupted: bool, headline: str):
        self.root.deiconify()
        self.root.lift()
        if remaining_ids:
            self.vehicle_list_var.set(",".join(remaining_ids))
            self.append_log(f"Campo 'Veículos a emitir' atualizado automaticamente com os restantes: {','.join(remaining_ids)}")
        else:
            self.append_log("Todas as placas foram concluídas!")

        dlg = tk.Toplevel(self.root)
        dlg.title("Relatório de Placas — Feitas x Faltaram")
        dlg.geometry("760x520")
        dlg.transient(self.root)
        dlg.grab_set()

        frame = ttk.Frame(dlg, padding=16)
        frame.pack(fill="both", expand=True)

        title_text = "⏹ Automação Parada Imediatamente" if was_interrupted else "✅ Automação Concluída"
        ttk.Label(frame, text=title_text, font=("Segoe UI", 13, "bold")).pack(anchor="w")
        ttk.Label(frame, text=headline, font=("Segoe UI", 9)).pack(anchor="w", pady=(2, 8))

        txt = tk.Text(frame, wrap="word", font=("Consolas", 10), height=18)
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", report_text)
        txt.configure(state="disabled")

        btn_bar = ttk.Frame(frame)
        btn_bar.pack(fill="x", pady=(10, 0))

        def copy_report():
            self.root.clipboard_clear()
            self.root.clipboard_append(report_text)
            messagebox.showinfo("Copiado", "Relatório copiado para a área de transferência!", parent=dlg)

        ttk.Button(btn_bar, text="Copiar Relatório", command=copy_report).pack(side="left", padx=(0, 8))
        ttk.Button(btn_bar, text="🤖 Pedir Ajuda à IA", command=self.abrir_chat_ajuda).pack(side="left", padx=(0, 8))
        if remaining_ids:
            ttk.Label(
                btn_bar,
                text=f"Restantes já preenchidos no painel: {', '.join(remaining_ids)}",
                font=("Segoe UI", 9, "bold"),
            ).pack(side="left", padx=8)
        ttk.Button(btn_bar, text="Fechar", command=dlg.destroy).pack(side="right")

    def _vehicle_done_prompt(self, vehicle_id: str, index: int, total: int, skipped_reason: str = ""):
        global _PAUSED_FOR_DIALOG, _EXPECTED_MOUSE_POS, _LAST_ROBOT_MOUSE_TIME
        _PAUSED_FOR_DIALOG = True
        try:
            self.root.deiconify()
            self.root.lift()
            msg = f"Veículo {vehicle_id} ({index}/{total}) finalizado.\nAbra manualmente o próximo MDF-e e depois pressione Ctrl+Alt+F9 para continuar."
            messagebox.showinfo("Próximo Veículo", msg, parent=self.root)
            self.root.iconify()
        finally:
            time.sleep(0.35)
            _EXPECTED_MOUSE_POS = _get_cursor_pos()
            _LAST_ROBOT_MOUSE_TIME = time.perf_counter()
            _PAUSED_FOR_DIALOG = False
            self._notice_closed_event.set()

    def request_stop(self, reason: str = "Parada forçada: botão Parar acionado pelo usuário."):
        self._trigger_emergency_stop(reason)

    def obter_logs_recentes(self, max_linhas: int = 50) -> str:
        linhas = []
        try:
            if hasattr(self, "log_text") and self.log_text.winfo_exists():
                conteudo = self.log_text.get("1.0", "end-1c").strip()
                if conteudo:
                    linhas = conteudo.splitlines()[-max_linhas:]
        except Exception:
            pass
        if not linhas and LOG_PATH.exists():
            try:
                linhas = LOG_PATH.read_text(encoding="utf-8", errors="replace").splitlines()[-max_linhas:]
            except Exception:
                pass
        return "\n".join(linhas)

    def abrir_chat_ajuda(self):
        if not _TEM_SUPERVISOR_IA:
            messagebox.showinfo("Supervisor IA", "Módulo ia_supervisor não disponível.", parent=self.root)
            return
        try:
            from ia_supervisor import JanelaChatAjudaIA, _obter_script_principal
            JanelaChatAjudaIA(self.root, arquivo_alvo=_obter_script_principal())
        except Exception as exc:
            messagebox.showerror("Erro ao abrir Chat IA", str(exc), parent=self.root)

    def abrir_supervisor_manual(self):
        if not _TEM_SUPERVISOR_IA:
            messagebox.showinfo("Supervisor IA", "Módulo ia_supervisor não disponível.", parent=self.root)
            return
        try:
            from ia_supervisor import JanelaSupervisorIA, _obter_script_principal
            logs = self.obter_logs_recentes()
            JanelaSupervisorIA(
                parent=self.root,
                erro_msg="Diagnóstico / Análise Sob Demanda Solicitada pelo Usuário",
                traceback_str="Nenhum erro ativo no momento. Análise preventiva solicitada.",
                logs_recentes=logs or "Sem logs recentes registrados.",
                arquivo_alvo=_obter_script_principal(),
            )
        except Exception as exc:
            messagebox.showerror("Erro ao abrir Supervisor IA", str(exc), parent=self.root)

    def _tratar_falha_com_supervisor_ia(self, erro_msg: str, tb_str: str):
        if not _TEM_SUPERVISOR_IA:
            return
        try:
            from ia_supervisor import abrir_supervisor_ia_se_solicitado
            logs = self.obter_logs_recentes()
            self.root.deiconify()
            self.root.lift()
            abrir_supervisor_ia_se_solicitado(
                parent=self.root,
                erro_msg=erro_msg,
                traceback_str=tb_str,
                logs_recentes=logs,
                perguntar_ao_usuario=True,
            )
        except Exception as exc:
            try:
                with LOG_PATH.open("a", encoding="utf-8") as f:
                    f.write(f"Falha ao acionar Supervisor IA: {exc}\n")
            except Exception:
                pass


def main():
    if os.name != "nt":
        print("Este programa deve ser executado no Windows.")
    root = tk.Tk()
    app = MDFeApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
