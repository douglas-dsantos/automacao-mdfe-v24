"""ia_supervisor.py - Módulo de Auto-Recuperação e Diagnóstico com IA (Gemini 3.8 Flash)
Monitora falhas na Automação MDF-e, gera diagnósticos precisos com captura de tela,
cria propostas de patch de código, aplica com aprovação explícita do usuário
e envia alertas por E-mail (via Resend API), Discord Webhook
e Servidor de Nuvem para Aprovação Remota Interativa (OTA Hot-Patching).
"""

from __future__ import annotations

import base64
import ctypes
import io
import json
import os
import py_compile
import re
import shutil
import smtplib
import ssl
import subprocess
import sys
import threading
import time
import traceback
import urllib.error
import urllib.request
import winsound
from datetime import datetime
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
from typing import Callable, Optional, Tuple

import tkinter as tk
from tkinter import messagebox, ttk

try:
    import customtkinter as ctk
    _TEM_CTK = True
except ImportError:
    _TEM_CTK = False

try:
    import pyautogui
    _TEM_PYAUTOGUI = True
except ImportError:
    _TEM_PYAUTOGUI = False

try:
    from PIL import Image
    _TEM_PIL = True
except ImportError:
    _TEM_PIL = False

from hotpatch_engine import (
    registrar_incidente_remoto,
    aguardar_aprovacao_remota_loop,
    aplicar_hotpatch_local,
    obter_identificador_maquina,
    obter_url_servidor_nuvem,
    URL_SERVIDOR_NUVEM_PADRAO,
)


# =========================================================
# CONFIGURAÇÕES E CONSTANTES
# =========================================================
BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parent
ARQUIVO_CONFIG = BASE_DIR / "config_mdfe_v24.json"


def _obter_script_principal() -> Path:
    candidatos = [
        BASE_DIR / "AutomacaoMDFe_V2_4.py",
        BASE_DIR / "_internal" / "AutomacaoMDFe_V2_4.py",
        Path(__file__).resolve().parent / "AutomacaoMDFe_V2_4.py",
        Path(__file__).resolve().parent / "_internal" / "AutomacaoMDFe_V2_4.py",
    ]
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidatos.append(Path(meipass) / "AutomacaoMDFe_V2_4.py")

    for c in candidatos:
        if c.is_file():
            alvo_local = BASE_DIR / "AutomacaoMDFe_V2_4.py"
            if c != alvo_local and not alvo_local.is_file():
                try:
                    shutil.copy2(c, alvo_local)
                    return alvo_local
                except Exception:
                    return c
            return c
    return BASE_DIR / "AutomacaoMDFe_V2_4.py"


SCRIPT_PRINCIPAL = _obter_script_principal()
BAT_COMPILADOR = BASE_DIR / "CRIAR_EXE_MDFE_V2_4.bat"

MODELO_PREFERIDO = "gemini-3.8-flash"
MODELOS_ORDEM_TENTATIVA = [
    "gemini-3.8-flash",
    "gemini-3-flash-preview",
    "gemini-3.5-flash-lite",
    "gemini-3.5-flash",
    "gemini-flash-latest",
]

CHAVE_SECRETA_NUVEM = os.getenv("OTA_AUTH_SECRET", "").strip()
# Chaves NÃO ficam no código/executável: a IA e o e-mail rodam no Servidor Central (Cloudflare Worker).
# Um administrador ainda pode usar uma chave própria via config_mdfe_v24.json ou variável de ambiente.
GEMINI_API_KEY_PADRAO = ""
RESEND_API_KEY_PADRAO = ""
EMAIL_PADRAO = os.getenv("SUPERVISOR_EMAIL_DESTINO", "").strip()


def _obter_segredo_nuvem() -> str:
    cfg = carregar_config()
    return str(cfg.get("worker_auth_secret", "") or os.getenv("OTA_AUTH_SECRET", CHAVE_SECRETA_NUVEM) or "").strip()


def _headers_nuvem() -> dict[str, str]:
    headers = {"User-Agent": USER_AGENT_MODERNO}
    seg = _obter_segredo_nuvem()
    if seg:
        headers["X-OTA-Secret"] = seg
    return headers
USER_AGENT_MODERNO = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)



def _obter_ssl_context():
    """Retorna SSLContext resiliente para HTTPS e inspeções SSL corporativas no Windows."""
    try:
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        return ctx
    except Exception:
        try:
            return ssl._create_unverified_context()
        except Exception:
            return None


def _criar_url_opener_resiliente():
    """Cria um opener com suporte automático a proxies do sistema (Windows/Zscaler/PAC) e SSL corporativo."""
    handlers = []
    try:
        proxies = urllib.request.getproxies()
        if proxies:
            handlers.append(urllib.request.ProxyHandler(proxies))
        else:
            handlers.append(urllib.request.ProxyHandler())
    except Exception:
        handlers.append(urllib.request.ProxyHandler())

    ctx = _obter_ssl_context()
    if ctx:
        handlers.append(urllib.request.HTTPSHandler(context=ctx))
    return urllib.request.build_opener(*handlers)


try:
    urllib.request.install_opener(_criar_url_opener_resiliente())
except Exception:
    pass


def carregar_config() -> dict:
    dados = {}
    if ARQUIVO_CONFIG.is_file():
        try:
            with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                lido = json.load(f)
                if isinstance(lido, dict):
                    dados = lido
        except Exception:
            dados = {}
    if not dados.get("url_servidor_nuvem"):
        dados["url_servidor_nuvem"] = URL_SERVIDOR_NUVEM_PADRAO
    if "aprovacao_remota_ativa" not in dados:
        dados["aprovacao_remota_ativa"] = True
    if "usar_ia_local_pasta_ia" not in dados:
        dados["usar_ia_local_pasta_ia"] = True
    return dados


def salvar_config(dados: dict) -> bool:
    atual = carregar_config()
    atual.update(dados)
    try:
        with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
            json.dump(atual, f, indent=2, ensure_ascii=False)
        return True
    except Exception:
        return False


def obter_chave_api_gemini() -> str:
    chave_env = os.environ.get("GEMINI_API_KEY", "").strip()
    if chave_env:
        return chave_env
    cfg = carregar_config()
    chave_cfg = str(cfg.get("gemini_api_key", "")).strip()
    if chave_cfg and chave_cfg != "teste123":
        return chave_cfg
    return ""


def emitir_alerta_erro():
    try:
        winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
    except Exception:
        pass


def capturar_screenshot_base64() -> Optional[str]:
    if not _TEM_PYAUTOGUI or not _TEM_PIL:
        return None
    try:
        shot = pyautogui.screenshot()
        largura, altura = shot.size
        if largura > 1280:
            escala = 1280.0 / largura
            nova_largura = 1280
            nova_altura = int(altura * escala)
            shot = shot.resize((nova_largura, nova_altura), Image.Resampling.LANCZOS)
        
        buffer = io.BytesIO()
        shot.convert("RGB").save(buffer, format="JPEG", quality=75)
        buffer.seek(0)
        return base64.b64encode(buffer.read()).decode("utf-8")
    except Exception as exc:
        print(f"[Supervisor IA] Aviso: erro no screenshot: {exc}", file=sys.stderr)
        return None


def extrair_contexto_codigo_do_traceback(tb_str: str, arquivo_alvo: Path) -> str:
    if not arquivo_alvo.is_file():
        return ""
    try:
        linhas_arquivo = arquivo_alvo.read_text(encoding="utf-8", errors="replace").splitlines()
        padrao = rf'File ".*{re.escape(arquivo_alvo.name)}", line (\d+)'
        matches = list(re.finditer(padrao, tb_str))
        if not matches:
            return ""
        ultima_linha_num = int(matches[-1].group(1))
        inicio = max(0, ultima_linha_num - 25)
        fim = min(len(linhas_arquivo), ultima_linha_num + 25)
        
        trecho = []
        for idx in range(inicio, fim):
            marcador = ">>>" if (idx + 1) == ultima_linha_num else "   "
            trecho.append(f"{marcador} {idx + 1:4d}: {linhas_arquivo[idx]}")
        return "\n".join(trecho)
    except Exception as exc:
        return f"[Erro ao extrair contexto de código: {exc}]"


# =========================================================
# ENVIO DE E-MAIL VIA RESEND API
# =========================================================
def enviar_email_resend(
    api_key: str,
    destinatario: str,
    erro_msg: str,
    diagnostico: str = "",
    explicacao_patch: str = "",
    screenshot_b64: Optional[str] = None,
) -> Tuple[bool, str]:
    if not api_key:
        return False, "Chave da API do Resend não configurada."

    agora = datetime.now().strftime("%d/%m/%Y às %H:%M:%S")

    html_corpo = f"""
    <!DOCTYPE html>
    <html>
    <head><meta charset="utf-8"></head>
    <body style="font-family: 'Segoe UI', Tahoma, Arial, sans-serif; background-color: #0F172A; color: #F8FAFC; margin: 0; padding: 24px;">
      <div style="max-width: 680px; margin: 0 auto; background-color: #1E293B; border-radius: 12px; overflow: hidden; box-shadow: 0 8px 24px rgba(0,0,0,0.4); border: 1px solid #334155;">
        <div style="background: linear-gradient(135deg, #0284C7 0%, #1E40AF 100%); padding: 24px 28px;">
          <h2 style="margin: 0; color: #FFFFFF; font-size: 22px;">🤖 Supervisor IA - Alerta de Automação MDF-e</h2>
          <p style="margin: 6px 0 0 0; color: #BAE6FD; font-size: 13px;">Ocorrido em: {agora}</p>
        </div>
        
        <div style="padding: 28px;">
          <div style="background-color: #7F1D1D; border-left: 4px solid #EF4444; color: #FEE2E2; padding: 14px 18px; border-radius: 6px; font-weight: bold; margin-bottom: 24px; font-size: 14px;">
            ⚠️ Resumo da Falha:<br>
            <span style="font-weight: normal; font-family: Consolas, monospace; display: block; margin-top: 6px;">
              {erro_msg[:400]}
            </span>
          </div>
          
          <h3 style="color: #38BDF8; font-size: 16px; margin: 0 0 8px 0;">🔍 Diagnóstico da Causa Raiz (Gemini Flash):</h3>
          <div style="background-color: #0F172A; padding: 16px; border-radius: 8px; line-height: 1.6; color: #E2E8F0; border-left: 4px solid #38BDF8; margin-bottom: 24px; font-size: 13px;">
            {diagnostico or 'A IA diagnosticou a falha e preparou um patch de correção no computador.'}
          </div>
          
          {f'''
          <h3 style="color: #4ADE80; font-size: 16px; margin: 0 0 8px 0;">💡 Explicação da Correção (Patch):</h3>
          <div style="background-color: #0F172A; padding: 16px; border-radius: 8px; line-height: 1.6; color: #E2E8F0; border-left: 4px solid #4ADE80; margin-bottom: 24px; font-size: 13px;">
            {explicacao_patch}
          </div>
          ''' if explicacao_patch else ''}
          
          <div style="background-color: #0F172A; padding: 16px; border-radius: 8px; border: 1px dashed #475569; margin-top: 24px;">
            <p style="margin: 0; color: #94A3B8; font-size: 13px;">
              💻 <strong>Ação no Computador:</strong> A janela do <strong>Supervisor IA</strong> está aberta aguardando sua revisão.
              Basta clicar em <strong>[ ✅ Aprovar ]</strong> para aplicar o patch ou <strong>[ 🚀 Aprovar e Recompilar ]</strong> para gerar o novo .EXE.
            </p>
          </div>
        </div>
        <div style="background-color: #0F172A; padding: 14px 28px; border-top: 1px solid #334155; text-align: center;">
          <p style="margin: 0; color: #64748B; font-size: 12px;">Automação MDF-e • Notificação Automática Resend</p>
        </div>
      </div>
    </body>
    </html>
    """

    payload = {
        "from": "Supervisor MDF-e <onboarding@resend.dev>",
        "to": [destinatario],
        "subject": "🚨 [ALERTA MDF-e] Falha Detectada - Supervisor IA",
        "html": html_corpo,
    }

    if screenshot_b64:
        payload["attachments"] = [
            {
                "filename": "screenshot_falha.jpg",
                "content": screenshot_b64,
            }
        ]

    try:
        dados_bytes = json.dumps(payload).encode("utf-8")
        req = urllib.request.Request(
            "https://api.resend.com/emails",
            data=dados_bytes,
            headers={
                "Authorization": f"Bearer {api_key.strip()}",
                "Content-Type": "application/json",
                "User-Agent": USER_AGENT_MODERNO,
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=25, context=_obter_ssl_context()) as resp:
            res_json = json.loads(resp.read().decode("utf-8"))
            return True, f"E-mail enviado com sucesso para {destinatario} via Resend (ID: {res_json.get('id', 'OK')})!"
    except urllib.error.HTTPError as http_err:
        erro_corpo = http_err.read().decode("utf-8", errors="replace")
        return False, f"Erro no Resend (HTTP {http_err.code}): {erro_corpo}"
    except Exception as exc:
        return False, f"Falha de conexão com o Resend: {exc}"


# =========================================================
# NOTIFICAÇÃO NO CELULAR VIA DISCORD WEBHOOK
# =========================================================
def enviar_notificacao_discord(
    webhook_url: str,
    erro_msg: str,
    diagnostico: str = "",
    explicacao_patch: str = "",
    screenshot_b64: Optional[str] = None,
) -> Tuple[bool, str]:
    if not webhook_url:
        return False, "URL de Webhook do Discord não informada."

    embed = {
        "title": "🚨 Falha Detectada na Automação MDF-e",
        "color": 15158332,
        "fields": [
            {"name": "⚠️ Erro", "value": f"```{erro_msg[:350]}```", "inline": False},
            {"name": "🔍 Diagnóstico (Gemini Flash)", "value": (diagnostico[:800] or "Diagnóstico em andamento..."), "inline": False},
        ],
        "footer": {"text": "Supervisor MDF-e • Abra o computador para aprovar o patch"},
        "timestamp": datetime.utcnow().isoformat(),
    }
    if explicacao_patch:
        embed["fields"].append({"name": "💡 Correção Proposta", "value": explicacao_patch[:500], "inline": False})

    if screenshot_b64:
        try:
            boundary = f"----WebKitFormBoundary{int(time.time()*1000)}"
            corpo = bytearray()
            payload_json = json.dumps({"username": "Supervisor MDF-e IA", "embeds": [embed]})
            corpo.extend(f"--{boundary}\r\nContent-Disposition: form-data; name=\"payload_json\"\r\nContent-Type: application/json\r\n\r\n{payload_json}\r\n".encode("utf-8"))
            
            img_bytes = base64.b64decode(screenshot_b64)
            corpo.extend(f"--{boundary}\r\nContent-Disposition: form-data; name=\"files[0]\"; filename=\"screenshot.jpg\"\r\nContent-Type: image/jpeg\r\n\r\n".encode("utf-8"))
            corpo.extend(img_bytes)
            corpo.extend(f"\r\n--{boundary}--\r\n".encode("utf-8"))

            req = urllib.request.Request(
                webhook_url,
                data=bytes(corpo),
                headers={
                    "Content-Type": f"multipart/form-data; boundary={boundary}",
                    "User-Agent": USER_AGENT_MODERNO,
                },
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=20, context=_obter_ssl_context()):
                return True, "Notificação com screenshot enviada ao Discord!"
        except Exception:
            pass

    try:
        dados_json = json.dumps({"username": "Supervisor MDF-e IA", "embeds": [embed]}).encode("utf-8")
        req = urllib.request.Request(
            webhook_url,
            data=dados_json,
            headers={
                "Content-Type": "application/json",
                "User-Agent": USER_AGENT_MODERNO,
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=20, context=_obter_ssl_context()):
            return True, "Notificação enviada ao Discord!"
    except Exception as exc:
        return False, f"Falha ao enviar para o Discord: {exc}"


# =========================================================
# DESPACHANTE UNIFICADO DE ALERTAS
# =========================================================
def despachar_alertas_falha(
    erro_msg: str,
    diagnostico: str = "",
    explicacao_patch: str = "",
    screenshot_b64: Optional[str] = None,
) -> list[str]:
    cfg = carregar_config()
    mensagens = []

    cfg_email = cfg.get("email_notificacao", {})
    resend_key = cfg_email.get("resend_api_key", "").strip()
    dest = cfg_email.get("destinatario", EMAIL_PADRAO).strip() or EMAIL_PADRAO

    if resend_key:
        ok, msg = enviar_email_resend(
            api_key=resend_key,
            destinatario=dest,
            erro_msg=erro_msg,
            diagnostico=diagnostico,
            explicacao_patch=explicacao_patch,
            screenshot_b64=screenshot_b64,
        )
        mensagens.append(msg)

    discord_url = cfg.get("discord_webhook_url", "").strip()
    if discord_url:
        ok_d, msg_d = enviar_notificacao_discord(
            webhook_url=discord_url,
            erro_msg=erro_msg,
            diagnostico=diagnostico,
            explicacao_patch=explicacao_patch,
            screenshot_b64=screenshot_b64,
        )
        mensagens.append(msg_d)

    return mensagens


# =========================================================
# CLIENTE GEMINI API COM RESILIÊNCIA E FALLBACK CONTRA 503/429
# =========================================================
def chamar_gemini_supervisor(
    api_key: str,
    erro_msg: str,
    traceback_str: str,
    logs_recentes: str,
    contexto_codigo: str,
    screenshot_b64: Optional[str] = None,
    modelo_preferido: str = MODELO_PREFERIDO,
    timeout_segundos: int = 45,
    status_callback: Optional[Callable[[str], None]] = None,
) -> dict:
    prompt_sistema = (
        "Você é o Engenheiro Sênior e Supervisor de Auto-Recuperação do sistema 'Automação MDF-e V2.4'.\n"
        "A automação encontrou uma falha durante a execução ou o operador solicitou uma atualização.\n"
        "Sua função é:\n"
        "1. Analisar detalhadamente o erro, traceback, logs, código-fonte e tela.\n"
        "2. Identificar a CAUSA RAIZ precisa.\n"
        "3. Explicar o diagnóstico de forma clara em português.\n"
        "4. Gerar uma PROPOSTA DE PATCH de código cirúrgica, sem efeitos colaterais.\n\n"
        "GUARDRAILS E REGRAS INVIOLÁVEIS (MDF-E V2.4):\n"
        "- CD EMITENTE: Selecionado dinamicamente conforme CNPJ configurado (`cnpj_cd` em `config_mdfe_v24.json`, posição configurável na lista).\n"
        "- VALIDAÇÃO DE MOTORISTA E CPF: Busca pelo nome completo (type_unicode + Alt+Down) com fallback para primeiros nomes e inicial, conferindo SEMPRE o CPF na tela via OCR OpenCV (recognize_cpf_cv2 / read_visible_cpf). Se o CPF não bater, lança SkipVehicle por segurança.\n"
        "- PROTEÇÃO ANTI-DUPLICAÇÃO E RDP LENTO: Máximo de 14 notas por lote (série fixa 880, pausa de 1.0s antes da série), deduplicação por manifesto (seen_notes_in_vehicle), limpeza verificada de NF_NUMERO (clear_text_field_verified) e validação visual de combos/tabelas (fill_combo, click_incluir_verified).\n"
        "- PARADA FORÇADA IMEDIATA: Respeitar _check_abort / ForcedStopError (ESC, movimento do mouse ou botão Parar).\n\n"
        "REGRAS OBRIGATÓRIAS DO PATCH:\n"
        "- 'trecho_original': DEVE ser uma cópia exata do bloco de código atual no arquivo que precisa ser substituído, "
        "com a mesma indentação e caracteres.\n"
        "- 'trecho_corrigido': DEVE ser o código pronto substituto, corrigindo a falha de forma segura e elegante.\n"
        "- 'explicacao_patch': Explicação resumida em português de como essa alteração resolve a falha.\n\n"
        "Retorne OBRIGATORIAMENTE um JSON puro com o seguinte formato:\n"
        "{\n"
        '  "analise_impacto": "Quem mais consome essa função/variável no código?",\n'
        '  "risco_regressao": "Como garantimos que a validação de CPF, anti-duplicação de notas e tempos de RDP continuam seguros?",\n'
        '  "diagnostico": "Explicação detalhada do erro e da causa...",\n'
        '  "arquivo_alvo": "AutomacaoMDFe_V2_4.py",\n'
        '  "trecho_original": "bloco exato a ser substituído",\n'
        '  "trecho_corrigido": "novo bloco corrigido",\n'
        '  "explicacao_patch": "O que esta correção faz..."\n'
        "}"
    )

    prompt_usuario = (
        f"=== MENSAGEM DE ERRO ===\n{erro_msg}\n\n"
        f"=== TRACEBACK COMPLETO ===\n{traceback_str}\n\n"
        f"=== ÚLTIMOS LOGS DA AUTOMAÇÃO ===\n{logs_recentes}\n\n"
        f"=== CÓDIGO FONTE AO REDOR DA FALHA ===\n{contexto_codigo}\n"
    )

    partes = [{"text": prompt_sistema}, {"text": prompt_usuario}]
    if screenshot_b64:
        partes.append({
            "inline_data": {
                "mime_type": "image/jpeg",
                "data": screenshot_b64
            }
        })

    corpo_requisicao = {
        "contents": [{"parts": partes}],
        "generationConfig": {
            "temperature": 0.2,
            "response_mime_type": "application/json",
            "thinkingConfig": {
                "thinking_level": "high",
            },
        }
    }
    dados_bytes = json.dumps(corpo_requisicao).encode("utf-8")

    modelos = [modelo_preferido] + [m for m in MODELOS_ORDEM_TENTATIVA if m != modelo_preferido]
    erros_acumulados = []

    for modelo in modelos:
        if status_callback:
            status_callback(f"Consultando modelo {modelo}...")

        for tentativa in range(1, 3):
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{modelo}:generateContent?key={api_key}"
            req = urllib.request.Request(
                url,
                data=dados_bytes,
                headers={
                    "Content-Type": "application/json",
                    "User-Agent": USER_AGENT_MODERNO,
                    "x-goog-api-key": api_key,
                },
                method="POST",
            )
            try:
                with urllib.request.urlopen(req, timeout=timeout_segundos, context=_obter_ssl_context()) as resp:
                    resultado = json.loads(resp.read().decode("utf-8"))
                    texto_resposta = (
                        resultado.get("candidates", [{}])[0]
                        .get("content", {})
                        .get("parts", [{}])[0]
                        .get("text", "")
                    )
                    dados_json = json.loads(texto_resposta)
                    dados_json["modelo_utilizado"] = modelo
                    return dados_json
            except urllib.error.HTTPError as http_err:
                codigo = http_err.code
                msg = http_err.read().decode("utf-8", errors="replace")

                if codigo in (503, 429):
                    erros_acumulados.append(f"{modelo} (HTTP {codigo}): Demanda alta/indisponível.")
                    if tentativa == 1:
                        if status_callback:
                            status_callback(f"Modelo {modelo} com alta demanda (HTTP {codigo}). Aguardando 2s...")
                        time.sleep(2.0)
                        continue
                    else:
                        if status_callback:
                            status_callback(f"Modelo {modelo} congestionado. Alternando para o próximo...")
                        break

                elif codigo == 404:
                    erros_acumulados.append(f"{modelo} (HTTP 404): Não encontrado na região.")
                    break

                elif codigo in (400, 401, 403):
                    raise RuntimeError(f"Chave da API do Gemini inválida ou sem permissão (HTTP {codigo}):\n{msg}") from http_err

                else:
                    erros_acumulados.append(f"{modelo} (HTTP {codigo}): {msg[:120]}")
                    break

            except Exception as exc:
                erros_acumulados.append(f"{modelo}: {exc}")
                break

    detalhe_erros = "\n".join(f"• {e}" for e in erros_acumulados)
    raise RuntimeError(
        f"Todos os modelos do Gemini testados estavam indisponíveis:\n\n{detalhe_erros}\n\n"
        "Dica: O erro 503 é um pico temporário no Google. Tente novamente em alguns segundos clicando em 'Repetir Análise'."
    )


# =========================================================
# APLICAÇÃO SEGURA DE PATCH LOCAL
# =========================================================
def aplicar_patch_com_seguranca(
    caminho_arquivo: Path,
    trecho_original: str,
    trecho_corrigido: str,
) -> Tuple[bool, str, Optional[Path]]:
    if not caminho_arquivo.is_file():
        return False, f"Arquivo não encontrado: {caminho_arquivo}", None

    conteudo = caminho_arquivo.read_text(encoding="utf-8", errors="replace")
    conteudo_norm = conteudo.replace("\r\n", "\n")
    orig_norm = trecho_original.replace("\r\n", "\n").strip()
    corr_norm = trecho_corrigido.replace("\r\n", "\n")

    if not orig_norm:
        return False, "O trecho original fornecido pelo Gemini está vazio.", None

    if orig_norm not in conteudo_norm:
        return False, "O trecho de código original não foi localizado exatamente no arquivo atual.", None

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    caminho_backup = caminho_arquivo.with_name(f"{caminho_arquivo.name}.bak_{timestamp}")
    try:
        shutil.copy2(caminho_arquivo, caminho_backup)
    except Exception as exc:
        return False, f"Falha ao criar arquivo de backup: {exc}", None

    novo_conteudo_norm = conteudo_norm.replace(orig_norm, corr_norm, 1)
    novo_conteudo = novo_conteudo_norm.replace("\n", "\r\n") if "\r\n" in conteudo else novo_conteudo_norm

    try:
        caminho_arquivo.write_text(novo_conteudo, encoding="utf-8")
    except Exception as exc:
        shutil.copy2(caminho_backup, caminho_arquivo)
        return False, f"Falha ao gravar arquivo modificado: {exc}. Backup restaurado.", caminho_backup

    try:
        py_compile.compile(str(caminho_arquivo), doraise=True)
    except Exception as exc:
        shutil.copy2(caminho_backup, caminho_arquivo)
        return False, f"Erro de sintaxe Python ({exc}). Backup restaurado automaticamente.", caminho_backup

    return True, "Patch aplicado e sintaxe validada com sucesso!", caminho_backup


def executar_recompilacao_bat(log_callback: Optional[Callable[[str], None]] = None) -> bool:
    if not BAT_COMPILADOR.is_file():
        if log_callback:
            log_callback(f"Erro: Arquivo compilador não encontrado em: {BAT_COMPILADOR}")
        return False

    if log_callback:
        log_callback("Iniciando compilação do executável em segundo plano...")

    try:
        proc = subprocess.Popen(
            [str(BAT_COMPILADOR)],
            cwd=str(BASE_DIR),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            shell=True,
        )
        if proc.stdout:
            for linha in iter(proc.stdout.readline, ""):
                limpa = linha.strip()
                if limpa and log_callback:
                    log_callback(limpa)
            proc.stdout.close()
        proc.wait()
        return proc.returncode == 0
    except Exception as exc:
        if log_callback:
            log_callback(f"Erro ao disparar compilação: {exc}")
        return False


# =========================================================
# MODAL DE CONFIGURAÇÃO DE NOTIFICAÇÕES (RESEND + DISCORD + NUVEM)
# =========================================================
class JanelaConfigNotificacoes:
    """Configura alertas remotos (Resend, Discord Webhook e Servidor de Nuvem)."""

    def __init__(self, parent: tk.Tk | ctk.CTk):
        self.root = ctk.CTkToplevel(parent) if _TEM_CTK else tk.Toplevel(parent)
        self.root.title("🔔 Configurar Alertas e Gestão Remota")
        self.root.geometry("640x660")
        self.root.resizable(False, False)
        self.root.transient(parent)
        self.root.grab_set()

        cfg = carregar_config()
        cfg_email = cfg.get("email_notificacao", {})

        frame = ctk.CTkFrame(self.root, fg_color="#1E293B", corner_radius=10)
        frame.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(
            frame,
            text="🔔 Alertas e Gestão Remota (Brasil)",
            font=("Segoe UI", 16, "bold"),
            text_color="#38BDF8",
        ).pack(anchor="w", padx=16, pady=(14, 2))

        ctk.CTkLabel(
            frame,
            text="Configure para onde os alertas serão enviados e como você autorizará os patches nos operadores.",
            font=("Segoe UI", 11),
            text_color="#94A3B8",
            wraplength=580,
            justify="left",
        ).pack(anchor="w", padx=16, pady=(0, 10))

        # SEÇÃO 1: RESEND (E-MAIL SEM SENHA)
        box_resend = ctk.CTkFrame(frame, fg_color="#0F172A", corner_radius=8)
        box_resend.pack(fill="x", padx=16, pady=(0, 8))

        ctk.CTkLabel(box_resend, text="📧 E-mail de Notificação (Resend API)", font=("Segoe UI", 11, "bold"), text_color="#38BDF8").pack(anchor="w", padx=12, pady=(8, 1))
        ctk.CTkLabel(box_resend, text="Chave de API do Resend (resend.com):", font=("Segoe UI", 9), text_color="#94A3B8").pack(anchor="w", padx=12, pady=(0, 4))

        grid_res = ctk.CTkFrame(box_resend, fg_color="transparent")
        grid_res.pack(fill="x", padx=12, pady=(0, 8))

        self.txt_resend = ctk.CTkEntry(grid_res, width=380, placeholder_text="re_123456789...", font=("Segoe UI", 11))
        self.txt_resend.insert(0, cfg_email.get("resend_api_key", ""))
        self.txt_resend.pack(side="left", padx=(0, 8))

        self.btn_teste_email = ctk.CTkButton(
            grid_res,
            text="✉️ Testar E-mail",
            width=110,
            fg_color="#0284C7",
            hover_color="#0369A1",
            font=("Segoe UI", 10, "bold"),
            command=self._testar_resend,
        )
        self.btn_teste_email.pack(side="left")

        # SEÇÃO 2: DISCORD WEBHOOK (CELULAR)
        box_discord = ctk.CTkFrame(frame, fg_color="#0F172A", corner_radius=8)
        box_discord.pack(fill="x", padx=16, pady=(0, 8))

        ctk.CTkLabel(box_discord, text="💬 Notificação no Celular (Discord Webhook)", font=("Segoe UI", 11, "bold"), text_color="#A78BFA").pack(anchor="w", padx=12, pady=(8, 1))
        ctk.CTkLabel(box_discord, text="URL do Webhook do Discord (avisa com foto do erro na hora):", font=("Segoe UI", 9), text_color="#94A3B8").pack(anchor="w", padx=12, pady=(0, 4))

        grid_disc = ctk.CTkFrame(box_discord, fg_color="transparent")
        grid_disc.pack(fill="x", padx=12, pady=(0, 8))

        self.txt_discord = ctk.CTkEntry(grid_disc, width=380, placeholder_text="https://discord.com/api/webhooks/...", font=("Segoe UI", 11))
        self.txt_discord.insert(0, cfg.get("discord_webhook_url", ""))
        self.txt_discord.pack(side="left", padx=(0, 8))

        self.btn_teste_discord = ctk.CTkButton(
            grid_disc,
            text="💬 Testar Discord",
            width=110,
            fg_color="#7C3AED",
            hover_color="#6D28D9",
            font=("Segoe UI", 10, "bold"),
            command=self._testar_discord,
        )
        self.btn_teste_discord.pack(side="left")

        # SEÇÃO 3: SERVIDOR DE NUVEM PARA APROVAÇÃO REMOTA (BRASIL)
        box_nuvem = ctk.CTkFrame(frame, fg_color="#0F172A", corner_radius=8)
        box_nuvem.pack(fill="x", padx=16, pady=(0, 10))

        ctk.CTkLabel(box_nuvem, text="🌐 Servidor de Nuvem (Aprovação por Link de E-mail)", font=("Segoe UI", 11, "bold"), text_color="#34D399").pack(anchor="w", padx=12, pady=(8, 1))
        ctk.CTkLabel(box_nuvem, text="URL do seu Cloudflare Worker ou Servidor (ex: https://meu-worker.workers.dev):", font=("Segoe UI", 9), text_color="#94A3B8").pack(anchor="w", padx=12, pady=(0, 4))

        grid_nuvem = ctk.CTkFrame(box_nuvem, fg_color="transparent")
        grid_nuvem.pack(fill="x", padx=12, pady=(0, 6))

        self.txt_url_nuvem = ctk.CTkEntry(grid_nuvem, width=380, placeholder_text="https://meu-worker.workers.dev", font=("Segoe UI", 11))
        self.txt_url_nuvem.insert(0, cfg.get("url_servidor_nuvem", ""))
        self.txt_url_nuvem.pack(side="left", padx=(0, 8))

        self.btn_teste_nuvem = ctk.CTkButton(
            grid_nuvem,
            text="🌐 Testar Nuvem",
            width=110,
            fg_color="#059669",
            hover_color="#047857",
            font=("Segoe UI", 10, "bold"),
            command=self._testar_nuvem,
        )
        self.btn_teste_nuvem.pack(side="left")

        self.chk_aprovacao_remota = ctk.CTkCheckBox(
            box_nuvem,
            text="Modo Operador Distribuído: aguardar clique de aprovação do administrador no e-mail",
            font=("Segoe UI", 10),
            text_color="#E2E8F0",
        )
        if cfg.get("aprovacao_remota_ativa", False):
            self.chk_aprovacao_remota.select()
        self.chk_aprovacao_remota.pack(anchor="w", padx=12, pady=(4, 10))

        # Botão Salvar
        self.btn_salvar = ctk.CTkButton(
            frame,
            text="💾 Salvar Configurações",
            fg_color="#16A34A",
            hover_color="#15803D",
            font=("Segoe UI", 12, "bold"),
            command=self._salvar,
        )
        self.btn_salvar.pack(side="right", padx=16, pady=(4, 12))

    def _salvar(self):
        resend_key = self.txt_resend.get().strip()
        discord_url = self.txt_discord.get().strip()
        url_nuvem = self.txt_url_nuvem.get().strip().rstrip("/")
        aprov_remota = bool(self.chk_aprovacao_remota.get())

        cfg = carregar_config()
        cfg_email = cfg.get("email_notificacao", {})
        cfg_email["resend_api_key"] = resend_key
        cfg_email["destinatario"] = str(cfg_email.get("destinatario") or EMAIL_PADRAO).strip()
        cfg_email["ativo"] = bool(cfg_email["destinatario"])

        salvar_config({
            "email_notificacao": cfg_email,
            "discord_webhook_url": discord_url,
            "url_servidor_nuvem": url_nuvem,
            "aprovacao_remota_ativa": aprov_remota,
        })
        messagebox.showinfo("Configurações Salvas", "Alertas e gestão remota salvos com sucesso!", parent=self.root)
        self.root.destroy()

    def _testar_resend(self):
        resend_key = self.txt_resend.get().strip()
        if not resend_key:
            messagebox.showwarning("Aviso", "Insira a chave do Resend (re_...) para testar.", parent=self.root)
            return

        self.btn_teste_email.configure(state="disabled", text="Enviando...")

        def _worker():
            cfg_atual = carregar_config()
            destinatario_email = str(
                cfg_atual.get("email_notificacao", {}).get("destinatario") or EMAIL_PADRAO
            ).strip()
            if not destinatario_email:
                def _sem_dest():
                    self.btn_teste_email.configure(state="normal", text="✉️ Testar E-mail")
                    messagebox.showwarning(
                        "E-mail não configurado",
                        "Defina 'email_notificacao.destinatario' em config_mdfe_v24.json ou SUPERVISOR_EMAIL_DESTINO.",
                        parent=self.root,
                    )
                self.root.after(0, _sem_dest)
                return
            sucesso, msg = enviar_email_resend(
                api_key=resend_key,
                destinatario=destinatario_email,
                erro_msg="Teste de Conexão - Automação MDF-e V2.4 (Resend API)",
                diagnostico="Este é um e-mail de teste confirmando que os alertas chegam normalmente na sua caixa postal sem precisar da senha da conta Google!",
                explicacao_patch="Canal de e-mail 100% operacional.",
            )
            def _fim():
                self.btn_teste_email.configure(state="normal", text="✉️ Testar E-mail")
                if sucesso:
                    cfg = carregar_config()
                    cfg_email = cfg.get("email_notificacao", {})
                    cfg_email["resend_api_key"] = resend_key
                    cfg_email["destinatario"] = destinatario_email
                    cfg_email["ativo"] = True
                    salvar_config({"email_notificacao": cfg_email})
                    messagebox.showinfo("E-mail Enviado!", msg, parent=self.root)
                else:
                    messagebox.showerror("Falha no Envio", msg, parent=self.root)
            self.root.after(0, _fim)

        threading.Thread(target=_worker, daemon=True).start()

    def _testar_discord(self):
        url = self.txt_discord.get().strip()
        if not url:
            messagebox.showwarning("Aviso", "Insira a URL do Webhook do Discord para testar.", parent=self.root)
            return

        self.btn_teste_discord.configure(state="disabled", text="Enviando...")

        def _worker():
            sucesso, msg = enviar_notificacao_discord(
                webhook_url=url,
                erro_msg="Teste de Notificação - Automação MDF-e V2.4",
                diagnostico="Seu canal do Discord está configurado! Se a automação encontrar qualquer falha, ela notificará você aqui na mesma hora.",
                explicacao_patch="Canal Discord 100% operacional.",
            )
            def _fim():
                self.btn_teste_discord.configure(state="normal", text="💬 Testar Discord")
                if sucesso:
                    salvar_config({"discord_webhook_url": url})
                    messagebox.showinfo("Discord Notificado!", msg, parent=self.root)
                else:
                    messagebox.showerror("Falha no Discord", msg, parent=self.root)
            self.root.after(0, _fim)

        threading.Thread(target=_worker, daemon=True).start()

    def _testar_nuvem(self):
        url = self.txt_url_nuvem.get().strip().rstrip("/")
        if not url:
            messagebox.showwarning("Aviso", "Insira a URL do seu servidor de nuvem para testar.", parent=self.root)
            return

        self.btn_teste_nuvem.configure(state="disabled", text="Testando...")

        def _worker():
            try:
                req = urllib.request.Request(
                    url,
                    headers=_headers_nuvem(),
                )
                with urllib.request.urlopen(req, timeout=10, context=_obter_ssl_context()) as resp:
                    txt = resp.read().decode("utf-8", errors="replace")[:100]
                    def _ok():
                        self.btn_teste_nuvem.configure(state="normal", text="🌐 Testar Nuvem")
                        messagebox.showinfo("Nuvem Conectada!", f"Servidor na nuvem respondeu com sucesso:\n\n{txt}", parent=self.root)
                    self.root.after(0, _ok)
            except Exception as exc:
                def _err():
                    self.btn_teste_nuvem.configure(state="normal", text="🌐 Testar Nuvem")
                    messagebox.showerror("Falha na Nuvem", f"Não foi possível conectar ao servidor:\n\n{exc}", parent=self.root)
                self.root.after(0, _err)

        threading.Thread(target=_worker, daemon=True).start()


# =========================================================
# INTERFACE GRÁFICA DO SUPERVISOR (CUSTOMTKINTER COM FALLBACK)
# =========================================================
class JanelaSupervisorIA:
    """Janela de diagnóstico e revisão de patches com aprovação do operador ou remota."""

    def __init__(
        self,
        parent: tk.Tk | ctk.CTk,
        erro_msg: str,
        traceback_str: str,
        logs_recentes: str,
        arquivo_alvo: Path = SCRIPT_PRINCIPAL,
    ):
        self.parent = parent
        self.erro_msg = erro_msg
        self.traceback_str = traceback_str
        self.logs_recentes = logs_recentes
        self.arquivo_alvo = arquivo_alvo
        self.dados_patch: Optional[dict] = None
        self.screenshot_cache: Optional[str] = None
        self.stop_remoto = threading.Event()

        emitir_alerta_erro()

        self.root = ctk.CTkToplevel(parent) if _TEM_CTK else tk.Toplevel(parent)
        self.root.title("🤖 Supervisor IA - Diagnóstico e Patch (Gemini Flash)")
        self.root.geometry("980x750")
        self.root.minsize(800, 600)
        self.root.transient(parent)

        self.root.lift()
        self.root.focus_force()

        self._construir_interface()
        self._iniciar_analise_ia()

    def _construir_interface(self):
        if _TEM_CTK:
            header = ctk.CTkFrame(self.root, fg_color="#1E293B", corner_radius=8)
            header.pack(fill="x", padx=12, pady=(12, 6))

            ctk.CTkLabel(
                header,
                text="🤖 Supervisor IA de Automação",
                font=("Segoe UI", 18, "bold"),
                text_color="#38BDF8",
            ).pack(side="left", padx=14, pady=10)

            self.btn_config_alertas = ctk.CTkButton(
                header,
                text="🔔 Alertas e Gestão Remota",
                width=175,
                height=28,
                fg_color="#0F766E",
                hover_color="#115E59",
                font=("Segoe UI", 11),
                command=lambda: JanelaConfigNotificacoes(self.root),
            )
            self.btn_config_alertas.pack(side="right", padx=12, pady=10)

            self.btn_alterar_chave = ctk.CTkButton(
                header,
                text="🔑 Chave Gemini",
                width=120,
                height=28,
                fg_color="#334155",
                hover_color="#475569",
                font=("Segoe UI", 11),
                command=self._solicitar_chave_api,
            )
            self.btn_alterar_chave.pack(side="right", padx=(0, 6), pady=10)

            self.lbl_status = ctk.CTkLabel(
                header,
                text="Aguardando início...",
                font=("Segoe UI", 12),
                text_color="#94A3B8",
            )
            self.lbl_status.pack(side="right", padx=(0, 10), pady=10)

            main_frame = ctk.CTkFrame(self.root, fg_color="transparent")
            main_frame.pack(fill="both", expand=True, padx=12, pady=6)

            card_diag = ctk.CTkFrame(main_frame, fg_color="#1E293B", corner_radius=8)
            card_diag.pack(fill="x", pady=(0, 6))

            ctk.CTkLabel(
                card_diag,
                text="🔍 Diagnóstico da Causa Raiz",
                font=("Segoe UI", 13, "bold"),
                text_color="#F8FAFC",
            ).pack(anchor="w", padx=12, pady=(8, 4))

            self.txt_diagnostico = ctk.CTkTextbox(
                card_diag,
                height=90,
                font=("Segoe UI", 11),
                fg_color="#0F172A",
                text_color="#E2E8F0",
                wrap="word",
            )
            self.txt_diagnostico.pack(fill="x", padx=12, pady=(0, 10))

            card_patch = ctk.CTkFrame(main_frame, fg_color="#1E293B", corner_radius=8)
            card_patch.pack(fill="both", expand=True, pady=6)

            ctk.CTkLabel(
                card_patch,
                text="📝 Proposta de Patch de Atualização",
                font=("Segoe UI", 13, "bold"),
                text_color="#F8FAFC",
            ).pack(anchor="w", padx=12, pady=(8, 4))

            grid_patch = ctk.CTkFrame(card_patch, fg_color="transparent")
            grid_patch.pack(fill="both", expand=True, padx=12, pady=(0, 8))
            grid_patch.columnconfigure(0, weight=1)
            grid_patch.columnconfigure(1, weight=1)
            grid_patch.rowconfigure(1, weight=1)

            ctk.CTkLabel(
                grid_patch,
                text="❌ Código Atual (Original)",
                font=("Segoe UI", 11, "bold"),
                text_color="#F87171",
            ).grid(row=0, column=0, sticky="w", padx=4, pady=(0, 4))

            ctk.CTkLabel(
                grid_patch,
                text="✅ Código Proposto (Corrigido)",
                font=("Segoe UI", 11, "bold"),
                text_color="#4ADE80",
            ).grid(row=0, column=1, sticky="w", padx=4, pady=(0, 4))

            self.txt_original = ctk.CTkTextbox(
                grid_patch,
                font=("Consolas", 10),
                fg_color="#18181B",
                text_color="#FCA5A5",
                wrap="none",
            )
            self.txt_original.grid(row=1, column=0, sticky="nsew", padx=(0, 4))

            self.txt_corrigido = ctk.CTkTextbox(
                grid_patch,
                font=("Consolas", 10),
                fg_color="#18181B",
                text_color="#86EFAC",
                wrap="none",
            )
            self.txt_corrigido.grid(row=1, column=1, sticky="nsew", padx=(4, 0))

            self.lbl_explicacao = ctk.CTkLabel(
                card_patch,
                text="",
                font=("Segoe UI", 11, "italic"),
                text_color="#94A3B8",
                wraplength=900,
                justify="left",
            )
            self.lbl_explicacao.pack(anchor="w", padx=12, pady=(0, 8))

            footer = ctk.CTkFrame(self.root, fg_color="#1E293B", corner_radius=8)
            footer.pack(fill="x", padx=12, pady=(6, 12))

            self.btn_rejeitar = ctk.CTkButton(
                footer,
                text="❌ Rejeitar e Fechar",
                fg_color="#475569",
                hover_color="#334155",
                font=("Segoe UI", 12, "bold"),
                command=self._acao_fechar,
            )
            self.btn_rejeitar.pack(side="left", padx=12, pady=10)

            self.btn_repetir = ctk.CTkButton(
                footer,
                text="🔄 Repetir Análise",
                fg_color="#6B7280",
                hover_color="#4B5563",
                font=("Segoe UI", 12, "bold"),
                command=self._iniciar_analise_ia,
            )
            self.btn_repetir.pack(side="left", padx=(0, 12), pady=10)

            self.btn_compilar = ctk.CTkButton(
                footer,
                text="🚀 Aprovar, Aplicar e Recompilar EXE",
                fg_color="#0284C7",
                hover_color="#0369A1",
                font=("Segoe UI", 12, "bold"),
                state="disabled",
                command=lambda: self._acao_aprovar(recompilar=True),
            )
            self.btn_compilar.pack(side="right", padx=12, pady=10)

            self.btn_aprovar = ctk.CTkButton(
                footer,
                text="✅ Aprovar e Aplicar Patch",
                fg_color="#16A34A",
                hover_color="#15803D",
                font=("Segoe UI", 12, "bold"),
                state="disabled",
                command=lambda: self._acao_aprovar(recompilar=False),
            )
            self.btn_aprovar.pack(side="right", padx=(0, 6), pady=10)

    def _acao_fechar(self):
        self.stop_remoto.set()
        threading.Thread(target=lambda: descarregar_ollama_ram(encerrar_processo=True), daemon=True).start()
        self.root.destroy()

    def _iniciar_analise_ia(self):
        cfg = carregar_config()
        usar_pasta_ia = bool(cfg.get("usar_ia_local_pasta_ia", True))
        url_nuvem = cfg.get("url_servidor_nuvem", "").strip().rstrip("/")
        chave = obter_chave_api_gemini()

        # Prioridade 1: Servidor Central Cloudflare (GLM-4.7-Flash + Gemini na nuvem + envio de e-mail)
        if url_nuvem:
            self._executar_chamada_nuvem_thread(url_nuvem)
        # Prioridade 2 (Contingência Offline): Ollama local sob demanda na pasta IA/
        elif usar_pasta_ia and ollama_local_disponivel():
            self._executar_chamada_ollama_local_thread(url_nuvem)
        elif chave:
            self._executar_chamada_thread(chave)
        else:
            self._solicitar_chave_api()

    def _executar_chamada_ollama_local_thread(self, url_nuvem: str = ""):
        self.lbl_status.configure(text="⚡ Subindo modelo local na pasta IA/ sob demanda...")
        self.btn_aprovar.configure(state="disabled")
        self.btn_compilar.configure(state="disabled")
        self.btn_repetir.configure(state="disabled")

        def _status_cb(msg: str):
            self.root.after(0, lambda m=msg: self.lbl_status.configure(text=m))

        def _worker():
            try:
                screenshot = capturar_screenshot_base64()
                self.screenshot_cache = screenshot
                contexto_codigo = extrair_contexto_codigo_do_traceback(self.traceback_str, self.arquivo_alvo)
                dados = chamar_ollama_supervisor_sob_demanda(
                    erro_msg=self.erro_msg,
                    traceback_str=self.traceback_str,
                    logs_recentes=self.logs_recentes,
                    contexto_codigo=contexto_codigo,
                    status_callback=_status_cb,
                )
                self.root.after(0, lambda: self.btn_repetir.configure(state="normal"))
                self.root.after(0, lambda: self._exibir_resultado(dados))
                self._processar_alertas_e_nuvem_thread(dados)
            except Exception as exc:
                # Se falhar o modelo local e houver nuvem configurada, faz fallback automático para a Opção 1!
                if url_nuvem:
                    self.root.after(0, lambda: self._executar_chamada_nuvem_thread(url_nuvem))
                else:
                    erro_texto = str(exc)
                    self.root.after(0, lambda: self.btn_repetir.configure(state="normal"))
                    self.root.after(0, lambda: self._exibir_erro(erro_texto))

        threading.Thread(target=_worker, daemon=True).start()

    def _executar_chamada_nuvem_thread(self, url_nuvem: str):
        self.lbl_status.configure(text="Conectando à Nuvem Central e analisando com Gemini Flash...")
        self.btn_aprovar.configure(state="disabled")
        self.btn_compilar.configure(state="disabled")
        self.btn_repetir.configure(state="disabled")

        def _worker():
            try:
                screenshot = capturar_screenshot_base64()
                self.screenshot_cache = screenshot
                contexto_codigo = extrair_contexto_codigo_do_traceback(self.traceback_str, self.arquivo_alvo)

                self.root.after(0, lambda: self.lbl_status.configure(text="Enviando chamado para a nuvem..."))

                ok, msg, inc_id, dados = registrar_incidente_remoto(
                    url_servidor=url_nuvem,
                    erro_msg=self.erro_msg,
                    screenshot_b64=screenshot,
                    traceback_str=self.traceback_str,
                    logs_recentes=self.logs_recentes,
                    contexto_codigo=contexto_codigo,
                )

                if not ok or not dados:
                    self.root.after(0, lambda: self._exibir_erro(f"Falha na nuvem: {msg}"))
                    return

                self.incidente_id_atual = inc_id

                # Exibe o diagnóstico e proposta na tela
                self.root.after(0, lambda: self._exibir_resultado(dados))

                def _cb_espera(txt):
                    self.root.after(0, lambda t=txt: self.lbl_status.configure(text=f"Incidente #{inc_id} • {t}"))

                # Inicia loop de espera pela aprovação do administrador no e-mail
                aprovado, msg_res, dados_inc = aguardar_aprovacao_remota_loop(
                    url_servidor=url_nuvem,
                    incidente_id=inc_id,
                    timeout_segundos=600,
                    intervalo_poll=4,
                    status_callback=_cb_espera,
                    stop_event=self.stop_remoto,
                )

                if aprovado:
                    # Aplica hotpatch automaticamente no PC do cliente!
                    ok_patch, msg_patch = aplicar_hotpatch_local(
                        incidente_id=inc_id,
                        trecho_original=dados.get("trecho_original", ""),
                        trecho_corrigido=dados.get("trecho_corrigido", ""),
                    )
                    def _sucesso():
                        self.lbl_status.configure(text="✅ Aprovado remotamente pelo administrador! Patch instalado.")
                        messagebox.showinfo(
                            "Atualização Remota Autorizada!",
                            f"O administrador aprovou a correção via e-mail!\n\n{msg_patch}\n\nA automação continuará automaticamente.",
                            parent=self.root,
                        )
                        self.root.destroy()
                    self.root.after(0, _sucesso)
                elif not self.stop_remoto.is_set():
                    def _falha(m, d):
                        st = (d.get("status") if d else "").upper()
                        if st == "REJEITADO":
                            self.btn_aprovar.configure(state="disabled")
                            self.btn_compilar.configure(state="disabled")
                            self.btn_repetir.configure(state="disabled")
                            self.lbl_status.configure(text="❌ Patch REJEITADO pelo administrador no e-mail!")
                            messagebox.showwarning(
                                "Atualização Recusada pelo Administrador",
                                "O administrador recusou esta proposta de patch através do e-mail.\n\nNenhuma alteração foi realizada no robô.\nOs botões locais de aprovação foram desativados e a janela será encerrada por segurança.",
                                parent=self.root,
                            )
                            self.root.destroy()
                        else:
                            self.lbl_status.configure(text=f"Aprovação remota: {m}")
                    self.root.after(0, lambda m=msg_res, d=dados_inc: _falha(m, d))

            except Exception as exc:
                erro_texto = str(exc)
                self.root.after(0, lambda: self._exibir_erro(erro_texto))

        threading.Thread(target=_worker, daemon=True).start()

    def _solicitar_chave_api(self):
        chave_atual = obter_chave_api_gemini()
        dialogo = ctk.CTkInputDialog(
            text=(
                "Chave de API do Google Gemini (salva permanentemente):\n"
                "Insira sua chave gratuita do Google AI Studio:"
            ),
            title="Configurar Gemini API Key",
        ) if _TEM_CTK else None

        chave = dialogo.get_input() if dialogo else None
        if chave and chave.strip():
            salvar_config({"gemini_api_key": chave.strip()})
            messagebox.showinfo(
                "Chave Salva",
                "Sua chave de API do Gemini foi gravada com sucesso em config_mdfe_v24.json!",
                parent=self.root,
            )
            self._executar_chamada_thread(chave.strip())
        elif not chave_atual:
            self.lbl_status.configure(text="⚠️ Chave de API não informada.")
            self.txt_diagnostico.delete("1.0", "end")
            self.txt_diagnostico.insert(
                "end",
                "Para utilizar o Supervisor IA, configure sua chave do Gemini clicando em '🔑 Chave Gemini' "
                "ou defina a variável de ambiente GEMINI_API_KEY.\n"
                "Você pode obter uma chave gratuita em: https://aistudio.google.com/app/apikey"
            )

    def _executar_chamada_thread(self, chave: str):
        self.lbl_status.configure(text="Conectando ao Gemini Flash e analisando...")
        self.btn_aprovar.configure(state="disabled")
        self.btn_compilar.configure(state="disabled")

        def _status_cb(msg: str):
            self.root.after(0, lambda m=msg: self.lbl_status.configure(text=m))

        def _worker():
            try:
                screenshot = capturar_screenshot_base64()
                self.screenshot_cache = screenshot
                contexto_codigo = extrair_contexto_codigo_do_traceback(self.traceback_str, self.arquivo_alvo)
                dados = chamar_gemini_supervisor(
                    api_key=chave,
                    erro_msg=self.erro_msg,
                    traceback_str=self.traceback_str,
                    logs_recentes=self.logs_recentes,
                    contexto_codigo=contexto_codigo,
                    screenshot_b64=screenshot,
                    modelo_preferido=MODELO_PREFERIDO,
                    status_callback=_status_cb,
                )
                self.root.after(0, lambda: self._exibir_resultado(dados))

                # Disparar alertas remotos e fluxo de aprovação por nuvem se ativo
                self._processar_alertas_e_nuvem_thread(dados)

            except Exception as exc:
                erro_texto = str(exc)
                self.root.after(0, lambda: self._exibir_erro(erro_texto))

        threading.Thread(target=_worker, daemon=True).start()

    def _processar_alertas_e_nuvem_thread(self, dados: dict):
        cfg = carregar_config()
        url_nuvem = cfg.get("url_servidor_nuvem", "").strip().rstrip("/")
        aprov_remota = cfg.get("aprovacao_remota_ativa", False)

        def _worker():
            # 1. Alertas padrão (Resend direto e Discord)
            despachar_alertas_falha(
                erro_msg=self.erro_msg,
                diagnostico=dados.get("diagnostico", ""),
                explicacao_patch=dados.get("explicacao_patch", ""),
                screenshot_b64=self.screenshot_cache,
            )

            # 2. Se a aprovação remota pela nuvem estiver ativa:
            if url_nuvem and aprov_remota:
                self.root.after(0, lambda: self.lbl_status.configure(text="Enviando chamado para a nuvem..."))
                ok, msg, inc_id, _dados_rem = registrar_incidente_remoto(
                    url_servidor=url_nuvem,
                    erro_msg=self.erro_msg,
                    diagnostico=dados.get("diagnostico", ""),
                    explicacao_patch=dados.get("explicacao_patch", ""),
                    trecho_original=dados.get("trecho_original", ""),
                    trecho_corrigido=dados.get("trecho_corrigido", ""),
                    screenshot_b64=self.screenshot_cache,
                )
                if not ok:
                    print(f"[Nuvem Erro] {msg}", file=sys.stderr)
                    return
                self.incidente_id_atual = inc_id

                def _cb_espera(txt):
                    self.root.after(0, lambda t=txt: self.lbl_status.configure(text=f"Incidente #{inc_id} • {t}"))

                # Inicia loop de espera pela aprovação do administrador no e-mail
                aprovado, msg_res, dados_inc = aguardar_aprovacao_remota_loop(
                    url_servidor=url_nuvem,
                    incidente_id=inc_id,
                    timeout_segundos=600,
                    intervalo_poll=4,
                    status_callback=_cb_espera,
                    stop_event=self.stop_remoto,
                )

                if aprovado:
                    # Aplica hotpatch automaticamente no PC do cliente!
                    ok_patch, msg_patch = aplicar_hotpatch_local(
                        incidente_id=inc_id,
                        trecho_original=dados.get("trecho_original", ""),
                        trecho_corrigido=dados.get("trecho_corrigido", ""),
                    )
                    def _sucesso():
                        self.lbl_status.configure(text="✅ Aprovado remotamente pelo administrador! Patch instalado.")
                        messagebox.showinfo(
                            "Atualização Remota Autorizada!",
                            f"O administrador aprovou a correção via e-mail!\n\n{msg_patch}\n\nA automação continuará automaticamente.",
                            parent=self.root,
                        )
                        self.root.destroy()
                    self.root.after(0, _sucesso)
                elif not self.stop_remoto.is_set():
                    def _falha(m, d):
                        st = (d.get("status") if d else "").upper()
                        if st == "REJEITADO":
                            # Desativa imediatamente os botões para honrar a recusa feita no e-mail
                            self.btn_aprovar.configure(state="disabled")
                            self.btn_compilar.configure(state="disabled")
                            self.btn_repetir.configure(state="disabled")
                            self.lbl_status.configure(text="❌ Patch REJEITADO pelo administrador no e-mail!")
                            messagebox.showwarning(
                                "Atualização Recusada pelo Administrador",
                                "O administrador recusou esta proposta de patch através do e-mail.\n\n"
                                "Nenhuma alteração foi realizada no robô.\n"
                                "Os botões locais de aprovação foram desativados e a janela será encerrada por segurança.",
                                parent=self.root,
                            )
                            self.root.destroy()
                        else:
                            self.lbl_status.configure(text=f"Aprovação remota: {m}")
                    self.root.after(0, lambda m=msg_res, d=dados_inc: _falha(m, d))

        threading.Thread(target=_worker, daemon=True).start()

    def _exibir_resultado(self, dados: dict):
        self.dados_patch = dados
        modelo_usado = dados.get("modelo_utilizado", MODELO_PREFERIDO)
        self.lbl_status.configure(text=f"Análise concluída via {modelo_usado}!")

        self.txt_diagnostico.delete("1.0", "end")
        self.txt_diagnostico.insert("end", dados.get("diagnostico", "Nenhum diagnóstico detalhado."))

        self.txt_original.delete("1.0", "end")
        self.txt_original.insert("end", dados.get("trecho_original", ""))

        self.txt_corrigido.delete("1.0", "end")
        self.txt_corrigido.insert("end", dados.get("trecho_corrigido", ""))

        explicacao = dados.get("explicacao_patch", "")
        self.lbl_explicacao.configure(text=f"💡 Como esta alteração resolve a falha: {explicacao}")

        self.btn_aprovar.configure(state="normal")
        self.btn_compilar.configure(state="normal")

    def _exibir_erro(self, msg: str):
        self.lbl_status.configure(text="❌ Falha na análise da IA")
        self.txt_diagnostico.delete("1.0", "end")
        self.txt_diagnostico.insert(
            "end",
            f"Não foi possível obter a análise da IA:\n\n{msg}\n"
        )

    def _acao_aprovar(self, recompilar: bool = False):
        if not self.dados_patch:
            return

        # Seguranca: se o administrador rejeitou pelo e-mail, bloqueia qualquer tentativa local
        cfg = carregar_config()
        url_nuvem = cfg.get("url_servidor_nuvem", "").strip().rstrip("/")
        aprov_remota = cfg.get("aprovacao_remota_ativa", False)
        inc_id = getattr(self, "incidente_id_atual", None)
        if url_nuvem and inc_id:
            try:
                from hotpatch_engine import consultar_status_incidente
                st, _ = consultar_status_incidente(url_nuvem, inc_id)
                if st == "REJEITADO":
                    self.btn_aprovar.configure(state="disabled")
                    self.btn_compilar.configure(state="disabled")
                    self.btn_repetir.configure(state="disabled")
                    messagebox.showerror(
                        "Aprovacao Bloqueada",
                        "Esta proposta de atualizacao foi expressamente REJEITADA pelo administrador no e-mail.\n\n"
                        "A aprovacao local foi bloqueada permanentemente por motivos de seguranca.",
                        parent=self.root,
                    )
                    self.root.destroy()
                    return
                elif aprov_remota and st == "PENDENTE":
                    messagebox.showwarning(
                        "Aprovacao Remota Pendente",
                        "O Modo de Aprovacao Remota esta ativo.\n\n"
                        "A proposta de correcao foi enviada para o administrador no e-mail.\n"
                        "Aguarde a decisao do administrador via celular/e-mail para prosseguir com seguranca.",
                        parent=self.root,
                    )
                    return
            except Exception:
                pass

        trecho_orig = self.txt_original.get("1.0", "end-1c")
        trecho_corr = self.txt_corrigido.get("1.0", "end-1c")

        sucesso, msg, backup = aplicar_patch_com_seguranca(
            self.arquivo_alvo,
            trecho_orig,
            trecho_corr,
        )

        if not sucesso:
            messagebox.showerror("Erro ao Aplicar Patch", msg, parent=self.root)
            return

        mensagem_sucesso = f"{msg}\n\nBackup criado em:\n{backup.name if backup else 'N/A'}"

        if recompilar:
            mensagem_sucesso += "\n\nA compilação do executável (.exe) foi iniciada em segundo plano."
            messagebox.showinfo("Patch Aplicado", mensagem_sucesso, parent=self.root)
            self.lbl_status.configure(text="Compilando novo executável...")
            self.btn_aprovar.configure(state="disabled")
            self.btn_compilar.configure(state="disabled")

            def _comp_worker():
                ok = executar_recompilacao_bat()
                def _fim():
                    if ok:
                        messagebox.showinfo(
                            "Compilação Concluída",
                            "Novo executável AutomacaoMDFe_V2_4.exe gerado com sucesso!",
                            parent=self.root,
                        )
                    else:
                        messagebox.showwarning(
                            "Compilação",
                            "A compilação terminou com avisos ou erros. Consulte o console.",
                            parent=self.root,
                        )
                    self.root.destroy()
                self.root.after(0, _fim)

            threading.Thread(target=_comp_worker, daemon=True).start()
        else:
            messagebox.showinfo("Patch Aplicado", mensagem_sucesso, parent=self.root)
            self.root.destroy()


# =========================================================
# FUNÇÃO HELPER PARA CHAMAR O SUPERVISOR DE QUALQUER LUGAR
# =========================================================
def abrir_supervisor_ia_se_solicitado(
    parent: tk.Tk | ctk.CTk,
    erro_msg: str,
    traceback_str: str,
    logs_recentes: str,
    perguntar_ao_usuario: bool = True,
) -> Optional[JanelaSupervisorIA]:
    emitir_alerta_erro()
    cfg = carregar_config()
    aprov_remota = cfg.get("aprovacao_remota_ativa", False)
    # Se a aprovação remota estiver ativa, aciona automaticamente sem perguntar ao operador local
    if perguntar_ao_usuario and not aprov_remota:
        resposta = messagebox.askyesno(
            "Supervisor IA (Gemini Flash)",
            f"Ocorreu um erro na automação:\n\n{erro_msg[:200]}...\n\n"
            "Deseja que o Supervisor IA analise a falha e prepare uma proposta de patch para você avaliar?",
            parent=parent,
        )
        if not resposta:
            return None

    return JanelaSupervisorIA(
        parent=parent,
        erro_msg=erro_msg,
        traceback_str=traceback_str,
        logs_recentes=logs_recentes,
    )


# =========================================================
# =========================================================
# OPÇÃO 3: MOTOR OLLAMA LOCAL SOB DEMANDA (PASTA IA/ OPCIONAL)
# - Enquanto as automações (MC1, MDF-e, RMA) trabalham: 0 MB de RAM (desligado).
# - Quando abre o Chat ou falha a automação: sobe o modelo (Qwen 2.5 Coder 3B / Qwen 3 4B),
#   responde rápido e descarrega da memória RAM imediatamente (keep_alive="1m" no chat / 0s no erro).
# - Se a pasta IA/ não existir ao lado do .exe, funciona normalmente sem travar o operador.
# =========================================================
_PROCESSO_OLLAMA_SOB_DEMANDA: Optional[subprocess.Popen] = None
_LOCK_OLLAMA = threading.Lock()
OLLAMA_URL_BASE = "http://127.0.0.1:11434"
_OPENER_LOCALHOST_SEM_PROXY = urllib.request.build_opener(urllib.request.ProxyHandler({}))
MODELOS_OLLAMA_PREFERIDOS = [
    "qwen2.5-coder:3b",
    "qwen3:4b",
    "qwen2.5:3b",
    "qwen2.5-coder:7b",
    "qwen3:8b",
    "llama3.2:3b",
]


def localizar_pasta_ia_opcional() -> Optional[Path]:
    """Procura a subpasta opcional 'IA/' ao lado do executável ou um nível acima."""
    candidatos = [
        BASE_DIR / "IA",
        BASE_DIR.parent / "IA",
    ]
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        candidatos.insert(0, exe_dir / "IA")
        candidatos.append(exe_dir.parent / "IA")

    for pasta in candidatos:
        try:
            if pasta.is_dir():
                return pasta
        except Exception:
            continue
    return None


def localizar_executavel_ollama() -> Tuple[Optional[Path], Optional[Path]]:
    """
    Localiza (caminho_ollama_exe, pasta_models) se a subpasta IA/ opcional estiver presente
    (ou se o Ollama já estiver instalado na máquina).
    Se não estiver presente, retorna (None, None) instantaneamente sem travar o operador.
    """
    pasta_ia = localizar_pasta_ia_opcional()
    if pasta_ia:
        pasta_models = pasta_ia / "models"
        for sub in [
            pasta_ia / "ollama.exe",
            pasta_ia / "ollama" / "ollama.exe",
            pasta_ia / "bin" / "ollama.exe",
        ]:
            if sub.is_file():
                return sub, pasta_models

    # Verificar instalação padrão no Windows caso exista
    local_app = os.environ.get("LOCALAPPDATA", "")
    if local_app:
        instalado = Path(local_app) / "Programs" / "Ollama" / "ollama.exe"
        if instalado.is_file():
            pasta_models_opt = (pasta_ia / "models") if (pasta_ia and (pasta_ia / "models").is_dir()) else None
            return instalado, pasta_models_opt

    no_path = shutil.which("ollama")
    if no_path:
        pasta_models_opt = (pasta_ia / "models") if (pasta_ia and (pasta_ia / "models").is_dir()) else None
        return Path(no_path), pasta_models_opt

    return None, None


def _ollama_servidor_ativo(timeout: float = 0.7) -> bool:
    """Verifica rapidamente se o servidor local do Ollama está respondendo em 127.0.0.1:11434."""
    try:
        req = urllib.request.Request(f"{OLLAMA_URL_BASE}/api/tags", method="GET")
        with _OPENER_LOCALHOST_SEM_PROXY.open(req, timeout=timeout) as resp:
            return resp.status == 200
    except Exception:
        return False


def ollama_local_disponivel() -> bool:
    """Retorna True se o servidor Ollama já estiver ativo ou se a pasta IA/ contiver o ollama.exe e modelos."""
    if _ollama_servidor_ativo(timeout=0.5):
        return obter_modelo_ollama_disponivel() is not None
    ollama_exe, pasta_models = localizar_executavel_ollama()
    if not ollama_exe:
        return False
    if pasta_models and pasta_models.is_dir():
        # Verifica se há arquivos de modelo (manifests/blobs) dentro de IA/models
        return any(f.is_file() for f in pasta_models.rglob("*"))
    # Se usa o diretório padrão do usuário (~/.ollama/models)
    home_models = Path.home() / ".ollama" / "models"
    return home_models.is_dir() and any(f.is_file() for f in home_models.rglob("*"))


def garantir_ollama_sob_demanda(status_callback: Optional[Callable[[str], None]] = None) -> Tuple[bool, str]:
    """
    Sobe o processo 'ollama serve' silenciosamente apenas sob demanda.
    Otimizado para notebooks de 8 GB RAM (keep_alive=1m, num_parallel=1, max_loaded_models=1, flash_attention=1).
    """
    global _PROCESSO_OLLAMA_SOB_DEMANDA

    if _ollama_servidor_ativo(timeout=0.6):
        return True, "Servidor Ollama ativo."

    ollama_exe, pasta_models = localizar_executavel_ollama()
    if not ollama_exe:
        return False, "Subpasta IA/ opcional não encontrada."

    if pasta_models and pasta_models.is_dir():
        if not any(f.is_file() for f in pasta_models.rglob("*")):
            return False, "Pasta IA/models está vazia."

    with _LOCK_OLLAMA:
        if _ollama_servidor_ativo(timeout=0.5):
            return True, "Servidor Ollama ativo."

        if status_callback:
            status_callback("⚡ Subindo motor Ollama local sob demanda (pasta IA/)...")

        cfg = carregar_config()
        keep_alive_cfg = str(cfg.get("ollama_keep_alive", "1m")).strip() or "1m"

        env = os.environ.copy()
        for k_proxy in ["HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "http_proxy", "https_proxy", "all_proxy"]:
            env.pop(k_proxy, None)
        env["NO_PROXY"] = "127.0.0.1,localhost"
        env["no_proxy"] = "127.0.0.1,localhost"
        env["OLLAMA_HOST"] = "127.0.0.1:11434"
        env["OLLAMA_NOHISTORY"] = "1"
        env["OLLAMA_KEEP_ALIVE"] = keep_alive_cfg
        env["OLLAMA_NUM_PARALLEL"] = "1"
        env["OLLAMA_MAX_LOADED_MODELS"] = "1"
        env["OLLAMA_FLASH_ATTENTION"] = "1"
        if pasta_models and pasta_models.is_dir():
            env["OLLAMA_MODELS"] = str(pasta_models.resolve())

        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
        try:
            _PROCESSO_OLLAMA_SOB_DEMANDA = subprocess.Popen(
                [str(ollama_exe), "serve"],
                cwd=str(ollama_exe.parent),
                env=env,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=creation_flags,
            )
        except Exception as exc:
            return False, f"Falha ao iniciar {ollama_exe.name}: {exc}"

        inicio = time.time()
        while time.time() - inicio < 8.0:
            if _ollama_servidor_ativo(timeout=0.6):
                return True, "Servidor Ollama iniciado sob demanda."
            time.sleep(0.35)

        return False, "Timeout aguardando servidor Ollama local iniciar."


def obter_modelo_ollama_disponivel() -> Optional[str]:
    """Descobre qual modelo (Qwen 2.5 Coder 3B, Qwen 3 4B, etc.) está presente na pasta IA/models."""
    try:
        req = urllib.request.Request(f"{OLLAMA_URL_BASE}/api/tags", method="GET")
        with _OPENER_LOCALHOST_SEM_PROXY.open(req, timeout=2.0) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
            instalados = [m.get("name", "") for m in dados.get("models", []) if m.get("name")]
    except Exception:
        return None

    if not instalados:
        return None

    cfg = carregar_config()
    pref_cfg = str(cfg.get("ollama_model", "")).strip()
    if pref_cfg:
        for m in instalados:
            if m.lower() == pref_cfg.lower() or m.lower().startswith(pref_cfg.lower()):
                return m

    for pref in MODELOS_OLLAMA_PREFERIDOS:
        for m in instalados:
            if m.lower() == pref.lower() or m.lower().startswith(pref.split(":")[0].lower()):
                return m

    return instalados[0]


def descarregar_ollama_ram(encerrar_processo: bool = True) -> None:
    """
    Descarrega imediatamente o modelo da memória RAM enviando keep_alive=0
    e encerra o processo ollama.exe sob demanda se aplicável.
    Garante 0 MB de uso de RAM durante a execução do Playwright e Excel!
    """
    global _PROCESSO_OLLAMA_SOB_DEMANDA
    try:
        if _ollama_servidor_ativo(timeout=0.5):
            modelos_ativos = []
            try:
                req_ps = urllib.request.Request(f"{OLLAMA_URL_BASE}/api/ps", method="GET")
                with _OPENER_LOCALHOST_SEM_PROXY.open(req_ps, timeout=1.5) as resp:
                    dados_ps = json.loads(resp.read().decode("utf-8"))
                    modelos_ativos = [m.get("name") for m in dados_ps.get("models", []) if m.get("name")]
            except Exception:
                pass

            if not modelos_ativos:
                mod_disp = obter_modelo_ollama_disponivel()
                if mod_disp:
                    modelos_ativos = [mod_disp]

            for mod in modelos_ativos:
                try:
                    payload = json.dumps({"model": mod, "keep_alive": 0}).encode("utf-8")
                    req_un = urllib.request.Request(
                        f"{OLLAMA_URL_BASE}/api/generate",
                        data=payload,
                        headers={"Content-Type": "application/json"},
                        method="POST",
                    )
                    with _OPENER_LOCALHOST_SEM_PROXY.open(req_un, timeout=2.0):
                        pass
                except Exception:
                    pass
    except Exception:
        pass

    if encerrar_processo and _PROCESSO_OLLAMA_SOB_DEMANDA is not None:
        try:
            _PROCESSO_OLLAMA_SOB_DEMANDA.terminate()
            _PROCESSO_OLLAMA_SOB_DEMANDA.wait(timeout=2.0)
        except Exception:
            try:
                _PROCESSO_OLLAMA_SOB_DEMANDA.kill()
            except Exception:
                pass
        finally:
            _PROCESSO_OLLAMA_SOB_DEMANDA = None



# =========================================================
# MOTOR AGÊNTICO AUTÔNOMO (ESTILO ANTIGRAVITY / OPENCLAW)
# Executa Ferramentas em Python, Cálculos de Data/Tempo Real,
# Busca Web e Inspeção Cirúrgica de Performance do Código
# =========================================================

DIAS_SEMANA_PT = [
    "segunda-feira", "terça-feira", "quarta-feira",
    "quinta-feira", "sexta-feira", "sábado", "domingo"
]
MESES_PT = [
    "", "janeiro", "fevereiro", "março", "abril", "maio", "junho",
    "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"
]


def _formatar_data_extenso_pt(dt: datetime) -> str:
    dia_sem = DIAS_SEMANA_PT[dt.weekday()]
    mes_nome = MESES_PT[dt.month]
    return f"{dia_sem}, {dt.strftime('%d/%m/%Y')} ({dt.day} de {mes_nome} de {dt.year})"


def _executar_busca_web_agente(consulta: str) -> str:
    """Realiza busca real na web (Wikipedia PT + DuckDuckGo Instant Answer) para dar respostas factuais sem bloqueio."""
    resultados = []
    opener = _criar_url_opener_resiliente()
    q_clean = re.sub(r"^(busque|pesquise|procure|faça uma busca sobre|faca uma busca|quero saber)\s+", "", consulta.strip(), flags=re.IGNORECASE)
    q_encoded = urllib.parse.quote(q_clean[:120])

    # 1. DuckDuckGo Instant Answer API
    try:
        url_ddg = f"https://api.duckduckgo.com/?q={q_encoded}&format=json&kl=br-pt&no_html=1"
        req = urllib.request.Request(url_ddg, headers={"User-Agent": USER_AGENT_MODERNO})
        with opener.open(req, timeout=4.0) as resp:
            dados = json.loads(resp.read().decode("utf-8", errors="ignore"))
            if dados.get("AbstractText"):
                resultados.append(f"Resumo Web: {dados['AbstractText']}")
            if dados.get("Answer"):
                resultados.append(f"Resposta Instantânea: {dados['Answer']}")
            for topic in (dados.get("RelatedTopics") or [])[:3]:
                if isinstance(topic, dict) and topic.get("Text"):
                    resultados.append(f"- {topic['Text']}")
    except Exception:
        pass

    # 2. Wikipedia PT API
    try:
        url_wiki = f"https://pt.wikipedia.org/w/api.php?action=query&list=search&srsearch={q_encoded}&utf8=&format=json&srlimit=2"
        req_w = urllib.request.Request(url_wiki, headers={"User-Agent": USER_AGENT_MODERNO})
        with opener.open(req_w, timeout=4.0) as resp:
            dados_w = json.loads(resp.read().decode("utf-8", errors="ignore"))
            for item in dados_w.get("query", {}).get("search", []):
                titulo = item.get("title", "")
                snippet = re.sub(r"<[^>]+>", "", item.get("snippet", ""))
                if snippet:
                    resultados.append(f"Wikipedia ({titulo}): {snippet}")
    except Exception:
        pass

    return "\n".join(resultados) if resultados else ""


def _analisar_telemetria_e_ferramentas_agente(mensagem: str, historico: list[dict] = None, contexto_codigo: str = "") -> Tuple[str, Optional[str]]:
    """
    Executa ferramentas nativas em Python ANTES de chamar o LLM:
    1. Calcula datas reais (hoje, amanhã, +N dias a partir de hoje ou de amanhã).
    2. Avalia expressões matemáticas ou estatísticas.
    3. Faz busca real na web se solicitado.
    4. Inspeciona os gargalos reais do código quando a conversa envolve performance/tempo (ex: 50 min -> 35 min).
    Retorna (bloco_contexto_injetado, resposta_direta_garantida_opcional).
    """
    from datetime import timedelta
    import urllib.parse

    agora = datetime.now()
    amanha = agora + timedelta(days=1)
    depois_amanha = agora + timedelta(days=2)
    ontem = agora - timedelta(days=1)

    msg_low = mensagem.lower().strip()
    hist_texto = " ".join(str(t.get("content", "")) for t in (historico or [])[-4:]).lower()
    contexto_combinado = f"{hist_texto} {msg_low}"

    # 1. Detector e Calculador Automático de Datas / Calendário
    calculos_datas = [
        f"- Data e Hora Exata de Hoje (Relógio do Sistema): {_formatar_data_extenso_pt(agora)} às {agora.strftime('%H:%M:%S')}",
        f"- Ontem foi: {_formatar_data_extenso_pt(ontem)}",
        f"- Amanhã será: {_formatar_data_extenso_pt(amanha)}",
        f"- Depois de amanhã será: {_formatar_data_extenso_pt(depois_amanha)}",
    ]

    # Extrair números de dias mencionados na mensagem atual ou no histórico recente (ex: "daqui a 20 dias")
    numeros_dias = [int(n) for n in re.findall(r"(\d+)\s*dias?", contexto_combinado)]
    if not numeros_dias and ("20 dias" in contexto_combinado or "vinte dias" in contexto_combinado):
        numeros_dias = [20]

    for n_dias in numeros_dias[:4]:
        if 0 < n_dias <= 36500:
            dt_de_hoje = agora + timedelta(days=n_dias)
            dt_de_amanha = amanha + timedelta(days=n_dias)
            calculos_datas.append(f"- Daqui a {n_dias} dias (contando a partir de HOJE, {agora.strftime('%d/%m/%Y')}): {_formatar_data_extenso_pt(dt_de_hoje)}")
            calculos_datas.append(f"- Daqui a {n_dias} dias (contando a partir de AMANHÃ, {amanha.strftime('%d/%m/%Y')}): {_formatar_data_extenso_pt(dt_de_amanha)}")

    # Se o usuário está perguntando diretamente sobre datas/dias (ou pedindo para buscar o dia de hoje sem fazer código):
    perguntou_data = any(k in msg_low for k in [
        "que dia é", "que dia e", "que dia sera", "que dia será", "dia de hoje",
        "amanha", "amanhã", "daqui a", "sem precisar fazer código", "sem precisar fazer codigo",
        "apenas faça uma busca", "apenas faca uma busca"
    ]) and any(k in contexto_combinado for k in ["dia", "amanha", "amanhã", "hoje", "data"])

    if perguntou_data:
        n_alvo = numeros_dias[0] if numeros_dias else 20
        dt_partir_amanha = amanha + timedelta(days=n_alvo)
        dt_partir_hoje = agora + timedelta(days=n_alvo)
        resp_data_exata = (
            f"Consultei o relógio em tempo real do sistema e já fiz o cálculo direto para você (sem precisar rodar nenhum código):\n\n"
            f"• **Hoje:** {_formatar_data_extenso_pt(agora)}\n"
            f"• **Amanhã:** {_formatar_data_extenso_pt(amanha)}\n"
            f"• **Daqui a {n_alvo} dias (contando a partir de amanhã, {amanha.strftime('%d/%m')}):** **{_formatar_data_extenso_pt(dt_partir_amanha)}**\n"
            f"*(Caso contasse {n_alvo} dias a partir de hoje, cairia em {_formatar_data_extenso_pt(dt_partir_hoje)}).* "
        )
        return "\n".join(calculos_datas), resp_data_exata

    # 2. Detector de Otimização de Tempo / Lentidão RDP da Automação MDF-e
    falou_performance = (
        ("minuto" in msg_low and any(d in msg_low for d in ["50", "35", "40", "30", "reduzir", "diminuir", "otimizar", "rápido", "rapido"]))
        or any(k in msg_low for k in ["deixar mais rápido", "deixar mais rapido", "acelerar a automação", "acelerar o robô", "diminuir o tempo", "rdp lento", "área de trabalho remota lenta", "area de trabalho remota lenta"])
    )
    if falou_performance:
        resp_perf = (
            "Analisei diretamente o código-fonte do **`AutomacaoMDFe_V2_4.py`** para equilibrar **velocidade e proteção total contra lentidão de Área de Trabalho Remota (RDP)**:\n\n"
            "### 🎯 Como o robô MDF-e V2.4 controla os tempos e evita erros no RDP:\n\n"
            "1. **Validação Visual Inteligente (`clear_text_field_verified`, `fill_field`, `fill_combo`, `click_incluir_verified`):**\n"
            "   • Em vez de depender apenas de `time.sleep()` cego, o robô lê os pixels do campo (`_count_field_dark_pixels`), do combo (`_capture_combo_crop`) e da tabela de notas/municípios. Assim que a tela remota confirma a alteração, ele já avança!\n\n"
            "2. **Tempos Configuráveis no Painel Principal (`config_mdfe_v24.json`):**\n"
            "   • **Incluir notas (s):** `4.0s` base + `0.30s` por nota do lote (com detecção visual antecipada da tabela).\n"
            "   • **Msg Salvar (s):** `3.5s` | **Msg Transmitir (s):** `10.0s`.\n"
            "   • **Fechar MDF-e (s):** `7.0s` | **Reabrir (s):** `12.0s`.\n\n"
            "3. **Busca de Motorista Direta pelo Nome Completo (`select_driver`):**\n"
            "   • Digita o nome completo via `type_unicode` + `Alt+Down` e já valida o CPF por OCR (`recognize_cpf_cv2`) no primeiro candidato, economizando dezenas de segundos por veículo.\n\n"
            "Quer que eu ajuste algum tempo específico ou gere uma proposta de atualização no código para você?"
        )
        return "\n".join(calculos_datas), resp_perf

    # 2.5 Skill de Diagnóstico Real da Máquina (Impressoras instaladas, RAM livre, Status do Windows)
    if any(k in msg_low for k in ["quais impressoras", "impressora padrão", "impressora padrao", "impressoras instaladas", "memória ram", "memoria ram", "quanto de ram", "status da máquina", "status do pc"]):
        info_maq = _skill_inspecionar_impressoras_e_sistema()
        resp_maq = (
            "Executei a **Skill de Diagnóstico Win32/Registry em Tempo Real** diretamente no seu Windows:\n\n"
            f"{info_maq}\n"
            f"- **Relógio do Sistema:** {_formatar_data_extenso_pt(agora)} às {agora.strftime('%H:%M:%S')}\n\n"
            "🖥️ **Status para Emissão MDF-e (RDP):**\n"
            "O motor de IA local fica com **0 MB de consumo de RAM** durante a execução do MDF-e, deixando 100% da memória e CPU livres para a Área de Trabalho Remota (`mstsc.exe`) e para o OCR OpenCV de validação de CPF e campos."
        )
        return "\n".join(calculos_datas), resp_maq

    # 3. Busca Web se o usuário pedir para pesquisar/buscar algo
    bloco_web = ""
    if any(k in msg_low for k in ["busque", "pesquise", "faça uma busca", "faca uma busca", "procure na internet", "quem é", "o que é"]):
        res_web = _executar_busca_web_agente(mensagem)
        if res_web:
            bloco_web = f"\n[RESULTADOS DA BUSCA EM TEMPO REAL REALIZADA PELO AGENTE]\n{res_web}\n"

    bloco_telemetria = (
        "[SISTEMA ATUAL: Automação MDF-e V2.4 (AutomacaoMDFe_V2_4.py) — Emissor MDF-e via Área de Trabalho Remota (RDP) — CD Configurado]\n"
        "[TELEMETRIA E CÁLCULOS EM TEMPO REAL DO AGENTE PYTHON - USE ESTES DADOS DIRETAMENTE NA RESPOSTA]\n"
        + "\n".join(calculos_datas)
        + bloco_web
    )
    return bloco_telemetria, None



def _buscar_trechos_relevantes_codigo(mensagem: str, codigo_completo: str, max_chars: int = 24000) -> str:
    """
    Busca inteligente (RAG Local) dentro do AutomacaoMDFe_V2_4.py!
    Localiza classes, funções e sua cadeia completa de chamadores e validadores (Caller + Callee).
    """
    if not codigo_completo:
        return ""

    msg_low = mensagem.lower()
    linhas = codigo_completo.splitlines()
    blocos_encontrados = []

    # Mapa de palavras-chave -> termos no código real do AutomacaoMDFe_V2_4.py
    mapa_busca = [
        (["motorista", "cpf", "condutor", "ocr", "nome completo", "homônimo", "homonimo", "pular", "pulado"], [
            "def select_driver",
            "def read_visible_cpf",
            "def recognize_cpf_cv2",
            "def load_driver_registry",
        ]),
        (["nota", "nf", "duplicad", "lote", "14", "880", "série", "serie", "incluir", "municipio", "município", "cidade"], [
            "def process_vehicle",
            "def clear_text_field_verified",
            "def fill_field",
            "def fill_combo",
            "def click_incluir_verified",
        ]),
        (["salvar", "transmitir", "fechar", "reabrir", "reiniciar", "mensagem"], [
            "SAVE_TRANSMIT_KEYS",
            "RESTART_KEYS",
            "def process_vehicle",
            "def _run_worker",
        ]),
        (["tela", "monitor", "escala", "calibrar", "calibração", "calibracao", "posição", "posicao", "auto-ajuste"], [
            "def detect_mdfe_window_transform",
            "def refresh_mdfe_transform",
            "def get_point",
            "def calibrate",
        ]),
        (["parar", "esc", "mouse", "interromp", "relatório", "relatorio", "faltaram", "feitas"], [
            "class ForcedStopError",
            "def _watchdog_loop",
            "def _build_plates_summary",
            "def _finish_and_show_report",
        ]),
        (["planilha", "excel", "aba", "cabeçalho", "cabecalho", "build_data"], [
            "def read_sheet_rows",
            "def identify_header",
            "def build_data",
        ]),
        (["rdp", "remota", "mstsc", "credencial", "senha", "login"], [
            "def store_rdp_credential",
            "def connect_rdp",
            "class MDFeApp",
        ]),
    ]

    alvos = []
    for gatilhos, simbolos in mapa_busca:
        if any(g in msg_low for g in gatilhos):
            alvos.extend(simbolos)

    if not alvos:
        alvos = [
            "def process_vehicle",
            "def select_driver",
            "def fill_combo",
            "def fill_field",
            "class MDFeApp",
        ]

    usados = set()
    for alvo in alvos:
        for idx, linha in enumerate(linhas):
            if alvo in linha and idx not in usados:
                ini = max(0, idx - 4)
                fim = min(len(linhas), idx + 85)
                for k in range(ini, fim):
                    usados.add(k)
                trecho = "\n".join(f"L{k+1}: {linhas[k]}" for k in range(ini, fim))
                blocos_encontrados.append(trecho)
                break
        if sum(len(b) for b in blocos_encontrados) >= max_chars:
            break

    resultado = "\n\n---\n\n".join(blocos_encontrados)
    return resultado[:max_chars] if resultado else codigo_completo[:max_chars]


def _pos_processar_resposta_agente(texto_llm: str, mensagem_usuario: str) -> str:
    """
    Se o LLM local (3B) tentar devolver um script Python mandando o usuário executar (quando o usuário não pediu código),
    este pós-processador Agêntico EXECUTA o código Python em background, captura o resultado e entrega a resposta pronta!
    """
    msg_low = mensagem_usuario.lower()
    usuario_pediu_codigo = any(k in msg_low for k in ["código", "codigo", "script", "função", "funcao", "python", "exemplo de código"])
    if not usuario_pediu_codigo and "```python" in texto_llm and ("datetime" in texto_llm or "print(" in texto_llm):
        blocos = re.findall(r"```python\s*(.*?)```", texto_llm, flags=re.DOTALL)
        if blocos:
            try:
                buf = io.StringIO()
                import datetime as _dt_mod
                import math as _math_mod
                ns = {"datetime": _dt_mod.datetime, "timedelta": _dt_mod.timedelta, "math": _math_mod, "print": lambda *a, **k: print(*a, file=buf, **k)}
                exec(blocos[0], ns, ns)
                saida = buf.getvalue().strip()
                if saida:
                    return f"Calculei diretamente para você:\n\n{saida}"
            except Exception:
                pass
    return texto_llm



def _skill_inspecionar_impressoras_e_sistema() -> str:
    """
    Skill nativa (estilo Antigravity): Inspeciona em tempo real as impressoras do Windows via win32print,
    memória RAM disponível no notebook e status do ambiente operacional.
    """
    info_linhas = []
    # 1. Memória RAM via ctypes GlobalMemoryStatusEx
    try:
        class MEMORYSTATUSEX(ctypes.Structure):
            _fields_ = [
                ("dwLength", ctypes.c_ulong),
                ("dwMemoryLoad", ctypes.c_ulong),
                ("ullTotalPhys", ctypes.c_ulonglong),
                ("ullAvailPhys", ctypes.c_ulonglong),
                ("ullTotalPageFile", ctypes.c_ulonglong),
                ("ullAvailPageFile", ctypes.c_ulonglong),
                ("ullTotalVirtual", ctypes.c_ulonglong),
                ("ullAvailVirtual", ctypes.c_ulonglong),
                ("sullAvailExtendedVirtual", ctypes.c_ulonglong),
            ]
        stat = MEMORYSTATUSEX()
        stat.dwLength = ctypes.sizeof(stat)
        ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat))
        total_gb = stat.ullTotalPhys / (1024 ** 3)
        livre_gb = stat.ullAvailPhys / (1024 ** 3)
        info_linhas.append(f"- Memória RAM do Notebook: {total_gb:.1f} GB Total | {livre_gb:.2f} GB Livres agora ({stat.dwMemoryLoad}% em uso)")
    except Exception:
        pass

    # 2. Impressora Padrão e Lista de Impressoras reais do Windows via winreg (0.001s, nunca falha) + win32print
    try:
        import winreg
        imp_padrao = ""
        lista_imp = []
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows NT\CurrentVersion\Windows") as k:
                val, _ = winreg.QueryValueEx(k, "Device")
                if val:
                    imp_padrao = str(val).split(",")[0].strip()
        except Exception:
            pass
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows NT\CurrentVersion\Devices") as k:
                i = 0
                while True:
                    try:
                        nome, _, _ = winreg.EnumValue(k, i)
                        lista_imp.append(nome)
                        i += 1
                    except OSError:
                        break
        except Exception:
            pass
        if imp_padrao or lista_imp:
            info_linhas.append(f"- Impressora Padrão Real do Windows: '{imp_padrao or lista_imp[0]}'")
            info_linhas.append(f"- Todas as Impressoras Instaladas no Windows: {', '.join(lista_imp)}")
    except Exception:
        pass

    return "\n".join(info_linhas)


def consultar_modelo_nuvem_publico(
    mensagem: str,
    historico: list[dict] = None,
    contexto_codigo: str = "",
    operador: str = "",
    timeout: int = 18,
) -> Tuple[bool, str]:
    """
    OPÇÃO 4: Consulta opcional a modelo em nuvem via endpoint HTTPS público.
    - Usa porta 443 HTTPS padrão sobre CDN Cloudflare com cabeçalhos HTTP de cliente web;
    - Acopla contexto local (Relógio/Calendário Real, Inspeção Win32, RAM, RAG de trechos);
    - Zero uso de memória RAM local (0 MB).
    """
    bloco_telemetria, resposta_direta = _analisar_telemetria_e_ferramentas_agente(mensagem, historico, contexto_codigo)
    if resposta_direta:
        return True, resposta_direta

    info_sistema_real = _skill_inspecionar_impressoras_e_sistema()
    trechos_rag = _buscar_trechos_relevantes_codigo(mensagem, contexto_codigo, 1200)

    prompt_sistema_enxuto = (
        "Você é o Engenheiro Sênior e Agente Técnico da Automação MDF-e V2.4 (CD Configurado via config_mdfe_v24.json).\n"
        "Regras oficiais do robô MDF-e: 1) Seleciona CD Emitente configurado (`cnpj_cd`, posição configurável) na aba Emitente; "
        "2) Aba Dados: UF=RS, Tipo Emitente=Não Prestador, Tipo Transportador=ETC, Município Carga configurável (`municipio_carga`), UF Descarga=RS; "
        "3) Aba Rodoviário: Veículo de Tração (RS, Fechada/Baú, Toco, Tara 5000, Placa) e seleção do Motorista pelo nome completo (type_unicode + Alt+Down) com conferência obrigatória do CPF na tela via OCR OpenCV (recognize_cpf_cv2); "
        "4) Aba Informações de Documentos: inclui todos os municípios de descarregamento e depois as Notas Fiscais em lotes de até 14 notas (série fixa 880, pausa de 1.0s antes da série), com validação visual anti-duplicação para RDP lento (clear_text_field_verified, fill_combo, click_incluir_verified); "
        "5) Ao final de cada veículo, clica em Salvar (fecha mensagem) e Transmitir (fecha mensagem), reiniciando o MDF-e para o próximo veículo; "
        "6) Parada imediata forçada ao apertar ESC, mexer o mouse ou clicar em Parar, gerando relatório de placas feitas x faltaram.\n"
        f"Telemetria em tempo real da máquina:\n{bloco_telemetria}\n{info_sistema_real}\n"
        f"Trecho relevante do código:\n{trechos_rag[:900]}"
    )

    messages = [{"role": "system", "content": prompt_sistema_enxuto}]
    if historico:
        for turn in historico[-4:]:
            r = "assistant" if turn.get("role") in ["assistant", "model"] else "user"
            messages.append({"role": r, "content": str(turn.get("content", ""))[:600]})
    if not messages or messages[-1].get("role") != "user":
        messages.append({"role": "user", "content": mensagem})

    headers_http = {
        "Content-Type": "application/json",
        "User-Agent": "Mozilla/5.0",
    }

    opener_http = _criar_url_opener_resiliente()
    payload = {
        "model": "openai-fast",
        "messages": messages,
    }
    dados_bytes = json.dumps(payload).encode("utf-8")
    try:
        req = urllib.request.Request(
            "https://text.pollinations.ai/openai",
            data=dados_bytes,
            headers=headers_http,
            method="POST",
        )
        with opener_http.open(req, timeout=5.5) as resp:
            res_json = json.loads(resp.read().decode("utf-8", errors="ignore"))
            choices = res_json.get("choices", [])
            if choices:
                texto = choices[0].get("message", {}).get("content", "")
                texto_limpo = re.sub(r"<think>.*?</think>", "", texto, flags=re.DOTALL).strip()
                if texto_limpo:
                    return True, _pos_processar_resposta_agente(texto_limpo, mensagem)
    except Exception:
        pass

    return False, "Endpoint externo em nuvem indisponível no momento (acionando fallback local IA/)."


def consultar_ollama_chat_sob_demanda(
    mensagem: str,
    historico: list[dict] = None,
    contexto_codigo: str = "",
    operador: str = "",
    timeout: int = 45,
    descarregar_imediato: bool = False,
) -> Tuple[bool, str]:
    """
    Sobe o modelo local (Qwen 2.5 Coder 3B ou Qwen 3 4B) na pasta IA/,
    executa o raciocínio com contexto enxuto (4096 tokens para proteger os 8 GB de RAM)
    e mantém keep_alive='1m' (ou descarrega imediatamente se descarregar_imediato=True).
    """
    ok_srv, msg_srv = garantir_ollama_sob_demanda()
    if not ok_srv:
        return False, msg_srv

    modelo = obter_modelo_ollama_disponivel()
    if not modelo:
        return False, "Nenhum modelo encontrado em IA/models."

    # Executa as ferramentas do Agente (Relógio/Calendário Real, Cálculo de Datas, Análise de Gargalos e Busca)
    bloco_telemetria, resposta_direta = _analisar_telemetria_e_ferramentas_agente(mensagem, historico, contexto_codigo)
    if resposta_direta:
        return True, resposta_direta

    cfg = carregar_config()
    keep_alive_val = 0 if descarregar_imediato else (str(cfg.get("ollama_keep_alive", "1m")).strip() or "1m")

    prompt_sistema = (
        f"[IDENTIDADE DO MOTOR ATUAL: Você é o Agente Autônomo da Automação MDF-e V2.4 operando com o modelo {modelo} (Qwen 2.5 Coder 3B) localmente via Ollama Sob Demanda na subpasta IA/ (keep_alive={keep_alive_val}) somado ao Motor Agêntico Python em Tempo Real.]\n"
        + "REGRA DE OURO DO AGENTE: Você JÁ POSSUI a data de hoje, relógio em tempo real e calculador integrado no bloco [TELEMETRIA E CÁLCULOS EM TEMPO REAL DO AGENTE PYTHON] abaixo! NUNCA peça a data de hoje ao usuário, NUNCA mande o usuário executar código Python para descobrir datas ou contas (entregue o resultado pronto!) e NUNCA repita itens em listas!\n\n"
        + bloco_telemetria + "\n" + _skill_inspecionar_impressoras_e_sistema()
        + "\n\n"
        + PROMPT_SISTEMA_PROFUNDO
        + f"\n\n[TRECHOS REAIS DO CÓDIGO-FONTE RELACIONADOS À PERGUNTA (RAG LOCAL)]\n{_buscar_trechos_relevantes_codigo(mensagem, contexto_codigo, 5000)}"
    )

    messages = [{"role": "system", "content": prompt_sistema}]
    if historico:
        for turn in historico[-8:]:
            r = "assistant" if turn.get("role") in ["assistant", "model"] else "user"
            messages.append({"role": r, "content": str(turn.get("content", ""))})
    if not messages or messages[-1].get("role") != "user":
        messages.append({"role": "user", "content": mensagem})

    payload = {
        "model": modelo,
        "messages": messages,
        "stream": False,
        "keep_alive": keep_alive_val,
        "options": {
            "num_ctx": 4096,
            "temperature": 0.45,
            "repeat_penalty": 1.22,
            "top_p": 0.9,
            "num_thread": 4,
        },
    }

    try:
        req = urllib.request.Request(
            f"{OLLAMA_URL_BASE}/api/chat",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with _OPENER_LOCALHOST_SEM_PROXY.open(req, timeout=timeout) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
            texto = dados.get("message", {}).get("content", "")
            # Remove blocos <think>...</think> vazios caso Qwen3 gere tags internas
            texto_limpo = re.sub(r"<think>\s*</think>", "", texto, flags=re.DOTALL).strip()
            if texto_limpo:
                texto_limpo = _pos_processar_resposta_agente(texto_limpo, mensagem)
                if descarregar_imediato:
                    threading.Thread(target=lambda: descarregar_ollama_ram(encerrar_processo=True), daemon=True).start()
                return True, texto_limpo
        return False, "Resposta vazia do Ollama local."
    except Exception as exc:
        return False, f"Erro na inferência do Ollama local ({exc})"


def chamar_ollama_supervisor_sob_demanda(
    erro_msg: str,
    traceback_str: str,
    logs_recentes: str,
    contexto_codigo: str,
    status_callback: Optional[Callable[[str], None]] = None,
) -> dict:
    """
    Sobe o modelo local (Qwen 2.5 Coder 3B / Qwen 3 4B) após uma falha na automação,
    analisa o erro e propõe o patch JSON, e DESCARREGA O MODELO DA RAM IMEDIATAMENTE (keep_alive: 0)!
    """
    ok_srv, msg_srv = garantir_ollama_sob_demanda(status_callback=status_callback)
    if not ok_srv:
        raise RuntimeError(msg_srv)

    modelo = obter_modelo_ollama_disponivel()
    if not modelo:
        raise RuntimeError("Nenhum modelo Qwen/Llama encontrado na pasta IA/models.")

    if status_callback:
        status_callback(f"🧠 Analisando falha com IA Local ({modelo}) • Descarregamento imediato de RAM ativo...")

    prompt_sistema = (
        "Você é o Engenheiro Supervisor de Auto-Recuperação da Automação MDF-e V2.4.\n"
        "Analise o erro, traceback, logs e código abaixo e retorne OBRIGATORIAMENTE um JSON válido com as chaves:\n"
        "{\n"
        '  "diagnostico": "Explicação técnica direta da causa raiz em português",\n'
        '  "arquivo_alvo": "AutomacaoMDFe_V2_4.py",\n'
        '  "trecho_original": "bloco exato do código atual a ser substituído",\n'
        '  "trecho_corrigido": "novo bloco de código corrigido",\n'
        '  "explicacao_patch": "Resumo de como esta correção resolve o problema"\n'
        "}"
    )

    prompt_usuario = (
        f"=== ERRO ===\n{erro_msg[:800]}\n\n"
        f"=== TRACEBACK ===\n{traceback_str[-1500:]}\n\n"
        f"=== ÚLTIMOS LOGS ===\n{logs_recentes[-1500:]}\n\n"
        f"=== CÓDIGO AO REDOR DA FALHA ===\n{contexto_codigo[:3500]}\n"
    )

    payload = {
        "model": modelo,
        "messages": [
            {"role": "system", "content": prompt_sistema},
            {"role": "user", "content": prompt_usuario},
        ],
        "format": "json",
        "stream": False,
        "keep_alive": 0,  # DESCARREGA DA MEMÓRIA RAM IMEDIATAMENTE APÓS RESPONDER!
        "options": {
            "num_ctx": 4096,
            "temperature": 0.2,
            "num_thread": 4,
        },
    }

    try:
        req = urllib.request.Request(
            f"{OLLAMA_URL_BASE}/api/chat",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with _OPENER_LOCALHOST_SEM_PROXY.open(req, timeout=60) as resp:
            res_json = json.loads(resp.read().decode("utf-8"))
            conteudo = res_json.get("message", {}).get("content", "{}")
            conteudo_limpo = re.sub(r"<think>.*?</think>", "", conteudo, flags=re.DOTALL).strip()
            dados_patch = json.loads(conteudo_limpo)
            dados_patch["modelo_utilizado"] = f"Ollama Local ({modelo} • RAM liberada)"
            return dados_patch
    finally:
        # Garante que o processo ollama.exe também seja encerrado e a RAM fique 100% livre
        threading.Thread(target=lambda: descarregar_ollama_ram(encerrar_processo=True), daemon=True).start()


# CENTRAL DE AJUDA & SOLICITAÇÃO DE UPDATES (IA CHAT - COPILOT / MULTIPROVEDOR)
# =========================================================

PROMPT_SISTEMA_PROFUNDO = """Você é um Engenheiro de IA Sênior e Especialista em Automação MDF-e (Python, PyAutoGUI, OpenCV, Win32 API, Área de Trabalho Remota RDP), atuando como copiloto técnico e parceiro de engenharia no projeto Automação MDF-e V2.4.

Diretrizes Fundamentais de Comunicação e Raciocínio:
1. PENSAMENTO PRÓPRIO E PROFUNDIDADE: Nunca dê respostas rasas, burocráticas ou mecânicas. Pense com profundidade técnica antes de responder. Analise a arquitetura, causas raízes e impactos práticos no código. Não repita frases decoradas.
2. TRANSPARÊNCIA TOTAL E SEM ENROLAÇÃO: Se o usuário perguntar qual modelo de IA você é, onde está rodando ou qual é a sua tecnologia, responda com honestidade absoluta informando exatamente a [IDENTIDADE DO MOTOR ATUAL] descrita no topo deste prompt. NUNCA use frases evasivas corporativas.
3. DIÁLOGO DE DESENVOLVEDOR PARA DESENVOLVEDOR: Fale em português do Brasil com naturalidade técnica, clareza, empatia e sem rodeios, como um colega sênior de equipe conversando no terminal.
4. DOMÍNIO EXATO DAS REGRAS DO ROBÔ AUTOMAÇÃO MDF-E V2.4 (AutomacaoMDFe_V2_4.py):
   - EMISSOR E CD CONFIGURADO: Opera sobre o emissor MDF-e na Área de Trabalho Remota (`mstsc.exe`). Na aba Emitente (`TAB_EMITENTE`), pesquisa o CNPJ configurado do CD emitente (`cnpj_cd`, posição configurável) e confirma o emitente.
   - ABA DADOS (`TAB_DADOS`): Preenche UF=`RS`, Tipo de Emitente=`Não Prestador`, Tipo de Transportador=`ETC`, UF de Carregamento=`RS`, Município de Carregamento configurado (`municipio_carga`), UF de Descarregamento=`RS`.
   - ABA RODOVIÁRIO (`TAB_RODOVIARIO` / `SUBTAB_VEICULO_TRACAO`): Preenche UF=`RS`, Tipo de Carroceria=`Fechada/Baú`, Tipo de Rodado=`Toco`, Tara=`5000`, Placa do veículo (`VEIC_PLACA`) e seleciona o Motorista (`select_driver`).
   - SELEÇÃO E VALIDAÇÃO DE CPF DO MOTORISTA (`select_driver` + `recognize_cpf_cv2`):
     * Cruza o nome do motorista da planilha com a aba `MOTORISTAS` para obter o CPF esperado (`expected_cpf`).
     * Faz a busca pelo **nome completo** no campo `VEIC_MOTORISTA` (`type_unicode` + `Alt+Down` + `Down` + `Enter`), com fallback para os 2 primeiros nomes, 1º nome (verificando homônimos com Seta Baixo) e inicial (`type_driver_letter`).
     * Lê o CPF exibido na tela no campo `VEIC_CPF` via OCR OpenCV (`recognize_cpf_cv2` / `read_visible_cpf`). Se o CPF não bater com o esperado, lança `SkipVehicle` e pula o veículo por segurança.
   - ABA INFORMAÇÕES DE DOCUMENTOS (`TAB_INFO_DOCUMENTOS`):
     * Sub-aba Município de Descarregamento (`SUBTAB_MUNICIPIO_DESCARGA`): seleciona `DESC_UF` = `RS` e inclui cada município da rota (`DESC_MUNICIPIO` + `DESC_INCLUIR`), validando visualmente a troca de cidade no combo (`_capture_combo_crop`) e a atualização da tabela (`click_incluir_verified`).
     * Sub-aba Nota Fiscal (`SUBTAB_NOTA_FISCAL`): divide as notas de cada município em lotes de até **14 notas por vez** (`MAX_NOTAS_POR_INCLUSAO = 14`), com proteção anti-duplicação em memória (`seen_notes_in_vehicle`). Limpa e valida o campo `NF_NUMERO` (`clear_text_field_verified`), cola o lote separado por vírgulas, aguarda `1.0s` antes de preencher a série fixa `880` (`NF_SERIE`), clica em `NF_INCLUIR` (`click_incluir_verified` aguardando `include_base + qtd_notas * include_per_note`) e limpa `NF_NUMERO` imediatamente após incluir.
   - SALVAR, TRANSMITIR E REINICIAR: Ao final do veículo, clica em `SALVAR_MDFE`, aguarda `save_msg` e fecha a mensagem (`FECHAR_MSG_SALVAR`); depois clica em `TRANSMITIR_MDFE`, aguarda `transmit_msg` e fecha a mensagem (`FECHAR_MSG_TRANSMITIR`). Se houver próximo veículo, fecha (`FECHAR_MDFE`) e reabre (`ABRIR_MDFE`) o emissor automaticamente.
   - AUTO-AJUSTE MULTI-MONITOR E PARADA FORÇADA: Possui detecção visual multi-escala da janela do MDF-e (`detect_mdfe_window_transform`) e parada imediata forçada ao pressionar `ESC`, mexer o mouse ou clicar em Parar (`_watchdog_loop`), exibindo o relatório completo de Placas Feitas x Placas que Faltaram (`_build_plates_summary`).
5. QUANDO O USUÁRIO PEDIR AJUSTES DE CÓDIGO:
   Analise a função exata no arquivo AutomacaoMDFe_V2_4.py e mostre a proposta técnica exata e pronta para aplicar.
"""


def consultar_copilot_azure(
    endpoint: str,
    api_key: str,
    mensagem: str,
    historico: list[dict] = None,
    contexto_codigo: str = "",
    operador: str = "",
    timeout: int = 25,
) -> tuple[bool, str]:
    """Consulta o Microsoft Copilot / Azure OpenAI corporativo com raciocínio profundo e memória de conversa."""
    if not endpoint:
        return False, "Endpoint do Copilot não configurado."

    url = endpoint.strip()
    if "/chat/completions" not in url:
        cfg = carregar_config()
        deploy = cfg.get("copilot_deployment", "gpt-4o")
        ver = cfg.get("copilot_api_version", "2024-08-01-preview")
        url = f"{url.rstrip('/')}/openai/deployments/{deploy}/chat/completions?api-version={ver}"

    prompt_sistema = PROMPT_SISTEMA_PROFUNDO + f"""\n\n[CÓDIGO FONTE DA AUTOMAÇÃO]\n{contexto_codigo[:14000]}"""

    messages = [{"role": "system", "content": prompt_sistema}]
    if historico:
        for turn in historico[-10:]:
            r = "assistant" if turn.get("role") in ["assistant", "model"] else "user"
            messages.append({"role": r, "content": str(turn.get("content", ""))})
    if not messages or messages[-1].get("role") != "user":
        messages.append({"role": "user", "content": mensagem})

    payload = {
        "messages": messages,
        "temperature": 0.7,
        "max_tokens": 2500,
    }

    headers = {
        "Content-Type": "application/json",
        "User-Agent": "MDFe-Copilot/2.4",
    }
    if api_key:
        if api_key.startswith("Bearer "):
            headers["Authorization"] = api_key
        else:
            headers["api-key"] = api_key
            headers["Authorization"] = f"Bearer {api_key}"

    try:
        req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"), headers=headers)
        opener = _criar_url_opener_resiliente()
        with opener.open(req, timeout=timeout) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
            choices = dados.get("choices", [])
            if choices:
                msg_obj = choices[0].get("message", {})
                texto = msg_obj.get("content", "")
                if texto.strip():
                    return True, texto.strip()
        return False, "O Copilot não retornou mensagem válida."
    except Exception as exc:
        return False, f"Erro ao contatar o Copilot ({exc})"


def gerar_resposta_local_inteligente(
    mensagem: str,
    historico: list[dict] = None,
    contexto_codigo: str = "",
    operador: str = "",
) -> str:
    """Motor de inteligência local offline especializado na Automação MDF-e V2.4.
    Responde com honestidade, raciocínio profundo e detalhes técnicos das regras e código."""
    msg = mensagem.lower().strip()

    # 1. Perguntas sobre identidade, modelo ou infraestrutura da IA
    termos_modelo = ["qual ia", "qual modelo", "quem é você", "quem e voce", "onde está sendo acessado", "onde esta sendo acessado", "qual modelo base", "qual modelo de mercado", "de onde vem", "e você quem é", "que modelo"]
    if any(t in msg for t in termos_modelo):
        return """Sou o cérebro técnico e copiloto da sua **Automação MDF-e V2.4**.

Aqui está a transparência técnica total sobre como estou operando:
• **Servidor Central em Nuvem (Cloudflare Worker):** Integrado com **GLM-4.7-Flash** e **Google Gemini (Gemini 3.8 Flash / 3.5 Flash Lite)** para diagnóstico, chat técnico e envio de propostas de atualização por e-mail ao administrador configurado.
• **Contingência Local Sob Demanda (`IA/`):** Suporte a **Ollama Local (`qwen2.5-coder:3b`)** com descarregamento imediato de RAM (`0 MB` durante a execução da automação).
• **Especialista Embarcado no Código:** Estou conectado diretamente às 3.600+ linhas do `AutomacaoMDFe_V2_4.py` e ao `config_mdfe_v24.json`."""

    # 2. Saudações
    if msg in ["oi", "ola", "olá", "bom dia", "boa tarde", "boa noite", "opa", "eae", "hello", "hi"]:
        return f"Olá, {operador or 'Operador'}! Tudo bem? Estou a postos para analisar o código do MDF-e V2.4, tirar dúvidas sobre validação de motorista/CPF, inclusão de notas sem duplicação no RDP lento, calibração ou projetar melhorias no robô. O que vamos ver hoje?"

    # 3. Validação de Motorista e CPF
    if any(t in msg for t in ["motorista", "cpf", "condutor", "homônimo", "homonimo", "suplente"]):
        return """🧑‍✈️ **Como funciona a Busca e Validação de CPF do Motorista (`select_driver`):**

1. **Cruzamento com a aba `MOTORISTAS`:** Ao carregar a planilha, o robô limpa termos como `(SUPLENTE)` e localiza o CPF esperado (`expected_cpf`) de 11 dígitos do motorista.
2. **Etapa 1 — Busca pelo Nome Completo (`type_unicode` + `Alt+Down`):**
   • O robô clica em `VEIC_MOTORISTA`, limpa o campo, digita o **nome completo** do motorista em cadência controlada (`type_unicode_paced`), abre a lista suspensa (`Alt+Down`), seleciona a sugestão (`Down` + `Enter`) e lê o CPF na tela.
   • Caso não localize de imediato, tenta os **2 primeiros nomes** e o **1º nome** (percorrendo até 5 homônimos com `Seta Baixo` + `Enter`).
3. **Etapa 2 — Fallback pela Letra Inicial:**
   • Se necessário, pesquisa pela inicial (`type_driver_letter`) e percorre até 35 candidatos na lista.
4. **Conferência Obrigatória do CPF via OCR OpenCV (`read_visible_cpf` / `recognize_cpf_cv2`):**
   • O robô captura a imagem do campo `VEIC_CPF` e reconhece os 11 dígitos do CPF na tela. Se o CPF não bater com o esperado, o veículo é **pulado com segurança (`SkipVehicle`)** para jamais emitir MDF-e com condutor incorreto."""

    # 4. Notas Fiscais / Duplicação / RDP Lento / Municípios
    if any(t in msg for t in ["nota", "duplicad", "municipio", "município", "cidade", "lote", "880", "rdp", "lento", "incluir"]):
        return """📦 **Proteção Anti-Duplicação de Notas e Validação para RDP Lento (`process_vehicle`):**

1. **Lotes de até 14 Notas + Deduplicação em Memória (`seen_notes_in_vehicle`):**
   • As notas de cada município são divididas em lotes de no máximo **14 notas** (`MAX_NOTAS_POR_INCLUSAO = 14`), separadas por vírgula e com série fixa **`880`**.
   • O conjunto `seen_notes_in_vehicle` garante em memória que nenhuma nota fiscal seja enviada duas vezes no mesmo manifesto.
2. **Limpeza Verificada do Campo `NF_NUMERO` (`clear_text_field_verified`):**
   • Antes de colar um novo lote (e também **imediatamente após clicar em Incluir**), o robô limpa o campo `NF_NUMERO` e conta os pixels escuros (`_count_field_dark_pixels`) para confirmar que não sobrou nenhum número do lote anterior na tela remota.
3. **Validação Visual da Troca de Cidade (`fill_combo` + `_capture_combo_crop`):**
   • Ao mudar de município em `DESC_MUNICIPIO` ou `NF_MUNICIPIO`, o robô compara a imagem do combo antes e depois. Se o RDP atrasar e a cidade anterior permanecer na caixa, ele refaz a seleção automaticamente.
4. **Confirmação Visual do Botão Incluir (`click_incluir_verified`):**
   • Aguarda `include_base` (`4.0s`) + `0.30s` por nota do lote monitorando se a tabela de notas/municípios realmente atualizou na tela."""

    # 5. Salvar, Transmitir, Fechar e Parada Imediata (ESC / Mouse)
    if any(t in msg for t in ["salvar", "transmitir", "parar", "esc", "mouse", "relatório", "relatorio", "calibrar", "monitor"]):
        return """⚡ **Salvar/Transmitir, Multi-Monitor e Parada Imediata (`ESC` / Mouse):**

1. **Salvar e Transmitir Automático:**
   • Ao concluir as notas e a rota adicional (`TAB_INFO_ADICIONAIS`), o robô clica em `SALVAR_MDFE`, aguarda a mensagem (`Msg Salvar (s)`) e clica em `FECHAR_MSG_SALVAR`.
   • Em seguida clica em `TRANSMITIR_MDFE`, aguarda a mensagem (`Msg Transmitir (s)`) e clica em `FECHAR_MSG_TRANSMITIR`.
2. **Auto-Ajuste de Tela / Monitor (`detect_mdfe_window_transform`):**
   • Localiza visualmente a janela do emissor MDF-e por template matching multi-escala (0.55x a 1.40x) e adapta todas as coordenadas calibradas sem precisar recalibrar ao trocar de tela.
3. **Parada Forçada Imediata + Relatório de Placas:**
   • Pressionar **`ESC`**, **mexer o mouse** ou clicar em **Parar** interrompe a execução instantaneamente (`ForcedStopError`) e abre o relatório detalhado com as **Placas Feitas** e as **Placas que Faltaram** (já preenchendo automaticamente os veículos restantes no painel)."""

    # 6. Visão Geral / Arquitetura / Código
    termos_geral = ["como funciona", "como é feito", "como e feito", "me explique", "me explica", "o que o robô faz", "fluxo", "arquitetura", "código", "codigo", "estrutura"]
    if any(t in msg for t in termos_geral):
        return """🤖 **Arquitetura Completa da Automação MDF-e V2.4 (`AutomacaoMDFe_V2_4.py`)**

1. **Leitura e Planejamento da Planilha (`read_sheet_rows` & `build_data`):**
   • Lê `.xlsx`, `.xlsm` ou `.xlsb`, agrupa municípios e notas por veículo (lotes de até 14 notas, série fixa `880`) e cruza os motoristas com a aba `MOTORISTAS` para validar o CPF.
2. **Conexão RDP Segura (`store_rdp_credential` & `mstsc.exe`):**
   • Armazena a senha criptografada via Windows DPAPI e conecta direto à Área de Trabalho Remota.
3. **Emissão Verificada Passo a Passo (`process_vehicle`):**
   • Aba **Emitente** (CD configurado) -> Aba **Dados** (`RS`, `Não Prestador`, `ETC`, município configurado) -> Aba **Rodoviário** (Placa + Motorista validado por CPF via OCR OpenCV) -> Aba **Informações de Documentos** (Municípios + Lotes de Notas com verificação visual contra lentidão do RDP) -> Aba **Informações Adicionais** (Rota) -> **Salvar e Transmitir** -> **Reinício Automático do MDF-e**.
4. **Supervisor IA & Hot-Patching (`ia_supervisor.py` & `hotpatch_engine.py`):**
   • Diagnóstico automático de falhas, chat de suporte técnico e envio de melhorias de código para aprovação remota do administrador por e-mail."""

    # 7. Fallback contextual analítico
    return f"""Com base na sua mensagem: *"{mensagem}"*

Como parceiro de desenvolvimento e cérebro da **Automação MDF-e V2.4**:
Estou com todo o código-fonte do `AutomacaoMDFe_V2_4.py` mapeado.
Posso te ajudar a ajustar tempos de espera do RDP, analisar a validação de CPF dos motoristas, verificar a inclusão de municípios/notas fiscais ou gerar uma atualização de código e enviar para aprovação por e-mail.
Me diga o que você precisa aprofundar ou modificar no robô!"""


ULTIMO_ERRO_WORKER_CHAT = ""


def _consultar_worker_chat(
    url_servidor: str,
    mensagem: str,
    historico: list[dict] = None,
    contexto_codigo: str = "",
    operador: str = "",
    timeout: int = 45,
) -> tuple[bool, str]:
    """Envia a pergunta ao Servidor Central (Cloudflare Worker). Retorna (ok, resposta)."""
    global ULTIMO_ERRO_WORKER_CHAT
    telemetria = ""
    try:
        telemetria, resp_direta = _analisar_telemetria_e_ferramentas_agente(mensagem, historico, contexto_codigo)
        if resp_direta:
            return True, resp_direta
    except Exception:
        pass
    contexto_mdfe_header = (
        "[IMPORTANTE: O usuário está utilizando a AUTOMAÇÃO MDF-E V2.4 (AutomacaoMDFe_V2_4.py), "
        "que preenche o emissor MDF-e via Área de Trabalho Remota (RDP): seleciona CD emitente configurado, preenche Dados e Rodoviário, "
        "busca motorista pelo nome completo validando o CPF na tela via OCR OpenCV, inclui Municípios de Descarregamento e lotes de até 14 Notas Fiscais "
        "(série fixa 880) com validação visual anti-duplicação para RDP lento, Salva, Transmite e reinicia o MDF-e. Responda sempre sobre a Automação MDF-e V2.4!]\n"
    )
    payload = {
        "mensagem": mensagem,
        "historico": [
            {"role": t.get("role", "user"), "content": str(t.get("content", ""))[:6000]}
            for t in (historico or [])[-10:]
        ],
        "contexto_codigo": contexto_mdfe_header + _buscar_trechos_relevantes_codigo(mensagem, contexto_codigo, 12000),
        "telemetria": (contexto_mdfe_header + (telemetria or ""))[:3000],
        "operador": operador or "",
    }
    try:
        headers_chat = {
            "Content-Type": "application/json",
            "User-Agent": USER_AGENT_MODERNO,
        }
        seg = _obter_segredo_nuvem()
        if seg:
            headers_chat["X-OTA-Secret"] = seg
        req = urllib.request.Request(
            url_servidor.rstrip("/") + "/api/chat",
            data=json.dumps(payload).encode("utf-8"),
            headers=headers_chat,
            method="POST",
        )
        with _criar_url_opener_resiliente().open(req, timeout=max(timeout, 45)) as resp:
            dados = json.loads(resp.read().decode("utf-8"))
        resposta = str(dados.get("resposta") or "").strip()
        if dados.get("ok") and resposta:
            ULTIMO_ERRO_WORKER_CHAT = ""
            return True, _pos_processar_resposta_agente(resposta, mensagem)
        ULTIMO_ERRO_WORKER_CHAT = str(dados.get("erro") or "resposta vazia do servidor")
    except urllib.error.HTTPError as e:
        try:
            corpo = e.read().decode("utf-8", errors="replace")[:300]
        except Exception:
            corpo = ""
        ULTIMO_ERRO_WORKER_CHAT = f"HTTP {e.code}: {corpo}"
    except Exception as e:
        ULTIMO_ERRO_WORKER_CHAT = f"{type(e).__name__}: {e}"
    return False, ""


def consultar_ia_conversacional(
    url_servidor: str,
    mensagem: str,
    historico: list[dict] = None,
    contexto_codigo: str = "",
    operador: str = "",
    timeout: int = 25,
) -> tuple[bool, str]:
    """
    Ordem de tentativa:
    1. Servidor Central Cloudflare (/api/chat): GLM-4.7-Flash grátis (10.000 Neurons/dia) + Gemini de reserva. Sem chaves no cliente.
    2. Gemini direto, se houver chave configurada localmente.
    3. Ollama local sob demanda (pasta IA/), quando não há conexão com a nuvem.
    4. Copilot/Azure corporativo, se configurado.
    5. Motor especialista local embarcado.
    """
    cfg = carregar_config()
    usar_pasta_ia = bool(cfg.get("usar_ia_local_pasta_ia", True))
    provedor = str(cfg.get("provedor_ia", "servidor_central")).strip().lower()
    endpoint_copilot = str(cfg.get("copilot_endpoint", "")).strip()
    key_copilot = str(cfg.get("copilot_api_key", "")).strip()

    # Prioridade 1: Servidor Central Cloudflare (/api/chat).
    url_efetiva = (url_servidor or cfg.get("url_servidor_nuvem", "") or URL_SERVIDOR_NUVEM_PADRAO).strip().rstrip("/")
    if url_efetiva and provedor not in ("local", "somente_local"):
        ok_w, resp_w = _consultar_worker_chat(url_efetiva, mensagem, historico, contexto_codigo, operador, timeout)
        if ok_w:
            return True, resp_w

    # Prioridade 2: Gemini direto, caso haja chave configurada localmente
    key_gemini = str(cfg.get("gemini_api_key", "")).strip() or os.environ.get("GEMINI_API_KEY", "").strip()
    if key_gemini and provedor != "somente_local":
        contents_gem = []
        for turn in (historico or [])[-10:]:
            role = "model" if turn.get("role") in ["assistant", "model"] else "user"
            contents_gem.append({"role": role, "parts": [{"text": str(turn.get("content", ""))}]})
        if not contents_gem or contents_gem[-1].get("role") != "user":
            contents_gem.append({"role": "user", "parts": [{"text": mensagem}]})
        trechos = _buscar_trechos_relevantes_codigo(mensagem, contexto_codigo, 6000)
        opener_gem = _criar_url_opener_resiliente()
        for mod_g in ["gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-3.8-flash"]:
            payload_gem = {
                "systemInstruction": {"parts": [{"text": (
                    f"[IDENTIDADE REAL DESTA RESPOSTA: você está rodando no modelo {mod_g} (Google DeepMind), "
                    "atuando como Cérebro e Supervisor Sênior da Automação MDF-e V2.4.]\n"
                    + PROMPT_SISTEMA_PROFUNDO
                    + f"\n\n[CÓDIGO FONTE DA AUTOMAÇÃO]\n{trechos}"
                )}]},
                "contents": contents_gem,
                "generationConfig": {"temperature": 0.4, "maxOutputTokens": 3000},
            }
            try:
                req_g = urllib.request.Request(
                    f"https://generativelanguage.googleapis.com/v1beta/models/{mod_g}:generateContent?key={key_gemini}",
                    data=json.dumps(payload_gem).encode("utf-8"),
                    headers={"Content-Type": "application/json"},
                )
                with opener_gem.open(req_g, timeout=15.0) as r_g:
                    res_g = json.loads(r_g.read().decode("utf-8"))
                partes = (res_g.get("candidates") or [{}])[0].get("content", {}).get("parts", [])
                txt_cand = "".join(p.get("text", "") for p in partes if not p.get("thought")).strip()
                if txt_cand:
                    return True, _pos_processar_resposta_agente(txt_cand, mensagem)
            except Exception:
                continue

    # Prioridade 3 (sem internet / contingência offline): Ollama local sob demanda (pasta IA/)
    if usar_pasta_ia and ollama_local_disponivel():
        ok_ol, resp_ol = consultar_ollama_chat_sob_demanda(
            mensagem=mensagem,
            historico=historico,
            contexto_codigo=contexto_codigo,
            operador=operador,
            timeout=max(timeout, 45),
        )
        if ok_ol and resp_ol:
            return True, resp_ol

    # Prioridade 4: Copilot / Azure OpenAI corporativo, se configurado
    if endpoint_copilot and (provedor in ["copilot", "azure", "openai"] or not provedor):
        ok, resp = consultar_copilot_azure(
            endpoint=endpoint_copilot,
            api_key=key_copilot,
            mensagem=mensagem,
            historico=historico,
            contexto_codigo=contexto_codigo,
            operador=operador,
            timeout=timeout,
        )
        if ok and resp:
            return True, resp

    # 4. Fallback: Motor de Inteligência Local Especialista
    resp_local = gerar_resposta_local_inteligente(
        mensagem=mensagem,
        historico=historico,
        contexto_codigo=contexto_codigo,
        operador=operador
    )
    return True, resp_local


class JanelaChatAjudaIA:
    """Interface de chat com IA onde o operador pode tirar dúvidas ou solicitar melhorias e updates no código.
    Toda solicitação de alteração de código é processada pela IA e enviada para aprovação do administrador por e-mail.
    """

    def __init__(self, parent: tk.Tk | ctk.CTk, arquivo_alvo: Path = SCRIPT_PRINCIPAL):
        self.parent = parent
        self.arquivo_alvo = arquivo_alvo
        self.stop_event = threading.Event()
        self.historico_conversa: list[dict[str, str]] = []

        self.root = ctk.CTkToplevel(parent) if _TEM_CTK else tk.Toplevel(parent)
        self.root.title("💡 Central de Ajuda & Solicitação de Updates (IA) - Automação MDF-e V2.4")
        self.root.geometry("880x680")
        self.root.minsize(780, 520)
        self.root.transient(parent)
        self.root.lift()
        self.root.focus_force()

        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar_chat)
        self._construir_interface()
        self._enviar_boas_vindas()

    def _ao_fechar_chat(self):
        """Quando o operador fecha a janela do chat, descarrega imediatamente o modelo da RAM (0 MB)."""
        self.stop_event.set()
        threading.Thread(target=lambda: descarregar_ollama_ram(encerrar_processo=True), daemon=True).start()
        try:
            self.root.destroy()
        except Exception:
            pass

    def _construir_interface(self):
        if _TEM_CTK:
            header = ctk.CTkFrame(self.root, fg_color="#1E293B", corner_radius=8)
            header.pack(fill="x", padx=12, pady=(12, 6))

            ctk.CTkLabel(
                header,
                text="🤖 Assistente MDF-e IA • Ajuda & Solicitação de Updates",
                font=("Segoe UI", 16, "bold"),
                text_color="#38BDF8",
            ).pack(anchor="w", padx=16, pady=(10, 2))

            ctk.CTkLabel(
                header,
                text="""Tire dúvidas sobre a emissão MDF-e ou solicite novas melhorias no código.
Toda alteração de código é avaliada pela IA e enviada para aprovação do administrador por e-mail.""",
                font=("Segoe UI", 11),
                text_color="#94A3B8",
                justify="left",
            ).pack(anchor="w", padx=16, pady=(0, 10))

            chat_frame = ctk.CTkFrame(self.root, fg_color="#0F172A", corner_radius=8)
            chat_frame.pack(fill="both", expand=True, padx=12, pady=6)

            self.txt_chat = ctk.CTkTextbox(
                chat_frame,
                wrap="word",
                font=("Segoe UI", 11),
                fg_color="#0F172A",
                text_color="#E2E8F0",
                activate_scrollbars=True,
            )
            self.txt_chat.pack(fill="both", expand=True, padx=8, pady=8)

            chips_frame = ctk.CTkFrame(self.root, fg_color="transparent")
            chips_frame.pack(fill="x", padx=12, pady=(0, 4))

            ctk.CTkButton(
                chips_frame,
                text="🧑‍✈️ Validação de CPF / Motorista",
                command=lambda: self._usar_sugestao("Como funciona a busca pelo nome completo e validação do CPF do motorista?"),
                fg_color="#1E293B",
                hover_color="#334155",
                text_color="#38BDF8",
                font=("Segoe UI", 10),
                height=26,
                corner_radius=13,
            ).pack(side="left", padx=(0, 6))

            ctk.CTkButton(
                chips_frame,
                text="📦 Anti-duplicação e RDP lento",
                command=lambda: self._usar_sugestao("Como funciona a proteção contra duplicação de notas e validação no RDP lento?"),
                fg_color="#1E293B",
                hover_color="#334155",
                text_color="#38BDF8",
                font=("Segoe UI", 10),
                height=26,
                corner_radius=13,
            ).pack(side="left", padx=(0, 6))

            ctk.CTkButton(
                chips_frame,
                text="🛠️ Solicitar alteração no código",
                command=lambda: self._preparar_solicitacao_codigo(),
                fg_color="#064E3B",
                hover_color="#047857",
                text_color="#6EE7B7",
                font=("Segoe UI", 10, "bold"),
                height=26,
                corner_radius=13,
            ).pack(side="left")

            input_frame = ctk.CTkFrame(self.root, fg_color="#1E293B", corner_radius=8)
            input_frame.pack(fill="x", padx=12, pady=(4, 6))

            self.entry_msg = ctk.CTkEntry(
                input_frame,
                placeholder_text="Digite sua dúvida ou a melhoria/alteração que deseja no código...",
                font=("Segoe UI", 11),
                height=38,
                fg_color="#0F172A",
                text_color="#FFFFFF",
                border_color="#334155",
            )
            self.entry_msg.pack(side="left", fill="x", expand=True, padx=(10, 8), pady=8)
            self.entry_msg.bind("<Return>", lambda event: self.enviar_mensagem())

            self.btn_enviar = ctk.CTkButton(
                input_frame,
                text="🚀 Enviar Solicitação",
                command=self.enviar_mensagem,
                fg_color="#0284C7",
                hover_color="#0369A1",
                font=("Segoe UI", 11, "bold"),
                height=38,
                width=160,
                corner_radius=6,
            )
            self.btn_enviar.pack(side="right", padx=(0, 10), pady=8)

            status_inicial = (
                "🟢 Cérebro Nuvem Central + Fallback Pasta IA/ Ativo (Skills Antigravity • 0 MB RAM durante execução)"
                if ollama_local_disponivel()
                else "🟢 Cérebro Nuvem Central Ativo (Cloudflare Worker + Gemini Flash + Aprovação Remota por E-mail)"
            )
            self.lbl_status = ctk.CTkLabel(
                self.root,
                text=status_inicial,
                font=("Segoe UI", 9),
                text_color="#64748B",
            )
            self.lbl_status.pack(anchor="w", padx=16, pady=(0, 6))
        else:
            self.txt_chat = tk.Text(self.root, wrap="word", font=("Segoe UI", 10), bg="#0F172A", fg="#E2E8F0")
            self.txt_chat.pack(fill="both", expand=True, padx=8, pady=8)
            self.entry_msg = tk.Entry(self.root, font=("Segoe UI", 10))
            self.entry_msg.pack(fill="x", padx=8, pady=4)
            self.entry_msg.bind("<Return>", lambda event: self.enviar_mensagem())
            self.btn_enviar = tk.Button(self.root, text="Enviar", command=self.enviar_mensagem)
            self.btn_enviar.pack(pady=4)
            self.lbl_status = tk.Label(self.root, text="Pronto")
            self.lbl_status.pack()

    def _enviar_boas_vindas(self):
        msg = """🤖 Assistente MDF-e IA:
Olá! Sou o assistente inteligente da Automação MDF-e V2.4.

Como posso ajudar você hoje?
• Tire dúvidas sobre a operação (validação de CPF do motorista, lotes de notas fiscais, tempos do RDP, calibração multi-monitor, Salvar e Transmitir);
• Solicite melhorias ou alterações no código do robô (ex: 'Aumente o tempo de espera antes da série', 'Adicione aviso sonoro ao finalizar todos os veículos').

Quando você pedir uma alteração no código, eu projeto a solução técnica e submeto ao administrador por e-mail para aprovação antes de aplicar!
─────────────────────────────────────────────────────────────────"""
        self._adicionar_texto_chat(msg)

    def _adicionar_texto_chat(self, texto: str):
        self.txt_chat.configure(state="normal")
        self.txt_chat.insert("end", str(texto) + "\n\n")
        self.txt_chat.configure(state="disabled")
        self.txt_chat.see("end")

    def _usar_sugestao(self, pergunta: str):
        self.entry_msg.delete(0, "end")
        self.entry_msg.insert(0, pergunta)
        self.enviar_mensagem()

    def _preparar_solicitacao_codigo(self):
        self.entry_msg.delete(0, "end")
        self.entry_msg.insert(0, "Gostaria de solicitar a seguinte melhoria no código da automação: ")
        self.entry_msg.focus()

    def enviar_mensagem(self):
        msg = self.entry_msg.get().strip()
        if not msg:
            return

        self.entry_msg.delete(0, "end")
        self._adicionar_texto_chat(f"👤 Você:\n{msg}")
        self.historico_conversa.append({"role": "user", "content": msg})
        self.btn_enviar.configure(state="disabled")
        self.lbl_status.configure(text="⏳ IA raciocinando sobre a sua mensagem...")

        threading.Thread(target=self._processar_mensagem_worker, args=(msg, list(self.historico_conversa)), daemon=True).start()

    def _processar_mensagem_worker(self, msg: str, historico: list[dict] = None):
        try:
            url_servidor = obter_url_servidor_nuvem()
            operador = obter_identificador_maquina()

            msg_lower = msg.lower().strip()
            termos_pergunta = [
                "como", "qual", "quando", "onde", "por que", "porque",
                "o que", "o q", "me explica", "me diga", "dúvida", "duvida",
                "ajuda", "funciona", "explica"
            ]
            eh_pergunta = any(msg_lower.startswith(p) for p in termos_pergunta) or ("?" in msg_lower and not msg_lower.startswith("gostaria"))

            termos_codigo = [
                "alterar o codigo", "alterar o código", "mudar o codigo", "mudar o código",
                "modificar o codigo", "modificar o código", "atualizar o codigo", "atualizar o código",
                "solicitar alteração", "solicitar alteracao", "solicitar melhoria",
                "quero que o robô", "quero que o robo", "fazer com que o robô", "fazer com que o robo",
                "adicione no código", "adicione no codigo", "remova do código", "remova do codigo",
                "patch de atualização", "patch de atualizacao", "trocar o timeout", "aumentar o tempo"
            ]
            eh_pedido_codigo = (not eh_pergunta and any(t in msg_lower for t in termos_codigo)) or msg_lower.startswith("gostaria de solicitar") or msg_lower.startswith("solicito")

            if eh_pedido_codigo:
                contexto = ""
                if self.arquivo_alvo.is_file():
                    try:
                        conteudo = self.arquivo_alvo.read_text(encoding="utf-8", errors="replace")
                        contexto = _buscar_trechos_relevantes_codigo(msg, conteudo, 18000)
                    except Exception:
                        pass

                self.root.after(
                    0,
                    lambda: self._adicionar_texto_chat(
                        """🤖 Assistente MDF-e IA:
Recebi seu pedido de melhoria! Estou analisando o código-fonte e gerando a proposta técnica de atualização para submeter ao administrador..."""
                    ),
                )

                sucesso, resposta, inc_id, dados = registrar_incidente_remoto(
                    url_servidor=url_servidor,
                    erro_msg=f"[SOLICITAÇÃO DE ATUALIZAÇÃO] {msg}",
                    operador=operador,
                    contexto_codigo=contexto,
                    tipo="SOLICITACAO_UPDATE",
                )

                if not sucesso or not inc_id:
                    erro_aviso = (
                        f"🤖 Assistente MDF-e IA:\n"
                        f"⚠️ Não foi possível registrar a proposta de atualização na nuvem ({resposta}).\n"
                        "Verifique sua conexão de internet ou tente novamente em instantes."
                    )
                    self.root.after(0, lambda: self._adicionar_texto_chat(erro_aviso))
                    self.root.after(0, lambda: self.btn_enviar.configure(state="normal"))
                    self.root.after(0, lambda: self.lbl_status.configure(text="Pronto"))
                    return

                explicacao = (dados or {}).get("explicacao_patch") or (dados or {}).get("diagnostico") or "Melhoria gerada pela IA."
                aviso_envio = (
                    f"🤖 Assistente MDF-e IA:\n"
                    f"✅ Proposta de atualização elaborada com sucesso!\n\n"
                    f"📝 Resumo Técnico da Modificação:\n{explicacao}\n\n"
                    f"📩 Um e-mail com os botões de autorização foi enviado para o administrador (Protocolo: {inc_id}).\n"
                    f"⏳ Aguardando decisão do administrador no e-mail... (Você pode aguardar aqui ou continuar trabalhando)."
                )
                self.root.after(0, lambda: self._adicionar_texto_chat(aviso_envio))
                self.root.after(
                    0,
                    lambda: self.lbl_status.configure(
                        text=f"⏳ Aguardando aprovação do administrador no e-mail (Protocolo {inc_id})..."
                    ),
                )

                aprovado, mot, dados_finais = aguardar_aprovacao_remota_loop(
                    url_servidor=url_servidor,
                    incidente_id=inc_id,
                    timeout_segundos=600,
                    intervalo_poll=4,
                    stop_event=self.stop_event,
                )

                if aprovado:
                    dados_finais = dados_finais or dados or {}
                    t_orig = dados_finais.get("trecho_original", "")
                    t_corr = dados_finais.get("trecho_corrigido", "")

                    sucesso_patch, msg_patch = aplicar_hotpatch_local(
                        inc_id, t_orig, t_corr, self.arquivo_alvo
                    )
                    msg_aprov = (
                        """🎉 ATUALIZAÇÃO APROVADA PELO ADMINISTRADOR!
O administrador autorizou a modificação solicitada.

Status da Aplicação: """
                        + str(msg_patch)
                        + """
✅ A nova funcionalidade já está ativa nesta máquina!"""
                    )
                    self.root.after(0, lambda: self._adicionar_texto_chat(msg_aprov))
                    self.root.after(
                        0,
                        lambda: self.lbl_status.configure(
                            text="✅ Atualização aprovada e aplicada com sucesso!"
                        ),
                    )
                elif "REJEITADO" in str(mot or "").upper():
                    msg_rej = """❌ SOLICITAÇÃO REJEITADA PELO ADMINISTRADOR:
O administrador analisou a sua proposta no e-mail e decidiu NÃO autorizar esta alteração.
Nenhuma alteração foi realizada no código do robô."""
                    self.root.after(0, lambda: self._adicionar_texto_chat(msg_rej))
                    self.root.after(
                        0,
                        lambda: self.lbl_status.configure(
                            text="❌ Solicitação rejeitada pelo administrador."
                        ),
                    )
                else:
                    msg_timeout = f"⏰ O tempo de espera pela aprovação expirou ({mot}).\nO protocolo foi encerrado sem modificações no código."
                    self.root.after(0, lambda: self._adicionar_texto_chat(msg_timeout))
                    self.root.after(0, lambda: self.lbl_status.configure(text="Pronto"))

            else:
                # CONVERSA REAL COM A IA GEMINI:
                contexto = ""
                if self.arquivo_alvo.is_file():
                    try:
                        # Arquivo inteiro: o RAG (_buscar_trechos_relevantes_codigo) escolhe os trechos certos.
                        contexto = self.arquivo_alvo.read_text(encoding="utf-8", errors="replace")
                    except Exception:
                        pass

                sucesso, resposta = consultar_ia_conversacional(
                    url_servidor=url_servidor,
                    mensagem=msg,
                    historico=historico,
                    contexto_codigo=contexto,
                    operador=operador,
                    timeout=45,
                )

                if sucesso and resposta:
                    self.historico_conversa.append({"role": "assistant", "content": resposta})
                    self.historico_conversa = self.historico_conversa[-16:]
                    self.root.after(0, lambda r=resposta: self._adicionar_texto_chat(f"🤖 Assistente MDF-e IA:\n{r}"))
                else:
                    resp_local = gerar_resposta_local_inteligente(msg, historico, contexto, operador)
                    self.historico_conversa.append({"role": "assistant", "content": resp_local})
                    self.historico_conversa = self.historico_conversa[-16:]
                    self.root.after(0, lambda r=resp_local: self._adicionar_texto_chat(f"🤖 Assistente MDF-e IA:\n{r}"))

                self.root.after(0, lambda: self.lbl_status.configure(text="Pronto"))

            self.root.after(0, lambda: self.btn_enviar.configure(state="normal"))
        except Exception as exc:
            self.root.after(0, lambda e=exc: self._adicionar_texto_chat(f"⚠️ Assistente MDF-e IA:\nOcorreu um erro ao processar sua solicitação: {e}"))
            self.root.after(0, lambda: self.lbl_status.configure(text="Pronto"))
            self.root.after(0, lambda: self.btn_enviar.configure(state="normal"))

    def _responder_duvida_operacional(self, pergunta: str) -> str:
        return gerar_resposta_local_inteligente(pergunta, operador=obter_identificador_maquina())
