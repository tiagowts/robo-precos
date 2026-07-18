"""
ROBÔ DE PREÇOS - GRUPO DE PROMOÇÕES
=====================================
Roda automaticamente via GitHub Actions todo dia às 08h e 18h.

Funciona em 3 passos:
1. Lê os produtos da planilha Google Sheets
2. Busca os preços no Mercado Livre e AliExpress
3. Atualiza a planilha com os preços + histórico + notificações
"""

import os
import json
import re
import time
from datetime import datetime, timezone, timedelta

import requests
import gspread
from oauthlib.oauth2 import BackendApplicationClient
from requests_oauthlib import OAuth2Session

# Tenta importar cloudscraper (opcional - só para AliExpress)
try:
    import cloudscraper
    HAS_CLOUDSCRAPER = True
except ImportError:
    HAS_CLOUDSCRAPER = False

try:
    from config import *
except ImportError:
    from google_sheets.secrets import *


# ============================================================
# CONFIGURAÇÕES DA PLANILHA
# ============================================================
SHEET_NAME = "Produtos"
HISTORY_SHEET_NAME = "Historico"
DATA_START_ROW = 7  # dados começam na linha 7

# Mapeamento de colunas (1 = A)
COL_CATEGORIA = 2
COL_PRODUTO = 3
COL_LINK = 4
COL_PLATAFORMA = 5
COL_DISPONIBILIDADE = 6
COL_PRECO_ATUAL = 7
COL_MENOR_PRECO = 8
COL_MEDIA = 9
COL_ALERTA = 10
COL_MLB_ID = 11  # coluna K

TZ_BR = timezone(timedelta(hours=-3))


# ============================================================
# 1. GOOGLE SHEETS
# ============================================================
def conectar_google_sheets():
    """Conecta na planilha usando a conta de serviço do Google Cloud."""
    try:
        gc = gspread.service_account(filename=GOOGLE_CREDENTIALS_JSON)
        ss = gc.open_by_key(SHEET_ID)
        return ss
    except Exception as e:
        print(f"[ERRO] Falha ao conectar no Google Sheets: {e}")
        # Tenta pela variável de ambiente (GitHub Actions)
        creds_json = os.environ.get("GOOGLE_CREDENTIALS")
        if creds_json:
            creds_dict = json.loads(creds_json)
            gc = gspread.service_account_from_dict(creds_dict)
            ss = gc.open_by_key(SHEET_ID)
            return ss
        raise


def ler_produtos(ss):
    """Lê todos os produtos da planilha."""
    sheet = ss.worksheet(SHEET_NAME)
    registros = sheet.get_all_values()
    produtos = []

    for i, row in enumerate(registros):
        linha = i + 1
        if linha < DATA_START_ROW:
            continue

        nome = (row[COL_PRODUTO - 1] if len(row) >= COL_PRODUTO else "").strip()
        link = (row[COL_LINK - 1] if len(row) >= COL_LINK else "").strip()
        plataforma = (row[COL_PLATAFORMA - 1] if len(row) >= COL_PLATAFORMA else "").strip()

        if not nome or not link or not plataforma:
            continue

        mlb_id_raw = row[COL_MLB_ID - 1] if len(row) >= COL_MLB_ID else ""

        produtos.append({
            "linha": linha,
            "categoria": (row[COL_CATEGORIA - 1] if len(row) >= COL_CATEGORIA else "").strip(),
            "nome": nome,
            "link": link,
            "plataforma": plataforma,
            "mlb_id": (mlb_id_raw or "").strip()
        })

    return produtos


def atualizar_preco(sheet, linha, preco, disponivel, alerta=""):
    """Atualiza o preço e disponibilidade de um produto na planilha."""
    sheet.update_cell(linha, COL_DISPONIBILIDADE, disponivel)
    if preco:
        sheet.update_cell(linha, COL_PRECO_ATUAL, preco)

        # Menor preço histórico
        menor_atual = sheet.cell(linha, COL_MENOR_PRECO).value
        if not menor_atual or not menor_atual.strip():
            sheet.update_cell(linha, COL_MENOR_PRECO, preco)
        else:
            try:
                if preco < float(menor_atual):
                    sheet.update_cell(linha, COL_MENOR_PRECO, preco)
            except ValueError:
                sheet.update_cell(linha, COL_MENOR_PRECO, preco)

        if alerta:
            sheet.update_cell(linha, COL_ALERTA, alerta)


def registrar_historico(ss, produtos):
    """Adiciona os preços de hoje na aba Historico."""
    try:
        hist = ss.worksheet(HISTORY_SHEET_NAME)
    except gspread.WorksheetNotFound:
        hist = ss.add_worksheet(HISTORY_SHEET_NAME, 1000, 4)
        hist.append_row(["Data", "Produto", "Preco", "Plataforma"])
        hist.freeze_rows = 1

    hoje = datetime.now(TZ_BR).strftime("%Y-%m-%d %H:%M")
    data_simples = datetime.now(TZ_BR).strftime("%Y-%m-%d")

    # Verifica se já tem registro hoje
    registros = hist.get_all_values()
    for r in registros[1:]:
        if len(r) > 0 and r[0].startswith(data_simples):
            print("[INFO] Histórico já registrado hoje. Pulando.")
            return

    for p in produtos:
        if p.get("preco"):
            hist.append_row([hoje, p["nome"], p["preco"], p["plataforma"]])


def recalcular_metricas(ss, produtos):
    """Recalcula menor preço e média de cada produto baseado no histórico."""
    try:
        hist = ss.worksheet(HISTORY_SHEET_NAME)
    except gspread.WorksheetNotFound:
        return

    registros = hist.get_all_values()
    sheet = ss.worksheet(SHEET_NAME)

    for p in produtos:
        precos = []
        for r in registros[1:]:
            if len(r) >= 3 and r[1] == p["nome"]:
                try:
                    precos.append(float(r[2]))
                except ValueError:
                    pass

        if not precos:
            continue

        menor = min(precos)
        media = round(sum(precos) / len(precos), 2)
        atual = precos[-1]

        sheet.update_cell(p["linha"], COL_MENOR_PRECO, menor)
        sheet.update_cell(p["linha"], COL_MEDIA, media)

        if atual < media * 0.9:
            sheet.update_cell(p["linha"], COL_ALERTA, f"🔥 PROMOÇÃO! R$ {atual}")
            p["promocao"] = True
            p["media"] = media
        else:
            sheet.update_cell(p["linha"], COL_ALERTA, "Preço Normal")
            p["promocao"] = False


# ============================================================
# 2. MERCADO LIVRE - API OFICIAL COM OAUTH
# ============================================================
TOKEN_URL = "https://api.mercadolibre.com/oauth/token"
API_BASE = "https://api.mercadolibre.com"


def renovar_token_ml():
    """Renova o access token usando o refresh token."""
    dados = {
        "grant_type": "refresh_token",
        "client_id": ML_CLIENT_ID,
        "client_secret": ML_CLIENT_SECRET,
        "refresh_token": ML_REFRESH_TOKEN
    }
    resp = requests.post(TOKEN_URL, data=dados)
    if resp.status_code == 200:
        token = resp.json()
        print("[ML] Token renovado com sucesso!")
        return token["access_token"]
    else:
        print(f"[ML] Erro ao renovar token: {resp.status_code} - {resp.text}")
        return None


def extrair_mlb_id(link, mlb_id_coluna):
    """Extrai o MLB ID do link ou da coluna K."""
    if mlb_id_coluna:
        apenas_digitos = re.sub(r"\D", "", mlb_id_coluna)
        if apenas_digitos:
            return "MLB" + apenas_digitos

    # Tenta wid=MLB... (query param)
    match = re.search(r"wid=MLB(\d{7,})", link, re.IGNORECASE)
    if match:
        return "MLB" + match.group(1)

    # Tenta /p/MLB... ou /MLB... (path)
    match = re.search(r"/p?/?MLB[_-]?(\d{7,})", link, re.IGNORECASE)
    if match:
        return "MLB" + match.group(1)

    # Tenta MLB... genérico
    match = re.search(r"MLB[U_-]?(\d{7,})", link, re.IGNORECASE)
    if match:
        return "MLB" + match.group(1)

    return None


def buscar_preco_mercadolivre(mlb_id, produto_link=None):
    """Busca o preço do Mercado Livre extraindo da página do produto."""
    # Usa o link do produto da planilha se disponível, senão monta a URL padrão
    urls = []
    if produto_link and "mercadolivre.com.br" in produto_link:
        urls.append(produto_link.split("?")[0])  # limpa params de tracking
    urls.append(f"https://www.mercadolivre.com.br/p/{mlb_id}")
    urls.append(f"https://www.mercadolivre.com.br/MLB-{mlb_id.replace('MLB', '')}-_JM")

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept-Language": "pt-BR,pt;q=0.9",
    }

    html = None
    for url in urls:
        try:
            resp = requests.get(url, headers=headers, timeout=15)
            if resp.status_code == 200 and len(resp.text) > 1000:
                html = resp.text
                break
        except Exception:
            pass

    # Se requests falhou, tenta cloudscraper (dribla proteções)
    if not html and HAS_CLOUDSCRAPER:
        scraper = cloudscraper.create_scraper(
            browser={"browser": "chrome", "platform": "windows", "desktop": True}
        )
        for url in urls:
            try:
                resp = scraper.get(url, timeout=30)
                if resp.status_code == 200 and len(resp.text) > 1000:
                    html = resp.text
                    break
            except Exception:
                pass

    if not html:
        print(f"[ML] Página não acessível para {mlb_id}")
        return {"preco": None, "disponivel": False}

    preco = None

    # Estratégia 1: JSON-LD
    match = re.search(
        r'<script[^>]*type="application/ld\+json"[^>]*>([\s\S]*?)</script>', html
    )
    if match:
        try:
            dados = json.loads(match.group(1))
            if "offers" in dados and "price" in dados["offers"]:
                preco = float(dados["offers"]["price"])
        except Exception:
            pass

    # Estratégia 2: <meta itemprop="price">
    if not preco:
        match = re.search(r'<meta\s+itemprop="price"\s+content="([\d.]+)"', html)
        if match:
            preco = float(match.group(1))

    # Estratégia 3: "price":123.45 no HTML
    if not preco:
        match = re.search(r'"price"\s*:\s*([\d.]+)', html)
        if match:
            preco = float(match.group(1))

    # Estratégia 4: andes-money-amount__fraction
    if not preco:
        matches = re.findall(r'andes-money-amount__fraction[^>]*>([\d.]+)<', html)
        if matches:
            preco = float(matches[0].replace(".", ""))

    # Estratégia 5: R$ no texto
    if not preco:
        match = re.search(r'R\$\s*([\d.,]+)', html)
        if match:
            val = match.group(1).replace(".", "").replace(",", ".")
            preco = float(val)

    disponivel = "product-not-found" not in html and "404" not in html[:500]

    if preco:
        return {"preco": preco, "disponivel": disponivel}
    else:
        print(f"[ML] Não conseguiu extrair preço de {mlb_id}")
        return {"preco": None, "disponivel": False}


# ============================================================
# 3. ALIEXPRESS - CLOSUDSCRAPER / API
# ============================================================
def extrair_item_id_aliexpress(link):
    """Extrai o ID do produto do link do AliExpress."""
    match = re.search(r"/item/(\d{10,})", link)
    if match:
        return match.group(1)
    match = re.search(r"/(\d{10,})\.html", link)
    if match:
        return match.group(1)
    # Tenta seguir redirect
    try:
        resp = requests.get(link, allow_redirects=True, timeout=15,
                            headers={"User-Agent": "Mozilla/5.0"})
        match = re.search(r"/(\d{10,})\.html", resp.url)
        if match:
            return match.group(1)
    except Exception:
        pass
    return None


def buscar_preco_aliexpress_scraper(item_id, link):
    """Tenta extrair o preço do AliExpress usando cloudscraper."""
    if not HAS_CLOUDSCRAPER:
        print("[ALI] cloudscraper não instalado. Use: pip install cloudscraper")
        return None

    scraper = cloudscraper.create_scraper(
        browser={"browser": "chrome", "platform": "windows", "desktop": True}
    )

    url = f"https://pt.aliexpress.com/item/{item_id}.html"

    try:
        resp = scraper.get(url, timeout=30)
        if resp.status_code != 200:
            print(f"[ALI] HTTP {resp.status_code} para {item_id}")
            return None

        html = resp.text

        # Estratégia 1: JSON-LD
        match = re.search(
            r'<script[^>]*type="application/ld\+json"[^>]*>([\s\S]*?)</script>', html
        )
        if match:
            try:
                dados = json.loads(match.group(1))
                if "offers" in dados and "price" in dados["offers"]:
                    return float(dados["offers"]["price"])
            except Exception:
                pass

        # Estratégia 2: price no script
        match = re.search(r'"skuPrice"\s*:\s*"([\d.]+)"', html)
        if match:
            return float(match.group(1))

        match = re.search(r'"minPrice"\s*:\s*([\d.]+)', html)
        if match:
            return float(match.group(1))

        match = re.search(r'"price"\s*:\s*([\d.]+)', html)
        if match:
            return float(match.group(1))

        # Estratégia 3: R$ no HTML
        match = re.search(r'R\$\s*([\d.,]+)', html)
        if match:
            val = match.group(1).replace(".", "").replace(",", ".")
            return float(val)

        print(f"[ALI] Não conseguiu extrair preço de {item_id}")
        return None

    except Exception as e:
        print(f"[ALI] Erro ao acessar {item_id}: {e}")
        return None


def buscar_preco_aliexpress_api(item_id):
    """Usa API paga do AliExpress (RapidAPI) se configurada."""
    if not ALIEXPRESS_API_KEY:
        return None

    url = "https://aliexpress-datahub.p.rapidapi.com/item_detail"
    headers = {
        "x-rapidapi-key": ALIEXPRESS_API_KEY,
        "x-rapidapi-host": "aliexpress-datahub.p.rapidapi.com"
    }
    params = {"itemId": item_id}

    try:
        resp = requests.get(url, headers=headers, params=params, timeout=15)
        if resp.status_code == 200:
            data = resp.json()
            return data.get("price") or data.get("salePrice")
    except Exception as e:
        print(f"[ALI-API] Erro: {e}")

    return None


def buscar_preco_aliexpress(item_id, link):
    """Tenta todas as estratégias para o AliExpress."""
    # Tenta API paga primeiro (se configurada)
    preco = buscar_preco_aliexpress_api(item_id)
    if preco:
        return preco

    # Depois tenta cloudscraper
    preco = buscar_preco_aliexpress_scraper(item_id, link)
    if preco:
        return preco

    return None


# ============================================================
# 4. NOTIFICAÇÕES
# ============================================================
def enviar_notificacao(mensagem):
    """Envia mensagem para Discord, Telegram e/ou WhatsApp."""
    agora = datetime.now(TZ_BR).strftime("%d/%m/%Y %H:%M")
    texto = f"🤖 *Robô de Preços*\n{agora}\n\n{mensagem}"

    if DISCORD_WEBHOOK_URL:
        try:
            payload = {"content": texto.replace("*", "**")}
            requests.post(DISCORD_WEBHOOK_URL, json=payload, timeout=10)
            print("[NOTIF] Discord: OK")
        except Exception as e:
            print(f"[NOTIF] Discord erro: {e}")

    if TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID:
        try:
            url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
            payload = {"chat_id": TELEGRAM_CHAT_ID, "text": texto, "parse_mode": "Markdown"}
            requests.post(url, json=payload, timeout=10)
            print("[NOTIF] Telegram: OK")
        except Exception as e:
            print(f"[NOTIF] Telegram erro: {e}")

    if WHATSAPP_API_URL:
        try:
            payload = {"message": texto}
            requests.post(WHATSAPP_API_URL, json=payload, timeout=10)
            print("[NOTIF] WhatsApp: OK")
        except Exception as e:
            print(f"[NOTIF] WhatsApp erro: {e}")


def notificar_promocoes(promocoes):
    """Formata e envia notificação de promoções."""
    if not promocoes:
        return

    msg = "🔥 *PROMOÇÕES ENCONTRADAS!*\n\n"
    for p in promocoes:
        msg += f"• *{p['nome']}*\n"
        msg += f"  Preço: R$ {p['preco']}\n"
        if p.get("media"):
            desconto = round((1 - p["preco"] / p["media"]) * 100)
            msg += f"  {desconto}% abaixo da média (R$ {p['media']})\n"
        msg += f"  Plataforma: {p['plataforma']}\n\n"

    enviar_notificacao(msg)


# ============================================================
# 5. FUNÇÃO PRINCIPAL
# ============================================================
def main():
    print("=" * 50)
    print("🤖 ROBÔ DE PREÇOS - INICIANDO")
    print("=" * 50)

    # 1. Conecta na planilha
    print("\n[1/5] Conectando no Google Sheets...")
    ss = conectar_google_sheets()
    sheet = ss.worksheet(SHEET_NAME)

    # 2. Lê produtos
    print("[2/5] Lendo produtos...")
    produtos = ler_produtos(ss)
    print(f"  → {len(produtos)} produtos encontrados")

    # 3. Renova token do Mercado Livre
    print("[3/5] Autenticando nas plataformas...")
    ml_token = renovar_token_ml()
    if ml_token:
        print("  → Mercado Livre: autenticado ✅")
    else:
        print("  → Mercado Livre: falha na autenticação ❌")

    # 4. Busca preços
    print("[4/5] Buscando preços...")
    promocoes = []

    for i, p in enumerate(produtos):
        print(f"\n  [{i+1}/{len(produtos)}] {p['plataforma']}: {p['nome']}")

        if p["plataforma"] == "Mercado Livre":
            mlb_id = extrair_mlb_id(p["link"], p["mlb_id"])
            if not mlb_id:
                print(f"    ⚠️ MLB ID não encontrado no link")
                atualizar_preco(sheet, p["linha"], None, "⚠️ Sem MLB ID")
                continue

            print(f"    MLB ID: {mlb_id}")
            resultado = buscar_preco_mercadolivre(mlb_id, p["link"])

            if resultado["preco"]:
                print(f"    ✅ R$ {resultado['preco']}")
                atualizar_preco(sheet, p["linha"], resultado["preco"], "✅ Ativo")
                p["preco"] = resultado["preco"]
                # Salva MLB ID na coluna K para acelerar nas próximas execuções
                if not p["mlb_id"]:
                    sheet.update_cell(p["linha"], COL_MLB_ID, mlb_id)
            else:
                print(f"    ❌ Indisponível")
                atualizar_preco(sheet, p["linha"], None, "❌ Indisponível")

        elif p["plataforma"] == "AliExpress":
            item_id = extrair_item_id_aliexpress(p["link"])
            if not item_id:
                print(f"    ⚠️ ID do produto não encontrado")
                atualizar_preco(sheet, p["linha"], None, "⚠️ Sem ID")
                continue

            print(f"    Item ID: {item_id}")
            preco = buscar_preco_aliexpress(item_id, p["link"])

            if preco:
                print(f"    ✅ R$ {preco}")
                atualizar_preco(sheet, p["linha"], preco, "✅ Ativo")
                p["preco"] = preco
            else:
                print(f"    ❌ Não conseguiu extrair preço")
                atualizar_preco(sheet, p["linha"], None, "⚠️ Bloqueado")

        time.sleep(0.3)  # pausa entre requisições

    # 5. Histórico + métricas + notificações
    print("\n[5/5] Finalizando...")
    registrar_historico(ss, [p for p in produtos if p.get("preco")])
    recalcular_metricas(ss, produtos)

    # Verifica promoções
    for p in produtos:
        if p.get("promocao"):
            promocoes.append(p)

    if promocoes:
        print(f"\n🔥 {len(promocoes)} promoções encontradas! Enviando notificações...")
        notificar_promocoes(promocoes)
    else:
        print("\n✅ Nenhuma promoção no momento.")

    print("\n" + "=" * 50)
    print("✅ ROBÔ FINALIZADO COM SUCESSO!")
    print("=" * 50)


if __name__ == "__main__":
    main()
