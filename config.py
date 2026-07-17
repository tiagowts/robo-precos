"""
CONFIGURAÇÕES DO ROBÔ DE PREÇOS
================================
Funciona com valores fixos (jeito fácil) OU variáveis de ambiente (GitHub Actions).

Como configurar:
1. Preencha os valores abaixo para testar localmente
2. OU configure como Secrets no GitHub Actions (os nomes estão nas variáveis ENV)
"""

import os

# ============================================================
# PLANILHA GOOGLE SHEETS
# ============================================================
SHEET_ID = os.environ.get("SHEET_ID", "1RNDyUqkdPtkT97CUrf0TZc9zCzZvCWNh2CAyvgISOF0")
GOOGLE_CREDENTIALS_JSON = os.environ.get("GOOGLE_CREDENTIALS_FILE", "credentials.json")

# ============================================================
# MERCADO LIVRE
# (grátis, só precisa registrar um app)
# ============================================================
ML_CLIENT_ID = os.environ.get("ML_CLIENT_ID", "SEU_CLIENT_ID_AQUI")
ML_CLIENT_SECRET = os.environ.get("ML_CLIENT_SECRET", "SEU_CLIENT_SECRET_AQUI")
ML_REFRESH_TOKEN = os.environ.get("ML_REFRESH_TOKEN", "SEU_REFRESH_TOKEN_AQUI")

# ============================================================
# ALIEXPRESS (opcional)
# ============================================================
ALIEXPRESS_API_KEY = os.environ.get("ALIEXPRESS_API_KEY", "")

# ============================================================
# NOTIFICAÇÕES (opcional)
# ============================================================
DISCORD_WEBHOOK_URL = os.environ.get("DISCORD_WEBHOOK_URL", "")
TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "")
TELEGRAM_CHAT_ID = os.environ.get("TELEGRAM_CHAT_ID", "")
WHATSAPP_API_URL = os.environ.get("WHATSAPP_API_URL", "")
