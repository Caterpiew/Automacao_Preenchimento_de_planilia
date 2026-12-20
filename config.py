import os
from dotenv import load_dotenv

load_dotenv()

SPREADSHEET_ID = os.getenv("SPREADSHEET_ID", "").strip()
# Fallback apenas caso a planilha ainda não possua nenhuma aba no formato DD/MM/AAAA
MAIN_WORKSHEET = os.getenv("MAIN_WORKSHEET", "01/12/2026").strip()
CONTACTS_WORKSHEET = os.getenv("CONTACTS_WORKSHEET", "Contatos_Associacoes").strip()
GOOGLE_CREDENTIALS_PATH = os.getenv("GOOGLE_CREDENTIALS_PATH", "credentials.json").strip()

PORTAL_DOMAIN_HINT = os.getenv("PORTAL_DOMAIN_HINT", "").strip().lower()
# Separador de argumentos de fórmula no Google Sheets (";" em pt-BR, "," em en-US)
FORMULA_SEP = os.getenv("FORMULA_SEP", ";").strip() or ";"

# Serviço permitido para registro e conciliação na planilha
ALLOWED_SERVICE = "REBOQUE"

# Trava de segurança (Circuit Breaker): alerta/bloqueia se mais de 40% dos veículos ativos saírem de uma vez
ANOMALY_EXIT_THRESHOLD = 0.40

# Associacoes em que a propria associacao e responsavel pela retirada (Coluna C)
AUTO_RETIRADA_ASSOCIATIONS = [
    "AURORA",
    "BOREAL",
    "CERRADO",
    "HORIZONTE",
    "SOLARIS",
    "VERTICE",
]

# Mapeamento por palavra-chave (Regra 1 de Normalizacao - termos mais especificos primeiro)
ASSOCIATION_KEYWORD_RULES: list[tuple[str, str]] = [
    ("HORIZONTE", "HORIZONTE"),
    ("BOREAL ASSOCIACAO", "BOREAL"),
    ("BOREAL PROTECAO", "BOREAL"),
    (
        "ASSOCIACAO DE PROTECAO E BENEFICIOS VEICULARES ESTRELA DO SUL",
        "ESTRELA SUL",
    ),
    ("ESTRELA SUL", "ESTRELA SUL"),
    ("VENTURA", "VENTURA PRO"),
    ("VENTURA PRO", "VENTURA PRO"),
    ("CLUBE ROTA", "CLUBE ROTA"),
    ("CLUBEROTA", "CLUBE ROTA"),
    ("ASSOCIACAO DE VEICULOS PESADOS DO CERRADO", "CERRADO"),
    ("CERRADO", "CERRADO"),
    ("TRILHA TRUCK", "TRILHA TRUCK"),
    ("VERTICE", "VERTICE"),
    ("NOVA ROTA", "NOVA ROTA"),
    ("VALE BRASIL", "VALE BRASIL"),
    ("CAMPO LARGO", "CAMPO LARGO"),
    ("SOLARIS", "SOLARIS"),
    ("AURORA", "AURORA"),
    ("SERRA VERDE", "ASV - SERRA VERDE"),
    ("COSTA SUL", "COSTA SUL"),
    ("NORDIC", "NORDIC"),
]

# Mapeamentos exatos (evitam falso positivo por substring em siglas curtas)
ASSOCIATION_EXACT_RULES: dict[str, str] = {
    "ALV": "ALVORADA",
}
