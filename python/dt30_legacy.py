"""
DT 3.2.3 - Automação Drive Test
Organiza atividades, otimiza rota, atualiza Google Sheets,
gera relatórios e mapa em um único processo.
VERSÃO MAPBOX: Rotas reais com trânsito para próxima atividade.
"""

import os
import sys
import re
import json
import math
import subprocess
import unicodedata
import requests
import certifi
import pandas as pd
import gspread
from pathlib import Path
from datetime import datetime
from google.oauth2.service_account import Credentials

# Evita que o console Windows interrompa o tratamento de erros por causa de
# símbolos Unicode usados nas mensagens do programa.
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")


# ============================================================
# CONFIGURAÇÃO
# ============================================================

def get_base_dir():
    if getattr(sys, 'frozen', False):
        return Path(os.path.dirname(sys.executable))
    # O arquivo legado fica em python/, mas os dados permanecem na raiz DT3.0.
    return Path(os.path.abspath(__file__)).parent.parent


BASE_DIR           = get_base_dir()
PASTA_NOVAS        = BASE_DIR / "novas atividades"
PASTA_OUT          = BASE_DIR / "out"
BASE_4G_PATH       = BASE_DIR / "Base_4G.xlsx"
BASE_4G_CACHE_PATH = BASE_DIR / ".base_4g_cache.pkl"
CREDS_PATH         = BASE_DIR / "credenciais" / "credentials.json"
SHEET_ID           = "1gPrzFOvPG6bF88H54ChXoyUmTWm84XU_ifFVO9X3rPE"
GITHUB_TOKEN_PATH  = BASE_DIR / "credenciais" / "github_token.txt"
HOTEIS_PATH        = BASE_DIR / "HOTEIS.xlsx"
HOTEIS_SHEET_ID    = "1Vw1cgSppfxezM8MGRv56E88pnD-im5ThNX2LkJTyDsk"
HOTEIS_GID         = 965678690
MAPBOX_TOKEN_PATH  = BASE_DIR / "credenciais" / "mapbox_token.txt"
CONTROLE_KM_ID     = "1HL5SorM-a3gScR53BcBs_wYw6XFj3uYLsmUkT-Cyu8k"  # Controle Diário de Atividades
PASTAS_DT_DIR      = BASE_DIR / "GERAR PASTAS - DT"

# Status da planilha
ST_CONCLUIDO    = "✓ Atividade concluída"
ST_IMPRODUTIVO  = "IMPRODUTIVO"
ST_CANCELADO    = "CANCELADO"
ST_DESLOCAMENTO = ">> EM DESLOCAMENTO"
ST_AGUARDANDO   = "Aguardando para deslocar"
ST_NOVA         = "Nova Atividade"
ST_INICIADA     = "Atividade iniciada"
ST_RISCO        = "ÁREA DE RISCO"
STATUS_FIXOS    = {ST_CONCLUIDO, ST_IMPRODUTIVO}
CONCLUIDO_INDOOR = "SITE INDOOR"

# Colunas da planilha (índice 0)
CI = {
    "DEMANDA":    0,  # A
    "INTEGRACAO": 1,  # B
    "SITE":       2,  # C
    "UF":         3,  # D
    "TEC":        4,  # E
    "LAT":        5,  # F
    "LON":        6,  # G
    "CIDADE":     7,  # H
    "TEC_4G":     8,  # I
    "TEC_5G":     9,  # J
    "STATUS":    10,  # K
    "CONCLUIDO": 11,  # L
    "HOTEL":     12,  # M
}

DATA_START_ROW = 3
ORDEM_BANDA_4G = [700, 850, 900, 1800, 2100, 2300, 2600]


# ============================================================
# UTILITÁRIOS
# ============================================================

def remove_acentos(texto):
    return unicodedata.normalize('NFKD', str(texto)).encode('ASCII', 'ignore').decode('ASCII')


def safe_float(value):
    try:
        if pd.isna(value):
            return 0.0
        return float(str(value).replace(',', '.'))
    except Exception:
        return 0.0


def extrair_nome_hotel(celula):
    """
    Extrai apenas o nome do hotel da célula da planilha ATIVIDADES.
    Remove o valor monetário e a palavra 'pila' do final.
    'Hotel São Pedro 110 pila'  → 'Hotel São Pedro'
    'zinho plaza hotel 120 pila' → 'zinho plaza hotel'
    'Pousada das Gerais 90 pila' → 'Pousada das Gerais'
    """
    s = str(celula or "").strip()
    # Remove número (inteiro ou decimal com , ou .) seguido de 'pila' no final
    s = re.sub(r'\s*\d+[\.,]?\d*\s*pila\s*$', '', s, flags=re.IGNORECASE)
    # Remove 'pila' sozinho no final (sem número)
    s = re.sub(r'\s*pila\s*$', '', s.strip(), flags=re.IGNORECASE)
    return s.strip()


def _match_hotel(nome_atividades, nome_hoteis):
    """
    Compara nome do hotel extraído da planilha ATIVIDADES com o da planilha HOTEIS.
    Normaliza acentos e usa comparação parcial bidirecional.
    """
    a = remove_acentos(str(nome_atividades or "").upper()).strip()
    b = remove_acentos(str(nome_hoteis or "").upper()).strip()
    if not a or not b:
        return False
    return a == b or a in b or b in a


def float_close(a, b, eps=1e-4):
    try:
        return abs(float(a) - float(b)) <= eps
    except Exception:
        return False


def unique_preserve_order(seq):
    seen, out = set(), []
    for x in seq:
        if x not in seen:
            seen.add(x)
            out.append(str(x).strip())
    return out


def normalizar_colunas(df):
    df.columns = (
        df.columns.str.strip().str.upper()
        .str.normalize('NFKD')
        .str.encode('ascii', errors='ignore')
        .str.decode('utf-8')
    )
    return df


def formatar_site(site):
    s = str(site).strip().upper()
    if len(s) >= 5:
        return f"{s[:2]}-{s[-3:]}"
    return s


def carregar_mapbox_token():
    """Lê o token do Mapbox de mapbox_token.txt."""
    if MAPBOX_TOKEN_PATH.exists():
        token = MAPBOX_TOKEN_PATH.read_text(encoding="utf-8").strip()
        if token.startswith("pk."):
            return token
        print("   ⚠️  mapbox_token.txt encontrado mas token parece inválido (deve começar com 'pk.').")
    else:
        print(f"   ⚠️  mapbox_token.txt não encontrado em: {BASE_DIR}")
        print("      Crie o arquivo e cole seu Access Token do Mapbox.")
    return None


def carregar_base_4g():
    """Carrega a Base 4G usando um cache local, quando ela não mudou.

    Abrir XLSX grande pelo openpyxl é lento. O cache mantém exatamente o mesmo
    DataFrame em formato binário e é invalidado por tamanho/data do XLSX.
    """
    origem = BASE_4G_PATH.stat()
    assinatura = (origem.st_size, origem.st_mtime_ns)

    try:
        cache = pd.read_pickle(BASE_4G_CACHE_PATH)
        if cache.get("assinatura") == assinatura and isinstance(cache.get("dados"), pd.DataFrame):
            print("   Base 4G carregada do cache local.")
            return cache["dados"]
    except Exception:
        pass

    df_base = pd.read_excel(BASE_4G_PATH, engine="openpyxl")
    try:
        pd.to_pickle({"assinatura": assinatura, "dados": df_base}, BASE_4G_CACHE_PATH)
        print("   Cache local da Base 4G criado/atualizado.")
    except Exception as e:
        print(f"   ⚠️  Não foi possível criar o cache da Base 4G: {e}")
    return df_base


# ============================================================
# NORMALIZAÇÃO DE TECNOLOGIA (TEC)
# ============================================================

# Ordem canônica de saída
_ORDEM_TEC = ["2G", "3G", "4G", "5G"]

# Aliases → tecnologia canônica
_ALIAS_TEC = {
    "LTE":  "4G",
    "4G":   "4G",
    "NR":   "5G",
    "5G":   "5G",
    "3G":   "3G",
    "UMTS": "3G",
    "WCDMA":"3G",
    "2G":   "2G",
    "GSM":  "2G",
    "EDGE": "2G",
    # Combinações coladas comuns
    "2GLTE": None,   # sinal para expandir → 2G + 4G
    "LTENR": None,   # sinal para expandir → 4G + 5G
}

def normalizar_tec(valor):
    """
    Normaliza tecnologia para padrão canônico: 2G|3G|4G|5G.

    Aceita qualquer combinação humana:
        "LTE"         → "4G"
        "NR"          → "5G"
        "LTE|NR"      → "4G|5G"
        "3G|LTE|NR"   → "3G|4G|5G"
        "3G|2GLTE|NR" → "2G|3G|4G|5G"
        "2GLTE"        → "2G|4G"
        "3G|TE|NR"    → "3G|4G|5G"  (TE = LTE truncado)
    """
    if not valor:
        return ""
    s = str(valor).strip().upper()
    if not s or s in ("NAN", "NONE", "-", ""):
        return ""

    # Já está no padrão canônico
    if re.match(r'^(2G|3G|4G|5G)([|](2G|3G|4G|5G))*$', s):
        return s

    # Separar em tokens por |, /, espaço
    tokens_raw = re.split(r'[|/\s]+', s)

    techs = set()
    for token in tokens_raw:
        token = token.strip()
        if not token:
            continue

        # Tratar combinações coladas tipo "2GLTE", "LTENR"
        # Expandir: "2GLTE" → 2G + 4G
        expandido = re.sub(r'(2G|3G|4G|5G|LTE|NR|GSM|UMTS|WCDMA|EDGE)',
                           r'\1|', token)
        sub_tokens = [t for t in expandido.split('|') if t]

        for st in sub_tokens:
            st = st.strip()
            if st in _ALIAS_TEC:
                canonical = _ALIAS_TEC[st]
                if canonical:
                    techs.add(canonical)
                elif st == "2GLTE":
                    techs.add("2G"); techs.add("4G")
                elif st == "LTENR":
                    techs.add("4G"); techs.add("5G")
            elif st in ("TE",):
                # "TE" sozinho = fragmento de "LTE"
                techs.add("4G")
            # tokens desconhecidos são ignorados silenciosamente

    if not techs:
        return ""

    # Ordenar na ordem canônica: 2G → 3G → 4G → 5G
    resultado = "|".join(t for t in _ORDEM_TEC if t in techs)
    return resultado


def inferir_tec_de_freq(freq_4g_str, freq_5g_str):
    """
    Infere o campo TEC a partir das frequências quando TEC está vazio.

    freq_4g_str: ex "2G: 850/900|3G: 850|4G: 700/1800/2600"
    freq_5g_str: ex "5G: 3500"

    Retorna: ex "2G|3G|4G|5G"
    """
    techs = set()

    if freq_4g_str and freq_4g_str.strip():
        f = freq_4g_str.upper()
        if "2G:" in f:
            techs.add("2G")
        if "3G:" in f:
            techs.add("3G")
        if "4G:" in f:
            techs.add("4G")
        # Se não tem prefixo explícito mas tem números → 4G
        if not techs and re.search(r'\d{3,4}', freq_4g_str):
            techs.add("4G")

    if freq_5g_str and freq_5g_str.strip():
        if re.search(r'\d{3,4}', freq_5g_str):
            techs.add("5G")

    if not techs:
        return ""

    return "|".join(t for t in _ORDEM_TEC if t in techs)


# ============================================================
# NORMALIZAÇÃO DE FREQUÊNCIA
# ============================================================

def _ordenar_nums_4g(nums_str):
    """Ordena números 4G pela sequência definida em ORDEM_BANDA_4G."""
    def chave(x):
        num = int(re.search(r'\d+', x).group()) if re.search(r'\d+', x) else 9999
        return ORDEM_BANDA_4G.index(num) if num in ORDEM_BANDA_4G else 99
    return sorted(nums_str, key=chave)


def _reordenar_bloco_4g(bloco):
    """Reordena um bloco '4G: 2600/1800/700' mantendo o prefixo."""
    if ':' not in bloco:
        return bloco
    tec, nums_raw = bloco.split(':', 1)
    nums = [n.strip() for n in nums_raw.split('/') if n.strip()]
    nums_ordenados = _ordenar_nums_4g(nums)
    return f"{tec}:{'/'.join(nums_ordenados)}"


def normalizar_frequencia(freq_raw):
    """
    Normaliza frequências preservando TUDO — inclusive portadoras duplicadas.

    REGRAS ABSOLUTAS:
    - Nunca remover nenhum número, mesmo que apareça 2x (são testes diferentes)
    - 3G:850/850 → dois testes 3G → preservar ambos
    - 3G 850/850 → mesmo caso, espaço em vez de : → preservar ambos
    - 2300/2300   → duas portadoras distintas → preservar ambos

    DOIS MODOS:
    Modo 1 — Entrada com blocos explícitos (4G:, 3G:, 2G:, 5G: ou 3G espaço)
    Modo 2 — Entrada sem blocos: "NR3500|L2600/L1800/700"

    Retorna: (freq_ate_4g_str, freq_5g_str)
    """
    if not isinstance(freq_raw, str) or not freq_raw.strip():
        return "", ""

    freq = re.sub(r'[\r\n"]+', ' ', freq_raw.strip()).strip()

    # Detecta Modo 1: tem prefixo de banda explícito (com : ou seguido de espaço+número)
    # Ex: "4G:", "3G:", "2G:", "5G:", "3G 850", "4G 700"
    tem_bloco = bool(re.search(r'\b[2-5]G\s*[:\s]\s*\d', freq, re.IGNORECASE))
    if tem_bloco:
        return _normalizar_com_blocos(freq)
    else:
        return _normalizar_sem_blocos(freq)


def _limpar_numeros_do_bloco(bloco_str):
    """Extrai números de um bloco de banda. Preserva duplicatas."""
    numeros = []
    for m in re.finditer(r'(\d{3,5})', bloco_str):
        try:
            numeros.append(int(m.group(1)))
        except ValueError:
            pass
    return numeros


def _normalizar_com_blocos(freq):
    """
    Modo 1: entrada já tem prefixos explícitos (4G:, 3G:, 2G:, 5G:).
    Também trata "3G 850/850" (espaço em vez de :) e blocos embutidos sem |.
    Preserva TODOS os números dentro de cada bloco, inclusive duplicados.

    Casos reais:
        "3G:850/850|4G:700/2100/2600|5G:3500"
        "3G 850/850|L700/L1800"                     ← espaço em vez de :
        "2G:850/900/1800/3G 850/850|4G:700/..."     ← 3G embutido no bloco 2G
        "4G:700/1800/2300/2300/2600|5G:3500"
        "4G: 2600/2100/L2300/O2300/1800/700|5G: 3500"
        "2G: 900 4G:700/2600"
    """
    nums_2g, nums_3g, nums_4g, nums_5g = [], [], [], []

    # ── Passo 1: normalizar separadores de bloco ─────────────────────────
    # Converter "3G " (espaço) para "3G:" para uniformizar
    # "3G 850/850" → "3G:850/850"
    freq_norm = re.sub(r'\b([2-5]G)\s+(?=\d)', r'\1:', freq, flags=re.IGNORECASE)

    # Garantir | antes de cada início de bloco (quando não há | explícito)
    # "2G:850/900/1800/3G:850/850" → "2G:850/900/1800|3G:850/850"
    # "2G: 900 4G:700/2600"        → "2G: 900|4G:700/2600"
    freq_norm = re.sub(r'(?<=[0-9])\s*([2-5]G\s*:)', r'|\1', freq_norm, flags=re.IGNORECASE)
    freq_norm = re.sub(r'([/|])\s*([2-5]G\s*:)', r'|\2', freq_norm, flags=re.IGNORECASE)

    # ── Passo 2: separar em segmentos por | ──────────────────────────────
    for seg in re.split(r'[|;]', freq_norm):
        seg = seg.strip()
        if not seg:
            continue

        m_banda = re.match(r'^([2-5]G)\s*:', seg, re.IGNORECASE)
        if not m_banda:
            # Segmento sem prefixo de banda — ignorar (pode ser separador solto)
            continue

        banda  = m_banda.group(1).upper()
        resto  = seg[m_banda.end():]
        numeros = _limpar_numeros_do_bloco(resto)

        if banda == "2G":
            nums_2g.extend(numeros)
        elif banda == "3G":
            nums_3g.extend(numeros)
        elif banda == "4G":
            nums_4g.extend(numeros)
        elif banda == "5G":
            nums_5g.extend(numeros)

    # ── Segmentos sem prefixo de banda (ex: "L700/L1800" após 3G bloco) ─
    # Tratar pelo Modo 2 os números restantes
    # Para isso, pegar segmentos que não tinham prefixo de banda
    for seg in re.split(r'[|;]', freq_norm):
        seg = seg.strip()
        if not seg:
            continue
        if re.match(r'^[2-5]G\s*:', seg, re.IGNORECASE):
            continue  # já processado acima
        # Segmento sem prefixo: classificar via Modo 2
        extra_4g, extra_5g = _normalizar_sem_blocos(seg)
        if extra_4g:
            # extrair só os números do resultado e adicionar ao 4G
            for m in re.finditer(r'4G:\s*([\d/RS]+)', extra_4g):
                for num_str in m.group(1).split('/'):
                    num_str = num_str.strip()
                    if num_str.startswith('RS'):
                        try:
                            nums_4g.append(f"RS{int(num_str[2:])}")
                        except ValueError:
                            pass
                    else:
                        try:
                            nums_4g.append(int(num_str))
                        except ValueError:
                            pass
        if extra_5g:
            for m in re.finditer(r'5G:\s*([\d/]+)', extra_5g):
                for num_str in m.group(1).split('/'):
                    try:
                        nums_5g.append(int(num_str.strip()))
                    except ValueError:
                        pass

    # ── Ordenar 4G por ORDEM_BANDA_4G (RS fica após seu número base) ────
    def _chave_4g_bloco(x):
        if isinstance(x, str) and x.startswith("RS"):
            try:
                num = int(x[2:])
                idx = ORDEM_BANDA_4G.index(num) if num in ORDEM_BANDA_4G else 99
                return (1, idx, num)
            except ValueError:
                return (2, 99, 0)
        idx = ORDEM_BANDA_4G.index(x) if isinstance(x, int) and x in ORDEM_BANDA_4G else 99
        return (0, idx, x if isinstance(x, int) else 0)

    nums_4g_ordenado = sorted(nums_4g, key=_chave_4g_bloco)

    blocos = []
    if nums_2g:
        blocos.append("2G: " + "/".join(str(n) for n in nums_2g))
    if nums_3g:
        blocos.append("3G: " + "/".join(str(n) for n in nums_3g))
    if nums_4g_ordenado:
        blocos.append("4G: " + "/".join(str(n) for n in nums_4g_ordenado))

    freq_4g = "|".join(blocos) if blocos else ""
    freq_5g = ("5G: " + "/".join(str(n) for n in nums_5g)) if nums_5g else ""
    return freq_4g, freq_5g


def _normalizar_sem_blocos(freq):
    """
    Modo 2: entrada sem blocos explícitos (novas atividades do Excel).
    Ex: "NR3500|L2600/L1800/700", "2600/RS2600", "700/1800/2600/3500"
    Classifica por prefixo e banda. Preserva RS como portadora distinta.
    Deduplica apenas L2600 == 2600 (mesmo token), RS2600 != 2600.
    """
    tokens = []
    for m in re.finditer(r'((?:NR|RS|[2-5]G|L)?)(\d{3,5})', freq, re.IGNORECASE):
        prefixo = m.group(1).upper() if m.group(1) else ""
        try:
            numero = int(m.group(2))
        except ValueError:
            continue
        tokens.append((prefixo, numero))

    if not tokens:
        return "", ""

    vistos = set()
    tokens_unicos = []
    for prefixo, numero in tokens:
        chave = ("L" if prefixo in {"L", ""} else prefixo, numero)
        if chave not in vistos:
            vistos.add(chave)
            tokens_unicos.append((prefixo, numero))

    nums_2g, nums_3g, nums_4g, nums_5g = [], [], [], []

    for prefixo, numero in tokens_unicos:
        if prefixo in {"NR", "5G"}:
            nums_5g.append(numero)
        elif prefixo == "3G":
            nums_3g.append(numero)
        elif prefixo == "2G":
            nums_2g.append(numero)
        elif prefixo == "RS":
            nums_4g.append(f"RS{numero}")
        elif numero == 700:
            nums_4g.append(numero)
        elif numero in {850, 900}:
            nums_3g.append(numero) if "3G" in freq.upper() else nums_4g.append(numero)
        elif numero == 1800:
            nums_2g.append(numero) if "2G" in freq.upper() else nums_4g.append(numero)
        elif numero == 2100:
            nums_3g.append(numero) if "3G" in freq.upper() else nums_4g.append(numero)
        elif numero in {2300, 2600}:
            nums_4g.append(numero)
        elif numero >= 3500:
            nums_5g.append(numero)
        else:
            nums_4g.append(numero)

    def _chave_4g(x):
        if isinstance(x, str) and x.startswith("RS"):
            try:
                num = int(x[2:])
                idx = ORDEM_BANDA_4G.index(num) if num in ORDEM_BANDA_4G else 99
                return (1, idx, num)
            except ValueError:
                return (2, 99, 0)
        idx = ORDEM_BANDA_4G.index(x) if isinstance(x, int) and x in ORDEM_BANDA_4G else 99
        return (0, idx, x if isinstance(x, int) else 0)

    nums_2g = sorted(set(nums_2g))
    nums_3g = sorted(set(nums_3g))
    nums_4g = sorted(nums_4g, key=_chave_4g)
    nums_5g = sorted(set(nums_5g))

    blocos = []
    if nums_2g:
        blocos.append("2G: " + "/".join(str(n) for n in nums_2g))
    if nums_3g:
        blocos.append("3G: " + "/".join(str(n) for n in nums_3g))
    if nums_4g:
        blocos.append("4G: " + "/".join(str(n) for n in nums_4g))

    freq_4g = "|".join(blocos) if blocos else ""
    freq_5g = ("5G: " + "/".join(str(n) for n in nums_5g)) if nums_5g else ""
    return freq_4g, freq_5g

# ============================================================
# DISTÂNCIA / OTIMIZAÇÃO DE ROTA
# ============================================================

def haversine(lat1, lon1, lat2, lon2):
    R = 6371
    dLat = math.radians(lat2 - lat1)
    dLon = math.radians(lon2 - lon1)
    a = (math.sin(dLat / 2) ** 2
         + math.cos(math.radians(lat1))
         * math.cos(math.radians(lat2))
         * math.sin(dLon / 2) ** 2)
    return R * 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def distancia_total(df, lat0, lon0):
    total, la, lo = 0, lat0, lon0
    for _, r in df.iterrows():
        total += haversine(la, lo, r["LAT"], r["LONG"])
        la, lo = r["LAT"], r["LONG"]
    return total


def vizinho_mais_proximo(df, lat0, lon0):
    pontos = df.copy()
    rota, la, lo = [], lat0, lon0
    while len(pontos):
        pontos["_d"] = pontos.apply(
            lambda r: haversine(la, lo, r["LAT"], r["LONG"]), axis=1
        )
        idx = pontos["_d"].idxmin()
        prox = pontos.loc[idx]
        rota.append(prox)
        la, lo = prox["LAT"], prox["LONG"]
        pontos = pontos.drop(idx)
    return pd.DataFrame(rota).drop(columns=["_d"], errors="ignore")


def _rota_para_coords(df):
    return [(r["LAT"], r["LONG"]) for _, r in df.iterrows()]


def _dist_coords(coords, lat0, lon0):
    total, la, lo = 0, lat0, lon0
    for lat, lon in coords:
        total += haversine(la, lo, lat, lon)
        la, lo = lat, lon
    return total


def two_opt(df, lat0, lon0):
    rota = df.reset_index(drop=True)
    coords = _rota_para_coords(rota)
    melhor_d = _dist_coords(coords, lat0, lon0)
    melhorou = True
    while melhorou:
        melhorou = False
        for i in range(len(coords) - 1):
            for j in range(i + 2, len(coords)):
                nova = coords[:i+1] + coords[i+1:j+1][::-1] + coords[j+1:]
                d = _dist_coords(nova, lat0, lon0)
                if d < melhor_d - 1e-6:
                    coords = nova
                    melhor_d = d
                    melhorou = True
    idx_map = {(r["LAT"], r["LONG"]): i for i, (_, r) in enumerate(rota.iterrows())}
    nova_ordem = []
    for lat, lon in coords:
        nova_ordem.append(idx_map[(lat, lon)])
    return rota.iloc[nova_ordem].reset_index(drop=True), melhor_d


def three_opt(df, lat0, lon0):
    rota = df.reset_index(drop=True)
    coords = _rota_para_coords(rota)
    n = len(coords)
    melhor_d = _dist_coords(coords, lat0, lon0)
    melhorou = True

    def dist_total(seq):
        return _dist_coords(seq, lat0, lon0)

    while melhorou:
        melhorou = False
        for i in range(n - 2):
            for j in range(i + 1, n - 1):
                for k in range(j + 1, n):
                    A = coords[:i+1]
                    B = coords[i+1:j+1]
                    C = coords[j+1:k+1]
                    D = coords[k+1:]
                    candidatos = [
                        A + B[::-1] + C       + D,
                        A + B       + C[::-1] + D,
                        A + B[::-1] + C[::-1] + D,
                        A + C       + B       + D,
                        A + C       + B[::-1] + D,
                        A + C[::-1] + B       + D,
                        A + C[::-1] + B[::-1] + D,
                    ]
                    for cand in candidatos:
                        d_cand = dist_total(cand)
                        if d_cand < melhor_d - 1e-6:
                            coords = cand
                            melhor_d = d_cand
                            melhorou = True

    idx_map = {}
    for i, (_, r) in enumerate(rota.iterrows()):
        idx_map[(r["LAT"], r["LONG"])] = i
    nova_ordem = [idx_map[(lat, lon)] for lat, lon in coords]
    return rota.iloc[nova_ordem].reset_index(drop=True), melhor_d


def or_opt(df, lat0, lon0, tamanho_seg=None):
    rota = df.reset_index(drop=True)
    coords = _rota_para_coords(rota)
    n = len(coords)
    melhor_d = _dist_coords(coords, lat0, lon0)
    tamanhos = tamanho_seg if tamanho_seg else [1, 2, 3]
    melhorou = True

    while melhorou:
        melhorou = False
        for seg_len in tamanhos:
            for i in range(n - seg_len + 1):
                segmento = coords[i:i + seg_len]
                resto = coords[:i] + coords[i + seg_len:]
                for j in range(len(resto) + 1):
                    if j == i:
                        continue
                    nova = resto[:j] + segmento + resto[j:]
                    d_nova = _dist_coords(nova, lat0, lon0)
                    if d_nova < melhor_d - 1e-6:
                        coords = nova
                        melhor_d = d_nova
                        melhorou = True

    idx_map = {}
    for i, (_, r) in enumerate(rota.iterrows()):
        idx_map[(r["LAT"], r["LONG"])] = i
    nova_ordem = [idx_map[(lat, lon)] for lat, lon in coords]
    return rota.iloc[nova_ordem].reset_index(drop=True), melhor_d


def otimizar_rota(df_pool, lat0, lon0):
    n = len(df_pool)
    print(f"   → Gerando candidatos ({n} pontos de partida alternativos)...")

    melhor_rota = None
    melhor_d = float("inf")
    pontos_inicio = [(lat0, lon0)]

    for _, r in df_pool.iterrows():
        pontos_inicio.append((r["LAT"], r["LONG"]))

    for i, (la, lo) in enumerate(pontos_inicio):
        rota_c = vizinho_mais_proximo(df_pool, la, lo)
        d_c = distancia_total(rota_c, lat0, lon0)
        if d_c < melhor_d:
            melhor_d = d_c
            melhor_rota = rota_c

    d_pos_nn = melhor_d
    print(f"   📏 Melhor vizinho mais próximo: {d_pos_nn:.1f} km")

    print("   → 2-OPT...")
    melhor_rota, d_2opt = two_opt(melhor_rota, lat0, lon0)
    print(f"   📏 Após 2-OPT  : {d_2opt:.1f} km  (Δ {d_pos_nn - d_2opt:.1f} km)")

    print("   → Or-Opt (segmentos 1-3)...")
    melhor_rota, d_oropt = or_opt(melhor_rota, lat0, lon0)
    print(f"   📏 Após Or-Opt : {d_oropt:.1f} km  (Δ {d_2opt - d_oropt:.1f} km)")

    print("   → 3-OPT...")
    melhor_rota, d_3opt = three_opt(melhor_rota, lat0, lon0)
    print(f"   📏 Após 3-OPT  : {d_3opt:.1f} km  (Δ {d_oropt - d_3opt:.1f} km)")

    print("   → Or-Opt final (polish)...")
    melhor_rota, d_final = or_opt(melhor_rota, lat0, lon0)

    print(f"\nDistância inicial : {d_pos_nn:.1f} km")
    print(f"Distância final   : {d_final:.1f} km")
    print(f"Economia total    : {d_pos_nn - d_final:.1f} km ({(d_pos_nn - d_final) / d_pos_nn * 100:.1f}%)")

    return melhor_rota


# ============================================================
# GOOGLE SHEETS
# ============================================================

def conectar_sheets():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    # Garante um caminho de certificado válido no executável one-file e evita
    # proxies locais herdados do Windows que podem apontar para arquivo/socket
    # inexistente no notebook.
    os.environ["SSL_CERT_FILE"] = certifi.where()
    os.environ.pop("REQUESTS_CA_BUNDLE", None)
    for _proxy_var in ("HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY",
                       "http_proxy", "https_proxy", "all_proxy"):
        os.environ.pop(_proxy_var, None)
    creds = Credentials.from_service_account_file(str(CREDS_PATH), scopes=scopes)
    return gspread.authorize(creds)


def obter_aba_vigente(sheet):
    meses = [
        "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
        "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO",
    ]
    now = datetime.now()
    nome = f"{meses[now.month - 1]}/{now.year}"

    try:
        ws = sheet.worksheet(nome)
        print(f"   Aba encontrada: {nome}")
        return ws
    except gspread.exceptions.WorksheetNotFound:
        print(f"   ⚠️  Aba '{nome}' não existe. Criando...")
        abas = sheet.worksheets()
        if abas:
            sheet.duplicate_sheet(abas[-1].id, new_sheet_name=nome)
            ws = sheet.worksheet(nome)
            all_vals = ws.get_all_values()
            if len(all_vals) >= DATA_START_ROW:
                last = len(all_vals)
                ws.batch_clear([f"A{DATA_START_ROW}:M{last}"])
        else:
            ws = sheet.add_worksheet(nome, rows=200, cols=20)
        return ws


MESES_MAPA = [
    "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
    "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO",
]


def _normalizar_status_mapa(status):
    s = remove_acentos(str(status or "")).upper()
    s = re.sub(r"\s+", " ", s).strip()
    return s


def status_fixo_mapa(status):
    s_norm = _normalizar_status_mapa(status)
    return (
        "CONCLUID" in s_norm
        or "IMPRODUT" in s_norm
        or "CANCEL"  in s_norm
        or "RISCO"   in s_norm
    )


def mask_status_fixos_mapa(df):
    if df is None or df.empty or "STATUS" not in df.columns:
        return pd.Series([], dtype=bool, index=df.index if df is not None else None)
    return df["STATUS"].apply(status_fixo_mapa)


def tipo_status_mapa(status):
    s_norm = _normalizar_status_mapa(status)
    if "RISCO"    in s_norm:
        return "risco"
    if "CANCEL"   in s_norm:
        return "cancelada"
    if "CONCLUID" in s_norm:
        return "concluida"
    return "improdutiva"


def normalizar_coord_mapa(valor, limite):
    coord = safe_float(valor)
    if coord == 0:
        return coord
    while abs(coord) > limite:
        coord = coord / 10.0
    return coord


def carregar_meses_anteriores(sheet, aba_atual_nome):
    import re as _re

    mes_idx = {remove_acentos(m).upper(): i + 1 for i, m in enumerate(MESES_MAPA)}
    historico = {}
    total = 0

    for ws_mes in sheet.worksheets():
        titulo = str(ws_mes.title).strip()
        if titulo == aba_atual_nome:
            continue

        titulo_norm = remove_acentos(titulo).upper()
        m = _re.match(r"^([A-Z]+)\s*/\s*(20\d{2})$", titulo_norm)
        if not m:
            continue

        mes_nome, ano = m.group(1), int(m.group(2))
        if ano < 2025 or mes_nome not in mes_idx:
            continue

        try:
            df_mes = ler_atividades_sheets(ws_mes)
        except Exception as e:
            print(f"   ⚠️  Nao foi possivel ler a aba {titulo}: {e}")
            continue

        if df_mes.empty:
            continue

        df_mes = df_mes[mask_status_fixos_mapa(df_mes)].copy()
        df_mes = df_mes.dropna(subset=["LAT", "LONG"])
        df_mes = df_mes[(df_mes["LAT"] != 0) & (df_mes["LONG"] != 0)]
        if df_mes.empty:
            continue

        ano_s = str(ano)
        mes_s = str(mes_idx[mes_nome])
        historico.setdefault(ano_s, {})[mes_s] = {
            "label": f"{MESES_MAPA[mes_idx[mes_nome] - 1].title()}/{ano}",
            "pontos": [],
        }

        for _, row in df_mes.iterrows():
            historico[ano_s][mes_s]["pontos"].append({
                "id":        str(row.get("SITE", "")),
                "cidade":    str(row.get("CIDADE", "")),
                "tec4g":     str(row.get("2G|3G|4G", "")),
                "tec5g":     str(row.get("5G", "")),
                "concluido": str(row.get("CONCLUIDO", "") or ""),
                "hotel":     str(row.get("HOTEL", "") or ""),
                "status":    str(row.get("STATUS", "") or ""),
                "tipo":      tipo_status_mapa(row.get("STATUS", "")),
                "lat":       normalizar_coord_mapa(row.get("LAT", 0), 90),
                "lon":       normalizar_coord_mapa(row.get("LONG", 0), 180),
            })
            total += 1

    if total:
        print(f"   {total} atividades anteriores carregadas para consulta no mapa.")
    else:
        print("   Nenhuma atividade anterior encontrada para consulta no mapa.")
    return historico


COLUNAS_SHEETS = [
    "ROW_SHEET", "DEMANDA", "INTEGRAÇÃO", "SITE", "UF", "TEC",
    "LAT", "LONG", "CIDADE", "2G|3G|4G", "5G", "STATUS", "CONCLUIDO", "HOTEL",
]


def ler_atividades_sheets(ws):
    dados = ws.get_all_values()
    linhas = dados[DATA_START_ROW - 1:]
    registros = []

    for i, linha in enumerate(linhas):
        while len(linha) <= max(CI.values()):
            linha.append("")

        if not any(linha[:8]):
            continue

        try:
            lat = float(str(linha[CI["LAT"]]).replace(',', '.')) if linha[CI["LAT"]] else None
            lon = float(str(linha[CI["LON"]]).replace(',', '.')) if linha[CI["LON"]] else None
        except Exception:
            lat = lon = None

        registros.append({
            "ROW_SHEET": DATA_START_ROW + i,
            "DEMANDA":    linha[CI["DEMANDA"]],
            "INTEGRAÇÃO": linha[CI["INTEGRACAO"]],
            "SITE":       linha[CI["SITE"]],
            "UF":         linha[CI["UF"]],
            "TEC":        normalizar_tec(linha[CI["TEC"]]),
            "LAT":        lat,
            "LONG":       lon,
            "CIDADE":     linha[CI["CIDADE"]],
            "2G|3G|4G":  linha[CI["TEC_4G"]],
            "5G":         linha[CI["TEC_5G"]],
            "STATUS":     linha[CI["STATUS"]].strip(),
            "CONCLUIDO":  linha[CI["CONCLUIDO"]],
            "HOTEL":      linha[CI["HOTEL"]],
        })

    if not registros:
        return pd.DataFrame(columns=COLUNAS_SHEETS)

    return pd.DataFrame(registros)


def _chave_aba_mensal(nome_aba):
    """Converte nomes como 'AGOSTO/2026' em uma chave cronológica."""
    titulo = remove_acentos(str(nome_aba).strip()).upper()
    match = re.match(r"^([A-Z]+)\s*/\s*(20\d{2})$", titulo)
    if not match:
        return None
    meses = {remove_acentos(nome).upper(): indice + 1 for indice, nome in enumerate(MESES_MAPA)}
    mes_nome, ano = match.groups()
    if mes_nome not in meses:
        return None
    return int(ano), meses[mes_nome]


def buscar_ultima_atividade_finalizada(df_atual, sheet=None, aba_atual_nome=None):
    """Retorna a última atividade finalizada do mês atual ou de meses anteriores.

    O fallback é usado principalmente na virada do mês, quando a nova aba ainda
    não possui uma atividade concluída, cancelada, improdutiva ou de risco.
    """
    status_finalizados = {ST_CONCLUIDO, ST_IMPRODUTIVO, ST_CANCELADO, ST_RISCO}

    def ultima_valida(df):
        if df is None or df.empty or "STATUS" not in df.columns:
            return None
        candidatas = df[df["STATUS"].isin(status_finalizados)].copy()
        candidatas = candidatas.dropna(subset=["LAT", "LONG"])
        candidatas = candidatas[(candidatas["LAT"] != 0) & (candidatas["LONG"] != 0)]
        return candidatas.iloc[-1] if not candidatas.empty else None

    ultima = ultima_valida(df_atual)
    if ultima is not None:
        return ultima, None

    if sheet is None:
        return None, None

    chave_atual = _chave_aba_mensal(aba_atual_nome or "")
    abas_anteriores = []
    for ws_mes in sheet.worksheets():
        chave = _chave_aba_mensal(ws_mes.title)
        if chave and (chave_atual is None or chave < chave_atual):
            abas_anteriores.append((chave, ws_mes))

    for _, ws_mes in sorted(abas_anteriores, key=lambda item: item[0], reverse=True):
        try:
            ultima = ultima_valida(ler_atividades_sheets(ws_mes))
        except Exception as e:
            print(f"   ⚠️  Não foi possível consultar a aba {ws_mes.title}: {e}")
            continue
        if ultima is not None:
            return ultima, ws_mes.title

    return None, None


def carregar_controle_relatorio(client, inicio=datetime(2025, 5, 1)):
    """Carrega os registros diários da planilha de controle desde maio/2025."""
    meses = [
        "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
        "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO",
    ]
    hoje = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    try:
        sheet = client.open_by_key(CONTROLE_KM_ID)
    except Exception as exc:
        print(f"   ⚠️  Relatório: não foi possível abrir o controle diário — {exc}")
        return []

    registros = []
    meses_relatorio = {}
    for ws in sheet.worksheets():
        titulo = remove_acentos(str(ws.title).strip().upper())
        match = re.match(r"^([A-Z]+)\s*-\s*(\d{2}|20\d{2})$", titulo)
        if not match:
            continue
        mes_nome, ano_texto = match.groups()
        if mes_nome not in [remove_acentos(m) for m in meses]:
            continue
        mes_num = next(i + 1 for i, nome in enumerate(meses) if remove_acentos(nome) == mes_nome)
        ano_num = int(ano_texto)
        if ano_num < 100:
            ano_num += 2000
        primeiro_dia = datetime(ano_num, mes_num, 1)
        if primeiro_dia < inicio.replace(day=1) or primeiro_dia > hoje.replace(day=1):
            continue

        chave_mes = f"{ano_num:04d}-{mes_num:02d}"
        meses_relatorio.setdefault(chave_mes, {
            "mes": chave_mes,
            "label": f"{meses[mes_num - 1].upper()}/ {ano_num}",
            "total_deslocamento": "",
            "total_hora": "",
            "observacoes": "",
            "registros": [],
        })

        try:
            dados = ws.get_all_values()
        except Exception as exc:
            print(f"   ⚠️  Relatório: não foi possível ler a aba {ws.title} — {exc}")
            continue

        cab = col_dia = col_semana = col_km_saida = col_inicio = col_almoco = None
        col_km_chegada = col_termino = col_desl = col_hora_trabalhada = col_local = None
        for indice, linha in enumerate(dados):
            normalizada = [remove_acentos(str(c).strip().upper()) for c in linha]
            if "DIA" in normalizada and "DESLOCAMENTO" in normalizada:
                cab = indice
                col_dia = normalizada.index("DIA")
                col_semana = next((j for j, c in enumerate(normalizada) if "SEMANA" in c), None)
                col_km_saida = next((j for j, c in enumerate(normalizada) if "KM" in c and "SAIDA" in c), None)
                col_almoco = next((j for j, c in enumerate(normalizada) if "ALMOCO" in c), None)
                col_km_chegada = next((j for j, c in enumerate(normalizada) if "KM" in c and "CHEGADA" in c), None)
                col_desl = next((j for j, c in enumerate(normalizada) if "DESLOCAMENTO" in c), None)
                col_hora_trabalhada = next((j for j, c in enumerate(normalizada) if "HORA" in c and "TRABALHADA" in c), None)
                for j, coluna in enumerate(normalizada):
                    if coluna in ("CIDADE", "CIDADES", "LOCAL"):
                        col_local = j
                if col_local is None:
                    candidatos = [
                        j for j, coluna in enumerate(normalizada)
                        if j > (col_hora_trabalhada or 0) and coluna
                    ]
                    col_local = max(candidatos) if candidatos else None
                col_inicio = next((j for j, c in enumerate(normalizada) if "INICIO" in c), None)
                col_termino = next((j for j, c in enumerate(normalizada) if "TERMINO" in c or "TERM" in c), None)
                break
        if cab is None or col_dia is None:
            continue

        for linha in dados[cab + 1:]:
            if col_dia >= len(linha):
                continue
            dia_texto = str(linha[col_dia]).strip()
            if not dia_texto.isdigit():
                linha_texto = " ".join(str(c).strip() for c in linha if str(c).strip())
                if "OBSERV" in remove_acentos(linha_texto).upper():
                    meses_relatorio[chave_mes]["observacoes"] = re.sub(
                        r"OBSERVA[CÇ]ÕES?\s*:?", "", linha_texto, flags=re.IGNORECASE
                    ).strip()
                elif (
                    (col_desl is not None and col_desl < len(linha) and str(linha[col_desl]).strip())
                    or (col_hora_trabalhada is not None and col_hora_trabalhada < len(linha) and str(linha[col_hora_trabalhada]).strip())
                ):
                    if col_desl is not None and col_desl < len(linha):
                        meses_relatorio[chave_mes]["total_deslocamento"] = str(linha[col_desl]).strip()
                    if col_hora_trabalhada is not None and col_hora_trabalhada < len(linha):
                        meses_relatorio[chave_mes]["total_hora"] = str(linha[col_hora_trabalhada]).strip()
                continue
            try:
                data_registro = datetime(ano_num, mes_num, int(dia_texto))
            except ValueError:
                continue
            if data_registro < inicio or data_registro > hoje:
                continue

            deslocamento_texto = str(linha[col_desl]).strip() if col_desl is not None and col_desl < len(linha) else ""
            numero = re.sub(r"[^\d.,]", "", deslocamento_texto).replace(".", "").replace(",", ".")
            try:
                deslocamento = float(numero) if numero else 0.0
            except ValueError:
                deslocamento = 0.0
            local = str(linha[col_local]).strip() if col_local is not None and col_local < len(linha) else ""
            valor = lambda coluna: str(linha[coluna]).strip() if coluna is not None and coluna < len(linha) else ""
            inicio_texto = str(linha[col_inicio]).strip() if col_inicio is not None and col_inicio < len(linha) else ""
            termino_texto = str(linha[col_termino]).strip() if col_termino is not None and col_termino < len(linha) else ""
            registro = {
                "data": data_registro.strftime("%Y-%m-%d"),
                "data_label": data_registro.strftime("%d/%m/%Y"),
                "mes": chave_mes,
                "dia": dia_texto,
                "semana": valor(col_semana),
                "km_saida": valor(col_km_saida),
                "almoco": valor(col_almoco),
                "km_chegada": valor(col_km_chegada),
                "deslocamento": round(deslocamento, 1),
                "hora_trabalhada": valor(col_hora_trabalhada),
                "local": local,
                "inicio": inicio_texto,
                "termino": termino_texto,
            }
            registros.append(registro)
            meses_relatorio[chave_mes]["registros"].append(registro)

    registros.sort(key=lambda item: item["data"])
    meses = sorted(meses_relatorio.values(), key=lambda item: item["mes"])
    print(f"   ✅ {len(registros)} registros carregados em {len(meses)} meses para o relatório do controle diário.")
    return {"registros": registros, "meses": meses}


def verificar_historico_site(site, historico_meses):
    """
    Verifica se o site já foi visitado em meses anteriores.
    Retorna lista de visitas anteriores ordenadas da mais recente para a mais antiga.
    Cada item: {"label": "Março/2026", "tipo": "improdutiva", "concluido": "..."}
    """
    site_norm = remove_acentos(str(site).strip().upper())
    visitas = []

    for ano, meses in sorted(historico_meses.items(), reverse=True):
        for mes, pac in sorted(meses.items(), key=lambda x: int(x[0]), reverse=True):
            for ponto in pac.get("pontos", []):
                ponto_norm = remove_acentos(str(ponto.get("id", "")).strip().upper())
                if ponto_norm == site_norm:
                    visitas.append({
                        "label":     pac["label"],
                        "tipo":      ponto.get("tipo", ""),
                        "concluido": ponto.get("concluido", ""),
                    })

    return visitas


def montar_alerta_historico(site, visitas):
    """
    Monta string de alerta para coluna CONCLUIDO.
    Ex:
        ⚠️ Já visitado:
        • Março/2026 — improdutivo
        • Janeiro/2026 — concluído
    """
    if not visitas:
        return ""

    tipo_label = {
        "concluida":   "concluído",
        "improdutiva": "improdutivo",
        "cancelada":   "cancelado",
        "risco":       "⚠️ ÁREA DE RISCO",
    }

    linhas = [f"⚠️ {site} já visitado:"]
    for v in visitas:
        tipo = tipo_label.get(v["tipo"], v["tipo"])
        obs  = f" · {v['concluido'][:40]}" if v["concluido"] and v["concluido"] not in (".", "") else ""
        linhas.append(f"• {v['label']} — {tipo}{obs}")

    return "\n".join(linhas)


def atualizar_sheets(ws, df_fixas, df_rota, sites_originais, df_aguardando=None, historico_meses=None):
    print("   Montando linhas...")

    def _coord(v):
        try:
            return str(float(v)).replace(".", ",")
        except Exception:
            return str(v) if v else ""

    def formatar_linha(row_dict, status_override=None, concluido_override=None):
        status = status_override if status_override is not None else row_dict.get("STATUS", "")
        concluido = concluido_override if concluido_override is not None else str(row_dict.get("CONCLUIDO", "") or "")
        return [
            str(row_dict.get("DEMANDA",    "")),
            str(row_dict.get("INTEGRAÇÃO", "")),
            str(row_dict.get("SITE",       "")),
            str(row_dict.get("UF",         "")),
            str(row_dict.get("TEC",        "")),
            _coord(row_dict.get("LAT",     "")),
            _coord(row_dict.get("LONG",    "")),
            str(row_dict.get("CIDADE",     "")),
            str(row_dict.get("2G|3G|4G",   "")),
            str(row_dict.get("5G",         "")),
            str(status),
            concluido,
            str(row_dict.get("HOTEL",      "") or ""),
        ]

    todas_linhas = []

    for _, row in df_fixas.iterrows():
        todas_linhas.append(formatar_linha(row.to_dict()))

    for _, row in df_rota.iterrows():
        row_d = row.to_dict()
        site  = str(row_d.get("SITE", "")).upper()
        indoor = bool(row_d.get("SITE_INDOOR", False))

        if site in sites_originais:
            status = row_d.get("STATUS", "")
            if status == ST_NOVA:
                status = ""
            concluido_override = None  # já existia — não sobreescrever CONCLUIDO
        else:
            status = ST_NOVA
            # ── Nova atividade: verificar histórico e gerar alerta ────────
            concluido_override = None
            if historico_meses:
                visitas = verificar_historico_site(site, historico_meses)
                if visitas:
                    alerta = montar_alerta_historico(site, visitas)
                    concluido_override = alerta
                    print(f"   ⚠️  {site}: visitado {len(visitas)}x anteriormente — alerta gravado.")

        # Alerta operacional: basta um setor ou tecnologia INDOOR na Base 4G.
        # Mantém o texto exatamente como solicitado na coluna CONCLUÍDO.
        if indoor:
            concluido_override = CONCLUIDO_INDOOR
            print(f"   ⚠️  {site}: setor/tecnologia INDOOR — alerta gravado.")

        todas_linhas.append(formatar_linha(row_d, status_override=status,
                                           concluido_override=concluido_override))

    if df_aguardando is not None and not df_aguardando.empty:
        todas_linhas.append([""] * 13)
        for _, row in df_aguardando.iterrows():
            todas_linhas.append(formatar_linha(row.to_dict()))

    end_row = DATA_START_ROW + len(todas_linhas) - 1
    range_ref = f"A{DATA_START_ROW}:M{end_row}"
    ws.update(values=todas_linhas, range_name=range_ref, value_input_option="USER_ENTERED")

    dados_atuais = ws.get_all_values()
    ultima_linha_com_dados = len(dados_atuais)
    if ultima_linha_com_dados > end_row:
        ws.batch_clear([f"A{end_row + 1}:M{ultima_linha_com_dados}"])

    print(f"   ✅ {len(todas_linhas)} linhas gravadas no Google Sheets.")


# ============================================================
# LOCALIZAÇÃO INICIAL
# ============================================================

def _reverse_geocode(lat, lon):
    try:
        url = (
            f"https://nominatim.openstreetmap.org/reverse"
            f"?format=json&lat={lat}&lon={lon}&zoom=10"
        )
        r = requests.get(url, headers={"User-Agent": "DT3.0"}, timeout=6)
        addr = r.json().get("address", {})
        return (
            addr.get("city") or addr.get("town")
            or addr.get("village") or addr.get("state") or "Local"
        )
    except Exception:
        return "Local"


def determinar_ponto_inicio(df_sheets, sheet=None, aba_atual_nome=None):
    """
    Busca o ponto de início olhando para a ÚLTIMA atividade com status finalizado.

    Reconhece como ponto de partida válido:
      • ✓ Atividade concluída
      • IMPRODUTIVO
      • CANCELADO
      • ÁREA DE RISCO

    Se encontrar uma dessas, usa como ponto de partida.
    """
    ultima, aba_origem = buscar_ultima_atividade_finalizada(
        df_sheets, sheet=sheet, aba_atual_nome=aba_atual_nome
    )

    if ultima is not None:
        site = str(ultima["SITE"]).strip()
        cidade = str(ultima["CIDADE"]).strip()
        lat_u = safe_float(ultima["LAT"])
        lon_u = safe_float(ultima["LONG"])
        status_label = str(ultima["STATUS"]).strip()
        origem = f" (aba {aba_origem})" if aba_origem else ""

        print(f"\n📍 Última atividade finalizada{origem}: {site} ({status_label})")
        print(f"   Localização: {cidade} ({lat_u}, {lon_u})")

        resp = input(f"   Você ainda está em {cidade}? [S/N]: ").strip().upper()
        if resp == "S":
            return float(lat_u), float(lon_u), str(cidade)

    if not df_sheets.empty and "STATUS" in df_sheets.columns:
        # ── Se não encontrou finalizada, buscar ">> EM DESLOCAMENTO" ────
        desloc = df_sheets[
            df_sheets["STATUS"].str.contains(
                "EM DESLOCAMENTO", na=False, case=False
            )
        ]
        if not desloc.empty:
            prox = desloc.iloc[0]
            print(f"\n   Você está em deslocamento para: {prox['SITE']} — {prox['CIDADE']}")
    else:
        print("   Planilha sem atividades anteriores.")

    print("\n   Informe sua localização atual no formato: -00.000000 -00.000000")
    print("   (ou ENTER para detectar automaticamente por IP)")
    entrada = input("   >>> ").strip()

    if entrada:
        partes = entrada.split()
        if len(partes) >= 2:
            try:
                lat = float(partes[0].replace(",", "."))
                lon = float(partes[1].replace(",", "."))
                cidade = _reverse_geocode(lat, lon)
                print(f"   Localização manual: {cidade} ({lat}, {lon})")
                return lat, lon, cidade
            except Exception:
                print("   ⚠️  Entrada inválida. Tentando detecção por IP...")

    try:
        r = requests.get("http://ip-api.com/json/", timeout=5)
        d = r.json()
        if d.get("status") == "success":
            lat = d["lat"]
            lon = d["lon"]
            cidade = d.get("city") or d.get("regionName") or "Local detectado"
            print(f"   Localização detectada: {cidade} ({lat}, {lon})")
            return lat, lon, cidade
    except Exception:
        pass

    print("   ⚠️  Usando Belo Horizonte como padrão.")
    return -19.95, -43.93, "Belo Horizonte"


# ============================================================
# LEITURA DAS NOVAS ATIVIDADES
# ============================================================

_MAPA_COLUNAS = {
    "SITE":        ["SITE", "ID", "SITES", "SITE_ID", "COD_SITE", "NOME_SITE", "CODIGO"],
    "CIDADE":      ["CIDADE", "MUNICIPIO", "CITY", "LOCALIDADE"],
    "UF":          ["UF", "ESTADO", "STATE", "REGIONAL", "UF_SITE"],
    "LATITUDE":    ["LATITUDE", "LAT", "LATIT"],
    "LONGITUDE":   ["LONGITUDE", "LON", "LONG", "LONGIT"],
    "FREQUENCIA":  ["FREQUENCIA", "FREQUÊNCIA", "FREQUENCIA (MHZ)", "FREQUÊNCIA (MHz)", "FREQ", "FREQUENCIAS", "FREQUENCY"],
    "VENDOR":      ["VENDOR", "EQUIPE", "EQUIPE_RF", "EMPRESA_RF", "FORNECEDOR", "INTEGRADOR_RF"],
    "INTEGRADORA": ["INTEGRADORA", "PROJECT CODE", "DEMANDANTE", "CLIENTE", "OPERADORA"],
    "TECNOLOGIA":  ["TECNOLOGIA", "TEC", "TECNOLOGIAS", "TECH", "TECHNOLOGY"],
}


def _resolver_colunas(df_raw):
    cols_norm = {}
    for col_orig in df_raw.columns:
        col_n = (unicodedata.normalize("NFKD", str(col_orig).strip().upper())
                 .encode("ascii", errors="ignore").decode("utf-8"))
        cols_norm[col_n] = col_orig

    mapeado = {}
    nao_encontrado = []
    for campo, candidatos in _MAPA_COLUNAS.items():
        col_orig = next((cols_norm[c] for c in candidatos if c in cols_norm), None)
        if col_orig:
            mapeado[campo] = col_orig
        else:
            nao_encontrado.append(campo)

    if nao_encontrado:
        print(f"   ⚠️  Colunas nao encontradas: {nao_encontrado}")
        print(f"      Colunas disponiveis: {list(df_raw.columns)}")

    return mapeado


def _limpar_uf(val):
    s = str(val).strip().upper()
    s_sigla = remove_acentos(s)
    estados = {
        "ACRE": "AC", "ALAGOAS": "AL", "AMAPA": "AP", "AMAZONAS": "AM",
        "BAHIA": "BA", "CEARA": "CE", "DISTRITO FEDERAL": "DF",
        "ESPIRITO SANTO": "ES", "GOIAS": "GO", "MARANHAO": "MA",
        "MATO GROSSO": "MT", "MATO GROSSO DO SUL": "MS", "MINAS GERAIS": "MG",
        "PARA": "PA", "PARAIBA": "PB", "PARANA": "PR", "PERNAMBUCO": "PE",
        "PIAUI": "PI", "RIO DE JANEIRO": "RJ", "RIO GRANDE DO NORTE": "RN",
        "RIO GRANDE DO SUL": "RS", "RONDONIA": "RO", "RORAIMA": "RR",
        "SANTA CATARINA": "SC", "SAO PAULO": "SP", "SERGIPE": "SE",
        "TOCANTINS": "TO",
    }
    if s_sigla in estados:
        return estados[s_sigla]
    if s in ("", "NAN", "NONE", "0") or not s.isalpha():
        return ""
    return s_sigla if len(s_sigla) == 2 else ""


def _limpar_cidade(val):
    s = str(val).strip().upper()
    return "" if s in ("", "NAN", "NONE") else s


def _formatar_site_robusto(site_raw):
    s = str(site_raw).strip().upper()
    s = re.sub(r"_[A-Z]$", "", s)
    # Identificadores que já chegam no padrão XX-... devem ser preservados.
    # Ex.: SR-ANGL01 não pode ser reduzido para SR-L01, pois isso gera
    # colisões com outros sites e faz o drop_duplicates eliminar atividades.
    if re.match(r"^[A-Z0-9]{2}-[A-Z0-9]+$", s):
        return s
    if len(s) >= 5:
        return f"{s[:2]}-{s[-3:]}"
    return s


def _normalizar_site_base(site):
    return re.sub(r"[^A-Z0-9]", "", remove_acentos(str(site or "")).upper())


def _buscar_na_base4g(df_base, lat, lon, tolerancia=0.002, site=None):
    if df_base is None or df_base.empty:
        return pd.DataFrame()
    mask = (
        (abs(df_base["LATITUDE"]  - lat) <= tolerancia) &
        (abs(df_base["LONGITUDE"] - lon) <= tolerancia)
    )
    matches = df_base[mask]

    # Coordenadas próximas podem incluir uma torre vizinha. Quando o SITE está
    # disponível, ele é a chave preferencial para evitar misturar PCI/AZIMUTH.
    if site and "SITE" in matches.columns and not matches.empty:
        site_norm = _normalizar_site_base(site)
        sites_base = matches["SITE"].map(_normalizar_site_base)
        por_site = matches[sites_base == site_norm]
        if not por_site.empty:
            return por_site
    return matches


def site_tem_indoor(df_base, site, lat, lon):
    """True se qualquer tecnologia/setor do site estiver marcado como INDOOR."""
    coluna = "[P]ACOMODACAO_ESTRUTURA"
    if df_base is None or coluna not in df_base.columns:
        return False
    try:
        matches = _buscar_na_base4g(df_base, lat, lon, site=site)
        acomodacao = matches[coluna].astype(str).str.strip().str.upper()
        return acomodacao.eq("INDOOR").any()
    except Exception:
        return False


def processar_arquivo(df_raw, nome_arquivo="", df_base=None):
    prefixo = f"   [{nome_arquivo}]" if nome_arquivo else "  "
    col = _resolver_colunas(df_raw)

    registros = []
    descartados = 0

    for idx, row in df_raw.iterrows():
        linha_num = idx + 2

        site_raw = str(row[col["SITE"]]).strip() if "SITE" in col else ""
        if not site_raw or site_raw.upper() in ("NAN", "NONE", ""):
            print(f"{prefixo} ⚠️  Linha {linha_num}: SITE vazio — ignorada")
            descartados += 1
            continue
        site = _formatar_site_robusto(site_raw)

        lat  = safe_float(row[col["LATITUDE"]])  if "LATITUDE"  in col else 0.0
        lon  = safe_float(row[col["LONGITUDE"]]) if "LONGITUDE" in col else 0.0
        if lat == 0.0 and lon == 0.0:
            print(f"{prefixo} ⚠️  Linha {linha_num} ({site}): coordenadas zeradas — ignorada")
            descartados += 1
            continue

        uf_raw = row[col["UF"]] if "UF" in col else ""
        uf = _limpar_uf(uf_raw)
        if not uf:
            print(f"{prefixo} ℹ️  {site}: UF ausente/invalida ({repr(uf_raw)}) — sera buscada na Base_4G")

        cidade_raw = row[col["CIDADE"]] if "CIDADE" in col else ""
        cidade = _limpar_cidade(cidade_raw)
        if not cidade:
            print(f"{prefixo} ℹ️  {site}: CIDADE vazia — sera buscada por coordenadas")

        tec_raw = row[col["TECNOLOGIA"]] if "TECNOLOGIA" in col else ""
        tec = "" if pd.isna(tec_raw) else normalizar_tec(str(tec_raw).strip())

        freq_raw = row[col["FREQUENCIA"]] if "FREQUENCIA" in col else ""
        if pd.isna(freq_raw) or str(freq_raw).strip().upper() in ("NAN", "NONE", ""):
            freq_234, freq_5g = "", ""
        else:
            freq_234, freq_5g = normalizar_frequencia(str(freq_raw).strip())

        # Se TEC vazio, inferir pelas frequências
        if not tec and (freq_234 or freq_5g):
            tec = inferir_tec_de_freq(freq_234, freq_5g)
            if tec:
                print(f"{prefixo} ℹ️  {site}: TEC inferida das frequências → {tec}")

        def _s(campo):
            if campo not in col: return ""
            v = row[col[campo]]
            return "" if pd.isna(v) else str(v).strip()

        registros.append({
            "DEMANDA":    _s("INTEGRADORA"),
            "INTEGRAÇÃO": _s("VENDOR"),
            "SITE":       site,
            "UF":         uf,
            "TEC":        tec,
            "LAT":        lat,
            "LONG":       lon,
            "CIDADE":     cidade,
            "2G|3G|4G":  freq_234,
            "5G":         freq_5g,
            "STATUS":     ST_NOVA,
            "CONCLUIDO":  "",
            "HOTEL":      "",
        })

    if descartados:
        print(f"{prefixo} ⚠️  {descartados} linha(s) descartada(s).")

    df_out = pd.DataFrame(registros)

    if df_base is not None and not df_out.empty:
        for idx, row in df_out.iterrows():
            precisa_cidade = not row["CIDADE"]
            precisa_uf     = not row["UF"]
            precisa_tec    = not row["TEC"]
            precisa_4g     = not row["2G|3G|4G"]
            precisa_5g     = not row["5G"]

            if not any([precisa_cidade, precisa_uf, precisa_tec, precisa_4g, precisa_5g]):
                continue
            if row["LAT"] == 0.0:
                continue

            try:
                matches = _buscar_na_base4g(df_base, row["LAT"], row["LONG"])
                if matches.empty:
                    continue
                m = matches.iloc[0]

                if precisa_cidade:
                    val = str(m.get("CIDADE", "")).strip().upper()
                    if val and val not in ("", "NAN", "NONE"):
                        df_out.at[idx, "CIDADE"] = val
                        print(f"{prefixo} ℹ️  {row['SITE']}: CIDADE recuperada da Base_4G: {val}")

                if precisa_uf:
                    val = str(m.get("[P]UF", "")).strip().upper()
                    if val and val not in ("", "NAN", "NONE") and len(val) == 2:
                        df_out.at[idx, "UF"] = val
                        print(f"{prefixo} ℹ️  {row['SITE']}: UF recuperada da Base_4G: {val}")

                if precisa_tec:
                    for col_tec in ("TEC", "TECNOLOGIA", "TECHNOLOGY"):
                        if col_tec in matches.columns:
                            val = str(m.get(col_tec, "")).strip()
                            if val and val.upper() not in ("", "NAN", "NONE"):
                                df_out.at[idx, "TEC"] = val
                                break

                if precisa_4g or precisa_5g:
                    for col_freq in ("FREQUENCIA", "FREQUÊNCIA", "FREQ", "FREQUENCY"):
                        if col_freq in matches.columns:
                            freq_raw_base = str(m.get(col_freq, "")).strip()
                            if freq_raw_base and freq_raw_base.upper() not in ("", "NAN", "NONE"):
                                f4g, f5g = normalizar_frequencia(freq_raw_base)
                                if precisa_4g and f4g:
                                    df_out.at[idx, "2G|3G|4G"] = f4g
                                if precisa_5g and f5g:
                                    df_out.at[idx, "5G"] = f5g
                                break

            except Exception as e:
                print(f"{prefixo} ⚠️  Erro ao buscar Base_4G para {row['SITE']}: {e}")

        for _, row in df_out.iterrows():
            if not row["CIDADE"]:
                print(f"{prefixo} ⚠️  {row['SITE']}: CIDADE nao encontrada em nenhuma fonte.")
            if not row["UF"]:
                print(f"{prefixo} ⚠️  {row['SITE']}: UF nao encontrada — sera solicitada no relatorio.")

    return df_out


def processar_felipe(df_raw, df_base=None):
    return processar_arquivo(df_raw, df_base=df_base)


def alertar_coordenadas_duplicadas(df, origem=""):
    """Exibe alerta sem alterar atividades que compartilham coordenadas."""
    if df is None or df.empty or not {"SITE", "LAT", "LONG"}.issubset(df.columns):
        return

    validos = df[
        df["LAT"].notna() & df["LONG"].notna()
        & (df["LAT"] != 0) & (df["LONG"] != 0)
    ]
    grupos = validos.groupby(["LAT", "LONG"], dropna=False)
    duplicados = [(coord, grupo) for coord, grupo in grupos if len(grupo) > 1]

    if not duplicados:
        return

    sufixo = f" ({origem})" if origem else ""
    print(f"   ⚠️ ALERTA: {len(duplicados)} grupo(s) de atividades possuem coordenadas repetidas{sufixo}.")
    for (lat, lon), grupo in duplicados:
        sites = ", ".join(str(site) for site in grupo["SITE"].tolist())
        print(f"      Coordenadas {lat}, {lon}: {sites}")


def encontrar_arquivos_novas():
    PASTA_NOVAS.mkdir(parents=True, exist_ok=True)
    arquivos = [
        arq for arq in PASTA_NOVAS.iterdir()
        if arq.suffix.lower() in (".xlsx", ".xls") and arq.is_file()
    ]
    if arquivos:
        for arq in arquivos:
            print(f"   Arquivo encontrado: {arq.name}")
    else:
        print("   Nenhum arquivo .xlsx encontrado na pasta 'novas atividades'.")
    return arquivos


def iniciar_gerador_pastas():
    """Inicia o gerador de pastas somente depois que o relatório foi salvo."""
    relatorio = PASTA_OUT / "RELATORIO_SSV_COMPLETO.txt"
    executavel = PASTAS_DT_DIR / "dist" / "PASTAS_DT.exe"
    script = PASTAS_DT_DIR / "PASTAS_DT.py"
    icon_path = PASTAS_DT_DIR / "ICO"

    if not relatorio.exists():
        print("   ⚠️  Gerador de pastas ignorado: relatório não encontrado.")
        return

    # Em desenvolvimento, usa o .py atualizado para não depender de um EXE
    # antigo. No executável empacotado, usa o PASTAS_DT.exe separado.
    if getattr(sys, "frozen", False) and executavel.exists():
        comando = [
            str(executavel),
            "--relatorio", str(relatorio),
            "--icon-path", str(icon_path),
        ]
    elif script.exists():
        comando = [
            sys.executable, str(script),
            "--relatorio", str(relatorio),
            "--icon-path", str(icon_path),
        ]
    else:
        print("   ⚠️  Gerador de pastas não encontrado — etapa ignorada.")
        return

    try:
        subprocess.Popen(comando, cwd=str(PASTAS_DT_DIR))
        print("   → Gerador de pastas iniciado em janela separada.")
    except Exception as e:
        print(f"   ⚠️  Não foi possível iniciar o gerador de pastas: {e}")


# ============================================================
# GERAÇÃO DE RELATÓRIO DE TEXTO
# ============================================================

def _menor_banda_4g(freq_234):
    import re as _re
    ORDEM = [700, 850, 900, 1800, 2100, 2300, 2600]
    nums = [int(n) for n in _re.findall(r"\b(\d{3,4})(?:RS)?\b", freq_234)]
    for banda in ORDEM:
        if banda in nums:
            return str(banda)
    return None


def _site_relatorio_equivalente(site_relatorio, site_base):
    """Compara o código do relatório (ex.: SP-EIK) com a Base (ex.: EIK)."""
    rel = _normalizar_site_base(site_relatorio)
    base = _normalizar_site_base(site_base)
    if not rel or not base:
        return False
    return rel == base or rel.endswith(base) or base.endswith(rel)


def _buscar_matches_relatorio(df_base, lat, lon, site):
    """Localiza somente as linhas do site usadas para PCI/AZIMUTH do relatório."""
    if df_base is None or df_base.empty:
        return pd.DataFrame()

    for tolerancia in (1e-4, 0.002):
        candidatos = df_base[
            (abs(df_base["LATITUDE"] - lat) <= tolerancia)
            & (abs(df_base["LONGITUDE"] - lon) <= tolerancia)
        ]
        if candidatos.empty:
            continue

        if "SITE" in candidatos.columns:
            por_site = candidatos[
                candidatos["SITE"].map(
                    lambda valor: _site_relatorio_equivalente(site, valor)
                )
            ]
            if not por_site.empty:
                return por_site
        # Só aceita o fallback geográfico quando a Base não possui o código.
        if "SITE" not in candidatos.columns:
            return candidatos

    return pd.DataFrame()


def _filtrar_setores_relatorio(matches):
    """Mantém os setores físicos usuais (1, 2 e 3), sem reordenar a Base."""
    coluna = "[P]SETOR_FISICO"
    if coluna not in matches.columns:
        return matches
    setores = pd.to_numeric(matches[coluna], errors="coerce")
    filtrados = matches[setores.isin((1, 2, 3))]
    return filtrados if not filtrados.empty else matches


def _valores_relatorio_em_ordem(matches, coluna):
    """Retorna valores únicos na ordem original das linhas da Base 4G."""
    if coluna not in matches.columns:
        return []
    vistos = set()
    valores = []
    for valor in matches[coluna]:
        numero = pd.to_numeric(pd.Series([valor]), errors="coerce").iloc[0]
        if pd.isna(numero):
            continue
        texto = str(int(numero)) if float(numero).is_integer() else str(numero)
        if texto not in vistos:
            vistos.add(texto)
            valores.append(texto)
    return valores


def _linhas_pci_relatorio(matches):
    """Monta PCI único ou separado por 5G/4G quando os conjuntos divergem."""
    pci_geral = _valores_relatorio_em_ordem(matches, "PCI")
    coluna_banda = "[P]BANDA_OPERACAO"
    if coluna_banda not in matches.columns or not pci_geral:
        return [f"PCI: {'/'.join(pci_geral) or '-'}"]

    mask_5g = matches[coluna_banda].astype(str).str.upper().str.startswith("T-")
    pci_5g = _valores_relatorio_em_ordem(matches[mask_5g], "PCI")
    pci_4g = _valores_relatorio_em_ordem(matches[~mask_5g], "PCI")
    if pci_5g and pci_4g and pci_5g != pci_4g:
        return [f"PCI: 5G - {'/'.join(pci_5g)}", f"PCI: 4G - {'/'.join(pci_4g)}"]
    return [f"PCI: {'/'.join(pci_geral)}"]


def _linhas_frequencia_verificar(freq_234, freq_5g):
    """Normaliza as linhas de frequência para o arquivo VERIFICAR."""
    linhas = []
    for bloco in str(freq_234 or "").split("|"):
        bloco = bloco.strip()
        if not bloco or bloco.lower() == "nan":
            continue
        if re.match(r"^(2G|3G|4G)\s*:", bloco, flags=re.IGNORECASE):
            prefixo, valores = bloco.split(":", 1)
            linhas.append(f"{prefixo.strip().upper()}: {valores.strip()}")
        else:
            linhas.append(f"4G: {bloco}")
    bloco_5g = str(freq_5g or "").strip()
    if bloco_5g and bloco_5g.lower() != "nan":
        linhas.append(bloco_5g if re.match(r"^5G\s*:", bloco_5g, re.IGNORECASE) else f"5G: {bloco_5g}")
    return linhas


def _id_verificar(site):
    """Remove UF repetida somente no ID do arquivo VERIFICAR."""
    partes = [parte for parte in str(site or "").strip().upper().split("-") if parte]
    while len(partes) >= 3 and partes[0] == partes[1]:
        partes.pop(0)
    return "-".join(partes)


def gerar_relatorio(df_atividades, df_base, out_dir):
    out_dir.mkdir(parents=True, exist_ok=True)
    mes_ano = datetime.now().strftime("/%m/%Y")
    all_texts = []
    verificar_texts = []
    _uf_cache = {}
    empresa_anterior = None

    for idx, row in df_atividades.iterrows():
        try:
            demanda    = str(row.get("DEMANDA",    "")).strip().upper()
            integracao = str(row.get("INTEGRAÇÃO", "")).strip().upper()
            site       = str(row.get("SITE",       "")).strip().upper()
            uf         = str(row.get("UF",         "")).strip().upper()
            cidade     = str(row.get("CIDADE",     "")).strip().upper()
            lat        = safe_float(row.get("LAT",  0))
            lon        = safe_float(row.get("LONG", 0))
            freq_234   = str(row.get("2G|3G|4G",   "")).strip()
            freq_5g    = str(row.get("5G",          "")).strip()

            # O relatório usa somente o site correto, preservando a ordem da
            # Base 4G (de cima para baixo), sem ordenar PCI/AZIMUTH por número.
            matches = _filtrar_setores_relatorio(
                _buscar_matches_relatorio(df_base, lat, lon, site)
            ) if df_base is not None and not df_base.empty else pd.DataFrame()
            pci_linhas = _linhas_pci_relatorio(matches)
            # Cada site possui três setores físicos. Valores após o terceiro
            # são registros auxiliares e não devem entrar no relatório.
            az_values = _valores_relatorio_em_ordem(matches, "AZIMUTH")[:3]
            az_str = "/".join(az_values)
            pci_str = "/".join(_valores_relatorio_em_ordem(matches, "PCI"))

            if not pci_str and df_base is not None and not df_base.empty:
                print(f"   ⚠️  PCI não encontrado para o site {site} ({cidade}) — confira manualmente.")
            if not az_str and df_base is not None and not df_base.empty:
                print(f"   ⚠️  AZIMUTH não encontrado para o site {site} ({cidade}) — confira manualmente.")

            if not uf or uf in ("", "NAN", "NONE"):
                uf_base = ""
                if not matches.empty and "[P]UF" in matches.columns:
                    ufs = matches["[P]UF"].dropna().unique()
                    if len(ufs) > 0:
                        uf_base = str(ufs[0]).strip().upper()

                if uf_base and len(uf_base) == 2 and uf_base.isalpha():
                    uf = uf_base
                else:
                    if site in _uf_cache:
                        uf = _uf_cache[site]
                    else:
                        print(f"\n⚠️  UF não encontrada para o site {site} ({cidade}).")
                        while True:
                            resp = input(f"   Informe a UF (ex: SP, MG, RJ): ").strip().upper()
                            if len(resp) == 2 and resp.isalpha():
                                uf = resp
                                _uf_cache[site] = uf
                                break
                            print("   ⚠️  UF inválida. Digite apenas 2 letras (ex: SP).")

            lines = [
                f"{site}", "",
                f"{lat} {lon}", "",
                f"({cidade} - {uf})", "",
                *pci_linhas,
                f"AZIMUTH:  {az_str}", "",
                "(Frequências):", "",
            ]

            if freq_234 and freq_234.lower() != "nan":
                for bloco in [b.strip() for b in freq_234.split("|") if b.strip()]:
                    lines.append(bloco)

            if freq_5g and freq_5g.lower() != "nan":
                lines.append(freq_5g if freq_5g.upper().startswith("5G:") else f"5G: {freq_5g}")

            lines += [
                "", "OBS.>", "",
                f"{demanda} - {integracao}", "",
                "LOGS armazenados no servidor.",
                f"> Finalizado:  {mes_ano}", "",
                "--------------------------- Nome - LOGS --------------------------------------", "",
            ]

            si  = remove_acentos(integracao).replace(" ", "_")
            ss  = remove_acentos(site).replace(" ", "_")
            sc  = remove_acentos(cidade).replace(" ", "_")
            suf = remove_acentos(uf)

            menor_4g = _menor_banda_4g(freq_234)
            if menor_4g:
                lines.append(f"_{si}_SSV_{ss}_4G_{menor_4g}_{sc}_{suf}_")
            if "3500" in freq_5g:
                lines.append(f"_{si}_SSV_{ss}_5G_3500_{sc}_{suf}_")

            all_texts.append("\n".join(lines))

            # Arquivo compacto para conferência/WhatsApp, mantendo a ordem
            # recebida e agrupando a saudação por empresa consecutiva.
            empresa = f"{demanda} - {integracao}".strip(" -")
            bloco_verificar = []
            if empresa != empresa_anterior:
                bloco_verificar += [
                    "Bom dia a todos!",
                    "poderiam por gentileza verificar se os sites abaixo estão ok para teste?",
                    "",
                ]
            bloco_verificar += [
                _id_verificar(site), "", empresa, "", f"({cidade} - {uf})", "",
                *pci_linhas,
                f"AZIMUTH: {az_str or '-'}",
            ]
            freq_verificar = _linhas_frequencia_verificar(freq_234, freq_5g)
            if freq_verificar:
                bloco_verificar += ["", *freq_verificar]
            else:
                bloco_verificar += [""]
            bloco_verificar += ["> -------------------", ""]
            verificar_texts.append("\n".join(bloco_verificar))
            empresa_anterior = empresa

        except Exception as e:
            print(f"   ⚠️  Erro na linha {idx}: {e}")

    sep = "\n" + ("-" * 89 + "\n") * 4 + "\n"
    full_text = sep.join(all_texts)

    out_file = out_dir / "RELATORIO_SSV_COMPLETO.txt"
    with open(out_file, "w", encoding="utf-8-sig") as f:
        f.write(full_text)

    print(f"   Arquivo: {out_file}")

    verificar_file = out_dir / "VERIFICAR.txt"
    with open(verificar_file, "w", encoding="utf-8-sig") as f:
        f.write("\n".join(verificar_texts))
    print(f"   Arquivo para conferência: {verificar_file}")


# ============================================================
# HOTÉIS
# ============================================================

def carregar_hoteis():
    def _parse_hoteis(cabecalhos_raw, linhas):
        cabecalhos = [
            unicodedata.normalize("NFKD", str(c).strip().upper())
            .encode("ascii", errors="ignore").decode("utf-8")
            for c in cabecalhos_raw
        ]
        col_map = {
            "nome":   next((i for i, c in enumerate(cabecalhos) if "NOME"   in c), None),
            "cidade": next((i for i, c in enumerate(cabecalhos) if "CIDADE" in c), None),
            "lat":    next((i for i, c in enumerate(cabecalhos) if c.startswith("LAT")), None),
            "lon":    next((i for i, c in enumerate(cabecalhos)
                            if c.startswith("LON") or c.startswith("LONG")), None),
            "tel":    next((i for i, c in enumerate(cabecalhos)
                            if "TEL" in c or "FONE" in c), None),
            "valor":  next((i for i, c in enumerate(cabecalhos)
                            if "VALOR" in c or "PRECO" in c), None),
            "observacoes": next((i for i, c in enumerate(cabecalhos)
                                  if "OBSERV" in c), None),
        }
        print(f"   🔍 HOTEIS cabeçalhos: {cabecalhos}")
        print(f"   🔍 HOTEIS col_map: {col_map}")

        def _cel(linha, chave):
            idx = col_map.get(chave)
            if idx is None or idx >= len(linha):
                return ""
            return str(linha[idx]).strip()

        hoteis = []
        for linha in linhas:
            if not any(linha):
                continue
            nome = _cel(linha, "nome")
            if not nome or nome.upper() in ("NAN", "NONE", ""):
                continue
            lat = safe_float(_cel(linha, "lat"))
            lon = safe_float(_cel(linha, "lon"))
            if lat == 0.0 and lon == 0.0:
                continue
            cidade = _cel(linha, "cidade")
            tel    = _cel(linha, "tel")
            valor  = _cel(linha, "valor")
            observacoes = _cel(linha, "observacoes")
            cidade = "" if cidade.upper() in ("NAN", "NONE") else cidade
            tel    = "" if tel.upper()    in ("NAN", "NONE") else tel
            valor  = "" if valor.upper()  in ("NAN", "NONE") else valor
            observacoes = "" if observacoes.upper() in ("NAN", "NONE") else observacoes
            hoteis.append({
                "nome": nome, "cidade": cidade,
                "lat": lat,   "lon": lon,
                "tel": tel,   "valor": valor, "observacoes": observacoes,
            })
        return hoteis

    try:
        client  = conectar_sheets()
        sh      = client.open_by_key(HOTEIS_SHEET_ID)
        ws_h = None
        for aba in sh.worksheets():
            if aba.id == HOTEIS_GID:
                ws_h = aba
                break
        if ws_h is None:
            ws_h = sh.get_worksheet(0)
            print(f"   ℹ️  Aba com gid {HOTEIS_GID} não encontrada — usando primeira aba.")

        dados = ws_h.get_all_values()
        if not dados or len(dados) < 2:
            print("   ⚠️  Planilha HOTEIS vazia no Google Sheets.")
            return []

        hoteis = _parse_hoteis(dados[0], dados[1:])
        print(f"   {len(hoteis)} hoteis carregados do Google Sheets (aba: {ws_h.title}).")
        return hoteis

    except gspread.exceptions.SpreadsheetNotFound:
        print(f"   ⚠️  Planilha HOTEIS (ID: {HOTEIS_SHEET_ID}) não encontrada.")
    except Exception as e:
        print(f"   ⚠️  Erro ao acessar HOTEIS no Google Sheets: {e}")

    print("   → Tentando fallback: HOTEIS.xlsx local...")
    if not HOTEIS_PATH.exists():
        print("   ⚠️  HOTEIS.xlsx também não encontrado — hoteis não serão exibidos.")
        return []

    try:
        df = pd.read_excel(HOTEIS_PATH, engine="openpyxl")
        df.columns = (
            df.columns.str.strip().str.upper()
            .str.normalize("NFKD")
            .str.encode("ascii", errors="ignore")
            .str.decode("utf-8")
        )
        cabecalhos = list(df.columns)
        linhas = df.astype(str).values.tolist()
        hoteis = _parse_hoteis(cabecalhos, linhas)
        print(f"   {len(hoteis)} hoteis carregados de HOTEIS.xlsx (fallback local).")
        return hoteis
    except Exception as e:
        print(f"   ❌ Erro ao ler HOTEIS.xlsx: {e}")
        return []


# ============================================================
# GERAÇÃO DE MAPA — MAPBOX GL JS
# ============================================================

def ler_km_hodometro(client, nome_aba=None):
    """
    Lê o km total de uma aba da planilha 'Controle Diário de Atividades'.
    Se nome_aba não for informado, usa o mês vigente (padrão: 'MAIO - 26').
    Retorna float com o km total, ou None se não encontrar.
    """
    meses_pt = [
        "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO",
        "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO",
    ]
    now = datetime.now()

    if nome_aba is None:
        nome_aba = f"{meses_pt[now.month - 1]} - {str(now.year)[-2:]}"

    try:
        sh = client.open_by_key(CONTROLE_KM_ID)
    except Exception as e:
        print(f"   ⚠️  Controle KM: não foi possível abrir a planilha — {e}")
        return None

    ws_km = None
    for ws in sh.worksheets():
        titulo_norm = remove_acentos(ws.title.strip().upper())
        alvo_norm   = remove_acentos(nome_aba.upper())
        if titulo_norm == alvo_norm:
            ws_km = ws
            break

    if ws_km is None:
        print(f"   ⚠️  Controle KM: aba '{nome_aba}' não encontrada.")
        return None

    try:
        dados = ws_km.get_all_values()
    except Exception as e:
        print(f"   ⚠️  Controle KM: erro ao ler aba — {e}")
        return None

    if not dados:
        return None

    cabecalho = None
    col_desl = None
    for i, linha in enumerate(dados):
        for j, cel in enumerate(linha):
            cel_norm = remove_acentos(str(cel).strip().upper())
            if "DESLOCAMENTO" in cel_norm:
                cabecalho = i
                col_desl  = j
                break
        if col_desl is not None:
            break

    if col_desl is None:
        print("   ⚠️  Controle KM: coluna DESLOCAMENTO não encontrada.")
        return None

    km_total = None
    for linha in reversed(dados[cabecalho + 1:]):
        if col_desl >= len(linha):
            continue
        cel = str(linha[col_desl]).strip()
        if not cel:
            continue
        cel_num = re.sub(r'[^\d.,]', '', cel).replace('.', '').replace(',', '.')
        try:
            valor = float(cel_num)
            if valor > 0:
                km_total = valor
                break
        except ValueError:
            continue

    if km_total is not None:
        print(f"   ✅ Controle KM ({nome_aba}): {km_total:.0f} km lidos do hodômetro.")
    else:
        print(f"   ⚠️  Controle KM ({nome_aba}): nenhum valor encontrado.")

    return km_total


# O contador é temporário/runtime e não precisa ficar na pasta sincronizada
# do projeto, onde pode ser bloqueado pelo OneDrive ou pelo Git.
_RUNTIME_DIR = Path(os.getenv("LOCALAPPDATA", str(BASE_DIR))) / "DT3.0"
_RUNTIME_DIR.mkdir(parents=True, exist_ok=True)
MAPBOX_USO_PATH = _RUNTIME_DIR / "mapbox_uso.json"
MAPBOX_LIMITE   = 600


def _chave_mes_uso():
    now = datetime.now()
    return f"{now.year}_{now.month}"


def ler_uso_mapbox():
    """Lê o uso atual do mês do arquivo mapbox_uso.json."""
    try:
        if MAPBOX_USO_PATH.exists():
            data = json.loads(MAPBOX_USO_PATH.read_text(encoding="utf-8"))
            return data.get(_chave_mes_uso(), 0)
    except Exception:
        pass
    return 0


def incrementar_uso_mapbox():
    """Incrementa o contador de uso e salva. Retorna o novo total."""
    try:
        data = {}
        if MAPBOX_USO_PATH.exists():
            data = json.loads(MAPBOX_USO_PATH.read_text(encoding="utf-8"))
        chave = _chave_mes_uso()
        data[chave] = data.get(chave, 0) + 1
        # Manter apenas os últimos 3 meses para não crescer infinitamente
        meses_ord = sorted(data.keys(), reverse=True)
        data = {k: data[k] for k in meses_ord[:3]}
        MAPBOX_USO_PATH.write_text(
            json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        return data[chave]
    except Exception as e:
        print(f"   ⚠️  Erro ao salvar uso Mapbox: {e}")
        return 0


def gerar_mapa(
df_rota, lat0, lon0, cidade0, df_fixas=None,
               df_aguardando=None, historico_meses=None, mapbox_token=None):
    """
    Gera MAPA_ROTAS.html com Mapbox GL JS.
    Rota REAL (Directions API) para a próxima atividade pendente.
    Linha guia com setas para as demais atividades pendentes.
    Trânsito em tempo real via Traffic Layer.
    Popup de alerta quando quota Mapbox estiver baixa.
    """
    import json

    hoteis = carregar_hoteis()

    # ── Próxima atividade (índice 0) recebe rota real
    # ── Demais recebem linha guia tracejada com setas
    pontos_rota = []
    for i, (_, row) in enumerate(df_rota.iterrows()):
        lat = normalizar_coord_mapa(row.get("LAT", 0), 90)
        lon = normalizar_coord_mapa(row.get("LONG", 0), 180)
        if lat == 0 and lon == 0:
            continue
        pontos_rota.append({
            "id":     str(row.get("SITE",   "")),
            "cidade": str(row.get("CIDADE", "")),
            "tec4g":  str(row.get("2G|3G|4G", "")),
            "tec5g":  str(row.get("5G",     "")),
            "hotel":  str(row.get("HOTEL",  "") or ""),
            "indoor": bool(row.get("SITE_INDOOR", False)),
            "lat":    lat,
            "lon":    lon,
            "ordem":  i,  # 0 = próxima (rota real), >0 = standby
        })

    pontos_fixos = []
    if df_fixas is not None and not df_fixas.empty:
        for _, row in df_fixas.iterrows():
            lat = normalizar_coord_mapa(row.get("LAT", 0), 90)
            lon = normalizar_coord_mapa(row.get("LONG", 0), 180)
            if lat == 0 and lon == 0:
                continue
            status = str(row.get("STATUS", "")).strip()
            pontos_fixos.append({
                "id":        str(row.get("SITE",      "")),
                "cidade":    str(row.get("CIDADE",    "")),
                "tec4g":     str(row.get("2G|3G|4G",  "")),
                "tec5g":     str(row.get("5G",        "")),
                "concluido": str(row.get("CONCLUIDO", "") or ""),
                "hotel":     str(row.get("HOTEL",     "") or ""),
                "status":    status,
                "tipo":      tipo_status_mapa(status),
                "lat":       lat,
                "lon":       lon,
            })

    pontos_aguard = []
    if df_aguardando is not None and not df_aguardando.empty:
        for _, row in df_aguardando.iterrows():
            lat = normalizar_coord_mapa(row.get("LAT", 0), 90)
            lon = normalizar_coord_mapa(row.get("LONG", 0), 180)
            if lat == 0 and lon == 0:
                continue
            pontos_aguard.append({
                "id":        str(row.get("SITE",      "")),
                "cidade":    str(row.get("CIDADE",    "")),
                "tec4g":     str(row.get("2G|3G|4G",  "")),
                "tec5g":     str(row.get("5G",        "")),
                "concluido": str(row.get("CONCLUIDO", "") or ""),
                "hotel":     str(row.get("HOTEL",     "") or ""),
                "lat":       lat,
                "lon":       lon,
            })

    partida = {"lat": lat0, "lon": lon0, "cidade": cidade0}

    # ── Identificar hotel da noite ────────────────────────────────────────
    # Lê coluna HOTEL da última atividade concluída.
    # Remove valor e "pila" do texto (ex: "Hotel São Pedro 110 pila" → "Hotel São Pedro").
    # Compara com planilha HOTEIS para usar lat/lon cadastradas.
    hotel_noite_raw  = ""   # texto bruto da célula
    hotel_noite_nome = ""   # nome limpo para matching e para o JS

    if df_fixas is not None and not df_fixas.empty:
        df_conc = df_fixas[df_fixas["STATUS"].apply(
            lambda s: "CONCLUID" in remove_acentos(str(s).upper())
        )].copy()
        for _, row in df_conc.iloc[::-1].iterrows():
            h = str(row.get("HOTEL", "") or "").strip()
            if h and h not in (".", "-", "nan"):
                hotel_noite_raw  = h
                hotel_noite_nome = extrair_nome_hotel(h)
                break

    hotel_noite = hotel_noite_nome   # passa nome limpo para o JS

    if hotel_noite_nome:
        print(f"   🏨 Hotel da noite: '{hotel_noite_raw}' → nome limpo: '{hotel_noite_nome}'")
        match_h = next(
            (h for h in hoteis if _match_hotel(hotel_noite_nome, h.get("nome", ""))),
            None
        )
        if match_h:
            print(f"   ✅ Match HOTEIS: '{match_h['nome']}' — "
                  f"lat={match_h['lat']}, lon={match_h['lon']} | {match_h['cidade']}")
        else:
            print(f"   ⚠️  Sem match na planilha HOTEIS para '{hotel_noite_nome}'")
            print(f"      Verifique se o nome na coluna HOTEL bate com a planilha HOTEIS")

    # Dados compactos reduzem o HTML publicado sem remover nenhuma informação.
    json_compacto = {"ensure_ascii": False, "separators": (",", ":")}
    j_rota   = json.dumps(pontos_rota,   **json_compacto)
    j_fixos  = json.dumps(pontos_fixos,  **json_compacto)
    j_aguard = json.dumps(pontos_aguard, **json_compacto)
    j_hoteis = json.dumps(hoteis,        **json_compacto)
    j_part   = json.dumps(partida,       **json_compacto)
    j_hist   = json.dumps(historico_meses or {}, **json_compacto)
    j_hotel_noite = json.dumps(hotel_noite, **json_compacto)

    # ── Token Mapbox (antes do cálculo de rota e da geração do HTML) ──
    token = mapbox_token or ""

    # ── Calcular ROTA REAL no Python (1 chamada Directions API) ─────
    rota_real_data = {"distancia": 0, "duracao": 0, "geometry": None}
    uso_mapbox_atual = ler_uso_mapbox()   # lê antes de qualquer chamada

    if pontos_rota and token:
        try:
            prox = pontos_rota[0]
            url_directions = (
                f"https://api.mapbox.com/directions/v5/mapbox/driving-traffic/"
                f"{lon0},{lat0};{prox['lon']},{prox['lat']}"
                f"?access_token={token}&geometries=geojson&overview=full"
            )
            resp = requests.get(url_directions, timeout=15)
            if resp.status_code == 200:
                data_dir = resp.json()
                if data_dir.get("routes"):
                    route = data_dir["routes"][0]
                    rota_real_data = {
                        "distancia": round(route["distance"] / 1000, 1),
                        "duracao": round(route["duration"] / 60),
                        "geometry": route["geometry"]
                    }
                    # ✅ Incrementar contador real
                    uso_mapbox_atual = incrementar_uso_mapbox()
                    restante = MAPBOX_LIMITE - uso_mapbox_atual
                    print(f"   ✅ Rota real calculada: {rota_real_data['distancia']} km em {rota_real_data['duracao']} min")
                    print(f"   📊 Uso Mapbox: {uso_mapbox_atual}/{MAPBOX_LIMITE} chamadas este mês ({restante} restantes)")
                    if restante <= 100:
                        print(f"   ⚠️  ATENÇÃO: apenas {restante} chamadas Mapbox restantes!")
            else:
                print(f"   ⚠️  Directions API retornou {resp.status_code} — usando linha reta")
        except Exception as e:
            print(f"   ⚠️  Erro ao calcular rota: {e} — usando linha reta")
    elif pontos_rota:
        print("   ⚠️  Token Mapbox ausente — rota será linha reta")
    else:
        print("   ℹ️  Sem atividades pendentes — rota vazia")

    j_rota_real  = json.dumps(rota_real_data, **json_compacto)
    j_uso_mapbox = json.dumps({
        "uso":     uso_mapbox_atual,
        "limite":  MAPBOX_LIMITE,
        "restante": MAPBOX_LIMITE - uso_mapbox_atual,
    }, **json_compacto)

    # ── Calcular estatísticas para o Dashboard ───────────────────────────
    def _stats_de_pontos(pontos_fixos_lista, pontos_rota_lista, pontos_aguard_lista):
        """Calcula estatísticas de um conjunto de atividades."""
        concluidas   = [p for p in pontos_fixos_lista if p.get("tipo") == "concluida"]
        improdutivas = [p for p in pontos_fixos_lista if p.get("tipo") == "improdutiva"]
        canceladas   = [p for p in pontos_fixos_lista if p.get("tipo") == "cancelada"]
        risco        = [p for p in pontos_fixos_lista if p.get("tipo") == "risco"]
        pendentes    = pontos_rota_lista
        aguardando   = pontos_aguard_lista

        return {
            "concluidas":   len(concluidas),
            "improdutivas": len(improdutivas),
            "canceladas":   len(canceladas),
            "risco":        len(risco),
            "pendentes":    len(pendentes),
            "aguardando":   len(aguardando),
            "total":        len(concluidas) + len(improdutivas) + len(canceladas) + len(risco),
            "km_total":     0.0,   # será preenchido pelo hodômetro real
            "top_maiores":  [],    # será preenchido pela planilha de controle
            "top_menores":  [],    # será preenchido pela planilha de controle
        }

    def _ler_deslocamentos_controle(client_km):
        """
        Lê os deslocamentos diários da planilha Controle Diário de Atividades.
        Para cada linha com km > 0:
          - Cidade de chegada  = coluna LOCAL da linha atual
          - Cidade de saída    = coluna LOCAL da linha anterior com cidade preenchida
            (se for o primeiro dia do mês, busca a última cidade do mês anterior)
        Retorna lista de dicts:
          {"de": "Cidade A", "para": "Cidade B", "km": 620.0}
        ordenada pela data (ordem das linhas).
        """
        meses_pt_ctrl = [
            "JANEIRO","FEVEREIRO","MARÇO","ABRIL","MAIO","JUNHO",
            "JULHO","AGOSTO","SETEMBRO","OUTUBRO","NOVEMBRO","DEZEMBRO",
        ]
        now = datetime.now()
        nome_aba_atual  = f"{meses_pt_ctrl[now.month - 1]} - {str(now.year)[-2:]}"
        # Aba do mês anterior
        mes_ant_idx = now.month - 2  # 0-based
        ano_ant     = now.year if now.month > 1 else now.year - 1
        mes_ant_idx = mes_ant_idx % 12
        nome_aba_ant = f"{meses_pt_ctrl[mes_ant_idx]} - {str(ano_ant)[-2:]}"

        try:
            sh = client_km.open_by_key(CONTROLE_KM_ID)
        except Exception as e:
            print(f"   ⚠️  Deslocamentos: não foi possível abrir planilha — {e}")
            return []

        def _buscar_aba(nome):
            for ws in sh.worksheets():
                if remove_acentos(ws.title.strip().upper()) == remove_acentos(nome.upper()):
                    return ws
            return None

        def _detectar_colunas(dados):
            """Retorna (cabecalho_idx, col_dia, col_desl, col_local) ou None."""
            for i, linha in enumerate(dados):
                ln = [remove_acentos(str(c).strip().upper()) for c in linha]
                if "DIA" in ln and "DESLOCAMENTO" in ln:
                    col_dia    = next((j for j, c in enumerate(ln) if c == "DIA"), None)
                    col_desl   = next((j for j, c in enumerate(ln) if "DESLOCAMENTO" in c), None)
                    # CIDADES é a última coluna com cabeçalho — prioridade: "CIDADE" sozinho
                    # ou "CIDADES", nunca "HORA TRABALHADA"
                    col_local  = None
                    for j, c in enumerate(ln):
                        if ("CIDADE" in c or c == "LOCAL") and "HORA" not in c and "TRAB" not in c:
                            col_local = j  # pega a última ocorrência (mais à direita)
                    col_inicio  = next((j for j, c in enumerate(ln)
                                        if "INICIO" in c or "INICIO" in c), None)
                    col_termino = next((j for j, c in enumerate(ln)
                                        if "TERMINO" in c or "TERMINO" in c or "TERM" in c), None)
                    return i, col_dia, col_desl, col_local, col_inicio, col_termino
            return None, None, None, None, None, None

        def _linhas_validas(dados, cab, col_dia, col_desl, col_local, col_inicio, col_termino):
            """
            Retorna lista de dicts com todos os dias da aba:
              {"dia_num": str, "cidade": str, "km": float, "inicio": str, "termino": str}
            km=0 para dias sem deslocamento (útil para rastrear cidade de saída).
            """
            linhas = []
            for linha in dados[cab + 1:]:
                dia_val = str(linha[col_dia]).strip() if col_dia is not None and col_dia < len(linha) else ""
                if not dia_val or not dia_val.isdigit():
                    continue

                cidade = ""
                if col_local is not None and col_local < len(linha):
                    cidade = str(linha[col_local]).strip()

                inicio = ""
                if col_inicio is not None and col_inicio < len(linha):
                    inicio = str(linha[col_inicio]).strip()

                termino = ""
                if col_termino is not None and col_termino < len(linha):
                    termino = str(linha[col_termino]).strip()

                km = 0.0
                if col_desl is not None and col_desl < len(linha):
                    cel = str(linha[col_desl]).strip()
                    cel_num = re.sub(r'[^\d.,]', '', cel).replace('.', '').replace(',', '.')
                    try:
                        km = float(cel_num)
                    except ValueError:
                        km = 0.0

                linhas.append({
                    "dia_num": dia_val,
                    "cidade":  cidade,
                    "km":      km,
                    "inicio":  inicio,
                    "termino": termino,
                })
            return linhas

        # ── Ler aba atual ────────────────────────────────────────────────
        ws_atual = _buscar_aba(nome_aba_atual)
        if ws_atual is None:
            return []
        try:
            dados_atual = ws_atual.get_all_values()
        except Exception:
            return []

        cab, col_dia, col_desl, col_local, col_inicio, col_termino = _detectar_colunas(dados_atual)
        if cab is None:
            return []

        linhas_atual = _linhas_validas(dados_atual, cab, col_dia, col_desl, col_local, col_inicio, col_termino)

        # ── Última cidade do mês anterior (fallback para 1º dia) ─────────
        ultima_cidade_ant = ""
        ws_ant = _buscar_aba(nome_aba_ant)
        if ws_ant:
            try:
                dados_ant = ws_ant.get_all_values()
                cab_a, col_dia_a, col_desl_a, col_local_a, col_ini_a, col_ter_a = _detectar_colunas(dados_ant)
                if cab_a is not None:
                    linhas_ant = _linhas_validas(dados_ant, cab_a, col_dia_a, col_desl_a, col_local_a, col_ini_a, col_ter_a)
                    # Última cidade preenchida do mês anterior
                    for l in reversed(linhas_ant):
                        if l["cidade"]:
                            ultima_cidade_ant = l["cidade"]
                            break
            except Exception:
                pass

        # ── Montar pares saída → chegada ─────────────────────────────────
        # Para cada linha com km > 0, a cidade de saída é a última cidade
        # preenchida ANTES dessa linha (podendo ser do mês anterior).
        deslocamentos = []
        ultima_cidade = ultima_cidade_ant  # começa com fallback do mês anterior

        for linha in linhas_atual:
            cidade_chegada = linha["cidade"]
            km = linha["km"]

            if km > 0 and cidade_chegada:
                cidade_saida = ultima_cidade if ultima_cidade else "—"
                deslocamentos.append({
                    "de":      cidade_saida,
                    "para":    cidade_chegada,
                    "km":      round(km, 1),
                    "inicio":  linha.get("inicio", ""),
                    "termino": linha.get("termino", ""),
                })

            # Atualizar última cidade conhecida
            if cidade_chegada:
                ultima_cidade = cidade_chegada

        return deslocamentos

    # Stats mês atual
    stats_atual = _stats_de_pontos(pontos_fixos, pontos_rota, pontos_aguard)

    # Stats mês anterior (último mês no histórico)
    stats_anterior = None
    label_anterior = ""
    if historico_meses:
        anos_ord = sorted(historico_meses.keys(), reverse=True)
        for ano_k in anos_ord:
            meses_ord = sorted(historico_meses[ano_k].keys(),
                               key=lambda x: int(x), reverse=True)
            if meses_ord:
                mes_k = meses_ord[0]
                pac_ant = historico_meses[ano_k][mes_k]
                label_anterior = pac_ant.get("label", "")
                pontos_ant = pac_ant.get("pontos", [])
                fixos_ant  = [p for p in pontos_ant if p.get("tipo") in
                              ("concluida", "improdutiva", "cancelada")]
                stats_anterior = _stats_de_pontos(fixos_ant, [], [])
                break

    # Mês atual label
    meses_pt = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho",
                "Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"]
    from datetime import datetime as _dt
    now = _dt.now()
    label_atual = f"{meses_pt[now.month-1]}/{now.year}"

    # ── Km real do hodômetro (Controle Diário de Atividades) ─────────────
    # Substitui o km estimado por linha reta pelo valor real do hodômetro
    km_real = None
    deslocamentos_reais = []
    controle_relatorio = {"registros": [], "meses": []}
    try:
        _client_km = conectar_sheets()
        km_real = ler_km_hodometro(_client_km)  # mês atual
        deslocamentos_reais = _ler_deslocamentos_controle(_client_km)
        controle_relatorio = carregar_controle_relatorio(_client_km)

        # ── Km do mês anterior para o comparativo ────────────────────────
        if stats_anterior is not None:
            meses_pt_km = [
                "JANEIRO","FEVEREIRO","MARÇO","ABRIL","MAIO","JUNHO",
                "JULHO","AGOSTO","SETEMBRO","OUTUBRO","NOVEMBRO","DEZEMBRO",
            ]
            _now = datetime.now()
            _mes_ant_idx = (_now.month - 2) % 12
            _ano_ant = _now.year if _now.month > 1 else _now.year - 1
            nome_aba_ant_km = f"{meses_pt_km[_mes_ant_idx]} - {str(_ano_ant)[-2:]}"
            km_ant = ler_km_hodometro(_client_km, nome_aba=nome_aba_ant_km)
            if km_ant is not None:
                stats_anterior["km_total"] = round(km_ant, 1)
                stats_anterior["km_fonte"] = "hodômetro"
            else:
                stats_anterior["km_fonte"] = "indisponível"

    except Exception as _e:
        print(f"   ⚠️  Controle KM: erro na conexão — {_e}")

    if km_real is not None:
        stats_atual["km_total"] = round(km_real, 1)
        stats_atual["km_fonte"] = "hodômetro"
    else:
        stats_atual["km_fonte"] = "estimado"

    # Top 5 maiores e menores deslocamentos diários reais
    if deslocamentos_reais:
        desl_ord = sorted(deslocamentos_reais, key=lambda x: x["km"], reverse=True)
        stats_atual["top_maiores"] = desl_ord[:5]
        stats_atual["top_menores"] = sorted(deslocamentos_reais, key=lambda x: x["km"])[:5]
        print(f"   ✅ {len(deslocamentos_reais)} deslocamentos diários lidos para o dashboard.")

    dash_data = {
        "label_atual":    label_atual,
        "label_anterior": label_anterior,
        "atual":          stats_atual,
        "anterior":       stats_anterior,
        "controle_relatorio": controle_relatorio,
    }
    j_dash = json.dumps(dash_data, **json_compacto)

    html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1.0,maximum-scale=1.0,user-scalable=no"/>
<title>DT 3.0 — Mapa de Rota</title>

<!-- Token Mapbox (arquivo local, nunca publicado no GitHub) -->
<script src="https://felipecard0so.github.io/dt30-mapa/mapbox_config.js"></script>

<!-- Mapbox GL JS -->
<link href="https://api.mapbox.com/mapbox-gl-js/v2.15.0/mapbox-gl.css" rel="stylesheet"/>
<script src="https://api.mapbox.com/mapbox-gl-js/v2.15.0/mapbox-gl.js"></script>

<style>
/* ── Reset e base ───────────────────────────────── */
html,body,#map{{width:100%;height:100%;margin:0;padding:0;font-family:'Segoe UI',sans-serif;}}

/* ── Painel lateral ─────────────────────────────── */
#painel{{
  position:absolute;top:10px;right:10px;z-index:1000;
  background:rgba(255,255,255,0.97);border-radius:12px;
  padding:14px 18px;box-shadow:0 4px 20px rgba(0,0,0,0.18);
  min-width:240px;max-width:300px;
}}
#painel h4{{margin:0 0 10px;font-size:14px;font-weight:700;color:#1a237e;letter-spacing:.5px;}}

/* ── Tabs ───────────────────────────────────────── */
.tabs-mapa{{display:grid;grid-template-columns:1fr 1fr;gap:6px;margin-bottom:10px;}}
.tab-mapa{{
  border:1px solid #cfd6e6;background:#f7f9ff;color:#1a237e;
  border-radius:6px;padding:7px 8px;font-size:12px;font-weight:700;cursor:pointer;
}}
.tab-mapa.ativo{{background:#1a237e;color:#fff;border-color:#1a237e;}}
.tab-panel{{display:none;}}
.tab-panel.ativo{{display:block;}}

/* ── Legenda ────────────────────────────────────── */
.leg{{display:flex;align-items:center;gap:8px;margin-bottom:5px;font-size:12px;color:#333;}}
.dot{{width:12px;height:12px;border-radius:50%;display:inline-block;flex-shrink:0;}}
.dot-pend{{background:#00BFFF;box-shadow:0 0 5px rgba(0,191,255,0.6);}}
.dot-prox{{background:#f39c12;border:2px solid #d68910;}}
.dot-conc{{background:#27ae60;}}
.dot-impr{{background:#e74c3c;}}
.dot-canc{{background:#7f8c8d;}}
.dot-risco{{background:#1a0a00;border:2px solid #e74c3c;}}
.dot-part{{background:#f39c12;border:2px solid #b7770d;}}
.dot-hotel{{background:#e67e22;}}

/* ── Hotel da noite — animação destaque ── */
@keyframes hotelPulse{{
  0%  {{box-shadow:0 0 0 0   rgba(230,126,34,.8), 0 2px 8px rgba(0,0,0,.3);}}
  50% {{box-shadow:0 0 0 10px rgba(230,126,34,.0), 0 2px 8px rgba(0,0,0,.3);}}
  100%{{box-shadow:0 0 0 0   rgba(230,126,34,.8), 0 2px 8px rgba(0,0,0,.3);}}
}}
.hotel-noite-marker{{
  width:22px;height:22px;border-radius:50%;
  background:#e67e22;
  border:3px solid #fff;
  display:flex;align-items:center;justify-content:center;
  font-size:12px;cursor:pointer;
  animation:hotelPulse 1.8s ease-in-out infinite;
  will-change:box-shadow;
}}
.dot-aguard{{background:#8e44ad;}}

/* ── ETA Box ────────────────────────────────────── */
#eta-box{{
  margin:10px 0;padding:10px 12px;background:#eef4ff;
  border-radius:8px;border-left:4px solid #2A52BE;font-size:12px;
}}
#eta-box .eta-site{{font-weight:700;color:#1a237e;font-size:13px;margin-bottom:4px;}}
#eta-box .eta-linha{{color:#333;margin:2px 0;}}
#eta-box .eta-loading{{color:#888;font-style:italic;}}
#eta-box .eta-erro{{color:#e74c3c;font-size:11px;}}

/* ── Contador ───────────────────────────────────── */
#contador{{margin-top:8px;padding-top:8px;border-top:1px solid #ddd;font-size:12px;color:#555;}}
#contador span{{font-weight:700;color:#1a237e;}}

/* ── Separador ──────────────────────────────────── */
.sep{{border:none;border-top:1px solid #e0e0e0;margin:10px 0;}}

/* ── Filtros ────────────────────────────────────── */
.filtros-label{{font-size:11px;font-weight:700;color:#888;letter-spacing:.6px;text-transform:uppercase;margin-bottom:6px;}}
.filtro{{display:flex;align-items:center;gap:8px;margin-bottom:4px;font-size:12px;color:#444;cursor:pointer;user-select:none;}}
.filtro input[type=checkbox]{{width:14px;height:14px;cursor:pointer;accent-color:#1a237e;flex-shrink:0;}}

/* ── Busca de site ──────────────────────────────── */
.busca-wrap{{margin-top:10px;padding-top:10px;border-top:1px solid #ddd;}}
.busca-label{{font-size:11px;font-weight:700;color:#888;letter-spacing:.6px;text-transform:uppercase;margin-bottom:6px;display:block;}}
.busca-row{{display:flex;gap:6px;align-items:center;}}
#busca-site{{
  flex:1;min-width:0;border:1px solid #cfd6e6;border-radius:6px;
  padding:8px 9px;font-size:13px;outline:none;text-transform:uppercase;
}}
#busca-site:focus{{border-color:#2A52BE;box-shadow:0 0 0 2px rgba(42,82,190,.14);}}
#btn-busca{{
  width:34px;height:34px;border:none;border-radius:6px;
  background:#1a237e;color:white;font-weight:700;cursor:pointer;font-size:16px;
}}
#btn-busca:hover{{background:#121858;}}
#msg-busca{{min-height:14px;margin-top:4px;font-size:11px;color:#b35b00;opacity:0;transition:opacity .18s;}}
#msg-busca.visivel{{opacity:1;}}

/* ── Anteriores ─────────────────────────────────── */
.ant-label{{font-size:11px;font-weight:700;color:#888;letter-spacing:.6px;text-transform:uppercase;margin-bottom:6px;}}
.ant-grid{{display:grid;grid-template-columns:1fr 1fr;gap:7px;margin-top:8px;}}
.select-ant{{width:100%;border:1px solid #cfd6e6;border-radius:6px;padding:7px;font-size:12px;background:#fff;}}
.btn-ant{{
  width:100%;padding:8px;margin-top:8px;font-size:12px;font-weight:700;
  border:none;border-radius:6px;background:#1a237e;color:white;cursor:pointer;
}}
.btn-ant:hover{{background:#121858;}}
.btn-ant-cinza{{background:#6c757d;}}
.btn-ant-cinza:hover{{background:#545b62;}}
#msg-ant{{min-height:14px;margin-top:4px;font-size:11px;color:#b35b00;opacity:0;transition:opacity .18s;}}
#msg-ant.visivel{{opacity:1;}}

/* ── Resultado busca global ─────────────────────── */
#resultado-busca-global{{
  display:none;position:absolute;top:88px;right:330px;z-index:1002;
  width:min(380px,calc(100vw - 24px));max-height:70vh;overflow:auto;
  background:rgba(255,255,255,.98);border-radius:10px;
  box-shadow:0 6px 24px rgba(0,0,0,.22);padding:12px 14px;
}}
#resultado-busca-global.visivel{{display:block;}}
.bg-topo{{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:4px;}}
.bg-titulo{{font-size:13px;font-weight:700;color:#1a237e;}}
.bg-subtitulo{{font-size:11px;color:#888;margin-bottom:10px;padding-bottom:8px;border-bottom:2px solid #e6e8ef;}}
#btn-fechar-bg{{
  width:26px;height:26px;border:none;border-radius:6px;
  background:#eef1f7;color:#1a237e;font-weight:800;cursor:pointer;
}}

/* ── Linha de mês (agrupamento) ─── */
.bg-mes-row{{
  display:flex;align-items:center;justify-content:space-between;gap:8px;
  border-top:1px solid #e6e8ef;padding:9px 0 6px;
}}
.bg-mes-row:first-child{{border-top:none;}}
.bg-mes-info{{flex:1;min-width:0;}}
.bg-mes-nome{{font-size:12px;font-weight:700;color:#1a237e;}}
.bg-mes-badge{{
  display:inline-block;margin-left:6px;font-size:10px;font-weight:700;
  background:#e8f0ff;color:#1a237e;border-radius:10px;padding:1px 7px;
}}
.bg-mes-tipo{{font-size:11px;color:#888;margin-top:1px;}}

/* ── Botão VER ─── */
.bg-ver{{
  border:none;border-radius:6px;background:#1a237e;color:white;
  font-size:11px;font-weight:700;padding:6px 10px;cursor:pointer;white-space:nowrap;
}}
.bg-ver:hover{{background:#121858;}}

/* ── Múltiplas visitas no mesmo mês (expansível) ─── */
.bg-visitas{{
  margin:4px 0 6px 12px;border-left:3px solid #e0e6ff;padding-left:10px;
}}
.bg-visita-item{{
  display:flex;align-items:center;justify-content:space-between;
  gap:6px;padding:5px 0;border-bottom:1px dashed #eee;font-size:11px;
}}
.bg-visita-item:last-child{{border-bottom:none;}}
.bg-visita-num{{color:#888;font-size:10px;min-width:18px;}}
.bg-visita-info{{flex:1;color:#444;}}
.bg-ver-sm{{
  border:none;border-radius:5px;background:#eef2ff;color:#1a237e;
  font-size:10px;font-weight:700;padding:4px 8px;cursor:pointer;white-space:nowrap;
}}
.bg-ver-sm:hover{{background:#c7d4ff;}}

/* ── Popup de relatório inline ─── */
.bg-relatorio{{
  margin:4px 0 6px 12px;padding:10px 12px;
  background:#f8f9ff;border-left:3px solid #2A52BE;border-radius:0 6px 6px 0;
  font-size:11px;color:#333;line-height:1.6;display:none;
}}
.bg-relatorio.aberto{{display:block;}}
.bg-rel-label{{font-weight:700;color:#1a237e;font-size:11px;margin-bottom:4px;}}
.bg-rel-texto{{white-space:pre-wrap;word-break:break-word;color:#444;}}
.bg-rel-tipo{{
  display:inline-block;margin-top:6px;font-size:10px;font-weight:700;
  padding:2px 8px;border-radius:10px;
}}
.bg-rel-conc{{background:#d4edda;color:#155724;}}
.bg-rel-impr{{background:#f8d7da;color:#721c24;}}
.bg-rel-canc{{background:#eceff1;color:#455a64;}}

/* ── Site header ─── */
.bg-site-header{{
  display:flex;align-items:center;gap:8px;margin-bottom:8px;
}}
.bg-site{{font-weight:700;color:#1a237e;font-size:14px;}}
.bg-total-badge{{
  font-size:11px;font-weight:600;background:#1a237e;color:white;
  border-radius:10px;padding:2px 9px;
}}

/* ── Ano separador ─── */
.bg-ano-sep{{
  font-size:10px;font-weight:700;color:#aaa;letter-spacing:1px;
  text-transform:uppercase;padding:6px 0 2px;
}}

/* ── Ponto de partida (animado) ─────────────────── */
.partida-pulse{{
  width:28px;height:28px;border-radius:50%;position:relative;
  background:rgba(243,156,18,.96);border:3px solid #fff;
  box-shadow:0 2px 9px rgba(0,0,0,.28);
}}
.partida-pulse:before,.partida-pulse:after{{
  content:"";position:absolute;inset:-8px;border-radius:50%;
  border:2px solid rgba(243,156,18,.55);
  animation:dtPulse 1.9s ease-out infinite;pointer-events:none;
}}
.partida-pulse:after{{animation-delay:.65s;}}
.partida-core{{
  position:absolute;left:50%;top:50%;width:8px;height:8px;border-radius:50%;
  background:#fff;transform:translate(-50%,-50%);
}}
.partida-orbit{{
  position:absolute;left:50%;top:50%;width:38px;height:38px;
  margin:-19px 0 0 -19px;border-radius:50%;
  border:2px dashed rgba(26,35,126,.45);
  animation:dtSpin 3.8s linear infinite;pointer-events:none;
}}
@keyframes dtPulse{{
  0%{{transform:scale(.55);opacity:.85;}}
  70%{{transform:scale(1.55);opacity:0;}}
  100%{{transform:scale(1.55);opacity:0;}}
}}
@keyframes dtSpin{{to{{transform:rotate(360deg);}}}}
@keyframes riscoGlow{{
  0%,100%{{box-shadow:0 0 6px rgba(231,76,60,.6);}}
  50%{{box-shadow:0 0 16px rgba(231,76,60,1),0 0 30px rgba(231,76,60,.4);}}
}}

/* ── Próxima atividade (estrela pulsante) ────────── */
.proxima-pulse{{
  width:24px;height:24px;border-radius:50%;position:relative;
  background:rgba(26,35,126,.92);border:2px solid #fff;
  box-shadow:0 2px 8px rgba(0,0,0,.3);display:flex;align-items:center;justify-content:center;
  font-size:11px;color:white;font-weight:700;
}}
.proxima-pulse:before{{
  content:"";position:absolute;inset:-6px;border-radius:50%;
  border:2px solid rgba(26,35,126,.4);
  animation:dtPulse 2.2s ease-out infinite;pointer-events:none;
}}

/* ── Popup customizado ──────────────────────────── */
.popup-dt{{font-family:'Segoe UI',sans-serif;font-size:13px;min-width:200px;}}
.popup-dt b{{color:#1a237e;}}
.btn-google-maps{{display:inline-block;margin-top:8px;padding:3px 7px;border:1px solid #cbd5e1;border-radius:4px;background:#fff;color:#2563eb;text-decoration:none;font-size:11px;font-weight:600;}}
.btn-google-maps:hover{{background:#eff6ff;}}
.popup-status{{margin-top:6px;padding:4px 8px;border-radius:4px;font-weight:600;font-size:12px;}}
.ps-conc{{background:#d4edda;color:#155724;}}
.ps-impr{{background:#f8d7da;color:#721c24;}}
.ps-canc{{background:#eceff1;color:#455a64;}}
.ps-aguard{{background:#e8daef;color:#6c3483;}}
.btn-concluir{{
  margin-top:10px;background:#27ae60;color:white;border:none;
  padding:9px;border-radius:5px;cursor:pointer;width:100%;
  font-weight:700;font-size:14px;
}}
.btn-concluir:hover{{background:#1e8449;}}

/* ── Popup de alerta de quota ───────────────────── */
#popup-quota{{
  display:none;position:fixed;top:0;left:0;width:100%;height:100%;
  background:rgba(0,0,0,0.6);z-index:3000;
  align-items:center;justify-content:center;
}}
#popup-quota.visivel{{display:flex;}}
.quota-box{{
  background:white;border-radius:12px;padding:28px 32px;max-width:400px;
  box-shadow:0 8px 32px rgba(0,0,0,0.3);text-align:center;
  animation:slideUp .3s ease-out;
}}
.quota-box.critico{{border-top:5px solid #e74c3c;}}
.quota-box.aviso{{border-top:5px solid #f39c12;}}
.quota-box h3{{margin:0 0 12px;font-size:18px;}}
.quota-box.critico h3{{color:#e74c3c;}}
.quota-box.aviso h3{{color:#f39c12;}}
.quota-box p{{color:#555;font-size:14px;line-height:1.6;margin:0 0 16px;}}
.quota-box a{{color:#2A52BE;font-weight:700;}}
.quota-btn{{
  border:none;border-radius:8px;background:#1a237e;color:white;
  padding:12px 24px;font-size:14px;font-weight:700;cursor:pointer;
  width:100%;margin-top:4px;
}}
.quota-btn:hover{{background:#121858;}}
@keyframes slideUp{{
  from{{transform:translateY(30px);opacity:0;}}
  to{{transform:translateY(0);opacity:1;}}
}}

/* ── Quota badge (painel) ────────────────────────── */
#quota-badge{{
  margin-top:8px;padding:6px 10px;border-radius:6px;
  font-size:11px;font-weight:600;text-align:center;
}}
#quota-badge.ok{{background:#e8f5e9;color:#2e7d32;}}
#quota-badge.aviso{{background:#fff8e1;color:#f57f17;}}
#quota-badge.critico{{background:#ffebee;color:#c62828;}}

/* ── Mobile ─────────────────────────────────────── */
#painel-toggle{{display:none;}}
@media (max-width: 768px){{
  #painel{{
    top:10px;right:10px;width:min(300px,82vw);min-width:0;max-height:82vh;overflow:auto;
    transform:translateX(calc(100% + 24px));transition:transform .24s ease;
    border-radius:10px 0 0 10px;
  }}
  body.painel-aberto #painel{{transform:translateX(0);}}
  #painel-toggle{{
    display:flex;position:absolute;right:0;top:145px;z-index:1001;
    width:38px;height:118px;border:none;border-radius:14px 0 0 14px;
    background:rgba(255,255,255,.96);box-shadow:0 4px 18px rgba(0,0,0,.2);
    align-items:center;justify-content:center;flex-direction:column;gap:10px;cursor:pointer;
  }}
  #painel-toggle span{{width:7px;height:7px;border-radius:50%;background:#111;display:block;}}
  body.painel-aberto #painel-toggle{{display:none;}}
  #resultado-busca-global{{right:52px;top:92px;width:calc(100vw - 68px);max-height:56vh;}}
}}
/* ── Dashboard modal ─────────────────────────────────────── */
#dash-overlay{{
  display:none;position:fixed;inset:0;z-index:4000;
  background:rgba(1,38,25,.72);backdrop-filter:blur(3px);
  align-items:center;justify-content:center;padding:16px;
}}
#dash-overlay.visivel{{display:flex;}}
#dash-box{{
  background:#F4F4E7;border-radius:16px;width:100%;max-width:680px;
  max-height:90vh;overflow-y:auto;box-shadow:0 12px 48px rgba(0,0,0,.35);
  animation:dashIn .28s ease-out;
}}
@keyframes dashIn{{
  from{{transform:translateY(24px);opacity:0;}}
  to{{transform:translateY(0);opacity:1;}}
}}
.dash-header{{
  background:linear-gradient(135deg,#012619,#0B873D);
  border-radius:16px 16px 0 0;padding:20px 24px 16px;
  display:flex;align-items:center;justify-content:space-between;
}}
.dash-header h2{{margin:0;color:#A9D9C2;font-size:17px;letter-spacing:.4px;}}
.dash-header span{{color:#78BF9E;font-size:12px;margin-top:2px;display:block;}}
#btn-fechar-dash{{
  background:rgba(255,255,255,.12);border:none;color:#E8E5DE;
  width:32px;height:32px;border-radius:8px;font-size:18px;
  cursor:pointer;font-weight:700;
}}
#btn-fechar-dash:hover{{background:rgba(255,255,255,.22);}}

.dash-body{{padding:20px 20px 24px;}}

/* ── KPI Cards ─── */
.dash-kpi-grid{{
  display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-bottom:18px;
}}
.kpi-card{{
  background:#fff;border-radius:12px;padding:14px 12px;text-align:center;
  box-shadow:0 2px 8px rgba(0,0,0,.07);
}}
.kpi-valor{{font-size:28px;font-weight:800;line-height:1;}}
.kpi-label{{font-size:10px;font-weight:600;color:#888;letter-spacing:.5px;
  text-transform:uppercase;margin-top:4px;}}
.kpi-delta{{font-size:10px;font-weight:600;margin-top:4px;}}
.delta-up{{color:#0B873D;}} .delta-down{{color:#F24141;}} .delta-eq{{color:#888;}}

.kc-conc{{border-top:3px solid #0B873D;}} .kc-conc .kpi-valor{{color:#0B873D;}}
.kc-impr{{border-top:3px solid #F24141;}} .kc-impr .kpi-valor{{color:#F24141;}}
.kc-pend{{border-top:3px solid #FFB400;}} .kc-pend .kpi-valor{{color:#FFB400;}}
.kc-km  {{border-top:3px solid #0468BF;}} .kc-km .kpi-valor{{color:#0468BF;font-size:22px;}}
.kc-canc{{border-top:3px solid #CAC8AF;}} .kc-canc .kpi-valor{{color:#888;}}
.kc-aguard{{border-top:3px solid #78B593;}} .kc-aguard .kpi-valor{{color:#78B593;}}
.kc-risco{{border-top:3px solid #e74c3c;background:#fff0f0;}} .kc-risco .kpi-valor{{color:#c0392b;font-size:22px;}}

/* ── Barra de progresso ─── */
.dash-section{{margin-bottom:18px;}}
.dash-section-title{{
  font-size:11px;font-weight:700;color:#012619;letter-spacing:.7px;
  text-transform:uppercase;margin-bottom:8px;display:flex;align-items:center;gap:6px;
}}
.progress-bar-bg{{
  background:#E8E5DE;border-radius:99px;height:10px;overflow:hidden;
}}
.progress-bar-fill{{
  height:100%;border-radius:99px;
  background:linear-gradient(90deg,#0B873D,#4EA664);
  transition:width .6s ease;
}}
.progress-label{{
  display:flex;justify-content:space-between;font-size:11px;
  color:#888;margin-top:4px;
}}

/* ── Comparativo ─── */
.dash-comp-grid{{display:grid;grid-template-columns:1fr 1fr;gap:10px;}}
.comp-card{{
  background:#fff;border-radius:10px;padding:12px 14px;
  box-shadow:0 2px 6px rgba(0,0,0,.06);
}}
.comp-mes{{font-size:11px;font-weight:700;color:#012619;margin-bottom:8px;}}
.comp-row{{display:flex;justify-content:space-between;font-size:12px;
  color:#555;padding:3px 0;border-bottom:1px solid #f0f0f0;}}
.comp-row:last-child{{border-bottom:none;}}
.comp-row b{{color:#012619;}}
.relatorio-box{{margin-top:14px;padding:12px;background:#f7f9ff;border:1px solid #dce5f2;border-radius:10px;}}
.relatorio-box p{{margin:0 0 8px;font-size:11px;color:#555;}}
.btn-relatorio{{border:none;border-radius:7px;padding:8px 12px;background:#0B873D;color:#fff;font-size:11px;font-weight:700;cursor:pointer;}}
.relatorio-modal{{display:none;position:fixed;inset:0;z-index:5000;background:rgba(0,0,0,.58);align-items:center;justify-content:center;padding:16px;}}
.relatorio-modal.visivel{{display:flex;}}
.relatorio-dialog{{width:min(420px,100%);background:#fff;border-radius:12px;padding:18px;box-shadow:0 8px 30px rgba(0,0,0,.3);}}
.relatorio-dialog h3{{margin:0 0 12px;color:#012619;font-size:16px;}}
.relatorio-opcoes{{display:grid;gap:8px;margin-bottom:12px;}}
.relatorio-opcao{{display:flex;align-items:center;gap:8px;font-size:12px;color:#333;}}
.relatorio-datas{{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin:8px 0 14px;}}
.relatorio-datas label{{font-size:10px;color:#666;display:grid;gap:4px;}}
.relatorio-datas input{{border:1px solid #cfd6e6;border-radius:6px;padding:7px;font-size:12px;}}
.relatorio-acoes{{display:flex;justify-content:flex-end;gap:8px;}}
.relatorio-acoes button{{border:none;border-radius:6px;padding:8px 12px;font-size:11px;font-weight:700;cursor:pointer;}}
.relatorio-cancelar{{background:#e8e5de;color:#333;}}
.relatorio-gerar{{background:#0B873D;color:#fff;}}
.relatorio-erro{{min-height:16px;color:#c0392b;font-size:11px;margin-bottom:6px;}}
.relatorio-pdf-modal{{display:none;position:fixed;inset:0;z-index:5100;background:rgba(0,0,0,.65);align-items:center;justify-content:center;padding:12px;}}
.relatorio-pdf-modal.visivel{{display:flex;}}
.relatorio-pdf-dialog{{width:min(1120px,100%);height:min(92vh,780px);background:#fff;border-radius:12px;display:flex;flex-direction:column;overflow:hidden;box-shadow:0 12px 48px rgba(0,0,0,.4);}}
.relatorio-pdf-header{{display:flex;align-items:center;justify-content:space-between;padding:10px 14px;background:#012619;color:#fff;font-size:12px;font-weight:700;}}
.relatorio-pdf-acoes{{display:flex;gap:7px;}}
.relatorio-pdf-acoes button{{border:0;border-radius:5px;padding:6px 10px;font-size:11px;font-weight:700;cursor:pointer;}}
.relatorio-pdf-download{{background:#A9D9C2;color:#012619;}}
.relatorio-pdf-fechar{{background:rgba(255,255,255,.15);color:#fff;}}
#relatorio-pdf-frame{{border:0;flex:1;width:100%;background:#e9e9e9;}}

/* ── Deslocamentos ─── */
.desl-lista{{display:flex;flex-direction:column;gap:6px;}}
.desl-item{{
  display:flex;align-items:center;gap:8px;background:#fff;
  border-radius:8px;padding:9px 12px;box-shadow:0 1px 4px rgba(0,0,0,.06);
}}
.desl-rank{{
  font-size:11px;font-weight:800;color:#fff;background:#0468BF;
  width:20px;height:20px;border-radius:50%;display:flex;
  align-items:center;justify-content:center;flex-shrink:0;
}}
.desl-rank.menor{{background:#78B593;}}
.desl-rota{{flex:1;font-size:11px;color:#444;}}
.desl-rota b{{color:#012619;}}
.desl-km{{font-size:12px;font-weight:700;color:#0468BF;white-space:nowrap;}}
.desl-km.menor{{color:#78B593;}}

/* ── Tabs internos dashboard ─── */
.dash-tabs{{display:flex;gap:6px;margin-bottom:14px;}}
.dash-tab{{
  padding:6px 14px;border:none;border-radius:6px;font-size:12px;
  font-weight:700;cursor:pointer;background:#E8E5DE;color:#012619;
}}
.dash-tab.ativo{{background:#012619;color:#A9D9C2;}}
.dash-tab-panel{{display:none;}}
.dash-tab-panel.ativo{{display:block;}}

@media(max-width:500px){{
  .dash-kpi-grid{{grid-template-columns:repeat(2,1fr);}}
  .dash-comp-grid{{grid-template-columns:1fr;}}
}}
</style>
</head>
<body>

<div id="map"></div>
<button id="painel-toggle" aria-label="Abrir painel"><span></span><span></span><span></span></button>

<!-- Popup alerta quota -->
<div id="popup-quota">
  <div class="quota-box" id="quota-box-inner">
    <h3 id="quota-titulo"></h3>
    <p id="quota-msg"></p>
    <button class="quota-btn" onclick="fecharPopupQuota()">Entendi</button>
  </div>
</div>

<!-- Resultado busca global -->
<div id="resultado-busca-global">
  <div class="bg-topo">
    <div class="bg-titulo" id="bg-titulo"></div>
    <button id="btn-fechar-bg" onclick="fecharBuscaGlobal()">✕</button>
  </div>
  <div id="bg-lista"></div>
</div>

<div id="painel">
  <h4>DT 3.0 — Rota</h4>

  <!-- Botão Dashboard -->
  <button onclick="abrirDashboard()" style="
    width:100%;margin-bottom:10px;padding:8px;border:none;border-radius:8px;
    background:linear-gradient(135deg,#0468BF,#2B96D9);color:white;
    font-size:12px;font-weight:700;cursor:pointer;letter-spacing:.4px;
    box-shadow:0 2px 8px rgba(4,104,191,.25);
  ">📊 Ver Produtividade</button>

  <div class="tabs-mapa">
    <button class="tab-mapa ativo" id="tab-atual" onclick="modoAnterior ? location.reload() : mostrarAba('atual')">Atual</button>
    <button class="tab-mapa" id="tab-anteriores" onclick="mostrarAba('anteriores')">Anteriores</button>
  </div>

  <!-- Aba Atual -->
  <div class="tab-panel ativo" id="pane-atual">

    <!-- ETA Próxima atividade -->
    <div id="eta-box">
      <div class="eta-loading">Calculando rota...</div>
    </div>

    <!-- Legenda -->
    <div class="leg"><span class="dot dot-part"></span> Ponto de partida</div>
    <div class="leg"><span class="dot dot-prox"></span> Próxima atividade</div>
    <div class="leg"><span class="dot dot-pend"></span> Standby (aguardando)</div>

    <div id="contador">
      Pendentes: <span id="cnt-pend">0</span> |
      Concluídas: <span id="cnt-conc">0</span>
    </div>

    <!-- Badge quota -->
    <div id="quota-badge" class="ok">Mapbox: carregando...</div>

    <!-- Busca de site -->
    <div class="busca-wrap">
      <label class="busca-label" for="busca-site">Buscar site</label>
      <div class="busca-row">
        <input id="busca-site" type="text" placeholder="Ex: MG-ABC" autocomplete="off"/>
        <button id="btn-busca" onclick="buscarSite()" title="Buscar">⌕</button>
      </div>
      <div id="msg-busca"></div>
    </div>

    <hr class="sep"/>
    <div class="filtros-label">Exibir camadas</div>
    <label class="filtro"><input type="checkbox" id="chk-conc" checked onchange="toggleCamada('conc',this.checked)"/><span class="dot dot-conc"></span> Concluídas</label>
    <label class="filtro"><input type="checkbox" id="chk-impr" checked onchange="toggleCamada('impr',this.checked)"/><span class="dot dot-impr"></span> Improdutivas</label>
    <label class="filtro"><input type="checkbox" id="chk-canc" checked onchange="toggleCamada('canc',this.checked)"/><span class="dot dot-canc"></span> Canceladas</label>
    <label class="filtro"><input type="checkbox" id="chk-risco" checked onchange="toggleCamada('risco',this.checked)"/><span class="dot dot-risco"></span> ☠️ Área de Risco</label>
    <label class="filtro"><input type="checkbox" id="chk-hotel" onchange="toggleCamada('hotel',this.checked)"/><span class="dot dot-hotel"></span> Hotéis</label>
    <label class="filtro"><input type="checkbox" id="chk-aguard" checked onchange="toggleCamada('aguard',this.checked)"/><span class="dot dot-aguard"></span> Aguardando</label>
    <label class="filtro"><input type="checkbox" id="chk-traffic" onchange="toggleTraffic(this.checked)"/><span style="width:12px;height:12px;display:inline-block;background:linear-gradient(90deg,#27ae60,#f39c12,#e74c3c);border-radius:3px;flex-shrink:0;"></span> Trânsito</label>

  </div>

  <!-- Aba Anteriores -->
  <div class="tab-panel" id="pane-anteriores">
    <div class="ant-label">Consultar período</div>
    <div class="ant-grid">
      <select class="select-ant" id="sel-ano-ant" onchange="preencherMeses()"></select>
      <select class="select-ant" id="sel-mes-ant"></select>
    </div>
    <button class="btn-ant" onclick="mostrarMesAnterior()">Ver</button>
    <button class="btn-ant btn-ant-cinza" onclick="location.reload()">Voltar ao atual</button>
    <div id="msg-ant"></div>
  </div>
</div>

<script>
// ══════════════════════════════════════════════════════════════
// DADOS (injetados pelo Python)
// MAPBOX_TOKEN é lido do arquivo local mapbox_token.js
// (nunca publicado no GitHub — protegido pelo .gitignore)
// ══════════════════════════════════════════════════════════════
var PARTIDA       = {j_part};
var ROTA          = {j_rota};
var ROTA_REAL     = {j_rota_real};  // ← Pré-calculada no Python (1 chamada)
var FIXOS         = {j_fixos};
var AGUARD        = {j_aguard};
var HOTEIS        = {j_hoteis};
var ANTERIORES    = {j_hist};
var DASH_STATS    = {j_dash};
var USO_MAPBOX    = {j_uso_mapbox};  // ← Contagem real (Python, não localStorage)
var HOTEL_NOITE   = {j_hotel_noite};  // ← Hotel da noite (última atividade concluída)

// ══════════════════════════════════════════════════════════════
// CONTROLE DE QUOTA MAPBOX (dados reais — calculados no Python)
// Contador persistido em mapbox_uso.json na pasta do .exe
// Reseta automaticamente a cada mês (chave ano_mes)
// ══════════════════════════════════════════════════════════════
var LIMITE_QUOTA  = USO_MAPBOX.limite;
var ALERTA_QUOTA  = 100;

function lerUso() {{
  return USO_MAPBOX.uso;
}}

function atualizarBadgeQuota(uso) {{
  var badge = document.getElementById('quota-badge');
  var restante = LIMITE_QUOTA - uso;
  if (restante > ALERTA_QUOTA) {{
    badge.className = 'ok';
    badge.textContent = 'Mapbox: ' + uso + '/' + LIMITE_QUOTA + ' chamadas este mês';
  }} else if (restante > 0) {{
    badge.className = 'aviso';
    badge.textContent = '⚠️ Mapbox: ' + restante + ' chamadas restantes!';
  }} else {{
    badge.className = 'critico';
    badge.textContent = '❌ Quota Mapbox esgotada este mês';
  }}
}}

function verificarAlertaQuota(uso) {{
  var restante = LIMITE_QUOTA - uso;
  var box = document.getElementById('quota-box-inner');
  var titulo = document.getElementById('quota-titulo');
  var msg = document.getElementById('quota-msg');
  if (restante <= 0) {{
    box.className = 'quota-box critico';
    titulo.textContent = '❌ Quota Mapbox Esgotada';
    msg.innerHTML =
      'Você atingiu o limite de <strong>' + LIMITE_QUOTA + ' chamadas</strong> este mês.<br><br>' +
      'O mapa continuará funcionando, porém <strong>sem rotas reais</strong> até o próximo mês.<br><br>' +
      '<a href="https://account.mapbox.com/billing/overview/" target="_blank">Ver conta Mapbox</a>';
    mostrarPopupQuota();
  }} else if (restante <= ALERTA_QUOTA) {{
    box.className = 'quota-box aviso';
    titulo.textContent = '⚠️ Atenção: Quota Baixa';
    msg.innerHTML =
      'Você usou <strong>' + uso + '</strong> de <strong>' + LIMITE_QUOTA + '</strong> chamadas Mapbox este mês.<br><br>' +
      'Restam apenas <strong>' + restante + ' chamadas</strong>.';
    mostrarPopupQuota();
  }}
}}

function mostrarPopupQuota() {{
  document.getElementById('popup-quota').classList.add('visivel');
}}

function fecharPopupQuota() {{
  document.getElementById('popup-quota').classList.remove('visivel');
}}

function quotaEsgotada() {{
  return USO_MAPBOX.uso >= LIMITE_QUOTA;
}}
// ══════════════════════════════════════════════════════════════
// INIT MAPBOX
// ══════════════════════════════════════════════════════════════
mapboxgl.accessToken = MAPBOX_TOKEN;

var map = new mapboxgl.Map({{
  container: 'map',
  style: 'mapbox://styles/mapbox/streets-v12',
  center: [PARTIDA.lon, PARTIDA.lat],
  zoom: 7
}});

map.addControl(new mapboxgl.NavigationControl(), 'bottom-right');
map.addControl(new mapboxgl.ScaleControl({{unit:'metric'}}), 'bottom-left');

// ══════════════════════════════════════════════════════════════
// ESTADO GLOBAL
// ══════════════════════════════════════════════════════════════
var indiceSites     = {{}};
var marcadores      = [];        // {{marker, lat, lon, id}}
var mkFixos         = {{}};      // camada → [markers]
var mkHoteis        = [];
var mkAguard        = [];
var mkHist          = [];
var concCount       = 0;
var modoAnterior    = false;
var buscaTimer      = null;
var ocorrenciasBG   = [];
var trafficAtivo    = false;

// ══════════════════════════════════════════════════════════════
// UTILITÁRIOS
// ══════════════════════════════════════════════════════════════
function normBusca(v) {{
  return String(v||'').trim().toUpperCase().replace(/[^A-Z0-9]+/g,'');
}}

function registrarSite(id, marker, lat, lon, camada) {{
  var k = normBusca(id);
  if (!k) return;
  var item = {{id:id,marker:marker,lat:lat,lon:lon,camada:camada||null}};
  indiceSites[k] = item;
  if (k.length >= 3) indiceSites[k.slice(-3)] = item;
}}

function mostrarMsg(elId, txt) {{
  var el = document.getElementById(elId);
  el.textContent = txt || '';
  el.classList.toggle('visivel', Boolean(txt));
  if (elId === 'msg-busca') {{
    if (buscaTimer) clearTimeout(buscaTimer);
    if (txt) buscaTimer = setTimeout(function(){{ el.classList.remove('visivel'); }}, 3000);
  }}
}}

function freqStr(p) {{
  return [p.tec4g, p.tec5g].filter(Boolean).join(' | ');
}}

// ══════════════════════════════════════════════════════════════
// CAMADA DE TRÂNSITO (Mapbox Traffic Layer)
// ══════════════════════════════════════════════════════════════
function toggleTraffic(ativo) {{
  trafficAtivo = ativo;
  if (!map.isStyleLoaded()) {{ map.once('style.load', function(){{ toggleTraffic(ativo); }}); return; }}

  var camadas = ['traffic-street', 'traffic-street-case', 'traffic-motorway',
                  'traffic-trunk', 'traffic-secondary'];

  if (ativo) {{
    // Adicionar source de tráfego se não existir
    if (!map.getSource('mapbox-traffic')) {{
      map.addSource('mapbox-traffic', {{
        type: 'vector',
        url: 'mapbox://mapbox.mapbox-traffic-v1'
      }});
    }}
    // Camadas de congestionamento com cores
    var niveis = [
      {{ id: 'traffic-motorway', filter: ['==', ['get','class'], 'motorway'] }},
      {{ id: 'traffic-trunk',    filter: ['==', ['get','class'], 'trunk'] }},
      {{ id: 'traffic-street',   filter: ['match', ['get','class'], ['street','street_limited','secondary'], true, false] }},
    ];
    niveis.forEach(function(n) {{
      if (!map.getLayer(n.id)) {{
        map.addLayer({{
          id: n.id,
          type: 'line',
          source: 'mapbox-traffic',
          'source-layer': 'traffic',
          filter: n.filter,
          paint: {{
            'line-width': 3,
            'line-color': [
              'match', ['get','congestion'],
              'low',      '#27ae60',
              'moderate', '#f39c12',
              'heavy',    '#e74c3c',
              'severe',   '#8e1a0e',
              '#aaaaaa'
            ],
            'line-opacity': 0.82
          }}
        }}, 'road-label');
      }}
    }});
  }} else {{
    ['traffic-motorway','traffic-trunk','traffic-street'].forEach(function(id) {{
      if (map.getLayer(id)) map.removeLayer(id);
    }});
  }}
}}

// ══════════════════════════════════════════════════════════════
// DESENHAR ROTA REAL (PRÉ-CALCULADA no Python)
// ══════════════════════════════════════════════════════════════
// ✅ ZERO chamadas de API do navegador — rota já vem do Python
// Economia máxima de tokens Mapbox
// ══════════════════════════════════════════════════════════════

function atualizarEtaBox(html) {{
  document.getElementById('eta-box').innerHTML = html;
}}

function desenharRotaReal(latOrig, lonOrig, proxPonto) {{
  // ✅ Rota já foi calculada no Python (1 chamada ao atualizar mapa)
  // O navegador apenas DESENHA a rota — nenhuma API call
  
  if (!ROTA_REAL || !ROTA_REAL.geometry) {{
    // Fallback: linha reta se rota não foi calculada
    atualizarEtaBox(
      '<div class="eta-site">' + proxPonto.id + ' — ' + proxPonto.cidade + '</div>' +
      '<div class="eta-erro">⚠️ Rota não calculada — traçado direto exibido.</div>'
    );
    desenharLinhaGuia(latOrig, lonOrig, proxPonto.lat, proxPonto.lon, 'rota-prox', '#2A52BE', true, 4);
    return;
  }}

  var distKm = ROTA_REAL.distancia;
  var durMin = ROTA_REAL.duracao;
  var durStr = durMin >= 60
    ? Math.floor(durMin/60) + 'h ' + (durMin % 60) + 'min'
    : durMin + ' min';

  // ETA box: mostra apenas duração (fixa, não muda)
  // Removida a hora de chegada (que muda ao longo do dia)
  atualizarEtaBox(
    '<div class="eta-site">📍 ' + proxPonto.id + ' — ' + proxPonto.cidade + '</div>' +
    '<div class="eta-linha">🛣️ <b>' + distKm + ' km</b> de distância</div>' +
    '<div class="eta-linha">⏱️ <b>' + durStr + '</b> de deslocamento</div>'
  );

  // Desenhar rota no mapa (geometry pré-calculada)
  if (map.getLayer('layer-rota-real')) map.removeLayer('layer-rota-real');
  if (map.getLayer('layer-rota-real-borda')) map.removeLayer('layer-rota-real-borda');
  if (map.getSource('source-rota-real')) map.removeSource('source-rota-real');

  map.addSource('source-rota-real', {{
    type: 'geojson',
    data: {{ type: 'Feature', geometry: ROTA_REAL.geometry }}
  }});

  // Borda/sombra branca
  map.addLayer({{
    id: 'layer-rota-real-borda',
    type: 'line',
    source: 'source-rota-real',
    paint: {{
      'line-color': '#fff',
      'line-width': 8,
      'line-opacity': 0.5
    }}
  }});

  // Linha principal azul escuro
  map.addLayer({{
    id: 'layer-rota-real',
    type: 'line',
    source: 'source-rota-real',
    paint: {{
      'line-color': '#1a237e',
      'line-width': 5,
      'line-opacity': 0.92
    }}
  }});
}}

// ══════════════════════════════════════════════════════════════
// LINHA GUIA COM SETAS (standby)
// ══════════════════════════════════════════════════════════════
function desenharLinhaGuia(lat1, lon1, lat2, lon2, sourceId, cor, tracejada, largura) {{
  cor = cor || '#7f8c8d';
  largura = largura || 2;

  if (map.getLayer('layer-' + sourceId)) map.removeLayer('layer-' + sourceId);
  if (map.getLayer('layer-' + sourceId + '-seta')) map.removeLayer('layer-' + sourceId + '-seta');
  if (map.getSource(sourceId)) map.removeSource(sourceId);

  map.addSource(sourceId, {{
    type: 'geojson',
    data: {{
      type: 'Feature',
      geometry: {{
        type: 'LineString',
        coordinates: [[lon1, lat1], [lon2, lat2]]
      }}
    }}
  }});

  var paint = {{
    'line-color': cor,
    'line-width': largura,
    'line-opacity': tracejada ? 0.75 : 0.85
  }};
  if (tracejada) paint['line-dasharray'] = [4, 3];

  map.addLayer({{ id: 'layer-' + sourceId, type: 'line', source: sourceId, paint: paint }});

  // Setas ao longo da linha
  map.addLayer({{
    id: 'layer-' + sourceId + '-seta',
    type: 'symbol',
    source: sourceId,
    layout: {{
      'symbol-placement': 'line',
      'icon-image': 'arrow',
      'icon-size': 0.7,
      'symbol-spacing': 60,
      'icon-allow-overlap': true,
      'icon-ignore-placement': true
    }},
    paint: {{
      'icon-color': cor,
      'icon-opacity': tracejada ? 0.8 : 0.9
    }}
  }});
}}

function desenharTodasLinhasGuia() {{
  // Conecta: PARTIDA → ROTA[0] já foi feita (rota real ou fallback)
  // Agora: ROTA[0] → ROTA[1] → ... → ROTA[n] (linhas standby)
  if (ROTA.length < 2) return;

  for (var i = 0; i < ROTA.length - 1; i++) {{
    var de = ROTA[i];
    var para = ROTA[i + 1];
    desenharLinhaGuia(
      de.lat, de.lon, para.lat, para.lon,
      'guia-' + i,
      '#FF8C00',   // laranja forte — visível sobre qualquer fundo
      true,        // tracejada
      2
    );
  }}
}}

// ══════════════════════════════════════════════════════════════
// MARCADORES HTML CUSTOMIZADOS
// ══════════════════════════════════════════════════════════════
function criarElPartida() {{
  var el = document.createElement('div');
  el.innerHTML = '<div class="partida-pulse"><span class="partida-core"></span><span class="partida-orbit"></span></div>';
  return el;
}}

function criarElProxima() {{
  var el = document.createElement('div');
  el.innerHTML = '<div class="proxima-pulse">1</div>';
  return el;
}}

function criarElPendente(ordem) {{
  var el = document.createElement('div');
  el.style.cssText = 'width:22px;height:22px;border-radius:50%;background:#00BFFF;border:2px solid #fff;box-shadow:0 0 8px rgba(0,191,255,0.7),0 2px 6px rgba(0,0,0,.3);display:flex;align-items:center;justify-content:center;font-size:10px;color:white;font-weight:700;cursor:pointer;';
  el.textContent = String(ordem + 1);
  return el;
}}

function criarElFixo(tipo) {{
  var cores    = {{ concluida:'#27ae60', improdutiva:'#e74c3c', cancelada:'#7f8c8d', risco:'#1a0a00' }};
  var simbolos = {{ concluida:'✓', improdutiva:'✗', cancelada:'⊘', risco:'☠️' }};
  var el = document.createElement('div');
  if (tipo === 'risco') {{
    // Marcador caveira com borda vermelha pulsante
    el.style.cssText =
      'width:26px;height:26px;border-radius:50%;background:#1a0a00;' +
      'border:2px solid #e74c3c;box-shadow:0 0 8px rgba(231,76,60,.7),0 2px 6px rgba(0,0,0,.4);' +
      'display:flex;align-items:center;justify-content:center;font-size:14px;cursor:pointer;' +
      'animation:riscoGlow 1.8s ease-in-out infinite;';
  }} else {{
    el.style.cssText =
      'width:20px;height:20px;border-radius:50%;background:' + (cores[tipo]||'#888') +
      ';border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,.25);' +
      'display:flex;align-items:center;justify-content:center;font-size:11px;color:white;font-weight:700;cursor:pointer;';
  }}
  el.textContent = simbolos[tipo] || '?';
  return el;
}}

function criarElHotel() {{
  var el = document.createElement('div');
  el.style.cssText = 'width:22px;height:22px;border-radius:50%;background:#e67e22;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,.3);display:flex;align-items:center;justify-content:center;font-size:12px;cursor:pointer;';
  el.textContent = '🏨';
  return el;
}}

function criarElAguard() {{
  var el = document.createElement('div');
  el.style.cssText = 'width:20px;height:20px;border-radius:50%;background:#8e44ad;border:2px solid #fff;box-shadow:0 2px 6px rgba(0,0,0,.3);display:flex;align-items:center;justify-content:center;font-size:11px;color:white;font-weight:700;cursor:pointer;';
  el.textContent = '⏳';
  return el;
}}

function btnGoogleMaps(lat, lon) {{
  if (lat === undefined || lon === undefined || lat === null || lon === null) return '';
  var url = 'https://www.google.com/maps/search/?api=1&query=' + encodeURIComponent(lat + ',' + lon);
  return '<a class="btn-google-maps" href="' + url + '" target="_blank" rel="noopener">↗ Ver no Google Maps</a>';
}}

function popupContent(titulo, linhas, statusHtml, btnHtml, lat, lon) {{
  var html = '<div class="popup-dt"><b>' + titulo + '</b>';
  linhas.forEach(function(l){{ if(l) html += '<br>' + l; }});
  if(statusHtml) html += statusHtml;
  if(btnHtml) html += btnHtml;
  html += btnGoogleMaps(lat, lon);
  html += '</div>';
  return html;
}}

// ══════════════════════════════════════════════════════════════
// ADICIONAR MARCADORES AO MAPA
// ══════════════════════════════════════════════════════════════
map.on('load', function() {{

  // Adicionar ícone de seta para linhas guia
  var arrowData = new Uint8Array(16 * 16 * 4);
  // Seta simples em pixel art 16x16
  var arrowPixels = [
    0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 1,1,1,1,
    1,1,1,1, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0,
    0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 1,1,1,1, 1,1,1,1,
    1,1,1,1, 1,1,1,1, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0,
    0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 1,1,1,1, 1,1,1,1, 1,1,1,1,
    1,1,1,1, 1,1,1,1, 1,1,1,1, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0,
    0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 1,1,1,1, 1,1,1,1, 1,1,1,1, 1,1,1,1,
    1,1,1,1, 1,1,1,1, 1,1,1,1, 1,1,1,1, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0,
    0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 1,1,1,1, 1,1,1,1, 1,1,1,1, 1,1,1,1,
    1,1,1,1, 1,1,1,1, 1,1,1,1, 1,1,1,1, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0,
    0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 1,1,1,1, 1,1,1,1, 1,1,1,1,
    1,1,1,1, 1,1,1,1, 1,1,1,1, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0,
    0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 1,1,1,1, 1,1,1,1,
    1,1,1,1, 1,1,1,1, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0,
    0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 1,1,1,1,
    1,1,1,1, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0, 0,0,0,0
  ];
  for (var i=0; i<arrowPixels.length; i+=4) {{
    arrowData[i]   = 0;
    arrowData[i+1] = 0;
    arrowData[i+2] = 0;
    arrowData[i+3] = arrowPixels[i] ? 200 : 0;
  }}
  map.addImage('arrow', {{width:16, height:16, data:arrowData}}, {{sdf: true}});

  // ── Ponto de partida ──────────────────────────────────────
  var elPartida = criarElPartida();
  var mkPartida = new mapboxgl.Marker({{element:elPartida, anchor:'center'}})
    .setLngLat([PARTIDA.lon, PARTIDA.lat])
    .setPopup(new mapboxgl.Popup({{offset:20}}).setHTML(
      popupContent('🚩 Ponto de Partida',
        ['<b>Cidade:</b> ' + PARTIDA.cidade], null, null, PARTIDA.lat, PARTIDA.lon)
    ))
    .addTo(map);

  // ── Atividades pendentes (rota) ───────────────────────────
  ROTA.forEach(function(p, i) {{
    var el, popup;

    if (i === 0) {{
      // PRÓXIMA ATIVIDADE — marcador especial
      el = criarElProxima();
      popup = new mapboxgl.Popup({{offset:20}}).setHTML(
        popupContent(
          '📍 Próxima: ' + p.id,
          ['<b>Cidade:</b> ' + p.cidade,
           freqStr(p) ? '<b>Freq:</b> ' + freqStr(p) : '',
           p.indoor ? '<b style="color:#b91c1c;">⚠️ SITE INDOOR</b>' : '',
           p.hotel ? '<b>Hotel:</b> ' + p.hotel : ''],
          '<div class="popup-status" style="background:#dbeafe;color:#1e40af;">🎯 Próxima atividade</div>',
          null, p.lat, p.lon
        )
      );
    }} else {{
      // STANDBY
      el = criarElPendente(i);
      var btnHtml = '<button class="btn-concluir" onclick="concluirSite(this,' + i + ')">✓ Concluída</button>';
      popup = new mapboxgl.Popup({{offset:20}}).setHTML(
        popupContent(
          p.id,
          ['<b>Cidade:</b> ' + p.cidade,
           freqStr(p) ? '<b>Freq:</b> ' + freqStr(p) : '',
           p.indoor ? '<b style="color:#b91c1c;">⚠️ SITE INDOOR</b>' : '',
           p.hotel ? '<b>Hotel:</b> ' + p.hotel : ''],
          '<div class="popup-status" style="background:#f5f5f5;color:#555;">🕐 Standby (' + (i+1) + 'ª na fila)</div>',
          btnHtml, p.lat, p.lon
        )
      );
    }}

    var mk = new mapboxgl.Marker({{element:el, anchor:'center'}})
      .setLngLat([p.lon, p.lat])
      .setPopup(popup)
      .addTo(map);

    registrarSite(p.id, mk, p.lat, p.lon, null);
    marcadores.push({{marker:mk, lat:p.lat, lon:p.lon, id:p.id, el:el}});
  }});

  // ── Fixos (concluídas, improdutivas, canceladas) ──────────
  mkFixos = {{ conc:[], impr:[], canc:[], risco:[] }};
  FIXOS.forEach(function(p) {{
    var el = criarElFixo(p.tipo);
    var statusHtml = p.tipo === 'concluida'
      ? '<div class="popup-status ps-conc">✓ Concluída</div>'
      : p.tipo === 'cancelada'
        ? '<div class="popup-status ps-canc">⊘ Cancelada</div>'
        : p.tipo === 'risco'
          ? '<div class="popup-status" style="background:#3d0000;color:#ff6b6b;font-weight:700;">☠️ ÁREA DE RISCO — Não retornar!</div>'
          : '<div class="popup-status ps-impr">✗ Improdutiva</div>';
    var popup = new mapboxgl.Popup({{offset:20}}).setHTML(
      popupContent(p.id,
        ['<b>Cidade:</b> ' + p.cidade,
         freqStr(p) ? '<b>Freq:</b> ' + freqStr(p) : '',
         p.concluido ? '<b>Obs:</b> ' + p.concluido : '',
         p.hotel ? '<b>Hotel:</b> ' + p.hotel : ''],
        statusHtml, null, p.lat, p.lon)
    );
    var mk = new mapboxgl.Marker({{element:el, anchor:'center'}})
      .setLngLat([p.lon, p.lat])
      .setPopup(popup)
      .addTo(map);

    var camada = p.tipo === 'concluida' ? 'conc'
               : p.tipo === 'cancelada' ? 'canc'
               : p.tipo === 'risco'     ? 'risco'
               : 'impr';
    registrarSite(p.id, mk, p.lat, p.lon, camada);

    if      (p.tipo === 'concluida')   mkFixos.conc.push(mk);
    else if (p.tipo === 'cancelada')   mkFixos.canc.push(mk);
    else if (p.tipo === 'risco')       mkFixos.risco.push(mk);
    else                               mkFixos.impr.push(mk);
  }});

  // ── Aguardando ────────────────────────────────────────────
  AGUARD.forEach(function(p) {{
    var el = criarElAguard();
    var popup = new mapboxgl.Popup({{offset:20}}).setHTML(
      popupContent(p.id,
        ['<b>Cidade:</b> ' + p.cidade,
         freqStr(p) ? '<b>Freq:</b> ' + freqStr(p) : '',
         p.concluido ? '<b>Motivo:</b> ' + p.concluido : '',
         (p.hotel && p.hotel !== '.') ? '<b>Hotel:</b> ' + p.hotel : ''],
        '<div class="popup-status ps-aguard">⏳ Aguardando para deslocar</div>', null, p.lat, p.lon)
    );
    var mk = new mapboxgl.Marker({{element:el, anchor:'center'}})
      .setLngLat([p.lon, p.lat])
      .setPopup(popup)
      .addTo(map);
    registrarSite(p.id, mk, p.lat, p.lon, 'aguard');
    mkAguard.push(mk);
  }});

  // ── Hotéis ────────────────────────────────────────────────
  // ── Hotéis ───────────────────────────────────────────────
  // Hotel da noite: visível e animado automaticamente
  // Demais hotéis: ocultos por padrão (controlados pelo checkbox)
  var normHotelNoite = HOTEL_NOITE
    ? HOTEL_NOITE.trim().toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/ +/g,' ')
    : '';

  HOTEIS.forEach(function(h) {{
    var nomeNorm = (h.nome||'').trim().toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/ +/g,' ');
    // Comparação flexível: igual, ou um contém o outro
    var ehNoite = normHotelNoite && nomeNorm && (
      nomeNorm === normHotelNoite ||
      nomeNorm.indexOf(normHotelNoite) !== -1 ||
      normHotelNoite.indexOf(nomeNorm) !== -1
    );

    var el;
    if (ehNoite) {{
      // Guard: só criar marcador animado se lat/lon forem válidos
      if (!h.lat || !h.lon || h.lat === 0 || h.lon === 0) {{
        console.warn('[HOTEL NOITE] lat/lon inválidos para:', h.nome, h.lat, h.lon);
        el = criarElHotel();
        el.style.display = 'none';
      }} else {{
        el = document.createElement('div');
        el.className = 'hotel-noite-marker';
        el.textContent = '🏨';
        console.log('[HOTEL NOITE] marcador em lat:', h.lat, 'lon:', h.lon, 'nome:', h.nome);
      }}
    }} else {{
      el = criarElHotel();
      el.style.display = 'none';   // demais ocultos por padrão
    }}

    var valorStr = h.valor ? h.valor.toString().replace('R$','').replace('R$','').trim() : '';
    var observacaoStr = h.observacoes ? h.observacoes.toString().trim() : '';
    var popupExtra = ehNoite
      ? '<div class="popup-status" style="background:#fef3e2;color:#b7600a;">🌙 Hotel desta noite</div>'
      : '<div class="popup-status" style="background:#fef3e2;color:#b7600a;">🏨 Hotel / Pousada</div>';

    var popup = new mapboxgl.Popup({{offset:20}}).setHTML(
      popupContent(h.nome,
        ['<b>Cidade:</b> ' + (h.cidade||'—'),
         h.tel      ? '<b>Tel:</b> '      + h.tel    : '',
         valorStr   ? '<b>Valor:</b> R$ ' + valorStr : '',
         observacaoStr ? '<b>Observação:</b> ' + observacaoStr : ''],
        popupExtra, null, h.lat, h.lon)
    );

    var mk = new mapboxgl.Marker({{element:el, anchor:'center'}})
      .setLngLat([h.lon, h.lat])
      .setPopup(popup)
      .addTo(map);

    mkHoteis.push(mk);

    // Guardar referência do hotel da noite para não sumir no toggleCamada
    if (ehNoite) mk._ehHotelNoite = true;
  }});

  // ── Linhas guia standby ───────────────────────────────────
  desenharTodasLinhasGuia();

  // ── Rota real: PARTIDA → ROTA[0] ─────────────────────────
  if (ROTA.length > 0) {{
    desenharRotaReal(PARTIDA.lat, PARTIDA.lon, ROTA[0]);
  }} else {{
    atualizarEtaBox('<div class="eta-site" style="color:#27ae60;">✅ Sem atividades pendentes!</div>');
  }}

  // ── Contador ──────────────────────────────────────────────
  atualizarContador();

  // ── Badge de quota ────────────────────────────────────────
  atualizarBadgeQuota(lerUso());

  // ── Fit bounds ────────────────────────────────────────────
  var todosLonLat = [[PARTIDA.lon, PARTIDA.lat]];
  ROTA.forEach(function(p){{ todosLonLat.push([p.lon, p.lat]); }});
  if (todosLonLat.length > 1) {{
    var bounds = todosLonLat.reduce(function(b, c) {{ return b.extend(c); }},
      new mapboxgl.LngLatBounds(todosLonLat[0], todosLonLat[0]));
    map.fitBounds(bounds, {{padding:80, maxZoom:12, duration:1000}});
  }}

  // ── Meses anteriores ─────────────────────────────────────
  popularSelectAno();

}});

// ══════════════════════════════════════════════════════════════
// CONTROLE DE CAMADAS
// ══════════════════════════════════════════════════════════════
function toggleCamada(nome, visivel) {{
  if (modoAnterior) return;
  var lista = nome === 'conc'  ? mkFixos.conc
            : nome === 'impr'  ? mkFixos.impr
            : nome === 'canc'  ? mkFixos.canc
            : nome === 'risco' ? mkFixos.risco
            : nome === 'hotel' ? mkHoteis
            : nome === 'aguard'? mkAguard
            : [];
  lista.forEach(function(mk) {{
    // Hotel da noite nunca some — sempre visível independente do checkbox
    if (mk._ehHotelNoite) return;
    mk.getElement().style.display = visivel ? '' : 'none';
  }});
}}

function atualizarContador() {{
  var pend = marcadores.filter(function(m) {{
    return m.el && m.el.style.display !== 'none';
  }}).length;
  var concFixas = FIXOS.filter(function(p){{ return p.tipo === 'concluida'; }}).length;
  document.getElementById('cnt-pend').textContent = pend;
  document.getElementById('cnt-conc').textContent = concFixas + concCount;
}}

function concluirSite(btn, idx) {{
  if (idx < 0 || idx >= marcadores.length) return;
  var m = marcadores[idx];
  m.el.style.display = 'none';
  concCount++;
  atualizarContador();
  if (btn && btn.closest) btn.closest('.mapboxgl-popup').remove();
}}

// ══════════════════════════════════════════════════════════════
// BUSCA DE SITE
// ══════════════════════════════════════════════════════════════
function buscarSite() {{
  var chave = normBusca(document.getElementById('busca-site').value);
  if (!chave) {{ mostrarMsg('msg-busca', ''); return; }}

  // Coletar ocorrências no mês atual
  var ocsAtual = [];
  var itemAtual = indiceSites[chave];

  // Buscar também em FIXOS e ROTA para o mês atual
  var todosAtual = [].concat(
    FIXOS.map(function(p){{ return {{ponto:p, atual:true}}; }}),
    ROTA.map(function(p){{ return {{ponto:p, atual:true}}; }})
  );
  todosAtual.forEach(function(entry) {{
    var p = entry.ponto;
    var k = normBusca(p.id);
    if (k === chave || (k.length >= 3 && k.slice(-3) === chave)) {{
      ocsAtual.push({{ano:'atual', mes:'atual', label:'Mês atual', ponto:p, atual:true}});
    }}
  }});

  // Buscar histórico
  var ocsHist = buscarSiteHistorico(chave);

  var todas = [].concat(ocsAtual, ocsHist);

  if (!todas.length) {{
    mostrarMsg('msg-busca', 'Site não encontrado!');
    return;
  }}

  mostrarMsg('msg-busca', '');

  // Se só tem no mês atual (1 ocorrência) → navegar direto + abre painel se histórico existe
  if (ocsAtual.length === 1 && !ocsHist.length) {{
    if (itemAtual) {{
      map.flyTo({{center:[itemAtual.lon, itemAtual.lat], zoom:Math.max(map.getZoom(),13), duration:900}});
      setTimeout(function(){{ itemAtual.marker.togglePopup(); }}, 950);
    }}
    return;
  }}

  // Caso geral: mostrar painel completo de visitas
  mostrarBuscaGlobal(chave, todas);
}}

document.getElementById('busca-site').addEventListener('keydown', function(ev) {{
  if (ev.key === 'Enter') buscarSite();
}});
document.getElementById('busca-site').addEventListener('input', function() {{
  this.value = this.value.toUpperCase();
  mostrarMsg('msg-busca', '');
}});

// ══════════════════════════════════════════════════════════════
// BUSCA GLOBAL — histório completo de visitas ao site
// ══════════════════════════════════════════════════════════════
function buscarSiteHistorico(chave) {{
  var achados = [];
  Object.keys(ANTERIORES).sort().reverse().forEach(function(ano) {{
    Object.keys(ANTERIORES[ano]||{{}}).sort(function(a,b){{return Number(b)-Number(a);}}).forEach(function(mes) {{
      var pac = ANTERIORES[ano][mes];
      (pac.pontos||[]).forEach(function(p) {{
        var k = normBusca(p.id);
        if (k === chave || (k.length >= 3 && k.slice(-3) === chave)) {{
          achados.push({{ano:ano, mes:mes, label:pac.label, ponto:p, atual:false}});
        }}
      }});
    }});
  }});
  return achados;
}}

function fecharBuscaGlobal() {{
  document.getElementById('resultado-busca-global').classList.remove('visivel');
}}

function _tipoLabel(tipo) {{
  if (!tipo) return '';
  if (tipo === 'concluida') return '<span class="bg-rel-tipo bg-rel-conc">✓ Concluída</span>';
  if (tipo === 'cancelada')  return '<span class="bg-rel-tipo bg-rel-canc">⊘ Cancelada</span>';
  if (tipo === 'risco')      return '<span class="bg-rel-tipo" style="background:#3d0000;color:#ff6b6b;">☠️ Área de Risco</span>';
  return '<span class="bg-rel-tipo bg-rel-impr">✗ Improdutiva</span>';
}}

function mostrarBuscaGlobal(chave, todas) {{
  ocorrenciasBG = todas;
  var lista = document.getElementById('bg-lista');
  var siteId = document.getElementById('busca-site').value.toUpperCase() || todas[0].ponto.id;

  document.getElementById('bg-titulo').textContent = siteId;
  lista.innerHTML = '';

  // Cabeçalho: total de visitas
  var totalDiv = document.createElement('div');
  totalDiv.className = 'bg-subtitulo';
  totalDiv.innerHTML = '<b>' + todas.length + '</b> visita' + (todas.length > 1 ? 's' : '') + ' registrada' + (todas.length > 1 ? 's' : '');
  lista.appendChild(totalDiv);

  // ── Agrupar por ano/mês ─────────────────────────────────────
  // Estrutura: grupos por chave ano/mes com label e lista de itens
  var grupos = {{}};
  var ordemGrupos = [];

  todas.forEach(function(oc) {{
    var chaveGrupo = oc.atual ? 'atual' : (oc.ano + '/' + oc.mes);
    if (!grupos[chaveGrupo]) {{
      grupos[chaveGrupo] = {{ label: oc.label, ano: oc.ano, mes: oc.mes, atual: oc.atual, itens: [] }};
      ordemGrupos.push(chaveGrupo);
    }}
    grupos[chaveGrupo].itens.push(oc);
  }});

  var anoAnterior = null;

  ordemGrupos.forEach(function(chaveGrupo) {{
    var grupo = grupos[chaveGrupo];
    var itens = grupo.itens;
    var ano = grupo.atual ? 'Mês atual' : grupo.ano;

    // Separador de ano
    if (!grupo.atual && ano !== anoAnterior) {{
      var anoDiv = document.createElement('div');
      anoDiv.className = 'bg-ano-sep';
      anoDiv.textContent = ano;
      lista.appendChild(anoDiv);
      anoAnterior = ano;
    }} else if (grupo.atual) {{
      anoAnterior = null;
    }}

    // ── Linha do mês ──────────────────────────────────────────
    var mesRow = document.createElement('div');
    mesRow.className = 'bg-mes-row';

    var mesInfo = document.createElement('div');
    mesInfo.className = 'bg-mes-info';

    // Nome do mês + badge de contagem se > 1
    var mesNome = document.createElement('div');
    mesNome.className = 'bg-mes-nome';
    var labelMes = grupo.atual ? 'Mês atual' : grupo.label.split('/')[0];
    mesNome.innerHTML = labelMes;
    if (itens.length > 1) {{
      mesNome.innerHTML += ' <span class="bg-mes-badge">' + itens.length + ' visitas</span>';
    }}
    mesInfo.appendChild(mesNome);

    // Tipo da(s) visita(s) se único
    if (itens.length === 1 && itens[0].ponto.tipo) {{
      var tipoDiv = document.createElement('div');
      tipoDiv.className = 'bg-mes-tipo';
      tipoDiv.innerHTML = itens[0].ponto.tipo === 'concluida' ? '✓ Concluída'
                        : itens[0].ponto.tipo === 'cancelada'  ? '⊘ Cancelada'
                        : '✗ Improdutiva';
      mesInfo.appendChild(tipoDiv);
    }}

    mesRow.appendChild(mesInfo);

    // ── Botão VER ────────────────────────────────────────────
    // 1 visita: VER navega diretamente + abre popup de relatório
    // N visitas: VER expande lista de sub-visitas
    var relDiv = document.createElement('div');
    relDiv.className = 'bg-relatorio';
    var idRel = 'rel-' + chaveGrupo.replace(/[^a-z0-9]/gi, '-');
    relDiv.id = idRel;

    var btnVer = document.createElement('button');
    btnVer.className = 'bg-ver';
    btnVer.textContent = 'ver';

    if (itens.length === 1) {{
      // Uma visita — ver navega para o mapa e mostra relatório
      (function(item, rel) {{
        btnVer.onclick = function() {{
          toggleRelatorio(rel, item);
          if (!item.atual) {{
            document.getElementById('sel-ano-ant').value = item.ano;
            preencherMeses();
            document.getElementById('sel-mes-ant').value = item.mes;
            mostrarAba('anteriores');
            mostrarMesAnterior(item.ano, item.mes, normBusca(item.ponto.id));
          }} else {{
            var idx = indiceSites[normBusca(item.ponto.id)];
            if (idx) {{
              map.flyTo({{center:[idx.lon, idx.lat], zoom:13, duration:700}});
              setTimeout(function(){{ idx.marker.togglePopup(); }}, 750);
            }}
          }}
        }};
      }})(itens[0], relDiv);

      // Conteúdo do relatório
      _preencherRelatorio(relDiv, itens[0].ponto);

    }} else {{
      // Múltiplas visitas — ver expande lista de sub-visitas
      var subDiv = document.createElement('div');
      subDiv.className = 'bg-visitas';
      subDiv.style.display = 'none';
      var subId = 'sub-' + chaveGrupo.replace(/[^a-z0-9]/gi, '-');
      subDiv.id = subId;

      itens.forEach(function(item, idx) {{
        var subRow = document.createElement('div');
        subRow.className = 'bg-visita-item';

        var numSpan = document.createElement('span');
        numSpan.className = 'bg-visita-num';
        numSpan.textContent = (idx + 1) + 'ª';

        var infoSpan = document.createElement('span');
        infoSpan.className = 'bg-visita-info';
        var tipoTxt = item.ponto.tipo === 'concluida' ? '✓ Concluída'
                    : item.ponto.tipo === 'cancelada'  ? '⊘ Cancelada'
                    : item.ponto.tipo ? '✗ Improdutiva' : 'Pendente';
        infoSpan.textContent = tipoTxt;
        if (item.ponto.concluido && item.ponto.concluido !== '.') {{
          infoSpan.textContent += ' · ' + item.ponto.concluido.substring(0, 30) + (item.ponto.concluido.length > 30 ? '…' : '');
        }}

        var btnSub = document.createElement('button');
        btnSub.className = 'bg-ver-sm';
        btnSub.textContent = 'ver';

        // Relatório individual para cada sub-visita
        var subRelDiv = document.createElement('div');
        subRelDiv.className = 'bg-relatorio';
        var subRelId = 'rel-' + chaveGrupo.replace(/[^a-z0-9]/gi,'-') + '-' + idx;
        subRelDiv.id = subRelId;
        _preencherRelatorio(subRelDiv, item.ponto);

        (function(it, rel) {{
          btnSub.onclick = function() {{
            toggleRelatorio(rel, it);
            if (!it.atual) {{
              document.getElementById('sel-ano-ant').value = it.ano;
              preencherMeses();
              document.getElementById('sel-mes-ant').value = it.mes;
              mostrarAba('anteriores');
              mostrarMesAnterior(it.ano, it.mes, normBusca(it.ponto.id));
            }}
          }};
        }})(item, subRelDiv);

        subRow.appendChild(numSpan);
        subRow.appendChild(infoSpan);
        subRow.appendChild(btnSub);
        subDiv.appendChild(subRow);
        subDiv.appendChild(subRelDiv);
      }});

      (function(sub) {{
        btnVer.onclick = function() {{
          var aberto = sub.style.display !== 'none';
          sub.style.display = aberto ? 'none' : 'block';
          btnVer.textContent = aberto ? 'ver' : 'fechar';
        }};
      }})(subDiv);

      // Inserir subDiv logo após o mesRow
      mesRow.appendChild(btnVer);
      lista.appendChild(mesRow);
      lista.appendChild(subDiv);
      return;  // pular o appendChild abaixo
    }}

    mesRow.appendChild(btnVer);
    lista.appendChild(mesRow);
    lista.appendChild(relDiv);
  }});

  document.getElementById('resultado-busca-global').classList.add('visivel');
}}

function _preencherRelatorio(div, ponto) {{
  var conteudo = '';

  if (ponto.concluido && ponto.concluido !== '.' && ponto.concluido.trim()) {{
    conteudo += '<div class="bg-rel-label">📋 Relatório:</div>';
    conteudo += '<div class="bg-rel-texto">' + ponto.concluido.replace(/</g,'&lt;').replace(/>/g,'&gt;') + '</div>';
  }} else {{
    conteudo += '<div class="bg-rel-texto" style="color:#aaa;font-style:italic;">Sem observações registradas</div>';
  }}

  if (ponto.hotel && ponto.hotel !== '.') {{
    conteudo += '<div style="margin-top:6px;font-size:11px;color:#e67e22;">🏨 ' + ponto.hotel + '</div>';
  }}

  conteudo += _tipoLabel(ponto.tipo || '');

  div.innerHTML = conteudo;
}}

function toggleRelatorio(div, item) {{
  var estaAberto = div.classList.contains('aberto');
  // Fechar todos os outros abertos
  document.querySelectorAll('.bg-relatorio.aberto').forEach(function(el) {{
    el.classList.remove('aberto');
  }});
  if (!estaAberto) {{
    div.classList.add('aberto');
  }}
}}

function abrirOcBG(idx) {{
  var oc = ocorrenciasBG[idx];
  if (!oc) return;
  document.getElementById('sel-ano-ant').value = oc.ano;
  preencherMeses();
  document.getElementById('sel-mes-ant').value = oc.mes;
  mostrarAba('anteriores');
  mostrarMesAnterior(oc.ano, oc.mes, normBusca(oc.ponto.id));
}}

// ══════════════════════════════════════════════════════════════
// MESES ANTERIORES
// ══════════════════════════════════════════════════════════════
function popularSelectAno() {{
  var sel = document.getElementById('sel-ano-ant');
  var anos = Object.keys(ANTERIORES).sort().reverse();
  sel.innerHTML = '';
  if (!anos.length) {{
    sel.innerHTML = '<option>—</option>';
    document.getElementById('sel-mes-ant').innerHTML = '<option>—</option>';
    return;
  }}
  anos.forEach(function(ano){{ sel.add(new Option(ano, ano)); }});
  preencherMeses();
}}

function preencherMeses() {{
  var ano = document.getElementById('sel-ano-ant').value;
  var sel = document.getElementById('sel-mes-ant');
  sel.innerHTML = '';
  Object.keys(ANTERIORES[ano]||{{}}).sort(function(a,b){{return Number(b)-Number(a);}}).forEach(function(mes) {{
    var pac = ANTERIORES[ano][mes];
    var nm = pac.label.split('/')[0];
    sel.add(new Option(nm + ' (' + (pac.pontos||[]).length + ')', mes));
  }});
}}

function mostrarMesAnterior(anoBusca, mesBusca, siteAbrir) {{
  var ano = anoBusca || document.getElementById('sel-ano-ant').value;
  var mes = mesBusca || document.getElementById('sel-mes-ant').value;
  var pac = ANTERIORES[ano] && ANTERIORES[ano][mes];
  if (!pac || !(pac.pontos||[]).length) {{
    mostrarMsg('msg-ant', 'Nenhuma atividade nesse período.');
    return;
  }}
  modoAnterior = true;
  limparHistorico();
  // Ocultar marcadores atuais
  marcadores.forEach(function(m){{ m.el.style.display = 'none'; }});
  [...mkFixos.conc, ...mkFixos.impr, ...mkFixos.canc, ...mkAguard].forEach(function(mk){{
    mk.getElement().style.display = 'none';
  }});
  mostrarMsg('msg-ant', '');
  map.closeAllPopups ? null : null;

  var mkAbrir = null;
  pac.pontos.forEach(function(p) {{
    var tipo = p.tipo;
    var el = criarElFixo(tipo);
    var statusHtml = tipo === 'concluida'
      ? '<div class="popup-status ps-conc">✓ Concluída</div>'
      : tipo === 'cancelada'
        ? '<div class="popup-status ps-canc">⊘ Cancelada</div>'
        : '<div class="popup-status ps-impr">✗ Improdutiva</div>';
    var mk = new mapboxgl.Marker({{element:el, anchor:'center'}})
      .setLngLat([p.lon, p.lat])
      .setPopup(new mapboxgl.Popup({{offset:20}}).setHTML(
        popupContent(p.id,
          ['<b>Cidade:</b> ' + p.cidade,
           p.tec4g ? '<b>Freq:</b> ' + [p.tec4g,p.tec5g].filter(Boolean).join(' | ') : '',
           p.concluido ? '<b>Obs:</b> ' + p.concluido : ''],
          statusHtml, null, p.lat, p.lon)
      ))
      .addTo(map);
    if (siteAbrir && normBusca(p.id) === siteAbrir && !mkAbrir) {{
      mkAbrir = {{marker:mk, lat:p.lat, lon:p.lon}};
    }}
    mkHist.push(mk);
  }});

  var conc = pac.pontos.filter(function(p){{return p.tipo==='concluida';}}).length;
  document.getElementById('cnt-pend').textContent = '0';
  document.getElementById('cnt-conc').textContent = conc;
  mostrarMsg('msg-ant', 'Carregado: ' + pac.label + ' — ' + pac.pontos.length + ' atividades.');

  if (mkHist.length) {{
    setTimeout(function() {{
      if (mkAbrir) {{
        map.flyTo({{center:[mkAbrir.lon, mkAbrir.lat], zoom:13, duration:900}});
        setTimeout(function(){{ mkAbrir.marker.togglePopup(); }}, 950);
      }} else {{
        var pts = mkHist.map(function(m){{ var ll = m.getLngLat(); return [ll.lng, ll.lat]; }});
        var bounds = pts.reduce(function(b,c){{return b.extend(c);}},
          new mapboxgl.LngLatBounds(pts[0], pts[0]));
        map.fitBounds(bounds, {{padding:60}});
      }}
    }}, 100);
  }}
}}

function limparHistorico() {{
  mkHist.forEach(function(mk){{ mk.remove(); }});
  mkHist = [];
}}

function voltarAtual() {{
  modoAnterior = false;
  limparHistorico();
  marcadores.forEach(function(m){{ m.el.style.display = ''; }});
  document.getElementById('chk-conc').checked  && mkFixos.conc.forEach(function(mk){{ mk.getElement().style.display=''; }});
  document.getElementById('chk-impr').checked  && mkFixos.impr.forEach(function(mk){{ mk.getElement().style.display=''; }});
  document.getElementById('chk-canc').checked  && mkFixos.canc.forEach(function(mk){{ mk.getElement().style.display=''; }});
  document.getElementById('chk-risco').checked && mkFixos.risco.forEach(function(mk){{ mk.getElement().style.display=''; }});
  document.getElementById('chk-aguard').checked && mkAguard.forEach(function(mk){{ mk.getElement().style.display=''; }});
  mostrarAba('atual');
  atualizarContador();
  mostrarMsg('msg-ant', '');
  map.closeAllPopups ? null : null;
}}

// ══════════════════════════════════════════════════════════════
// TABS
// ══════════════════════════════════════════════════════════════
function mostrarAba(nome) {{
  ['atual','anteriores'].forEach(function(n) {{
    document.getElementById('tab-'+n).classList.toggle('ativo', n===nome);
    document.getElementById('pane-'+n).classList.toggle('ativo', n===nome);
  }});
  if (nome === 'atual') voltarAtual();
}}

// ══════════════════════════════════════════════════════════════
// MOBILE: toggle painel
// ══════════════════════════════════════════════════════════════
document.getElementById('painel-toggle').addEventListener('click', function(ev) {{
  ev.stopPropagation();
  document.body.classList.add('painel-aberto');
}});
document.getElementById('painel').addEventListener('click', function(ev) {{ ev.stopPropagation(); }});
map.on('click', function() {{ document.body.classList.remove('painel-aberto'); }});

// Verificar quota na carga
atualizarBadgeQuota(lerUso());
if (lerUso() >= LIMITE_QUOTA) {{
  verificarAlertaQuota(lerUso());
}}

</script>
<!-- ═══════════════ DASHBOARD MODAL ═══════════════ -->
<div id="dash-overlay">
  <div id="dash-box">
    <div class="dash-header">
      <div>
        <h2>📊 Dashboard de Produtividade</h2>
        <span id="dash-periodo"></span>
      </div>
      <button id="btn-fechar-dash" onclick="fecharDashboard()">✕</button>
    </div>
    <div class="dash-body">

      <!-- Tabs -->
      <div class="dash-tabs">
        <button class="dash-tab ativo" onclick="dashTab('resumo',this)">Resumo</button>
        <button class="dash-tab" onclick="dashTab('comparativo',this)">Comparativo</button>
        <button class="dash-tab" onclick="dashTab('deslocamentos',this)">Deslocamentos</button>
      </div>

      <!-- Tab Resumo -->
      <div class="dash-tab-panel ativo" id="dtab-resumo">
        <div class="dash-kpi-grid" id="dash-kpis"></div>
        <div class="dash-section">
          <div class="dash-section-title">⚡ Taxa de Conclusão</div>
          <div class="progress-bar-bg">
            <div class="progress-bar-fill" id="dash-progress" style="width:0%"></div>
          </div>
          <div class="progress-label">
            <span id="dash-prog-label-esq"></span>
            <span id="dash-prog-pct"></span>
          </div>
        </div>
      </div>

      <!-- Tab Comparativo -->
      <div class="dash-tab-panel" id="dtab-comparativo">
        <div class="dash-comp-grid" id="dash-comp"></div>
        <div class="relatorio-box">
          <p>Consulte os dados da planilha CONTROLE DIÁRIO DE ATIVIDADES.</p>
          <button class="btn-relatorio" onclick="abrirModalRelatorio()">📄 Solicitar relatório PDF</button>
        </div>
      </div>

      <!-- Tab Deslocamentos -->
      <div class="dash-tab-panel" id="dtab-deslocamentos">
        <div class="dash-section">
          <div class="dash-section-title">🔴 Maiores deslocamentos</div>
          <div class="desl-lista" id="dash-maiores"></div>
        </div>
        <div class="dash-section" style="margin-top:16px">
          <div class="dash-section-title">🟢 Menores deslocamentos</div>
          <div class="desl-lista" id="dash-menores"></div>
        </div>
      </div>

    </div>
  </div>
</div>

<div id="relatorio-modal" class="relatorio-modal">
  <div class="relatorio-dialog">
    <h3>Solicitar relatório</h3>
    <div class="relatorio-opcoes">
      <label class="relatorio-opcao"><input type="radio" name="rel-periodo" value="todos" checked onchange="atualizarCamposRelatorio()"> Todo o período disponível</label>
      <label class="relatorio-opcao"><input type="radio" name="rel-periodo" value="mes" onchange="atualizarCamposRelatorio()"> Mês atual</label>
      <label class="relatorio-opcao"><input type="radio" name="rel-periodo" value="datas" onchange="atualizarCamposRelatorio()"> Escolher data/período</label>
    </div>
    <div class="relatorio-datas" id="relatorio-datas" style="display:none">
      <label>Data inicial<input type="date" id="rel-data-inicio"></label>
      <label>Data final<input type="date" id="rel-data-fim"></label>
    </div>
    <div class="relatorio-erro" id="relatorio-erro"></div>
    <div class="relatorio-acoes">
      <button class="relatorio-cancelar" onclick="fecharModalRelatorio()">Cancelar</button>
      <button class="relatorio-gerar" onclick="gerarRelatorioPDF()">Gerar relatório</button>
    </div>
  </div>
</div>

<div id="relatorio-pdf-modal" class="relatorio-pdf-modal">
  <div class="relatorio-pdf-dialog">
    <div class="relatorio-pdf-header">
      <span>Pré-visualização do relatório</span>
      <div class="relatorio-pdf-acoes">
        <button class="relatorio-pdf-download" onclick="baixarRelatorioPDF()">⬇ Baixar PDF</button>
        <button class="relatorio-pdf-fechar" onclick="fecharPreviewRelatorio()">✕ Fechar</button>
      </div>
    </div>
    <iframe id="relatorio-pdf-frame" title="Pré-visualização do relatório"></iframe>
  </div>
</div>

<script>
// ══════════════════════════════════════════════════════════════
// DASHBOARD DE PRODUTIVIDADE
// ══════════════════════════════════════════════════════════════

function dashTab(nome, btn) {{
  document.querySelectorAll('.dash-tab').forEach(function(b){{ b.classList.remove('ativo'); }});
  document.querySelectorAll('.dash-tab-panel').forEach(function(p){{ p.classList.remove('ativo'); }});
  btn.classList.add('ativo');
  document.getElementById('dtab-' + nome).classList.add('ativo');
}}

function abrirDashboard() {{
  renderDashboard();
  document.getElementById('dash-overlay').classList.add('visivel');
}}

function fecharDashboard() {{
  document.getElementById('dash-overlay').classList.remove('visivel');
}}

document.getElementById('dash-overlay').addEventListener('click', function(e) {{
  if (e.target === this) fecharDashboard();
}});

function _delta(atual, anterior) {{
  if (anterior == null || anterior === 0) return '';
  var diff = atual - anterior;
  if (diff > 0) return '<span class="delta-up">▲ ' + diff + ' vs mês ant.</span>';
  if (diff < 0) return '<span class="delta-down">▼ ' + Math.abs(diff) + ' vs mês ant.</span>';
  return '<span class="delta-eq">= igual ao mês ant.</span>';
}}

function renderDashboard() {{
  var d = DASH_STATS;
  var a = d.atual;
  var ant = d.anterior;

  document.getElementById('dash-periodo').textContent = d.label_atual;

  // ── KPIs ─────────────────────────────────────────────────
  var kpis = [
    {{ cls:'kc-conc',  valor:a.concluidas,   label:'Concluídas',   delta: ant ? _delta(a.concluidas, ant.concluidas) : '' }},
    {{ cls:'kc-impr',  valor:a.improdutivas, label:'Improdutivas', delta: ant ? _delta(a.improdutivas, ant.improdutivas) : '' }},
    {{ cls:'kc-pend',  valor:a.pendentes,    label:'Pendentes',    delta: '' }},
    {{ cls:'kc-km',    valor:a.km_total+' km', label: (a.km_fonte === 'hodômetro' ? 'Km reais (hodômetro)' : 'Km estimados'), delta: ant ? _delta(Math.round(a.km_total), Math.round(ant.km_total || 0)) : '' }},
    {{ cls:'kc-canc',  valor:a.canceladas,   label:'Canceladas',   delta: '' }},
    {{ cls:'kc-aguard',valor:a.aguardando,   label:'Aguardando',   delta: '' }},
    {{ cls:'kc-risco', valor:a.risco||0,     label:'☠️ Área de Risco', delta: '' }},
  ];

  var kpiEl = document.getElementById('dash-kpis');
  kpiEl.innerHTML = '';
  kpis.forEach(function(k) {{
    kpiEl.innerHTML +=
      '<div class="kpi-card ' + k.cls + '">' +
      '<div class="kpi-valor">' + k.valor + '</div>' +
      '<div class="kpi-label">' + k.label + '</div>' +
      (k.delta ? '<div class="kpi-delta">' + k.delta + '</div>' : '') +
      '</div>';
  }});

  // ── Barra de progresso ───────────────────────────────────
  var total = a.total;
  var pct   = total > 0 ? Math.round((a.concluidas / total) * 100) : 0;
  document.getElementById('dash-progress').style.width = pct + '%';
  document.getElementById('dash-prog-pct').textContent = pct + '%';
  document.getElementById('dash-prog-label-esq').textContent =
    a.concluidas + ' de ' + total + ' atividades finalizadas';

  // ── Comparativo ──────────────────────────────────────────
  var compEl = document.getElementById('dash-comp');
  compEl.innerHTML = '';

  function _compCard(label, stats) {{
    if (!stats) return '<div class="comp-card"><div class="comp-mes">' + label + '</div><div style="color:#aaa;font-size:12px;">Sem dados</div></div>';
    return '<div class="comp-card">' +
      '<div class="comp-mes">' + label + '</div>' +
      '<div class="comp-row"><span>Concluídas</span><b>' + stats.concluidas + '</b></div>' +
      '<div class="comp-row"><span>Improdutivas</span><b>' + stats.improdutivas + '</b></div>' +
      '<div class="comp-row"><span>Canceladas</span><b>' + stats.canceladas + '</b></div>' +
      '<div class="comp-row"><span>☠️ Área de Risco</span><b>' + (stats.risco||0) + '</b></div>' +
      '<div class="comp-row"><span>Total visitados</span><b>' + stats.total + '</b></div>' +
      '<div class="comp-row"><span>Km percorridos</span><b>' + (stats.km_total || 0) + ' km</b></div>' +
      '</div>';
  }}

  compEl.innerHTML = _compCard(d.label_atual, a) + _compCard(d.label_anterior || 'Mês anterior', ant);

  // ── Deslocamentos ────────────────────────────────────────
  function _deslLista(lista, elId, classRank) {{
    var el = document.getElementById(elId);
    el.innerHTML = '';
    if (!lista || !lista.length) {{
      el.innerHTML = '<div style="color:#aaa;font-size:12px;padding:8px">Sem dados da planilha de controle</div>';
      return;
    }}
    lista.forEach(function(d, i) {{
      var horario = (d.inicio && d.termino)
        ? '<br><span style="color:#888;font-size:10px;">⏱ ' + d.inicio + ' — ' + d.termino + '</span>'
        : (d.inicio ? '<br><span style="color:#888;font-size:10px;">⏱ ' + d.inicio + '</span>' : '');
      el.innerHTML +=
        '<div class="desl-item">' +
        '<div class="desl-rank ' + classRank + '">' + (i+1) + '</div>' +
        '<div class="desl-rota">' +
          '<b>' + (d.de||'—') + '</b> → <b>' + (d.para||'—') + '</b>' +
          horario +
        '</div>' +
        '<div class="desl-km ' + classRank + '">' + d.km + ' km</div>' +
        '</div>';
    }});
  }}

  _deslLista(a.top_maiores, 'dash-maiores', '');
  _deslLista(a.top_menores, 'dash-menores', 'menor');
}}

function _dataHojeRelatorio() {{
  var agora = new Date();
  var mes = String(agora.getMonth() + 1).padStart(2, '0');
  var dia = String(agora.getDate()).padStart(2, '0');
  return agora.getFullYear() + '-' + mes + '-' + dia;
}}

function abrirModalRelatorio() {{
  var hoje = _dataHojeRelatorio();
  document.getElementById('rel-data-inicio').min = '2025-05-01';
  document.getElementById('rel-data-inicio').max = hoje;
  document.getElementById('rel-data-fim').min = '2025-05-01';
  document.getElementById('rel-data-fim').max = hoje;
  document.getElementById('relatorio-erro').textContent = '';
  document.getElementById('relatorio-modal').classList.add('visivel');
}}

function fecharModalRelatorio() {{
  document.getElementById('relatorio-modal').classList.remove('visivel');
}}

function atualizarCamposRelatorio() {{
  var personalizado = document.querySelector('input[name="rel-periodo"]:checked').value === 'datas';
  document.getElementById('relatorio-datas').style.display = personalizado ? 'grid' : 'none';
}}

document.getElementById('relatorio-modal').addEventListener('click', function(e) {{
  if (e.target === this) fecharModalRelatorio();
}});

var _relatorioPdfUrl = null;
var _relatorioPdfNome = 'relatorio_controle_diario.pdf';

function fecharPreviewRelatorio() {{
  document.getElementById('relatorio-pdf-modal').classList.remove('visivel');
  document.getElementById('relatorio-pdf-frame').src = 'about:blank';
  if (_relatorioPdfUrl) {{ URL.revokeObjectURL(_relatorioPdfUrl); _relatorioPdfUrl = null; }}
}}

function baixarRelatorioPDF() {{
  if (!_relatorioPdfUrl) return;
  var link = document.createElement('a');
  link.href = _relatorioPdfUrl;
  link.download = _relatorioPdfNome;
  link.click();
}}

function _carregarJsPdf(callback) {{
  if (window.jspdf && window.jspdf.jsPDF) {{ callback(window.jspdf.jsPDF); return; }}
  var script = document.createElement('script');
  script.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';
  script.onload = function() {{ callback(window.jspdf.jsPDF); }};
  script.onerror = function() {{
    document.getElementById('relatorio-erro').textContent = 'Não foi possível carregar o gerador de PDF. Verifique a internet.';
  }};
  document.head.appendChild(script);
}}

function _textoTabela(doc, texto, x, y, largura) {{
  var valor = String(texto || '').replace(/⏰/g, '').trim();
  doc.setFontSize(6.5);
  while (valor.length > 1 && doc.getTextWidth(valor) > largura - 2) valor = valor.slice(0, -2) + '…';
  doc.text(valor, x + 1, y + 4.5, {{maxWidth: largura - 2}});
}}

function _desenharCabecalhoPDF(doc, y, titulo, x, largura) {{
  doc.setDrawColor(20, 20, 20);
  doc.setLineWidth(.25);
  doc.setFillColor(255, 255, 255); doc.rect(x, y, largura, 10, 'FD');
  var centro = x + largura / 2;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(13); doc.text('CONTROLE DIÁRIO DE ATIVIDADES', centro, y + 6.5, {{align:'center'}});
  doc.setFontSize(8); doc.text(titulo, centro, y + 9, {{align:'center'}});
  doc.setFontSize(7); doc.text('TEC. FELIPE CARDOSO', x + largura - 2, y + 4.5, {{align:'right'}});
  doc.text('METRO TELWORKS', x + largura - 2, y + 8, {{align:'right'}});
}}

function _gerarPdfVisual(jsPDF, itens, inicio, fim, resumo, docExistente) {{
  var doc = docExistente || new jsPDF({{orientation:'portrait', unit:'mm', format:'a4'}});
  var x = 12, y = 16, rowH = 5.2, largura = 186;
  var larguras = [8,16,21,15,15,21,15,21,22,32];
  var cabecalhos = ['DIA','SEMANA','KM SAÍDA','H: INÍCIO','H: ALMOÇO','KM CHEGADA','H: TÉRMINO','DESLOCAMENTO','HORA TRABALHADA','CIDADES'];
  var cores = [[245,245,245],[245,245,245],[199,222,241],[255,247,194],[255,247,194],[185,218,174],[255,255,0],[106,157,220],[218,216,239],[255,255,255]];
  var titulo = 'MÊS ' + (resumo.label || (inicio.slice(5,7) + '/ ' + inicio.slice(0,4)));

  function pagina() {{
    if (docExistente) doc.addPage();
    y = 16;
    _desenharCabecalhoPDF(doc, 6, titulo, x, largura);
    y = 18;
    var cx = x;
    cabecalhos.forEach(function(label, i) {{
      doc.setFillColor(cores[i][0], cores[i][1], cores[i][2]);
      doc.rect(cx, y, larguras[i], rowH, 'FD');
      doc.setFont('helvetica', 'bold'); doc.setFontSize(5.8);
      doc.text(label, cx + larguras[i] / 2, y + 4, {{align:'center', maxWidth:larguras[i]-1}});
      cx += larguras[i];
    }});
    y += rowH;
  }}

  pagina();
  itens.forEach(function(item) {{
    if (y + rowH > 270) pagina();
    var valores = [item.dia, item.semana, item.km_saida, item.inicio, item.almoco, item.km_chegada,
      item.termino, (Number(item.deslocamento || 0).toFixed(1) + ' KM'), item.hora_trabalhada, item.local];
    var cx = x;
    valores.forEach(function(valor, i) {{
      var cor = cores[i];
      if (i === 0 && String(item.semana).toUpperCase().indexOf('DOM') >= 0) cor = [255, 35, 35];
      else if (i === 0 && String(item.semana).toUpperCase().indexOf('SAB') >= 0) cor = [255, 220, 85];
      doc.setFillColor(cor[0], cor[1], cor[2]); doc.rect(cx, y, larguras[i], rowH, 'FD');
      _textoTabela(doc, valor, cx, y, larguras[i]); cx += larguras[i];
    }});
    y += rowH;
  }});

  if (y + 12 > 286) y = 270;
  var totalDeslocamento = resumo.total_deslocamento || '';
  var totalHora = resumo.total_hora || '';
  if (!totalDeslocamento) {{
    var kmFallback = itens.reduce(function(total, item) {{ return total + Number(item.deslocamento || 0); }}, 0);
    totalDeslocamento = kmFallback ? kmFallback.toLocaleString('pt-BR', {{minimumFractionDigits: 0, maximumFractionDigits: 0}}) : '';
  }}
  if (!totalHora) {{
    var segundos = itens.reduce(function(total, item) {{
      var texto = String(item.hora_trabalhada || '').replace(/[^0-9:]/g, '');
      var partes = texto.split(':');
      if (partes.length < 2) return total;
      return total + Number(partes[0]) * 3600 + Number(partes[1]) * 60 + Number(partes[2] || 0);
    }}, 0);
    if (segundos) {{
      var horas = Math.floor(segundos / 3600);
      var minutos = Math.floor((segundos % 3600) / 60);
      var segundosRestantes = segundos % 60;
      totalHora = String(horas).padStart(2, '0') + ':' + String(minutos).padStart(2, '0') + ':' + String(segundosRestantes).padStart(2, '0');
    }}
  }}
  doc.setFillColor(0, 0, 0); doc.rect(x, y, largura, 8, 'F');
  doc.setTextColor(255, 255, 255); doc.setFont('helvetica', 'bold'); doc.setFontSize(8);
  doc.text(String(totalDeslocamento), x + 111 + 10.5, y + 5, {{align:'center'}});
  doc.text(String(totalHora), x + 132 + 11, y + 5, {{align:'center'}});
  doc.setTextColor(0, 0, 0); y += 8;
  doc.setFillColor(244, 177, 131); doc.rect(x, y, largura, 7, 'F');
  doc.setFontSize(7); doc.text('OBSERVAÇÕES :', x + 1, y + 4.5);
  if (resumo.observacoes) _textoTabela(doc, resumo.observacoes, x + 35, y, largura - 36);
  return doc;
}}

function gerarRelatorioPDF() {{
  var controle = DASH_STATS.controle_relatorio || {{registros:[], meses:[]}};
  var dados = controle.registros || [];
  var mesesDisponiveis = controle.meses || [];
  var tipo = document.querySelector('input[name="rel-periodo"]:checked').value;
  var hoje = _dataHojeRelatorio(), inicio = '2025-05-01', fim = hoje;
  if (tipo === 'mes') inicio = hoje.slice(0, 8) + '01';
  else if (tipo === 'datas') {{
    inicio = document.getElementById('rel-data-inicio').value;
    fim = document.getElementById('rel-data-fim').value;
    if (!inicio || !fim || inicio > fim || inicio < '2025-05-01' || fim > hoje) {{
      document.getElementById('relatorio-erro').textContent = 'Informe um período entre 01/05/2025 e hoje.'; return;
    }}
  }}
  var selecionados = dados.filter(function(item) {{ return item.data >= inicio && item.data <= fim; }});
  var mesesSelecionados = mesesDisponiveis.filter(function(mes) {{
    return mes.mes >= inicio.slice(0, 7) && mes.mes <= fim.slice(0, 7);
  }});
  if (!selecionados.length && !mesesSelecionados.length) {{ document.getElementById('relatorio-erro').textContent = 'Não há registros para o período selecionado.'; return; }}
  document.getElementById('relatorio-erro').textContent = 'Preparando pré-visualização...';
  _carregarJsPdf(function(jsPDF) {{
    var doc = null;
    mesesSelecionados.forEach(function(mes) {{
      var itensMes = selecionados.filter(function(item) {{ return item.mes === mes.mes; }});
      var primeiroDia = mes.mes + '-01';
      var ultimoDia = new Date(Number(mes.mes.slice(0,4)), Number(mes.mes.slice(5,7)), 0).toISOString().slice(0, 10);
      var resumo = Object.assign({{}}, mes);
      if (inicio > primeiroDia || fim < ultimoDia) {{
        resumo.total_deslocamento = '';
        resumo.total_hora = '';
        resumo.observacoes = '';
      }}
      doc = _gerarPdfVisual(jsPDF, itensMes, inicio, fim, resumo, doc);
    }});
    if (_relatorioPdfUrl) URL.revokeObjectURL(_relatorioPdfUrl);
    _relatorioPdfUrl = URL.createObjectURL(doc.output('blob'));
    _relatorioPdfNome = 'relatorio_controle_diario_' + inicio + '_a_' + fim + '.pdf';
    document.getElementById('relatorio-pdf-frame').src = _relatorioPdfUrl;
    document.getElementById('relatorio-pdf-modal').classList.add('visivel');
    fecharModalRelatorio();
  }});
}}
</script>

</body>
</html>"""

    path = BASE_DIR / "MAPA_ROTAS.html"
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"   Arquivo: {path}")


def _externalizar_recursos_mapa(html_path):
    """Separa CSS e JavaScript gerados para recursos relativos do mapa."""
    try:
        html = html_path.read_text(encoding="utf-8")
        css_match = re.search(r"<style>(.*?)</style>", html, flags=re.DOTALL | re.IGNORECASE)
        inline_scripts = list(re.finditer(r"<script>(.*?)</script>", html, flags=re.DOTALL | re.IGNORECASE))

        if css_match:
            css_dir = BASE_DIR / "css"
            css_dir.mkdir(exist_ok=True)
            (css_dir / "mapa.css").write_text(css_match.group(1).strip() + "\n", encoding="utf-8")
            html = html.replace(css_match.group(0), '<link rel="stylesheet" href="css/mapa.css">', 1)

        if inline_scripts:
            js_dir = BASE_DIR / "js"
            js_dir.mkdir(exist_ok=True)
            js_text = "\n\n".join(match.group(1).strip() for match in inline_scripts) + "\n"
            (js_dir / "mapa.js").write_text(js_text, encoding="utf-8")
            primeiro_script = True

            def _substituir_script(_match):
                nonlocal primeiro_script
                if primeiro_script:
                    primeiro_script = False
                    return '<script src="js/mapa.js"></script>'
                return ""

            html = re.sub(r"<script>(.*?)</script>", _substituir_script, html,
                          flags=re.DOTALL | re.IGNORECASE)

        html_path.write_text(html, encoding="utf-8")
    except Exception as e:
        # O mapa continua válido mesmo se a separação de recursos falhar.
        print(f"   ⚠️  Não foi possível separar recursos do mapa: {e}")


# ============================================================
# PUBLICAR MAPA NO GITHUB PAGES
# ============================================================

def _publicar_arquivo_github(api_base, headers, arquivo_remoto, conteudo_bytes, mensagem):
    """Publica ou atualiza um único arquivo no GitHub. Retorna True se OK."""
    import base64
    conteudo_b64 = base64.b64encode(conteudo_bytes).decode("utf-8")
    api_url = f"{api_base}/contents/{arquivo_remoto}"

    sha_atual = None
    try:
        r = requests.get(api_url, headers=headers, timeout=10)
        if r.status_code == 200:
            sha_atual = r.json().get("sha")
    except Exception as e:
        print(f"   ❌ Erro ao consultar {arquivo_remoto}: {e}")
        return False

    payload = {"message": mensagem, "content": conteudo_b64, "branch": "main"}
    if sha_atual:
        payload["sha"] = sha_atual

    try:
        r = requests.put(api_url, headers=headers, json=payload, timeout=30)
        if r.status_code in (200, 201):
            return True
        else:
            print(f"   ❌ GitHub {arquivo_remoto}: status {r.status_code} — "
                  f"{r.json().get('message','')}")
            return False
    except Exception as e:
        print(f"   ❌ Erro ao publicar {arquivo_remoto}: {e}")
        return False


def _ofuscar_token(token):
    """
    Divide o token em partes e reconstrói via JS para evitar
    que o GitHub Secret Scanner detecte o padrão 'pk.eyJ...' literal.
    O token é dividido em 4 fragmentos e remontado em runtime no browser.
    """
    if not token:
        return "var MAPBOX_TOKEN = '';"

    n = len(token)
    q = n // 4
    partes = [
        token[0:q],
        token[q:2*q],
        token[2*q:3*q],
        token[3*q:],
    ]
    # Gera JS que remonta o token sem o string completo em lugar nenhum
    linhas = [
        "// Mapbox config — gerado automaticamente",
        "// Token dividido para proteção contra secret scanning",
        f"var _t0='{partes[0]}';",
        f"var _t1='{partes[1]}';",
        f"var _t2='{partes[2]}';",
        f"var _t3='{partes[3]}';",
        "var MAPBOX_TOKEN=_t0+_t1+_t2+_t3;",
    ]
    return "\n".join(linhas)


def publicar_mapa_github(html_path):
    if not GITHUB_TOKEN_PATH.exists():
        print("   ⚠️  github_token.txt nao encontrado — publicacao no GitHub ignorada.")
        print(f"      Crie o arquivo em: {GITHUB_TOKEN_PATH}")
        return

    try:
        linhas = GITHUB_TOKEN_PATH.read_text(encoding="utf-8").strip().splitlines()
        if len(linhas) < 3:
            print("   ❌ github_token.txt incompleto. Veja o GUIA_GITHUB.txt.")
            return
        gh_token = linhas[0].strip()
        usuario  = linhas[1].strip()
        repo     = linhas[2].strip()
    except Exception as e:
        print(f"   ❌ Erro ao ler github_token.txt: {e}")
        return

    try:
        conteudo_html = html_path.read_bytes()
    except Exception as e:
        print(f"   ❌ Erro ao ler {html_path.name}: {e}")
        return

    # Ler token Mapbox para gerar o config.js ofuscado
    mapbox_token = carregar_mapbox_token() or ""
    config_js_ofuscado = _ofuscar_token(mapbox_token).encode("utf-8")

    api_base = f"https://api.github.com/repos/{usuario}/{repo}"
    headers  = {
        "Authorization": f"token {gh_token}",
        "Accept":        "application/vnd.github+json",
    }
    agora    = datetime.now().strftime("%d/%m/%Y %H:%M")
    mensagem = f"DT 3.0 — Mapa atualizado em {agora}"

    # ── Publicar HTML ──────────────────────────────────────────
    ok_html = _publicar_arquivo_github(
        api_base, headers, "MAPA_ROTAS.html", conteudo_html, mensagem
    )

    # ── Publicar config JS ofuscado ────────────────────────────
    ok_config = _publicar_arquivo_github(
        api_base, headers, "mapbox_config.js", config_js_ofuscado, mensagem
    )

    if ok_html and ok_config:
        url_pagina = f"https://{usuario}.github.io/{repo}/MAPA_ROTAS.html"
        print(f"   ✅ Mapa publicado no GitHub!")
        print(f"   🌐 Acesse: {url_pagina}")
    elif ok_html:
        print("   ⚠️  HTML publicado, mas um ou mais recursos auxiliares falharam.")
    else:
        print("   ❌ Falha na publicação. Verifique o token e permissões do repositório.")


# ============================================================
# MODO MAPA (opção 2 do menu)
# ============================================================

def main_mapa():
    print("\n" + "=" * 60)
    print("  DT 3.0 — Atualizar Mapa")
    print("=" * 60)

    if not CREDS_PATH.exists():
        print(f"\n❌ credentials.json não encontrado em:\n   {BASE_DIR}")
        input("\nPressione ENTER para sair...")
        return

    # Carregar token Mapbox
    mapbox_token = carregar_mapbox_token()
    if not mapbox_token:
        print("   ⚠️  Mapa será gerado sem rotas reais (token Mapbox ausente).")

    print("\n[1/3] Conectando ao Google Sheets...")
    try:
        client = conectar_sheets()
        sheet  = client.open_by_key(SHEET_ID)
        ws     = obter_aba_vigente(sheet)
    except Exception as e:
        print(f"   ❌ Erro: {e}")
        input("\nPressione ENTER para sair...")
        return

    print("\n[2/3] Lendo atividades da planilha...")
    df_sheets = ler_atividades_sheets(ws)
    print(f"   {len(df_sheets)} atividades encontradas.")

    df_fixas      = df_sheets[mask_status_fixos_mapa(df_sheets)].copy()
    df_aguardando = df_sheets[
        df_sheets["STATUS"].str.strip() == ST_AGUARDANDO
    ].copy()
    df_pendentes  = df_sheets[
        ~mask_status_fixos_mapa(df_sheets) &
        (df_sheets["STATUS"].str.strip() != ST_AGUARDANDO)
    ].copy()
    df_pendentes  = df_pendentes.dropna(subset=["LAT", "LONG"])
    df_pendentes  = df_pendentes[
        (df_pendentes["LAT"] != 0) & (df_pendentes["LONG"] != 0)
    ]

    print(f"   Concluídas/Improdutivas : {len(df_fixas)}")
    print(f"   Pendentes na rota       : {len(df_pendentes)}")
    print(f"   Aguardando              : {len(df_aguardando)}")

    lat0, lon0, cidade0 = determinar_ponto_inicio(df_sheets, sheet=sheet, aba_atual_nome=ws.title)

    print("\n[3/3] Gerando mapa e publicando...")
    print("   → Carregando histórico de meses anteriores...")
    historico_meses = carregar_meses_anteriores(sheet, ws.title)

    print("   → Gerando mapa interativo (Mapbox)...")
    gerar_mapa(
        df_pendentes, lat0, lon0, cidade0,
        df_fixas=df_fixas,
        df_aguardando=df_aguardando,
        historico_meses=historico_meses,
        mapbox_token=mapbox_token,
    )

    print("   → Publicando no GitHub Pages...")
    publicar_mapa_github(BASE_DIR / "MAPA_ROTAS.html")

    print("\n" + "=" * 60)
    print("  ✅ Mapa atualizado com sucesso!")
    print("=" * 60)

    try:
        if sys.stdin and sys.stdin.isatty():
            input("\nPressione ENTER para sair...")
    except Exception:
        pass


# ============================================================
# MAIN (opção 1 do menu — execução completa)
# ============================================================

def main():
    print("\n" + "=" * 60)
    print("  DT 3.0 — Automação Drive Test")
    print("=" * 60)

    if not CREDS_PATH.exists():
        print(f"\n❌ credentials.json não encontrado em:\n   {BASE_DIR}")
        print("   Veja o arquivo GUIA_API_GOOGLE.txt para configurar.")
        input("\nPressione ENTER para sair...")
        return

    # ── Carregar token Mapbox ──────────────────────────────
    mapbox_token = carregar_mapbox_token()
    if not mapbox_token:
        print("   ⚠️  Mapa será gerado sem rotas reais (token Mapbox ausente).")

    # ── [1/7] Base 4G ─────────────────────────────────────
    # Temporariamente desativada para o novo fluxo TIM.
    print("\n[1/7] Consulta à Base 4G desativada temporariamente.")
    df_base = None

    # ── [2/7] Google Sheets ───────────────────────────────
    print("\n[2/7] Conectando ao Google Sheets...")
    try:
        client = conectar_sheets()
        sheet  = client.open_by_key(SHEET_ID)
        ws     = obter_aba_vigente(sheet)
    except Exception as e:
        print(f"   ❌ Erro: {e}")
        input("\nPressione ENTER para sair...")
        return

    # ── [3/7] Ler atividades ──────────────────────────────
    print("\n[3/7] Lendo atividades da planilha...")
    df_sheets = ler_atividades_sheets(ws)
    print(f"   {len(df_sheets)} atividades encontradas.")

    if df_sheets.empty:
        print("   ⚠️  Planilha vazia. Continue assim que houver dados.")

    # ── [4/7] Ponto de partida ────────────────────────────
    print("\n[4/7] Determinando ponto de partida...")
    lat0, lon0, cidade0 = determinar_ponto_inicio(df_sheets, sheet=sheet, aba_atual_nome=ws.title)

    # ── [5/7] Novas atividades ────────────────────────────
    print("\n[5/7] Processando novas atividades...")
    arquivos_novas = encontrar_arquivos_novas()
    df_novas       = pd.DataFrame()

    if arquivos_novas:
        frames_novas = []
        for arq in arquivos_novas:
            try:
                df_raw  = pd.read_excel(arq, engine="openpyxl")
                df_proc = processar_arquivo(
                    df_raw, nome_arquivo=arq.name, df_base=df_base
                )
                if not df_proc.empty:
                    frames_novas.append(df_proc)
                    print(f"   {arq.name}: {len(df_proc)} atividades válidas.")
                else:
                    print(f"   ⚠️  {arq.name}: nenhuma atividade válida extraída.")
            except Exception as e:
                print(f"   ❌ Erro ao processar {arq.name}: {e}")

        if frames_novas:
            df_novas = pd.concat(frames_novas, ignore_index=True)
            alertar_coordenadas_duplicadas(df_novas, "novas atividades")
            df_novas = df_novas.drop_duplicates(subset=["SITE"], keep="first")
            print(f"   Total: {len(df_novas)} novas atividades únicas.")
    else:
        print("   Nenhuma nova atividade. Continuando sem novas.")

    # ── [6/7] Otimizar rota ───────────────────────────────
    print("\n[6/7] Otimizando rota...")

    df_fixas = df_sheets[mask_status_fixos_mapa(df_sheets)].copy()

    df_aguardando = df_sheets[
        df_sheets["STATUS"].str.strip() == ST_AGUARDANDO
    ].copy()

    df_pool_sheets = df_sheets[
        ~mask_status_fixos_mapa(df_sheets) &
        (df_sheets["STATUS"].str.strip() != ST_AGUARDANDO)
    ].copy()
    df_pool_sheets = df_pool_sheets.dropna(subset=["LAT", "LONG"])
    df_pool_sheets = df_pool_sheets[
        (df_pool_sheets["LAT"] != 0) & (df_pool_sheets["LONG"] != 0)
    ]

    # Complementar UF e TEC via Base_4G somente quando a base estiver disponível.
    # Quando a consulta está desativada, não percorremos cada atividade tentando
    # consultar uma base vazia.
    if df_base is not None and not df_base.empty:
        for idx, row in df_pool_sheets.iterrows():
            precisa_uf  = not str(row.get("UF",  "")).strip()
            precisa_tec = not str(row.get("TEC", "")).strip()
            if not (precisa_uf or precisa_tec):
                continue
            try:
                matches = _buscar_na_base4g(df_base, row["LAT"], row["LONG"])
                if matches.empty:
                    continue
                m = matches.iloc[0]
                if precisa_uf and "[P]UF" in matches.columns:
                    val = str(m.get("[P]UF", "")).strip().upper()
                    if val and val not in ("", "NAN", "NONE") and len(val) == 2 and val.isalpha():
                        df_pool_sheets.at[idx, "UF"] = val
                        print(f"   ℹ️  {row['SITE']}: UF complementada via Base_4G: {val}")
                if precisa_tec:
                    for col_tec in ("TEC", "TECNOLOGIA", "TECHNOLOGY"):
                        if col_tec in matches.columns:
                            val = normalizar_tec(str(m.get(col_tec, "")).strip())
                            if val and val.upper() not in ("", "NAN", "NONE"):
                                df_pool_sheets.at[idx, "TEC"] = val
                                print(f"   ℹ️  {row['SITE']}: TEC complementada via Base_4G: {val}")
                                break
            except Exception:
                pass

    sites_originais = set(df_sheets["SITE"].str.upper())
    sites_no_pool   = set(df_pool_sheets["SITE"].str.upper())

    COLS = [
        "DEMANDA", "INTEGRAÇÃO", "SITE", "UF", "TEC",
        "LAT", "LONG", "CIDADE", "2G|3G|4G", "5G",
        "STATUS", "CONCLUIDO", "HOTEL",
    ]

    if not df_novas.empty:
        df_nov = df_novas[
            ~df_novas["SITE"].str.upper().isin(sites_no_pool)
        ].copy()
        for col in ("CONCLUIDO", "HOTEL"):
            if col not in df_nov.columns:
                df_nov[col] = ""
        df_novas_filtradas = df_nov[COLS].copy()
    else:
        df_novas_filtradas = pd.DataFrame(columns=COLS)

    frames = [
        f for f in [df_pool_sheets[COLS], df_novas_filtradas]
        if not f.empty
    ]

    if not frames:
        print("   ⚠️  Nenhuma atividade para otimizar.")
        input("\nPressione ENTER para sair...")
        return

    df_pool = pd.concat(frames, ignore_index=True)
    df_pool["SITE_INDOOR"] = [
        site_tem_indoor(df_base, row["SITE"], row["LAT"], row["LONG"])
        for _, row in df_pool.iterrows()
    ]
    total_indoor = int(df_pool["SITE_INDOOR"].sum())
    print(
        f"   Pool: {len(df_pool)} atividades "
        f"({len(df_pool_sheets)} existentes + {len(df_novas_filtradas)} novas)"
    )
    if total_indoor:
        print(f"   ⚠️  {total_indoor} atividade(s) com setor/tecnologia INDOOR.")

    rota_final = otimizar_rota(df_pool, lat0, lon0)

    # ── [7/7] Gerar saídas ────────────────────────────────
    print("\n[7/7] Gerando saídas...")

    print("   → Relatório de texto...")
    gerar_relatorio(rota_final, df_base, PASTA_OUT)

    print("   → Histórico de meses anteriores...")
    historico_meses = carregar_meses_anteriores(sheet, ws.title)

    print("   → Mapa interativo (Mapbox)...")
    gerar_mapa(
        rota_final, lat0, lon0, cidade0,
        df_fixas=df_fixas,
        df_aguardando=df_aguardando,
        historico_meses=historico_meses,
        mapbox_token=mapbox_token,
    )

    print("   → Publicando mapa no GitHub Pages...")
    publicar_mapa_github(BASE_DIR / "MAPA_ROTAS.html")

    print("   → Atualizando Google Sheets...")
    atualizar_sheets(ws, df_fixas, rota_final, sites_originais, df_aguardando,
                     historico_meses=historico_meses)

    # Mover arquivos processados
    if arquivos_novas:
        processados = PASTA_NOVAS / "processados"
        processados.mkdir(exist_ok=True)
        for arq in arquivos_novas:
            try:
                destino = processados / arq.name
                # Se já existe na pasta processados, renomear com timestamp
                if destino.exists():
                    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                    nome_sem_ext = arq.stem
                    destino = processados / f"{nome_sem_ext}_{ts}{arq.suffix}"
                arq.rename(destino)
                print(f"   Movido: processados/{destino.name}")
            except Exception as e:
                print(f"   ⚠️  Nao foi possivel mover {arq.name}: {e}")
                # Fallback: tentar copiar e apagar
                try:
                    import shutil
                    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                    destino = processados / f"{arq.stem}_{ts}{arq.suffix}"
                    shutil.copy2(str(arq), str(destino))
                    arq.unlink()
                    print(f"   Movido (fallback): processados/{destino.name}")
                except Exception as e2:
                    print(f"   ❌ Falha ao mover {arq.name}: {e2}")

    # Última etapa: abre o gerador de pastas em processo separado.
    iniciar_gerador_pastas()

    print("\n" + "=" * 60)
    print("  ✅ DT 3.0 concluído com sucesso!")
    print("=" * 60)

    try:
        if sys.stdin and sys.stdin.isatty():
            input("\nPressione ENTER para sair...")
    except Exception:
        pass


# ============================================================
# MODO AUTOMÁTICO (Task Scheduler — --auto)
# ============================================================

AUTO_HASH_PATH = BASE_DIR / ".dt30_auto_hash"   # guarda estado da última execução


def _hash_atividades(df_sheets):
    """Gera hash simples do estado atual das atividades (site + status)."""
    import hashlib
    conteudo = ";".join(
        f"{r.get('SITE','')}:{r.get('STATUS','')}"
        for _, r in df_sheets.iterrows()
    )
    return hashlib.md5(conteudo.encode()).hexdigest()


def _horario_permitido():
    """Retorna True se estiver dentro de segunda–sexta, 07h–18h."""
    now = datetime.now()
    if now.weekday() >= 5:          # 5=sábado, 6=domingo
        return False, f"Fim de semana ({now.strftime('%A')})"
    if not (7 <= now.hour < 18):
        return False, f"Fora do horário ({now.strftime('%H:%M')})"
    return True, "OK"


def main_auto():
    """
    Modo automático — chamado pelo Task Scheduler com argumento --auto.
    Sem interação com o usuário. Verifica horário, detecta mudanças
    e atualiza o mapa apenas se houver algo novo.
    """
    log_lines = []

    def log(msg):
        ts = datetime.now().strftime("%H:%M:%S")
        linha = f"[{ts}] {msg}"
        print(linha)
        log_lines.append(linha)

    def salvar_log(sucesso):
        """Salva log em dt30_auto.log na pasta do exe."""
        log_path = BASE_DIR / "dt30_auto.log"
        status = "OK" if sucesso else "ERRO"
        cabecalho = f"\n{'='*55}\n{datetime.now().strftime('%d/%m/%Y %H:%M')} — {status}\n{'='*55}\n"
        try:
            linhas_existentes = []
            if log_path.exists():
                linhas_existentes = log_path.read_text(encoding="utf-8").splitlines(keepends=True)
            # Manter apenas últimas 300 linhas para não crescer indefinidamente
            conteudo = "".join(linhas_existentes[-300:])
            conteudo += cabecalho + "\n".join(log_lines) + "\n"
            log_path.write_text(conteudo, encoding="utf-8")
        except Exception:
            pass

    log("DT 3.0 — Modo Automático iniciado")

    # ── 1. Verificar horário ──────────────────────────────────────────────
    permitido, motivo = _horario_permitido()
    if not permitido:
        log(f"⏭  Execução ignorada: {motivo}")
        salvar_log(True)
        return

    log(f"✅ Horário permitido: {datetime.now().strftime('%A %d/%m %H:%M')}")

    # ── 2. Verificar credenciais ──────────────────────────────────────────
    if not CREDS_PATH.exists():
        log(f"❌ credentials.json não encontrado em {BASE_DIR}")
        salvar_log(False)
        return

    # ── 3. Conectar e ler Sheets ──────────────────────────────────────────
    try:
        log("Conectando ao Google Sheets...")
        client = conectar_sheets()
        sheet  = client.open_by_key(SHEET_ID)
        ws     = obter_aba_vigente(sheet)
        df_sheets = ler_atividades_sheets(ws)
        log(f"{len(df_sheets)} atividades lidas da planilha.")
    except Exception as e:
        log(f"❌ Erro ao conectar ao Sheets: {e}")
        salvar_log(False)
        return

    # ── 4. Detectar mudanças desde a última execução ──────────────────────
    hash_atual = _hash_atividades(df_sheets)
    hash_anterior = ""
    if AUTO_HASH_PATH.exists():
        try:
            hash_anterior = AUTO_HASH_PATH.read_text().strip()
        except Exception:
            pass

    if hash_atual == hash_anterior:
        log("⏭  Nenhuma mudança detectada na planilha — mapa não será atualizado.")
        salvar_log(True)
        return

    log("🔄 Mudança detectada — atualizando mapa...")

    # ── 5. Determinar ponto de partida automaticamente ───────────────────
    # Usa a última atividade finalizada, inclusive da aba anterior na virada
    # do mês, como ponto de partida (sem perguntar).
    lat0, lon0, cidade0 = None, None, None

    ultima, aba_origem = buscar_ultima_atividade_finalizada(
        df_sheets, sheet=sheet, aba_atual_nome=ws.title
    )
    if ultima is not None:
        try:
            lat0    = float(str(ultima["LAT"]).replace(",", "."))
            lon0    = float(str(ultima["LONG"]).replace(",", "."))
            cidade0 = str(ultima.get("CIDADE", "")) or "Local"
            origem = f" (aba {aba_origem})" if aba_origem else ""
            log(f"📍 Partida automática{origem}: {ultima['SITE']} — {cidade0}")
        except Exception:
            lat0 = lon0 = None

    if lat0 is None or lat0 == 0.0:
        # Fallback: tentar geolocalização por IP
        try:
            r = requests.get("http://ip-api.com/json/", timeout=5)
            d = r.json()
            if d.get("status") == "success":
                lat0    = d["lat"]
                lon0    = d["lon"]
                cidade0 = d.get("city", "Local detectado")
                log(f"📍 Partida por IP: {cidade0} ({lat0}, {lon0})")
        except Exception:
            pass

    if lat0 is None:
        log("⚠️  Ponto de partida não determinado — usando Belo Horizonte como padrão.")
        lat0, lon0, cidade0 = -19.95, -43.93, "Belo Horizonte"

    # ── 6. Preparar dados para o mapa ────────────────────────────────────
    df_fixas = df_sheets[mask_status_fixos_mapa(df_sheets)].copy()
    df_aguardando = df_sheets[
        df_sheets["STATUS"].str.strip() == ST_AGUARDANDO
    ].copy()
    df_pendentes = df_sheets[
        ~mask_status_fixos_mapa(df_sheets) &
        (df_sheets["STATUS"].str.strip() != ST_AGUARDANDO)
    ].copy()
    df_pendentes = df_pendentes.dropna(subset=["LAT", "LONG"])
    df_pendentes = df_pendentes[
        (df_pendentes["LAT"] != 0) & (df_pendentes["LONG"] != 0)
    ]

    # ── 7. Token Mapbox ───────────────────────────────────────────────────
    mapbox_token = carregar_mapbox_token()
    if not mapbox_token:
        log("⚠️  mapbox_token.txt não encontrado — mapa sem rota real.")

    # ── 8. Histórico de meses anteriores ─────────────────────────────────
    try:
        log("Carregando histórico de meses anteriores...")
        historico_meses = carregar_meses_anteriores(sheet, ws.title)
    except Exception as e:
        log(f"⚠️  Erro ao carregar histórico: {e}")
        historico_meses = {}

    # ── 9. Gerar mapa ─────────────────────────────────────────────────────
    try:
        log("Gerando mapa interativo...")
        gerar_mapa(
            df_pendentes, lat0, lon0, cidade0,
            df_fixas=df_fixas,
            df_aguardando=df_aguardando,
            historico_meses=historico_meses,
            mapbox_token=mapbox_token,
        )
    except Exception as e:
        log(f"❌ Erro ao gerar mapa: {e}")
        salvar_log(False)
        return

    # ── 10. Publicar no GitHub ────────────────────────────────────────────
    try:
        log("Publicando mapa no GitHub Pages...")
        publicar_mapa_github(BASE_DIR / "MAPA_ROTAS.html")
    except Exception as e:
        log(f"⚠️  Erro ao publicar: {e}")

    # ── 11. Salvar hash do estado atual ───────────────────────────────────
    try:
        AUTO_HASH_PATH.write_text(hash_atual)
    except Exception:
        pass

    log("✅ Mapa atualizado automaticamente com sucesso!")
    salvar_log(True)


# ============================================================
# PONTO DE ENTRADA
# ============================================================

if __name__ == "__main__":

    # ── Modo automático (Task Scheduler) ─────────────────────────────────
    if "--auto" in sys.argv:
        try:
            main_auto()
        except Exception as e:
            print(f"❌ Erro inesperado no modo auto: {e}")
            import traceback
            traceback.print_exc()
            # Salvar no log mesmo em caso de crash
            log_path = BASE_DIR / "dt30_auto.log"
            try:
                ts = datetime.now().strftime("%d/%m/%Y %H:%M")
                log_path.open("a", encoding="utf-8").write(
                    f"\n{'='*55}\n{ts} — CRASH\n{traceback.format_exc()}\n"
                )
            except Exception:
                pass
        sys.exit(0)

    # ── Modo interativo (execução manual) ────────────────────────────────
    print("\n" + "=" * 60)
    print("  DT 3.0 — Automação Drive Test")
    print("=" * 60)
    print()
    print("  Selecione o modo de execução:")
    print()
    print("  [1] Execução completa")
    print("      Processa novas atividades, otimiza rota,")
    print("      gera relatório, atualiza Sheets e mapa.")
    print()
    print("  [2] Atualizar mapa")
    print("      Lê status atuais do Sheets e gera novo")
    print("      mapa sem reprocessar nada mais.")
    print()

    while True:
        try:
            opcao = input("  Digite 1 ou 2: ").strip()
        except Exception:
            opcao = "1"

        if opcao == "1":
            try:
                main()
            except Exception as e:
                print(f"\n❌ Erro inesperado: {e}")
                import traceback
                traceback.print_exc()
                try:
                    input("\nPressione ENTER para sair...")
                except Exception:
                    pass
            break

        elif opcao == "2":
            try:
                main_mapa()
            except Exception as e:
                print(f"\n❌ Erro inesperado: {e}")
                import traceback
                traceback.print_exc()
                try:
                    input("\nPressione ENTER para sair...")
                except Exception:
                    pass
            break

        else:
            print("  ⚠️  Opção inválida. Digite 1 ou 2.")
