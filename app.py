from flask import Flask, jsonify, send_from_directory, abort, request
from flask_cors import CORS
import pandas as pd
import os
import re
import glob
import csv
import math
import unicodedata
import subprocess
import sys
import time
import threading
import socket
import zipfile
import shutil
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta

import json
import urllib.request
import urllib.error
app = Flask(__name__)
CORS(app, resources={r"/*": {"origins": "*"}})

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
MPOP262_DIRS_REDE = [
    r"\\fs01\Dados\Qualidade\RELATORIOS_BI\262",
    r"R:\Qualidade\RELATORIOS_BI\262",
    r"Z:\Qualidade\RELATORIOS_BI\262",
]
MCMM110_DIRS_REDE = [
    r"\\fs01\Dados\Qualidade\RELATORIOS_BI\110",
    r"R:\Qualidade\RELATORIOS_BI\110",
    r"Z:\Qualidade\RELATORIOS_BI\110",
]
PADROES_NOME_MCMM110 = (
    r"^\d{4,6}MCMM110\.CSV$",
    r"^\d{4,6}_MCMM110\.CSV$",
    r"^\d{4,6}.*MCMM110.*\.CSV$",
)
MCMM110_ANO_INICIO = int(os.getenv("MCMM110_ANO_INICIO", "2020"))
MCMM110_ANO_FIM = int(os.getenv("MCMM110_ANO_FIM", "2030"))
PARADAS_REAIS_DIRS_REDE = [
    r"\\fs01\Dados\Qualidade\RELATORIOS_BI\110",
    r"R:\Qualidade\RELATORIOS_BI\110",
    r"Z:\Qualidade\RELATORIOS_BI\110",
]
PARADAS_REAIS_XLSM_POR_PRENSA = {
    "P1": "parada_p1.xlsm",
    "P2": "parada_p2.xlsm",
}
DADOS_GERAIS_ARQUIVOS = [
    r"\\fs01\Dados\Qualidade\RELATORIOS_BI\FERRAMENTAS\Planilha.xlsx",
    r"R:\Qualidade\RELATORIOS_BI\FERRAMENTAS\Planilha.xlsx",
    r"Z:\Qualidade\RELATORIOS_BI\FERRAMENTAS\Planilha.xlsx",
    os.path.join(BASE_DIR, "Planilha.xlsx"),
    os.path.join(BASE_DIR, "dados.csv"),
]

CAUSAS_PARADA_EXCLUIDAS = (
    "PML",
    "CHAPEU TESTE",
    "ASPERO",
    "DEFORMACAO",
    "EPP",
    "TESTE",
)

API_CACHE_TTL_SEG = 45
PRINCIPAL_DASH_HOST = 'prd041'
_api_cache = {}
_api_cache_lock = threading.Lock()
_automation_lock = threading.Lock()
_automation_status_lock = threading.Lock()
_automation_thread_lock = threading.Lock()
_automation_thread_started = False
AUTOMATION_ENABLED = str(os.getenv("DASH_AUTO_IMPORT_ENABLED", "1")).strip().lower() not in ("0", "false", "no", "off")
AUTOMATION_INTERVAL_SEG = max(int(float(os.getenv("DASH_AUTO_IMPORT_INTERVAL_SEG", "900") or 900)), 60)
AUTOMATION_SCRIPTS = (
    "importar_mcap180_diario.py",
    "importar_mcmm110_diario.py",
)
AUTOMATION_STATUS = {
    "enabled": AUTOMATION_ENABLED,
    "interval_seg": AUTOMATION_INTERVAL_SEG,
    "running": False,
    "boot_em": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
    "ultimo_inicio": "",
    "ultimo_fim": "",
    "ultimo_ok_em": "",
    "ultima_duracao_seg": 0.0,
    "ultima_origem": "",
    "ultima_falha": "",
    "ultima_execucao": [],
    "execucoes_total": 0,
    "execucoes_ok": 0,
    "falhas_consecutivas": 0,
    "proxima_execucao_em": "",
}


def snapshot_arquivo(caminho):
    if not caminho:
        return ("", 0, 0)
    try:
        st = os.stat(caminho)
        return (os.path.abspath(caminho), int(st.st_mtime_ns), int(st.st_size))
    except Exception:
        return (os.path.abspath(caminho), 0, 0)


def obter_cache_api(chave, deps, builder, ttl_seg=API_CACHE_TTL_SEG):
    agora = time.time()
    with _api_cache_lock:
        entrada = _api_cache.get(chave)
        if entrada and entrada.get("deps") == deps and entrada.get("expira_em", 0) >= agora:
            return entrada.get("valor")

    valor = builder()

    with _api_cache_lock:
        _api_cache[chave] = {
            "deps": deps,
            "valor": valor,
            "expira_em": time.time() + max(float(ttl_seg or 0), 1.0),
        }

    return valor


def normalizar_texto_comparacao(texto):
    s = str(texto or "").strip().upper()
    if not s:
        return ""
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"\s+", " ", s)
    return s


CAUSAS_PARADA_EXCLUIDAS_NORM = tuple(
    normalizar_texto_comparacao(c) for c in CAUSAS_PARADA_EXCLUIDAS
)


def causa_parada_deve_ser_excluida(causa):
    causa_norm = normalizar_texto_comparacao(causa)
    if not causa_norm:
        return False
    return any(padrao in causa_norm for padrao in CAUSAS_PARADA_EXCLUIDAS_NORM)


@app.after_request
def desabilitar_cache(resp):
    # Garante que o navegador sempre carregue a versÃ£o mais recente da pÃ¡gina e APIs.
    resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    resp.headers["Pragma"] = "no-cache"
    resp.headers["Expires"] = "0"
    return resp


def identificar_prensa_universal(texto):
    if not isinstance(texto, str):
        return "OUTRA"
    t = texto.upper()
    if "174" in t or "PRENSA 1" in t:
        return "P1"
    if "175" in t or "PRENSA 2" in t:
        return "P2"
    return "OUTRA"


@app.route("/")
def home():
    return send_from_directory(BASE_DIR, "controle ferramentaria.html")


@app.route("/favicon.ico")
def favicon():
    return "", 204


@app.route("/health")
def health():
    return jsonify({"status": "ok"}), 200


def descobrir_ip_local_rede():
    candidatos = []

    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        if ip:
            candidatos.append(ip)
    except Exception:
        pass
    finally:
        try:
            s.close()
        except Exception:
            pass

    try:
        host = socket.gethostname()
        for item in socket.getaddrinfo(host, None, family=socket.AF_INET):
            ip = item[4][0]
            if ip:
                candidatos.append(ip)
    except Exception:
        pass

    vistos = set()
    for ip in candidatos:
        if ip in vistos:
            continue
        vistos.add(ip)
        if ip.startswith("127."):
            continue
        return ip

    return ""


@app.route("/api/server_info")
def get_server_info():
    host_bruto = str(request.host or "").strip()
    host = host_bruto.split(":", 1)[0].strip()
    porta = "5000"
    if ":" in host_bruto:
        porta = host_bruto.split(":", 1)[1].strip() or "5000"

    scheme = str(request.scheme or "http").strip() or "http"
    hostname = socket.gethostname().split(".")[0]
    ip_rede = descobrir_ip_local_rede()

    urls = []

    def add_url(u):
        u = str(u or "").strip()
        if not u:
            return
        if not u.endswith("/"):
            u = u + "/"
        if u not in urls:
            urls.append(u)

    add_url(f"{scheme}://{host_bruto}")
    add_url(f"http://{PRINCIPAL_DASH_HOST}:{porta}")
    add_url(f"http://{hostname}:{porta}")
    if ip_rede:
        add_url(f"http://{ip_rede}:{porta}")

    return jsonify(
        {
            "request_origin": f"{scheme}://{host_bruto}/" if host_bruto else "",
            "hostname": hostname,
            "host": host,
            "port": porta,
            "ip_lan": ip_rede,
            "suggested_urls": urls,
        }
    )


@app.route("/img/<path:filename>")
def servir_imagem(filename):
    return send_from_directory(os.path.join(BASE_DIR, "img"), filename)


@app.route("/file/<path:relpath>")
def servir_arquivo(relpath):
    base_dir_real = os.path.abspath(BASE_DIR)
    caminho_real = os.path.abspath(os.path.join(BASE_DIR, relpath))
    if not caminho_real.startswith(base_dir_real):
        return abort(403)
    if not os.path.exists(caminho_real):
        return abort(404)
    pasta, arquivo = os.path.split(caminho_real)
    return send_from_directory(pasta, arquivo)


def carregar_dataframe_seguro(caminho, sep=";", header=0):
    if not caminho or not os.path.exists(caminho):
        return None
    try:
        return pd.read_csv(
            caminho,
            sep=sep,
            header=header,
            encoding="utf-8",
            on_bad_lines="skip",
            engine="python",
        )
    except Exception:
        try:
            return pd.read_csv(
                caminho,
                sep=sep,
                header=header,
                encoding="latin1",
                on_bad_lines="skip",
                engine="python",
            )
        except Exception:
            return None




def _xlsx_col_to_idx(col_letters):
    n = 0
    for ch in str(col_letters or "").upper():
        if "A" <= ch <= "Z":
            n = n * 26 + (ord(ch) - 64)
    return n - 1


def _excel_serial_to_br_date(valor):
    s = str(valor or "").strip().replace(",", ".")
    try:
        serial = float(s)
    except Exception:
        return valor

    if serial <= 0:
        return valor

    dt = datetime(1899, 12, 30) + timedelta(days=serial)
    if 1900 <= dt.year <= 2100:
        return dt.strftime("%d/%m/%Y")
    return valor


def carregar_excel_xml_fallback(caminho, sheet_name=0):
    if not caminho or not os.path.exists(caminho):
        return None

    ns_main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    ns_rel = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    rid_key = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

    try:
        with zipfile.ZipFile(caminho) as zf:
            shared_strings = []
            if "xl/sharedStrings.xml" in zf.namelist():
                root_ss = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                for si in root_ss.findall(f".//{ns_main}si"):
                    txt = "".join(t.text or "" for t in si.findall(f".//{ns_main}t"))
                    shared_strings.append(txt)

            root_wb = ET.fromstring(zf.read("xl/workbook.xml"))
            root_rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rel_map = {
                rel.attrib.get("Id"): rel.attrib.get("Target")
                for rel in root_rels.findall(f".//{ns_rel}Relationship")
            }

            sheets = root_wb.findall(f".//{ns_main}sheet")
            if not sheets:
                return None

            sel_sheet = None
            if isinstance(sheet_name, str):
                nome_ref = normalizar_texto_comparacao(sheet_name)
                for sh in sheets:
                    if normalizar_texto_comparacao(sh.attrib.get("name", "")) == nome_ref:
                        sel_sheet = sh
                        break
            else:
                idx = int(sheet_name) if isinstance(sheet_name, int) or str(sheet_name).isdigit() else 0
                if idx < 0:
                    idx = 0
                sel_sheet = sheets[min(idx, len(sheets) - 1)]

            if sel_sheet is None:
                sel_sheet = sheets[0]

            rid = sel_sheet.attrib.get(rid_key)
            target = rel_map.get(rid, "worksheets/sheet1.xml")
            target = str(target or "worksheets/sheet1.xml")
            if target.startswith("/"):
                target = target.lstrip("/")
            if not target.startswith("xl/"):
                target = f"xl/{target}"

            root_sheet = ET.fromstring(zf.read(target))
            parsed_rows = []

            for row in root_sheet.findall(f".//{ns_main}row"):
                cols = {}
                for cell in row.findall(f"{ns_main}c"):
                    ref = cell.attrib.get("r", "")
                    m = re.match(r"([A-Z]+)", ref)
                    if not m:
                        continue

                    idx_col = _xlsx_col_to_idx(m.group(1))
                    if idx_col < 0:
                        continue

                    ctype = cell.attrib.get("t", "")
                    val = ""

                    if ctype == "inlineStr":
                        n_t = cell.find(f".//{ns_main}t")
                        val = n_t.text if n_t is not None and n_t.text is not None else ""
                    else:
                        n_v = cell.find(f"{ns_main}v")
                        raw = n_v.text if n_v is not None and n_v.text is not None else ""
                        if ctype == "s":
                            try:
                                val = shared_strings[int(raw)]
                            except Exception:
                                val = raw
                        else:
                            val = raw

                    cols[idx_col] = val

                parsed_rows.append(cols)

            if not parsed_rows:
                return None

            header_row = parsed_rows[0] or {}
            if not header_row:
                return None

            max_col = max(header_row.keys())
            headers = [str(header_row.get(i, f"COL_{i+1}")).strip() for i in range(max_col + 1)]

            data = []
            for row_map in parsed_rows[1:]:
                if not row_map:
                    continue
                reg = {h: row_map.get(i, "") for i, h in enumerate(headers)}
                if any(str(v).strip() for v in reg.values()):
                    data.append(reg)

            if not data:
                return None

            for h in headers:
                if "DATA" in normalizar_texto_comparacao(h):
                    for reg in data:
                        reg[h] = _excel_serial_to_br_date(reg.get(h, ""))

            return pd.DataFrame(data)

    except Exception as e:
        print(f"Erro fallback XLSX XML ({caminho}): {e}")
        return None



def carregar_excel_seguro(caminho, sheet_name=0):
    if not caminho or not os.path.exists(caminho):
        return None
    try:
        return pd.read_excel(caminho, sheet_name=sheet_name)
    except Exception as e1:
        try:
            return pd.read_excel(caminho, sheet_name=sheet_name, engine="openpyxl")
        except Exception as e2:
            df_fb = carregar_excel_xml_fallback(caminho, sheet_name=sheet_name)
            if df_fb is not None:
                print(f"Aviso: usando fallback XML para {caminho} (openpyxl falhou: {e2})")
                return df_fb
            print(f"Erro ao ler Excel {caminho}: {e1} | {e2}")
            return None


def descobrir_arquivo_dados_gerais():

    for caminho in DADOS_GERAIS_ARQUIVOS:
        if os.path.exists(caminho):
            return caminho
    return None


def parse_num_flex(v):
    s = str(v or "").strip().replace(" ", "")
    if s == "" or s.upper() == "NAN":
        return 0.0

    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(".", "").replace(",", ".")

    try:
        n = float(s)
        if math.isnan(n) or math.isinf(n):
            return 0.0
        return n
    except Exception:
        return 0.0


def descobrir_arquivo_mpop262():
    candidatos = []

    for pasta_rede in MPOP262_DIRS_REDE:
        if not os.path.exists(pasta_rede):
            continue
        candidatos.extend(sorted(glob.glob(os.path.join(pasta_rede, "MPOP262*.csv")), reverse=True))
        candidatos.extend(sorted(glob.glob(os.path.join(pasta_rede, "MPOP262*.CSV")), reverse=True))

    candidatos.extend(
        [
            os.path.join(BASE_DIR, "MPOP262.csv"),
            os.path.join(BASE_DIR, "MPOP262.CSV"),
            r"C:\Users\Gustavo.Henrique\Documents\MPOP262.csv",
            r"C:\Users\Gustavo.Henrique\Documents\MPOP262.CSV",
        ]
    )

    for caminho in candidatos:
        if os.path.exists(caminho):
            return caminho
    return None


def descobrir_arquivo_paradas():
    candidatos = [
        os.path.join(BASE_DIR, "MCMM110_HISTORICO.CSV"),
        os.path.join(BASE_DIR, "MCMM110.CSV"),
    ]
    for caminho in candidatos:
        if os.path.exists(caminho):
            return caminho
    return None


def ler_linhas_texto(caminho):
    if not caminho or not os.path.exists(caminho):
        return []

    # Importante: nao usar errors="replace" nas primeiras tentativas,
    # para evitar mascarar problema de encoding e gerar caracteres "?".
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            with open(caminho, "r", encoding=enc, errors="strict") as f:
                return [l.rstrip("\r\n") for l in f]
        except Exception:
            continue

    # Fallback final, apenas para nao interromper o fluxo em arquivos danificados.
    try:
        with open(caminho, "r", encoding="latin1", errors="replace") as f:
            return [l.rstrip("\r\n") for l in f]
    except Exception:
        return []
def nome_arquivo_valido_mcmm110(nome):
    up = str(nome or "").upper()
    return any(re.match(p, up) for p in PADROES_NOME_MCMM110)


def extrair_mes_nome_mcmm110(caminho):
    nome = os.path.basename(caminho or "")
    m = re.match(r"^(\d{6})", nome)
    return m.group(1) if m else ""



def extrair_competencia_nome_mcmm110(nome):
    up = str(nome or "").upper().strip()
    m = re.match(r"^(\d{6})", up)
    if not m:
        return ""

    comp = m.group(1)
    ano = int(comp[:4])
    mes = int(comp[4:6])
    if ano < MCMM110_ANO_INICIO or ano > MCMM110_ANO_FIM:
        return ""
    if mes < 1 or mes > 12:
        return ""
    return comp


def extrair_ano_nome_mcmm110(nome):
    up = str(nome or "").upper().strip()
    m = re.match(r"^(\d{4})", up)
    if not m:
        return ""
    ano = int(m.group(1))
    if ano < MCMM110_ANO_INICIO or ano > MCMM110_ANO_FIM:
        return ""
    return m.group(1)

def extrair_mes_data_linha(linha):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", str(linha or ""))
    if not m:
        return ""
    _dd, mm, yyyy = m.groups()
    return f"{yyyy}{mm}"


def anotar_mes_linhas_mcmm110(linhas, mes_padrao=""):
    saida = []
    mes_atual = mes_padrao
    for ln in linhas:
        mes_linha = extrair_mes_data_linha(ln)
        if mes_linha:
            mes_atual = mes_linha
        saida.append({"mes": mes_atual or mes_padrao, "texto": ln})
    return saida



def _resolver_diretorio_mcmm110():
    for pasta in MCMM110_DIRS_REDE:
        try:
            if os.path.isdir(pasta):
                return pasta
        except Exception:
            continue
    return ""


def listar_arquivos_mcmm110_rede():
    pasta_mcmm110 = _resolver_diretorio_mcmm110()
    if not pasta_mcmm110:
        return []

    try:
        nomes = os.listdir(pasta_mcmm110)
    except Exception:
        return []

    mensais_por_comp = {}
    anuais = []

    for nome in nomes:
        if not nome_arquivo_valido_mcmm110(nome):
            continue

        caminho = os.path.join(pasta_mcmm110, nome)
        if not os.path.isfile(caminho):
            continue

        comp = extrair_competencia_nome_mcmm110(nome)
        if comp:
            atual = mensais_por_comp.get(comp)
            if not atual:
                mensais_por_comp[comp] = caminho
            else:
                try:
                    if os.path.getmtime(caminho) >= os.path.getmtime(atual):
                        mensais_por_comp[comp] = caminho
                except Exception:
                    mensais_por_comp[comp] = caminho
            continue

        ano = extrair_ano_nome_mcmm110(nome)
        if ano:
            anuais.append((ano, caminho))

    if mensais_por_comp:
        comps = sorted(mensais_por_comp.keys())
        anos_com_mensal = {c[:4] for c in comps}
        saida = [mensais_por_comp[c] for c in comps]

        # Fallback anual apenas para anos sem arquivos mensais.
        anuais_sem_mensal = [item for item in anuais if item[0] not in anos_com_mensal]
        anuais_sem_mensal.sort(key=lambda x: x[0])
        saida.extend([c for _a, c in anuais_sem_mensal])

        def chave_saida(caminho):
            nome = os.path.basename(caminho)
            m = re.match(r"^(\d{6}|\d{4})", nome)
            prefixo = m.group(1) if m else "000000"
            if len(prefixo) == 4:
                prefixo = f"{prefixo}01"
            return prefixo

        saida.sort(key=chave_saida)
        return saida

    # Fallback completo (legado): se nao houver nenhum mensal valido.
    arquivos = [c for _a, c in sorted(anuais, key=lambda x: x[0])]
    if arquivos:
        return arquivos

    # Ultimo fallback: qualquer nome valido, mantendo ordenacao por nome/mtime.
    restantes = []
    for nome in nomes:
        if not nome_arquivo_valido_mcmm110(nome):
            continue
        caminho = os.path.join(pasta_mcmm110, nome)
        if os.path.isfile(caminho):
            restantes.append(caminho)

    def chave_ord(caminho):
        nome = os.path.basename(caminho)
        m = re.match(r"^(\d{6}|\d{4})", nome)
        prefixo = m.group(1) if m else "000000"
        if len(prefixo) == 4:
            prefixo = f"{prefixo}01"
        return (prefixo, os.path.getmtime(caminho))

    restantes.sort(key=chave_ord)
    return restantes
def carregar_linhas_paradas(arquivos=None):
    if arquivos is None:
        arquivos = listar_arquivos_mcmm110_rede()
    if not arquivos:
        return []

    linhas = []
    for caminho in arquivos:
        linhas.extend(ler_linhas_texto(caminho))
    return linhas


def descobrir_arquivo_mcap180():
    candidatos = [
        os.path.join(BASE_DIR, "MCAP180_Historico.CSV"),
        os.path.join(BASE_DIR, "MCAP180_Historico.csv"),
    ]
    return next((c for c in candidatos if os.path.exists(c)), "")


def dependencias_paradas():
    arquivos = listar_arquivos_mcmm110_rede()
    deps = tuple(snapshot_arquivo(caminho) for caminho in arquivos)
    return arquivos, deps


def _normalizar_mes_ano_paradas_reais(valor):
    s = str(valor or "").strip()
    if not s:
        return ""

    m = re.match(r"^(\d{4})-(\d{2})$", s)
    if m:
        return f"{m.group(1)}-{m.group(2)}"

    m = re.match(r"^(\d{2})/(\d{4})$", s)
    if m:
        return f"{m.group(2)}-{m.group(1)}"

    m = re.match(r"^(\d{2})/(\d{2})/(\d{4})$", s)
    if m:
        return f"{m.group(3)}-{m.group(2)}"

    try:
        dt = pd.to_datetime(s, dayfirst=True, errors="coerce")
        if pd.notna(dt):
            return dt.strftime("%Y-%m")
    except Exception:
        pass

    return ""


def _normalizar_percentual_paradas_reais(valor):
    n = parse_num_flex(valor)
    if abs(n) <= 1.5:
        n *= 100.0
    return n



def descobrir_arquivo_paradas_reais_xlsm(prensa):
    prensa = str(prensa or "").strip().upper()
    nome_arq = PARADAS_REAIS_XLSM_POR_PRENSA.get(prensa)
    if not nome_arq:
        return ""

    for pasta in PARADAS_REAIS_DIRS_REDE:
        caminho = os.path.join(pasta, nome_arq)
        if os.path.exists(caminho):
            return caminho

    return ""
def carregar_paradas_reais_prensa(prensa):
    prensa = str(prensa or "").strip().upper()
    caminho = descobrir_arquivo_paradas_reais_xlsm(prensa)
    if not caminho:
        return {}

    df = carregar_excel_seguro(caminho, sheet_name=0)
    if df is None or df.empty:
        return {}

    colunas = list(df.columns)
    if not colunas:
        return {}

    def achar_coluna(predicado):
        for c in colunas:
            if predicado(normalizar_texto_comparacao(c)):
                return c
        return None

    col_mes = achar_coluna(lambda n: n in ("ANO", "MES", "MES ANO") or n.startswith("ANO "))
    if col_mes is None:
        col_mes = colunas[0]

    col_qtd = achar_coluna(lambda n: "PARADAS DEVIDO FERRAMENTA" in n)
    if col_qtd is None:
        col_qtd = achar_coluna(lambda n: "QUANTIDADE DE PARADAS" in n)

    col_percentual = achar_coluna(lambda n: "PORCENTAGEM" in n and "FERRAMENTA" in n)
    if col_percentual is None:
        col_percentual = achar_coluna(lambda n: "PERCENTUAL" in n and "FERRAMENTA" in n)

    col_meta = achar_coluna(lambda n: "META" in n)
    col_trocas = achar_coluna(lambda n: "QUANTIDADE" in n and "TROCA" in n)
    if col_trocas is None:
        col_trocas = achar_coluna(lambda n: "QTD" in n and "TROCA" in n)
    if col_trocas is None:
        col_trocas = achar_coluna(lambda n: "TROCA" in n and "PORCENT" not in n and "PERCENT" not in n and "META" not in n)



    saida = {}
    for _, row in df.iterrows():
        mes = _normalizar_mes_ano_paradas_reais(row.get(col_mes, ""))
        if not mes:
            continue

        qtd = int(round(parse_num_flex(row.get(col_qtd, 0)))) if col_qtd else 0
        percentual = _normalizar_percentual_paradas_reais(row.get(col_percentual, 0)) if col_percentual else 0.0
        meta = _normalizar_percentual_paradas_reais(row.get(col_meta, 0)) if col_meta else 0.0
        trocas = int(round(parse_num_flex(row.get(col_trocas, 0)))) if col_trocas else 0

        saida[mes] = {
            "qtd": max(qtd, 0),
            "percentual": round(percentual, 4),
            "meta": round(meta, 4),
            "trocas": max(trocas, 0),
        }

    return saida


def dependencias_paradas_reais():
    deps = []
    for prensa in PARADAS_REAIS_XLSM_POR_PRENSA.keys():
        caminho = descobrir_arquivo_paradas_reais_xlsm(prensa)
        if caminho:
            deps.append(snapshot_arquivo(caminho))
        else:
            deps.append((prensa, 0, 0))
    return tuple(deps)


def obter_paradas_reais_cache():
    deps = dependencias_paradas_reais()
    return obter_cache_api(
        "paradas_reais_xlsm",
        deps,
        lambda: {pr: carregar_paradas_reais_prensa(pr) for pr in PARADAS_REAIS_XLSM_POR_PRENSA.keys()},
    )


@app.route("/api/paradas_reais")
def get_paradas_reais():
    prensa = str(request.args.get("prensa") or "").strip().upper()
    dados = obter_paradas_reais_cache()

    if prensa in PARADAS_REAIS_XLSM_POR_PRENSA:
        return jsonify(dados.get(prensa, {}))

    return jsonify(dados)

@app.route("/api/carteira")
def get_carteira():
    caminho = descobrir_arquivo_mpop262()
    if not caminho:
        return jsonify([])

    registros = []
    try:
        with open(caminho, "r", encoding="latin1", errors="ignore") as f:
            for linha in f:
                if not re.match(r"^\s*\d{1,3}\.\d{3},", linha):
                    continue

                campos = next(csv.reader([linha], delimiter=","))
                if len(campos) < 15:
                    continue

                op = campos[0].strip()
                situacao = campos[1].strip()
                produto = campos[2].strip()
                recurso_texto = campos[6].strip()
                data_ini = campos[7].strip()
                ref_pedido_cliente = campos[8].strip() if len(campos) > 8 else ""
                qtd_rest = campos[14].strip()

                if not produto:
                    continue

                registros.append(
                    {
                        "O.P.": op,
                        "Produto": produto,
                        "Qtd. Rest.": qtd_rest,
                        "Data Ini. Extr.": data_ini,
                        "Ref. Pedido/Cliente": ref_pedido_cliente,
                        "SituaÃ§Ã£o da O.P.": situacao,
                        "C.Recurso": identificar_prensa_universal(f"{recurso_texto} {linha}"),
                    }
                )
    except Exception as e:
        print(f"Erro Carteira: {e}")
        return jsonify([])

    return jsonify(registros)



def carregar_dados_gerais():
    df = None

    for caminho in DADOS_GERAIS_ARQUIVOS:
        if not os.path.exists(caminho):
            continue

        if str(caminho).lower().endswith((".xlsx", ".xlsm", ".xls")):
            cand = carregar_excel_seguro(caminho)
        else:
            cand = carregar_dataframe_seguro(caminho, sep=";")

        if cand is not None:
            df = cand
            break

    if df is None:
        return []

    try:
        df.columns = df.columns.str.strip()
    except Exception:
        pass

    return df.fillna("").to_dict(orient="records")


@app.route("/api/dados_gerais")
def get_dados():
    return jsonify(carregar_dados_gerais())
def montar_producao_mcap180(caminho):
    df = carregar_dataframe_seguro(caminho, sep=";")
    if df is None or df.empty:
        return []

    df.columns = [str(c).strip().upper() for c in df.columns]

    for c in [
        "ITEM",
        "OP",
        "PRODUTO",
        "RECURSO",
        "DATA",
        "RM_META",
        "RM_REAL",
        "PROD_META",
        "PROD_REAL",
        "PROD_SERRA",
        "CONSUMO",
        "TEMPO_REAL",
        "TEMPO_TEORICO",
        "RM_DIF_PP",
    ]:
        if c not in df.columns:
            df[c] = ""

    registros = []
    for row in df.fillna("").to_dict(orient="records"):
        item = str(row.get("ITEM", "")).strip()
        if not item:
            continue

        recurso = str(row.get("RECURSO", "")).strip()
        registros.append(
            {
                "ITEM": item,
                "OP": str(row.get("OP", "")).strip(),
                "PRODUTO": str(row.get("PRODUTO", "")).strip(),
                "RECURSO": recurso,
                "DATA": str(row.get("DATA", "")).strip(),
                "RM_META": str(row.get("RM_META", "")).strip(),
                "RM_REAL": str(row.get("RM_REAL", "")).strip(),
                "PROD_META": str(row.get("PROD_META", "")).strip(),
                "PROD_REAL": str(row.get("PROD_REAL", "")).strip(),
                "PROD_SERRA": str(row.get("PROD_SERRA", "")).strip(),
                "CONSUMO": str(row.get("CONSUMO", "")).strip(),
                "TEMPO_REAL": str(row.get("TEMPO_REAL", "")).strip(),
                "TEMPO_TEORICO": str(row.get("TEMPO_TEORICO", "")).strip(),
                "RM_DIF_PP": str(row.get("RM_DIF_PP", "")).strip(),
                "PRENSA": identificar_prensa_universal(recurso),
                "RM_META_N": parse_num_flex(row.get("RM_META", "")),
                "RM_REAL_N": parse_num_flex(row.get("RM_REAL", "")),
                "PROD_META_N": parse_num_flex(row.get("PROD_META", "")),
                "PROD_REAL_N": parse_num_flex(row.get("PROD_REAL", "")),
                "PROD_SERRA_N": parse_num_flex(row.get("PROD_SERRA", "")),
                "CONSUMO_N": parse_num_flex(row.get("CONSUMO", "")),
                "TEMPO_REAL_N": parse_num_flex(row.get("TEMPO_REAL", "")),
                "TEMPO_TEORICO_N": parse_num_flex(row.get("TEMPO_TEORICO", "")),
                "RM_DIF_PP_N": parse_num_flex(row.get("RM_DIF_PP", "")),
            }
        )

    return registros


def obter_producao_mcap180_cache():
    caminho = descobrir_arquivo_mcap180()
    if not caminho:
        return []

    deps = (snapshot_arquivo(caminho),)
    return obter_cache_api(
        "producao_mcap180",
        deps,
        lambda: montar_producao_mcap180(caminho),
    )


@app.route("/api/producao_mcap180")
def get_producao_mcap180():
    return jsonify(obter_producao_mcap180_cache())


def carregar_indices_paradas(eventos=None):
    if eventos is None:
        eventos = obter_paradas_detalhes_cache()
    if not eventos:
        return {}, {}

    por_dia_eventos = {}
    por_mes_eventos = {}

    for ev in eventos:
        acessorio = str(ev.get("Acessorio", "")).strip().upper()
        data_ref = str(ev.get("Data", "")).strip()
        prensa = str(ev.get("Prensa", "")).strip() or "OUTRA"
        if not acessorio or not data_ref:
            continue

        evento_id = str(ev.get("EventoID", "")).strip() or f"{acessorio}|{data_ref}"

        chave_dia = (acessorio, data_ref, prensa)
        if chave_dia not in por_dia_eventos:
            por_dia_eventos[chave_dia] = set()
        por_dia_eventos[chave_dia].add(evento_id)

        p = data_ref.split("/")
        if len(p) == 3:
            yyyymm = f"{p[2]}{p[1]}"
            chave_mes = (acessorio, yyyymm, prensa)
            if chave_mes not in por_mes_eventos:
                por_mes_eventos[chave_mes] = set()
            por_mes_eventos[chave_mes].add(evento_id)

    por_dia = {k: len(v) for k, v in por_dia_eventos.items()}
    por_mes = {k: len(v) for k, v in por_mes_eventos.items()}
    return por_dia, por_mes


def montar_analise_producao(base, idx_dia, idx_mes):
    saida = []

    for r in base:
        item = str(r.get("ITEM", "")).strip().upper()
        if not item:
            continue

        data = str(r.get("DATA", "")).strip()
        op = str(r.get("OP", "")).strip()
        produto = str(r.get("PRODUTO", "")).strip()
        prensa = str(r.get("PRENSA", "")).strip() or "OUTRA"
        produto_base = produto[:7].upper() if produto else ""

        if re.fullmatch(r"F\d+", item):
            base_ferr = produto_base or item
            sequencia = item
            item_full = f"{base_ferr}-{sequencia}" if base_ferr else sequencia
        elif "-" in item:
            partes = item.split("-", 1)
            base_ferr = partes[0][:7]
            sequencia = partes[1]
            item_full = item
        else:
            base_ferr = item[:7]
            sequencia = item[7:] if len(item) > 7 else "F00"
            item_full = item

        rm_meta = float(r.get("RM_META_N", 0) or 0)
        rm_real = float(r.get("RM_REAL_N", 0) or 0)
        prod_meta = float(r.get("PROD_META_N", 0) or 0)
        prod_real = float(r.get("PROD_REAL_N", 0) or 0)

        var_rm = ((rm_real / rm_meta) - 1.0) * 100.0 if rm_meta > 0 else 0.0
        var_prod = ((prod_real / prod_meta) - 1.0) * 100.0 if prod_meta > 0 else 0.0

        ferramenta_seq = f"{base_ferr}-{sequencia}".strip("-")
        chave_dia = (ferramenta_seq, data, prensa)
        paradas_dia = idx_dia.get(chave_dia, 0)
        p = data.split("/")
        yyyymm = f"{p[2]}{p[1]}" if len(p) == 3 else ""
        recorrencia_mes = idx_mes.get((ferramenta_seq, yyyymm, prensa), 0) if yyyymm else 0

        score = (max(0.0, -var_prod) * 0.7) + (max(0.0, var_rm) * 0.6) + (paradas_dia * 2.5) + (recorrencia_mes * 0.8)

        if var_prod <= -5 and paradas_dia > 0:
            recomendacao = "Atuar em causa de parada e setup"
        elif var_rm >= 5:
            recomendacao = "Revisar rendimento metalico"
        elif var_prod <= -5:
            recomendacao = "Revisar produtividade real"
        else:
            recomendacao = "Monitorar"

        saida.append(
            {
                "ITEM": item,
                "ITEM_FULL": item_full,
                "FERRAMENTA_BASE": base_ferr,
                "SEQUENCIA": sequencia,
                "FERRAMENTA_SEQ": ferramenta_seq,
                "OP": op,
                "PRODUTO": produto,
                "DATA": data,
                "PRENSA": prensa,
                "RM_META": rm_meta,
                "RM_REAL": rm_real,
                "PROD_META": prod_meta,
                "PROD_REAL": prod_real,
                "PROD_SERRA": float(r.get("PROD_SERRA_N", 0) or 0),
                "CONSUMO": float(r.get("CONSUMO_N", 0) or 0),
                "TEMPO_REAL": float(r.get("TEMPO_REAL_N", 0) or 0),
                "TEMPO_TEORICO": float(r.get("TEMPO_TEORICO_N", 0) or 0),
                "RM_DIF_PP": float(r.get("RM_DIF_PP_N", 0) or 0),
                "VAR_RM_%": round(var_rm, 2),
                "VAR_PROD_%": round(var_prod, 2),
                "PARADAS_DIA": int(paradas_dia),
                "RECORRENCIA_MES": int(recorrencia_mes),
                "SCORE": round(score, 2),
                "RECOMENDACAO": recomendacao,
            }
        )

    return saida


def obter_analise_producao_cache():
    caminho = descobrir_arquivo_mcap180()
    if not caminho:
        return []

    _arquivos_paradas, deps_paradas = dependencias_paradas()
    deps = (snapshot_arquivo(caminho), deps_paradas)

    return obter_cache_api(
        "analise_producao",
        deps,
        lambda: montar_analise_producao(
            obter_producao_mcap180_cache(),
            *carregar_indices_paradas(eventos=obter_paradas_detalhes_cache()),
        ),
    )


@app.route("/api/analise_producao")
def get_analise_producao():
    return jsonify(obter_analise_producao_cache())


@app.route("/api/meta")
def get_meta():
    dados_gerais = descobrir_arquivo_dados_gerais()
    candidatos = [
        os.path.join(BASE_DIR, "MCAP180_Historico.CSV"),
    ]
    if dados_gerais:
        candidatos.append(dados_gerais)
    caminho = next((c for c in candidatos if os.path.exists(c)), "")
    if not caminho:
        return jsonify({"last_update": ""})

    ts = os.path.getmtime(caminho)
    dt = pd.to_datetime(ts, unit="s").isoformat()
    return jsonify({"last_update": dt})


@app.route("/api/paradas")
def get_paradas():
    detalhes = obter_paradas_detalhes_cache()
    if not detalhes:
        return jsonify([])

    dados = [
        {
            "Acessorio": d.get("Acessorio", ""),
            "Data": d.get("Data", ""),
            "Hora": d.get("Hora", ""),
            "EventoID": d.get("EventoID", ""),
            "Motivo da Parada": d.get("Motivo da Parada", ""),
            "Prensa": d.get("Prensa", "OUTRA"),
            "Qtd Tarugos Programados": d.get("Qtd Tarugos Programados", 0),
            "Qtd Tarugos Produzidos": d.get("Qtd Tarugos Produzidos", 0),
            "Qtd Tarugos Outras OPs": d.get("Qtd Tarugos Outras OPs", 0),
            "Qtd Tarugos": d.get("Qtd Tarugos", 0),
            "Comprimento Tarugo": d.get("Comprimento Tarugo", 0),
        }
        for d in detalhes
    ]

    return jsonify(dados)


def extrair_paradas_detalhadas(linhas):
    dados_main = []
    dados_hist = []
    acessorio_atual = ""
    data_atual = ""
    hora_atual = ""
    prensa_atual = ""
    tarugos_programados_atual = 0.0
    tarugos_produzidos_atual = 0.0
    tarugos_outras_ops_atual = 0.0
    comprimento_tarugo_atual = 0.0
    evento_seq = 0
    evento_id_atual = ""

    for linha in linhas:
        texto = linha.upper()

        prensa_detectada = identificar_prensa_universal(texto)
        if prensa_detectada != "OUTRA":
            prensa_atual = prensa_detectada

        if linha.lstrip().upper().startswith("ACESS"):
            partes = linha.split(",")
            if len(partes) > 1:
                acessorio_atual = partes[1].strip()
            data_atual = ""
            hora_atual = ""
            tarugos_programados_atual = 0.0
            tarugos_produzidos_atual = 0.0
            tarugos_outras_ops_atual = 0.0
            comprimento_tarugo_atual = 0.0
            evento_id_atual = ""

        m_data = re.search(r"DATA:,([^,]+)", linha, flags=re.IGNORECASE)
        if m_data:
            data_atual = m_data.group(1).strip()
            m_hora_data = re.search(r"HORA:,([^,]+)", linha, flags=re.IGNORECASE)
            hora_atual = m_hora_data.group(1).strip() if m_hora_data else ""
            evento_seq += 1
            evento_id_atual = f"{acessorio_atual}|{data_atual}|{hora_atual}|{evento_seq}"

        m_hora = re.search(r"HORA:,([^,]+)", linha, flags=re.IGNORECASE)
        if m_hora:
            hora_atual = m_hora.group(1).strip()
            if acessorio_atual and data_atual and not evento_id_atual:
                evento_seq += 1
                evento_id_atual = f"{acessorio_atual}|{data_atual}|{hora_atual}|{evento_seq}"

        m_tar_prog = re.search(
            r"QTD\.?\s*TARUGOS\s*PROGRAMADOS:\s*,\s*([^,]+)",
            linha,
            flags=re.IGNORECASE,
        )
        if m_tar_prog:
            tarugos_programados_atual = parse_num_flex(m_tar_prog.group(1))

        m_tar_prod = re.search(
            r"QTD\.?\s*TARUGOS\s*PRODUZIDOS:\s*,\s*([^,]+)",
            linha,
            flags=re.IGNORECASE,
        )
        if m_tar_prod:
            tarugos_produzidos_atual = parse_num_flex(m_tar_prod.group(1))

        m_tar_outras = re.search(
            r"QTD?\.?\s*TRG\.?\s*PRODUZ\.?\s*OUTRAS\s*OPS:\s*,\s*([^,]+)",
            linha,
            flags=re.IGNORECASE,
        )
        if m_tar_outras:
            tarugos_outras_ops_atual = parse_num_flex(m_tar_outras.group(1))

        m_comp = re.search(
            r"COMPRIMENTO\s*TARUGO:\s*,\s*([^,]+)",
            linha,
            flags=re.IGNORECASE,
        )
        if m_comp:
            comprimento_tarugo_atual = parse_num_flex(m_comp.group(1))

        qtd_tarugos_total = tarugos_produzidos_atual + tarugos_outras_ops_atual
        if qtd_tarugos_total > 0:
            qtd_tarugos = qtd_tarugos_total
        elif tarugos_produzidos_atual > 0:
            qtd_tarugos = tarugos_produzidos_atual
        else:
            qtd_tarugos = tarugos_programados_atual

        m_hist = re.search(
            r"^\s*(\d{2}/\d{2}/\d{4})\s*,\s*\d+\s*,\s*(?:\d+\s*-\s*)?([^,]+)",
            linha,
        )
        if m_hist and acessorio_atual:
            data_hist = m_hist.group(1).strip()
            motivo_hist = m_hist.group(2).strip().upper()
            if causa_parada_deve_ser_excluida(motivo_hist):
                continue
            dados_hist.append(
                {
                    "Acessorio": acessorio_atual,
                    "Data": data_hist,
                    "Hora": "",
                    "EventoID": f"{acessorio_atual}|{data_hist}|HIST|{len(dados_hist) + 1}",
                    "Motivo da Parada": motivo_hist,
                    "Prensa": prensa_atual,
                    "Qtd Tarugos Programados": tarugos_programados_atual,
                    "Qtd Tarugos Produzidos": tarugos_produzidos_atual,
                    "Qtd Tarugos Outras OPs": tarugos_outras_ops_atual,
                    "Qtd Tarugos": qtd_tarugos,
                    "Comprimento Tarugo": comprimento_tarugo_atual,
                }
            )
            continue

        m_main = re.search(r"^\s*\d+\s*,,\s*\d+\s*,\s*([^,]+?)\s*(?:,|$)", linha)
        if m_main and acessorio_atual and data_atual:
            motivo_main = m_main.group(1).strip().upper()
            if causa_parada_deve_ser_excluida(motivo_main):
                continue
            dados_main.append(
                {
                    "Acessorio": acessorio_atual,
                    "Data": data_atual,
                    "Hora": hora_atual,
                    "EventoID": evento_id_atual
                    or f"{acessorio_atual}|{data_atual}|{hora_atual}|{len(dados_main) + 1}",
                    "Motivo da Parada": motivo_main,
                    "Prensa": prensa_atual,
                    "Qtd Tarugos Programados": tarugos_programados_atual,
                    "Qtd Tarugos Produzidos": tarugos_produzidos_atual,
                    "Qtd Tarugos Outras OPs": tarugos_outras_ops_atual,
                    "Qtd Tarugos": qtd_tarugos,
                    "Comprimento Tarugo": comprimento_tarugo_atual,
                }
            )

    if not dados_main:
        return dados_hist

    main_keys = {
        (
            str(d.get("Acessorio", "")).strip().upper(),
            str(d.get("Data", "")).strip(),
            str(d.get("Motivo da Parada", "")).strip().upper(),
        )
        for d in dados_main
    }

    dados_hist_complemento = []
    chaves_incluidas = set(main_keys)
    for d in dados_hist:
        key = (
            str(d.get("Acessorio", "")).strip().upper(),
            str(d.get("Data", "")).strip(),
            str(d.get("Motivo da Parada", "")).strip().upper(),
        )
        if key in chaves_incluidas:
            continue
        chaves_incluidas.add(key)
        dados_hist_complemento.append(d)

    return dados_main + dados_hist_complemento


def obter_paradas_detalhes_cache():
    arquivos, deps = dependencias_paradas()
    if not arquivos:
        return []

    return obter_cache_api(
        "paradas_detalhes",
        deps,
        lambda: extrair_paradas_detalhadas(carregar_linhas_paradas(arquivos)),
    )


@app.route("/api/paradas_detalhes")
def get_paradas_detalhes():
    return jsonify(obter_paradas_detalhes_cache())




def executar_script_importacao(nome_script, timeout_seg=600):
    caminho = os.path.join(BASE_DIR, nome_script)
    if not os.path.exists(caminho):
        return {
            "script": nome_script,
            "ok": False,
            "code": -1,
            "erro": "script nao encontrado",
        }

    try:
        proc = subprocess.run(
            [sys.executable, caminho],
            cwd=BASE_DIR,
            capture_output=True,
            text=True,
            timeout=timeout_seg,
            errors="replace",
        )
        saida = (proc.stdout or "").strip()
        erro = (proc.stderr or "").strip()
        return {
            "script": nome_script,
            "ok": proc.returncode == 0,
            "code": proc.returncode,
            "saida": saida[-2000:],
            "erro": erro[-2000:],
        }
    except subprocess.TimeoutExpired:
        return {
            "script": nome_script,
            "ok": False,
            "code": -2,
            "erro": "timeout na execucao",
        }
    except Exception as e:
        return {
            "script": nome_script,
            "ok": False,
            "code": -3,
            "erro": str(e),
        }



def _agora_txt():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _set_automation_status(**kwargs):
    with _automation_status_lock:
        AUTOMATION_STATUS.update(kwargs)


def _limpar_cache_api():
    with _api_cache_lock:
        _api_cache.clear()


def _snapshot_fontes_automacao():
    src = {
        "dados_gerais": descobrir_arquivo_dados_gerais(),
        "mpop262": descobrir_arquivo_mpop262(),
        "mcap180_historico": descobrir_arquivo_mcap180(),
        "paradas_hist": descobrir_arquivo_paradas(),
        "paradas_reais_p1": descobrir_arquivo_paradas_reais_xlsm("P1"),
        "paradas_reais_p2": descobrir_arquivo_paradas_reais_xlsm("P2"),
    }
    files = {}
    for k, caminho in src.items():
        abs_path, mtime_ns, size = snapshot_arquivo(caminho)
        files[k] = {
            "path": abs_path,
            "mtime_ns": mtime_ns,
            "size": size,
            "exists": bool(caminho and os.path.exists(caminho)),
        }
    return files


def executar_atualizacao_automatica(origem="manual"):
    inicio = time.time()

    # Evita execucao concorrente de importacao.
    if not _automation_lock.acquire(blocking=False):
        with _automation_status_lock:
            return {
                "ok": False,
                "em_execucao": True,
                "mensagem": "atualizacao ja em andamento",
                "status": dict(AUTOMATION_STATUS),
            }

    try:
        _set_automation_status(
            running=True,
            ultima_origem=str(origem or "manual"),
            ultimo_inicio=_agora_txt(),
            ultima_falha="",
        )

        resultados = [executar_script_importacao(s) for s in AUTOMATION_SCRIPTS]
        ok = all(r.get("ok") for r in resultados)

        if ok:
            _limpar_cache_api()

        duracao = round(max(time.time() - inicio, 0.0), 2)
        with _automation_status_lock:
            AUTOMATION_STATUS["running"] = False
            AUTOMATION_STATUS["ultimo_fim"] = _agora_txt()
            AUTOMATION_STATUS["ultima_duracao_seg"] = duracao
            AUTOMATION_STATUS["ultima_execucao"] = resultados
            AUTOMATION_STATUS["execucoes_total"] = int(AUTOMATION_STATUS.get("execucoes_total", 0)) + 1
            if ok:
                AUTOMATION_STATUS["execucoes_ok"] = int(AUTOMATION_STATUS.get("execucoes_ok", 0)) + 1
                AUTOMATION_STATUS["falhas_consecutivas"] = 0
                AUTOMATION_STATUS["ultimo_ok_em"] = AUTOMATION_STATUS["ultimo_fim"]
                AUTOMATION_STATUS["ultima_falha"] = ""
            else:
                AUTOMATION_STATUS["falhas_consecutivas"] = int(AUTOMATION_STATUS.get("falhas_consecutivas", 0)) + 1
                falhas = [f"{r.get('script')}: {r.get('erro') or ('code=' + str(r.get('code')))}" for r in resultados if not r.get("ok")]
                AUTOMATION_STATUS["ultima_falha"] = " | ".join(falhas)[:1200]

        return {
            "ok": ok,
            "em_execucao": False,
            "origem": origem,
            "duracao_seg": duracao,
            "resultados": resultados,
            "status": dict(AUTOMATION_STATUS),
        }
    finally:
        try:
            _automation_lock.release()
        except Exception:
            pass


def _loop_automacao_background():
    primeiro_ciclo = True
    while True:
        try:
            if not AUTOMATION_ENABLED:
                _set_automation_status(enabled=False, proxima_execucao_em="")
                time.sleep(15)
                continue

            if primeiro_ciclo:
                primeiro_ciclo = False
                executar_atualizacao_automatica(origem="startup")

            proxima = datetime.now() + timedelta(seconds=AUTOMATION_INTERVAL_SEG)
            _set_automation_status(enabled=True, interval_seg=AUTOMATION_INTERVAL_SEG, proxima_execucao_em=proxima.strftime('%Y-%m-%d %H:%M:%S'))
            time.sleep(AUTOMATION_INTERVAL_SEG)
            executar_atualizacao_automatica(origem="agendador")
        except Exception as e:
            _set_automation_status(running=False, ultima_falha=f"loop automacao: {e}")
            time.sleep(15)

def iniciar_automacao_background():
    global _automation_thread_started
    with _automation_thread_lock:
        if _automation_thread_started:
            return
        t = threading.Thread(target=_loop_automacao_background, name="dash-auto-import", daemon=True)
        t.start()
        _automation_thread_started = True


@app.route('/api/automacao_status')
def api_automacao_status():
    with _automation_status_lock:
        status = dict(AUTOMATION_STATUS)
    status["fontes"] = _snapshot_fontes_automacao()
    return jsonify(status)


@app.route("/api/atualizar_tudo", methods=["POST"])
def atualizar_tudo():
    dados = executar_atualizacao_automatica(origem="manual")
    status_http = 200 if dados.get("ok") else 500
    if dados.get("em_execucao"):
        status_http = 409
    return jsonify(dados), status_http


# === GOVERNANCA EXCELENCIA ===
GOV_BACKUP_DIR = os.path.join(BASE_DIR, "_governanca_backups")
GOV_MANAGED_FILES = [
    "app.py",
    "controle ferramentaria.html",
    "resumo_executivo.js",
]


def _garantir_backup_dir():
    os.makedirs(GOV_BACKUP_DIR, exist_ok=True)
    return GOV_BACKUP_DIR


def _listar_backups_seguro(limit=25):
    pasta = _garantir_backup_dir()
    itens = []
    for nome in os.listdir(pasta):
        if not nome.lower().endswith('.zip'):
            continue
        caminho = os.path.join(pasta, nome)
        try:
            st = os.stat(caminho)
            itens.append({
                "arquivo": nome,
                "tamanho": int(st.st_size),
                "modificado_em": datetime.fromtimestamp(st.st_mtime).strftime('%Y-%m-%d %H:%M:%S'),
            })
        except Exception:
            continue
    itens.sort(key=lambda x: x.get("modificado_em", ""), reverse=True)
    return itens[: max(int(limit or 25), 1)]


def _criar_backup_seguro(nota=''):
    pasta = _garantir_backup_dir()
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    nota_safe = re.sub(r'[^A-Za-z0-9_-]+', '_', str(nota or '').strip())[:40]
    nome_zip = f"dashboard_backup_{stamp}{'_' + nota_safe if nota_safe else ''}.zip"
    caminho_zip = os.path.join(pasta, nome_zip)

    with zipfile.ZipFile(caminho_zip, mode='w', compression=zipfile.ZIP_DEFLATED) as zf:
        manifest = {
            "created_at": datetime.now().isoformat(),
            "note": str(nota or ''),
            "files": [],
        }
        for rel in GOV_MANAGED_FILES:
            abs_path = os.path.join(BASE_DIR, rel)
            if not os.path.isfile(abs_path):
                continue
            zf.write(abs_path, arcname=rel)
            manifest["files"].append({
                "path": rel,
                "size": int(os.path.getsize(abs_path)),
                "mtime": int(os.path.getmtime(abs_path)),
            })
        zf.writestr('_manifest.json', json.dumps(manifest, ensure_ascii=False, indent=2))

    return {
        "ok": True,
        "backup": nome_zip,
        "path": caminho_zip,
        "files": GOV_MANAGED_FILES,
    }


def _rollback_backup_seguro(backup_nome):
    if not backup_nome:
        return {"ok": False, "erro": "backup nao informado"}

    nome = os.path.basename(str(backup_nome))
    if nome != backup_nome or not nome.lower().endswith('.zip'):
        return {"ok": False, "erro": "nome de backup invalido"}

    caminho_zip = os.path.join(_garantir_backup_dir(), nome)
    if not os.path.isfile(caminho_zip):
        return {"ok": False, "erro": "backup nao encontrado"}

    pre = _criar_backup_seguro('pre_rollback')

    restaurados = []
    with zipfile.ZipFile(caminho_zip, mode='r') as zf:
        nomes = set(zf.namelist())
        for rel in GOV_MANAGED_FILES:
            if rel not in nomes:
                continue
            alvo = os.path.join(BASE_DIR, rel)
            tmp = alvo + '.rollback_tmp'
            with zf.open(rel, 'r') as src, open(tmp, 'wb') as dst:
                shutil.copyfileobj(src, dst)
            os.replace(tmp, alvo)
            restaurados.append(rel)

    return {
        "ok": True,
        "backup_restaurado": nome,
        "backup_pre_rollback": pre.get("backup"),
        "restaurados": restaurados,
    }


def _check_item(nome, ok, detalhe):
    return {"nome": nome, "ok": bool(ok), "detalhe": str(detalhe or '')}


def _checklist_release():
    itens = []

    arq_paradas, _deps_paradas = dependencias_paradas()
    itens.append(_check_item('Arquivo de paradas', bool(arq_paradas), arq_paradas[0] if arq_paradas else 'nao encontrado'))

    origem_dados = descobrir_arquivo_dados_gerais()
    itens.append(_check_item('Dados gerais (Planilha/dados.csv)', bool(origem_dados), origem_dados or 'nao encontrado'))

    for prensa in ('P1', 'P2'):
        caminho = descobrir_arquivo_paradas_reais_xlsm(prensa)
        itens.append(_check_item(f'Paradas reais {prensa} (xlsm)', bool(caminho), caminho or 'nao encontrado'))

    for script in ('importar_mcap180_diario.py', 'importar_mcmm110_diario.py'):
        caminho = os.path.join(BASE_DIR, script)
        itens.append(_check_item(f'Script {script}', os.path.isfile(caminho), caminho if os.path.isfile(caminho) else 'nao encontrado'))

    try:
        dados = carregar_dados_gerais()
        total = len(dados)
        status_validos = 0
        for r in dados:
            s = str((r.get('Situacao da O.P.') or r.get('Situação da O.P.') or r.get('SituaÃ§Ã£o da O.P.') or '')).strip()
            if s:
                status_validos += 1
        cobertura = (status_validos / total * 100.0) if total else 0.0
        itens.append(_check_item('Cobertura de status', cobertura >= 75.0, f'{cobertura:.1f}%'))
    except Exception as e:
        itens.append(_check_item('Cobertura de status', False, f'erro: {e}'))

    ok = all(i.get('ok') for i in itens)
    return {
        "ok": ok,
        "executado_em": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        "itens": itens,
    }


def _testes_calculos_criticos():
    testes = []

    try:
        analise = obter_analise_producao_cache()
        amostra = analise[:300] if isinstance(analise, list) else []
        invalidos = 0
        for r in amostra:
            ef = r.get('EFICIENCIA')
            try:
                n = float(str(ef).replace(',', '.'))
                if (n < 0) or (n > 350):
                    invalidos += 1
            except Exception:
                invalidos += 1
        ok = invalidos == 0
        testes.append({"nome": "Faixa de eficiencia (0%..350%)", "ok": ok, "detalhe": f"invalidos={invalidos} em {len(amostra)}"})
    except Exception as e:
        testes.append({"nome": "Faixa de eficiencia (0%..350%)", "ok": False, "detalhe": f"erro: {e}"})

    try:
        pr = obter_paradas_reais_cache()
        invalidos = 0
        total = 0
        for prensa in ('P1', 'P2'):
            for _k, row in (pr.get(prensa, {}) or {}).items():
                total += 1
                pct = float(row.get('percentual') or 0)
                meta = float(row.get('meta') or 0)
                if pct < 0 or pct > 300 or meta < 0 or meta > 300:
                    invalidos += 1
        ok = invalidos == 0
        testes.append({"nome": "Faixa percentual paradas reais (0..300)", "ok": ok, "detalhe": f"invalidos={invalidos} em {total}"})
    except Exception as e:
        testes.append({"nome": "Faixa percentual paradas reais (0..300)", "ok": False, "detalhe": f"erro: {e}"})

    ok_all = all(t.get('ok') for t in testes)
    return {
        "ok": ok_all,
        "executado_em": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        "testes": testes,
    }


@app.route('/api/governanca/checklist')
def api_governanca_checklist():
    return jsonify(_checklist_release())


@app.route('/api/governanca/testes_calculos')
def api_governanca_testes_calculos():
    return jsonify(_testes_calculos_criticos())


@app.route('/api/governanca/backups')
def api_governanca_backups():
    return jsonify({"ok": True, "backups": _listar_backups_seguro(30)})


@app.route('/api/governanca/safe_backup', methods=['POST'])
def api_governanca_safe_backup():
    payload = request.get_json(silent=True) or {}
    nota = payload.get('nota', '')
    info = _criar_backup_seguro(nota=nota)
    return jsonify(info)


@app.route('/api/governanca/rollback', methods=['POST'])
def api_governanca_rollback():
    payload = request.get_json(silent=True) or {}
    nome = str(payload.get('backup') or '').strip()

    if not nome:
        backs = _listar_backups_seguro(1)
        if not backs:
            return jsonify({"ok": False, "erro": "nenhum backup disponivel"}), 400
        nome = backs[0].get('arquivo', '')

    res = _rollback_backup_seguro(nome)
    return (jsonify(res), 200) if res.get('ok') else (jsonify(res), 400)


def _extrair_texto_openai_responses(resp_json):
    txt = str(resp_json.get("output_text") or "").strip()
    if txt:
        return txt
    out = resp_json.get("output") or []
    if not isinstance(out, list):
        return ""
    partes = []
    for item in out:
        if not isinstance(item, dict):
            continue
        for c in (item.get("content") or []):
            if isinstance(c, dict):
                t = c.get("text") or c.get("output_text") or ""
                if t:
                    partes.append(str(t))
    return "\n".join(partes).strip()


@app.route('/api/chat_openai', methods=['POST'])
def api_chat_openai():
    payload = request.get_json(silent=True) or {}
    mensagem = str(payload.get('mensagem') or '').strip()
    contexto = str(payload.get('contexto') or '').strip()

    if not mensagem:
        return jsonify({"ok": False, "erro": "mensagem vazia"}), 400

    if len(mensagem) > 4000:
        mensagem = mensagem[:4000]

    api_key = str(os.getenv("OPENAI_API_KEY") or "").strip()
    if not api_key:
        return jsonify({"ok": False, "erro": "OPENAI_API_KEY nao configurada no servidor"}), 503

    model = str(os.getenv("OPENAI_CHAT_MODEL") or "gpt-4.1-mini").strip() or "gpt-4.1-mini"
    sistema = (
        "Voce e o assistente do dashboard industrial. "
        "Responda em portugues do Brasil, de forma objetiva e pratica. "
        "Quando faltar dado, deixe isso explicito."
    )

    entrada_usuario = mensagem if not contexto else f"{mensagem}\n\nContexto do dashboard:\n{contexto}"

    body = {
        "model": model,
        "input": [
            {"role": "system", "content": [{"type": "input_text", "text": sistema}]},
            {"role": "user", "content": [{"type": "input_text", "text": entrada_usuario}]},
        ],
        "max_output_tokens": 500,
        "temperature": 0.2,
    }

    req = urllib.request.Request(
        "https://api.openai.com/v1/responses",
        data=json.dumps(body).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        method="POST",
    )

    try:
        with urllib.request.urlopen(req, timeout=35) as r:
            raw = r.read().decode("utf-8", errors="ignore")
            data = json.loads(raw) if raw else {}
        resposta = _extrair_texto_openai_responses(data)
        if not resposta:
            resposta = "Sem texto de resposta retornado pela API."
        return jsonify({"ok": True, "model": model, "resposta": resposta})
    except urllib.error.HTTPError as e:
        try:
            det_raw = e.read().decode("utf-8", errors="ignore")
            det = json.loads(det_raw) if det_raw else {}
            msg = det.get("error", {}).get("message") or det.get("message") or f"HTTP {e.code}"
        except Exception:
            msg = f"HTTP {e.code}"
        return jsonify({"ok": False, "erro": f"falha OpenAI: {msg}"}), 502
    except Exception as e:
        return jsonify({"ok": False, "erro": f"erro ao chamar OpenAI: {e}"}), 500



# ============================
# ANALISE ENGENHARIA / QUALIDADE
# ============================
MCAP187_DIRS_REDE = [
    r"\\fs01\Dados\Qualidade\RELATORIOS_BI\187",
    r"R:\Qualidade\RELATORIOS_BI\187",
    r"Z:\Qualidade\RELATORIOS_BI\187",
]

ENGENHARIA_DIRS_REDE = [
    r"\\fs01\Dados\Qualidade\RELATORIOS_BI\ENGENHARIA",
    r"R:\Qualidade\RELATORIOS_BI\ENGENHARIA",
    r"Z:\Qualidade\RELATORIOS_BI\ENGENHARIA",
]

PADROES_NOME_MCAP187 = (
    r"^\d{6}MCAP187\.CSV$",
    r"^\d{6}_MCAP187\.CSV$",
    r"^\d{6}.*MCAP187.*\.CSV$",
)


def _resolver_primeiro_diretorio(candidatos):
    for pasta in candidatos:
        try:
            if os.path.isdir(pasta):
                return pasta
        except Exception:
            continue
    return ""


def _nome_arquivo_valido_mcap187(nome):
    up = str(nome or "").upper().strip()
    return any(re.match(p, up) for p in PADROES_NOME_MCAP187)


def _extrair_competencia_nome_6d(nome):
    up = str(nome or "").upper().strip()
    m = re.match(r"^(\d{6})", up)
    if not m:
        return ""
    comp = m.group(1)
    try:
        ano = int(comp[:4])
        mes = int(comp[4:6])
        if ano < 2020 or ano > 2035:
            return ""
        if mes < 1 or mes > 12:
            return ""
    except Exception:
        return ""
    return comp


def listar_arquivos_mcap187_rede():
    pasta = _resolver_primeiro_diretorio(MCAP187_DIRS_REDE)
    if not pasta:
        return []

    try:
        nomes = os.listdir(pasta)
    except Exception:
        return []

    mensais = {}
    for nome in nomes:
        if not _nome_arquivo_valido_mcap187(nome):
            continue
        caminho = os.path.join(pasta, nome)
        if not os.path.isfile(caminho):
            continue
        comp = _extrair_competencia_nome_6d(nome)
        if not comp:
            continue
        atual = mensais.get(comp)
        if not atual:
            mensais[comp] = caminho
        else:
            try:
                if os.path.getmtime(caminho) >= os.path.getmtime(atual):
                    mensais[comp] = caminho
            except Exception:
                mensais[comp] = caminho

    comps = sorted(mensais.keys())
    return [mensais[c] for c in comps]


def _ler_csv_misto(caminho):
    df = carregar_dataframe_seguro(caminho, sep=";", header=0)
    if df is None or df.empty:
        df = carregar_dataframe_seguro(caminho, sep=",", header=0)
    if df is None:
        return None
    try:
        df.columns = [str(c).strip() for c in df.columns]
    except Exception:
        pass
    return df.fillna("")


def _detectar_coluna(df, candidatos):
    if df is None or df.empty:
        return ""
    cols = list(df.columns)
    if not cols:
        return ""
    mapa = {normalizar_texto_comparacao(c): c for c in cols}

    for alvo in candidatos:
        alvo_norm = normalizar_texto_comparacao(alvo)
        if alvo_norm in mapa:
            return mapa[alvo_norm]

    for c in cols:
        cn = normalizar_texto_comparacao(c)
        for alvo in candidatos:
            alvo_norm = normalizar_texto_comparacao(alvo)
            if alvo_norm and alvo_norm in cn:
                return c

    return ""


def _compact_top_dict(mapa, topn=10, arred=2):
    itens = sorted(mapa.items(), key=lambda kv: kv[1], reverse=True)[:topn]
    out = []
    for k, v in itens:
        try:
            vv = float(v)
            if math.isnan(vv) or math.isinf(vv):
                vv = 0.0
        except Exception:
            vv = 0.0
        if abs(vv - round(vv)) < 1e-9:
            vv = int(round(vv))
        else:
            vv = round(vv, arred)
        out.append({"nome": str(k), "valor": vv})
    return out



def _ler_csv_mcap187(caminho):
    # Arquivos MCAP187 normalmente vem com 1a linha de titulo e cabecalho na 2a linha.
    tentativas = [
        {"sep": ",", "header": 1},
        {"sep": ";", "header": 1},
        {"sep": ",", "header": 0},
        {"sep": ";", "header": 0},
    ]
    for t in tentativas:
        try:
            df = pd.read_csv(caminho, sep=t["sep"], header=t["header"], dtype=str, encoding="latin1")
            if df is None or df.empty:
                continue
            df = df.fillna("")
            df.columns = [str(c).strip() for c in df.columns]
            if len(df.columns) == 1 and "," in str(df.columns[0]):
                continue
            return df
        except Exception:
            continue
    # Fallback para leitor padrao do projeto
    return _ler_csv_misto(caminho)




def _mapear_prensa_mcap187(valor):
    txt = str(valor or '').strip()
    n = normalizar_texto_comparacao(txt)
    if not txt:
        return ''
    if 'P1' in n or n in ('1', '01', '174'):
        return 'P1'
    if 'P2' in n or n in ('2', '02', '214'):
        return 'P2'
    if n.endswith('174'):
        return 'P1'
    if n.endswith('214'):
        return 'P2'
    return ''

def _analise_mcap187():
    arquivos = listar_arquivos_mcap187_rede()
    if not arquivos:
        return {
            "arquivos": [],
            "total_registros": 0,
            "total_refugo_kg": 0.0,
            "total_pecas_refugo": 0,
            "serie_mensal": [],
            "serie_refugo_kg": [],
            "top_defeitos": [],
            "top_indicadores": [],
            "detalhes_produto_defeito": [],
            "pasta_origem": "",
        }

    total_registros = 0
    total_refugo_kg = 0.0
    total_pecas_refugo = 0

    serie_mensal = {}
    serie_refugo_kg = {}
    defeitos = {}
    indicadores = {}
    mapa_prod_def = {}

    chaves_ind = (
        "TALAO", "BOLHA", "BOLHAS", "TRINCA", "MANCHA", "RISCO", "TORCAO",
        "EMPENO", "ARRANH", "QUEBRA", "DESVIO", "REBARBA", "DIMENSIONAL",
        "AMASS", "DESCARTE", "FALHA", "RANHURA", "POROS",
    )

    for caminho in arquivos:
        nome = os.path.basename(caminho)
        comp = _extrair_competencia_nome_6d(nome)
        chave_mes = f"{comp[:4]}-{comp[4:6]}" if comp else ""

        df = _ler_csv_mcap187(caminho)
        if df is None or df.empty:
            continue

        col_def = _detectar_coluna(df, [
            "DEFEITO", "DEFEITOS", "MOTIVO", "CAUSA", "OCORRENCIA", "TIPO DE DEFEITO", "ANOMALIA"
        ])
        col_qtd_baixa = _detectar_coluna(df, [
            "QTDE BAIXA", "QTD BAIXA", "QUANTIDADE BAIXA", "BAIXA"
        ])
        col_pecas = _detectar_coluna(df, ["PECAS", "PE?AS", "PE?AS"])
        col_prod = _detectar_coluna(df, ["PRODUTO", "ITEM", "CODIGO PRODUTO", "COD PRODUTO"])
        col_prensa = _detectar_coluna(df, ["PRENSA", "MAQUINA", "M?QUINA", "CENTRO RECURSO", "CENTRO DE RECURSO", "RECURSO"])

        ref_rows = []
        for _idx, row in df.iterrows():
            qtd_baixa = parse_num_flex(row.get(col_qtd_baixa, "") if col_qtd_baixa else "")
            defeito_txt = str(row.get(col_def, "") if col_def else "").strip()
            defeito_norm = normalizar_texto_comparacao(defeito_txt)
            produto_txt = str(row.get(col_prod, "") if col_prod else "").strip()
            prensa_txt = _mapear_prensa_mcap187(row.get(col_prensa, "") if col_prensa else "")

            eh_refugo = False
            if col_qtd_baixa:
                eh_refugo = qtd_baixa > 0
            else:
                eh_refugo = any(k in defeito_norm for k in ("REFUG", "DESCARTE", "SUCATA", "PERDA"))

            if not eh_refugo:
                continue

            # Filtra linhas de cabecalho/rodape do export para manter somente defeitos reais.
            lixo = (
                not defeito_txt
                or "," in defeito_txt
                or "MCAP187.GER" in defeito_txt.upper()
                or "ESTRATIFICACAO" in defeito_norm
                or "CHAO DE FABRICA" in defeito_norm
                or "APONTAMENTOS DE OP/OS" in defeito_norm
                or ("CODIGO" in defeito_norm and "DEFEITO" in defeito_norm)
            )
            if lixo:
                continue

            pecas = int(round(parse_num_flex(row.get(col_pecas, "") if col_pecas else "")))
            ref_rows.append((produto_txt or "-", defeito_txt, prensa_txt, qtd_baixa, max(0, pecas)))

        if not ref_rows:
            continue

        total_registros += len(ref_rows)
        soma_kg_mes = 0.0
        soma_pecas_mes = 0

        for produto_txt, defeito_txt, prensa_txt, qtd_baixa, pecas in ref_rows:
            peso_ref = max(0.0, float(qtd_baixa or 0.0))
            soma_kg_mes += peso_ref
            soma_pecas_mes += max(0, int(pecas or 0))

            if defeito_txt:
                peso = max(1.0, float(qtd_baixa or 0.0))
                defeitos[defeito_txt] = defeitos.get(defeito_txt, 0.0) + peso
                dn = normalizar_texto_comparacao(defeito_txt)
                for chave in chaves_ind:
                    if chave in dn:
                        indicadores[chave] = indicadores.get(chave, 0.0) + peso

            k_pd = (chave_mes, produto_txt, defeito_txt, prensa_txt)
            if k_pd not in mapa_prod_def:
                mapa_prod_def[k_pd] = {"kg": 0.0, "qtd": 0}
            mapa_prod_def[k_pd]["kg"] += peso_ref
            mapa_prod_def[k_pd]["qtd"] += 1

        total_refugo_kg += soma_kg_mes
        total_pecas_refugo += soma_pecas_mes

        if chave_mes:
            serie_mensal[chave_mes] = serie_mensal.get(chave_mes, 0) + len(ref_rows)
            serie_refugo_kg[chave_mes] = serie_refugo_kg.get(chave_mes, 0.0) + soma_kg_mes

    serie = [{"mes": k, "valor": int(v)} for k, v in sorted(serie_mensal.items())]
    serie_kg = [{"mes": k, "valor": round(float(v), 2)} for k, v in sorted(serie_refugo_kg.items())]

    detalhes_produto_defeito = []
    for (mes, produto, defeito, prensa), agg in mapa_prod_def.items():
        detalhes_produto_defeito.append({
            "mes": mes,
            "produto": str(produto or "-").strip() or "-",
            "defeito": str(defeito or "-").strip() or "-",
            "prensa": str(prensa or "").strip(),
            "kg": round(float(agg.get("kg") or 0.0), 2),
            "qtd": int(agg.get("qtd") or 0),
        })
    detalhes_produto_defeito.sort(key=lambda x: (x.get("kg", 0), x.get("qtd", 0)), reverse=True)

    return {
        "arquivos": [os.path.basename(a) for a in arquivos],
        "total_registros": int(total_registros),
        "total_refugo_kg": round(float(total_refugo_kg), 2),
        "total_pecas_refugo": int(total_pecas_refugo),
        "serie_mensal": serie,
        "serie_refugo_kg": serie_kg,
        "top_defeitos": _compact_top_dict(defeitos, topn=12, arred=1),
        "top_indicadores": _compact_top_dict(indicadores, topn=12, arred=1),
        "detalhes_produto_defeito": detalhes_produto_defeito,
        "pasta_origem": os.path.dirname(arquivos[0]) if arquivos else "",
    }


def _listar_arquivos_tickets_engenharia():
    pasta = _resolver_primeiro_diretorio(ENGENHARIA_DIRS_REDE)
    if not pasta:
        return []

    try:
        candidatos = glob.glob(os.path.join(pasta, "hubspot-crm-exports-todos-os-tickets*.xlsx"))
    except Exception:
        candidatos = []

    if not candidatos:
        return []

    candidatos = [c for c in candidatos if os.path.isfile(c)]
    candidatos.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return candidatos




def _parse_ticket_nome_campos(nome_ticket):
    txt = str(nome_ticket or "").strip()
    if not txt:
        return {"cliente": "", "produto": "", "defeito": ""}

    partes = [p.strip() for p in txt.split("|")]
    if len(partes) >= 4:
        return {
            "cliente": partes[0],
            "produto": partes[2],
            "defeito": " | ".join(partes[3:]).strip(),
        }
    if len(partes) == 3:
        return {
            "cliente": partes[0],
            "produto": partes[1],
            "defeito": partes[2],
        }
    return {
        "cliente": "",
        "produto": "",
        "defeito": txt,
    }

def _resumir_tickets_df(df, nome_arquivo=""):
    if df is None or df.empty:
        return {
            "arquivo": nome_arquivo,
            "total": 0,
            "abertos": 0,
            "fechados": 0,
            "status_top": [],
            "motivos_top": [],
            "serie_mensal": [],
            "detalhes": [],
        }

    df = df.fillna("")
    try:
        df.columns = [str(c).strip() for c in df.columns]
    except Exception:
        pass

    col_status = _detectar_coluna(df, ["STATUS", "SITUACAO", "PIPELINE STAGE", "STAGE", "STATUS DO TICKET"])
    col_motivo = _detectar_coluna(df, ["MOTIVO", "CAUSA", "ASSUNTO", "SUBJECT", "TITULO", "NOME DO TICKET", "CATEGORIA"])
    col_data = _detectar_coluna(df, ["DATA", "DATE", "CRIADO", "ABERTURA", "CREATE DATE", "DATA DE CRIACAO", "DATA DE CRIA??O"])
    col_cliente = _detectar_coluna(df, ["CLIENTE", "CUSTOMER", "EMPRESA", "ACCOUNT", "NOME DA EMPRESA"])
    col_produto = _detectar_coluna(df, ["PRODUTO", "ITEM", "SKU", "CODIGO PRODUTO", "C?DIGO PRODUTO"])
    col_ticket_nome = _detectar_coluna(df, ["NOME DO TICKET", "TITULO", "TITLE", "ASSUNTO", "SUBJECT"])
    col_proprietario = _detectar_coluna(df, ["PROPRIETARIO DO TICKET", "PROPRIETARIO", "PROPRIET?RIO DO TICKET", "OWNER", "PROPRIETARIO DO CHAMADO"])

    status_map = {}
    motivos_map = {}
    serie_mensal = {}
    abertos = 0
    fechados = 0
    detalhes = []

    for _idx, row in df.iterrows():
        st = str(row.get(col_status, "") if col_status else "").strip()
        if st:
            status_map[st] = status_map.get(st, 0) + 1
            st_norm = normalizar_texto_comparacao(st)
            if any(x in st_norm for x in ("FECH", "CONCL", "RESOLV", "CLOSED", "DONE")):
                fechados += 1
            elif any(x in st_norm for x in ("ABERT", "PEND", "ANDAMENTO", "OPEN", "PROGRESS")):
                abertos += 1

        mt = str(row.get(col_motivo, "") if col_motivo else "").strip()
        if mt:
            motivos_map[mt] = motivos_map.get(mt, 0) + 1

        mk = ""
        if col_data:
            val = row.get(col_data, "")
            dt = pd.to_datetime(val, dayfirst=True, errors="coerce")
            if pd.notna(dt):
                mk = dt.strftime("%Y-%m")
                serie_mensal[mk] = serie_mensal.get(mk, 0) + 1

        nome_ticket = str(row.get(col_ticket_nome, "") if col_ticket_nome else "").strip()
        parsed = _parse_ticket_nome_campos(nome_ticket)
        cliente = str(row.get(col_cliente, "") if col_cliente else "").strip() or parsed.get("cliente", "")
        produto = str(row.get(col_produto, "") if col_produto else "").strip() or parsed.get("produto", "")
        proprietario = str(row.get(col_proprietario, "") if col_proprietario else "").strip()
        defeito = mt or parsed.get("defeito", "")
        if "|" in str(defeito or "") and parsed.get("defeito", ""):
            defeito = parsed.get("defeito", "")

        if cliente or produto or defeito:
            detalhes.append({
                "mes": mk,
                "cliente": cliente,
                "produto": produto,
                "defeito": defeito,
                "status": st,
                "proprietario": proprietario,
            })

    total = int(len(df.index))
    serie = [{"mes": k, "valor": int(v)} for k, v in sorted(serie_mensal.items())]

    return {
        "arquivo": nome_arquivo,
        "total": total,
        "abertos": int(abertos),
        "fechados": int(fechados),
        "status_top": _compact_top_dict(status_map, topn=10, arred=0),
        "motivos_top": _compact_top_dict(motivos_map, topn=10, arred=0),
        "serie_mensal": serie,
        "detalhes": detalhes[:3000],
    }


def _somar_series_mensais(series_lista):
    soma = {}
    for serie in series_lista:
        if not isinstance(serie, list):
            continue
        for item in serie:
            mes = str(item.get("mes") or "").strip()
            val = int(item.get("valor") or 0)
            if not mes:
                continue
            soma[mes] = soma.get(mes, 0) + val
    return [{"mes": k, "valor": int(v)} for k, v in sorted(soma.items())]




def _carregar_excel_tickets_engenharia(caminho):
    try:
        xl = pd.ExcelFile(caminho)
        sheets = [str(n) for n in xl.sheet_names]
        alvo = ""
        for sh in sheets:
            if "TODOS OS TICKETS" in normalizar_texto_comparacao(sh):
                alvo = sh
                break
        if not alvo and sheets:
            alvo = sheets[0]
        if alvo:
            return pd.read_excel(caminho, sheet_name=alvo)
    except Exception:
        pass
    return carregar_excel_seguro(caminho)

def _analise_tickets_engenharia():
    arquivos = _listar_arquivos_tickets_engenharia()
    if not arquivos:
        vazio = {
            "arquivo": "",
            "total": 0,
            "abertos": 0,
            "fechados": 0,
            "status_top": [],
            "motivos_top": [],
            "serie_mensal": [],
            "detalhes": [],
        }
        return {
            "arquivos": [],
            "geral": dict(vazio),
            "produto": dict(vazio),
            "rnc": dict(vazio),
            "pasta_origem": "",
        }

    resumos = []
    for caminho in arquivos:
        df = _carregar_excel_tickets_engenharia(caminho)
        resumos.append(_resumir_tickets_df(df, os.path.basename(caminho)))

    resumo_rnc = None
    resumo_produto = None
    for r in resumos:
        nome = normalizar_texto_comparacao(r.get("arquivo", ""))
        if resumo_rnc is None and ("-1" in r.get("arquivo", "") or "RNC" in nome):
            resumo_rnc = r
        elif resumo_produto is None:
            resumo_produto = r

    if resumo_produto is None and resumos:
        resumo_produto = resumos[0]
    if resumo_rnc is None and len(resumos) > 1:
        resumo_rnc = resumos[1]
    if resumo_rnc is None:
        resumo_rnc = {
            "arquivo": "",
            "total": 0,
            "abertos": 0,
            "fechados": 0,
            "status_top": [],
            "motivos_top": [],
            "serie_mensal": [],
        }
    if resumo_produto is None:
        resumo_produto = {
            "arquivo": "",
            "total": 0,
            "abertos": 0,
            "fechados": 0,
            "status_top": [],
            "motivos_top": [],
            "serie_mensal": [],
        }

    geral_status = {}
    geral_motivos = {}
    for r in resumos:
        for it in r.get("status_top", []):
            nome = str(it.get("nome") or "").strip()
            val = int(it.get("valor") or 0)
            if nome:
                geral_status[nome] = geral_status.get(nome, 0) + val
        for it in r.get("motivos_top", []):
            nome = str(it.get("nome") or "").strip()
            val = int(it.get("valor") or 0)
            if nome:
                geral_motivos[nome] = geral_motivos.get(nome, 0) + val

    geral = {
        "arquivo": " + ".join([r.get("arquivo", "") for r in resumos if r.get("arquivo")]),
        "total": int(sum(int(r.get("total") or 0) for r in resumos)),
        "abertos": int(sum(int(r.get("abertos") or 0) for r in resumos)),
        "fechados": int(sum(int(r.get("fechados") or 0) for r in resumos)),
        "status_top": _compact_top_dict(geral_status, topn=10, arred=0),
        "motivos_top": _compact_top_dict(geral_motivos, topn=10, arred=0),
        "serie_mensal": _somar_series_mensais([r.get("serie_mensal", []) for r in resumos]),
        "detalhes": [d for r in resumos for d in (r.get("detalhes") or [])][:3000],
    }

    return {
        "arquivos": [os.path.basename(a) for a in arquivos],
        "geral": geral,
        "produto": resumo_produto,
        "rnc": resumo_rnc,
        "pasta_origem": os.path.dirname(arquivos[0]) if arquivos else "",
    }


def dependencias_engenharia_qualidade():
    deps = []
    for c in listar_arquivos_mcap187_rede():
        deps.append(snapshot_arquivo(c))
    for c in _listar_arquivos_tickets_engenharia():
        deps.append(snapshot_arquivo(c))
    return tuple(deps)


def carregar_engenharia_qualidade():
    return {
        "ok": True,
        "atualizado_em": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "mcap187": _analise_mcap187(),
        "tickets": _analise_tickets_engenharia(),
    }


@app.route('/api/engenharia_qualidade')
@app.route('/api/engenharia-qualidade')
@app.route('/api/engenharia qualidade')
def api_engenharia_qualidade():
    # Otimizacao: evita varrer todos os arquivos de rede a cada request.
    # Atualizacao controlada por TTL (10 min) para melhorar tempo de resposta.
    deps = ('engqa_cache_v2',)
    return jsonify(obter_cache_api('engenharia_qualidade', deps, carregar_engenharia_qualidade, ttl_seg=600))

def run_web_server():
    host = str(os.getenv("DASH_HOST") or "0.0.0.0").strip() or "0.0.0.0"
    port_text = str(os.getenv("DASH_PORT") or "5000").strip()
    try:
        port = int(port_text)
    except Exception:
        port = 5000

    # Prefer Waitress (servidor WSGI estável) quando disponível.
    try:
        from waitress import serve  # type: ignore
        print(f"[START] Dash Ferramentaria em modo producao (waitress): http://{host}:{port}")
        serve(app, host=host, port=port, threads=8)
        return
    except Exception as exc:
        print(f"[WARN] Waitress indisponivel, usando servidor Flask: {exc}")

    print(f"[START] Dash Ferramentaria em modo Flask: http://{host}:{port}")
    app.run(host=host, debug=False, port=port, threaded=True)


if __name__ == "__main__":
    iniciar_automacao_background()
    run_web_server()




