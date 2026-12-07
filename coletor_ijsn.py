"""
Coletor das planilhas (Excel) dos painéis interativos do IJSN.

Blocos:
  pobreza               https://ijsn.es.gov.br/paineis-interativos/perfil-da-pobreza-no-espirito-santo
  deficit_habitacional  https://ijsn.es.gov.br/paineis-interativos/deficit-habitacional
  turismo               https://observatoriodoturismo.es.gov.br/#dados (planilhas e boletins trimestrais em PDF)
                        + https://conecta-turismo.labic.net/painel/aereo (boletins do painel Conecta Turismo)
                        + https://ijsn.es.gov.br/paineis-interativos/turismo (complementar)
  economia_criativa     https://ijsn.es.gov.br/publicacoes/boletins/economia-criativa
                        (boletins: também baixa os PDFs, segue as subpáginas e extrai as tabelas)

Para cada página: encontra os links de planilha (xlsx, xls, ods, csv, zip, Google Drive/Planilhas),
baixa, compara com a versão anterior (hash) e, quando mudou:
  dados/ijsn/<bloco>/originais/<arquivo>          arquivo original, como veio do site
  dados/ijsn/<bloco>/versoes/<data>_<arquivo>      versão anterior guardada (o IJSN pode revisar os dados)
  dados/ijsn/<bloco>/tabelas/<arquivo>__<aba>.csv  cada aba da planilha convertida em CSV
  dados/ijsn/<bloco>/tabelas/<arquivo>__p01_t1.csv tabelas extraídas dos PDFs (página 1, tabela 1)
  dados/ijsn/<bloco>/ijsn_<bloco>_catalogo.csv     lista de tudo o que foi coletado, com os CSVs de cada arquivo
  dados/ijsn/<bloco>/ijsn_<bloco>_consolidado.json todas as tabelas do painel num JSON só, para uso em app
  dados/ijsn/<bloco>/ijsn_<bloco>_controle.json    links encontrados, hashes e datas de coleta

Variáveis de ambiente:
  BLOCO_IJSN          'todos' (padrão), 'pobreza', 'deficit_habitacional', 'turismo' ou 'economia_criativa'
  MODO_EXECUCAO       'mensal' (padrão), 'historico_completo' (rebaixa tudo, ignora o checkpoint),
                      'teste_rapido' (só a primeira planilha de cada página), 'apenas_tabular'
                      (reconverte os originais já salvos em CSV, sem acessar o site)
  IGNORAR_CHECKPOINT  'true' para regravar mesmo sem mudança
"""

import os
import re
import json
import glob
import shutil
import hashlib
import zipfile
import tempfile
import unicodedata
from datetime import datetime
from urllib.parse import urljoin, urlparse, unquote, parse_qs

import requests
import pandas as pd
from bs4 import BeautifulSoup

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "mensal").strip().lower()
IGNORAR_CHECKPOINT = (
    os.getenv("IGNORAR_CHECKPOINT", "false").strip().lower() == "true"
    or MODO_EXECUCAO == "historico_completo"
)
BLOCO_IJSN = os.getenv("BLOCO_IJSN", "todos").strip().lower()

BLOCOS = {
    "pobreza": {
        "titulo": "Perfil da Pobreza no Espírito Santo",
        "url": "https://ijsn.es.gov.br/paineis-interativos/perfil-da-pobreza-no-espirito-santo",
    },
    "deficit_habitacional": {
        "titulo": "Déficit Habitacional",
        "url": "https://ijsn.es.gov.br/paineis-interativos/deficit-habitacional",
    },
    "turismo": {
        "titulo": "Economia do Turismo",
        "fontes": [
            {
                # Observatório do Turismo do ES: planilhas da seção de dados e boletins trimestrais em PDF
                "url": "https://observatoriodoturismo.es.gov.br/#dados",
                "aceita_pdf": True,
                "seguir_subpaginas": True,
                "palavras_subpagina": ("dados", "boletim", "boletins", "pesquisa", "trimestr", "relatorio",
                                       "indicador", "publicac", "estatistic", "demanda", "ocupacao", "fluxo"),
            },
            {
                # Painel Conecta Turismo (LabIC/Ufes): boletins do painel (aba "Boletim")
                "url": "https://conecta-turismo.labic.net/painel/aereo",
                "escopo": "https://conecta-turismo.labic.net/",
                "aceita_pdf": True,
                "seguir_subpaginas": True,
                "palavras_subpagina": ("boletim", "boletins", "painel", "dados", "download", "relatorio"),
            },
            {
                # Painel de turismo do IJSN (fonte complementar)
                "url": "https://ijsn.es.gov.br/paineis-interativos/turismo",
                "aceita_pdf": False,
                "seguir_subpaginas": False,
            },
        ],
    },
    "economia_criativa": {
        "titulo": "Boletins de Economia Criativa",
        "url": "https://ijsn.es.gov.br/publicacoes/boletins/economia-criativa",
        # Página de boletins: guarda também os PDFs (extraindo as tabelas) e segue as subpáginas de cada boletim
        "aceita_pdf": True,
        "seguir_subpaginas": True,
    },
}

LIMITE_SUBPAGINAS = 80

PASTA_BASE = os.path.join("dados", "ijsn")

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
}

EXTENSOES = (".xlsx", ".xlsm", ".xls", ".ods", ".csv", ".zip")
PALAVRAS_LINK_DADOS = (
    "excel", "planilha", "xlsx", "xls", "download dos dados", "baixar dados", "baixe os dados",
    "base de dados", "download da base", "tabela de dados", "dados em excel",
)


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------

def log(msg):
    print(msg, flush=True)


def aviso(msg):
    print(f"::warning::{msg}", flush=True)


def limpar_texto(txt):
    return re.sub(r"\s+", " ", str(txt or "")).strip()


def normalizar_chave(txt):
    sem_acento = "".join(
        c for c in unicodedata.normalize("NFD", str(txt or ""))
        if unicodedata.category(c) != "Mn"
    )
    return re.sub(r"\s+", " ", sem_acento).strip().lower()


def nome_seguro(txt, limite=90):
    base = re.sub(r"[^A-Za-z0-9._-]+", "_", normalizar_chave(txt)).strip("._")
    return (base or "arquivo")[:limite]


def carregar_json(caminho, padrao):
    if os.path.exists(caminho):
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            log(f"   [AVISO] Falha ao ler {caminho}: {e}")
    return padrao


def salvar_json(caminho, dados):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def pastas(bloco):
    base = os.path.join(PASTA_BASE, bloco)
    p = {
        "base": base,
        "originais": os.path.join(base, "originais"),
        "versoes": os.path.join(base, "versoes"),
        "tabelas": os.path.join(base, "tabelas"),
        "controle": os.path.join(base, f"ijsn_{bloco}_controle.json"),
    }
    for k in ("originais", "versoes", "tabelas"):
        os.makedirs(p[k], exist_ok=True)
    return p


# ---------------------------------------------------------------------------
# Localização dos links de planilha
# ---------------------------------------------------------------------------

def extensao(url):
    caminho = unquote(urlparse(url).path).lower()
    for ext in sorted(EXTENSOES, key=len, reverse=True):
        if caminho.endswith(ext) or f"{ext}/" in caminho:
            return ext
    return None


def url_download_google(url):
    """Converte links de visualização do Google Drive/Planilhas em links de download."""
    u = urlparse(url)
    if "docs.google.com" in u.netloc and "/spreadsheets/d/" in u.path:
        id_ = u.path.split("/spreadsheets/d/")[1].split("/")[0]
        return f"https://docs.google.com/spreadsheets/d/{id_}/export?format=xlsx"
    if "drive.google.com" in u.netloc:
        m = re.search(r"/file/d/([^/]+)", u.path)
        id_ = m.group(1) if m else (parse_qs(u.query).get("id") or [None])[0]
        if id_:
            return f"https://drive.google.com/uc?export=download&id={id_}"
    return None


def baixar_html(url):
    resp = requests.get(url, headers=HEADERS_HTTP, timeout=60)
    resp.raise_for_status()
    # Passa os bytes: o BeautifulSoup detecta a codificação (evita acentos trocados quando o site não informa)
    return BeautifulSoup(resp.content, "html.parser")


def eh_subpagina(url, url_pagina):
    """Subpágina do mesmo painel/boletim (inclui paginação como /page/2 ou ?page=2)."""
    u, base = urlparse(url), urlparse(url_pagina)
    if u.netloc != base.netloc or extensao(url) or u.path.lower().endswith(".pdf"):
        return False
    caminho_base = base.path.rstrip("/")
    if u.path.rstrip("/") == caminho_base:
        return bool(re.search(r"(page|pagina|start)=\d+", u.query, flags=re.I))
    return u.path.startswith(caminho_base + "/")


RE_URL_ARQUIVO = re.compile(
    r"""(?:https?:)?//[^\s"'<>()\\]+?\.(?:pdf|xlsx|xlsm|xls|ods|csv|zip)(?=[?#"'\s<>)\\]|$)"""
    r"""|(?<=["'])/[^\s"'<>()\\]+?\.(?:pdf|xlsx|xlsm|xls|ods|csv|zip)(?=[?#"'])""",
    flags=re.I,
)


def links_no_codigo(soup, url_pagina, aceita_pdf, contexto=""):
    """Procura endereços de arquivos dentro de scripts e atributos (ex.: dados de páginas em React/Next.js)."""
    achados = []
    codigo = str(soup).replace("\\/", "/").replace("\\u002F", "/").replace("&amp;", "&")
    for bruto in set(RE_URL_ARQUIVO.findall(codigo)):
        url = urljoin(url_pagina, bruto)
        if url.lower().split("?")[0].endswith(".pdf") and not aceita_pdf:
            continue
        nome = unquote(os.path.basename(urlparse(url).path))
        achados.append({"url": url, "url_original": url, "texto": f"{contexto} | {nome}" if contexto else nome,
                        "motivo": "endereço no código da página"})
    return sorted(achados, key=lambda x: x["url"])


def links_de_arquivo(soup, url_pagina, aceita_pdf, contexto=""):
    achados = []
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if href.startswith(("#", "mailto:", "javascript:", "tel:")):
            continue
        url = urljoin(url_pagina, href)
        texto = limpar_texto(" ".join([a.get_text(" ", strip=True), a.get("title", ""), a.get("aria-label", "")]))
        texto_norm = normalizar_chave(texto)
        eh_pdf = urlparse(url).path.lower().endswith(".pdf")

        url_dl = url_download_google(url)
        motivo = None
        if url_dl:
            motivo = "google"
        elif extensao(url):
            url_dl, motivo = url, "extensao"
        elif eh_pdf and aceita_pdf:
            url_dl, motivo = url, "pdf"
        elif any(p in texto_norm for p in PALAVRAS_LINK_DADOS) and not eh_pdf:
            url_dl, motivo = url, "texto do link"
        if url_dl:
            texto_final = texto if not contexto else f"{contexto} | {texto}" if texto else contexto
            achados.append({"url": url_dl, "url_original": url, "texto": texto_final, "motivo": motivo})
    return achados


def fontes_do_bloco(bloco):
    """Lista de páginas de origem do bloco. Aceita 'url' (uma página) ou 'fontes' (várias)."""
    cfg = BLOCOS[bloco]
    fontes = cfg.get("fontes") or [{
        "url": cfg["url"],
        "aceita_pdf": cfg.get("aceita_pdf", False),
        "seguir_subpaginas": cfg.get("seguir_subpaginas", False),
    }]
    # Para testes: URL_IJSN_<BLOCO>="url1,url2" troca as URLs na mesma ordem
    trocas = [u.strip() for u in os.getenv(f"URL_IJSN_{bloco.upper()}", "").split(",") if u.strip()]
    return [dict(f, url=trocas[i]) if i < len(trocas) else dict(f) for i, f in enumerate(fontes)]


def varrer_fonte(bloco, fonte):
    url_pagina = fonte["url"]
    escopo = fonte.get("escopo") or url_pagina  # até onde o robô pode navegar
    aceita_pdf = fonte.get("aceita_pdf", False)
    palavras = tuple(fonte.get("palavras_subpagina") or ())
    soup = baixar_html(url_pagina)
    candidatos = links_de_arquivo(soup, url_pagina, aceita_pdf) + links_no_codigo(soup, url_pagina, aceita_pdf)

    if fonte.get("seguir_subpaginas"):
        # Percorre em cadeia as subpáginas (boletins, publicações, paginação), até o limite.
        # Com 'palavras_subpagina', só entra em links cujo texto/endereço tenha uma das palavras.
        def subpaginas_de(sopa, origem):
            for a in sopa.find_all("a", href=True):
                sub = urljoin(origem, a["href"].strip()).split("#")[0]
                if not eh_subpagina(sub, escopo):
                    continue
                if palavras:
                    alvo = normalizar_chave(f"{a.get_text(' ', strip=True)} {unquote(sub)}")
                    if not any(p in alvo for p in palavras):
                        continue
                yield sub

        visitadas = {url_pagina.split("#")[0].rstrip("/")}
        fila = list(subpaginas_de(soup, url_pagina))
        abertas = 0
        while fila and abertas < LIMITE_SUBPAGINAS:
            sub = fila.pop(0)
            if sub.rstrip("/") in visitadas:
                continue
            visitadas.add(sub.rstrip("/"))
            abertas += 1
            try:
                sopa_sub = baixar_html(sub)
            except Exception as e:
                log(f"   [AVISO] Falha ao abrir subpágina {sub}: {e}")
                continue
            tag_titulo = sopa_sub.find("h1") or sopa_sub.find("title")
            titulo = limpar_texto(tag_titulo.get_text(" ", strip=True)) if tag_titulo else ""
            candidatos.extend(links_de_arquivo(sopa_sub, sub, aceita_pdf, contexto=titulo))
            candidatos.extend(links_no_codigo(sopa_sub, sub, aceita_pdf, contexto=titulo))
            fila.extend(s for s in subpaginas_de(sopa_sub, sub) if s.rstrip("/") not in visitadas)
        log(f"[IJSN] {bloco}: {abertas} subpágina(s) verificada(s) em {url_pagina}")
        if fila and abertas >= LIMITE_SUBPAGINAS:
            aviso(f"[{bloco}] Limite de {LIMITE_SUBPAGINAS} subpáginas atingido em {url_pagina}; "
                  "alguns arquivos podem ter ficado de fora.")

    for it in candidatos:
        it["fonte"] = url_pagina
    iframes = [urljoin(url_pagina, f.get("src", "")) for f in soup.find_all(["iframe", "embed"]) if f.get("src")]
    return candidatos, iframes


def localizar_planilhas(bloco):
    candidatos, urls_ok = [], []
    for fonte in fontes_do_bloco(bloco):
        try:
            achados_fonte, iframes = varrer_fonte(bloco, fonte)
        except Exception as e:
            aviso(f"[{bloco}] Falha ao abrir {fonte['url']}: {e}")
            continue
        urls_ok.append(fonte["url"])
        log(f"[IJSN] {bloco}: {len(achados_fonte)} link(s) de arquivo em {fonte['url']}")
        if not achados_fonte:
            aviso(f"[{bloco}] Nenhum arquivo de dados encontrado em {fonte['url']}. "
                  "O link pode ser gerado por JavaScript ou estar dentro do painel.")
            for src in iframes:
                log(f"   [INFO] Painel/iframe na página: {src}")
        candidatos.extend(achados_fonte)

    if not urls_ok:
        raise RuntimeError("nenhuma das páginas de origem pôde ser aberta")

    achados, vistos = [], set()
    for it in candidatos:
        if it["url"] not in vistos:
            vistos.add(it["url"])
            achados.append(it)
    log(f"[IJSN] {bloco}: {len(achados)} arquivo(s) de dados no total")
    for it in achados:
        log(f"   - {it['texto'] or '(sem texto)'} -> {it['url']} [{it['motivo']}]")
    return " | ".join(urls_ok), achados


# ---------------------------------------------------------------------------
# Download e conversão
# ---------------------------------------------------------------------------

def detectar_formato(caminho, ext_hint=None):
    with open(caminho, "rb") as f:
        inicio = f.read(1024)
    if inicio.startswith(b"PK"):
        with zipfile.ZipFile(caminho) as z:
            nomes = z.namelist()
        if any(n.startswith("xl/") for n in nomes):
            return "xlsx"
        if "content.xml" in nomes and "mimetype" in nomes:
            return "ods"
        return "zip"
    if inicio.startswith(b"\xd0\xcf\x11\xe0"):
        return "xls"
    if b"%PDF" in inicio[:16]:
        return "pdf"
    if inicio.lstrip().lower().startswith((b"<!doctype", b"<html", b"<?xml", b"<head")):
        return "html"
    return "csv" if ext_hint == ".csv" else "desconhecido"


def nome_do_arquivo(resp, url, formato):
    cd = resp.headers.get("Content-Disposition", "")
    m = re.search(r"filename\*=(?:UTF-8'')?([^;]+)|filename=\"?([^\";]+)\"?", cd, flags=re.I)
    nome = unquote((m.group(1) or m.group(2)).strip().strip('"')) if m else ""
    if not nome:
        partes = [p for p in unquote(urlparse(url).path).split("/") if p and p not in ("download", "export", "uc")]
        nome = partes[-1] if partes else "planilha"
    raiz, ext = os.path.splitext(nome)
    ext_certa = {"xlsx": ".xlsx", "xls": ".xls", "ods": ".ods", "csv": ".csv", "zip": ".zip",
                 "pdf": ".pdf"}.get(formato, ext)
    return nome_seguro(raiz) + (ext_certa or ext).lower()


def baixar(url, pasta_tmp):
    caminho = os.path.join(pasta_tmp, "download.bin")
    sha = hashlib.sha256()
    with requests.get(url, headers=HEADERS_HTTP, timeout=180, stream=True, allow_redirects=True) as r:
        r.raise_for_status()
        with open(caminho, "wb") as f:
            for chunk in r.iter_content(1 << 20):
                if chunk:
                    f.write(chunk)
                    sha.update(chunk)
        return caminho, sha.hexdigest(), r


def ler_abas(caminho, formato):
    """Devolve {nome_da_aba: DataFrame bruto (sem cabeçalho inferido)}."""
    if formato == "csv":
        for enc in ("utf-8-sig", "latin-1"):
            try:
                with open(caminho, encoding=enc) as f:
                    amostra = f.read(4096)
                sep = max([";", ",", "\t"], key=amostra.count)
                return {"csv": pd.read_csv(caminho, sep=sep, header=None, dtype=str, encoding=enc,
                                           keep_default_na=False)}
            except UnicodeDecodeError:
                continue
    engine = {"xlsx": "openpyxl", "xls": "xlrd", "ods": "odf"}[formato]
    return pd.read_excel(caminho, sheet_name=None, header=None, dtype=str, engine=engine)


def converter_para_csv(caminho_original, formato, pasta_tabelas):
    """Converte cada aba em CSV. Remove CSVs antigos do mesmo arquivo (abas podem ter sido renomeadas)."""
    radical = nome_seguro(os.path.splitext(os.path.basename(caminho_original))[0])
    for antigo in glob.glob(os.path.join(pasta_tabelas, f"{radical}__*.csv")):
        os.remove(antigo)

    resumo = []
    for aba, df in ler_abas(caminho_original, formato).items():
        df = df.replace(r"^\s*$", pd.NA, regex=True).dropna(how="all").dropna(axis=1, how="all")
        if df.empty:
            continue
        destino = os.path.join(pasta_tabelas, f"{radical}__{nome_seguro(aba, 60)}.csv")
        df.to_csv(destino, index=False, header=False, encoding="utf-8-sig")
        resumo.append({"aba": str(aba), "csv": os.path.basename(destino), "linhas": len(df), "colunas": df.shape[1]})
    return resumo


def extrair_tabelas_pdf(caminho_pdf, pasta_tabelas):
    """Extrai as tabelas de um PDF (boletins) para CSV: <arquivo>__p<página>_t<n>.csv"""
    import pdfplumber

    radical = nome_seguro(os.path.splitext(os.path.basename(caminho_pdf))[0])
    for antigo in glob.glob(os.path.join(pasta_tabelas, f"{radical}__*.csv")):
        os.remove(antigo)
    resumo = []
    with pdfplumber.open(caminho_pdf) as pdf:
        for n_pag, pagina in enumerate(pdf.pages, start=1):
            for n_tab, tabela in enumerate(pagina.extract_tables() or [], start=1):
                linhas = [[limpar_texto(c) for c in linha] for linha in tabela if any(limpar_texto(c) for c in linha)]
                if len(linhas) < 2:
                    continue
                df = pd.DataFrame(linhas).replace("", pd.NA).dropna(axis=1, how="all")
                destino = os.path.join(pasta_tabelas, f"{radical}__p{n_pag:02d}_t{n_tab}.csv")
                df.to_csv(destino, index=False, header=False, encoding="utf-8-sig")
                resumo.append({"aba": f"página {n_pag}, tabela {n_tab}", "csv": os.path.basename(destino),
                               "linhas": len(df), "colunas": df.shape[1]})
    return resumo


def converter(caminho, formato, pasta_tabelas):
    if formato == "pdf":
        return extrair_tabelas_pdf(caminho, pasta_tabelas)
    return converter_para_csv(caminho, formato, pasta_tabelas)


def extrair_planilhas_do_zip(caminho_zip, pasta_destino):
    extraidos = []
    with zipfile.ZipFile(caminho_zip) as z:
        for info in z.infolist():
            ext = os.path.splitext(info.filename.lower())[1]
            if info.is_dir() or ext not in (".xlsx", ".xlsm", ".xls", ".ods", ".csv"):
                continue
            destino = os.path.join(pasta_destino, nome_seguro(os.path.splitext(os.path.basename(info.filename))[0]) + ext)
            with z.open(info) as src, open(destino, "wb") as dst:  # nome próprio: evita caminhos do zip
                shutil.copyfileobj(src, dst)
            extraidos.append(destino)
    return extraidos


# ---------------------------------------------------------------------------
# Processamento por bloco
# ---------------------------------------------------------------------------

def processar_arquivo(item, p, controle):
    url = item["url"]
    reg = controle["arquivos"].get(url)
    if (reg and reg.get("formato") == "pdf" and not IGNORAR_CHECKPOINT
            and os.path.exists(os.path.join(p["originais"], reg.get("arquivo", "")))):
        log(f"   -> [CHECKPOINT] {reg['arquivo']} já coletado.")
        return False

    with tempfile.TemporaryDirectory() as tmp:
        caminho, sha, resp = baixar(url, tmp)
        formato = detectar_formato(caminho, extensao(url))
        if formato in ("html", "desconhecido"):
            raise ValueError(f"o link não devolveu uma planilha (formato: {formato})")

        nome = nome_do_arquivo(resp, url, formato)
        destino = os.path.join(p["originais"], nome)
        if reg and reg.get("sha256") == sha and os.path.exists(destino) and not IGNORAR_CHECKPOINT:
            log(f"   -> [SEM ALTERAÇÃO] {nome}")
            return False

        if reg and reg.get("sha256") != sha:
            anterior = os.path.join(p["originais"], reg.get("arquivo", ""))
            if reg.get("arquivo") and os.path.exists(anterior):
                data_ant = (reg.get("coletado_em") or "sem-data")[:10]
                shutil.move(anterior, os.path.join(p["versoes"], f"{data_ant}_{reg['arquivo']}"))
                log(f"   [VERSÃO] {reg['arquivo']} mudou; versão de {data_ant} guardada em versoes/")

        shutil.copyfile(caminho, destino)

    planilhas = extrair_planilhas_do_zip(destino, p["originais"]) if formato == "zip" else [destino]
    abas = []
    for plan in planilhas:
        fmt = detectar_formato(plan, os.path.splitext(plan)[1])
        abas.extend(converter(plan, fmt, p["tabelas"]))

    controle["arquivos"][url] = {
        "texto_link": item["texto"],
        "url_pagina_link": item["url_original"],
        "fonte": item.get("fonte", ""),
        "arquivo": nome,
        "formato": formato,
        "sha256": sha,
        "tamanho_bytes": os.path.getsize(destino),
        "abas": abas,
        "coletado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    log(f"   [OK] {nome} ({formato}) -> {len(abas)} {'tabela(s)' if formato == 'pdf' else 'aba(s)'} em CSV")
    return True


def reconverter(bloco):
    p = pastas(bloco)
    total = 0
    for plan in sorted(glob.glob(os.path.join(p["originais"], "*"))):
        fmt = detectar_formato(plan, os.path.splitext(plan)[1])
        if fmt in ("xlsx", "xls", "ods", "csv", "pdf"):
            total += len(converter(plan, fmt, p["tabelas"]))
    log(f"[IJSN] {bloco}: {total} aba(s) reconvertida(s) a partir dos originais.")
    gerar_catalogo(bloco)
    gerar_json_consolidado(bloco)


def gerar_catalogo(bloco):
    """dados/ijsn/<bloco>/ijsn_<bloco>_catalogo.csv: um arquivo coletado por linha, com suas tabelas."""
    p = pastas(bloco)
    controle = carregar_json(p["controle"], {"arquivos": {}})
    linhas = []
    for url, reg in sorted(controle.get("arquivos", {}).items(), key=lambda kv: kv[1].get("arquivo", "")):
        linhas.append({
            "titulo_ou_link": reg.get("texto_link", ""),
            "arquivo_original": f"originais/{reg.get('arquivo', '')}",
            "formato": reg.get("formato", ""),
            "tabelas_csv": len(reg.get("abas", [])),
            "lista_csv": "; ".join(f"tabelas/{a['csv']}" for a in reg.get("abas", [])),
            "coletado_em": reg.get("coletado_em", ""),
            "fonte": reg.get("fonte", ""),
            "url": url,
        })
    if linhas:
        pd.DataFrame(linhas).to_csv(os.path.join(p["base"], f"ijsn_{bloco}_catalogo.csv"),
                                    index=False, encoding="utf-8-sig")


# ---------------------------------------------------------------------------
# JSON consolidado (todas as tabelas do painel num arquivo só, para uso em app)
# ---------------------------------------------------------------------------

LIMITE_REGISTROS_JSON = 50_000
RE_NUM_BR = re.compile(r"^-?\d{1,3}(\.\d{3})+(,\d+)?$|^-?\d+,\d+$")
RE_NUM_PONTO = re.compile(r"^-?\d+(\.\d+)?([eE][-+]?\d+)?$")


def converter_valor(txt, origem):
    """Texto da célula -> número quando for inequívoco; senão mantém o texto. Vazio -> None."""
    t = limpar_texto(txt)
    if t == "" or t.lower() in ("nan", "none", "-", "–", "—", "..."):
        return None if t.lower() in ("", "nan", "none") else t
    num = None
    if RE_NUM_BR.match(t) and not (origem in ("xlsx", "xls", "ods") and "," not in t):
        num = float(t.replace(".", "").replace(",", "."))      # padrão brasileiro: 1.234,5 / 61,4 / 210.300
    elif RE_NUM_PONTO.match(t):
        num = float(t)                                           # células numéricas do Excel: 8.1 / 30000.0
    if num is None:
        return t
    return int(num) if num.is_integer() and abs(num) < 1e15 else round(num, 6)


def eh_texto(v):
    return isinstance(v, str) and v.strip() != ""


def estruturar_tabela(caminho_csv, origem):
    """
    Lê o CSV bruto de uma aba/tabela e identifica:
      titulo   linhas iniciais com uma única célula (ex.: 'Tabela 1 – População em pobreza')
      colunas  primeira linha seguinte com maioria de textos
      notas    linhas finais com uma única célula (ex.: 'Fonte: IBGE')
    """
    bruto = pd.read_csv(caminho_csv, header=None, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    linhas = [[limpar_texto(c) for c in r] for r in bruto.values.tolist()]
    linhas = [r for r in linhas if any(r)]
    titulo, notas = [], []
    largura = max((sum(1 for c in r if c) for r in linhas), default=0)
    if largura <= 1:  # tabela de uma coluna só: não há como separar título de dados
        linhas_titulo = False
    else:
        linhas_titulo = True
    while linhas_titulo and linhas and sum(1 for c in linhas[0] if c) == 1 and len(linhas) > 2:
        titulo.append(next(c for c in linhas[0] if c))
        linhas.pop(0)
    while linhas_titulo and linhas and sum(1 for c in linhas[-1] if c) == 1 and len(linhas) > 2:
        notas.insert(0, next(c for c in linhas[-1] if c))
        linhas.pop()
    if not linhas:
        return None

    primeira = linhas[0]
    preenchidas = [c for c in primeira if c]
    textos = [c for c in preenchidas if not isinstance(converter_valor(c, origem), (int, float))]
    tem_cabecalho = len(linhas) > 1 and preenchidas and len(textos) >= max(1, len(preenchidas) / 2)

    if tem_cabecalho:
        cab, corpo = primeira, linhas[1:]
    else:
        cab, corpo = [""] * len(primeira), linhas
    colunas, usados = [], set()
    for i, c in enumerate(cab):
        nome = c or (f"coluna_{i + 1}" if i else "item")
        base, n = nome, 2
        while nome in usados:
            nome = f"{base} ({n})"
            n += 1
        usados.add(nome)
        colunas.append(nome)

    registros_tab = [
        {colunas[i]: converter_valor(v, origem) for i, v in enumerate(r[: len(colunas)])}
        for r in corpo
    ]
    return {"titulo": " | ".join(titulo), "colunas": colunas, "registros": registros_tab, "notas": notas}


def gerar_json_consolidado(bloco):
    """dados/ijsn/<bloco>/ijsn_<bloco>_consolidado.json"""
    p = pastas(bloco)
    controle = carregar_json(p["controle"], {"arquivos": {}})
    arquivos, total_tabelas, csv_usados = [], 0, set()

    for url, reg in sorted(controle.get("arquivos", {}).items(), key=lambda kv: kv[1].get("arquivo", "")):
        origem = reg.get("formato", "")
        tabelas = []
        for aba in reg.get("abas", []):
            caminho = os.path.join(p["tabelas"], aba["csv"])
            if not os.path.exists(caminho):
                continue
            csv_usados.add(aba["csv"])
            try:
                est = estruturar_tabela(caminho, origem)
            except Exception as e:
                log(f"   [AVISO] Não foi possível estruturar {aba['csv']}: {e}")
                continue
            if not est:
                continue
            item = {"nome": aba["aba"], "csv": f"tabelas/{aba['csv']}", "titulo": est["titulo"],
                    "colunas": est["colunas"], "total_registros": len(est["registros"])}
            if len(est["registros"]) > LIMITE_REGISTROS_JSON:
                item["registros"] = None
                item["observacao"] = "Tabela grande: use o arquivo indicado em 'csv'."
            else:
                item["registros"] = est["registros"]
            item["notas"] = est["notas"]
            tabelas.append(item)
        total_tabelas += len(tabelas)
        arquivos.append({
            "titulo": reg.get("texto_link", ""),
            "arquivo_original": f"originais/{reg.get('arquivo', '')}",
            "formato": origem,
            "fonte": reg.get("fonte", ""),
            "url": url,
            "coletado_em": reg.get("coletado_em", ""),
            "tabelas": tabelas,
        })

    if not arquivos:
        log(f"[IJSN] {bloco}: nada coletado ainda; JSON consolidado não gerado.")
        return
    consolidado = {
        "metadados": {
            "painel": BLOCOS[bloco]["titulo"],
            "bloco": bloco,
            "fontes": sorted({a["fonte"] for a in arquivos if a["fonte"]} or {BLOCOS[bloco].get("url", "")}),
            "total_arquivos": len(arquivos),
            "total_tabelas": total_tabelas,
            "observacoes": [
                "Cada arquivo coletado traz suas tabelas; cada tabela tem colunas e registros (uma linha = um objeto).",
                "Números foram convertidos quando inequívocos; demais valores ficam como texto.",
                "'titulo' e 'notas' vêm das linhas de título e de rodapé (fonte, notas) da própria tabela.",
                "Tabelas extraídas de PDF podem ter colunas juntadas ou partidas: confira com o original antes de publicar.",
            ],
        },
        "arquivos": arquivos,
    }
    caminho = os.path.join(p["base"], f"ijsn_{bloco}_consolidado.json")
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(consolidado, f, ensure_ascii=False, separators=(",", ":"))
    log(f"[IJSN] {bloco}: JSON consolidado com {len(arquivos)} arquivo(s) e {total_tabelas} tabela(s) "
        f"-> {caminho} ({os.path.getsize(caminho) / 1024:.0f} KB)")



def processar_bloco(bloco):
    p = pastas(bloco)
    controle = carregar_json(p["controle"], {"bloco": bloco, "titulo": BLOCOS[bloco]["titulo"], "arquivos": {}})
    controle.setdefault("arquivos", {})

    try:
        url_pagina, achados = localizar_planilhas(bloco)
    except Exception as e:
        aviso(f"[{bloco}] Falha ao abrir a página: {e}")
        return 1
    if MODO_EXECUCAO == "teste_rapido":
        achados = achados[:1]

    erros, mudou = 0, False
    for item in achados:
        try:
            mudou |= processar_arquivo(item, p, controle)
        except Exception as e:
            erros += 1
            aviso(f"[{bloco}] {item['texto'] or item['url']}: {e}")

    if mudou:
        controle["url_pagina"] = url_pagina
        controle["ultima_mudanca"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        salvar_json(p["controle"], controle)
    gerar_catalogo(bloco)
    gerar_json_consolidado(bloco)
    return erros


def main():
    if BLOCO_IJSN != "todos" and BLOCO_IJSN not in BLOCOS:
        raise SystemExit(f"BLOCO_IJSN inválido: {BLOCO_IJSN}. Use 'todos' ou um de: {', '.join(BLOCOS)}")
    if MODO_EXECUCAO not in ("mensal", "historico_completo", "teste_rapido", "apenas_tabular"):
        raise SystemExit(f"MODO_EXECUCAO inválido: {MODO_EXECUCAO}")

    blocos = list(BLOCOS) if BLOCO_IJSN == "todos" else [BLOCO_IJSN]
    log(f"[IJSN] Modo={MODO_EXECUCAO} | Blocos: {', '.join(blocos)}")
    erros = 0
    for b in blocos:
        if MODO_EXECUCAO == "apenas_tabular":
            reconverter(b)
        else:
            erros += processar_bloco(b)
    log(f"[IJSN] Fim. Erros: {erros}.")


if __name__ == "__main__":
    main()
