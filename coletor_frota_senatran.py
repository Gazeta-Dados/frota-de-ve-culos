"""
Coletor da Frota de Veículos (Senatran / Ministério dos Transportes).

Varre as páginas anuais "frota-de-veiculos-AAAA", identifica os arquivos mensais
(XLS, XLSX, CSV ou ZIP), baixa, filtra o Espírito Santo nas tabelas municipais e
grava séries em formato longo dentro de dados/, separadas por bloco:

  uf_tipo         Frota por UF e tipo de veículo (todas as UFs, para comparar ES x Brasil)
  municipio_tipo  Frota por município e tipo de veículo (apenas ES)
  combustivel     Frota por UF/município e combustível (apenas ES quando houver município)
  ano_fabricacao  Frota por UF/município e ano de fabricação (apenas ES quando houver município)
  marca_modelo    Frota por município, marca, modelo e combustível (apenas ES, série compactada .csv.gz)
                  + tabela pronta dados/frota_marca_modelo_cidades_es.csv (último mês, por cidade)

Variáveis de ambiente:
  BLOCO_FROTA            'todos' (padrão) ou um dos blocos acima
  MODO_EXECUCAO          'mensal' (padrão), 'historico_completo', 'teste_rapido', 'apenas_tabular'
  IGNORAR_CHECKPOINT     'true' para baixar de novo arquivos já coletados
  ANO_INICIAL_HISTORICO  primeiro ano no modo historico_completo (padrão 2020)
  URL_BASE_FROTA         modelo da URL anual, com {ano} (padrão: página do gov.br)
"""

import os
import re
import sys
import glob
import json
import shutil
import hashlib
import zipfile
import tempfile
import unicodedata
from itertools import islice
from datetime import datetime
from collections import defaultdict
from urllib.parse import urljoin, urlparse, unquote

import requests
import pandas as pd
from bs4 import BeautifulSoup

# ---------------------------------------------------------------------------
# Configuração
# ---------------------------------------------------------------------------

MODO_EXECUCAO = os.getenv("MODO_EXECUCAO", "mensal").strip().lower()
IGNORAR_CHECKPOINT = os.getenv("IGNORAR_CHECKPOINT", "false").strip().lower() == "true"
BLOCO_FROTA = os.getenv("BLOCO_FROTA", "todos").strip().lower()
ANO_ALVO = int(os.getenv("ANO_ALVO", "0") or 0)
MES_ALVO = int(os.getenv("MES_ALVO", "0") or 0)
WORKER = os.getenv("FROTA_WORKER", "false").lower() == "true"
ANO_INICIAL_HISTORICO = int(os.getenv("ANO_INICIAL_HISTORICO", "2020") or 2020)
URL_BASE_FROTA = os.getenv(
    "URL_BASE_FROTA",
    "https://www.gov.br/transportes/pt-br/assuntos/transito/conteudo-Senatran/frota-de-veiculos-{ano}",
)

AGORA = datetime.now()
ANO_ATUAL = AGORA.year
MES_ATUAL = AGORA.month

PASTA_DADOS = os.getenv("PASTA_DADOS", "dados")
os.makedirs(PASTA_DADOS, exist_ok=True)

FONTE = "Senatran / Ministério dos Transportes - Frota de Veículos"

BLOCOS = {
    "uf_tipo": {
        "titulo": "Frota por UF e Tipo de Veículo",
        "compactar_serie": False,
        "top_resumo": None,
    },
    "municipio_tipo": {
        "titulo": "Frota por Município e Tipo de Veículo",
        "compactar_serie": False,
        "top_resumo": None,
    },
    "combustivel": {
        "titulo": "Frota por UF, Município e Combustível",
        "compactar_serie": False,
        "top_resumo": None,
    },
    "ano_fabricacao": {
        "titulo": "Frota por UF, Município e Ano de Fabricação",
        "compactar_serie": False,
        "top_resumo": None,
    },
    "marca_modelo": {
        "titulo": "Frota por Município, Marca, Modelo e Combustível",
        "compactar_serie": True,
        "top_resumo": 100,
    },
}

HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
}

MESES_COMPLETOS = {
    "janeiro": 1, "fevereiro": 2, "marco": 3, "abril": 4, "maio": 5, "junho": 6,
    "julho": 7, "agosto": 8, "setembro": 9, "outubro": 10, "novembro": 11, "dezembro": 12,
}
MESES_ABREV = {
    "jan": 1, "fev": 2, "mar": 3, "abr": 4, "mai": 5, "jun": 6,
    "jul": 7, "ago": 8, "set": 9, "out": 10, "nov": 11, "dez": 12,
}

EXTENSOES_ACEITAS = (".xlsx", ".xls", ".csv", ".zip", ".ods")
PREFERENCIA_FORMATO = {".xlsx": 0, ".csv": 1, ".xls": 2, ".zip": 3, ".ods": 4}

TAGS_CONTEXTO_MES = {"h1", "h2", "h3", "h4", "h5", "h6", "strong", "b", "button",
                     "summary", "span", "p", "dt", "li", "div", "a", "th", "td", "em"}

VALORES_UF_ES = {"es", "espirito santo"}

PREFIXOS_COLUNA_ID = (
    "uf", "municipio", "cod", "ano", "marca", "modelo", "combust", "cor", "especie",
    "tipo", "nome", "sigla", "descricao", "categoria", "nacionalidade", "regiao", "estado",
    "unidade", "procedencia",
)

# Coluna 'combustivel' (formato longo) ou um combustível por coluna (formato largo)
PREFIXOS_COMBUSTIVEL = ("combust", "gasolina", "alcool", "etanol", "diesel", "flex", "eletric",
                        "gas_natural", "gnv", "hibrid", "querosene", "gasogenio")

COLUNAS_META =["fonte", "bloco", "competencia", "ano_ref", "mes_ref", "escopo", "arquivo_origem", "url_arquivo"]

LIMITE_ALERTA_MB = 90  # o GitHub recusa arquivos acima de 100 MB


# ---------------------------------------------------------------------------
# Utilidades de texto e arquivos
# ---------------------------------------------------------------------------

def limpar_texto(txt):
    if txt is None or (isinstance(txt, float) and pd.isna(txt)):
        return ""
    return re.sub(r"\s+", " ", str(txt)).strip()


def normalizar_chave(txt):
    sem_acento = "".join(
        c for c in unicodedata.normalize("NFD", str(txt or ""))
        if unicodedata.category(c) != "Mn"
    )
    return re.sub(r"\s+", " ", sem_acento).strip().lower()


def texto_para_busca(txt):
    """Normaliza e troca separadores de arquivo/URL por espaço (permite \\b em 'frota_janeiro_2026')."""
    return re.sub(r"[_\-./%]+", " ", normalizar_chave(unquote(str(txt or ""))))


def slug_coluna(txt):
    return re.sub(r"[^a-z0-9]+", "_", normalizar_chave(txt)).strip("_")


def carregar_json(caminho, padrao):
    if os.path.exists(caminho):
        try:
            with open(caminho, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"   [AVISO] Falha ao ler {caminho}: {e}")
    return padrao


def salvar_json(caminho, dados):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    temporario = caminho + ".tmp"
    with open(temporario, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)
    os.replace(temporario, caminho)


def salvar_df_csv(caminho, df):
    os.makedirs(os.path.dirname(caminho), exist_ok=True)
    destino = caminho
    caminho = caminho + ".tmp.gz" if destino.endswith(".gz") else caminho + ".tmp"
    if destino.endswith(".gz"):
        # mtime=0 deixa o .gz idêntico quando o conteúdo não muda (evita commits vazios)
        df.to_csv(caminho, index=False, encoding="utf-8",
                  compression={"method": "gzip", "mtime": 0})
    else:
        df.to_csv(caminho, index=False, encoding="utf-8-sig")
    os.replace(caminho, destino)
    caminho = destino
    tamanho_mb = os.path.getsize(caminho) / (1024 * 1024)
    if tamanho_mb > LIMITE_ALERTA_MB:
        print(f"::warning::{caminho} tem {tamanho_mb:.1f} MB; o GitHub recusa arquivos acima de 100 MB.")


def aviso_actions(msg):
    print(f"::warning::{msg}")


# ---------------------------------------------------------------------------
# Datas (mês/ano) a partir de títulos, nomes de arquivo e cabeçalhos
# ---------------------------------------------------------------------------

def extrair_mes(texto):
    t = texto_para_busca(texto)
    m = re.search(r"\b(" + "|".join(MESES_COMPLETOS) + r")\b", t)
    if m:
        return MESES_COMPLETOS[m.group(1)]
    m = re.search(r"\b(" + "|".join(MESES_ABREV) + r")\s*(20\d{2}|\d{2})\b", t)
    if m:
        return MESES_ABREV[m.group(1)]
    return None


def extrair_ano(texto):
    m = re.search(r"\b(20\d{2})\b", texto_para_busca(texto))
    return int(m.group(1)) if m else None


def mes_de_cabecalho(texto):
    """Reconhece cabeçalhos curtos como 'Janeiro', 'Janeiro de 2026', 'Fevereiro/2026'."""
    t = texto_para_busca(texto)
    m = re.fullmatch(r"(" + "|".join(MESES_COMPLETOS) + r")(?:\s+de)?(?:\s+(20\d{2}))?", t)
    return MESES_COMPLETOS[m.group(1)] if m else None


# ---------------------------------------------------------------------------
# Localização dos arquivos na página anual
# ---------------------------------------------------------------------------

def extensao_url(url):
    low = unquote(url).lower().split("?")[0]
    for ext in sorted(EXTENSOES_ACEITAS, key=len, reverse=True):
        if low.endswith(ext) or f"{ext}/" in low:
            return ext
    return None


def nome_arquivo(url):
    partes = [p for p in unquote(urlparse(url).path).split("/") if p]
    while partes and partes[-1].lower() in ("view", "@@download", "file", "download", "@@display-file"):
        partes.pop()
    return partes[-1] if partes else url


def url_para_download(url):
    return url[: -len("/view")] if url.rstrip("/").endswith("/view") else url


def classificar_bloco(texto):
    t = texto_para_busca(texto)
    if "fabricac" in t or re.search(r"\bano fab", t):
        return "ano_fabricacao"
    if "marca" in t:
        return "marca_modelo"
    if "combust" in t:
        return "combustivel"
    # Não confundir restrições e tipos de eixos com a tabela principal por tipo.
    if any(p in t for p in ("restric", "especie", "eixos")):
        return None
    if "munic" in t and "tipo" in t:
        return "municipio_tipo"
    if "tipo" in t:
        return "uf_tipo"
    return None


def localizar_arquivos_ano(ano):
    url_pagina = URL_BASE_FROTA.format(ano=ano)
    try:
        resp = requests.get(url_pagina, headers=HEADERS_HTTP, timeout=60)
        if resp.status_code == 404:
            print(f"[FROTA] Página de {ano} não existe (404): {url_pagina}")
            return []
        resp.raise_for_status()
    except Exception as e:
        aviso_actions(f"Falha ao abrir a página de {ano} ({url_pagina}): {e}")
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    itens = []
    nao_classificados = []
    vistos = set()
    mes_contexto = None

    # Percorre o HTML na ordem do documento: cabeçalhos de mês definem o contexto dos links seguintes
    for el in soup.find_all(True):
        href = el.get("href") if el.name == "a" else None
        full_url = urljoin(url_pagina, href.strip()) if href else None
        ext = extensao_url(full_url) if full_url else None

        if not ext:
            if el.name in TAGS_CONTEXTO_MES:
                txt = limpar_texto(el.get_text(" ", strip=True))
                if 4 <= len(txt) <= 30:
                    mes_cab = mes_de_cabecalho(txt)
                    if mes_cab:
                        mes_contexto = mes_cab
            continue

        if full_url in vistos:
            continue
        vistos.add(full_url)

        titulo = limpar_texto(el.get_text(" ", strip=True))
        arquivo = nome_arquivo(full_url)
        bloco = classificar_bloco(f"{titulo} {arquivo}")
        if not bloco:
            nao_classificados.append(f"{titulo or arquivo} ({full_url})")
            continue

        mes = extrair_mes(f"{titulo} {arquivo}") or extrair_mes(urlparse(full_url).path) or mes_contexto
        ano_arq = extrair_ano(f"{titulo} {arquivo}") or extrair_ano(urlparse(full_url).path) or ano
        if not mes:
            print(f"   [AVISO] Mês não identificado, ignorando: {titulo or arquivo} ({full_url})")
            continue

        itens.append({
            "bloco": bloco,
            "ano": ano_arq,
            "mes_num": mes,
            "competencia": f"{ano_arq:04d}-{mes:02d}",
            "titulo": titulo or arquivo,
            "arquivo": arquivo,
            "ext": ext,
            "url": full_url,
        })

    print(f"[FROTA] {ano}: {len(itens)} arquivos classificados em {url_pagina}.")
    for nc in nao_classificados:
        print(f"   [INFO] Link de planilha sem bloco reconhecido: {nc}")
    return itens


def deduplicar_formatos(itens):
    """Se o mesmo arquivo aparece em vários formatos (xlsx e csv, p.ex.), mantém só o preferido."""
    por_base = {}
    for it in itens:
        base = re.sub(r"\.(xlsx|xls|csv|zip|ods)$", "", it["arquivo"].lower())
        base = f"{it['competencia']}|{texto_para_busca(base)}"
        atual = por_base.get(base)
        if atual is None or PREFERENCIA_FORMATO[it["ext"]] < PREFERENCIA_FORMATO[atual["ext"]]:
            por_base[base] = it
    return list(por_base.values())


def anos_alvo():
    if ANO_ALVO:
        return [ANO_ALVO]
    if MODO_EXECUCAO == "historico_completo":
        return list(range(ANO_INICIAL_HISTORICO, ANO_ATUAL + 1))
    # A Senatran publica com 1 a 2 meses de atraso: no 1º trimestre, olha também o ano anterior
    if MES_ATUAL <= 3:
        return [ANO_ATUAL - 1, ANO_ATUAL]
    return [ANO_ATUAL]


# ---------------------------------------------------------------------------
# Download e leitura das planilhas
# ---------------------------------------------------------------------------

def baixar_arquivo(url, pasta_tmp):
    caminho = os.path.join(pasta_tmp, "download.bin")
    sha = hashlib.sha256()
    with requests.get(url_para_download(url), headers=HEADERS_HTTP, timeout=180, stream=True) as r:
        r.raise_for_status()
        with open(caminho, "wb") as f:
            for chunk in r.iter_content(chunk_size=1 << 20):
                if chunk:
                    f.write(chunk)
                    sha.update(chunk)
    return caminho, sha.hexdigest()


def detectar_formato(caminho):
    with open(caminho, "rb") as f:
        inicio = f.read(512)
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
    if inicio.lstrip().lower().startswith((b"<!doctype", b"<html", b"<?xml")):
        return "html"
    return "csv"


def eh_coluna_chave(valor_norm):
    """Célula de cabeçalho curta e exata (evita confundir títulos como 'Frota por UF, Município e ...')."""
    v = re.sub(r"[^a-z0-9 ]+", " ", valor_norm).strip()
    v = re.sub(r"\s+", " ", v)
    return (
        v in ("uf", "sigla uf", "estado", "unidade da federacao", "unidade federativa", "unidade federacao",
              "grandes regioes e unidades da federacao")
        or re.fullmatch(r"(nome (do )?)?municipios?( \w+)?", v) is not None and " e " not in f" {v} "
    )


def eh_linha_cabecalho(celulas_norm):
    """Linha de cabeçalho: tem UF/Município como célula exata e não é a linha de título ('Frota por ...')."""
    preenchidas = [c for c in celulas_norm if c]
    if len(preenchidas) < 2 or any("frota" in c for c in preenchidas):
        return False
    return any(eh_coluna_chave(c) for c in preenchidas)


def nomes_colunas(valores):
    nomes = []
    for i, v in enumerate(valores):
        s = slug_coluna(v) if v is not None and not (isinstance(v, float) and pd.isna(v)) else ""
        if s == "grandes_regioes_e_unidades_da_federacao":
            s = "uf"
        s = s or f"coluna_{i + 1}"
        base, n = s, 2
        while s in nomes:
            s = f"{base}_{n}"
            n += 1
        nomes.append(s)
    return nomes


def achar_coluna(colunas, testes):
    for c in colunas:
        if any(t(c) for t in testes):
            return c
    return None


def coluna_uf(colunas):
    return achar_coluna(colunas, [
        lambda c: c in ("uf", "sigla_uf", "estado", "unidade_da_federacao", "unidade_federativa", "unidade_federacao"),
        lambda c: c.startswith("uf_"),
    ])


def coluna_municipio(colunas):
    return achar_coluna(colunas, [lambda c: c.startswith("municipio")])


def definir_escopo(colunas):
    """Tabelas com município ficam só com o ES; tabelas por UF ficam com o Brasil inteiro."""
    col_mun = coluna_municipio(colunas)
    col_uf = coluna_uf(colunas)
    if col_mun is None:
        return "BR", None
    if col_uf is None:
        raise ValueError("tabela municipal sem coluna de UF; não é possível filtrar o ES com segurança")
    return "ES", col_uf


def aplicar_escopo(df, col_uf):
    if col_uf is None:
        return df
    mascara = df[col_uf].map(lambda v: normalizar_chave(v) in VALORES_UF_ES)
    return df[mascara]


def montar_tabela_excel(bruto):
    """Acha a linha de cabeçalho (a que contém UF/Município) e devolve a tabela a partir dela."""
    idx_cab = None
    for i in range(min(40, len(bruto))):
        vals = [normalizar_chave(v) for v in bruto.iloc[i].tolist() if pd.notna(v) and str(v).strip()]
        if eh_linha_cabecalho(vals):
            idx_cab = i
            break
    if idx_cab is None:
        return None
    df = bruto.iloc[idx_cab + 1:].copy()
    df.columns = nomes_colunas(bruto.iloc[idx_cab].tolist())
    df = df.dropna(how="all")
    vazias = [c for c in df.columns if c.startswith("coluna_") and df[c].isna().all()]
    return df.drop(columns=vazias).reset_index(drop=True)


def detectar_cabecalho_csv(caminho):
    for encoding in ("utf-8-sig", "latin-1"):
        try:
            with open(caminho, "r", encoding=encoding) as f:
                linhas = list(islice(f, 40))
        except UnicodeDecodeError:
            continue
        for i, linha in enumerate(linhas):
            sep = max([";", ",", "\t", "|"], key=linha.count)
            celulas = [normalizar_chave(c.strip().strip('"')) for c in linha.split(sep)]
            if eh_linha_cabecalho(celulas):
                return encoding, sep, i
    return None


def ler_csv(caminho, origem):
    cab = detectar_cabecalho_csv(caminho)
    if not cab:
        print(f"   [AVISO] Cabeçalho com UF/Município não encontrado em {origem}; ignorado.")
        return
    encoding, sep, idx = cab
    partes = []
    col_uf = escopo = None
    leitor = pd.read_csv(
        caminho, sep=sep, encoding=encoding, encoding_errors="replace", skiprows=idx,
        header=0, dtype=str, chunksize=200_000, on_bad_lines="skip",
    )
    for i, bloco in enumerate(leitor):
        bloco.columns = nomes_colunas(list(bloco.columns))
        if i == 0:
            escopo, col_uf = definir_escopo(bloco.columns)
        partes.append(aplicar_escopo(bloco, col_uf))
    if partes:
        yield origem, pd.concat(partes, ignore_index=True), escopo


def ler_tabelas(caminho, formato, origem):
    """Gera (origem, DataFrame já filtrado, escopo) para cada tabela útil do arquivo."""
    if formato == "zip":
        with zipfile.ZipFile(caminho) as z, tempfile.TemporaryDirectory() as tmp:
            for n, info in enumerate(z.infolist()):
                ext = os.path.splitext(info.filename.lower())[1]
                if info.is_dir() or ext not in (".csv", ".txt", ".xls", ".xlsx", ".ods"):
                    continue
                destino = os.path.join(tmp, f"membro_{n}{ext}")  # nome próprio: evita caminhos do zip
                with z.open(info) as src, open(destino, "wb") as dst:
                    shutil.copyfileobj(src, dst)
                yield from ler_tabelas(destino, detectar_formato(destino), f"{origem}/{info.filename}")
        return

    if formato == "xlsx":
        # Filtra o ES durante a leitura XML; não materializa milhões de linhas nacionais.
        from openpyxl import load_workbook
        with open(caminho, "rb") as entrada:
            workbook = load_workbook(entrada, read_only=True, data_only=True)
            try:
                for aba in workbook:
                    linhas = aba.iter_rows(values_only=True)
                    colunas = None
                    for linha in islice(linhas, 40):
                        if eh_linha_cabecalho([normalizar_chave(v) for v in linha if v is not None]):
                            colunas = nomes_colunas(linha)
                            break
                    if colunas is None:
                        continue
                    escopo, col_uf = definir_escopo(colunas)
                    indice_uf = colunas.index(col_uf) if col_uf else None
                    lote = []
                    for linha in linhas:
                        if not any(v is not None for v in linha):
                            continue
                        if indice_uf is not None and normalizar_chave(linha[indice_uf]) not in VALORES_UF_ES:
                            continue
                        lote.append(linha)
                        if len(lote) == 25000:
                            yield f"{origem}#{aba.title}", pd.DataFrame(lote, columns=colunas), escopo
                            lote = []
                    if lote:
                        yield f"{origem}#{aba.title}", pd.DataFrame(lote, columns=colunas), escopo
            finally:
                workbook.close()
        return

    if formato in ("xls", "ods"):
        engine = {"xlsx": "openpyxl", "xls": "xlrd", "ods": "odf"}[formato]
        abas = pd.read_excel(caminho, sheet_name=None, header=None, dtype=str, engine=engine)
        for nome_aba, bruto in abas.items():
            df = montar_tabela_excel(bruto)
            if df is None or df.empty:
                continue
            escopo, col_uf = definir_escopo(df.columns)
            yield f"{origem}#{nome_aba}", aplicar_escopo(df, col_uf), escopo
        return

    if formato == "csv":
        yield from ler_csv(caminho, origem)
        return

    raise ValueError(f"formato não suportado: {formato}")


# ---------------------------------------------------------------------------
# Transformação para formato longo
# ---------------------------------------------------------------------------

def para_numero(serie):
    s = serie.astype(str).str.strip()
    s = s.str.replace(r"\.(?=\d{3}(?:\D|$))", "", regex=True).str.replace(",", ".", regex=False)
    return pd.to_numeric(s, errors="coerce")


def separar_colunas(df):
    ids, valores = [], []
    for c in df.columns:
        if c.startswith(PREFIXOS_COLUNA_ID):
            ids.append(c)
            continue
        preenchidos = df[c].dropna()
        preenchidos = preenchidos[preenchidos.astype(str).str.strip() != ""]
        if len(preenchidos) and para_numero(preenchidos).notna().mean() >= 0.6:
            valores.append(c)
        else:
            ids.append(c)
    return ids, valores


def separar_marca_modelo(df):
    """Transforma a coluna 'Marca Modelo' (ex.: 'VW/GOL 1.0') em colunas 'marca' e 'modelo'."""
    df = df.copy()
    col_mm = next((c for c in df.columns if c.startswith("marca_modelo") or c == "marca_e_modelo"), None)
    if col_mm and "marca" not in df.columns and "modelo" not in df.columns:
        partes = df[col_mm].map(limpar_texto).str.split("/", n=1, expand=True)
        posicao = list(df.columns).index(col_mm)
        df.insert(posicao + 1, "marca", partes[0].str.strip())
        df.insert(posicao + 2, "modelo", (partes[1] if partes.shape[1] > 1 else partes[0]).fillna("").str.strip())
    return df


def para_formato_longo(df, item, escopo, origem):
    ids, valores = separar_colunas(df)
    if not valores:
        return pd.DataFrame()
    longo = df.melt(id_vars=ids, value_vars=valores, var_name="categoria", value_name="quantidade")
    longo["quantidade"] = para_numero(longo["quantidade"])
    longo = longo.dropna(subset=["quantidade"])
    longo["quantidade"] = longo["quantidade"].round().astype("Int64")
    for c in ids:
        longo[c] = longo[c].map(limpar_texto)
    meta = {
        "fonte": FONTE,
        "bloco": item["bloco"],
        "competencia": item["competencia"],
        "ano_ref": item["ano"],
        "mes_ref": item["mes_num"],
        "escopo": escopo,
        "arquivo_origem": origem,
        "url_arquivo": item["url"],
    }
    for k, v in meta.items():
        longo[k] = v
    return longo[COLUNAS_META + ids + ["categoria", "quantidade"]]


# ---------------------------------------------------------------------------
# Séries, resumo e controle
# ---------------------------------------------------------------------------

def caminho_controle(bloco):
    return os.path.join(PASTA_DADOS, f"frota_{bloco}_controle.json")


def caminho_serie(bloco, ano):
    ext = ".csv.gz" if BLOCOS[bloco]["compactar_serie"] else ".csv"
    return os.path.join(PASTA_DADOS, f"frota_{bloco}_serie_{ano}{ext}")


def ordenar_colunas(df):
    resto = [c for c in df.columns if c not in COLUNAS_META and c not in ("categoria", "quantidade")]
    return df[[c for c in COLUNAS_META if c in df.columns] + resto + ["categoria", "quantidade"]]


def ordenar_linhas(df):
    chaves = [c for c in df.columns if c not in ("quantidade", "url_arquivo", "fonte")]
    return df.sort_values(chaves, kind="stable", na_position="last").reset_index(drop=True)


def atualizar_serie(bloco, ano, novo):
    caminho = caminho_serie(bloco, ano)
    if os.path.exists(caminho):
        antigo = pd.read_csv(caminho, dtype=str, keep_default_na=False)
        antigo = antigo[~antigo["competencia"].isin(novo["competencia"].unique())]
        antigo["quantidade"] = pd.to_numeric(antigo["quantidade"], errors="coerce").astype("Int64")
        novo = pd.concat([antigo, novo], ignore_index=True)
    for c in novo.columns:
        if c != "quantidade":
            novo[c] = novo[c].fillna("").astype(str)
    final = ordenar_linhas(ordenar_colunas(novo))
    salvar_df_csv(caminho, final)
    print(f"   [SÉRIE] {caminho}: {len(final)} linhas, {final['competencia'].nunique()} competências.")


def eh_linha_total(valores):
    return any(normalizar_chave(v).startswith("total") for v in valores if isinstance(v, str))


def gerar_resumo(bloco):
    arquivos = sorted(glob.glob(os.path.join(PASTA_DADOS, f"frota_{bloco}_serie_*.csv*")))
    if not arquivos:
        print(f"   [RESUMO] {bloco}: nenhuma série encontrada.")
        return
    df = pd.concat([pd.read_csv(a, dtype=str, keep_default_na=False) for a in arquivos], ignore_index=True)
    df["quantidade"] = pd.to_numeric(df["quantidade"], errors="coerce")

    col_uf = coluna_uf(df.columns)
    if col_uf:
        df = df[df[col_uf].map(lambda v: normalizar_chave(v) in VALORES_UF_ES)]
    if df.empty:
        print(f"   [RESUMO] {bloco}: sem linhas do ES.")
        return

    ids = [c for c in df.columns if c not in COLUNAS_META and c not in ("categoria", "quantidade")]
    df = df[~df[ids].apply(lambda r: eh_linha_total(r.tolist()), axis=1)] if ids else df

    dimensoes = [
        c for c in ids
        if c != col_uf and not c.startswith(("municipio", "cod", "uf")) and df[c].astype(str).str.strip().ne("").any()
    ]
    chaves = ["competencia", "ano_ref", "mes_ref"] + dimensoes + ["categoria"]
    resumo = df.groupby(chaves, dropna=False)["quantidade"].sum().reset_index()
    resumo["quantidade"] = resumo["quantidade"].round().astype("Int64")

    top = BLOCOS[bloco]["top_resumo"]
    if top:
        resumo = (resumo.sort_values(["competencia", "quantidade"], ascending=[True, False])
                  .groupby("competencia", group_keys=False).head(top))

    resumo.insert(0, "uf", "ES")
    resumo = resumo.sort_values(["competencia"] + dimensoes + ["categoria"], kind="stable").reset_index(drop=True)

    salvar_df_csv(os.path.join(PASTA_DADOS, f"frota_{bloco}_resumo_es.csv"), resumo)
    salvar_json(os.path.join(PASTA_DADOS, f"frota_{bloco}_resumo_es.json"),
                json.loads(resumo.to_json(orient="records", force_ascii=False)))
    print(f"   [RESUMO] {bloco}: {len(resumo)} linhas em frota_{bloco}_resumo_es.csv")


def gerar_tabela_cidades_marca_modelo():
    """
    Tabela pronta para consulta: frota do último mês por cidade do ES, marca, modelo e combustível.
    Arquivo: dados/frota_marca_modelo_cidades_es.csv
    """
    arquivos = sorted(glob.glob(os.path.join(PASTA_DADOS, "frota_marca_modelo_serie_*.csv*")))
    if not arquivos:
        return
    df = pd.read_csv(arquivos[-1], dtype=str, keep_default_na=False)
    if df.empty:
        return
    df = df[df["competencia"] == df["competencia"].max()].copy()
    df["quantidade"] = pd.to_numeric(df["quantidade"], errors="coerce")

    col_uf = coluna_uf(df.columns)
    if col_uf:
        df = df[df[col_uf].map(lambda v: normalizar_chave(v) in VALORES_UF_ES)]
    col_mun = coluna_municipio(df.columns)
    if col_mun is None:
        print("   [CIDADES] Série de marca/modelo sem coluna de município; tabela por cidade não gerada.")
        return

    # O combustível pode vir numa coluna própria (formato longo) ou como categoria,
    # quando a planilha tem um combustível por coluna (GASOLINA, FLEX, ...).
    col_comb = next((c for c in df.columns if c.startswith("combust")), None)
    cat_norm = df["categoria"].map(normalizar_chave)
    cat_eh_qtd = cat_norm.str.startswith(("qtd", "quantidade", "frota"))
    cat_eh_total = cat_norm.str.startswith("total")
    comb_coluna = df[col_comb].fillna("").str.strip() if col_comb else pd.Series("", index=df.index)

    usa_categoria = (comb_coluna == "") & ~cat_eh_qtd & ~cat_eh_total
    df["combustivel"] = comb_coluna.where(~usa_categoria, df["categoria"].str.replace("_", " ").str.upper())
    # Descarta a coluna TOTAL das planilhas largas (senão a frota seria contada duas vezes)
    if usa_categoria.any():
        df = df[~((comb_coluna == "") & cat_eh_total)]

    for c in ("marca", "modelo"):
        if c not in df.columns:
            df[c] = df.get("marca_modelo", "")

    df = df[~df[[col_mun, "marca", "modelo"]].apply(lambda r: eh_linha_total(r.tolist()), axis=1)]
    tabela = (
        df.groupby(["competencia", col_mun, "marca", "modelo", "combustivel"], dropna=False)["quantidade"]
        .sum().reset_index()
        .rename(columns={col_mun: "municipio"})
    )
    tabela["quantidade"] = tabela["quantidade"].round().astype("Int64")
    tabela.insert(1, "uf", "ES")
    tabela = tabela.sort_values(["municipio", "quantidade", "marca", "modelo", "combustivel"],
                                ascending=[True, False, True, True, True], kind="stable").reset_index(drop=True)
    salvar_df_csv(os.path.join(PASTA_DADOS, "frota_marca_modelo_cidades_es.csv"), tabela)
    print(f"   [CIDADES] frota_marca_modelo_cidades_es.csv: {len(tabela)} linhas "
          f"({tabela['municipio'].nunique()} municípios, competência {tabela['competencia'].iloc[0]})")


def gerar_saidas_derivadas(bloco):
    if WORKER:
        return
    gerar_resumo(bloco)
    if bloco == "marca_modelo":
        gerar_tabela_cidades_marca_modelo()


# ---------------------------------------------------------------------------
# Processamento por bloco
# ---------------------------------------------------------------------------

def processar_bloco(bloco, itens):
    print(f"\n[FROTA] Bloco '{bloco}' ({BLOCOS[bloco]['titulo']}) | modo={MODO_EXECUCAO}")
    controle = carregar_json(caminho_controle(bloco), {"bloco": bloco, "titulo": BLOCOS[bloco]["titulo"], "arquivos": {}})
    controle.setdefault("arquivos", {})

    if not itens:
        aviso_actions(f"Nenhum arquivo do bloco '{bloco}' encontrado. A estrutura da página pode ter mudado.")
        gerar_saidas_derivadas(bloco)
        return 0

    grupos = defaultdict(list)
    for it in deduplicar_formatos(itens):
        grupos[it["competencia"]].append(it)
    competencias = sorted(grupos, reverse=True)
    if MODO_EXECUCAO == "teste_rapido":
        competencias = competencias[:1]
    print(f"   Competências no escopo: {', '.join(competencias)}")

    # Cada competência só vira checkpoint depois de gravada integralmente.
    mais_recente = None
    erros = 0

    for comp in competencias:
        grupo = grupos[comp]
        if bloco == "marca_modelo":
            # Se o mês tem um arquivo de marca/modelo que já cruza combustível, usa só ele
            # (somar com o arquivo sem combustível duplicaria a frota)
            com_combustivel = [it for it in grupo if "combust" in texto_para_busca(f"{it['titulo']} {it['arquivo']}")]
            if com_combustivel:
                grupo = com_combustivel
        if not IGNORAR_CHECKPOINT and all(it["url"] in controle["arquivos"] for it in grupo):
            print(f"   -> [CHECKPOINT] {comp} já coletado.")
            continue

        longos, largos, registros, ok = [], [], {}, True
        for it in grupo:
            try:
                with tempfile.TemporaryDirectory() as tmp:
                    caminho, sha = baixar_arquivo(it["url"], tmp)
                    formato = detectar_formato(caminho)
                    if formato == "html":
                        raise ValueError("o servidor devolveu uma página HTML em vez da planilha")
                    linhas = 0
                    for origem, df, escopo in ler_tabelas(caminho, formato, it["arquivo"]):
                        if df.empty:
                            continue
                        if bloco == "marca_modelo":
                            df = separar_marca_modelo(df)
                            if not any(c.startswith(PREFIXOS_COMBUSTIVEL) for c in df.columns):
                                aviso_actions(
                                    f"[marca_modelo] {comp} {it['arquivo']}: a tabela não traz combustível; "
                                    "a coluna 'combustivel' ficará vazia neste mês."
                                )
                        longo = para_formato_longo(df, it, escopo, origem)
                        if longo.empty:
                            continue
                        longos.append(longo)
                        largo = df.copy()
                        largo.insert(0, "competencia", comp)
                        largos.append(largo)
                        linhas += len(longo)
                if linhas == 0:
                    raise ValueError("nenhuma tabela com UF/Município e valores numéricos foi reconhecida")
                registros[it["url"]] = {
                    "competencia": comp,
                    "arquivo": it["arquivo"],
                    "formato": formato,
                    "sha256": sha,
                    "linhas_longas": linhas,
                    "coletado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                }
                print(f"   [OK] {comp} | {it['arquivo']} ({formato}) -> {linhas} linhas")
            except Exception as e:
                ok = False
                erros += 1
                aviso_actions(f"[{bloco}] {comp} {it['arquivo']}: {e}")

        if not ok:
            print(f"   [PULADO] {comp}: houve falha em algum arquivo; a competência fica para a próxima execução.")
            continue

        ano = int(comp[:4])
        atualizar_serie(bloco, ano, pd.concat(longos, ignore_index=True))
        controle["arquivos"].update(registros)
        salvar_json(caminho_controle(bloco), controle)
        if mais_recente is None or comp > mais_recente[0]:
            mais_recente = (comp, largos)

    if mais_recente and mais_recente[0] >= controle.get("ultimo_mes_competencia", ""):
        comp, largos = mais_recente
        salvar_df_csv(os.path.join(PASTA_DADOS, f"frota_{bloco}_ultimo_mes.csv"),
                      pd.concat(largos, ignore_index=True))
        controle["ultimo_mes_competencia"] = comp
        print(f"   [ÚLTIMO MÊS] frota_{bloco}_ultimo_mes.csv ({comp})")

    if mais_recente:
        controle["arquivos"] = dict(sorted(controle["arquivos"].items(), key=lambda kv: kv[1]["competencia"]))
        salvar_json(caminho_controle(bloco), controle)

    gerar_saidas_derivadas(bloco)
    return erros


def main():
    if BLOCO_FROTA != "todos" and BLOCO_FROTA not in BLOCOS:
        raise SystemExit(f"BLOCO_FROTA inválido: {BLOCO_FROTA}. Use 'todos' ou um de: {', '.join(BLOCOS)}")
    if MODO_EXECUCAO not in ("mensal", "historico_completo", "teste_rapido", "apenas_tabular"):
        raise SystemExit(f"MODO_EXECUCAO inválido: {MODO_EXECUCAO}")

    blocos = list(BLOCOS) if BLOCO_FROTA == "todos" else [BLOCO_FROTA]

    if MODO_EXECUCAO == "apenas_tabular":
        print("[MODO APENAS_TABULAR] Refazendo os resumos a partir das séries salvas...")
        for b in blocos:
            gerar_saidas_derivadas(b)
        return

    catalogo = []
    for ano in anos_alvo():
        catalogo.extend(localizar_arquivos_ano(ano))

    if MES_ALVO:
        catalogo = [it for it in catalogo if it["mes_num"] == MES_ALVO]

    total_erros = 0
    for b in blocos:
        total_erros += processar_bloco(b, [it for it in catalogo if it["bloco"] == b])

    print(f"\n[FROTA] Fim. Erros: {total_erros}.")
    return 1 if total_erros else 0


if __name__ == "__main__":
    sys.exit(main())
