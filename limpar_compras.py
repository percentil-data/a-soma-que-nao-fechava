"""
Percentil Data · Projeto 3 · Limpeza da planilha de compras (dados fictícios)

Lê a planilha bagunçada (todas as abas), padroniza e devolve:
  - base limpa, uma linha por item de nota, com a origem (aba e linha) de cada registro;
  - pendências: o que precisa de conferência humana (não é "corrigido no chute");
  - log: cada correção automática feita, para auditoria.

Uso:  python limpar_compras.py  [caminho_da_planilha.xlsx]
"""
import re, sys, os, unicodedata, datetime as dt, difflib, time
from collections import Counter
import pandas as pd
from openpyxl import load_workbook

AQUI = os.path.dirname(os.path.abspath(__file__))
ANO = 2026                       # período da planilha (1º semestre/2026)
PERIODO = (dt.date(2026, 1, 1), dt.date(2026, 6, 30))

# ============================================================ cadastros (validados com o cliente)
FORNECEDORES = {   # nome oficial: CNPJ
    "Depósito Bom Preço Ltda": None, "Areal Rio Claro Ltda": None, "Pedreira Vale Azul S.A.": None,
    "Aço Forte Distribuidora Ltda": None, "Elétrica Luz Total Ltda": None, "Hidro Center Materiais Ltda": None,
    "Concreteira Massa Firme Ltda": None, "Madeireira Tronco Ltda": None, "Tintas Arco-Íris Ltda": None,
}   # os CNPJs entram depois, aprendidos dos próprios lançamentos válidos (ver aprender_cnpjs)

MATERIAIS = [   # (nome padrão, categoria, unidade padrão, regras: todas as palavras de uma das listas)
    ("Cimento CP II-E 32 50 kg", "Cimento e argamassa", "saco", [["cim", "cp"]]),
    ("Argamassa AC-II 20 kg", "Cimento e argamassa", "saco", [["arg", "ac"]]),
    ("Cal hidratada CH-III 20 kg", "Cimento e argamassa", "saco", [["cal"]]),
    ("Areia média lavada", "Agregados", "m³", [["areia", "med"], ["areia", "lavada", "media"]]),
    ("Areia fina", "Agregados", "m³", [["areia", "fina"], ["ar", "fina"]]),
    ("Brita 1", "Agregados", "m³", [["brita"]]),
    ("Pó de pedra", "Agregados", "m³", [["po", "pedra"]]),
    ("Concreto usinado fck 25 MPa", "Concreto", "m³", [["conc"]]),
    ("Vergalhão CA-50 10 mm (barra 12 m)", "Aço", "barra", [["verg", "10"], ["ferro", "3/8"]]),
    ("Vergalhão CA-50 8 mm (barra 12 m)", "Aço", "barra", [["verg", "8"], ["ferro", "5/16"]]),
    ("Vergalhão CA-60 5 mm (barra 12 m)", "Aço", "barra", [["verg", "5"], ["ferro", "5", "ca60"]]),
    ("Arame recozido 18", "Aço", "kg", [["arame"]]),
    ("Bloco cerâmico 14x19x29", "Alvenaria", "un", [["bloco", "ceram"], ["tijolo"], ["bloco", "14", "ceram"]]),
    ("Bloco de concreto 14x19x39", "Alvenaria", "un", [["bloco", "conc"]]),
    ("Tábua de pinus 30 cm x 3 m", "Madeira", "un", [["tabua"]]),
    ("Pontalete de eucalipto 3 m", "Madeira", "un", [["pontalete"], ["escora"]]),
    ("Compensado resinado 18 mm", "Madeira", "chapa", [["compens"]]),
    ("Tubo PVC soldável 25 mm (6 m)", "Hidráulica", "barra", [["25", "pvc"], ["25", "tubo"], ["25", "cano"], ["soldavel"]]),
    ("Tubo PVC esgoto 100 mm (6 m)", "Hidráulica", "barra", [["100", "esg"], ["esgoto"]]),
    ("Registro de gaveta 3/4\"", "Hidráulica", "un", [["registro"], ["reg", "gaveta"]]),
    ("Caixa d'água 1.000 L", "Hidráulica", "un", [["caixa"], ["reservatorio"]]),
    ("Cabo flexível 2,5 mm² (rolo 100 m)", "Elétrica", "rolo", [["2,5"], ["2.5"]]),
    ("Cabo flexível 6 mm² (rolo 100 m)", "Elétrica", "rolo", [["cabo", "6"], ["fio", "6"]]),
    ("Eletroduto corrugado 3/4\" (rolo 50 m)", "Elétrica", "rolo", [["eletrod"], ["conduite"]]),
    ("Disjuntor bipolar 32 A", "Elétrica", "un", [["disj"]]),
    ("Tinta acrílica fosca branca 18 L", "Pintura", "lata", [["tinta"], ["acrilica", "fosca"]]),
    ("Massa corrida PVA 25 kg", "Pintura", "balde", [["massa", "corr"], ["massa", "pva"]]),
    ("Selador acrílico 18 L", "Pintura", "lata", [["selador"]]),
]

UNIDADES = {"saco": ["saco", "sc"], "m³": ["m3", "m 3", "metro cubico"], "barra": ["barra", "br", "bar"],
            "kg": ["kg", "quilo"], "un": ["un", "und", "unid", "pc"], "chapa": ["chapa", "ch"],
            "rolo": ["rolo", "rl"], "lata": ["lata", "lt"], "balde": ["balde", "bd"]}

OBRAS = {"Residencial Ipê": ["ipe"], "Galpão Serra": ["galp"], "Reforma Escola Municipal": ["escola"]}
COMPRADORES = ["Carlos", "Fernanda", "Rodrigo"]

# nomes de cabeçalho que cada digitador usou -> campo padrão
CABECALHOS = {
    "data": ["data", "dt", "data compra"], "obra": ["obra"],
    "nota_fiscal": ["nf", "nota", "nota fiscal", "n nota", "no nota"],
    "fornecedor": ["fornecedor", "fornec"], "cnpj": ["cnpj", "cnpj fornec"],
    "material": ["material", "descricao", "item", "material / servico"],
    "unidade": ["unid", "un", "unidade", "und"], "quantidade": ["qtde", "qtd", "quant", "quantidade"],
    "preco_unitario": ["preco unit", "vl unit", "valor unit", "r$ unitario", "unitario", "unit"],
    "valor_total": ["total", "vl total", "valor total", "r$ total"],
    "comprador": ["comprador", "resp", "quem comprou", "quem"],
}

# ============================================================ utilidades
def sem_acento(s):
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))

def norm(s):
    s = sem_acento(str(s)).replace(" ", " ").lower()
    s = re.sub(r"[º°ª]", "", s)
    return re.sub(r"\s+", " ", s).strip()

LOG = Counter()          # correção -> quantas vezes
PEND = []                # pendências
SUG = {}                 # (aba, linha) -> (preço sugerido, total sugerido) para conferência

def pend(reg, motivo, sugestao=""):
    PEND.append({"aba": reg["aba"], "linha": reg["linha"], "motivo": motivo, "sugestão": sugestao})

# ---------- datas
MESES = {m: i for i, m in enumerate(["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"], 1)}
MESES_EXT = {"janeiro": 1, "fevereiro": 2, "marco": 3, "abril": 4, "maio": 5, "junho": 6}

def ler_data(v):
    if v is None or (isinstance(v, float) and pd.isna(v)): return None, None
    if isinstance(v, dt.datetime): return v.date(), None
    if isinstance(v, (int, float)) and 40000 < v < 60000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v)), "data em número serial do Excel"
    s = norm(v)
    for fmt, nome in [("%Y-%m-%d", "data no formato aaaa-mm-dd"), ("%d/%m/%Y", "data como texto"),
                      ("%d/%m/%y", "data com ano de 2 dígitos"), ("%d.%m.%Y", "data com pontos")]:
        try: return dt.datetime.strptime(s, fmt).date(), nome
        except ValueError: pass
    m = re.fullmatch(r"(\d{1,2})-([a-z]{3})", s)
    if m and m.group(2) in MESES: return dt.date(ANO, MESES[m.group(2)], int(m.group(1))), "data sem ano (dia-mês)"
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})", s)
    if m: return dt.date(ANO, int(m.group(2)), int(m.group(1))), "data sem ano (dd/mm)"
    m = re.fullmatch(r"(\d{1,2}) de ([a-z]+)", s)
    if m and m.group(2) in MESES_EXT: return dt.date(ANO, MESES_EXT[m.group(2)], int(m.group(1))), "data por extenso"
    return None, "data ilegível"

# ---------- números
def ler_numero(v):
    """aceita 1234.5 | '1.234,50' | '1,234.50' | 'R$ 1.234,50' | '(150,00)' | ' 12.30 ' """
    if v is None or (isinstance(v, float) and pd.isna(v)): return None, None
    if isinstance(v, (int, float)): return float(v), None
    s = str(v).replace(" ", " ").strip()
    neg = s.startswith("(") and s.endswith(")") or s.startswith("-") or s.startswith("(-")
    s2 = re.sub(r"[R$\s()\-]", "", s)
    if not re.fullmatch(r"[\d.,]+", s2 or "x"): return None, "texto no lugar de número"
    if "," in s2 and "." in s2:
        dec = "," if s2.rfind(",") > s2.rfind(".") else "."
        s2 = s2.replace("." if dec == "," else ",", "").replace(dec, ".")
        nota = "número com separador " + ("brasileiro" if dec == "," else "americano")
    elif "," in s2:
        partes = s2.split(",")
        if len(partes[-1]) == 3 and len(partes) >= 2 and partes[0] != "0":
            s2 = s2.replace(",", ""); nota = "número com milhar americano"
        else:
            s2 = s2.replace(",", "."); nota = "número com vírgula decimal"
    elif "." in s2:
        partes = s2.split(".")
        if len(partes[-1]) == 3 and partes[0] != "0":
            s2 = s2.replace(".", ""); nota = "número com milhar brasileiro"
        else: nota = "número como texto"
    else: nota = "número como texto"
    x = float(s2)
    if neg: x = -x; nota += " (negativo entre parênteses)" if "(" in s else ""
    return x, nota

# ---------- CNPJ
def cnpj_valido(c):
    if not c or len(c) != 14 or len(set(c)) == 1: return False
    def dv(nums, pesos):
        r = sum(int(n) * p for n, p in zip(nums, pesos)) % 11
        return "0" if r < 2 else str(11 - r)
    p1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    return c[12] == dv(c[:12], p1) and c[13] == dv(c[:13], [6] + p1)

def fmt_cnpj(c): return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"

# ---------- textos
CHAVE_FORN = {f: norm(re.sub(r"\b(ltda|s\.?a\.?|s/a)\b\.?", "", f, flags=re.I)) for f in FORNECEDORES}
ABREV = {"dep": "deposito", "ped": "pedreira", "mad": "madeireira", "concret": "concreteira",
         "distrib": "distribuidora", "mat": "materiais", "elet": "eletrica", "r": "rio", "v": "vale", "m": "massa"}

def chave_texto(s):
    s = norm(s)
    s = re.sub(r"\b(ltda|s ?/ ?a|s\.a|sa)\b\.?", "", s)
    s = re.sub(r"[.\-]", " ", s)
    toks = [ABREV.get(t, t) for t in s.split()]
    return " ".join(toks)

def achar_fornecedor(s):
    if s is None or str(s).strip() == "": return None, 0
    k = chave_texto(s)
    melhor, nota = None, 0.0
    for f, kf in CHAVE_FORN.items():
        kf2 = chave_texto(f)
        r1 = difflib.SequenceMatcher(None, k, kf2).ratio()
        a, b = set(k.split()), set(kf2.split())
        # palavras digitadas que aparecem no nome oficial (aceita erro de digitação: "fortee" ~ "forte")
        r2 = sum(1 for x in a if any(difflib.SequenceMatcher(None, x, y).ratio() >= 0.8 for y in b)) / len(a) if a else 0
        r3 = 1.0 if k.replace(" ", "") in kf2.replace(" ", "") else 0
        sc = max(r1, r2 * 0.95, r3 * 0.9)
        if sc > nota: melhor, nota = f, sc
    return (melhor, nota) if nota >= 0.6 else (None, nota)

def achar_material(s):
    if s is None: return None
    t = norm(s).replace("-", " ")
    t = re.sub(r"(\d)\s*mm", r"\1 mm", t)
    t = re.sub(r"(\d)[.,]0\b", r"\1", t)          # 6,0 -> 6 ; 10.0 -> 10
    toks = set(re.split(r"[\s/().]+", t)) | {t}
    def tem(p):
        return any(x.startswith(p) for x in toks) if not re.fullmatch(r"[\d.,/]+", p) else (
            re.search(rf"(?<![\d.,]){re.escape(p)}(?![\d,])", t) is not None)
    achados = [m for m in MATERIAIS if any(all(tem(p) for p in regra) for regra in m[3])]
    if len(achados) > 1:   # regras mais específicas (mais palavras) ganham
        achados.sort(key=lambda m: -max(len(r) for r in m[3] if all(tem(p) for p in r)))
        if max(len(r) for r in achados[0][3] if all(tem(p) for p in r)) == max(len(r) for r in achados[1][3] if all(tem(p) for p in r)):
            return "AMBIGUO"
    return achados[0] if achados else None

def achar_unidade(s):
    if s is None: return None
    k = re.sub(r"[.³]", lambda m: "3" if m.group() == "³" else "", norm(s))
    for u, vs in UNIDADES.items():
        if k == u or k in vs: return u
    return None

def achar_obra(s):
    k = norm(s)
    for o, chaves in OBRAS.items():
        if any(c in k for c in chaves): return o
    return None

def achar_comprador(s):
    if s is None: return None
    k = norm(s).rstrip(".")
    for c in COMPRADORES:
        if k == norm(c) or (len(k) == 1 and norm(c).startswith(k)): return c
    return None

# ============================================================ leitura das abas
def campo_do_cabecalho(h):
    k = norm(h).replace(".", "").replace("º", "").strip()
    for campo, nomes in CABECALHOS.items():
        if k in nomes: return campo
    return None

def ler_planilha(caminho):
    wb = load_workbook(caminho, data_only=True)
    registros, resumo_abas = [], []
    for ws in wb.worksheets:
        linhas = list(ws.iter_rows(values_only=True))
        # 1) achar a linha de cabeçalho (a primeira com 5+ nomes reconhecidos)
        hdr_i, mapa = None, None
        for i, row in enumerate(linhas[:15]):
            m = {j: campo_do_cabecalho(v) for j, v in enumerate(row) if v is not None}
            m = {j: c for j, c in m.items() if c}
            if len(m) >= 5: hdr_i, mapa = i, m; break
        if hdr_i is None:
            resumo_abas.append((ws.title, 0, "cabeçalho não encontrado")); continue
        obra_aba = achar_obra(ws.title)
        descartadas = Counter()
        n = 0
        for i in range(hdr_i + 1, len(linhas)):
            row = linhas[i]
            vals = {c: row[j] if j < len(row) else None for j, c in mapa.items()}
            preenchidos = [v for v in row if v is not None and str(v).strip() != ""]
            primeira = str(row[0]).strip() if row and row[0] is not None else ""
            if not preenchidos: descartadas["linha em branco"] += 1; continue
            if norm(primeira).startswith("subtotal"): descartadas["linha de subtotal"] += 1; continue
            if len(preenchidos) <= 2 and not vals.get("material"):
                descartadas["observação solta"] += 1; continue
            vals["obra_lida"] = vals.get("obra")
            vals["obra"] = achar_obra(vals["obra"]) if vals.get("obra") is not None else obra_aba
            vals.update(aba=ws.title, linha=i + 1)
            registros.append(vals); n += 1
        for k, q in descartadas.items(): LOG[f"removida: {k}"] += q
        resumo_abas.append((ws.title, n, f"cabeçalho na linha {hdr_i + 1}"))
    return registros, resumo_abas

# ============================================================ limpeza
def limpar(caminho):
    t0 = time.time()
    LOG.clear(); PEND.clear(); SUG.clear()
    brutos, resumo_abas = ler_planilha(caminho)
    LOG["linhas de dados lidas"] = len(brutos)
    out = []
    for r in brutos:
        d, nota = ler_data(r.get("data"))
        if nota: LOG[f"data: {nota}"] += 1
        if d is None or not (PERIODO[0] <= d <= PERIODO[1]):
            pend(r, "data ausente, ilegível ou fora do período", str(r.get("data")))
        q, nq = ler_numero(r.get("quantidade"))
        p, np_ = ler_numero(r.get("preco_unitario"))
        t, nt = ler_numero(r.get("valor_total"))
        for nota in (nq, np_, nt):
            if nota and nota != "texto no lugar de número": LOG[f"valor: {nota}"] += 1
        if nt == "texto no lugar de número":
            LOG["valor: texto no campo total (ex.: 'pago', 'ver NF')"] += 1
        # completar o que falta quando os outros dois campos permitem
        if q is None and p and t is not None: q = round(t / p, 2); LOG["quantidade calculada (total ÷ preço)"] += 1
        if p is None and q and t is not None: p = round(t / q, 2); LOG["preço calculado (total ÷ quantidade)"] += 1
        if t is None and q is not None and p is not None: t = round(q * p, 2); LOG["total calculado (quantidade × preço)"] += 1
        if None in (q, p, t): pend(r, "faltam dados para calcular quantidade, preço ou total")

        forn, sc = achar_fornecedor(r.get("fornecedor"))
        if forn and r.get("fornecedor") != forn: LOG["fornecedor padronizado"] += 1
        mat = achar_material(r.get("material"))
        if mat == "AMBIGUO" or mat is None:
            pend(r, "material não reconhecido no cadastro", str(r.get("material"))); mat = None
        elif r.get("material") != mat[0]: LOG["material padronizado"] += 1
        un = achar_unidade(r.get("unidade"))
        if un is None: pend(r, "unidade não reconhecida", str(r.get("unidade")))
        elif str(r.get("unidade")) != un: LOG["unidade padronizada"] += 1
        if mat and un and un != mat[2]: pend(r, f"unidade '{un}' diferente da do cadastro ('{mat[2]}')")
        if r.get("obra") is None: pend(r, "obra não identificada", str(r.get("obra_lida")))
        elif r.get("obra_lida") is not None and r["obra_lida"] != r["obra"]: LOG["obra padronizada"] += 1

        nf_raw = r.get("nota_fiscal")
        nf = re.sub(r"\D", "", str(nf_raw)).lstrip("0") if nf_raw is not None else ""
        if nf and str(nf_raw) != nf: LOG["número de NF padronizado"] += 1
        if not nf: pend(r, "nota fiscal ausente")

        c_raw = r.get("cnpj")
        c = re.sub(r"\D", "", str(c_raw)).zfill(14) if c_raw is not None else ""
        comp = achar_comprador(r.get("comprador"))
        if comp and r.get("comprador") != comp: LOG["comprador padronizado"] += 1
        out.append(dict(aba=r["aba"], linha=r["linha"], data=d, obra=r.get("obra"), nota_fiscal=nf,
                        fornecedor=forn, cnpj_lido=c, material=mat[0] if mat else r.get("material"),
                        categoria=mat[1] if mat else None, unidade=un, quantidade=q, preco_unitario=p,
                        valor_total=t, comprador=comp, _cnpj_raw=c_raw, _forn_raw=r.get("fornecedor")))
    df = pd.DataFrame(out)

    # CNPJ: aprende o CNPJ de cada fornecedor com os lançamentos válidos (mais frequente) e confere os demais
    validos = df[df.cnpj_lido.apply(cnpj_valido)]
    cad = validos.groupby("fornecedor").cnpj_lido.agg(lambda s: s.value_counts().index[0]).to_dict()
    def resolver_cnpj(row):
        c, f = row.cnpj_lido, row.fornecedor
        if c and cnpj_valido(c):
            if f in cad and c != cad[f]:
                pend(row, "CNPJ válido, mas de outro fornecedor do cadastro", fmt_cnpj(c)); return fmt_cnpj(c)
            if str(row._cnpj_raw) != fmt_cnpj(c): LOG["CNPJ formatado"] += 1
            return fmt_cnpj(c)
        if f in cad:
            LOG["CNPJ inválido corrigido pelo cadastro" if c.strip("0") else "CNPJ vazio preenchido pelo cadastro"] += 1
            return fmt_cnpj(cad[f])
        pend(row, "CNPJ ausente/inválido e fornecedor não identificado"); return None
    df["cnpj"] = df.apply(resolver_cnpj, axis=1)
    LOG["CNPJ com dígito verificador inválido"] = int(((df.cnpj_lido != "") & (df.cnpj_lido.str.strip("0") != "")
                                                       & ~df.cnpj_lido.apply(cnpj_valido)).sum())
    for _, row in df[df.fornecedor.isna()].iterrows():
        pend(row, "fornecedor não reconhecido no cadastro", str(row._forn_raw))

    # tipo de lançamento
    df["tipo"] = df.apply(lambda r: "Devolução" if (r.quantidade or 0) < 0 or (r.valor_total or 0) < 0 else "Compra", axis=1)
    # preço muito fora do padrão do material (ex.: zero a mais)
    med = df[df.preco_unitario.notna()].groupby("material").preco_unitario.median()
    for i, r in df.iterrows():
        if r.preco_unitario and r.material in med:
            razao = r.preco_unitario / med[r.material]
            if razao > 3 or razao < 1 / 3:
                fator = 10 ** round(__import__("math").log10(razao))
                pend(r, f"preço unitário {razao:.1f}× a mediana do material (possível zero a mais/a menos)",
                     f"preço {r.preco_unitario / fator:,.2f} e total {r.valor_total / fator:,.2f}")
                SUG[(r.aba, r.linha)] = (r.preco_unitario / fator, round(r.valor_total / fator, 2))
    # total que não bate com quantidade × preço
    for i, r in df.iterrows():
        if None not in (r.quantidade, r.preco_unitario, r.valor_total) and not pd.isna(r.valor_total):
            dif = r.valor_total - r.quantidade * r.preco_unitario
            if abs(dif) > max(0.05, 0.001 * abs(r.valor_total)):
                pend(r, "total diferente de quantidade × preço", f"total {r.quantidade * r.preco_unitario:,.2f} (diferença de {dif:,.2f})")
                SUG[(r.aba, r.linha)] = (r.preco_unitario, round(r.quantidade * r.preco_unitario, 2))

    # duplicatas: mesmo item da mesma nota lançado mais de uma vez (na mesma aba ou em outra)
    chave = ["obra", "nota_fiscal", "material", "quantidade", "preco_unitario"]
    dup = df.duplicated(chave, keep="first") & df[chave].notna().all(axis=1)
    mesma_aba = df[dup].apply(lambda r: ((df.aba == r.aba) & (df[chave] == r[chave]).all(axis=1)).sum() > 1, axis=1)
    LOG["removida: duplicata na mesma aba"] = int(mesma_aba.sum())
    LOG["removida: duplicata lançada em outra aba"] = int((~mesma_aba).sum())
    duplicatas = df[dup].copy()
    df = df[~dup].copy()

    df["conferir"] = df.get("conferir", pd.Series(False, index=df.index)).fillna(False).astype(bool)
    pend_df = pd.DataFrame(PEND).drop_duplicates()
    chaves_pend = set(zip(pend_df.aba, pend_df.linha)) if len(pend_df) else set()
    df["conferir"] = [(a, l) in chaves_pend for a, l in zip(df.aba, df.linha)]
    df["mes"] = df.data.apply(lambda d: d.strftime("%Y-%m") if d else None)
    df = df.sort_values(["data", "obra", "nota_fiscal"]).reset_index(drop=True)
    df["origem"] = df.aba + " · linha " + df.linha.astype(str)
    cols = ["data", "mes", "obra", "nota_fiscal", "fornecedor", "cnpj", "material", "categoria", "unidade",
            "quantidade", "preco_unitario", "valor_total", "tipo", "comprador", "conferir", "origem", "aba", "linha"]
    LOG["tempo de execução (s)"] = round(time.time() - t0, 2)
    return df[cols], pend_df, duplicatas, resumo_abas

if __name__ == "__main__":
    arq = sys.argv[1] if len(sys.argv) > 1 else os.path.join(AQUI, "antes", "compras_obras_2026_1o_semestre.xlsx")
    base, pend_df, dups, abas = limpar(arq)
    print(f"{len(base)} linhas limpas | {len(pend_df)} pendências | {len(dups)} duplicatas removidas")
    for k, v in sorted(LOG.items(), key=lambda x: -x[1] if isinstance(x[1], int) else 0): print(f"  {v:>6}  {k}")
    print(pend_df.motivo.value_counts() if len(pend_df) else "")
