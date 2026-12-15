"""
Gera a base FICTÍCIA do Projeto 3 (Percentil Data).

Construtora fictícia, três obras fictícias, compras de jan a jun/2026.
1) Cria o gabarito (os dados como deveriam ser).
2) "Bagunça" o gabarito do jeito que acontece numa planilha real,
   digitada por pessoas diferentes, e grava o Excel do "antes".

Nenhum nome, CNPJ ou valor aqui corresponde a empresa real.
Saídas (na pasta deste script):
  antes/compras_obras_2026_1o_semestre.xlsx   -> a planilha bagunçada
  _gabarito/gabarito.csv                       -> só para medir a limpeza
"""
import random, os, datetime as dt
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

SEED = 2026
rng = random.Random(SEED)
np_rng = np.random.default_rng(SEED)
AQUI = os.path.dirname(os.path.abspath(__file__))

# ------------------------------------------------------------------ cadastro
def dv_cnpj(base12):
    def calc(nums, pesos):
        s = sum(int(n) * p for n, p in zip(nums, pesos)); r = s % 11
        return "0" if r < 2 else str(11 - r)
    p1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    d1 = calc(base12, p1)
    d2 = calc(base12 + d1, [6] + p1)
    return base12 + d1 + d2

def novo_cnpj():
    # prefixo 99 + aleatórios: fictício
    raiz = "99" + "".join(str(rng.randint(0, 9)) for _ in range(6))
    return dv_cnpj(raiz + "0001")

FORNECEDORES = {  # nome oficial -> variações como as pessoas digitam
    "Depósito Bom Preço Ltda":      ["DEPOSITO BOM PRECO", "Deposito Bom Preço LTDA", "dep. bom preço", "Bom Preco", "Depósito Bom Preço Ltda."],
    "Areal Rio Claro Ltda":         ["AREAL RIO CLARO", "Areal R. Claro", "areal rio claro ltda", "Areial Rio Claro"],
    "Pedreira Vale Azul S.A.":      ["PEDREIRA VALE AZUL", "Pedreira V. Azul SA", "pedreira vale azul s/a", "Ped. Vale Azul"],
    "Aço Forte Distribuidora Ltda": ["ACO FORTE", "Aço Forte Distrib.", "aco forte distribuidora", "AÇO FORTE LTDA", "Aco Fortee"],
    "Elétrica Luz Total Ltda":      ["ELETRICA LUZ TOTAL", "Luz Total", "eletrica luz total ltda", "Elét. Luz Total"],
    "Hidro Center Materiais Ltda":  ["HIDRO CENTER", "Hidrocenter", "hidro center mat.", "Hidro Center Materiais"],
    "Concreteira Massa Firme Ltda": ["CONCRETEIRA MASSA FIRME", "Massa Firme", "concret. massa firme", "Concreteira M. Firme"],
    "Madeireira Tronco Ltda":       ["MADEIREIRA TRONCO", "Madeireira Tronco LTDA", "mad. tronco", "Madereira Tronco"],
    "Tintas Arco-Íris Ltda":        ["TINTAS ARCO IRIS", "Tintas Arco Iris", "arco-iris tintas", "Tintas Arco-Iris LTDA"],
}
CNPJ = {f: novo_cnpj() for f in FORNECEDORES}

# material: (descrição oficial, categoria, unidade, preço base, fornecedor, variações de descrição)
MATERIAIS = [
    ("Cimento CP II-E 32 50 kg", "Cimento e argamassa", "saco", 38.90, "Depósito Bom Preço Ltda", ["CIMENTO CP II 50KG", "cimento cp2", "Cimento CP-II-E-32", "cim. cp ii 50 kg"]),
    ("Argamassa AC-II 20 kg", "Cimento e argamassa", "saco", 24.50, "Depósito Bom Preço Ltda", ["ARGAMASSA ACII", "arg. ac2 20kg", "Argamassa AC 2"]),
    ("Cal hidratada CH-III 20 kg", "Cimento e argamassa", "saco", 17.80, "Depósito Bom Preço Ltda", ["CAL HIDRATADA", "cal ch3", "Cal Hidrat. 20kg"]),
    ("Areia média lavada", "Agregados", "m³", 135.00, "Areal Rio Claro Ltda", ["AREIA MEDIA", "areia média", "Areia lavada media", "areia med."]),
    ("Areia fina", "Agregados", "m³", 128.00, "Areal Rio Claro Ltda", ["AREIA FINA", "areia fina lavada", "Ar. fina"]),
    ("Brita 1", "Agregados", "m³", 142.00, "Pedreira Vale Azul S.A.", ["BRITA 1", "brita nº1", "Pedra britada 1", "brita n1"]),
    ("Pó de pedra", "Agregados", "m³", 98.00, "Pedreira Vale Azul S.A.", ["PO DE PEDRA", "pó pedra", "Po-de-pedra"]),
    ("Concreto usinado fck 25 MPa", "Concreto", "m³", 520.00, "Concreteira Massa Firme Ltda", ["CONCRETO FCK25", "concreto usinado 25mpa", "Conc. fck 25", "concreto 25 mpa bombeado"]),
    ("Vergalhão CA-50 10 mm (barra 12 m)", "Aço", "barra", 52.40, "Aço Forte Distribuidora Ltda", ["VERG CA50 10MM", "vergalhao 10mm", "Ferro 3/8 CA50", "verg. ca-50 10.0"]),
    ("Vergalhão CA-50 8 mm (barra 12 m)", "Aço", "barra", 34.90, "Aço Forte Distribuidora Ltda", ["VERG CA50 8MM", "vergalhao 8mm", "Ferro 5/16", "verg. ca-50 8.0"]),
    ("Vergalhão CA-60 5 mm (barra 12 m)", "Aço", "barra", 14.20, "Aço Forte Distribuidora Ltda", ["VERG CA60 5MM", "vergalhao 5mm ca60", "Ferro 5.0 CA60"]),
    ("Arame recozido 18", "Aço", "kg", 19.50, "Aço Forte Distribuidora Ltda", ["ARAME RECOZIDO", "arame 18", "Arame recoz."]),
    ("Bloco cerâmico 14x19x29", "Alvenaria", "un", 2.35, "Depósito Bom Preço Ltda", ["BLOCO CERAMICO 14X19X29", "tijolo 8 furos", "Bloco ceram. 14x19", "bloco 14 cerâmico"]),
    ("Bloco de concreto 14x19x39", "Alvenaria", "un", 4.10, "Depósito Bom Preço Ltda", ["BLOCO CONCRETO 14", "bloco conc. 14x19x39", "Bloco de concreto 14"]),
    ("Tábua de pinus 30 cm x 3 m", "Madeira", "un", 32.00, "Madeireira Tronco Ltda", ["TABUA PINUS 30CM", "tábua 30", "Tabua de pinus 3m"]),
    ("Pontalete de eucalipto 3 m", "Madeira", "un", 14.50, "Madeireira Tronco Ltda", ["PONTALETE", "pontalete euc.", "Escora eucalipto 3m"]),
    ("Compensado resinado 18 mm", "Madeira", "chapa", 118.00, "Madeireira Tronco Ltda", ["COMPENSADO 18MM", "chapa compensado resinado", "Compens. 18 mm"]),
    ("Tubo PVC soldável 25 mm (6 m)", "Hidráulica", "barra", 21.90, "Hidro Center Materiais Ltda", ["TUBO PVC 25MM", "tubo soldavel 25", "Cano PVC 25mm"]),
    ("Tubo PVC esgoto 100 mm (6 m)", "Hidráulica", "barra", 68.00, "Hidro Center Materiais Ltda", ["TUBO ESGOTO 100", "tubo pvc 100mm esg", "Cano esgoto 100"]),
    ("Registro de gaveta 3/4\"", "Hidráulica", "un", 54.00, "Hidro Center Materiais Ltda", ["REGISTRO GAVETA 3/4", "registro 3/4", "Reg. gaveta 3/4 pol"]),
    ("Caixa d'água 1.000 L", "Hidráulica", "un", 489.00, "Hidro Center Materiais Ltda", ["CAIXA DAGUA 1000L", "caixa d agua 1000", "Reservatório 1000 L"]),
    ("Cabo flexível 2,5 mm² (rolo 100 m)", "Elétrica", "rolo", 239.00, "Elétrica Luz Total Ltda", ["CABO 2,5MM", "fio 2.5 rolo", "Cabo flex 2,5", "cabo 2.5mm 100m"]),
    ("Cabo flexível 6 mm² (rolo 100 m)", "Elétrica", "rolo", 569.00, "Elétrica Luz Total Ltda", ["CABO 6MM", "fio 6mm rolo", "Cabo flex 6,0"]),
    ("Eletroduto corrugado 3/4\" (rolo 50 m)", "Elétrica", "rolo", 79.00, "Elétrica Luz Total Ltda", ["ELETRODUTO 3/4", "conduite 3/4", "Eletrod. corrugado"]),
    ("Disjuntor bipolar 32 A", "Elétrica", "un", 46.00, "Elétrica Luz Total Ltda", ["DISJUNTOR 32A", "disj. bipolar 32", "Disjuntor 2P 32A"]),
    ("Tinta acrílica fosca branca 18 L", "Pintura", "lata", 329.00, "Tintas Arco-Íris Ltda", ["TINTA ACRILICA 18L", "tinta branca 18 lts", "Acrílica fosca 18L"]),
    ("Massa corrida PVA 25 kg", "Pintura", "balde", 89.00, "Tintas Arco-Íris Ltda", ["MASSA CORRIDA", "massa pva 25kg", "Massa corr. PVA"]),
    ("Selador acrílico 18 L", "Pintura", "lata", 179.00, "Tintas Arco-Íris Ltda", ["SELADOR 18L", "selador acril.", "Selador acrilico"]),
]

UNID_VARIACOES = {
    "saco": ["saco", "sc", "SC", "Saco", "sc."],
    "m³": ["m³", "m3", "M3", "m 3", "metro cúbico"],
    "barra": ["barra", "br", "BR", "Barra", "bar"],
    "kg": ["kg", "KG", "Kg", "quilo"],
    "un": ["un", "UN", "und", "unid", "pç", "pc"],
    "chapa": ["chapa", "ch", "CH", "Chapa"],
    "rolo": ["rolo", "rl", "RL", "Rolo"],
    "lata": ["lata", "lt", "LT", "Lata"],
    "balde": ["balde", "bd", "BALDE"],
}

OBRAS = {
    "Residencial Ipê":          ["Ipê", "IPE", "Res. Ipê", "residencial ipe", "Obra Ipê"],
    "Galpão Serra":             ["Galpão Serra", "GALPAO", "galpao serra", "Galp. Serra"],
    "Reforma Escola Municipal": ["Escola", "Ref. Escola", "REFORMA ESCOLA", "escola municipal"],
}
QTD = {"saco": (10, 200), "m³": (2, 30), "barra": (10, 150), "kg": (5, 80), "un": (10, 1200),
       "chapa": (5, 60), "rolo": (1, 12), "lata": (2, 20), "balde": (2, 25)}
COMPRADORES = ["Carlos", "Fernanda", "Rodrigo"]
QTD_MAT = {  # faixas específicas por material (sobrepõem a faixa da unidade)
    "Bloco cerâmico 14x19x29": (300, 4000), "Bloco de concreto 14x19x39": (200, 2500),
    "Tábua de pinus 30 cm x 3 m": (10, 120), "Pontalete de eucalipto 3 m": (20, 200),
    "Registro de gaveta 3/4\"": (2, 30), "Caixa d'água 1.000 L": (1, 6), "Disjuntor bipolar 32 A": (2, 40),
    "Concreto usinado fck 25 MPa": (4, 40), "Cabo flexível 6 mm² (rolo 100 m)": (1, 6),
}

# ------------------------------------------------------------------ gabarito
def gerar_gabarito():
    linhas = []
    nf_seq = {f: rng.randint(1000, 9000) for f in FORNECEDORES}
    for obra, peso in [("Residencial Ipê", 1.0), ("Galpão Serra", 0.8), ("Reforma Escola Municipal", 0.6)]:
        n_nf = int(230 * peso)
        for _ in range(n_nf):
            dia = dt.date(2026, 1, 5) + dt.timedelta(days=rng.randint(0, 175))
            if dia.weekday() == 6: dia -= dt.timedelta(days=1)
            mats = [m for m in MATERIAIS if not (obra == "Reforma Escola Municipal" and m[1] == "Concreto")]
            m0 = rng.choice(mats)
            forn = m0[4]
            nf_seq[forn] += rng.randint(1, 7)
            itens_forn = [m for m in mats if m[4] == forn]
            k = min(len(itens_forn), rng.choice([1, 1, 2, 2, 3, 4]))
            for m in rng.sample(itens_forn, k):
                desc, cat, un, preco, _, _ = m
                mes = dia.month
                p = round(preco * (1 + 0.006 * (mes - 1)) * rng.uniform(0.97, 1.04), 2)
                lo, hi = QTD_MAT.get(desc, QTD[un])
                q = rng.randint(lo, hi)
                if un == "m³" and rng.random() < 0.3: q = round(q + rng.choice([0.5, 0.25]), 2)
                tipo = "Compra"
                if rng.random() < 0.025:
                    tipo = "Devolução"; q = -max(1, int(abs(q) * 0.2))
                linhas.append(dict(data=dia, obra=obra, nota_fiscal=str(nf_seq[forn]), fornecedor=forn,
                                   cnpj=CNPJ[forn], material=desc, categoria=cat, unidade=un,
                                   quantidade=q, preco_unitario=p, valor_total=round(q * p, 2),
                                   tipo=tipo, comprador=rng.choice(COMPRADORES)))
    g = pd.DataFrame(linhas).sort_values(["data", "obra", "nota_fiscal"]).reset_index(drop=True)
    g.insert(0, "id", range(1, len(g) + 1))
    return g

# ------------------------------------------------------------------ bagunça
MESES = ["jan", "fev", "mar", "abr", "mai", "jun"]

def br_num(x, casas=2):
    s = f"{abs(x):,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s

def sujar_data(d, estilo):
    r = rng.random()
    if estilo == "A":   # data real, às vezes texto
        if r < 0.80: return d
        if r < 0.90: return d.strftime("%d/%m/%Y")
        return d.strftime("%d/%m/%y")
    if estilo == "B":   # texto ISO e outros
        if r < 0.55: return d.strftime("%Y-%m-%d")
        if r < 0.75: return d.strftime("%d/%m/%Y")
        if r < 0.90: return (d - dt.date(1899, 12, 30)).days          # serial do Excel
        return d.strftime("%d.%m.%Y")
    # C: texto curto e sem ano
    if r < 0.40: return f"{d.day:02d}-{MESES[d.month-1]}"
    if r < 0.70: return f"{d.day:02d}/{d.month:02d}"
    if r < 0.90: return d.strftime("%d/%m/%Y")
    return f"{d.day} de {['janeiro','fevereiro','março','abril','maio','junho'][d.month-1]}"

def sujar_valor(v, estilo):
    r = rng.random()
    neg = v < 0
    if estilo == "A":
        if r < 0.85: return v
        return ("-" if neg else "") + br_num(v)
    if estilo == "B":
        if neg and r < 0.6: return f"(R$ {br_num(v)})"
        if r < 0.70: return ("-" if neg else "") + f"R$ {br_num(v)}"
        if r < 0.85: return ("-" if neg else "") + f"R${br_num(v)}"
        return v
    # C: formato americano e espaços
    if r < 0.55: return ("-" if neg else "") + f"{abs(v):,.2f}"
    if r < 0.80: return f" {v:.2f} "
    return v

def sujar_qtd(q, estilo):
    inteiro = float(q).is_integer()
    if estilo == "A" or rng.random() < 0.5:
        return int(q) if inteiro else q
    if estilo == "B":   # texto no padrão brasileiro
        return f"{int(q):,}".replace(",", ".") if inteiro else br_num(q)
    # C: texto no padrão americano
    return f"{int(q):,}" if inteiro else f"{q:.2f}"

def sujar_cnpj(c):
    r = rng.random()
    if r < 0.40: return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"
    if r < 0.70: return c
    if r < 0.82: return int(c)                    # vira número e perde zeros (se houver)
    if r < 0.92: return None                      # não preencheram
    if r < 0.97: return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"
    # erro de digitação: troca dois dígitos -> DV não confere
    i = rng.randint(2, 11); c2 = c[:i] + c[i+1] + c[i] + c[i+2:]
    return c2 if c2 != c else c[:-1] + str((int(c[-1]) + 1) % 10)

def sujar_texto(oficial, variacoes, p_oficial=0.25):
    s = oficial if rng.random() < p_oficial else rng.choice(variacoes)
    r = rng.random()
    if r < 0.08: s = "  " + s
    elif r < 0.16: s = s + "  "
    elif r < 0.20: s = s.replace(" ", " ", 1)   # espaço "invisível"
    return s

def sujar_nf(nf):
    r = rng.random()
    if r < 0.55: return nf
    if r < 0.75: return f"NF {nf}"
    if r < 0.88: return int(nf)
    return nf.zfill(6)

# layouts: (nome da aba, filtro do gabarito, estilo, colunas na ordem do digitador, título, subtotais?)
LAYOUTS = [
    ("Ipê jan-mar", lambda g: (g.obra == "Residencial Ipê") & (g.data.apply(lambda d: d.month) <= 3), "A",
     [("Data", "data"), ("NF", "nota_fiscal"), ("Fornecedor", "fornecedor"), ("CNPJ", "cnpj"), ("Material", "material"),
      ("Unid.", "unidade"), ("Qtde", "quantidade"), ("Preço Unit.", "preco_unitario"), ("Total", "valor_total"), ("Comprador", "comprador")],
     "CONTROLE DE COMPRAS – RESIDENCIAL IPÊ – 1º TRIMESTRE", False),
    ("IPE 2T", lambda g: (g.obra == "Residencial Ipê") & (g.data.apply(lambda d: d.month) > 3), "B",
     [("Fornec.", "fornecedor"), ("Dt", "data"), ("Nº Nota", "nota_fiscal"), ("Descrição", "material"), ("Qtd", "quantidade"),
      ("Un", "unidade"), ("Vl Unit", "preco_unitario"), ("Vl Total", "valor_total"), ("CNPJ Fornec.", "cnpj"), ("Resp.", "comprador")],
     None, False),
    ("Galpão Serra 1ºT", lambda g: (g.obra == "Galpão Serra") & (g.data.apply(lambda d: d.month) <= 3), "C",
     [("DATA", "data"), ("FORNECEDOR", "fornecedor"), ("ITEM", "material"), ("QUANT", "quantidade"), ("UN", "unidade"),
      ("VALOR UNIT", "preco_unitario"), ("VALOR TOTAL", "valor_total"), ("NOTA", "nota_fiscal"), ("CNPJ", "cnpj"), ("COMPRADOR", "comprador")],
     "Galpão Serra - compras 1º tri/2026", True),
    ("galpao 2T", lambda g: (g.obra == "Galpão Serra") & (g.data.apply(lambda d: d.month) > 3), "A",
     [("Data compra", "data"), ("Nota fiscal", "nota_fiscal"), ("Material / serviço", "material"), ("Fornecedor", "fornecedor"),
      ("Quantidade", "quantidade"), ("Unidade", "unidade"), ("R$ unitário", "preco_unitario"), ("R$ total", "valor_total"),
      ("CNPJ", "cnpj"), ("Quem comprou", "comprador")],
     None, True),
    ("Escola", lambda g: g.obra == "Reforma Escola Municipal", "B",
     [("Data", "data"), ("Fornecedor", "fornecedor"), ("CNPJ", "cnpj"), ("NF", "nota_fiscal"), ("Item", "material"),
      ("Qtd.", "quantidade"), ("Und", "unidade"), ("Unitário", "preco_unitario"), ("Total", "valor_total"), ("Comprador", "comprador")],
     "REFORMA ESCOLA – PLANILHA DE COMPRAS", False),
]

def montar():
    g = gerar_gabarito()
    # ~8% das linhas vão para a aba "Avulsos" (lançadas fora da aba da obra, com nome de obra variado)
    avulsos = g.sample(frac=0.08, random_state=SEED).index
    g["aba"] = None
    destino = {}
    wb = Workbook(); wb.remove(wb.active)
    mapa = []   # (aba, linha excel, id gabarito)  -> só para validação

    preco_med = {m[0]: m[3] for m in MATERIAIS}
    var_mat = {m[0]: m[5] for m in MATERIAIS}

    def linha_suja(row, estilo, campos):
        """devolve dict campo->valor sujo e uma lista de 'problemas plantados'"""
        out, plant = {}, []
        q, p, t = row.quantidade, row.preco_unitario, row.valor_total
        # erros de conteúdo (raros, um por linha no máximo)
        r = rng.random()
        if r < 0.012:   p = round(p * 10, 2); t = round(q * p, 2); plant.append("zero_a_mais_no_preco")
        elif r < 0.024: t = round(t + rng.choice([-1, 1]) * rng.uniform(5, 300), 2); plant.append("total_nao_bate")
        elif r < 0.040: q = None; plant.append("sem_quantidade")
        elif r < 0.052: p = None; plant.append("sem_preco")
        elif r < 0.060: t = rng.choice(["pago", "ver NF", "a conferir", "-"]); plant.append("texto_no_total")
        out["data"] = sujar_data(row.data, estilo)
        out["obra"] = sujar_texto(row.obra, OBRAS[row.obra], 0.3)
        out["nota_fiscal"] = sujar_nf(row.nota_fiscal)
        out["fornecedor"] = sujar_texto(row.fornecedor, FORNECEDORES[row.fornecedor])
        out["cnpj"] = sujar_cnpj(row.cnpj)
        out["material"] = sujar_texto(row.material, var_mat[row.material])
        out["unidade"] = rng.choice(UNID_VARIACOES[row.unidade])
        out["quantidade"] = None if q is None else sujar_qtd(q, estilo)
        out["preco_unitario"] = None if p is None else sujar_valor(p, estilo)
        out["valor_total"] = t if isinstance(t, str) else sujar_valor(t, estilo)
        out["comprador"] = rng.choice([row.comprador, row.comprador.upper(), row.comprador.lower(), row.comprador[0] + "."])
        return out, plant

    plantados = []
    def escrever_aba(nome, df, estilo, cols, titulo, subtotais, com_obra=False):
        ws = wb.create_sheet(nome)
        r0 = 1
        if titulo:
            ws.cell(1, 1, titulo).font = Font(bold=True, size=13)
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols) + (1 if com_obra else 0))
            ws.cell(2, 1, "Atualizado por: " + rng.choice(COMPRADORES))
            r0 = 4
        heads = ([("Obra", "obra")] if com_obra else []) + cols
        for j, (h, _) in enumerate(heads, 1):
            c = ws.cell(r0, j, h); c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=rng.choice(["FFF2CC", "D9E1F2", "E2EFDA"]))
        r = r0 + 1
        mes_atual = None
        df = df.sort_values("data")
        for _, row in df.iterrows():
            if subtotais and mes_atual is not None and row.data.month != mes_atual:
                ws.cell(r, 1, f"SUBTOTAL {MESES[mes_atual-1].upper()}")
                ws.cell(r, len(heads), round(float(sub), 2)); ws.cell(r, 1).font = Font(bold=True); r += 1
                if rng.random() < 0.7: r += 1   # linha em branco
            if subtotais and row.data.month != mes_atual:
                sub = 0.0
            mes_atual = row.data.month
            vals, plant = linha_suja(row, estilo, cols)
            reps = 1
            if rng.random() < 0.025: reps = 2; plant.append("duplicada_na_aba")
            for k in range(reps):
                for j, (_, campo) in enumerate(heads, 1):
                    ws.cell(r, j, vals[campo])
                mapa.append((nome, r, int(row.id), k))
                for pl in plant: plantados.append((int(row.id), pl, k))
                r += 1
            if subtotais and isinstance(row.valor_total, float): sub += row.valor_total
            if rng.random() < 0.015: r += 1     # linha em branco perdida
        if subtotais:
            ws.cell(r, 1, f"SUBTOTAL {MESES[mes_atual-1].upper()}"); ws.cell(r, len(heads), round(float(sub), 2))
            ws.cell(r, 1).font = Font(bold=True)
        # rodapé com observação solta
        ws.cell(r + 2, 1, "obs: conferir notas do mês com o financeiro")
        for j in range(1, len(heads) + 1):
            ws.column_dimensions[ws.cell(r0, j).column_letter].width = rng.choice([10, 12, 14, 18, 26])

    for nome, filtro, estilo, cols, titulo, subt in LAYOUTS:
        df = g[filtro(g) & ~g.index.isin(avulsos)]
        escrever_aba(nome, df, estilo, cols, titulo, subt)

    # aba avulsos: obras misturadas
    cols_av = [("data", "data"), ("fornecedor", "fornecedor"), ("material", "material"), ("qtd", "quantidade"),
               ("un", "unidade"), ("unit", "preco_unitario"), ("total", "valor_total"), ("nf", "nota_fiscal"),
               ("cnpj", "cnpj"), ("quem", "comprador")]
    escrever_aba("Avulsos (lançar depois)", g.loc[avulsos], "C", cols_av, None, False, com_obra=True)

    # mesma nota lançada em duas abas (na aba da obra e de novo em "Avulsos")
    ws = wb["Avulsos (lançar depois)"]
    ja = set(g.loc[avulsos].id)
    candidatos = g[~g.id.isin(ja)].sample(18, random_state=7)
    r = ws.max_row + 1
    heads = [("Obra", "obra")] + cols_av
    for _, row in candidatos.iterrows():
        vals, _ = linha_suja(row, "C", cols_av)
        for j, (_, campo) in enumerate(heads, 1):
            ws.cell(r, j, vals[campo])
        mapa.append((ws.title, r, int(row.id), 1))
        plantados.append((int(row.id), "duplicada_em_outra_aba", 1))
        r += 1

    os.makedirs(os.path.join(AQUI, "antes"), exist_ok=True)
    os.makedirs(os.path.join(AQUI, "_gabarito"), exist_ok=True)
    wb.save(os.path.join(AQUI, "antes", "compras_obras_2026_1o_semestre.xlsx"))
    g.drop(columns="aba").to_csv(os.path.join(AQUI, "_gabarito", "gabarito.csv"), index=False, sep=";", decimal=",")
    pd.DataFrame(mapa, columns=["aba", "linha", "id", "copia"]).to_csv(os.path.join(AQUI, "_gabarito", "mapa_linhas.csv"), index=False, sep=";")
    pd.DataFrame(plantados, columns=["id", "problema", "copia"]).to_csv(os.path.join(AQUI, "_gabarito", "problemas_plantados.csv"), index=False, sep=";")
    print("gabarito:", len(g), "linhas | linhas escritas no Excel:", len(mapa))

if __name__ == "__main__":
    montar()
