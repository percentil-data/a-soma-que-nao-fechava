"""Compara a base limpa com o gabarito (só possível porque a base é fictícia)."""
import pandas as pd, limpar_compras as L, os
AQUI = os.path.dirname(os.path.abspath(__file__))
def validar():
    base, pend, dups, _ = L.limpar(os.path.join(AQUI, "antes", "compras_obras_2026_1o_semestre.xlsx"))
    g = pd.read_csv(os.path.join(AQUI, "_gabarito", "gabarito.csv"), sep=";", decimal=",", parse_dates=["data"])
    mapa = pd.read_csv(os.path.join(AQUI, "_gabarito", "mapa_linhas.csv"), sep=";")
    plant = pd.read_csv(os.path.join(AQUI, "_gabarito", "problemas_plantados.csv"), sep=";")
    b = base.merge(mapa, on=["aba", "linha"], how="left").merge(g, on="id", suffixes=("", "_g"))
    res = {}
    res["registros únicos no gabarito"] = len(g)
    res["registros na base limpa"] = len(base)
    res["ids do gabarito presentes (sem perda)"] = b.id.nunique()
    res["ids repetidos na base limpa (duplicata não removida)"] = int(b.id.duplicated().sum())
    for c in ["obra", "fornecedor", "material", "unidade", "nota_fiscal", "cnpj", "comprador", "tipo"]:
        gv = b[c + "_g"].astype(str)
        if c == "cnpj": gv = b.cnpj_g.astype(str).str.zfill(14).apply(L.fmt_cnpj)
        res[f"acerto {c}"] = round((b[c].astype(str) == gv).mean() * 100, 2)
    res["acerto data"] = round((pd.to_datetime(b.data) == b.data_g).mean() * 100, 2)
    ok_num = lambda a, c: ((a - c).abs() < 0.011)
    sem_conf = ~b.conferir
    for c in ["quantidade", "preco_unitario", "valor_total"]:
        res[f"acerto {c} (todas)"] = round(ok_num(b[c], b[c + "_g"]).mean() * 100, 2)
        res[f"acerto {c} (fora das pendências)"] = round(ok_num(b[c], b[c + "_g"])[sem_conf].mean() * 100, 2)
    # erros plantados de conteúdo: foram para a pendência?
    conteudo = plant[plant.problema.isin(["zero_a_mais_no_preco", "total_nao_bate"])].merge(mapa, on=["id", "copia"])
    pend_keys = set(zip(pend.aba, pend.linha))
    res["erros de conteúdo plantados enviados à conferência"] = f"{sum((a, l) in pend_keys for a, l in zip(conteudo.aba, conteudo.linha))} de {len(conteudo)}"
    res["total R$ base limpa"] = round(base.valor_total.sum(), 2)
    res["total R$ gabarito"] = round(g.valor_total.sum(), 2)
    return res, b
if __name__ == "__main__":
    r, b = validar()
    for k, v in r.items(): print(f"{k:55s} {v}")
