"""
Monta o Excel final (o "depois") a partir do resultado de limpar_compras.py.
Uso: python gerar_excel_final.py
Saída: depois/compras_obras_2026_base_limpa.xlsx
"""
import os, datetime as dt
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L
import limpar_compras as LC

AQUI = os.path.dirname(os.path.abspath(__file__))
ENTRADA = os.path.join(AQUI, "antes", "compras_obras_2026_1o_semestre.xlsx")
SAIDA = os.path.join(AQUI, "depois", "compras_obras_2026_base_limpa.xlsx")

NAVY, AZUL, CLARO, OFF, CINZA = "0B1F3B", "2E6B9F", "A7C0DD", "F8FAFC", "475569"
F = "Arial"
H_FONT = Font(name=F, bold=True, color="FFFFFF", size=10)
H_FILL = PatternFill("solid", fgColor=NAVY)
BODY = Font(name=F, size=10)
INPUT = PatternFill("solid", fgColor="FFF2CC")
FINO = Side(style="thin", color="D9DEE5")
MOEDA = '"R$" #,##0.00;-"R$" #,##0.00;"–"'
MOEDA0 = '"R$" #,##0;-"R$" #,##0;"–"'
NUM = '#,##0.##'

def titulo(ws, texto, sub=None):
    ws["A1"] = texto; ws["A1"].font = Font(name=F, bold=True, size=14, color=NAVY)
    if sub: ws["A2"] = sub; ws["A2"].font = Font(name=F, size=10, color=CINZA)

def cabecalho(ws, linha, nomes, larguras):
    for j, (n, w) in enumerate(zip(nomes, larguras), 1):
        c = ws.cell(linha, j, n); c.font = H_FONT; c.fill = H_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[L(j)].width = w
    ws.row_dimensions[linha].height = 30

def tabela(ws, ref, nome):
    t = Table(displayName=nome, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    ws.add_table(t)

def main():
    base, pend, dups, abas = LC.limpar(ENTRADA)
    log = dict(LC.LOG)
    sug = dict(LC.SUG)
    wb = Workbook()

    # ------------------------------------------------ Leia-me
    ws = wb.active; ws.title = "Leia-me"
    titulo(ws, "Compras das obras · 1º semestre/2026 · base limpa",
           "Percentil Data · DADOS FICTÍCIOS, criados para demonstração. Nenhum nome ou CNPJ corresponde a empresa real.")
    texto = [
        ("O que é", "A planilha original de compras (6 abas, digitadas por pessoas diferentes) consolidada numa base única, padronizada e auditável."),
        ("Base limpa", "Uma linha por item de nota fiscal. A coluna Origem diz de qual aba e linha da planilha original veio cada registro."),
        ("Pendências", "Lançamentos que precisam de conferência humana. Nada foi corrigido no chute: há um valor sugerido e você decide."),
        ("Como decidir", "Na aba Pendências, preencha a coluna Decisão (células amarelas) com 'Usar sugestão' ou 'Manter lançado'. O Resumo se atualiza sozinho."),
        ("Resumo", "Gasto por obra e mês, por categoria, e os indicadores principais. Tudo em fórmulas sobre a Base limpa."),
        ("Qualidade", "O que o script encontrou e corrigiu, com as quantidades. Serve de relatório antes x depois."),
        ("Duplicatas", "Itens lançados duas vezes (na mesma aba ou em outra) que foram retirados da base, para conferência."),
        ("Refazer", "Para processar uma nova planilha: python limpar_compras.py e python gerar_excel_final.py."),
    ]
    for i, (a, b) in enumerate(texto, 4):
        ws.cell(i, 1, a).font = Font(name=F, bold=True, size=10, color=NAVY)
        c = ws.cell(i, 2, b); c.font = BODY; c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[i].height = 30
    ws.cell(13, 1, "Legenda").font = Font(name=F, bold=True, size=10, color=NAVY)
    ws.cell(13, 2, "Células amarelas: para você preencher. Linhas marcadas em amarelo na Base limpa: em conferência.").font = BODY
    ws.cell(13, 2).fill = INPUT
    ws.column_dimensions["A"].width = 16; ws.column_dimensions["B"].width = 110

    # ------------------------------------------------ Pendências (antes da base, porque a base consulta)
    wp = wb.create_sheet("Pendências")
    titulo(wp, "Pendências para conferência", "Preencha a Decisão. Sugestão = valor que o script calculou a partir dos outros campos ou do padrão de preço do material.")
    cols = ["Nº", "Origem", "Data", "Obra", "Nota fiscal", "Material", "Motivo", "Total lançado", "Total sugerido", "Decisão", "Observação"]
    cabecalho(wp, 4, cols, [5, 30, 11, 22, 11, 32, 52, 14, 14, 16, 30])
    bidx = base.set_index(["aba", "linha"])
    pend_u = pend.drop_duplicates(["aba", "linha", "motivo"]).reset_index(drop=True)
    for i, p in pend_u.iterrows():
        r = 5 + i
        reg = bidx.loc[(p.aba, p.linha)]
        tot_sug = sug.get((p.aba, p.linha), (None, None))[1]
        vals = [i + 1, f"{p.aba} · linha {p.linha}", reg.data, reg.obra, reg.nota_fiscal, reg.material,
                p.motivo, reg.valor_total, tot_sug, None, None]
        for j, v in enumerate(vals, 1):
            c = wp.cell(r, j, v); c.font = BODY; c.border = Border(bottom=FINO)
        wp.cell(r, 3).number_format = "dd/mm/yyyy"
        wp.cell(r, 8).number_format = MOEDA; wp.cell(r, 9).number_format = MOEDA
        wp.cell(r, 10).fill = INPUT; wp.cell(r, 11).fill = INPUT
    ult_p = 4 + len(pend_u)
    dv = DataValidation(type="list", formula1='"Usar sugestão,Manter lançado"', allow_blank=True)
    wp.add_data_validation(dv); dv.add(f"J5:J{ult_p}")
    tabela(wp, f"A4:K{ult_p}", "Pendencias")
    wp.freeze_panes = "C5"

    # ------------------------------------------------ Base limpa
    wbs = wb.create_sheet("Base limpa", 1)
    titulo(wbs, "Base limpa", f"{len(base)} itens · fonte: {os.path.basename(ENTRADA)} · Total considerado = lançado, ou o sugerido quando a pendência foi decidida como 'Usar sugestão'")
    cols = ["Data", "Mês", "Obra", "Nota fiscal", "Fornecedor", "CNPJ", "Material", "Categoria", "Unidade",
            "Quantidade", "Preço unitário", "Total lançado", "Total considerado", "Tipo", "Comprador", "Conferir", "Origem"]
    cabecalho(wbs, 4, cols, [11, 9, 22, 10, 28, 19, 34, 18, 8, 11, 13, 14, 15, 11, 11, 9, 30])
    for i, b in enumerate(base.itertuples(), 5):
        vals = [b.data, b.mes, b.obra, int(b.nota_fiscal) if b.nota_fiscal else None, b.fornecedor, b.cnpj, b.material,
                b.categoria, b.unidade, b.quantidade, b.preco_unitario, b.valor_total, None, b.tipo, b.comprador,
                "Sim" if b.conferir else "", b.origem]
        for j, v in enumerate(vals, 1):
            c = wbs.cell(i, j, v); c.font = BODY
        # Total considerado: usa a sugestão só se a pendência foi decidida assim
        wbs.cell(i, 13, f'=IFERROR(IF(INDEX(\'Pendências\'!$J$5:$J${ult_p},MATCH(Q{i},\'Pendências\'!$B$5:$B${ult_p},0))="Usar sugestão",'
                        f'INDEX(\'Pendências\'!$I$5:$I${ult_p},MATCH(Q{i},\'Pendências\'!$B$5:$B${ult_p},0)),L{i}),L{i})').font = BODY
        wbs.cell(i, 1).number_format = "dd/mm/yyyy"
        wbs.cell(i, 10).number_format = NUM
        for j in (11, 12, 13): wbs.cell(i, j).number_format = MOEDA
    ult_b = 4 + len(base)
    tabela(wbs, f"A4:Q{ult_b}", "BaseLimpa")
    wbs.conditional_formatting.add(f"A5:Q{ult_b}", FormulaRule(formula=[f'$P5="Sim"'], fill=PatternFill("solid", fgColor="FFF2CC")))
    wbs.freeze_panes = "D5"

    # ------------------------------------------------ Resumo (fórmulas)
    wr = wb.create_sheet("Resumo", 1)
    titulo(wr, "Resumo das compras · 1º semestre/2026", "Valores em R$, pelo Total considerado da Base limpa. Mudam conforme as decisões na aba Pendências.")
    B = "'Base limpa'"
    rng = lambda col: f"{B}!${col}$5:${col}${ult_b}"
    kpis = [("Total considerado", f"=SUM({rng('M')})", MOEDA0),
            ("Total lançado (sem decisões)", f"=SUM({rng('L')})", MOEDA0),
            ("Itens na base", f"=COUNTA({rng('Q')})", "#,##0"),
            ("Pendências sem decisão", f"=COUNTA('Pendências'!$B$5:$B${ult_p})-COUNTA('Pendências'!$J$5:$J${ult_p})", "#,##0"),
            ("Devoluções (R$)", f'=SUMIFS({rng("M")},{rng("N")},"Devolução")', MOEDA0)]
    for j, (nome, f, fmt) in enumerate(kpis):
        col = 1 + j * 2
        c = wr.cell(4, col, nome); c.font = Font(name=F, size=9, color=CINZA)
        c = wr.cell(5, col, f); c.font = Font(name=F, size=14, bold=True, color=NAVY); c.number_format = fmt
    meses = sorted(base.mes.dropna().unique())
    nomes_mes = {"01": "jan", "02": "fev", "03": "mar", "04": "abr", "05": "mai", "06": "jun"}
    r0 = 8
    wr.cell(r0 - 1, 1, "Gasto por obra e mês").font = Font(name=F, bold=True, size=11, color=NAVY)
    cab = ["Obra"] + [f"{nomes_mes[m[5:]]}/{m[2:4]}" for m in meses] + ["Total"]
    for j, n in enumerate(cab, 1):
        c = wr.cell(r0, j, n); c.font = H_FONT; c.fill = H_FILL; c.alignment = Alignment(horizontal="center")
    obras = list(LC.OBRAS)
    for i, o in enumerate(obras, r0 + 1):
        wr.cell(i, 1, o).font = BODY
        for j, m in enumerate(meses, 2):
            c = wr.cell(i, j, f'=SUMIFS({rng("M")},{rng("C")},$A{i},{rng("B")},"{m}")')
            c.number_format = MOEDA0; c.font = BODY
        c = wr.cell(i, len(meses) + 2, f"=SUM(B{i}:{L(len(meses)+1)}{i})"); c.number_format = MOEDA0; c.font = Font(name=F, bold=True, size=10)
    rt = r0 + 1 + len(obras)
    wr.cell(rt, 1, "Total").font = Font(name=F, bold=True, size=10)
    for j in range(2, len(meses) + 3):
        c = wr.cell(rt, j, f"=SUM({L(j)}{r0+1}:{L(j)}{rt-1})"); c.number_format = MOEDA0; c.font = Font(name=F, bold=True, size=10)
        c.border = Border(top=Side(style="thin", color=NAVY))
    # por categoria x obra
    r1 = rt + 3
    wr.cell(r1 - 1, 1, "Gasto por categoria").font = Font(name=F, bold=True, size=11, color=NAVY)
    for j, n in enumerate(["Categoria"] + obras + ["Total", "% do total"], 1):
        c = wr.cell(r1, j, n); c.font = H_FONT; c.fill = H_FILL; c.alignment = Alignment(horizontal="center", wrap_text=True)
    cats = list(dict.fromkeys(m[1] for m in LC.MATERIAIS))
    for i, cat in enumerate(cats, r1 + 1):
        wr.cell(i, 1, cat).font = BODY
        for j, o in enumerate(obras, 2):
            c = wr.cell(i, j, f'=SUMIFS({rng("M")},{rng("H")},$A{i},{rng("C")},{L(j)}${r1})'); c.number_format = MOEDA0; c.font = BODY
        c = wr.cell(i, len(obras) + 2, f"=SUM(B{i}:{L(len(obras)+1)}{i})"); c.number_format = MOEDA0; c.font = Font(name=F, bold=True, size=10)
        c = wr.cell(i, len(obras) + 3, f"=IF($A$5=0,0,{L(len(obras)+2)}{i}/$A$5)"); c.number_format = "0.0%"; c.font = BODY
    wr.column_dimensions["A"].width = 26
    for j in range(2, 10): wr.column_dimensions[L(j)].width = 15

    # ------------------------------------------------ Qualidade (antes x depois)
    wq = wb.create_sheet("Qualidade")
    titulo(wq, "Qualidade dos dados · antes x depois", f"Números produzidos pelo script limpar_compras.py em {dt.date.today():%d/%m/%Y} (valores fixos deste processamento).")
    # soma "ingênua" que o Excel faria na planilha original
    wbo = load_workbook(ENTRADA, data_only=True)
    soma_ing, textos = 0.0, 0
    for s in wbo.worksheets:
        rows = list(s.iter_rows(values_only=True))
        for k, rr in enumerate(rows[:15]):
            m = {j: LC.campo_do_cabecalho(v) for j, v in enumerate(rr) if v is not None}
            if sum(1 for v in m.values() if v) >= 5:
                col = [j for j, c in m.items() if c == "valor_total"][0]; hi = k; break
        for rr in rows[hi + 1:]:
            v = rr[col] if col < len(rr) else None
            if isinstance(v, (int, float)): soma_ing += v
            elif v is not None and str(v).strip(): textos += 1
    linhas = [
        ("ANTES", None),
        ("Abas na planilha original", len(abas)),
        ("Linhas de dados lidas", log.get("linhas de dados lidas", 0)),
        ("Soma da coluna Total feita direto no Excel (R$)", round(soma_ing, 2)),
        ("Valores de total gravados como texto (o Excel ignora na soma)", textos),
        ("DEPOIS", None),
        ("Itens na base limpa", len(base)),
        ("Total lançado na base limpa (R$)", round(base.valor_total.sum(), 2)),
        ("Lançamentos enviados à conferência", int(base.conferir.sum())),
        ("Tempo de processamento (segundos)", log.get("tempo de execução (s)")),
        ("O QUE FOI FEITO", None),
    ]
    ordem = sorted([(k, v) for k, v in log.items() if k not in ("linhas de dados lidas", "tempo de execução (s)") and v],
                   key=lambda x: -x[1])
    linhas += [(k[0].upper() + k[1:], v) for k, v in ordem]
    cabecalho(wq, 4, ["Indicador", "Quantidade"], [70, 18])
    for i, (k, v) in enumerate(linhas, 5):
        c = wq.cell(i, 1, k)
        if v is None:
            c.font = Font(name=F, bold=True, size=10, color=AZUL); continue
        c.font = BODY
        c2 = wq.cell(i, 2, v); c2.font = BODY
        c2.number_format = MOEDA if "(R$)" in k else ("0.00" if "segundos" in k else "#,##0")

    # ------------------------------------------------ Duplicatas removidas
    wd = wb.create_sheet("Duplicatas removidas")
    titulo(wd, "Duplicatas removidas", "Mesmo item da mesma nota (obra, NF, material, quantidade e preço) lançado mais de uma vez. Ficou na base só o primeiro.")
    cabecalho(wd, 4, ["Origem", "Data", "Obra", "Nota fiscal", "Material", "Quantidade", "Total"], [30, 11, 22, 11, 34, 11, 14])
    for i, d in enumerate(dups.sort_values(["obra", "nota_fiscal"]).itertuples(), 5):
        for j, v in enumerate([f"{d.aba} · linha {d.linha}", d.data, d.obra, d.nota_fiscal, d.material, d.quantidade, d.valor_total], 1):
            c = wd.cell(i, j, v); c.font = BODY
        wd.cell(i, 2).number_format = "dd/mm/yyyy"; wd.cell(i, 6).number_format = NUM; wd.cell(i, 7).number_format = MOEDA

    # ------------------------------------------------ Dicionário
    wdi = wb.create_sheet("Dicionário")
    titulo(wdi, "Dicionário de dados · Base limpa")
    dic = [("Data", "Data da compra (dd/mm/aaaa). Lida de 8 formatos diferentes da planilha original."),
           ("Mês", "Ano-mês da compra (aaaa-mm), para agrupar."),
           ("Obra", "Nome padrão da obra."), ("Nota fiscal", "Número da NF, só dígitos e sem zeros à esquerda."),
           ("Fornecedor", "Nome oficial do cadastro de fornecedores."), ("CNPJ", "CNPJ formatado, com dígito verificador conferido."),
           ("Material", "Descrição padrão do cadastro de materiais."), ("Categoria", "Grupo do material."),
           ("Unidade", "Unidade padrão (saco, m³, barra, kg, un, chapa, rolo, lata, balde)."),
           ("Quantidade", "Quantidade comprada. Negativa nas devoluções."), ("Preço unitário", "R$ por unidade."),
           ("Total lançado", "Total como estava na planilha (convertido para número)."),
           ("Total considerado", "Fórmula: total lançado, ou o sugerido quando a pendência foi decidida como 'Usar sugestão'."),
           ("Tipo", "Compra ou Devolução."), ("Comprador", "Quem fez a compra."),
           ("Conferir", "'Sim' quando o lançamento está na aba Pendências."),
           ("Origem", "Aba e linha da planilha original. Garante rastreabilidade de cada número.")]
    cabecalho(wdi, 3, ["Coluna", "Descrição"], [20, 100])
    for i, (a, b) in enumerate(dic, 4):
        wdi.cell(i, 1, a).font = Font(name=F, bold=True, size=10); wdi.cell(i, 2, b).font = BODY

    for s in wb.worksheets:
        s.sheet_view.showGridLines = False
    os.makedirs(os.path.dirname(SAIDA), exist_ok=True)
    wb.save(SAIDA)
    print("salvo:", SAIDA, "| pendências:", len(pend_u), "| soma ingênua:", round(soma_ing, 2), "| textos:", textos)

if __name__ == "__main__":
    main()
