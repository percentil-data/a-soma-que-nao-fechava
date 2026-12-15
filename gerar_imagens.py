"""Imagens do case (antes x depois e carrossel do Instagram)."""
import os, datetime as dt
from PIL import Image, ImageDraw, ImageFont
import pandas as pd
import limpar_compras as L
AQUI = os.path.dirname(os.path.abspath(__file__))
ID = os.path.join(AQUI, '..', '..', '01 Identidade Visual')
FD = os.path.join(ID, 'Fontes') + os.sep
LOGO = os.path.join(ID, 'Logo', 'logo-horizontal-escuro.png')
NAV=(15,23,42); CARD=(30,41,59); LB=(167,192,221); BL=(46,107,159); W=(248,250,252); G=(148,163,184)
RED=(248,113,113); LINE=(51,65,85)
f=lambda n,s: ImageFont.truetype(FD+n,s)
ESCOLHA=[("Avulsos (lançar depois)",78),("Galpão Serra 1ºT",139),("IPE 2T",6),("Escola",262),
         ("IPE 2T",204),("Ipê jan-mar",22),("Galpão Serra 1ºT",165),("galpao 2T",160),("Galpão Serra 1ºT",128)]
base,pend,dups,_=L.limpar(os.path.join(AQUI,"antes","compras_obras_2026_1o_semestre.xlsx"))
raw,_=L.ler_planilha(os.path.join(AQUI,"antes","compras_obras_2026_1o_semestre.xlsx"))
raw=pd.DataFrame(raw).set_index(["aba","linha"]); bi=base.set_index(["aba","linha"])
def s(v):
    if v is None or (isinstance(v,float) and pd.isna(v)): return "(vazio)"
    if isinstance(v,dt.datetime): return v.strftime("%d/%m/%Y")
    return str(v).strip() if str(v).strip() else "(vazio)"
def br(x,c=2): return f"{x:,.{c}f}".replace(",","X").replace(".",",").replace("X",".")
antes=[]; depois=[]
for k in ESCOLHA:
    r=raw.loc[k]; b=bi.loc[k]
    antes.append([s(r.data), s(r.obra_lida) if isinstance(r.obra_lida, str) else f"aba: {k[0]}", s(r.fornecedor), s(r.material), s(r.unidade), s(r.quantidade), s(r.valor_total)])
    q=b.quantidade; qs=br(q,0) if float(q).is_integer() else br(q)
    depois.append([b.data.strftime("%d/%m/%Y"), b.obra, b.fornecedor, b.material, b.unidade, qs, "R$ "+br(b.valor_total)])
def cut(d,t,font,w):
    if d.textlength(t,font=font)<=w: return t
    while d.textlength(t+"…",font=font)>w: t=t[:-1]
    return t+"…"
def tabela(img,x,y,heads,rows,ws,cor_txt,font_h,font_b,rh=46):
    d=ImageDraw.Draw(img); cx=x
    for h,w in zip(heads,ws): d.text((cx+10,y),h,font=font_h,fill=G); cx+=w
    y+=rh*0.8; d.line([(x,y),(x+sum(ws),y)],fill=LINE,width=2); y+=10
    for row in rows:
        cx=x
        for v,w in zip(row,ws):
            d.text((cx+10,y+8),cut(d,v,font_b,w-18),font=font_b,fill=cor_txt); cx+=w
        y+=rh; d.line([(x,y),(x+sum(ws),y)],fill=LINE,width=1)
    return y
H=["Data","Obra","Fornecedor","Material","Un.","Qtd.","Total"]
WS=[170,230,330,420,90,110,190]
# ---- imagem antes x depois (paisagem, para case/LinkedIn)
img=Image.new("RGB",(1680,1180),NAV); d=ImageDraw.Draw(img)
d.text((60,50),"ANTES · como estava na planilha",font=f("Montserrat-Bold.ttf",30),fill=RED)
y=tabela(img,40,110,H,antes,WS,W,f("OpenSans-SemiBold.ttf",20),f("OpenSans-Regular.ttf",21))
d.text((60,y+40),"DEPOIS · base limpa",font=f("Montserrat-Bold.ttf",30),fill=LB)
y=tabela(img,40,y+100,H,depois,WS,W,f("OpenSans-SemiBold.ttf",20),f("OpenSans-Regular.ttf",21))
d.text((60,y+30),"Mesmos 9 lançamentos. Dados fictícios.",font=f("OpenSans-Regular.ttf",20),fill=G)
img=img.crop((0,0,1680,y+90)); img.save(os.path.join(AQUI,"imagens","antes-depois.png"))
# ---- carrossel
logo=Image.open(LOGO).convert("RGBA"); logo.thumbnail((260,90))
def slide(n):
    c=Image.new("RGB",(1080,1350),NAV); d=ImageDraw.Draw(c)
    c.paste(logo,(60,1350-60-logo.height),logo)
    d.text((1020,1350-60-logo.height//2),"@percentildata",font=f("OpenSans-Regular.ttf",26),fill=G,anchor="rm")
    if n: d.text((60,110),n,font=f("Montserrat-SemiBold.ttf",28),fill=LB)
    return c,d
def wrap(d,t,font,w):
    out,l=[],""
    for x in t.split():
        tt=(l+" "+x).strip()
        if d.textlength(tt,font=font)<=w: l=tt
        else: out.append(l); l=x
    return out+[l]
def bloco(d,y,t,font,cor,w=960,g=1.3):
    for l in wrap(d,t,font,w): d.text((60,y),l,font=font,fill=cor); y+=int(font.size*g)
    return y
NFORN=raw.fornecedor.astype(str).nunique()
Q=pd.read_csv(os.path.join(AQUI,"_gabarito","gabarito.csv"),sep=";",decimal=",")
from openpyxl import load_workbook
soma_ing=1309219.83

wbq=load_workbook(os.path.join(AQUI,"depois","compras_obras_2026_base_limpa.xlsx"),data_only=True)["Qualidade"]
q={r[0]:r[1] for r in wbq.iter_rows(min_row=5,values_only=True) if r[0]}
soma_ing=q["Soma da coluna Total feita direto no Excel (R$)"]; textos=q["Valores de total gravados como texto (o Excel ignora na soma)"]
real=Q.valor_total.sum()
mi=lambda v: br(v/1e6,1)
sl=[]
c,d=slide("CASE PERCENTIL DATA · DADOS FICTÍCIOS")
y=bloco(d,170,"A soma da planilha dizia:",f("Montserrat-Bold.ttf",56),W)
d.text((60,y+20),f"R$ {mi(soma_ing)} mi",font=f("Montserrat-ExtraBold.ttf",130),fill=RED)
y=bloco(d,y+200,"O gasto real das três obras era:",f("Montserrat-Bold.ttf",56),W)
d.text((60,y+20),f"R$ {mi(real)} mi",font=f("Montserrat-ExtraBold.ttf",130),fill=LB)
bloco(d,y+220,"Arraste para ver onde foi parar a diferença →",f("OpenSans-Regular.ttf",32),G)
sl.append(c)
c,d=slide("2/4 · O PROBLEMA")
d.text((60,160),"Uma planilha, seis jeitos de digitar",font=f("Montserrat-ExtraBold.ttf",52),fill=W)
itens=[(f"{textos}","totais gravados como texto, que o Excel ignora na soma"),
       ("8","formatos de data diferentes, alguns sem o ano"),
       ("43","itens lançados duas vezes, na mesma aba ou em outra"),
       (str(NFORN),"grafias diferentes para os mesmos 9 fornecedores"),
       ("29","lançamentos com valor suspeito (zero a mais, total que não bate)")]
y=300
for k,v in itens:
    d.text((60,y),k,font=f("Montserrat-ExtraBold.ttf",72),fill=LB)
    y2=bloco(d,y+12,v,f("OpenSans-Regular.ttf",34),W,w=700) if False else None
    yy=y+14
    for l in wrap(d,v,f("OpenSans-Regular.ttf",34),720): d.text((300,yy),l,font=f("OpenSans-Regular.ttf",34),fill=W); yy+=44
    y=max(y+120,yy+40)
sl.append(c)
c,d=slide("3/4 · ANTES E DEPOIS")
d.text((60,160),"Os mesmos lançamentos",font=f("Montserrat-ExtraBold.ttf",56),fill=W)
sel=[0,2,3,6,8]
H3=["Data","Material","Qtd.","Total"]; W3=[220,400,130,210]
fh=f("OpenSans-SemiBold.ttf",24); fb=f("OpenSans-Regular.ttf",27)
d.text((60,262),"ANTES",font=f("Montserrat-Bold.ttf",30),fill=RED)
y=tabela(c,50,310,H3,[[antes[i][0],antes[i][3],antes[i][5],antes[i][6]] for i in sel],W3,W,fh,fb,rh=54)
d.text((60,y+40),"DEPOIS",font=f("Montserrat-Bold.ttf",30),fill=LB)
tabela(c,50,y+88,H3,[[depois[i][0],depois[i][3],depois[i][5],depois[i][6]] for i in sel],W3,W,fh,fb,rh=54)
sl.append(c)
c,d=slide("4/4 · O RESULTADO")
d.text((60,160),"Uma base que dá para confiar",font=f("Montserrat-ExtraBold.ttf",54),fill=W)
res=[("1.127","itens numa base única, cada um com a aba e a linha de origem"),
     ("100%","de acerto contra o gabarito nos lançamentos sem pendência"),
     ("29","casos suspeitos separados para conferência, com valor sugerido"),
     ("1,5 s","para refazer tudo quando chegar a planilha do próximo mês")]
y=300
for k,v in res:
    d.text((60,y),k,font=f("Montserrat-ExtraBold.ttf",64),fill=LB); yy=y+12
    for l in wrap(d,v,f("OpenSans-Regular.ttf",34),680): d.text((340,yy),l,font=f("OpenSans-Regular.ttf",34),fill=W); yy+=44
    y=max(y+125,yy+40)
bloco(d,y+10,"Python para limpar, Excel para usar. Sua planilha está assim? Fale com a gente.",f("OpenSans-SemiBold.ttf",34),LB)
sl.append(c)
for i,x in enumerate(sl,1): x.save(os.path.join(AQUI,"imagens",f"instagram-{i}-de-4-1080x1350.png"))
print("ok", soma_ing, real)
