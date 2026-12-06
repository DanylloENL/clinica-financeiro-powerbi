"""
Classifica os lançamentos bancários da clínica e gera a base tratada do mês.

Uso:
    python classificar_lancamentos.py <pasta_dados_brutos_do_mes> <arquivo_saida.xlsx> [regras.csv]
Ex.:
    python 05_scripts/classificar_lancamentos.py 01_dados_brutos/2026-11 02_dados_tratados/2026-11/clinica_base_tratada_nov2026.xlsx

Lê todos os .csv da pasta: extrato "Extrato 2" (separado por ;) e extrato Stone (separado por vírgula).
"""
import sys, glob, os
import pandas as pd
import openpyxl, re, unicodedata
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from datetime import datetime

def num(x): return float(str(x).strip().replace('R$','').replace('.','').replace(',','.').strip() or 0)
def carregar(pasta):
    out=[]
    for f in sorted(glob.glob(os.path.join(pasta,'*.csv'))):
        head=open(f,encoding='utf-8-sig').readline()
        if head.startswith('CODIGO DA TRANSACAO'):
            d=pd.read_csv(f,sep=';',dtype=str,encoding='utf-8-sig')
            for i,r in d.iterrows():
                out.append(dict(conta='Extrato 2',data=pd.to_datetime(r['DATA'],format='%d/%m/%Y'),hora=None,
                    favorecido=r['DESCRICAO'].strip(),documento=None,tipo_banco=r['TIPO'].strip(),valor=num(r['VALOR']),
                    codigo=r['CODIGO DA TRANSACAO'],arquivo=os.path.basename(f),linha=i+2))
        elif head.startswith('Movimenta'):
            d=pd.read_csv(f,dtype=str,encoding='utf-8-sig')
            for i,r in d.iterrows():
                v=num(r['Valor']); dt=pd.to_datetime(r['Data'],format='%d/%m/%Y %H:%M')
                fav = r['Destino'] if v<0 else r['Origem']
                doc = r['Destino Documento'] if v<0 else r['Origem Documento']
                out.append(dict(conta='Stone',data=dt.normalize(),hora=r['Horário'][:8],favorecido=str(fav).strip(),documento=doc,
                    tipo_banco=r['Tipo'].strip(),valor=v,codigo=None,arquivo=os.path.basename(f),linha=i+2,
                    saldo_antes=num(r['Saldo antes']),saldo_depois=num(r['Saldo depois'])))
    df=pd.DataFrame(out).sort_values(['data','conta','hora'],na_position='first').reset_index(drop=True)
    return df


def carregar_regras(caminho):
    """Lê as regras de classificação de um CSV separado por ';'.
    Colunas: regra;palavras_chave;sentido;natureza;grupo;subcategoria;confianca;observacao;valor_abs_max
    - palavras_chave: termos separados por '|' (sem acento/maiúscula importa) ou 'tipo:<Tipo>@<Conta>'
    - sentido: E (entrada), S (saída) ou * (ambos)
    - valor_abs_max: opcional; a regra só vale se |valor| for menor que esse limite
    A última linha deve ser a regra padrão (R99), usada quando nenhuma outra casa."""
    import csv
    with open(caminho, encoding='utf-8-sig') as f:
        return [tuple(r[c] for c in ['regra','palavras_chave','sentido','natureza','grupo','subcategoria','confianca','observacao'])
                + (float(r['valor_abs_max']) if r.get('valor_abs_max') else None,)
                for r in csv.DictReader(f, delimiter=';')]

MESES=['janeiro','fevereiro','março','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro']
df=carregar(sys.argv[1])
rows=[dict(data=r.data.to_pydatetime(), conta=r.conta, fav=r.favorecido, cat_orig=None, tipo=r.tipo_banco,
           cod=(r.codigo if isinstance(r.codigo,str) else f"{r.arquivo}#L{r.linha}"), valor=round(float(r.valor),2))
      for r in df.itertuples()]
AMES=sorted({x['data'].strftime('%Y-%m') for x in rows})[-1]
d0=min(x['data'] for x in rows); d1=max(x['data'] for x in rows)
PERIODO=f"{MESES[d1.month-1]}/{d1.year} ({d0:%d/%m} a {d1:%d/%m})"

def norm(s):
    return unicodedata.normalize('NFKD',str(s)).encode('ascii','ignore').decode().upper()
# Regras: (id, palavra-chave no favorecido, sentido (E/S/*), natureza, grupo, subcategoria, confianca, observacao)
R = carregar_regras(sys.argv[3] if len(sys.argv) > 3 else os.path.join(os.path.dirname(os.path.abspath(__file__)), 'regras.csv'))
def classify(x):
    f=norm(x['fav']); sent='E' if x['valor']>0 else 'S'
    for rr in R[:-1]:
        if rr[2] not in ('*',sent): continue
        if rr[8] is not None and abs(x['valor']) >= rr[8]: continue
        if rr[1].startswith('tipo:'):
            tipo,conta=rr[1][5:].split('@')
            if x['tipo']==tipo and x['conta']==conta: return rr
            continue
        keys=[norm(k) for k in rr[1].split('|')]
        if any(k in f for k in keys): return rr
    return R[-1]

# overrides específicos de linha
for x in rows:
    rr=classify(x); x['regra']=rr[0]; x['nat'],x['grupo'],x['sub'],x['conf'],x['obs']=rr[3],rr[4],rr[5],rr[6],rr[7]
    if 'UBER' in norm(x['fav']) and x['valor']>0:
        x['sub']='Estorno Uber'; x['obs']='Estorno de corrida (reduz o gasto com transporte)'
rows.sort(key=lambda x:(x['data'],x['conta']))

# ---------- workbook ----------
wb=openpyxl.Workbook()
F='Arial'
H=Font(name=F,bold=True,color='FFFFFF'); HF=PatternFill('solid',fgColor='1F3864')
B=Font(name=F); BB=Font(name=F,bold=True); T=Font(name=F,bold=True,size=14); S=Font(name=F,italic=True,color='595959',size=9)
money='#,##0.00;-#,##0.00;"-"'
thin=Border(top=Side(style='thin',color='808080'))

def header(ws,row,cols,widths):
    for i,(c,w) in enumerate(zip(cols,widths),1):
        cell=ws.cell(row,i,c); cell.font=H; cell.fill=HF; cell.alignment=Alignment(vertical='center',wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width=w

# 1. base_analitica
ws=wb.active; ws.title='base_analitica'
cols=['id','data','ano_mes','conta','favorecido','tipo_banco','valor','entrada','saida','sentido','categoria_original','natureza','grupo','subcategoria','confianca','regra','observacao','codigo_transacao']
header(ws,1,cols,[7,11,9,10,38,26,12,11,11,9,22,15,22,30,11,7,60,38])
for i,x in enumerate(rows,2):
    v=[f"L{i-1:03d}",x['data'],None,x['conta'],x['fav'],x['tipo'],x['valor'],None,None,None,x['cat_orig'],x['nat'],x['grupo'],x['sub'],x['conf'],x['regra'],x['obs'],x['cod']]
    for j,val in enumerate(v,1): ws.cell(i,j,val).font=B
    ws.cell(i,3,f'=YEAR(B{i})&"-"&RIGHT("0"&MONTH(B{i}),2)')
    ws.cell(i,8,f'=MAX(G{i},0)'); ws.cell(i,9,f'=MAX(-G{i},0)')
    ws.cell(i,10,f'=IF(G{i}>=0,"Entrada","Saída")')
    ws.cell(i,2).number_format='dd/mm/yyyy'
    for c in (7,8,9): ws.cell(i,c).number_format=money
    for c in (3,8,9,10): ws.cell(i,c).font=B
n=len(rows)+1
tab=Table(displayName='fLancamentos',ref=f"A1:{get_column_letter(len(cols))}{n}")
tab.tableStyleInfo=TableStyleInfo(name='TableStyleLight9',showRowStripes=True)
ws.add_table(tab); ws.freeze_panes='C2'
NA=f"base_analitica!$L$2:$L${n}"; GR=f"base_analitica!$M$2:$M${n}"; SU=f"base_analitica!$N$2:$N${n}"
EN=f"base_analitica!$H$2:$H${n}"; SA=f"base_analitica!$I$2:$I${n}"; AM=f"base_analitica!$C$2:$C${n}"; ID=f"base_analitica!$A$2:$A${n}"; VA=f"base_analitica!$G$2:$G${n}"

# 2. base_sintetica
ws2=wb.create_sheet('base_sintetica')
combos=sorted({( x['data'].strftime('%Y-%m'),x['nat'],x['grupo'],x['sub']) for x in rows}, key=lambda c:(['Clínica','Pessoal','Não operacional','A confirmar'].index(c[1]),c[2],c[3]))
header(ws2,1,['ano_mes','natureza','grupo','subcategoria','entradas','saidas','saldo','qtd_lancamentos'],[9,16,24,40,13,13,13,15])
for i,c in enumerate(combos,2):
    for j,val in enumerate(c,1): ws2.cell(i,j,val).font=B
    crit=f'{AM},$A{i},{NA},$B{i},{GR},$C{i},{SU},$D{i}'
    ws2.cell(i,5,f'=SUMIFS({EN},{crit})'); ws2.cell(i,6,f'=SUMIFS({SA},{crit})')
    ws2.cell(i,7,f'=E{i}-F{i}'); ws2.cell(i,8,f'=COUNTIFS({crit})')
    for c in (5,6,7): ws2.cell(i,c).number_format=money
    for c in range(5,9): ws2.cell(i,c).font=B
m=len(combos)+1
t2=Table(displayName='fSintetica',ref=f"A1:H{m}"); t2.tableStyleInfo=TableStyleInfo(name='TableStyleLight9',showRowStripes=True); ws2.add_table(t2)
ws2.freeze_panes='A2'
tot=m+2
ws2.cell(tot,4,'Total (confere com a base analítica)').font=BB
for c,col in ((5,'E'),(6,'F'),(7,'G'),(8,'H')):
    ws2.cell(tot,c,f'=SUM({col}2:{col}{m})').font=BB; ws2.cell(tot,c).number_format=money if c<8 else '0'
ws2.cell(tot+1,4,'Diferença vs. base analítica (esperado 0)').font=S
ws2.cell(tot+1,7,f'=ROUND(G{tot}-SUM({VA}),2)').font=S

# 3. resumo (DRE gerencial)
ws3=wb.create_sheet('resumo_clinica')
ws3.column_dimensions['A'].width=46; ws3.column_dimensions['B'].width=15; ws3.column_dimensions['C'].width=12; ws3.column_dimensions['D'].width=60
ws3['A1']=f'Resumo gerencial · Clínica · {PERIODO}'; ws3['A1'].font=T
ws3['A2']='Calculado a partir da base_analitica. % sobre a receita bruta.'; ws3['A2'].font=S
ws3['A3']='Mês (ano_mes)'; ws3['A3'].font=BB; ws3['B3']=AMES; ws3['B3'].font=Font(name=F,color='0000FF',bold=True)
ws3['B3'].fill=PatternFill('solid',fgColor='FFFF00'); ws3['D3']='Troque o mês aqui quando houver novos meses na base'; ws3['D3'].font=S
for c,h in zip('ABCD',['Linha','Valor (R$)','% receita','Leitura']):
    x=ws3[f'{c}5']; x.value=h; x.font=H; x.fill=HF
def sg(nat,grp): return f'SUMIFS({VA},{AM},$B$3,{NA},"{nat}",{GR},"{grp}")'
lines=[
 ('Receita bruta',f'={sg("Clínica","Receita")}','Vendas Pix + cartão + recebíveis Stone',True),
 ('(-) Devoluções a pacientes',f'={sg("Clínica","Deduções da receita")}','',False),
 ('Receita líquida','=B6+B7','',True),
 ('(-) Insumos e fornecedores',f'={sg("Clínica","Insumos")}','Custo direto dos procedimentos',False),
 ('Margem bruta','=B8+B9','',True),
 ('(-) Marketing',f'={sg("Clínica","Marketing")}','Tráfego pago + social media + ferramentas',False),
 ('(-) Ocupação (aluguel)',f'={sg("Clínica","Ocupação")}','',False),
 ('Resultado operacional da clínica','=B10+B11+B12','O que a clínica gerou no período',True),
 ('(-) Retiradas da sócia (Pix p/ ela)',f'={sg("Não operacional","Retiradas da sócia")}','',False),
 ('(-) Gastos pessoais pagos pelas contas da clínica',f'=SUMIFS({VA},{AM},$B$3,{NA},"Pessoal")','Inclui consórcio pessoal. Mistura PF/PJ — ponto de atenção',False),
 ('(-) CDB (aplicações − resgates)',f'={sg("Não operacional","Investimentos")}','Negativo = guardou; positivo = tirou da aplicação',False),
 ('(+/-) Transferências familiares (líquido)',f'={sg("Não operacional","Transferências familiares")}','',False),
 ('(-) Lançamentos a confirmar',f'=SUMIFS({VA},{AM},$B$3,{NA},"A confirmar")','Ver aba pendencias',False),
 ('Variação de caixa do período','=SUM(B13:B18)','Deve bater com entradas − saídas dos extratos',True),
]
for i,(lab,f,obs,bold) in enumerate(lines,6):
    ws3.cell(i,1,lab).font=BB if bold else B
    ws3.cell(i,2,f).font=BB if bold else B; ws3.cell(i,2).number_format=money
    ws3.cell(i,3,f'=IF($B$6=0,0,B{i}/$B$6)').font=S; ws3.cell(i,3).number_format='0.0%;-0.0%;"-"'
    ws3.cell(i,4,obs).font=S
    if bold:
        for c in range(1,5): ws3.cell(i,c).border=thin
ws3['A21']='Checagem: variação de caixa pelos extratos'; ws3['A21'].font=S
ws3['B21']=f'=SUMIFS({VA},{AM},$B$3)'; ws3['B21'].number_format=money; ws3['B21'].font=S
ws3['A22']='Diferença (esperado 0)'; ws3['A22'].font=S
ws3['B22']='=ROUND(B19-B21,2)'; ws3['B22'].font=S

# 4. pendencias
ws4=wb.create_sheet('pendencias')
header(ws4,1,['id','data','conta','favorecido','valor','classificação atual','pergunta para a clínica','resposta'],[7,11,10,38,12,32,70,30])
pend=[(i,x) for i,x in enumerate(rows,1) if x['conf']=='Baixa' or x['nat']=='A confirmar']
for k,(i,x) in enumerate(pend,2):
    vals=[f"L{i:03d}",x['data'],x['conta'],x['fav'],x['valor'],f"{x['nat']} › {x['grupo']}",x['obs'] or 'Qual a finalidade?',None]
    for j,val in enumerate(vals,1): ws4.cell(k,j,val).font=B
    ws4.cell(k,2).number_format='dd/mm/yyyy'; ws4.cell(k,5).number_format=money
    ws4.cell(k,8).fill=PatternFill('solid',fgColor='FFFF00')
ws4.freeze_panes='A2'
if not pend: ws4.cell(2,1,'Nenhuma pendência em aberto neste mês.').font=BB
ws4.cell(len(pend)+4,1,'Preencha a coluna "resposta" (amarela). Depois a classificação é ajustada na base_analitica.').font=S

# 5. regras
ws5=wb.create_sheet('regras_classificacao')
header(ws5,1,['regra','palavra-chave no favorecido (| = ou)','sentido','natureza','grupo','subcategoria','confianca','observacao'],[7,52,9,15,24,38,11,70])
for i,rr in enumerate(R,2):
    for j,val in enumerate(rr[:8],1): ws5.cell(i,j,val).font=B
ws5.cell(len(R)+3,1,'Sentido: E = entrada, S = saída, * = ambos. A primeira regra que casar com o favorecido é aplicada. Novos meses: rodar as mesmas regras e só tratar o que cair em R99.').font=S

# 6. dicionario
ws6=wb.create_sheet('dicionario')
ws6.column_dimensions['A'].width=22; ws6.column_dimensions['B'].width=95
d=[('Camadas',''),('base_analitica','1 linha = 1 lançamento dos extratos (Stone + Extrato 2), com a classificação tratada. Fonte: arquivos CSV dos extratos em 01_dados_brutos.'),
('base_sintetica','Agregado por ano_mes × natureza × grupo × subcategoria. É a base que alimenta o dashboard.'),
('resumo_clinica','DRE gerencial simplificada do mês.'),('pendencias','Lançamentos com classificação incerta para validar com a clínica.'),
('regras_classificacao','Regras de-para usadas na classificação (reaproveitáveis nos próximos meses).'),('',''),
('Natureza',''),('Clínica','Receita e despesa da operação da clínica — entra no resultado.'),
('Pessoal','Gasto da vida pessoal pago pela conta da clínica — fica fora do resultado, mas mostra a mistura PF/PJ.'),
('Não operacional','Movimenta caixa, mas não é receita nem despesa: CDB, consórcio, retiradas da sócia, transferências da família.'),
('A confirmar','Sem informação suficiente; ver aba pendencias.'),('',''),
('Confiança','Alta = identificado no extrato ou confirmado pela clínica · Média = inferido pelo estabelecimento · Baixa = palpite, precisa validar.'),
('valor','Positivo = entrada, negativo = saída (R$).')]
for i,(a,b) in enumerate(d,1):
    ws6.cell(i,1,a).font=BB if b=='' or a in('Camadas','Natureza') else BB; ws6.cell(i,2,b).font=B
    ws6.cell(i,2).alignment=Alignment(wrap_text=True)

wb.move_sheet('resumo_clinica',-2)
wb.save(sys.argv[2])
print(len(rows),len(pend))
