"""Build the fictional workbook and calculate independent expected totals."""
from datetime import date
from pathlib import Path
import argparse
import json
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as col

root = Path(__file__).resolve().parents[1]
parser = argparse.ArgumentParser()
parser.add_argument('--seed', type=Path, help='VBA seed binary from tools/seed_vba.go')
parser.add_argument('--out', type=Path)
args = parser.parse_args()
clients = [
    ('C101','Cedar Workshop','Cabinetry'), ('C102','North Loom Studio','Textiles'),
    ('C103','Salt Road Design','Industrial design'), ('C104','Harbor Metering','Instrumentation'),
    ('C105','Juniper Field Lab','Environmental'), ('C106','Orchard Toolworks','Toolmaking'),
    ('C107','Dune Exhibit Co.','Exhibits'), ('C108','Slatewave Studio','Software'),
]
cutoff = date(2026,11,1)
g, cg, reserve, shock, fx = .08, .06, .25, .12, 3.45

def shift(d, n):
    y,m = divmod(d.year*12+d.month-1+n,12)
    return date(y,m+1,1)

months = [shift(cutoff,m) for m in range(-17,7)]
postings=[]; history=[]
season=(.91,.94,1.05,1.01,1.03,1.19,.97,.90,1.13,1.02,1.07,1.17)
for m,d in enumerate(months[:18]):
    v=[0.]*6
    for i,(key,_,_) in enumerate(clients):
        for j,(direction,ccy) in enumerate((('RECEIPT','ILS'),('RECEIPT','USD'),('SPEND','ILS'),('SPEND','USD'))):
            factor=season[d.month-1]*(1+.006*m)*(1+(((m*7+i*11+j*3)%11)-5)/100)
            amount=round(((31500+2450*i),(1400+280*i),(23700+1875*i),(1100+165*i))[j]*factor,2)
            rate=1 if ccy=='ILS' else round(3.36+((m*3+i*2+j)%13)*.015,4)
            v[j]+=amount; v[4+j//2]+=amount*rate
            postings.append((f'P{len(postings)+1:04}',key,d.replace(day=(4,11,17,24)[j]),direction,ccy,amount,rate))
    history.append(v)
projection=[]; exposure=0
for i in range(6,12):
    r_il,r_us,s_il,s_us,*_=history[i]
    a,b=(r_il+fx*r_us)*(1+g),(s_il+fx*s_us)*(1+cg)
    low=a*(1-shock)-b*(1+shock/2); base=a-b; high=a*(1+shock)-b*(1-shock/2)
    projection.append((a,b,low,base,high,max(base,0)*reserve))
    exposure+=r_us*(1+g)-s_us*(1+cg)
wape=sum(abs(history[i+12][4]-history[i][4]) for i in range(6))/sum(history[i+12][4] for i in range(6))
aggregate = {'rows':len(postings),'months':6,'base':sum(p[3] for p in projection),'low':sum(p[2] for p in projection),'high':sum(p[4] for p in projection),'reserve':sum(p[5] for p in projection),'wape':wape,'net_usd':exposure}
(root/'tests'/'expected.json').write_text(json.dumps(aggregate,indent=2)+'\n')

def matrix(s,q):
    return sum((x[0]+q*x[1])*(1+g)*(1+s)-(x[2]+q*x[3])*(1+cg)*(1-s/2) for x in history[6:12])

wb=xlsxwriter.Workbook(args.out or root/'Tax-Cashflow-Preview.xlsx')
wb.set_properties({'title':'Tax cash flow | fictional portfolio demo','subject':'Six-month tax reserve and FX sensitivity workbench','comments':'Fictional data. No macro code or live dataset in this workbook.'})
ink='#251F21'; grey='#585254'; teal='#19685C'; pale='#E8F2EE'; sand='#F4EFEC'

def fmt(**d): return wb.add_format(dict(font_name='Aptos',font_color=ink,**d))
title=fmt(font_size=25,bold=True); sub=fmt(font_size=11,bg_color=sand); mut=fmt(font_size=10)
section=fmt(font_size=11,bold=True,bg_color=sand); card1=fmt(font_size=10,bold=True,bg_color=pale)
card2=fmt(font_size=19,bold=True,bg_color=pale,num_format='#,##0;[Red](#,##0);0')
header=fmt(bold=True,bg_color=pale); money=fmt(num_format='#,##0;[Red](#,##0);0'); iso=fmt(num_format='yyyy-mm-dd')
month=fmt(num_format='yyyy-mm'); pct=fmt(num_format='0.0%'); rate=fmt(num_format='0.0000'); amountfmt=fmt(num_format='#,##0.00'); timestamp=fmt(num_format='yyyy-mm-dd hh:mm'); small=fmt(font_size=9)

D=wb.add_worksheet('Dashboard'); I=wb.add_worksheet('Inputs'); M=wb.add_worksheet('Model'); Q=wb.add_worksheet('Market'); C=wb.add_worksheet('Clients'); L=wb.add_worksheet('Ledger'); H=wb.add_worksheet('ChartCanvas')
for sheet in (D,I,M,Q,C,L,H): sheet.hide_gridlines(2)
D.activate(); D.set_tab_color(teal); D.set_zoom(90)
if args.seed:
    if wb.add_vba_project(str(args.seed)) != 0:
        raise ValueError('Could not add VBA seed project')
    wb.set_vba_name('ThisWorkbook')
    for idx, sheet in enumerate((D,I,M,Q,C,L,H),1):
        sheet.set_vba_name(f'Sheet{idx}')
    D.insert_button('B6', {'macro':'OpenTaxWorkbench','caption':'Open VBA workbench','width':172,'height':26,'y_offset':0})
D.set_column('A:A',2.8); D.set_column('B:M',11); D.set_column('I:I',3.8); D.set_column('N:N',11); D.set_column('O:O',2.8)
D.set_landscape(); D.set_paper(9); D.fit_to_pages(1,1); D.print_area('A1:O40'); D.set_margins(.22,.22,.25,.25)
D.set_row(1,33); D.set_row(2,21); D.set_row(3,17)
D.merge_range('B2:N2','Tax cash flow',title)
D.merge_range('B3:N3','Fictional cash ledger     /     All 8 clients     /     Six-month forecast     /     ILS',sub)
D.merge_range('B4:N4',('Open the workbench for client search and an optional BoI FX refresh.' if args.seed else 'Macro-free workbook preview. The separate .xlsm contains the VBA client search and FX refresh.'),mut)
D.set_row(4,16); D.set_row(5,17); D.set_row(6,14); D.set_row(7,19); D.set_row(8,32)
for idx,(label,letter,value) in enumerate([('Base cash','F',aggregate['base']),('Downside cash','E',aggregate['low']),('Planning reserve','H',aggregate['reserve']),('Base after reserve',None,aggregate['base']-aggregate['reserve'])]):
    start=1+idx*3
    D.merge_range(7,start,7,start+2,label,card1)
    D.merge_range(8,start,8,start+2,'',card2)
    formula=f'=SUM(Model!{letter}10:{letter}15)' if letter else '=SUM(Model!F10:F15)-SUM(Model!H10:H15)'
    D.write_formula(8,start,formula,card2,value)
D.merge_range('B11:F11','Inputs and assumptions →',mut)
D.write_url('B11','internal:Inputs!A1',mut,'Inputs and assumptions →')
D.merge_range('G11:M11','Reserve is an illustration, not tax due.',mut)
chart=wb.add_chart({'type':'line'})
for name,idx,color,dash in [('Booked',3,'#3C4654',None),('Downside',4,'#9B4837','dash'),('Base',5,teal,None),('Upside',6,'#355E92','dash')]:
    stroke={'color':color,'width':2.1}
    if dash: stroke['dash_type']=dash
    data=[]
    for row in range(12):
        if idx==3: data.append((history[row+12][4]-history[row+12][5])/1000 if row<6 else None)
        else: data.append(projection[row-6][idx-2]/1000 if row>=6 else None)
    chart.add_series({'name':name,'categories':['Model',3,0,14,0],'categories_data':[d.strftime('%b %y') for d in months[12:]],'values':['Model',3,idx+10,14,idx+10],'values_data':data,'line':stroke,'marker':{'type':'circle','size':4,'border':{'color':color},'fill':{'color':color}}})
chart.set_title({'name':'Operating cash before reserve','name_font':{'name':'Aptos','size':13,'color':ink}})
chart.set_y_axis({'name':'ILS thousands','major_gridlines':{'visible':True,'line':{'color':'#EAE9EA'}},'name_font':{'size':9}})
chart.set_x_axis({'num_font':{'size':8,'color':grey},'label_position':'low'})
chart.set_legend({'position':'bottom','font':{'size':9}})
chart.set_chartarea({'border':{'color':'#EAE9EA'},'fill':{'color':'#FFFFFF'}})
chart.set_size({'width':925,'height':306}); D.insert_chart('B12',chart)
D.merge_range('B28:H28','FORECAST BY MONTH  |  ILS',section); D.merge_range('J28:N28','  SENSITIVITY  |  TOTAL ILS',section)
for rng,text in [('B29:C29','Month'),('D29:E29','Downside'),('F29:G29','Base'),('H29:H29','Reserve'),('J29:J29','Stress'),('K29:K29','FX -5%'),('L29:L29','FX base'),('M29:N29','FX +5%')]:
    if rng[:3]==rng[-3:]: D.write(rng.split(':')[0],text,header)
    else: D.merge_range(rng,text,header)
for m,(rv,cs,lo,ba,hi,re) in enumerate(projection):
    r=29+m; source=10+m
    D.merge_range(r,1,r,2,months[m+18].strftime('%b %Y'),mut); D.write_formula(r,1,f'=TEXT(Model!B{source},"mmm yyyy")',mut,months[m+18].strftime('%b %Y'))
    for j,end,letter,value in [(3,4,'E',lo),(5,6,'F',ba),(7,7,'H',re)]:
        if j!=end: D.merge_range(r,j,r,end,'',money)
        D.write_formula(r,j,f'=Model!{letter}{source}',money,value)
for i in range(3):
    for j in range(4):
        value=(i-1)*shock if j==0 else matrix((i-1)*shock, fx*(1+(j-2)*.05))
        if j==3: D.merge_range(29+i,9+j,29+i,10+j,'',money)
        D.write_formula(29+i,9+j,f'=Model!{col(20+j)}{5+i}',pct if j==0 else money,value)
D.merge_range('J34:N34','  Receipts backtest error (WAPE)',mut)
D.merge_range('J35:N35','',pct); D.write_formula('J35','=Model!K4',pct,wape)
D.merge_range('B37:N37','Booked months use transaction FX. Forecast months use the scenario rate from Inputs. No actual client records.',sub)

I.set_column('A:A',32); I.set_column('B:B',18); I.set_column('C:C',71)
I.merge_range('A1:C2','Forecast inputs',title)
for idx,(label,value,style,explain,limits) in enumerate([
 ('Last closed month',cutoff,month,'Choose a month with a complete preceding 18-month ledger.',None),('Receipt growth',g,pct,'Applied to last year\'s same-month receipts.',(-.75,2)),('Spending growth',cg,pct,'Applied to last year\'s same-month spending.',(-.75,2)),('Planning reserve',reserve,pct,'Percentage of positive base cash in each forecast month.',(0,1)),('Stress',shock,pct,'Downside: receipts -stress; spending +half stress. Upside reverses both.',(0,.5)),('Preview USD/ILS',fx,rate,'Illustrative ILS per USD; used only for forecast. No internet request here.',(.1,30)),
],start=3):
    I.write(idx,0,label,header); I.write(idx,1,value,style); I.write(idx,2,explain,mut)
    if limits: I.data_validation(idx,1,idx,1,{'validate':'decimal','criteria':'between','minimum':limits[0],'maximum':limits[1],'error_type':'stop','error_title':'Out of range','error_message':'Use the documented input range.'})
I.merge_range('A12:C12','The sheet preview covers all demo clients. The VBA form filters by client and can take a fresh market quote.',sub)
I.merge_range('A13:C13','All receipt and spending values are fictitious. No VAT, statutory rates, tax filing or cash-balance roll-forward.',sub)

Q.set_column('A:A',28); Q.set_column('B:E',22); Q.merge_range('A1:E2','USD/ILS input cache',title)
Q.write_row('B3',['Observation date','ILS per USD','Origin','Fetched on this PC'],header)
Q.write('B4',date(2026,11,30),iso); Q.write('C4',fx,rate); Q.write('D4','DEMO'); Q.write_blank('E4',None,timestamp)
Q.merge_range('A6:E6','This workbook ships with a fictional snapshot. The source label changes only after a successful explicit refresh.',mut)
Q.merge_range('A7:E7','No client data is sent to the source. A stale downloaded observation is blocked in the form.',mut)

C.set_column('A:A',14); C.set_column('B:C',27); C.freeze_panes(1,0)
C.add_table(0,0,len(clients),2,{'name':'tblClients','style':'Table Style Medium 4','columns':[{'header':n} for n in ('Client ID','Fictional name','Sector')],'data':clients})
L.set_column('A:B',15); L.set_column('C:C',14,iso); L.set_column('D:E',13); L.set_column('F:F',16,amountfmt); L.set_column('G:G',14,rate); L.set_column('H:H',16,amountfmt); L.freeze_panes(1,2)
L.add_table(0,0,len(postings),7,{'name':'tblLedger','style':'Table Style Medium 4','columns':[{'header':n} for n in ('Posting ID','Client ID','Date','Type','Currency','Amount','Booked FX','Booked ILS')]})
for idx,r in enumerate(postings,1):
    L.write_row(idx,0,r); L.write(idx,2,r[2],iso); L.write_formula(idx,7,f'=F{idx+1}*G{idx+1}',amountfmt,r[5]*r[6])

M.freeze_panes(3,2); M.set_column('A:B',14); M.set_column('C:X',14)
M.merge_range('A1:H2','Calculation sheet | all clients',title)
M.write_row('A3',['Label','Month','Phase','Booked net','Downside','Base','Upside','Reserve','Receipts','Spending','WAPE'],header)
M.write_row('M3',['Month','ILS receipts','USD receipts','ILS spend','USD spend','Booked receipts','Booked spending','Posting count'],header)
M.write_row('U4',['Stress','FX -5%','FX base','FX +5%'],header)
for i,d in enumerate(months[:18]):
    row=4+i
    M.write_formula(f'M{row}',f'=DATE(YEAR(Inputs!B4),MONTH(Inputs!B4)+{i-17},1)',month,(d-date(1899,12,30)).days)
    cond=f'Ledger!$C$2:$C$5001,">="&M{row},Ledger!$C$2:$C$5001,"<"&DATE(YEAR(M{row}),MONTH(M{row})+1,1)'
    for j in range(6):
        kind='RECEIPT' if j in (0,1,4) else 'SPEND'; ccy='ILS' if j in (0,2) else 'USD'
        more=f',Ledger!$E$2:$E$5001,"{ccy}"' if j<4 else ''
        src='F' if j<4 else 'H'
        M.write_formula(row-1,13+j,f'=SUMIFS(Ledger!${src}$2:${src}$5001,{cond},Ledger!$D$2:$D$5001,"{kind}"{more})',money,history[i][j])
    M.write_formula(f'T{row}',f'=COUNTIFS({cond})',None,len(clients)*4)
for i,d in enumerate(months[12:]):
    row=4+i
    M.write_formula(f'A{row}',f'=TEXT(B{row},"mmm yy")',mut,d.strftime('%b %y'))
    M.write_formula(f'B{row}',f'=DATE(YEAR(Inputs!B4),MONTH(Inputs!B4)+{i-5},1)',month,(d-date(1899,12,30)).days)
    M.write(f'C{row}','Booked' if i<6 else 'Forecast')
    if i<6:
        storage=16+i
        value=history[i+12][4]-history[i+12][5]
        M.write_formula(f'D{row}',f'=R{storage}-S{storage}',money,value)
        M.write_formula(f'N{row+22}',f'=ABS(R{storage}-R{4+i})',money,abs(history[i+12][4]-history[i][4]))
    else:
        k=i-6; storage=10+k
        rv,cs,lo,ba,hi,re=projection[k]
        for dest,formula,cache in [('I',f'=(N{storage}+O{storage}*Inputs!$B$9)*(1+Inputs!$B$5)',rv),('J',f'=(P{storage}+Q{storage}*Inputs!$B$9)*(1+Inputs!$B$6)',cs),('E',f'=I{row}*(1-Inputs!$B$8)-J{row}*(1+Inputs!$B$8/2)',lo),('F',f'=I{row}-J{row}',ba),('G',f'=I{row}*(1+Inputs!$B$8)-J{row}*(1-Inputs!$B$8/2)',hi),('H',f'=MAX(0,F{row})*Inputs!$B$7',re)]: M.write_formula(f'{dest}{row}',formula,money,cache)
# Chart helper ranges below the model, away from raw monthly aggregation.
for i in range(12):
    r=44+i
    for j,(letter,idx) in enumerate((('D',None),('E',2),('F',3),('G',4))):
        use=i<6 if idx is None else i>=6
        if use:
            val=(history[i+12][4]-history[i+12][5])/1000 if idx is None else projection[i-6][idx]/1000
            M.write_formula(r-1,j+3,f'={letter}{4+i}/1000',amountfmt,val)
# Redirect the chart series to helper columns; categories stay in the main model.
for idx,series in enumerate(chart.series): series['values']=f'Model!${col(3+idx)}$44:${col(3+idx)}$55'
M.write_formula('K4','=IF(SUM(R16:R21)>0,SUM(N26:N31)/SUM(R16:R21),"n/a")',pct,wape)
M.merge_range('A23:K23','Booked FX stays as posted. Forecast uses the same month last year, adjusted for growth and FX.',sub)
M.merge_range('A24:K24','Backtest compares last six booked months with the corresponding months one year earlier, without tuning.',sub)
M.merge_range('A25:K25','Worksheet view covers ledger rows 2–5001. The VBA form reads the full Excel table and validates postings.',sub)
for i in range(3):
    r=5+i
    M.write_formula(f'U{r}',f'=Inputs!$B$8*{i-1}',pct,(i-1)*shock)
    for j in range(3):
        f=f'Inputs!$B$9*{1+(j-1)*.05:.2f}'
        formula=f'=(SUM(N10:N15)+({f})*SUM(O10:O15))*(1+Inputs!$B$5)*(1+U{r})-(SUM(P10:P15)+({f})*SUM(Q10:Q15))*(1+Inputs!$B$6)*(1-U{r}/2)'
        M.write_formula(r-1,21+j,formula,money,matrix((i-1)*shock,fx*(1+(j-1)*.05)))
H.set_column('A:A',83); H.write('A1','Scratch area for the UserForm chart. No saved chart or client export goes here.',mut)
wb.close()
