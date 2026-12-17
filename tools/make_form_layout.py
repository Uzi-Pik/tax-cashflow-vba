from pathlib import Path
import json

BASE = Path(__file__).resolve().parents[1]
controls = []
INK = '#251F21'; SECOND = '#585254'; TEAL = '#19685C'; INFO = '#E8F2EE'; SAND = '#F4EFEC'

def add(kind, name, x, y, w, h, **kw):
    controls.append(dict(kind=kind, name=name, x=x, y=y, w=w, h=h, **kw))

def label(name, x, y, w, h, text='', size=9, fg=SECOND, bold=False, **kw):
    add('Label', name, x,y,w,h,caption=text, size=size, fg=fg, bold=bold, **kw)

label('lblTitle',14,12,708,27,'Tax cash flow',20,INK,True)
label('lblIntro',15,43,796,17,'Fictional cash ledger  /  six-month forecast  /  ILS',10)
label('lblFind',14,75,200,17,'FIND A CLIENT',10,TEAL,True)
add('TextBox','txtSearch',14,95,222,22, size=11, tab=0, tip='Search client ID, name or line of work')
add('ListBox','lstClients',14,122,222,151, cols=3, widths='41 pt;115 pt;60 pt', tab=1, size=9)
label('lblMatches',14,276,222,15)
label('lblSettings',14,307,222,17,'FORECAST INPUTS',10,TEAL,True)
for idx,(n, title) in enumerate([('Revenue','Receipt growth %'),('Cost','Spending growth %'),('Reserve','Planning reserve %'),('Shock','Scenario stress %')]):
    y=331+27*idx
    label('lblInput'+n,14,y+2,147,17,title,10)
    add('TextBox','txt'+n,166,y,70,20, size=10, tab=idx+2)
add('CheckBox','chkManual',14,441,145,21, size=10, caption='Use manual USD/ILS', tab=6)
add('TextBox','txtFx',166,441,70,20, size=10, tab=7)
add('CommandButton','cmdRun',14,471,106,27, caption='Calculate', bg=TEAL, fg='#FFFFFF', bold=True, default=True, tab=8)
add('CommandButton','cmdRefresh',129,471,107,27, caption='Refresh BoI FX', tab=9)
label('lblPrivate',14,508,222,34,'Refresh sends no client data. Nothing is fetched when the workbook opens.',8)
label('lblSelection',251,72,613,21,'No calculated result',12,INK,True)
label('lblFx',251,95,613,15,size=9)
for i,(n,title) in enumerate([('Base','Base cash'),('Low','Downside cash'),('ReserveValue','Planning reserve'),('AfterReserve','Base after reserve')]):
    x=251+i*154
    label('lblCard'+n,x,118,147,19,'  '+title,9,TEAL,True,bg=INFO)
    label('lbl'+n,x,135,147,24,'-',13,INK,True,bg=INFO)
label('lblStats',251,167,613,18,size=9)
add('Image','imgForecast',251,190,609,248, sizeMode=3)
label('lblMonthHead',251,444,310,15,'Month         Downside          Base           Upside        Reserve',9,TEAL,True)
add('ListBox','lstMonths',251,461,315,81, cols=5, widths='53 pt;63 pt;62 pt;63 pt;66 pt', tab=10, size=9, locked=True)
label('lblMatrixTitle',577,442,281,15,'6-MONTH SENSITIVITY | ILS',9,TEAL,True)
label('lblMatrixHead',577,458,281,14,'Stress             FX -5%          FX base            FX +5%',8)
add('ListBox','lstMatrix',577,474,281,68, cols=4, widths='53 pt;71 pt;72 pt;75 pt', tab=11, size=9, locked=True)
label('lblStatus',14,552,730,29,size=9)
add('CommandButton','cmdClose',756,553,103,25, caption='Close', cancel=True, tab=12)

(BASE/'src'/'frmWorkbench.layout.json').write_text(json.dumps(dict(name='frmWorkbench', caption='Tax cash flow | Excel VBA', width=889, height=612, background='#FFFFFF',controls=controls),indent=2)+'\n')


def color(value):
    return {'kind':'rgb', 'value':value}

spec = {'schemaVersion':1, 'kind':'xlflow.userform', 'basis':'designer', 'coordinateSystem':'points',
        'form':{'name':'frmWorkbench','caption':'Tax cash flow | Excel VBA','width':889,'height':612,'backColor':color('#FFFFFF')},'controls':[]}
for item in controls:
    c = {'id':item['name'],'name':item['name'],'type':item['kind'],'left':item['x'],'top':item['y'],'width':item['w'],'height':item['h']}
    for key,target in [('caption','caption'),('tab','tabIndex'),('sizeMode','pictureSizeMode')]:
        if key in item: c[target]=item[key]
    if 'size' in item: c['font']={'name':'Arial','size':item['size'],'bold':item.get('bold',False)}
    for key,target in [('fg','foreColor'),('bg','backColor')]:
        if key in item: c[target]=color(item[key])
    spec['controls'].append(c)
(BASE/'src'/'forms'/'specs'/'frmWorkbench.json').write_text(json.dumps(spec,indent=2)+'\n')
