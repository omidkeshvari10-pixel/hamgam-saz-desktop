# -*- coding: utf-8 -*-
import re
import zipfile
import tempfile
import os
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

TRANS=str.maketrans({'ي':'ی','ى':'ی','ك':'ک','۰':'0','۱':'1','۲':'2','۳':'3','۴':'4','۵':'5','۶':'6','۷':'7','۸':'8','۹':'9'})
def norm(v):
    if v is None or pd.isna(v): return ''
    return re.sub(r'\s+',' ',str(v).translate(TRANS).replace('\u200c',' ').replace('\u200f',' ').strip()).lower()
def compact(v): return re.sub(r'\s+','',norm(v))
def code5(v):
    s=norm(v); s=re.sub(r'\.0+$','',s)
    return s.zfill(5) if s.isdigit() and 0<int(s)<=99999 else ''
def number(v):
    if v is None or pd.isna(v) or v=='': return None
    try: return float(v)
    except: 
        s=re.sub(r'[^0-9.\-]','',norm(v).replace(',',''))
        try: return float(s) if s else None
        except: return None
HIS={'code':['کد ملی','كد ملي','کدملی','كدملی'],'drug':['کد دارو','كد دارو'],'sale':['قیمت فروش','قيمت فروش','قيمت فروش داروخانه'],'name':['نام دارو','نام کالا']}
MDP={'row':['ردیف','رديف'],'code':['کد ژنریک','کد ژنريک'],'name':['عنوان','نام دارو','نام دارو/خدمت'],'form':['شکل','فرم','شکل دارویی'],'dose':['دوز','قدرت'],'subsidy':['یارانه ارزی','يارانه ارزي'],'org':['مبلغ سهم سازمان با احتساب یارانه ارزی','مبلغ سهم سازمان با احتساب يارانه ارزي'],'price':['قیمت','قيمت'],'total':['قیمت کل مورد در تعهد با احتساب یارانه ارزی','قیمت کل مورد درتعهد با احتساب یارانه ارزی','قيمت کل مورد درتعهد با احتساب يارانه ارزي'],'share':['سهم سازمان'],'date':['تاریخ اعمال','تاريخ اعمال']}
def _repair_xlsx_styles(source):
    """Repair malformed legacy Excel color values without changing source file."""
    fd, target = tempfile.mkstemp(suffix='.xlsx')
    os.close(fd)
    try:
        with zipfile.ZipFile(source, 'r') as zin, zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'xl/styles.xml':
                    xml = data.decode('utf-8')
                    def fix_rgb(match):
                        value = match.group(1).upper()
                        if re.fullmatch(r'[0-9A-F]{8}', value):
                            return 'rgb="' + value + '"'
                        if re.fullmatch(r'[0-9A-F]{6}', value):
                            return 'rgb="FF' + value + '"'
                        return 'rgb="FF000000"'
                    xml = re.sub(r'rgb="([^"]*)"', fix_rgb, xml)
                    data = xml.encode('utf-8')
                zout.writestr(item, data)
        return target
    except Exception:
        try: os.remove(target)
        except OSError: pass
        raise

def read_book(path):
    if Path(path).suffix.lower() == '.xls':
        return pd.read_excel(path, sheet_name=None, header=None, dtype=object, engine='xlrd')
    try:
        return pd.read_excel(path, sheet_name=None, header=None, dtype=object, engine='openpyxl')
    except (ValueError, KeyError) as exc:
        if 'stylesheet' not in str(exc).lower() and 'color' not in str(exc).lower():
            raise
        repaired = _repair_xlsx_styles(path)
        try:
            return pd.read_excel(repaired, sheet_name=None, header=None, dtype=object, engine='openpyxl')
        finally:
            try: os.remove(repaired)
            except OSError: pass
def locate(path,fields,required,label):
    for sheet,df in read_book(path).items():
        for i in range(min(len(df),60)):
            vals=[compact(x) for x in df.iloc[i].tolist()]; cols={}
            for k,aliases in fields.items():
                for a in aliases:
                    if compact(a) in vals: cols[k]=vals.index(compact(a)); break
            if all(k in cols for k in required): return df,i,cols
    raise ValueError(f"ستون‌های ضروری فایل {label} پیدا نشد: {', '.join(required)}")
def load_his(path):
    df,head,c=locate(path,HIS,['code','drug','sale'],'HIS'); items=[]; invalid=0
    for _,r in df.iloc[head+1:].iterrows():
        raw=r.iloc[c['code']]; code=code5(raw)
        if not code:
            if norm(raw) and norm(raw)!='nan': invalid+=1
            continue
        items.append({'code':code,'drug':r.iloc[c['drug']],'sale':number(r.iloc[c['sale']]),'name':str(r.iloc[c['name']]) if 'name' in c else ''})
    if not items: raise ValueError('هیچ کد ژنریک معتبری در فایل HIS پیدا نشد.')
    return items,invalid
def load_mdp(path):
    required=['code','name','subsidy','org','price','total','share','date']
    df,head,c=locate(path,MDP,required,'MDP'); rows=[]
    for _,r in df.iloc[head+1:].iterrows():
        code=code5(r.iloc[c['code']])
        if not code: continue
        raw={k:r.iloc[v] for k,v in c.items()}
        rows.append({'code':code,'raw':raw,'price':number(raw.get('price')),'total':number(raw.get('total'))})
    if not rows: raise ValueError('هیچ ردیف معتبر کد ژنریک در MDP پیدا نشد.')
    return rows
def write_report(his,mdp,path,invalid=0):
    by={}
    for m in mdp: by.setdefault(m['code'],[]).append(m)
    wb=Workbook(); ws=wb.active; ws.title='گزارش تطبیق'
    headers=['رديف','کد ژنريک','عنوان','شکل','دوز','يارانه ارزي','مبلغ سهم سازمان با احتساب يارانه ارزي','قيمت','قيمت کل مورد درتعهد با احتساب يارانه ارزي','سهم سازمان','تاريخ اعمال','کد دارو','قیمت فروش','گروه خاص']
    ws.append(headers); unmatched=[]; counts={'matched':0,'yellow':0,'red':0,'green':0}
    fills={'yellow':PatternFill('solid',fgColor='FFF2CC'),'red':PatternFill('solid',fgColor='F4CCCC'),'green':PatternFill('solid',fgColor='D9EAD3')}
    for h in his:
        matches=by.get(h['code'],[])
        if not matches:
            unmatched.append([h['code'],h['drug'],h['name'],h['sale'],'کد ژنریک در MDP پیدا نشد']); continue
        for m in matches:
            raw=m['raw']; color=None; special=None; sale=h['sale']; total=m['total']
            if sale is not None and total is not None:
                if total>sale: color='yellow'
                elif total<sale: color='red'; special=m['price']*3 if m['price'] is not None else None
                else: color='green'
                counts[color]+=1
            row=[raw.get(k) for k in ['row','code','name','form','dose','subsidy','org','price','total','share','date']]
            row += [h['drug'],sale,special]; ws.append(row)
            if color:
                for cell in ws[ws.max_row]: cell.fill=fills[color]
            counts['matched']+=1
    headfill=PatternFill('solid',fgColor='17365D')
    for cell in ws[1]:
        cell.fill=headfill; cell.font=Font(bold=True,color='FFFFFF'); cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions; ws.sheet_view.rightToLeft=True
    for i,w in enumerate([9,14,38,13,17,15,27,17,34,14,16,16,19,18],1): ws.column_dimensions[get_column_letter(i)].width=w
    for row in ws.iter_rows(min_row=2):
        for cell in row: cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    summary=wb.create_sheet('خلاصه گزارش')
    summary.append(['شاخص','مقدار'])
    for item in [('ردیف‌های HIS',len(his)),('ردیف‌های تطبیق‌یافته',counts['matched']),('زرد',counts['yellow']),('قرمز',counts['red']),('سبز',counts['green']),('بدون تطبیق',len(unmatched)),('کد نامعتبر HIS',invalid)]: summary.append(list(item))
    no=wb.create_sheet('کدهای بدون تطبیق'); no.append(['کد ژنریک','کد دارو HIS','نام دارو','قیمت فروش','علت'])
    for x in unmatched: no.append(x)
    for sh in wb.worksheets:
        sh.sheet_view.rightToLeft=True; sh.sheet_view.showGridLines=False
        for cell in sh[1]: cell.fill=headfill; cell.font=Font(bold=True,color='FFFFFF')
    wb.save(path)
    return {**counts,'unmatched':len(unmatched)}
