"""
Script de atualização do dashboard.
Execute sempre que atualizar as abas de horários no Excel.

Uso:  python atualizar_dashboard.py
"""
import openpyxl, json, datetime, re, struct, zlib, os, shutil

XLSX = os.path.join(os.path.dirname(__file__), 'Grade Horária - Coordenadores v4.xlsx')
OUT  = os.path.join(os.path.dirname(__file__), 'Dashboard_Coordenação.html')

DAYS_ORD = ['SEGUNDA','TERÇA','QUARTA','QUINTA','SEXTA','SÁBADO']
D_START  = {'SEGUNDA':6,'TERÇA':24,'QUARTA':42,'QUINTA':60,'SEXTA':78,'SÁBADO':96}
SLOTS    = ['07h — 08h','08h — 09h','09h — 10h','10h — 11h','11h — 12h','12h — 13h',
            '13h — 14h','14h — 15h','15h — 16h','16h — 17h','17h — 18h','18h — 19h',
            '19h — 20h','20h — 21h','21h — 22h','22h — 23h']

def try_load():
    try:
        return openpyxl.load_workbook(XLSX, data_only=True)
    except Exception:
        pass
    # Tentar reparar ZIP
    with open(XLSX,'rb') as f: raw=f.read()
    entries = []
    i = 0
    while i < len(raw) - 30:
        if raw[i:i+4] == b'PK\x03\x04':
            fn_len = struct.unpack('<H',raw[i+26:i+28])[0]
            ex_len = struct.unpack('<H',raw[i+28:i+30])[0]
            fn   = raw[i+30:i+30+fn_len]
            comp = struct.unpack('<I',raw[i+18:i+22])[0]
            unc  = struct.unpack('<I',raw[i+22:i+26])[0]
            crc  = struct.unpack('<I',raw[i+14:i+18])[0]
            mth  = struct.unpack('<H',raw[i+8:i+10])[0]
            flg  = struct.unpack('<H',raw[i+6:i+8])[0]
            dt   = struct.unpack('<H',raw[i+10:i+12])[0]
            dd   = struct.unpack('<H',raw[i+12:i+14])[0]
            ds   = i + 30 + fn_len + ex_len
            entries.append((fn,mth,flg,dt,dd,crc,comp,unc,i,ds))
            i = ds + max(comp,1)
        else:
            i += 1
    cd_start = len(raw)
    cd = bytearray()
    for fn,mth,flg,dt,dd,crc,comp,unc,off,_ in entries:
        cd += struct.pack('<IHHHHHHIIIHHHHHII',0x02014b50,20,20,flg,mth,dt,dd,crc,comp,unc,len(fn),0,0,0,0,0,off) + fn
    eocd = struct.pack('<IHHHHIIH',0x06054b50,0,0,len(entries),len(entries),len(cd),cd_start,0)
    tmp = XLSX+'.repaired'
    with open(tmp,'wb') as f: f.write(raw+bytes(cd)+bytes(eocd))
    wb = openpyxl.load_workbook(tmp, data_only=True)
    shutil.copy(tmp, XLSX); os.remove(tmp)
    return wb

print("Lendo Excel…")
wb = try_load()
all_records = []
for brand in ['AGES','UNIFG BA','UNIFACS']:
    if brand not in wb.sheetnames: continue
    ws = wb[brand]
    coords = []
    for col in range(2, ws.max_column+1):
        n = ws.cell(row=3,column=col).value
        c = ws.cell(row=4,column=col).value
        if n: coords.append({'n':str(n).strip(),'c':str(c or '?').strip(),'col':col})
    for day, start in D_START.items():
        for si, slot in enumerate(SLOTS):
            for co in coords:
                if ws.cell(row=start+si, column=co['col']).value == '●':
                    h = int(slot[:2])
                    all_records.append({
                        'i':brand,'c':co['c'],'d':day,'h':slot,'n':co['n'],
                        's':h,'t':'Manhã' if h<12 else ('Tarde' if h<18 else 'Noite'),
                        'o':DAYS_ORD.index(day)+1
                    })

print(f"  {len(all_records)} registros encontrados")

with open(OUT,'r',encoding='utf-8') as f: html = f.read()
camp_ies = {r['c']:r['i'] for r in all_records}
import re as re_
new_data = json.dumps(all_records, ensure_ascii=False)
new_ci   = json.dumps(camp_ies, ensure_ascii=False)
new_ts   = f'Última atualização: {datetime.datetime.now().strftime("%d/%m/%Y %H:%M")}'
html = re_.sub(r'const DATA=.*?;', f'const DATA={new_data};', html, count=1, flags=re_.DOTALL)
html = re_.sub(r'const CAMP_IES=.*?;', f'const CAMP_IES={new_ci};', html, count=1)
html = re_.sub(r'Última atualização: [\d/: ]+', new_ts, html, count=1)
with open(OUT,'w',encoding='utf-8') as f: f.write(html)
print(f"✅ Dashboard atualizado: {OUT}")
