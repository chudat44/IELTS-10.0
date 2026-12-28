import openpyxl, json, re, sys
import os
OUT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))+'/'
D='/home/chu/Proj/.a-personal/data/'
def s(v): return '' if v is None else str(v).strip()
def unslash(p):
    p=s(p)
    return p[1:-1] if len(p)>1 and p[0]=='/' and p[-1]=='/' else p

# ---------- Chinese (HSK 1-6) ----------
def sheet_rows(ws):
    """Gộp các dòng liên tiếp cùng STT (từ nhiều nghĩa) thành một nhóm."""
    groups=[]
    for r in ws.iter_rows(min_row=3,values_only=True):
        if not r[1]: continue
        if groups and r[0]==groups[-1][0][0] and s(r[1])==s(groups[-1][0][1]): groups[-1].append(r)
        else: groups.append([r])
    return groups

decks=[];cards=[]
for lv in (1,2,3,4,5,6):
    wb=openpyxl.load_workbook(D+'TỔNG HỢP TỪ VỰNG HSK %d THEO CHỦ ĐỀ.xlsx'%lv)
    seen=set()
    # HSK 4 giữ nguyên mã cũ (z01, zc, zh|…) để không mất tiến độ đã lưu
    dp,cp,zp=('z','zc','zh|') if lv==4 else ('z%d_'%lv,'zc%d'%lv,'zh%d|'%lv)
    zcp='zc|' if lv==4 else 'zc%d|'%lv
    for ws in wb.worksheets:
        t=ws.title
        if t=='Mục lục': continue
        num=t.split(' ')[0]
        if t=='Từ đơn':
            decks.append(dict(id=cp,name='Từ đơn (chữ Hán) – bộ thủ & cách nhớ',section='HSK %d – Từ đơn'%lv,lv=lv))
            for r in ws.iter_rows(min_row=3,values_only=True):
                if not r[1]: continue
                comp=[s(x) for x in r[9:31] if x]
                x=[]
                if s(r[3]) and s(r[3])!='-': x.append(['Hán Việt',s(r[3])])
                x.append(['Bộ thủ',s(r[4])])
                x.append(['Cách nhớ',s(r[5])])
                if s(r[7]): x.append(['Là từ độc lập',s(r[7])])
                if comp: x.append(['Từ ghép',' · '.join(comp)])
                cards.append(dict(id=zcp+s(r[1]),d=cp,lv=lv,w=s(r[1]),p=s(r[2]),t='Chữ Hán',m=s(r[6]),x=x))
            continue
        did=dp+num
        decks.append(dict(id=did,name=t,section='HSK %d – Từ ghép theo chủ đề'%lv,lv=lv))
        for g in sheet_rows(ws):
            r=g[0]; w=s(r[1]); cid=zp+w
            if cid in seen: cid+='|'+unslash(r[2])
            assert cid not in seen,cid
            seen.add(cid)
            types=[]
            for q in g:
                if s(q[3]) and s(q[3]) not in types: types.append(s(q[3]))
            if len(g)==1: m=s(r[4])
            else: m='\n'.join('%d. %s'%(i+1,s(q[4])) for i,q in enumerate(g))
            ex=[q for q in g if s(q[5])]
            c=dict(id=cid,d=did,lv=lv,w=w,p=unslash(r[2]),t=' / '.join(types),m=m)
            if ex: c.update(e=s(ex[0][5]),ep=unslash(ex[0][6]),em=s(ex[0][7]))
            else: c.update(e='',ep='',em='')
            x=[]
            comps=[s(y) for y in r[8:12] if y]
            if len(comps)>1 or (comps and comps[0]!=w): x.append(['Từ đơn',' · '.join(comps)])
            for i,q in enumerate(g):
                if s(q[5]) and q is not ex[0]:
                    x.append(['Ví dụ nghĩa %d'%(i+1),' — '.join(v for v in (s(q[5]),unslash(q[6]),s(q[7])) if v)])
            if x: c['x']=x
            cards.append(c)
# ---------- 214 bộ thủ Khang Hy ----------
wb=openpyxl.load_workbook(D+'BỘ THỦ TIẾNG TRUNG - 214 BỘ KHANG HY.xlsx')
rad=[r for r in wb['214 bộ thủ'].iter_rows(min_row=3,values_only=True) if r[1]]
# Chia theo số nét: gộp các số nét liền kề cho đến khi bộ thẻ có hơn 20 thẻ; phần dư cuối gộp vào bộ trước
by={}
for r in rad: by.setdefault(int(r[2]),[]).append(r)
grp=[];cur=[]
for n in sorted(by):
    cur.append(n)
    if sum(len(by[k]) for k in cur)>20: grp.append(cur);cur=[]
if cur:
    if grp: grp[-1]+=cur
    else: grp.append(cur)
for g in grp:
    lab=('%d nét'%g[0]) if len(g)==1 else ('%d–%d nét'%(g[0],g[-1]))
    did='zr_%02d'%g[0]
    decks.append(dict(id=did,name='Bộ thủ %s'%lab,section='Bộ thủ',lv='br'))
    for n in g:
        for r in by[n]:
            x=[['Hán Việt',s(r[4])],['Số nét',s(r[2])]]
            if s(r[6]) and s(r[6])!='-': x.append(['Biến thể',s(r[6])])
            x.append(['Chữ ví dụ',s(r[7])])
            x.append(['Mức dùng',s(r[8])])
            if s(r[10]): x.append(['Chữ HSK 1–4 có bộ này (%s chữ)'%s(r[9]),s(r[10])])
            x.append(['Cách nhớ',s(r[11])])
            cards.append(dict(id='zr|%d'%r[0],d=did,lv='br',w=s(r[1]),p=unslash(r[3]),t='Bộ thủ #%d · %s nét'%(r[0],s(r[2])),m=s(r[5]),x=x))
    print('bộ thủ',lab,sum(len(by[n]) for n in g))
decks.append(dict(id='zrv',name='Biến thể bộ thủ thường gặp',section='Bộ thủ',lv='br'))
for r in wb['Biến thể thường gặp'].iter_rows(min_row=3,values_only=True):
    if not r[1]: continue
    nm=s(r[3]); py=nm.split(';',1)[1].strip() if ';' in nm else ''
    vn=nm.split(';')[0].strip()
    x=[['Tên gọi',vn],['Bộ gốc',s(r[2])],['Vị trí thường gặp',s(r[4])],['Chữ ví dụ',s(r[6])]]
    cards.append(dict(id='zrv|%d'%r[0],d='zrv',lv='br',w=s(r[1]),p=py,t='Biến thể của bộ '+s(r[2]),m=s(r[5]),x=x))

zh=dict(lang='zh',title='Tiếng Trung – HSK 1–6',speech='zh-CN',decks=decks,cards=cards)
print('zh',len(decks),len(cards))
open(OUT+'data-zh.js','w',encoding='utf-8').write('window.FLASH_DATA=window.FLASH_DATA||{};window.FLASH_DATA.zh='+json.dumps(zh,ensure_ascii=False,separators=(',',':'))+';')

# ---------- English (IELTS Band 5–8) ----------
TYPE_SHEETS={'Tính từ','Tính từ + giới từ','Tính từ ghép','Động từ','Phrasal verbs','Động từ + giới từ','Động từ ghép'}
EN_FILES={
 5:'IELTS BAND 5 - TỪ VỰNG THEO CHỦ ĐỀ VÀ LOẠI TỪ.xlsx',
 6:'IELTS BAND 6 - TỪ VỰNG THEO CHỦ ĐỀ VÀ LOẠI TỪ.xlsx',
 7:'IELTS BAND 7 - TỪ VỰNG THEO CHỦ ĐỀ VÀ LOẠI TỪ.xlsx',
 8:'IELTS BAND 8 - TỪ VỰNG THEO CHỦ ĐỀ VÀ LOẠI TỪ.xlsx'}
decks=[];cards=[];seen=set()
for bd,fn in EN_FILES.items():
    wb=openpyxl.load_workbook(D+fn)
    # Band 8 giữ nguyên mã cũ (e01, en|từ, ei|idiom) để không mất tiến độ đã lưu
    dpre='e' if bd==8 else 'e%d_'%bd
    cpre='en|' if bd==8 else 'en%d|'%bd
    for ws in wb.worksheets:
        t=ws.title
        if t=='Mục lục': continue
        if t=='Idioms':
            decks.append(dict(id='eid',name='Idioms (thành ngữ)',section='Band 8 – Idioms',lv=8))
            for r in ws.iter_rows(min_row=3,values_only=True):
                if not r[1]: continue
                x=[]
                for lab,v in (('Kiểu dùng',r[7]),('Cấu trúc & cách dùng',r[8]),('Lưu ý khi dùng',r[9]),('Ví dụ khác',' — '.join(y for y in (s(r[10]),s(r[11])) if y))):
                    if s(v): x.append([lab,s(v)])
                c=dict(id='ei|'+s(r[1]),d='eid',lv=8,w=s(r[1]),p='',t=s(r[2]),m=s(r[3]),e=s(r[4]),em=s(r[5]),g=s(r[6]))
                if x: c['x']=x
                cards.append(c)
            continue
        num=t.split(' ')[0]; did=dpre+num
        typ=t[len(num):].strip() in TYPE_SHEETS
        decks.append(dict(id=did,name=t,lv=bd,section='Band %d – %s'%(bd,'Tính từ & động từ' if typ else 'Từ vựng theo chủ đề')))
        groups=[]
        for r in ws.iter_rows(min_row=3,values_only=True):
            if not r[1]: continue
            w=s(r[1]); cid=cpre+w.lower()
            assert cid not in seen,('dup',bd,w)
            seen.add(cid)
            c=dict(id=cid,d=did,lv=bd,w=w,p=unslash(r[2]),t=s(r[3]),m=s(r[4]),e=s(r[5]),em=s(r[6]))
            if s(r[7]): c['x']=[['Kết hợp từ / đồng nghĩa',s(r[7])]]
            if len(r)>8 and s(r[8]):
                c['g']=s(r[8])
                if not typ and c['g'] not in groups: groups.append(c['g'])
            cards.append(c)
        if groups:
            decks[-1]['groups']=groups
en=dict(lang='en',title='Tiếng Anh – IELTS Band 5–8',speech='en-US',decks=decks,cards=cards)
print('en',len(decks),len(cards))
open(OUT+'data-en.js','w',encoding='utf-8').write('window.FLASH_DATA=window.FLASH_DATA||{};window.FLASH_DATA.en='+json.dumps(en,ensure_ascii=False,separators=(',',':'))+';')
