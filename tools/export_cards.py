import openpyxl, json, re, sys
OUT='/home/chu/Proj/.vscode/flashcard-app/'
D='/home/chu/Proj/.vscode/'
def s(v): return '' if v is None else str(v).strip()
def unslash(p):
    p=s(p)
    return p[1:-1] if len(p)>1 and p[0]=='/' and p[-1]=='/' else p

# ---------- Chinese ----------
wb=openpyxl.load_workbook(D+'TỔNG HỢP TỪ VỰNG HSK 4 THEO CHỦ ĐỀ.xlsx')
decks=[];cards=[];seen=set()
for ws in wb.worksheets:
    t=ws.title
    if t=='Mục lục': continue
    num=t.split(' ')[0]
    if t=='Từ đơn':
        did='zc'; decks.append(dict(id=did,name='Từ đơn (chữ Hán) – bộ thủ & cách nhớ',section='Từ đơn'))
        for r in ws.iter_rows(min_row=3,values_only=True):
            if not r[1]: continue
            comp=[s(x) for x in r[9:26] if x]
            x=[]
            if s(r[3]) and s(r[3])!='-': x.append(['Hán Việt',s(r[3])])
            x.append(['Bộ thủ',s(r[4])])
            x.append(['Cách nhớ',s(r[5])])
            if s(r[7]): x.append(['Là từ độc lập',s(r[7])])
            if comp: x.append(['Từ ghép',' · '.join(comp)])
            c=dict(id='zc|'+s(r[1]),d=did,w=s(r[1]),p=s(r[2]),t='Chữ Hán',m=s(r[6]),x=x)
            cards.append(c)
        continue
    did='z'+num
    name=t
    decks.append(dict(id=did,name=name,section='Từ ghép theo chủ đề'))
    for r in ws.iter_rows(min_row=3,values_only=True):
        if not r[1]: continue
        w=s(r[1]); cid='zh|'+w
        if cid in seen: cid+='|'+unslash(r[2])
        assert cid not in seen,cid
        seen.add(cid)
        c=dict(id=cid,d=did,w=w,p=unslash(r[2]),t=s(r[3]),m=s(r[4]),e=s(r[5]),ep=unslash(r[6]),em=s(r[7]))
        comps=[s(x) for x in r[8:12] if x]
        if len(comps)>1 or (comps and comps[0]!=w): c['x']=[['Từ đơn',' · '.join(comps)]]
        cards.append(c)
zh=dict(lang='zh',title='Tiếng Trung – HSK 4',speech='zh-CN',decks=decks,cards=cards)
print('zh',len(decks),len(cards))
open(OUT+'data-zh.js','w',encoding='utf-8').write('window.FLASH_DATA=window.FLASH_DATA||{};window.FLASH_DATA.zh='+json.dumps(zh,ensure_ascii=False,separators=(',',':'))+';')

# ---------- English ----------
wb=openpyxl.load_workbook(D+'IELTS BAND 8 - TỪ VỰNG VÀ IDIOM THEO CHỦ ĐỀ.xlsx')
decks=[];cards=[];seen=set()
for ws in wb.worksheets:
    t=ws.title
    if t=='Mục lục': continue
    if t=='Idioms':
        decks.append(dict(id='eid',name='Idioms (thành ngữ)',section='Idioms'))
        for r in ws.iter_rows(min_row=3,values_only=True):
            if not r[1]: continue
            cards.append(dict(id='ei|'+s(r[1]),d='eid',w=s(r[1]),p='',t=s(r[2]),m=s(r[3]),e=s(r[4]),em=s(r[5]),g=s(r[6])))
        continue
    num=t.split(' ')[0]; did='e'+num
    decks.append(dict(id=did,name=t,section='Từ vựng theo chủ đề'))
    groups=[]
    for r in ws.iter_rows(min_row=3,values_only=True):
        if not r[1]: continue
        w=s(r[1]); cid='en|'+w.lower()
        if cid in seen: print('dup',w); continue
        seen.add(cid)
        c=dict(id=cid,d=did,w=w,p=unslash(r[2]),t=s(r[3]),m=s(r[4]),e=s(r[5]),em=s(r[6]))
        if s(r[7]): c['x']=[['Kết hợp từ / đồng nghĩa',s(r[7])]]
        if len(r)>8 and s(r[8]):
            c['g']=s(r[8])
            if c['g'] not in groups: groups.append(c['g'])
        cards.append(c)
    if groups:
        decks[-1]['groups']=groups
en=dict(lang='en',title='Tiếng Anh – IELTS Band 8',speech='en-US',decks=decks,cards=cards)
print('en',len(decks),len(cards))
open(OUT+'data-en.js','w',encoding='utf-8').write('window.FLASH_DATA=window.FLASH_DATA||{};window.FLASH_DATA.en='+json.dumps(en,ensure_ascii=False,separators=(',',':'))+';')
