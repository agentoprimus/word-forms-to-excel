# second reader for legacy fields: flat run order, regex based
import json,re,zipfile,html,sys
D=json.load(open('all.json')); same=0
def flat(x):
    x=re.sub(r'(?s)<mc:Fallback>.*?</mc:Fallback>|<w:del .*?</w:del>|<w:[a-z]*Pr[ >].*?</w:[a-z]*Pr>','',x); return x
for f,d in D.items():
    if 'fields' not in d: continue
    mine={}
    for k,t,g,v in d['fields']:
        if k=='legacy': mine.setdefault(t,[]).extend(v)
    if not mine: continue
    z=zipfile.ZipFile(f); got={}
    for part in [n for n in z.namelist() if re.match(r'word/(document|header\d*|footer\d*)\.xml',n)]:
        x=z.read(part).decode('utf8'); tok=re.finditer(r'(?s)<w:fldChar\b[^>]*fldCharType="(\w+)"[^>]*?(?:/>|>(.*?)</w:fldChar>)|<w:t(?: [^>]*)?>([^<]*)</w:t>|<w:tab/>|<w:br/>|(</w:p>)|<w:noBreakHyphen/>',flat(x)); st=[]
        for m in tok:
            if m[1]=='begin': st.append([m[2] or '', '', False])
            elif m[1]=='separate' and st: st[-1][2]=True
            elif m[1]=='end' and st:
                ff,s,_=st.pop()
                if 'ffData' not in ff:
                    if st: st[-1][1]+=s
                    continue
                nm=html.unescape((re.search(r'<w:name w:val="([^"]*)"',ff) or ['',''])[1])
                if '<w:checkBox' in ff:
                    c=re.search(r'<w:checked(?: w:val="(\w+)")?\s*/>',ff) or re.search(r'<w:default w:val="(\w+)"',ff); s='Yes' if c and (c[1] or '1') not in('0','false') else 'No'
                elif '<w:ddList' in ff:
                    L=re.findall(r'<w:listEntry w:val="([^"]*)"',ff); r=re.search(r'<w:result w:val="(\d+)"',ff) or re.search(r'<w:default w:val="(\d+)"',ff); s=html.unescape(L[int(r[1]) if r else 0]) if L else ''
                else: s=re.sub(r'[ \t]+\n','\n',re.sub('[\u2002\u00a0]',' ',html.unescape(s))).strip()
                if nm: got.setdefault(nm,[]).append(s)
            elif st and m[1] is None: st[-1][1]+=m[3] if m[3] is not None else '\n' if m[4] or 'br' in m[0] else '-' if 'Hyphen' in m[0] else '\t'
    for k in set(mine)|set(got):
        if sorted(mine.get(k,[]))==sorted(got.get(k,[])): same+=len(mine[k])
        else: print('DIFF',f[-50:],repr(k),mine.get(k),got.get(k))
print('legacy same',same)
