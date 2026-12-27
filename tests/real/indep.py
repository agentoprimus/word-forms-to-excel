import sys,json,zipfile,re,collections,posixpath
import xml.etree.ElementTree as E
L=lambda e:e.tag.split('}')[-1] if isinstance(e.tag,str) else ''
A=lambda e,n:next((v for k,v in e.attrib.items() if k.split('}')[-1]==n),None)
def clean(s): return re.sub(r'[ \t]+\n','\n',re.sub('[\u2002\u00a0]',' ',s)).strip()
def kid(e,n): return next((c for c in e if L(c)==n),None)
def off(e): return e is None or (A(e,'val') or '1').lower() in('0','false','off')
def name(s):
    p=kid(s,'sdtPr')
    if p is None: return ('','')
    g=lambda n: clean(A(kid(p,n),'val') or '') if kid(p,n) is not None else ''
    return (g('alias'),g('tag'))
def text(e,top=True):
    # own text of an element without named controls inside
    n=L(e)
    if n in('pPr','rPr','tblPr','tcPr','sectPr','sdtPr','instrText','delText','del','moveFrom'): return ''
    if n=='sdt' and not top and (any(name(e)) or (kid(e,'sdtPr') is not None and not off(kid(kid(e,'sdtPr'),'showingPlcHdr')))): return ''
    if n=='t': return e.text or ''
    if n=='tab': return '\t'
    if n in('br','cr'): return '\n'
    if n=='noBreakHyphen': return '-'
    if n in('blip','imagedata'): return '[picture]'
    if n=='sym': return '?'
    if n=='AlternateContent':
        c=kid(e,'Choice'); e=c if c is not None else kid(e,'Fallback')
        if e is None: return ''
    s=''.join(text(c,False) for c in e)
    return s+'\n' if n=='p' else s
def sdts(e):
    if L(e) in('del','moveFrom'): return
    if L(e)=='AlternateContent':
        c=kid(e,'Choice'); e=c if c is not None else kid(e,'Fallback')
        if e is None: return
    for c in e:
        if L(c)=='sdt':
            p=kid(c,'sdtPr')
            if any(name(c)) and (p is None or kid(p,'docPartObj') is None): yield c
        yield from sdts(c)
def read(f):
    z=zipfile.ZipFile(f); R=lambda p:[(A(r,'Type').split('/')[-1],r.attrib['Target']) for r in E.fromstring(z.read(p)) if A(r,'TargetMode')!='External'] if p in z.namelist() else []
    main=next(t for k,t in R('_rels/.rels') if k=='officeDocument').lstrip('/'); d,b=posixpath.split(main)
    parts=[main]+[posixpath.normpath(posixpath.join(d,t)) if t[0]!='/' else t[1:] for k,t in R(f'{d}/_rels/{b}.rels' if d else f'_rels/{b}.rels') if k in('header','footer')]
    got=collections.defaultdict(list)
    for p in parts:
        for s in sdts(E.fromstring(z.read(p))):
            pr=kid(s,'sdtPr'); c=kid(s,'sdtContent'); v=clean(text(c,False)) if c is not None else ''
            box=kid(pr,'checkbox') if pr is not None else None
            if box is not None: v='Yes' if kid(box,'checked') is not None and not off(kid(box,'checked')) else 'No'
            elif not off(kid(pr,'showingPlcHdr')): v=''
            inner=c is not None and any(True for _ in sdts(c))
            if inner and not v: continue
            got[name(s)].append(v)
    return got
D=json.load(open(sys.argv[1])); same=diff=0
for f,x in D.items():
    try: g=read(f)
    except Exception as e:
        if 'error' not in x: print('PYTHON FAILS',f,repr(e)[:100])
        continue
    if 'error' in x: print('ONLY PYTHON READS',f,x['error']); continue
    mine={(t,k):v for kind,t,k,v in x['fields'] if kind=='control'}
    for k in sorted(set(mine)|set(g)):
        a,b=sorted(mine.get(k,[])),sorted(g.get(k,[]))
        if a==b: same+=len(a) or 1
        else:
            diff+=1
            if diff<=14: print('DIFF',f[-70:],k,'\n   mine',json.dumps(a,ensure_ascii=False)[:260],'\n   indep',json.dumps(b,ensure_ascii=False)[:260])
print('same values',same,'different fields',diff)
