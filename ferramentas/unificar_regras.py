"""Unifica a formatação condicional: uma assinatura (lista ordenada de regras) por coluna,
aplicada à coluna inteira; regras compartilhadas entre colunas viram um único objeto."""
import re, sys, os, json, html
from collections import Counter, defaultdict, OrderedDict
SRC, OUT = sys.argv[1], sys.argv[2]          # extracted dirs (OUT is a copy of SRC, edited in place)
def col2n(c):
    n=0
    for ch in c: n=n*26+ord(ch)-64
    return n
def n2col(n):
    s=''
    while n: n,r=divmod(n-1,26); s=chr(65+r)+s
    return s
st=open(SRC+'/xl/styles.xml',encoding='utf8').read()
mdx=re.search(r'<dxfs count="\d+">(.*?)</dxfs>',st,re.S)
old_dxfs=re.findall(r'<dxf>.*?</dxf>|<dxf/>',mdx[1],re.S)
new_dxfs=OrderedDict()
def dxf_new(content):
    if content not in new_dxfs: new_dxfs[content]=len(new_dxfs)
    return new_dxfs[content]
RULE=re.compile(r'<cfRule ([^>]*?)(?:/>|>(.*?)</cfRule>)',re.S)
ss=[html.unescape(''.join(re.findall(r'<t[^>]*>([^<]*)</t>',x))) for x in re.findall(r'<si>(.*?)</si>',open(SRC+'/xl/sharedStrings.xml',encoding='utf8').read(),re.S)]
CELL=re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)',re.S)
def cell_values(s):
    out={}
    for m in CELL.finditer(s):
        inner=m[4] or ''; v=re.search(r'<v>([^<]*)</v>',inner)
        if not v:
            t=re.search(r'<is>.*?<t[^>]*>([^<]*)</t>',inner,re.S)
            if t: out[(col2n(m[1]),int(m[2]))]=html.unescape(t[1])
            continue
        v=v[1]; typ=re.search(r't="(\w+)"',m[3]); typ=typ[1] if typ else 'n'
        if typ=='s': val=ss[int(v)]
        elif typ=='n':
            try: val=float(v)
            except: val=v
        else: val=html.unescape(v)
        if val!='': out[(col2n(m[1]),int(m[2]))]=val
    return out
def parse_rule(at,body):
    a=re.sub(r'\s*(dxfId|priority)="\d+"','',at).strip(); d=re.search(r'dxfId="(\d+)"',at)
    b=re.sub(r'SEARCH\(("[^"]*"),\$?[A-Z]+\$?\d+\)',r'SEARCH(\1,@)',body or '')
    return (a,b,old_dxfs[int(d[1])] if d else None)
def truth(rule,v):
    a,b,dx=rule
    typ=re.search(r'type="(\w+)"',a)[1]; op=(re.search(r'operator="(\w+)"',a) or [0,''])[1]
    f=(re.search(r'<formula>(.*?)</formula>',b) or [0,''])[1]
    if typ=='cellIs' and op in ('equal','notEqual'):
        if f.startswith('"'):
            c=html.unescape(f[1:-1]); t=(isinstance(v,str) and v.casefold()==c.casefold()) if c!='' else (v=='' or v is None)
        elif re.fullmatch(r'-?[\d.]+',f): t=(isinstance(v,float) and v==float(f))
        else: return None
        return t if op=='equal' else not t
    if typ=='containsText' and '@' in b:
        txt=html.unescape(re.search(r'text="([^"]*)"',a)[1]); return isinstance(v,str) and txt.casefold() in v.casefold()
    return None
def outcome(sig,v):
    out=[]
    for rule in sig:
        t=truth(rule,v)
        if t is None: out.append(('OPACA',rule)); continue
        if t:
            if rule[2] not in out: out.append(rule[2])
            if 'stopIfTrue="1"' in rule[0]: break
    return tuple(out)
def visual(out):
    res={}
    for d in out:
        if isinstance(d,tuple): res.setdefault('opaca',[]).append(d[1]); continue
        d=d or ''
        for key,pat in (('fill',r'<fill>.*?</fill>'),('fcolor',r'<font>.*?(<color [^>]*/>)'),('b',r'<font>.*?(<b[ /][^>]*>)'),('i',r'<font>.*?(<i[ /][^>]*>)'),('border',r'<border>.*?</border>')):
            m=re.search(pat,d,re.S)
            if m and key not in res:
                x=m[0] if key in ('fill','border') else m[1]
                if key=='fill':
                    bg=re.search(r'<bgColor [^>]*/>',x); x=bg[0] if bg else x
                if x in ('<i val="0"/>','<b val="0"/>'): continue
                res[key]=x
    return tuple(sorted((k,str(v)) for k,v in res.items()))
def effective(rules):
    """rules: list sorted by priority -> ordered deduped signature"""
    sig=[]; seen=set(); stopped=set()
    for r in rules:
        cond=(re.sub(r'\s*stopIfTrue="1"','',r[0]),r[1])
        if r in seen or cond in stopped: continue
        seen.add(r); sig.append(r)
        if 'stopIfTrue="1"' in r[0]: stopped.add(cond)
    return tuple(sig)
wbx=open(SRC+'/xl/workbook.xml',encoding='utf8').read()
rels=open(SRC+'/xl/_rels/workbook.xml.rels',encoding='utf8').read()
rmap={re.search(r'Id="([^"]+)"',r)[1]:re.search(r'Target="([^"]+)"',r)[1] for r in re.findall(r'<Relationship [^>]*>',rels)}
report={}; canon={}
for name,rid in re.findall(r'<sheet name="([^"]*)"[^>]*r:id="(rId\d+)"',wbx):
    f=rmap[rid]; s=open(SRC+'/xl/'+f,encoding='utf8').read()
    blocks=list(re.finditer(r'<conditionalFormatting sqref="([^"]+)">(.*?)</conditionalFormatting>',s,re.S))
    if not blocks: continue
    vals=cell_values(s)
    rowsused=[int(x) for x in re.findall(r'<row r="(\d+)"',s)]; maxrow=max(rowsused)
    binfo=[]; per=defaultdict(list); beyond=defaultdict(list); nrules=0
    for bi,b in enumerate(blocks):
        rl=[(int(re.search(r'priority="(\d+)"',r[1])[1]),parse_rule(r[1],r[2])) for r in RULE.finditer(b[2])]
        nrules+=len(rl); binfo.append(rl)
        for t in b[1].split():
            m=re.fullmatch(r'([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?',t)
            c1,r1=col2n(m[1]),int(m[2]); c2,r2=(col2n(m[3]),int(m[4])) if m[3] else (c1,r1)
            for c in range(c1,c2+1):
                for rr in range(r1,min(r2,maxrow)+1): per[(c,rr)].append(bi)
    memo={}
    def sig_of(bl):
        k=tuple(bl)
        if k not in memo:
            allr=sorted((x for b in k for x in binfo[b]),key=lambda x:x[0])
            memo[k]=effective([r for _,r in allr])
        return memo[k]
    cellsig={k:sig_of(bl) for k,bl in per.items()}
    cols=sorted({c for c,_ in cellsig})
    # canonical signature per column = most common among rows 1..maxrow (uncovered rows count as empty)
    colsig={}
    for c in cols:
        cnt=Counter(cellsig.get((c,r),()) for r in range(1,maxrow+1))
        colsig[c]=cnt.most_common(1)[0][0]
    cols=[c for c in cols if colsig[c]]
    # global order: topological merge of column signatures
    rules_all=[]; 
    for c in cols:
        for r in colsig[c]:
            if r not in rules_all: rules_all.append(r)
    succ=defaultdict(set); indeg=Counter()
    def excl(r):   # igual a constante + parar se verdadeiro: mutuamente exclusivas entre si
        return 'type="cellIs"' in r[0] and 'operator="equal"' in r[0] and 'stopIfTrue="1"' in r[0] and '@' not in r[1]
    votes=Counter()
    for c in cols:
        sg=colsig[c]
        for i in range(len(sg)):
            for j in range(i+1,len(sg)):
                if excl(sg[i]) and excl(sg[j]) and sg[i][1]!=sg[j][1]: continue
                votes[(sg[i],sg[j])]+=1
    for (a,b),n in votes.items():
        if n>votes.get((b,a),0) or (n==votes.get((b,a),0) and rules_all.index(a)<rules_all.index(b)):
            succ[a].add(b); indeg[b]+=1
    order=[]; avail=[r for r in rules_all if indeg[r]==0]; ind=dict(indeg)
    while avail:
        r=avail.pop(0); order.append(r)
        for x in rules_all:
            if x in succ[r]:
                ind[x]-=1
                if ind[x]==0: avail.append(x)
    globalok=len(order)==len(rules_all)
    out=[]; prio=1
    def colspans(cs):
        cs=sorted(cs); spans=[]; a=p=cs[0]
        for c in cs[1:]:
            if c==p+1: p=c; continue
            spans.append((a,p)); a=p=c
        spans.append((a,p)); return spans
    def emit(rule,cs):
        global prio
        spans=colspans(cs); sq=' '.join(f'{n2col(a)}1:{n2col(b)}1048576' for a,b in spans)
        a,b,dx=rule; body=b.replace('@',f'{n2col(min(cs))}1')
        ra=a+(f' dxfId="{dxf_new(dx)}"' if dx is not None else '')+f' priority="{prio}"'; prio+=1
        x=f'<cfRule {ra}>{body}</cfRule>' if body else f'<cfRule {ra}/>'
        if out and out[-1][0]==sq: out[-1][1].append(x)
        else: out.append((sq,[x]))
    if globalok:
        for r in order: emit(r,[c for c in cols if r in colsig[c]])
        newsig={c:tuple(r for r in order if r in colsig[c]) for c in cols}
    else:
        groups=defaultdict(list)
        for c in cols: groups[colsig[c]].append(c)
        for sg,cs in groups.items():
            for r in sg: emit(r,cs)
        newsig=dict(colsig)
    newxml=''.join(f'<conditionalFormatting sqref="{sq}">{"".join(rs)}</conditionalFormatting>' for sq,rs in out)
    s2=s[:blocks[0].start()]+newxml+s[blocks[-1].end():]
    open(OUT+'/xl/'+f,'w',encoding='utf8').write(s2)
    # ---- how many cells with content change appearance?
    changed=[]; samecnt=0
    for (c,r),v in vals.items():
        o1=outcome(cellsig.get((c,r),()),v); o2=outcome(newsig.get(c,()),v)
        if visual(o1)==visual(o2): samecnt+=1
        else: changed.append((f'{n2col(c)}{r}',v if isinstance(v,str) else (int(v) if v==int(v) else v),o1,o2))
    # empty cells in used area: any colour appearing/disappearing?
    emptydiff=0
    for c in set(newsig)|{c for c,_ in cellsig}:
        for r in range(1,maxrow+1):
            if (c,r) in vals: continue
            if visual(outcome(cellsig.get((c,r),()),''))!=visual(outcome(newsig.get(c,()),'')): emptydiff+=1
    report[name]=dict(blocos=len(blocks),regras=nrules,novos_blocos=len(out),novas_regras=prio-1,ordem_global=globalok,celulas_com_valor=len(vals),mudam=len(changed),vazias_mudam=emptydiff)
    canon[name]=dict(file=f,rules=[(r,[n2col(c) for c in cols if r in newsig[c]]) for r in (order if globalok else rules_all)],changed=changed)
    print(f'{name!r:30} regras {nrules:6} -> {prio-1:3} (blocos {len(blocks)} -> {len(out)}) ordem_global={globalok} | células com valor {len(vals)}: mudam {len(changed)} | vazias que mudam {emptydiff}')
for f in os.listdir(OUT+'/xl/tables') if os.path.isdir(OUT+'/xl/tables') else []:
    p=OUT+'/xl/tables/'+f; t=open(p,encoding='utf8').read()
    t=re.sub(r'(\w*[dD]xfId)="(\d+)"',lambda m:f'{m[1]}="{dxf_new(old_dxfs[int(m[2])])}"',t); open(p,'w',encoding='utf8').write(t)
st2=st[:mdx.start()]+f'<dxfs count="{len(new_dxfs)}">'+''.join(new_dxfs)+'</dxfs>'+st[mdx.end():]
open(OUT+'/xl/styles.xml','w',encoding='utf8').write(st2)
print('dxfs',len(old_dxfs),'->',len(new_dxfs))
if len(sys.argv)>3:
    import pickle; pickle.dump(dict(report=report,canon=canon),open(sys.argv[3],'wb'))
