import re,sys,os
A,B=sys.argv[1],sys.argv[2]
src=open(os.path.join(os.path.dirname(os.path.abspath(__file__)),'unificar_regras.py'),encoding='utf8').read()
defs=src[src.index('def col2n'):src.index('wbx=open')]
def env(D):
    g={'re':re,'sys':sys,'SRC':D}
    exec("import re,html\nfrom collections import Counter,defaultdict,OrderedDict\n"+defs,g); return g
def sigs(D,f,g,maxrow):
    s=open(D+'/xl/'+f,encoding='utf8').read()
    per={}; binfo=[]
    cover=g['defaultdict'](list)
    for bi,b in enumerate(re.finditer(r'<conditionalFormatting sqref="([^"]+)">(.*?)</conditionalFormatting>',s,re.S)):
        binfo.append([(int(re.search(r'priority="(\d+)"',r[1])[1]),g['parse_rule'](r[1],r[2])) for r in g['RULE'].finditer(b[2])])
        for t in b[1].split():
            m=re.fullmatch(r'([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?',t)
            c1,r1=g['col2n'](m[1]),int(m[2]); c2,r2=(g['col2n'](m[3]),int(m[4])) if m[3] else (c1,r1)
            for c in range(c1,c2+1):
                for rr in range(r1,min(r2,maxrow)+1): cover[(c,rr)].append(bi)
    memo={}
    def sig(bl):
        k=tuple(bl)
        if k not in memo: memo[k]=g['effective']([r for _,r in sorted((x for b in k for x in binfo[b]),key=lambda x:x[0])])
        return memo[k]
    return {k:sig(v) for k,v in cover.items()}, g['cell_values'](s), s
ga,gb=env(A),env(B)
wbx=open(A+'/xl/workbook.xml',encoding='utf8').read(); rels=open(A+'/xl/_rels/workbook.xml.rels',encoding='utf8').read()
rmap={re.search(r'Id="([^"]+)"',r)[1]:re.search(r'Target="([^"]+)"',r)[1] for r in re.findall(r'<Relationship [^>]*>',rels)}
tot=0
for name,rid in re.findall(r'<sheet name="([^"]*)"[^>]*r:id="(rId\d+)"',wbx):
    f=rmap[rid]; s=open(A+'/xl/'+f,encoding='utf8').read()
    if '<conditionalFormatting' not in s: continue
    maxrow=max(int(x) for x in re.findall(r'<row r="(\d+)"',s))+30
    sa,vals,_=sigs(A,f,ga,maxrow); sb,_,_=sigs(B,f,gb,maxrow)
    d=[]; e=0
    for k in set(sa)|set(sb)|set(vals):
        v=vals.get(k,'')
        if ga['visual'](ga['outcome'](sa.get(k,()),v))!=gb['visual'](gb['outcome'](sb.get(k,()),v)):
            (d if k in vals else [None]).append(k); e+= (k not in vals)
    tot+=len(d)
    print(f'{name!r:30} células avaliadas {len(set(sa)|set(sb)|set(vals)):6} | com valor que mudam: {len(d)} {[ga["n2col"](c)+str(r) for c,r in d][:6]} | vazias que mudam: {e}')
print('TOTAL',tot)
