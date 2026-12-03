"""Cria a aba "Listas" e põe listas suspensas de status e turno nas abas "Fam".

Uso:  python3 ferramentas/adicionar_listas.py "entrada.xlsx" "saida.xlsx"

O que faz:
  - cria a aba "Listas" (última aba): status em A2:A15, linhas de reserva em branco até A25,
    turnos em C2:C5;
  - em cada aba que tem o cabeçalho "Entrada CQ" na coluna D, aplica a lista de status nas
    colunas M, P, S... e a lista de turno na coluna ao lado (N, Q, T...), linha a linha, sem
    pegar as linhas de cabeçalho nem as colunas com título "Observação";
  - a validação é do tipo "aviso": quem digitar algo fora da lista recebe a pergunta e pode manter.
Nada mais é alterado (valores, fórmulas, formatação e validações já existentes ficam como estão).
"""
import html, os, re, sys, tempfile, zipfile
from collections import defaultdict

STATUS = ['HPLC', 'APROVADO', 'CG', 'AG. ANÁLISE', 'ROA', 'FDE FASE 1A', 'FDE FASE 1B', 'SEM AMOSTRA',
          'E2', 'E3', 'EM PREPARO', 'AG. CONFERÊNCIA', 'FIFO', 'AG. LEITURA']
TURNOS = [1, 2, 3, 's']
RESERVA = 10                       # linhas em branco já incluídas na lista de status
ULT = 1 + len(STATUS) + RESERVA    # última linha da lista de status
PRIMEIRA_COL = 13                  # coluna M: primeiro status
STATUS_CF = {x.casefold() for x in STATUS}
CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
esc = lambda t: html.escape(t, quote=True)


def col2n(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def n2col(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


class Pasta:
    """Arquivo .xlsx descompactado em um diretório."""

    def __init__(self, d):
        self.d = d
        self.ss = [html.unescape(''.join(re.findall(r'<t[^>]*>([^<]*)</t>', x)))
                   for x in re.findall(r'<si>(.*?)</si>', self.rd('xl/sharedStrings.xml'), re.S)]

    def rd(self, p):
        return open(os.path.join(self.d, p), encoding='utf8').read()

    def wr(self, p, s):
        open(os.path.join(self.d, p), 'w', encoding='utf8').write(s)

    def abas(self):
        wb, rels = self.rd('xl/workbook.xml'), self.rd('xl/_rels/workbook.xml.rels')
        rmap = {re.search(r'Id="([^"]+)"', r)[1]: re.search(r'Target="([^"]+)"', r)[1]
                for r in re.findall(r'<Relationship [^>]*>', rels)}
        return [(html.unescape(n), rmap[rid])
                for n, rid in re.findall(r'<sheet name="([^"]*)"[^>]*r:id="(rId\d+)"', wb)]

    def valores(self, s):
        out = {}
        for m in CELL.finditer(s):
            v = re.search(r'<v>([^<]*)</v>', m[4] or '')
            if not v:
                continue
            typ = re.search(r't="(\w+)"', m[3])
            typ = typ[1] if typ else 'n'
            v = v[1]
            if typ == 's':
                val = self.ss[int(v)]
            elif typ == 'n':
                try:
                    val = float(v)
                    val = int(val) if val == int(val) else val
                except ValueError:
                    val = v
            else:
                val = html.unescape(v)
            if val != '':
                out[(col2n(m[1]), int(m[2]))] = val
        return out


def plano(p):
    """Para cada aba com cabeçalho "Entrada CQ": faixas (coluna, linha inicial, linha final) de status e turno."""
    out = {}
    for nome, f in p.abas():
        s = p.rd('xl/' + f)
        v = p.valores(s)
        hdr = sorted(r for (c, r), x in v.items() if c == 4 and x == 'Entrada CQ')
        if not hdr:
            continue
        ultima_linha = int(re.search(r'<dimension ref="[A-Z]+\d+:[A-Z]+(\d+)"', s)[1])
        # nº de trios [status, Prog., Backup]: títulos "Prog."/"Backup" acima do 1º cabeçalho, colunas
        # "Backup" que já têm a lista de analistas, ou dados existentes
        last = PRIMEIRA_COL
        for sqref in re.findall(r'<xm:sqref>([^<]*)</xm:sqref>', s):
            for col in re.findall(r'([A-Z]+)\d+', sqref):
                if col2n(col) >= PRIMEIRA_COL and (col2n(col) - PRIMEIRA_COL) % 3 == 2:
                    last = max(last, col2n(col))
        for (c, r), x in v.items():
            if r == hdr[0] - 1 and isinstance(x, str) and x.strip().rstrip('.').casefold() in ('prog', 'backup'):
                last = max(last, c)
            if (r > hdr[0] and r not in hdr and c >= PRIMEIRA_COL and (c - PRIMEIRA_COL) % 3 < 2
                    and ((isinstance(x, str) and x.strip().casefold() in STATUS_CF) or x in (1, 2, 3))):
                last = max(last, c)
        trios = (last - PRIMEIRA_COL) // 3 + 1
        st, tu, obs = [], [], []
        for i, h in enumerate(hdr):
            r1 = h + 1
            r2 = (hdr[i + 1] - 1) if i + 1 < len(hdr) else ultima_linha
            if r2 < r1:
                continue
            for k in range(trios):
                c = PRIMEIRA_COL + 3 * k
                titulo = v.get((c, h))
                if isinstance(titulo, str) and titulo.strip().casefold().startswith('observa'):
                    obs.append((c, r1, r2))
                    continue
                st.append((c, r1, r2))
                tu.append((c + 1, r1, r2))
        out[nome] = dict(file=f, trios=trios, status=st, turno=tu, obs=obs)
    return out


def sq(faixas):
    por_col = defaultdict(list)
    for c, r1, r2 in faixas:
        por_col[c].append((r1, r2))
    partes = []
    for c in sorted(por_col):
        for r1, r2 in sorted(por_col[c]):
            partes.append(f'{n2col(c)}{r1}:{n2col(c)}{r2}' if r2 > r1 else f'{n2col(c)}{r1}')
    return ' '.join(partes)


def celulas(sqref):
    out = set()
    for t in sqref.split():
        m = re.fullmatch(r'\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?', t)
        c1, r1 = col2n(m[1]), int(m[2])
        c2, r2 = (col2n(m[3]), int(m[4])) if m[3] else (c1, r1)
        for c in range(c1, c2 + 1):
            for r in range(r1, min(r2, 5000) + 1):
                out.add((c, r))
    return out


def criar_aba_listas(p):
    st = p.rd('xl/styles.xml')
    m = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
    n = int(m[1])
    xh, xl, xn = n, n + 1, n + 2   # título, item de lista, item centralizado
    novos = ('<xf numFmtId="0" fontId="11" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
             '<xf numFmtId="0" fontId="7" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>'
             '<xf numFmtId="0" fontId="7" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>')
    p.wr('xl/styles.xml', st[:m.start()] + f'<cellXfs count="{n + 3}">' + m[2] + novos + '</cellXfs>' + st[m.end():])

    def tcell(ref, text, s):
        return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{html.escape(text, quote=False)}</t></is></c>'

    notas = ['Estas listas alimentam as listas suspensas das abas "Fam": status nas colunas M, P, S... e turno na coluna "Prog." ao lado.',
             f'Status novo: digite na próxima linha em branco da coluna A (linhas {2 + len(STATUS)} a {ULT}). Ele aparece na lista suspensa na hora.',
             'A cor de um status novo não é automática: precisa ser criada na formatação condicional.',
             'Não exclua esta aba nem mova as listas de lugar.']
    linhas = []
    for r in range(1, ULT + 1):
        cs = []
        if r == 1:
            cs += [tcell('A1', 'Status', xh), tcell('C1', 'Turno', xh), tcell('E1', 'Como usar', xh)]
        else:
            i = r - 2
            cs.append(tcell(f'A{r}', STATUS[i], xl) if i < len(STATUS) else f'<c r="A{r}" s="{xl}"/>')
            if i < len(TURNOS):
                t = TURNOS[i]
                cs.append(f'<c r="C{r}" s="{xn}"><v>{t}</v></c>' if isinstance(t, int) else tcell(f'C{r}', t, xn))
            if i < len(notas):
                cs.append(tcell(f'E{r}', notas[i], 0))
        linhas.append(f'<row r="{r}">{"".join(cs)}</row>')
    aba = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           f'<dimension ref="A1:E{ULT}"/><sheetViews><sheetView workbookViewId="0"><selection activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="14.5"/>'
           '<cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="3" customWidth="1"/><col min="3" max="3" width="10" customWidth="1"/><col min="4" max="4" width="3" customWidth="1"/><col min="5" max="5" width="110" customWidth="1"/></cols>'
           f'<sheetData>{"".join(linhas)}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')
    nums = [int(x) for x in re.findall(r'sheet(\d+)\.xml', ' '.join(os.listdir(os.path.join(p.d, 'xl/worksheets'))))]
    fn = f'sheet{max(nums) + 1}.xml'
    p.wr('xl/worksheets/' + fn, aba)

    w = p.rd('xl/workbook.xml')
    if 'name="Listas"' in w:
        sys.exit('Este arquivo já tem uma aba "Listas"; nada foi feito.')
    sid = max(int(x) for x in re.findall(r'sheetId="(\d+)"', w)) + 1
    rl = p.rd('xl/_rels/workbook.xml.rels')
    rid = 'rId%d' % (max(int(x) for x in re.findall(r'Id="rId(\d+)"', rl)) + 1)
    p.wr('xl/workbook.xml', w.replace('</sheets>', f'<sheet name="Listas" sheetId="{sid}" r:id="{rid}"/></sheets>'))
    p.wr('xl/_rels/workbook.xml.rels', rl.replace('</Relationships>', f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/{fn}"/></Relationships>'))
    ct = p.rd('[Content_Types].xml')
    p.wr('[Content_Types].xml', ct.replace('</Types>', f'<Override PartName="/xl/worksheets/{fn}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'))
    a = p.rd('docProps/app.xml')
    ns = re.search(r'<vt:lpstr>Planilhas</vt:lpstr></vt:variant><vt:variant><vt:i4>(\d+)</vt:i4>', a)
    tp = re.search(r'<TitlesOfParts><vt:vector size="(\d+)" baseType="lpstr">(.*?)</vt:vector>', a, re.S)
    if ns and tp:
        k = int(ns[1])
        itens = re.findall(r'<vt:lpstr>[^<]*</vt:lpstr>', tp[2])
        itens.insert(k, '<vt:lpstr>Listas</vt:lpstr>')
        a = a[:tp.start()] + f'<TitlesOfParts><vt:vector size="{len(itens)}" baseType="lpstr">' + ''.join(itens) + '</vt:vector>' + a[tp.end():]
        a = a.replace(f'<vt:lpstr>Planilhas</vt:lpstr></vt:variant><vt:variant><vt:i4>{k}</vt:i4>',
                      f'<vt:lpstr>Planilhas</vt:lpstr></vt:variant><vt:variant><vt:i4>{k + 1}</vt:i4>')
        p.wr('docProps/app.xml', a)
    return fn


def validacao(tipo, origem, faixas):
    return (f'<x14:dataValidation type="list" errorStyle="warning" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="{esc(tipo)} fora da lista" '
            f'error="{esc("Este valor não está na lista de " + tipo.lower() + " (aba Listas). Deseja manter assim mesmo?")}">'
            f'<x14:formula1><xm:f>{origem}</xm:f></x14:formula1><xm:sqref>{sq(faixas)}</xm:sqref></x14:dataValidation>')


def aplicar(d):
    p = Pasta(d)
    pl = plano(p)          # antes de criar a aba, para ler o arquivo como veio
    fn = criar_aba_listas(p)
    total = 0
    for nome, a in pl.items():
        caminho = 'xl/' + a['file']
        s = p.rd(caminho)
        minhas = celulas(sq(a['status'])) | celulas(sq(a['turno']))
        antigas = set()
        for o in re.findall(r'<xm:sqref>([^<]*)</xm:sqref>', s) + re.findall(r'<dataValidation [^>]*sqref="([^"]*)"', s):
            antigas |= celulas(o)
        conflito = minhas & antigas
        if conflito:
            sys.exit(f'{nome}: {len(conflito)} células de status/turno já têm outra validação '
                     f'(ex.: {n2col(min(conflito)[0])}{min(conflito)[1]}); nada foi gravado.')
        novas = (validacao('Status', f'Listas!$A$2:$A${ULT}', a['status'])
                 + validacao('Turno', f'Listas!$C$2:$C${1 + len(TURNOS)}', a['turno']))
        m = re.search(r'<x14:dataValidations count="(\d+)"([^>]*)>', s)
        if m:
            s = s[:m.start()] + f'<x14:dataValidations count="{int(m[1]) + 2}"{m[2]}>' + s[m.end():]
            s = s.replace('</x14:dataValidations>', novas + '</x14:dataValidations>', 1)
        elif '<extLst>' in s:
            sys.exit(f'{nome}: estrutura de extensões inesperada; nada foi gravado.')
        else:
            s = s.replace('</worksheet>',
                          '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
                          '<x14:dataValidations count="2" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' + novas + '</x14:dataValidations></ext></extLst></worksheet>')
        p.wr(caminho, s)
        total += len(minhas)
        print(f"{nome!r:30} {a['trios']:2} trios | status: {len({c for c, _, _ in a['status']})} colunas | "
              f"células com lista: {len(minhas)} | colunas 'Observação' puladas: {sorted({n2col(c) for c, _, _ in a['obs']}) or '-'}")
    print(f'aba "Listas" criada ({fn}); status em A2:A{ULT}, turno em C2:C{1 + len(TURNOS)}; {total} células com lista suspensa')


def main(src, out):
    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(src) as z:
            ordem = [i.filename for i in z.infolist()]
            z.extractall(tmp)
        aplicar(tmp)
        todos = [os.path.relpath(os.path.join(r, f), tmp).replace(os.sep, '/') for r, _, fs in os.walk(tmp) for f in fs]
        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as zo:
            for f in ordem + sorted(set(todos) - set(ordem)):
                if os.path.isfile(os.path.join(tmp, f)):
                    zo.write(os.path.join(tmp, f), f)
    print(f'{out} ({os.path.getsize(out) / 1e6:.2f} MB)')


if __name__ == '__main__':
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
