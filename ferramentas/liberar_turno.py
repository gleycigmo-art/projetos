"""Libera a coluna de turno ("Prog.") das abas "Fam" para edição sem senha.

Uso:  python3 ferramentas/liberar_turno.py "entrada.xlsx" "saida.xlsx"

Nas abas "Fam" a planilha é protegida e as colunas de turno (N, Q, T...) estão dentro das
faixas "BLOQUEADAS", que pedem senha para editar. Este script tira das faixas com senha
somente as células de turno das linhas de dados e cria faixas sem senha "Turno_1", "Turno_2"...
para elas. Cabeçalhos, fórmulas e todo o resto continuam protegidos como estavam.
"""
import os, re, sys, tempfile, zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import adicionar_listas as al


def caixas(sqref):
    out = []
    for t in sqref.split():
        m = re.fullmatch(r'\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?', t)
        if not m:
            raise ValueError(f'referência não reconhecida: {t}')
        c1, r1 = al.col2n(m[1]), int(m[2])
        c2, r2 = (al.col2n(m[3]), int(m[4])) if m[3] else (c1, r1)
        out.append((c1, r1, c2, r2))
    return out


def texto(cx):
    c1, r1, c2, r2 = cx
    a, b = f'{al.n2col(c1)}{r1}', f'{al.n2col(c2)}{r2}'
    return a if a == b else f'{a}:{b}'


def tirar(cx, faixa):
    """cx menos o trecho de coluna faixa=(c, ra, rb); devolve as caixas que sobram."""
    c1, r1, c2, r2 = cx
    c, ra, rb = faixa
    if not (c1 <= c <= c2) or rb < r1 or ra > r2:
        return [cx]
    out = []
    if c1 < c:
        out.append((c1, r1, c - 1, r2))
    if r1 < ra:
        out.append((c, r1, c, ra - 1))
    if rb < r2:
        out.append((c, rb + 1, c, r2))
    if c < c2:
        out.append((c + 1, r1, c2, r2))
    return out


def liberar(d):
    p = al.Pasta(d)
    for nome, a in al.plano(p).items():
        caminho = 'xl/' + a['file']
        s = p.rd(caminho)
        if '<protectedRanges>' not in s:
            print(f'{nome!r:30} sem faixas protegidas; nada a fazer')
            continue
        if 'name="Turno_1"' in s:
            sys.exit(f'{nome}: o turno já foi liberado neste arquivo; nada foi gravado.')
        turno = a['turno']
        alteradas = 0

        def troca(m):
            nonlocal alteradas
            tag = m[0]
            if 'hashValue' not in tag and 'password=' not in tag:
                return tag
            antes = caixas(re.search(r'sqref="([^"]*)"', tag)[1])
            depois = antes
            for f in turno:
                depois = [x for cx in depois for x in tirar(cx, f)]
            if depois == antes:
                return tag
            alteradas += 1
            if not depois:
                return ''
            return re.sub(r'sqref="[^"]*"', 'sqref="' + ' '.join(texto(x) for x in depois) + '"', tag)

        s = re.sub(r'<protectedRange [^>]*/>', troca, s)
        por_col = {}
        for c, r1, r2 in turno:
            por_col.setdefault(c, []).append((r1, r2))
        novas = ''.join(
            f'<protectedRange sqref="{" ".join(texto((c, r1, c, r2)) for r1, r2 in sorted(por_col[c]))}" name="Turno_{i}"/>'
            for i, c in enumerate(sorted(por_col), 1))
        s = s.replace('</protectedRanges>', novas + '</protectedRanges>', 1)
        p.wr(caminho, s)
        print(f'{nome!r:30} faixas com senha ajustadas: {alteradas} | colunas de turno liberadas: '
              f'{", ".join(al.n2col(c) for c in sorted(por_col))}')


def main(src, out):
    with tempfile.TemporaryDirectory() as tmp:
        with zipfile.ZipFile(src) as z:
            ordem = [i.filename for i in z.infolist()]
            z.extractall(tmp)
        liberar(tmp)
        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as zo:
            for f in ordem:
                if os.path.isfile(os.path.join(tmp, f)):
                    zo.write(os.path.join(tmp, f), f)
    print(f'{out} ({os.path.getsize(out) / 1e6:.2f} MB)')


if __name__ == '__main__':
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
