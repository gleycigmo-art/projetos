"""Limpa a formatação condicional duplicada de uma planilha .xlsx.

Uso:  python3 ferramentas/limpar_planilha.py "entrada.xlsx" "saida.xlsx"

Passos: descompacta o arquivo, unifica as regras (uma lista de regras por coluna, aplicada
à coluna inteira), confere célula a célula quantas cores mudam e gera o arquivo de saída.
Nada além da formatação condicional e da lista de estilos (dxf) é alterado.
"""
import os, subprocess, sys, tempfile, zipfile

def main(src, out):
    here = os.path.dirname(os.path.abspath(__file__))
    with tempfile.TemporaryDirectory() as tmp:
        a, b = os.path.join(tmp, "antes"), os.path.join(tmp, "depois")
        for d in (a, b):
            with zipfile.ZipFile(src) as z:
                z.extractall(d)
        subprocess.run([sys.executable, os.path.join(here, "unificar_regras.py"), a, b], check=True)
        print("--- conferência independente das cores ---")
        subprocess.run([sys.executable, os.path.join(here, "conferir_cores.py"), a, b], check=True)
        with zipfile.ZipFile(src) as zi, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zo:
            for info in zi.infolist():
                p = os.path.join(b, info.filename)
                if os.path.isfile(p):
                    zo.write(p, info.filename)
    print(f"{os.path.getsize(src)/1e6:.1f} MB -> {os.path.getsize(out)/1e6:.1f} MB : {out}")

if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
