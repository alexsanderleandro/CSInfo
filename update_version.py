from datetime import datetime
from pathlib import Path
import re

VERSION_FILE = Path(__file__).with_name("version.py")


def gerar_versao():
    hoje = datetime.now().strftime("%y.%m.%d")
    rev = 1
    if VERSION_FILE.exists():
        conteudo = VERSION_FILE.read_text(encoding="utf-8")
        # Aceita o formato padrão ("26.09.14 rev. 1") e o antigo do CSInfo ("26.9.14 rev 1")
        m = re.search(r'(\d{1,2})\.(\d{1,2})\.(\d{1,2}) rev\.? (\d+)', conteudo)
        if m:
            aa, mm, dd, rev_antigo = m.groups()
            data_antiga = f"{int(aa):02d}.{int(mm):02d}.{int(dd):02d}"
            rev = int(rev_antigo) + 1 if data_antiga == hoje else 1
    versao = f"{hoje} rev. {rev}"
    # __version__ é lido pelo app (csinfo_gui.py) e pelo cabeçalho do TXT/PDF
    # (csinfo/_impl.py), inclusive por regex no texto do arquivo: manter literal.
    linhas = [
        f'VERSION = "{versao}"\n',
        f'__version__ = "{versao}"\n',
    ]
    VERSION_FILE.write_text("".join(linhas), encoding="utf-8")
    print(f"Versao atualizada para: {versao}")


if __name__ == "__main__":
    gerar_versao()
