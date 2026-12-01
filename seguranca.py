"""
Nunca apaga arquivo da coleta: o que um coletor descartaria (PDF antigo da pasta PDFs, original recusado etc.)
é movido para ..\\_revisao\\arquivos_descartados\\<data e hora>\\<mesmo caminho dentro do projeto>.

Uso:   import seguranca as SEG;  SEG.descartar(caminho)
"""
import os
import shutil
from datetime import datetime

PROJETO = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
LOTE = datetime.now().strftime("%Y-%m-%d_%H%M%S")


def descartar(caminho):
    caminho = os.path.abspath(caminho)
    if not os.path.exists(caminho):
        return
    rel = os.path.relpath(caminho, PROJETO)
    if rel.startswith(".."):
        rel = os.path.basename(caminho)
    destino = os.path.join(PROJETO, "_revisao", "arquivos_descartados", LOTE, rel)
    os.makedirs(os.path.dirname(destino), exist_ok=True)
    shutil.move(caminho, destino)
