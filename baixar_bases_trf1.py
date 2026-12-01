"""Baixa as bases oficiais de jurisprudência do TRF1 (página "Bases de Jurisprudência para download",
https://www.trf1.jus.br/trf1/pesquisa/bases-de-jurisprudencia-para-download), sem alteração."""
import os, sys, urllib.request

BASE = "https://www.trf1.jus.br/trf1/conteudo/jurisprudencia/arquivos/"
ARQS = [f"TRF1A05112026/TRF1A05112026.part0{i}.rar" for i in range(1, 5)] + \
       [f"TRF1DECMONO05112026/TRF1DECMONO05112026.part0{i}.rar" for i in range(1, 4)] + \
       ["TRF1AJEF05112026.zip", "TRF1DECMONOJEF05112026.zip", "TRF1ARG05112026.zip"]
DEST = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "TRFs", "TRF1", "bases_oficiais")
os.makedirs(DEST, exist_ok=True)
for a in ARQS:
    alvo = os.path.join(DEST, os.path.basename(a))
    r = urllib.request.urlopen(BASE + a, timeout=300)
    tam = int(r.headers.get("content-length") or 0)
    if os.path.exists(alvo) and os.path.getsize(alvo) == tam:
        print("já existe", a, flush=True); continue
    with open(alvo + ".parcial", "wb") as f:
        while True:
            b = r.read(1 << 20)
            if not b:
                break
            f.write(b)
    os.replace(alvo + ".parcial", alvo)
    print("ok", a, os.path.getsize(alvo), "de", tam, flush=True)
print("FIM")
