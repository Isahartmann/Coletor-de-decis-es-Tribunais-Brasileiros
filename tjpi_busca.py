"""
TJPI — JusPI, Pesquisa de Jurisprudências (https://jurisprudencia.tjpi.jus.br).

Com aspas o site responde "Sem resultados", apesar da ajuda dizer que busca a frase exata; sem aspas traz as palavras soltas.
Por isso lista tudo sem aspas e abre cada decisão para conferir a expressão. Grava a página de cada decisão sem alteração em
..\\TJPI\\originais\\<id>.html e a lista em dados\\lista.json. Pode ser interrompido: na execução seguinte retoma de onde parou.

Uso (dentro da pasta "programa"):   python tjpi_busca.py
"""
import html as H
import json
import os
import re
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJPI"))
BASE = "https://jurisprudencia.tjpi.jus.br"
HEADERS = {"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
PAUSA = 0.8
BUSCAS = ["contrato internacional", "contratos internacionais", '"contrato internacional"', '"contratos internacionais"', "unidroit", "principios unidroit"]


def obter(url):
    for i in range(5):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=HEADERS), timeout=120) as r:
                return r.read()
        except Exception as e:
            if i == 4:
                raise
            print(f"   (falha: {e}; tentando de novo)", flush=True)
            time.sleep(10 * (i + 1))


def limpa(s):
    return re.sub(r"\s+", " ", H.unescape(re.sub(r"<[^>]+>", " ", s))).strip()


def listar(termo):
    regs, p, total = {}, 1, 0
    while True:
        h = obter(f"{BASE}/jurisprudences/search?" + urllib.parse.urlencode({"page": p, "q": termo})).decode("utf-8", "replace")
        m = re.search(r"de um total de <b>([\d.]+)</b>", h)
        if not m:
            return total, regs
        total = int(m.group(1).replace(".", ""))
        for b in re.split(r'(?=<div class="callout )', h)[1:]:
            c = re.search(r'href="/jurisprudences/(\d+)/public">(.*?)</a>', b, re.S)
            if c:
                pub = re.search(r"Publicação:\s*(\d{2}/\d{2}/\d{4})", b)
                regs[c.group(1)] = {"id": c.group(1), "titulo": limpa(c.group(2)), "publicacao": pub.group(1) if pub else ""}
        if len(regs) >= total or 'rel="next"' not in h:
            return total, regs
        p += 1
        time.sleep(PAUSA)


def main():
    regs, totais = {}, {}
    for t in BUSCAS:
        totais[t], achados = listar(t)
        print(t, totais[t], len(achados), flush=True)
        for k, v in achados.items():
            regs.setdefault(k, {**v, "buscas": []})["buscas"].append(t)
    with open(os.path.join(RAIZ, "dados", "lista.json"), "w", encoding="utf-8") as f:
        json.dump({"totais": totais, "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "docs": list(regs.values())}, f, ensure_ascii=False, indent=0)
    for n, i in enumerate(regs, 1):
        arq = os.path.join(RAIZ, "originais", i + ".html")
        if not os.path.exists(arq):
            b = obter(f"{BASE}/jurisprudences/{i}/public")
            with open(arq, "wb") as f:
                f.write(b)
            time.sleep(PAUSA)
    print("FIM", len(regs), flush=True)


if __name__ == "__main__":
    main()
