"""
STF — Pesquisa de Jurisprudência (https://jurisprudencia.stf.jus.br), pela API pública da própria página
(/api/search/search, consulta Elasticsearch, sem chave). Salva o retorno completo em ..\\STF\\dados\\.

Termo procurado em todos os campos da base (inclusive o inteiro teor), bases "acordaos" e "decisoes"
(monocráticas). Uso:   python stf_busca.py
"""
import json
import os
import sys
import time
import urllib.request
from datetime import datetime

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
DADOS = os.path.abspath(os.path.join(AQUI, "..", "STF", "dados"))
API = "https://jurisprudencia.stf.jus.br/api/search/search"
HEADERS = {"Content-Type": "application/json", "Accept": "application/json",
           "User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
TERMOS = {"contrato_internacional": '"contrato internacional"', "principios_unidroit": "unidroit"}


def buscar(termo, base):
    docs, inicio = [], 0
    while True:
        q = {"query": {"bool": {"filter": [{"term": {"base": base}},
                                           {"query_string": {"query": termo, "fields": ["*"], "default_operator": "AND"}}]}},
             "size": 100, "from": inicio, "track_total_hits": True}
        req = urllib.request.Request(API, data=json.dumps(q).encode(), headers=HEADERS)
        with urllib.request.urlopen(req, timeout=120) as r:
            res = json.loads(r.read())["result"]["hits"]
        docs += res["hits"]
        inicio += 100
        if inicio >= res["total"]["value"]:
            return res["total"]["value"], docs
        time.sleep(1.5)


def main():
    os.makedirs(DADOS, exist_ok=True)
    for chave, termo in (TERMOS.items() if len(sys.argv) < 2 else [(sys.argv[1], TERMOS[sys.argv[1]])]):
        saida = {"termo": termo, "campos": "todos (inclusive inteiro teor)", "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "bases": {}}
        for base in ("acordaos", "decisoes"):
            total, docs = buscar(termo, base)
            saida["bases"][base] = {"total": total, "docs": docs}
            print(f"{chave} | {base}: {total} (baixados {len(docs)})")
        with open(os.path.join(DADOS, f"stf_busca_{chave}.json"), "w", encoding="utf-8") as f:
            json.dump(saida, f, ensure_ascii=False)


if __name__ == "__main__":
    main()
