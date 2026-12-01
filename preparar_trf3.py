"""
TRF3 — desempacota o pacote baixado no navegador (TRF3_pacote.json) para TRF3\\originais.

O pacote traz, para cada busca (base 0 = acórdãos do TRF3, 1 = Turmas Recursais, 2 = monocráticas), cada resultado com o texto
da página de detalhe e os PDFs que o próprio site gera ("Imprimir Inteiro Teor" e "Exibir o documento em formato PDF").
Os PDFs são gravados exatamente como vieram (só recebem nome). Processos físicos antigos não trazem número/data nos campos da
página: são lidos do próprio texto (número CNJ e data da decisão no fecho; na falta, a data do D.J.).

Uso:   python preparar_trf3.py caminho\\do\\TRF3_pacote.json
"""
import base64
import json
import os
import re
import sys
from datetime import datetime

import seguranca as SEG

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
ORIG = os.path.abspath(os.path.join(AQUI, "..", "TRFs", "TRF3", "originais"))
BASES = {0: "acordao", 1: "recursal", 2: "mono"}
MESES = {m: i for i, m in enumerate(["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
                                      "outubro", "novembro", "dezembro"], 1)}
CNJ = r"\d{7}-\d{2}\.\d{4}\.4\.03\.\d{4}"


def data_decisao(it):
    m = re.search(r"(\d\d/\d\d/\d{4})", it["decisao"] or "")
    if m:
        return m.group(1), "campo da página"
    t = it["texto"]
    fechos = re.findall(r"(?:São Paulo|Campo Grande|[A-ZÀ-Úa-zà-ú ]+),\s*(\d{1,2})\s+de\s+([a-zç]+)\s+de\s+(\d{4})", t[-3000:])
    for d, mes, a in reversed(fechos):
        if mes.lower() in MESES:
            return f"{int(d):02d}/{MESES[mes.lower()]:02d}/{a}", "fecho da decisão"
    m = re.search(r"D\.J\.\s*-:-\s*(\d{1,2})/(\d{1,2})/(\d{4})", t)
    if m:
        return f"{int(m.group(1)):02d}/{int(m.group(2)):02d}/{m.group(3)}", "data do D.J. (publicação)"
    return "", "sem data"


def main(pacote):
    pk = json.load(open(pacote, encoding="utf-8"))
    assert pk["tipo"] == "TRF3"
    os.makedirs(ORIG, exist_ok=True)
    for f in os.listdir(ORIG):  # versão anterior (agrupava errado os processos físicos)
        if f.startswith("TRF3_") and (f.endswith(".pdf") or f == "TRF3_resultados.json"):
            SEG.descartar(os.path.join(ORIG, f))
    reg = {}
    for b in pk["buscas"]:
        for it in b["itens"]:
            proc = it["processo"] or (re.search(CNJ, it["texto"]) or [""])[0]
            data, origem_data = data_decisao(it)
            k = (b["base"], proc, data)
            e = reg.setdefault(k, {"base": b["base"], "base_nome": BASES[b["base"]], "processo": proc, "data": data, "origem_data": origem_data,
                                    "classe": it["classe"], "orgao": it["orgao"], "relator": it["relator"].replace("Relator(a):", "").strip(),
                                    "publicacao": it["publicacao"], "texto": it["texto"], "links": it["links"], "q": [], "arquivos": {}})
            e["q"].append(b["q"])
            for tipo, a in it["arquivos"].items():
                if tipo in e["arquivos"]:
                    continue
                conteudo = base64.b64decode(a["b64"])
                assert len(conteudo) == a["size"] and conteudo.startswith(b"%PDF")
                nome = f"TRF3_{BASES[b['base']]}_{proc}_{data.replace('/', '-')}_{'inteiro_teor' if 'inteiro' in tipo else 'documento'}.pdf"
                with open(os.path.join(ORIG, nome), "wb") as f:
                    f.write(conteudo)
                e["arquivos"][tipo] = nome
    lista = sorted(reg.values(), key=lambda e: (e["base"], datetime.strptime(e["data"], "%d/%m/%Y") if e["data"] else datetime.min))
    json.dump({"coletado_em": pk["coletado_em"], "fonte": pk["fonte"],
               "totais": [{"base": BASES[b["base"]], "busca": b["q"], "total_informado": b["tot"]} for b in pk["buscas"]],
               "decisoes": lista}, open(os.path.join(ORIG, "TRF3_resultados.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    for b in BASES.values():
        print(b, sum(e["base_nome"] == b for e in lista))
    for e in lista:
        print(e["base_nome"], e["processo"], e["data"], e["origem_data"], len(e["arquivos"]))


if __name__ == "__main__":
    main(sys.argv[1])
