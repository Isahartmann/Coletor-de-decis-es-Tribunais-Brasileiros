"""
Direito Ambiental (TPU 10110): lê no SGT/CNJ a árvore de subassuntos e conta no DataJud os processos do TRF1 em cada código.
Não baixa decisões. Grava ..\\TRF1\\dados\\subassuntos_10110.json e ..\\TRF1\\Subassuntos_10110_contagem.xlsx.

Uso (dentro da pasta "programa"):   python trf1_subassuntos.py
"""
import json
import os
import time
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

import trf1_busca as B

RAIZ_ASSUNTO = 10110
# o CNJ avisa que este endereço será substituído por https://sgt.cloud.cnj.jus.br/api/v1/soap
SGT = "https://www.cnj.jus.br/sgt/sgt_ws.php"


def soap(op, **args):
    corpo = "".join(f"<{k}>{v}</{k}>" for k, v in args.items())
    x = (f'<soapenv:Envelope xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/" xmlns:sgt="{SGT}"><soapenv:Body>'
         f"<sgt:{op}>{corpo}</sgt:{op}></soapenv:Body></soapenv:Envelope>")
    for i in range(5):
        try:
            req = urllib.request.Request(SGT, data=x.encode(), headers={**B.HEADERS, "Content-Type": "text/xml; charset=utf-8", "SOAPAction": f"{SGT}#{op}"})
            with urllib.request.urlopen(req, timeout=90) as r:
                return ET.fromstring(r.read())
        except (urllib.error.URLError, TimeoutError, ET.ParseError) as e:
            print(f"   (falha no SGT: {e}; tentando de novo)", flush=True)
            time.sleep(20 * (i + 1))
    raise RuntimeError("sem resposta do SGT")


def filhos(codigo):
    r = soap("getArrayFilhosItemPublicoWS", seqItem=codigo, tipoItem="A")
    time.sleep(B.PAUSA)
    return [{"codigo": int(a.findtext("seq_elemento")), "nome": (a.findtext("dsc_elemento") or "").strip(), "pai": int(a.findtext("seq_elemento_pai") or 0),
             "situacao": "Ativo" if a.findtext("situacao") == "A" else "Inativo"} for a in r.iter() if a.tag.endswith("ArvoreGenerica")]


def arvore():
    nos = [{"codigo": RAIZ_ASSUNTO, "nome": "Direito Ambiental", "pai": None, "situacao": "Ativo", "nivel": 0}]
    vistos = {RAIZ_ASSUNTO}
    i = 0
    while i < len(nos):
        for f in filhos(nos[i]["codigo"]):
            if f["codigo"] not in vistos:
                vistos.add(f["codigo"])
                f["nivel"] = nos[i]["nivel"] + 1
                nos.append(f)
        i += 1
    return nos


def contar(consulta, headers):
    r = B.pedir(B.DATAJUD, {"size": 0, "track_total_hits": True, "query": consulta,
                            "aggs": {"distintos": {"cardinality": {"field": "numeroProcesso.keyword", "precision_threshold": 40000}},
                                     "grau": {"terms": {"field": "grau.keyword", "size": 10}}}}, headers)
    time.sleep(B.PAUSA)
    graus = {b["key"]: b["doc_count"] for b in r["aggregations"]["grau"]["buckets"]}
    return {"registros": r["hits"]["total"]["value"], "distintos": r["aggregations"]["distintos"]["value"], "G1": graus.get("G1", 0), "G2": graus.get("G2", 0),
            "outros": sum(v for k, v in graus.items() if k not in ("G1", "G2"))}


def main():
    os.makedirs(os.path.join(B.RAIZ, "dados"), exist_ok=True)
    headers = {**B.HEADERS, "Authorization": "APIKey " + B.chave_publica(), "Content-Type": "application/json"}
    nos = arvore()
    print(len(nos), "códigos na árvore", flush=True)
    for n in nos:
        n.update(contar({"match": {"assuntos.codigo": n["codigo"]}}, headers))
        print(n["codigo"], n["nome"], n["situacao"], n["registros"], flush=True)
    uniao = contar({"terms": {"assuntos.codigo": [n["codigo"] for n in nos]}}, headers)
    print("União:", uniao, flush=True)
    em = datetime.now().strftime("%d/%m/%Y %H:%M")
    with open(os.path.join(B.RAIZ, "dados", "subassuntos_10110.json"), "w", encoding="utf-8") as f:
        json.dump({"contado_em": em, "nos": nos, "uniao": uniao}, f, ensure_ascii=False, indent=0)

    wb = Workbook()
    ws = wb.active
    ws.title = "Subassuntos"
    fino = Side(style="thin", color="BFBFBF")
    borda = Border(left=fino, right=fino, top=fino, bottom=fino)
    cab = [("Nível", 7), ("Código TPU", 10), ("Assunto (SGT/CNJ)", 52), ("Código pai", 10), ("Situação no SGT", 11), ("Registros no DataJud (TRF1)", 13),
           ("Números de processo distintos (aprox.)", 14), ("Registros 1º grau", 11), ("Registros 2º grau", 11), ("Outros", 8)]
    for j, (c, w) in enumerate(cab, 1):
        x = ws.cell(row=1, column=j, value=c)
        x.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        x.fill = PatternFill("solid", start_color="1F3864")
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        x.border = borda
        ws.column_dimensions[chr(64 + j)].width = w
    ws.row_dimensions[1].height = 45
    linhas = [[n["nivel"], n["codigo"], "    " * n["nivel"] + n["nome"], n["pai"], n["situacao"], n["registros"], n["distintos"], n["G1"], n["G2"], n["outros"]] for n in nos]
    linhas.append([None, None, "UNIÃO DE TODOS OS CÓDIGOS (sem dupla contagem)", None, None, uniao["registros"], uniao["distintos"], uniao["G1"], uniao["G2"], uniao["outros"]])
    for r, vals in enumerate(linhas, 2):
        for j, v in enumerate(vals, 1):
            x = ws.cell(row=r, column=j, value=v)
            x.font = Font(name="Arial", size=9, bold=r == len(linhas) + 1)
            x.border = borda
    ws.freeze_panes = "A2"
    wm = wb.create_sheet("Metodologia")
    wm.column_dimensions["A"].width = 30
    wm.column_dimensions["B"].width = 100
    for i, (k, v) in enumerate([
        ("Árvore", f"Serviço público do SGT/CNJ ({SGT}), função getArrayFilhosItemPublicoWS, aplicada a todos os níveis abaixo de 10110."),
        ("Contagem", "API Pública do DataJud, índice TRF1, pelo código exato de cada assunto. Nenhuma decisão foi baixada."),
        ("Registros e processos", "O mesmo processo pode ter um registro por grau; \"registros\" é a contagem exata e \"números de processo distintos\" é uma estimativa do DataJud."),
        ("Dupla contagem", "Um processo pode ter mais de um assunto: a soma das linhas é maior que a linha de união."),
        ("Data da contagem", em),
    ], 1):
        wm.cell(row=i, column=1, value=k).font = Font(name="Arial", bold=True, size=10)
        x = wm.cell(row=i, column=2, value=v)
        x.font = Font(name="Arial", size=10)
        x.alignment = Alignment(vertical="top", wrap_text=True)
    wb.save(os.path.join(B.RAIZ, "Subassuntos_10110_contagem.xlsx"))


if __name__ == "__main__":
    main()
