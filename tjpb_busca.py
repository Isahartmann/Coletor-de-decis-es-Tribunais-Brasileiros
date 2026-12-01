"""
TJPB — Banco de Jurisprudência do PJe (https://pje-jurisprudencia.tjpb.jus.br), pela API pública da própria página.

A busca do site ignora as aspas e traz as palavras soltas (2.218 acórdãos com "contrato" e "internacional"), então cada
registro é lido e só fica o que traz a expressão no inteiro teor ou na ementa. O registro de quem tem a expressão é
guardado sem alteração em ..\\TJPB\\originais\\<id>.json; dos demais fica só a identificação, em dados\\conferidos.json.
Pode ser interrompido: na execução seguinte retoma de onde parou.

Uso (dentro da pasta "programa"):   python tjpb_busca.py
"""
import html as H
import http.cookiejar
import json
import os
import re
import sys
import time
import urllib.request
from datetime import datetime

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJPB"))
BASE = "https://pje-jurisprudencia.tjpb.jus.br"
HEADERS = {"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)", "Accept": "application/json"}
PAUSA = 0.7
REGEX = r"contratos?\s+internaciona"
BUSCAS = [("contrato internacional", False), ("contrato internacional", True), ("contratos internacionais", False), ("contratos internacionais", True)]
LISTA = os.path.join(RAIZ, "dados", "lista.json")
CONFERIDOS = os.path.join(RAIZ, "dados", "conferidos.json")
op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))


def pedir(req, tent=6):
    for i in range(tent):
        try:
            with op.open(req, timeout=120) as r:
                return r.read()
        except Exception as e:
            if i == tent - 1:
                raise
            print(f"   (falha: {e}; tentando de novo)", flush=True)
            time.sleep(15 * (i + 1))


def token():
    h = pedir(urllib.request.Request(BASE + "/", headers=HEADERS)).decode("utf-8", "replace")
    return re.search(r'name="_token" content="([^"]+)"', h).group(1)


def pesquisar(tok, termo, decisoes, pagina):
    j = {"ementa": "", "teor": "", "inteiro_teor": termo, "nr_rocesso": "", "id_classe_judicial": "", "id_orgao_julgador": "", "id_relator": "",
         "dt_inicio": "", "dt_fim": "", "id_origem": "", "decisoes": decisoes}
    req = urllib.request.Request(BASE + "/api/jurisprudencia/pesquisar", data=json.dumps({"_token": tok, "jurisprudencia": j, "page": pagina}).encode(),
                                 headers={**HEADERS, "Content-Type": "application/json", "X-CSRF-TOKEN": tok, "X-Requested-With": "XMLHttpRequest"})
    return json.loads(pedir(req))


def listar():
    if os.path.exists(LISTA):
        return json.load(open(LISTA, encoding="utf-8"))
    tok, regs, totais = token(), {}, {}
    for termo, decisoes in BUSCAS:
        pagina, lidos = 1, 0
        while True:
            r = pesquisar(tok, termo, decisoes, pagina)
            totais[f"{termo} | {'monocráticas' if decisoes else 'acórdãos'}"] = r["total"]
            for h in r["hits"]:
                regs.setdefault(h["_id"], {"id": h["_id"], "processo": h.get("numero_processo"), "dt": h.get("dt_ementa"), "busca_monocraticas": decisoes})
            lidos += len(r["hits"])
            if lidos >= r["total"] or not r["hits"]:
                break
            pagina += 1
            time.sleep(PAUSA)
        print(termo, decisoes, r["total"], "| distintos até aqui:", len(regs), flush=True)
    dados = {"totais": totais, "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "registros": list(regs.values())}
    with open(LISTA, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False)
    return dados


def main():
    for p in ("originais", "dados"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    regs = listar()["registros"]
    feitos = json.load(open(CONFERIDOS, encoding="utf-8")) if os.path.exists(CONFERIDOS) else {}
    print("registros:", len(regs), "| já conferidos:", len(feitos), flush=True)
    for n, r in enumerate(regs, 1):
        if r["id"] in feitos:
            continue
        b = pedir(urllib.request.Request(f"{BASE}/api/jurisprudencia/view/{r['id']}", headers=HEADERS))
        s = json.loads(b).get("_source") or {}
        t = H.unescape(re.sub(r"<[^>]+>", " ", (s.get("inteiro_teor") or "") + " " + (s.get("ementa") or "")))
        tem = bool(re.search(REGEX, t, re.I))
        if tem:
            with open(os.path.join(RAIZ, "originais", r["id"] + ".json"), "wb") as f:
                f.write(b)
        feitos[r["id"]] = tem
        if len(feitos) % 50 == 0:
            with open(CONFERIDOS, "w", encoding="utf-8") as f:
                json.dump(feitos, f)
            print(f"{len(feitos)}/{len(regs)} | com a expressão: {sum(feitos.values())}", flush=True)
        time.sleep(PAUSA)
    with open(CONFERIDOS, "w", encoding="utf-8") as f:
        json.dump(feitos, f)
    print(f"FIM {len(feitos)}/{len(regs)} | com a expressão: {sum(feitos.values())}", flush=True)


if __name__ == "__main__":
    main()
