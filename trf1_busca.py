"""
TRF1: lista os processos classificados nos assuntos da TPU/CNJ escolhidos (API Pública do DataJud) e procura as decisões
de cada processo na Jurisprudência Unificada do CJF. Grava em ..\\TRF1\\dados\\lista_<conjunto>.json, no formato lido por coletor_trf1.py.

O DataJud informa o assunto, mas não traz o texto das decisões; o CJF traz o texto, mas não permite filtrar por código da TPU.
Respostas brutas ficam em ..\\TRF1\\originais (já baixadas não são refeitas).
Uso (dentro da pasta "programa"):   python trf1_busca.py
"""
import html as H
import http.client
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TRF1"))
WIKI = "https://datajud-wiki.cnj.jus.br/api-publica/acesso/"
DATAJUD = "https://api-publica.datajud.cnj.jus.br/api_publica_trf1/_search"
CJF = "https://jurisprudencia.cjf.jus.br/api/jurisprudencia/pesquisar"
CJF_DOC = "https://jurisprudencia.cjf.jus.br/api/jurisprudencia/documento"
HEADERS = {"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
CJF_HEADERS = {**HEADERS, "Content-Type": "application/json", "Accept": "application/json",
               "Origin": "https://jurisprudencia.cjf.jus.br", "Referer": "https://jurisprudencia.cjf.jus.br/?tribunal=trf1"}
BUSCAS = {"direito_ambiental": (10110, "Direito Ambiental"), "mudancas_climaticas": (15008, "Mudanças Climáticas"),
          "florestas_publicas": (10119, "Gestão de Florestas Públicas")}
PAUSA = 1.5


def pedir(url, corpo, headers):
    for i in range(6):
        try:
            req = urllib.request.Request(url, data=json.dumps(corpo).encode() if corpo is not None else None, headers=headers)
            with urllib.request.urlopen(req, timeout=120) as r:
                return json.loads(r.read().decode("utf-8", "replace"))
        except (OSError, http.client.HTTPException, json.JSONDecodeError) as e:
            print(f"   (falha de conexão: {e}; tentando de novo)", flush=True)
            time.sleep(30 * (i + 1))
    raise RuntimeError("sem resposta de " + url)


def chave_publica():
    # o CNJ troca a chave pública de tempos em tempos: lê sempre a vigente na wiki
    with urllib.request.urlopen(urllib.request.Request(WIKI, headers=HEADERS), timeout=60) as r:
        pag = H.unescape(re.sub(r"<[^>]+>", " ", r.read().decode("utf-8", "replace")))
    return re.search(r"Authorization:\s*APIKey\s+([A-Za-z0-9+/=]{20,})", pag).group(1)


def achatar(x):
    # alguns registros do DataJud trazem os assuntos em listas dentro de listas
    if isinstance(x, list):
        return [a for i in x for a in achatar(i)]
    return [x] if isinstance(x, dict) else []


def processos(codigo, headers):
    consulta = {"size": 500, "track_total_hits": True, "query": {"match": {"assuntos.codigo": codigo}}, "sort": [{"@timestamp": "asc"}, {"id.keyword": "asc"}]}
    docs, total = [], None
    while True:
        r = pedir(DATAJUD, consulta, headers)
        total = r["hits"]["total"]["value"]
        hits = r["hits"]["hits"]
        if not hits:
            break
        docs += [h["_source"] for h in hits]
        consulta["search_after"] = hits[-1]["sort"]
        time.sleep(PAUSA)
    if len(docs) != total:
        print(f"   ATENÇÃO: {codigo}: o DataJud informa {total}, foram lidos {len(docs)}")
    return total, docs


def so_digitos(s):
    return re.sub(r"\D", "", s or "")


def formatar(n):
    return f"{n[:7]}-{n[7:9]}.{n[9:13]}.{n[13]}.{n[14:16]}.{n[16:]}"


def completar(hits):
    # a pesquisa do CJF corta os textos longos; o texto inteiro vem do mesmo recurso usado pelo "ver mais" do site
    mudou = False
    for h in hits:
        s = h["_source"]
        for campo in ("EMENTA", "DECISAO", "INTEIRO_TEOR"):
            if s.get(campo + "_TRUNCADA"):
                texto = pedir(f"{CJF_DOC}/{urllib.parse.quote(h['_id'])}/campo/{campo.lower()}", None, CJF_HEADERS).get("texto")
                time.sleep(PAUSA)
                if texto and texto.strip():
                    s[campo], s[campo + "_TRUNCADA"], mudou = texto, False, True
    return mudou


def decisoes_cjf(numero):
    arq = os.path.join(RAIZ, "originais", f"cjf_{numero}.json")
    if os.path.exists(arq):
        hits = json.load(open(arq, encoding="utf-8"))
    else:
        hits, pagina = [], 1
        while True:
            corpo = {"query": "", "filters": {}, "sort": None, "page_size": 50, "current_page": pagina, "process_number": formatar(numero)}
            res = pedir(CJF, corpo, CJF_HEADERS)["results"]
            hits += res["hits"]
            time.sleep(PAUSA)
            if not res["hits"] or len(hits) >= res["total"]["value"]:
                break
            pagina += 1
    if completar(hits) or not os.path.exists(arq):
        with open(arq, "w", encoding="utf-8") as f:
            json.dump(hits, f, ensure_ascii=False)
    return hits


def br(iso):
    # o CJF grava a data à meia-noite de Brasília, em horário UTC
    if not iso:
        return ""
    return (datetime.strptime(iso[:19], "%Y-%m-%dT%H:%M:%S") - timedelta(hours=3)).strftime("%d/%m/%Y")


def limpa(s):
    return re.sub(r"\s+", " ", H.unescape(re.sub(r"<[^>]+>", " ", s or ""))).strip()


def registro(h, numero):
    s = h["_source"]
    return {"id": h["_id"], "processo": s.get("PROCESSO") or formatar(numero), "tipo": s.get("TIPO_DOCUMENTO") or "", "classe": s.get("CLASSE") or "",
            "relator": s.get("RELATOR") or "", "orgao": s.get("ORGAO_JULGADOR") or "", "data_julgamento": br(s.get("DATA_DECISAO")),
            "data_publicacao": br(s.get("DATA_PUBLICACAO_PESQ")), "fonte_publicacao": s.get("FONTE_PUBLICACAO") or "", "ementa": limpa(s.get("EMENTA")),
            "decisao": limpa(s.get("DECISAO")), "inteiro_teor": limpa(s.get("INTEIRO_TEOR")), "link": s.get("LINK_INTEIRO_TEOR") or "",
            "truncada": bool(s.get("DECISAO_TRUNCADA") or s.get("EMENTA_TRUNCADA") or s.get("INTEIRO_TEOR_TRUNCADA"))}


def main():
    for p in ("dados", "originais"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    headers = {**HEADERS, "Authorization": "APIKey " + chave_publica(), "Content-Type": "application/json"}
    for chave, (codigo, nome) in BUSCAS.items():
        coletado = datetime.now().strftime("%d/%m/%Y %H:%M")
        total, procs = processos(codigo, headers)
        with open(os.path.join(RAIZ, "dados", f"processos_{chave}.json"), "w", encoding="utf-8") as f:
            json.dump({"codigo": codigo, "assunto": nome, "total": total, "coletado_em": coletado, "docs": procs}, f, ensure_ascii=False)
        numeros = {}
        for p in procs:
            info = numeros.setdefault(p["numeroProcesso"], {"graus": set(), "assuntos": set(), "classes": set(), "sigilo": 0})
            info["graus"].add(p.get("grau") or "")
            info["classes"].add((p.get("classe") or {}).get("nome") or "")
            info["assuntos"].update(f"{a.get('codigo')} - {a.get('nome')}" for a in achatar(p.get("assuntos")))
            info["sigilo"] = max(info["sigilo"], p.get("nivelSigilo") or 0)
        print(f"{codigo} {nome}: {total} registros no DataJud, {len(numeros)} números de processo", flush=True)
        docs, sem_decisao, outros = {}, [], 0
        for i, (numero, info) in enumerate(sorted(numeros.items()), 1):
            achados = 0
            for h in decisoes_cjf(numero):
                s = h["_source"]
                if s.get("TRIBUNAL") != "TRF1" or numero not in (so_digitos(s.get("PROCESSO")), so_digitos(s.get("PROCESSO_CITACAO"))):
                    outros += 1
                    continue
                d = registro(h, numero)
                d.update(numero=numero, graus_datajud=sorted(info["graus"]), classes_datajud=sorted(info["classes"]), assuntos_tpu=sorted(info["assuntos"]))
                docs[d["id"]] = d
                achados += 1
            if not achados:
                sem_decisao.append({"numero": numero, "processo": formatar(numero), "graus_datajud": sorted(info["graus"]), "classes_datajud": sorted(info["classes"]),
                                    "assuntos_tpu": sorted(info["assuntos"]), "sigilo": info["sigilo"]})
            if i % 25 == 0:
                print(f"   {i}/{len(numeros)} processos | {len(docs)} decisões", flush=True)
        pesquisa = (f"API Pública do DataJud/CNJ (índice TRF1), assunto TPU {codigo} ({nome}), somente o código exato; "
                    "decisões localizadas pelo número do processo na Jurisprudência Unificada do CJF, base TRF1")
        with open(os.path.join(RAIZ, "dados", f"lista_{chave}.json"), "w", encoding="utf-8") as f:
            json.dump({"chave": chave, "codigo": codigo, "assunto": nome, "pesquisa": pesquisa, "registros_datajud": total, "processos": len(numeros), "coletado_em": coletado,
                       "docs": list(docs.values()), "sem_decisao": sem_decisao, "descartados_outro_tribunal_ou_numero": outros}, f, ensure_ascii=False, indent=0)
        print(f"{codigo} {nome}: {len(docs)} decisões | processos sem decisão no CJF: {len(sem_decisao)} | descartados: {outros}", flush=True)


if __name__ == "__main__":
    main()
