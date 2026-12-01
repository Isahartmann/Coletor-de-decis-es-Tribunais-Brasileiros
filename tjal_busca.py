"""
TJAL (e-SAJ — Consulta Completa de Jurisprudência do 2º grau): faz a pesquisa e grava a lista de resultados em
..\\TJAL\\dados\\lista_<conjunto>.json, no formato lido por coletor_tjal.py.

Pesquisa livre, sem sinônimos, 2º grau e Turmas Recursais, acórdãos e decisões monocráticas.
Uso (dentro da pasta "programa"):   python tjal_busca.py
"""
import html as H
import http.cookiejar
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
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJAL"))
BASE = "https://www2.tjal.jus.br/cjsg/"
HEADERS = {"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
BUSCAS = {"contrato_internacional": '"contrato internacional"', "principios_unidroit": "unidroit"}
PESQUISA = "Pesquisa livre (inteiro teor), sem sinônimos; origem 2º grau e Turmas Recursais; Acórdãos e Decisões Monocráticas; sem filtro de data"
PROC = r"\d{7}-\d{2}\.\d{4}\.8\.02\.\d{4}"


def limpa(s):
    return re.sub(r"\s+", " ", H.unescape(re.sub(r"<[^>]+>", " ", s)).replace("\xa0", " ")).strip()


def rotulo(bloco, nome):
    m = re.search(nome + r"\s*:?\s*</strong>(.*?)</(?:td|tr)>", bloco, re.S | re.I)
    return limpa(m.group(1)) if m else ""


def registros(pagina, container, tipo):
    i = pagina.find(container)
    trecho = pagina[i:] if i >= 0 else pagina
    docs = []
    for b in re.split(r'(?=<tr class="fundocinza1">)', trecho)[1:]:
        cd = re.search(r'cdAcordao="(\d+)"\s+cdForo="(\d+)"', b)
        proc = re.search(PROC, b)
        if not cd or not proc:
            continue
        sem = re.search(r'id="textAreaDados_\d+"[^>]*>(.*?)</div>', b, re.S)
        texto = limpa(sem.group(1)) if sem else ""
        d = {"cdAcordao": cd.group(1), "cdForo": cd.group(2), "processo": proc.group(0), "container": container, "classe": rotulo(b, "Classe/Assunto"),
             "relator": rotulo(b, r"Relator\(a\)"), "comarca": rotulo(b, "Comarca"), "orgao": rotulo(b, "Órgão julgador"),
             "data_julgamento": rotulo(b, "Data do julgamento"), "data_publicacao": rotulo(b, "Data de publicação"), "ementa": texto, "tipo": tipo}
        if not d["data_julgamento"]:  # monocráticas trazem os dados na citação, dentro do texto
            m = re.search(r"Relator\s*\(a\)\s*:\s*([^;]+);\s*Comarca\s*:\s*([^;]+);.*?Data do julgamento\s*:\s*(\d{2}/\d{2}/\d{4})", texto + " " + limpa(b), re.I)
            if m:
                d.update(relator=m.group(1).strip(), comarca=m.group(2).strip(), data_julgamento=m.group(3))
        docs.append(d)
    return docs


def buscar(termo):
    op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
    op.open(urllib.request.Request(BASE + "consultaCompleta.do", headers=HEADERS), timeout=90).read()
    campos = [("dados.buscaInteiroTeor", termo), ("dados.pesquisarComSinonimos", "N"), ("dados.buscaEmenta", ""), ("dados.nuProcOrigem", ""),
              ("dados.dtJulgamentoInicio", ""), ("dados.dtJulgamentoFim", ""), ("dados.dtPublicacaoInicio", ""), ("dados.dtPublicacaoFim", ""),
              ("dados.ordenarPor", "dtPublicacao"), ("contadoragente", "0"), ("contadorMaioragente", "0"), ("tipoDecisaoSelecionados", "A"),
              ("tipoDecisaoSelecionados", "D"), ("dados.origensSelecionadas", "T"), ("dados.origensSelecionadas", "R")]
    req = urllib.request.Request(BASE + "resultadoCompleta.do", data=urllib.parse.urlencode(campos).encode(), headers=HEADERS)
    pag = op.open(req, timeout=180).read().decode("utf-8", "replace")
    totais = dict(re.findall(r"(Acórdãos|Decisões Monocráticas)\s*\((\d+)\)", pag))
    docs = []
    for sigla, nome, tipo in (("A", "Acórdãos", "Acórdão"), ("D", "Decisões Monocráticas", "Monocrática")):
        total, p, achados = int(totais.get(nome, 0)), 1, {}
        while len(achados) < total:
            html = op.open(urllib.request.Request(f"{BASE}trocaDePagina.do?tipoDeDecisao={sigla}&pagina={p}", headers=HEADERS), timeout=120).read().decode("utf-8", "replace")
            novos = registros(html, "divDadosResultado-" + sigla, tipo)
            if not novos:
                break
            achados.update((d["cdAcordao"], d) for d in novos)
            p += 1
            time.sleep(1.5)
        if len(achados) != total:
            print(f"   ATENÇÃO: {nome}: o site informa {total}, foram lidos {len(achados)}")
        docs += achados.values()
    return totais, docs


def main():
    os.makedirs(os.path.join(RAIZ, "dados"), exist_ok=True)
    for chave, termo in BUSCAS.items():
        totais, docs = buscar(termo)
        with open(os.path.join(RAIZ, "dados", f"lista_{chave}.json"), "w", encoding="utf-8") as f:
            json.dump({"termo": termo, "pesquisa": PESQUISA, "totais": " ".join(f"{k}({v})" for k, v in totais.items()),
                       "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "docs": docs}, f, ensure_ascii=False, indent=0)
        print(termo, totais, "lidos:", len(docs))


if __name__ == "__main__":
    main()
