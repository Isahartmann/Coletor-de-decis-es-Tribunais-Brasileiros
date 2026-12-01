"""
Coletor de jurisprudência do TJRS.

Repete a busca feita no site https://www.tjrs.jus.br/buscas/jurisprudencia/
(Pesquisa de Jurisprudência > Inteiro teor), salva os dados de cada decisão
e baixa o inteiro teor original (.doc) fornecido pelo tribunal.

Uso (no terminal, dentro da pasta "programa"):
    python coletor_tjrs.py unidroit
    python coletor_tjrs.py "contrato internacional"   (quando o descritor estiver definido)

Os arquivos vão para ..\\TJRS\\
"""
import json
import os
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime

sys.stdout.reconfigure(encoding="utf-8")

AJAX = "https://www.tjrs.jus.br/buscas/jurisprudencia/ajax.php"
DOC_URL = ("https://www.tjrs.jus.br/novo/wp-content/themes/tjrs/tjrs-apps/inteiro-teor/index.php"
           "?numero_processo={numero}&ano={ano}&codigo={codigo}")
HEADERS = {"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}
PAUSA = 1.5  # segundos entre acessos, para não sobrecarregar o site do tribunal

# Parâmetros da busca, iguais aos do protocolo preenchido pela pesquisa
DATA_DE = "01/01/2010"
DATA_ATE = "31/03/2026"

RAIZ = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "TJRS"))


def pedir(url, data=None, tentativas=4):
    for i in range(tentativas):
        try:
            req = urllib.request.Request(url, data=data, headers=HEADERS)
            with urllib.request.urlopen(req, timeout=180) as r:
                return r.read(), r.headers
        except Exception as e:  # rede instável: espera e tenta de novo
            if i == tentativas - 1:
                raise
            print(f"   (falha de conexão: {e}; tentando de novo)")
            time.sleep(10 * (i + 1))


def buscar_pagina(termo, pagina):
    campo = "documento_text_aspas" if '"' in termo else "documento_text"
    parametros = [
        ("aba", "jurisprudencia"), ("realizando_pesquisa", "1"), ("pagina_atual", str(pagina)),
        ("q_palavra_chave", termo), ("conteudo_busca", campo),
        ("filtroacordao", "acordao"), ("filtroMonocratica", "monocratica"),
        ("data_julgamento_de", DATA_DE), ("data_julgamento_ate", DATA_ATE),
        ("facet", "on"), ("wt", "json"), ("ordem", "desc"), ("start", "0"),
    ]
    corpo = urllib.parse.urlencode({
        "action": "consultas_solr_ajax", "metodo": "buscar_resultados",
        "parametros": urllib.parse.urlencode(parametros),
    }).encode()
    bruto, _ = pedir(AJAX, corpo)
    return json.loads(bruto.decode("utf-8", "replace"))


def slug(termo):
    return "".join(c if c.isalnum() else "_" for c in termo.lower()).strip("_")


def coletar(termo):
    pasta_dados = os.path.join(RAIZ, "dados")
    pasta_orig = os.path.join(RAIZ, "originais")
    os.makedirs(pasta_dados, exist_ok=True)
    os.makedirs(pasta_orig, exist_ok=True)

    print(f'Buscando "{termo}" no inteiro teor, julgamento de {DATA_DE} a {DATA_ATE}...')
    primeira = buscar_pagina(termo, 1)
    total = primeira["response"]["numFound"]
    paginas = (total + 9) // 10
    print(f"O site informa {total} decisões ({paginas} páginas).")

    docs = list(primeira["response"]["docs"])
    for p in range(2, paginas + 1):
        time.sleep(PAUSA)
        docs += buscar_pagina(termo, p)["response"]["docs"]
        print(f"   página {p}/{paginas} — {len(docs)} decisões")

    # remove duplicatas (o site às vezes repete a mesma decisão)
    unicos = {}
    for d in docs:
        unicos.setdefault(str(d["cod_ementa"]), d)
    docs = list(unicos.values())
    print(f"{len(docs)} decisões únicas.")

    registro = {
        "tribunal": "TJRS",
        "termo": termo,
        "campo": "inteiro teor",
        "tipos": ["acórdão", "decisão monocrática"],
        "data_julgamento_de": DATA_DE,
        "data_julgamento_ate": DATA_ATE,
        "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "total_informado_pelo_site": total,
        "total_unico": len(docs),
        "docs": docs,
    }
    arq = os.path.join(pasta_dados, f"busca_{slug(termo)}.json")
    with open(arq, "w", encoding="utf-8") as f:
        json.dump(registro, f, ensure_ascii=False, indent=1)
    print(f"Dados salvos em {arq}")

    # inteiro teor original (.doc). Processos do eproc só têm HTML: usamos o texto da busca.
    for i, d in enumerate(docs, 1):
        cod = d.get("cod_documento") or 0
        destino_doc = os.path.join(pasta_orig, f"{d['cod_ementa']}.doc")
        destino_txt = os.path.join(pasta_orig, f"{d['cod_ementa']}.txt")
        if not os.path.exists(destino_txt):
            with open(destino_txt, "w", encoding="utf-8") as f:
                f.write(d.get("documento_text") or "")
        if os.path.exists(destino_doc) or not cod:
            continue
        url = DOC_URL.format(numero=d["numero_processo"], ano=d.get("ano_criacao", ""), codigo=cod)
        try:
            conteudo, cab = pedir(url)
            if conteudo[:4] == b"\xd0\xcf\x11\xe0" or "msword" in (cab.get("Content-Type") or ""):
                with open(destino_doc, "wb") as f:
                    f.write(conteudo)
            else:
                print(f"   {d['numero_processo']}: o site não devolveu .doc; será usado o texto")
        except Exception as e:
            print(f"   {d['numero_processo']}: erro ao baixar .doc ({e}); será usado o texto")
        if i % 20 == 0:
            print(f"   inteiro teor: {i}/{len(docs)}")
        time.sleep(PAUSA)
    print("Coleta concluída.")


if __name__ == "__main__":
    coletar(sys.argv[1] if len(sys.argv) > 1 else "unidroit")
