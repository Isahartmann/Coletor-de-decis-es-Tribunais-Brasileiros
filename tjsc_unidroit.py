"""
TJSC — Princípios UNIDROIT: monta a pasta e a planilha no padrão comum (o mesmo de TJPR, TJES etc.).

As decisões são as da busca "unidroit" no inteiro teor, já registrada por coletor_tjsc.py em
..\\TJSC\\dados\\busca_contrato_internacional.json (campo "docs_unidroit"). Este programa baixa o
inteiro teor que ainda não estiver em ..\\TJSC\\originais, gera os PDFs pelo Chrome/Edge (conferidos
contra o texto do HTML) e monta ..\\TJSC\\Principios UNIDROIT\\Decisoes_TJSC_PRINCIPIOS_UNIDROIT.xlsx.

Uso (dentro da pasta "programa"):   python tjsc_unidroit.py
"""
import json
import os
import re
import time
from datetime import datetime

import coletor_tjpr as P
import coletor_tjsc as C
import html_para_pdf as HP
import tjsc_busca as T

RAIZ = C.RAIZ
CONJ = {"chave": "principios_unidroit", "termo": C.TERMO_UNIDROIT, "pasta": "Principios UNIDROIT",
        "planilha": "Decisoes_TJSC_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT"}


def main():
    reg = json.load(open(os.path.join(RAIZ, "dados", "busca_contrato_internacional.json"), encoding="utf-8"))
    ids_ci = {d["id"] for d in reg["docs"]}
    pasta = os.path.join(RAIZ, CONJ["pasta"])
    os.makedirs(os.path.join(pasta, "PDFs"), exist_ok=True)
    docs, indisponiveis = [], []
    iniciado = False
    for it in reg["docs_unidroit"]:
        arq = os.path.join(RAIZ, "originais", f"{it['id']}.html")
        if not os.path.exists(arq):
            if not iniciado:
                T.iniciar()
                iniciado = True
            b, _ = T.pedir(it["link_it"])
            with open(arq, "wb") as f:
                f.write(b)
            time.sleep(T.PAUSA)
        bruto = open(arq, "rb").read()
        if b"Conte\xfado Indispon" in bruto or b"Conte\xc3\xbado Indispon" in bruto:
            indisponiveis.append(it["id"])
        c = it["campos"]
        proc = (c.get("PROCESSO") or "").split("\n")
        docs.append({
            "id": it["id"], "tipo": "Acórdão" if it["tipo_base"].startswith("Acórdãos") else "Monocrática",
            "processo": re.sub(r"/TJSC$", "", proc[0].strip()), "orgao": (c.get("ÓRGÃO JULGADOR") or "").strip(),
            "relator": (c.get("RELATOR") or c.get("RELATORA") or "").strip(), "comarca": "",
            "data": C.data(c.get("DATA DO JULGAMENTO") or c.get("DATA DA DECISÃO")),
            "publicacao": C.data(c.get("DATA DA PUBLICAÇÃO")), "ementa": (c.get("EMENTA") or "").strip(),
            "integra": C.html_para_texto(bruto.decode("iso-8859-1", "replace")), "orig": arq,
        })
    ini, fim = datetime.strptime(C.DE, "%d/%m/%Y"), datetime.strptime(C.ATE, "%d/%m/%Y")
    fora = [d["processo"] for d in docs if not d["data"] or not ini <= d["data"] <= fim]
    docs = [d for d in docs if d["data"] and ini <= d["data"] <= fim]
    docs.sort(key=lambda d: (d["data"], d["processo"]))
    falhas = []
    for n, d in enumerate(docs, 1):
        d["n"] = n
        d["arquivo"] = f"{n:03d}_TJSC_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{d['processo']}.pdf"
        pdf = os.path.join(pasta, "PDFs", d["arquivo"])
        if not (os.path.exists(pdf) and HP.confere(d["integra"], pdf)[0]):
            HP.converter(d["orig"], pdf)
            if not HP.confere(d["integra"], pdf)[0]:
                falhas.append(d["arquivo"])
        P.analisar(d)
    metodologia = [
        ("Tribunal", "Tribunal de Justiça de Santa Catarina (TJSC)"),
        ("Fonte", "Pesquisa de Jurisprudência do TJSC (eproc) — https://eprocwebcon.tjsc.jus.br/consulta1g/"),
        ("Conceito", CONJ["rotulo"]),
        ("Termo pesquisado", f"{CONJ['termo']} — no inteiro teor; acórdãos e decisões monocráticas do TJ (sem Turmas Recursais)"),
        ("Total informado pelo site", str(reg.get("total_unidroit_site"))),
        ("Período", f"Data da decisão de {C.DE} a {C.ATE}" + (f". Fora do período: {', '.join(fora)}" if fora else "")),
        ("Data da busca", reg["coletado_em"] + " (coletor_tjsc.py)"),
        ("Data da organização", datetime.now().strftime("%d/%m/%Y %H:%M")),
        ("Inteiro teor", "Documento disponibilizado pelo TJSC (HTML, em TJSC\\originais), convertido em PDF pelo Chrome/Edge "
                         "e conferido contra o texto do HTML." + (f" Inteiro teor indisponível no site: {', '.join(indisponiveis)}." if indisponiveis else "")),
        ("Numeração", "Ordem cronológica da data da decisão (1 = mais antiga)."),
        ("Cores", "Verde = dado do TJSC. Azul = sugestão por regras de texto (conferir). Amarelo = para você."),
    ]
    destino = os.path.join(pasta, CONJ["planilha"])
    P.planilha(CONJ, docs, ids_ci, destino, metodologia=metodologia)
    print(f"{len(docs)} decisões (site: {reg.get('total_unidroit_site')}) | também em \"contrato internacional\": "
          f"{sum(d['id'] in ids_ci for d in docs)} | fora do período: {len(fora)}")
    if indisponiveis:
        print("ATENÇÃO: inteiro teor indisponível:", indisponiveis)
    if falhas:
        print("ATENÇÃO: PDFs com menos de 90% do texto do HTML:", falhas)


if __name__ == "__main__":
    main()
