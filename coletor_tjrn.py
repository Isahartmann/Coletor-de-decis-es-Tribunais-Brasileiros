"""
TJRN — Banco de Jurisprudência (https://jurisprudencia.tjrn.jus.br).

O site recusa acesso por programa (HTTP 403), então a pesquisa foi feita no Chrome, dentro da própria página, e os registros
foram salvos sem alteração em ..\\TJRN\\dados\\tjrn_raw.json. Este programa só organiza esse arquivo:

  - sistemas PJe e SAJ, acórdãos e decisões monocráticas de 2º grau e das Turmas Recursais;
  - o site trata singular e plural como buscas diferentes: em "contrato internacional" entra a união das duas;
  - mantém só as decisões entre 01/01/2010 e 31/03/2026, pela data escrita no fecho da decisão (a da base pode ser a da migração);
  - inteiro teor: o site não tem o arquivo do tribunal (o botão de PDF apenas imprime o texto), por isso vale o HTML oficial;
  - só entram decisões em que o termo aparece no texto.

Uso (dentro da pasta "programa"):   python coletor_tjrn.py
"""
import html as H
import json
import os
import re
import sys
from datetime import datetime

from openpyxl.styles import Alignment, Font

import coletor_tjpr as P
import seguranca as SEG
from triagem_tjrn import TRIAGEM

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJRN"))
SITE = "https://jurisprudencia.tjrn.jus.br"
BRUTO = os.path.join(RAIZ, "dados", "tjrn_raw.json")
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
        "planilha": "Decisoes_TJRN_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"}
TOTAIS = ('inteiro teor, "contrato internacional": 26 (13 de 2º grau, 13 de 1º grau); inteiro teor, "contratos internacionais": 8 (5 de 2º grau, 3 de 1º grau); '
          'ementa, "contrato internacional": 1; ementa, "contratos internacionais": 0')
MESES = dict(zip("janeiro fevereiro março abril maio junho julho agosto setembro outubro novembro dezembro".split(), range(1, 13)))


def texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h or "")
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", t)).strip()


def data_fecho(t):
    achadas = re.findall(r"Natal(?:\s*/\s*RN)?\s*[,.]\s*(\d{1,2})[ºo]?\s+de\s+([a-zç]+)\s+de\s+(\d{4})", t, re.I)
    if achadas and achadas[-1][1].lower() in MESES:
        return datetime(int(achadas[-1][2]), MESES[achadas[-1][1].lower()], int(achadas[-1][0]))


def dt(s):
    return datetime.strptime(s[:10], "%Y-%m-%d") if s else None


def processo(n):
    if len(n) == 20:
        return f"{n[:7]}-{n[7:9]}.{n[9:13]}.{n[13]}.{n[14:16]}.{n[16:]}"
    return f"{n[:4]}.{n[4:10]}-{n[10:]}" if len(n) == 11 else n


def monta(r):
    s = r["_source"]
    t, em = texto(s.get("inteiro_teor")), texto(s.get("ementa"))
    base = dt(s.get("dt_assinatura_teor") or s.get("dt_assinatura_ementa"))
    data, fonte = data_fecho(t), "fecho da decisão"
    if not data:
        data, fonte = base, "base do site"
    return {"id": r["_id"], "chave": r["_id"], "processo": processo(s.get("numero_processo") or ""), "grau": str(s.get("grau")), "sistema": s.get("sistema"),
            "tipo": "Acórdão" if s.get("tipo_teor") == "Acórdão" else "Monocrática", "tipo_site": s.get("tipo_teor"), "classe": s.get("classe_judicial") or "",
            "orgao": s.get("orgao_julgador") or "", "relator": s.get("magistrado") or "", "comarca": "", "data": data, "data_base": base, "fonte_data": fonte,
            "publicacao": dt(s.get("dt_publicacao")), "ementa": (em or "(decisão sem ementa; ver inteiro teor)")[:3000], "integra": t + "\n" + em, "corpo": s.get("inteiro_teor") or "",
            "sigiloso": s.get("sigiloso")}


def aba(wb, titulo, lista):
    ws = wb.create_sheet(titulo)
    for j, c in enumerate(["Processo", "Tipo no site", "Órgão", "Data", "Ementa"], 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(sorted(lista, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
        for j, v in enumerate([d["processo"], d["tipo_site"], d["orgao"], d["data"].strftime("%d/%m/%Y") if d["data"] else "", d["ementa"]], 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDE", (28, 14, 34, 12, 90)):
        ws.column_dimensions[col].width = w


def main():
    bruto = json.load(open(BRUTO, encoding="utf-8"))
    coleta = datetime.fromisoformat(bruto["coletado_em"].replace("Z", "+00:00")).astimezone().strftime("%d/%m/%Y %H:%M")
    os.makedirs(os.path.join(RAIZ, "originais"), exist_ok=True)
    docs, fora, sem_termo, grau1, sigilosos = [], [], [], [], []
    for r in bruto["registros"]:
        with open(os.path.join(RAIZ, "originais", r["_id"] + ".json"), "w", encoding="utf-8") as f:
            json.dump(r, f, ensure_ascii=False)  # registro como veio do TJRN
        d = monta(r)
        if d["sigiloso"]:
            sigilosos.append(d)
        elif d["grau"] != "2":
            grau1.append(d)
        elif not (d["data"] and INI <= d["data"] <= FIM):
            fora.append(d)
        elif re.search(CONJ["regex"], d["integra"], re.I):
            docs.append(d)
        else:
            sem_termo.append(d)

    pasta = os.path.join(RAIZ, CONJ["pasta"], "PDFs")
    os.makedirs(pasta, exist_ok=True)
    for f in os.listdir(pasta):
        if "_TJRN_" in f:
            SEG.descartar(os.path.join(pasta, f))
    docs.sort(key=lambda d: (d["data"], d["processo"]))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        d["arquivo"] = f"{n:03d}_TJRN_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{re.sub(r'[^0-9A-Za-z.-]', '', d['processo'])}.html"
        with open(os.path.join(pasta, d["arquivo"]), "w", encoding="utf-8") as f:
            # texto do TJRN sem alteração; só o cabeçalho de codificação para exibir acentos
            f.write(f"<html><head><meta charset='utf-8'><title>{d['processo']}</title></head><body>{d['corpo']}</body></html>")
        P.analisar(d)

    metodologia = [
        ("Tribunal", "Tribunal de Justiça do Rio Grande do Norte (TJRN)"),
        ("Fonte", f"Banco de Jurisprudência ({SITE}). O site recusa acesso por programa, então a pesquisa foi feita no navegador, dentro da própria página."),
        ("Termo pesquisado", f"{CONJ['termo']}, entre aspas, no inteiro teor e na ementa; sistemas PJe e SAJ. Sem aspas o site traz as palavras soltas (14.617 resultados)."),
        ("Totais informados pelo site", TOTAIS + f". Registros distintos: {len(bruto['registros'])}."),
        ("Recorte", f"Acórdãos e decisões monocráticas de 2º grau e das Turmas Recursais. As {len(grau1)} decisões de 1º grau (sentenças e decisões de juízes) estão na aba \"1º grau (fora do recorte)\"."),
        ("Período", "Mantidas só as decisões entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\". Vale a data escrita no fecho da decisão, "
                    "porque a data da base pode ser a da migração de sistema (ex.: 06/05/2021 para decisões de 2017). Sem data no fecho: a data de assinatura da base."),
        ("Termo no texto", f"Só entram decisões em que o termo aparece no texto; sem o termo: {len(sem_termo)}."),
        ("Segredo de justiça", f"Registros marcados como sigilosos na base: {len(sigilosos)}."),
        ("Inteiro teor", "O site não oferece o arquivo original do tribunal: o botão de PDF apenas abre a impressão do texto. Foi guardado o HTML oficial entregue pelo site, "
                         "com só o cabeçalho de codificação para exibir os acentos. O registro completo de cada decisão está em TJRN\\originais."),
        ("Data da coleta", coleta),
        ("Numeração", "Ordem cronológica (1 = mais antiga)."),
    ]

    def abas(wb):
        ws = wb.create_sheet("Triagem", 1)
        for j, c in enumerate(["Nº", "Processo", "Tipo", "Data", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
        for i, d in enumerate(docs, 2):
            cl, ob = TRIAGEM.get(d["chave"], ("", ""))
            for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        for col, w in zip("ABCDEFG", (6, 28, 12, 11, 34, 60, 14)):
            ws.column_dimensions[col].width = w
        aba(wb, "Fora do período", fora)
        aba(wb, "1º grau (fora do recorte)", grau1)

    P.planilha(CONJ, docs, set(), os.path.join(RAIZ, CONJ["pasta"], CONJ["planilha"]), metodologia=metodologia, extra_abas=abas)

    uni = os.path.join(RAIZ, "Principios UNIDROIT")
    os.makedirs(uni, exist_ok=True)
    linhas = ["TJRN - busca por unidroit", f"Data da busca: {coleta}", f"Fonte: {SITE}",
              "Pesquisa no inteiro teor e na ementa; sistemas PJe e SAJ; 1º e 2º graus; monocráticas, colegiadas e sentenças.", "Resultado informado pelo site: 0",
              "Conferência: \"UNIDROIT\", unidroit*, \"principios unidroit\" e \"princípios unidroit\" = 0 resultados."]
    with open(os.path.join(uni, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)

    print(f"na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, {sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) "
          f"| fora {len(fora)} | 1º grau {len(grau1)} | sem o termo {len(sem_termo)} | sigilosos {len(sigilosos)}")
    for d in docs + fora:
        print(d.get("n", "fora"), d["processo"], d["tipo_site"], d["data"].strftime("%d/%m/%Y"), d["fonte_data"], "| base", d["data_base"].strftime("%d/%m/%Y"), "|", TRIAGEM.get(d["chave"], ("-",))[0][:22])


if __name__ == "__main__":
    main()
