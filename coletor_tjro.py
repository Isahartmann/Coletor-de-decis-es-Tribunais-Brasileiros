"""
TJRO — JURIS (https://juris.tjro.jus.br).

A página tem proteção contra robôs, então a pesquisa foi feita no Chrome, dentro da própria página, e os registros foram salvos
sem alteração em ..\\TJRO\\dados\\tjro_raw.json. Este programa só organiza esse arquivo:

  - o site guarda cada peça em separado (ementa, relatório, voto, acórdão, decisão, sentença). A unidade aqui é a DECISÃO:
    o documento ACÓRDÃO, que já traz relatório, voto e ementa, ou a DECISÃO monocrática;
  - entram 2º grau e Turmas Recursais; as sentenças de 1º grau ficam em aba própria;
  - mantém só as decisões julgadas entre 01/01/2010 e 31/03/2026, pela data de julgamento escrita na decisão (a da base é posterior);
  - só entram decisões em que o termo aparece no texto.

Uso (dentro da pasta "programa"):   python coletor_tjro.py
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
from triagem_tjro import TRIAGEM

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJRO"))
SITE = "https://juris.tjro.jus.br"
BRUTO = os.path.join(RAIZ, "dados", "tjro_raw.json")
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
CONJUNTOS = [
    {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT", "planilha": "Decisoes_TJRO_PRINCIPIOS_UNIDROIT.xlsx",
     "rotulo": "Princípios UNIDROIT", "regex": r"unidroit"},
    {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TJRO_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"},
]
MESES = dict(zip("janeiro fevereiro março abril maio junho julho agosto setembro outubro novembro dezembro".split(), range(1, 13)))


def texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>|<img[^>]*>", " ", h or "")
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", t)).strip()


def data_br(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def data_julgamento(t, base):
    m = re.search(r"Data (?:do )?julgamento\s*:\s*(\d{2}/\d{2}/\d{4})", t, re.I)
    if m:
        return data_br(m.group(1)), "cabeçalho da decisão"
    achadas = re.findall(r"Porto Velho[^.,\n]{0,6},?\s*(\d{1,2})\s+de\s+([a-zç]+)\s+de\s+(\d{4})", t, re.I)
    if achadas and achadas[-1][1].lower() in MESES:
        return datetime(int(achadas[-1][2]), MESES[achadas[-1][1].lower()], int(achadas[-1][0])), "fecho da decisão"
    return base, "base do site"


def processo(n):
    return f"{n[:7]}-{n[7:9]}.{n[9:13]}.{n[13]}.{n[14:16]}.{n[16:]}" if len(n) == 20 else n


def monta(r, ementas):
    s = r["_source"]
    i = r["_id"].split("-")[0]
    t, base = texto(s.get("ds_modelo_documento")), data_br(s.get("dtjulgamento_str"))
    data, fonte = data_julgamento(t, base)
    ementa = ementas.get(i) or "(decisão sem ementa; ver inteiro teor)"
    return {"id": i, "chave": i, "processo": processo(s.get("nr_processo") or ""), "grau": s.get("grau_jurisdicao"), "tipo": "Acórdão" if s["tipo"] == "ACÓRDÃO" else "Monocrática", "tipo_site": s["tipo"],
            "classe": s.get("ds_classe_judicial") or "", "orgao": s.get("ds_orgao_julgador_colegiado") or s.get("ds_orgao_julgador") or "", "relator": s.get("nome_relator_acordao") or s.get("ds_nome") or "",
            "comarca": "", "data": data, "data_base": base, "fonte_data": fonte, "publicacao": None, "ementa": ementa[:3000], "integra": t, "corpo": s.get("ds_modelo_documento") or "", "sigilo": s.get("nivel_sigilo_processo")}


def aba(wb, titulo, lista):
    ws = wb.create_sheet(titulo)
    for j, c in enumerate(["Processo", "Tipo no site", "Órgão", "Data", "Trecho"], 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(sorted(lista, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
        for j, v in enumerate([d["processo"], d["tipo_site"], d["orgao"], d["data"].strftime("%d/%m/%Y") if d["data"] else "", d.get("trecho", "")], 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDE", (28, 14, 30, 12, 90)):
        ws.column_dimensions[col].width = w


def main():
    bruto = json.load(open(BRUTO, encoding="utf-8"))
    coleta = datetime.fromisoformat(bruto["coletado_em"].replace("Z", "+00:00")).astimezone().strftime("%d/%m/%Y %H:%M")
    os.makedirs(os.path.join(RAIZ, "originais"), exist_ok=True)
    for r in bruto["pecas"]:
        with open(os.path.join(RAIZ, "originais", r["_id"] + ".json"), "w", encoding="utf-8") as f:
            json.dump(r, f, ensure_ascii=False)  # registro como veio do TJRO
    ementas = {}
    for r in bruto["pecas"]:
        s = r["_source"]
        if s["tipo"] == "EMENTA" and s.get("id_documento_principal"):
            ementas[str(s["id_documento_principal"])] = texto(s.get("ds_modelo_documento"))
    pecas = [monta(r, ementas) for r in bruto["pecas"] if r["_source"]["tipo"] in ("ACÓRDÃO", "DECISÃO", "SENTENÇA")]
    ids = {c["chave"]: {d["id"] for d in pecas if re.search(c["regex"], d["integra"], re.I)} for c in CONJUNTOS}
    log = bruto["log"]

    for conj in CONJUNTOS:
        outro = next(c["chave"] for c in CONJUNTOS if c is not conj)
        docs, fora, grau1 = [], [], []
        for d in [dict(x) for x in pecas if x["id"] in ids[conj["chave"]]]:
            m = re.search(conj["regex"], d["integra"], re.I)
            d["trecho"] = re.sub(r"\s+", " ", d["integra"][max(0, m.start() - 300):m.end() + 300])
            if d["tipo_site"] == "SENTENÇA":
                grau1.append(d)
            elif not (d["data"] and INI <= d["data"] <= FIM):
                fora.append(d)
            else:
                docs.append(d)
        pasta = os.path.join(RAIZ, conj["pasta"], "PDFs")
        os.makedirs(pasta, exist_ok=True)
        for f in os.listdir(pasta):
            if "_TJRO_" in f:
                SEG.descartar(os.path.join(pasta, f))
        docs.sort(key=lambda d: (d["data"], d["processo"]))
        for n, d in enumerate(docs, 1):
            d["n"] = n
            d["arquivo"] = f"{n:03d}_TJRO_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{d['processo']}.html"
            with open(os.path.join(pasta, d["arquivo"]), "w", encoding="utf-8") as f:
                # texto do TJRO sem alteração; só o cabeçalho de codificação para exibir acentos
                f.write(f"<html><head><meta charset='utf-8'><title>{d['processo']}</title></head><body>{d['corpo']}</body></html>")
            P.analisar(d)
        tri = TRIAGEM[conj["chave"]]
        metodologia = [
            ("Tribunal", "Tribunal de Justiça de Rondônia (TJRO)"),
            ("Fonte", f"JURIS ({SITE}). A página tem proteção contra robôs, então a pesquisa foi feita no navegador, dentro da própria página."),
            ("Termo pesquisado", f"{conj['termo']}, em todos os tipos de documento e instâncias. Resultados informados pelo site, em peças: "
                                 + "; ".join(f"{k}: {v}" for k, v in log.items() if not k.startswith("proc_")) + "."),
            ("Unidade", "O site guarda cada peça em separado. Aqui a unidade é a decisão: o documento ACÓRDÃO, que já traz relatório, voto e ementa, ou a DECISÃO monocrática."),
            ("Recorte", f"2º grau e Turmas Recursais. As {len(grau1)} sentenças de 1º grau com o termo estão na aba \"1º grau (fora do recorte)\", sem arquivo na pasta."),
            ("Período", "Mantidas só as decisões julgadas entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\". Vale a data de julgamento escrita na decisão, "
                        "porque a data da base costuma ser posterior (ex.: 31/03/2021 para julgamento de 17/03/2021). Nas monocráticas, sem data no texto, vale a data da base."),
            ("Termo no texto", "Só entram decisões em que o termo aparece no texto do próprio documento."),
            ("Segredo de justiça", "Todos os registros têm nível de sigilo 0."),
            ("Inteiro teor", "Foi guardado o HTML oficial entregue pelo site, com só o cabeçalho de codificação para exibir os acentos. O botão \"Exportar como PDF\" do site não foi usado, para guardar o texto como veio. "
                             "O registro completo de cada peça está em TJRO\\originais."),
            ("Data da coleta", coleta),
            ("Numeração", "Ordem cronológica (1 = mais antiga)."),
        ]

        def abas(wb, docs=docs, fora=fora, grau1=grau1, tri=tri):
            ws = wb.create_sheet("Triagem", 1)
            for j, c in enumerate(["Nº", "Processo", "Tipo", "Data", "Classificação (triagem)", "Observação (triagem)", "Sua conferência"], 1):
                ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(docs, 2):
                cl, ob = tri.get(d["chave"], ("", ""))
                for j, v in enumerate([d["n"], d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y"), cl, ob, ""], 1):
                    c = ws.cell(row=i, column=j, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
            for col, w in zip("ABCDEFG", (6, 28, 12, 11, 34, 60, 14)):
                ws.column_dimensions[col].width = w
            aba(wb, "Fora do período", fora)
            aba(wb, "1º grau (fora do recorte)", grau1)

        P.planilha(conj, docs, ids[outro], os.path.join(RAIZ, conj["pasta"], conj["planilha"]), metodologia=metodologia, extra_abas=abas)
        print(conj["rotulo"], f"na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, {sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) | fora {len(fora)} | 1º grau {len(grau1)}")
        for d in docs + fora + grau1:
            print("  ", d.get("n", "-"), d["processo"], d["tipo_site"], d["data"].strftime("%d/%m/%Y"), d["fonte_data"], "| base", d["data_base"].strftime("%d/%m/%Y"), "|", d["sigilo"], "|", tri.get(d["chave"], ("-",))[0][:30])


if __name__ == "__main__":
    main()
