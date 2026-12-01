"""
TRF1 — "contrato internacional" e UNIDROIT.

  - fonte da busca: bases oficiais de jurisprudência do TRF1 para download (página "Bases de Jurisprudência para
    download", arquivos de 05/11/2026), baixadas sem alteração por baixar_bases_trf1.py. Todos os registros foram lidos
    (ler_rar_volumes.py + filtrar_base_trf1.py) e guardados os que têm "contrato(s) internacional(is)" ou "unidroit":
    ..\\TRFs\\TRF1\\dados\\trf1_*_filtrado.xml (registros como vieram da base);
  - a base de monocráticas traz o texto integral da decisão; a base de acórdãos traz ementa e dispositivo
    (não o voto), então nos acórdãos a busca alcança a ementa;
  - arquivo oficial de cada decisão: processos físicos -> documento Word do próprio TRF1 (arquivo.trf1.jus.br, "Inteiro
    Teor de Acórdãos, Decisões e Despachos"); processos no PJe -> PDF da Consulta Pública do PJe 2º grau. Os dois foram
    baixados no navegador (o site recusa acesso por programa) e estão sem alteração em TRF1\\originais_doc e
    TRF1\\originais_pje; aqui só são copiados com o nome numerado.

Uso (dentro da pasta "programa"):   python coletor_trf1.py
"""
import os
import re
import shutil
import sys
from datetime import datetime

from openpyxl.styles import Alignment, Font

import coletor_tjpr as P
import seguranca as SEG
from triagem_trf1 import TRIAGEM

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TRFs", "TRF1"))
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31, 23, 59, 59)
CONJ = {"chave": "contrato_internacional", "termo": '"contrato internacional" e "contratos internacionais"', "pasta": "Contrato internacional",
        "planilha": "Decisoes_TRF1_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"", "regex": r"contratos?\s+internaciona"}
BASES = {"trf1_acordaos_filtrado.xml": "TRF1A05112026 (acórdãos)", "trf1_mono_filtrado.xml": "TRF1DECMONO05112026 (decisões monocráticas)",
         "trf1_acordaos_jef_filtrado.xml": "TRF1AJEF05112026 (acórdãos JEF)", "trf1_mono_jef_filtrado.xml": "TRF1DECMONOJEF05112026 (monocráticas JEF)"}
LIDOS = {"TRF1A05112026 (acórdãos)": 1010430, "TRF1DECMONO05112026 (decisões monocráticas)": 392629,
         "TRF1AJEF05112026 (acórdãos JEF)": 92494, "TRF1DECMONOJEF05112026 (monocráticas JEF)": 18}

# arquivo oficial de cada decisão do período (pasta, nome) e, quando a base não traz a data, a data do fecho do documento
OFICIAL = {
    "0048978-84.2003.4.01.3800": [("originais_doc", "00489788420034013800_3.doc", "Ementa"), ("originais_doc", "00489788420034013800_2.doc", "RelatorioVoto")],
    "0016864-26.2006.4.01.3400": [("originais_doc", "00168642620064013400_8.doc", "")],
    "0001898-94.2007.4.01.3700": [("originais_doc", "00018989420074013700_8.doc", "")],
    "0006387-59.2006.4.01.3200": [("originais_pje", "PJE_00063875920064013200_20241206.pdf", "")],
}
DATA_FECHO = {"0016864-26.2006.4.01.3400": datetime(2015, 11, 10)}  # "Brasília, 10 de novembro de 2015" (a base não traz a data)


def ler(nome):
    t = open(os.path.join(RAIZ, "dados", nome), "rb").read().decode("latin-1")
    for r in t.split("</INCLUIR>")[:-1]:
        yield {k: v.strip() for k, v in re.findall(r"<([A-Z]+)>(.*?)</\1>", r, re.S)}


def dt(s, fmt):
    try:
        return datetime.strptime(s, fmt)
    except (TypeError, ValueError):
        return None


def monta(x, base):
    limpo = lambda s: re.sub(r"\s+", " ", (s or "").replace("&amp;amp;", "&").replace("&amp;", "&")).strip()
    em, dec = limpo(x.get("EMEN")), limpo(x.get("DECI"))
    proc = x["PRFO"]
    data, fonte = dt(x.get("DTDE"), "%d/%m/%Y"), "data da decisão (base)"
    if not data and proc in DATA_FECHO:
        data, fonte = DATA_FECHO[proc], "fecho do documento oficial (a base não traz a data)"
    acord = x.get("TIPO") == "ACORDAO"
    return {"id": proc, "chave": proc, "processo": proc, "tipo": "Acórdão" if acord else "Monocrática", "tipo_site": x.get("TIPO", ""),
            "classe": x.get("CLAS", ""), "orgao": x.get("ORGA") or ("Decisão do relator" if acord is False else ""),
            "relator": x.get("REL", ""), "comarca": "UF de origem: " + x.get("UF", ""), "data": data, "fonte_data": fonte,
            "publicacao": dt(x.get("DTPP"), "%Y%m%d"), "fonte_pub": x.get("FONT", ""), "base": base,
            "ementa": (em or dec)[:3000], "integra": dec + "\n" + em, "indexacao": limpo(x.get("INDE"))}


def aba(wb, titulo, lista, extra=None):
    ws = wb.create_sheet(titulo)
    cab = ["Processo", "Tipo", "Classe", "Data", "Onde está o termo", "Ementa / texto"]
    for j, c in enumerate(cab, 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(sorted(lista, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
        onde = "texto da decisão / ementa" if re.search(CONJ["regex"], d["integra"], re.I) else "só na indexação da base (campo INDE)"
        for j, v in enumerate([d["processo"], d["tipo"], d["classe"], d["data"].strftime("%d/%m/%Y") if d["data"] else "", onde, d["ementa"]], 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDEF", (28, 14, 28, 12, 26, 90)):
        ws.column_dimensions[col].width = w


def main():
    docs, fora, unidroit = [], [], []
    for nome, base in BASES.items():
        for x in ler(nome):
            d = monta(x, base)
            if re.search(r"(?i)unidroit", d["integra"] + d["indexacao"]):
                unidroit.append(d)
            if not re.search(CONJ["regex"], d["integra"] + " " + d["indexacao"], re.I):
                continue
            if d["data"] and INI <= d["data"] <= FIM and re.search(CONJ["regex"], d["integra"], re.I):
                docs.append(d)
            else:
                fora.append(d)

    pasta = os.path.join(RAIZ, CONJ["pasta"], "PDFs")
    os.makedirs(pasta, exist_ok=True)
    for f in os.listdir(pasta):
        if "_TRF1_" in f:
            SEG.descartar(os.path.join(pasta, f))
    pje = {re.match(r"PJE_(\d{20})_", f).group(1): f for f in os.listdir(os.path.join(RAIZ, "originais_pje"))}
    docs.sort(key=lambda d: (d["data"], d["processo"]))
    for n, d in enumerate(docs, 1):
        d["n"] = n
        num = re.sub(r"\D", "", d["processo"])
        fontes = OFICIAL.get(d["processo"]) or [("originais_pje", pje[num], "")]
        d["arquivos"] = []
        for sub, orig, suf in fontes:
            ext = os.path.splitext(orig)[1]
            alvo = f"{n:03d}_TRF1_{'Acordao' if d['tipo'] == 'Acórdão' else 'Monocratica'}_{d['processo']}{'_' + suf if suf else ''}{ext}"
            shutil.copy2(os.path.join(RAIZ, sub, orig), os.path.join(pasta, alvo))  # cópia sem alteração
            d["arquivos"].append(alvo)
        d["arquivo"] = d["arquivos"][0]
        P.analisar(d)

    metodologia = [
        ("Tribunal", "Tribunal Regional Federal da 1ª Região (TRF1)"),
        ("Fonte da busca", "Bases oficiais de jurisprudência do TRF1 para download (www.trf1.jus.br > Jurisprudência > Bases de Jurisprudência para "
                           "download), versão de 05/11/2026: acórdãos (TRF1A), decisões monocráticas (TRF1DECMONO), acórdãos e monocráticas dos "
                           "Juizados Especiais Federais (TRF1AJEF, TRF1DECMONOJEF). Arquivos guardados sem alteração em TRF1\\bases_oficiais."),
        ("Termo pesquisado", "Todos os registros das bases foram lidos por programa e mantidos os que têm \"contrato internacional\", "
                             "\"contratos internacionais\" ou \"unidroit\" (maiúsculas e minúsculas indiferentes)."),
        ("Registros lidos", "; ".join(f"{k}: {v:,}".replace(",", ".") for k, v in LIDOS.items())),
        ("Limite da base de acórdãos", "A base de acórdãos traz ementa, dispositivo e indexação, mas não o voto. Nos acórdãos, portanto, a busca "
                                       "alcança a ementa. A base de monocráticas traz o texto integral."),
        ("Conferência", "A Jurisprudência Unificada da Justiça Federal (CJF) devolveu para o TRF1 os mesmos 16 registros (4 acórdãos e 12 monocráticas)."),
        ("Recorte", "2º grau (TRF1) e Turmas Recursais dos JEFs. Nas bases dos JEFs não houve nenhum registro com o termo."),
        ("Período", "Mantidas só as decisões entre 01/01/2010 e 31/03/2026 (data da decisão). Uma monocrática sem data na base "
                    "(0016864-26.2006.4.01.3400) foi datada pelo fecho do documento oficial: 10/11/2015."),
        ("Termo no texto", "Só entram decisões em que o termo aparece no texto ou na ementa. Registros em que o termo está só na indexação "
                           "feita pelo tribunal ficam na aba \"Fora do período\" com essa indicação."),
        ("Arquivo oficial", "Processos físicos: documento Word do próprio TRF1 (arquivo.trf1.jus.br, Inteiro Teor de Acórdãos, Decisões e "
                            "Despachos); no acórdão de 2013, o tribunal publica a ementa e o relatório/voto em arquivos separados (os dois foram "
                            "guardados). Processos no PJe: PDF da Consulta Pública do PJe 2º grau. Nenhum arquivo foi gerado a partir de texto."),
        ("Monocráticas da Vice-Presidência", "Duas monocráticas (0016864-26.2006 e 0001898-94.2007) são decisões de admissibilidade de recurso especial."),
        ("Data da coleta", "15/11/2026"),
        ("Numeração", "Ordem cronológica (1 = mais antiga)."),
    ]

    def abas(wb):
        ws0 = wb["Decisões"]
        for i, d in enumerate(docs, 2):
            c = ws0.cell(row=i, column=2)
            c.hyperlink = "PDFs/" + d["arquivo"]
            c.font = Font(name="Arial", size=9, color="0563C1", underline="single")
            if len(d["arquivos"]) > 1:
                c.value = " + ".join(d["arquivos"])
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

    P.planilha(CONJ, docs, set(), os.path.join(RAIZ, CONJ["pasta"], CONJ["planilha"]), metodologia=metodologia, extra_abas=abas)

    uni = os.path.join(RAIZ, "Principios UNIDROIT")
    os.makedirs(uni, exist_ok=True)
    linhas = ["TRF1 - busca por unidroit", "Data da busca: 15/11/2026",
              "Fonte: bases oficiais de jurisprudência do TRF1 para download (versão de 05/11/2026), lidas por inteiro.",
              "Registros lidos: " + "; ".join(f"{k}: {v}" for k, v in LIDOS.items()),
              f"Registros com \"unidroit\": {len(unidroit)}.",
              "A base de acórdãos traz ementa, dispositivo e indexação (não o voto); a de monocráticas traz o texto integral.",
              "Conferência: a Jurisprudência Unificada da Justiça Federal (CJF) também devolveu 0 para unidroit."]
    with open(os.path.join(uni, "BUSCA_SEM_RESULTADOS.txt"), "w", encoding="utf-8-sig", newline="") as f:
        f.write(os.linesep.join(linhas) + os.linesep)

    print(f"na planilha {len(docs)} ({sum(d['tipo'] == 'Acórdão' for d in docs)} acórdãos, {sum(d['tipo'] != 'Acórdão' for d in docs)} monocráticas) "
          f"| fora {len(fora)} | unidroit {len(unidroit)}")
    for d in docs + fora:
        print(d.get("n", "fora"), d["processo"], d["tipo"], d["data"].strftime("%d/%m/%Y") if d["data"] else "-", "|", " + ".join(d.get("arquivos", [])),
              "|", TRIAGEM.get(d["chave"], ("-",))[0][:20])


if __name__ == "__main__":
    main()
