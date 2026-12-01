"""
Coleta e organiza decisões do TJSC (eproc — Pesquisa de Jurisprudência).

  - repete a busca no inteiro teor (acórdãos e decisões monocráticas do TJ),
    no período de data da decisão informado;
  - baixa o inteiro teor de cada decisão e gera o PDF (Chrome/Edge, conferido contra o HTML);
  - numera as decisões em ordem cronológica (1 = mais antiga);
  - monta a planilha Excel, marcando também quais decisões aparecem na busca por UNIDROIT.

Uso (dentro da pasta "programa"):
    python coletor_tjsc.py
Resultado em ..\\TJSC\\
"""
import csv
import html as H
import json
import os
import re
import time
from collections import Counter
from datetime import datetime

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

import analisar_tjrs as A
import html_para_pdf as HP
import tjsc_busca as T

AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJSC"))
DE, ATE = "01/01/2010", "31/03/2026"
TERMO = '"contrato internacional"'
TERMO_UNIDROIT = "unidroit"
URL_IT = T.BASE + "externo_controlador.php?acao=jurisprudencia@jurisprudencia/download_inteiro_teor&id_jurisprudencia={id}"
ROTULOS = ["PROCESSO", "UF", "ÓRGÃO JULGADOR", "DATA DO JULGAMENTO", "DATA DA DECISÃO", "DATA DA PUBLICAÇÃO",
           "RELATOR", "RELATORA", "DECISÃO", "EMENTA", "INDEXAÇÃO", "REFERÊNCIA LEGISLATIVA"]


def html_para_texto(h):
    h = re.sub(r"(?is)<(script|style).*?</\1>", " ", h)
    h = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</h\d>|</li>|</tr>", "\n", h)
    t = H.unescape(re.sub(r"<[^>]+>", " ", h)).replace("\xa0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    return re.sub(r"\n\s*\n+", "\n", t).strip()


def ler_item(bloco):
    """Extrai os campos de um resultado da lista."""
    id_ = re.search(r'chkDocumento_(\d+)', bloco).group(1)
    # link do inteiro teor: documentos do eproc e documentos antigos (pré-eproc) usam endereços diferentes
    m = re.search(r'class="text-dark inteiroTeor"[^>]*data-link="([^"]+)"', bloco)
    link_it = T.BASE + H.unescape(m.group(1)) if m else URL_IT.format(id=id_)
    bloco = re.sub(r'data-citacao="[^"]*"', "", bloco)
    linhas = [l.strip() for l in html_para_texto(bloco).split("\n") if l.strip()]
    tipo = next((l for l in linhas if l.startswith(("Acórdãos", "Decisões Monocráticas", "Despachos"))), "")
    campos, atual = {}, None
    for l in linhas:
        if l in ROTULOS:
            atual = l
            campos.setdefault(atual, [])
        elif atual and l not in ("content_copy",):
            campos[atual].append(l)
    campos = {k: "\n".join(v) for k, v in campos.items()}
    return {"id": id_, "tipo_base": tipo, "campos": campos, "link_it": link_it}


def buscar(termo):
    T.iniciar()
    params = T.parametros(termo, DE, ATE)
    itens, pagina, total = [], 1, None
    while True:
        b, hd = T.pedir(T.URL_RES, dict(params, selTamanhoPagina="50", hdnPaginaAtual=str(pagina)))
        h = T.texto(b, hd)
        if total is None:
            m = re.search(r'Documento \d+ de (\d+)', h)
            total = int(m.group(1)) if m else 0
            print(f'Busca {termo}: {total} decisões')
        blocos = re.split(r'<div class="card mb-3 resultadoItem"', h)[1:]
        itens += [ler_item(x) for x in blocos]
        if not blocos or len(itens) >= total:
            break
        pagina += 1
        time.sleep(T.PAUSA)
    unicos = {}
    for it in itens:
        unicos.setdefault(it["id"], it)
    return total, list(unicos.values())


def data(s):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", s or "")
    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def resultado(dec):
    t = A.sem_acento(dec or "").upper()
    rx_parcial = r"(DAR|DERAM|DOU)(-LHE)? PARCIAL PROVIMENTO|PARCIAL PROVIMENTO|PARCIALMENTE PROVID|PROVIMENTO PARCIAL|PROVIMENTO EM PARTE"
    achou = ["Parcialmente provido"] if re.search(rx_parcial, t) else []
    t = re.sub(rx_parcial, " ", t)  # evita contar "parcial provimento" também como "provido"
    regras = [("Não conhecido", r"NAO CONHECER|NAO CONHECEU|NAO CONHECO|NAO CONHECIDO"),
              ("Não provido", r"NEGAR(AM)?(-LHE)? PROVIMENTO|NEGO PROVIMENTO|DESPROV|IMPROVID|REJEITAR OS EMBARGOS|REJEITO|REJEITARAM"),
              ("Provido", r"DAR(-LHE)? PROVIMENTO|DOU PROVIMENTO|DERAM PROVIMENTO|ACOLHER OS EMBARGOS|ACOLHO|CASSAR A DECISAO|CASSAR A SENTENCA")]
    achou += [n for n, rx in regras if re.search(rx, t)]
    if "Parcialmente provido" in achou:
        return "Parcialmente provido" if len(achou) == 1 or achou == ["Parcialmente provido", "Não conhecido"] else "Misto"
    return achou[0] if len(achou) == 1 else ("Misto" if achou else "Não identificado")


def trechos(texto, rx, janela=350, maximo=3):
    out = []
    for m in re.finditer(rx, texto, flags=re.I):
        out.append("…" + texto[max(0, m.start() - janela):m.end() + janela].replace("\n", " ") + "…")
        if len(out) >= maximo:
            break
    return out


def main():
    os.makedirs(os.path.join(RAIZ, "originais"), exist_ok=True)
    os.makedirs(os.path.join(RAIZ, "PDFs"), exist_ok=True)
    os.makedirs(os.path.join(RAIZ, "dados"), exist_ok=True)

    total, itens = buscar(TERMO)
    time.sleep(T.PAUSA)
    total_u, itens_u = buscar(TERMO_UNIDROIT)
    ids_unidroit = {i["id"] for i in itens_u}
    reg = {"termo": TERMO, "termo_unidroit": TERMO_UNIDROIT, "de": DE, "ate": ATE,
           "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"),
           "total_site": total, "total_unidroit_site": total_u, "docs": itens, "docs_unidroit": itens_u}
    with open(os.path.join(RAIZ, "dados", "busca_contrato_internacional.json"), "w", encoding="utf-8") as f:
        json.dump(reg, f, ensure_ascii=False, indent=1)

    # inteiro teor
    print("Baixando o inteiro teor...")
    for k, it in enumerate(itens, 1):
        arq = os.path.join(RAIZ, "originais", f"{it['id']}.html")
        if not os.path.exists(arq):
            b, _ = T.pedir(it["link_it"])
            with open(arq, "wb") as f:
                f.write(b)
            time.sleep(T.PAUSA)
        bruto = open(arq, "rb").read()
        it["texto"] = html_para_texto(bruto.decode("iso-8859-1", "replace"))
        # o site às vezes devolve a página "Conteúdo Indisponível" no lugar do inteiro teor
        it["indisponivel"] = b"Conte\xc3\xbado Indispon" in bruto or b"Conte\xfado Indispon" in bruto
        if it["indisponivel"]:
            print(f"   ATENÇÃO: inteiro teor indisponível no site — {it['id']} ({arq})")
        if k % 20 == 0:
            print(f"   {k}/{len(itens)}")

    # campos e análise
    for it in itens:
        c = it["campos"]
        proc_linhas = (c.get("PROCESSO") or "").split("\n")
        it["processo"] = re.sub(r"/TJSC$", "", proc_linhas[0].strip()) if proc_linhas else ""
        it["classe"] = re.sub(r"\s+", " ", proc_linhas[1]).strip() if len(proc_linhas) > 1 else ""
        it["acordao"] = it["tipo_base"].startswith("Acórdãos")
        it["data"] = data(c.get("DATA DO JULGAMENTO") or c.get("DATA DA DECISÃO"))
        it["publicacao"] = data(c.get("DATA DA PUBLICAÇÃO"))
        it["relator"] = (c.get("RELATOR") or c.get("RELATORA") or "").strip()
        it["orgao"] = (c.get("ÓRGÃO JULGADOR") or "").strip()
        it["ementa"] = (c.get("EMENTA") or "").strip()
        it["decisao"] = (c.get("DECISÃO") or "").strip()
        tx = it["texto"]
        if not it["decisao"]:  # documentos antigos: o dispositivo está no próprio inteiro teor
            fins = list(re.finditer(r"(?i)\b(ACORDAM|ante o exposto|diante do exposto|pelo exposto|isso posto|decidiu,? por)", tx))
            it["decisao"] = tx[fins[-1].start():fins[-1].start() + 700].strip() if fins else ""
        todo = it["ementa"] + "\n" + tx
        it.update({
            "na_ementa": A.tem(r"contratos? internaciona(l|is)", it["ementa"]),
            "n_ci": len(re.findall(r"(?i)contratos? internaciona(l|is)", tx)),
            "trechos_ci": trechos(tx, r"contratos? internaciona(l|is)"),
            "unidroit": len(re.findall(r"(?i)unidroit", tx)),
            "na_busca_unidroit": it["id"] in ids_unidroit,
            "trechos_u": trechos(tx, r"unidroit", 500, 2),
            "estraneidade": A.tem(r"import(a[cç][aã]o|ador)|export(a[cç][aã]o|ador)|empresa estrangeira|sediada no exterior|sociedade estrangeira|moeda estrangeira|com sede (em|na|no) (?!Santa Catarina|SC)[A-Z]", todo),
            "tipo_contrato": [n for n, rx in A.CONTRATOS if A.tem(rx, it["ementa"] or tx[:5000])],
            "foro": A.tem(r"elei[cç][aã]o de foro|foro de elei|foro estrangeiro|jurisdi[cç][aã]o (estrangeira|internacional)|compet[eê]ncia internacional", todo),
            "arbitral": A.tem(r"cl[aá]usula (compromiss[oó]ria|arbitral)|conven[cç][aã]o de arbitragem|senten[cç]a arbitral", todo),
            "lei_aplicavel": A.tem(r"lei aplic[aá]vel|direito aplic[aá]vel|escolha da lei|art(igo)?\.?\s*9[ºo°]?.{0,40}(LINDB|Lei de Introdu|LICC)", todo),
            "canais": [n for n, rx in A.CANAIS if A.tem(rx, tx)],
            "outros": [n for n, rx in A.OUTROS_INSTR if A.tem(rx, tx)],
            "resultado": resultado(it["decisao"]),
        })

    itens.sort(key=lambda x: (x["data"] or datetime(1900, 1, 1), x["processo"]))
    for n, it in enumerate(itens, 1):
        it["n"] = n
        it["arquivo"] = f"{n:03d}_TJSC_{'Acordao' if it['acordao'] else 'Monocratica'}_{it['processo']}.pdf"

    # PDFs pelo Chrome/Edge (o Word perdia o conteúdo de parte dos HTML do eproc e ficava só o
    # cabeçalho do tribunal). Cada PDF é conferido contra o texto do HTML; PDF existente que não
    # passa na conferência é refeito.
    os.makedirs(os.path.join(RAIZ, "PDFs"), exist_ok=True)
    mapa = os.path.join(RAIZ, "dados", "mapa_pdfs.csv")
    print("Gerando e conferindo os PDFs...")
    falhas = []
    with open(mapa, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["origem", "destino"])
        for it in itens:
            orig = os.path.join(RAIZ, "originais", f"{it['id']}.html")
            pdf = os.path.join(RAIZ, "PDFs", it["arquivo"])
            w.writerow([orig, pdf])
            if not (os.path.exists(pdf) and HP.confere(it["texto"], pdf)[0]):
                HP.converter(orig, pdf)
                if not HP.confere(it["texto"], pdf)[0]:
                    falhas.append(it["arquivo"])
    if falhas:
        print("   ATENÇÃO: PDFs com menos de 90% do texto do HTML:", falhas)

    destino = os.path.join(RAIZ, "Decisoes_TJSC_CONTRATO_INTERNACIONAL.xlsx")
    planilha(itens, reg, destino)
    print(f"\n{len(itens)} decisões ({sum(i['acordao'] for i in itens)} acórdãos, {sum(not i['acordao'] for i in itens)} monocráticas)")
    print("Termo na ementa:", sum(i["na_ementa"] for i in itens))
    print("Mencionam UNIDROIT:", sum(1 for i in itens if i["unidroit"]), "| também na busca UNIDROIT:", sum(i["na_busca_unidroit"] for i in itens))
    print("UNIDROIT fora da busca 'contrato internacional':", len(ids_unidroit - {i['id'] for i in itens}))
    print("Planilha:", destino)


def planilha(itens, reg, destino):
    F = "Arial"
    HDR = PatternFill("solid", start_color="1F3864")
    P, S, M = (PatternFill("solid", start_color=c) for c in ("E2EFDA", "DDEBF7", "FFF2CC"))
    fino = Side(style="thin", color="BFBFBF")
    BORDA = Border(left=fino, right=fino, top=fino, bottom=fino)
    TOPO = Alignment(vertical="top", wrap_text=True)

    def cab(ws, cols):
        for j, (nome, larg, _) in enumerate(cols, 1):
            x = ws.cell(row=1, column=j, value=nome)
            x.font = Font(name=F, bold=True, color="FFFFFF", size=10)
            x.fill = HDR
            x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            x.border = BORDA
            ws.column_dimensions[get_column_letter(j)].width = larg
        ws.row_dimensions[1].height = 48

    def cel(ws, r, j, v, fill=None):
        if isinstance(v, str) and len(v) > 32000:
            v = v[:32000] + " […]"
        x = ws.cell(row=r, column=j, value=v)
        x.font = Font(name=F, size=9)
        x.alignment = TOPO
        x.border = BORDA
        if fill:
            x.fill = fill
        if isinstance(v, datetime):
            x.number_format = "dd/mm/yyyy"

    sim = lambda b: "Sim" if b else "Não"
    wb = Workbook()
    ws = wb.active
    ws.title = "Decisões"
    cols = [
        ("Nº", 6, P), ("Arquivo PDF (clique para abrir)", 40, P), ("Processo", 26, P), ("Tipo de decisão", 12, P),
        ("Classe", 18, P), ("Órgão julgador", 24, P), ("Relator(a)", 24, P), ("Data da decisão", 11, P),
        ("Ano", 7, P), ("Data da publicação", 11, P), ("Ementa", 60, P),
        ("\"Contrato internacional\" na ementa?", 11, P), ("Nº de ocorrências no inteiro teor", 10, P),
        ("Trecho com \"contrato internacional\"", 70, P),
        ("Menciona UNIDROIT? (nº de vezes)", 10, P), ("Também aparece na busca UNIDROIT?", 11, P),
        ("Elemento de estraneidade (sugestão)", 12, S), ("Tipo de contrato (sugestão)", 22, S),
        ("Menciona foro / jurisdição estrangeira?", 11, S), ("Menciona arbitragem?", 10, S),
        ("Menciona lei aplicável?", 10, S), ("Canais normativos citados", 24, S),
        ("Outros instrumentos citados (CISG etc.)", 24, S), ("Resultado (sugestão)", 16, S),
        ("Decisão (dispositivo)", 50, P), ("Observações da pesquisa", 30, M),
    ]
    cab(ws, cols)
    for r, it in enumerate(itens, 2):
        vals = [it["n"], it["arquivo"], it["processo"], "Acórdão" if it["acordao"] else "Monocrática", it["classe"],
                it["orgao"], it["relator"], it["data"], it["data"].year if it["data"] else None, it["publicacao"],
                it["ementa"], sim(it["na_ementa"]), it["n_ci"], "\n\n".join(it["trechos_ci"]), it["unidroit"],
                sim(it["na_busca_unidroit"]), sim(it["estraneidade"]), "; ".join(it["tipo_contrato"]), sim(it["foro"]),
                sim(it["arbitral"]), sim(it["lei_aplicavel"]), "; ".join(it["canais"]), "; ".join(it["outros"]),
                it["resultado"], it["decisao"], None]
        for j, v in enumerate(vals, 1):
            cel(ws, r, j, v, cols[j - 1][2])
        ws.cell(row=r, column=2).hyperlink = "PDFs/" + it["arquivo"]
        ws.cell(row=r, column=2).font = Font(name=F, size=9, color="0563C1", underline="single")
        ws.row_dimensions[r].height = 75
    ult = len(itens) + 1
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ult}"
    for j, (_, _, cor) in enumerate(cols, 1):
        if cor is S:
            ws.cell(row=1, column=j).comment = Comment("Sugestão por regras de texto: confira na leitura.", "Programa")

    # UNIDROIT
    wu = wb.create_sheet("UNIDROIT")
    cab(wu, [("Nº (na aba Decisões)", 10, P), ("Processo", 26, P), ("Relator(a)", 24, P), ("Data", 11, P),
             ("Trecho com UNIDROIT", 110, P)])
    r = 2
    for it in itens:
        if it["unidroit"]:
            for j, v in enumerate([it["n"], it["processo"], it["relator"], it["data"], "\n\n".join(it["trechos_u"])], 1):
                cel(wu, r, j, v)
            wu.row_dimensions[r].height = 120
            r += 1
    fora = [i for i in reg["docs_unidroit"] if i["id"] not in {x["id"] for x in itens}]
    if fora:
        r += 1
        wu.cell(row=r, column=1, value="Decisões da busca UNIDROIT que NÃO aparecem na busca \"contrato internacional\":").font = Font(name=F, bold=True)
        r += 1
        for i in fora:
            c = i["campos"]
            wu.cell(row=r, column=2, value=(c.get("PROCESSO") or "").split("\n")[0]).font = Font(name=F, size=9)
            wu.cell(row=r, column=3, value=c.get("RELATOR") or c.get("RELATORA")).font = Font(name=F, size=9)
            wu.cell(row=r, column=4, value=c.get("DATA DO JULGAMENTO") or c.get("DATA DA DECISÃO")).font = Font(name=F, size=9)
            wu.cell(row=r, column=5, value=(c.get("EMENTA") or "")[:500]).font = Font(name=F, size=9)
            r += 1

    # Resumo
    wr = wb.create_sheet("Resumo")
    wr.column_dimensions["A"].width = 50
    rng = lambda col: f"Decisões!${col}$2:${col}${ult}"
    wr.cell(row=1, column=1, value="Total de decisões").font = Font(name=F, bold=True)
    wr.cell(row=1, column=2, value=f"=COUNTA({rng('A')})").font = Font(name=F, bold=True)
    linha = 3

    def bloco(titulo, col, valores):
        nonlocal linha
        wr.cell(row=linha, column=1, value=titulo).font = Font(name=F, bold=True, size=11)
        linha += 1
        for v in valores:
            wr.cell(row=linha, column=1, value=v).font = Font(name=F, size=10)
            wr.cell(row=linha, column=2, value=f"=COUNTIF({rng(col)},A{linha})").font = Font(name=F, size=10)
            linha += 1
        linha += 1

    cont = lambda f: [k for k, _ in Counter(f(i) for i in itens).most_common() if k not in (None, "")]
    bloco("Por tipo de decisão", "D", ["Acórdão", "Monocrática"])
    bloco("Termo \"contrato internacional\" na ementa", "L", ["Sim", "Não"])
    bloco("Também aparece na busca UNIDROIT", "P", ["Sim", "Não"])
    bloco("Por ano", "I", sorted({i["data"].year for i in itens if i["data"]}))
    bloco("Por órgão julgador", "F", cont(lambda i: i["orgao"]))
    bloco("Por relator(a) (15 maiores)", "G", cont(lambda i: i["relator"])[:15])
    bloco("Resultado (sugestão)", "X", cont(lambda i: i["resultado"]))

    # Metodologia
    wm = wb.create_sheet("Metodologia")
    wm.column_dimensions["A"].width = 32
    wm.column_dimensions["B"].width = 100
    info = [
        ("Tribunal", "Tribunal de Justiça de Santa Catarina (TJSC)"),
        ("Fonte", "eproc — Pesquisa de Jurisprudência do TJSC (https://eprocwebcon.tjsc.jus.br/consulta1g/externo_controlador.php?acao=jurisprudencia@jurisprudencia/pesquisar)"),
        ("Termo pesquisado", f'{TERMO} (expressão exata), no inteiro teor'),
        ("Base", "Origem TJSC — Acórdãos do Tribunal de Justiça e Decisões Monocráticas do Tribunal de Justiça"),
        ("Período", f"Data da decisão de {DE} a {ATE}"),
        ("Total informado pelo site", reg["total_site"]),
        ("Busca complementar", f'"{TERMO_UNIDROIT}" no inteiro teor, mesmo período: {reg["total_unidroit_site"]} decisões (usada para marcar a sobreposição).'),
        ("Data da coleta", reg["coletado_em"]),
        ("Observação", "Restringindo o termo à EMENTA, o site retorna 24 decisões — próximo das 21 do levantamento manual. A coluna \"Contrato internacional na ementa?\" permite esse recorte."),
        ("Inteiro teor", "Documento disponibilizado pelo TJSC (HTML), convertido em PDF pelo Chrome/Edge e conferido contra o texto do HTML."),
        ("Numeração", "Ordem cronológica da data da decisão (1 = mais antiga)."),
        ("Cores", "Verde = dado do TJSC. Azul = sugestão por regras de texto (conferir). Amarelo = para você."),
    ]
    for i, (k, v) in enumerate(info, 1):
        a = wm.cell(row=i, column=1, value=k)
        a.font = Font(name=F, bold=True, size=10)
        b = wm.cell(row=i, column=2, value=v)
        b.font = Font(name=F, size=10)
        b.alignment = TOPO
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(destino)


if __name__ == "__main__":
    main()
