"""
TJRJ — organiza as decisões a partir das páginas de resultado do e-JURIS salvas no navegador (Ctrl + S),
porque o e-JURIS exige reCAPTCHA para os resultados e para o inteiro teor.

  - lê as páginas salvas em ..\\TJRJ\\ (1.html, 2.html, ...), via tjrj_paginas.py;
  - remove as repetições do e-JURIS (a mesma decisão em mais de uma página: uma só por código de documento);
  - mantém só as decisões JULGADAS entre 01/01/2010 e 31/03/2026 (as demais vão para "Fora do período");
  - aba "Triagem": classificação feita pela leitura da ementa (TRIAGEM, abaixo);
  - se houver PDFs de inteiro teor em ..\\TJRJ\\Contrato internacional\\PDFs cujo nome contenha o número
    do processo, eles são ligados à planilha.

Uso (dentro da pasta "programa"):   python coletor_tjrj.py
"""
import glob
import os
import re
import sys
import time
import urllib.request
from datetime import datetime

from pypdf import PdfReader

from openpyxl.styles import Alignment, Font, PatternFill

import coletor_tjpr as P
import tjrj_paginas

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJRJ"))
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31)
CONJUNTOS = [
    {"chave": "contrato_internacional", "termo": '"contrato internacional"', "pasta": "Contrato internacional",
     "planilha": "Decisoes_TJRJ_CONTRATO_INTERNACIONAL.xlsx", "rotulo": "\"contrato internacional\"",
     "arquivos": lambda f: "unidroit" not in f.lower()},
    {"chave": "principios_unidroit", "termo": "unidroit", "pasta": "Principios UNIDROIT",
     "planilha": "Decisoes_TJRJ_PRINCIPIOS_UNIDROIT.xlsx", "rotulo": "Princípios UNIDROIT",
     "arquivos": lambda f: "unidroit" in f.lower()},
]

S, C, T, N, V = ("Sim — discute contrato internacional", "Sim — contrato internacional de consumo",
                 "Menção de passagem", "Não trata do tema", "Verificar no inteiro teor")
# triagem pela leitura da ementa — chave = código do documento no e-JURIS (CodDoc)
TRIAGEM = {
    "1416724": (N, ""), "1419016": (T, "ICMS na importação por arrendamento/locação internacional"),
    "1435219": (N, ""), "1437153": (T, "ICMS na importação por arrendamento/locação internacional"),
    "1356997": (V, "compra de equipamento com preço em dólar"), "1441760": (T, "ICMS — arrendamento internacional"),
    "1437530": (T, "ICMS — arrendamento internacional"), "1461122": (S, "cessão de obra musical com empresa estrangeira"),
    "1457066": (T, "ICMS — arrendamento internacional"), "1613390": (T, "ICMS — arrendamento internacional"),
    "1498234": (N, "transporte aéreo de passageiro"), "1537348": (T, "ICMS — arrendamento internacional"),
    "1651397": (T, "ICMS — arrendamento internacional"), "1617380": (T, "ICMS — arrendamento internacional"),
    "1606695": (T, "ICMS — arrendamento internacional"), "1557202": (T, "ICMS — arrendamento internacional"),
    "1607875": (N, ""), "1655623": (T, "ICMS — arrendamento internacional"),
    "1654368": (V, "ementa não exibida (só cabeçalho da monocrática)"), "1858890": (T, "ICMS — arrendamento internacional"),
    "1865882": (T, "ICMS — arrendamento internacional"), "1677057": (V, "ementa não exibida (só cabeçalho da monocrática)"),
    "1772451": (T, "ICMS — arrendamento internacional"), "1663153": (T, "ICMS — arrendamento internacional"),
    "1773633": (T, "ICMS — arrendamento internacional"), "1602282": (V, "ementa não exibida (só cabeçalho da monocrática)"),
    "1708601": (S, "contrato de produtos médicos firmado nos EUA; cláusula arbitral"),
    "1708612": (S, "contrato de produtos médicos firmado nos EUA; cláusula arbitral"),
    "1782260": (T, "ICMS — arrendamento internacional"), "1806835": (T, "ICMS — arrendamento internacional"),
    "2401976": (T, "ICMS — arrendamento internacional"), "2415854": (S, "sobreestadia de contêineres — transporte marítimo"),
    "2493684": (S, "venda FOB de café; exportadores e transportador marítimo"), "2500350": (T, "ICMS — arrendamento internacional"),
    "2582725": (C, "seguro de assistência médica internacional"), "2599982": (S, "corretagem internacional; foro na Noruega"),
    "2618518": (T, "ICMS — arrendamento internacional"), "2644587": (T, "ICMS — arrendamento internacional"),
    "2648158": (S, "representação comercial Brasil–Itália; foro italiano"), "2653036": (T, "ICMS — arrendamento internacional"),
    "2657091": (T, "ICMS — arrendamento internacional"), "2657406": (V, "importação paralela (Absolut)"),
    "2701939": (V, "transportador estrangeiro — contrato de transporte"),
    "2711991": (T, "ICMS — afretamento internacional de embarcação"),
    "2743045": (V, "serviços de dados geofísicos submarinos; cláusula arbitral"),
    "2801166": (T, "ICMS — leasing de aeronave"), "2817571": (T, "ICMS — locação internacional de maquinário"),
    "2830325": (T, "ICMS — afretamento de embarcação"), "2870717": (T, "ICMS — locação internacional de maquinário"),
    "2881378": (V, "ementa exibida é só o trecho da Súmula 59"), "2886739": (T, "ICMS — locação internacional de maquinário"),
    "2935360": (T, "ICMS — locação internacional de maquinário"),
    "2968903": (V, "contratos coligados; cautelar antecedente de arbitragem"),
    "2985274": (S, "cláusula de eleição de foro em Houston (EUA); competência concorrente"),
    "3034357": (T, "ICMS — arrendamento de aeronave"), "3108668": (T, "ICMS — arrendamento de aeronave"),
    "3178321": (T, "ICMS — admissão temporária / Repetro"), "3202353": (T, "ICMS — admissão temporária (comodato)"),
    "3209536": (T, "ISS — arrendamento mercantil internacional"), "3218410": (T, "ICMS — arrendamento de aeronave"),
    "3414114": (S, "ordens de compra; contrato internacional; denunciação da lide"),
    "3362949": (S, "\"operation agreement\" — apoio marítimo/afretamento; retenção de embarcação"),
    "3417640": (T, "contratos internacionais citados só para fixar honorários"),
    "3451088": (T, "ICMS — arrendamento operacional internacional"),
    "3464951": (C, "extravio de bagagem — Convenções de Varsóvia/Montreal"),
    "3506701": (N, "questão processual em ação tributária"),
    "3579810": (C, "hospedagem de férias contratada na República Dominicana; foro estrangeiro"),
    "3577010": (T, "ICMS — arrendamento de aeronave"),
    "3594391": (S, "ordem de compra; contrato internacional; denunciação da lide"),
    "3613029": (C, "transporte internacional de bagagem desacompanhada (mudança EUA–Brasil)"),
    "3631757": (T, "ICMS — arrendamento operacional internacional"), "3640650": (T, "ICMS — leasing de aeronave"),
    "3648063": (S, "contrato de distribuição internacional (VSAT); exclusividade"),
    "3649790": (T, "ICMS — arrendamento de aeronave"),
    "3652409": (C, "hospedagem de férias contratada na República Dominicana; foro estrangeiro"),
    "3654967": (T, "ICMS — arrendamento de aeronave"), "3688701": (T, "ICMS — arrendamento de aeronave"),
    "3693902": (T, "ICMS — arrendamento de aeronave"), "3700593": (V, "cláusula arbitral"),
    "3722108": (C, "transporte internacional porta a porta de mudança; CDC"),
    "3738219": (T, "ICMS — arrendamento de aeronave"), "3799461": (T, "ICMS — afretamento / Repetro"),
    "3819573": (T, "ICMS — locação internacional de maquinário"), "3835097": (T, "ICMS — arrendamento de aeronave"),
    "3844998": (N, "execução de alimentos"), "3875528": (N, "promessa de compra e venda"),
    "3875527": (N, "promessa de compra e venda"), "3879798": (T, "ICMS — arrendamento de aeronave"),
    "3898270": (S, "transporte aéreo internacional de carga; frete em dólar"),
    "3906662": (S, "transporte marítimo; cláusula compromissória; seguradora sub-rogada"),
    "3912067": (S, "transporte marítimo internacional; sobreestadia de contêineres"),
    "3913319": (S, "garantia internacional (fiança/carta de crédito) ligada a fornecimento com empresa finlandesa"),
    "4022490": (T, "ICMS — notas fiscais de importação"), "4119172": (T, "financiamento de importação (revisional)"),
    "4149350": (N, "transporte terrestre"), "4228869": (T, "ICMS — leasing de helicóptero"),
    "4280330": (S, "eleição de foro na Finlândia; caução de empresa estrangeira"),
    "4281391": (T, "tributário — Repetro; honorários"), "4389245": (V, "conexão / competência"),
    "4494611": (S, "transporte marítimo; liberação sem conhecimento de embarque (B/L)"),
    "4495603": (S, "seguro de transporte internacional; indenização em moeda estrangeira"),
    "4579323": (S, "eleição de foro estrangeiro; competência internacional concorrente"),
    "4639777": (V, "AdSense (Google); cláusula compromissória em contrato de adesão"),
    "4811788": (S, "distribuição de veículos; sentença arbitral de Tóquio homologada pelo STJ"),
    "4670716": (N, "serviços advocatícios"), "4710076": (T, "ISS — embarcação estrangeira"),
    "4760121": (C, "contrato internacional de educação superior (consumidor); só gratuidade"),
    "4819749": (S, "transporte internacional de mercadorias; foro estrangeiro exclusivo válido"),
    "4832615": (S, "locação de bem móvel em moeda estrangeira; LIBOR; índices em contratos internacionais"),
    "4835398": (V, "monocrática — gratuidade de justiça"), "4880838": (T, "ICMS — admissão temporária"),
    "4918418": (S, "eleição de foro na Califórnia (EUA)"), "4935523": (V, "termo de confidencialidade (NDA); aquisição de empresa"),
    "4923493": (S, "contratos internacionais; cláusula arbitral (declínio de competência)"),
    "4980155": (N, "alimentos"), "4989153": (S, "transporte marítimo; sobre-estadia (demurrage) de navio"),
    "5148379": (V, "ausência de jurisdição; acordo homologado"), "5287451": (T, "ICMS — arrendamento; equipamentos médicos"),
    "5320648": (S, "fretamento marítimo com empresa estrangeira; indexação em moeda estrangeira (DL 857/69)"),
    "5498245": (V, "conflito de competência"), "5512773": (V, "carta de intenção — franquia"),
    "5560562": (S, "contrato internacional de compra e venda (fios de borracha)"),
    "5565213": (V, "royalties de fonogramas; receitas de streaming no exterior"),
    "5600817": (N, "Maracanã — licença de uso do estádio"), "5602011": (V, "compra pela internet (consumidor)"),
    "5668837": (T, "ICMS — transporte feeder (parte de contrato internacional de transporte)"),
    "5667790": (V, "transporte de medicamentos; denunciação à seguradora"), "5702009": (T, "ISS — transbordo marítimo no exterior"),
    "5740512": (N, "alimentos"), "5771575": (C, "transporte aéreo; codeshare em contrato internacional"),
    "5814179": (V, "seguro de embarcação; afretamento; cláusula arbitral"),
    "5836508": (V, "agenciamento e produção artística"), "5843102": (C, "transporte aéreo — no show (consumidor)"),
}


GED = "https://www3.tjrj.jus.br/gedcacheweb/default.aspx?UZIP=1&GEDID="
PRINCIPAIS = ("Íntegra do Acórdão", "Decisão monocrática")


# revisão das marcadas "verificar", feita depois com o texto do PDF oficial
TRIAGEM.update({
    "1356997": (S, "[inteiro teor] contrato internacional de compra e venda com reserva de domínio de equipamentos médicos"),
    "1654368": (N, "[inteiro teor] o termo não aparece no inteiro teor"),
    "1677057": (V, "PDF oficial sem texto pesquisável (imagem) — ler o PDF"),
    "1602282": (T, "[inteiro teor] só cita precedente do STJ (cláusula arbitral, Protocolo de Genebra)"),
    "2657406": (T, "[inteiro teor] só cita doutrina (importação paralela)"),
    "2701939": (S, "[inteiro teor] transporte internacional de carga; representante responde pelo contrato internacional"),
    "2743045": (T, "[inteiro teor] só cita precedente do STJ (cláusula arbitral, Protocolo de Genebra)"),
    "2881378": (T, "[inteiro teor] só cita precedente (ICMS — arrendamento internacional de aeronave)"),
    "2968903": (N, "[inteiro teor] o termo não aparece no inteiro teor"),
    "3700593": (T, "[inteiro teor] só cita precedente do STJ (cláusula arbitral, Protocolo de Genebra)"),
    "4389245": (V, "sem link do inteiro teor na página — baixar à mão"),
    "4639777": (N, "[inteiro teor] o termo não aparece no inteiro teor"),
    "4835398": (N, "[inteiro teor] o termo não aparece no inteiro teor"),
    "4935523": (V, "sem link do inteiro teor na página — baixar à mão"),
    "5148379": (S, "[inteiro teor] foro exclusivo estrangeiro em contrato internacional (acordo homologado no recurso)"),
    "5498245": (N, "[inteiro teor] o termo não aparece no inteiro teor"),
    "5512773": (T, "[inteiro teor] só cita doutrina (cartas de intenção)"),
    "5565213": (V, "sem link do inteiro teor na página — baixar à mão"),
    "5602011": (C, "[inteiro teor] compra no Alibaba; lei de Hong Kong/Cingapura x CDC (contrato internacional de consumo)"),
    "5667790": (T, "[inteiro teor] só cita precedente do STJ (transporte internacional de insumos)"),
    "5814179": (S, "[inteiro teor] cláusula arbitral em contrato de transporte internacional; seguradora sub-rogada"),
    "5836508": (T, "[inteiro teor] só cita doutrina (fides nos contratos internacionais)"),
})


def pdf_existente(pasta_pdf, d):
    for f in glob.glob(os.path.join(pasta_pdf, "*.pdf")):
        if d["processo"] and d["processo"] in os.path.basename(f):
            return os.path.basename(f)
    return None


def documentos_ged(d):
    """Arquivo oficial da decisão (mesma data de julgamento e mesmo tipo) e os votos vencidos/declarações que vêm logo depois."""
    lista = d["ged"]
    mesma_data = [g for g in lista if g["data"] == d["data"] and g["rotulo"] in PRINCIPAIS]
    # prefere o documento do mesmo tipo; se só houver o de outro tipo, vale o rótulo do TJRJ (corrige o tipo da decisão)
    mesmo_tipo = [g for g in mesma_data if ("monocr" in g["rotulo"].lower()) == (d["tipo"] == "Monocrática")]
    alvo = (mesmo_tipo or mesma_data or [None])[0]
    for i, g in enumerate(lista):
        if g is alvo:
            extras = []
            for h in lista[i + 1:]:
                if h["rotulo"] in PRINCIPAIS:
                    break
                extras.append(h)
            return g, extras
    return None, []


def baixar(gedid, destino):
    if os.path.exists(destino) and os.path.getsize(destino) > 1000:
        return True
    for i in range(3):
        try:
            with urllib.request.urlopen(urllib.request.Request(GED + gedid, headers={"User-Agent": "Mozilla/5.0 (coleta para pesquisa academica - Mestrado UnB)"}), timeout=120) as r:
                b = r.read()
            if b[:4] == b"%PDF":
                with open(destino, "wb") as f:
                    f.write(b)
                return True
            return False
        except Exception:
            time.sleep(5 * (i + 1))
    return False


def texto_pdf(caminho):
    try:
        return "\n".join(p.extract_text() or "" for p in PdfReader(caminho).pages)
    except Exception:
        return ""


def ler_conjunto(conj):
    """Lê as páginas salvas do conjunto e separa: no período (público), segredo de justiça e fora do período."""
    paginas = sorted((os.path.basename(f) for f in glob.glob(os.path.join(RAIZ, "*.html")) if conj["arquivos"](os.path.basename(f))),
                     key=lambda x: (len(x), x))
    # páginas "extra_*.html": buscas complementares (ex.: o mesmo termo restrito a um ano) para recuperar decisões que a
    # paginação do e-JURIS não exibiu; entram na lista, mas o total informado pelo site vem só da busca principal
    total, docs = 0, []
    for pg in paginas:
        t, ds = tjrj_paginas.ler(RAIZ, pg)
        if not pg.lower().startswith("extra"):
            total = t or total
        docs += ds
    unicos = {}
    for d in docs:
        d.update({"id": d["cod_doc"] or f"o{d['ordem']}", "comarca": "", "publicacao": None})
        unicos.setdefault(d["id"], d)
    docs = list(unicos.values())
    for d in docs:
        g, _ = documentos_ged(d)
        if g:
            d["tipo"] = "Monocrática" if "monocr" in g["rotulo"].lower() else "Acórdão"
    periodo = [d for d in docs if d["data"] and INI <= d["data"] <= FIM]
    segredo = [d for d in periodo if d["data"] in d["datas_segredo"] and not documentos_ged(d)[0]]
    dentro = [d for d in periodo if d not in segredo]
    fora = [d for d in docs if d not in periodo]
    dentro.sort(key=lambda d: (d["data"], d["processo"]))
    return total, docs, dentro, segredo, fora


def aba_lista(wb, titulo, lista):
    ws = wb.create_sheet(titulo)
    for j, c in enumerate(["Processo", "Classe", "Relator(a)", "Órgão", "Data do julgamento", "Ementa"], 1):
        ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
    for i, d in enumerate(sorted(lista, key=lambda x: x["data"] or datetime(1900, 1, 1)), 2):
        for j, v in enumerate([d["processo"], d["classe"], d["relator"], d["orgao"],
                               d["data"].strftime("%d/%m/%Y") if d["data"] else "", d["ementa"][:3000]], 1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = Font(name="Arial", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in zip("ABCDEF", (26, 20, 24, 24, 12, 90)):
        ws.column_dimensions[col].width = w


def main():
    res = {c["chave"]: ler_conjunto(c) for c in CONJUNTOS}
    ids = {k: {d["id"] for d in v[2]} for k, v in res.items()}
    for conj in CONJUNTOS:
        outros = set().union(*(v for k, v in ids.items() if k != conj["chave"]))
        processar(conj, *res[conj["chave"]], outros_ids=outros)


def processar(conj, total, docs, dentro, segredo, fora, outros_ids):
    ci = conj["chave"] == "contrato_internacional"
    pasta = os.path.join(RAIZ, conj["pasta"])
    pasta_pdf = os.path.join(pasta, "PDFs")
    os.makedirs(pasta_pdf, exist_ok=True)
    sem_pdf, so_ementa = 0, []
    for n, d in enumerate(dentro, 1):
        d["n"] = n
        base = f"{n:03d}_TJRJ_{'Monocratica' if d['tipo'] == 'Monocrática' else 'Acordao'}_{d['processo']}"
        g, extras = documentos_ged(d)
        achado = None
        if g and baixar(g["gedid"], os.path.join(pasta_pdf, base + ".pdf")):
            achado = base + ".pdf"
            d["publicacao"] = g["publicacao"]
            for h in extras:
                suf = re.sub(r"\W+", "_", h["rotulo"].replace("Íntegra do(a)", "")).strip("_")
                baixar(h["gedid"], os.path.join(pasta_pdf, f"{base}_{suf}.pdf"))
            time.sleep(1)
        else:
            achado = pdf_existente(pasta_pdf, d)
        d["arquivo"] = achado or "(inteiro teor não disponível na página — baixar à mão)"
        sem_pdf += 0 if achado else 1
        integra = texto_pdf(os.path.join(pasta_pdf, achado)) if achado else ""
        if not integra.strip():
            so_ementa.append(n)
        d["integra"] = integra if integra.strip() else d["ementa"]
        P.analisar(d)
    if ci:
        faltam = [d["id"] for d in dentro if d["id"] not in TRIAGEM]
        if faltam:
            print("ATENÇÃO — sem triagem:", faltam)

    repeticao = (" — o e-JURIS repete decisões entre páginas (ex.: a página 17 repete itens da 16); as repetições foram "
                 "removidas pelo código do documento. Por isso algumas das decisões informadas pelo site podem não ter sido "
                 "exibidas na paginação.") if len(docs) < (total or 0) else ""
    if any(f.lower().startswith("extra") and conj["arquivos"](f) for f in os.listdir(RAIZ)):
        repeticao += (" Para completar a lista, foram salvas também páginas de buscas complementares (arquivos extra_*.html, "
                      "mesmo termo restrito por período); repetições removidas pelo código do documento.")
    metodologia = [
        ("Tribunal", "Tribunal de Justiça do Estado do Rio de Janeiro (TJRJ)"),
        ("Fonte", "e-JURIS — Consulta de Jurisprudência (https://www3.tjrj.jus.br/EJURIS/ProcessarConsJurisES.aspx)"),
        ("Termo pesquisado", conj["termo"]),
        ("Coleta", "O e-JURIS exige reCAPTCHA: as páginas de resultado foram salvas no navegador (Ctrl + S) e lidas pelo programa."),
        ("Total informado pelo site", total),
        ("Decisões distintas nas páginas salvas", f"{len(docs)}{repeticao}"),
        ("Período", "Mantidas só as decisões com DATA DE JULGAMENTO entre 01/01/2010 e 31/03/2026; as demais estão na aba \"Fora do período\"."),
        ("Acesso público", f"{len(segredo)} decisão(ões) do período com inteiro teor em SEGREDO DE JUSTIÇA foram excluídas "
                           "(aba \"Segredo de justiça\", só com a ementa pública)."),
        ("Inteiro teor", "PDF oficial do TJRJ, baixado sem alteração pelo link \"Íntegra do Acórdão\" / \"Decisão monocrática\" (sistema GED, "
                         "gedcacheweb) que aparece na página de resultados, escolhendo o documento com a mesma data de julgamento da decisão. "
                         "Votos vencidos, declarações de voto e relatórios ligados à decisão foram salvos ao lado, com o mesmo número. "
                         f"Sem PDF: {sem_pdf}. As colunas de análise usam o texto do PDF; "
                         f"só a ementa em: {', '.join(map(str, so_ementa)) or 'nenhuma'}."),
        ("Data da organização", datetime.now().strftime("%d/%m/%Y %H:%M")),
        ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
    ]
    if ci:
        metodologia.insert(-2, ("Triagem", "Aba \"Triagem\": classificação pela leitura da ementa; as marcadas [inteiro teor] "
                                           "foram revistas com o texto do PDF."))
    cores = {S: "C6EFCE", C: "DDEBF7", T: "FFF2CC", N: "EDEDED", V: "FCE4D6"}

    def abas(wb):
        if ci:
            ws = wb.create_sheet("Triagem", 1)
            cab = ["Nº", "Processo", "Classe", "Tipo", "Órgão", "Data do julgamento", "Classificação (triagem)",
                   "Observação (triagem)", "Sua conferência", "Ementa"]
            for j, c in enumerate(cab, 1):
                ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
            for i, d in enumerate(dentro, 2):
                cl, ob = TRIAGEM.get(d["id"], (V, "sem triagem"))
                for j, v in enumerate([d["n"], d["processo"], d["classe"], d["tipo"], d["orgao"], d["data"].strftime("%d/%m/%Y"),
                                       cl, ob, "", d["ementa"][:3000]], 1):
                    c = ws.cell(row=i, column=j, value=v)
                    c.font = Font(name="Arial", size=9)
                    c.alignment = Alignment(vertical="top", wrap_text=True)
                    if j == 7:
                        c.fill = PatternFill("solid", start_color=cores[cl])
            for col, w in zip("ABCDEFGHIJ", (6, 26, 20, 12, 24, 11, 30, 40, 14, 90)):
                ws.column_dimensions[col].width = w
            ws.freeze_panes = "C2"
            ws.auto_filter.ref = f"A1:J{len(dentro) + 1}"
        aba_lista(wb, "Segredo de justiça", segredo)
        aba_lista(wb, "Fora do período", fora)

    P.planilha(conj, dentro, outros_ids, os.path.join(pasta, conj["planilha"]), metodologia=metodologia, extra_abas=abas)
    print(f"{conj['rotulo']}: site informa {total} | distintas {len(docs)} | na planilha {len(dentro)} | "
          f"segredo {len(segredo)} | fora {len(fora)} | sem PDF {sem_pdf}")
    if ci:
        for k in (S, C, T, N, V):
            print(f"   {k}: {sum(1 for d in dentro if TRIAGEM.get(d['id'], (V,))[0] == k)}")


if __name__ == "__main__":
    main()
