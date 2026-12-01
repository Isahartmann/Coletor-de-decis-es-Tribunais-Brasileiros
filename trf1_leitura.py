"""
TRF1: monta a planilha de leitura para a codificação manual (livro de códigos da litigância climática).

Lê a base única (TRF1/Base unica/base_trf1.sqlite) e grava TRF1/Leitura/Planilha_leitura_TRF1.xlsx com:
  - os processos com decisão dos grupos 1 a 3 e uma amostra de prováveis ruídos (grupo 4);
  - 50 processos sorteados para o teste com duas codificações, e a comparação entre elas.
Os sorteios usam semente fixa: rodar de novo produz os mesmos casos.
Não sobrescreve uma planilha que já tenha códigos preenchidos.
Uso (dentro da pasta "programa"):   python trf1_leitura.py
"""
import os
import random
import sqlite3
import sys
from collections import Counter, defaultdict
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import coletor_trf1 as C

sys.stdout.reconfigure(encoding="utf-8")
BASE = os.path.join(C.RAIZ, "Base unica", "base_trf1.sqlite")
SAIDA = os.path.join(C.RAIZ, "Leitura")
PLANILHA = os.path.join(SAIDA, "Planilha_leitura_TRF1.xlsx")
LIVRO = "https://claude.ai/artifact/Qbb5x1X9RyMVhi7HYJtGnr"
SEMENTE, N_AMOSTRA, N_TESTE = 2026, 150, 50
SO_RUIDO = {"Carbono", "Sustentabilidade"}
GRUPOS = {1: "1. Ramo ambiental", 2: "2. Termo climático direto", 3: "3. Carbono ou sustentabilidade a conferir", 4: "4. Amostra de prováveis ruídos"}
# segmento de origem do número CNJ (OOOO): os dois primeiros dígitos indicam a seção judiciária, conferidos pelos nomes das varas no DataJud
UF = {"30": "AC", "31": "AP", "32": "AM", "33": "BA", "34": "DF", "35": "GO", "36": "MT", "37": "MA", "38": "MG", "39": "PA", "40": "PI", "41": "RO", "42": "RR", "43": "TO"}
# os mesmos valores do livro de códigos
LISTAS = {
    "relevancia": ("Relevância climática", ["Central", "Contextual", "Sem relação com o clima", "Não foi possível avaliar"]),
    "dimensao": ("Dimensão", ["Mitigação", "Adaptação", "Perdas e danos climáticos", "Governança e políticas climáticas", "Informação e greenwashing", "Não se aplica"]),
    "tema": ("Tema", ["Desmatamento e uso do solo", "Florestas públicas e concessões florestais", "Mercado e créditos de carbono, REDD+", "Energia", "Mineração", "Agropecuária", "Transporte",
                      "Poluição e emissões industriais", "Povos indígenas e comunidades tradicionais", "Unidades de conservação", "Licenciamento ambiental", "Financiamento e orçamento climático", "Outro"]),
    "acao": ("Ação de origem", ["Ação civil pública", "Ação popular", "Mandado de segurança", "Ação penal", "Ação anulatória ou declaratória", "Execução fiscal", "Ação de improbidade",
                                "Ação possessória ou de desapropriação", "Outra", "Não identificada"]),
    "polo": ("Polo", ["Ministério Público Federal", "Defensoria Pública", "União", "Autarquia ambiental (Ibama, ICMBio)", "Outra autarquia ou órgão federal", "Estado ou município", "Empresa",
                      "Associação ou ONG", "Povo indígena ou comunidade tradicional", "Pessoa física", "Outro"]),
    "direcao": ("Direção do caso", ["Busca mais proteção climática ou ambiental", "Busca afastar regulação, sanção ou exigência ambiental", "Não se aplica"]),
    "resultado": ("Resultado", ["Favorável à proteção ambiental ou climática", "Desfavorável à proteção ambiental ou climática", "Parcialmente favorável", "Sem julgamento de mérito", "Não se aplica"]),
}
CODIGOS = [("Relevância climática", 22, "relevancia"), ("Dimensão principal", 20, "dimensao"), ("Dimensão secundária", 20, "dimensao"), ("Tema principal", 24, "tema"), ("Tema secundário", 24, "tema"),
           ("Ação de origem", 22, "acao"), ("Polo ativo", 22, "polo"), ("Polo passivo", 22, "polo"), ("Direção do caso", 24, "direcao"), ("Resultado", 24, "resultado"),
           ("Normas climáticas citadas", 28, None), ("Trecho que justifica", 40, None), ("Observações", 30, None), ("Codificado por", 10, None), ("Data da codificação", 12, None)]
EXEMPLO = ["Contextual", "Mitigação", "", "Desmatamento e uso do solo", "Unidades de conservação", "Ação civil pública", "Ministério Público Federal", "Pessoa física",
           "Busca mais proteção climática ou ambiental", "Favorável à proteção ambiental ou climática", "Lei 12.187/2009; Lei 9.605/1998",
           "\"…o desmatamento promovido por [parte] contribuiu para a emissão de gases de efeito estufa…\"", "Clima citado só na fixação do dano", "AB", "14/11/2026"]
COMPARADOS = ("Relevância climática", "Dimensão principal", "Resultado")
TESTE = "Teste - 2ª codificação"


def repartir(tamanhos, total):
    # divisão proporcional pelo maior resto: cada estrato recebe sua parte da amostra
    soma = sum(tamanhos.values())
    cotas = {k: v * total / soma for k, v in tamanhos.items()}
    partes = {k: int(c) for k, c in cotas.items()}
    for k in sorted(cotas, key=lambda k: cotas[k] - partes[k], reverse=True)[:total - sum(partes.values())]:
        partes[k] += 1
    return partes


def uf(numero):
    if numero[16:20] == "0000":
        return "Originário no TRF1"
    return UF.get(numero[16:18], "Turma recursal ou outro")


def data(s):
    return datetime.strptime(s, "%Y-%m-%d") if s else None


def ja_codificada():
    if not os.path.exists(PLANILHA):
        return False
    wb = load_workbook(PLANILHA, read_only=True)
    nomes = {n for n, _, _ in CODIGOS}
    for aba in ("Leitura", TESTE):
        linhas = wb[aba].iter_rows(values_only=True)
        cols = [i for i, c in enumerate(next(linhas)) if c in nomes]
        if any(i < len(r) and r[i] not in (None, "") for r in linhas for i in cols):
            return True
    return False


def validar(ws, primeira_col, n_linhas):
    # menus de seleção ligados à aba Listas; valor fora da lista gera aviso, não bloqueio
    letras = {k: get_column_letter(j) for j, k in enumerate(LISTAS, 1)}
    for j, (_, _, lista) in enumerate(CODIGOS, primeira_col):
        col = get_column_letter(j)
        if lista:
            dv = DataValidation(type="list", formula1=f"=Listas!${letras[lista]}$2:${letras[lista]}${len(LISTAS[lista][1]) + 1}", allow_blank=True,
                                showErrorMessage=True, errorStyle="warning", errorTitle="Valor fora da lista", error="Use um valor da lista ou inclua o novo valor na aba Listas.")
            ws.add_data_validation(dv)
            dv.add(f"{col}2:{col}{n_linhas + 1}")
    data_col = get_column_letter(primeira_col + len(CODIGOS) - 1)
    for r in range(2, n_linhas + 2):
        ws[f"{data_col}{r}"].number_format = "dd/mm/yyyy"


def main():
    if ja_codificada():
        sys.exit("A planilha de leitura já tem códigos preenchidos: copie-a para outro nome antes de gerar de novo.")
    con = sqlite3.connect(BASE)
    con.row_factory = sqlite3.Row
    contexto, termos_dec = defaultdict(set), defaultdict(list)
    for r in con.execute("SELECT d.numero, t.decisao_id, t.termo, t.contexto_sugerido FROM decisao_termos t JOIN decisoes d ON d.id = t.decisao_id"):
        termos_dec[r["decisao_id"]].append(r["termo"])
        if r["contexto_sugerido"]:
            contexto[r["numero"]].add(r["contexto_sugerido"])

    grupos = defaultdict(list)
    for p in map(dict, con.execute("SELECT * FROM processos WHERE n_decisoes > 0 ORDER BY numero")):
        termos = set(filter(None, (p["termos_no_texto"] or "").split("; ")))
        p["grupo"] = 1 if p["no_ramo_10110"] else 4 if p["provavel_ruido"] else 2 if termos - SO_RUIDO else 3
        p["subgrupo"] = ""
        grupos[p["grupo"]].append(p)

    rng = random.Random(SEMENTE)
    estratos = defaultdict(list)
    for p in grupos[4]:
        estratos["; ".join(sorted(contexto[p["numero"]]))].append(p)
    amostra = []
    for k, n in sorted(repartir({k: len(v) for k, v in estratos.items()}, N_AMOSTRA).items()):
        for p in rng.sample(estratos[k], n):
            p["subgrupo"] = k
            amostra.append(p)
    teste = set()
    for g, n in sorted(repartir({g: len(grupos[g]) for g in (1, 2, 3)}, N_TESTE).items()):
        teste |= {p["numero"] for p in rng.sample(grupos[g], n)}

    linhas = sorted(grupos[1] + grupos[2] + grupos[3] + amostra, key=lambda p: (p["grupo"], p["primeira_decisao"] or "", p["numero"]))
    ordem = {p["numero"]: i for i, p in enumerate(linhas, 1)}
    decisoes = sorted((dict(d) for d in con.execute("SELECT id, numero, processo, data_referencia, origem_data, tipo, classe, orgao_julgador, ementa, decisao, link FROM decisoes")
                       if d["numero"] in ordem), key=lambda d: (ordem[d["numero"]], d["data_referencia"] or ""))

    wb = Workbook()
    wu = wb.active
    wu.title = "Como usar"
    wl = wb.create_sheet("Leitura")
    fixos = [("Nº", 6, C.VERDE), ("Grupo de leitura", 18, C.AZUL), ("Subgrupo da amostra", 18, C.AZUL), ("No teste de 50 casos?", 9, C.AZUL), ("Processo", 26, C.VERDE),
             ("UF de origem", 11, C.AZUL), ("Classe no DataJud", 22, C.VERDE), ("Assuntos TPU (DataJud)", 34, C.VERDE), ("Órgão julgador (DataJud)", 24, C.VERDE),
             ("Nº de decisões", 8, C.VERDE), ("Primeira decisão", 11, C.VERDE), ("Última decisão", 11, C.VERDE), ("Termos no texto", 24, C.AZUL), ("Contexto sugerido", 24, C.AZUL)]
    cols = fixos + [(n, w, C.AMARELO) for n, w, _ in CODIGOS]
    C.cabecalho(wl, cols)
    for r, p in enumerate(linhas, 2):
        C.linha(wl, r, [r - 1, GRUPOS[p["grupo"]], p["subgrupo"], "Sim" if p["numero"] in teste else "Não", p["processo"], uf(p["numero"]), p["classes"], p["assuntos_tpu"],
                        p["orgaos_julgadores"], p["n_decisoes"], data(p["primeira_decisao"]), data(p["ultima_decisao"]), p["termos_no_texto"],
                        "; ".join(sorted(contexto[p["numero"]]))] + [None] * len(CODIGOS), cols)
        wl.row_dimensions[r].height = 45
    validar(wl, len(fixos) + 1, len(linhas))
    wl.freeze_panes = "F2"
    wl.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(linhas) + 1}"

    wt = wb.create_sheet("Textos")
    cols_t = [("Nº da leitura", 8, C.VERDE), ("Processo", 26, C.VERDE), ("Data usada", 11, C.VERDE), ("Origem da data", 11, C.AZUL), ("Tipo de decisão", 14, C.VERDE),
              ("Classe (CJF)", 20, C.VERDE), ("Órgão julgador (CJF)", 22, C.VERDE), ("Termos na decisão", 22, C.AZUL), ("Ementa", 70, C.VERDE), ("Decisão (texto no CJF)", 70, C.VERDE),
              ("Documento (link indicado pelo CJF)", 14, C.VERDE)]
    C.cabecalho(wt, cols_t)
    cortadas = 0
    for r, d in enumerate(decisoes, 2):
        cortadas += C.linha(wt, r, [ordem[d["numero"]], d["processo"], data(d["data_referencia"]), (d["origem_data"] or "").capitalize(), d["tipo"], d["classe"], d["orgao_julgador"],
                                    "; ".join(sorted(set(termos_dec[d["id"]]))), d["ementa"], d["decisao"], "Abrir" if d["link"] else None], cols_t)
        if d["link"]:
            wt.cell(row=r, column=len(cols_t)).hyperlink = d["link"]
        wt.row_dimensions[r].height = 120
    wt.freeze_panes = "C2"
    wt.auto_filter.ref = f"A1:{get_column_letter(len(cols_t))}{len(decisoes) + 1}"

    w2 = wb.create_sheet(TESTE)
    cols_2 = [("Nº", 6, C.VERDE), ("Processo", 26, C.VERDE)] + [(n, w, C.AMARELO) for n, w, _ in CODIGOS]
    C.cabecalho(w2, cols_2)
    do_teste = [p for p in linhas if p["numero"] in teste]
    for r, p in enumerate(do_teste, 2):
        C.linha(w2, r, [ordem[p["numero"]], p["processo"]] + [None] * len(CODIGOS), cols_2)
        w2.row_dimensions[r].height = 30
    validar(w2, 3, len(do_teste))
    w2.freeze_panes = "C2"

    wc = wb.create_sheet("Concordância")
    wc["A1"] = "Concordância entre as duas codificações do teste"
    wc["A1"].font = Font(name=C.F, bold=True, size=11)
    for j, t in enumerate(("Campo", "Casos comparados", "Concordância"), 1):
        wc.cell(row=3, column=j, value=t).font = Font(name=C.F, bold=True, size=10)
    ini, fim = 9, 8 + len(do_teste)
    cab = [("Nº", 6, C.VERDE), ("Processo", 26, C.VERDE)]
    for campo in COMPARADOS:
        cab += [(f"{campo}: 1ª", 22, C.AZUL), (f"{campo}: 2ª", 22, C.AZUL), (f"{campo}: igual?", 9, C.AZUL)]
    for j, (nome, larg, cor) in enumerate(cab, 1):
        x = wc.cell(row=ini - 1, column=j, value=nome)
        x.font = Font(name=C.F, bold=True, color="FFFFFF", size=10)
        x.fill, x.alignment, x.border = C.HDR, C.TOPO, C.BORDA
        wc.column_dimensions[get_column_letter(j)].width = max(larg, 30 if j == 1 else larg)
    col_l = {n: get_column_letter(j) for j, (n, _, _) in enumerate(cols, 1)}
    col_2 = {n: get_column_letter(j) for j, (n, _, _) in enumerate(cols_2, 1)}
    for r, p in enumerate(do_teste, ini):
        vals = [ordem[p["numero"]], p["processo"]]
        for k, campo in enumerate(COMPARADOS):
            a, b, igual = (get_column_letter(3 + 3 * k + i) for i in range(3))
            busca_1 = f"INDEX(Leitura!${col_l[campo]}:${col_l[campo]},MATCH($B{r},Leitura!$E:$E,0))"
            busca_2 = f"INDEX('{TESTE}'!${col_2[campo]}:${col_2[campo]},MATCH($B{r},'{TESTE}'!$B:$B,0))"
            vals += [f'=IFERROR(IF({busca_1}="","",{busca_1}),"")', f'=IFERROR(IF({busca_2}="","",{busca_2}),"")', f'=IF(OR({a}{r}="",{b}{r}=""),"",IF({a}{r}={b}{r},"Sim","Não"))']
        for j, v in enumerate(vals, 1):
            x = wc.cell(row=r, column=j, value=v)
            x.font, x.border = Font(name=C.F, size=9), C.BORDA
    for k, campo in enumerate(COMPARADOS):
        igual = get_column_letter(5 + 3 * k)
        faixa = f"{igual}{ini}:{igual}{fim}"
        wc.cell(row=4 + k, column=1, value=campo).font = Font(name=C.F, size=10)
        wc.cell(row=4 + k, column=2, value=f'=COUNTIF({faixa},"Sim")+COUNTIF({faixa},"Não")').font = Font(name=C.F, size=10)
        x = wc.cell(row=4 + k, column=3, value=f'=IF(B{4 + k}=0,"",COUNTIF({faixa},"Sim")/B{4 + k})')
        x.font, x.number_format = Font(name=C.F, size=10, bold=True), "0%"
    wc.freeze_panes = f"C{ini}"

    wls = wb.create_sheet("Listas")
    for j, (rotulo, valores) in enumerate(LISTAS.values(), 1):
        wls.cell(row=1, column=j, value=rotulo).font = Font(name=C.F, bold=True, size=10)
        wls.column_dimensions[get_column_letter(j)].width = 40
        for i, v in enumerate(valores, 2):
            wls.cell(row=i, column=j, value=v).font = Font(name=C.F, size=10)

    wu.column_dimensions["A"].width = 28
    wu.column_dimensions["B"].width = 110
    info = [("Planilha de leitura", "Codificação dos processos do TRF1 segundo o livro de códigos da litigância climática (rascunho)."),
            ("Livro de códigos", LIVRO),
            ("Onde preencher", "Só nas colunas amarelas da aba Leitura (e da aba de teste, pela segunda pessoa). As colunas verdes vêm das fontes; as azuis são sugestões por regra."),
            ("Como ler", "Para cada linha da aba Leitura, filtre a aba Textos pelo mesmo Nº e leia todas as decisões do processo."),
            ("Ordem", "Primeiro os 50 casos marcados em \"No teste de 50 casos?\"; depois os grupos 1, 2 e 3; por último o grupo 4 (amostra)."),
            ("Teste", f"A segunda pessoa preenche a aba \"{TESTE}\" sem abrir as abas Leitura e Concordância. A aba Concordância compara os campos automaticamente."),
            ("Menus", "Os valores dos menus estão na aba Listas. Para incluir um valor, insira uma linha no meio da lista e atualize o livro de códigos."),
            ("Dados pessoais", "Nunca anotar nomes de pessoas físicas, CPF ou endereço. Nos trechos copiados, troque nomes por [parte]."),
            ("Grupos", "; ".join(f"{GRUPOS[g]}: {len(grupos[g]) if g < 4 else len(amostra)}" for g in GRUPOS) + f". Processos sem decisão no CJF não entram."),
            ("Sorteios", f"Amostra do grupo 4 ({N_AMOSTRA}) proporcional a cada tipo de ruído, e teste ({N_TESTE}) proporcional aos grupos 1 a 3. Semente fixa {SEMENTE}."),
            ("Textos longos", f"{cortadas} decisões excederam o limite de uma célula do Excel e foram cortadas; o texto completo está na base única e no documento aberto pelo link da aba Textos."),
            ("Data de geração", datetime.now().strftime("%d/%m/%Y %H:%M"))]
    for i, (k, v) in enumerate(info, 1):
        wu.cell(row=i, column=1, value=k).font = Font(name=C.F, bold=True, size=10)
        x = wu.cell(row=i, column=2, value=v)
        x.font, x.alignment = Font(name=C.F, size=10), C.TOPO
    wu["B2"].hyperlink = LIVRO
    r0 = len(info) + 2
    wu.cell(row=r0, column=1, value="Cores").font = Font(name=C.F, bold=True, size=10)
    for i, (cor, texto) in enumerate(((C.VERDE, "Dado das fontes (CJF, DataJud)"), (C.AZUL, "Sugestão por regra, a conferir"), (C.AMARELO, "Para preencher")), 1):
        wu.cell(row=r0 + i, column=1).fill = cor
        wu.cell(row=r0 + i, column=2, value=texto).font = Font(name=C.F, size=10)
    r0 += 5
    wu.cell(row=r0, column=1, value="Exemplo de linha preenchida (fictício)").font = Font(name=C.F, bold=True, size=10)
    for i, ((nome, _, _), v) in enumerate(zip(CODIGOS, EXEMPLO), 1):
        wu.cell(row=r0 + i, column=1, value=nome).font = Font(name=C.F, size=10)
        x = wu.cell(row=r0 + i, column=2, value=v or "(vazio: não há segunda dimensão)")
        x.font, x.fill = Font(name=C.F, size=10), C.AMARELO

    os.makedirs(SAIDA, exist_ok=True)
    wb.save(PLANILHA)
    print("Grupos:", {GRUPOS[g]: len(v) for g, v in sorted(grupos.items())})
    print("Amostra:", dict(Counter(p["subgrupo"] for p in amostra)), "| teste:", dict(Counter(GRUPOS[p["grupo"]] for p in do_teste)))
    print(f"Leitura: {len(linhas)} processos | Textos: {len(decisoes)} decisões ({cortadas} cortadas no Excel)")


if __name__ == "__main__":
    main()
