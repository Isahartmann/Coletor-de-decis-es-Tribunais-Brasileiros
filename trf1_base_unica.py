"""
TRF1: une a coleta por assunto da TPU (TRF1/dados) e a coleta por termo (TRF1/Busca por termos/dados) em uma base única por processo.

A chave é o número CNJ. Processos que só apareceram na busca por termo têm os dados completados no DataJud (classe, assuntos, graus, movimentos).
Os de Minas Gerais não encontrados no índice do TRF1 são procurados no do TRF6, com o mesmo número.
Nada é publicado: grava apenas em ..\\TRF1\\Base unica (base_trf1.sqlite, pasta csv e Base_TRF1_processos.xlsx).
Respostas do DataJud ficam em ..\\TRF1\\Base unica\\brutos (já baixadas não são refeitas).
Uso (dentro da pasta "programa"):   python trf1_base_unica.py
"""
import csv
import http.client
import json
import os
import re
import sqlite3
import sys
import time
import urllib.error
import urllib.request
from collections import Counter, defaultdict
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import coletor_trf1 as C
import coletor_trf1_termos as T
import trf1_busca as B

sys.stdout.reconfigure(encoding="utf-8")
RAIZ_TPU = C.RAIZ_TPU
SAIDA = os.path.join(B.RAIZ, "Base unica")
PLANILHA = os.path.join(SAIDA, "Base_TRF1_processos.xlsx")
SO_RUIDO = {"Carbono", "Sustentabilidade"}  # termos que aparecem muito em temas alheios ao clima
LOTE = 25  # lotes maiores estouram o tempo limite do DataJud quando o servidor está lento
DATAJUD_TRF6 = B.DATAJUD.replace("api_publica_trf1", "api_publica_trf6")


def conserta(s):
    # o CJF entrega alguns caracteres de Windows-1252 como códigos de controle (travessões, aspas curvas)
    return re.sub("[\x80-\x9f]", lambda m: m.group().encode("latin-1").decode("cp1252", "ignore"), s or "")


def iso(s):
    d = C.data(s)
    return d.strftime("%Y-%m-%d") if d else None


def iso_datajud(s):
    n = re.sub(r"\D", "", s or "")[:8]
    return f"{n[:4]}-{n[4:6]}-{n[6:]}" if len(n) == 8 else None


def numero_de(d):
    return d.get("numero") or B.so_digitos(d["processo"]) or "sem_numero_" + d["id"][:12]


def ler(arq):
    return json.load(open(arq, encoding="utf-8"))


def carregar():
    decisoes, coletas, numeros, excluidas = {}, set(), set(), Counter()
    for chave, (codigo, _) in B.BUSCAS.items():
        c = ler(os.path.join(RAIZ_TPU, "dados", f"lista_{chave}.json"))
        numeros |= {s["numero"] for s in c["sem_decisao"]}
        for d in c["docs"]:
            d["numero"] = numero_de(d)
            decisoes.setdefault(d["id"], d)
            coletas.add((d["id"], "TPU", str(codigo), None))
    for chave, conj in T.CONJUNTOS.items():
        for d in ler(os.path.join(T.RAIZ, "dados", f"lista_{chave}.json"))["docs"]:
            T.analisar(d, conj["regex"], chave)
            if d["n_termo"]:
                d["numero"] = numero_de(d)
                decisoes.setdefault(d["id"], d)
                coletas.add((d["id"], "Termo", conj["rotulo"], 1))
            else:
                excluidas[conj["rotulo"]] += 1
    numeros |= {d["numero"] for d in decisoes.values()}
    return decisoes, sorted(coletas, key=str), numeros, excluidas


def pedir_com_calma(url, corpo, headers):
    # respeita o limite do DataJud: em "excesso de pedidos" (429) espera o tempo indicado pelo servidor, e no mínimo 5 minutos
    for i in range(12):
        try:
            req = urllib.request.Request(url, data=json.dumps(corpo).encode(), headers=headers)
            with urllib.request.urlopen(req, timeout=120) as r:
                return json.loads(r.read().decode("utf-8", "replace"))
        except urllib.error.HTTPError as e:
            indicado = e.headers.get("Retry-After") or ""
            espera = max(int(indicado) if indicado.isdigit() else 0, 300) if e.code == 429 else 60 * (i + 1)
            print(f"   (DataJud respondeu {e.code}; aguardando {espera} s)", flush=True)
        except (OSError, http.client.HTTPException, json.JSONDecodeError) as e:
            espera = 60 * (i + 1)
            print(f"   (falha de conexão: {e}; aguardando {espera} s)", flush=True)
        time.sleep(espera)
    raise RuntimeError("o DataJud não respondeu; rode de novo mais tarde (o progresso está salvo)")


def completar(url, nome_arq, numeros):
    arq = os.path.join(SAIDA, "brutos", nome_arq)
    extra = ler(arq) if os.path.exists(arq) else {}
    faltam = sorted(n for n in numeros if n not in extra)
    if faltam:
        headers = {**B.HEADERS, "Authorization": "APIKey " + B.chave_publica(), "Content-Type": "application/json"}
    for i in range(0, len(faltam), LOTE):
        lote = faltam[i:i + LOTE]
        hits = pedir_com_calma(url, {"size": 10 * LOTE, "query": {"terms": {"numeroProcesso.keyword": lote}}}, headers)["hits"]["hits"]
        if len(hits) == 10 * LOTE:
            print("   ATENÇÃO: lote atingiu o limite de registros", flush=True)
        extra.update((n, []) for n in lote)
        for h in hits:
            extra[h["_source"]["numeroProcesso"]].append(h["_source"])
        with open(arq + ".tmp", "w", encoding="utf-8") as f:  # o arquivo anterior só é trocado depois de gravado por inteiro
            json.dump(extra, f, ensure_ascii=False)
        os.replace(arq + ".tmp", arq)
        print(f"   DataJud: {min(i + LOTE, len(faltam))}/{len(faltam)} processos", flush=True)
        time.sleep(15)
    return extra


def dados_datajud(numeros):
    registros = defaultdict(dict)
    for chave in B.BUSCAS:
        for p in ler(os.path.join(RAIZ_TPU, "dados", f"processos_{chave}.json"))["docs"]:
            registros[p["numeroProcesso"]][p["id"]] = p
    os.makedirs(os.path.join(SAIDA, "brutos"), exist_ok=True)
    def guardar(extra):
        for n, lista in extra.items():
            for p in lista:
                registros[n][p["id"]] = p
    guardar(completar(B.DATAJUD, "datajud_complemento.json", [n for n in numeros if len(n) == 20 and n not in registros]))
    # Minas Gerais passou ao TRF6 em 2022: parte dos processos está no índice desse tribunal, com o número antigo
    guardar(completar(DATAJUD_TRF6, "datajud_trf6.json", [n for n in numeros if n[16:18] == "38" and n not in registros]))
    return {n: list(v.values()) for n, v in registros.items()}


def juntar(valores):
    return "; ".join(sorted({v for v in valores if v}))


def verifica_anotacoes():
    if not os.path.exists(PLANILHA):
        return
    ws = load_workbook(PLANILHA)["Processos"]
    col = [c.column for c in ws[1] if c.value == "Observações da pesquisa"][0]
    if any(ws.cell(row=r, column=col).value for r in range(2, ws.max_row + 1)):
        sys.exit("A planilha tem anotações na coluna \"Observações da pesquisa\": copie-as antes de gerar a base de novo.")


TABELAS = {
    "processos": """numero TEXT PRIMARY KEY, processo TEXT, no_datajud INTEGER, graus TEXT, classes TEXT, orgaos_julgadores TEXT, data_ajuizamento TEXT, sistemas TEXT, nivel_sigilo INTEGER,
                    assuntos_tpu TEXT, tem_10110 INTEGER, tem_15008 INTEGER, tem_10119 INTEGER, no_ramo_10110 INTEGER, coleta_tpu TEXT, coleta_termo TEXT, termos_no_texto TEXT,
                    n_decisoes INTEGER, n_decisoes_periodo INTEGER, primeira_decisao TEXT, ultima_decisao TEXT, provavel_ruido INTEGER, tribunal_datajud TEXT""",
    "decisoes": """id TEXT PRIMARY KEY, numero TEXT REFERENCES processos(numero), processo TEXT, tipo TEXT, classe TEXT, relator TEXT, orgao_julgador TEXT, data_decisao TEXT, data_publicacao TEXT,
                   fonte_publicacao TEXT, no_periodo INTEGER, ementa TEXT, decisao TEXT, link TEXT, data_referencia TEXT, origem_data TEXT""",
    "coletas": "decisao_id TEXT REFERENCES decisoes(id), tipo_coleta TEXT, criterio TEXT, termo_no_texto INTEGER",
    "decisao_termos": "decisao_id TEXT REFERENCES decisoes(id), termo TEXT, n_ocorrencias INTEGER, onde TEXT, contexto_sugerido TEXT",
    "assuntos": "numero TEXT REFERENCES processos(numero), codigo INTEGER, nome TEXT",
    "movimentos": "numero TEXT REFERENCES processos(numero), grau TEXT, data_hora TEXT, codigo INTEGER, nome TEXT",
}
DICIONARIO = [
    ("processos", "numero", "Número CNJ só com dígitos (chave da base)"), ("processos", "processo", "Número CNJ formatado"), ("processos", "no_datajud", "1 = o processo foi encontrado no DataJud"), ("processos", "tribunal_datajud", "Índice do DataJud em que o processo foi encontrado (TRF1 ou TRF6, este para processos de Minas Gerais)"),
    ("processos", "graus / classes / orgaos_julgadores / sistemas", "Valores do DataJud; mais de um quando há registros em graus diferentes"), ("processos", "data_ajuizamento", "Data mais antiga informada pelo DataJud (AAAA-MM-DD)"),
    ("processos", "nivel_sigilo", "Maior nível de sigilo informado pelo DataJud"), ("processos", "assuntos_tpu", "Códigos e nomes dos assuntos da TPU no DataJud"),
    ("processos", "tem_10110 / tem_15008 / tem_10119", "1 = o processo tem esse assunto exato no DataJud"), ("processos", "no_ramo_10110", "1 = tem algum assunto da árvore de Direito Ambiental (SGT/CNJ)"),
    ("processos", "coleta_tpu / coleta_termo", "Coletas em que alguma decisão ou o próprio processo apareceu"), ("processos", "termos_no_texto", "Termos encontrados no texto das decisões do processo"),
    ("processos", "n_decisoes / n_decisoes_periodo", "Decisões na base / com data de referência entre 01/01/2010 e 31/03/2026"), ("processos", "provavel_ruido", "Sugestão: 1 = fora do ramo 10110 e só com \"carbono\" ou \"sustentabilidade\" em contexto alheio ao clima (FIES, agente químico, finanças)"),
    ("decisoes", "id", "Identificador da decisão no CJF"), ("decisoes", "data_decisao", "Data do julgamento informada pelo CJF; vazia quando o CJF não a informa"), ("decisoes", "data_referencia / origem_data", "Data usada na análise: a do julgamento ou, se ela faltar, a da publicação; origem_data indica qual das duas"),
    ("decisoes", "no_periodo", "1 = data de referência entre 01/01/2010 e 31/03/2026; 0 = fora ou sem data"), ("decisoes", "ementa / decisao", "Texto publicado pelo CJF. Acórdãos: ementa e dispositivo, sem o voto"),
    ("coletas", "tipo_coleta / criterio", "TPU com o código, ou Termo com o termo pesquisado"), ("coletas", "termo_no_texto", "1 = o termo pesquisado está no texto; vazio na coleta por TPU"),
    ("decisao_termos", "termo / n_ocorrencias / onde", "Cada termo procurado em todas as decisões da base, inclusive as da coleta por TPU"), ("decisao_termos", "contexto_sugerido", "Sugestão por regras de texto; só para Carbono e Sustentabilidade"),
    ("assuntos", "codigo / nome", "Assuntos da TPU do processo no DataJud"), ("movimentos", "grau / data_hora / codigo / nome", "Movimentos processuais do DataJud"),
]


def main():
    verifica_anotacoes()
    decisoes, coletas, numeros, excluidas = carregar()
    print(f"{len(decisoes)} decisões, {len(numeros)} processos", flush=True)
    registros = dados_datajud(numeros)
    ramo = {n["codigo"] for n in ler(os.path.join(RAIZ_TPU, "dados", "subassuntos_10110.json"))["nos"]}

    termos_por_decisao, linhas_termos = defaultdict(list), []
    for d in decisoes.values():
        d["ementa"], d["decisao"] = conserta(d["ementa"]), conserta(d["decisao"])
        for chave, conj in T.CONJUNTOS.items():
            T.analisar(d, conj["regex"], chave)
            if d["n_termo"]:
                ctx = d["contexto"] if chave in T.COM_CONTEXTO else None
                linhas_termos.append((d["id"], conj["rotulo"], d["n_termo"], d["onde"], ctx))
                termos_por_decisao[d["id"]].append((conj["rotulo"], ctx))
    criterios = defaultdict(lambda: defaultdict(set))
    for dec_id, tipo, criterio, _ in coletas:
        criterios[decisoes[dec_id]["numero"]][tipo].add(criterio)
    for chave, (codigo, _) in B.BUSCAS.items():
        for s in ler(os.path.join(RAIZ_TPU, "dados", f"lista_{chave}.json"))["sem_decisao"]:
            criterios[s["numero"]]["TPU"].add(str(codigo))
    por_processo = defaultdict(list)
    for d in decisoes.values():
        d["data_iso"] = iso(d["data_julgamento"])
        d["data_ref"] = d["data_iso"] or iso(d["data_publicacao"])  # sem data de julgamento, vale a da publicação
        d["origem_data"] = ("julgamento" if d["data_iso"] else "publicação") if d["data_ref"] else None
        d["no_periodo"] = int(not T.fora_periodo({"data": C.data(d["data_julgamento"]) or C.data(d["data_publicacao"])}))
        por_processo[d["numero"]].append(d)

    processos, assuntos, movimentos = [], set(), []
    for n in sorted(numeros):
        regs = registros.get(n, [])
        pares = {(a.get("codigo"), (a.get("nome") or "").strip()) for p in regs for a in B.achatar(p.get("assuntos"))}
        codigos = {c for c, _ in pares}
        assuntos |= {(n, c, nome) for c, nome in pares}
        for p in regs:
            movimentos += [(n, p.get("grau"), m.get("dataHora"), m.get("codigo"), m.get("nome")) for m in B.achatar(p.get("movimentos"))]
        ds = por_processo.get(n, [])
        hits = [t for d in ds for t in termos_por_decisao.get(d["id"], [])]
        datas = sorted(d["data_ref"] for d in ds if d["data_ref"])
        no_ramo = bool(codigos & ramo)
        ruido = bool(hits) and not no_ramo and {t for t, _ in hits} <= SO_RUIDO and all(c != T.OUTRO for _, c in hits)
        formatado = B.formatar(n) if len(n) == 20 else (ds[0]["processo"] if ds else n)
        aj = sorted(x for x in (iso_datajud(p.get("dataAjuizamento")) for p in regs) if x)
        processos.append((n, formatado, int(bool(regs)), juntar(p.get("grau") for p in regs), juntar((p.get("classe") or {}).get("nome") for p in regs),
                          juntar((p.get("orgaoJulgador") or {}).get("nome") for p in regs), aj[0] if aj else None, juntar((p.get("sistema") or {}).get("nome") for p in regs),
                          max([p.get("nivelSigilo") or 0 for p in regs], default=None), "; ".join(f"{c} - {nome}" for c, nome in sorted(pares, key=str)),
                          int(10110 in codigos), int(15008 in codigos), int(10119 in codigos), int(no_ramo), juntar(criterios[n]["TPU"]), juntar(criterios[n]["Termo"]), juntar(t for t, _ in hits),
                          len(ds), sum(d["no_periodo"] for d in ds), datas[0] if datas else None, datas[-1] if datas else None, int(ruido), juntar(p.get("tribunal") or "TRF1" for p in regs)))
    linhas_dec = [(d["id"], d["numero"], d["processo"], d["tipo"], d["classe"], d["relator"], d["orgao"], d["data_iso"], iso(d["data_publicacao"]), d["fonte_publicacao"], d["no_periodo"],
                   d["ementa"], d["decisao"], d["link"], d["data_ref"], d["origem_data"]) for d in sorted(decisoes.values(), key=lambda x: (x["data_ref"] or "", x["processo"]))]
    conteudo = {"processos": processos, "decisoes": linhas_dec, "coletas": coletas, "decisao_termos": linhas_termos, "assuntos": sorted(assuntos, key=str), "movimentos": movimentos}

    os.makedirs(os.path.join(SAIDA, "csv"), exist_ok=True)
    banco = os.path.join(SAIDA, "base_trf1.sqlite")
    if os.path.exists(banco):
        os.remove(banco)
    con = sqlite3.connect(banco)
    for nome, colunas in TABELAS.items():
        con.execute(f"CREATE TABLE {nome} ({colunas})")
        nomes = [c.strip().split()[0] for c in colunas.split(",")]
        con.executemany(f"INSERT INTO {nome} VALUES ({','.join('?' * len(nomes))})", conteudo[nome])
        with open(os.path.join(SAIDA, "csv", f"{nome}.csv"), "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(nomes)
            w.writerows(conteudo[nome])
    for t, c in (("decisoes", "numero"), ("coletas", "decisao_id"), ("decisao_termos", "decisao_id"), ("assuntos", "numero"), ("movimentos", "numero")):
        con.execute(f"CREATE INDEX idx_{t}_{c} ON {t}({c})")
    con.commit()
    con.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Processos"
    cols = [("Processo", 26, C.VERDE), ("No DataJud?", 8, C.VERDE), ("Tribunal no DataJud", 9, C.VERDE), ("Grau", 9, C.VERDE), ("Classe", 28, C.VERDE), ("Órgão julgador", 26, C.VERDE), ("Ajuizamento", 11, C.VERDE), ("Assuntos TPU", 50, C.VERDE),
            ("Tem 10110?", 8, C.VERDE), ("Tem 15008?", 8, C.VERDE), ("Tem 10119?", 8, C.VERDE), ("No ramo Direito Ambiental?", 9, C.VERDE), ("Veio da coleta por TPU", 14, C.VERDE), ("Veio da coleta por termo", 30, C.VERDE),
            ("Termos no texto das decisões", 30, C.AZUL), ("Nº de decisões", 8, C.VERDE), ("Decisões no período", 8, C.VERDE), ("Primeira decisão", 11, C.VERDE), ("Última decisão", 11, C.VERDE),
            ("Provável ruído (sugestão)", 9, C.AZUL), ("Observações da pesquisa", 30, C.AMARELO)]
    C.cabecalho(ws, cols)
    sim = lambda v: "Sim" if v else "Não"
    for r, p in enumerate(processos, 2):
        C.linha(ws, r, [p[1], sim(p[2]), p[22], p[3], p[4], p[5], p[6], p[9], sim(p[10]), sim(p[11]), sim(p[12]), sim(p[13]), p[14], p[15], p[16], p[17], p[18], p[19], p[20], sim(p[21]), None], cols)
        ws.row_dimensions[r].height = 30
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(processos) + 1}"

    resumo = [("Processos", len(processos)), ("Encontrados no DataJud", sum(p[2] for p in processos)), ("Encontrados no índice do TRF6", sum("TRF6" in p[22] for p in processos)), ("Só na coleta por TPU", sum(bool(p[14]) and not p[15] for p in processos)), ("Só na coleta por termo", sum(bool(p[15]) and not p[14] for p in processos)),
              ("Nas duas coletas", sum(bool(p[14]) and bool(p[15]) for p in processos)), ("Com número CNJ inválido", sum(len(p[0]) != 20 for p in processos)), ("Provável ruído (sugestão)", sum(p[21] for p in processos)),
              ("Fora do ramo e sem ruído, com termo no texto", sum(not p[13] and not p[21] and bool(p[16]) for p in processos)), ("Decisões", len(linhas_dec)), ("Decisões no período", sum(d[10] for d in linhas_dec)), ("Decisões datadas pela publicação", sum(d[15] == "publicação" for d in linhas_dec)),
              ("Resultados sem o termo no texto, excluídos", sum(excluidas.values())), ("Movimentos", len(movimentos))]
    wr = wb.create_sheet("Resumo")
    wr.column_dimensions["A"].width = 50
    for i, (k, v) in enumerate(resumo, 1):
        wr.cell(row=i, column=1, value=k).font = Font(name=C.F, size=10)
        wr.cell(row=i, column=2, value=v).font = Font(name=C.F, size=10, bold=True)
    wd = wb.create_sheet("Dicionário de dados")
    for j, (t, w) in enumerate((("Tabela", 16), ("Campo", 44), ("Descrição", 100)), 1):
        wd.cell(row=1, column=j, value=t).font = Font(name=C.F, bold=True, size=10)
        wd.column_dimensions[get_column_letter(j)].width = w
    for r, linha in enumerate(DICIONARIO, 2):
        for j, v in enumerate(linha, 1):
            wd.cell(row=r, column=j, value=v).font = Font(name=C.F, size=10)
    wm = wb.create_sheet("Metodologia")
    wm.column_dimensions["A"].width = 30
    wm.column_dimensions["B"].width = 100
    info = [("Situação", "Base de trabalho local. NÃO publicada."), ("Unidade", "Processo, identificado pelo número CNJ. A base completa, com o texto das decisões, está em base_trf1.sqlite e na pasta csv."),
            ("Fontes", "API Pública do DataJud/CNJ (processos, assuntos, movimentos), índice do TRF1 e, para processos de Minas Gerais não encontrados nele, índice do TRF6; Jurisprudência Unificada do CJF, base TRF1 (decisões)."),
            ("Coleta por TPU", "Códigos exatos 10110, 15008 e 10119 no DataJud; decisões procuradas pelo número do processo."),
            ("Coleta por termo", "; ".join(c["rotulo"] for c in T.CONJUNTOS.values()) + ". Só entram resultados com o termo no texto."),
            ("Data de referência", "Data do julgamento; quando o CJF não a informa, data da publicação (coluna origem_data da tabela decisoes). O período é aplicado sobre essa data."),
            ("Limites", "O CJF não traz o inteiro teor: nos acórdãos há a ementa e o dispositivo. Sentenças de 1º grau em regra não constam. Processos sem decisão localizada permanecem na base, com zero decisões."),
            ("Antes de publicar", "Verificar os itens 3.8 e 3.9 do Termo de Uso da API do DataJud e tratar dados pessoais (LGPD), em especial nos casos criminais."),
            ("Provável ruído", "Sugestão por regras de texto, a conferir na leitura."), ("Data de geração", datetime.now().strftime("%d/%m/%Y %H:%M"))]
    for i, (k, v) in enumerate(info, 1):
        wm.cell(row=i, column=1, value=k).font = Font(name=C.F, bold=True, size=10)
        x = wm.cell(row=i, column=2, value=v)
        x.font = Font(name=C.F, size=10)
        x.alignment = C.TOPO
    wb.save(PLANILHA)
    for k, v in resumo:
        print(f"{k}: {v}")
    print("Excluídos por termo:", dict(excluidas))


if __name__ == "__main__":
    main()
