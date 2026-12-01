"""
TJRS — coleta no mesmo modelo do TJPR/TJSP (uma pasta e uma planilha por conceito).

  Contrato internacional : busca  contratos internacionais  (sem aspas) na EMENTA
                           (como no link indicado pela pesquisa)
  Princípios UNIDROIT    : busca  unidroit  no INTEIRO TEOR (reproduz as 303 do levantamento)

Filtros: acórdãos e decisões monocráticas; data de julgamento de 01/01/2010 a 31/03/2026
(conferida também decisão a decisão).

Inteiro teor: o TJRS disponibiliza o arquivo original em Word (.doc); ele é guardado em
TJRS\\originais e convertido em PDF pelo Microsoft Word, sem alteração do conteúdo.
Processos do eproc só têm inteiro teor em HTML na tela do site: para eles não há arquivo
oficial para baixar, e isso é indicado na planilha (não se gera PDF a partir do texto).

Uso (dentro da pasta "programa"):   python coletor_tjrs2.py
"""
import csv
import json
import os
import re
import subprocess
import sys
import time
import urllib.parse
from datetime import datetime

import coletor_tjpr as P
import coletor_tjrs as R

sys.stdout.reconfigure(encoding="utf-8")
AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.abspath(os.path.join(AQUI, "..", "TJRS"))
DE, ATE = "01/01/2010", "31/03/2026"
INI, FIM = datetime(2010, 1, 1), datetime(2026, 3, 31)
CONJUNTOS = [
    {"chave": "contrato_internacional", "termo": "contratos internacionais", "campo": "ementa_completa",
     "pasta": "Contrato internacional", "planilha": "Decisoes_TJRS_CONTRATO_INTERNACIONAL.xlsx",
     "rotulo": "\"contrato internacional\"", "onde": "ementa"},
    {"chave": "principios_unidroit", "termo": "unidroit", "campo": "documento_text",
     "pasta": "Principios UNIDROIT", "planilha": "Decisoes_TJRS_PRINCIPIOS_UNIDROIT.xlsx",
     "rotulo": "Princípios UNIDROIT", "onde": "inteiro teor"},
]


def buscar(termo, campo):
    def pagina(n):
        if '"' in termo:
            campo_ = campo + "_aspas"
        else:
            campo_ = campo
        p = [("aba", "jurisprudencia"), ("realizando_pesquisa", "1"), ("pagina_atual", str(n)),
             ("q_palavra_chave", termo), ("conteudo_busca", campo_),
             ("filtroacordao", "acordao"), ("filtroMonocratica", "monocratica"),
             ("data_julgamento_de", DE), ("data_julgamento_ate", ATE),
             ("facet", "on"), ("wt", "json"), ("ordem", "desc"), ("start", "0")]
        corpo = urllib.parse.urlencode({"action": "consultas_solr_ajax", "metodo": "buscar_resultados",
                                        "parametros": urllib.parse.urlencode(p)}).encode()
        b, _ = R.pedir(R.AJAX, corpo)
        return json.loads(b.decode("utf-8", "replace"))
    primeira = pagina(1)
    total = primeira["response"]["numFound"]
    docs = list(primeira["response"]["docs"])
    for n in range(2, (total + 9) // 10 + 1):
        time.sleep(R.PAUSA)
        docs += pagina(n)["response"]["docs"]
    unicos = {}
    for d in docs:
        unicos.setdefault(str(d["cod_ementa"]), d)
    print(f"   {termo} ({campo}): o site informa {total}; {len(unicos)} únicas")
    return total, list(unicos.values())


def preparar(d):
    """Converte o registro do TJRS para os campos usados na planilha."""
    texto = R_limpa(d.get("documento_text") or "")
    em = d.get("ementa_completa")
    em = (em[0] if isinstance(em, list) and em else em) or ""
    cnj = re.search(r"\d{7}-\d{2}\.\d{4}\.8\.21\.\d{4}", texto)
    dj = d.get("data_julgamento")
    return {
        "id": str(d["cod_ementa"]), "orig": d,
        "processo": cnj.group(0) if cnj else str(d.get("numero_processo")),
        "numero_tjrs": str(d.get("numero_processo")),
        "tipo": "Acórdão" if d.get("tipo_documento") == "Acordao" else "Monocrática",
        "orgao": d.get("orgao_julgador") or "", "relator": d.get("nome_relator") or "",
        "comarca": d.get("origem") or "", "tribunal": d.get("nome_tribunal") or "",
        "data": datetime.strptime(dj[:10], "%Y-%m-%d") if dj else None,
        "publicacao": datetime.strptime(d["data_publicacao"][:10], "%Y-%m-%d") if d.get("data_publicacao") else None,
        "ementa": R_limpa(em), "integra": texto,
    }


def R_limpa(s):
    s = (s or "").replace("\xa0", " ").replace("\r", "")
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f�]", " ", s)


def baixar_doc(d):
    """Arquivo original do TJRS (.doc). Devolve o caminho ou None (eproc: só HTML na tela)."""
    o = d["orig"]
    arq = os.path.join(RAIZ, "originais", f"{d['id']}.doc")
    if os.path.exists(arq):
        return arq
    cod = o.get("cod_documento") or 0
    if not cod:
        return None
    url = R.DOC_URL.format(numero=o["numero_processo"], ano=o.get("ano_criacao", ""), codigo=cod)
    try:
        b, cab = R.pedir(url)
    except Exception as e:
        print(f"   {d['processo']}: erro ao baixar .doc ({e})")
        return None
    time.sleep(R.PAUSA)
    if b[:4] == b"\xd0\xcf\x11\xe0" or "msword" in (cab.get("Content-Type") or ""):
        with open(arq, "wb") as f:
            f.write(b)
        return arq
    return None


URL_HTML_OFICIAL = "https://www.tjrs.jus.br/novo/imprime-html-jurisprudencia"


def salvar_html_oficial(d, alvo):
    """Processos do eproc: salva a página que o próprio site do TJRS gera no botão "Inteiro teor"
    (mesmo envio que o site faz), sem nenhuma alteração."""
    if os.path.exists(alvo):
        return True
    texto = d["orig"].get("documento_text") or ""
    if not texto.strip():
        return False
    b, _ = R.pedir(URL_HTML_OFICIAL, urllib.parse.urlencode({"documento_html": texto, "enviar": "enviar"}).encode())
    time.sleep(R.PAUSA)
    with open(alvo, "wb") as f:
        f.write(b)
    return True


def montar(conj, docs, outros_ids, total_site):
    pasta = os.path.join(RAIZ, conj["pasta"])
    os.makedirs(os.path.join(pasta, "PDFs"), exist_ok=True)
    docs.sort(key=lambda d: (d["data"], d["id"]))
    pend, sem_arquivo = [], []
    for n, d in enumerate(docs, 1):
        d["n"] = n
        tipo_arq = "Acordao" if d["tipo"] == "Acórdão" else "Monocratica"
        d["arquivo"] = f"{n:03d}_TJRS_{tipo_arq}_{d['processo']}.pdf"
        alvo = os.path.join(pasta, "PDFs", d["arquivo"])
        doc = baixar_doc(d)
        if doc and not os.path.exists(alvo):
            pend.append((doc, alvo))
        if not doc:
            # eproc: o TJRS só oferece a página HTML do inteiro teor
            d["arquivo"] = d["arquivo"][:-4] + ".html"
            if not salvar_html_oficial(d, os.path.join(pasta, "PDFs", d["arquivo"])):
                sem_arquivo.append(d["processo"])
        P.analisar(d)
    if pend:
        mapa = os.path.join(RAIZ, "dados", f"mapa_{conj['chave']}.csv")
        with open(mapa, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["origem", "destino"])
            w.writerows(pend)
        print(f"   convertendo {len(pend)} arquivos .doc do TJRS em PDF (Word)...")
        subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        os.path.join(AQUI, "converter_pdf.ps1"), mapa], check=False)
    tr = sum(1 for d in docs if "Turma" in d["tribunal"] or "Turma Recursal" in d["orgao"])
    metodologia = [
        ("Tribunal", "Tribunal de Justiça do Rio Grande do Sul (TJRS)"),
        ("Fonte", "Pesquisa de Jurisprudência do TJRS — https://www.tjrs.jus.br/buscas/jurisprudencia/"),
        ("Conceito", conj["rotulo"]),
        ("Termo pesquisado", f"{conj['termo']} — sem aspas, no campo {conj['onde'].upper()}"),
        ("Tipos de decisão", "Acórdãos e decisões monocráticas"),
        ("Segredo de justiça", "Excluídas as decisões em segredo de justiça: somente acesso público."),
        ("Período", f"Data do julgamento de {DE} a {ATE} (filtro do site e conferência decisão a decisão)"),
        ("Total informado pelo site", total_site),
        ("Turmas Recursais", f"{tr} das {len(docs)} decisões são de Turmas Recursais (filtre pela coluna \"Órgão julgador\" se quiser excluí-las)."),
        ("Data da coleta", COLETA.get("em") or datetime.now().strftime("%d/%m/%Y %H:%M")),
        ("Inteiro teor", "Arquivo original disponibilizado pelo TJRS em Word (.doc), guardado em TJRS\\originais e convertido em PDF pelo Microsoft Word, sem alteração do conteúdo."),
        ("Numeração", "Ordem cronológica da data do julgamento (1 = mais antiga)."),
        ("Cores", "Verde = dado do TJRS. Azul = sugestão por regras de texto (conferir). Amarelo = para você."),
    ]
    if conj["chave"] == "contrato_internacional":
        metodologia[3] = ("Termos pesquisados", "União de três buscas: (1) contratos internacionais, SEM aspas, na EMENTA; "
                          "(2) \"contrato internacional\" e (3) \"contratos internacionais\", COM aspas (expressão exata), no INTEIRO TEOR. "
                          "Decisões encontradas por mais de uma busca aparecem uma só vez; a aba \"Origem da busca\" mostra por qual(is) busca(s) cada uma entrou.")
        metodologia.insert(4, ("Atenção ao termo", "Na busca (1), sem aspas, o site traz ementas que contêm as palavras \"contratos\" e \"internacionais\" (e variações), não necessariamente juntas. A coluna \"Nº de ocorrências de 'contrato internacional'\" mostra se a expressão aparece de fato no inteiro teor."))

    # classificação da triagem (planilha Triagem_TJRS_contrato_internacional.xlsx, lida com eventuais ajustes)
    triagem = {}
    arq_tri = os.path.join(pasta, "Triagem_TJRS_contrato_internacional.xlsx")
    if os.path.exists(arq_tri):
        import shutil, tempfile
        from openpyxl import load_workbook
        copia = os.path.join(tempfile.gettempdir(), "triagem_tjrs_copia.xlsx")
        try:
            shutil.copyfile(arq_tri, copia)
        except PermissionError:
            # planilha aberta no Excel: copiar antes pelo PowerShell (Copy-Item) para a pasta TEMP
            subprocess.run(["powershell", "-NoProfile", "-Command",
                            f"Copy-Item -LiteralPath '{arq_tri}' -Destination '{copia}' -Force"], check=False)
        for row in load_workbook(copia, read_only=True)["Triagem"].iter_rows(min_row=2, values_only=True):
            if row and row[0]:
                chave = (str(row[5]), row[3].strftime("%Y-%m-%d") if hasattr(row[3], "strftime") else str(row[3])[:10])
                triagem[chave] = (row[1], row[2], row[11])

    def aba_origem(wb):
        from openpyxl.styles import Alignment, Font
        ws = wb.create_sheet("Origem e triagem", 1)
        cols = [("Nº", 6), ("Processo", 26), ("Encontrada por", 46), ("Classificação (triagem)", 30),
                ("Observação (triagem)", 60), ("Sua conferência (triagem)", 16)]
        for j, (c, w) in enumerate(cols, 1):
            ws.cell(row=1, column=j, value=c).font = Font(name="Arial", bold=True, size=10)
            ws.column_dimensions["ABCDEF"[j - 1]].width = w
        for i, d in enumerate(docs, 2):
            cl, ob, conf = triagem.get((d["numero_tjrs"], d["data"].strftime("%Y-%m-%d")), ("", "", ""))
            for j, v in enumerate([d["n"], d["processo"], " + ".join(d.get("origem_busca", [])), cl, ob, conf], 1):
                c = ws.cell(row=i, column=j, value=v)
                c.font = Font(name="Arial", size=9)
                c.alignment = Alignment(vertical="top", wrap_text=True)
        ws.auto_filter.ref = f"A1:F{len(docs) + 1}"
        ws.freeze_panes = "C2"
    n_html = sum(1 for d in docs if d["arquivo"].endswith(".html"))
    if n_html:
        metodologia.append(("Processos do eproc", f"{n_html} decisões do eproc não têm arquivo para download no site do TJRS. Para elas foi salva, sem alteração, a página HTML que o próprio site gera no botão \"Inteiro teor\" (arquivos .html na pasta PDFs, abrem no navegador)."))
    if sem_arquivo:
        metodologia.append(("Sem inteiro teor", "Não foi possível obter o inteiro teor de: " + "; ".join(sem_arquivo)))
    P.planilha(conj, docs, outros_ids, os.path.join(pasta, conj["planilha"]), metodologia=metodologia,
               extra_abas=aba_origem if conj["chave"] == "contrato_internacional" else None)
    print(f"{conj['rotulo']}: {len(docs)} decisões | sem arquivo oficial: {len(sem_arquivo)} | Turmas Recursais: {tr}")


COLETA = {}


def main(sem_rede=False):
    """Coleta SOMENTE "contrato internacional". A pasta e a planilha do UNIDROIT do TJRS não são
    alteradas: a lista da busca UNIDROIT (dados\\busca_unidroit.json) é apenas lida, para marcar
    as decisões que aparecem nos dois conjuntos."""
    for p in ("originais", "dados"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    conj = CONJUNTOS[0]
    # Conjunto "contrato internacional" = união de três buscas
    buscas = [("contratos internacionais", "ementa_completa", "Ementa: contratos internacionais (sem aspas)"),
              ('"contrato internacional"', "documento_text", "Inteiro teor: \"contrato internacional\""),
              ('"contratos internacionais"', "documento_text", "Inteiro teor: \"contratos internacionais\"")]
    brutos, origem, totais = {}, {}, []
    arq_busca = os.path.join(RAIZ, "dados", f"busca_{conj['chave']}.json")
    if sem_rede:
        # refaz a planilha só com a busca já salva e os arquivos de originais\ (nenhum acesso ao site)
        salvo = json.load(open(arq_busca, encoding="utf-8"))
        buscas = []
    for termo, campo, rotulo in buscas:
        total, lista = buscar(termo, campo)
        totais.append(f"{rotulo}: {total}")
        for d in lista:
            k = str(d["cod_ementa"])
            brutos.setdefault(k, d)
            origem.setdefault(k, []).append(rotulo)
        time.sleep(R.PAUSA)
    if sem_rede:
        total, origem = salvo["total_site"], salvo["origem"]
        COLETA["em"] = salvo.get("coletado_em", "") + " (planilha refeita sem rede em " + datetime.now().strftime("%d/%m/%Y") + ")"
        brutos = {str(d["cod_ementa"]): d for d in salvo["docs"]}
    else:
        total = " | ".join(totais) + f" | união sem repetições: {len(brutos)}"
        with open(arq_busca, "w", encoding="utf-8") as f:
            json.dump({"buscas": buscas, "de": DE, "ate": ATE, "total_site": total, "origem": origem,
                       "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "docs": list(brutos.values())},
                      f, ensure_ascii=False)
    print("  ", total)
    docs = [preparar(d) for d in brutos.values()]
    for d in docs:
        d["origem_busca"] = origem[d["id"]]
    fora = [d["processo"] for d in docs if not d["data"] or not (INI <= d["data"] <= FIM)]
    if fora:
        print("   descartadas (fora do período):", fora)
    docs = [d for d in docs if d["data"] and INI <= d["data"] <= FIM]
    segredo = [d["processo"] for d in docs if d["orig"].get("ind_segredo_justica") == "S"]
    if segredo:
        print("   excluídas (segredo de justiça):", segredo)
    docs = [d for d in docs if d["orig"].get("ind_segredo_justica") != "S"]
    with open(os.path.join(RAIZ, "dados", "busca_unidroit.json"), encoding="utf-8") as f:
        ids_unidroit = {str(d["cod_ementa"]) for d in json.load(f)["docs"]}
    montar(conj, docs, ids_unidroit, total)
    print("Sobreposição com a busca UNIDROIT:", len({d["id"] for d in docs} & ids_unidroit))


def main_antigo():
    resultados = {}
    for conj in CONJUNTOS:
        total, brutos = buscar(conj["termo"], conj["campo"])
        with open(os.path.join(RAIZ, "dados", f"busca_{conj['chave']}.json"), "w", encoding="utf-8") as f:
            json.dump({"termo": conj["termo"], "campo": conj["campo"], "de": DE, "ate": ATE, "total_site": total,
                       "coletado_em": datetime.now().strftime("%d/%m/%Y %H:%M"), "docs": brutos}, f, ensure_ascii=False)
        docs = [preparar(d) for d in brutos]
        fora = [d["processo"] for d in docs if not d["data"] or not (INI <= d["data"] <= FIM)]
        if fora:
            print("   descartadas (fora do período):", fora)
        resultados[conj["chave"]] = (total, [d for d in docs if d["data"] and INI <= d["data"] <= FIM])
    ids = {k: {d["id"] for d in v[1]} for k, v in resultados.items()}
    for conj in CONJUNTOS:
        outro = [k for k in ids if k != conj["chave"]][0]
        total, docs = resultados[conj["chave"]]
        montar(conj, docs, ids[outro], total)
    print("Sobreposição entre os conjuntos:", len(ids["contrato_internacional"] & ids["principios_unidroit"]))


if __name__ == "__main__":
    main(sem_rede="--sem-rede" in sys.argv)
