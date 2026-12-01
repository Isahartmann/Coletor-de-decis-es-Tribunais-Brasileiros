"""
TRF1 (Jurisprudência Unificada do CJF, https://jurisprudencia.cjf.jus.br/?tribunal=trf1): pesquisa os termos e grava a lista de resultados em
..\\TRF1\\Busca por termos\\dados\\lista_<conjunto>.json, no formato lido por coletor_trf1_termos.py.

Os textos cortados pela pesquisa são completados pelo recurso "ver mais" do site. Respostas brutas ficam em ..\\TRF1\\Busca por termos\\originais.
Se a execução for interrompida, basta rodar de novo: o que já foi baixado não é refeito.
Uso (dentro da pasta "programa"):   python trf1_busca_termos.py
"""
import json
import os
import time
from datetime import datetime

import trf1_busca as B

RAIZ = os.path.join(B.RAIZ, "Busca por termos")
BUSCAS = {"mercado_carbono": '"mercado de carbono"', "carbono": "carbono", "sustentabilidade": "sustentabilidade", "greenwashing": "greenwashing",
          "gestao_florestas": '"gestão de florestas públicas"', "redd": '"REDD+"',
          "mudanca_climatica": '"mudanças climáticas"', "mudanca_clima": '"mudança do clima"', "aquecimento_global": '"aquecimento global"', "emergencia_climatica": '"emergência climática"',
          "gee": '"gases de efeito estufa"', "credito_carbono": '"créditos de carbono"', "dano_climatico": '"dano climático"', "acordo_paris": '"Acordo de Paris"',
          "lei_12187": '"12.187"', "fundo_clima": '"Fundo Clima"'}
PESQUISA = "Jurisprudência Unificada do CJF, filtro Tribunal = TRF 1ª Região, busca textual, sem filtro de data; acórdãos e decisões monocráticas"
ORDEM = [{"field": "DATA_PUBLICACAO", "direction": "desc"}]  # ordem fixa, para as páginas não mudarem durante a leitura


def listar(termo):
    achados, pagina, total = {}, 1, None
    while True:
        corpo = {"query": termo, "filters": {"TRIBUNAL": ["TRF1"]}, "sort": ORDEM, "page_size": 100, "current_page": pagina, "process_number": None}
        res = B.pedir(B.CJF, corpo, B.CJF_HEADERS)["results"]
        total = res["total"]["value"]
        achados.update((h["_id"], h) for h in res["hits"])
        time.sleep(B.PAUSA)
        if not res["hits"] or pagina * 100 >= total:
            break
        pagina += 1
    if len(achados) != total:
        print(f"   ATENÇÃO: {termo}: o site informa {total}, foram lidos {len(achados)}", flush=True)
    return total, list(achados.values())


def main():
    for p in ("dados", "originais"):
        os.makedirs(os.path.join(RAIZ, p), exist_ok=True)
    for chave, termo in BUSCAS.items():
        arq = os.path.join(RAIZ, "originais", f"termo_{chave}.json")
        if os.path.exists(arq):
            guardado = json.load(open(arq, encoding="utf-8"))
        else:
            coletado = datetime.now().strftime("%d/%m/%Y %H:%M")
            total, hits = listar(termo)
            guardado = {"coletado_em": coletado, "total": total, "hits": hits}
            with open(arq, "w", encoding="utf-8") as f:
                json.dump(guardado, f, ensure_ascii=False)
        hits = guardado["hits"]
        cortados = sum(any(h["_source"].get(c + "_TRUNCADA") for c in ("EMENTA", "DECISAO", "INTEIRO_TEOR")) for h in hits)
        print(f"{termo}: {guardado['total']} no site, {len(hits)} lidos, {cortados} textos a completar", flush=True)
        for i in range(0, len(hits), 25):
            if B.completar(hits[i:i + 25]):
                with open(arq, "w", encoding="utf-8") as f:
                    json.dump(guardado, f, ensure_ascii=False)
                print(f"   {min(i + 25, len(hits))}/{len(hits)}", flush=True)
        docs = [B.registro(h, B.so_digitos(h["_source"].get("PROCESSO_CITACAO"))) for h in hits]
        with open(os.path.join(RAIZ, "dados", f"lista_{chave}.json"), "w", encoding="utf-8") as f:
            json.dump({"chave": chave, "termo": termo, "pesquisa": PESQUISA, "total_site": guardado["total"], "coletado_em": guardado["coletado_em"], "docs": docs}, f, ensure_ascii=False, indent=0)
        print(f"{termo}: concluído, {len(docs)} decisões", flush=True)


if __name__ == "__main__":
    main()
