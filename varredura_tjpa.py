"""TJPA: a busca do site não respeita aspas (procura as palavras soltas e para em 10.000).
Por isso este programa lê TODAS as decisões que contêm a palavra "internacional" (o site trata
singular e plural como a mesma palavra; ficam abaixo do limite: 6.434 acórdãos e 1.500 monocráticas
em 14/11/2026) e guarda, sem alteração, só aquelas cujo texto contém "contrato(s) internacional(is)"
ou "unidroit". Uso: python varredura_tjpa.py <saida.json>"""
import json, re, sys, time, urllib.request
from datetime import datetime

B = 'https://jurisprudencia.tjpa.jus.br/bff/api/decisoes/buscar'
saida = sys.argv[1]
FRASE = re.compile(r'contratos?\s+internaciona(?:l|is)|unidroit', re.I)
TIPOS = ["acórdão", "decisão monocrática"]


def busca(tipo, pagina):
    corpo = {"query": "internacional", "queryType": "free", "queryScope": "inteiroTeor", "tipo": [tipo],
             "page": pagina, "size": 100, "sortBy": "relevancia", "sortOrder": "desc"}
    for tent in range(5):
        try:
            r = urllib.request.Request(B, data=json.dumps(corpo).encode(),
                                       headers={'Content-Type': 'application/json', 'User-Agent': 'Mozilla/5.0'})
            d = json.load(urllib.request.urlopen(r, timeout=240))
            return d.get('data', d)
        except Exception as e:
            print('erro', tipo, pagina, e, flush=True); time.sleep(15 * (tent + 1))
    raise SystemExit('falhou: %s página %d' % (tipo, pagina))


achados, lidos, totais = {}, set(), {}
for tipo in TIPOS:
    pagina = 0
    while True:
        x = busca(tipo, pagina)
        totais[tipo] = x['totalElements']
        for d in x['content']:
            lidos.add(d['id'])
            txt = (d.get('textopuro') or '') + ' ' + (d.get('ementatextopuro') or '') + ' ' + (d.get('textooriginal') or '')
            if FRASE.search(re.sub(r'<[^>]+>', ' ', txt)):
                achados[d['id']] = d
        print(tipo, pagina, '/', x['totalPages'], 'lidos', len(lidos), 'com a expressão', len(achados), flush=True)
        pagina += 1
        if not x['content'] or pagina >= x['totalPages']:
            break
        time.sleep(0.5)

json.dump({'coletado_em': datetime.now().isoformat(timespec='seconds'), 'consulta': 'internacional (inteiro teor)',
           'totais_informados': totais, 'ids_lidos': len(lidos), 'decisoes': list(achados.values())},
          open(saida, 'w', encoding='utf-8'), ensure_ascii=False)
print('FIM', totais, len(lidos), len(achados))
