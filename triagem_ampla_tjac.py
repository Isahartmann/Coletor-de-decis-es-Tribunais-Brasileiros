"""Leitura das ementas da busca SEM aspas no TJAC (contrato internacional): fundo internacional pela ementa. Chave: cdAcordao."""
E1 = "Contrato internacional empresarial"
E2 = "Contrato internacional de consumo (transporte ou turismo internacional)"
E3 = "Elemento estrangeiro sem contrato internacional"
E4 = "Possível — conferir"
_VOO = (E2, "transporte aéreo internacional")
_PAC = (E2, "pacote de viagem internacional")
CLASSE = {
    "2483514": (E1, "agenciamento marítimo de exportação; cobrança de detention, handling e cancellation fee"),
    "23433": (E4, "licitação com recursos de financiamento internacional (Banco Mundial); diretrizes do financiador x Lei de Licitações"),
    "2464570": (E2, "transporte aéreo internacional; prevalência das Convenções de Varsóvia e Montreal; danos materiais"),
    "75132": (E4, "transporte aéreo de mercadoria; CDC x Convenções de Varsóvia e Montreal — conferir se o trecho é internacional"),
    "76880": (E2, "extravio de bagagem; aplicação da Convenção de Montreal"),
    "2488829": (E2, "cruzeiro marítimo internacional; força maior"),
    "2448371": (E4, "cruzeiro marítimo; embarque impedido; autoridades alfandegárias — conferir se o roteiro é internacional"),
    "2496444": (E2, "contrato de transporte aéreo internacional; acordo com um dos devedores solidários"),
    "2497677": (E2, "transporte aéreo nacional e internacional; codeshare; extravio de bagagem"),
    "90673": _VOO, "2434044": _VOO, "2427661": _VOO, "2430080": _VOO, "2431602": _VOO, "2445223": _VOO, "2447907": _VOO,
    "2453708": _VOO, "2458655": _VOO, "2461163": _VOO, "2473003": _VOO, "2474092": _VOO, "2486938": _VOO, "2492221": _VOO,
    "93548": _PAC, "94421": _PAC, "94376": _PAC, "94929": _PAC, "55095": _PAC,
    "22605": (E3, "pacote turístico; transtornos em país estrangeiro"),
    "102276": (E3, "voo doméstico; embarque negado por falta de visto para os EUA"),
    "2433681": (E3, "cheque estrangeiro não compensado; serviço bancário"),
    "2438450": (E3, "mandato outorgado no exterior para venda de imóvel"),
    "2487290": (E3, "empresa estrangeira (Facebook); lei brasileira aplicável"),
    "2507058": (E3, "conglomerado internacional (Meta); conta de WhatsApp"),
    "2512424": (E3, "licitação pública internacional; mandado de segurança"),
    "6692": (E3, "diploma de universidade estrangeira (Peru)"),
    "57005": (E3, "candidato estrangeiro em concurso"),
    "2440775": (E3, "investigação de ancestralidade de estrangeiro"),
    "4941": (E3, "leasing com correção pelo dólar"),
}
