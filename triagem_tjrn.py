"""Triagem do TJRN ("contrato internacional"), pela leitura da ementa e do trecho em que o termo aparece. Chave: _id do registro."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
_ICMS = (T, "ICMS na importação em regime de admissão temporária — questão tributária")
TRIAGEM = {
    "Sj6KQI8BPQBUkQvWQumm": (S, "cobrança de sobre-estadia (demurrage); transporte marítimo; o termo vem em ementa citada — conferir o caso concreto"),
    "EkSlQY8BPQBUkQvWg0D3": _ICMS,
    "kxnWu5IBud4JRG-HyHJK": (C, "turma recursal; embargos da American Airlines; Convenção de Montreal x CDC em contrato internacional de transporte"),
    "ZhUou5IBud4JRG-Hcnco": _ICMS,
    "3BUqu5IBud4JRG-HDoCT": (T, "ICMS; locação de maquinário para poços de petróleo, admissão temporária — questão tributária"),
    "HEEmQY8BPQBUkQvWCszi": _ICMS,
    "K0SlQY8BPQBUkQvWhEDV": _ICMS,
    "_Rnbu5IBud4JRG-HrY-y": (S, "contrato internacional com cláusula de foro estrangeiro e mediação em Singapura; convenção de arbitragem; art. 25 do CPC"),
    "bhoRvJIBud4JRG-HvdiW": (C, "turma recursal; atraso de voo (Flybondi); competência concorrente da Justiça brasileira"),
    "kCBaWpoBzb6bNDu2tW-1": (T, "admissibilidade de recurso especial; só cita precedente do STJ sobre contratos internacionais de mútuo em inglês"),
    "pD0hmJoBzb6bNDu2lXAd": (S, "LaLiga Group; eleição de foro estrangeiro; cláusula não exclusiva; competência concorrente da Justiça brasileira"),
    "1EvE05wBzb6bNDu21R08": (T, "honorários advocatícios; cláusula carry forward descrita como instituto importado de contratos internacionais"),
}
