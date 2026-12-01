"""Triagem do TJCE ("contrato internacional"), pela leitura da ementa e do trecho em que o termo aparece. Chave: cdAcordao."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
_ICMS = (T, "ICMS na importação em regime de admissão temporária — questão tributária")
TRIAGEM = {
    "899299": (S, "compra e venda internacional; letra de câmbio; moeda estrangeira; teoria da imprevisão afastada. Só a ementa disponível"),
    "3061751": (S, "compra e venda internacional de equipamento médico (Philips); cláusula de foro de eleição"),
    "3075352": (T, "rescisão contratual; o termo vem em ementa citada, sobre promessa de compra e venda de ações — conferir o caso concreto"),
    "3083020": (T, "duplicata e protesto; cláusula FOB; só cita precedente sobre contrato internacional — conferir o caso concreto"),
    "3141671": (S, "arrendamento mercantil internacional de equipamento médico; dólar; CDC e variação cambial"),
    "3293636": (S, "American Airlines; convenção de arbitragem em contrato de adesão; falta de anuência expressa do aderente"),
    "3413894": (S, "admissibilidade de recurso no mesmo caso da American Airlines; arbitragem em contrato de adesão"),
    "3299984": _ICMS,
    "3303219": (S, "Banco do Brasil invoca eleição de foro exclusivo estrangeiro (art. 25 do CPC) — conferir o caso concreto"),
    "3315877": (T, "embargos no caso do ICMS; menciona contratos internacionais de afretamento de embarcações — questão tributária"),
    "3339252": (S, "transporte marítimo; ação regressiva da seguradora; cláusula de eleição de foro inaplicável à sub-rogada"),
    "3373286": (S, "Nuteral x DMV International; cláusula de eleição de jurisdição dos Países Baixos; preclusão"),
    "3393928": (T, "seguro de transporte de insumos; só cita precedente sobre CDC em contrato internacional de transporte — conferir o caso concreto"),
    "3415055": (S, "embargos no caso do transporte marítimo; responsabilidade do agente marítimo"),
    "3573437": _ICMS,
    "3618032": (T, "agravo sobre jogo e aposta; a parte só cita o art. 25 do CPC"),
    "3676924": (S, "preliminar de incompetência da Justiça brasileira; cláusula de foro internacional; art. 25 do CPC — conferir o caso concreto"),
    "3700708": (S, "embargos no caso Nuteral x DMV; eleição de jurisdição"),
    "3730400": (S, "admissibilidade de recurso no caso Nuteral x DMV"),
    "3759439": (S, "transporte marítimo; eleição de foro estrangeiro aplicada; art. 25 do CPC"),
    "3783898": (S, "admissibilidade de recurso no mesmo caso de transporte marítimo; foro estrangeiro"),
}
