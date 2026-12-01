"""Triagem do TJPE ("contrato internacional"), pela leitura da ementa e do trecho em que o termo aparece. Chave: campo "chave" do registro."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
_SOBRE = (S, "sobre-estadia de contêineres; o termo vem em ementa citada — conferir se o caso concreto é o mesmo")
TRIAGEM = {"contrato_internacional": {
    "11365191": (S, "compra e venda internacional com cláusula FOB (Molinos Rio de la Plata); farinha de trigo imprópria"),
    "11204881": (S, "compra e venda internacional com cláusula FOB; risco do comprador; cita Engelberg sobre contratos internacionais do comércio"),
    "12505661": _SOBRE,
    "12971851": (S, "alegação de contrato internacional de venda financiada, vinculado ao dólar — conferir o caso concreto"),
    "14120601": (S, "transporte marítimo; sobre-estadia (demurrage); tradução de cinco contratos internacionais"),
    "12912731": _SOBRE,
    "16813861": (S, "contrato internacional; obrigação em moeda estrangeira; data de câmbio"),
    "2768086": (T, "seguro de transporte; só cita precedente sobre CDC em contrato internacional de transporte"),
    "2623987": (S, "embargos; contrato internacional de compra e venda; inadimplemento"),
    "2537203": (S, "crédito para refinanciamento de importação; títulos de contratos internacionais de financiamento, em moeda estrangeira"),
    "2785129": (C, "turma recursal; legislação estrangeira e forma do negócio — conferir o caso concreto"),
    "2545098": (T, "só cita precedente sobre CDC em contrato internacional de transporte"),
    "2620500": (S, "transporte internacional (Hamburg Süd); sobre-estadia de contêineres"),
    "2650245": (S, "agravo (Hamburg Süd); cláusula de foro estrangeiro afastada como obstáculo ao acesso à justiça"),
}}
