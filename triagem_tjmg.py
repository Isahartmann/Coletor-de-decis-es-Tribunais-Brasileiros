"""Triagem do TJMG (Princípios UNIDROIT), feita pela leitura do trecho do inteiro teor. Chave: número TJMG do acórdão."""
_734 = ("Citação doutrinária de apoio — art. 7.3.4 (inadimplemento antecipado)",
        "julgador transcreve doutrina (Flávio Tartuce) que cita o art. 7.3.4 dos Princípios UNIDROIT, a CISG (art. 71) e o DCFR "
        "para aplicar por analogia o art. 477 do CC; contrato interno")
_45 = ("Citação doutrinária de apoio — art. 4.5 (conservação do contrato)",
       "julgador transcreve doutrina sobre o princípio da conservação dos contratos citando o art. 4.5 dos Princípios UNIDROIT "
       "e os Princípios Europeus (art. 5:106); contrato interno")
TRIAGEM_UNIDROIT = {
    "1.0024.13.220174-0/001": (_734[0], _734[1] + " (compra de imóvel na planta)"),
    "1.0024.09.669915-2/002": (_45[0], _45[1] + " (ação civil pública; seguro de cartão de crédito)"),
    "1.0145.13.005669-3/001": (_45[0], _45[1] + " (telefonia e internet; dano moral)"),
    "1.0000.16.037162-1/001": (_734[0], _734[1] + " (empreendimento imobiliário; exceção do contrato não cumprido)"),
    "1.0000.16.037162-1/002": (_734[0], _734[1] + " (embargos de declaração no agravo acima)"),
    "1.0000.16.050939-4/001": (_734[0], _734[1] + " (contratos de publicidade; tutela de urgência)"),
    "1.0000.16.037162-1/003": (_734[0], _734[1] + " (embargos de declaração no mesmo processo)"),
    "1.0433.16.007125-7/001": (_45[0], _45[1] + " (confissão de dívida; retrovenda nula)"),
    "1.0024.09.669915-2/003": (_45[0], _45[1] + " (embargos de declaração na ação civil pública)"),
}
