"""Triagem do TRF1 ("contrato internacional"), pela leitura do texto da decisão. Chave: número do processo (PRFO)."""
S, T = "Sim — discute contrato internacional", "Menção de passagem"
TRIAGEM = {
    "0048978-84.2003.4.01.3800": (T, "embargos à execução fiscal; multa por falta de cobertura cambial na exportação. O contrato internacional de distribuição só aparece na certidão usada como prova da dívida"),
    "0016864-26.2006.4.01.3400": (T, "admissibilidade de recurso especial (Vice-Presidência); apreensão aduaneira de mercadoria. Só cita a exigência fiscal de apresentar o contrato internacional de fornecimento"),
    "0001898-94.2007.4.01.3700": (T, "admissibilidade de recurso especial; auto de infração ambiental (derramamento de metanol). O contrato internacional de importação é só fato narrado"),
    "1031437-13.2019.4.01.0000": (T, "política de conteúdo local da ANP; a dificuldade de rescindir contratos internacionais é argumento da parte"),
    "1038063-43.2022.4.01.0000": (T, "regime de drawback; o cumprimento de contratos internacionais já fechados é argumento de urgência da parte"),
    "1031028-95.2023.4.01.0000": (T, "cassação de credenciamento de despachante aduaneiro; o contrato internacional aparece só na narrativa dos fatos"),
    "1016307-07.2024.4.01.0000": (T, "fiscalização aduaneira; contratos internacionais aparecem só na lista de documentos exigidos pela Receita"),
    "0006387-59.2006.4.01.3200": (T, "IRPJ/CSLL sobre variações cambiais de empréstimos com a controladora estrangeira; trata do efeito fiscal da novação de contratos internacionais, não do contrato em si"),
    "1046706-82.2025.4.01.0000": (T, "exportação de minério (DU-E); a parte afirma ter contrato internacional de compra e venda com empresa chinesa, mas a discussão é aduaneira"),
    "1047370-16.2025.4.01.0000": (T, "drawback; o contrato internacional é citado como documento que a empresa não apresentou"),
    "1005219-98.2026.4.01.0000": (T, "retenção aduaneira de minério; risco de cancelamento de contratos internacionais é argumento de urgência da parte"),
    "1045879-71.2025.4.01.0000": (T, "pena de perdimento; impossibilidade de cumprir contrato internacional é argumento de urgência da parte"),
    "1010892-72.2026.4.01.0000": (T, "novas alíquotas de importação (em dólares por tonelada); as partes afirmam ter contratos internacionais de fornecimento anteriores à norma"),
    "1011135-16.2026.4.01.0000": (T, "cancelamento da habilitação para operar no comércio exterior; o cumprimento de contratos internacionais é argumento de urgência da parte"),
}
