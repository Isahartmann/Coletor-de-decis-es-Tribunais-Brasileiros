"""Triagem do TJRO, pela leitura da ementa e do trecho em que o termo aparece. Chave: id do documento."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
U = "Menção de passagem aos Princípios UNIDROIT"
_MUTUO = "execução de mútuo com alegação de agiotagem, caso interno; art. 4.5 citado em trecho de doutrina de Leonardo Mattietto (Invalidade dos atos e negócios jurídicos, em Tepedino, coord., A parte geral do Novo Código Civil, 2007) sobre conservação dos contratos, ao lado de códigos estrangeiros e dos Princípios de Direito Europeu dos Contratos"
TRIAGEM = {
    "contrato_internacional": {
        "778359": (T, "só cita a obra de Strenger, Contratos Internacionais do Comércio, ao explicar a cláusula FOB — conferir o caso concreto"),
        "22234271": (C, "turma recursal; cancelamento de voo; contrato internacional de transporte aéreo; CDC afastando a Convenção de Varsóvia"),
        "25138921": (T, "ação direta de inconstitucionalidade; só cita precedente do STJ sobre eleição de foro em contrato internacional"),
        "30326238": (T, "dano ao erário; só transcreve lei estadual sobre arbitragem em contratos internacionais"),
    },
    "principios_unidroit": {
        "9567224": (U, _MUTUO),
        "11765472": (U, _MUTUO),
        "10276657": (U, _MUTUO),
        "12301626": (U, _MUTUO),
    },
}
