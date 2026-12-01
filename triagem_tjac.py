"""Triagem do TJAC ("contrato internacional"), pela leitura do inteiro teor. Chave: processo|data do julgamento."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
TRIAGEM = {
    "0700662-67.2024.8.01.0004|06/11/2025": (T, "turma recursal; adicional de titulação de agente socioeducativo graduado em comércio exterior; diz só que o ISE não atua no comércio exterior nem realiza contratos internacionais"),
}
