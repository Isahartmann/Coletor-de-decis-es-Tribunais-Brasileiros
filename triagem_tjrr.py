"""Triagem do TJRR ("contrato internacional"), pela leitura do inteiro teor. Chave: processo|data do julgamento."""
S, C, T = "Sim — discute contrato internacional", "Sim — contrato internacional de consumo", "Menção de passagem"
TRIAGEM = {
    "0807151-40.2020.8.23.0010|16/12/2022": (S, "compra de insumos (lâminas de vidro) com contrato acessório de transporte, que a ementa qualifica como internacional; afasta o CDC e responsabiliza a vendedora pelo transporte"),
    "8000339-34.2024.8.23.0010|23/06/2024": (C, "turma recursal; voo Buenos Aires–Bariloche (Flybondi); competência concorrente da justiça brasileira (LINDB, art. 12; CPC, art. 21) por haver elementos do contrato internacional no Brasil"),
    "9001639-44.2024.8.23.0000|21/03/2025": (T, "admissibilidade de recurso especial (Banco da Amazônia); só cita precedente do STJ sobre cláusula de eleição de foro estrangeiro"),
    "0834110-43.2023.8.23.0010|14/04/2026": (T, "admissibilidade de recurso extraordinário (residencial para idosos); só cita precedente do STF sobre foro de eleição em Londres"),
}
