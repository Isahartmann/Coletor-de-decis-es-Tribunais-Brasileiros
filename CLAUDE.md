# Instruções para o Claude

Programas de coleta de jurisprudência de uma pesquisa de mestrado (PPGD/UnB) sobre a aplicação dos Princípios UNIDROIT e de "contrato internacional" pelos tribunais brasileiros. Veja `README.md` e `COMO_USAR.md`.

## Como falar com quem usa

- **Idioma:** escreva em português.
- **Termos técnicos:** explique em linguagem simples, porque quem usa pode não saber programar.
- **Gênero:** use linguagem neutra.

## Regras da coleta (não mudar sem pedido expresso)

- **Período:** decisões julgadas entre 01/01/2010 e 31/03/2026, pela data de julgamento. As demais vão para a aba "Fora do período".
- **Tipos de decisão:** acórdãos e decisões monocráticas de 2º grau e das Turmas Recursais.
  - Sentenças de 1º grau ficam fora da contagem, em subpasta ou aba própria.
- **Termo no documento:** só entra a decisão em que o termo pesquisado aparece no documento.
  - Para os Princípios UNIDROIT, a decisão entra na planilha se "UNIDROIT" constar no texto.
- **Arquivo oficial, sem alteração:** guarde só o arquivo entregue pelo tribunal (PDF, ou o HTML oficial quando não há PDF).
  - Nunca gere PDF a partir de texto extraído.
  - Nunca edite o conteúdo de uma decisão.
  - Só o nome do arquivo é padronizado: `[nº]_[TRIBUNAL]_[tipo]_[processo].pdf`, numerado em ordem cronológica.
- **Nada é apagado:** o que sai da base é movido com `seguranca.descartar(caminho)` para `_revisao/arquivos_descartados`. Não use `os.remove`, `shutil.rmtree` nem comandos de apagar nas pastas da coleta.
- **Planilhas existentes:** não altere abas que a pessoa criou à mão (por exemplo, tabelas dinâmicas). Ao contar linhas, use a aba "Decisões".

## Acesso aos sites dos tribunais

- **Proteções:** nunca contorne captcha, WAF ou outra proteção contra acesso automatizado. Quando aparecer, pare e peça que a pessoa faça a busca no navegador.
- **Ritmo:** mantenha intervalos entre os acessos e não reduza os que os programas já têm.
- **Bloqueio:** se o site começar a recusar ou devolver respostas vazias, pare, salve o que já foi obtido e registre o ponto de parada.

## Estrutura do código

- Os programas rodam de dentro da pasta `programa`. As pastas dos tribunais ficam ao lado dela (`../TJPR`, `../TRFs/TRF3` etc.).
- `coletor_tjpr.py` é o módulo comum, importado como `P`:
  - `P.analisar(d)` faz a leitura automática;
  - `P.planilha(...)` gera a planilha no modelo padrão.
  - Novos coletores devem reutilizá-lo.
- `triagem_<tribunal>.py` guarda a classificação manual em um dicionário `TRIAGEM`. Cada entrada traz a categoria e uma frase explicando a decisão.
- Cada programa descreve no início do arquivo a fonte, o alcance da busca e como rodá-lo. Mantenha esse cabeçalho atualizado ao mudar o programa.

## Repositório

- **Conteúdo:** só programas. Decisões, planilhas e dados brutos não entram no Git (veja `.gitignore`).
- **Commits:** só faça commit ou push quando a pessoa pedir.
