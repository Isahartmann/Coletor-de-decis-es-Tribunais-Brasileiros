# Coleta de jurisprudência: Princípios UNIDROIT e "contrato internacional"

Programas usados na coleta empírica de uma pesquisa de mestrado (Programa de Pós-Graduação em Direito da UnB) sobre a aplicação dos Princípios UNIDROIT dos Contratos Comerciais Internacionais pelos tribunais brasileiros.

Os programas consultam a pesquisa de jurisprudência de cada tribunal, guardam o retorno bruto, aplicam as regras da pesquisa, organizam o inteiro teor oficial de cada decisão e montam uma planilha Excel por conceito pesquisado.

**Tribunais cobertos:** STF, STJ, Tribunais de Justiça e os seis Tribunais Regionais Federais.

**Conceitos pesquisados:**
- a expressão "contrato internacional" (singular e plural);
- o termo UNIDROIT.

Este repositório tem só os programas. As decisões, as planilhas e os dados brutos ficam fora dele.

## Regras da coleta

- **Período:** decisões julgadas entre 01/01/2010 e 31/03/2026, pela data de julgamento.
- **Tipos de decisão:** acórdãos e decisões monocráticas de 2º grau e das Turmas Recursais. Sentenças de 1º grau ficam fora da contagem, em aba própria.
- **Termo no texto:** só entra a decisão em que o termo aparece no documento.
- **Arquivo original:** o inteiro teor é o arquivo fornecido pelo tribunal, sem alteração de conteúdo. Quando o site não oferece arquivo, guarda-se o HTML oficial.
- **Proteções dos sites:** onde o tribunal exige verificação humana (captcha) ou bloqueia acesso automatizado, a consulta foi feita no navegador, por uma pessoa. Nenhuma proteção foi contornada.
- **Ritmo:** os programas esperam entre os acessos, para não sobrecarregar os sites.

## Organização

| Arquivo | Função |
|---|---|
| `coletor_tjpr.py` | Além do TJPR, tem a análise automática e o modelo de planilha usados por todos os outros coletores. |
| `analisar_tjrs.py` | Padrões de leitura: instrumentos UNIDROIT, artigos, tipos de contrato, quem invocou. |
| `seguranca.py` | Move para uma pasta de revisão o que sai da base, em vez de apagar. |
| `coletor_<tribunal>.py` | Coleta e planilha de cada tribunal (por exemplo, `coletor_tjsp.py`, `coletor_trf4.py`). |
| `<tribunal>_busca.py` | Busca no site do tribunal, quando separada do coletor. |
| `triagem_<tribunal>.py` | Classificação de cada decisão pela leitura do trecho em que o termo aparece. |
| `preparar_trf3.py`, `trf1_*.py`, `varredura_tjpa.py` | Etapas próprias de alguns tribunais. |
| `html_para_pdf.py`, `converter_pdf.ps1` | Conversão de HTML, .doc e RTF do tribunal em PDF (Chrome ou Microsoft Word), quando necessário. |
| `receptor_local.py` | Recebe no computador os arquivos abertos no navegador. |

Cada coletor descreve no início do arquivo a fonte usada, o que a busca cobre e como rodá-lo.

## Como rodar

O passo a passo completo, para quem não programa, está em [COMO_USAR.md](COMO_USAR.md). O guia também explica como usar os programas com o Claude; as regras que o Claude segue estão em [CLAUDE.md](CLAUDE.md).

Em resumo:

Requer Python 3 e as bibliotecas de `requirements.txt`:

```
pip install -r requirements.txt
```

Os programas rodam de dentro desta pasta, por exemplo `python coletor_trf3.py`. Eles esperam a estrutura de pastas da coleta: uma pasta por tribunal, ao lado da pasta `programa`. Alguns coletores trabalham a partir de dados salvos no navegador (indicados no início de cada arquivo) e não refazem a busca sozinhos.

As sugestões automáticas e as triagens orientam a leitura. A conferência final das decisões é feita pela pesquisa.
