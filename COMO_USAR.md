# Como usar os programas

Este guia é para quem quer rodar os coletores no próprio computador, sozinho ou com a ajuda do Claude. Não é preciso saber programar: os passos abaixo podem ser seguidos copiando e colando os comandos.

## 1. O que é preciso

- **Windows 10 ou 11.** Alguns programas usam o PowerShell e o Microsoft Word para converter arquivos. Os demais funcionam também no Mac e no Linux.
- **Python 3.10 ou mais recente**, que você baixa em https://www.python.org/downloads/. Na instalação, marque a opção **"Add python.exe to PATH"**.
- **Google Chrome ou Microsoft Edge.** São usados para converter HTML em PDF e para as buscas feitas no navegador.
- **Microsoft Word.** É opcional e só serve para converter arquivos .doc e .rtf de alguns tribunais.

## 2. Baixar os programas

**Opção simples, sem conta no GitHub:**

1. Na página do repositório, clique no botão verde **Code** e depois em **Download ZIP**.
2. Crie uma pasta para a coleta, por exemplo `Documentos\Coleta de dados`.
3. Descompacte o ZIP dentro dela e renomeie a pasta descompactada para **`programa`**.

**Opção com GitHub Desktop** (recebe as atualizações com um clique):

1. Clique em **Code** e depois em **Open with GitHub Desktop**.
2. Escolha como destino uma pasta chamada `programa`, dentro da pasta da coleta.

Fica assim:

```
Coleta de dados\
├── programa\        ← os programas deste repositório
├── TJPR\            ← criadas pelos coletores, uma por tribunal
├── TJSP\
├── TRFs\TRF3\
└── _revisao\        ← para onde vai o que sai da base (nada é apagado)
```

As pastas dos tribunais são criadas pelos próprios programas, ao lado da pasta `programa`.

## 3. Instalar as bibliotecas (só na primeira vez)

1. Abra a pasta `programa` no Explorador de Arquivos.
2. Clique na barra de endereço, digite `powershell` e aperte Enter. Abre uma janela já dentro da pasta.
3. Rode:

```
pip install -r requirements.txt
```

## 4. Rodar um coletor

Cada programa explica, nas primeiras linhas do arquivo, de onde vêm os dados e como rodá-lo. Abra o arquivo `.py` no Bloco de Notas e leia o bloco de texto entre aspas triplas.

Há três tipos de programa:

| Tipo | Exemplo | Como funciona |
|---|---|---|
| Consulta direta | `python coletor_tjpr.py` | O programa consulta o site do tribunal sozinho, devagar, e monta as pastas e a planilha. |
| Busca feita no navegador | `python coletor_tjsp.py "C:\...\lista.json"` | O site exige verificação humana (captcha). Uma pessoa faz a busca no navegador e salva a lista. O programa baixa os arquivos oficiais e monta a planilha. |
| Triagem | `triagem_trf3.py` | Não se roda sozinho. Guarda a classificação de cada decisão, que o coletor do tribunal lê para preencher a planilha. |

Muitos coletores aceitam opções ao final do comando, como `--sem-rede`, que refaz só as planilhas sem acessar o site. As opções de cada um estão descritas no início do arquivo.

## 5. O que sai

Em cada pasta de tribunal, para cada conceito pesquisado ("contrato internacional" e Princípios UNIDROIT):

- **PDFs:** o inteiro teor oficial, numerado em ordem cronológica, sem nenhuma alteração. Só o nome do arquivo é padronizado.
- **Planilha Excel:** uma linha por decisão, com uma aba de metodologia e outra com as decisões fora do período.
- **Sem resultados:** quando a busca não encontra nada, o programa grava um aviso `BUSCA_SEM_RESULTADOS.txt`.

## 6. Cuidados

- **Não contorne proteções dos sites.** Se aparecer captcha ou bloqueio, a busca deve ser feita por uma pessoa no navegador.
- **Respeite o ritmo.** Os programas já esperam entre um acesso e outro. Não reduza esses intervalos.
- **Não altere os arquivos dos tribunais.** O valor da coleta está em guardar o documento oficial tal como veio.
- **Nada é apagado.** O que sai da base vai para `_revisao\arquivos_descartados`.

---

## 7. Usar com o Claude

O Claude pode rodar os programas, explicar o que cada um faz, adaptar um coletor para outro tribunal ou outro termo de busca e conferir os resultados. A forma mais prática é o **Claude Code**, que trabalha diretamente nas pastas do seu computador.

### 7.1 Instalar

O Claude Code exige conta no Claude com plano pago (Pro, Max, Team ou Enterprise).

**Pelo aplicativo (mais fácil):**

1. Baixe o aplicativo do Claude em https://claude.ai/download e entre na sua conta.
2. Abra a aba **Code**.
3. Escolha como pasta de trabalho a **pasta da coleta**, aquela que contém `programa`, e não a própria `programa`.

**Pelo terminal (alternativa):**

1. No PowerShell, rode:

```
irm https://claude.ai/install.ps1 | iex
```

2. Entre na pasta da coleta e digite `claude`.

### 7.2 O que o Claude já sabe

Este repositório tem um arquivo `CLAUDE.md`, que o Claude Code lê sozinho ao abrir a pasta. Nele estão as regras da pesquisa:

- período;
- tipos de decisão;
- arquivo oficial sem alteração;
- não contornar captcha;
- não apagar nada.

Assim, ele segue o mesmo método sem que você precise repetir. Para isso funcionar, o `CLAUDE.md` precisa ser lido a partir da pasta da coleta. Faça uma destas duas coisas:

- **Copie o `CLAUDE.md`** para a pasta da coleta; ou
- **Escreva na primeira mensagem:** "leia programa/CLAUDE.md antes de começar".

### 7.3 Exemplos de pedidos

- "Leia o `coletor_tjpr.py` e me explique, em passos, o que ele faz."
- "Rode o coletor do TJPR e me diga quantas decisões vieram em cada conjunto."
- "Adapte o coletor do TJPR para buscar o termo 'CISG' em vez de 'UNIDROIT'."
- "Confira se todas as decisões da planilha do TRF3 têm o PDF correspondente na pasta."
- "Fiz a busca do TJSP no navegador e salvei a lista em Downloads. Monte a planilha."

### 7.4 Sites com captcha

Quando o tribunal exige verificação humana, o Claude não a resolve. Ele pede que você faça a busca no navegador. Com a extensão **Claude in Chrome** (https://claude.ai/chrome), ele pode acompanhar a página aberta e salvar a lista de resultados depois que você passar pela verificação.

### 7.5 Supervisão

As sugestões automáticas e as triagens orientam a leitura. A conferência final das decisões é de quem faz a pesquisa.
