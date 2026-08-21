# Reconciliação de Medições Contratuais

Script em Node.js para automatizar o preenchimento e possibilitar a geração de relatorios para planilhas de medição de contratos contínuos do setor público, aferidos em medições periodicas. O pressuposto de seu funcionamento é supor que as medições são dadas em planilhas com uma ou diversas guias referentes ao consumo daquele contrato por item contratual, tenha intersecções de competencia ou nao numa mesma planilha-medição e que, além disso, é muito pouco padronizado o formato da planilha medição mesmo dentro de uma mesma unidade fiscalizadora (por exemplo alguns meses ela é de um jeito, numa formatação, numa disposição dos dados especifica e até mesmo com alguns textos especificos ou erros de grafia e em outro mês ela é de outro jeito ligeiramente diferente).

Este sistema deve ser cada vez mais capaz de ler estes dados e possibilitar o acompanhamento automatizado e facilitado das cotas de consumo por item contratual, associando os consumos aos respectivos itens corretos daquele contrato, gerar relatórios de consumo, dentre outras utilidades gerenciais.

---

## O que o script faz

O sistema busca, inicialmente, por algoritmo deterministico por meio de correspondencias de texto personalizaveis e com regras logicas definiveis pelo proprio usuario gestor do contrato e com a capacidade de fuzzy matching via Damerau-Levenshtein para erros de grafia e pequenas variações das palavras, ponderado pelo layout QWERTY do teclado. Futuramente serão implementadas mais inteligencias na porção deterministica do codigo (que ocorre em power query / M), mas atualmente já têm demonstrado sucesso em casos concretos de modo a não ser necessario prosseguir para a salvaguarda de IA.

Para os dados faltantes que o script em .js detectar, ele entao ativa, para aquelas porções de texto, a busca não-deterministica via IA local (sugerido o LLM qwen2.5:7b) utilizando Ollama como salvaguarda, e após obter sucesso invoca um script .vbs para preencher as lacunas na planilha mestre na mesma guia onde está a tabela da consulta Power Query.

---

## Estrutura do Repositório

```text
.
├── powerquery/     # Scripts M para tratamento inicial de planilhas
├── scripts/        # Scripts em Node.js e VBScript de injeção
├── templates/      # Local da planilha de gestão dos contratos, com o código M (ignorado no Git)
├── Medicoes/       # Pasta para colocar os relatórios brutos de medicoes da unidade fiscalizadora (ignorado no Git)
├── logs/           # Arquivos JSON/CSV gerados no processo (ignorado no Git)
├── .env.example    # Modelo de caminhos do ambiente
└── package.json    # Comandos de execução
```

---

## Pré-requisitos

- Windows OS: Necessário para rodar o VBScript via cscript.exe.
- Node.js: v18 ou superior.
- Ollama: Instância local com o modelo qwen2.5:7b.

---

## Como usar

Instale as dependências:

```bash
npm install
```

Gere o arquivo de configuração .env:

```bash
npm run setup
```

Coloque os relatórios de medição brutos dentro da pasta /Medicoes.

Crie uma planilha contendo:

As seguintes celulas nomeadas:

`'CaminhoPasta'` - Célula que contém a string apontando para o diretório Medicoes, onde é para o usuário depositar as planilhas-medições referentes àquele contrato específico do qual a planilha de gestão irá fazer acompanhamento.

As seguintes tabelas nomeadas:

`'TabelaContrato'` - Tabela mestre contendo o numero que corresponde a cada item contratual, sua respectiva descrição, quantidades contratadas e tokens definidos pelo usuario gestor para respectiva identificação, com suporte a operações logicas simples entre eles para ajudar a identificar o item em meio as medições contratuais. É esperada conter, ao menos:

- **Item:** Número do item contratual.
- **Especificação:** Texto descritivo do contrato.
- **Termos associados para busca:** Lista de palavras-chave principais (Kw1), separadas por `;`.
- **Operação lógica:** Operador de combinação opcional (SEM OPERAÇÃO, E, OU, E NÃO CONTÉM).
- **Termos complementares associados:** Lista de palavras-chave secundárias e opcionais (Kw2), separadas por `;`.

`'TabelaMapeamento'` - Tabela contendo os padrões minimamente persistentes de dados nas planilhas-medicoes (ainda que nao ocorram em todas as medicoes e contenham variavoes ligeiras entre elas para o mesmo tipo de dado) e seus respectivos tokens associados e regras logicas para detecção definidos pelo usuario. Os itens são conforme o que o algoritmo irá buscar e dispor na consulta power query, e os tokens são para levar em consideração as diversas variacoes que a unidade fiscalizadora costuma adotar em seus relatórios:

- **Padrão presente nas planilhas-medições deste contrato:** O nome final padronizado da coluna (ex: ITEM, SOLICITANTE, QUANTIDADE, VALOR APURADO etc).
- **Termos associados para busca:** Variações de nomes de colunas que podem aparecer nos relatórios de entrada (Kw1), separadas por `;`.
- **Operação lógica:** Operador lógico opcional (SEM OPERAÇÃO, E, OU, NOT).
- **Termos complementares associados:** Termos de refinamento opcionais para evitar colisão de nomes de colunas (Kw2), separados por `;`.

As abas de controle dessa planilha de gestão podem ter seus nomes reservados para o caso não ideal de a planilha estar presente no mesmo diretorio das medições e, assim, nao haver duplicação na contagem dos consumos. Nesse caso, há possibilidade de configurar o nome das guias a serem desconsideradas.

Os nomes dos cabeçalhos das tabelas não precisa ser engessado, pois é aplicado fuzzy matching com pequenas listas de variações ou de contenção de tokens para identifica-las corretamente, que deve ser suficiente na maioria dos casos, exceto se o conteúdo dos cabeçalhos não refletirem em nada o conteúdo das respectivas colunas.

O algoritmo se baseia numa lista especifica de conteúdos minimos (os quais devem estar presentes em combinações p a n minimas para ser considerado valido) presentes no que ele vai definir como o inicio do cabeçalho dos dados de consumo das planilhas medicoes da unidade fiscalizadora. Esses termos sao configuraveis e servem para localizar adequadamente o inicio dos dados de consumo nas medicoes.

Execute o processamento principal com o fallback da IA.

```bash
npm run fallback
```

Se precisar apenas injetar no Excel um CSV que já foi gerado (sem rodar a IA novamente):

```bash
npm run injetar
```

## Limitacoes

Atualmente, por decisão arquitetural especifica do uso da Unicamp, há limitações de SO em decorrencia do uso de .vbs para injeção dos dados, alem do algoritmo deterministico e principal do programa ser desenvolvido em power query visando à ser executado no motor do excel. Mas em implementação futura será criada portabilidade.

## Licença

Este programa é licenciado sob a BSD 3-Clause License.
