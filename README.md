# Dashboard Automático a partir de Planilha (estilo Power BI)

**Você envia a planilha. O dashboard nasce na hora — pronto para apresentar.**

## O problema que resolve

Toda empresa tem planilhas: vendas, estoque, entregas, financeiro. O que quase nenhuma
empresa pequena ou média tem é **alguém para transformar a planilha em relatório**.
O caminho "oficial" seria o Power BI — que exige licença paga, um especialista para
montar (e cobrar por isso) e dias de espera a cada mudança.

Este sistema faz o caminho curto: o cliente envia o arquivo da planilha que ele já tem,
e em segundos recebe um dashboard completo, com indicadores, gráficos e modo de
apresentação em tela cheia — sem instalar nada, sem servidor e **sem os dados saírem
do computador dele**.

## Como funciona

1. **Envie a planilha** — arquivo CSV (funciona sempre, até sem internet), cole os dados
   na caixa de texto, ou use os dados de demonstração para ver como fica.
   Arquivos `.xlsx` também são aceitos quando há internet (ver limitações abaixo).
2. **O sistema analisa sozinho** — detecta quais colunas são data, número e
   categoria/texto, e sugere qual é a data, o valor principal e a categoria.
   Se ele errar, você corrige em três seletores e tudo recalcula na hora.
3. **O dashboard aparece** — cartões de indicadores (total, média, maior, menor,
   número de registros e variação entre o primeiro e o último mês), gráfico de barras
   por categoria, evolução no tempo, gráfico de rosca com a participação de cada
   categoria e o ranking completo em tabela.
4. **Filtre e apresente** — filtre por categoria e por período, coloque o nome da
   empresa como título e aperte **Modo apresentação**: tela cheia, 3 slides
   navegáveis pelas setas do teclado. Também dá para imprimir ou salvar em PDF.
5. **Baixe, salve e compare** — baixe o dashboard em arquivo editável (HTML ou
   Excel), salve um retrato dele no próprio site e, no mês seguinte, compare a
   planilha nova com o retrato salvo: a evolução aparece sozinha.

## O que ele gera automaticamente

- **KPIs do valor principal**: total, média por registro, maior valor, menor valor,
  quantidade de registros e variação % entre o primeiro e o último período
- **Barras**: total por categoria (top 10)
- **Linha/área**: evolução no tempo (por mês, ou por dia em períodos curtos)
- **Rosca (donut)**: participação % das 5 maiores categorias (+ "Outros")
- **Ranking**: categoria, total, % do total, média e número de registros
- **Filtros**: por categoria e por período (data inicial/final)
- **Modo apresentação**: slide 1 = KPIs grandes · slide 2 = evolução no tempo ·
  slide 3 = categorias e ranking — com título editável (nome da empresa/relatório)
- **Vários dashboards em abas**: um para vendas, outro para estoque, outro para
  frete — cada um com sua planilha, suas colunas, seus filtros e seu título
- **Downloads editáveis**: o dashboard em HTML vivo (arquivo único) e o relatório
  em Excel (.xls) com os números em células de verdade
- **Snapshots e comparativo**: retratos salvos no navegador e a comparação
  automática anterior × atual, em R$ e em %

## Vários dashboards em abas (como as páginas do Power BI)

No topo da tela há uma **barra de abas**: cada aba é um dashboard independente,
com sua própria planilha, suas colunas escolhidas, seus filtros e seu título.
**+ Novo dashboard** cria outra aba; duplo clique (ou o botão ✎) renomeia; o ✕
exclui (com confirmação, e sempre sobra pelo menos 1 aba).

As abas **ficam salvas no navegador** (localStorage): fechar e reabrir o site
mantém todos os dashboards. Argumento de venda: o cliente acompanha vendas,
estoque e frete no mesmo lugar, como nas páginas de um relatório do Power BI —
sem abrir arquivo por arquivo. Se uma planilha for grande demais para o limite
de armazenamento do navegador, o site avisa de forma amigável que aquela aba
não pôde ser guardada (ela continua funcionando na hora).

Os downloads e os snapshots valem sempre para a **aba que estiver ativa**.

## Baixar o dashboard em arquivo alterável

Dois botões, na área do dashboard gerado:

- **⬇️ Baixar dashboard editável (HTML)** — um **arquivo único** com tudo dentro
  (visual, lógica e os dados da planilha). Não é uma foto: abrindo o arquivo em
  qualquer navegador, a pessoa vê o dashboard vivo e consegue **mudar o título,
  aplicar os filtros de categoria/período e usar o modo apresentação** —
  funciona offline, pode ir por e-mail ou WhatsApp e ser reaberto quando quiser.
  É o arquivo para mandar para o chefe/sócio que não estava na reunião.
- **⬇️ Baixar relatório em Excel (.xls)** — uma planilha de verdade (abre no
  Excel, LibreOffice e Google Planilhas) com os números **atuais** do dashboard
  — respeitando os filtros aplicados: seção **Resumo** com os KPIs, tabela
  **Por categoria** (total, % do total, média, registros) e tabela
  **Por período**. Os valores vão como números (dá para somar, formatar e montar
  gráfico em cima), não como imagem nem texto. Se houver um comparativo ativo,
  a tabela comparativa entra no relatório também.

## Salvar dashboards e comparar a evolução (mês a mês)

- **💾 Salvar este dashboard** guarda um **retrato** no navegador: título,
  data/hora, KPIs, totais por categoria e por período, e as colunas escolhidas.
- A lista de **dashboards salvos** fica logo abaixo, com data, total e botões
  para excluir e para escolher **qual salvo é a base de comparação**.
- Com uma base escolhida, ao lançar a **próxima planilha** aparece a seção
  **Comparativo com o dashboard salvo**: cartões de KPI lado a lado
  (salvo × atual) com a diferença em R$ e em % (▲ verde / ▼ vermelho) e a tabela
  por categoria — inclusive categoria **nova** (que não existia) e categoria que
  **sumiu**. A comparação é sempre dos **totais gerais** (sem filtros), e a
  tela deixa isso explícito.

Argumento de venda: **mês a mês o cliente vê a evolução sem você refazer nada
na mão** — ele salva o retrato de janeiro, lança a planilha de fevereiro e o
sistema mostra sozinho o que subiu, o que caiu e o que mudou. É o tipo de
acompanhamento que normalmente exigiria um analista montando relatório todo mês.

## Privacidade (argumento de venda)

Nenhum dado sai do navegador. Não há servidor, não há cadastro, não há envio para
a nuvem: a planilha é lida e processada inteiramente no aparelho do cliente.

## Como rodar

Abra o arquivo `index.html` no navegador (Chrome, Edge, Firefox) — só isso.
Funciona offline para CSV. Os arquivos `index.html`, `style.css` e `app.js`
precisam estar na mesma pasta. As abas e os dashboards salvos ficam no
armazenamento local **daquele navegador** (não viajam com os arquivos).

Aceita números no formato brasileiro (`1.234,56`), datas `DD/MM/AAAA` ou
`AAAA-MM-DD` e separador `;` ou `,` (detectado automaticamente).

## Roteiro de demonstração em 2 minutos

1. **(30s)** Abra o sistema e clique em "Usar dados de demonstração". Mostre o
   dashboard de vendas da distribuidora nascendo na hora: KPIs, gráficos, ranking.
2. **(30s)** Aperte **Modo apresentação** e passe os 3 slides com as setas do
   teclado — é assim que ele vai apresentar para a diretoria/equipe.
3. **(1min — o fechamento)** Peça a planilha **do próprio cliente** (pode ser a de
   vendas do mês) e suba o arquivo na frente dele. O dashboard que nasce é o da
   empresa dele, com os números dele. A frase é: *"Isso aqui você faz sozinho em
   1 minuto, toda vez que quiser atualizar o relatório — sem depender de ninguém
   e sem pagar licença de Power BI."*

## Limitações honestas

- **CSV é o formato nativo** e funciona 100% offline. Para salvar uma planilha do
  Excel como CSV: *Arquivo → Salvar como → CSV (separado por vírgulas/ponto e vírgula)*.
- **.xlsx é um bônus**: ao enviar um `.xlsx`, o sistema tenta carregar a biblioteca
  SheetJS pela internet (CDN) para converter o arquivo. Sem internet ou com o CDN
  indisponível, ele mostra um aviso amigável pedindo o CSV — o núcleo nunca depende
  do CDN.
- É uma ferramenta de **leitura e apresentação**: não edita a planilha original,
  não emite nota fiscal e não substitui um ERP. Para relatórios recorrentes com
  dezenas de fontes de dados integradas, o caminho continua sendo uma ferramenta
  de BI completa — este sistema resolve o relatório do dia a dia, rápido e barato.
- Os cálculos são feitos sobre a coluna de valor que o usuário confirmar na
  etapa 2; confira sempre se a coluna sugerida é a certa antes de apresentar.
- **Abas e snapshots moram no navegador** (localStorage): limpar os dados do
  navegador ou trocar de aparelho os apaga. Para levar o dashboard para outra
  pessoa/aparelho, use o **download em HTML editável** — ele carrega os dados
  dentro do arquivo. Planilhas muito grandes podem passar do limite do
  localStorage; nesse caso o site avisa que a aba não pôde ser guardada.
- O arquivo **.xls** é uma planilha HTML que Excel, LibreOffice e Google
  Planilhas abrem normalmente (o Excel pode mostrar um aviso de formato ao
  abrir — é só confirmar). Para converter em .xlsx definitivo, abra e use
  "Salvar como".

## Arquivos

| Arquivo | O que é |
|---|---|
| `index.html` | Estrutura das telas (entrada, conferência, dashboard e apresentação) |
| `style.css` | Visual estilo Power BI (tema escuro, acento amarelo `#F2C811`) |
| `app.js` | Toda a lógica: leitura de CSV, detecção de colunas, cálculos, gráficos em SVG, apresentação, abas, snapshots/comparativo e os geradores dos downloads (HTML editável e .xls) — JavaScript puro, sem bibliotecas no núcleo |
