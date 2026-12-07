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

## Privacidade (argumento de venda)

Nenhum dado sai do navegador. Não há servidor, não há cadastro, não há envio para
a nuvem: a planilha é lida e processada inteiramente no aparelho do cliente.

## Como rodar

Abra o arquivo `index.html` no navegador (Chrome, Edge, Firefox) — só isso.
Funciona offline para CSV. Os arquivos `index.html`, `style.css` e `app.js`
precisam estar na mesma pasta.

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

## Arquivos

| Arquivo | O que é |
|---|---|
| `index.html` | Estrutura das telas (entrada, conferência, dashboard e apresentação) |
| `style.css` | Visual estilo Power BI (tema escuro, acento amarelo `#F2C811`) |
| `app.js` | Toda a lógica: leitura de CSV, detecção de colunas, cálculos, gráficos em SVG e apresentação — JavaScript puro, sem bibliotecas no núcleo |
