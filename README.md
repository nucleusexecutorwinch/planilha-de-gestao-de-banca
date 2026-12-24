# Planilha de gestão de banca grátis (Excel e Sheets)

A planilha de gestão de banca deste repositório é um arquivo `.xlsx` com fórmulas: você registra odd, stake e resultado de cada aposta e ela calcula lucro, ROI, yield, maior queda da banca (drawdown) e quantas vitórias as odds esperavam. Funciona no Excel e, importada, no Google Sheets. Não precisa de macro nem de cadastro.

![Planilha de gestão de banca grátis: curva da banca com pico e queda](assets/banner.webp)

> Conteúdo só para maiores de 18 anos. Apostar é risco de perder dinheiro, e controlar a banca não muda isso. Se o jogo deixou de ser lazer, procure ajuda e pare.

## Baixar a planilha

| Arquivo | Para quê |
|---|---|
| [`planilha-gestao-de-banca.xlsx`](planilha-gestao-de-banca.xlsx) | Planilha vazia, banca inicial de R$ 1.000 (você troca) |
| [`exemplos/planilha-exemplo.xlsx`](exemplos/planilha-exemplo.xlsx) | A mesma planilha com 24 apostas fictícias, para ver as contas rodando |
| [`modelo-apostas.csv`](modelo-apostas.csv) | Só o cabeçalho, para montar seu histórico em CSV |
| [`exemplos/exemplo-apostas.csv`](exemplos/exemplo-apostas.csv) | As 24 apostas fictícias em CSV |

No Google Sheets: abra uma planilha em branco, vá em Arquivo, Importar, Upload e escolha o `.xlsx`. As fórmulas usam só funções básicas (`IF`, `SUM`, `MAX`, `COUNTIF`, `SUMIF`). Quem quiser conferir as contas em outro lugar pode rodar o `calcular.py`, descrito mais abaixo.

O `.xlsx` guarda as fórmulas, mas não os valores já calculados. O Excel calcula ao abrir. Visualizadores que não calculam, como a prévia do GitHub, mostram as células de resultado vazias.

## Como preencher a planilha de gestão de banca

1. Na aba **Resumo**, troque a banca inicial na célula azul `B3`.
2. Na aba **Apostas**, escreva uma aposta por linha: data, evento, mercado, odd decimal (`1,90`) e stake em reais.
3. Em **Resultado**, use `G` para ganhou, `P` para perdeu e `A` para anulada. A anulada devolve a stake e fica fora das contas.
4. Deixe o resultado vazio enquanto a aposta estiver aberta.
5. **Prob. estimada (%)** é opcional. Se você preencher, o Resumo compara o seu lucro real com o que a sua própria estimativa previa.

As células em azul são suas. As de fundo cinza são fórmulas, então não digite nelas. A aba comporta 500 apostas. Passou disso, copie as fórmulas da última linha para baixo.

Para gerar a planilha já preenchida a partir de um CSV:

```bash
pip install openpyxl
python3 gerar_planilha.py --csv minhas-apostas.csv --banca 2000 -o minha-planilha.xlsx
```

## Métricas calculadas

| Métrica | Conta |
|---|---|
| Lucro | soma de `stake × (odd − 1)` nas ganhas e de `−stake` nas perdidas |
| ROI da banca | lucro ÷ banca inicial |
| Yield | lucro ÷ total apostado |
| Drawdown máximo | maior queda percentual da banca em relação ao pico anterior |
| Maior sequência de derrotas | derrotas seguidas, sem contar anuladas |
| Vitórias esperadas pelas odds | soma de `1 ÷ odd` das apostas liquidadas |
| Lucro esperado pela sua estimativa | soma de `stake × (prob ÷ 100 × odd − 1)` das linhas com probabilidade |

ROI e yield aparecem separados porque muita gente chama os dois de ROI. O ROI da banca muda quando você troca a banca inicial, o yield não: é ele que mostra quanto cada real apostado rendeu.

### Um exemplo com números

O `exemplos/exemplo-apostas.csv` tem 24 apostas inventadas, 22 já liquidadas, e as contas da planilha batem com a saída do script:

```bash
python3 calcular.py exemplos/exemplo-apostas.csv --banca 1000
```

```text
Apostas liquidadas: 22
Vitorias: 9 (taxa de acerto 40.91%)
Total apostado: R$ 450.00
Lucro: R$ -76.50   Banca atual: R$ 923.50
ROI da banca: -7.65%   Yield: -17.00%
Odd media: 2.10
Maior queda desde o pico: 9.28%
Maior sequencia de derrotas: 3
Vitorias esperadas pelas odds: 11.01 (reais: 9)
Lucro esperado pela sua estimativa: R$ 11.19
```

Com odd média de 2,10 e 9 vitórias em 22, o resultado ficou 2 vitórias abaixo do que as odds sugeriam e R$ 87,69 abaixo do que as probabilidades estimadas previam. Uma amostra de 22 apostas é curta demais para dizer se a estimativa estava errada ou se foi azar, e a planilha não finge decidir isso. Ela só põe os dois números lado a lado.

## Por que a banca não cria lucro

Gestão de banca decide quanto você arrisca por aposta. Ela não altera a odd nem a chance de o resultado acontecer. Se a odd já embute uma margem da casa, o retorno esperado de cada aposta é negativo antes mesmo de você escolher o tamanho da stake.

A aba **Margem do mercado** faz essa conta. Num mercado de três resultados com odds 2,00, 3,50 e 3,80, a soma das probabilidades implícitas (`1 ÷ odd`) é 1,0489. O que passa de 1 é a margem: 4,89%. Se a margem estiver igualmente distribuída entre os resultados, qualquer aposta desse mercado perde em média R$ 4,66 a cada R$ 100 apostados. Num mercado de dois resultados a 1,90 e 1,90, a soma é 1,0526 e a perda esperada é R$ 5,00 a cada R$ 100.

Mudar a stake só muda a velocidade da perda e o tamanho dos sustos. Em 500 apostas de R$ 20 num mercado como o primeiro, são R$ 10.000 apostados e uma perda esperada de cerca de R$ 466. A sequência real pode ficar acima ou abaixo disso, mas a média aponta para baixo. Registrar as apostas serve para você enxergar o que aconteceu, sem enganar a própria memória. Não transforma uma aposta de retorno esperado negativo em uma de retorno positivo.

A mesma conta em código:

```python
import banca

banca.perda_esperada([2.0, 3.5, 3.8])
# {'soma_implicitas': 1.0488..., 'margem': 0.0488..., 'perda_esperada': -4.659...}
```

Para ver como cada regra de stake se comporta ao longo de milhares de apostas, o artigo sobre [gestão de banca e limites de stake](https://nucleusexecutorwinch.github.io/api-futebol-gratis/gestao-de-banca/?utm_source=github&utm_medium=readme&utm_campaign=nucleusexecutorwinch) traz uma tabela com a mesma banca de R$ 1.000. O passo a passo para usar este arquivo está no guia da [planilha de gestão de banca](https://nucleusexecutorwinch.github.io/api-futebol-gratis/planilha-gestao-de-banca/?utm_source=github&utm_medium=readme&utm_campaign=nucleusexecutorwinch).

Segundo a [Secretaria de Prêmios e Apostas](https://www.gov.br/fazenda/pt-br/composicao/orgaos/secretaria-de-premios-e-apostas), a Medida Provisória nº 1.394, de 25 de setembro de 2026, proibiu em todo o território nacional a exploração, a oferta e a publicidade de loterias de apostas de quota fixa. A planilha continua útil para quem precisa organizar um histórico antigo, mas leia a norma antes de apostar.

## Como rodar os testes

Os testes leem as fórmulas gravadas no `.xlsx`, recalculam cada uma com um avaliador pequeno escrito para as funções da planilha e comparam o resultado com o cálculo em Python, na curva da banca e em todo o Resumo.

```bash
pip install openpyxl
python3 -m unittest discover -s tests -v
```

A saída termina com `Ran 13 tests` e `OK`. Os testes cobrem planilha vazia, apostas anuladas e abertas, mercado de dois e de três resultados, mudança da banca inicial (o ROI muda e o yield não) e os números deste README.

Estrutura do repositório:

```text
banca.py                       cálculo em Python e construção da planilha
gerar_planilha.py              gera o .xlsx, vazio ou a partir de um CSV
calcular.py                    imprime o resumo de um CSV
modelo-apostas.csv             cabeçalho para o seu histórico
exemplos/                      24 apostas fictícias em CSV e em .xlsx
tests/                         testes e avaliador de fórmulas
gerar_banner.py                gera assets/banner.webp
```

## Perguntas frequentes

### Existe planilha de gestão de banca grátis?

Sim, esta. É um arquivo `.xlsx` sob licença MIT, que você abre no Excel ou importa no Google Sheets e edita como quiser.

### Como calcular o ROI de apostas na planilha?

O Resumo mostra duas versões. O ROI da banca divide o lucro pela banca inicial. O yield divide o lucro pelo total apostado. No exemplo, o lucro de −R$ 76,50 dá ROI de −7,65% e yield de −17,00%.

### O que é drawdown na gestão de banca?

É a queda da banca em relação ao ponto mais alto que ela já teve. No exemplo, a banca chegou a R$ 1.018,00 e terminou em R$ 923,50: uma queda de 9,28% desde o pico.

### A planilha faz eu ganhar dinheiro?

Não. Ela registra e calcula. Se as odds trazem margem, o retorno esperado das apostas é negativo e nenhuma regra de stake muda isso.

### Posso usar a planilha para outros esportes e mercados?

Pode. Ela só pede odd, stake e resultado, então vale para qualquer esporte ou mercado. Só não serve quando a aposta é encerrada antes do fim com ganho ou perda parcial, porque a coluna de resultado só aceita ganhou, perdeu ou anulada.

Atualizado em 25 de dezembro de 2026.

## Licença

Código e planilhas sob licença MIT. Veja o arquivo [`LICENSE`](LICENSE). As apostas do exemplo são inventadas e não vêm de nenhuma casa ou partida real.
