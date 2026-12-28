# Simulador de investimentos em fundos imobiliários

Projeto do desafio de Excel da DIO, inspirado nas etapas apresentadas pelo expert Felipe Aguiar (Felipão). A ferramenta estima o patrimônio e os dividendos mensais de uma carteira hipotética de FIIs, com base em aportes e taxas fixas. Ela pode ser usada sem que o leitor precise editar fórmulas.

## Arquivos

- [simulador-fiis.xlsx](simulador-fiis.xlsx): planilha com os cálculos, controles, gráficos e tabela de apoio.
- [imagens](imagens/): evidências da mesma simulação nos perfis Conservador e Arrojado.

## Como usar

1. Abra a planilha no Excel e selecione a aba **Painel**.
2. Preencha as células amarelas: aporte, prazo, rendimento da carteira, salário, percentual do salário, taxa de dividendos e perfil.
3. Leia os resultados calculados em cinza. Não altere essas fórmulas.
4. Troque o perfil na lista da célula C13 e observe a distribuição do aporte e o gráfico de pizza.
5. Para modificar os percentuais de exemplo, consulte a aba **Perfis** e confira se cada perfil continua somando 100%.

Não há base de dados externa, macros, cotações ou dependência de conexão à internet. Os valores publicados são fictícios.

## Perguntas de negócio

| Pergunta | Onde consultar |
|---|---|
| Quanto investir por mês? | Painel!C6 (aporte informado) e C11 (aporte sugerido) |
| Por quantos anos? | Painel!C7 |
| Qual a taxa de rendimento mensal? | Painel!C8 |
| Quanto de patrimônio vou acumular? | Painel!G7 |
| Quanto vou receber de dividendos por mês? | Painel!G8 |

O painel também exibe o total aportado (G6), ganho acumulado (G9), a segunda simulação com o aporte sugerido (G10 e G11), os cenários de 2, 5, 10, 20 e 30 anos (B18:D22) e a distribuição mensal entre seis tipos de FII (F18:H24).

## Como funcionam as fórmulas

### VF — valor futuro

O núcleo do cálculo no Excel em português é:

```excel
=VF(taxa_mensal;prazo_anos*12;-aporte;0;0)
```

| Argumento | Significado |
|---|---|
| taxa_mensal | Taxa efetiva mensal constante, digitada como percentual |
| prazo_anos*12 | Número de aportes mensais |
| -aporte | Saída de dinheiro mensal, com sinal negativo para que o resultado seja positivo |
| 0 (VP) | Patrimônio inicial igual a zero |
| 0 (tipo) | Aportes feitos ao final de cada mês |

O patrimônio é a soma dos aportes e do rendimento composto, supondo reinvestimento durante a acumulação. O total aportado é aporte × anos × 12. O ganho acumulado é patrimônio menos total aportado.

Os cenários seguem a mesma lógica, com referências absolutas para os valores fixos. Por exemplo, na linha de 2 anos, o núcleo da fórmula é `=VF($C$8;B18*12;-$C$6;0;0)`. Ao copiar para baixo, apenas B18 muda para a linha correspondente.

### Dividendos

O simulador usa uma taxa de dividendos separada da taxa de crescimento da carteira:

```excel
=G7*taxa_dividendos
```

O resultado é uma estimativa do fluxo mensal sobre o patrimônio ao término do prazo, não uma renda garantida nem um valor que deve ser somado novamente ao patrimônio. A taxa hipotética de acumulação já representa o crescimento composto durante a fase de reinvestimento.

### PROCV — chave composta

Na aba Perfis, cada linha corresponde a uma combinação única de perfil e tipo de FII. A primeira coluna é a chave, criada com:

```excel
=C7&"|"&D7
```

Por exemplo, `Conservador|Papel` identifica um único registro. Procurar somente "Papel" seria insuficiente, pois esse tipo aparece em três perfis.

Na aba Painel, o núcleo do cálculo do percentual é:

```excel
=PROCV(perfil&"|"&F18;tabela_perfis;4;FALSO)
```

- **perfil&"|"&F18:** cria uma chave com o perfil selecionado e o tipo da linha.
- **tabela_perfis:** intervalo de quatro colunas que começa pela chave.
- **4:** retorna a quarta coluna, onde está o percentual.
- **FALSO:** exige correspondência exata.

O valor aportado por tipo é o aporte mensal × percentual encontrado. Cada perfil deve totalizar 100%. Há fórmulas auxiliares nas duas abas que verificam a soma.

As fórmulas reais também tratam campos obrigatórios vazios e chaves ausentes para evitar resultados indevidos. O formato XLSX armazena os nomes de funções internacionais (FV, VLOOKUP etc.); o Excel em português os apresenta de modo localizado.

## Intervalos nomeados

| Nome | Referência |
|---|---|
| aporte | Painel!$C$6 |
| prazo_anos | Painel!$C$7 |
| taxa_mensal | Painel!$C$8 |
| salario | Painel!$C$9 |
| percentual_sugerido | Painel!$C$10 |
| aporte_sugerido | Painel!$C$11 |
| taxa_dividendos | Painel!$C$12 |
| perfil | Painel!$C$13 |
| tabela_perfis | Perfis!$B$7:$E$24 |

## Perfis de exemplo

| Tipo de FII | Conservador | Moderado | Arrojado |
|---|---:|---:|---:|
| Papel | 40% | 30% | 20% |
| Logística | 20% | 25% | 25% |
| Shoppings | 10% | 15% | 20% |
| Lajes corporativas | 10% | 10% | 15% |
| Híbridos | 10% | 15% | 15% |
| FOFs | 10% | 5% | 5% |
| **Total** | **100%** | **100%** | **100%** |

Fonte: percentuais fictícios criados para demonstrar o funcionamento da chave composta e a validação de 100%. Não foram obtidos de carteiras reais, não classificam risco e não constituem recomendação de investimento.

## Evidências de funcionamento

Ambas as imagens usam as mesmas premissas: aporte mensal de R$ 1.000,00, prazo de 10 anos, rendimento mensal de 0,80%, dividendos hipotéticos de 0,60% ao mês e salário fictício de R$ 5.000,00. O perfil não altera a taxa de retorno global, apenas a distribuição do aporte.

| Resultado esperado | Valor |
|---|---:|
| Total aportado | R$ 120.000,00 |
| Patrimônio projetado | R$ 200.217,47 |
| Dividendos mensais estimados | R$ 1.201,30 |
| Aporte sugerido no exercício (30% do salário) | R$ 1.500,00 |
| Patrimônio com aporte sugerido | R$ 300.326,20 |

### Perfil Conservador

![Visualização da planilha com perfil Conservador](imagens/perfil-conservador.png)

### Perfil Arrojado

![Visualização da planilha com perfil Arrojado](imagens/perfil-arrojado.png)

### Tabela de apoio

![Visualização da aba Perfis](imagens/apoio-perfis.png)

As imagens foram geradas a partir do workbook recalculado; a seleção dos perfis foi alterada sem mudar as demais premissas.

## Validação

- Os três perfis foram selecionados e recalculados: cada um somou 100% e distribuiu integralmente o aporte.
- O patrimônio foi conferido com a fórmula matemática do valor futuro de uma série de aportes mensais.
- Com aporte de R$ 800,00 e taxa de crescimento de 0%, ao fim de 10 anos o patrimônio foi R$ 96.000,00.
- Quando a taxa de crescimento foi apagada, o patrimônio ficou indisponível, mas o total aportado continuou sendo exibido.
- O arquivo XLSX salvo foi reaberto em um mecanismo compatível, e a mudança de perfil foi verificada novamente. Recomenda-se a conferência final no Microsoft Excel antes da submissão.

## Evoluções em relação ao enunciado

- Painel com layout próprio, áreas editáveis e resultados visualmente diferenciados.
- Gráfico de pizza com distribuição dinâmica por perfil e gráfico de colunas com os cinco horizontes.
- Taxa de dividendos independente da taxa de crescimento mensal.
- Segunda projeção baseada no aporte sugerido do salário.
- Conferência dos percentuais por perfil, validação de dados e tratamento de entradas vazias.

A versão demonstrada foi construída do zero a partir do enunciado, sem acesso à planilha resolvida do expert. As melhorias são comparadas às funcionalidades descritas no desafio, e não a uma inspeção do arquivo original.

## Limites do modelo

São simulações nominais e hipotéticas, sem inflação, impostos, taxas, oscilações de preços, inadimplência, vacância ou alterações no rendimento. FIIs são ativos de renda variável e dividendos podem mudar ou deixar de ser pagos. O percentual de 30% do salário é uma premissa editável do exercício, não uma orientação financeira individual.
