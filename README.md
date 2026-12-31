# Simulador de Fundos Imobiliários em Excel

Projeto didático inspirado no desafio de Excel da DIO. O objetivo é demonstrar como dados de entrada podem gerar simulações, cenários e uma divisão dinâmica de aportes em um painel utilizável sem editar fórmulas.

## Como usar

Abra `Simulador_de_FIIs.xlsx` no Excel, na aba **Simulador**. Altere apenas as células azuis: salário de exemplo, aporte mensal, prazo, rendimento total mensal, taxa estimada de distribuição de dividendos e perfil de investidor. As células cinza apresentam resultados calculados.

| Pergunta de negócio | Local |
| --- | --- |
| Quanto investir por mês? | D8: aporte informado; D7: sugestão de 30% do salário |
| Por quantos anos? | D9 |
| Qual a taxa de rendimento mensal? | D10 |
| Quanto patrimônio acumular? | F7 |
| Quanto receber de dividendos mensais? | I7, usando a taxa hipotética em D11 |

As abas **Perfis** e **Guia** trazem a tabela de pesos editáveis e a explicação das fórmulas.

## Fórmulas principais (Excel em português)

- Patrimônio futuro: `=VF(taxa_mensal;prazo_anos*12;-aporte;0;0)`. A taxa é por mês; o prazo é convertido de anos a meses; o sinal negativo representa a saída mensal de dinheiro; o saldo inicial é zero; o último argumento indica aporte ao fim do mês.
- Dividendos: `=patrimonio*taxa_dividendos`. O resultado é uma estimativa da renda mensal ao final do prazo.
- Cenários: `=VF($D$10;B18*12;-$D$8;0;0)`. Ao copiar, as referências absolutas fixam taxa e aporte, enquanto o prazo muda.
- Alocação por perfil: `=PROCV(perfil&"|"&B27;tabela_perfis;4;FALSO)`. A chave de texto usa perfil e tipo de fundo; a quarta coluna retorna o percentual; FALSO exige correspondência exata. O valor mensal de cada tipo é `=aporte*C27`.

## Nomes definidos

| Nome | Referência |
|---|---|
| salario | Simulador!D6 |
| aporte_sugerido | Simulador!D7 |
| aporte | Simulador!D8 |
| prazo_anos | Simulador!D9 |
| taxa_mensal | Simulador!D10 |
| taxa_dividendos | Simulador!D11 |
| perfil | Simulador!D12 |
| patrimonio | Simulador!F7 |
| tabela_perfis | Perfis!A5:D22 |
| lista_perfis | Perfis!F5:F7 |

## Pesos ilustrativos dos perfis

| Tipo | Conservador | Moderado | Agressivo |
|---|---:|---:|---:|
| Papel | 40% | 30% | 20% |
| Tijolo | 35% | 30% | 25% |
| Híbridos | 10% | 15% | 15% |
| FOFs | 10% | 10% | 10% |
| Desenvolvimento | 0% | 10% | 20% |
| Hotelaria | 5% | 5% | 10% |
| **Total** | **100%** | **100%** | **100%** |

Os pesos foram definidos como exemplos didáticos para testar o PROCV e a validação de soma. Não foram extraídos de uma recomendação financeira e não representam avaliação dos riscos dos fundos.

## Evoluções em relação ao escopo inicial

- Dois gráficos dinâmicos: projeção de patrimônio e composição por perfil.
- Simulação adicional usando 30% do salário como aporte.
- Retorno total e taxa de dividendos separados, evitando somar a distribuição duas vezes.
- Células calculadas protegidas sem senha; entradas validadas e destacadas; guia de estudo integrado.
- Validação automática da soma dos percentuais por perfil.

## Evidências de funcionamento

O mesmo exemplo foi recalculado em dois perfis, mantendo aporte de R$ 750, prazo de 10 anos, rendimento hipotético de 0,8% ao mês e yield de 0,6% ao mês: o patrimônio projetado é R$ 150.163,10 e os dividendos mensais são R$ 900,98; apenas a composição do aporte muda. Com taxa de rendimento zero, a projeção retorna R$ 90.000,00 (750 × 120). Os perfis devem somar 100%.

### Moderado
![Simulador no perfil moderado](imagens/perfil-moderado.png)

### Agressivo
![Simulador no perfil agressivo](imagens/perfil-agressivo.png)

Todas as entradas são fictícias. As projeções são nominais e supõem taxa constante e reinvestimento durante a acumulação; não incluem impostos, custos, inflação nem variação das cotas ou dividendos. Não é uma recomendação de investimento.

## Documentação

- [Função VF](https://support.microsoft.com/pt-br/excel/functions/fv-function)
- [Função PROCV](https://support.microsoft.com/pt-br/excel/functions/vlookup-function)
- [Nomes definidos](https://support.microsoft.com/pt-br/excel/get-started/define-and-use-names-in-formulas)
- [Referências de célula](https://support.microsoft.com/pt-br/excel/create-or-change-a-cell-reference)
