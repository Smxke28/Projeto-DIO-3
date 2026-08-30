# Dashboard de Vendas — Xbox Game Pass (Excel)

Desafio da DIO sobre dashboards de vendas. Diferente dos outros dois desafios que fiz (o de FIIs e o de IR), aqui o arquivo de partida (`base_de_dados.xlsx`) realmente estava vazio nas partes que importam — só vinham prontos a base de assinantes (295 registros) e os assets visuais (paleta de cor, logos). As abas `Cálculos` e `Dashboard` eu construí do zero.

A DIO também disponibilizou um gabarito (`dashboard_xbox_finalizado.xlsx`) pra referência. Usei ele pra entender o que se esperava, mas não copiei — troquei tabela dinâmica por fórmula, corrigi um erro que achei no gabarito, e adicionei duas análises que não estavam pedidas.

## O erro que achei no gabarito

A pergunta de negócio 1 do material original pede o faturamento de **planos anuais**. Fui conferir a tabela dinâmica que responde essa pergunta e o filtro aplicado nela era Subscription Type = **Monthly**, não Annual. Ou seja, o gabarito responde a pergunta errada — mostra faturamento de planos mensais com a legenda de "planos anuais". Só percebi isso porque fui abrir o XML interno da tabela dinâmica pra entender os campos, não dava pra ver isso só olhando a célula.

Na minha versão, o filtro está correto: `Subscription Type = "Annual"`.

## Por que fórmula em vez de Tabela Dinâmica

O gabarito usa Tabela Dinâmica nativa do Excel pra tudo. Eu optei por `SUMIFS`/`SUMIF` direto. Duas razões: primeiro, fórmula fica visível e auditável célula por célula — dá pra clicar em qualquer resultado e ver exatamente de onde veio, sem precisar atualizar cache de tabela dinâmica toda vez que alguém adicionar uma linha na base. Segundo, geração/edição de Tabela Dinâmica via automação (que foi como montei esse arquivo) não é bem suportada — então fórmula também foi a opção mais confiável tecnicamente.

```
Faturamento Anual (Sim/Não renovação):
=SUMIFS(Bases!$M$2:$M$296, Bases!$G$2:$G$296, "Annual", Bases!$E$2:$E$296, "Yes")

Total EA Play (todas as assinaturas):
=SUMIF(Bases!$H$2:$H$296, "Yes", Bases!$I$2:$I$296)
```

## O que adicionei além do pedido

O desafio pedia só "criar um dashboard de vendas". Além das 4 perguntas de negócio do material (faturamento anual, por renovação, EA Play, Minecraft Pass), incluí duas análises próprias:

- **Faturamento por plano** (Core / Standard / Ultimate) — pra saber qual tier realmente traz receita, não só volume de assinante;
- **Tendência mensal de faturamento ao longo de 2024** — a base tem data de início de cada assinatura, e ninguém tinha usado essa coluna pra nada além de exibir. Um gráfico de linha com o total por mês mostra sazonalidade que nenhuma das perguntas originais captura.

## Sobre o filtro interativo

O gabarito usa Segmentação de Dados (slicer) ligada à Tabela Dinâmica. Slicer nativo não dá pra criar via automação de forma confiável, então substituí por uma lista suspensa (`Dashboard!D42`) que alimenta uma fórmula condicional:

```
=IF(D42="Todos", SOMA total, SOMASE(Tipo de Assinatura, D42, Valor))
```

Funcionalmente faz a mesma coisa — trocar o tipo de assinatura e ver o total mudar na hora — só que sem o visual de botões do slicer. É uma troca consciente de estética por confiabilidade de geração, não uma limitação que eu não sabia resolver.

## Estrutura do arquivo

| Aba | Conteúdo |
|---|---|
| `Assets` | Paleta de cores e logos (Xbox, EA Play, Minecraft) fornecidos pela DIO |
| `Bases` | 295 assinantes: plano, preço, renovação, add-ons, valor total. Adicionei uma coluna `Mês` (texto extraído da data de início) só pra viabilizar o gráfico de tendência |
| `Cálculos` | As 4 perguntas de negócio originais + as 2 adicionais, todas em fórmula, mais o filtro interativo |
| `Dashboard` | KPIs, os 3 gráficos e o filtro, com a identidade visual do Xbox |

## Estrutura deste repositório

```
dashboard-vendas-xbox/
├── README.md
├── Dashboard_Vendas_Xbox_GamePass.xlsx
└── images/
    └── dashboard_visao_geral.png
```

Desafio da [DIO](https://www.dio.me/).
