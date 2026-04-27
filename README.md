# 📊 Dashboard — Controle de Ordens Abertas em Produção

[![Power BI](https://img.shields.io/badge/Power%20BI-F2C811?style=flat&logo=powerbi&logoColor=black)](https://powerbi.microsoft.com/)
[![Power Query](https://img.shields.io/badge/Power%20Query-217346?style=flat&logo=microsoft-excel&logoColor=white)](https://learn.microsoft.com/pt-br/power-query/)
[![DAX](https://img.shields.io/badge/DAX-0078D4?style=flat&logo=microsoft&logoColor=white)](https://learn.microsoft.com/pt-br/dax/)
[![Excel](https://img.shields.io/badge/Excel-217346?style=flat&logo=microsoft-excel&logoColor=white)](https://www.microsoft.com/excel)

Desenvolvi um dashboard em Power BI para acompanhar em tempo real as ordens de serviço (OS) abertas em fábrica. O objetivo foi criar uma ferramenta de apoio à gestão que mostrasse, de forma clara, **onde cada pedido está no processo produtivo**, o que está atrasado e onde estão os gargalos.

---

## Objetivo

Trabalho em um ambiente de produção industrial e senti a necessidade de ter uma visão consolidada de todas as ordens em fábrica. O desafio foi transformar uma base de dados complexa — onde cada OS tem múltiplas operações em sequência, passando por diferentes centros de trabalho — em algo visual e acionável para a tomada de decisão.

---

## Demonstração

> 📸 *Prints das abas do dashboard*

![Visão Executiva](assets/executivo.png)
![Centros de Trabalho](assets/centros.png)
![Tratadores](assets/tratadores.png)
![Super Críticos](assets/supercriticos.png)

---

## O que o dashboard mostra

O projeto está dividido em 4 abas:

**Visão Executiva** — panorama geral da fábrica: total de pedidos em aberto, volume de peças, média de dias de atraso e distribuição dos pedidos por faixa de prazo.

**Centros de Trabalho** — análise focada nos centros internos de produção: fila de ordens, volume de peças, quais centros concentram mais atrasos.

**Tratadores** — acompanhamento das operações externas (tratamentos de superfície, por exemplo): volume por tratador, status das ordens e distribuição por cliente.

**Super Críticos** — as ordens que precisam de atenção imediata: as mais antigas em produção, cobertura de prazo e ranking de criticidade.

---

## Como os dados funcionam

<details>
<summary><strong>Pipeline de tratamento no Power Query (M)</strong></summary>

O maior desafio técnico foi transformar a estrutura original dos dados. Cada OS chegava com todas as suas operações em uma única célula de texto separada por vírgula — precisei expandir isso em linhas individuais e gerar um índice de posição para cada operação dentro da OC.

O pipeline passou pelas seguintes etapas:

1. **Carga** dos arquivos `dataset.xlsx` e `abrev.xlsx`
2. **Tratamento de OCs vazias** — pedidos sem número recebem identificador único (`SEM_PED_N`)
3. **Tradução das operações** — abreviações são expandidas via `List.Accumulate` usando a tabela de abreviações
4. **Expansão** — cada operação vira uma linha individual
5. **Geração de índice** — cada operação recebe sua posição na sequência da OC (ex: `3/9` = 3ª operação de 9)
6. **Classificação** — coluna `Execução` identifica se o centro é Interno ou Tratador
7. **Cálculos** — dias de atraso, dias em produção, faixas de classificação e status de prazo

O código completo está em [`powerquery/tratamento_dataset.m`](powerquery/tratamento_dataset.m).

</details>

<details>
<summary><strong>Medidas DAX</strong></summary>

Criei medidas separadas para três escopos diferentes — Geral, Internos e Tratadores — para conseguir comparar os volumes e atrasos entre os tipos de operação:

- **Geral:** total sem filtro de tipo (`OCs CT Geral`, `Peças Geral`, `OCs Atrasadas Geral`...)
- **Internos:** filtrado por `Execução = "Interno"` (`OCs Interno`, `Peças Internas`, `OCs Atrasadas Internas`...)
- **Tratadores:** filtrado por `Execução = "Tratador"` (`OCs Tratador`, `Peças Tratador`, `OCs Atrasadas Tratadores`...)

Além disso, criei cards dinâmicos que identificam automaticamente qual centro ou tratador tem mais OCs, mais peças ou mais atrasos no contexto filtrado.

</details>

---

## Estrutura do Repositório

```
dashboard_ordens_abertas/
│
├── README.md
├── dashboard.pbix
│
├── data/
│   ├── dataset.xlsx        # Base de ordens de serviço (dados fictícios)
│   └── abrev.xlsx          # Tabela de abreviações e classificação de centros
│
├── powerquery/
│   └── tratamento_dataset.m  # Pipeline completo de tratamento
│
└── assets/                 # Prints das abas do dashboard
```

---

## Como Executar

```bash
# Clone o repositório
git clone https://github.com/BeatrizAndradeDS/dashboard_ordens_abertas.git

# Abra o arquivo dashboard.pbix no Power BI Desktop
```

Depois de abrir, vá em **Transformar Dados → Configurações da Fonte de Dados** e aponte os caminhos para os arquivos na pasta `data/`. Clique em **Atualizar** para carregar.


---

## Sobre mim

**Beatriz Andrade**  
Analista de Dados | Power BI · SQL · Python

[![LinkedIn](https://img.shields.io/badge/LinkedIn-Beatriz%20Andrade-blue?style=flat&logo=linkedin)](https://www.linkedin.com/in/andrade-beatriz/)
[![GitHub](https://img.shields.io/badge/GitHub-BeatrizAndradeDS-black?style=flat&logo=github)](https://github.com/BeatrizAndradeDS)
[![Email](https://img.shields.io/badge/Email-biasandrade@gmail.com-red?style=flat&logo=gmail)](mailto:biasandrade@gmail.com)
[![Portfólio](https://img.shields.io/badge/Portf%C3%B3lio-beatrizandradeds.github.io-blue?style=flat)](https://beatrizandradeds.github.io/portfolio)

---

Se esse projeto te ajudou ou te inspirou, considera dar uma estrela! ⭐