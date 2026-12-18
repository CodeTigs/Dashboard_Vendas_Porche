# Porsche Sales Intelligence · Data Sanitization & Executive Dashboard

Pipeline completo de **engenharia de dados e visualização executiva** desenvolvido para transformar uma base bruta e inconsistente de vendas da Porsche (`Porche_database.xlsx`) em um conjunto de dados auditável (`Porche_database_tratado.xlsx`) e uma **dashboard analítica interativa** (`porsche_dashboard.html`) inspirada na estética editorial da Porsche Brasil.

## 📌 Visão Geral do Projeto

O projeto é dividido em duas frentes complementares:

1. **Agente de Sanitização Orientado a Schema (`porsche_sanitizer_agent.py`)**

   * Lê dinamicamente as regras definidas em `Schema.md` (colunas obrigatórias, mapeamentos de saída, catálogo de modelos canônicos, faixa válida de ano-modelo e rótulos controlados).

   * Preserva integralmente as **12 colunas originais** e insere **9 colunas sanitizadas** (`*Sanitized`) imediatamente após suas respectivas colunas de origem (21 colunas no total).

   * Executa **7 verificações automáticas de qualidade** e exporta um Excel formatado com duas abas: `Porsche_Sanitized` e `Quality_Report`.

2. **Dashboard Executiva Interativa (`porsche_dashboard.html`)**

   * Aplicação web *single-file* (HTML + Tailwind CSS + Chart.js) com design system inspirado no site oficial da **Porsche Brasil** (`#0E0E12` Obsidian, `#F4F5F6` Porcelain, `#D5001C` Guards Red, `#B89B5E` Neodyme e tipografia *Plus Jakarta Sans*).

   * Incorpora os **100 registros tratados** com filtros globais reativos, KPIs executivos, gráficos sincronizados, painel de **Raio-X por Cidade**, tabela pesquisável/ordenável e exportação de CSV filtrado.

## 🕒 Linha do Tempo do Projeto

Abaixo está o registro cronológico de todas as etapas e alterações realizadas desde a planilha bruta inicial até a dashboard final:

| Etapa | Fase | Artefato Principal | Alterações e Entregas | 
| ----- | ----- | ----- | ----- | 
| **01** | **Ingestão e Diagnóstico** | `Porche_database.xlsx` + `Schema.md` | Leitura da base bruta com **100 registros** e **12 colunas** contendo ruídos (datas inválidas no calendário, anos por extenso/hifenizados, preços com `k`/texto/formatos US e europeu, quilometragem em `KM`/milhas/`new`, erros de digitação como `DELIVERD` e nomes de cidades/estados fora do padrão). | 
| **02** | **Criação do Agente de Sanitização** | `porsche_sanitizer_agent.py` | Desenvolvimento da classe `PorscheSanitizerAgent` com parser dinâmico do `Schema.md`, conversão de numerais por extenso, conversão de `KM` para milhas (`1 km = 0.621371 mi`), padronização USPS de estados e validação rigorosa de datas ISO (`YYYY-MM-DD` ou `INVALID`). | 
| **03** | **Execução e Auditoria de Qualidade** | `Porche_database_tratado.xlsx` | Geração da planilha tratada com **21 colunas** (12 originais + 9 `*Sanitized`) e criação da aba `Quality_Report`. Todos os **7 Quality Checks** passaram (`PASS`). Foram identificadas **24 datas inválidas** (marcadas como `INVALID`) e **4 quilometragens numéricas sem unidade** (`sale_id` 9, 16, 40 e 90) registradas como alerta de auditoria. | 
| **04** | **Refinamento do Agente (v2)** | `porsche_sanitizer_agent_2.py` / `Porche_database_tratado_2.xlsx` | Ajuste de regex de fronteira de palavra (`(?<![a-z])...(?![a-z])`) em `sanitize_price` e `sanitize_mileage` e melhoria no detalhamento do log de quilometragem na aba de qualidade (`válidos`, `INVALID` e `erros`). | 
| **05** | **Dashboard Analítica Interativa** | `porsche_dashboard.html` | Construção da interface executiva *single-file* baseada na base tratada (`Porche_database_tratado_3.xlsx`) e inspirada na Porsche Brasil. Implementação de filtros globais (Modelo, Ano-Modelo, Cidade, Método de Pagamento), 5 KPIs, gráfico de modelos por cidade (Volume/Receita e Linha/Modelo Exato), análise de ano-modelo por período (`2024–2027`, Datas Válidas/Inválidas), 4 cards de insights automáticos, Raio-X por cidade, mix de pagamento, tabela ordenável e exportação CSV. | 
| **06** | **Documentação para GitHub** | `README.md` | Consolidação da documentação técnica, instruções de uso, resumo de qualidade e linha do tempo completa para publicação no repositório. | 

## 📊 Resumo dos Resultados de Qualidade

Todos os **7 critérios de qualidade** definidos em `Schema.md` foram aprovados (`PASS`):

| Coluna Origem | Coluna Sanitizada | Válidos | `INVALID` | Valores Únicos | Observações | 
| ----- | ----- | ----- | ----- | ----- | ----- | 
| `sale_date` | `SaleDateSanitized` | 76 | 24 | 76 | Datas inexistentes no calendário (ex.: `2024-02-30`, `April 31st, 2024`) marcadas como `INVALID`. | 
| `porsche_model` | `PorscheModelSanitized` | 100 | 0 | 40 | 39 trims canônicos + `911 Carrera Cabriolet` preservado em *Title Case*. | 
| `model_year` | `ModelYearSanitized` | 100 | 0 | 7 | Anos entre `2020` e `2026` (converte `20-23`, `20 24` e por extenso). | 
| `sale_price` | `SalesPriceSanitized` | 100 | 0 | 95 | Faixa de `$58,900.00` a `$286,500.00` USD (2 casas decimais). | 
| `vehicle_mileage` | `VehicleMileageSanitized` | 100 | 0 | 86 | Inteiros em milhas (`0` a `52,000` mi); 4 registros em `KM` convertidos. | 
| `payment_method` | `PayMethodSanitized` | 100 | 0 | 9 | 100% mapeados nos 9 rótulos controlados. | 
| `city` | `CitySanitized` | 100 | 0 | 79 | Normalizados em *Title Case* preservando abreviações como `St. Louis`. | 
| `state` | `StateSanitized` | 100 | 0 | 33 | 100% em códigos USPS de 2 letras. | 
| `delivery_status` | `DeliveryStatusSanitized` | 100 | 0 | 10 | 100% mapeados nos rótulos controlados (ex.: `DELIVERD` → `Delivered`). | 

## 🚀 Como Executar

### 1. Executar o Agente de Sanitização (Python)

Instale as dependências:

```
pip install pandas openpyxl

```

Execute o pipeline sobre a base bruta:

```
python porsche_sanitizer_agent.py \
  --input Porche_database.xlsx \
  --schema Schema.md \
  --output Porche_database_tratado.xlsx

```

### 2. Abrir a Dashboard Interativa

Não há necessidade de servidor ou etapa de build: basta abrir o arquivo `porsche_dashboard.html` diretamente no navegador (ou publicá-lo via **GitHub Pages**).

## 🎯 Perguntas de Negócio Respondidas pela Dashboard

1. **Quais os principais modelos de carro vendidos por cidade?**

   * Gráfico horizontal empilhado das Top 12 cidades com alternância entre *Volume* / *Receita* e *Linha Porsche* / *Modelo Exato*, além de ranking clicável.

2. **Qual ano de modelo de carro mais saiu em um período?**

   * Seletor temporal (`Todos os Períodos`, `2024`, `2025`, `2026`, `2027`, `Datas Válidas`, `Datas Inválidas`) com banner executivo dinâmico e matriz *Ano da Venda × Ano-Modelo*.

3. **Insights de carros populares em cada cidade**

   * 4 cards de inteligência automática (líder em volume, líder em receita/luxo, praças com modelo único e perfil de eletrificação) e um painel de **Raio-X por Cidade** comparando o ticket médio local com a média global da operação.

## ⚠️ Pontos de Atenção na Base Original

* **Datas inválidas (24 registros):** preservadas na coluna original `sale_date` e sinalizadas como `INVALID` em `SaleDateSanitized`, com listagem completa na seção 3 da aba `Quality_Report`.

* **Quilometragens numéricas sem unidade (4 registros):** `sale_id` `9` (`28`), `16` (`11`), `40` (`9.5` → `10`) e `90` (`42`) vieram como números puros do Excel. Foram mantidos literalmente em milhas inteiras conforme o schema e documentados na seção 4 da aba `Quality_Report`.