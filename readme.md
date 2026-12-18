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

## Linha do Tempo do Projeto

### 1. Diagnóstico da Base Bruta (`Porche_database.xlsx`)
- Análise inicial dos 100 registros e 12 colunas originais (`sale_id`, `sale_date`, `customer_name`, `porsche_model`, `model_year`, `sale_price`, `vehicle_mileage`, `payment_method`, `city`, `state`, `salesperson`, `delivery_status`).
- Mapeamento das inconsistências nos dados:
  - **Datas inválidas e mistas:** `2024-02-30`, `April 31st, 2024`, `2024/15/07`, `08/19/24`, `Dec 25th 2024`.
  - **Anos-modelo fora do padrão:** valores por extenso (`twenty twenty four`, `two thousand twenty one`) e com separadores (`20-23`, `20 24`).
  - **Preços heterogêneos:** `$79,500.00`, `235000 USD`, `USD 112.750`, `$121k`, `eighty two thousand USD`.
  - **Quilometragens mistas:** unidades em milhas e quilômetros (`KM 18,900`, `KM 10,900`), textos (`zero miles`, `new`, `twelve thousand miles`) e números puros sem unidade (`28`, `11`, `9.5`).
  - **Categorias inconsistentes:** métodos de pagamento (`Credit card`, `bank-transfer`, `WireTransfer`), cidades/estados (`ma`, `Washington`, `california`) e status de entrega (`delivered!!!`, `DELIVERD`, `in-transit`).

![Base bruta antes da sanitização]<img width="1552" height="737" alt="assets01-base-bruta" src="https://github.com/user-attachments/assets/64b1bf91-084d-406f-ac5f-8c538d3be8a6" />

)

---

### 2. Desenvolvimento do Agente de Sanitização (`porsche_sanitizer_agent.py`)
- Leitura dinâmica das regras definidas em `Schema.md` (colunas obrigatórias, modelos canônicos, faixa válida de ano-modelo e rótulos controlados).
- Implementação de sanitizadores determinísticos por coluna, incluindo:
  - Validação de calendário e conversão para ISO `YYYY-MM-DD` (ou `INVALID`).
  - Conversão de `KM` para milhas inteiras (`1 km = 0.621371 mi`).
  - Padronização de preços para USD numérico com duas casas decimais.
  - Normalização de estados para siglas USPS de duas letras e cidades em *Title Case*.
  - Correção de pontuação, capitalização e erros de digitação em status de entrega (ex.: `DELIVERD` → `Delivered`).
- Execução automática de 7 verificações de qualidade (*Quality Checks*) e geração da aba `Quality_Report`.

---

### 3. Base Tratada e Auditoria (`Porche_database_tratado.xlsx`)
- Geração da planilha final com todas as colunas sanitizadas (`SaleDateSanitized`, `PorscheModelSanitized`, `ModelYearSanitized`, `SalesPriceSanitized`, `VehicleMileageSanitized`, `PayMethodSanitized`, `CitySanitized`, `StateSanitized`, `DeliveryStatusSanitized`).
- Destaque visual em vermelho claro para os **24 registros com datas `INVALID`**, garantindo zero valores em branco nas colunas tratadas.
- Conversão validada dos valores em `KM` para milhas (ex.: `KM 18,900` → `11744` mi) e padronização de preços, modelos, pagamentos, cidades, estados e status.

![Base tratada após execução do agente]<img width="1627" height="765" alt="assets02-base-tratada" src="https://github.com/user-attachments/assets/44fc32ca-90b0-4033-ae98-5fea2cf5573a" />


---

### 4. Dashboard Executiva Interativa (`porsche_dashboard.html`)
- Construção da dashboard em HTML com identidade visual inspirada no site oficial da Porsche Brasil (preto obsidiana, porcelana e destaques em *Guards Red*).
- Inclusão de filtros globais reativos (**Modelo/Linha**, **Ano-Modelo**, **Cidade** e **Método de Pagamento**), com botão para limpar filtros e exportação em CSV.
- KPIs consolidados em tempo real:
  - **Receita Total:** `$12,827,800.50`
  - **Veículos Vendidos:** `100 / 100` (`41,0%` entregues)
  - **Ticket Médio:** `$128,278.01` (mediana `$114,825.00`)
  - **Modelo Mais Vendido:** `Cayenne Coupe` (4 un. · família líder: `911` com 23 un.)
  - **Ano-Modelo Líder:** `2024` (29 unidades / `29,0%`)
- Gráfico interativo de distribuição geográfica por cidade (alternância entre **Por Volume** / **Por Receita** e **Linha Porsche** / **Modelo Exato**) integrado ao ranking interativo de cidades.

![Dashboard final Porsche Sales Intelligence]<img width="1477" height="911" alt="assets03-dashboard-final" src="https://github.com/user-attachments/assets/03790cbc-830c-4af3-babe-e6c8174561df" />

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
