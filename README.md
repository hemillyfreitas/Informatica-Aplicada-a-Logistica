# Informática Aplicada à Logística

Repositório com as atividades da disciplina de **Informática Aplicada à Logística**, organizadas por sequência. As atividades trabalham com **dados abertos governamentais**, usando fórmulas e gráficos no **Excel** e dashboards no **Power BI**.

## Sumário

| # | Atividade | Status | Ferramenta | Arquivo |
|---|-----------|--------|------------|---------|
| 1 | Apresentação em equipe – 13/08 | Concluído | — | — |
| 2 | Aula 28 de agosto | Concluído | — | — |
| 3 | Planilhas eletrônicas e dados abertos | Concluído | Excel | `Atividade_2.xlsx` |
| 4 | Empresas Multimodais e Perguntas | Concluído | Excel | `Atividade_1.xlsx` |
| 5 | Dados_abertos_5_perguntas | Concluído | Power BI | `Atividade_3.pbix` |
| 6 | Power BI com figuras | Concluído | Power BI | `Acidente_de_Transito_Brasil_Datatran.pbix` |
| 7 | Regressão linear, uso de IA e visualizações | Concluído | Power BI, Excel e Google Colab | `expectativa_de_vida.pbix, regressao_horas_nota.xlsx, regressao_linear.ipynb` |

---

## 1. Apresentação em equipe – 13/08

<img width="948" height="527" alt="image" src="https://github.com/user-attachments/assets/f4b17d46-65b1-45e7-9e5e-f22eac26554e" />


**Status:** Concluído

Apresentação pessoal sobre minha trajetória, experiências, interesses e perspectivas profissionais.

### Conteúdo apresentado

---

## 2. Aula 28 de agosto

<img width="1919" height="1021" alt="image" src="https://github.com/user-attachments/assets/f71aa3cd-117c-48bd-84a4-28372047b95b" />


**Status:** Concluído

---

## 3. Planilhas eletrônicas e dados abertos

<img width="1919" height="1007" alt="image" src="https://github.com/user-attachments/assets/be29b2f5-e52d-4048-b752-e36b6cbe5447" />


**Status:** Concluído

**Enunciado:** acessar dados abertos governamentais, coletar um conjunto de dados de preferência (`.csv`) e elaborar e responder, via fórmulas ou gráficos, 5 perguntas sobre os dados.

**Fonte dos dados:** Autos de Infração Ambiental, do [Portal de Dados Abertos do Estado de São Paulo](https://dadosabertos.sp.gov.br/).

**Base:** 147.051 autos de infração, entre 2019 e 2026 (2026 é ano parcial), com as colunas `NIS`, `Sigla`, `Número Auto`, `Ano Processo`, `Número Processo`, `Situacao`, `Status`, `Classe Infração`, `Data Infração`, `Dia`, `Mês`, `Ano` e `Municipio`.

> **Atenção:** na base original, a coluna `Dia` guarda o número do **mês** (01 a 12) e a coluna `Mês` guarda o **dia**. Por isso, as contagens por mês usam a coluna `Dia`.

### Perguntas e respostas

| Pergunta | Resposta | Gráfico |
|----------|----------|---------|
| **P1:** Qual classe de infração aparece com maior frequência? | **FLORA**, com 68.720 autos (cerca de 46,7% do total). | Barras horizontais |
| **P2:** Quais municípios concentram mais autos? | **São Paulo** lidera (6.678), seguido por Ubatuba (3.059) e Itanhaém (2.669). | Top 10 municípios, barras horizontais |
| **P3:** Em quais meses há maior quantidade de autos? | **Março** é o maior (13.859) e **dezembro** o menor (9.151). | Colunas |
| **P4:** Quais são os 10 status mais frequentes e qual é o maior? | O maior é **AIA pago**, com 20.959 autos. | Top 10 status, barras horizontais |
| **P5:** Quantos municípios tiveram infrações? | **649 municípios** (veja a observação abaixo). | Caixa de texto |

> **Observação sobre a P5:** a fórmula com `[#Tudo]` inclui o cabeçalho da coluna na contagem e resulta em 650. Sem o `[#Tudo]`, o resultado correto é **649**.

### Fórmulas utilizadas

| Uso | Fórmula |
|-----|---------|
| Autos por classe de infração | `=COUNTIF(Tabela1[[#All];[Classe Infração]]; A2)` |
| Autos por ano | `=SUMPRODUCT(--(Tabela1[Ano]=AA4))` |
| Autos por município | `=COUNTIF(Tabela1[Municipio]; AD4)` |
| Autos por status | `=COUNTIF(Tabela1[Status]; AG4)` |
| Autos por mês | `=SUMPRODUCT(--(Tabela1[Dia]=AJ4))` |
| Total de municípios | `=CONT.VALORES(Tabela3[Municipio])` |

### Resumo das funções

- **COUNTIF (CONT.SE):** conta quantas células são iguais a um valor ou atendem a uma condição.
- **COUNTA (CONT.VALORES):** conta quantas células não estão vazias, sem olhar o conteúdo.
- **SUMPRODUCT (SOMARPRODUTO):** multiplica e soma listas ao mesmo tempo. Com `--(condição)`, vira uma contagem de texto exato, por exemplo quantos autos têm o ano "2020".

As tabelas de apoio dos gráficos ficam nas colunas **AA a AL** da aba **Gráficos**.

---

## 4. Empresas Multimodais e Perguntas

<img width="1353" height="922" alt="image" src="https://github.com/user-attachments/assets/4fbc60a1-34f1-4dd3-9fa8-d224797837c1" />


**Status:** Concluído

**Base de dados:** [Dados abertos da ANTT: Operador de Transporte Multimodal](https://dados.antt.gov.br/dataset/operador-transporte-multimodal/resource/9f76aca6-0e8d-4c13-8851-0ad8ced5c5b7)

### Ferramenta utilizada

Excel.

**Arquivo:** `Atividade_1.xlsx`

**Base:** 1.382 empresas, com as colunas `pais_de_origem`, `razao_social`, `cnpj`, `logradouro`, `cidade`, `uf`, `cep`, `e_mail`, `cotm`, `adesao_ao_decreto_1563_95`, `dia`, `mês` e `ano`.

### Perguntas e respostas

| Pergunta | Resposta | Fórmula |
|----------|----------|---------|
| **P1:** Qual estado tem a maior quantidade de empresas? | **São Paulo**, com 569 empresas. | `=COUNTIF(operador_transporte_multimodal!F:F; A2)` |
| **P2:** Qual(is) país(es) tem(têm) a menor contagem de empresas? | **Paraguai, Alemanha e Suíça**, com 1 empresa cada. | `=COUNTIF(operador_transporte_multimodal!A:A; O2)` |
| **P3:** Quantas empresas cumprem e quantas não cumprem a adesão ao decreto 1.563/95? | **Cumprem: 275**; **não cumprem: 1.107**. | `=COUNTIF(operador_transporte_multimodal!J:J; S2)` |

Também foi criada a coluna auxiliar **Data**, que monta a data a partir das colunas de dia, mês e ano: `=DATE(M2;L2;K2)`.

Os gráficos de cada pergunta estão na aba **Gráficos** do arquivo.

---

## 5. Dados_abertos_5_perguntas

<img width="1352" height="911" alt="image" src="https://github.com/user-attachments/assets/56f719cd-2388-41fa-8386-e7b624e55727" />


**Status:** Concluído

**Enunciado:** acessar dados abertos governamentais, considerando o que foi coletado na atividade anterior, e elaborar e responder, por meio de **dashboards no Power BI**, 5 perguntas sobre os dados.

**Fonte dos dados:** os mesmos Autos de Infração Ambiental da atividade 3.

### Dashboard "Auto Inflação"

| Pergunta | Visual | Campos |
|----------|--------|--------|
| Como evoluiu a quantidade de autos por ano? | Gráfico de linhas | `Ano` e `Total Autos` |
| Qual classe de infração aparece com maior frequência? | Colunas agrupadas | `Classe Infração` e `Total Autos` |
| Quais municípios concentram mais autos? | Barras agrupadas, filtro dos 5 primeiros | `Municipio` e `Total Autos` |
| Quais são os status mais frequentes? | Pizza, filtro dos 5 primeiros | `Status` e `Total Autos` |
| Em quais meses há maior quantidade de autos? | Colunas agrupadas | `Mes nome` e `Total Autos` |

### Fórmulas utilizadas

**Medida em DAX (`Total Autos`):** conta as linhas da tabela dentro do filtro de cada visual.

```dax
Total Autos = COUNTROWS('Autos-de-Infracao-Ambiental-a-p')
```

**Coluna no Power Query, linguagem M (`Mes nome`):** converte o número do mês (coluna `Dia`) no nome abreviado.

```powerquery
{"Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"}{[Dia]-1}
```

### Principais resultados

- **2020** foi o ano com mais autos (22.636). A quantidade cai a cada ano depois disso, chegando a 15.602 em 2025.
- **FLORA** é a classe mais frequente, com 68.720 autos.
- **São Paulo** é o município com mais autos (6.678).
- **AIA pago** é o status mais frequente (20.959).
- **Março** é o mês com mais autos.

> Para abrir o arquivo `.pbix`, é necessário o **Power BI Desktop**.

---

---

## 6. Power BI com figuras

<img width="1301" height="732" alt="image" src="https://github.com/user-attachments/assets/156ae20b-5f11-4d93-9a42-a3a5481a0e81" />


**Status:** Concluído

**Enunciado:** acessar dados abertos governamentais e coletar um conjunto de dados de preferência. Selecionar uma tabela dimensional que contenha links para figuras representativas e que estabeleça um relacionamento de 1 para muitos com a tabela principal. Fazer visualizações que mostrem a interação entre as duas tabelas e mostrem as figuras. Postar tudo no GitHub.

**Fonte dos dados:** Acidentes de trânsito em rodovias federais de 2025 (`datatran2025.csv`), dos Dados Abertos da Polícia Rodoviária Federal (PRF).

**Arquivo:** `Acidente_de_Transito_Brasil_Datatran.pbix`

### Modelo de dados

O modelo tem duas tabelas ligadas por um relacionamento de muitos para um:

| Tabela | Tipo | O que contém |
|--------|------|--------------|
| `Acidentes` | Fato | Um registro por acidente, com UF, município, causa, tipo, fase do dia, condição meteorológica e contagens de pessoas, mortos, feridos e veículos |
| `Dim_Tipo_Acidente` | Dimensão | Um registro por tipo de acidente (17 tipos) e o link (`imagem`) de uma figura representativa |

**Relacionamento:** `Acidentes[tipo_acidente]` (muitos) → `Dim_Tipo_Acidente[tipo_acidente]` (um), com filtro em uma direção.

**Colunas mantidas na tabela `Acidentes`:** uf, municipio, causa_acidente, tipo_acidente, fase_dia, condicao_metereologica, pessoas, mortos, feridos_leves, feridos_graves, ilesos, ignorados, feridos e veiculos. As outras colunas do CSV original (que tem 30) foram removidas no Power Query.

### Como a tabela dimensional foi criada

A `Dim_Tipo_Acidente` foi criada no Power Query a partir da própria tabela `Acidentes`, em três passos:

1. Remoção de todas as colunas, deixando só `tipo_acidente`.
2. Remoção das duplicatas, ficando uma linha por tipo de acidente.
3. Coluna personalizada `imagem`, que associa cada tipo a um link de figura do Wikimedia Commons (exemplo abaixo).

```m
if [tipo_acidente] = "Tombamento" then "https://commons.wikimedia.org/wiki/Special:FilePath/Vehicle_rollover.jpg"
else if [tipo_acidente] = "Colisão frontal" then "https://commons.wikimedia.org/wiki/Special:FilePath/Car-accident.jpg"
else if [tipo_acidente] = "Incêndio" then "https://commons.wikimedia.org/wiki/Special:FilePath/Car-truck_accident.jpg"
else null
```

Os 17 tipos usam 10 figuras diferentes, porque alguns tipos parecidos (como as colisões laterais e transversais) compartilham a mesma imagem.

### Dashboard "Acidentes de Trânsito no Brasil"

| Visual | Tipo | Campos |
|--------|------|--------|
| Acidentes por estado | Barras agrupadas | `uf` e contagem de `tipo_acidente` |
| Tipos de acidentes | Rosca | `tipo_acidente` e contagem de `tipo_acidente` |
| Acidentes por período | Colunas agrupadas | `fase_dia` e contagem de `tipo_acidente` |
| Causas de acidentes | Barras | `causa_acidente` e contagem de `tipo_acidente` |
| Tipos de acidente com figura | Tabela | `Dim_Tipo_Acidente[tipo_acidente]` e `Dim_Tipo_Acidente[imagem]` |

**Interação entre as tabelas:** os quatro gráficos usam a tabela `Acidentes` e a tabela com as figuras usa a `Dim_Tipo_Acidente`. Por causa do relacionamento, ao clicar em um tipo de acidente na rosca, os outros gráficos e a tabela de figuras se filtram juntos.

---

## 7. Regressão linear, uso de IA e visualizações

**Status:** Concluído

**Enunciado:** coletar os dados de expectativa de vida (Our World in Data) e montar um dashboard com 3 visualizações no Power BI; coletar os dados de notas de estudantes, fazer um gráfico de dispersão no Excel (x = horas de estudo, y = nota da prova) e usar regressão linear para responder se mais horas de estudo estão associadas a notas maiores; refazer o modelo no Google Colab, comparar os dois modelos e publicar tudo no GitHub.

**Arquivos (pasta `regressao-linear-tarefa`):**

| Arquivo | O que contém |
|---|---|
| `expectativa_de_vida.pbix` | Dashboard do Power BI |
| `dashboard_expectativa_vida.png` | Print do dashboard |
| `regressao_horas_nota.xlsx` | Dados, gráfico de dispersão, linha de tendência e fórmulas da regressão |
| `regressao_linear.ipynb` | Notebook do Google Colab com o modelo e as saídas |

### Parte 1: Dashboard no Power BI (expectativa de vida)

<img width="1300" height="779" alt="image" src="https://github.com/user-attachments/assets/6732379e-86e7-484d-a2f3-086ff6eb3f4b" />

**Fonte dos dados:** [Our World in Data, Life expectancy](https://ourworldindata.org/grapher/life-expectancy.csv). As colunas são `Entity`, `Code`, `Year` e `Life expectancy`.

**Dashboard "Expectativa de Vida no Mundo"**

| Visual | Tipo | Campos | Filtros |
|---|---|---|---|
| Expectativa de vida ao longo do tempo (Brasil, EUA, Japão e Mundo) | Gráfico de linhas | `Year` (eixo X), `Life expectancy` (eixo Y) e `Entity` (legenda) | Entity: Brazil, United States, Japan e World |
| Top 10 países com maior expectativa de vida (último ano) | Pizza | `Entity` e Máximo de `Life expectancy` | Year: último ano; Entity: Top 10 por `Life expectancy` |
| Expectativa de vida por país (último ano) | Mapa coroplético | `Code` (localização) e `Life expectancy` (cor em gradiente) | Year: último ano |

Também foram adicionadas duas segmentações de dados (`Year` e `Entity`) e uma caixa de texto com o título do dashboard.

**Observações:**

* O arquivo tem regiões e agregados além de países (como Europe e High-income countries). No mapa, eles são removidos com o filtro de `Code`, que fica em branco nesses casos (exceto World).
* Os Top 10 incluem microestados e territórios, como Mônaco, San Marino e Polinésia Francesa.
* No mapa, a cor é configurada em Formatar visual > Preencher cores, com gradiente por `Life expectancy`.
* Para os mapas funcionarem, é preciso ativar "Usar visuais de mapa e mapa de formas" em Arquivo > Opções e configurações > Opções > Global > Segurança.

### Parte 2: Excel (dispersão e regressão)

<img width="1568" height="743" alt="image" src="https://github.com/user-attachments/assets/a13bcac7-ad07-45a5-a2d1-7a6e5134ebea" />


**Fonte dos dados:** [student_exam_scores.csv](https://github.com/Sainathmudigonda/Student-Result-Analysis/blob/main/student_exam_scores.csv), com 200 alunos e as colunas `student_id`, `hours_studied`, `sleep_hours`, `attendance_percent`, `previous_scores` e `exam_score`.

* **X:** `hours_studied` (horas de estudo)
* **Y:** `exam_score` (nota da prova)
* Gráfico de dispersão com linha de tendência linear, exibindo a equação e o R².

**Fórmulas utilizadas**

| Uso | Fórmula (Excel em português) | Fórmula (inglês) |
|---|---|---|
| Inclinação | `=INCLINAÇÃO(F2:F201; B2:B201)` | `=SLOPE(F2:F201,B2:B201)` |
| Intercepto | `=INTERCEPÇÃO(F2:F201; B2:B201)` | `=INTERCEPT(F2:F201,B2:B201)` |
| R² | `=RQUAD(F2:F201; B2:B201)` | `=RSQ(F2:F201,B2:B201)` |

**Resultados do Excel**

| Medida | Valor |
|---|---|
| Inclinação | 1,634 |
| Intercepto | 23,618 |
| R² | 0,603 |

Equação da reta: **nota = 23,618 + 1,634 × horas de estudo**

### Parte 3: Google Colab

<img width="788" height="745" alt="image" src="https://github.com/user-attachments/assets/f68f7568-3834-4b37-a902-dbc418ad3f65" />


O notebook `regressao_linear.ipynb` carrega o mesmo CSV com `pandas`, ajusta o modelo com `LinearRegression` (scikit-learn) e plota os pontos com a reta de regressão (`matplotlib`).

```python
import pandas as pd
import matplotlib.pyplot as plt
from sklearn.linear_model import LinearRegression

url = "https://raw.githubusercontent.com/Sainathmudigonda/Student-Result-Analysis/main/student_exam_scores.csv"
df = pd.read_csv(url)

X = df[["hours_studied"]]
y = df["exam_score"]

modelo = LinearRegression().fit(X, y)
print("Inclinação:", modelo.coef_[0])
print("Intercepto:", modelo.intercept_)
print("R²:", modelo.score(X, y))
```

**Resultados do Colab**

| Medida | Valor |
|---|---|
| Inclinação | 1,6341 |
| Intercepto | 23,6184 |
| R² | 0,6033 |

### Perguntas e respostas

**Mais horas de estudo estão associadas a notas maiores?**

Sim. A inclinação é positiva (1,63), então mais horas de estudo estão associadas a notas maiores: cada hora a mais de estudo está associada a um aumento de cerca de 1,63 ponto na nota da prova. O R² de 0,603 indica que as horas de estudo explicam cerca de 60% da variação das notas; os outros 40% dependem de outros fatores, como frequência, horas de sono e notas anteriores, que também estão na base. A regressão mostra associação, não prova que estudar mais causa notas maiores.

**Os dois modelos de regressão linear são iguais?**

Sim. O Excel e o Colab deram a mesma inclinação (1,634), o mesmo intercepto (23,618) e o mesmo R² (0,603). Isso é esperado, porque os dois usam o método dos mínimos quadrados sobre os mesmos dados (as mesmas colunas e as mesmas 200 linhas). Qualquer diferença aparece só nas casas decimais finais, por arredondamento.

### Resumo das funções

* `SLOPE` (INCLINAÇÃO): calcula a inclinação da reta de regressão, ou seja, quanto Y varia a cada unidade de X.
* `INTERCEPT` (INTERCEPÇÃO): calcula o ponto em que a reta cruza o eixo Y.
* `RSQ` (RQUAD): calcula o R², a proporção da variação de Y explicada por X.
* `LinearRegression` (scikit-learn): ajusta uma reta de regressão linear pelo método dos mínimos quadrados.


---


## Repositório

https://github.com/hemillyfreitas/Informatica-Aplicada-a-Logistica
