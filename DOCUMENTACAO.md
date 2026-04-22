# Dimensao Geografica Brasil - SAP Analytics Cloud

Documentacao completa do script `ibge_sac_geo_dimension.py` e dos arquivos Excel gerados para importacao no SAP Analytics Cloud.

---

## Sumario

1. [Visao Geral](#1-visao-geral)
2. [Pre-requisitos](#2-pre-requisitos)
3. [Como Executar](#3-como-executar)
4. [Fontes de Dados (APIs do IBGE)](#4-fontes-de-dados-apis-do-ibge)
5. [Arquivos Gerados](#5-arquivos-gerados)
6. [Dicionario de Colunas](#6-dicionario-de-colunas)
7. [Hierarquia Geografica](#7-hierarquia-geografica)
8. [Abas do Excel Principal (DIMENSAO_GEO_BRASIL_SAC.xlsx)](#8-abas-do-excel-principal)
9. [Excel Simplificado (DIMENSAO_GEO_BRASIL_AREA_SAC.xlsx)](#9-excel-simplificado)
10. [Importacao no SAP Analytics Cloud](#10-importacao-no-sap-analytics-cloud)
11. [Casos de Uso para Dashboards](#11-casos-de-uso-para-dashboards)
12. [Limitacoes e Observacoes](#12-limitacoes-e-observacoes)

---

## 1. Visao Geral

O script consulta multiplas APIs do IBGE para montar uma **tabela de dimensao geografica completa do Brasil**, desde o nivel Pais ate Subdistrito, enriquecida com dados socioeconomicos (populacao, PIB, area) e metadados (gentilico, polo regional, coordenadas).

O resultado sao dois arquivos Excel prontos para importacao no SAP Analytics Cloud como modelo de dados, permitindo a criacao de mapas geograficos (Bolha, Coropletico, Mapa de Calor) e dashboards com drill-down territorial.

### Numeros aproximados

| Metrica | Quantidade |
|---|---|
| Total de registros | ~11.320 |
| Subdistritos | ~646 |
| Distritos | ~10.674 |
| Municipios unicos | ~5.570 |
| UFs | 27 |
| Regioes | 5 |

---

## 2. Pre-requisitos

### Ambiente

- Python 3.8 ou superior
- Conexao com a internet (acesso a `servicodados.ibge.gov.br`)

### Bibliotecas Python

```bash
pip install requests pandas openpyxl
```

| Biblioteca | Versao minima | Uso |
|---|---|---|
| `requests` | 2.25+ | Chamadas HTTP para as APIs do IBGE |
| `pandas` | 1.3+ | Manipulacao de dados e construcao dos DataFrames |
| `openpyxl` | 3.0+ | Escrita dos arquivos Excel (.xlsx) |

---

## 3. Como Executar

### Execucao padrao (sem coordenadas)

```bash
python ibge_sac_geo_dimension.py --skip-coords
```

Tempo estimado: **2-5 minutos** (depende da velocidade da API do IBGE).

### Execucao completa (com coordenadas)

```bash
python ibge_sac_geo_dimension.py
```

Tempo estimado: **30-60 minutos** na primeira execucao (busca centroide de cada municipio individualmente). Nas execucoes seguintes, usa cache local (`coordenadas_municipios.json`).

### Apenas gerar cache de coordenadas

```bash
python ibge_sac_geo_dimension.py --only-coords
```

Gera o arquivo `coordenadas_municipios.json` sem gerar os Excels. Util para rodar a parte demorada separadamente.

### Argumentos de linha de comando

| Argumento | Descricao |
|---|---|
| `--skip-coords` | Pula a busca/carga de coordenadas (LATITUDE/LONGITUDE ficam vazios) |
| `--only-coords` | Apenas busca coordenadas e salva em cache JSON, sem gerar Excels |
| *(nenhum)* | Execucao completa: tenta carregar cache, se nao existir pergunta ao usuario |

---

## 4. Fontes de Dados (APIs do IBGE)

Todas as informacoes sao extraidas de APIs publicas do IBGE (`servicodados.ibge.gov.br`). Nenhum dado e hardcoded — tudo e buscado em tempo de execucao.

### 4.1. API de Localidades (v1)

**URL base:** `https://servicodados.ibge.gov.br/api/v1/localidades`

| Endpoint | Dados extraidos | Parametros |
|---|---|---|
| `/subdistritos?view=nivelado` | Subdistritos com hierarquia completa (regiao ate subdistrito) | `view=nivelado` retorna campos achatados |
| `/distritos?view=nivelado` | Distritos com hierarquia completa | Mesmo formato nivelado |
| `/municipios?view=nivelado` | Lista de todos os municipios | Usado para lista de IDs |
| `/regioes-imediatas` | Regioes geograficas imediatas (nome = polo) | Retorna ID e nome de cada regiao |
| `/regioes-intermediarias` | Regioes geograficas intermediarias (nome = polo) | Retorna ID e nome de cada regiao |

### 4.2. API de Agregados (v3)

**URL base:** `https://servicodados.ibge.gov.br/api/v3/agregados`

| Tabela | Variavel | ID var. | Dados extraidos | Unidade |
|---|---|---|---|---|
| 4714 | Populacao residente | 93 | Populacao estimada do municipio | habitantes |
| 4714 | Area da unidade territorial | 6318 | Area territorial do municipio | km2 |
| 4714 | Densidade demografica | 614 | Habitantes por km2 | hab/km2 |
| 5938 | PIB a precos correntes | 37 | Produto Interno Bruto municipal | R$ x 1.000 |
| 5938 | PIB per capita | 521 | PIB dividido pela populacao | R$ |

**Observacao:** A variavel 521 (PIB per capita direto) pode retornar erro 500 na API do IBGE. Nesse caso, o script calcula automaticamente: `PIB_PER_CAPITA = (PIB * 1000) / POPULACAO`.

Todos os dados usam o **periodo mais recente disponivel** na API (parametro `periodos/-6` busca os ultimos 6 periodos e o script seleciona o mais recente com valor valido).

### 4.3. API de Pesquisas (v1)

**URL base:** `https://servicodados.ibge.gov.br/api/v1/pesquisas`

| Pesquisa | Indicador | ID ind. | Dados extraidos |
|---|---|---|---|
| 10058 (Panorama Municipal) | Gentilico | 60409 | Denominacao dos habitantes (ex: "paulistano") |

A busca e feita em lotes de 100 municipios por requisicao, usando IDs separados por pipe (`|`). A API retorna o codigo do municipio com 6 digitos (sem digito verificador).

### 4.4. API de Malhas Geograficas (v3)

**URL base:** `https://servicodados.ibge.gov.br/api/v3/malhas/municipios`

| Endpoint | Dados extraidos | Formato |
|---|---|---|
| `/municipios/{id}?formato=application/vnd.geo+json` | Poligono do limite territorial | GeoJSON |

O script extrai as coordenadas do poligono e calcula o **centroide geometrico** (media simples de todos os pontos) para obter latitude e longitude aproximadas do municipio.

---

## 5. Arquivos Gerados

### 5.1. `DIMENSAO_GEO_BRASIL_SAC.xlsx`

Arquivo principal com 5 abas. Contem **todos os niveis da hierarquia** (subdistrito ate pais) e todos os dados enriquecidos.

**Uso:** Importacao completa no SAP Analytics Cloud para criar dimensao geografica com drill-down.

### 5.2. `DIMENSAO_GEO_BRASIL_AREA_SAC.xlsx`

Arquivo simplificado com 1 aba. Contem apenas **municipios unicos** (sem duplicidade de distritos/subdistritos) com colunas COUNTRY/REGION/SUB_REGION preparadas para o enriquecimento geografico "Por nome de area" do SAP AC.

**Uso:** Importacao rapida quando so precisa de mapa por municipio/UF sem detalhamento de distritos.

### 5.3. `coordenadas_municipios.json` (cache)

Cache local com as coordenadas de cada municipio. Formato:

```json
{
  "1100015": {"latitude": -12.345678, "longitude": -61.234567},
  "1100023": {"latitude": -9.876543, "longitude": -63.012345}
}
```

Evita rebuscar coordenadas nas proximas execucoes (economia de ~30 minutos).

---

## 6. Dicionario de Colunas

### 6.1. Colunas de Identificacao e Hierarquia

| Coluna | Tipo | Exemplo | Descricao |
|---|---|---|---|
| `LOCATION_ID` | string | `"355030805"` | Identificador unico do registro. Para subdistritos, e o ID do subdistrito; para distritos, e o ID do distrito. Chave primaria da tabela. |
| `LOCATION_NAME` | string | `"Se"` | Nome do subdistrito ou distrito correspondente ao LOCATION_ID. E a descricao legivel da localidade mais granular. |
| `LOCATION_TYPE` | string | `"SUBDISTRITO"` ou `"DISTRITO"` | Tipo do registro. Indica se a linha representa um subdistrito ou um distrito. Util para filtros e agregacoes. |
| `SUBDISTRITO_ID` | string | `"355030805065"` | Codigo IBGE do subdistrito (quando aplicavel). Vazio para registros do tipo DISTRITO. |
| `SUBDISTRITO_NOME` | string | `"Se"` | Nome do subdistrito. Vazio para registros do tipo DISTRITO. |
| `DISTRITO_ID` | string | `"355030805"` | Codigo IBGE do distrito ao qual o registro pertence. |
| `DISTRITO_NOME` | string | `"Sao Paulo"` | Nome do distrito. |
| `MUNICIPIO_ID` | string | `"3550308"` | Codigo IBGE do municipio (6 ou 7 digitos, conforme retornado pela API de Localidades). Chave para cruzamento com outras bases. |
| `MUNICIPIO_ID_7DIG` | string | `"35503081"` | Codigo IBGE do municipio com digito verificador (7 digitos). Calculado automaticamente pelo script. Usado em sistemas que exigem o codigo completo. |
| `MUNICIPIO_NOME` | string | `"Sao Paulo"` | Nome oficial do municipio conforme cadastro do IBGE. |
| `MICRORREGIAO_ID` | string | `"35061"` | Codigo IBGE da microrregiao geografica. Agrupamento de municipios com caracteristicas economicas e sociais similares. |
| `MICRORREGIAO_NOME` | string | `"Sao Paulo"` | Nome da microrregiao geografica. |
| `MESORREGIAO_ID` | string | `"3515"` | Codigo IBGE da mesorregiao geografica. Agrupamento de microrregioes com identidade regional definida. |
| `MESORREGIAO_NOME` | string | `"Metropolitana de Sao Paulo"` | Nome da mesorregiao geografica. |
| `REGIAO_IMEDIATA_ID` | string | `"350001"` | Codigo da regiao geografica imediata (divisao de 2017 do IBGE). Substitui conceitualmente a microrregiao para fins de planejamento. |
| `REGIAO_IMEDIATA_NOME` | string | `"Sao Paulo"` | Nome da regiao geografica imediata. |
| `REGIAO_INTERMEDIARIA_ID` | string | `"3501"` | Codigo da regiao geografica intermediaria (divisao de 2017 do IBGE). Substitui conceitualmente a mesorregiao para fins de planejamento. |
| `REGIAO_INTERMEDIARIA_NOME` | string | `"Sao Paulo"` | Nome da regiao geografica intermediaria. |
| `UF_ID` | string | `"35"` | Codigo IBGE da Unidade Federativa (estado). |
| `UF_SIGLA` | string | `"SP"` | Sigla da UF com 2 caracteres. |
| `UF_NOME` | string | `"Sao Paulo"` | Nome completo da Unidade Federativa. |
| `REGIAO_ID` | string | `"3"` | Codigo IBGE da grande regiao (1=Norte, 2=Nordeste, 3=Sudeste, 4=Sul, 5=Centro-Oeste). |
| `REGIAO_SIGLA` | string | `"SE"` | Sigla da grande regiao (N, NE, SE, S, CO). |
| `REGIAO_NOME` | string | `"Sudeste"` | Nome da grande regiao. |
| `PAIS` | string | `"Brasil"` | Nome do pais. Valor fixo. |
| `PAIS_ISO2` | string | `"BR"` | Codigo ISO 3166-1 alfa-2 do pais. Usado pelo SAP AC para enriquecimento por area. |
| `PAIS_ISO3` | string | `"BRA"` | Codigo ISO 3166-1 alfa-3 do pais. |

### 6.2. Colunas de Dados Socioeconomicos

| Coluna | Tipo | Exemplo | Unidade | Descricao |
|---|---|---|---|---|
| `POPULACAO` | inteiro | `12325232` | habitantes | Populacao residente estimada do municipio. Fonte: IBGE Tabela 4714, variavel 93. Periodo mais recente disponivel. |
| `PIB` | float | `748477953.0` | R$ x 1.000 | Produto Interno Bruto a precos correntes do municipio. **Importante:** O valor esta em milhares de reais. Para obter o PIB em reais, multiplique por 1.000. Fonte: IBGE Tabela 5938, variavel 37. |
| `PIB_PER_CAPITA` | float | `60720.41` | R$ | PIB per capita do municipio em reais. Quando disponivel diretamente na API (Tabela 5938, var 521), usa o valor oficial. Quando a API retorna erro, e calculado automaticamente: `(PIB * 1000) / POPULACAO`. |
| `AREA_KM2` | float | `1521.11` | km2 | Area territorial do municipio em quilometros quadrados. Fonte: IBGE Tabela 4714, variavel 6318. |
| `DENSIDADE_DEMO` | float | `8101.45` | hab/km2 | Densidade demografica: numero de habitantes por quilometro quadrado. Fonte: IBGE Tabela 4714, variavel 614. |

### 6.3. Colunas de Metadados Regionais

| Coluna | Tipo | Exemplo | Descricao |
|---|---|---|---|
| `POLO_REGIAO_IMEDIATA` | string | `"Sao Paulo"` | Nome do municipio-polo da regiao geografica imediata a qual o municipio pertence. O polo e a cidade de referencia (geralmente a maior/mais influente) que da nome a regiao imediata. Fonte: campo `nome` do endpoint `/regioes-imediatas`. |
| `POLO_REGIAO_INTERMEDIARIA` | string | `"Sao Paulo"` | Nome do municipio-polo da regiao geografica intermediaria. Representa a cidade de referencia de nivel hierarquico superior ao polo imediato. Fonte: campo `nome` do endpoint `/regioes-intermediarias`. |
| `GENTILICO` | string | `"paulistano"` | Denominacao dada aos habitantes do municipio (como sao chamados). Fonte: Pesquisa 10058 (Panorama Municipal), indicador 60409. Pode estar vazio para municipios muito novos. |

### 6.4. Colunas Geograficas (coordenadas)

| Coluna | Tipo | Exemplo | Descricao |
|---|---|---|---|
| `LATITUDE` | float | `-23.550520` | Latitude do centroide geometrico do municipio (graus decimais, negativo = hemisferio sul). Calculada como media dos pontos do poligono da malha territorial. Presente somente se executado sem `--skip-coords`. |
| `LONGITUDE` | float | `-46.633308` | Longitude do centroide geometrico do municipio (graus decimais, negativo = oeste de Greenwich). Mesma origem da latitude. |

### 6.5. Colunas Exclusivas do Excel Simplificado

Estas colunas aparecem apenas em `DIMENSAO_GEO_BRASIL_AREA_SAC.xlsx`:

| Coluna | Tipo | Exemplo | Descricao |
|---|---|---|---|
| `COUNTRY` | string | `"BR"` | Codigo ISO2 do pais. Usado pelo SAP AC no enriquecimento "Por nome de area". |
| `REGION` | string | `"Sao Paulo"` | Nome da UF sem acentos (mapeado para formato aceito pelo SAP AC internamente). |
| `SUB_REGION` | string | `"Sao Paulo"` | Nome do municipio. Usado como sub-regiao no enriquecimento geografico. |

---

## 7. Hierarquia Geografica

O Brasil possui duas divisoes regionais vigentes mantidas pelo IBGE. O script inclui ambas:

### Divisao Regional Classica

```
Pais (Brasil)
  └── Regiao (5: Norte, Nordeste, Sudeste, Sul, Centro-Oeste)
        └── UF - Estado (27: 26 estados + DF)
              └── Mesorregiao (~137)
                    └── Microrregiao (~558)
                          └── Municipio (~5.570)
                                └── Distrito (~10.751)
                                      └── Subdistrito (~646)
```

### Divisao em Regioes Geograficas (2017)

```
Pais (Brasil)
  └── Regiao (5)
        └── UF - Estado (27)
              └── Regiao Intermediaria (~133, com polo intermediario)
                    └── Regiao Imediata (~510, com polo imediato)
                          └── Municipio (~5.570)
```

### Diferenca entre as duas divisoes

| Divisao Classica | Divisao 2017 | Diferenca |
|---|---|---|
| Mesorregiao | Regiao Intermediaria | A intermediaria considera fluxos economicos atuais, nao apenas contiguidade fisica |
| Microrregiao | Regiao Imediata | A imediata reflete a area de influencia direta de um polo urbano |

Ambas estao presentes na tabela e podem ser usadas como niveis de drill-down no SAP AC.

---

## 8. Abas do Excel Principal

### `DIMENSAO_GEO_BRASIL_SAC.xlsx`

#### Aba 1: `Dimensao_Localidade`

Tabela principal com **todos os registros** (subdistritos + distritos) e **todas as colunas** descritas na secao 6. Cada linha representa a localidade mais granular disponivel:

- Se o distrito tem subdistritos, cada subdistrito e uma linha (LOCATION_TYPE = "SUBDISTRITO")
- Se o distrito nao tem subdistritos, o proprio distrito e a linha (LOCATION_TYPE = "DISTRITO")

Isso garante que nao ha duplicidade: cada localidade mais granular aparece exatamente uma vez.

**Total de colunas:** ~35 (hierarquia + socioeconomicos + metadados + coordenadas)

#### Aba 2: `Hierarquia_Niveis`

Tabela de referencia que documenta os 9 niveis hierarquicos:

| NIVEL | NOME_NIVEL | COLUNA_ID | COLUNA_NOME |
|---|---|---|---|
| 1 | Pais | PAIS_ISO3 | PAIS |
| 2 | Regiao | REGIAO_ID | REGIAO_NOME |
| 3 | UF (Estado) | UF_ID | UF_NOME |
| 4 | Mesorregiao | MESORREGIAO_ID | MESORREGIAO_NOME |
| 5 | Microrregiao | MICRORREGIAO_ID | MICRORREGIAO_NOME |
| 6 | Regiao Intermediaria | REGIAO_INTERMEDIARIA_ID | REGIAO_INTERMEDIARIA_NOME |
| 7 | Regiao Imediata | REGIAO_IMEDIATA_ID | REGIAO_IMEDIATA_NOME |
| 8 | Municipio | MUNICIPIO_ID | MUNICIPIO_NOME |
| 9 | Distrito/Subdistrito | LOCATION_ID | LOCATION_NAME |

Use esta aba para configurar a hierarquia de drill-down no SAP AC.

#### Aba 3: `Municipios_Coordenadas`

Tabela **deduplicada por municipio** (1 linha por municipio), contendo:

- Identificacao: MUNICIPIO_ID, MUNICIPIO_ID_7DIG, MUNICIPIO_NOME, GENTILICO
- Hierarquia resumida: UF_SIGLA, UF_NOME, REGIAO_NOME, MESORREGIAO_NOME, REGIAO_IMEDIATA_NOME
- Polos: POLO_REGIAO_IMEDIATA, POLO_REGIAO_INTERMEDIARIA
- Dados socioeconomicos: POPULACAO, AREA_KM2, DENSIDADE_DEMO, PIB, PIB_PER_CAPITA
- Coordenadas: LATITUDE, LONGITUDE

**Uso principal:** Camada **Bolha** no mapa do SAP AC (cada municipio = 1 ponto no mapa).

#### Aba 4: `UF_Resumo`

Tabela com **1 linha por UF** (27 registros), contendo:

- UF_ID, UF_SIGLA, UF_NOME
- REGIAO_ID, REGIAO_NOME
- PAIS, PAIS_ISO2, PAIS_ISO3

**Uso principal:** Camada **Coropletica** no mapa do SAP AC (colorir estados por indicador).

#### Aba 5: `Instrucoes_SAP_AC`

Passo a passo simplificado para importacao no SAP Analytics Cloud.

---

## 9. Excel Simplificado

### `DIMENSAO_GEO_BRASIL_AREA_SAC.xlsx`

#### Aba unica: `Municipios_Area`

Tabela com **1 linha por municipio** (~5.570 registros), com colunas organizadas para o enriquecimento geografico "Por nome de area" do SAP AC:

- `COUNTRY` = "BR" (ISO2, reconhecido pelo SAP AC)
- `REGION` = Nome da UF sem acentos (formato aceito internamente pelo SAP AC)
- `SUB_REGION` = Nome do municipio

Alem das colunas de enriquecimento, inclui todas as colunas de hierarquia, metadados e dados socioeconomicos.

**Quando usar este arquivo:** Quando voce nao precisa do detalhamento por distrito/subdistrito e quer uma importacao mais rapida e leve.

---

## 10. Importacao no SAP Analytics Cloud

### Metodo 1: Importacao por Coordenadas (Camada Bolha)

Ideal para mapas com pontos que representam municipios.

1. No SAP Analytics Cloud, va em **Menu > Criar > Modelo**
2. Selecione **"Importar um arquivo de seu computador"**
3. Importe a aba **`Municipios_Coordenadas`** do Excel principal
4. Defina `MUNICIPIO_ID` como **Dimensao** (tipo: Generico)
5. Defina `MUNICIPIO_NOME` como **Descricao** da dimensao
6. Defina `POPULACAO`, `PIB`, `PIB_PER_CAPITA`, `AREA_KM2`, `DENSIDADE_DEMO` como **Medidas**
7. Clique em **Enriquecimento Geografico** na barra de ferramentas
8. Selecione **"Por coordenadas"**
9. Mapeie `LATITUDE` e `LONGITUDE`
10. Salve o modelo

Na historia (dashboard), adicione um **Geo Map** e selecione a camada **Bolha**. O tamanho da bolha pode representar populacao, PIB, etc.

### Metodo 2: Importacao por Nome de Area (Camada Coropletica)

Ideal para mapas que colorem regioes (estados, municipios).

1. Importe a aba **`UF_Resumo`** ou o arquivo **`DIMENSAO_GEO_BRASIL_AREA_SAC.xlsx`**
2. Defina `UF_ID` (ou `MUNICIPIO_ID`) como **Dimensao**
3. Clique em **Enriquecimento Geografico**
4. Selecione **"Por nome de area"**
5. Mapeie:
   - `PAIS_ISO2` (ou `COUNTRY`) como **Pais**
   - `UF_NOME` (ou `REGION`) como **Regiao**
   - `MUNICIPIO_NOME` (ou `SUB_REGION`) como **Sub-regiao** (se aplicavel)
6. Salve o modelo

### Metodo 3: Importacao com Hierarquia Completa (Drill-down)

Para dashboards que permitem navegar de Regiao ate Distrito.

1. Importe a aba **`Dimensao_Localidade`** do Excel principal
2. Defina `LOCATION_ID` como **Dimensao**
3. Crie uma **Hierarquia** baseada em niveis:
   - Nivel 1: `REGIAO_NOME`
   - Nivel 2: `UF_NOME`
   - Nivel 3: `MESORREGIAO_NOME`
   - Nivel 4: `MICRORREGIAO_NOME`
   - Nivel 5: `MUNICIPIO_NOME`
   - Nivel 6: `LOCATION_NAME`
4. Configure o enriquecimento geografico por coordenadas ou por area
5. No Geo Map, ative o **drill-down** para permitir navegacao entre niveis

---

## 11. Casos de Uso para Dashboards

### Mapa de Distribuicao de Clientes

- **Aba:** Municipios_Coordenadas
- **Camada:** Bolha
- **Cruzamento:** Faca join entre sua tabela de clientes (com MUNICIPIO_ID ou codigo IBGE) e a dimensao geografica
- **Metricas na bolha:** numero de clientes, receita, ticket medio
- **Drill-down:** Regiao > UF > Municipio

### Mapa Coropletico de Desempenho por Estado

- **Aba:** UF_Resumo
- **Camada:** Coropletica
- **Cruzamento:** Join por UF_SIGLA ou UF_ID
- **Gradiente de cor:** receita, margem, meta atingida

### Analise de Potencial de Mercado

- **Aba:** Municipios_Coordenadas
- **Metricas disponiveis:** POPULACAO, PIB, PIB_PER_CAPITA, DENSIDADE_DEMO, AREA_KM2
- **Exemplo:** Filtrar municipios com PIB_PER_CAPITA > 40000 e POPULACAO > 100000 para identificar mercados de alto potencial
- **Agrupamento:** Use POLO_REGIAO_IMEDIATA para agrupar municipios por area de influencia

### Mapa de Calor Regional

- **Aba:** Dimensao_Localidade
- **Camada:** Mapa de Calor
- **Agrupamento por:** MESORREGIAO_NOME ou REGIAO_IMEDIATA_NOME
- **Intensidade:** Soma de vendas, numero de chamados, etc.

---

## 12. Limitacoes e Observacoes

### Dados

- **Periodo dos dados:** O script sempre busca o periodo mais recente disponivel na API do IBGE. A populacao e de estimativas anuais, o PIB e publicado com ~2 anos de defasagem. Os periodos podem diferir entre variaveis.
- **1 municipio sem dados:** Municipios recem-criados ou reconfigurados podem nao ter dados em todas as tabelas do IBGE. Nesses casos, as colunas socioeconomicas ficam vazias (NaN).
- **~5 municipios sem gentilico:** Municipios muito novos ou sem entrada no Panorama Municipal podem nao ter gentilico cadastrado.
- **PIB em milhares:** A coluna `PIB` esta em **R$ x 1.000**. Para exibir em reais no dashboard, multiplique por 1.000 na formula do modelo SAP AC.
- **PIB per capita calculado:** Quando a API do IBGE retorna erro 500 para a variavel 521, o PIB per capita e calculado como `(PIB * 1000) / POPULACAO`. O resultado pode diferir ligeiramente do valor oficial devido a arredondamentos.

### Coordenadas

- **Centroide aproximado:** As coordenadas sao calculadas como media simples dos pontos do poligono territorial (nao e centroide ponderado). Para municipios com formato irregular ou arquipelagos, o ponto pode cair fora do territorio real.
- **Cache local:** Apos a primeira busca, as coordenadas sao salvas em `coordenadas_municipios.json`. Delete este arquivo para forcar nova busca.

### Codigos IBGE

- **MUNICIPIO_ID (6 digitos):** Codigo retornado pela API de Localidades. E o codigo padrao para a maioria dos cruzamentos.
- **MUNICIPIO_ID_7DIG (7 digitos):** Inclui digito verificador calculado. Alguns sistemas legados ou bases de dados externas usam este formato. O calculo usa modulo 10 com pesos alternados (1,2,1,2,1,2).

### Performance

- **Gentilico:** A busca de gentilicos faz ~56 requisicoes HTTP (lotes de 100). Se a API estiver lenta, pode adicionar ~1-2 minutos a execucao.
- **Coordenadas:** A busca de coordenadas faz ~5.570 requisicoes individuais (1 por municipio). E a parte mais demorada do script (~30-60 min).
- **Rate limiting:** O script inclui pausas entre lotes para nao sobrecarregar a API do IBGE.

### SAP Analytics Cloud

- **Enriquecimento geografico:** O SAP AC reconhece nativamente paises (ISO2/ISO3) e estados brasileiros. Para municipios, o enriquecimento "Por coordenadas" e mais confiavel do que "Por nome de area".
- **Limite de linhas:** Modelos importados via arquivo tem limite de linhas dependendo da licenca SAP AC. A tabela completa (~11.320 linhas) cabe na maioria das licencas. Se houver restricao, use o Excel simplificado (~5.570 linhas).
- **Hierarquia:** O SAP AC permite no maximo 10 niveis de hierarquia. A tabela completa tem 9 niveis, dentro do limite.
