"""
Script para gerar tabela de dimensao geografica do Brasil para SAP Analytics Cloud.
Fonte: API de Localidades do IBGE (servicodados.ibge.gov.br)

Niveis hierarquicos (do mais amplo ao mais granular):
  Regiao > UF > Mesorregiao > Microrregiao > Regiao Intermediaria >
  Regiao Imediata > Municipio > Distrito > Subdistrito

O Excel gerado pode ser importado no SAP Analytics Cloud como modelo/dimensao
para alimentar mapas geograficos (camadas Bolha, Coroplético, Mapa de calor).
"""

import requests
import pandas as pd
import time
import sys
import json
from pathlib import Path

BASE_URL = "https://servicodados.ibge.gov.br/api/v1/localidades"
OUTPUT_DIR = Path(__file__).parent
MAX_RETRIES = 3
TIMEOUT = 120


def fetch_json(url, params=None):
    """Faz GET na API do IBGE com retry."""
    for attempt in range(MAX_RETRIES):
        try:
            print(f"  Buscando: {url}")
            resp = requests.get(url, params=params, timeout=TIMEOUT)
            resp.raise_for_status()
            return resp.json()
        except requests.RequestException as e:
            print(f"  Tentativa {attempt + 1}/{MAX_RETRIES} falhou: {e}")
            if attempt < MAX_RETRIES - 1:
                time.sleep(2 ** attempt)
            else:
                raise


def fetch_subdistritos():
    """Busca todos os subdistritos (nivel mais granular) com hierarquia completa."""
    print("\n[1/5] Buscando subdistritos (nivel mais granular)...")
    data = fetch_json(f"{BASE_URL}/subdistritos", params={"view": "nivelado"})
    print(f"  -> {len(data)} subdistritos encontrados")
    return data


def fetch_distritos():
    """Busca todos os distritos com hierarquia completa."""
    print("\n[2/5] Buscando distritos...")
    data = fetch_json(f"{BASE_URL}/distritos", params={"view": "nivelado"})
    print(f"  -> {len(data)} distritos encontrados")
    return data


def fetch_municipios():
    """Busca todos os municipios."""
    print("\n[3/5] Buscando municipios...")
    data = fetch_json(f"{BASE_URL}/municipios", params={"view": "nivelado"})
    print(f"  -> {len(data)} municipios encontrados")
    return data


def fetch_municipio_coordenadas():
    """
    Busca coordenadas (centroide) de cada municipio via API de malhas do IBGE.
    Usa a API v3 de malhas para obter o centroide geometrico.
    Como alternativa, usa a API de agregados para coordenadas aproximadas.
    """
    print("\n[4/5] Buscando coordenadas dos municipios...")
    print("  (Isso pode levar alguns minutos...)")

    # Primeiro, busca a lista de municipios
    municipios = fetch_json(f"{BASE_URL}/municipios")

    coordenadas = {}
    total = len(municipios)
    batch_size = 50

    # Busca coordenadas via API de malhas (centroide do poligono)
    for i, mun in enumerate(municipios):
        mun_id = mun["id"]
        if i % 500 == 0:
            print(f"  Processando {i}/{total} municipios...")

        try:
            url = f"https://servicodados.ibge.gov.br/api/v3/malhas/municipios/{mun_id}"
            resp = requests.get(
                url,
                params={"formato": "application/vnd.geo+json"},
                timeout=30
            )
            if resp.status_code == 200:
                geojson = resp.json()
                if geojson.get("features"):
                    coords = geojson["features"][0]["geometry"]["coordinates"]
                    # Calcula centroide simples (media dos pontos do poligono)
                    lat, lon = _calcular_centroide(coords, geojson["features"][0]["geometry"]["type"])
                    coordenadas[mun_id] = {"latitude": lat, "longitude": lon}
        except Exception:
            pass  # Continua sem coordenada para este municipio

        # Rate limiting leve
        if i % batch_size == 0 and i > 0:
            time.sleep(0.5)

    print(f"  -> Coordenadas obtidas para {len(coordenadas)}/{total} municipios")
    return coordenadas


def _calcular_centroide(coordinates, geom_type):
    """Calcula centroide simples a partir de coordenadas GeoJSON."""
    points = []

    def _extract_points(coords, depth):
        if depth == 0:
            points.append(coords)
        else:
            for c in coords:
                _extract_points(c, depth - 1)

    if geom_type == "Polygon":
        _extract_points(coordinates, 2)
    elif geom_type == "MultiPolygon":
        _extract_points(coordinates, 3)
    else:
        _extract_points(coordinates, 2)

    if not points:
        return 0, 0

    avg_lon = sum(p[0] for p in points) / len(points)
    avg_lat = sum(p[1] for p in points) / len(points)
    return round(avg_lat, 6), round(avg_lon, 6)


def fetch_populacao_municipios():
    """
    Busca populacao estimada dos municipios via API de Agregados do IBGE.
    Tabela 4714 - Populacao estimada (variavel 93).
    Usa o periodo mais recente disponivel.
    """
    print("\n  Buscando populacao dos municipios (API Agregados - Tabela 4714)...")
    url = "https://servicodados.ibge.gov.br/api/v3/agregados/4714/periodos/-6/variaveis/93"
    params = {"localidades": "N6[all]"}
    data = fetch_json(url, params=params)

    populacao = {}
    if data and len(data) > 0:
        resultados = data[0].get("resultados", [])
        if resultados:
            series = resultados[0].get("series", [])
            for serie in series:
                mun_id = serie.get("localidade", {}).get("id", "")
                # Pega o valor do periodo mais recente
                serie_vals = serie.get("serie", {})
                if serie_vals:
                    ultimo_periodo = max(serie_vals.keys())
                    valor = serie_vals[ultimo_periodo]
                    if valor and valor != "-" and valor != "...":
                        try:
                            populacao[str(mun_id)] = int(valor)
                        except ValueError:
                            pass

    print(f"  -> Populacao obtida para {len(populacao)} municipios")
    return populacao


def _parse_agregado_series(data):
    """Extrai dicionario {municipio_id: valor} de resposta da API de Agregados."""
    resultado = {}
    if data and len(data) > 0:
        resultados = data[0].get("resultados", [])
        if resultados:
            series = resultados[0].get("series", [])
            for serie in series:
                mun_id = str(serie.get("localidade", {}).get("id", ""))
                serie_vals = serie.get("serie", {})
                if serie_vals:
                    ultimo_periodo = max(serie_vals.keys())
                    valor = serie_vals[ultimo_periodo]
                    if valor and valor not in ("-", "...", "X"):
                        try:
                            resultado[mun_id] = float(valor)
                        except ValueError:
                            pass
    return resultado


def fetch_pib_municipios():
    """
    Busca PIB e PIB per capita dos municipios via API de Agregados do IBGE.
    Tabela 5938 - Produto Interno Bruto dos Municipios.
    Variavel 37 = PIB a precos correntes (R$ x1000)
    Variavel 521 = PIB per capita (R$)
    Busca cada variavel separadamente para evitar erro 500.
    """
    pib = {}
    pib_per_capita = {}
    params = {"localidades": "N6[all]"}

    # PIB a precos correntes
    print("\n  Buscando PIB dos municipios (Tabela 5938, var 37)...")
    try:
        url_pib = "https://servicodados.ibge.gov.br/api/v3/agregados/5938/periodos/-6/variaveis/37"
        data = fetch_json(url_pib, params=params)
        pib = _parse_agregado_series(data)
        print(f"  -> PIB obtido para {len(pib)} municipios")
    except Exception as e:
        print(f"  -> AVISO: Falha ao buscar PIB: {e}")

    # PIB per capita
    print("  Buscando PIB per capita (Tabela 5938, var 521)...")
    try:
        url_pc = "https://servicodados.ibge.gov.br/api/v3/agregados/5938/periodos/-6/variaveis/521"
        data = fetch_json(url_pc, params=params)
        pib_per_capita = _parse_agregado_series(data)
        print(f"  -> PIB per capita obtido para {len(pib_per_capita)} municipios")
    except Exception as e:
        print(f"  -> AVISO: Falha ao buscar PIB per capita: {e}")

    return pib, pib_per_capita


def fetch_polo_regiao_imediata():
    """
    Busca o municipio-polo de cada regiao geografica imediata.
    O nome da regiao imediata corresponde ao(s) municipio(s)-polo.
    Retorna dicionario {regiao_imediata_id: nome_polo}.
    """
    print("\n  Buscando polos das regioes imediatas...")
    url = f"{BASE_URL}/regioes-imediatas"
    data = fetch_json(url)

    polo_por_regiao = {}
    if data:
        for regiao in data:
            regiao_id = str(regiao.get("id", ""))
            # O nome da regiao imediata e o proprio polo (ex: "Porto Velho", "Sao Paulo")
            polo_nome = regiao.get("nome", "")
            polo_por_regiao[regiao_id] = polo_nome

    print(f"  -> Polos identificados para {len(polo_por_regiao)} regioes imediatas")
    return polo_por_regiao


def fetch_polo_regiao_intermediaria():
    """
    Busca o municipio-polo de cada regiao geografica intermediaria.
    O nome da regiao intermediaria corresponde ao(s) municipio(s)-polo.
    Retorna dicionario {regiao_intermediaria_id: nome_polo}.
    """
    print("\n  Buscando polos das regioes intermediarias...")
    url = f"{BASE_URL}/regioes-intermediarias"
    data = fetch_json(url)

    polo_por_regiao = {}
    if data:
        for regiao in data:
            regiao_id = str(regiao.get("id", ""))
            polo_nome = regiao.get("nome", "")
            polo_por_regiao[regiao_id] = polo_nome

    print(f"  -> Polos identificados para {len(polo_por_regiao)} regioes intermediarias")
    return polo_por_regiao


def fetch_area_densidade():
    """
    Busca area territorial (km2) e densidade demografica (hab/km2) dos municipios.
    Tabela 4714 - variaveis 6318 (area) e 614 (densidade).
    """
    area = {}
    densidade = {}
    params = {"localidades": "N6[all]"}

    print("\n  Buscando area territorial (Tabela 4714, var 6318)...")
    try:
        url = "https://servicodados.ibge.gov.br/api/v3/agregados/4714/periodos/-6/variaveis/6318"
        data = fetch_json(url, params=params)
        area = _parse_agregado_series(data)
        print(f"  -> Area obtida para {len(area)} municipios")
    except Exception as e:
        print(f"  -> AVISO: Falha ao buscar area: {e}")

    print("  Buscando densidade demografica (Tabela 4714, var 614)...")
    try:
        url = "https://servicodados.ibge.gov.br/api/v3/agregados/4714/periodos/-6/variaveis/614"
        data = fetch_json(url, params=params)
        densidade = _parse_agregado_series(data)
        print(f"  -> Densidade obtida para {len(densidade)} municipios")
    except Exception as e:
        print(f"  -> AVISO: Falha ao buscar densidade: {e}")

    return area, densidade


def fetch_gentilico(municipio_ids):
    """
    Busca o gentilico de cada municipio via API de Pesquisas do IBGE.
    Pesquisa 10058 (Panorama municipal), indicador 60409 (Gentilico).
    Faz requisicoes em lote de 100 municipios por vez.
    """
    print("\n  Buscando gentilicos dos municipios (Pesquisa 10058, ind. 60409)...")
    gentilico = {}
    batch_size = 100
    ids_list = list(set(municipio_ids))
    total = len(ids_list)

    for i in range(0, total, batch_size):
        batch = ids_list[i:i + batch_size]
        ids_str = "|".join(batch)
        if i % 500 == 0:
            print(f"  Processando {i}/{total} municipios...")

        try:
            url = f"https://servicodados.ibge.gov.br/api/v1/pesquisas/10058/indicadores/60409/resultados/{ids_str}"
            resp = requests.get(url, timeout=60)
            if resp.status_code == 200:
                data = resp.json()
                if data and len(data) > 0:
                    for serie in data[0].get("res", []):
                        loc_id = serie.get("localidade", "")
                        res_vals = serie.get("res", {})
                        # Busca o valor mais recente nao-nulo
                        valor = None
                        for periodo in sorted(res_vals.keys(), reverse=True):
                            v = res_vals[periodo]
                            if v and v != "-":
                                valor = v
                                break
                        if valor:
                            # A API retorna localidade com 6 digitos, converter para 7
                            gentilico[loc_id] = valor
        except Exception:
            pass

        if i > 0 and i % batch_size == 0:
            time.sleep(0.3)

    print(f"  -> Gentilico obtido para {len(gentilico)} municipios")
    return gentilico


def calcular_digito_verificador_ibge(codigo_6):
    """
    Calcula o digito verificador do codigo IBGE de municipio (7o digito).
    Algoritmo: modulo 10 com pesos 1,2,1,2,1,2 aplicados aos 6 primeiros digitos.
    """
    pesos = [1, 2, 1, 2, 1, 2]
    soma = 0
    for i, digito in enumerate(str(codigo_6)[:6]):
        prod = int(digito) * pesos[i]
        # Se o produto tiver 2 digitos, soma os digitos entre si
        if prod >= 10:
            prod = (prod // 10) + (prod % 10)
        soma += prod
    resto = soma % 10
    dv = (10 - resto) % 10
    return dv


def build_hierarchy_dataframe(subdistritos, distritos, municipios_data):
    """
    Constroi DataFrame unificado com toda a hierarquia geografica.
    """
    print("\n[5/5] Construindo tabela hierarquica...")

    records = []

    # Processa subdistritos (nivel mais granular)
    for item in subdistritos:
        records.append({
            "LOCATION_ID": str(item.get("subdistrito-id", "")),
            "LOCATION_NAME": item.get("subdistrito-nome", ""),
            "LOCATION_TYPE": "SUBDISTRITO",
            "SUBDISTRITO_ID": str(item.get("subdistrito-id", "")),
            "SUBDISTRITO_NOME": item.get("subdistrito-nome", ""),
            "DISTRITO_ID": str(item.get("distrito-id", "")),
            "DISTRITO_NOME": item.get("distrito-nome", ""),
            "MUNICIPIO_ID": str(item.get("municipio-id", "")),
            "MUNICIPIO_NOME": item.get("municipio-nome", ""),
            "MICRORREGIAO_ID": str(item.get("microrregiao-id", "")),
            "MICRORREGIAO_NOME": item.get("microrregiao-nome", ""),
            "MESORREGIAO_ID": str(item.get("mesorregiao-id", "")),
            "MESORREGIAO_NOME": item.get("mesorregiao-nome", ""),
            "REGIAO_IMEDIATA_ID": str(item.get("regiao-imediata-id", "")),
            "REGIAO_IMEDIATA_NOME": item.get("regiao-imediata-nome", ""),
            "REGIAO_INTERMEDIARIA_ID": str(item.get("regiao-intermediaria-id", "")),
            "REGIAO_INTERMEDIARIA_NOME": item.get("regiao-intermediaria-nome", ""),
            "UF_ID": str(item.get("UF-id", "")),
            "UF_SIGLA": item.get("UF-sigla", ""),
            "UF_NOME": item.get("UF-nome", ""),
            "REGIAO_ID": str(item.get("regiao-id", "")),
            "REGIAO_SIGLA": item.get("regiao-sigla", ""),
            "REGIAO_NOME": item.get("regiao-nome", ""),
            "PAIS": "Brasil",
            "PAIS_ISO2": "BR",
            "PAIS_ISO3": "BRA",
        })

    # Processa distritos que NAO tem subdistritos
    subdist_distrito_ids = {str(s.get("distrito-id", "")) for s in subdistritos}
    for item in distritos:
        dist_id = str(item.get("distrito-id", ""))
        if dist_id not in subdist_distrito_ids:
            records.append({
                "LOCATION_ID": dist_id,
                "LOCATION_NAME": item.get("distrito-nome", ""),
                "LOCATION_TYPE": "DISTRITO",
                "SUBDISTRITO_ID": "",
                "SUBDISTRITO_NOME": "",
                "DISTRITO_ID": dist_id,
                "DISTRITO_NOME": item.get("distrito-nome", ""),
                "MUNICIPIO_ID": str(item.get("municipio-id", "")),
                "MUNICIPIO_NOME": item.get("municipio-nome", ""),
                "MICRORREGIAO_ID": str(item.get("microrregiao-id", "")),
                "MICRORREGIAO_NOME": item.get("microrregiao-nome", ""),
                "MESORREGIAO_ID": str(item.get("mesorregiao-id", "")),
                "MESORREGIAO_NOME": item.get("mesorregiao-nome", ""),
                "REGIAO_IMEDIATA_ID": str(item.get("regiao-imediata-id", "")),
                "REGIAO_IMEDIATA_NOME": item.get("regiao-imediata-nome", ""),
                "REGIAO_INTERMEDIARIA_ID": str(item.get("regiao-intermediaria-id", "")),
                "REGIAO_INTERMEDIARIA_NOME": item.get("regiao-intermediaria-nome", ""),
                "UF_ID": str(item.get("UF-id", "")),
                "UF_SIGLA": item.get("UF-sigla", ""),
                "UF_NOME": item.get("UF-nome", ""),
                "REGIAO_ID": str(item.get("regiao-id", "")),
                "REGIAO_SIGLA": item.get("regiao-sigla", ""),
                "REGIAO_NOME": item.get("regiao-nome", ""),
                "PAIS": "Brasil",
                "PAIS_ISO2": "BR",
                "PAIS_ISO3": "BRA",
            })

    df = pd.DataFrame(records)
    print(f"  -> {len(df)} registros no total")
    return df


def add_coordinates(df, coordenadas):
    """Adiciona latitude e longitude ao DataFrame baseado no municipio."""
    df["LATITUDE"] = None
    df["LONGITUDE"] = None

    for idx, row in df.iterrows():
        mun_id = row.get("MUNICIPIO_ID", "")
        if mun_id:
            try:
                mun_id_int = int(mun_id)
                if mun_id_int in coordenadas:
                    df.at[idx, "LATITUDE"] = coordenadas[mun_id_int]["latitude"]
                    df.at[idx, "LONGITUDE"] = coordenadas[mun_id_int]["longitude"]
            except (ValueError, KeyError):
                pass

    filled = df["LATITUDE"].notna().sum()
    print(f"  -> Coordenadas preenchidas em {filled}/{len(df)} registros")
    return df


def generate_sac_dimension_excel(df, filename="DIMENSAO_GEO_BRASIL_SAC.xlsx"):
    """
    Gera arquivo Excel formatado para importacao no SAP Analytics Cloud.

    Estrutura:
    - Aba 'Dimensao_Localidade': Tabela principal com hierarquia completa
    - Aba 'Hierarquia_Niveis': Definicao dos niveis hierarquicos
    - Aba 'Municipios_Coordenadas': Municipios com lat/long para camada Bolha
    - Aba 'UF_Resumo': Resumo por UF para camada Coroplética
    """
    filepath = OUTPUT_DIR / filename
    print(f"\nGerando Excel: {filepath}")

    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        # --- Aba 1: Dimensao completa ---
        df.to_excel(writer, sheet_name="Dimensao_Localidade", index=False)

        # --- Aba 2: Hierarquia de niveis ---
        hierarquia = pd.DataFrame({
            "NIVEL": [1, 2, 3, 4, 5, 6, 7, 8, 9],
            "NOME_NIVEL": [
                "Pais", "Regiao", "UF (Estado)",
                "Mesorregiao", "Microrregiao",
                "Regiao Intermediaria", "Regiao Imediata",
                "Municipio", "Distrito/Subdistrito"
            ],
            "COLUNA_ID": [
                "PAIS_ISO3", "REGIAO_ID", "UF_ID",
                "MESORREGIAO_ID", "MICRORREGIAO_ID",
                "REGIAO_INTERMEDIARIA_ID", "REGIAO_IMEDIATA_ID",
                "MUNICIPIO_ID", "LOCATION_ID"
            ],
            "COLUNA_NOME": [
                "PAIS", "REGIAO_NOME", "UF_NOME",
                "MESORREGIAO_NOME", "MICRORREGIAO_NOME",
                "REGIAO_INTERMEDIARIA_NOME", "REGIAO_IMEDIATA_NOME",
                "MUNICIPIO_NOME", "LOCATION_NAME"
            ],
            "DESCRICAO": [
                "Brasil",
                "5 grandes regioes (Norte, Nordeste, Centro-Oeste, Sudeste, Sul)",
                "27 Unidades Federativas (26 estados + DF)",
                "Mesorregioes geograficas",
                "Microrregioes geograficas",
                "Regioes geograficas intermediarias",
                "Regioes geograficas imediatas",
                "5.570 municipios brasileiros",
                "Distritos e Subdistritos (nivel mais granular)"
            ]
        })
        hierarquia.to_excel(writer, sheet_name="Hierarquia_Niveis", index=False)

        # --- Aba 3: Municipios com coordenadas (para camada Bolha) ---
        mun_cols = [
            "MUNICIPIO_ID", "MUNICIPIO_ID_7DIG", "MUNICIPIO_NOME", "GENTILICO",
            "UF_SIGLA", "UF_NOME", "REGIAO_NOME",
            "MESORREGIAO_NOME", "REGIAO_IMEDIATA_NOME",
            "POLO_REGIAO_IMEDIATA", "POLO_REGIAO_INTERMEDIARIA",
            "POPULACAO", "AREA_KM2", "DENSIDADE_DEMO",
            "PIB", "PIB_PER_CAPITA",
            "LATITUDE", "LONGITUDE"
        ]
        if "LATITUDE" in df.columns:
            df_mun = df[df["LOCATION_TYPE"].isin(["DISTRITO", "SUBDISTRITO"])].copy()
            df_mun = df_mun.drop_duplicates(subset=["MUNICIPIO_ID"])
            df_mun = df_mun[mun_cols].sort_values("MUNICIPIO_NOME")
            df_mun.to_excel(writer, sheet_name="Municipios_Coordenadas", index=False)

        # --- Aba 4: Resumo por UF (para camada Coroplética) ---
        df_uf = df.drop_duplicates(subset=["UF_ID"])[[
            "UF_ID", "UF_SIGLA", "UF_NOME", "REGIAO_ID", "REGIAO_NOME",
            "PAIS", "PAIS_ISO2", "PAIS_ISO3"
        ]].sort_values("UF_NOME")
        df_uf.to_excel(writer, sheet_name="UF_Resumo", index=False)

        # --- Aba 5: Instrucoes SAP AC ---
        instrucoes = pd.DataFrame({
            "PASSO": range(1, 11),
            "INSTRUCAO": [
                "No SAP Analytics Cloud, va em Menu > Criar > Modelo",
                "Selecione 'Importar um arquivo de seu computador'",
                "Importe a aba 'Dimensao_Localidade' ou 'Municipios_Coordenadas'",
                "Defina LOCATION_ID como Dimensao (tipo: Generico)",
                "Defina LOCATION_NAME como Descricao da dimensao",
                "Clique em Enriquecimento Geografico na barra de ferramentas",
                "Para coordenadas: selecione 'Por coordenadas' > mapeie LATITUDE e LONGITUDE",
                "Para areas: selecione 'Por nome de area' > mapeie UF_NOME como Regiao e PAIS_ISO2 como Pais",
                "Crie hierarquia: REGIAO > UF > MESORREGIAO > MICRORREGIAO > MUNICIPIO > DISTRITO",
                "Salve o modelo. A dimensao estara disponivel para mapas geograficos em historias."
            ]
        })
        instrucoes.to_excel(writer, sheet_name="Instrucoes_SAP_AC", index=False)

    print(f"  -> Arquivo gerado com sucesso: {filepath}")
    return filepath


def generate_sac_area_excel(df, filename="DIMENSAO_GEO_BRASIL_AREA_SAC.xlsx"):
    """
    Gera Excel simplificado para enriquecimento 'Por nome de area' no SAP AC.
    Usa Country + Region (UF) que o SAP AC reconhece nativamente.
    """
    filepath = OUTPUT_DIR / filename
    print(f"\nGerando Excel (Por Area): {filepath}")

    # Para enriquecimento por area, SAP AC precisa:
    # - Country (ISO2/ISO3 ou nome em ingles)
    # - Region (nome da regiao/estado)
    # - Sub-Region (sub-regiao)

    # Mapeamento de UF para nomes em ingles (SAP AC usa ingles internamente)
    uf_english = {
        "AC": "Acre", "AL": "Alagoas", "AP": "Amapa", "AM": "Amazonas",
        "BA": "Bahia", "CE": "Ceara", "DF": "Distrito Federal",
        "ES": "Espirito Santo", "GO": "Goias", "MA": "Maranhao",
        "MT": "Mato Grosso", "MS": "Mato Grosso do Sul",
        "MG": "Minas Gerais", "PA": "Para", "PB": "Paraiba",
        "PR": "Parana", "PE": "Pernambuco", "PI": "Piaui",
        "RJ": "Rio de Janeiro", "RN": "Rio Grande do Norte",
        "RS": "Rio Grande do Sul", "RO": "Rondonia", "RR": "Roraima",
        "SC": "Santa Catarina", "SP": "Sao Paulo", "SE": "Sergipe",
        "TO": "Tocantins"
    }

    df_area = df.drop_duplicates(subset=["MUNICIPIO_ID"]).copy()
    df_area["COUNTRY"] = "BR"
    df_area["REGION"] = df_area["UF_SIGLA"].map(uf_english).fillna(df_area["UF_NOME"])
    df_area["SUB_REGION"] = df_area["MUNICIPIO_NOME"]

    cols = [
        "LOCATION_ID", "MUNICIPIO_ID", "MUNICIPIO_ID_7DIG",
        "MUNICIPIO_NOME", "GENTILICO",
        "COUNTRY", "REGION", "SUB_REGION",
        "UF_SIGLA", "UF_NOME", "REGIAO_NOME",
        "MESORREGIAO_NOME", "MICRORREGIAO_NOME",
        "REGIAO_INTERMEDIARIA_NOME", "REGIAO_IMEDIATA_NOME",
        "POLO_REGIAO_IMEDIATA", "POLO_REGIAO_INTERMEDIARIA",
        "POPULACAO", "AREA_KM2", "DENSIDADE_DEMO",
        "PIB", "PIB_PER_CAPITA"
    ]
    df_area = df_area[[c for c in cols if c in df_area.columns]]

    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        df_area.to_excel(writer, sheet_name="Municipios_Area", index=False)

    print(f"  -> Arquivo gerado: {filepath}")
    return filepath


def main():
    print("=" * 70)
    print("  GERADOR DE DIMENSAO GEOGRAFICA BRASIL - SAP ANALYTICS CLOUD")
    print("  Fonte: API IBGE (servicodados.ibge.gov.br)")
    print("=" * 70)

    # Argumento para pular coordenadas (demorado)
    skip_coords = "--skip-coords" in sys.argv
    only_coords = "--only-coords" in sys.argv

    if only_coords:
        print("\n[MODO] Apenas busca de coordenadas")
        coordenadas = fetch_municipio_coordenadas()
        # Salva cache de coordenadas
        cache_path = OUTPUT_DIR / "coordenadas_municipios.json"
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump({str(k): v for k, v in coordenadas.items()}, f, ensure_ascii=False)
        print(f"  -> Cache salvo em: {cache_path}")
        return

    # 1. Busca dados do IBGE
    subdistritos = fetch_subdistritos()
    distritos = fetch_distritos()
    municipios = fetch_municipios()

    # 2. Constroi DataFrame hierarquico
    df = build_hierarchy_dataframe(subdistritos, distritos, municipios)

    # 2b. Busca dados complementares do IBGE
    print("\n--- Buscando dados complementares do IBGE ---")
    populacao = fetch_populacao_municipios()
    pib, pib_per_capita = fetch_pib_municipios()
    polo_imediata = fetch_polo_regiao_imediata()
    polo_intermediaria = fetch_polo_regiao_intermediaria()
    area, densidade = fetch_area_densidade()

    # Gentilico (em lotes)
    mun_ids_unicos = df["MUNICIPIO_ID"].dropna().unique().tolist()
    gentilico = fetch_gentilico(mun_ids_unicos)
    # Mapa de MUNICIPIO_ID (7 digitos) para localidade da API (6 digitos)
    mun_to_6dig = {mid: mid[:6] for mid in mun_ids_unicos if mid}
    gentilico_por_mun = {mid: gentilico.get(mid[:6], "") for mid in mun_ids_unicos if mid}

    # Adiciona colunas ao DataFrame
    df["MUNICIPIO_ID_7DIG"] = df["MUNICIPIO_ID"].apply(
        lambda x: str(x) + str(calcular_digito_verificador_ibge(x)) if x and len(str(x)) == 6 else (
            str(x) if x and len(str(x)) == 7 else ""
        )
    )
    df["POPULACAO"] = df["MUNICIPIO_ID"].map(populacao)
    df["PIB"] = df["MUNICIPIO_ID"].map(pib)
    if pib_per_capita:
        df["PIB_PER_CAPITA"] = df["MUNICIPIO_ID"].map(pib_per_capita)
    else:
        df["PIB_PER_CAPITA"] = (df["PIB"] * 1000 / df["POPULACAO"]).round(2)
    df["AREA_KM2"] = df["MUNICIPIO_ID"].map(area)
    df["DENSIDADE_DEMO"] = df["MUNICIPIO_ID"].map(densidade)
    df["POLO_REGIAO_IMEDIATA"] = df["REGIAO_IMEDIATA_ID"].map(polo_imediata)
    df["POLO_REGIAO_INTERMEDIARIA"] = df["REGIAO_INTERMEDIARIA_ID"].map(polo_intermediaria)
    df["GENTILICO"] = df["MUNICIPIO_ID"].map(gentilico_por_mun)

    print(f"\n  --- Preenchimento ---")
    print(f"  -> Populacao:              {df['POPULACAO'].notna().sum()}/{len(df)}")
    print(f"  -> PIB:                    {df['PIB'].notna().sum()}/{len(df)}")
    print(f"  -> PIB per capita:         {df['PIB_PER_CAPITA'].notna().sum()}/{len(df)}")
    print(f"  -> Area (km2):             {df['AREA_KM2'].notna().sum()}/{len(df)}")
    print(f"  -> Densidade demografica:  {df['DENSIDADE_DEMO'].notna().sum()}/{len(df)}")
    print(f"  -> Polo reg. imediata:     {df['POLO_REGIAO_IMEDIATA'].notna().sum()}/{len(df)}")
    print(f"  -> Polo reg. intermediaria:{df['POLO_REGIAO_INTERMEDIARIA'].notna().sum()}/{len(df)}")
    print(f"  -> Gentilico:              {(df['GENTILICO'].notna() & (df['GENTILICO'] != '')).sum()}/{len(df)}")
    print(f"  -> Codigo IBGE 7 digitos:  {(df['MUNICIPIO_ID_7DIG'] != '').sum()}/{len(df)}")

    # 3. Coordenadas (opcional - pode ser lento)
    if not skip_coords:
        # Tenta carregar cache primeiro
        cache_path = OUTPUT_DIR / "coordenadas_municipios.json"
        if cache_path.exists():
            print("\n  Carregando coordenadas do cache...")
            with open(cache_path, "r", encoding="utf-8") as f:
                coord_cache = json.load(f)
            coordenadas = {int(k): v for k, v in coord_cache.items()}
        else:
            print("\n  AVISO: Busca de coordenadas pode demorar (~30 min para 5570 municipios).")
            print("  Use --skip-coords para pular, ou --only-coords para buscar separadamente.")
            user_input = input("  Deseja buscar coordenadas agora? (s/N): ").strip().lower()
            if user_input == "s":
                coordenadas = fetch_municipio_coordenadas()
                with open(cache_path, "w", encoding="utf-8") as f:
                    json.dump({str(k): v for k, v in coordenadas.items()}, f, ensure_ascii=False)
            else:
                coordenadas = {}
                skip_coords = True

        if coordenadas:
            df = add_coordinates(df, coordenadas)
    else:
        print("\n  Coordenadas ignoradas (--skip-coords)")

    # 4. Gera arquivos Excel
    generate_sac_dimension_excel(df)
    generate_sac_area_excel(df)

    # 5. Resumo
    print("\n" + "=" * 70)
    print("  RESUMO")
    print("=" * 70)
    print(f"  Total de registros:     {len(df)}")
    print(f"  Subdistritos:           {len(df[df['LOCATION_TYPE'] == 'SUBDISTRITO'])}")
    print(f"  Distritos:              {len(df[df['LOCATION_TYPE'] == 'DISTRITO'])}")
    print(f"  Municipios unicos:      {df['MUNICIPIO_ID'].nunique()}")
    print(f"  UFs:                    {df['UF_SIGLA'].nunique()}")
    print(f"  Regioes:                {df['REGIAO_NOME'].nunique()}")
    if "LATITUDE" in df.columns:
        print(f"  Com coordenadas:        {df['LATITUDE'].notna().sum()}")
    if "POPULACAO" in df.columns:
        print(f"  Com populacao:          {df['POPULACAO'].notna().sum()}")
    if "AREA_KM2" in df.columns:
        print(f"  Com area (km2):         {df['AREA_KM2'].notna().sum()}")
    if "DENSIDADE_DEMO" in df.columns:
        print(f"  Com densidade demo.:    {df['DENSIDADE_DEMO'].notna().sum()}")
    if "PIB" in df.columns:
        print(f"  Com PIB:                {df['PIB'].notna().sum()}")
    if "PIB_PER_CAPITA" in df.columns:
        print(f"  Com PIB per capita:     {df['PIB_PER_CAPITA'].notna().sum()}")
    if "POLO_REGIAO_IMEDIATA" in df.columns:
        print(f"  Com polo reg. imediata: {df['POLO_REGIAO_IMEDIATA'].notna().sum()}")
    if "POLO_REGIAO_INTERMEDIARIA" in df.columns:
        print(f"  Com polo reg. interm.:  {df['POLO_REGIAO_INTERMEDIARIA'].notna().sum()}")
    if "GENTILICO" in df.columns:
        print(f"  Com gentilico:          {(df['GENTILICO'].notna() & (df['GENTILICO'] != '')).sum()}")
    print(f"\n  Arquivos gerados em: {OUTPUT_DIR}")
    print(f"  1. DIMENSAO_GEO_BRASIL_SAC.xlsx       (completo com hierarquia)")
    print(f"  2. DIMENSAO_GEO_BRASIL_AREA_SAC.xlsx  (simplificado por area)")
    print("\n  Proximos passos no SAP Analytics Cloud:")
    print("  -> Importe o Excel via Menu > Criar > Modelo")
    print("  -> Use 'Enriquecimento Geografico' para ativar o mapa")
    print("  -> Crie hierarquia baseada em niveis para drill-down")
    print("=" * 70)


if __name__ == "__main__":
    main()
