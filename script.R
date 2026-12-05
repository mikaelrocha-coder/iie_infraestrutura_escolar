# ==============================================================================
# SCRIPT COMPLETO INTEGRADO: MODELO IIE 8 DIMENSÕES (ALCANTARA 2025 ADAPTADO)
# 27 CRITÉRIOS, OBRAS PARALISADAS (TCU/SIMEC), CAPAG, INDICADOR 2, MAPAS E HEATMAP
# ==============================================================================

# ------------------------------------------------------------------------------
# GERENCIAMENTO E CARREGAMENTO AUTOMATIZADO DE PACOTES
# ------------------------------------------------------------------------------
pacotes <- c("tidyverse", "openxlsx", "geobr", "sf", "viridis", "sidrar", "scales", "readxl", "stringi", "ragg")
novos_pacotes <- pacotes[!(pacotes %in% installed.packages()[,"Package"])]
if(length(novos_pacotes)) install.packages(novos_pacotes)

library(tidyverse)
library(openxlsx)
library(geobr)
library(sf)
library(viridis)
library(sidrar)
library(scales)
library(readxl)
library(stringi)
library(ragg)

# ==============================================================================
# ETAPA 2: CARREGAMENTO, OBRAS PARALISADAS (TCU), CAPAG, CENSO E CÁLCULO DO IIE
# ==============================================================================

# A. Leitura e Preparação da Base do CAPAG e Indicador 2 (Poupança Corrente)
caminho_capag <- "capag-municipios-posicao-2026-jun.xlsx"
cat("[INFO] Lendo a base do CAPAG e Indicador 2...\n")

df_raw_capag <- read_excel(
  path = caminho_capag,
  sheet = "Prévia da CAPAG",
  skip = 2,
  col_types = "text"
)

df_capag <- df_raw_capag %>%
  select(
    CO_MUNICIPIO          = 1, # Coluna A: Código IBGE (7 dígitos)
    CAPAG                 = 4, # Coluna D: Nota Geral CAPAG
    INDICADOR_2_POUPANCA  = 7, # Coluna G: Valor contínuo do Indicador 2 (Desp. Correntes / RCA)
    NOTA_2_POUPANCA       = 8  # Coluna H: Nota do Indicador 2 (A, B, C, etc.)
  ) %>%
  mutate(
    CO_MUNICIPIO = as.numeric(gsub("\\D", "", CO_MUNICIPIO)),
    CAPAG = trimws(toupper(CAPAG)),
    NOTA_2_POUPANCA = trimws(toupper(NOTA_2_POUPANCA)),
    INDICADOR_2_POUPANCA = as.numeric(INDICADOR_2_POUPANCA),
    
    # Grupos da Nota Geral CAPAG
    GRUPO_CAPAG = case_when(
      CAPAG %in% c("A", "A+", "B", "B+") ~ "CAPAG A e B",
      CAPAG %in% c("C", "D")             ~ "CAPAG C e D",
      TRUE                               ~ "Outros / Sem Nota"
    ),
    
    # Grupos da Nota 2 (Poupança Corrente)
    GRUPO_NOTA_2 = case_when(
      NOTA_2_POUPANCA == "A" ~ "Nota 2: A (Alta Poupança)",
      NOTA_2_POUPANCA == "B" ~ "Nota 2: B (Média Poupança)",
      NOTA_2_POUPANCA == "C" ~ "Nota 2: C (Poupança Crítica)",
      TRUE                   ~ "Nota 2: Outros / Sem Nota"
    )
  ) %>%
  filter(!is.na(CO_MUNICIPIO))

# B. Leitura e Agregação de Obras Paralisadas (Aba: 'paralisada_simec_caixa')
caminho_obras <- "obras_paralisadas_tcu.xlsx"
cat("[INFO] Lendo e agregando base de Obras Paralisadas (TCU / SIMEC)...\n")

df_raw_obras <- read_excel(
  path = caminho_obras,
  sheet = "paralisada_simec_caixa",
  col_types = "text"
)

df_obras_municipal <- df_raw_obras %>%
  filter(!is.na(Local)) %>%
  # Separa o padrão "Nome do Município/UF"
  mutate(
    NO_MUNICIPIO_OBRA = trimws(gsub("/[A-Z]{2}$", "", Local)),
    SG_UF_OBRA        = trimws(gsub("^.*/", "", Local)),
    # Normalização de texto (sem acentos e em maiúsculas) para cruzamento seguro
    CHAVE_MUN_UF      = paste0(toupper(stri_trans_general(NO_MUNICIPIO_OBRA, "Latin-ASCII")), "_", SG_UF_OBRA),
    Valor_Investimento_Num = as.numeric(gsub(",", ".", `Valor Investimento`))
  ) %>%
  group_by(CHAVE_MUN_UF) %>%
  summarise(
    QT_OBRAS_PARALISADAS       = n(),
    VL_INVESTIMENTO_PARALISADO = sum(Valor_Investimento_Num, na.rm = TRUE),
    .groups = "drop"
  )

# C. FILTRAGENS SEQUENCIAIS DO CENSO ESCOLAR
caminho_censo <- "Tabela_Escola_2025_V2.csv"
cat("[INFO] Carregando e aplicando filtros sequenciais no Censo Escolar...\n")
df_censo_bruto <- read_delim(caminho_censo, delim = ";", locale = locale(encoding = "latin1"), show_col_types = FALSE)

# 1. Filtro Exclusivo da Rede Municipal
df_censo_municipal <- df_censo_bruto %>%
  filter(TP_DEPENDENCIA == 3)
cat(paste("[PASSO 1] Escolas da Rede Municipal (TP_DEPENDENCIA == 3):", nrow(df_censo_municipal), "\n"))

# 2. Exclusão das Escolas com Educação Indígena
df_censo_nao_indigena <- df_censo_municipal %>%
  filter(coalesce(as.numeric(IN_EDUCACAO_INDIGENA), 0) == 0)
cat(paste("[PASSO 2] Escolas Municipais Não Indígenas:", nrow(df_censo_nao_indigena), "\n"))

# 3. Carregamento da Tabela de Matrículas e Filtro do Ensino Fundamental
caminho_matriculas <- "Tabela_Matricula_2025_V2.csv"
df_matriculas <- read_delim(caminho_matriculas, delim = ";", locale = locale(encoding = "latin1"), show_col_types = FALSE) %>%
  group_by(CO_ENTIDADE) %>%
  summarise(
    QT_MAT_FUNDAMENTAL = sum(QT_MAT_FUND, na.rm = TRUE),
    IN_OFERECE_FUNDAMENTAL = if_else(sum(QT_MAT_FUND, na.rm = TRUE) > 0, 1, 0),
    .groups = "drop"
  )

# 4. Cruzamento com Matrículas, CAPAG e Obras Paralisadas
df_censo_filtrado <- df_censo_nao_indigena %>%
  left_join(df_matriculas, by = "CO_ENTIDADE") %>%
  filter(IN_OFERECE_FUNDAMENTAL == 1) %>%
  left_join(df_capag, by = "CO_MUNICIPIO") %>%
  mutate(
    CHAVE_MUN_UF = paste0(toupper(stri_trans_general(NO_MUNICIPIO, "Latin-ASCII")), "_", SG_UF)
  ) %>%
  left_join(df_obras_municipal, by = "CHAVE_MUN_UF") %>%
  mutate(
    QT_OBRAS_PARALISADAS       = replace_na(QT_OBRAS_PARALISADAS, 0),
    IN_TEM_OBRA_PARALISADA     = if_else(QT_OBRAS_PARALISADAS > 0, 1, 0),
    VL_INVESTIMENTO_PARALISADO = replace_na(VL_INVESTIMENTO_PARALISADO, 0),
    CAPAG                      = replace_na(CAPAG, "Sem Nota"),
    GRUPO_CAPAG                = replace_na(GRUPO_CAPAG, "Outros / Sem Nota"),
    NOTA_2_POUPANCA            = replace_na(NOTA_2_POUPANCA, "Sem Nota"),
    GRUPO_NOTA_2               = replace_na(GRUPO_NOTA_2, "Nota 2: Outros / Sem Nota")
  )
cat(paste("[PASSO 3] Escolas Municipais Não Indígenas com Ensino Fundamental:", nrow(df_censo_filtrado), "\n"))

# D. Lista das 21 Variáveis Binárias do Inep mantidas no Modelo
colunas_binarias_modelo <- c(
  "IN_BANHEIRO", "IN_BANHEIRO_FUNCIONARIOS", "IN_COZINHA", "IN_DESPENSA", "IN_REFEITORIO",
  "IN_ALMOXARIFADO", "IN_AREA_VERDE", "IN_PATIO_COBERTO", "IN_SALA_DIRETORIA", "IN_SALA_PROFESSOR", "IN_SECRETARIA",
  "IN_BIBLIOTECA", "IN_QUADRA_ESPORTES_COBERTA", "IN_SALA_ATENDIMENTO_ESPECIAL",
  "IN_BANHEIRO_PNE", "IN_COMPUTADOR", "IN_INTERNET_ADMINISTRATIVO", "IN_EQUIP_TV", 
  "IN_INTERNET_ALUNOS", "IN_INTERNET_APRENDIZAGEM", "IN_BANDA_LARGA"
)

df_iie_escolas <- df_censo_filtrado %>%
  mutate(across(all_of(colunas_binarias_modelo), ~ replace_na(as.numeric(.), 0))) %>%
  mutate(across(c(QT_SALAS_UTILIZADAS, QT_SALAS_UTILIZA_CLIMATIZADAS, QT_SALAS_UTILIZADAS_ACESSIVEIS,
                  QT_PROF_SERVICOS_GERAIS, QT_PROF_ALIMENTACAO, 
                  QT_PROF_SEGURANCA, IN_ACESSIBILIDADE_INEXISTENTE), ~ replace_na(as.numeric(.), 0))) %>%
  
  # Inversão lógica da Acessibilidade Geral
  mutate(IN_ACESSIBILIDADE = 1 - IN_ACESSIBILIDADE_INEXISTENTE) %>%
  
  # Normalização Linear Min-Max das 2 Taxas Físicas (Teto 1.00)
  mutate(
    TX_CLIMATIZACAO = if_else(QT_SALAS_UTILIZADAS > 0, QT_SALAS_UTILIZA_CLIMATIZADAS / QT_SALAS_UTILIZADAS, 0),
    TX_CLIMATIZACAO = pmin(TX_CLIMATIZACAO, 1.00),
    
    TX_SALAS_ACESS = if_else(QT_SALAS_UTILIZADAS > 0, QT_SALAS_UTILIZADAS_ACESSIVEIS / QT_SALAS_UTILIZADAS, 0),
    TX_SALAS_ACESS = pmin(TX_SALAS_ACESS, 1.00)
  ) %>%
  
  # Presença de Equipes de Apoio Operacional
  mutate(
    BIN_SERVICOS_GERAIS = if_else(QT_PROF_SERVICOS_GERAIS > 0, 1, 0),
    BIN_ALIMENTACAO     = if_else(QT_PROF_ALIMENTACAO > 0, 1, 0),
    BIN_SEGURANCA       = if_else(QT_PROF_SEGURANCA > 0, 1, 0)
  ) %>%
  
  # Consolidação Aditiva com DIVISOR 27
  rowwise() %>%
  mutate(
    SOMA_BINARIOS = sum(c_across(all_of(colunas_binarias_modelo))) + IN_ACESSIBILIDADE + 
      BIN_SERVICOS_GERAIS + BIN_ALIMENTACAO + BIN_SEGURANCA,
    SOMA_PERCENTUAIS = TX_CLIMATIZACAO + TX_SALAS_ACESS,
    IIE = ((SOMA_BINARIOS + SOMA_PERCENTUAIS) / 27) * 100
  ) %>%
  ungroup()

# ==============================================================================
# ETAPA 3: GERAÇÃO DA TABELA DE AUDITORIA COMPLETA
# ==============================================================================

df_tabela_reduzida <- df_iie_escolas %>%
  select(
    NU_ANO_CENSO, NO_REGIAO, CO_REGIAO, NO_UF, SG_UF, CO_UF, 
    NO_MUNICIPIO, CO_MUNICIPIO, CAPAG, GRUPO_CAPAG, INDICADOR_2_POUPANCA, NOTA_2_POUPANCA, GRUPO_NOTA_2,
    QT_OBRAS_PARALISADAS, IN_TEM_OBRA_PARALISADA, VL_INVESTIMENTO_PARALISADO,
    NO_REGIAO_GEOG_INTERM, CO_REGIAO_GEOG_INTERM, 
    NO_REGIAO_GEOG_IMED, CO_REGIAO_GEOG_IMED, NO_DISTRITO, CO_DISTRITO, 
    NO_SUBDISTRITO, CO_SUBDISTRITO, NO_ENTIDADE, CO_ENTIDADE, CO_REDE, 
    TP_DEPENDENCIA, TP_CATEGORIA_ESCOLA_PRIVADA, TP_LOCALIZACAO, 
    TP_LOCALIZACAO_DIFERENCIADA, TP_SITUACAO_FUNCIONAMENTO,
    QT_SALAS_UTILIZADAS, QT_SALAS_UTILIZA_CLIMATIZADAS, QT_SALAS_UTILIZADAS_ACESSIVEIS,
    QT_PROF_SERVICOS_GERAIS, QT_PROF_ALIMENTACAO, QT_PROF_SEGURANCA, QT_MAT_FUNDAMENTAL,
    IN_BANHEIRO, IN_BANHEIRO_FUNCIONARIOS, IN_COZINHA, IN_DESPENSA, IN_REFEITORIO,
    IN_ALMOXARIFADO, IN_AREA_VERDE, IN_PATIO_COBERTO, IN_SALA_DIRETORIA, IN_SALA_PROFESSOR, IN_SECRETARIA,
    IN_BIBLIOTECA, IN_QUADRA_ESPORTES_COBERTA, IN_SALA_ATENDIMENTO_ESPECIAL,
    IN_BANHEIRO_PNE, IN_COMPUTADOR, IN_INTERNET_ADMINISTRATIVO, IN_EQUIP_TV, 
    IN_INTERNET_ALUNOS, IN_INTERNET_APRENDIZAGEM, IN_BANDA_LARGA, IN_ACESSIBILIDADE_INEXISTENTE,
    IN_ACESSIBILIDADE, BIN_SERVICOS_GERAIS, BIN_ALIMENTACAO, BIN_SEGURANCA,
    TX_CLIMATIZACAO, TX_SALAS_ACESS,
    SOMA_BINARIOS, SOMA_PERCENTUAIS, IIE
  )

write_delim(df_tabela_reduzida, "microdados_escolas_iie_calculado.csv", delim = ";")
cat("[OK] Etapa 3 Finalizada: Tabela detalhada de auditoria salva em 'microdados_escolas_iie_calculado.csv'.\n")

# ==============================================================================
# ETAPA 4: FILTRO DA BASE DE ESCOLAS (< 50K HAB.) E AGREGAÇÃO MUNICIPAL
# ==============================================================================

# A. Leitura da População IBGE 2025
caminho_populacao <- "POP2025_20260113.xls"

if (file.exists(caminho_populacao)) {
  cat("[INFO] Lendo o arquivo 'POP2025_20260113.xls'...\n")
  abas_disponiveis <- excel_sheets(caminho_populacao)
  nome_aba <- if ("Municípios" %in% abas_disponiveis) "Municípios" else abas_disponiveis[1]
  
  df_raw_pop <- read_excel(path = caminho_populacao, sheet = nome_aba, col_types = "text", skip = 1)
  
  df_populacao <- df_raw_pop %>%
    select(COD_UF = 2, COD_MUN = 3, POP_BRUTA = 5) %>%
    filter(!is.na(COD_UF), !is.na(COD_MUN)) %>%
    mutate(
      COD_UF_PAD  = stringr::str_pad(gsub("\\D", "", COD_UF), 2, pad = "0"),
      COD_MUN_PAD = stringr::str_pad(gsub("\\D", "", COD_MUN), 5, pad = "0"),
      CO_MUNICIPIO = as.numeric(paste0(COD_UF_PAD, COD_MUN_PAD)),
      QT_POPULACAO_2025 = as.numeric(gsub("\\D", "", POP_BRUTA))
    ) %>%
    select(CO_MUNICIPIO, QT_POPULACAO_2025) %>%
    filter(!is.na(CO_MUNICIPIO), !is.na(QT_POPULACAO_2025))
  
  cat(paste("[OK]", nrow(df_populacao), "municípios carregados da planilha de população!\n"))
  
} else {
  cat("Arquivo local não encontrado. Baixando via API do IBGE (SIDRA)...\n")
  df_populacao <- get_sidra(x = 6579, variable = 9322, period = "last") %>%
    select(CO_MUNICIPIO = `Município (Código)`, QT_POPULACAO_2025 = Valor) %>%
    mutate(CO_MUNICIPIO = as.numeric(CO_MUNICIPIO), QT_POPULACAO_2025 = as.numeric(QT_POPULACAO_2025))
}

# B. CRIAÇÃO DA TABELA REDUZIDA DE ESCOLAS FILTRADA (< 50K HAB.)
df_tabela_reduzida_50k <- df_tabela_reduzida %>%
  filter(QT_SALAS_UTILIZADAS > 0) %>%
  left_join(df_populacao, by = "CO_MUNICIPIO") %>%
  filter(QT_POPULACAO_2025 < 50000)

write_delim(df_tabela_reduzida_50k, "microdados_escolas_iie_50k.csv", delim = ";")
cat("[OK] Tabela reduzida de escolas (< 50k hab) salva em 'microdados_escolas_iie_50k.csv'!\n")

# C. AGREGAÇÃO MUNICIPAL (COM OBRAS PARALISADAS, CAPAG E INDICADOR 2)
df_municipios_ponderado <- df_tabela_reduzida_50k %>%
  group_by(
    NO_REGIAO, CO_REGIAO, NO_UF, SG_UF, NO_MUNICIPIO, CO_MUNICIPIO, 
    CAPAG, GRUPO_CAPAG, INDICADOR_2_POUPANCA, NOTA_2_POUPANCA, GRUPO_NOTA_2,
    QT_OBRAS_PARALISADAS, IN_TEM_OBRA_PARALISADA, VL_INVESTIMENTO_PARALISADO, QT_POPULACAO_2025
  ) %>%
  summarise(
    MUNICIPIO_UF  = unique(paste0(NO_MUNICIPIO, " - ", SG_UF)),
    TOTAL_ESCOLAS = n(),
    IIE_MEDIO_SIMPLES = mean(IIE, na.rm = TRUE),
    
    # 1. VALORES ABSOLUTOS
    across(
      c(
        QT_SALAS_UTILIZADAS, QT_SALAS_UTILIZA_CLIMATIZADAS, QT_SALAS_UTILIZADAS_ACESSIVEIS, 
        QT_PROF_SERVICOS_GERAIS, QT_PROF_ALIMENTACAO, 
        QT_PROF_SEGURANCA, QT_MAT_FUNDAMENTAL
      ),
      ~ sum(.x, na.rm = TRUE),
      .names = "SOMA_{.col}"
    ),
    
    # 2. FREQUÊNCIA RELATIVA (% DE ESCOLAS NO MUNICÍPIO COM O RECURSO)
    across(
      c(
        IN_BANHEIRO, IN_BANHEIRO_FUNCIONARIOS, IN_COZINHA, IN_DESPENSA, IN_REFEITORIO,
        IN_ALMOXARIFADO, IN_AREA_VERDE, IN_PATIO_COBERTO, IN_SALA_DIRETORIA, IN_SALA_PROFESSOR, IN_SECRETARIA,
        IN_BIBLIOTECA, IN_QUADRA_ESPORTES_COBERTA, IN_SALA_ATENDIMENTO_ESPECIAL,
        IN_BANHEIRO_PNE, IN_COMPUTADOR, IN_INTERNET_ADMINISTRATIVO, IN_EQUIP_TV, 
        IN_INTERNET_ALUNOS, IN_INTERNET_APRENDIZAGEM, IN_BANDA_LARGA,
        IN_ACESSIBILIDADE, BIN_SERVICOS_GERAIS, BIN_ALIMENTACAO, BIN_SEGURANCA
      ),
      ~ (sum(.x, na.rm = TRUE) / n()) * 100,
      .names = "PCT_ESCOLAS_{.col}"
    ),
    
    # 3. MÉDIAS DAS TAXAS FÍSICAS CONTINUAS
    across(
      c(TX_CLIMATIZACAO, TX_SALAS_ACESS),
      ~ mean(.x, na.rm = TRUE) * 100,
      .names = "MEDIA_PCT_{.col}"
    ),
    
    MEDIA_SOMA_BINARIOS    = mean(SOMA_BINARIOS, na.rm = TRUE),
    MEDIA_SOMA_PERCENTUAIS = mean(SOMA_PERCENTUAIS, na.rm = TRUE),
    
    .groups = "drop"
  ) %>%
  arrange(desc(IIE_MEDIO_SIMPLES))

write_delim(df_municipios_ponderado, "microdados_municipios_iie_ponderado.csv", delim = ";")
cat("[OK] Etapa 4 Finalizada: Tabela municipal consolidada salva em 'microdados_municipios_iie_ponderado.csv'.\n")

# ==============================================================================
# ETAPA 5: BASE SIMPLIFICADA PARA OS MAPAS DE CALOR
# ==============================================================================

base_mapa_final <- df_municipios_ponderado %>%
  select(
    CO_MUNICIPIO, NO_MUNICIPIO, SG_UF, CAPAG, GRUPO_CAPAG, 
    INDICADOR_2_POUPANCA, NOTA_2_POUPANCA, GRUPO_NOTA_2,
    QT_OBRAS_PARALISADAS, IN_TEM_OBRA_PARALISADA, VL_INVESTIMENTO_PARALISADO,
    IIE_MEDIO = IIE_MEDIO_SIMPLES, TOTAL_ESCOLAS, QT_POPULACAO_2025
  ) %>%
  arrange(IIE_MEDIO)

write_delim(base_mapa_final, "dados_finais_mapa_calor_iie.csv", delim = ";")
cat("[OK] Etapa 5 Finalizada: Base municipal para mapas salva!\n")


# ==============================================================================
# ETAPA 6: PLOTAGEM DOS MAPAS DE CALOR GEOESPACIAIS (PADRÃO APA / ANPAD)
# ==============================================================================

if (file.exists("malhas_ibge_2022.rds")) {
  cat("[INFO] Carregando malhas geográficas do cache local ('malhas_ibge_2022.rds')...\n")
  malhas_cache     <- readRDS("malhas_ibge_2022.rds")
  malha_municipios <- malhas_cache$municipios
  malha_estados    <- malhas_cache$estados
} else {
  cat("Baixando malhas geográficas de municípios e estados via geobr...\n")
  malha_municipios <- read_municipality(year = 2022, showProgress = FALSE)
  malha_estados    <- read_state(year = 2022, showProgress = FALSE)
  saveRDS(list(municipios = malha_municipios, estados = malha_estados), "malhas_ibge_2022.rds")
}

mapa_geo <- malha_municipios %>%
  left_join(base_mapa_final, by = c("code_muni" = "CO_MUNICIPIO"))

# Tema cartográfico padronizado APA/ANPAD (Times New Roman via ragg)
tema_mapa_apa <- theme_void(base_family = "Times New Roman", base_size = 10) +
  theme(
    text              = element_text(family = "Times New Roman", color = "#111111"),
    panel.background  = element_rect(fill = "white", color = NA),
    plot.background   = element_rect(fill = "white", color = NA),
    legend.title      = element_text(family = "Times New Roman", face = "bold", size = 9.5, color = "#111111", lineheight = 1.15),
    legend.text       = element_text(family = "Times New Roman", size = 9, color = "#111111"),
    strip.text        = element_text(family = "Times New Roman", face = "bold", size = 10.5, color = "#111111", margin = margin(b = 6)),
    plot.margin       = margin(5, 5, 5, 5)
  )

# ------------------------------------------------------------------------------
# 6.1. MAPA GERAL NACIONAL (FIGURA 2 NO ARTIGO)
# ------------------------------------------------------------------------------

mapa_iie <- ggplot() +
  geom_sf(data = mapa_geo, aes(fill = IIE_MEDIO), color = NA, size = 0) +
  geom_sf(data = malha_estados, fill = NA, color = "#444444", linewidth = 0.24) +
  coord_sf(xlim = c(-74.2, -30.5), ylim = c(-33.9, 5.4), expand = FALSE) +
  scale_fill_gradientn(
    colors = c("#b2182b", "#d73027", "#f46d43", "#fdae61", "#fee08b", "#d9ef8b", "#a6d96a", "#66bd63", "#1a9850"),
    limits = c(0, 100),
    breaks = seq(0, 100, 20),
    na.value = "#e2e8f0",
    name = "IIE Médio (0–100)\n(Cinza: ≥ 50 mil habitantes)"
  ) +
  tema_mapa_apa +
  theme(
    legend.position      = c(0.99, 0.04),
    legend.justification = c(1, 0),
    legend.key.height    = unit(0.95, "cm"),
    legend.key.width     = unit(0.38, "cm")
  )

print(mapa_iie)
ggsave("mapa_de_calor_iie_municipios.png", plot = mapa_iie, width = 9.0, height = 8.2, dpi = 600, bg = "white", device = ragg::agg_png)
cat("[OK] 6.1 Mapa geral salvo em 'mapa_de_calor_iie_municipios.png' (600 DPI | Times New Roman)!\n")

# ------------------------------------------------------------------------------
# 6.1.1. MAPA NACIONAL COM ALFINETES DAS OBRAS PARALISADAS (FIGURA 4 NO ARTIGO)
# ------------------------------------------------------------------------------

pontos_obras_paralisadas <- mapa_geo %>%
  filter(QT_OBRAS_PARALISADAS > 0) %>%
  st_centroid()

mapa_obras_paralisadas <- ggplot() +
  geom_sf(data = mapa_geo, aes(fill = IIE_MEDIO), color = NA, size = 0) +
  geom_sf(data = malha_estados, fill = NA, color = "#444444", linewidth = 0.24) +
  geom_sf(
    data = pontos_obras_paralisadas, 
    aes(size = QT_OBRAS_PARALISADAS),
    shape = 21,
    fill  = "#2563eb",
    color = "white",
    stroke = 0.30,
    alpha = 0.60
  ) +
  coord_sf(xlim = c(-74.2, -26.5), ylim = c(-33.9, 5.4), expand = FALSE) +
  scale_fill_gradientn(
    colors = c("#b2182b", "#d73027", "#f46d43", "#fdae61", "#fee08b", "#d9ef8b", "#a6d96a", "#66bd63", "#1a9850"),
    limits = c(0, 100),
    breaks = seq(0, 100, 20),
    na.value = "#e2e8f0",
    name = "IIE Médio (0–100)"
  ) +
  scale_size_continuous(
    range = c(1.3, 4.2),
    breaks = c(1, 3, 5, 10),
    name = "Nº Obras Paralisadas"
  ) +
  guides(
    fill = guide_colorbar(order = 1),
    size = guide_legend(order = 2, override.aes = list(fill = "#2563eb", color = "white", alpha = 0.85))
  ) +
  tema_mapa_apa +
  theme(
    legend.position      = c(0.99, 0.04),
    legend.justification = c(1, 0),
    legend.box           = "horizontal",
    legend.spacing.x     = unit(0.30, "cm"),
    legend.key.height    = unit(0.90, "cm"),
    legend.key.width     = unit(0.35, "cm")
  )

print(mapa_obras_paralisadas)
ggsave("mapa_nacional_iie_obras_paralisadas.png", plot = mapa_obras_paralisadas, width = 9.7, height = 8.2, dpi = 600, bg = "white", device = ragg::agg_png)
cat("[OK] 6.1.1 Mapa de Obras Paralisadas salvo em 'mapa_nacional_iie_obras_paralisadas.png' (600 DPI | Times New Roman)!\n")

# ------------------------------------------------------------------------------
# 6.2. MAPA COMPARATIVO POR GRUPOS DA CAPAG (FIGURA 5 NO ARTIGO)
# ------------------------------------------------------------------------------

mapa_geo_capag_valido <- mapa_geo %>%
  filter(!is.na(GRUPO_CAPAG) & GRUPO_CAPAG != "NA")

mapa_comparativo_capag <- ggplot() +
  geom_sf(data = malha_municipios, fill = "#eeeeee", color = NA) +
  geom_sf(data = mapa_geo_capag_valido, aes(fill = IIE_MEDIO), color = NA, size = 0) +
  geom_sf(data = malha_estados, fill = NA, color = "#555555", linewidth = 0.20) +
  coord_sf(xlim = c(-74.2, -34.5), ylim = c(-33.9, 5.4), expand = FALSE) +
  scale_fill_gradientn(
    colors = c("#b2182b", "#d73027", "#f46d43", "#fdae61", "#fee08b", "#d9ef8b", "#a6d96a", "#66bd63", "#1a9850"),
    limits = c(0, 100),
    breaks = seq(0, 100, 20),
    name = "IIE Médio (0–100)"
  ) +
  facet_wrap(~ GRUPO_CAPAG, ncol = 3) +
  tema_mapa_apa +
  theme(
    panel.spacing.x  = unit(0.6, "lines"),
    legend.position  = "bottom",
    legend.key.width = unit(1.8, "cm"),
    legend.key.height= unit(0.32, "cm")
  )

print(mapa_comparativo_capag)
ggsave("mapa_comparativo_capag_grupos.png", plot = mapa_comparativo_capag, width = 15, height = 6.2, dpi = 600, bg = "white", device = ragg::agg_png)
cat("[OK] 6.2 Mapa comparativo CAPAG salvo em 'mapa_comparativo_capag_grupos.png' (600 DPI | Times New Roman)!\n")


# ==============================================================================
# ETAPA 7: MATRIZES HEATMAP DE COBERTURA DE INFRAESTRUTURA POR UF E MACRORREGIÃO
# ==============================================================================

cat("\n==============================================================================\n")
cat("[INFO] Iniciando Etapa 7: Gerando Heatmaps com Rótulos Oficiais do Inep...\n")
cat("==============================================================================\n")

de_para_labels_inep <- c(
  "IN_BANHEIRO"                  = "Banheiro",
  "IN_BANHEIRO_FUNCIONARIOS"     = "Banheiro exclusivo para Funcionários",
  "IN_COZINHA"                   = "Cozinha",
  "IN_DESPENSA"                  = "Despensa de Alimentos",
  "IN_REFEITORIO"                = "Refeitório",
  "IN_ALMOXARIFADO"              = "Almoxarifado",
  "IN_AREA_VERDE"                = "Área Verde / Arborizada",
  "IN_PATIO_COBERTO"             = "Pátio Coberto",
  "IN_SALA_DIRETORIA"            = "Sala de Diretoria",
  "IN_SALA_PROFESSOR"            = "Sala de Professores",
  "IN_SECRETARIA"                = "Secretaria Escolar",
  "IN_BIBLIOTECA"                = "Biblioteca / Sala de Leitura",
  "IN_QUADRA_ESPORTES_COBERTA"   = "Quadra Esportiva Coberta",
  "IN_SALA_ATENDIMENTO_ESPECIAL" = "Sala de Recursos Multifuncionais (AEE)",
  "IN_BANHEIRO_PNE"              = "Banheiro Acessível (PCD/PNE)",
  "IN_ACESSIBILIDADE"            = "Acessibilidade nas Vias Internas",
  "TX_SALAS_ACESS"               = "Taxa de Salas de Aula Acessíveis",
  "IN_COMPUTADOR"                = "Computador Administrativo",
  "IN_INTERNET_ADMINISTRATIVO"   = "Internet Administrativa",
  "IN_EQUIP_TV"                  = "Aparelho de Televisão",
  "TX_CLIMATIZACAO"              = "Taxa de Salas Climatizadas",
  "IN_INTERNET_ALUNOS"           = "Internet para Uso dos Alunos",
  "IN_INTERNET_APRENDIZAGEM"     = "Internet para Ensino e Aprendizagem",
  "IN_BANDA_LARGA"               = "Conexão de Internet Banda Larga",
  "BIN_SERVICOS_GERAIS"          = "Equipe de Serviços Gerais / Zeladoria",
  "BIN_ALIMENTACAO"              = "Equipe de Preparação e Segurança Alimentar",
  "BIN_SEGURANCA"                = "Equipe de Segurança Patrimonial / Portaria"
)

de_para_regioes <- tibble::tribble(
  ~SG_UF, ~REGIAO,
  "AC", "Norte", "AP", "Norte", "AM", "Norte", "PA", "Norte", "RO", "Norte", "RR", "Norte", "TO", "Norte",
  "AL", "Nordeste", "BA", "Nordeste", "CE", "Nordeste", "MA", "Nordeste", "PB", "Nordeste", 
  "PE", "Nordeste", "PI", "Nordeste", "RN", "Nordeste", "SE", "Nordeste",
  "DF", "Centro-Oeste", "GO", "Centro-Oeste", "MT", "Centro-Oeste", "MS", "Centro-Oeste",
  "ES", "Sudeste", "MG", "Sudeste", "RJ", "Sudeste", "SP", "Sudeste",
  "PR", "Sul", "RS", "Sul", "SC", "Sul"
)

ordem_regioes <- c("Norte", "Nordeste", "Centro-Oeste", "Sudeste", "Sul")

vetor_binarias_heatmap <- c(
  "IN_BANHEIRO", "IN_BANHEIRO_FUNCIONARIOS", "IN_COZINHA", "IN_DESPENSA", "IN_REFEITORIO",
  "IN_ALMOXARIFADO", "IN_AREA_VERDE", "IN_PATIO_COBERTO", "IN_SALA_DIRETORIA", "IN_SALA_PROFESSOR", "IN_SECRETARIA",
  "IN_BIBLIOTECA", "IN_QUADRA_ESPORTES_COBERTA", "IN_SALA_ATENDIMENTO_ESPECIAL",
  "IN_BANHEIRO_PNE", "IN_COMPUTADOR", "IN_INTERNET_ADMINISTRATIVO", "IN_EQUIP_TV", 
  "IN_INTERNET_ALUNOS", "IN_INTERNET_APRENDIZAGEM", "IN_BANDA_LARGA",
  "IN_ACESSIBILIDADE", "BIN_SERVICOS_GERAIS", "BIN_ALIMENTACAO", "BIN_SEGURANCA"
)

df_agregado_uf_total <- df_tabela_reduzida_50k %>%
  group_by(SG_UF) %>%
  summarise(
    TOTAL_ESCOLAS = n(),
    across(all_of(vetor_binarias_heatmap), ~ (sum(.x, na.rm = TRUE) / n()) * 100, .names = "{.col}"),
    across(c(TX_CLIMATIZACAO, TX_SALAS_ACESS), ~ mean(.x, na.rm = TRUE) * 100, .names = "{.col}"),
    .groups = "drop"
  )

write_delim(df_agregado_uf_total, "microdados_UF_iie_ponderado.csv", delim = ";")

df_matriz_total <- df_agregado_uf_total %>%
  pivot_longer(
    cols = all_of(names(de_para_labels_inep)),
    names_to = "VARIAVEL_COD",
    values_to = "PERCENTUAL"
  ) %>%
  left_join(de_para_regioes, by = "SG_UF") %>%
  mutate(
    ITEM_INFRA_LABEL = unname(de_para_labels_inep[VARIAVEL_COD]),
    REGIAO           = factor(REGIAO, levels = ordem_regioes),
    PERCENTUAL_ROUND = round(PERCENTUAL, 0)
  )

ordem_itens_nacional <- df_matriz_total %>%
  group_by(ITEM_INFRA_LABEL) %>%
  summarise(MEDIA_NACIONAL = mean(PERCENTUAL, na.rm = TRUE)) %>%
  arrange(MEDIA_NACIONAL) %>%
  pull(ITEM_INFRA_LABEL)

df_matriz_total$ITEM_INFRA_LABEL <- factor(df_matriz_total$ITEM_INFRA_LABEL, levels = ordem_itens_nacional)

# ------------------------------------------------------------------------------
# 7.3. HEATMAP HIERÁRQUICO POR MACRORREGIÃO E UF (FIGURA 3 NO ARTIGO)
# ------------------------------------------------------------------------------

g_heatmap_hierarquico <- ggplot(df_matriz_total, aes(x = SG_UF, y = ITEM_INFRA_LABEL, fill = PERCENTUAL)) +
  geom_tile(color = "white", linewidth = 0.35) +
  geom_text(
    aes(
      label = sprintf("%.0f%%", PERCENTUAL_ROUND),
      color = PERCENTUAL > 70 | PERCENTUAL < 25
    ),
    family = "Times New Roman",
    size = 3.2,
    fontface = "bold",
    show.legend = FALSE
  ) +
  facet_grid(~ REGIAO, scales = "free_x", space = "free_x") +
  scale_color_manual(values = c("TRUE" = "white", "FALSE" = "#111111")) +
  scale_fill_gradientn(
    colors = c("#b2182b", "#d73027", "#f46d43", "#fdae61", "#fee08b", "#d9ef8b", "#a6d96a", "#66bd63", "#1a9850"),
    limits = c(0, 100),
    breaks = seq(0, 100, 20),
    labels = paste0(seq(0, 100, 20), "%"),
    name = "Taxa de Atendimento:"
  ) +
  labs(
    x = "Unidade da Federação (agrupada por Macrorregião Geográfica)",
    y = "Critérios de Infraestrutura e Serviços (Dicionário INEP)"
  ) +
  theme_minimal(base_family = "Times New Roman", base_size = 11) +
  theme(
    text              = element_text(family = "Times New Roman", color = "#111111"),
    panel.grid        = element_blank(),
    strip.background  = element_rect(fill = "#0f172a", color = "#0f172a"),
    strip.text        = element_text(family = "Times New Roman", color = "white", face = "bold", size = 11, margin = margin(t = 5, b = 5)),
    axis.text.x       = element_text(family = "Times New Roman", face = "bold", size = 10, color = "#111111", margin = margin(t = 10)),
    axis.text.y       = element_text(family = "Times New Roman", size = 10, face = "bold", color = "#111111"),
    axis.title.x      = element_text(family = "Times New Roman", face = "bold", size = 11, color = "#111111", margin = margin(t = 12)),
    axis.title.y      = element_text(family = "Times New Roman", face = "bold", size = 11, color = "#111111", margin = margin(r = 10)),
    legend.position   = "bottom",
    legend.box        = "horizontal",
    legend.title      = element_text(family = "Times New Roman", face = "bold", size = 10, vjust = 0.8, color = "#111111"),
    legend.text       = element_text(family = "Times New Roman", size = 9, color = "#111111"),
    legend.key.width  = unit(1.8, "cm"),   
    legend.key.height = unit(0.3, "cm"),   
    panel.spacing.x   = unit(0.7, "lines"),
    plot.margin       = margin(8, 8, 8, 8)
  ) +
  guides(fill = guide_colorbar(title.position = "left", title.vjust = 0.8, barwidth = 15))

print(g_heatmap_hierarquico)
ggsave(
  filename = "heatmap_matriz_infraestrutura_HIERARQUICO_REGIOES.png", 
  plot = g_heatmap_hierarquico, 
  width = 16, 
  height = 9.5, 
  dpi = 600, 
  bg = "white",
  device = ragg::agg_png
)


# ==============================================================================
# ETAPA 9: MODELAGEM DE CONSÓRCIOS BASEADA EM RAIO ESPACIAL E CENTROIDES (150 KM)
# ==============================================================================

cat("\n==============================================================================\n")
cat("[INFO] Iniciando Etapa 9: Clusterização Espacial por Raio de Alcance (150 km)...\n")
cat("==============================================================================\n")

RAIO_MAXIMO_KM <- 150
RAIO_METROS    <- RAIO_MAXIMO_KM * 1000

municipios_raio_geo <- malha_municipios %>%
  inner_join(base_mapa_final, by = c("code_muni" = "CO_MUNICIPIO")) %>%
  filter(!is.na(IIE_MEDIO) & IIE_MEDIO < 50)

cat(paste("[INFO] Municípios elegíveis para agrupamento por raio:", nrow(municipios_raio_geo), "\n"))

set.seed(123)

df_clusters_raio <- municipios_raio_geo %>%
  group_split(SG_UF) %>%
  map_dfr(function(df_uf_sf) {
    n_mun <- nrow(df_uf_sf)
    sigla_uf <- unique(df_uf_sf$SG_UF)[1]
    
    if (n_mun == 1) {
      df_uf_sf$ID_CLUSTER_RAIO <- 1
    } else {
      centroides_uf <- st_centroid(st_geometry(df_uf_sf))
      matriz_dist_metros <- as.dist(as.matrix(st_distance(centroides_uf)))
      h_tree <- hclust(matriz_dist_metros, method = "complete")
      df_uf_sf$ID_CLUSTER_RAIO <- cutree(h_tree, h = RAIO_METROS)
    }
    
    df_uf_sf$ID_CONSORCIO_RAIO <- sprintf("CONSORCIO_%s_R%d_%02d", sigla_uf, RAIO_MAXIMO_KM, df_uf_sf$ID_CLUSTER_RAIO)
    
    return(df_uf_sf %>% st_drop_geometry())
  })

geo_raio_unidos <- municipios_raio_geo %>%
  inner_join(df_clusters_raio %>% select(code_muni, ID_CONSORCIO_RAIO), by = "code_muni")

bolhas_consorcios_raio <- geo_raio_unidos %>%
  group_by(ID_CONSORCIO_RAIO, SG_UF) %>%
  summarise(
    QTD_MUNICIPIOS          = n(),
    IIE_MEDIO_CONSORCIO     = round(mean(IIE_MEDIO, na.rm = TRUE), 2),
    POPULACAO_TOTAL_BLOCO   = sum(QT_POPULACAO_2025, na.rm = TRUE),
    TOTAL_ESCOLAS_PPP       = sum(TOTAL_ESCOLAS, na.rm = TRUE),
    TOTAL_OBRAS_PARALISADAS = sum(QT_OBRAS_PARALISADAS, na.rm = TRUE),
    .groups = "drop"
  ) %>%
  filter(QTD_MUNICIPIOS >= 2)

st_geometry(bolhas_consorcios_raio) <- st_buffer(st_convex_hull(st_geometry(bolhas_consorcios_raio)), dist = 0.08)

tabela_consorcios_raio <- df_clusters_raio %>%
  group_by(SG_UF, ID_CONSORCIO_RAIO) %>%
  summarise(
    QTD_MUNICIPIOS             = n(),
    MUNICIPIOS_INTEGRANTES     = paste(NO_MUNICIPIO, collapse = ", "),
    POPULACAO_TOTAL_CONSORCIO  = sum(QT_POPULACAO_2025, na.rm = TRUE),
    TOTAL_ESCOLAS_CARTEIRA_PPP = sum(TOTAL_ESCOLAS, na.rm = TRUE),
    IIE_MEDIO_CONSORCIO        = round(mean(IIE_MEDIO, na.rm = TRUE), 2),
    TOTAL_OBRAS_PARALISADAS    = sum(QT_OBRAS_PARALISADAS, na.rm = TRUE),
    IND2_POUPANCA_MEDIO        = round(mean(INDICADOR_2_POUPANCA, na.rm = TRUE), 3),
    QTD_MUNICIPIOS_CAPAG_AB    = sum(CAPAG %in% c("A", "A+", "B", "B+")),
    .groups = "drop"
  ) %>%
  filter(QTD_MUNICIPIOS >= 2) %>%
  arrange(IIE_MEDIO_CONSORCIO)

write_delim(tabela_consorcios_raio, "tabela_consorcios_raio_150km_ppp.csv", delim = ";")
write.xlsx(tabela_consorcios_raio, file = "tabela_consorcios_raio_150km_ppp.xlsx", sheetName = "Consorcios Raio 150km", rowNames = FALSE)
cat("[OK] Tabela executiva (Raio 150km) salva em 'tabela_consorcios_raio_150km_ppp.xlsx'!\n")

# ------------------------------------------------------------------------------
# 9.3. PLOTAGEM DO MAPA NACIONAL COM CONSÓRCIOS POR RAIO GEOGRÁFICO (FIGURA 6)
# ------------------------------------------------------------------------------

mapa_consorcios_raio <- ggplot() +
  geom_sf(data = mapa_geo, aes(fill = IIE_MEDIO), color = NA, size = 0) +
  geom_sf(data = malha_estados, fill = NA, color = "#444444", linewidth = 0.24) +
  geom_sf(
    data = bolhas_consorcios_raio,
    aes(color = "Consórcios (Raio ≤ 150 km)"),
    fill      = "#1d4ed8",
    linewidth = 0.35,
    alpha     = 0.16,
    linetype  = "32"
  ) +
  coord_sf(xlim = c(-74.2, -30.5), ylim = c(-33.9, 5.4), expand = FALSE) +
  scale_fill_gradientn(
    colors = c("#b2182b", "#d73027", "#f46d43", "#fdae61", "#fee08b", "#d9ef8b", "#a6d96a", "#66bd63", "#1a9850"),
    limits = c(0, 100),
    breaks = seq(0, 100, 20),
    na.value = "#e2e8f0",
    name = "IIE Municipal (0–100)"
  ) +
  scale_color_manual(
    values = c("Consórcios (Raio ≤ 150 km)" = "#1e3a8a"),
    name = "Arranjo Regional"
  ) +
  guides(
    fill  = guide_colorbar(order = 1),
    color = guide_legend(order = 2, override.aes = list(fill = "#1d4ed8", alpha = 0.25, linewidth = 0.6))
  ) +
  tema_mapa_apa +
  theme(
    legend.position      = c(0.99, 0.04),
    legend.justification = c(1, 0),
    legend.box           = "vertical",
    legend.key.height    = unit(0.85, "cm"),
    legend.key.width     = unit(0.36, "cm")
  )

print(mapa_consorcios_raio)
ggsave("mapa_nacional_consorcios_raio_150km.png", plot = mapa_consorcios_raio, width = 9.0, height = 8.2, dpi = 600, bg = "white", device = ragg::agg_png)
cat("[OK] Mapa de Consórcios por Raio (150km) salvo em 'mapa_nacional_consorcios_raio_150km.png' (600 DPI | Times New Roman)!\n")


# ==============================================================================
# ETAPA 10: HISTOGRAMAS ACADÊMICOS DO IIE (ACESSIBILIDADE & PADRÃO APA/ANPAD)
# ==============================================================================

cat("\n==============================================================================\n")
cat("[INFO] Iniciando Etapa 10: Gerando Histograma Acadêmico (Figura 1)...\n")
cat("==============================================================================\n")

media_iie   <- mean(df_municipios_ponderado$IIE_MEDIO_SIMPLES, na.rm = TRUE)
mediana_iie <- median(df_municipios_ponderado$IIE_MEDIO_SIMPLES, na.rm = TRUE)

label_media   <- paste0("Média: ", format(round(media_iie, 1), decimal.mark = ","))
label_mediana <- paste0("Mediana: ", format(round(mediana_iie, 1), decimal.mark = ","))

tema_academico <- theme_minimal(base_family = "Times New Roman", base_size = 10) +
  theme(
    text               = element_text(family = "Times New Roman", color = "#111111"),
    plot.background    = element_rect(fill = "white", color = NA),
    panel.background   = element_rect(fill = "white", color = NA),
    panel.grid.minor   = element_blank(),
    panel.grid.major.x = element_blank(),
    panel.grid.major.y = element_line(color = "#e2e8f0", linewidth = 0.4),
    axis.line.x        = element_line(color = "#111111", linewidth = 0.6),
    axis.ticks.x       = element_line(color = "#111111", linewidth = 0.5),
    axis.title.x       = element_text(family = "Times New Roman", face = "bold", size = 10, color = "#111111", margin = margin(t = 10)),
    axis.title.y       = element_text(family = "Times New Roman", face = "bold", size = 10, color = "#111111", margin = margin(r = 10)),
    axis.text          = element_text(family = "Times New Roman", size = 9, color = "#111111"),
    plot.margin        = margin(12, 16, 12, 12)
  )

# ------------------------------------------------------------------------------
# 10.2. VERSÃO B: SEM LINHA DE CORTE (FIGURA 1 NO ARTIGO)
# ------------------------------------------------------------------------------

g_hist_sem_corte <- ggplot(df_municipios_ponderado, aes(x = IIE_MEDIO_SIMPLES)) +
  geom_histogram(
    aes(y = after_stat(count)),
    binwidth = 5,
    boundary = 0,
    fill = "#5B7C99",
    color = "white",
    linewidth = 0.5,
    alpha = 0.85
  ) +
  geom_density(
    aes(y = after_stat(count) * 5),
    color = "#000000",
    linewidth = 1.0,
    adjust = 1.2
  ) +
  geom_vline(xintercept = media_iie, color = "#1E3A8A", linetype = "solid", linewidth = 0.9) +
  geom_vline(xintercept = mediana_iie, color = "#D95F02", linetype = "dashed", linewidth = 0.9) +
  
  annotate(
    "text", x = media_iie - 1.2, y = 648,
    label = label_media,
    family = "Times New Roman", color = "#1E3A8A", fontface = "bold", size = 3.4, hjust = 1
  ) +
  annotate(
    "text", x = mediana_iie + 1.2, y = 648,
    label = label_mediana,
    family = "Times New Roman", color = "#D95F02", fontface = "bold", size = 3.4, hjust = 0
  ) +
  
  scale_x_continuous(breaks = seq(0, 100, 10), limits = c(0, 100), expand = expansion(mult = c(0, 0.02))) +
  scale_y_continuous(breaks = seq(0, 700, 100), limits = c(0, 690), expand = expansion(mult = c(0, 0.03))) +
  labs(
    x = "Pontuação no IIE Municipal (0 a 100)",
    y = "Número de Municípios (Frequência Absoluta)"
  ) +
  tema_academico

print(g_hist_sem_corte)
ggsave("histograma_iie_sem_corte.png", plot = g_hist_sem_corte, width = 9.5, height = 6.2, dpi = 600, bg = "white", device = ragg::agg_png)
cat("[OK] Versão sem corte salva em 'histograma_iie_sem_corte.png' (600 DPI | Times New Roman)!\n")