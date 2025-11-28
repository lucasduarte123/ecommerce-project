# =================================================================
# CONFIGURAÇÕES GLOBAIS E CONSTANTES
# =================================================================

# --- Configurações do Separador (file_splitter.py) ---
MAX_ROWS_PER_FILE_DEFAULT = 4500
OUTPUT_SPLIT_PREFIX = "produtos_separados"
CSV_DELIMITER = ';'

# --- Configurações do Extrator Web (web_scraper.py) ---
# Substituído por URL_BASE_CONCORRENTE genérico
URL_BASE_CONCORRENTE = "https://www.siteconcorrente.com.br/" 
ID_CAMPO_BUSCA = "search"
# >>> CONSTANTE DE COMPATIBILIDADE: Usando nome genérico
ID_CAMPO_BUSCA_CONCORRENTE = ID_CAMPO_BUSCA 
OUTPUT_SCRAPE_PREFIX = "especificacoes_site_buscadas" # Nome do arquivo de saída alterado

# --- SELETORES PARA EXTRAÇÃO (XPath e CSS) ---
SELECTOR_TITULO_TENTATIVA_1 = 'h1.page-title' 
SELECTOR_TITULO_TENTATIVA_2 = '[itemprop="name"]' 
SELECTOR_TITULO_TENTATIVA_3 = 'h1' 
XPATH_TITULO_BACKUP = '//*[@id="maincontent"]/div[2]/div/div[2]/div[1]/div[2]/h1'
# >>> CONSTANTE DE COMPATIBILIDADE: Usando nome genérico
SELECTOR_TITULO_CONCORRENTE = SELECTOR_TITULO_TENTATIVA_1

SELECTOR_PRECO_AVISTA = '[data-price-type="finalPrice"] .price'
# >>> CONSTANTE DE COMPATIBILIDADE: Usando nome genérico
SELECTOR_PRECO_AVISTA_CONCORRENTE = SELECTOR_PRECO_AVISTA 

SELECTOR_PRECO_APRAZO = '[data-price-type="basePrice"] .price'
# >>> CONSTANTE DE COMPATIBILIDADE: Usando nome genérico
SELECTOR_PRECO_APRAZO_CONCORRENTE = SELECTOR_PRECO_APRAZO 

XPATH_GALERIA_CONTÊINER = '//*[@id="maincontent"]/div[2]/div/div[3]/div[2]/div[2]/div[2]' 
XPATH_TABELA_PRODUTO = '//*[@id="product-attribute-specs-table"]'
XPATH_LINK_CANONICAL = "//head/link[@rel='canonical']"
# >>> CONSTANTE DE COMPATIBILIDADE: Usando nome genérico
XPATH_LINK_CANONICAL_CONCORRENTE = XPATH_LINK_CANONICAL

# --- Colunas Padrão de Saída para o Scraping ---
COLUNAS_PADRAO_SAIDA = [
    "Código Buscado (Planilha)", 
    "Link do Concorrente", # Nome da coluna alterado
    "Título do Produto", 
    "Imagens (Links Separados por ; )",
    "Preço à Vista",
    "Preço a Prazo"
]

# --- Configurações do Comparador de Preços (price_comparator.py) ---

# Coluna de identificação do produto (SKU) - Usa a coluna de saída do scraping
COLUNA_SKU = "Código Buscado (Planilha)"

# Coluna que DEVE ser adicionada manualmente após o scraping (Preço da sua empresa)
COLUNA_PRECO_SUA_EMPRESA = 'Preco Sua Empresa' # Nome da coluna alterado

# Coluna do preço extraído do site concorrente que será usada na comparação
COLUNA_PRECO_CONCORRENTE_AVISTA = 'Preço à Vista' # Nome da variável alterado

# Nomes das colunas que serão geradas no arquivo de saída da comparação
COLUNA_DIFERENCA_VALOR = 'Diferenca (R$)'
COLUNA_STATUS_COMPARACAO = 'Status Comparacao'