import os 
import re 
import time
from openpyxl import load_workbook, Workbook
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By 
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import NoSuchElementException, TimeoutException
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options # Importação necessária para o modo Headless
from webdriver_manager.chrome import ChromeDriverManager 


# Importa constantes de configuração
from config import (
    URL_BASE_CONCORRENTE, 
    ID_CAMPO_BUSCA_CONCORRENTE, 
    SELECTOR_PRECO_AVISTA_CONCORRENTE, 
    SELECTOR_PRECO_APRAZO_CONCORRENTE,
    XPATH_LINK_CANONICAL_CONCORRENTE,
    SELECTOR_TITULO_CONCORRENTE,
    XPATH_TABELA_PRODUTO,
)

# -------------------------------------------------------------
# --- COLUNAS DE SAÍDA GARANTIDAS (DEFINIDAS AQUI) ---
# -------------------------------------------------------------
COLUNAS_PADRAO_SAIDA = [
    "Código Buscado (Planilha)", 
    "Preço Sua Empresa (Planilha)", 
    "Link Concorrente",
    "Título do Produto Concorrente",
    "Modelo Concorrente",
    "Preço à Vista Concorrente",
    "Preço a Prazo Concorrente",
    "Preço Mais Baixo (À Vista)"
]


# -------------------------------------------------------------
# --- FUNÇÕES AUXILIARES DE EXTRAÇÃO E COMPARAÇÃO ---
# -------------------------------------------------------------

def extrair_dados_concorrente(navegador, codigo_busca):
    """Navega, busca o código e extrai dados (Título, Link, Preços, Modelo/Tabela) da Concorrente."""
    dados = {
        "Link Concorrente": "N/A",
        "Título do Produto Concorrente": "N/A",
        "Modelo Concorrente": "N/A",
        "Preço à Vista Concorrente": "N/A",
        "Preço a Prazo Concorrente": "N/A",
    }
    
    try:
        # 1. Navegar e buscar
        navegador.get(URL_BASE_CONCORRENTE)
        # Usando WebDriverWait para o campo de busca
        WebDriverWait(navegador, 10).until(EC.presence_of_element_located((By.ID, ID_CAMPO_BUSCA_CONCORRENTE)))
        campo_busca = navegador.find_element(By.ID, ID_CAMPO_BUSCA_CONCORRENTE)
        campo_busca.send_keys(codigo_busca)
        campo_busca.send_keys(Keys.ENTER) 
        
        # 2. Localiza e navega para o link canônico (garante que está na página do produto)
        canonical_element = WebDriverWait(navegador, 10).until(
            EC.presence_of_element_located((By.XPATH, XPATH_LINK_CANONICAL_CONCORRENTE))
        )
        dados["Link Concorrente"] = canonical_element.get_attribute("href")
        navegador.get(dados["Link Concorrente"])
        
        # Espera o título do produto carregar
        WebDriverWait(navegador, 10).until(EC.presence_of_element_located((By.CSS_SELECTOR, SELECTOR_TITULO_CONCORRENTE)))
        
        # 3. Extrair Título
        titulo_element = navegador.find_element(By.CSS_SELECTOR, SELECTOR_TITULO_CONCORRENTE)
        dados["Título do Produto Concorrente"] = titulo_element.text.strip()

        # 4. Extrair Tabela de Especificações (Incluindo Modelo)
        dados_tabela = {}
        try:
            tabela_element = navegador.find_element(By.XPATH, XPATH_TABELA_PRODUTO)
            linhas = tabela_element.find_elements(By.TAG_NAME, "tr")
            
            for linha in linhas:
                try:
                    nome = linha.find_element(By.XPATH, ".//th").text.strip()
                    valor = linha.find_element(By.XPATH, ".//td").text.strip()
                    if nome:
                        dados_tabela[nome] = valor
                except NoSuchElementException:
                    continue 
                    
            dados["Modelo Concorrente"] = dados_tabela.get("Modelo", dados_tabela.get("Cód. Modelo", dados_tabela.get("Código", dados_tabela.get("SKU", "N/A")))) 

        except NoSuchElementException:
            pass 
            
        # 5. Extrair Preços
        WebDriverWait(navegador, 10).until(EC.presence_of_element_located((By.CSS_SELECTOR, SELECTOR_PRECO_AVISTA_CONCORRENTE)))
        
        try:
            avista_element = navegador.find_element(By.CSS_SELECTOR, SELECTOR_PRECO_AVISTA_CONCORRENTE)
            dados["Preço à Vista Concorrente"] = avista_element.text.strip()
        except NoSuchElementException:
            pass
            
        try:
            aprazo_element = navegador.find_element(By.CSS_SELECTOR, SELECTOR_PRECO_APRAZO_CONCORRENTE)
            dados["Preço a Prazo Concorrente"] = aprazo_element.text.strip()
        except NoSuchElementException:
            pass

        return dados
    
    except TimeoutException:
        print("Timeout: Não foi possível carregar ou encontrar elementos essenciais na página.")
        return dados
    except NoSuchElementException:
        print("Elemento não encontrado: Verifique se os seletores em config.py estão corretos.")
        return dados
    except Exception as e:
        print(f"Erro inesperado durante a extração: {e}") 
        return dados


def limpar_e_converter_preco(texto_preco):
    """Limpa o texto do preço e tenta converter para float."""
    if isinstance(texto_preco, (int, float)):
        return float(texto_preco)
    
    if isinstance(texto_preco, str):
        # Remove R$, e substitui vírgula por ponto. Apenas mantém dígitos, ponto e vírgula.
        limpo = re.sub(r'[^\d,\.]', '', texto_preco).replace('.', '').replace(',', '.')
        try:
            return float(limpo)
        except ValueError:
            return float('inf') 
    return float('inf')


def comparar_precos(navegador, codigo_busca, preco_sua_empresa_cell_value, log_callback):
    """Chama a extração da Concorrente, combina os dados e faz a comparação de preços."""
    
    dados_concorrente = extrair_dados_concorrente(navegador, codigo_busca)
    
    # 1. Combina os resultados
    resultado_final = {
        "Código Buscado (Planilha)": codigo_busca,
        "Preço Sua Empresa (Planilha)": preco_sua_empresa_cell_value, 
        **dados_concorrente,
        "Preço Mais Baixo (À Vista)": "N/A" 
    }
    
    # 2. Lógica de Comparação (Preço à Vista/Sua Empresa)
    preco_sua_empresa_float = limpar_e_converter_preco(preco_sua_empresa_cell_value)
    preco_concorrente_float = limpar_e_converter_preco(dados_concorrente["Preço à Vista Concorrente"])
    
    mais_baixo = "N/A"
    
    if preco_sua_empresa_float == float('inf') and preco_concorrente_float == float('inf'):
        mais_baixo = "N/A em ambas"
    elif preco_sua_empresa_float < preco_concorrente_float:
        mais_baixo = "Sua Empresa"
    elif preco_concorrente_float < preco_sua_empresa_float:
        mais_baixo = "Concorrente"
    elif preco_sua_empresa_float == preco_concorrente_float and preco_sua_empresa_float != float('inf'):
        mais_baixo = "Empate"
    elif preco_sua_empresa_float != float('inf') and preco_concorrente_float == float('inf'):
        mais_baixo = "Sua Empresa (Inspire indisponível)"
    elif preco_sua_empresa_float == float('inf') and preco_concorrente_float != float('inf'):
        mais_baixo = "Concorrente (Sua Empresa indisponível)"
        
    resultado_final["Preço Mais Baixo (À Vista)"] = mais_baixo
    
    log_callback(f"Concorrente: {dados_concorrente.get('Preço à Vista Concorrente', 'N/A')} | Mais Baixo: {mais_baixo}")
        
    return resultado_final

# -------------------------------------------------------------
# --- LÓGICA PRINCIPAL DE EXECUÇÃO CHAMADA PELA GUI ---
# -------------------------------------------------------------

def run_price_comparison(file_path, log_callback, finish_callback):
    """Função principal que a GUI chama para iniciar o processo em uma thread separada."""
    
    # Caminho de saída (salva na mesma pasta do arquivo de entrada)
    DIRETORIO_BASE = os.path.dirname(file_path)
    ARQUIVO_SAIDA = os.path.join(DIRETORIO_BASE, "comparacao_precos_sua_empresa_vs_concorrente.xlsx")
    
    log_callback(f"Iniciando a leitura do arquivo: {file_path}")
    
    try:
        wb_in = load_workbook(file_path, read_only=False, data_only=True) 
        ws_in = wb_in.active
    except Exception as e:
        message = f"ERRO ao ler o arquivo Excel: {e}. Verifique se não está aberto ou corrompido."
        finish_callback(message, is_error=True)
        return

    # Inicializa o Selenium
    navegador = None
    try:
        
        # --- Configuração para Modo Headless (Sem Janela Visível) ---
        chrome_options = Options()
        chrome_options.add_argument("--headless")
        chrome_options.add_argument("--disable-gpu") 
        # Define um tamanho de janela para simular um ambiente de desktop (importante para o scraping)
        chrome_options.add_argument("--window-size=1920,1080") 
        # -----------------------------------------------------------
        
        log_callback("Iniciando o Chrome Driver em modo HEADLESS (sem janela visível)...")
        
        service = Service(ChromeDriverManager().install())
        navegador = webdriver.Chrome(service=service, options=chrome_options)
        
        resultados_completos = []
        linhas_para_processar = list(ws_in.iter_rows(min_row=2, max_row=ws_in.max_row, values_only=False))

        log_callback(f"Encontrados {len(linhas_para_processar)} produtos para processar.")

        # Processa cada linha (produto)
        for i, row in enumerate(linhas_para_processar):
            codigo_sku_cell = row[0].value # Coluna A (Código)
            preco_sua_empresa_cell_value = row[1].value # Coluna B (Preço Sua Empresa)
            
            if not codigo_sku_cell:
                continue
                
            codigo_sku_str = str(codigo_sku_cell).strip() 
            
            # 1. Formata o preço da Sua Empresa para exibição no Excel
            preco_sua_empresa_str = "N/A"
            if preco_sua_empresa_cell_value is not None and preco_sua_empresa_cell_value not in ["N/A", "0", 0]:
                try:
                    preco_sua_empresa_str = f"R$ {float(preco_sua_empresa_cell_value):.2f}".replace('.', ',')
                except (ValueError, TypeError):
                    preco_sua_empresa_str = str(preco_sua_empresa_cell_value)
                    
            log_callback(f"\n--- Produto {i+1} / {len(linhas_para_processar)}: {codigo_sku_str} (Sua Empresa: {preco_sua_empresa_str.replace('R$', '').strip()}) ---")
            
            # 2. Passa o valor original (para cálculo) para a função de comparação
            resultado = comparar_precos(navegador, codigo_sku_str, preco_sua_empresa_cell_value, log_callback) 
            
            # 3. Atualiza o resultado com a string formatada (para a saída Excel)
            resultado["Preço Sua Empresa (Planilha)"] = preco_sua_empresa_str
            
            resultados_completos.append(resultado)

        # -------------------------------------------------------------
        # --- GERA O ARQUIVO EXCEL DE SAÍDA ---
        # -------------------------------------------------------------
        
        log_callback("\nGerando arquivo Excel de saída...")
        wb_out = Workbook()
        ws_out = wb_out.active
        ws_out.title = "Comparacao Sua Empresa vs Inspire"

        colunas_final = COLUNAS_PADRAO_SAIDA 
        ws_out.append(colunas_final)

        # Preenche os dados
        for resultado in resultados_completos:
            linha_excel = []
            for coluna in colunas_final:
                linha_excel.append(resultado.get(coluna, "N/A")) 
                
            ws_out.append(linha_excel)

        try:
            wb_out.save(ARQUIVO_SAIDA)
            caminho_completo = os.path.abspath(ARQUIVO_SAIDA)
            message = f"SUCESSO: O arquivo de comparação Sua Empresa vs Concorrente foi gerado em: {caminho_completo}"
            log_callback(message)
            finish_callback(message)
        except Exception as e:
            message = f"ERRO ao salvar o arquivo Excel de saída: {e}. Verifique se o arquivo '{os.path.basename(ARQUIVO_SAIDA)}' não está aberto."
            log_callback(message)
            finish_callback(message, is_error=True)

    except Exception as e:
        message = f"ERRO CRÍTICO no processo de Scraping/Comparação: {e}"
        log_callback(message)
        finish_callback(message, is_error=True)
    finally:
        if navegador:
            navegador.quit()
            log_callback("Navegador fechado.")