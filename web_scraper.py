import os
import time
import re
from openpyxl import load_workbook, Workbook
from selenium import webdriver
from selenium.webdriver.common.by import By 
from selenium.webdriver.common.keys import Keys 
from selenium.common.exceptions import NoSuchElementException, TimeoutException 
from selenium.webdriver.chrome.options import Options # Importação para configurar opções do Chrome
from config import (
    URL_BASE_CONCORRENTE, ID_CAMPO_BUSCA, OUTPUT_SCRAPE_PREFIX, 
    SELECTOR_TITULO_TENTATIVA_1, SELECTOR_TITULO_TENTATIVA_2, 
    SELECTOR_TITULO_TENTATIVA_3, XPATH_TITULO_BACKUP, 
    SELECTOR_PRECO_AVISTA, SELECTOR_PRECO_APRAZO, 
    XPATH_GALERIA_CONTÊINER, XPATH_TABELA_PRODUTO, 
    XPATH_LINK_CANONICAL, COLUNAS_PADRAO_SAIDA
)

# =================================================================
# LÓGICA DO EXTRATOR WEB (Web Scraping - Funções auxiliares)
# =================================================================

def extrair_titulo_e_imagens(navegador):
    """Extrai o título e os links das imagens da página do produto."""
    titulo = "Título não encontrado"
    links_imagens = []
    
    SELECTORS_TITULO = [
        (By.CSS_SELECTOR, SELECTOR_TITULO_TENTATIVA_1),
        (By.CSS_SELECTOR, SELECTOR_TITULO_TENTATIVA_2),
        (By.CSS_SELECTOR, SELECTOR_TITULO_TENTATIVA_3),
        (By.XPATH, XPATH_TITULO_BACKUP)
    ]
    
    # 1. Extrair Título
    for by_type, selector in SELECTORS_TITULO:
        try:
            titulo_element = navegador.find_element(by_type, selector)
            titulo = titulo_element.text.strip()
            if titulo:
                break
        except NoSuchElementException:
            continue
            
    # 2. Extrair Imagens
    try:
        galeria_element = navegador.find_element(By.XPATH, XPATH_GALERIA_CONTÊINER)
        frames = galeria_element.find_elements(By.CLASS_NAME, "fotorama__stage__frame")
        
        if not frames:
            # Tenta pegar as imagens diretamente se não encontrar os frames
            imagens = galeria_element.find_elements(By.TAG_NAME, "img")
            for img in imagens:
                link = img.get_attribute("src") or img.get_attribute("data-src")
                if link and link not in links_imagens: links_imagens.append(link)

        for frame in frames:
            link = frame.get_attribute("href")
            
            if not link:
                try:
                    img_element = frame.find_element(By.CSS_SELECTOR, "img.fotorama__img--full, img")
                    link = img_element.get_attribute("src") or img_element.get_attribute("data-src")
                except NoSuchElementException:
                    pass
                
            if link and link not in links_imagens:
                # Remove parâmetros de query (ex: ?width=...) para obter o link limpo
                link_limpo = re.sub(r'\?.*', '', link)
                links_imagens.append(link_limpo)
                
    except NoSuchElementException:
        # Não encontrou a galeria de imagens
        pass
    
    return titulo, "; ".join(links_imagens)

def extrair_precos(navegador):
    """Extrai o preço à vista (finalPrice) e o preço a prazo (basePrice)."""
    
    preco_avista = "N/A"
    preco_aprazo = "N/A"
    
    # Tenta extrair o Preço à Vista
    try:
        avista_element = navegador.find_element(By.CSS_SELECTOR, SELECTOR_PRECO_AVISTA)
        preco_avista = avista_element.text.strip()
    except NoSuchElementException:
        # Fallback para o preço genérico
        try:
            avista_element = navegador.find_element(By.CSS_SELECTOR, '.price')
            preco_avista = avista_element.text.strip()
        except NoSuchElementException:
            pass
            
    # Tenta extrair o Preço a Prazo (preço "De" ou cheio)
    try:
        aprazo_element = navegador.find_element(By.CSS_SELECTOR, SELECTOR_PRECO_APRAZO)
        preco_aprazo = aprazo_element.text.strip()
    except NoSuchElementException:
        pass
        
    return preco_avista, preco_aprazo

def buscar_e_extrair_tabela(navegador, codigo_busca):
    """Navega, busca o código, e extrai dados da tabela, título, imagens e preços."""
    if not codigo_busca:
        return {"Código Ausente": "N/A"}, "Código Ausente", "N/A", "N/A"

    dados_tabela = {}
    link_final = "N/A"
    titulo_produto = "N/A"
    links_imagens_str = "N/A"
    preco_avista = "N/A"
    preco_aprazo = "N/A"
    
    try:
        # 1-3. Navegar, buscar o código e ir para a página do produto
        navegador.get(URL_BASE_CONCORRENTE)
        time.sleep(1)
        campo_busca = navegador.find_element(By.ID, ID_CAMPO_BUSCA)
        campo_busca.send_keys(codigo_busca)
        campo_busca.send_keys(Keys.ENTER) 
        time.sleep(1)

        # 4-5. Localiza e navega para o link canônico (garante que está na página do produto final)
        # Tenta a navegação explícita. Se falhar, assume que o redirect já ocorreu.
        try:
            canonical_element = navegador.find_element(By.XPATH, XPATH_LINK_CANONICAL)
            link_final = canonical_element.get_attribute("href")
            navegador.get(link_final)
        except NoSuchElementException:
             # Se não encontrar o canonical link, usa a URL atual (assumindo que o produto foi encontrado)
             link_final = navegador.current_url
             pass

        time.sleep(2) # Espera carregar a página do produto

        # --- EXTRAÇÃO DE TÍTULO E IMAGENS ---
        titulo_produto, links_imagens_str = extrair_titulo_e_imagens(navegador)

        # --- EXTRAÇÃO DE PREÇOS ---
        preco_avista, preco_aprazo = extrair_precos(navegador)
        
        # 6-7. Localiza e extrai a tabela de especificações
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
            except Exception:
                continue
        
        # ADICIONA OS PREÇOS AO DICIONÁRIO DE DADOS
        dados_tabela['Preço à Vista'] = preco_avista
        dados_tabela['Preço a Prazo'] = preco_aprazo
        
        return dados_tabela, link_final, titulo_produto, links_imagens_str
        
    except NoSuchElementException:
        dados_tabela['Preço à Vista'] = preco_avista 
        dados_tabela['Preço a Prazo'] = preco_aprazo
        return {"Status": "Produto não encontrado/Elemento Ausente", **dados_tabela}, link_final, titulo_produto, links_imagens_str
        
    except Exception as e:
        return {"Status": f"Falha na Extração/Busca: {e}"}, link_final, titulo_produto, links_imagens_str


def run_scraping_process(input_file_path, log_callback, finish_callback):
    """Função que executa a lógica de scraping em um thread separado.
    Comunica-se de volta à GUI usando os callbacks fornecidos.
    """
    log_callback("Iniciando processo de extração...")
    
    if not os.path.exists(input_file_path):
        log_callback(f"ERRO: O arquivo de entrada '{input_file_path}' não foi encontrado.")
        finish_callback("ERRO: Arquivo não encontrado.", is_error=True)
        return

    try:
        # Carrega o workbook e a aba ativa (assumindo que os SKUs estão na primeira aba)
        wb_in = load_workbook(input_file_path) 
        ws_in = wb_in.active
    except Exception as e:
        log_callback(f"ERRO ao ler o arquivo '{input_file_path}'. Erro: {e}")
        finish_callback("ERRO: Leitura do arquivo falhou.", is_error=True)
        return

    # O arquivo de saída será baseado no diretório de entrada
    DIRETORIO_BASE = os.path.dirname(input_file_path)
    base_name_no_ext = os.path.splitext(os.path.basename(input_file_path))[0]
    ARQUIVO_SAIDA = os.path.join(DIRETORIO_BASE, f"{base_name_no_ext}_{OUTPUT_SCRAPE_PREFIX}.xlsx")

    # Inicializa o Selenium em modo Headless
    try:
        log_callback("Configurando Chrome para modo Headless (sem interface gráfica)...")
        chrome_options = Options()
        chrome_options.add_argument("--headless")
        # É importante definir um tamanho de tela em modo headless para garantir que os elementos carreguem corretamente
        chrome_options.add_argument("--window-size=1920,1080") 
        
        log_callback("Iniciando Chrome WebDriver...")
        # NOTA: O ChromeDriver deve estar no PATH ou especificado.
        navegador = webdriver.Chrome(options=chrome_options)
        time.sleep(2) 
    except Exception as e:
        log_callback(f"ERRO: Falha ao iniciar o Chrome. Detalhe: {e}")
        finish_callback("ERRO: Falha ao iniciar o navegador. Verifique a instalação do Chrome/ChromeDriver.", is_error=True)
        return

    resultados_completos = []
    colunas_unicas = set() 
    colunas_unicas.update(COLUNAS_PADRAO_SAIDA)

    # Itera sobre as linhas, pulando o cabeçalho (min_row=2)
    linhas_para_processar = list(ws_in.iter_rows(min_row=2, max_row=ws_in.max_row, values_only=False))
    total_produtos = len(linhas_para_processar)

    log_callback(f"Iniciando a busca de {total_produtos} produtos...")

    # Processa cada linha (produto)
    for i, row in enumerate(linhas_para_processar):
        codigo_sku_cell = row[0].value # Assume que o SKU está na primeira coluna
        
        if not codigo_sku_cell:
            log_callback(f"Linha {i+2}: Código SKU ausente, pulando.")
            continue
            
        codigo_sku_str = str(codigo_sku_cell).strip() 
        log_callback(f"\n--- Processando Produto {i+1}/{total_produtos}: {codigo_sku_str} ---")
        
        dados_tabela, link_final, titulo_produto, links_imagens_str = buscar_e_extrair_tabela(navegador, codigo_sku_str)
        
        colunas_unicas.update(dados_tabela.keys())
        
        # Cria o dicionário de resultado, garantindo a inclusão das colunas padrão
        resultado_linha = {
            "Código Buscado (Planilha)": codigo_sku_str,
            "Link Inspire Home": link_final,
            "Título do Produto": titulo_produto,
            "Imagens (Links Separados por ; )": links_imagens_str,
            "Preço à Vista": dados_tabela.get("Preço à Vista", "N/A"),
            "Preço a Prazo": dados_tabela.get("Preço a Prazo", "N/A"),
        }
        # Adiciona todas as chaves da tabela que não são as colunas padrão
        resultado_linha.update({k: v for k, v in dados_tabela.items() if k not in COLUNAS_PADRAO_SAIDA})

        resultados_completos.append(resultado_linha)

    # 4. Finaliza o navegador
    navegador.quit()
    log_callback("Navegador fechado.")


    # 5. Gera o arquivo Excel de saída
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Especificações Inspire Home"

    # 5.1. Define a ordem final das colunas
    colunas_fixas_e_dados_novos = COLUNAS_PADRAO_SAIDA
    colunas_final = colunas_fixas_e_dados_novos + sorted([c for c in colunas_unicas if c not in colunas_fixas_e_dados_novos])
    ws_out.append(colunas_final)

    # 5.2. Preenche os dados
    for resultado in resultados_completos:
        linha_excel = []
        for coluna in colunas_final:
            linha_excel.append(resultado.get(coluna, "N/A")) 
            
        ws_out.append(linha_excel)

    try:
        wb_out.save(ARQUIVO_SAIDA)
        caminho_completo = os.path.abspath(ARQUIVO_SAIDA)
        final_message = f"SUCESSO: {total_produtos} produtos processados.\nO arquivo de especificações foi gerado em:\n{caminho_completo}"
        log_callback(f"\n--- FIM DO PROCESSAMENTO ---\n{final_message}")
        finish_callback(final_message) # Sucesso
    except Exception as e:
        error_message = f"ERRO ao salvar o arquivo Excel de saída: {e}.\nVerifique se o arquivo '{ARQUIVO_SAIDA}' não está aberto."
        log_callback(error_message)
        finish_callback(error_message, is_error=True) # Erro