import customtkinter as ctk
from tkinter import filedialog, messagebox
import threading
import time
import os
import sys 
import re 
import subprocess 

# =================================================================
# FUNÇÃO PARA CORRIGIR O CAMINHO DE RECURSOS NO PYINSTALLER
# =================================================================
def resource_path(relative_path):
    """
    Obtém o caminho absoluto para o recurso, funciona
    para o modo de desenvolvimento e para o PyInstaller (--add-data "assets;assets").
    
    A pasta 'assets' é copiada para o root do .exe (sys._MEIPASS) ou para o diretório atual (dev).
    """
    try:
        # Tenta usar o caminho temporário injetado pelo PyInstaller (sys._MEIPASS)
        base_path = sys._MEIPASS
    except Exception:
        # Usa o diretório atual no modo de desenvolvimento
        base_path = os.path.abspath(".")
    
    # Adiciona a subpasta 'assets' ao caminho base
    return os.path.join(base_path, "assets", relative_path)

# Importa as lógicas e configurações
from config import (
    MAX_ROWS_PER_FILE_DEFAULT, URL_BASE_CONCORRENTE
)
from file_splitter import split_excel_file
from web_scraper import run_scraping_process
from price_comparator import run_price_comparison

# =================================================================
# INTERFACE GRÁFICA (CUSTOMTKINTER)
# =================================================================

class MainApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        # --- Configurações da Janela ---
        self.title("Radar de Preços · Automação de catálogo para e-commerce")
        self.geometry("800x650")
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")
        
        # --- Definição do Ícone da Janela (AJUSTADO PARA ROBUSTEZ) ---
        try:
            # Tenta obter o caminho absoluto do ícone (o caminho temporário do PyInstaller)
            icon_path = resource_path("rock.ico")
            
            # Garante que o caminho existe antes de tentar carregar
            if os.path.exists(icon_path):
                # Usa o método iconbitmap com o caminho absoluto. 
                # É crucial que o 'rock.ico' seja um arquivo ICO válido de 16x16 ou 32x32 pixels.
                self.iconbitmap(icon_path) 
            else:
                print(f"Aviso: O arquivo de ícone não foi encontrado no caminho gerado: {icon_path}")
            
        except Exception as e:
            # Se a falha for "bitmap not defined", o problema é no conteúdo ou formato do ICO.
            print(f"Aviso: Não foi possível carregar o ícone da janela. Erro: {e}")


        # Configura a grade principal
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        
        # Variáveis de estado
        self.input_file_path_split = ""
        self.input_file_path_scrape = ""
        self.input_file_path_compare = "" 
        self.is_processing = False
        
        # Variável para armazenar o caminho do arquivo de saída da comparação 
        self.output_file_path_compare = None 

        # Cria o componente de abas (Tabview)
        self.tabview = ctk.CTkTabview(self, width=750, height=600)
        self.tabview.grid(row=0, column=0, padx=20, pady=20, sticky="nsew")

        # Cria as abas
        self.tab_home = self.tabview.add("0. Início")
        self.tab_split = self.tabview.add("1. Separador de Planilha")
        self.tab_scrape = self.tabview.add("2. Adicionar Produto (Web Scraping)")
        self.tab_compare = self.tabview.add("3. Comparador de Preços") 

        # Configurações das grades internas das abas
        self._setup_home_tab()
        self._setup_split_tab()
        self._setup_scrape_tab()
        self._setup_compare_tab() 
        
        # Define a aba inicial como o Menu Principal
        self.tabview.set("0. Início")
        
    # --- Configuração da Aba '0. Início' (Menu Principal) ---
    def _setup_home_tab(self):
        tab = self.tab_home
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)

        ctk.CTkLabel(tab, text="Menu Principal", font=ctk.CTkFont(size=24, weight="bold")).grid(row=1, column=0, padx=20, pady=20)
        
        # Botão 1: Separador de Planilha
        ctk.CTkButton(
            tab,
            text="📁 Separador de Planilha",
            command=lambda: self.tabview.set("1. Separador de Planilha"),
            height=60,
            width=300,
            font=ctk.CTkFont(size=18, weight="bold"),
            fg_color="#3B82F6"
        ).grid(row=2, column=0, padx=20, pady=15, sticky="n")

        # Botão 2: Adicionar Produto (Web Scraping)
        ctk.CTkButton(
            tab,
            text="🌐 Web Scraping & Extração",
            command=lambda: self.tabview.set("2. Adicionar Produto (Web Scraping)"),
            height=60,
            width=300,
            font=ctk.CTkFont(size=18, weight="bold"),
            fg_color="#3B82F6"
        ).grid(row=3, column=0, padx=20, pady=15, sticky="n")
        
        # Botão 3: Comparador de Preços (NOVO - Cor Azul Corrigida)
        ctk.CTkButton(
            tab,
            text="📊 Comparador de Preços",
            command=lambda: self.tabview.set("3. Comparador de Preços"),
            height=60,
            width=300,
            font=ctk.CTkFont(size=18, weight="bold"),
            fg_color="#3B82F6", # Corrigido para azul
        ).grid(row=4, column=0, padx=20, pady=15, sticky="n")


    # --- Configuração da Aba '1. Separador de Planilha' ---
    def _setup_split_tab(self):
        tab = self.tab_split
        tab.grid_columnconfigure(0, weight=2)
        tab.grid_columnconfigure(1, weight=1)
        tab.grid_rowconfigure((0, 1, 2, 3, 4, 5, 6), weight=1)
        
        ctk.CTkLabel(tab, text="Função: Separador de Planilha", font=ctk.CTkFont(size=18, weight="bold")).grid(row=0, column=0, columnspan=2, padx=20, pady=(20, 10), sticky="n")

        # 1. Seleção do Arquivo
        ctk.CTkLabel(tab, text="1. Arquivo de Entrada (Excel/CSV):", font=ctk.CTkFont(size=14, weight="bold")).grid(row=1, column=0, padx=20, pady=(20, 0), sticky="w")
        
        self.file_entry_split = ctk.CTkEntry(tab, placeholder_text="Nenhum arquivo selecionado...", width=350)
        self.file_entry_split.grid(row=2, column=0, padx=(20, 10), pady=10, sticky="ew")

        ctk.CTkButton(tab, text="Buscar Arquivo", command=self._select_file_split).grid(row=2, column=1, padx=(10, 20), pady=10, sticky="w")
        
        # 2. Configuração de Linhas
        ctk.CTkLabel(tab, text="2. Máximo de Linhas por Arquivo:", font=ctk.CTkFont(size=14, weight="bold")).grid(row=3, column=0, padx=20, pady=(10, 0), sticky="w")

        self.rows_entry_split = ctk.CTkEntry(tab, width=150)
        # MAX_ROWS_PER_FILE_DEFAULT agora vem da config
        self.rows_entry_split.insert(0, str(MAX_ROWS_PER_FILE_DEFAULT))
        self.rows_entry_split.grid(row=4, column=0, padx=(20, 10), pady=10, sticky="w")
        
        # 3. Botão de Execução
        self.run_button_split = ctk.CTkButton(tab, text="⚙️ INICIAR SEPARAÇÃO", command=self._start_split, height=40, fg_color="#1F538D")
        self.run_button_split.grid(row=5, column=0, columnspan=2, padx=20, pady=30, sticky="ew")


    def _select_file_split(self):
        """Abre a caixa de diálogo para selecionar o arquivo Excel ou CSV para divisão."""
        file_path = filedialog.askopenfilename(
            title="Selecione o arquivo para divisão",
            filetypes=[("Arquivos Excel/CSV", "*.xlsx *.xls *.csv")]
        )
        if file_path:
            self.input_file_path_split = file_path
            self.file_entry_split.delete(0, ctk.END)
            self.file_entry_split.insert(0, os.path.basename(file_path))


    def _start_split(self):
        """Valida a entrada e inicia o processo de separação (usando a função importada)."""
        
        if self.is_processing:
            messagebox.showinfo("Aguarde", "Um processo já está em andamento. Por favor, aguarde.")
            return

        # 1. Validação
        if not self.input_file_path_split or not os.path.exists(self.input_file_path_split):
            messagebox.showerror("Erro de Validação", "Por favor, selecione um arquivo de entrada primeiro.")
            return

        try:
            max_rows = int(self.rows_entry_split.get())
            if max_rows <= 0:
                messagebox.showerror("Erro de Validação", "O limite de linhas deve ser um número inteiro positivo.")
                return
        except ValueError:
            messagebox.showerror("Erro de Validação", "O limite de linhas deve ser um número inteiro válido.")
            return
            
        # 2. Executa a Lógica (Chamada direta, o ideal seria em thread para não bloquear)
        self.is_processing = True
        self.run_button_split.configure(state="disabled", text="PROCESSANDO...")
        
        # A função split_excel_file é importada e deve usar as constantes do config
        result_message = split_excel_file( 
            input_name=self.input_file_path_split,
            max_rows=max_rows
        )

        # 3. Exibe o Resultado
        if result_message.startswith("ERRO"):
            messagebox.showerror("Processamento Falhou", result_message)
        else:
            messagebox.showinfo("Processamento Concluído", result_message)

        # Reativa
        self.run_button_split.configure(state="normal", text="⚙️ INICIAR SEPARAÇÃO")
        self.is_processing = False


    # --- Configuração da Aba '2. Adicionar Produto (Web Scraping)' ---
    def _setup_scrape_tab(self):
        tab = self.tab_scrape
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(6, weight=1)
        
        ctk.CTkLabel(tab, text="Função: Web Scraping e Extração", font=ctk.CTkFont(size=18, weight="bold")).grid(row=0, column=0, padx=20, pady=(20, 10), sticky="n")

        # 1. Seleção do Arquivo de Entrada (Códigos)
        ctk.CTkLabel(tab, text="1. Arquivo de Entrada (SKU e Preço Sua Empresa - Colunas A e B):", font=ctk.CTkFont(size=14, weight="bold")).grid(row=1, column=0, padx=20, pady=(20, 0), sticky="w")
        
        self.file_entry_scrape = ctk.CTkEntry(tab, placeholder_text="Selecione o Excel com os códigos e preços...", width=350)
        self.file_entry_scrape.grid(row=2, column=0, padx=20, pady=10, sticky="ew")

        ctk.CTkButton(tab, text="Buscar Arquivo", command=self._select_file_scrape).grid(row=3, column=0, padx=20, pady=10, sticky="w")
        
        # 2. Botão de Execução
        self.run_button_scrape = ctk.CTkButton(tab, text="🌐 INICIAR EXTRAÇÃO WEB", command=self._start_scrape, height=40, fg_color="#3B82F6")
        self.run_button_scrape.grid(row=4, column=0, padx=20, pady=20, sticky="ew")
        
        # 3. Área de Log/Status
        ctk.CTkLabel(tab, text="Status e Log (Acompanhamento em tempo real):", font=ctk.CTkFont(size=14, weight="bold")).grid(row=5, column=0, padx=20, pady=(10, 0), sticky="w")
        self.log_textbox_scrape = ctk.CTkTextbox(tab, width=600, height=200) 
        self.log_textbox_scrape.grid(row=6, column=0, padx=20, pady=(5, 20), sticky="nsew")
        self.log_textbox_scrape.insert("end", f"Pronto para iniciar a extração no site concorrente ({URL_BASE_CONCORRENTE.split('//')[1].strip('/')}). (Requer Chrome e ChromeDriver)\n")


    def _select_file_scrape(self):
        """Abre a caixa de diálogo para selecionar o arquivo de entrada do scraping."""
        file_path = filedialog.askopenfilename(
            title="Selecione o arquivo Excel com os códigos",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
        )
        if file_path:
            self.input_file_path_scrape = file_path
            self.file_entry_scrape.delete(0, ctk.END)
            self.file_entry_scrape.insert(0, os.path.basename(file_path))
            
    def _log_status(self, message):
        """Atualiza a caixa de texto de log na thread principal (genérica)."""
        self.after(0, self._update_log_textbox, message, self.tabview.get())

    def _update_log_textbox(self, message, current_tab_title):
        """Atualiza a caixa de texto de log correta."""
        # Determina qual textbox usar com base na aba atual
        if current_tab_title == "2. Adicionar Produto (Web Scraping)":
            log_textbox = self.log_textbox_scrape
        elif current_tab_title == "3. Comparador de Preços":
            log_textbox = self.log_textbox_compare
        else:
            return 

        log_textbox.insert("end", f"{time.strftime('%H:%M:%S')} - {message}\n")
        log_textbox.see("end") 
        self.update_idletasks() 

    def _start_scrape(self):
        """Valida a entrada e inicia o processo de scraping em uma nova thread."""
        
        # Limpa o botão de download/abrir da comparação, caso ele estivesse ativo
        if self.tabview.get() == "2. Adicionar Produto (Web Scraping)":
             self.output_file_path_compare = None
             # Verificação de existência da variável antes de tentar configurar 
             if hasattr(self, 'download_button_compare'):
                 self.download_button_compare.configure(state="disabled", text="Nenhum arquivo de saída gerado")
        
        if self.is_processing:
            messagebox.showinfo("Aguarde", "Um processo de extração já está em andamento. Por favor, aguarde.")
            return

        # 1. Validação
        if not self.input_file_path_scrape or not os.path.exists(self.input_file_path_scrape):
            messagebox.showerror("Erro de Validação", "Por favor, selecione um arquivo de entrada com os códigos SKU.")
            return
            
        # 2. Inicia o Processo
        self.is_processing = True
        self.run_button_scrape.configure(state="disabled", text="PROCESSANDO... NÃO FECHE ESTA JANELA")
        self.log_textbox_scrape.delete(1.0, "end")
        self.log_textbox_scrape.insert("end", f"Iniciando a extração para: {os.path.basename(self.input_file_path_scrape)}\n")
        
        # Inicia o scraping em uma thread separada para não travar a GUI
        thread = threading.Thread(
            target=run_scraping_process, 
            args=(self.input_file_path_scrape, self._log_status, self.process_finish_callback)
        )
        thread.start()


    def _start_compare(self):
        """Valida a entrada e inicia o processo de comparação em uma nova thread."""
        
        # Limpa o botão de download/abrir ao iniciar um novo processo
        self.output_file_path_compare = None
        self.download_button_compare.configure(state="disabled", text="Nenhum arquivo de saída gerado")

        if self.is_processing:
            messagebox.showinfo("Aguarde", "Um processo já está em andamento. Por favor, aguarde.")
            return

        # 1. Validação
        if not self.input_file_path_compare or not os.path.exists(self.input_file_path_compare):
            messagebox.showerror("Erro de Validação", "Por favor, selecione um arquivo de entrada para a comparação.")
            return
            
        # 2. Inicia o Processo
        self.is_processing = True
        self.run_button_compare.configure(state="disabled", text="PROCESSANDO... NÃO FECHE ESTA JANELA")
        self.log_textbox_compare.delete(1.0, "end")
        self.log_textbox_compare.insert("end", f"Iniciando a comparação para o arquivo: {os.path.basename(self.input_file_path_compare)}\n")
        
        # Inicia a comparação em uma thread separada
        thread = threading.Thread(
            target=run_price_comparison, 
            args=(self.input_file_path_compare, self._log_status, self.process_finish_callback)
        )
        thread.start()


    def process_finish_callback(self, message, is_error=False):
        """Função chamada pela thread de processamento para finalizar o processo na thread principal."""
        self.after(0, self._finalize_gui, message, is_error, self.tabview.get())


    def _finalize_gui(self, message, is_error, finished_tab_title):
        """Atualiza a GUI após o término do processo."""
        
        # Determina qual botão reativar
        button_to_reconfigure = None
        log_textbox = None

        if finished_tab_title == "2. Adicionar Produto (Web Scraping)":
            button_to_reconfigure = self.run_button_scrape
            text = "🌐 INICIAR EXTRAÇÃO WEB"
            log_textbox = self.log_textbox_scrape
        elif finished_tab_title == "3. Comparador de Preços":
            button_to_reconfigure = self.run_button_compare
            text = "📊 INICIAR COMPARAÇÃO"
            log_textbox = self.log_textbox_compare

            # --- Lógica de Habilitação do Botão de Download ---
            if not is_error and "SUCESSO: O arquivo de comparação" in message:
                # Extrai o caminho do arquivo usando regex
                # Busca pelo caminho após "gerado em: "
                match = re.search(r"gerado em: (.+)", message)
                if match:
                    # O caminho é o primeiro grupo de captura da regex
                    self.output_file_path_compare = match.group(1).strip()
                    self.download_button_compare.configure(
                        state="normal", 
                        text="⬇️ Abrir/Baixar Arquivo de Comparação (.xlsx)"
                    )
            # Fim da Lógica de Habilitação
        
        if button_to_reconfigure:
            if is_error or message.startswith("ERRO"):
                messagebox.showerror("Processamento Falhou", message)
                if log_textbox:
                    log_textbox.insert("end", "\n-- PROCESSO INTERROMPIDO POR ERRO --\n")
            else:
                messagebox.showinfo("Processamento Concluído", message)
                if log_textbox:
                    log_textbox.insert("end", "\n-- PROCESSO CONCLUÍDO COM SUCESSO --\n")

            button_to_reconfigure.configure(state="normal", text=text)
        
        self.is_processing = False


    # --- Configuração da NOVA Aba '3. Comparador de Preços' ---
    def _setup_compare_tab(self):
        tab = self.tab_compare
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(7, weight=1) # Aumentado para acomodar o botão extra
        
        ctk.CTkLabel(tab, text="Função: Comparador de Preços", font=ctk.CTkFont(size=18, weight="bold")).grid(row=0, column=0, padx=20, pady=(20, 10), sticky="n")

        # 1. Seleção do Arquivo de Entrada
        ctk.CTkLabel(tab, text="1. Arquivo de Entrada (Contendo os preços Sua Empresa e Concorrente):", font=ctk.CTkFont(size=14, weight="bold")).grid(row=1, column=0, padx=20, pady=(20, 0), sticky="w")
        
        self.file_entry_compare = ctk.CTkEntry(tab, placeholder_text="Selecione o Excel com os dados de preço...", width=350)
        self.file_entry_compare.grid(row=2, column=0, padx=20, pady=10, sticky="ew")

        ctk.CTkButton(tab, text="Buscar Arquivo", command=self._select_file_compare).grid(row=3, column=0, padx=20, pady=10, sticky="w")
        
        # 2. Botão de Execução
        self.run_button_compare = ctk.CTkButton(tab, text="📊 INICIAR COMPARAÇÃO", command=self._start_compare, height=40, fg_color="#1F538D")
        self.run_button_compare.grid(row=4, column=0, padx=20, pady=(20, 10), sticky="ew")
        
        # 3. Botão de Download/Abrir (NOVO)
        self.download_button_compare = ctk.CTkButton(
            tab, 
            text="Nenhum arquivo de saída gerado", 
            command=self._download_comparison_file, 
            height=40, 
            fg_color="#28A745", # Verde para indicar ação de sucesso/download
            hover_color="#218838",
            state="disabled" # Inicialmente desabilitado
        )
        self.download_button_compare.grid(row=5, column=0, padx=20, pady=(5, 20), sticky="ew")

        # 4. Área de Log/Status
        ctk.CTkLabel(tab, text="Status e Log:", font=ctk.CTkFont(size=14, weight="bold")).grid(row=6, column=0, padx=20, pady=(10, 0), sticky="w")
        self.log_textbox_compare = ctk.CTkTextbox(tab, width=600, height=150)
        self.log_textbox_compare.grid(row=7, column=0, padx=20, pady=(5, 20), sticky="nsew")
        self.log_textbox_compare.insert("end", "Pronto para iniciar a comparação de preços. Certifique-se de que o arquivo contém as colunas de preços necessárias.\n")


    def _select_file_compare(self):
        """Abre a caixa de diálogo para selecionar o arquivo de entrada da comparação."""
        file_path = filedialog.askopenfilename(
            title="Selecione o arquivo Excel para comparação",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
        )
        if file_path:
            self.input_file_path_compare = file_path
            self.file_entry_compare.delete(0, ctk.END)
            self.file_entry_compare.insert(0, os.path.basename(file_path))

    def _download_comparison_file(self):
        """
        Abre o arquivo de comparação no sistema operacional.
        Usa os.startfile para Windows e subprocess para Linux/macOS.
        """
        if self.output_file_path_compare and os.path.exists(self.output_file_path_compare):
            try:
                if sys.platform.startswith('win'):
                    # Windows
                    os.startfile(self.output_file_path_compare)
                elif sys.platform == "darwin":
                    # macOS
                    subprocess.call(['open', self.output_file_path_compare]) 
                else:
                    # Linux (Usa xdg-open como fallback genérico)
                    subprocess.call(['xdg-open', self.output_file_path_compare])
            except Exception as e:
                messagebox.showerror(
                    "Erro ao Abrir Arquivo", 
                    f"Não foi possível abrir o arquivo automaticamente.\nErro: {e}\nPor favor, acesse-o em: {self.output_file_path_compare}"
                )
        else:
            messagebox.showerror("Arquivo Não Encontrado", "O caminho do arquivo de saída não foi registrado ou o arquivo não existe mais.")


# --- EXECUÇÃO DO APLICATIVO ---
if __name__ == "__main__":
    app = MainApp()
    app.mainloop()