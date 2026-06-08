import os
import sys
import time
import random
import subprocess
import threading
import pandas as pd
from datetime import datetime
import customtkinter as ctk

# Importações do Playwright
from playwright.sync_api import sync_playwright

# ==============================================================================
# 1. INTERFACE VISUAL AVANÇADA (CUSTOMTKINTER)
# ==============================================================================
ctk.set_appearance_mode("System")  
ctk.set_default_color_theme("blue") 

class AppControle(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        self.title("Gerenciador de Automação DAS-PGMEI")
        self.geometry("750x650")
        self.resizable(False, False)
        
        # Variáveis de Controle
        self.caminho_excel = ""
        self.valor_pa_procurado = ""
        self.navegador_pronto = False
        
        self.mapa_meses = {
            "Janeiro": "01", "Fevereiro": "02", "Março": "03", "Abril": "04",
            "Maio": "05", "Junho": "06", "Julho": "07", "Agosto": "08",
            "Setembro": "09", "Outubro": "10", "Novembro": "11", "Dezembro": "12"
        }

        # --- PAINEL SUPERIOR: INSTRUÇÕES REGRAS ---
        self.frame_info = ctk.CTkFrame(self, corner_radius=10)
        self.frame_info.pack(pady=15, padx=20, fill="x")
        
        texto_instrucoes = (
            "💡 REGRAS DE FUNCIONAMENTO & REQUISITOS:\n"
            "1. Planilha Excel: O arquivo .xlsx selecionado DEVE conter uma coluna nomeada exatamente como 'CNPJ'.\n"
            "2. Sequência: Clique no botão azul para abrir o Chrome. Configure o Ano/Mês, selecione seu arquivo e rode.\n"
            "3. Segurança: O robô utiliza preenchimento direto estável e delays calculados para reduzir riscos de hCaptcha."
        )
        self.label_info = ctk.CTkLabel(self.frame_info, text=texto_instrucoes, justify="left", font=ctk.CTkFont(size=12))
        self.label_info.pack(pady=10, padx=15)

        # --- PAINEL CENTRAL: CONFIGURAÇÕES E ARQUIVO ---
        self.frame_config = ctk.CTkFrame(self, corner_radius=10)
        self.frame_config.pack(pady=10, padx=20, fill="x")

        # Configuração de Data
        self.label_ano = ctk.CTkLabel(self.frame_config, text="Ano Calendário:")
        self.label_ano.grid(row=0, column=0, padx=15, pady=10, sticky="w")
        self.entry_ano = ctk.CTkEntry(self.frame_config, placeholder_text="2026", width=100)
        self.entry_ano.insert(0, "2026")
        self.entry_ano.grid(row=0, column=1, padx=5, pady=10, sticky="w")

        self.label_mes = ctk.CTkLabel(self.frame_config, text="Mês Alvo:")
        self.label_mes.grid(row=0, column=2, padx=20, pady=10, sticky="w")
        self.combo_mes = ctk.CTkComboBox(self.frame_config, values=list(self.mapa_meses.keys()), width=130)
        self.combo_mes.set("Junho")
        self.combo_mes.grid(row=0, column=3, padx=5, pady=10, sticky="w")

        # Seleção de Arquivo Excel
        self.btn_selecionar_excel = ctk.CTkButton(self.frame_config, text="Selecionar Planilha Excel", command=self.buscar_arquivo_excel, fg_color="#e67e22", hover_color="#d35400")
        self.btn_selecionar_excel.grid(row=1, column=0, columnspan=2, padx=15, pady=15, sticky="w")
        
        self.label_nome_arquivo = ctk.CTkLabel(self.frame_config, text="Nenhum arquivo selecionado...", text_color="gray", font=ctk.CTkFont(slant="italic"))
        self.label_nome_arquivo.grid(row=1, column=2, columnspan=2, padx=5, pady=15, sticky="w")

        # --- PAINEL DE BOTÕES DE AÇÃO ---
        self.frame_acoes = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_acoes.pack(pady=10, padx=20, fill="x")

        self.btn_abrir_navegador = ctk.CTkButton(self.frame_acoes, text="1. Abrir Navegador Dev", command=self.acao_abrir_navegador, fg_color="#2b7de9", hover_color="#1859b3", width=220, height=35)
        self.btn_abrir_navegador.pack(side="left", padx=10)

        self.btn_rodar = ctk.CTkButton(self.frame_acoes, text="2. Rodar Automação", command=self.iniciar_thread_automacao, fg_color="green", hover_color="darkgreen", state="disabled", width=220, height=35)
        self.btn_rodar.pack(side="right", padx=10)

        # --- PAINEL INFERIOR: CONSOLE EM TEMPO REAL ---
        self.label_console = ctk.CTkLabel(self, text="Console de Acompanhamento em Tempo Real:", font=ctk.CTkFont(weight="bold"))
        self.label_console.pack(pady=(15, 2), padx=20, anchor="w")
        
        self.txt_console = ctk.CTkTextbox(self, height=220, font=ctk.CTkFont(family="Consolas", size=12))
        self.txt_console.pack(pady=5, padx=20, fill="x")
        self.log_console("[SISTEMA] Painel iniciado. Aguardando configurações...")

    def log_console(self, texto):
        """ Função segura para injetar linhas com timestamp dentro do console visual """
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.txt_console.insert("end", f"[{timestamp}] {texto}\n")
        self.txt_console.see("end")

    def buscar_arquivo_excel(self):
        file_path = ctk.filedialog.askopenfilename(filetypes=[("Arquivos Excel", "*.xlsx")])
        if file_path:
            self.caminho_excel = file_path
            nome_limpo = os.path.basename(file_path)
            self.label_nome_arquivo.configure(text=nome_limpo, text_color="white", font=ctk.CTkFont(slant="normal", weight="bold"))
            self.log_console(f"Planilha carregada: {nome_limpo}")

    def acao_abrir_navegador(self):
        chrome_cmd = r'C:\Program Files\Google\Chrome\Application\chrome.exe'
        user_dir = r'C:\ChromeDevSession'
        cmd = f'"{chrome_cmd}" --remote-debugging-port=9222 --user-data-dir="{user_dir}"'
        
        try:
            subprocess.Popen(cmd, shell=True)
            self.log_console("Instância dedicada do Chrome disparada na porta 9222.")
            self.btn_rodar.configure(state="normal")
            self.btn_abrir_navegador.configure(text="Navegador Conectado", fg_color="#4a4a4a", state="disabled")
            self.navegador_pronto = True
        except Exception as e:
            self.log_console(f"Erro ao abrir navegador: {e}")

    def iniciar_thread_automacao(self):
        """ Trava a interface e joga o Playwright em uma Thread paralela pro Tkinter não congelar """
        ano = self.entry_ano.get().strip()
        mes_nome = self.combo_mes.get()
        
        if not ano or len(ano) != 4 or not ano.isdigit():
            self.log_console("[ALERTA] Insira um ano válido (4 dígitos).")
            return
        if not self.caminho_excel:
            self.log_console("[ALERTA] Por favor, selecione seu arquivo Excel (.xlsx) primeiro.")
            return
            
        self.valor_pa_procurado = f"{ano}{self.mapa_meses[mes_nome]}"
        
        # Bloqueia re-cliques durante a esteira
        self.btn_rodar.configure(state="disabled", text="Processando Lote...")
        self.btn_selecionar_excel.configure(state="disabled")
        
        # Dispara thread de execução
        threading.Thread(target=self.orquestrador_automacao, daemon=True).start()

    def orquestrador_automacao(self):
        """ Gerenciador executor do Playwright """
        self.log_console(f"Iniciando varredura para o período: {self.valor_pa_procurado}")
        pasta_final_downloads = criar_pasta_download()
        self.log_console(f"Pasta de destino do lote: {os.path.basename(pasta_final_downloads)}")
        
        try:
            df = pd.read_excel(self.caminho_excel)
            if 'CNPJ' not in df.columns:
                self.log_console("[ERRO CRÍTICO] Coluna 'CNPJ' não encontrada! Verifique o cabeçalho.")
                self.resetar_botoes()
                return
        except Exception as e:
            self.log_console(f"[ERRO] Falha ao abrir a planilha Excel: {e}")
            self.resetar_botoes()
            return

        total_linhas = len(df)
        self.log_console(f"Total de registros identificados para processar: {total_linhas}")
        
        with sync_playwright() as p:
            try:
                browser = p.chromium.connect_over_cdp("http://127.0.0.1:9222")
                default_context = browser.contexts[0]
                page = default_context.pages[0] if default_context.pages else default_context.new_page()
                
                resultados = []
                for index, row in df.iterrows():
                    # IMPRIME NO CONSOLE VISUAL A LINHA ATUAL DE QUANTAS FALTA
                    numero_linha_atual = index + 1
                    self.log_console(f"📊 MONITOR: Processando linha {numero_linha_atual} de {total_linhas}...")
                    
                    status_linha = buscar_e_processar(page, row, self.valor_pa_procurado, pasta_final_downloads, self.log_console)
                    
                    resultados.append({
                        "Linha": numero_linha_atual, 
                        "CNPJ": row['CNPJ'], 
                        "Status": status_linha
                    })
                    time.sleep(3)
                    
                # Exporta logs finais
                pd.DataFrame(resultados).to_excel("Log_Final.xlsx", index=False)
                self.log_console("🏆 Lote concluído com sucesso! Relatório gerado em 'Log_Final.xlsx'.")
                
            except Exception as e:
                self.log_console(f"[ERRO CRÍTICO] Queda de comunicação com motor Chromium: {e}")
                
        self.resetar_botoes()

    def resetar_botoes(self):
        self.btn_rodar.configure(state="normal", text="2. Rodar Automação")
        self.btn_selecionar_excel.configure(state="normal")


# ==============================================================================
# 2. FUNÇÕES COMPLEMENTARES DE SUPORTE
# ==============================================================================
def ajustar_caminho_cnpj(row):
    val_cru = row['CNPJ']
    if pd.api.types.is_number(val_cru):
        cnpj_str = "{:.0f}".format(val_cru)
    else:
        cnpj_str = str(val_cru).strip().split('.')[0]
    cnpj_limpo = ''.join(filter(str.isdigit, cnpj_str))
    return cnpj_limpo.zfill(14)

def criar_pasta_download():
    data_hora_atual = datetime.now().strftime("%Y-%m-%d_%H-%M")
    pasta_downloads_padrao = os.path.join(os.path.expanduser("~"), "Downloads")
    nome_da_nova_pasta = f"DAS_BOT({data_hora_atual})"
    caminho_da_nova_pasta = os.path.join(pasta_downloads_padrao, nome_da_nova_pasta)
    if not os.path.exists(caminho_da_nova_pasta):
        os.makedirs(caminho_da_nova_pasta)
    return caminho_da_nova_pasta

def buscar_e_processar(page, row, valor_pa_alvo, pasta_destino, log_func):
    cnpj_cliente = ajustar_caminho_cnpj(row)
    log_func(f"CNPJ em execução: {cnpj_cliente}")
    
    if len(cnpj_cliente) != 14:
        log_func(f"[AVISO] CNPJ inválido ignorado (Tamanho incorreto: {len(cnpj_cliente)})")
        return "Erro - CNPJ inválido"
        
    try:
        page.goto("https://www8.receita.fazenda.gov.br/simplesnacional/aplicacoes/atspo/pgmei.app/identificacao")
        page.wait_for_timeout(2000)
        
        page.click("#cnpj")
        page.fill("#cnpj", cnpj_cliente)
        page.wait_for_timeout(2000)
        
        page.click("#continuar")
        page.wait_for_timeout(2000)
        
        page.click("text=Emitir Guia de Pagamento (DAS)")
        page.wait_for_timeout(2000)
        
        page.click("button[data-id='anoCalendarioSelect']")
        page.wait_for_timeout(1500)
        
        ano_alvo = valor_pa_alvo[:4]
        page.click(f"div.dropdown-menu.open ul.dropdown-menu.inner li a:has-text('{ano_alvo}')")
        page.wait_for_timeout(1500)
        
        page.click("button[type='submit']:has-text('Ok')")
        page.wait_for_timeout(2000)
        
        page.click(f"input.paSelecionado[value='{valor_pa_alvo}']")
        page.wait_for_timeout(2000)
        
        page.click("#btnEmitirDas")
        page.wait_for_timeout(2000)
        
        log_func("Capturando canal de download binário do PDF...")
        with page.expect_download() as download_info:
            page.click("a:has-text('Imprimir/Visualizar PDF')")
            
        download = download_info.value
        nome_arquivo = f"DAS_{cnpj_cliente}_{valor_pa_alvo}.pdf"
        caminho_final = os.path.join(pasta_destino, nome_arquivo)
        
        download.save_as(caminho_final)
        log_func("Documento DAS baixado e armazenado com sucesso.")
        return "Sucesso - Emitido e Baixado"
        
    except Exception as e:
        log_func(f"[FALHA] Não foi possível concluir o CNPJ: {e}")
        return f"Erro: {str(e)}"

# ==============================================================================
# 3. DISPARADOR DE EXECUÇÃO
# ==============================================================================
if __name__ == "__main__":
    app = AppControle()
    app.mainloop()