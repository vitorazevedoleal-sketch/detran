"""
Script de Automação - Consulta de Multas DETRAN RS
Empresa: RGS ENGENHARIA S.A.
Desenvolvido para consulta semanal automatizada
"""

import os
import json
import time
from datetime import datetime
from pathlib import Path
import logging

# Selenium imports
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import TimeoutException, NoSuchElementException

# Data handling
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# Email
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

class DetranRSAutomation:
    """
    Classe para automação de consulta de multas no DETRAN RS
    """
    
    def __init__(self, config_file='config.json'):
        """Inicializa a automação com configurações"""
        self.config = self.load_config(config_file)
        self.setup_logging()
        self.driver = None
        self.wait = None
        
    def load_config(self, config_file):
        """Carrega configurações do arquivo JSON"""
        if os.path.exists(config_file):
            with open(config_file, 'r', encoding='utf-8') as f:
                return json.load(f)
        else:
            # Configuração padrão
            default_config = {
                "empresa": {
                    "cnpj": "19368227000112",
                    "nome": "RGS ENGENHARIA S.A. - EM RECUPERACAO JUDICIAL"
                },
                "detran": {
                    "url_base": "https://pcsdetran.rs.gov.br",
                    "url_infracoes": "https://pcsdetran.rs.gov.br/empresas-vinculadas/lista-infracoes"
                },
                "certificado": {
                    "caminho": "",
                    "senha": ""
                },
                "chrome": {
                    "driver_path": "",
                    "headless": False,
                    "download_path": "./downloads"
                },
                "excel": {
                    "output_path": "./relatorios",
                    "arquivo_padrao": "multas_detran_rs_{data}.xlsx"
                },
                "email": {
                    "ativo": False,
                    "smtp_server": "smtp.gmail.com",
                    "smtp_port": 587,
                    "remetente": "",
                    "senha": "",
                    "destinatarios": []
                },
                "log": {
                    "nivel": "INFO",
                    "arquivo": "detran_automation.log"
                }
            }
            
            with open(config_file, 'w', encoding='utf-8') as f:
                json.dump(default_config, f, indent=4, ensure_ascii=False)
            
            return default_config
    
    def setup_logging(self):
        """Configura sistema de logs"""
        log_level = getattr(logging, self.config['log']['nivel'])
        logging.basicConfig(
            level=log_level,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(self.config['log']['arquivo'], encoding='utf-8'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        self.logger.info("=" * 70)
        self.logger.info("Iniciando automação DETRAN RS")
        self.logger.info("=" * 70)
    
    def setup_chrome_driver(self):
        """Configura o Chrome WebDriver"""
        self.logger.info("Configurando Chrome WebDriver...")
        
        chrome_options = Options()
        
        # Configurações de download
        download_path = os.path.abspath(self.config['chrome']['download_path'])
        os.makedirs(download_path, exist_ok=True)
        
        prefs = {
            "download.default_directory": download_path,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
            "profile.default_content_settings.popups": 0
        }
        chrome_options.add_experimental_option("prefs", prefs)
        
        # Configurações gerais
        if self.config['chrome']['headless']:
            chrome_options.add_argument('--headless')
        
        chrome_options.add_argument('--no-sandbox')
        chrome_options.add_argument('--disable-dev-shm-usage')
        chrome_options.add_argument('--disable-blink-features=AutomationControlled')
        chrome_options.add_argument('--start-maximized')
        chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
        chrome_options.add_experimental_option('useAutomationExtension', False)
        
        # Inicializa o driver
        if self.config['chrome']['driver_path']:
            service = Service(self.config['chrome']['driver_path'])
            self.driver = webdriver.Chrome(service=service, options=chrome_options)
        else:
            self.driver = webdriver.Chrome(options=chrome_options)
        
        self.wait = WebDriverWait(self.driver, 30)
        self.logger.info("Chrome WebDriver configurado com sucesso!")
    
    def login_govbr_manual(self):
        """
        Aguarda login manual no Gov.br
        IMPORTANTE: Como você usa certificado A1, o login deve ser feito manualmente
        """
        self.logger.info("Acessando portal DETRAN RS...")
        url_infracoes = f"{self.config['detran']['url_infracoes']}/{self.config['empresa']['cnpj']}"
        url_infracoes += f"?nomeEmpresa={self.config['empresa']['nome'].replace(' ', '%20')}&contabiliza=true"
        
        self.driver.get(url_infracoes)
        
        self.logger.warning("=" * 70)
        self.logger.warning("ATENÇÃO: Faça o login manualmente no Gov.br")
        self.logger.warning("1. Clique em 'Entrar com gov.br'")
        self.logger.warning("2. Selecione certificado digital A1")
        self.logger.warning("3. Complete a autenticação")
        self.logger.warning("=" * 70)
        
        print("\n" + "=" * 70)
        print("AGUARDANDO LOGIN MANUAL...")
        print("Por favor, faça login no Gov.br e navegue até a página de infrações")
        print("=" * 70)
        
        # Aguarda até que a página de infrações seja carregada
        tentativas = 0
        max_tentativas = 60  # 5 minutos (60 x 5 segundos)
        
        while tentativas < max_tentativas:
            try:
                # Verifica se está na página de infrações (ajustar seletor conforme necessário)
                if "lista-infracoes" in self.driver.current_url or "empresas-vinculadas" in self.driver.current_url:
                    self.logger.info("Login detectado! Continuando...")
                    time.sleep(3)  # Aguarda página carregar completamente
                    return True
            except:
                pass
            
            time.sleep(5)
            tentativas += 1
            
            if tentativas % 6 == 0:  # A cada 30 segundos
                print(f"Aguardando login... ({tentativas * 5}s decorridos)")
        
        self.logger.error("Timeout: Login não foi completado em 5 minutos")
        return False
    
    def extrair_dados_infracoes(self):
        """
        Extrai dados das infrações da página
        """
        self.logger.info("Extraindo dados das infrações...")
        
        try:
            # Aguarda a tabela carregar
            time.sleep(5)
            
            # Captura o HTML da página
            page_source = self.driver.page_source
            
            # Tenta diferentes estratégias de extração
            infracoes = []
            
            # Estratégia 1: Usar pandas para ler tabelas HTML
            try:
                dfs = pd.read_html(page_source)
                if dfs:
                    self.logger.info(f"Encontradas {len(dfs)} tabelas na página")
                    for idx, df in enumerate(dfs):
                        self.logger.info(f"Tabela {idx + 1}: {df.shape[0]} linhas x {df.shape[1]} colunas")
                        if df.shape[0] > 0:
                            infracoes.append(df)
            except Exception as e:
                self.logger.warning(f"Erro ao ler tabelas com pandas: {e}")
            
            # Estratégia 2: Procurar por elementos específicos
            try:
                # Procura por linhas de tabela
                linhas = self.driver.find_elements(By.TAG_NAME, "tr")
                self.logger.info(f"Encontradas {len(linhas)} linhas (<tr>) na página")
                
                # Procura por cards ou divs com dados
                cards = self.driver.find_elements(By.CLASS_NAME, "card")
                if cards:
                    self.logger.info(f"Encontrados {len(cards)} cards na página")
                
            except Exception as e:
                self.logger.warning(f"Erro ao procurar elementos: {e}")
            
            # Salva screenshot para análise
            screenshot_path = f"./screenshots/detran_page_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
            os.makedirs("./screenshots", exist_ok=True)
            self.driver.save_screenshot(screenshot_path)
            self.logger.info(f"Screenshot salvo em: {screenshot_path}")
            
            # Salva HTML para análise
            html_path = f"./html_debug/detran_page_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html"
            os.makedirs("./html_debug", exist_ok=True)
            with open(html_path, 'w', encoding='utf-8') as f:
                f.write(page_source)
            self.logger.info(f"HTML salvo em: {html_path}")
            
            return infracoes
            
        except Exception as e:
            self.logger.error(f"Erro ao extrair dados: {e}")
            return []
    
    def processar_dados(self, dados_brutos):
        """
        Processa e formata os dados extraídos
        """
        self.logger.info("Processando dados extraídos...")
        
        if not dados_brutos:
            self.logger.warning("Nenhum dado para processar")
            return None
        
        # Se recebeu lista de DataFrames do pandas
        if isinstance(dados_brutos, list) and len(dados_brutos) > 0:
            # Usa o primeiro DataFrame com dados
            for df in dados_brutos:
                if df.shape[0] > 0:
                    self.logger.info(f"Processando DataFrame com {df.shape[0]} registros")
                    return df
        
        return None
    
    def salvar_excel(self, df, tipo='completo'):
        """
        Salva dados em arquivo Excel formatado
        """
        if df is None or df.empty:
            self.logger.warning("Nenhum dado para salvar no Excel")
            return None
        
        self.logger.info(f"Salvando dados em Excel ({tipo})...")
        
        # Prepara diretório
        output_path = self.config['excel']['output_path']
        os.makedirs(output_path, exist_ok=True)
        
        # Nome do arquivo
        data_hoje = datetime.now().strftime('%Y%m%d')
        hora_hoje = datetime.now().strftime('%H%M%S')
        nome_arquivo = self.config['excel']['arquivo_padrao'].format(data=data_hoje)
        caminho_completo = os.path.join(output_path, nome_arquivo)
        
        # Adiciona timestamp se arquivo já existe
        if os.path.exists(caminho_completo):
            nome_arquivo = f"multas_detran_rs_{data_hoje}_{hora_hoje}.xlsx"
            caminho_completo = os.path.join(output_path, nome_arquivo)
        
        try:
            # Salva Excel básico
            df.to_excel(caminho_completo, index=False, sheet_name='Infrações')
            
            # Formata o Excel
            wb = load_workbook(caminho_completo)
            ws = wb['Infrações']
            
            # Estilo do cabeçalho
            header_fill = PatternFill(start_color="0066CC", end_color="0066CC", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF", size=12)
            
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Ajusta largura das colunas
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(cell.value)
                    except:
                        pass
                
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            # Adiciona informações do relatório
            ws_info = wb.create_sheet('Informações')
            info_data = [
                ['Relatório de Infrações - DETRAN RS', ''],
                ['', ''],
                ['Empresa:', self.config['empresa']['nome']],
                ['CNPJ:', self.config['empresa']['cnpj']],
                ['Data da Consulta:', datetime.now().strftime('%d/%m/%Y %H:%M:%S')],
                ['Total de Registros:', len(df)],
                ['', ''],
                ['Gerado automaticamente por:', 'Sistema de Automação DETRAN RS']
            ]
            
            for row_idx, row_data in enumerate(info_data, start=1):
                for col_idx, value in enumerate(row_data, start=1):
                    cell = ws_info.cell(row=row_idx, column=col_idx, value=value)
                    if col_idx == 1:
                        cell.font = Font(bold=True)
            
            wb.save(caminho_completo)
            wb.close()
            
            self.logger.info(f"Excel salvo com sucesso: {caminho_completo}")
            return caminho_completo
            
        except Exception as e:
            self.logger.error(f"Erro ao salvar Excel: {e}")
            return None
    
    def enviar_email(self, arquivo_excel=None):
        """
        Envia email com relatório
        """
        if not self.config['email']['ativo']:
            self.logger.info("Envio de email está desabilitado")
            return
        
        if not arquivo_excel or not os.path.exists(arquivo_excel):
            self.logger.warning("Arquivo Excel não encontrado para envio")
            return
        
        self.logger.info("Preparando email...")
        
        try:
            msg = MIMEMultipart()
            msg['From'] = self.config['email']['remetente']
            msg['To'] = ', '.join(self.config['email']['destinatarios'])
            msg['Subject'] = f"Relatório Semanal de Multas DETRAN RS - {datetime.now().strftime('%d/%m/%Y')}"
            
            # Corpo do email
            corpo = f"""
            <html>
            <body style="font-family: Arial, sans-serif;">
                <h2 style="color: #0066CC;">Relatório de Infrações - DETRAN RS</h2>
                
                <p><strong>Empresa:</strong> {self.config['empresa']['nome']}</p>
                <p><strong>CNPJ:</strong> {self.config['empresa']['cnpj']}</p>
                <p><strong>Data:</strong> {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}</p>
                
                <hr>
                
                <p>Segue em anexo o relatório de infrações consultado automaticamente.</p>
                
                <p style="color: #666; font-size: 12px;">
                    <em>Este é um email automático gerado pelo sistema de consulta DETRAN RS.</em>
                </p>
            </body>
            </html>
            """
            
            msg.attach(MIMEText(corpo, 'html'))
            
            # Anexa o arquivo
            with open(arquivo_excel, 'rb') as f:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header('Content-Disposition', f'attachment; filename={os.path.basename(arquivo_excel)}')
                msg.attach(part)
            
            # Envia
            server = smtplib.SMTP(self.config['email']['smtp_server'], self.config['email']['smtp_port'])
            server.starttls()
            server.login(self.config['email']['remetente'], self.config['email']['senha'])
            server.send_message(msg)
            server.quit()
            
            self.logger.info("Email enviado com sucesso!")
            
        except Exception as e:
            self.logger.error(f"Erro ao enviar email: {e}")
    
    def executar(self):
        """
        Executa o processo completo de automação
        """
        arquivo_excel = None
        
        try:
            # 1. Configurar navegador
            self.setup_chrome_driver()
            
            # 2. Login (manual com certificado A1)
            if not self.login_govbr_manual():
                self.logger.error("Falha no login")
                return False
            
            # 3. Extrair dados
            dados_brutos = self.extrair_dados_infracoes()
            
            # 4. Processar dados
            df_processado = self.processar_dados(dados_brutos)
            
            # 5. Salvar Excel
            if df_processado is not None:
                arquivo_excel = self.salvar_excel(df_processado)
            
            # 6. Enviar email
            if arquivo_excel:
                self.enviar_email(arquivo_excel)
            
            self.logger.info("=" * 70)
            self.logger.info("Execução concluída com sucesso!")
            self.logger.info("=" * 70)
            
            return True
            
        except Exception as e:
            self.logger.error(f"Erro durante execução: {e}", exc_info=True)
            return False
            
        finally:
            if self.driver:
                self.logger.info("Fechando navegador...")
                time.sleep(2)
                self.driver.quit()


def main():
    """Função principal"""
    print("""
    ╔══════════════════════════════════════════════════════════════╗
    ║     AUTOMAÇÃO DE CONSULTA DE MULTAS - DETRAN RS             ║
    ║                                                              ║
    ║     Empresa: RGS ENGENHARIA S.A.                            ║
    ║     Versão: 1.0                                             ║
    ╚══════════════════════════════════════════════════════════════╝
    """)
    
    automation = DetranRSAutomation()
    automation.executar()


if __name__ == "__main__":
    main()
