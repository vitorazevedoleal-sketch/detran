"""
Script de Automação DETRAN RS - Versão 2.0 Otimizada
Fluxo completo: Login → Minhas Empresas → RGS → Infrações → Extrair Detalhes
Desenvolvido especificamente para RGS ENGENHARIA S.A.
"""

import os
import json
import time
import re
from datetime import datetime, timedelta
from pathlib import Path
import logging

# Selenium imports
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.common.exceptions import TimeoutException, NoSuchElementException, ElementClickInterceptedException

# Data handling
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

class DetranRSAutomationV2:
    """
    Automação completa do fluxo DETRAN RS para consulta de infrações
    """
    
    def __init__(self, config_file='config.json'):
        """Inicializa a automação"""
        self.config = self.load_config(config_file)
        self.setup_logging()
        self.driver = None
        self.wait = None
        self.infracoes_detalhadas = []
        
    def load_config(self, config_file):
        """Carrega configurações"""
        if os.path.exists(config_file):
            with open(config_file, 'r', encoding='utf-8') as f:
                return json.load(f)
        else:
            # Configuração padrão otimizada
            default_config = {
                "empresa": {
                    "cnpj": "19368227000112",
                    "nome": "RGS ENGENHARIA S.A. - EM RECUPERACAO JUDICIAL",
                    "nome_curto": "RGS ENGENHARIA"
                },
                "detran": {
                    "url_base": "https://pcsdetran.rs.gov.br",
                    "url_minhas_empresas": "https://pcsdetran.rs.gov.br/empresas-vinculadas"
                },
                "consulta": {
                    "dias_retroativos": 365,
                    "filtro_tipo": "Todas",
                    "timeout_login": 300,
                    "timeout_pagina": 30,
                    "delay_entre_cliques": 2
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
        self.logger.info("=" * 80)
        self.logger.info("DETRAN RS - Automação de Consulta de Infrações v2.0")
        self.logger.info("=" * 80)
    
    def setup_chrome_driver(self):
        """Configura Chrome WebDriver"""
        self.logger.info("Configurando Chrome WebDriver...")
        
        chrome_options = Options()
        
        # Configurações de download
        download_path = os.path.abspath(self.config['chrome']['download_path'])
        os.makedirs(download_path, exist_ok=True)
        
        prefs = {
            "download.default_directory": download_path,
            "download.prompt_for_download": False,
            "profile.default_content_settings.popups": 0
        }
        chrome_options.add_experimental_option("prefs", prefs)
        
        # Configurações gerais
        if self.config['chrome']['headless']:
            chrome_options.add_argument('--headless')
        
        chrome_options.add_argument('--no-sandbox')
        chrome_options.add_argument('--disable-dev-shm-usage')
        chrome_options.add_argument('--start-maximized')
        chrome_options.add_argument('--disable-blink-features=AutomationControlled')
        chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
        chrome_options.add_experimental_option('useAutomationExtension', False)
        
        # User agent
        chrome_options.add_argument('user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
        
        # Inicializa driver
        try:
            if self.config['chrome']['driver_path']:
                service = Service(self.config['chrome']['driver_path'])
                self.driver = webdriver.Chrome(service=service, options=chrome_options)
            else:
                self.driver = webdriver.Chrome(options=chrome_options)
        except Exception as e:
            self.logger.error(f"Erro ao inicializar Chrome: {e}")
            self.logger.info("Tentando com webdriver-manager...")
            from selenium.webdriver.chrome.service import Service as ChromeService
            from webdriver_manager.chrome import ChromeDriverManager
            self.driver = webdriver.Chrome(service=ChromeService(ChromeDriverManager().install()), options=chrome_options)
        
        self.wait = WebDriverWait(self.driver, self.config['consulta']['timeout_pagina'])
        self.logger.info("Chrome WebDriver configurado!")
    
    def aguardar_login(self):
        """
        Aguarda login manual via Gov.br com certificado A1
        """
        self.logger.info("Acessando portal DETRAN RS...")
        self.driver.get(self.config['detran']['url_base'])
        
        print("\n" + "=" * 80)
        print("╔" + "=" * 78 + "╗")
        print("║" + " " * 20 + "AGUARDANDO LOGIN MANUAL" + " " * 35 + "║")
        print("╚" + "=" * 78 + "╝")
        print("\nPor favor, faça o login:")
        print("1. Clique em 'Entrar gov.br'")
        print("2. Selecione seu certificado digital A1")
        print("3. Complete a autenticação")
        print("\n⏳ O script continuará automaticamente após o login...")
        print("=" * 80 + "\n")
        
        # Aguarda até que o login seja completado
        timeout = self.config['consulta']['timeout_login']
        inicio = time.time()
        
        while (time.time() - inicio) < timeout:
            try:
                # Verifica se está logado procurando elementos típicos da área logada
                self.driver.find_element(By.LINK_TEXT, "Minhas Empresas")
                self.logger.info("✅ Login detectado com sucesso!")
                time.sleep(3)
                return True
            except NoSuchElementException:
                pass
            
            # Verifica se está na página inicial logada
            if "pcsdetran.rs.gov.br" in self.driver.current_url and "Perfil" in self.driver.page_source:
                self.logger.info("✅ Login detectado!")
                time.sleep(3)
                return True
            
            time.sleep(3)
            elapsed = int(time.time() - inicio)
            
            if elapsed % 30 == 0:
                print(f"⏳ Aguardando login... ({elapsed}s / {timeout}s)")
        
        self.logger.error("❌ Timeout: Login não completado")
        return False
    
    def navegar_minhas_empresas(self):
        """
        Navega até 'Minhas Empresas'
        """
        self.logger.info("Navegando para 'Minhas Empresas'...")
        
        try:
            # Clica em "Minhas Empresas"
            link_empresas = self.wait.until(
                EC.element_to_be_clickable((By.LINK_TEXT, "Minhas Empresas"))
            )
            link_empresas.click()
            self.logger.info("✅ Clicou em 'Minhas Empresas'")
            time.sleep(self.config['consulta']['delay_entre_cliques'])
            return True
            
        except TimeoutException:
            self.logger.error("❌ Não encontrou 'Minhas Empresas'")
            return False
    
    def selecionar_empresa_rgs(self):
        """
        Seleciona a empresa RGS ENGENHARIA
        """
        self.logger.info("Procurando empresa RGS ENGENHARIA...")
        
        try:
            # Aguarda a página carregar
            time.sleep(3)
            
            # Procura pelo botão "Abrir área da empresa" da RGS
            # Estratégia 1: Procurar pelo CNPJ
            elementos = self.driver.find_elements(By.XPATH, "//*[contains(text(), '19.368.227/0001-12')]")
            
            if elementos:
                self.logger.info("✅ Empresa RGS encontrada pelo CNPJ")
                # Procura o botão próximo ao CNPJ
                try:
                    botao_abrir = self.driver.find_element(
                        By.XPATH, 
                        "//button[contains(text(), 'Abrir área da empresa') or contains(@class, 'empresa')]"
                    )
                    self.driver.execute_script("arguments[0].scrollIntoView(true);", botao_abrir)
                    time.sleep(1)
                    botao_abrir.click()
                    self.logger.info("✅ Clicou em 'Abrir área da empresa'")
                    time.sleep(self.config['consulta']['delay_entre_cliques'])
                    return True
                except:
                    pass
            
            # Estratégia 2: Procurar pelo nome
            elementos_nome = self.driver.find_elements(By.XPATH, "//*[contains(text(), 'RGS ENGENHARIA')]")
            
            if elementos_nome:
                self.logger.info("✅ Empresa RGS encontrada pelo nome")
                # Clica no elemento pai que contém o botão
                parent = elementos_nome[0].find_element(By.XPATH, "./ancestor::*[contains(@class, 'card') or contains(@class, 'empresa')]")
                botao = parent.find_element(By.TAG_NAME, "button")
                self.driver.execute_script("arguments[0].scrollIntoView(true);", botao)
                time.sleep(1)
                botao.click()
                self.logger.info("✅ Clicou no botão da empresa")
                time.sleep(self.config['consulta']['delay_entre_cliques'])
                return True
            
            # Estratégia 3: Procurar todos os botões e clicar no primeiro
            botoes = self.driver.find_elements(By.XPATH, "//button[contains(text(), 'Abrir')]")
            if botoes:
                self.logger.warning("⚠️ Clicando no primeiro botão encontrado")
                self.driver.execute_script("arguments[0].scrollIntoView(true);", botoes[0])
                time.sleep(1)
                botoes[0].click()
                time.sleep(self.config['consulta']['delay_entre_cliques'])
                return True
            
            self.logger.error("❌ Não encontrou botão para abrir a empresa")
            return False
            
        except Exception as e:
            self.logger.error(f"❌ Erro ao selecionar empresa: {e}")
            return False
    
    def acessar_filtro_infracoes(self):
        """
        Acessa a área de filtro de infrações
        """
        self.logger.info("Acessando filtro de infrações...")
        
        try:
            # Aguarda página carregar
            time.sleep(3)
            
            # Procura pelo card/botão de "Filtrar infrações"
            filtro = self.wait.until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Filtrar')] | //*[contains(text(), 'Filtrar infrações')]"))
            )
            self.driver.execute_script("arguments[0].scrollIntoView(true);", filtro)
            time.sleep(1)
            filtro.click()
            self.logger.info("✅ Clicou em 'Filtrar infrações'")
            time.sleep(self.config['consulta']['delay_entre_cliques'])
            return True
            
        except TimeoutException:
            self.logger.warning("⚠️ Botão 'Filtrar' não encontrado, tentando acessar diretamente")
            # Já pode estar na página de infrações
            if "infracoes" in self.driver.current_url.lower():
                self.logger.info("✅ Já está na página de infrações")
                return True
            return False
    
    def preencher_filtro_periodo(self):
        """
        Preenche o filtro de período (data de início e fim)
        """
        self.logger.info("Preenchendo filtro de período...")
        
        try:
            # Calcula datas
            data_fim = datetime.now()
            data_inicio = data_fim - timedelta(days=self.config['consulta']['dias_retroativos'])
            
            str_inicio = data_inicio.strftime("%d/%m/%Y")
            str_fim = data_fim.strftime("%d/%m/%Y")
            
            self.logger.info(f"Período: {str_inicio} até {str_fim}")
            
            # Aguarda os campos de data aparecerem
            time.sleep(2)
            
            # Campo de data inicial
            try:
                campo_data_inicio = self.driver.find_element(By.XPATH, "//input[@placeholder='dd/mm/aaaa' or contains(@name, 'dataInicio') or contains(@id, 'dataInicio')]")
                campo_data_inicio.clear()
                campo_data_inicio.send_keys(str_inicio)
                self.logger.info(f"✅ Data início preenchida: {str_inicio}")
                time.sleep(1)
            except Exception as e:
                self.logger.warning(f"⚠️ Não preencheu data início: {e}")
            
            # Campo de data final
            try:
                campos_data = self.driver.find_elements(By.XPATH, "//input[@placeholder='dd/mm/aaaa']")
                if len(campos_data) >= 2:
                    campo_data_fim = campos_data[1]
                    campo_data_fim.clear()
                    campo_data_fim.send_keys(str_fim)
                    self.logger.info(f"✅ Data fim preenchida: {str_fim}")
                    time.sleep(1)
            except Exception as e:
                self.logger.warning(f"⚠️ Não preencheu data fim: {e}")
            
            return True
            
        except Exception as e:
            self.logger.error(f"❌ Erro ao preencher período: {e}")
            return False
    
    def clicar_consultar(self):
        """
        Clica no botão 'Consultar' para aplicar o filtro
        """
        self.logger.info("Clicando em 'Consultar'...")
        
        try:
            botao_consultar = self.wait.until(
                EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Consultar')]"))
            )
            self.driver.execute_script("arguments[0].scrollIntoView(true);", botao_consultar)
            time.sleep(1)
            botao_consultar.click()
            self.logger.info("✅ Clicou em 'Consultar'")
            
            # Aguarda resultados carregarem
            time.sleep(5)
            return True
            
        except Exception as e:
            self.logger.error(f"❌ Erro ao clicar em Consultar: {e}")
            return False
    
    def extrair_lista_infracoes(self):
        """
        Extrai a lista de infrações (cards resumidos)
        """
        self.logger.info("Extraindo lista de infrações...")
        
        try:
            # Aguarda resultados carregarem
            time.sleep(3)
            
            # Procura pelos cards de infrações
            cards = self.driver.find_elements(By.XPATH, "//div[contains(@class, 'card') or contains(@class, 'infra')]")
            
            if not cards:
                # Tenta outra estratégia
                cards = self.driver.find_elements(By.XPATH, "//*[contains(text(), 'Placa')]//ancestor::div[contains(@class, 'card')]")
            
            self.logger.info(f"✅ Encontrados {len(cards)} cards de infrações")
            
            infracoes_resumo = []
            
            for idx, card in enumerate(cards, 1):
                try:
                    texto_card = card.text
                    
                    # Extrai informações básicas do card
                    placa_match = re.search(r'Placa\s+([A-Z]{3}\d{4}|[A-Z]{3}\d[A-Z]\d{2})', texto_card)
                    valor_match = re.search(r'R\$\s*([\d.,]+)', texto_card)
                    pontos_match = re.search(r'(\d+)\s*pontos', texto_card)
                    vencer_match = re.search(r'[Vv]encer|A\s+Vencer', texto_card)
                    
                    infracao = {
                        'index': idx,
                        'placa': placa_match.group(1) if placa_match else '',
                        'valor': valor_match.group(1) if valor_match else '',
                        'pontos': pontos_match.group(1) if pontos_match else '',
                        'situacao': 'A Vencer' if vencer_match else 'Vencida',
                        'card_element': card,
                        'texto_completo': texto_card
                    }
                    
                    infracoes_resumo.append(infracao)
                    
                except Exception as e:
                    self.logger.warning(f"⚠️ Erro ao processar card {idx}: {e}")
            
            self.logger.info(f"✅ Extraídos {len(infracoes_resumo)} resumos de infrações")
            return infracoes_resumo
            
        except Exception as e:
            self.logger.error(f"❌ Erro ao extrair lista: {e}")
            return []
    
    def extrair_detalhes_infracao(self, infracao_resumo):
        """
        Clica em 'Ver Detalhes' e extrai todas as informações da infração
        """
        self.logger.info(f"Extraindo detalhes da infração {infracao_resumo['index']}...")
        
        try:
            # Scroll até o card
            card = infracao_resumo['card_element']
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", card)
            time.sleep(1)
            
            # Procura o botão "Ver Detalhes"
            try:
                botao_detalhes = card.find_element(By.XPATH, ".//button[contains(text(), 'Ver Detalhes') or contains(text(), 'Detalhes')]")
            except:
                # Tenta procurar em todo o card
                botao_detalhes = self.driver.find_element(By.XPATH, "//button[contains(text(), 'Ver Detalhes')]")
            
            # Clica no botão
            try:
                botao_detalhes.click()
            except ElementClickInterceptedException:
                self.driver.execute_script("arguments[0].click();", botao_detalhes)
            
            self.logger.info("✅ Clicou em 'Ver Detalhes'")
            time.sleep(3)
            
            # Extrai todos os dados da página de detalhes
            page_text = self.driver.find_element(By.TAG_NAME, "body").text
            
            detalhes = {
                **infracao_resumo,  # Mantém dados do resumo
                'data_extracao': datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            }
            
            # IDENTIFICAÇÃO DA INFRAÇÃO
            if match := re.search(r'Infração ocorrida em:\s*(\d{2}/\d{2}/\d{4})\s+às\s+(\d{2}:\d{2})', page_text):
                detalhes['data_infracao'] = match.group(1)
                detalhes['hora_infracao'] = match.group(2)
            
            if match := re.search(r'Local:\s*(.+?)(?=\n|Município)', page_text):
                detalhes['local'] = match.group(1).strip()
            
            if match := re.search(r'Município:\s*(.+?)(?=\n)', page_text):
                detalhes['municipio'] = match.group(1).strip()
            
            if match := re.search(r'Infrator:\s*(.+?)(?=\n)', page_text):
                detalhes['infrator'] = match.group(1).strip()
            
            if match := re.search(r'Amparo Legal CTB Art\.?\s*(\d+)', page_text):
                detalhes['artigo_ctb'] = match.group(1)
            
            if match := re.search(r'Valor Original:\s*R\$\s*([\d.,]+)', page_text):
                detalhes['valor_original'] = match.group(1)
            
            # IDENTIFICAÇÃO DO VEÍCULO
            if match := re.search(r'Veículo marca/modelo:\s*(.+?)(?=\n)', page_text):
                detalhes['marca_modelo'] = match.group(1).strip()
            
            if match := re.search(r'Placa:\s*([A-Z]{3}\d{4}|[A-Z]{3}\d[A-Z]\d{2})', page_text):
                detalhes['placa_detalhada'] = match.group(1)
            
            if match := re.search(r'RENAVAM:\s*(\d+)', page_text):
                detalhes['renavam'] = match.group(1)
            
            if match := re.search(r'Espécie:\s*(.+?)(?=\n)', page_text):
                detalhes['especie'] = match.group(1).strip()
            
            if match := re.search(r'Emitido no município de:\s*(.+?)(?=\n)', page_text):
                detalhes['municipio_emplacamento'] = match.group(1).strip()
            
            # IDENTIFICAÇÃO DO PROPRIETÁRIO/CONDUTOR
            if match := re.search(r'Proprietário\(s\):\s*(.+?)(?=\n|CPF)', page_text):
                detalhes['proprietario'] = match.group(1).strip()
            
            if match := re.search(r'CPF/CNPJ:\s*([\d.-/]+)', page_text):
                detalhes['cpf_cnpj_proprietario'] = match.group(1)
            
            if match := re.search(r'Condutor:\s*(.+?)(?=\n|CPF)', page_text):
                detalhes['condutor'] = match.group(1).strip()
            
            if match := re.search(r'CPF:\s*([\d.-]+)', page_text):
                detalhes['cpf_condutor'] = match.group(1)
            
            if match := re.search(r'Carteira Nacional de Habilitação:\s*(\d+)', page_text):
                detalhes['cnh'] = match.group(1)
            
            if match := re.search(r'Categoria\s+([A-E]+)', page_text):
                detalhes['categoria_cnh'] = match.group(1)
            
            # AUTO DE INFRAÇÃO
            if match := re.search(r'Órgão Fiscalizador:\s*(.+?)(?=\n)', page_text):
                detalhes['orgao_fiscalizador'] = match.group(1).strip()
            
            if match := re.search(r'Série:\s*(.+?)(?=\n)', page_text):
                detalhes['serie'] = match.group(1).strip()
            
            if match := re.search(r'Órgão de Trânsito Responsável.*?:\s*(.+?)(?=\n)', page_text):
                detalhes['orgao_transito'] = match.group(1).strip()
            
            if match := re.search(r'Código da Infração:\s*(\d+)', page_text):
                detalhes['codigo_infracao'] = match.group(1)
            
            # DADOS DE PAGAMENTO
            if match := re.search(r'Infração\s+([A-Z]\s+[Vv]encer|Vencida|Paga)', page_text):
                detalhes['status_pagamento'] = match.group(1).strip()
            
            if match := re.search(r'valor de R\$\s*([\d.,]+)', page_text):
                detalhes['valor_pagamento'] = match.group(1)
            
            # PROCESSO
            if 'Sem apresentação de condutor requerida' in page_text:
                detalhes['apresentacao_condutor'] = 'Não requerida'
            elif 'Com apresentação' in page_text:
                detalhes['apresentacao_condutor'] = 'Requerida'
            
            self.logger.info(f"✅ Detalhes extraídos: Placa {detalhes.get('placa', 'N/A')}, Valor {detalhes.get('valor', 'N/A')}")
            
            # Volta para a lista
            try:
                self.driver.back()
                time.sleep(2)
            except:
                self.logger.warning("⚠️ Não conseguiu voltar, recarregando lista")
            
            return detalhes
            
        except Exception as e:
            self.logger.error(f"❌ Erro ao extrair detalhes: {e}")
            # Tenta voltar mesmo com erro
            try:
                self.driver.back()
                time.sleep(2)
            except:
                pass
            return infracao_resumo
    
    def processar_todas_infracoes(self):
        """
        Processa todas as infrações encontradas
        """
        self.logger.info("Iniciando processamento de todas as infrações...")
        
        # 1. Extrai lista resumida
        infracoes_resumo = self.extrair_lista_infracoes()
        
        if not infracoes_resumo:
            self.logger.warning("⚠️ Nenhuma infração encontrada")
            return []
        
        total = len(infracoes_resumo)
        self.logger.info(f"Total de infrações a processar: {total}")
        
        # 2. Processa cada infração
        infracoes_detalhadas = []
        
        for idx, infracao in enumerate(infracoes_resumo, 1):
            print(f"\n{'='*60}")
            print(f"Processando infração {idx}/{total}")
            print(f"Placa: {infracao['placa']} | Valor: R$ {infracao['valor']}")
            print(f"{'='*60}")
            
            detalhes = self.extrair_detalhes_infracao(infracao)
            infracoes_detalhadas.append(detalhes)
            
            # Pequeno delay entre processamentos
            time.sleep(1)
        
        self.logger.info(f"✅ Processamento concluído! Total: {len(infracoes_detalhadas)} infrações")
        self.infracoes_detalhadas = infracoes_detalhadas
        return infracoes_detalhadas
    
    def salvar_excel(self, infracoes):
        """
        Salva infrações em Excel formatado
        """
        if not infracoes:
            self.logger.warning("⚠️ Nenhum dado para salvar")
            return None
        
        self.logger.info(f"Salvando {len(infracoes)} infrações em Excel...")
        
        # Prepara DataFrame
        df = pd.DataFrame(infracoes)
        
        # Organiza colunas na ordem desejada
        colunas_ordenadas = [
            'placa', 'placa_detalhada', 'data_infracao', 'hora_infracao',
            'local', 'municipio', 'codigo_infracao', 'artigo_ctb',
            'valor', 'valor_original', 'valor_pagamento', 'pontos',
            'situacao', 'status_pagamento', 'marca_modelo', 'renavam',
            'especie', 'proprietario', 'cpf_cnpj_proprietario',
            'condutor', 'cpf_condutor', 'cnh', 'categoria_cnh',
            'orgao_fiscalizador', 'serie', 'orgao_transito',
            'apresentacao_condutor', 'infrator', 'municipio_emplacamento',
            'data_extracao'
        ]
        
        # Adiciona colunas que existem
        colunas_presentes = [col for col in colunas_ordenadas if col in df.columns]
        df = df[colunas_presentes]
        
        # Prepara arquivo
        output_path = self.config['excel']['output_path']
        os.makedirs(output_path, exist_ok=True)
        
        data_hoje = datetime.now().strftime('%Y%m%d_%H%M%S')
        nome_arquivo = f"multas_detran_rs_{data_hoje}.xlsx"
        caminho_completo = os.path.join(output_path, nome_arquivo)
        
        # Salva Excel
        with pd.ExcelWriter(caminho_completo, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Infrações', index=False)
            
            # Aba de resumo
            resumo_data = {
                'Métrica': ['Total de Infrações', 'Valor Total', 'Total de Pontos', 'Data da Consulta', 'Empresa', 'CNPJ'],
                'Valor': [
                    len(df),
                    f"R$ {df['valor'].sum() if 'valor' in df.columns else 0}",
                    df['pontos'].astype(str).str.extract(r'(\d+)').astype(float).sum().iloc[0] if 'pontos' in df.columns else 0,
                    datetime.now().strftime('%d/%m/%Y %H:%M:%S'),
                    self.config['empresa']['nome'],
                    self.config['empresa']['cnpj']
                ]
            }
            df_resumo = pd.DataFrame(resumo_data)
            df_resumo.to_excel(writer, sheet_name='Resumo', index=False)
        
        # Formata Excel
        wb = load_workbook(caminho_completo)
        
        # Formata aba de infrações
        ws = wb['Infrações']
        
        # Cabeçalho
        header_fill = PatternFill(start_color="0066CC", end_color="0066CC", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        
        # Ajusta largura das colunas
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            
            for cell in column:
                try:
                    if cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
            
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Formata aba de resumo
        ws_resumo = wb['Resumo']
        for cell in ws_resumo[1]:
            cell.font = Font(bold=True, size=12)
        
        wb.save(caminho_completo)
        wb.close()
        
        self.logger.info(f"✅ Excel salvo: {caminho_completo}")
        return caminho_completo
    
    def executar(self):
        """
        Executa o fluxo completo
        """
        arquivo_excel = None
        
        try:
            print("\n" + "╔" + "=" * 78 + "╗")
            print("║" + " " * 15 + "AUTOMAÇÃO DETRAN RS - CONSULTA DE INFRAÇÕES" + " " * 20 + "║")
            print("║" + " " * 25 + "RGS ENGENHARIA S.A." + " " * 34 + "║")
            print("╚" + "=" * 78 + "╝\n")
            
            # 1. Setup Chrome
            print("🔧 [1/8] Configurando navegador...")
            self.setup_chrome_driver()
            
            # 2. Login
            print("🔐 [2/8] Aguardando login...")
            if not self.aguardar_login():
                return False
            
            # 3. Minhas Empresas
            print("🏢 [3/8] Acessando 'Minhas Empresas'...")
            if not self.navegar_minhas_empresas():
                return False
            
            # 4. Selecionar RGS
            print("✅ [4/8] Selecionando empresa RGS...")
            if not self.selecionar_empresa_rgs():
                return False
            
            # 5. Filtro de infrações
            print("🔍 [5/8] Configurando filtro de infrações...")
            self.acessar_filtro_infracoes()
            self.preencher_filtro_periodo()
            
            # 6. Consultar
            print("🔎 [6/8] Executando consulta...")
            if not self.clicar_consultar():
                return False
            
            # 7. Processar infrações
            print("📊 [7/8] Extraindo detalhes de cada infração...")
            infracoes = self.processar_todas_infracoes()
            
            # 8. Salvar Excel
            print("💾 [8/8] Salvando relatório Excel...")
            arquivo_excel = self.salvar_excel(infracoes)
            
            print("\n" + "╔" + "=" * 78 + "╗")
            print("║" + " " * 30 + "✅ CONCLUÍDO!" + " " * 35 + "║")
            print("╚" + "=" * 78 + "╝\n")
            
            if arquivo_excel:
                print(f"📄 Relatório salvo em: {arquivo_excel}")
                print(f"📋 Total de infrações: {len(infracoes)}")
            
            return True
            
        except Exception as e:
            self.logger.error(f"❌ Erro durante execução: {e}", exc_info=True)
            return False
            
        finally:
            if self.driver:
                print("\n🔒 Fechando navegador...")
                time.sleep(3)
                self.driver.quit()


def main():
    automation = DetranRSAutomationV2()
    automation.executar()


if __name__ == "__main__":
    main()
