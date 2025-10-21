# 🚗 Automação de Consulta de Multas - DETRAN RS

Sistema automatizado para consulta semanal de infrações de trânsito no portal do DETRAN RS.

**Empresa:** RGS ENGENHARIA S.A. - EM RECUPERACAO JUDICIAL  
**CNPJ:** 19.368.227/0001-12

---

## 📋 Pré-requisitos

- ✅ Windows 10 ou superior
- ✅ Python 3.8 ou superior instalado
- ✅ Google Chrome instalado
- ✅ Certificado Digital e-CNPJ A1
- ✅ Acesso ao Gov.br (nível Prata ou Ouro)
- ✅ Conexão com internet

---

## 🚀 Instalação

### Passo 1: Verificar Python

Abra o **Prompt de Comando** (cmd) e digite:

```bash
python --version
```

Deve retornar: `Python 3.x.x`

Se não estiver instalado, baixe em: https://www.python.org/downloads/

⚠️ **IMPORTANTE:** Durante a instalação, marque a opção "Add Python to PATH"

---

### Passo 2: Instalar Dependências

No Prompt de Comando, navegue até a pasta do projeto:

```bash
cd caminho\para\detran_rs_automation
```

Instale as dependências:

```bash
pip install -r requirements.txt
```

---

### Passo 3: Instalar ChromeDriver

**Opção A - Automática (Recomendada):**

Execute este comando uma vez:

```bash
pip install webdriver-manager
```

O script baixará automaticamente o ChromeDriver correto.

**Opção B - Manual:**

1. Verifique sua versão do Chrome: `chrome://version`
2. Baixe o ChromeDriver compatível: https://chromedriver.chromium.org/
3. Extraia e coloque em `C:\chromedriver\chromedriver.exe`
4. No arquivo `config.json`, configure:
   ```json
   "chrome": {
       "driver_path": "C:\\chromedriver\\chromedriver.exe"
   }
   ```

---

### Passo 4: Configurar (config.json)

Edite o arquivo `config.json` conforme suas necessidades:

#### **4.1 Configurações da Empresa** ✅ (Já configurado)

```json
"empresa": {
    "cnpj": "19368227000112",
    "nome": "RGS ENGENHARIA S.A. - EM RECUPERACAO JUDICIAL"
}
```

#### **4.2 Configurações de Email** (Opcional)

Para receber relatórios por email:

```json
"email": {
    "ativo": true,
    "smtp_server": "smtp.gmail.com",
    "smtp_port": 587,
    "remetente": "seu_email@gmail.com",
    "senha": "sua_senha_de_app",
    "destinatarios": [
        "gestor@empresa.com",
        "financeiro@empresa.com"
    ]
}
```

**⚠️ Para Gmail:**
1. Acesse: https://myaccount.google.com/security
2. Ative "Verificação em duas etapas"
3. Gere uma "Senha de app" específica
4. Use essa senha no config.json

---

## 🎯 Como Usar

### **Execução Manual**

Duplo clique em: `executar.bat`

Ou no Prompt de Comando:

```bash
python consulta_multas.py
```

**O que acontece:**

1. ✅ Abre o navegador Chrome
2. ✅ Carrega a página de infrações do DETRAN RS
3. ⏸️ **AGUARDA VOCÊ FAZER LOGIN MANUAL** com certificado A1
4. ✅ Após login, extrai automaticamente os dados
5. ✅ Salva relatório Excel em `./relatorios/`
6. ✅ Envia email (se configurado)
7. ✅ Fecha o navegador

---

### **Agendamento Semanal (Automático)**

Para executar **toda segunda-feira às 09:00**:

1. **Execute como Administrador:** `agendar_tarefa_windows.bat`
   - Clique com botão direito → "Executar como administrador"

2. A tarefa será criada no Agendador do Windows

**Verificar tarefa:**
```bash
schtasks /Query /TN "ConsultaMultasDetranRS"
```

**Remover tarefa:**
```bash
schtasks /Delete /TN "ConsultaMultasDetranRS" /F
```

**⚠️ IMPORTANTE:** 
- A tarefa abre o navegador no horário agendado
- Você precisa estar logado no Windows
- Você precisará fazer o login Gov.br manualmente quando o navegador abrir

---

## 📊 Saídas do Sistema

### **1. Relatório Excel**

Local: `./relatorios/multas_detran_rs_YYYYMMDD.xlsx`

**Conteúdo:**
- Aba "Infrações": Dados completos das multas
- Aba "Informações": Metadados do relatório

**Colunas típicas:**
- Placa
- Data/Hora da infração
- Local
- Código da infração
- Descrição
- Valor
- Pontos
- Situação

### **2. Logs**

Arquivo: `detran_automation.log`

Registro completo de todas as execuções com timestamps.

### **3. Screenshots de Debug**

Local: `./screenshots/`

Capturas automáticas da tela para troubleshooting.

### **4. HTML de Debug**

Local: `./html_debug/`

Código-fonte da página para análise.

---

## ⚙️ Configurações Avançadas

### **Modo Headless (Sem abrir janela)**

No `config.json`:

```json
"chrome": {
    "headless": true
}
```

⚠️ **NÃO recomendado** para login com certificado A1 (precisa de interação manual).

### **Alterar Frequência de Execução**

Edite `agendar_tarefa_windows.bat`:

**Diariamente às 08:00:**
```batch
schtasks /Create /TN "ConsultaMultasDetranRS" /TR "%PYTHON_PATH% \"%SCRIPT_PATH%\"" /SC DAILY /ST 08:00 /F
```

**Toda sexta-feira às 17:00:**
```batch
schtasks /Create /TN "ConsultaMultasDetranRS" /TR "%PYTHON_PATH% \"%SCRIPT_PATH%\"" /SC WEEKLY /D FRI /ST 17:00 /F
```

**Mensal (dia 1 de cada mês):**
```batch
schtasks /Create /TN "ConsultaMultasDetranRS" /TR "%PYTHON_PATH% \"%SCRIPT_PATH%\"" /SC MONTHLY /D 1 /ST 09:00 /F
```

### **Múltiplas Empresas**

Para consultar várias empresas:

1. Duplique a pasta do projeto
2. Altere o `config.json` de cada pasta
3. Crie tarefas agendadas com nomes diferentes

---

## 🔧 Troubleshooting

### **Erro: "Chrome not found"**

**Solução:** Instale o Google Chrome: https://www.google.com/chrome/

### **Erro: "chromedriver not found"**

**Solução:** 
```bash
pip install webdriver-manager
```

### **Erro: "Module not found"**

**Solução:** Reinstale dependências:
```bash
pip install -r requirements.txt --upgrade
```

### **Navegador não abre**

**Solução:**
1. Verifique se o Chrome está atualizado
2. Execute como Administrador
3. Desative antivírus temporariamente

### **Login não é detectado**

**Solução:**
1. Aguarde até a página de infrações carregar completamente
2. O script aguarda até 5 minutos
3. Verifique logs em `detran_automation.log`

### **Tabela vazia no Excel**

**Causas possíveis:**
1. Estrutura da página mudou
2. Não há multas para exibir
3. Erro na extração

**Solução:**
1. Verifique os screenshots em `./screenshots/`
2. Analise o HTML em `./html_debug/`
3. Execute o script de análise: `python analisar_pagina.py`

### **Email não enviado**

**Soluções:**
1. Verifique configurações SMTP
2. Use "Senha de app" (não a senha normal)
3. Verifique firewall/antivírus
4. Teste com: `telnet smtp.gmail.com 587`

---

## 📂 Estrutura de Arquivos

```
detran_rs_automation/
│
├── consulta_multas.py          # Script principal
├── analisar_pagina.py          # Análise da estrutura da página
├── config.json                 # Configurações
├── requirements.txt            # Dependências Python
│
├── executar.bat                # Execução manual
├── agendar_tarefa_windows.bat  # Agendamento automático
│
├── relatorios/                 # Relatórios Excel gerados
├── downloads/                  # Downloads temporários
├── screenshots/                # Screenshots de debug
├── html_debug/                 # HTML de debug
│
├── detran_automation.log       # Arquivo de log
└── README.md                   # Este arquivo
```

---

## 🔒 Segurança

⚠️ **IMPORTANTE:**

1. **Não compartilhe** o arquivo `config.json` com senhas
2. **Não versione** arquivos com dados sensíveis
3. Use **senhas de app** (não senhas reais)
4. Mantenha o **certificado A1 seguro**
5. Logs podem conter informações sensíveis

---

## 📝 Notas Importantes

### **Limitações do Sistema**

1. **Login Manual Necessário**: Por usar certificado A1, o login precisa ser feito manualmente toda vez
2. **Estrutura da Página**: Se o DETRAN RS mudar o site, o script precisará ser atualizado
3. **Timeout de Sessão**: Sessões do Gov.br expiram, é necessário novo login

### **Melhorias Futuras**

- [ ] Suporte para certificado A3
- [ ] Dashboard web para visualização
- [ ] Notificações push (WhatsApp/Telegram)
- [ ] Integração com ERP
- [ ] Comparação histórica de multas
- [ ] Análise de tendências

---

## 🆘 Suporte

**Em caso de dúvidas ou problemas:**

1. Consulte os logs: `detran_automation.log`
2. Verifique screenshots: `./screenshots/`
3. Execute modo debug: Configure `"nivel": "DEBUG"` no config.json

---

## 📜 Licença

Este script foi desenvolvido especificamente para **RGS ENGENHARIA S.A.**

---

## ✅ Checklist de Instalação

- [ ] Python instalado e no PATH
- [ ] Dependências instaladas (`pip install -r requirements.txt`)
- [ ] Google Chrome instalado
- [ ] ChromeDriver configurado
- [ ] Certificado A1 acessível
- [ ] `config.json` configurado
- [ ] Teste de execução manual realizado (`executar.bat`)
- [ ] Tarefa agendada criada (se desejado)
- [ ] Email configurado (opcional)

---

**Versão:** 1.0  
**Data:** Outubro 2025  
**Desenvolvido para:** RGS ENGENHARIA S.A.

---

## 🎉 Pronto para Usar!

Execute o arquivo `executar.bat` para testar o sistema.

Para agendamento semanal automático, execute `agendar_tarefa_windows.bat` como Administrador.
