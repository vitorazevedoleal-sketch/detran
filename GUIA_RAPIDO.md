# 🚀 Guia Rápido - Consulta Multas DETRAN RS

## ✅ Setup Inicial (Fazer 1 vez)

### 1. Instalar Python
- Baixe: https://www.python.org/downloads/
- ⚠️ Marque "Add Python to PATH" durante instalação

### 2. Instalar Dependências
Abra o Prompt de Comando na pasta do projeto e execute:
```bash
pip install -r requirements.txt
```

### 3. Instalar Google Chrome
- Baixe: https://www.google.com/chrome/

---

## 🎯 Como Usar

### Execução Manual

**Duplo clique em:** `executar_v2.bat`

**O que vai acontecer:**

1. ✅ Navegador Chrome abre automaticamente
2. ⏸️ **VOCÊ FAZ LOGIN** com certificado A1 no Gov.br
3. ✅ Script navega automaticamente:
   - Minhas Empresas
   - Seleciona RGS ENGENHARIA
   - Abre filtro de infrações
   - Preenche período (últimos 365 dias)
   - Clica em "Consultar"
4. ✅ Para cada infração encontrada:
   - Clica em "Ver Detalhes"
   - Extrai TODOS os dados
   - Volta para lista
   - Passa para próxima
5. ✅ Salva Excel completo em `./relatorios/`
6. ✅ Fecha navegador

**Tempo estimado:** 5-10 minutos (depende da quantidade de multas)

---

## 📊 O que é Extraído

### Dados da Infração
- ✅ Data e hora
- ✅ Local e município
- ✅ Código e artigo CTB
- ✅ Descrição completa

### Dados Financeiros
- ✅ Valor original
- ✅ Valor atual
- ✅ Status (A Vencer/Vencida/Paga)
- ✅ Pontos na CNH

### Dados do Veículo
- ✅ Placa
- ✅ Renavam
- ✅ Marca/Modelo
- ✅ Espécie

### Dados do Proprietário/Condutor
- ✅ Nome
- ✅ CPF/CNPJ
- ✅ CNH e categoria

### Dados do Auto de Infração
- ✅ Órgão fiscalizador
- ✅ Série
- ✅ Código da infração

---

## ⚙️ Configurações (config.json)

### Alterar Período de Consulta
```json
"consulta": {
    "dias_retroativos": 365
}
```

Exemplos:
- `90` = últimos 3 meses
- `180` = últimos 6 meses  
- `365` = último ano (padrão)

### Configurar Email Automático
```json
"email": {
    "ativo": true,
    "remetente": "seu_email@gmail.com",
    "senha": "senha_de_app_google",
    "destinatarios": ["gestor@empresa.com"]
}
```

**Para Gmail:**
1. Acesse: https://myaccount.google.com/apppasswords
2. Gere uma senha de app
3. Use essa senha no config.json

---

## 📅 Agendar Execução Semanal

### Toda Segunda-feira às 09:00

**Execute como Administrador:** `agendar_tarefa_windows.bat`

Edite o arquivo para mudar horário/frequência:

**Diariamente às 08:00:**
```batch
schtasks /Create /TN "ConsultaMultasDetranRS" /TR "python consulta_multas_v2.py" /SC DAILY /ST 08:00 /F
```

**Toda Sexta às 17:00:**
```batch
schtasks /Create /TN "ConsultaMultasDetranRS" /TR "python consulta_multas_v2.py" /SC WEEKLY /D FRI /ST 17:00 /F
```

⚠️ **IMPORTANTE:** Você precisará fazer login manualmente quando a tarefa executar.

---

## 📂 Onde Encontrar os Arquivos

```
detran_rs_automation/
│
├── relatorios/                    ← ⭐ Seus relatórios Excel ficam aqui
│   └── multas_detran_rs_YYYYMMDD_HHMMSS.xlsx
│
├── detran_automation.log          ← Logs de execução
│
├── screenshots/                   ← Capturas de tela (debug)
│
├── html_debug/                    ← HTML das páginas (debug)
│
├── executar_v2.bat                ← ⭐ Duplo clique para executar
│
└── config.json                    ← Configurações
```

---

## 🔧 Troubleshooting

### Erro: "Python não encontrado"
**Solução:** Reinstale Python marcando "Add to PATH"

### Erro: "Module not found"
**Solução:** 
```bash
pip install -r requirements.txt --upgrade
```

### Navegador não abre
**Solução:**
1. Atualize o Chrome
2. Execute:
```bash
pip install webdriver-manager --upgrade
```

### Login não é detectado
**Solução:**
- Aguarde até a página "Minhas Empresas" aparecer
- O script espera até 5 minutos

### Empresa RGS não encontrada
**Solução:**
- Verifique se você tem permissão para acessar a empresa
- Verifique se o CNPJ está correto no config.json

### Nenhuma infração encontrada
**Causas:**
- Não há infrações no período
- Filtro não foi aplicado corretamente

**Solução:**
- Verifique os screenshots em `./screenshots/`
- Ajuste o período em config.json

---

## 💡 Dicas de Uso

### 1. Execute em horário de baixo movimento
- Manhã cedo ou final da tarde
- Evite horários de pico do portal Gov.br

### 2. Mantenha o computador ligado
- Se agendar execução automática
- Certifique-se de estar logado no Windows

### 3. Backup dos relatórios
- Os arquivos ficam em `./relatorios/`
- Faça backup periódico

### 4. Logs são seus amigos
- Em caso de erro, verifique `detran_automation.log`
- Contém informações detalhadas de cada execução

---

## 📞 Suporte

**Logs:** `detran_automation.log`  
**Screenshots:** `./screenshots/`  
**HTML Debug:** `./html_debug/`

**DETRAN RS:**
- WhatsApp: (51) 80090-5555
- Telefone: 0800-905-5555

---

## ✨ Próximas Versões

- [ ] Login automático com certificado A3
- [ ] Dashboard web
- [ ] Notificações WhatsApp
- [ ] Comparação histórica
- [ ] Integração com ERP

---

**Versão:** 2.0  
**Atualizado:** Outubro 2025  
**Empresa:** RGS ENGENHARIA S.A.

---

## 🎉 Tudo Pronto!

Execute: `executar_v2.bat`

Em 5-10 minutos você terá um relatório Excel completo com todas as infrações! 📊
