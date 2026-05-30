# 🔧 README - Instalação e Build do Executável

## 📋 Índice
1. [Visão Geral](#visão-geral)
2. [Requisitos para Desenvolvimento](#requisitos-para-desenvolvimento)
3. [Instalação do Ambiente de Desenvolvimento](#instalação-do-ambiente-de-desenvolvimento)
4. [Processo de Build](#processo-de-build)
5. [Configuração do Playwright](#configuração-do-playwright)
6. [Distribuição](#distribuição)
7. [Troubleshooting](#troubleshooting)

---

## 🎯 Visão Geral

Este documento explica como compilar o código-fonte Python em um executável standalone usando PyInstaller, com suporte especial ao Playwright.

### Tecnologias Utilizadas:
- **Python 3.9+**
- **Playwright** (automação de navegador)
- **OpenPyXL** (manipulação de Excel)
- **PyInstaller** (criação do executável)
- **SQLite3** (banco de dados)

---

## 💻 Requisitos para Desenvolvimento

### Software Necessário:

1. **Python 3.9 ou superior**
   - Download: https://www.python.org/downloads/
   - ⚠️ IMPORTANTE: Durante a instalação, marque "Add Python to PATH"

2. **pip** (gerenciador de pacotes Python)
   - Normalmente já vem com Python
   - Verificar: `python -m pip --version`

3. **Git** (opcional, para controle de versão)
   - Download: https://git-scm.com/downloads

### Hardware Recomendado:
- Processador: Intel Core i5 ou equivalente
- RAM: 8 GB
- Espaço em Disco: 2 GB livres (incluindo browsers do Playwright)

---

## 📥 Instalação do Ambiente de Desenvolvimento

### Passo 1: Clone ou baixe o projeto

```bash
# Se estiver usando Git
git clone <url-do-repositorio>
cd "Script Transbordo"

# OU simplesmente extraia o ZIP do projeto
```

### Passo 2: Crie um ambiente virtual (recomendado)

```bash
# Windows
python -m venv venv

# Ative o ambiente virtual
venv\Scripts\activate
```

### Passo 3: Instale as dependências

```bash
# Instalar todas as dependências
pip install -r requirements.txt
```

O arquivo `requirements.txt` contém:
```
playwright==1.50.1
openpyxl==3.1.5
pyinstaller==6.12.0
```

### Passo 4: Instale os browsers do Playwright

```bash
# Instala o browser Chromium (necessário para a automação)
python -m playwright install chromium

# OU instale todos os browsers disponíveis
python -m playwright install
```

---

## 🔨 Processo de Build

### Método 1: Build Automatizado (RECOMENDADO)

Execute o script de build fornecido:

```bash
build.bat
```

Este script irá:
1. ✅ Verificar a instalação do Python
2. ✅ Instalar as dependências
3. ✅ Instalar os browsers do Playwright
4. ✅ Copiar os browsers para a pasta `ms-playwright`
5. ✅ Executar o PyInstaller
6. ✅ Gerar o executável em `dist\Transbordo_SAGGESTAO.exe`

### Método 2: Build Manual

Se preferir fazer manualmente:

```bash
# 1. Instale as dependências
pip install -r requirements.txt

# 2. Instale os browsers do Playwright
python -m playwright install chromium

# 3. Copie os browsers para ms-playwright
# Veja a seção "Configuração do Playwright" abaixo

# 4. Limpe builds anteriores
rmdir /s /q build
rmdir /s /q dist

# 5. Execute o PyInstaller
pyinstaller transbordo_automation.spec --clean
```

---

## 🌐 Configuração do Playwright

### Problema: Playwright e PyInstaller

O Playwright baixa browsers para uma pasta específica do sistema. Para incluí-los no executável, precisamos:

### Solução: Copiar browsers para a pasta do projeto

#### Localizando os browsers do Playwright:

```bash
# Execute este comando para encontrar onde o Playwright instalou os browsers
python -c "import os; from playwright.driver import compute_driver_executable; print(os.path.dirname(compute_driver_executable()))"
```

Isso retornará algo como:
```
C:\Users\SeuUsuario\AppData\Local\ms-playwright
```

#### Copiando para o projeto:

```bash
# Windows - Copie a pasta de browsers para ms-playwright na raiz do projeto
xcopy /E /I /Y "%LOCALAPPDATA%\ms-playwright" "ms-playwright"

# OU manualmente:
# 1. Abra o Windows Explorer
# 2. Navegue até: %LOCALAPPDATA%\ms-playwright
# 3. Copie toda a pasta para a raiz do seu projeto
# 4. Renomeie para "ms-playwright"
```

### Estrutura esperada:

```
📁 Projeto/
├── main.py
├── saggestao_transbordo_automation.py
├── transbordo_automation.spec
├── build.bat
├── requirements.txt
└── 📁 ms-playwright/
    └── 📁 chromium-1169/     (ou versão similar)
        └── chrome-win/
            └── chrome.exe
```

### Verificação no código:

O código em `saggestao_transbordo_automation.py` já está configurado para usar esta pasta:

```python
if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
    bundled_browsers_path = os.path.join(sys._MEIPASS, 'ms-playwright')
    os.environ['PLAYWRIGHT_BROWSERS_PATH'] = bundled_browsers_path
```

---

## 📦 Distribuição

### Arquivos gerados após o build:

```
📁 dist/
└── Transbordo_SAGGESTAO.exe    (Executável principal - ~150-300 MB)
```

### Criando um pacote para distribuição:

1. **Crie uma pasta para distribuição:**

```bash
mkdir distribuicao
cd distribuicao
```

2. **Copie os arquivos necessários:**

```bash
# Copie o executável
copy ..\dist\Transbordo_SAGGESTAO.exe .

# Copie os documentos
copy ..\GUIA_USUARIO.md .
copy ..\README_INSTALACAO.md .

# Copie um arquivo Excel de exemplo
copy ..\Modelo.xlsx Exemplo_Modelo.xlsx
```

3. **Compacte em ZIP:**

```
📦 Transbordo_SAGGESTAO_v1.0.zip
├── Transbordo_SAGGESTAO.exe
├── GUIA_USUARIO.md
├── README_INSTALACAO.md
└── Exemplo_Modelo.xlsx
```

### Notas sobre distribuição:

- ✅ O executável é **standalone** (não precisa de Python instalado)
- ✅ Inclui o browser Chromium embutido
- ✅ Tamanho esperado: 150-300 MB
- ⚠️ Pode ser bloqueado por antivírus (falso positivo)
- ⚠️ Requer Windows 10 ou superior

---

## 🔧 Troubleshooting

### Erro: "playwright not found" durante o build

**Solução:**
```bash
pip install playwright
python -m playwright install chromium
```

### Erro: "ms-playwright folder not found"

**Solução:**
Copie manualmente os browsers do Playwright para a pasta do projeto:
```bash
xcopy /E /I /Y "%LOCALAPPDATA%\ms-playwright" "ms-playwright"
```

### Erro: "Module not found" no executável gerado

**Solução:**
Adicione o módulo faltante em `transbordo_automation.spec`:
```python
hiddenimports=[
    'playwright',
    'openpyxl',
    'nome_do_modulo_faltante',  # Adicione aqui
],
```

### Erro: Build muito lento ou PyInstaller travando

**Solução:**
```bash
# Limpe os caches
rmdir /s /q build
rmdir /s /q dist
rmdir /s /q __pycache__

# Tente novamente
pyinstaller transbordo_automation.spec --clean
```

### Executável muito grande (>500 MB)

**Causa:** Inclusão desnecessária de bibliotecas

**Solução:**
Edite `transbordo_automation.spec` e adicione exclusões:
```python
excludes=[
    'tkinter',
    'matplotlib',
    'numpy',
    'pandas',
    # Adicione outras bibliotecas não usadas
],
```

### Antivírus bloqueia o executável

**Causa:** Falso positivo comum com PyInstaller

**Solução:**
- Adicione exceção no antivírus
- Assine digitalmente o executável (para distribuição corporativa)
- Use `--onefile` para gerar arquivo único (pode reduzir falsos positivos)

### Erro ao executar: "Failed to launch browser"

**Causa:** Browsers do Playwright não foram incluídos corretamente

**Solução:**
1. Verifique se a pasta `ms-playwright` existe no projeto
2. Confirme que contém o executável do Chrome
3. Reconstrua com `build.bat`

---

## 🔍 Verificação do Build

### Teste o executável antes de distribuir:

```bash
# 1. Navegue até a pasta dist
cd dist

# 2. Execute o programa
Transbordo_SAGGESTAO.exe

# 3. Teste cada funcionalidade do menu
# 4. Verifique se o navegador abre corretamente
```

### Checklist de verificação:

- [ ] Executável inicia sem erros
- [ ] Menu é exibido corretamente
- [ ] Consegue carregar arquivo Excel
- [ ] Navegador abre ao executar automação
- [ ] Login funciona normalmente
- [ ] Relatórios são gerados
- [ ] Tamanho do executável < 400 MB

---

## 📊 Estrutura do Projeto

```
📁 Script Transbordo/
├── 📄 main.py                              (Arquivo principal - menu e orquestração)
├── 📄 saggestao_transbordo_automation.py   (Lógica de automação Playwright)
├── 📄 requirements.txt                     (Dependências Python)
├── 📄 transbordo_automation.spec           (Configuração do PyInstaller)
├── 📄 build.bat                            (Script de build automatizado)
├── 📄 GUIA_USUARIO.md                      (Guia para usuário final)
├── 📄 README_INSTALACAO.md                 (Este arquivo)
├── 📁 ms-playwright/                       (Browsers do Playwright)
│   └── 📁 chromium-1169/
│       └── chrome-win/
├── 📁 build/                               (Arquivos temporários do build)
└── 📁 dist/                                (Executável final)
    └── 📄 Transbordo_SAGGESTAO.exe
```

---

## 🚀 Comandos Úteis

### Desenvolvimento:

```bash
# Ativar ambiente virtual
venv\Scripts\activate

# Instalar dependências
pip install -r requirements.txt

# Executar em modo desenvolvimento
python main.py

# Atualizar dependências
pip freeze > requirements.txt
```

### Build:

```bash
# Build automatizado
build.bat

# Build manual com limpeza
pyinstaller transbordo_automation.spec --clean

# Build com mais verbosidade (debug)
pyinstaller transbordo_automation.spec --clean --log-level DEBUG
```

### Manutenção:

```bash
# Atualizar Playwright
pip install --upgrade playwright
python -m playwright install chromium

# Atualizar PyInstaller
pip install --upgrade pyinstaller

# Limpar arquivos temporários
rmdir /s /q build dist __pycache__
```

---

## 📝 Notas Adicionais

### Sobre o PyInstaller:

- Cria executáveis standalone a partir de scripts Python
- Suporta Windows, Linux e macOS
- Embute o interpretador Python e todas as dependências
- Pode gerar arquivo único (`--onefile`) ou pasta (`--onedir`)

### Sobre o Playwright:

- Requer browsers instalados separadamente
- Browsers devem ser incluídos manualmente no executável
- Tamanho do browser Chromium: ~150-200 MB
- Alternativa ao Selenium, mais moderno e rápido

### Limitações conhecidas:

- Executável grande devido ao browser embutido
- Tempo de build pode ser longo (5-15 minutos)
- Primeira execução pode ser lenta (descompactação interna)

---

## 📞 Suporte Técnico

### Para desenvolvedores:

Se encontrar problemas durante o build:

1. Verifique os logs completos do PyInstaller
2. Teste em modo desenvolvimento (`python main.py`)
3. Verifique se todas as dependências estão instaladas
4. Consulte a documentação oficial:
   - PyInstaller: https://pyinstaller.org/
   - Playwright: https://playwright.dev/python/

---

## 📄 Histórico de Versões

### v1.0 (Janeiro 2026)
- ✅ Primeira versão estável
- ✅ Suporte a múltiplas instâncias
- ✅ Geração de relatórios CSV
- ✅ Reutilização de sessão de login
- ✅ Build automatizado

---

**Desenvolvido para AGU - Automação SAGGESTAO**

**Última atualização:** Janeiro 2026
