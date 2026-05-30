# 📋 GUIA DO USUÁRIO - Sistema de Automação SAGGESTAO Transbordo

## 📖 Índice
1. [Visão Geral](#visão-geral)
2. [Requisitos do Sistema](#requisitos-do-sistema)
3. [Instalação](#instalação)
4. [Preparação dos Dados](#preparação-dos-dados)
5. [Como Usar](#como-usar)
6. [Funcionalidades do Menu](#funcionalidades-do-menu)
7. [Solução de Problemas](#solução-de-problemas)
8. [Perguntas Frequentes (FAQ)](#perguntas-frequentes-faq)

---

## 🎯 Visão Geral

O **Sistema de Automação SAGGESTAO Transbordo** é uma ferramenta que automatiza o processo de configuração de unidades de transbordo no sistema SAGGESTAO da AGU.

### Principais Funcionalidades:
- ✅ Processamento em lote de múltiplas unidades
- ✅ Suporte a múltiplas instâncias paralelas (até 20 navegadores simultâneos)
- ✅ Reutilização de sessão de login
- ✅ Geração de relatórios de sucessos e falhas
- ✅ Reprocessamento automático de registros com falha
- ✅ Exportação de relatórios em formato CSV

---

## 💻 Requisitos do Sistema

### Hardware Mínimo:
- **Processador:** Intel Core i3 ou equivalente
- **Memória RAM:** 4 GB (8 GB recomendado para múltiplas instâncias)
- **Espaço em Disco:** 500 MB livres
- **Conexão:** Internet estável

### Software:
- **Sistema Operacional:** Windows 10 ou superior
- **Acesso:** Credenciais válidas do sistema SAGGESTAO
- **Rede:** Acesso à URL: http://psagapr01/saggestaoagu/

---

## 📥 Instalação

### Primeira Instalação:

1. **Extraia o arquivo ZIP** em uma pasta de sua escolha
   - Exemplo: `C:\Transbordo_SAGGESTAO\`

2. **Verifique os arquivos extraídos:**
   ```
   📁 Pasta Transbordo_SAGGESTAO/
   ├── Transbordo_SAGGESTAO.exe    (Executável principal)
   ├── GUIA_USUARIO.md             (Este guia)
   ├── README_INSTALACAO.md        (Instruções de instalação)
   └── Exemplo_Modelo.xlsx         (Modelo de arquivo Excel)
   ```

3. **Pronto!** Não é necessário instalar nada adicional.

---

## 📊 Preparação dos Dados

### Formato do Arquivo Excel:

O arquivo Excel deve seguir o seguinte formato (com as seguintes colunas na **primeira linha**):

| Unidade | CodServ | SiglaServ | UnidTrans | Ativar | AreaMeio | GrupoMeio |
|---------|---------|-----------|-----------|--------|----------|-----------|
| SP001   | 12345   | ABC       | SP002     | Sim    | ADM      | GRP01     |
| RJ001   | 67890   | XYZ       | RJ002     | Não    | TI       | GRP02     |

### Descrição das Colunas:

- **Unidade:** Código da unidade principal
- **CodServ:** Código do serviço
- **SiglaServ:** Sigla do serviço
- **UnidTrans:** Unidade de transbordo (destino)
- **Ativar:** "Sim" ou "Não"
- **AreaMeio:** Área/setor
- **GrupoMeio:** Grupo organizacional

### Importante:
- ⚠️ Salve o arquivo Excel na **mesma pasta** do executável
- ⚠️ Use a extensão `.xlsx` (Excel 2007 ou posterior)
- ⚠️ Não deixe linhas vazias entre os dados
- ⚠️ A primeira linha DEVE conter os cabeçalhos

---

## 🚀 Como Usar

### Passo a Passo - Primeira Execução:

#### 1. Inicie o Programa
- Dê um **duplo clique** em `Transbordo_SAGGESTAO.exe`
- Uma janela de console (tela preta) será aberta

#### 2. Configure o Arquivo Excel
```
=============================================================
 MENU DE AUTOMAÇÃO SAGGESTAO - TRANSBORDO
=============================================================
 Nenhum arquivo Excel/DB configurado.
 Sessão de Login Salva: Não
-------------------------------------------------------------
1- Configurar Arquivo Excel e Banco de Dados
2- Executar Automação TRANSBORDO
3- Gerar Relatório de Insucessos (CSV)
4- Gerar Relatório Completo (CSV)
5- Reprocessar Insucessos e Executar Automação
6- Apagar Banco de Dados Configurado
7- Limpar Sessão de Login Salva
0- Sair
=============================================================
Digite sua opção: 1
```

- Digite `1` e pressione **ENTER**
- Digite o nome do arquivo Excel (ex: `Modelo.xlsx`)
- O sistema criará automaticamente um banco de dados

#### 3. Execute a Automação
- No menu, digite `2` e pressione **ENTER**
- Digite o **ID inicial** (normalmente `1`)
- Digite o **número de instâncias simultâneas** (comece com `1`)

#### 4. Faça o Login
- Uma janela do navegador Chrome será aberta
- Faça login no sistema SAGGESTAO normalmente
- **NÃO FECHE A JANELA!** O sistema detectará o login automaticamente
- Após o login ser detectado, o processamento começará

#### 5. Acompanhe o Processo
- O sistema mostrará mensagens de progresso no console
- Aguarde até que todos os registros sejam processados
- Você pode interromper a qualquer momento pressionando **Ctrl+C**

---

## 🎛️ Funcionalidades do Menu

### Opção 1: Configurar Arquivo Excel e Banco de Dados
- **O que faz:** Converte o arquivo Excel em banco de dados SQLite
- **Quando usar:** Na primeira execução ou ao trocar de arquivo
- **Importante:** O arquivo Excel deve estar na mesma pasta do executável

### Opção 2: Executar Automação TRANSBORDO
- **O que faz:** Inicia o processamento dos registros
- **Configurações:**
  - **ID inicial:** A partir de qual linha processar (padrão: 1)
  - **Instâncias simultâneas:** Quantos navegadores abrir (1-20)
- **Dica:** Comece com 1 instância para testar

### Opção 3: Gerar Relatório de Insucessos (CSV)
- **O que faz:** Lista apenas os registros que falharam
- **Saída:** Arquivo CSV com erros
- **Local:** Salvo na mesma pasta do executável

### Opção 4: Gerar Relatório Completo (CSV)
- **O que faz:** Exporta todos os registros do banco
- **Saída:** Arquivo CSV com todos os dados e status
- **Local:** Salvo na mesma pasta do executável

### Opção 5: Reprocessar Insucessos e Executar Automação
- **O que faz:** Marca registros com falha para novo processamento
- **Quando usar:** Após corrigir problemas ou para tentar novamente
- **Ação:** Automaticamente inicia a automação após marcar os registros

### Opção 6: Apagar Banco de Dados Configurado
- **O que faz:** Remove o arquivo de banco de dados
- **CUIDADO:** Esta ação é irreversível!
- **Confirmação:** O sistema pedirá confirmação

### Opção 7: Limpar Sessão de Login Salva
- **O que faz:** Remove o arquivo de sessão salvo
- **Quando usar:** Para fazer novo login ou trocar de usuário
- **Efeito:** Na próxima execução será necessário fazer login novamente

### Opção 0: Sair
- **O que faz:** Fecha o programa

---

## 🔧 Solução de Problemas

### Problema: "Arquivo Excel não encontrado"
**Solução:**
- Verifique se o arquivo está na mesma pasta do executável
- Confirme o nome do arquivo (incluindo a extensão .xlsx)
- Verifique se não há espaços extras no nome

### Problema: "Login não detectado no tempo limite"
**Solução:**
- Verifique sua conexão com a internet
- Confirme se a URL do SAGGESTAO está acessível
- Tente novamente com tempo suficiente para fazer o login

### Problema: "Erro ao processar registro"
**Solução:**
- Verifique os dados no Excel (podem conter caracteres inválidos)
- Use a Opção 3 para gerar relatório de falhas
- Corrija os dados problemáticos
- Use a Opção 5 para reprocessar

### Problema: Programa lento ou travando
**Solução:**
- Reduza o número de instâncias simultâneas
- Feche outros programas que consomem muita memória
- Verifique a conexão com a internet

### Problema: "Módulo não encontrado" ou erros ao iniciar
**Solução:**
- Certifique-se de extrair TODOS os arquivos do ZIP
- Não mova o executável sozinho, mantenha todos os arquivos juntos
- Tente executar como Administrador (clique com botão direito)

---

## ❓ Perguntas Frequentes (FAQ)

### 1. Quantas instâncias simultâneas devo usar?
**Resposta:** Comece com 1 para testar. Depois pode usar até 5-10 dependendo do desempenho do seu computador. Evite usar mais de 10.

### 2. Posso fechar o programa durante a execução?
**Resposta:** Sim, pressione **Ctrl+C** no console. O progresso será salvo no banco de dados.

### 3. Como sei quais registros já foram processados?
**Resposta:** Use a Opção 4 para gerar um relatório completo com todos os status.

### 4. Preciso fazer login toda vez?
**Resposta:** Não! Após o primeiro login, a sessão é salva. Basta confirmar o uso da sessão salva.

### 5. O que acontece se minha internet cair durante o processo?
**Resposta:** O programa detectará o erro e marcará o registro como falha. Use a Opção 5 para reprocessar.

### 6. Posso usar o mesmo arquivo Excel mais de uma vez?
**Resposta:** Sim, mas se reconfigurar (Opção 1), o banco será recriado do zero.

### 7. Onde ficam salvos os relatórios?
**Resposta:** Na mesma pasta do executável, com nomes como `relatorio_insucessos_transbordo_*.csv`

### 8. Como edito um registro que deu erro?
**Resposta:**
1. Edite o arquivo Excel original
2. Use a Opção 1 para recriar o banco de dados
3. Execute novamente

### 9. O programa funciona offline?
**Resposta:** Não, é necessária conexão com o servidor do SAGGESTAO.

### 10. Posso compartilhar este programa?
**Resposta:** Sim! Basta compartilhar a pasta completa com todos os arquivos.

---

## 📞 Suporte e Contato

### Em caso de problemas persistentes:

1. **Verifique os logs no console** - tire prints da tela de erro
2. **Gere um relatório completo** (Opção 4) para análise
3. **Entre em contato** com o desenvolvedor informando:
   - Versão do Windows
   - Mensagem de erro completa
   - Prints de tela do problema

---

## 📝 Notas Importantes

- ⚠️ **NUNCA compartilhe** suas credenciais de login
- ⚠️ Sempre faça **backup** dos seus arquivos Excel antes de processar
- ⚠️ Teste com poucos registros primeiro antes de processar centenas
- ⚠️ Mantenha o programa atualizado para correções e melhorias
- ⚠️ Use uma conexão de internet estável para melhor desempenho

---

## 📄 Licença e Versão

**Versão:** 1.0
**Última atualização:** Janeiro 2026
**Desenvolvido para:** AGU - Automação SAGGESTAO

---

**Bom trabalho! 🚀**
