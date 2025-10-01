# Simple Copy - Sistema de Importação de Anexos Excel

## 📋 Visão Geral

O **Simple Copy** é um sistema Google Apps Script desenvolvido para automatizar a importação de anexos Excel de emails do Gmail para planilhas do Google Sheets. O sistema foi especificamente projetado para processar relatórios financeiros de duas administradoras: **BTG** e **Genial**.

### Funcionalidades Principais
- ✅ Importação automática de anexos Excel do Gmail
- ✅ Classificação inteligente por administradora, fundo e tipo de arquivo  
- ✅ Filtros personalizáveis por data, fundo e tipo
- ✅ Navegação automática entre abas criadas
- ✅ Processamento específico para arquivos BTG Extrato
- ✅ Conversão automática de valores financeiros

---

## 🚀 Configuração Inicial

### Pré-requisitos
1. **Google Apps Script** habilitado
2. **Drive API** habilitada no projeto
3. **Gmail** com label `antecipation` configurado
4. **Planilha Google Sheets** de destino

### Configurações do Sistema
```javascript
SIMPLE_COPY_CONFIG = {
  DEFAULT_LOOKBACK_DAYS: 4,    // Dias para buscar emails
  MAX_THREADS: 500,            // Máximo de threads processadas
  SOURCE_LABEL: 'antecipation', // Label do Gmail
  NAVIGATION_SHEET: 'File Navigation', // Aba de navegação
  MANUAL_SHEET: 'Manual Consolidation' // Aba manual
}
```

### Remetentes Reconhecidos
- **BTG**: `funding.reports@cloudwalk.io`
- **Genial**: `custodia.fidc@genial.com.vc`

---

## 📊 Estrutura de Nomenclatura

### Padrão de Nomes das Abas
```
ADMIN_FUND_TYPE_DATE
```

**Componentes:**
- **ADMIN**: `B` (BTG) ou `G` (Genial)
- **FUND**: Código do fundo (AK, B1-B4, KA, PI, AI)
- **TYPE**: Tipo de arquivo (C, S, E, ES)
- **DATE**: Data no formato DDMM

**Exemplos:**
- `B_AK_E_0110` = BTG, Akira, Extrato, 01/10
- `G_PI_S_1509` = Genial, PI, Subordinada, 15/09

### Códigos de Fundos
| Código | Fundo |
|--------|-------|
| **AK** | Akira |
| **B1** | Big Picture I |
| **B2** | Big Picture II |
| **B3** | Big Picture III |
| **B4** | Big Picture IV |
| **KA** | Kick Ass |
| **PI** | PI |
| **AI** | AI |

### Tipos de Arquivo
| Código | Descrição |
|--------|-----------|
| **C** | Classe (Carteira) |
| **S** | Subordinada |
| **E** | Extrato |
| **ES** | Extrato Subordinada |

---

## 🎯 Como Usar

### 1. Execução Automática (Recomendado)
1. Abra a planilha Google Sheets
2. Acesse o menu **"Simple Copy"** → **"Add Files Custom"**
3. Configure os filtros desejados:
   - **Data**: YYYY-MM-DD ou número de dias (ex: 7)
   - **Fundo**: AK, B1, B2, B3, B4, KA, PI, AI (ou vazio para todos)
   - **Tipo**: C, S, E, ES (ou vazio para todos)
4. Clique **OK** para executar

### 2. Execução via Botão de Navegação
1. Acesse a aba **"File Navigation"**
2. Marque a checkbox na célula **B3**
3. O sistema executará com configurações padrão

### 3. Execução Programática
```javascript
// Executar com filtros específicos
copyAllFiles({
  targetDateIso: '2025-10-01',
  fundCode: 'AK',
  typeCode: 'E'
});

// Executar apenas arquivos Genial
copyAllFiles({ runGenialOnly: true });
```

---

## 🔧 Funcionalidades Avançadas

### Filtro BTG Extrato
O sistema aplica automaticamente um filtro especial para arquivos BTG Extrato:
- **Remove** linhas que não correspondem à data da aba
- **Mantém** apenas transações do dia específico
- **Converte** valores da coluna Financeiro para números na coluna G

### Limpeza Automática
```javascript
// Limpar todas as abas geradas (mantém Navigation e Manual)
clearGeneratedTabs();

// Limpar arquivos temporários órfãos
cleanupOrphanedTemps_();
```

### Atualização de Navegação
```javascript
// Atualizar links de navegação
updateNavigation();
```

---

## 📋 Validações e Regras

### Arquivos Genial
- **Requer** PDF correspondente para cada Excel
- **Nomenclatura** deve coincidir (ex: `relatorio.xlsx` + `relatorio.pdf`)

### Arquivos BTG  
- **Processa** todos os Excel encontrados
- **Aplicação** automática do filtro de data para tipo Extrato

### Filtros de Data
- **Formato ISO**: YYYY-MM-DD (ex: 2025-10-01)
- **Dias retroativos**: Número inteiro (ex: 7 para últimos 7 dias)
- **Padrão**: 4 dias se não especificado

---

## 🎨 Interface e Navegação

### Menu Simple Copy
- **Add Files Custom**: Importação com filtros personalizados
- **Clean**: Limpar todas as abas geradas
- **Update Navigation**: Atualizar aba de navegação

### Aba File Navigation
- **Resumo** de processamento
- **Instruções** de uso
- **Links diretos** para todas as abas criadas
- **Botão de execução** rápida

### Formatação Automática
- **Largura das colunas** otimizada por tipo de arquivo
- **Quebra de texto** configurada automaticamente
- **Formato de texto** aplicado para preservar dados

---

## ⚠️ Troubleshooting

### Problemas Comuns

**1. "Drive advanced service unavailable"**
```
Solução: Habilitar Drive API no Google Apps Script
- Resources → Advanced Google Services → Drive API: ON
```

**2. Arquivos não encontrados**
```
Verificar:
- Label 'antecipation' aplicado aos emails
- Emails não estão na inbox
- Período de busca adequado
```

**3. Abas não criadas**
```
Possíveis causas:
- Nome da aba já existe (não sobrescreve)
- Arquivo Excel corrompido
- Falta de permissões no Drive
```

**4. Genial: Excel sem PDF correspondente**
```
Verificar:
- PDF com mesmo nome do Excel existe
- Extensões corretas (.xlsx + .pdf)
- Ambos anexados no mesmo email
```

### Logs e Monitoramento
```javascript
// Visualizar logs no Apps Script
console.log() // Mensagens aparecem em Executions

// Toast notifications durante execução
TOAST_ENABLED = true // Ativado automaticamente durante copyAllFiles()
```

---

## 📈 Fórmulas Genial Logic

O arquivo `Genial_Logic.txt` contém uma fórmula complexa para extração de dados das abas Genial:

### Estrutura da Fórmula
- **BTG (_B)**: Extrai dados de colunas específicas baseado no tipo
- **Genial (_G)**: Busca valores por padrões de texto e posição
- **Validações**: Múltiplas verificações de existência de dados

### Tipos Suportados
**BTG:**
- **E (Extrato)**: LIQ, AMO, LIB, APL, RES
- **S (Subordinada)**: SUB (patrimônio)
- **C (Classe)**: CAR (recebíveis), FDI (operações)

**Genial:**
- **E (Extrato)**: AQU, REC, APL, RES
- **S (Subordinada)**: PAT (patrimônio)
- **C (Classe)**: ITAU, AJU, LIQ, TOT

---

## 🔄 Fluxo de Execução

```mermaid
graph TD
    A[Iniciar Simple Copy] --> B[Buscar emails com label]
    B --> C[Filtrar por data/fundo/tipo]
    C --> D[Processar cada email]
    D --> E{Tipo de remetente}
    E -->|BTG| F[Processar Excel diretamente]
    E -->|Genial| G[Verificar PDF correspondente]
    G --> H[Processar Excel se PDF existe]
    F --> I[Criar aba com nome padronizado]
    H --> I
    I --> J[Aplicar formatação]
    J --> K{É BTG Extrato?}
    K -->|Sim| L[Aplicar filtro de data]
    K -->|Não| M[Finalizar aba]
    L --> N[Converter coluna Financeiro]
    N --> M
    M --> O[Atualizar navegação]
    O --> P[Concluído]
```

---

## 📞 Suporte e Manutenção

### Configurações Modificáveis
- **Período de busca**: Alterar `DEFAULT_LOOKBACK_DAYS`
- **Máximo de threads**: Ajustar `MAX_THREADS`
- **Label do Gmail**: Modificar `SOURCE_LABEL`

### Extensibilidade
- **Novos remetentes**: Adicionar em `SENDERS`
- **Novos fundos**: Expandir `mapFundToCode_()`
- **Novos tipos**: Estender `mapFileToType_()`

### Backup e Versionamento
- **Código fonte**: Manter backup do arquivo .gs
- **Configurações**: Documentar alterações personalizadas
- **Dados**: Backup regular das planilhas processadas

---

*Versão: 1.0 | Última atualização: Outubro 2025*
