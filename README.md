# 🚀 Gerenciador de Pedidos Omie

Uma ferramenta de automação em Python que simplifica o faturamento separando pedidos de múltiplas filiais e importando-os automaticamente no ERP Omie.

## 📌 O que faz?

- **Separa dados**: Identifica pedidos únicos por CNPJ/Cliente
- **Calcula totais**: Exibe valor total de cada pedido (Qtd × Preço) em padrão brasileiro
- **Automatiza preenchimento**: Preenche cabeçalho e itens no template da Omie
- **Gera lotes**: Baixa múltiplos pedidos em arquivo ZIP compactado

## 🛠️ Como funciona?

O sistema opera em 3 etapas através de um painel web local:

1. **Importação**: Upload da planilha de dados (aba FINAL) e template Omie
2. **Visualização**: Agrupa por cliente, calcula valores e exibe lista organizada
3. **Processamento**: Seleciona lojas, injeta dados no Excel e gera arquivos prontos

## 💻 Instalação

### Pré-requisitos
- Python 3.7+

### Instalando dependências
```powershell
python -m pip install streamlit pandas openpyxl
```

### Executando
```powershell
python -m streamlit run app.py
```
O navegador abrirá em `http://localhost:8501`

## 📋 Mapeamento de Dados

| Coluna | Dado | Destino |
|--------|------|---------|
| A | CNPJ | Célula D7 |
| B | Cliente/Loja | Nome do Arquivo |
| C | UF | Visualização no Painel |
| E | Produto | Coluna D (Item) |
| F | Local de Estoque | Coluna E (Item) |
| G | Quantidade | Coluna F (Item) |
| H | Preço Unitário | Coluna G (Item) |
| I | Nº do Pedido | Célula K7 |

*Os itens são inseridos a partir da Linha 22 no arquivo de destino.*

## ✒️ Notas Importantes

- **Segurança**: Processamento em memória, nenhum dado salvo permanentemente
- **Macros**: Lê arquivos .xlsm sem corromper dados
- **Data**: Previsão de Faturamento preenchida automaticamente com data do processamento
- **Erro zero**: Elimina digitação manual, garantindo integridade dos dados

## 📖 Benefícios

✅ Reduz erros humanos  
✅ Processa dezenas de pedidos em segundos  
✅ Padroniza layout de importação  
✅ Permite conferência prévia de valores  

## 📄 Licença

MIT License - Copyright (c) 2026 Vinicius Emanuel