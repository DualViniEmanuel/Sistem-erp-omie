import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from io import BytesIO
from datetime import datetime
import zipfile

# Configuração da Página
st.set_page_config(page_title="Gerenciador de Pedidos Omie", layout="wide")

st.title("ฅʕ•̫͡•ʔฅ Sistema de Separação de Pedidos - Omie")

# --- ÁREA DE UPLOAD ---
col_up1, col_up2 = st.columns(2)
with col_up1:
    dados_file = st.file_uploader("1. Planilha de Dados (Aba 'FINAL' - .xlsx ou .xlsm)", type=["xlsx", "xlsm"])
with col_up2:
    template_file = st.file_uploader("2. Template Omie em Branco (.xlsx)", type=["xlsx"])

if dados_file and template_file:
    try:
        # AJUSTE: skiprows=2 para começar a ler os dados a partir da LINHA 3 do Excel
        df = pd.read_excel(dados_file, sheet_name='FINAL', skiprows=2, engine='openpyxl')
        
        # Mapeamento e Limpeza (Colunas A, B, C, E, F, G, H, I)
        # Note: Se a linha 3 for o cabeçalho, os nomes abaixo devem bater. 
        # Se a linha 3 já forem dados, o pandas usará a linha 3 como nome de coluna.
        # Por segurança, selecionamos pelas posições:
        df_cols = df.iloc[:, [0, 1, 2, 4, 5, 6, 7, 8]].copy()
        df_cols.columns = ['CNPJ', 'CLIENTE', 'UF', 'PRODUTO', 'LOCAL', 'QTD', 'PRECO', 'PEDIDO']
        
        # Limpeza de dados nulos
        df_cols = df_cols.dropna(subset=['CNPJ', 'CLIENTE'])

        # Cálculo financeiro por item
        df_cols['TOTAL_ITEM'] = df_cols['QTD'] * df_cols['PRECO']
        
        # Agrupamento por Cliente (Loja)
        resumo = df_cols.groupby('CLIENTE').agg({
            'CNPJ': 'first',
            'UF': 'first',
            'PEDIDO': 'first',
            'TOTAL_ITEM': 'sum'
        }).reset_index()
        
        # Ordenação Alfabética
        resumo = resumo.sort_values('CLIENTE')

        st.divider()
        st.subheader("📋 Lista de Pedidos Encontrados")
        
        # --- INTERFACE DE SELEÇÃO ---
        selecionar_todos = st.checkbox("Selecionar Todas as Lojas")
        resumo.insert(0, 'Selecionar', selecionar_todos)

        # Configuração da Tabela Interativa
        df_selecao = st.data_editor(
            resumo,
            column_config={
                "Selecionar": st.column_config.CheckboxColumn("Selecionar", default=False),
                "CLIENTE": st.column_config.TextColumn("Loja"),
                "UF": st.column_config.TextColumn("UF", width="small"),
                "PEDIDO": st.column_config.TextColumn("Nº Pedido"),
                "TOTAL_ITEM": st.column_config.NumberColumn(
                    "Valor Total (R$)",
                    format="R$ %.2f",
                ),
                "CNPJ": st.column_config.TextColumn("CNPJ")
            },
            disabled=['CLIENTE', 'UF', 'PEDIDO', 'TOTAL_ITEM', 'CNPJ'],
            hide_index=True,
            use_container_width=True
        )

        lojas_selecionadas = df_selecao[df_selecao['Selecionar'] == True]['CLIENTE'].tolist()

        if len(lojas_selecionadas) > 0:
            total_geral = df_selecao[df_selecao['Selecionar'] == True]['TOTAL_ITEM'].sum()
            
            # Formatação manual para Garantir o R$ 0.000,00 no padrão BR
            valor_formatado = f"{total_geral:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            st.metric("Total dos Pedidos Selecionados", f"R$ {valor_formatado}")
            
            if st.button("Gerar e Baixar Pedidos em Lote (.ZIP)"):
                data_hoje = datetime.now().strftime('%d/%m/%Y')
                zip_buffer = BytesIO()
                
                with zipfile.ZipFile(zip_buffer, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
                    for loja in lojas_selecionadas:
                        dados_loja = df_cols[df_cols['CLIENTE'] == loja]
                        
                        output = BytesIO()
                        template_file.seek(0)
                        wb = load_workbook(template_file)
                        ws = wb.active
                        
                        # Preenchimento Cabeçalho
                        ws['D7'] = str(dados_loja['CNPJ'].iloc[0])
                        ws['E7'] = data_hoje
                        ws['K7'] = str(dados_loja['PEDIDO'].iloc[0])
                        
                        # Preenchimento de Itens (Linha 22 em diante)
                        for i, row in enumerate(dados_loja.itertuples(), start=22):
                            ws[f'D{i}'] = row.PRODUTO
                            ws[f'E{i}'] = row.LOCAL
                            ws[f'F{i}'] = row.QTD
                            ws[f'G{i}'] = row.PRECO
                        
                        wb.save(output)
                        nome_arquivo_excel = f"Pedido_{loja.replace(' ', '_')}.xlsx"
                        zip_file.writestr(nome_arquivo_excel, output.getvalue())

                st.download_button(
                    label="⬇️ Baixar Tudo (.ZIP)",
                    data=zip_buffer.getvalue(),
                    file_name=f"pedidos_omie_{datetime.now().strftime('%d%m_%H%M')}.zip",
                    mime="application/zip"
                )
        else:
            st.warning("Selecione as lojas na tabela para gerar os arquivos.")

    except Exception as e:
        st.error(f"Erro ao processar: {e}")
else:
    st.info("Aguardando upload dos arquivos.")