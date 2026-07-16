import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from io import BytesIO
from datetime import datetime
import zipfile
import math
import re

# Configuração da Página
st.set_page_config(page_title="Gerenciador de Pedidos Omie", layout="wide")

st.title("ฅʕ•̫͡•ʔฅ Sistema de Separação de Pedidos - Omie")

# --- FUNÇÃO AUXILIAR PARA DIVIDIR PEDIDOS ---
def dividir_pedido(dados_loja, dividir=False):
    """
    Divide um pedido em duas metades se solicitado.
    Para números ímpares, a primeira metade fica com mais itens.
    
    Args:
        dados_loja: DataFrame com os dados da loja
        dividir: bool, se True divide em 2
    
    Returns:
        Lista de DataFrames (1 se não dividir, 2 se dividir)
    """
    if not dividir or len(dados_loja) == 1:
        return [dados_loja]
    
    # Calcular ponto de divisão (primeira metade maior para números ímpares)
    total_itens = len(dados_loja)
    primeira_metade_qtd = math.ceil(total_itens / 2)
    
    # Dividir o DataFrame
    primeira_metade = dados_loja.iloc[:primeira_metade_qtd]
    segunda_metade = dados_loja.iloc[primeira_metade_qtd:]
    
    return [primeira_metade, segunda_metade]


def normalizar_numero(valor):
    if pd.isna(valor):
        return None
    if isinstance(valor, (int, float)):
        return valor

    texto = str(valor).strip().replace(" ", "")
    if not texto:
        return None

    # Extrai apenas a parte numerica para lidar com casos como "15 un", "R$ 1.234,56"
    partes = re.findall(r"-?\d+[\d.,]*", texto)
    if not partes:
        return None
    texto = partes[0]

    if "," in texto and "." in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "," in texto:
        texto = texto.replace(",", ".")

    try:
        return float(texto)
    except ValueError:
        return None


def carregar_dados_final(dados_file):
    # Tenta leitura padrao (linha 3 como cabecalho)
    tentativas = [
        {"skiprows": 2, "header": 0},
        {"skiprows": 2, "header": None},
        {"skiprows": 0, "header": 0},
        {"skiprows": 0, "header": None},
    ]

    ultimo_erro = None
    for cfg in tentativas:
        try:
            dados_file.seek(0)
            df = pd.read_excel(
                dados_file,
                sheet_name='FINAL',
                skiprows=cfg["skiprows"],
                header=cfg["header"],
                engine='openpyxl'
            )

            if df is None or df.empty or df.shape[1] < 9:
                continue

            df_cols = df.iloc[:, [0, 1, 2, 4, 5, 6, 7, 8]].copy()
            df_cols.columns = ['CNPJ', 'CLIENTE', 'UF', 'PRODUTO', 'LOCAL', 'QTD', 'PRECO', 'PEDIDO']
            return df_cols
        except Exception as erro:
            ultimo_erro = erro

    if ultimo_erro:
        raise ValueError(f"Nao foi possivel ler a aba FINAL com o layout esperado: {ultimo_erro}")
    raise ValueError("Nao foi possivel ler a aba FINAL com o layout esperado.")

# --- ÁREA DE UPLOAD ---
col_up1, col_up2 = st.columns(2)
with col_up1:
    dados_file = st.file_uploader("1. Planilha de Dados (Aba 'FINAL' - .xlsx ou .xlsm)", type=["xlsx", "xlsm"])
with col_up2:
    template_file = st.file_uploader("2. Template Omie em Branco (.xlsx)", type=["xlsx"])

if dados_file and template_file:
    try:
        df_cols = carregar_dados_final(dados_file)
        
        # Limpeza de dados nulos
        df_cols = df_cols.dropna(subset=['CNPJ', 'CLIENTE'])
        df_cols['CLIENTE'] = df_cols['CLIENTE'].astype(str).str.strip()
        df_cols = df_cols[df_cols['CLIENTE'] != ""]

        # Normalização dos campos numéricos para evitar erro ao multiplicar string por float
        df_cols['QTD'] = df_cols['QTD'].apply(normalizar_numero)
        df_cols['PRECO'] = df_cols['PRECO'].apply(normalizar_numero)
        qtd_invalidas = int(df_cols['QTD'].isna().sum())
        preco_invalidos = int(df_cols['PRECO'].isna().sum())
        df_cols = df_cols.dropna(subset=['QTD', 'PRECO'])

        if qtd_invalidas > 0 or preco_invalidos > 0:
            st.warning(
                f"Foram ignoradas linhas com valores invalidos. QTD invalidas: {qtd_invalidas} | PRECO invalidos: {preco_invalidos}."
            )

        if df_cols.empty:
            st.error("Nenhum item valido foi encontrado na aba FINAL apos o tratamento dos dados.")
            st.stop()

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

        if resumo.empty:
            st.error("Nenhum pedido foi encontrado para exibir. Verifique se a aba FINAL possui dados nas colunas esperadas.")
            st.stop()

        st.divider()
        st.subheader("📋 Lista de Pedidos Encontrados")
        
        # --- INTERFACE DE SELEÇÃO ---
        selecionar_todos = st.checkbox("Selecionar Todas as Lojas")
        resumo.insert(0, 'Selecionar', selecionar_todos)
        resumo.insert(len(resumo.columns), 'Dividir em 2?', False)

        # Configuração da Tabela Interativa
        df_selecao = st.data_editor(
            resumo,
            column_config={
                "Selecionar": st.column_config.CheckboxColumn("Selecionar", default=False),
                "Dividir em 2?": st.column_config.CheckboxColumn("Dividir em 2?", default=False),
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

        lojas_selecionadas = df_selecao[df_selecao['Selecionar'] == True].copy()

        if len(lojas_selecionadas) > 0:
            total_geral = lojas_selecionadas['TOTAL_ITEM'].sum()
            
            # Formatação manual para Garantir o R$ 0.000,00 no padrão BR
            valor_formatado = f"{total_geral:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
            st.metric("Total dos Pedidos Selecionados", f"R$ {valor_formatado}")
            
            if st.button("Gerar e Baixar Pedidos em Lote (.ZIP)"):
                data_hoje = datetime.now().strftime('%d/%m/%Y')
                zip_buffer = BytesIO()
                
                with zipfile.ZipFile(zip_buffer, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
                    for idx, row in lojas_selecionadas.iterrows():
                        loja = row['CLIENTE']
                        dividir = row['Dividir em 2?']
                        
                        dados_loja = df_cols[df_cols['CLIENTE'] == loja]
                        
                        # Dividir pedido se solicitado
                        pedidos = dividir_pedido(dados_loja, dividir)
                        
                        # Gerar arquivo(s) para cada parte do pedido
                        for num_parte, dados_pedido in enumerate(pedidos, start=1):
                            output = BytesIO()
                            template_file.seek(0)
                            wb = load_workbook(template_file)
                            ws = wb.active
                            
                            # Preenchimento Cabeçalho
                            ws['D7'] = str(dados_pedido['CNPJ'].iloc[0])
                            ws['E7'] = data_hoje
                            
                            # Se dividido, adicionar sufixo ao número do pedido
                            if dividir and len(pedidos) > 1:
                                numero_pedido = f"{dados_pedido['PEDIDO'].iloc[0]} - Parte {num_parte}"
                            else:
                                numero_pedido = str(dados_pedido['PEDIDO'].iloc[0])
                            
                            ws['K7'] = numero_pedido
                            
                            # Preenchimento de Itens (Linha 22 em diante)
                            for i, item in enumerate(dados_pedido.itertuples(), start=22):
                                ws[f'D{i}'] = item.PRODUTO
                                ws[f'E{i}'] = item.LOCAL
                                ws[f'F{i}'] = item.QTD
                                ws[f'G{i}'] = item.PRECO
                            
                            wb.save(output)
                            
                            # Nome do arquivo com sufixo se dividido
                            if dividir and len(pedidos) > 1:
                                nome_arquivo_excel = f"Pedido_{loja.replace(' ', '_')}_Parte_{num_parte}.xlsx"
                            else:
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
