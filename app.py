import hashlib
import inspect
import math
import re
import zipfile
from datetime import datetime
from io import BytesIO

import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import load_workbook


def normalizar_numero(valor):
    """Extrai e converte um valor numérico (incluindo textos como '5cx', '7un', 'R$ 1.234,56')."""
    if isinstance(valor, bool) or pd.isna(valor):
        return None
    if isinstance(valor, (int, float, np.integer, np.floating)):
        numero = float(valor)
        return numero if math.isfinite(numero) else None

    texto = str(valor).strip().replace(" ", "")
    if not texto:
        return None

    # Extrai apenas a parte numérica para lidar com casos como "5cx", "15 un", "R$ 1.234,56"
    partes = re.findall(r"-?\d+[\d.,]*", texto)
    if not partes:
        return None
    texto = partes[0].rstrip(".,")
    if not texto or texto == "-":
        return None

    if "," in texto and "." in texto:
        # Decide qual é o separador decimal pela última ocorrência
        if texto.rfind(",") > texto.rfind("."):
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", "")
    elif "," in texto:
        if texto.count(",") > 1:
            texto = texto.replace(",", "")
        else:
            texto = texto.replace(",", ".")
    elif "." in texto and texto.count(".") > 1:
        texto = texto.replace(".", "")

    try:
        numero = float(texto)
        return numero if math.isfinite(numero) else None
    except ValueError:
        return None


def formatar_quantidade_excel(valor):
    """Retorna int quando a quantidade é inteira (ex.: 3.0 -> 3) para escrita limpa no Excel."""
    if isinstance(valor, (int, np.integer)) and not isinstance(valor, bool):
        return int(valor)
    if isinstance(valor, (float, np.floating)):
        numero = float(valor)
        if math.isfinite(numero) and numero.is_integer():
            return int(numero)
        return numero
    return valor


def formatar_valor_texto(valor):
    """Formata códigos/números lidos do Excel sem sufixo '.0' indesejado."""
    if pd.isna(valor):
        return ""
    if isinstance(valor, (int, np.integer)) and not isinstance(valor, bool):
        return str(int(valor))
    if isinstance(valor, (float, np.floating)):
        numero = float(valor)
        if math.isfinite(numero) and numero.is_integer():
            return str(int(numero))
        return str(numero)
    return str(valor).strip()


def primeiro_valor_valido(serie):
    """Retorna o primeiro valor não nulo e não vazio de uma série formatado como texto."""
    for valor in serie:
        texto = formatar_valor_texto(valor)
        if texto:
            return texto
    return ""


def sanitizar_nome_arquivo(texto):
    """Remove caracteres inválidos para nome de arquivo mantendo leitura clara."""
    limpo = re.sub(r'[\\/:*?"<>|]+', "_", str(texto).strip())
    limpo = re.sub(r"\s+", "_", limpo)
    limpo = re.sub(r"_+", "_", limpo).strip("_")
    return limpo or "sem_nome"


def formatar_moeda_br(valor):
    """Formata número float no padrão monetário brasileiro (1.234,56)."""
    return f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _flag_ativa(valor):
    """Converte checkbox/flag potencialmente NA para bool puro."""
    return bool(pd.notna(valor) and valor)


def _chave_produto(valor, fallback):
    """Normaliza código/descrição do produto para balanceamento consistente entre pedidos."""
    texto = formatar_valor_texto(valor)
    if not texto:
        return fallback
    return re.sub(r"\s+", " ", texto).upper()


def _extrair_quantidade_numerica(qtd):
    """Converte uma quantidade para int (se inteira) ou float (se fracionária)."""
    if isinstance(qtd, (int, np.integer)) and not isinstance(qtd, bool):
        return int(qtd)
    numero = normalizar_numero(qtd)
    if numero is None:
        raise ValueError(f"Quantidade inválida para divisão: {qtd!r}")
    if numero.is_integer():
        return int(numero)
    return numero


def _loja_e_indivisivel(df):
    """Retorna True quando é matematicamente impossível gerar 2 partes positivas para a loja."""
    qtds_positivas = []
    for valor in df["QTD"]:
        qtd = _extrair_quantidade_numerica(valor)
        if qtd > 0:
            qtds_positivas.append(qtd)
    if not qtds_positivas:
        return True
    if len(qtds_positivas) == 1 and isinstance(qtds_positivas[0], int) and qtds_positivas[0] <= 1:
        return True
    return False


def _dividir_uma_passada(itens_ativos):
    """
    Executa uma passada de divisão 50/50 balanceada por produto entre as lojas ativas.

    Para cada produto com soma total inteira T entre os pedidos divididos:
      - Se T for par: soma na Parte 1 = T/2 e soma na Parte 2 = T/2 (ex.: 14 -> 7 e 7).
      - Se T for ímpar: soma na Parte 1 = (T+1)/2 e soma na Parte 2 = (T-1)/2 (ex.: 19 -> 10 e 9).
    Cada item individual permanece dividido 50/50 (diferença máxima de 1 unidade para ímpares)
    e a escolha de quais lojas recebem a unidade extra equilibra o total geral de cada loja.
    """
    pares_por_loja = {}
    impares_por_produto = {}
    ordem_aparicao_produto = {}
    tem_coluna_produto = all("PRODUTO" in df.columns for _, _, df in itens_ativos)

    for ordem_loja, loja, df in itens_ativos:
        pares = []
        for row_idx in range(len(df)):
            qtd = _extrair_quantidade_numerica(df["QTD"].iat[row_idx])
            if qtd <= 0:
                pares.append((qtd, 0))
            elif isinstance(qtd, int):
                if qtd % 2 == 0:
                    metade = qtd // 2
                    pares.append((metade, metade))
                else:
                    pares.append(None)
                    fallback = f"__linha_{ordem_loja}_{row_idx}"
                    chave = (
                        _chave_produto(df["PRODUTO"].iat[row_idx], fallback)
                        if tem_coluna_produto
                        else fallback
                    )
                    if chave not in ordem_aparicao_produto:
                        ordem_aparicao_produto[chave] = len(ordem_aparicao_produto)
                    impares_por_produto.setdefault(chave, []).append(
                        (ordem_loja, loja, row_idx, qtd)
                    )
            else:
                primeira = round(qtd / 2.0, 6)
                segunda = round(qtd - primeira, 6)
                pares.append((primeira, segunda))

        pares_por_loja[loja] = pares

    # Fixa primeiro produtos com menos ocorrências ímpares (ex.: ímpares únicos vão para Parte 1)
    # e usa os produtos com mais ocorrências para equilibrar o saldo (Parte 1 - Parte 2) por loja.
    chaves_ordenadas = sorted(
        impares_por_produto.keys(),
        key=lambda c: (len(impares_por_produto[c]), ordem_aparicao_produto[c]),
    )
    saldo_loja = {loja: 0 for _, loja, _ in itens_ativos}

    for chave in chaves_ordenadas:
        ocorrencias = impares_por_produto[chave]
        extras_p1 = (len(ocorrencias) + 1) // 2

        escolhidos_idx = set()
        for _ in range(extras_p1):
            melhor_pos = min(
                (i for i in range(len(ocorrencias)) if i not in escolhidos_idx),
                key=lambda i: (
                    saldo_loja[ocorrencias[i][1]],
                    0 if ocorrencias[i][3] == 1 else 1,
                    ocorrencias[i][0],
                    ocorrencias[i][2],
                ),
            )
            escolhidos_idx.add(melhor_pos)
            _, loja_esc, row_esc, inteiro_esc = ocorrencias[melhor_pos]
            pares_por_loja[loja_esc][row_esc] = ((inteiro_esc + 1) // 2, inteiro_esc // 2)
            saldo_loja[loja_esc] += 1

        for i, (_, loja_rest, row_rest, inteiro_rest) in enumerate(ocorrencias):
            if i not in escolhidos_idx:
                pares_por_loja[loja_rest][row_rest] = (inteiro_rest // 2, (inteiro_rest + 1) // 2)
                saldo_loja[loja_rest] -= 1

    resultado = {}
    for _, loja, df in itens_ativos:
        pares = pares_por_loja[loja]
        primeira_metade = df.copy()
        segunda_metade = df.copy()

        primeira_metade["QTD"] = [par[0] for par in pares]
        segunda_metade["QTD"] = [par[1] for par in pares]

        # Remove linhas zeradas em ambas as metades (ex.: item com QTD = 1 vai apenas para 1 parte)
        primeira_metade = primeira_metade[primeira_metade["QTD"] > 0].reset_index(drop=True)
        segunda_metade = segunda_metade[segunda_metade["QTD"] > 0].reset_index(drop=True)

        if "TOTAL_ITEM" in df.columns and "PRECO" in df.columns:
            primeira_metade["TOTAL_ITEM"] = primeira_metade["QTD"] * primeira_metade["PRECO"]
            segunda_metade["TOTAL_ITEM"] = segunda_metade["QTD"] * segunda_metade["PRECO"]

        resultado[loja] = (primeira_metade, segunda_metade)

    return resultado


def dividir_lote_pedidos(pedidos_por_loja):
    """
    Divide um lote de pedidos de lojas em duas partes (50/50) balanceando os arredondamentos
    de quantidades ímpares por produto entre todas as lojas efetivamente divididas.

    Args:
        pedidos_por_loja: iterável de tuplas (nome_loja, dados_loja_df)

    Returns:
        dict {nome_loja: lista_de_DataFrames} (2 DataFrames se dividido, 1 se indivisível, [] se vazio)
    """
    resultado = {}
    ativos = []

    for ordem, (loja, dados_loja) in enumerate(pedidos_por_loja):
        if dados_loja is None or dados_loja.empty:
            resultado[loja] = []
            continue

        df_limpo = dados_loja.copy().reset_index(drop=True)
        if _loja_e_indivisivel(df_limpo):
            resultado[loja] = [df_limpo]
        else:
            ativos.append((ordem, loja, df_limpo))

    while ativos:
        tentativa = _dividir_uma_passada(ativos)
        novos_indivisiveis = set()

        for _, loja, df_limpo in ativos:
            p1, p2 = tentativa[loja]
            if p1.empty or p2.empty:
                novos_indivisiveis.add(loja)
                resultado[loja] = [df_limpo]

        if not novos_indivisiveis:
            for _, loja, _ in ativos:
                p1, p2 = tentativa[loja]
                resultado[loja] = [p1, p2]
            break

        # Recalcula apenas com as lojas efetivamente divisíveis para manter o total 50/50 exato
        ativos = [item for item in ativos if item[1] not in novos_indivisiveis]

    return resultado


def dividir_pedido(dados_loja, dividir=False):
    """
    Divide a quantidade (QTD) de cada item do pedido em duas metades se solicitado.
    Para quantidades inteiras ímpares, a primeira metade fica com mais itens (ceil/floor),
    balanceando linhas repetidas do mesmo produto quando existirem.
    Linhas zeradas após a divisão são removidas; se não for possível formar 2 partes,
    retorna o pedido original em uma única parte.

    Args:
        dados_loja: DataFrame com os dados da loja
        dividir: bool, se True divide as quantidades de cada item em 2 partes

    Returns:
        Lista de DataFrames (1 se não dividir ou se indivisível; 2 se dividir)
    """
    if dados_loja is None or dados_loja.empty:
        return []

    if not _flag_ativa(dividir):
        return [dados_loja.copy().reset_index(drop=True)]

    return dividir_lote_pedidos([("__unico__", dados_loja)])["__unico__"]


def calcular_resumo_produtos_divididos(partes_por_loja):
    """
    Consolida o total de cada produto nas Partes 1 (- 1) e Partes 2 (- 2)
    para conferência da divisão 50/50 do lote.
    """
    totais = {}
    nomes_exibicao = {}

    for partes in partes_por_loja.values():
        if len(partes) != 2:
            continue
        p1, p2 = partes
        for idx_parte, df_parte in enumerate((p1, p2)):
            if "PRODUTO" not in df_parte.columns:
                continue
            for _, row in df_parte.iterrows():
                nome = formatar_valor_texto(row["PRODUTO"]) or "(sem nome)"
                chave = re.sub(r"\s+", " ", nome).upper()
                if chave not in nomes_exibicao:
                    nomes_exibicao[chave] = nome
                    totais[chave] = [0.0, 0.0]
                totais[chave][idx_parte] += float(row["QTD"])

    linhas = []
    for chave in sorted(nomes_exibicao.keys()):
        q1, q2 = totais[chave]
        q1_fmt = formatar_quantidade_excel(round(q1, 6))
        q2_fmt = formatar_quantidade_excel(round(q2, 6))
        total_fmt = formatar_quantidade_excel(round(q1 + q2, 6))
        linhas.append(
            {
                "Produto": nomes_exibicao[chave],
                "Total Original": total_fmt,
                "Parte 1 (- 1)": q1_fmt,
                "Parte 2 (- 2)": q2_fmt,
            }
        )
    return linhas


def formatar_numero_pedido_parte(pedido_base, num_parte, foi_dividido):
    """Retorna o número do pedido formatado com sufixo ' - 1' ou ' - 2' quando dividido."""
    base = formatar_valor_texto(pedido_base)
    if foi_dividido:
        return f"{base} - {num_parte}" if base else str(num_parte)
    return base


def carregar_dados_final(dados_file):
    """Lê a aba FINAL tentando as variações esperadas de cabeçalho."""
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
                sheet_name="FINAL",
                skiprows=cfg["skiprows"],
                header=cfg["header"],
                engine="openpyxl",
            )

            if df is None or df.empty or df.shape[1] < 9:
                continue

            df_cols = df.iloc[:, [0, 1, 2, 4, 5, 6, 7, 8]].copy()
            df_cols.columns = ["CNPJ", "CLIENTE", "UF", "PRODUTO", "LOCAL", "QTD", "PRECO", "PEDIDO"]
            return df_cols
        except Exception as erro:
            ultimo_erro = erro

    if ultimo_erro:
        raise ValueError(f"Nao foi possivel ler a aba FINAL com o layout esperado: {ultimo_erro}")
    raise ValueError("Nao foi possivel ler a aba FINAL com o layout esperado.")


def gerar_zip_pedidos(
    df_cols, lojas_selecionadas, template_bytes, data_hoje=None, partes_por_loja=None
):
    """
    Gera o arquivo ZIP em memória com as planilhas preenchidas do template Omie.
    Quando várias lojas são marcadas para dividir, balanceia os arredondamentos de itens
    ímpares por produto para que o total consolidado fique exatamente 50/50
    (ex.: 14 -> 7 e 7; 19 -> 10 e 9).

    Returns:
        Tupla (zip_bytes, resumo_arquivos, avisos)
    """
    data_emissao = data_hoje or datetime.now().strftime("%d/%m/%Y")
    zip_buffer = BytesIO()
    resumo_arquivos = []
    avisos = []
    nomes_usados = set()

    if partes_por_loja is None:
        lote_para_dividir = [
            (row["CLIENTE"], df_cols[df_cols["CLIENTE"] == row["CLIENTE"]].copy())
            for _, row in lojas_selecionadas.iterrows()
            if _flag_ativa(row["Dividir em 2?"])
        ]
        partes_por_loja = dividir_lote_pedidos(lote_para_dividir)

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED, False) as zip_file:
        for _, row in lojas_selecionadas.iterrows():
            loja = row["CLIENTE"]
            dividir = _flag_ativa(row["Dividir em 2?"])

            dados_loja = df_cols[df_cols["CLIENTE"] == loja].copy()
            if dados_loja.empty:
                continue

            # Obtém CNPJ e Nº do Pedido a partir de todos os itens da loja antes de dividir,
            # evitando perda caso alguma linha tenha QTD = 1 e saia de uma das partes.
            cnpj_loja = primeiro_valor_valido(dados_loja["CNPJ"])
            pedido_base = primeiro_valor_valido(dados_loja["PEDIDO"])

            if dividir:
                pedidos = partes_por_loja.get(loja)
                if pedidos is None:
                    pedidos = dividir_pedido(dados_loja, dividir=True)
            else:
                pedidos = [dados_loja.reset_index(drop=True)]

            foi_dividido = dividir and len(pedidos) > 1

            if dividir and not foi_dividido:
                identificador = pedido_base if pedido_base else "sem número"
                avisos.append(
                    f"A loja '{loja}' (pedido {identificador}) foi marcada para dividir, "
                    "mas não possui quantidades suficientes para gerar 2 partes. "
                    "Foi gerado 1 único pedido."
                )

            nome_loja_seguro = sanitizar_nome_arquivo(loja)

            for num_parte, dados_pedido in enumerate(pedidos, start=1):
                output = BytesIO()
                wb = load_workbook(BytesIO(template_bytes))
                ws = wb.active

                # Preenchimento Cabeçalho
                ws["D7"] = cnpj_loja
                ws["E7"] = data_emissao

                numero_pedido = formatar_numero_pedido_parte(pedido_base, num_parte, foi_dividido)
                ws["K7"] = numero_pedido

                # Preenchimento de Itens (Linha 22 em diante)
                for i, item in enumerate(dados_pedido.itertuples(index=False), start=22):
                    ws[f"D{i}"] = None if pd.isna(item.PRODUTO) else item.PRODUTO
                    ws[f"E{i}"] = None if pd.isna(item.LOCAL) else item.LOCAL
                    ws[f"F{i}"] = formatar_quantidade_excel(item.QTD)
                    ws[f"G{i}"] = float(item.PRECO)

                wb.save(output)

                if foi_dividido:
                    base_nome = f"Pedido_{nome_loja_seguro}_Parte_{num_parte}"
                else:
                    base_nome = f"Pedido_{nome_loja_seguro}"

                nome_arquivo_excel = f"{base_nome}.xlsx"
                contador_dup = 2
                while nome_arquivo_excel in nomes_usados:
                    nome_arquivo_excel = f"{base_nome}_{contador_dup}.xlsx"
                    contador_dup += 1
                nomes_usados.add(nome_arquivo_excel)

                zip_file.writestr(nome_arquivo_excel, output.getvalue())

                resumo_arquivos.append(
                    {
                        "Loja": loja,
                        "Nº Pedido": numero_pedido,
                        "Itens": int(len(dados_pedido)),
                        "Qtd Total": formatar_quantidade_excel(dados_pedido["QTD"].sum()),
                        "Valor Total (R$)": float((dados_pedido["QTD"] * dados_pedido["PRECO"]).sum()),
                        "Dividido": "Sim" if foi_dividido else "Não",
                        "Arquivo": nome_arquivo_excel,
                    }
                )

    return zip_buffer.getvalue(), resumo_arquivos, avisos


def _kwargs_largura_total(func):
    """Retorna kwargs compatíveis com versões antigas e novas do Streamlit."""
    params = inspect.signature(func).parameters
    if "width" in params and params["width"].default == "stretch":
        return {"width": "stretch"}
    return {"use_container_width": True}


def _mesclar_edicoes_editor():
    """Preserva edições feitas no data_editor antes de atualizar checkboxes em massa."""
    tabela_base = st.session_state.get("tabela_base")
    if tabela_base is None:
        return

    version = st.session_state.get("editor_version", 0)
    editor_key = f"editor_pedidos_{version}"
    estado_editor = st.session_state.get(editor_key)
    if not isinstance(estado_editor, dict):
        return

    edited_rows = estado_editor.get("edited_rows", {})
    if not edited_rows:
        return

    tabela_atualizada = tabela_base.copy()
    for pos, alteracoes in edited_rows.items():
        idx = int(pos)
        if 0 <= idx < len(tabela_atualizada):
            for col, valor in alteracoes.items():
                if col in tabela_atualizada.columns:
                    tabela_atualizada.at[idx, col] = _flag_ativa(valor)

    st.session_state["tabela_base"] = tabela_atualizada


def _aplicar_checkbox_em_massa(coluna, checkbox_key):
    """Atualiza todos os itens de uma coluna checkbox sem perder edições da outra coluna."""
    _mesclar_edicoes_editor()
    tabela_base = st.session_state.get("tabela_base")
    if tabela_base is None:
        return

    version = st.session_state.get("editor_version", 0)
    st.session_state.pop(f"editor_pedidos_{version}", None)

    tabela_atualizada = tabela_base.copy()
    tabela_atualizada[coluna] = bool(st.session_state.get(checkbox_key, False))
    st.session_state["tabela_base"] = tabela_atualizada
    st.session_state["editor_version"] = version + 1


def main():
    # Configuração da Página
    st.set_page_config(page_title="Gerenciador de Pedidos Omie", layout="wide")

    st.title("ฅʕ•̫͡•ʔฅ Sistema de Separação de Pedidos - Omie")

    # --- ÁREA DE UPLOAD ---
    col_up1, col_up2 = st.columns(2)
    with col_up1:
        dados_file = st.file_uploader(
            "1. Planilha de Dados (Aba 'FINAL' - .xlsx ou .xlsm)", type=["xlsx", "xlsm"]
        )
    with col_up2:
        template_file = st.file_uploader("2. Template Omie em Branco (.xlsx)", type=["xlsx"])

    if not (dados_file and template_file):
        st.info("Aguardando upload dos arquivos.")
        return

    try:
        dados_bytes = dados_file.getvalue()
        template_bytes = template_file.getvalue()
        df_cols = carregar_dados_final(BytesIO(dados_bytes))

        # Limpeza de dados nulos
        df_cols = df_cols.dropna(subset=["CNPJ", "CLIENTE"])
        df_cols["CLIENTE"] = df_cols["CLIENTE"].astype(str).str.strip()
        df_cols = df_cols[df_cols["CLIENTE"] != ""]

        # Normalização dos campos numéricos para evitar erro ao multiplicar string por float
        df_cols["QTD"] = df_cols["QTD"].apply(normalizar_numero)
        df_cols["PRECO"] = df_cols["PRECO"].apply(normalizar_numero)
        qtd_invalidas = int(df_cols["QTD"].isna().sum())
        preco_invalidos = int(df_cols["PRECO"].isna().sum())
        df_cols = df_cols.dropna(subset=["QTD", "PRECO"])

        if qtd_invalidas > 0 or preco_invalidos > 0:
            st.warning(
                f"Foram ignoradas linhas com valores invalidos. "
                f"QTD invalidas: {qtd_invalidas} | PRECO invalidos: {preco_invalidos}."
            )

        if df_cols.empty:
            st.error("Nenhum item valido foi encontrado na aba FINAL apos o tratamento dos dados.")
            st.stop()

        # Cálculo financeiro por item
        df_cols["TOTAL_ITEM"] = df_cols["QTD"] * df_cols["PRECO"]

        # Agrupamento por Cliente (Loja)
        resumo = (
            df_cols.groupby("CLIENTE", as_index=False)
            .agg(
                {
                    "CNPJ": primeiro_valor_valido,
                    "UF": primeiro_valor_valido,
                    "PEDIDO": primeiro_valor_valido,
                    "TOTAL_ITEM": "sum",
                }
            )
            .sort_values("CLIENTE")
            .reset_index(drop=True)
        )

        if resumo.empty:
            st.error(
                "Nenhum pedido foi encontrado para exibir. "
                "Verifique se a aba FINAL possui dados nas colunas esperadas."
            )
            st.stop()

        # Inicializa ou reinicializa o estado da tabela apenas quando a planilha de dados mudar
        assinatura_dados = (
            dados_file.name,
            len(dados_bytes),
            hashlib.md5(dados_bytes).hexdigest(),
        )
        if st.session_state.get("tabela_assinatura") != assinatura_dados:
            tabela_inicial = resumo.copy()
            tabela_inicial.insert(0, "Selecionar", False)
            tabela_inicial.insert(len(tabela_inicial.columns), "Dividir em 2?", False)

            versao_anterior = st.session_state.get("editor_version", 0)
            st.session_state.pop(f"editor_pedidos_{versao_anterior}", None)

            st.session_state["tabela_assinatura"] = assinatura_dados
            st.session_state["tabela_base"] = tabela_inicial
            st.session_state["editor_version"] = versao_anterior + 1
            st.session_state["chk_selecionar_todos"] = False
            st.session_state["chk_dividir_todos"] = False
            st.session_state.pop("ultimo_zip", None)

        st.divider()
        st.subheader("📋 Lista de Pedidos Encontrados")

        # --- INTERFACE DE SELEÇÃO ---
        col_chk1, col_chk2 = st.columns(2)
        with col_chk1:
            st.checkbox(
                "Selecionar Todas as Lojas",
                key="chk_selecionar_todos",
                on_change=_aplicar_checkbox_em_massa,
                args=("Selecionar", "chk_selecionar_todos"),
            )
        with col_chk2:
            st.checkbox(
                "Dividir Todas as Lojas em 2? (50/50)",
                key="chk_dividir_todos",
                on_change=_aplicar_checkbox_em_massa,
                args=("Dividir em 2?", "chk_dividir_todos"),
            )

        editor_key = f"editor_pedidos_{st.session_state['editor_version']}"
        df_selecao = st.data_editor(
            st.session_state["tabela_base"],
            key=editor_key,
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
                "CNPJ": st.column_config.TextColumn("CNPJ"),
            },
            disabled=["CLIENTE", "UF", "PEDIDO", "TOTAL_ITEM", "CNPJ"],
            hide_index=True,
            **_kwargs_largura_total(st.data_editor),
        )

        mask_selecionar = df_selecao["Selecionar"].apply(_flag_ativa)
        mask_dividir = df_selecao["Dividir em 2?"].apply(_flag_ativa)

        lojas_dividir_nao_selecionadas = int((mask_dividir & ~mask_selecionar).sum())
        if lojas_dividir_nao_selecionadas > 0:
            st.info(
                f"Há {lojas_dividir_nao_selecionadas} loja(s) marcada(s) em 'Dividir em 2?' "
                "que ainda não estão marcadas em 'Selecionar'."
            )

        lojas_selecionadas = df_selecao[mask_selecionar].copy()
        lojas_selecionadas["Dividir em 2?"] = lojas_selecionadas["Dividir em 2?"].apply(_flag_ativa)

        if len(lojas_selecionadas) > 0:
            total_geral = float(lojas_selecionadas["TOTAL_ITEM"].sum())
            qtd_dividir = int(lojas_selecionadas["Dividir em 2?"].sum())

            col_m1, col_m2, col_m3 = st.columns(3)
            with col_m1:
                st.metric("Total dos Pedidos Selecionados", f"R$ {formatar_moeda_br(total_geral)}")
            with col_m2:
                st.metric("Lojas Selecionadas", str(len(lojas_selecionadas)))
            with col_m3:
                st.metric("Pedidos a Dividir (50/50)", str(qtd_dividir))

            assinatura_selecao = (
                assinatura_dados,
                hashlib.md5(template_bytes).hexdigest(),
                tuple(
                    (row["CLIENTE"], bool(row["Dividir em 2?"]))
                    for _, row in lojas_selecionadas.iterrows()
                ),
            )

            if st.button("Gerar e Baixar Pedidos em Lote (.ZIP)"):
                lote_para_dividir = [
                    (row["CLIENTE"], df_cols[df_cols["CLIENTE"] == row["CLIENTE"]].copy())
                    for _, row in lojas_selecionadas.iterrows()
                    if _flag_ativa(row["Dividir em 2?"])
                ]
                partes_por_loja = dividir_lote_pedidos(lote_para_dividir)
                zip_bytes, resumo_arquivos, avisos = gerar_zip_pedidos(
                    df_cols=df_cols,
                    lojas_selecionadas=lojas_selecionadas,
                    template_bytes=template_bytes,
                    partes_por_loja=partes_por_loja,
                )
                resumo_produtos = calcular_resumo_produtos_divididos(partes_por_loja)
                st.session_state["ultimo_zip"] = {
                    "assinatura": assinatura_selecao,
                    "bytes": zip_bytes,
                    "file_name": f"pedidos_omie_{datetime.now().strftime('%d%m_%H%M')}.zip",
                    "resumo": resumo_arquivos,
                    "resumo_produtos": resumo_produtos,
                    "avisos": avisos,
                }

            ultimo_zip = st.session_state.get("ultimo_zip")
            if ultimo_zip and ultimo_zip["assinatura"] == assinatura_selecao:
                for aviso in ultimo_zip["avisos"]:
                    st.warning(aviso)

                total_arquivos = len(ultimo_zip["resumo"])
                st.success(f"{total_arquivos} arquivo(s) gerado(s) com sucesso no lote .ZIP.")

                st.download_button(
                    label="⬇️ Baixar Tudo (.ZIP)",
                    data=ultimo_zip["bytes"],
                    file_name=ultimo_zip["file_name"],
                    mime="application/zip",
                )

                resumo_produtos = ultimo_zip.get("resumo_produtos", [])
                with st.expander("📄 Conferir arquivos gerados no ZIP", expanded=True):
                    df_resumo_zip = pd.DataFrame(ultimo_zip["resumo"])
                    if resumo_produtos:
                        aba_arquivos, aba_produtos = st.tabs(
                            ["📄 Arquivos no ZIP", "📊 Totais por Produto (50/50)"]
                        )
                        with aba_arquivos:
                            st.dataframe(
                                df_resumo_zip,
                                column_config={
                                    "Valor Total (R$)": st.column_config.NumberColumn(
                                        "Valor Total (R$)",
                                        format="R$ %.2f",
                                    ),
                                },
                                hide_index=True,
                                **_kwargs_largura_total(st.dataframe),
                            )
                        with aba_produtos:
                            df_resumo_prod = pd.DataFrame(resumo_produtos)
                            tot_orig = formatar_quantidade_excel(
                                round(float(df_resumo_prod["Total Original"].sum()), 6)
                            )
                            tot_p1 = formatar_quantidade_excel(
                                round(float(df_resumo_prod["Parte 1 (- 1)"].sum()), 6)
                            )
                            tot_p2 = formatar_quantidade_excel(
                                round(float(df_resumo_prod["Parte 2 (- 2)"].sum()), 6)
                            )
                            cp1, cp2, cp3 = st.columns(3)
                            with cp1:
                                st.metric("Total Dividido (Qtd)", str(tot_orig))
                            with cp2:
                                st.metric("Total Parte 1 (- 1)", str(tot_p1))
                            with cp3:
                                st.metric("Total Parte 2 (- 2)", str(tot_p2))
                            st.dataframe(
                                df_resumo_prod,
                                hide_index=True,
                                **_kwargs_largura_total(st.dataframe),
                            )
                    else:
                        st.dataframe(
                            df_resumo_zip,
                            column_config={
                                "Valor Total (R$)": st.column_config.NumberColumn(
                                    "Valor Total (R$)",
                                    format="R$ %.2f",
                                ),
                            },
                            hide_index=True,
                            **_kwargs_largura_total(st.dataframe),
                        )
        else:
            st.warning("Selecione as lojas na tabela para gerar os arquivos.")

    except Exception as e:
        st.error(f"Erro ao processar: {e}")


if __name__ == "__main__":
    main()
