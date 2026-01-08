import streamlit as st
import pandas as pd

# Configuração da página
st.set_page_config(page_title="Conferência Shopee + Lucro", page_icon="💰", layout="wide")

# ==============================================================================
# 1. DADOS PADRÃO
# ==============================================================================
dados_padrao = [
    {"Nome Exato da Variação": "Tamanho P,Branco", "Lucro Líquido Unitário (R$)": -2.75},
    {"Nome Exato da Variação": "Tamanho P,Preto", "Lucro Líquido Unitário (R$)": -2.75},
    {"Nome Exato da Variação": "Tamanho M,Branco", "Lucro Líquido Unitário (R$)": 4.10},
    {"Nome Exato da Variação": "Tamanho M,Preto", "Lucro Líquido Unitário (R$)": 4.10},
    {"Nome Exato da Variação": "Tamanho G,Branco", "Lucro Líquido Unitário (R$)": 4.72},
    {"Nome Exato da Variação": "Tamanho G,Preto", "Lucro Líquido Unitário (R$)": 4.72},
    {"Nome Exato da Variação": "Kit 2 Unidades P,Branco", "Lucro Líquido Unitário (R$)": 2.64},
    {"Nome Exato da Variação": "Kit 2 Unidades P,Preto", "Lucro Líquido Unitário (R$)": 2.64},
    {"Nome Exato da Variação": "Kit 2 Unidades M,Branco", "Lucro Líquido Unitário (R$)": 11.46},
    {"Nome Exato da Variação": "Kit 2 Unidades M,Preto", "Lucro Líquido Unitário (R$)": 11.46},
    {"Nome Exato da Variação": "Kit 2 Unidades G,Branco", "Lucro Líquido Unitário (R$)": 12.38},
    {"Nome Exato da Variação": "Kit 2 Unidades G,Preto", "Lucro Líquido Unitário (R$)": 12.38},
    {"Nome Exato da Variação": "Kit 3 Unidades P,Branco", "Lucro Líquido Unitário (R$)": 8.39},
    {"Nome Exato da Variação": "Kit 3 Unidades P,Preto", "Lucro Líquido Unitário (R$)": 8.39},
    {"Nome Exato da Variação": "Kit 3 Unidades M,Branco", "Lucro Líquido Unitário (R$)": 13.24},
    {"Nome Exato da Variação": "Kit 3 Unidades M,Preto", "Lucro Líquido Unitário (R$)": 13.24},
    {"Nome Exato da Variação": "Kit 3 Unidades G,Branco", "Lucro Líquido Unitário (R$)": 15.31},
    {"Nome Exato da Variação": "Kit 3 Unidades G,Preto", "Lucro Líquido Unitário (R$)": 15.31},
    {"Nome Exato da Variação": "Kit P + M + G,Branco", "Lucro Líquido Unitário (R$)": 14.84},
    {"Nome Exato da Variação": "Kit P + M + G,Preto", "Lucro Líquido Unitário (R$)": 14.84}
]

if 'df_config_lucros' not in st.session_state:
    st.session_state['df_config_lucros'] = pd.DataFrame(dados_padrao)

st.title("💰 Conferência de Vendas e Lucro Líquido")

# Abas
tab1, tab2 = st.tabs(["📊 Análise de Vendas", "⚙️ Configuração de Lucro"])

# ==============================================================================
# FUNÇÃO AUXILIAR PARA LER QUALQUER EXCEL
# ==============================================================================
def carregar_excel_inteligente(uploaded_file, aba_padrao, linhas_cabecalho):
    """
    Tenta abrir a aba específica (ex: 'orders'). 
    Se não existir (arquivo renomeado/salvo diferente), abre a primeira aba disponível.
    """
    try:
        xl = pd.ExcelFile(uploaded_file)
        # Verifica se a aba padrão existe
        if aba_padrao in xl.sheet_names:
            return xl.parse(aba_padrao, header=linhas_cabecalho, dtype={'ID do pedido': str})
        else:
            # Se não achar a aba padrão, pega a primeira (índice 0)
            return xl.parse(0, header=linhas_cabecalho, dtype={'ID do pedido': str})
    except Exception as e:
        st.error(f"Erro ao ler arquivo: {e}")
        return None

# ==============================================================================
# ABA 2: CONFIGURAÇÃO DE LUCRO
# ==============================================================================
with tab2:
    col_header, col_reset = st.columns([3, 1])
    with col_header:
        st.subheader("Tabela de Preços e Lucros")
        st.info("💡 Edite os valores diretamente na tabela abaixo. O salvamento é automático.")

    with st.expander("🔄 Restaurar Padrões de Fábrica (Apagar Edições)", expanded=False):
        st.warning("Cuidado: Isso apagará todas as suas alterações e voltará para a lista original.")
        if st.button("Restaurar Tabela Original"):
            st.session_state['df_config_lucros'] = pd.DataFrame(dados_padrao)
            st.rerun()

    df_editado = st.data_editor(
        st.session_state['df_config_lucros'],
        num_rows="dynamic",
        use_container_width=True,
        key="editor_lucros",
        column_config={
            "Nome Exato da Variação": st.column_config.TextColumn(
                help="O nome deve ser idêntico ao que aparece no relatório da Shopee",
                required=True
            ),
            "Lucro Líquido Unitário (R$)": st.column_config.NumberColumn(
                format="R$ %.2f",
                step=0.01,
                required=True
            )
        }
    )
    st.session_state['df_config_lucros'] = df_editado

# ==============================================================================
# ABA 1: ANÁLISE DE VENDAS
# ==============================================================================
with tab1:
    st.markdown("### 📂 Upload dos Relatórios")
    st.caption("Você pode enviar os arquivos com qualquer nome (ex: `pedidos_jan.xlsx`), desde que o conteúdo seja o padrão da Shopee.")
    
    col1, col2 = st.columns(2)
    with col1:
        # Label genérica: foca no TIPO de relatório, não no nome do arquivo
        file_pedidos = st.file_uploader("1. Relatório de PEDIDOS (Geral)", type=["xlsx", "xls"], key="up1")
    with col2:
        # Label genérica
        file_pagamentos = st.file_uploader("2. Relatório de RENDA (Pagamentos)", type=["xlsx", "xls"], key="up2")

    if file_pedidos and file_pagamentos:
        try:
            # 1. Leitura Inteligente (Independente do nome do arquivo ou da aba)
            # Pedidos: header=0 (primeira linha é cabeçalho), tenta aba 'orders'
            df_pedidos = carregar_excel_inteligente(file_pedidos, 'orders', 0)
            
            # Pagamentos: header=2 (terceira linha é cabeçalho), tenta aba 'Renda'
            df_pagamentos = carregar_excel_inteligente(file_pagamentos, 'Renda', 2)

            if df_pedidos is not None and df_pagamentos is not None:
                
                # Padronização de colunas (remove espaços extras)
                df_pedidos.columns = df_pedidos.columns.str.strip()
                df_pagamentos.columns = df_pagamentos.columns.str.strip()

                # Validação básica para garantir que o usuário subiu o arquivo certo
                if 'ID do pedido' not in df_pedidos.columns or 'ID do pedido' not in df_pagamentos.columns:
                    st.error("❌ Erro: Não encontramos a coluna 'ID do pedido'. Verifique se você não trocou os arquivos de lugar.")
                else:
                    # 2. Cruzamento (Apenas Pagos)
                    ids_pagos = set(df_pagamentos['ID do pedido'].dropna().unique())
                    df_vendas_pagas = df_pedidos[df_pedidos['ID do pedido'].isin(ids_pagos)].copy()
                    
                    # Tratamento
                    df_vendas_pagas['Nome da variação'] = df_vendas_pagas['Nome da variação'].fillna('Padrão')

                    # 3. Contagem
                    if 'Quantidade' in df_vendas_pagas.columns:
                        resultado = df_vendas_pagas.groupby('Nome da variação')['Quantidade'].sum().reset_index()
                        resultado.rename(columns={'Quantidade': 'Qtd Vendida'}, inplace=True)
                    else:
                        resultado = df_vendas_pagas['Nome da variação'].value_counts().reset_index()
                        resultado.columns = ['Nome da variação', 'Qtd Vendida']

                    # ==================================================================
                    # CÁLCULO
                    # ==================================================================
                    df_config = st.session_state['df_config_lucros']
                    
                    mapa_lucros = dict(zip(
                        df_config['Nome Exato da Variação'].astype(str).str.strip().str.lower(),
                        df_config['Lucro Líquido Unitário (R$)']
                    ))

                    def buscar_lucro_exato(nome_variacao):
                        chave = str(nome_variacao).strip().lower()
                        return mapa_lucros.get(chave, 0.0)

                    resultado['Lucro Unitário Estimado'] = resultado['Nome da variação'].apply(buscar_lucro_exato)
                    resultado['Lucro Total da Linha'] = resultado['Qtd Vendida'] * resultado['Lucro Unitário Estimado']
                    resultado = resultado.sort_values(by='Qtd Vendida', ascending=False)

                    # ==================================================================
                    # VISUALIZAÇÃO
                    # ==================================================================
                    st.divider()
                    
                    total_itens = resultado['Qtd Vendida'].sum()
                    lucro_total_periodo = resultado['Lucro Total da Linha'].sum()
                    
                    m1, m2, m3 = st.columns(3)
                    m1.metric("📦 Total Itens Pagos", f"{total_itens}")
                    
                    delta_color = "normal" if lucro_total_periodo >= 0 else "inverse"
                    m2.metric("💵 Lucro Líquido Total", f"R$ {lucro_total_periodo:,.2f}", delta=lucro_total_periodo, delta_color=delta_color)
                    
                    if total_itens > 0:
                        m3.metric("Ticket Médio de Lucro", f"R$ {(lucro_total_periodo/total_itens):,.2f}")

                    st.subheader("Detalhamento Financeiro")
                    st.dataframe(
                        resultado, 
                        use_container_width=True, 
                        hide_index=True,
                        column_config={
                            "Nome da variação": st.column_config.TextColumn("Variação (Shopee)"),
                            "Qtd Vendida": st.column_config.NumberColumn("Qtd.", format="%d"),
                            "Lucro Unitário Estimado": st.column_config.NumberColumn("Lucro Unit.", format="R$ %.2f"),
                            "Lucro Total da Linha": st.column_config.NumberColumn("Total", format="R$ %.2f"),
                        }
                    )

                    itens_sem_lucro = resultado[resultado['Lucro Unitário Estimado'] == 0]
                    if not itens_sem_lucro.empty:
                        st.error(f"⚠️ Atenção: {len(itens_sem_lucro)} variações vendidas não foram encontradas na tabela de preços.")
                        st.dataframe(itens_sem_lucro[['Nome da variação', 'Qtd Vendida']])

        except Exception as e:
            st.error(f"Ocorreu um erro ao processar os arquivos. Verifique se eles são relatórios válidos da Shopee.\nDetalhe do erro: {e}")