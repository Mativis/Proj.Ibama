import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
import numpy as np
import io
import chardet
import calendar

# Configuração da página
st.set_page_config(
    page_title="Dashboard de Produtos",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilo CSS personalizado
st.markdown("""
<style>
    .stMetric {
        background-color: #f0f2f6;
        padding: 10px;
        border-radius: 10px;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
    .main-header {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        padding: 20px;
        border-radius: 10px;
        color: white;
        margin-bottom: 20px;
    }
    .info-box {
        background-color: #e3f2fd;
        padding: 15px;
        border-radius: 10px;
        border-left: 4px solid #2196f3;
        margin: 10px 0;
    }
</style>
""", unsafe_allow_html=True)

# Título principal
st.markdown("""
<div class="main-header">
    <h1>📊 Dashboard de Análise de Produtos</h1>
    <p>Sistema de monitoramento e análise de estoque e vendas</p>
</div>
""", unsafe_allow_html=True)

# Função para converter referência em data
def converter_referencia_para_data(referencia):
    """
    Converte referência no formato "MM/AAAA" para data
    """
    try:
        if pd.isna(referencia) or referencia == '':
            return pd.NaT
        
        referencia_str = str(referencia).strip()
        
        # Tentar diferentes formatos
        formats = ['%m/%Y', '%m/%y', '%Y-%m', '%Y/%m']
        
        for fmt in formats:
            try:
                # Adicionar dia 01 para criar uma data completa
                data = pd.to_datetime(referencia_str, format=fmt)
                return data
            except:
                continue
        
        # Se não funcionar, tentar parsing automático
        try:
            data = pd.to_datetime(referencia_str, errors='coerce')
            return data
        except:
            return pd.NaT
            
    except:
        return pd.NaT

# Função para carregar CSV com diferentes encodings
def load_csv_with_encoding(file_path_or_buffer):
    """Tenta carregar o CSV com diferentes codificações"""
    encodings = ['utf-8', 'latin1', 'iso-8859-1', 'cp1252', 'utf-16']
    
    for encoding in encodings:
        try:
            df = pd.read_csv(
                file_path_or_buffer, 
                sep=';', 
                decimal=',', 
                encoding=encoding,
                on_bad_lines='skip'
            )
            if len(df) > 0 and any(col in df.columns for col in ['Produto', 'Referęnc', 'Referência']):
                return df, encoding
        except:
            continue
    
    return None, None

# Função para carregar dados (CSV ou Excel)
@st.cache_data(ttl=3600)
def load_data(uploaded_file=None):
    """
    Carrega os dados do CSV ou Excel e realiza o processamento inicial
    """
    try:
        df = None
        file_type = None
        
        if uploaded_file is not None:
            # Verificar extensão do arquivo
            file_name = uploaded_file.name.lower()
            
            if file_name.endswith('.xlsx') or file_name.endswith('.xls'):
                # Carregar arquivo Excel
                file_type = 'Excel'
                df = pd.read_excel(uploaded_file, engine='openpyxl')
                st.sidebar.success(f"✅ Arquivo Excel carregado com sucesso!")
            else:
                # Carregar arquivo CSV
                file_type = 'CSV'
                df, encoding_used = load_csv_with_encoding(uploaded_file)
                if df is not None:
                    st.sidebar.success(f"✅ Arquivo CSV carregado com encoding: {encoding_used}")
        else:
            # Tentar ler arquivo padrão
            try:
                # Tentar Excel primeiro
                df = pd.read_excel('Book 3(Folha1).xlsx', engine='openpyxl')
                file_type = 'Excel'
                st.sidebar.info(f"📁 Arquivo Excel padrão carregado!")
            except:
                # Tentar CSV
                df, encoding_used = load_csv_with_encoding('Book 3(Folha1).csv')
                file_type = 'CSV'
                if df is not None:
                    st.sidebar.info(f"📁 Arquivo CSV padrão carregado com encoding: {encoding_used}")
        
        if df is None:
            st.error("Não foi possível carregar o arquivo.")
            return None
        
        # Limpar nomes das colunas
        df.columns = df.columns.str.strip()
        
        # Renomear colunas se necessário
        column_mapping = {
            'Referęnc': 'Referência',
            'Referência': 'Referência',
            'Referencia': 'Referência',
            'Data': 'Referência',
            'Mês': 'Referência',
            'Mes': 'Referência',
            'Produto': 'Produto',
            'Produtos': 'Produto',
            'Quantidade': 'Quantidade',
            'Qtd': 'Quantidade',
            'Peso Kg': 'Peso Kg',
            'Peso': 'Peso Kg',
            'Peso(kg)': 'Peso Kg',
            'Vlr Mercadoria': 'Vlr Mercadoria',
            'Valor': 'Vlr Mercadoria',
            'Valor Mercadoria': 'Vlr Mercadoria',
            'Valor(R$)': 'Vlr Mercadoria'
        }
        
        for old_name, new_name in column_mapping.items():
            if old_name in df.columns:
                df.rename(columns={old_name: new_name}, inplace=True)
        
        # Processar datas a partir da referência
        if 'Referência' in df.columns:
            # Converter referência para data
            df['Data'] = df['Referência'].apply(converter_referencia_para_data)
            
            # Mostrar informações sobre datas
            datas_validas = df['Data'].notna().sum()
            if datas_validas > 0:
                st.sidebar.info(f"📅 Datas processadas: {datas_validas}/{len(df)} registros")
            else:
                st.sidebar.warning("⚠️ Nenhuma data válida encontrada. Verifique o formato (ex: 01/2025)")
        else:
            # Se não tiver coluna de referência, criar data padrão
            df['Data'] = pd.NaT
            st.sidebar.warning("⚠️ Coluna de data não encontrada. Usando 'Referência' ou 'Data'")
        
        # Limpando dados
        if 'Produto' in df.columns:
            df = df.dropna(subset=['Produto'], how='all')
            df = df[~df['Produto'].astype(str).str.contains('Total|TOTAL|total', na=False, regex=True)]
            df = df[df['Produto'] != '']
            df = df[df['Produto'].notna()]
        
        # Converter colunas numéricas
        numeric_columns = ['Quantidade', 'Peso Kg', 'Vlr Mercadoria']
        for col in numeric_columns:
            if col in df.columns:
                # Converter para string, substituir vírgula por ponto
                df[col] = df[col].astype(str).str.replace(',', '.').str.replace(' ', '')
                df[col] = pd.to_numeric(df[col], errors='coerce')
        
        # Preenchendo valores nulos
        for col in numeric_columns:
            if col in df.columns:
                df[col] = df[col].fillna(0)
        
        # Remover linhas com todos os valores zero
        if all(col in df.columns for col in numeric_columns):
            df = df[~((df['Quantidade'] == 0) & (df['Peso Kg'] == 0) & (df['Vlr Mercadoria'] == 0))]
        
        # Ordenar por data
        if 'Data' in df.columns:
            df = df.sort_values('Data', na_position='last')
        
        return df
    
    except Exception as e:
        st.error(f"Erro detalhado ao carregar o arquivo: {str(e)}")
        st.info("""
        <div class="info-box">
        <b>📌 Soluções:</b><br>
        1. Verifique se o arquivo está no formato correto (CSV com separador ; ou Excel .xlsx)<br>
        2. Para CSV: use separador ponto e vírgula (;) e decimal vírgula (,)<br>
        3. Para datas: use formato "MM/AAAA" ou "MM/YY" na coluna Referência<br>
        4. Colunas necessárias: Produto, Quantidade, Valor (ou nomes similares)<br>
        5. Faça upload do arquivo diretamente usando o botão acima
        </div>
        """, unsafe_allow_html=True)
        return None

# Sidebar
with st.sidebar:
    st.image("https://cdn-icons-png.flaticon.com/512/3135/3135715.png", width=80)
    st.markdown("## 🔧 Configurações")
    
    # Upload de arquivo
    uploaded_file = st.file_uploader(
        "📁 Upload do arquivo",
        type=['csv', 'txt', 'xlsx', 'xls'],
        help="Suporte para CSV (separador ;) e Excel (.xlsx, .xls)"
    )
    
    if uploaded_file:
        st.success(f"Arquivo carregado: {uploaded_file.name}")
    
    st.markdown("---")
    
    # Carregando os dados
    df = load_data(uploaded_file)
    
    if df is not None and not df.empty:
        st.markdown("### 🎯 Filtros")
        
        # Filtro de data - MELHORADO
        if 'Data' in df.columns and df['Data'].notna().any():
            # Obter datas mínima e máxima
            datas_validas = df[df['Data'].notna()]['Data']
            
            if not datas_validas.empty:
                min_date = datas_validas.min()
                max_date = datas_validas.max()
                
                st.markdown("#### 📅 Período")
                
                # Criar opções de período
                periodo_opcao = st.radio(
                    "Tipo de período",
                    options=['Todos os dados', 'Selecionar período', 'Últimos meses'],
                    horizontal=True
                )
                
                if periodo_opcao == 'Selecionar período':
                    date_range = st.date_input(
                        "Selecione as datas",
                        value=[min_date, max_date],
                        min_value=min_date,
                        max_value=max_date
                    )
                    
                    if len(date_range) == 2:
                        df_filtered = df[
                            (df['Data'] >= pd.to_datetime(date_range[0])) & 
                            (df['Data'] <= pd.to_datetime(date_range[1]))
                        ]
                    else:
                        df_filtered = df.copy()
                
                elif periodo_opcao == 'Últimos meses':
                    meses = st.slider("Quantidade de meses", 1, 12, 3)
                    data_corte = max_date - pd.DateOffset(months=meses)
                    df_filtered = df[df['Data'] >= data_corte]
                    st.info(f"Mostrando últimos {meses} meses")
                
                else:  # Todos os dados
                    df_filtered = df.copy()
                
                # Mostrar período atual
                if not df_filtered.empty and df_filtered['Data'].notna().any():
                    data_min = df_filtered['Data'].min()
                    data_max = df_filtered['Data'].max()
                    if pd.notna(data_min) and pd.notna(data_max):
                        st.caption(f"Período: {data_min.strftime('%B/%Y')} a {data_max.strftime('%B/%Y')}")
            else:
                df_filtered = df.copy()
                st.warning("⚠️ Não há datas válidas para filtro")
        else:
            df_filtered = df.copy()
            st.info("ℹ️ Sem dados de data disponíveis para filtro")
        
        # Filtro de valor mínimo
        st.markdown("#### 💰 Valor Mínimo")
        valor_min = st.number_input(
            "Valor mínimo (R$)",
            min_value=0.0,
            value=0.0,
            step=100.0,
            format="%.2f"
        )
        
        if valor_min > 0 and 'Vlr Mercadoria' in df_filtered.columns:
            df_filtered = df_filtered[df_filtered['Vlr Mercadoria'] >= valor_min]
        
        # Filtro de produtos
        if 'Produto' in df_filtered.columns:
            st.markdown("#### 📦 Produtos")
            produtos_unicos = sorted(df_filtered['Produto'].dropna().unique())
            
            if len(produtos_unicos) > 0:
                select_all = st.checkbox("Selecionar todos os produtos", value=True)
                
                if select_all:
                    selected_products = produtos_unicos
                else:
                    selected_products = st.multiselect(
                        "Escolha os produtos",
                        options=produtos_unicos,
                        default=produtos_unicos[:10] if len(produtos_unicos) > 10 else produtos_unicos
                    )
                
                if selected_products:
                    df_filtered = df_filtered[df_filtered['Produto'].isin(selected_products)]
        
        # Estatísticas rápidas
        st.markdown("---")
        st.markdown("### ℹ️ Informações")
        st.info(f"📊 Total de registros: {len(df_filtered)}")
        st.info(f"🏷️ Produtos únicos: {df_filtered['Produto'].nunique() if 'Produto' in df_filtered.columns else 'N/A'}")
        
        # Mostrar amostra dos dados
        with st.expander("🔍 Ver amostra dos dados"):
            st.dataframe(df_filtered.head(10))
        
    else:
        st.error("❌ Não foi possível carregar os dados.")
        st.info("""
        **Dica:** Faça upload do arquivo CSV ou Excel usando o botão acima.
        
        **Formatos aceitos:**
        - **CSV:** Separador ; decimal , encoding UTF-8 ou Latin1
        - **Excel:** .xlsx ou .xls
        
        **Colunas esperadas:**
        - Referência (opcional, formato MM/AAAA)
        - Produto (obrigatório)
        - Quantidade (opcional)
        - Peso Kg (opcional)
        - Vlr Mercadoria (opcional)
        """)
        st.stop()

# Processamento principal
if df_filtered is not None and not df_filtered.empty and 'Produto' in df_filtered.columns:
    
    # Agrupando dados por produto
    agg_dict = {}
    if 'Quantidade' in df_filtered.columns:
        agg_dict['Quantidade'] = 'sum'
    if 'Peso Kg' in df_filtered.columns:
        agg_dict['Peso Kg'] = 'sum'
    if 'Vlr Mercadoria' in df_filtered.columns:
        agg_dict['Vlr Mercadoria'] = 'sum'
    
    df_grouped = df_filtered.groupby('Produto').agg(agg_dict).reset_index()
    
    # Ordenação por valor
    if 'Vlr Mercadoria' in df_grouped.columns:
        df_grouped = df_grouped.sort_values('Vlr Mercadoria', ascending=False)
    
    # ==================== KPI CARDS ====================
    st.markdown("## 📈 Indicadores Principais")
    
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        total_produtos = df_grouped['Produto'].nunique()
        st.metric("Total de Produtos", f"{total_produtos}")
    
    with col2:
        if 'Quantidade' in df_grouped.columns:
            total_quantidade = df_filtered['Quantidade'].sum()
            st.metric("Quantidade Total", f"{total_quantidade:,.0f} un")
        else:
            st.metric("Quantidade Total", "N/A")
    
    with col3:
        if 'Peso Kg' in df_grouped.columns:
            total_peso = df_filtered['Peso Kg'].sum()
            st.metric("Peso Total", f"{total_peso:,.2f} kg")
        else:
            st.metric("Peso Total", "N/A")
    
    with col4:
        if 'Vlr Mercadoria' in df_grouped.columns:
            total_valor = df_filtered['Vlr Mercadoria'].sum()
            st.metric("Valor Total", f"R$ {total_valor:,.2f}")
        else:
            st.metric("Valor Total", "N/A")
    
    st.markdown("---")
    
    # ==================== GRÁFICOS ====================
    col1, col2 = st.columns(2)
    
    with col1:
        if 'Vlr Mercadoria' in df_grouped.columns:
            st.markdown("## 💰 Top 10 Produtos por Valor")
            top_10_valor = df_grouped.head(10)
            
            if len(top_10_valor) > 0:
                fig_valor = px.bar(
                    top_10_valor,
                    x='Produto',
                    y='Vlr Mercadoria',
                    title='Produtos com Maior Valor em Mercadoria',
                    labels={'Vlr Mercadoria': 'Valor (R$)', 'Produto': 'Produto'},
                    color='Vlr Mercadoria',
                    color_continuous_scale='Viridis',
                    text_auto='.2s'
                )
                fig_valor.update_layout(xaxis_tickangle=-45, height=500)
                st.plotly_chart(fig_valor, use_container_width=True)
    
    with col2:
        if 'Quantidade' in df_grouped.columns:
            st.markdown("## 📦 Top 10 Produtos por Quantidade")
            top_10_qtd = df_grouped.nlargest(10, 'Quantidade')
            
            if len(top_10_qtd) > 0:
                fig_qtd = px.bar(
                    top_10_qtd,
                    x='Produto',
                    y='Quantidade',
                    title='Produtos com Maior Quantidade',
                    labels={'Quantidade': 'Quantidade', 'Produto': 'Produto'},
                    color='Quantidade',
                    color_continuous_scale='Plasma',
                    text_auto='.0f'
                )
                fig_qtd.update_layout(xaxis_tickangle=-45, height=500)
                st.plotly_chart(fig_qtd, use_container_width=True)
    
    # ==================== EVOLUÇÃO TEMPORAL ====================
    if 'Data' in df_filtered.columns and df_filtered['Data'].notna().any():
        st.markdown("## 📅 Evolução Temporal")
        
        # Agrupar por data
        df_temporal = df_filtered.groupby('Data').agg({
            'Quantidade': 'sum',
            'Vlr Mercadoria': 'sum'
        }).reset_index()
        
        df_temporal = df_temporal.sort_values('Data')
        
        if not df_temporal.empty:
            col1, col2 = st.columns(2)
            
            with col1:
                fig_temp_qtd = px.line(
                    df_temporal,
                    x='Data',
                    y='Quantidade',
                    title='Evolução da Quantidade Total',
                    labels={'Quantidade': 'Quantidade', 'Data': 'Data'},
                    markers=True
                )
                fig_temp_qtd.update_layout(height=400)
                st.plotly_chart(fig_temp_qtd, use_container_width=True)
            
            with col2:
                fig_temp_valor = px.line(
                    df_temporal,
                    x='Data',
                    y='Vlr Mercadoria',
                    title='Evolução do Valor Total',
                    labels={'Vlr Mercadoria': 'Valor (R$)', 'Data': 'Data'},
                    markers=True
                )
                fig_temp_valor.update_layout(height=400)
                st.plotly_chart(fig_temp_valor, use_container_width=True)
    
    # ==================== TABELA DE DADOS ====================
    st.markdown("## 📋 Detalhamento dos Produtos")
    
    # Formatação para exibição
    df_display = df_grouped.copy()
    
    if 'Vlr Mercadoria' in df_display.columns:
        df_display['Vlr Mercadoria'] = df_display['Vlr Mercadoria'].apply(lambda x: f"R$ {x:,.2f}")
    if 'Peso Kg' in df_display.columns:
        df_display['Peso Kg'] = df_display['Peso Kg'].apply(lambda x: f"{x:,.2f} kg")
    if 'Quantidade' in df_display.columns:
        df_display['Quantidade'] = df_display['Quantidade'].apply(lambda x: f"{x:,.0f}")
    
    st.dataframe(df_display, use_container_width=True)
    
    # ==================== DOWNLOAD ====================
    st.markdown("---")
    st.markdown("## 📥 Exportar Dados")
    
    # Opção de formato para download
    formato_export = st.radio(
        "Formato de exportação",
        options=['CSV', 'Excel'],
        horizontal=True
    )
    
    if formato_export == 'CSV':
        csv = df_grouped.to_csv(index=False, sep=';', decimal=',', encoding='utf-8-sig')
        st.download_button(
            label="📊 Download dados processados (CSV)",
            data=csv,
            file_name=f"dados_processados_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
            mime="text/csv",
            use_container_width=True
        )
    else:
        # Exportar para Excel
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_grouped.to_excel(writer, sheet_name='Dados_Agrupados', index=False)
            if 'Data' in df_filtered.columns:
                df_filtered.to_excel(writer, sheet_name='Dados_Filtrados', index=False)
        
        excel_data = output.getvalue()
        st.download_button(
            label="📊 Download dados processados (Excel)",
            data=excel_data,
            file_name=f"dados_processados_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

else:
    st.warning("⚠️ Nenhum dado encontrado com os filtros selecionados.")

# Rodapé
st.markdown("---")
st.markdown(
    """
    <div style='text-align: center; color: gray; padding: 20px;'>
        <p>Dashboard desenvolvido com ❤️ usando Streamlit</p>
        <p>Suporte: CSV (; separador) e Excel (.xlsx, .xls)</p>
    </div>
    """,
    unsafe_allow_html=True
)