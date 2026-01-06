import streamlit as st
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
import re  # Adicionar esta importação no topo
from datetime import datetime
import io
import warnings
warnings.filterwarnings('ignore')

# Configuração da página
st.set_page_config(
    page_title="Dashboard - Pesquisa de Segurança do Paciente",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilo CSS personalizado
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        color: #1E3A8A;
        text-align: center;
        padding: 1rem;
        background-color: #F0F9FF;
        border-radius: 10px;
        margin-bottom: 2rem;
    }
    .sub-header {
        font-size: 1.8rem;
        color: #1E40AF;
        padding: 0.5rem 0;
        border-bottom: 2px solid #3B82F6;
        margin-bottom: 1rem;
    }
    .metric-card {
        background-color: #F8FAFC;
        padding: 1rem;
        border-radius: 10px;
        border-left: 5px solid #3B82F6;
        margin-bottom: 1rem;
    }
    .question-card {
        background-color: #FFFFFF;
        padding: 1rem;
        border-radius: 8px;
        border: 1px solid #E5E7EB;
        margin-bottom: 1rem;
        box-shadow: 0 2px 4px rgba(0,0,0,0.05);
    }
</style>
""", unsafe_allow_html=True)

# Título principal
st.markdown('<div class="main-header">🏥 Dashboard - Pesquisa de Segurança do Paciente</div>', unsafe_allow_html=True)

# Sidebar para upload e configurações
with st.sidebar:
    st.image("https://img.icons8.com/color/96/000000/hospital.png", width=100)
    st.title("Configurações")
    
    uploaded_file = st.file_uploader(
        "📤 Faça upload do arquivo Excel", 
        type=['xlsx', 'xls'],
        help="Faça upload do arquivo 'PESQUISA DE SEGURANÇA DO PACIENTE - RESPOSTAS PLANILHA.xlsx'"
    )
    
    st.markdown("---")
    st.markdown("### Filtros")
    
    # Inicializar filtros
    anos_filtro = []
    generos_filtro = []
    faixas_filtro = []
    
    if uploaded_file:
        try:
            df = pd.read_excel(uploaded_file)
            
            # Renomear colunas para facilitar o processamento
            col_name_mapping = {
                'Carimbo de data/hora': 'Data_Hora',
                'Endereço de e-mail': 'Email',
                'Termo de ética\nEu, declaro que fui informada (o) dos objetivos da pesquisa acima de maneira clara e detalhada e esclareci minhas dúvidas. Sei que em qualquer momento poderei solicitar novas informações e mudar minha decisão de participar. Sendo assim, declaro que concordo em participar desse estudo. Recebi uma cópia deste termo de consentimento livre e esclarecido e me foi dada a oportunidade de ler e esclarecer as minhas dúvidas.': 'Termo_Etica',
                'Declaro que estou cursando o Internato do Curso de Medicina na Universidade de Marília UNIMAR, no período correspondente ao:': 'Ano_Internato',
                'Iniciais do Nome': 'Iniciais_Nome',
                'Gênero': 'Genero',
                'Faixa etária': 'Faixa_Etaria'
            }
            
            # Aplicar renomeação apenas se as colunas existirem
            for col_original, col_novo in col_name_mapping.items():
                if col_original in df.columns:
                    df = df.rename(columns={col_original: col_novo})
            
            # Extrair opções para filtros
            anos_filtro = st.multiselect(
                "Ano do Internato",
                options=sorted(df['Ano_Internato'].dropna().unique()) if 'Ano_Internato' in df.columns else [],
                default=[]
            )
            
            generos_filtro = st.multiselect(
                "Gênero",
                options=sorted(df['Genero'].dropna().unique()) if 'Genero' in df.columns else [],
                default=[]
            )
            
            faixas_filtro = st.multiselect(
                "Faixa Etária",
                options=sorted(df['Faixa_Etaria'].dropna().unique()) if 'Faixa_Etaria' in df.columns else [],
                default=[]
            )
            
        except Exception as e:
            st.error(f"Erro ao ler o arquivo: {e}")
            df = None
    else:
        st.info("👈 Faça upload do arquivo para começar a análise")
        df = None

# Função para processar dados
def processar_dados(df, anos_filtro=None, generos_filtro=None, faixas_filtro=None):
    """Processa e filtra os dados conforme seleção"""
    if df is None:
        return None
    
    df_processed = df.copy()
    
    # Converter data/hora se a coluna existir
    if 'Data_Hora' in df_processed.columns:
        df_processed['Data_Hora'] = pd.to_datetime(df_processed['Data_Hora'], errors='coerce')
        df_processed['Data'] = df_processed['Data_Hora'].dt.date
        df_processed['Hora'] = df_processed['Data_Hora'].dt.hour
    
    # Aplicar filtros
    if anos_filtro and 'Ano_Internato' in df_processed.columns:
        df_processed = df_processed[df_processed['Ano_Internato'].isin(anos_filtro)]
    
    if generos_filtro and 'Genero' in df_processed.columns:
        df_processed = df_processed[df_processed['Genero'].isin(generos_filtro)]
    
    if faixas_filtro and 'Faixa_Etaria' in df_processed.columns:
        df_processed = df_processed[df_processed['Faixa_Etaria'].isin(faixas_filtro)]
    
    return df_processed

# Função para identificar colunas de questões
def identificar_questoes(df):
    """Identifica e classifica as colunas de questões"""
    if df is None:
        return {}, {}, {}, {}, None
    
    questoes = {}
    questoes_sala = {}
    questoes_campo = {}
    questoes_gerais = {}
    texto_livre = None
    
    # Procurar a coluna de texto livre (última coluna ou por nome)
    for col in df.columns:
        col_str = str(col).lower()
        if 'compreensão' in col_str or 'práticas' in col_str or 'segurança' in col_str:
            # Evitar colunas muito curtas que não são texto livre
            if df[col].apply(lambda x: isinstance(x, str)).any():
                texto_livre = col
    
    # Se não encontrou, usar a última coluna que não seja de identificação
    if texto_livre is None:
        colunas_identificacao = ['Data_Hora', 'Email', 'Termo_Etica', 'Ano_Internato', 
                                 'Iniciais_Nome', 'Genero', 'Faixa_Etaria', 'Data', 'Hora']
        for col in reversed(df.columns):
            if col not in colunas_identificacao:
                texto_livre = col
                break
    
    for col in df.columns:
        col_str = str(col)
        
        # Ignorar colunas de identificação e demográficas já mapeadas
        if col in ['Data_Hora', 'Email', 'Termo_Etica', 'Ano_Internato', 
                  'Iniciais_Nome', 'Genero', 'Faixa_Etaria', 'Data', 'Hora']:
            continue
        
        if col == texto_livre:
            continue
        
        # Classificar questões
        if 'sala de aula' in col_str.lower():
            # Extrair número da questão usando regex
            match = re.search(r'\[(\d+)', col_str)
            if match:
                num = match.group(1)
                questoes_sala[num] = col
                questoes[col] = {'tipo': 'Sala', 'numero': num, 'texto': col_str}
        elif 'campo de prática' in col_str.lower():
            match = re.search(r'\[(\d+)', col_str)
            if match:
                num = match.group(1)
                questoes_campo[num] = col
                questoes[col] = {'tipo': 'Campo', 'numero': num, 'texto': col_str}
        else:
            # Questões gerais - procurar por números entre colchetes
            match = re.search(r'\[(\d+)', col_str)
            if match:
                num = match.group(1)
                questoes_gerais[num] = col
                questoes[col] = {'tipo': 'Geral', 'numero': num, 'texto': col_str}
    
    return questoes, questoes_sala, questoes_campo, questoes_gerais, texto_livre

# Função para criar visualizações demográficas
def criar_vis_demograficas(df):
    """Cria visualizações demográficas"""
    if df is None:
        return
    
    col1, col2, col3 = st.columns(3)
    
    with col1:
        st.markdown('<div class="metric-card">', unsafe_allow_html=True)
        total = len(df)
        st.metric("Total de Respondentes", total)
        st.markdown('</div>', unsafe_allow_html=True)
        
        # Distribuição por ano
        if 'Ano_Internato' in df.columns:
            fig, ax = plt.subplots(figsize=(8, 6))
            ano_counts = df['Ano_Internato'].value_counts().sort_index()
            if not ano_counts.empty:
                colors = plt.cm.Set3(np.linspace(0, 1, len(ano_counts)))
                bars = ax.bar(ano_counts.index.astype(str), ano_counts.values, color=colors)
                ax.set_title('Distribuição por Ano do Internato', fontsize=14, fontweight='bold')
                ax.set_xlabel('Ano')
                ax.set_ylabel('Número de Respondentes')
                ax.tick_params(axis='x', rotation=45)
                
                # Adicionar valores nas barras
                for bar in bars:
                    height = bar.get_height()
                    ax.text(bar.get_x() + bar.get_width()/2., height,
                           f'{int(height)}', ha='center', va='bottom')
                
                plt.tight_layout()
                st.pyplot(fig)
    
    with col2:
        # Distribuição por gênero
        if 'Genero' in df.columns:
            fig, ax = plt.subplots(figsize=(8, 6))
            genero_counts = df['Genero'].value_counts()
            if not genero_counts.empty:
                colors = ['#4F8BF9', '#F97373', '#34D399', '#FBBF24']
                ax.pie(genero_counts.values, labels=genero_counts.index, autopct='%1.1f%%',
                      colors=colors[:len(genero_counts)], startangle=90)
                ax.set_title('Distribuição por Gênero', fontsize=14, fontweight='bold')
                plt.tight_layout()
                st.pyplot(fig)
    
    with col3:
        # Distribuição por faixa etária
        if 'Faixa_Etaria' in df.columns:
            fig, ax = plt.subplots(figsize=(8, 6))
            faixa_counts = df['Faixa_Etaria'].value_counts().sort_index()
            if not faixa_counts.empty:
                colors = plt.cm.viridis(np.linspace(0.2, 0.8, len(faixa_counts)))
                bars = ax.barh(list(faixa_counts.index.astype(str)), faixa_counts.values, color=colors)
                ax.set_title('Distribuição por Faixa Etária', fontsize=14, fontweight='bold')
                ax.set_xlabel('Número de Respondentes')
                
                # Adicionar valores nas barras
                for bar in bars:
                    width = bar.get_width()
                    ax.text(width + 0.5, bar.get_y() + bar.get_height()/2.,
                           f'{int(width)}', ha='left', va='center')
                
                plt.tight_layout()
                st.pyplot(fig)

# Função para analisar questões
def analisar_questoes(df, questoes, tipo_questao):
    """Analisa questões específicas"""
    if df is None or not questoes:
        return
    
    st.markdown(f'<div class="sub-header">{tipo_questao}</div>', unsafe_allow_html=True)
    
    # Filtrar questões pelo tipo
    questao_tipo = {k: v for k, v in questoes.items() if v['tipo'] == tipo_questao}
    
    if not questao_tipo:
        st.info(f"Nenhuma questão do tipo '{tipo_questao}' encontrada.")
        return
    
    # Seletor de questão
    opcoes_questao = [f"{v['numero']} - {v['texto'][:100]}..." for k, v in questao_tipo.items()]
    questao_selecionada = st.selectbox(
        f"Selecione uma questão de {tipo_questao}:",
        options=opcoes_questao,
        key=f"questao_{tipo_questao}"
    )
    
    # Encontrar a coluna correspondente
    idx = opcoes_questao.index(questao_selecionada)
    coluna_questao = list(questao_tipo.keys())[idx]
    info_questao = questao_tipo[coluna_questao]
    
    # Mostrar texto completo da questão
    with st.expander("📋 Ver texto completo da questão"):
        st.write(info_questao['texto'])
    
    # Análise da questão selecionada
    if coluna_questao in df.columns:
        col1, col2 = st.columns([2, 1])
        
        with col1:
            # Distribuição de respostas
            respostas = df[coluna_questao].dropna()
            
            if not respostas.empty:
                # Ordenar respostas de forma lógica
                ordem_respostas = ['Concordo Muito', 'Concordo', 'Neutro', 'Discordo', 'Discordo muito']
                
                # Filtrar apenas respostas que existem nos dados
                respostas_existentes = [r for r in ordem_respostas if r in respostas.astype(str).unique()]
                
                fig, ax = plt.subplots(figsize=(10, 6))
                counts = respostas.value_counts().reindex(respostas_existentes).fillna(0)
                
                # Mapear cores
                cores_map = {
                    'Concordo Muito': '#10B981',
                    'Concordo': '#34D399',
                    'Neutro': '#9CA3AF',
                    'Discordo': '#F87171',
                    'Discordo muito': '#DC2626'
                }
                cores = [cores_map.get(r, '#6B7280') for r in counts.index]
                
                bars = ax.bar(counts.index, counts.values, color=cores)
                ax.set_title(f'Distribuição de Respostas - Questão {info_questao["numero"]}', 
                           fontsize=14, fontweight='bold')
                ax.set_ylabel('Número de Respostas')
                ax.tick_params(axis='x', rotation=45)
                
                # Adicionar valores e porcentagens
                total = counts.sum()
                for bar in bars:
                    height = bar.get_height()
                    porcentagem = (height / total) * 100 if total > 0 else 0
                    ax.text(bar.get_x() + bar.get_width()/2., height,
                           f'{int(height)}\n({porcentagem:.1f}%)', 
                           ha='center', va='bottom', fontsize=9)
                
                plt.tight_layout()
                st.pyplot(fig)
        
        with col2:
            # Métricas rápidas
            st.markdown('<div class="metric-card">', unsafe_allow_html=True)
            st.markdown("**Estatísticas da Questão:**")
            
            total_respostas = len(respostas)
            st.write(f"Total de respostas: **{total_respostas}**")
            
            if total_respostas > 0:
                # Calcular pontuação (atribuir valores)
                pontuacao_map = {
                    'Concordo Muito': 5,
                    'Concordo': 4,
                    'Neutro': 3,
                    'Discordo': 2,
                    'Discordo muito': 1
                }
                
                # Converter respostas para numérico
                respostas_numericas = respostas.map(pontuacao_map)
                media = respostas_numericas.mean()
                
                st.write(f"Média de pontuação: **{media:.2f}/5.0**")
                
                # Status baseado na média
                if media >= 4:
                    status = "🟢 Positivo"
                elif media >= 3:
                    status = "🟡 Neutro"
                else:
                    status = "🔴 Negativo"
                
                st.write(f"Status: {status}")
            
            st.markdown('</div>', unsafe_allow_html=True)
            
            # Tabela de distribuição
            if not respostas.empty:
                dist_tabela = respostas.value_counts().reset_index()
                dist_tabela.columns = ['Resposta', 'Contagem']
                dist_tabela['Porcentagem'] = (dist_tabela['Contagem'] / total_respostas * 100).round(1)
                st.dataframe(dist_tabela, use_container_width=True)

# Função para análise comparativa
def analise_comparativa(df, questoes):
    """Análise comparativa entre Sala de Aula e Campo de Prática"""
    if df is None or not questoes:
        return
    
    st.markdown('<div class="sub-header">📊 Análise Comparativa: Sala vs Campo</div>', unsafe_allow_html=True)
    
    # Identificar pares de questões (mesmo número)
    sala_questoes = {v['numero']: k for k, v in questoes.items() if v['tipo'] == 'Sala'}
    campo_questoes = {v['numero']: k for k, v in questoes.items() if v['tipo'] == 'Campo'}
    
    # Encontrar números comuns
    numeros_comuns = set(sala_questoes.keys()) & set(campo_questoes.keys())
    
    if not numeros_comuns:
        st.info("Não foram encontradas questões correspondentes para comparação.")
        return
    
    # Seletor de questão para comparação
    questao_num = st.selectbox(
        "Selecione o número da questão para comparação:",
        options=sorted(numeros_comuns),
        key="comparacao_questao"
    )
    
    col_sala = sala_questoes[questao_num]
    col_campo = campo_questoes[questao_num]
    
    col1, col2 = st.columns(2)
    
    with col1:
        if col_sala in df.columns:
            texto_sala = questoes[col_sala]['texto'][:150] + "..."
            st.markdown(f"**Sala de Aula:**")
            st.info(texto_sala)
            
            respostas_sala = df[col_sala].dropna()
            if not respostas_sala.empty:
                # Calcular pontuação
                pontuacao_map = {'Concordo Muito': 5, 'Concordo': 4, 'Neutro': 3, 'Discordo': 2, 'Discordo muito': 1}
                sala_numerico = respostas_sala.map(pontuacao_map)
                media_sala = sala_numerico.mean()
                st.metric("Média Sala", f"{media_sala:.2f}/5.0")
    
    with col2:
        if col_campo in df.columns:
            texto_campo = questoes[col_campo]['texto'][:150] + "..."
            st.markdown(f"**Campo de Prática:**")
            st.info(texto_campo)
            
            respostas_campo = df[col_campo].dropna()
            if not respostas_campo.empty:
                pontuacao_map = {'Concordo Muito': 5, 'Concordo': 4, 'Neutro': 3, 'Discordo': 2, 'Discordo muito': 1}
                campo_numerico = respostas_campo.map(pontuacao_map)
                media_campo = campo_numerico.mean()
                st.metric("Média Campo", f"{media_campo:.2f}/5.0")
    
    # Gráfico comparativo
    if col_sala in df.columns and col_campo in df.columns:
        respostas_sala = df[col_sala].dropna()
        respostas_campo = df[col_campo].dropna()
        
        if not respostas_sala.empty and not respostas_campo.empty:
            fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 6))
            
            # Gráfico para sala
            counts_sala = respostas_sala.value_counts()
            ordem = ['Concordo Muito', 'Concordo', 'Neutro', 'Discordo', 'Discordo muito']
            counts_sala = counts_sala.reindex([r for r in ordem if r in counts_sala.index]).fillna(0)
            
            cores = ['#10B981', '#34D399', '#9CA3AF', '#F87171', '#DC2626']
            
            ax1.bar(counts_sala.index, counts_sala.values, color=cores[:len(counts_sala)])
            ax1.set_title('Sala de Aula', fontsize=12, fontweight='bold')
            ax1.tick_params(axis='x', rotation=45)
            ax1.set_ylabel('Número de Respostas')
            
            # Gráfico para campo
            counts_campo = respostas_campo.value_counts()
            counts_campo = counts_campo.reindex([r for r in ordem if r in counts_campo.index]).fillna(0)
            
            ax2.bar(counts_campo.index, counts_campo.values, color=cores[:len(counts_campo)])
            ax2.set_title('Campo de Prática', fontsize=12, fontweight='bold')
            ax2.tick_params(axis='x', rotation=45)
            ax2.set_ylabel('Número de Respostas')
            
            plt.suptitle(f'Comparação Questão {questao_num}', fontsize=14, fontweight='bold')
            plt.tight_layout()
            st.pyplot(fig)
            
            # Análise da diferença
            pontuacao_map = {'Concordo Muito': 5, 'Concordo': 4, 'Neutro': 3, 'Discordo': 2, 'Discordo muito': 1}
            sala_numerico = respostas_sala.map(pontuacao_map)
            campo_numerico = respostas_campo.map(pontuacao_map)
            
            media_sala = sala_numerico.mean()
            media_campo = campo_numerico.mean()
            diferenca = media_campo - media_sala
            
            st.markdown('<div class="metric-card">', unsafe_allow_html=True)
            st.markdown("**Análise da Diferença:**")
            st.write(f"Média Sala: **{media_sala:.2f}**")
            st.write(f"Média Campo: **{media_campo:.2f}**")
            
            if diferenca > 0.5:
                st.success(f"🔺 Campo de Prática tem média **{diferenca:.2f} pontos maior** que Sala de Aula")
            elif diferenca < -0.5:
                st.error(f"🔻 Campo de Prática tem média **{abs(diferenca):.2f} pontos menor** que Sala de Aula")
            else:
                st.info(f"⚖️ Diferença mínima: **{diferenca:.2f} pontos**")
            st.markdown('</div>', unsafe_allow_html=True)

# Função para análise de texto livre
def analise_texto_livre(df, coluna_texto):
    """Análise da questão de texto livre"""
    if df is None or coluna_texto is None or coluna_texto not in df.columns:
        return
    
    st.markdown('<div class="sub-header">💭 Análise das Respostas Textuais</div>', unsafe_allow_html=True)
    
    respostas_texto = df[coluna_texto].dropna()
    
    if respostas_texto.empty:
        st.info("Nenhuma resposta textual disponível.")
        return
    
    # Converter para string se necessário
    respostas_texto = respostas_texto.astype(str)
    
    # Estatísticas básicas
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Total de Respostas", len(respostas_texto))
    with col2:
        tamanho_medio = respostas_texto.str.len().mean()
        st.metric("Tamanho Médio", f"{tamanho_medio:.0f} caracteres")
    with col3:
        respostas_unicas = respostas_texto.nunique()
        st.metric("Respostas Únicas", respostas_unicas)
    
    # Visualizar respostas
    st.markdown("### 📝 Respostas Completas")
    
    # Opção para filtrar por tamanho
    tamanho_min = st.slider("Filtrar por tamanho mínimo de resposta:", 0, 500, 10, 10)
    respostas_filtradas = respostas_texto[respostas_texto.str.len() >= tamanho_min]
    
    # Mostrar respostas em expansores
    for idx, (i, resposta) in enumerate(respostas_filtradas.head(20).items(), 1):
        with st.expander(f"Resposta {idx} ({len(resposta)} caracteres)"):
            st.write(resposta)
    
    if len(respostas_filtradas) > 20:
        st.info(f"Mostrando 20 de {len(respostas_filtradas)} respostas. Use os filtros para ver mais.")
    
    # Análise de palavras-chave
    st.markdown("### 🔍 Palavras Mais Frequentes")
    
    try:
        # Extrair palavras (simplificado)
        todas_respostas = ' '.join(respostas_texto.str.lower())
        palavras = re.findall(r'\b\w{3,}\b', todas_respostas)
        
        # Remover palavras comuns em português
        stopwords = {'de', 'da', 'do', 'em', 'com', 'para', 'por', 'os', 'as', 'um', 'uma',
                    'é', 'são', 'que', 'não', 'se', 'como', 'mais', 'mas', 'ao', 'aos',
                    'na', 'no', 'nas', 'nos', 'pelo', 'pela', 'pelos', 'pelas', 'uma',
                    'ou', 'ser', 'sua', 'seu', 'seus', 'suas', 'esse', 'essa', 'isso',
                    'esta', 'este', 'está', 'estão', 'tem', 'têm', 'foi', 'foram', 'há'}
        
        palavras_filtradas = [p for p in palavras if p not in stopwords]
        
        from collections import Counter
        contador = Counter(palavras_filtradas)
        palavras_comuns = contador.most_common(20)
        
        # Criar gráfico de palavras
        if palavras_comuns:
            palavras, frequencias = zip(*palavras_comuns)
            
            fig, ax = plt.subplots(figsize=(12, 8))
            bars = ax.barh(palavras, frequencias, color=plt.cm.viridis(np.linspace(0.2, 0.8, len(palavras))))
            ax.set_title('Palavras Mais Frequentes nas Respostas', fontsize=14, fontweight='bold')
            ax.set_xlabel('Frequência')
            
            # Adicionar valores
            for bar in bars:
                width = bar.get_width()
                ax.text(width + 0.5, bar.get_y() + bar.get_height()/2.,
                       f'{int(width)}', ha='left', va='center')
            
            plt.tight_layout()
            st.pyplot(fig)
    except Exception as e:
        st.warning(f"Não foi possível realizar análise de palavras: {e}")

# Função para análise de tendências
def analise_tendencias(df):
    """Análise de tendências temporais"""
    if df is None or 'Data' not in df.columns:
        return
    
    st.markdown('<div class="sub-header">📈 Tendências Temporais</div>', unsafe_allow_html=True)
    
    # Agrupar por data
    respostas_por_data = df.groupby('Data').size().reset_index(name='Contagem')
    respostas_por_data = respostas_por_data.sort_values('Data')
    
    fig, ax = plt.subplots(figsize=(12, 6))
    ax.plot(respostas_por_data['Data'], respostas_por_data['Contagem'], 
           marker='o', linewidth=2, markersize=8, color='#3B82F6')
    ax.fill_between(respostas_por_data['Data'], respostas_por_data['Contagem'], 
                   alpha=0.3, color='#93C5FD')
    
    ax.set_title('Respostas ao Longo do Tempo', fontsize=14, fontweight='bold')
    ax.set_xlabel('Data')
    ax.set_ylabel('Número de Respostas')
    ax.grid(True, alpha=0.3)
    ax.tick_params(axis='x', rotation=45)
    
    plt.tight_layout()
    st.pyplot(fig)
    
    # Estatísticas
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Período Total", f"{len(respostas_por_data)} dias")
    with col2:
        media_diaria = respostas_por_data['Contagem'].mean()
        st.metric("Média Diária", f"{media_diaria:.1f}")
    with col3:
        pico = respostas_por_data['Contagem'].max()
        st.metric("Pico de Respostas", f"{int(pico)}")

# Função para análise geral
def analise_geral(df, questoes):
    """Análise geral de todas as questões"""
    if df is None or not questoes:
        return
    
    st.markdown('<div class="sub-header">📋 Visão Geral das Questões</div>', unsafe_allow_html=True)
    
    # Calcular estatísticas para cada questão
    resultados = []
    
    for col, info in questoes.items():
        if col in df.columns:
            respostas = df[col].dropna()
            if not respostas.empty and len(respostas) > 0:
                # Converter para pontuação numérica
                pontuacao_map = {
                    'Concordo Muito': 5,
                    'Concordo': 4,
                    'Neutro': 3,
                    'Discordo': 2,
                    'Discordo muito': 1
                }
                
                try:
                    respostas_numericas = respostas.map(pontuacao_map)
                    media = respostas_numericas.mean()
                    total = len(respostas)
                    
                    resultados.append({
                        'Questão': f"{info['tipo']} - {info['numero']}",
                        'Tipo': info['tipo'],
                        'Número': int(info['numero']) if info['numero'].isdigit() else 0,
                        'Média': media,
                        'Total Respostas': total,
                        'Texto': info['texto'][:100] + "..."
                    })
                except:
                    continue
    
    if resultados:
        df_resultados = pd.DataFrame(resultados)
        
        # Ordenar por tipo e número
        df_resultados = df_resultados.sort_values(['Tipo', 'Número'])
        
        # Mostrar tabela
        st.dataframe(
            df_resultados[['Questão', 'Média', 'Total Respostas', 'Texto']],
            use_container_width=True,
            hide_index=True
        )
        
        # Gráfico de médias por tipo
        st.markdown("### 📊 Médias por Tipo de Questão")
        
        fig, ax = plt.subplots(figsize=(12, 6))
        
        tipos = df_resultados['Tipo'].unique()
        cores = {'Sala': '#3B82F6', 'Campo': '#10B981', 'Geral': '#8B5CF6'}
        
        for tipo in tipos:
            dados_tipo = df_resultados[df_resultados['Tipo'] == tipo]
            ax.scatter(dados_tipo['Número'], dados_tipo['Média'], 
                      label=tipo, s=100, alpha=0.7, color=cores.get(tipo, '#6B7280'))
        
        ax.axhline(y=3, color='gray', linestyle='--', alpha=0.5, label='Média Neutra (3.0)')
        ax.set_xlabel('Número da Questão')
        ax.set_ylabel('Média de Pontuação')
        ax.set_title('Médias de Pontuação por Questão e Tipo', fontsize=14, fontweight='bold')
        ax.legend()
        ax.grid(True, alpha=0.3)
        
        plt.tight_layout()
        st.pyplot(fig)

# Função principal
def main():
    if uploaded_file and df is not None:
        try:
            # Processar dados
            df_processed = processar_dados(df, anos_filtro, generos_filtro, faixas_filtro)
            
            # Identificar questões
            questoes, questoes_sala, questoes_campo, questoes_gerais, texto_livre = identificar_questoes(df_processed)
            
            # Mostrar informações básicas
            st.sidebar.markdown("---")
            st.sidebar.markdown("### 📊 Informações do Dataset")
            st.sidebar.write(f"**Total de registros:** {len(df_processed)}")
            st.sidebar.write(f"**Questões identificadas:** {len(questoes)}")
            st.sidebar.write(f"**Questões de texto livre:** {'Sim' if texto_livre else 'Não'}")
            
            # Criar abas para diferentes análises
            tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
                "📊 Visão Geral", 
                "🏫 Sala de Aula", 
                "🏥 Campo de Prática", 
                "📝 Questões Gerais",
                "🔄 Comparação",
                "💬 Análise Textual"
            ])
            
            with tab1:
                # Visão geral demográfica
                st.markdown('<div class="sub-header">👥 Perfil dos Respondentes</div>', unsafe_allow_html=True)
                criar_vis_demograficas(df_processed)
                
                # Análise de tendências
                analise_tendencias(df_processed)
                
                # Análise geral de questões
                analise_geral(df_processed, questoes)
            
            with tab2:
                analisar_questoes(df_processed, questoes, "Sala")
            
            with tab3:
                analisar_questoes(df_processed, questoes, "Campo")
            
            with tab4:
                analisar_questoes(df_processed, questoes, "Geral")
            
            with tab5:
                analise_comparativa(df_processed, questoes)
            
            with tab6:
                analise_texto_livre(df_processed, texto_livre)
            
            # Rodapé com informações
            st.markdown("---")
            col1, col2, col3 = st.columns(3)
            with col2:
                st.caption("Dashboard desenvolvido para análise da pesquisa de segurança do paciente")
                st.caption(f"Total de registros processados: {len(df_processed)}")
            
        except Exception as e:
            st.error(f"Erro ao processar dados: {str(e)}")
            import traceback
            with st.expander("Detalhes do erro"):
                st.code(traceback.format_exc())
    else:
        # Tela inicial
        col1, col2, col3 = st.columns([1, 2, 1])
        with col2:
            st.markdown("""
            ## Bem-vindo ao Dashboard de Análise
            
            Para começar, faça o upload do arquivo Excel com os dados da pesquisa.
            
            **Arquivo esperado:** `PESQUISA DE SEGURANÇA DO PACIENTE - RESPOSTAS PLANILHA.xlsx`
            
            ### Funcionalidades disponíveis:
            
            1. **Visão Geral Demográfica**
               - Perfil dos respondentes
               - Distribuição por ano, gênero e faixa etária
            
            2. **Análise por Tipo de Questão**
               - Sala de Aula
               - Campo de Prática
               - Questões Gerais
            
            3. **Análise Comparativa**
               - Comparação entre Sala de Aula e Campo de Prática
            
            4. **Análise Textual**
               - Respostas abertas
               - Palavras mais frequentes
            
            5. **Tendências Temporais**
               - Evolução das respostas ao longo do tempo
            """)
            
            st.info("👈 Use a barla lateral para fazer upload do arquivo")

if __name__ == "__main__":
    main()