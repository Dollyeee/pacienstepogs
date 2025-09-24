# Importando as bibliotecas necessárias
import streamlit as st
import pandas as pd
from datetime import datetime
import io # Usado para criar o arquivo Excel em memória para download

# --- Configuração da Página ---
# Define o título da aba do navegador e o layout da página
st.set_page_config(page_title="Análise de Pacientes", layout="wide")

# --- Título Principal da Aplicação ---
st.title(" ferramenta de Análise de Pacientes por Situação")

# --- Lógica Principal da Aplicação ---

# A função de análise foi adaptada do seu código original.
# Ela recebe os dados e os filtros como parâmetros.
def analisar_dados(df, data_referencia, periodo_de, periodo_ate, tipo_atendimento_selecionado, profissional_selecionado, status_selecionados):
    """
    Esta função contém a lógica principal de processamento dos dados.
    Ela filtra o DataFrame do pandas com base nas escolhas do usuário.
    """
    # Bloco de segurança para evitar erros se colunas não existirem
    colunas_obrigatorias = ['Nome do Paciente', 'Telefones', 'Data', 'Situação', 'Tipo de Atendimento']
    colunas_faltando = [col for col in colunas_obrigatorias if col not in df.columns]
    if colunas_faltando:
        st.error(f"As seguintes colunas obrigatórias não foram encontradas no arquivo: {', '.join(colunas_faltando)}")
        return None, None

    # Converte a coluna 'Data' para o formato datetime
    df['Data'] = pd.to_datetime(df['Data'])
    
    # Lógica para identificar pacientes com agendamento futuro ou situação resolvida
    latest_app_info = df.sort_values('Data', ascending=False).drop_duplicates('Nome do Paciente').copy()
    status_conclusivos = ['atendido', 'confirmado', 'reagendado', 'sala de espera', 'em atendimento', 'agendado']
    cond_futuro = latest_app_info['Data'] >= data_referencia
    cond_passado_ok = (latest_app_info['Data'] < data_referencia) & (latest_app_info['Situação'].str.lower().isin(status_conclusivos))
    pacientes_ok = latest_app_info[cond_futuro | cond_passado_ok]['Nome do Paciente'].unique()
    
    # Prepara um DataFrame com informações de agendamentos futuros
    df_futuro = df[df['Data'] >= data_referencia].copy()
    if not df_futuro.empty:
        latest_future_app = df_futuro.sort_values('Data', ascending=False).drop_duplicates('Nome do Paciente').copy()
        latest_future_app = latest_future_app[['Nome do Paciente', 'Data', 'Situação', 'Tipo de Atendimento']].rename(columns={'Data': 'Data_Futura', 'Situação': 'Status_Futuro', 'Tipo de Atendimento': 'Tipo_Futuro'})
    else:
        latest_future_app = pd.DataFrame(columns=['Nome do Paciente', 'Data_Futura', 'Status_Futuro', 'Tipo_Futuro'])
        
    # Filtra os dados com base nos status selecionados e no período de datas
    df_problemas_base = df[df['Situação'].isin(status_selecionados)]
    df_problemas_base = df_problemas_base[(df_problemas_base['Data'] >= periodo_de) & (df_problemas_base['Data'] <= periodo_ate)]
    
    # Aplica filtros de tipo de atendimento e profissional, se selecionados
    if tipo_atendimento_selecionado and tipo_atendimento_selecionado != '**TODOS OS TIPOS**':
        df_problemas_filtrados = df_problemas_base[df_problemas_base['Tipo de Atendimento'] == tipo_atendimento_selecionado]
    else:
        df_problemas_filtrados = df_problemas_base
        
    if profissional_selecionado and profissional_selecionado != '**TODOS**' and 'Profissional' in df_problemas_filtrados.columns:
        df_problemas_filtrados = df_problemas_filtrados[df_problemas_filtrados['Profissional'] == profissional_selecionado]

    # Separa os pacientes que têm e não têm agendamento futuro válido
    pacientes_alvo = df_problemas_filtrados['Nome do Paciente'].unique()
    pacientes_sem_futuro_valido = [p for p in pacientes_alvo if p not in pacientes_ok]
    pacientes_com_futuro_valido = [p for p in pacientes_alvo if p in pacientes_ok]
    
    df_sem_final = df_problemas_filtrados[df_problemas_filtrados['Nome do Paciente'].isin(pacientes_sem_futuro_valido)]
    df_com_final = df_problemas_filtrados[df_problemas_filtrados['Nome do Paciente'].isin(pacientes_com_futuro_valido)]
    
    # Regra de segurança para não mostrar status conclusivos na lista de "sem agendamento"
    status_de_exclusao_final = ['atendido', 'confirmado', 'reagendado', 'sala de espera', 'em atendimento', 'agendado']
    if not df_sem_final.empty:
        df_sem_final = df_sem_final[~df_sem_final['Situação'].str.strip().str.lower().isin(status_de_exclusao_final)]
    
    df_com_final = pd.merge(df_com_final, latest_future_app, on='Nome do Paciente', how='left')
    
    # Organiza os resultados em dicionários para exibição e salvamento
    resultados_sem_retorno = {}
    if not df_sem_final.empty:
        df_sem_final_formatado = df_sem_final[['Nome do Paciente', 'Telefones', 'Data', 'Situação', 'Tipo de Atendimento']].copy()
        df_sem_final_formatado['Data'] = df_sem_final_formatado['Data'].dt.strftime('%d/%m/%Y')
        for status, group in df_sem_final_formatado.groupby('Situação'):
            resultados_sem_retorno[status] = group.sort_values(by=['Nome do Paciente', 'Data'])
            
    resultados_com_retorno = {}
    if not df_com_final.empty:
        df_com_final = df_com_final.rename(columns={'Data': 'Data_Anterior'})
        df_com_final = df_com_final[['Nome do Paciente', 'Telefones', 'Data_Anterior', 'Situação', 'Tipo de Atendimento', 'Data_Futura', 'Status_Futuro', 'Tipo_Futuro']].copy()
        df_com_final['Data_Anterior'] = df_com_final['Data_Anterior'].dt.strftime('%d/%m/%Y')
        if 'Data_Futura' in df_com_final.columns:
            df_com_final['Data_Futura'] = pd.to_datetime(df_com_final['Data_Futura']).dt.strftime('%d/%m/%Y')
        df_com_final.fillna('-', inplace=True)
        for status, group in df_com_final.groupby('Situação'):
            resultados_com_retorno[status] = group.sort_values(by=['Nome do Paciente', 'Data_Anterior'])
            
    return resultados_sem_retorno, resultados_com_retorno


# --- Interface do Usuário (Frontend) ---

# Componente para o usuário fazer upload do arquivo Excel
uploaded_file = st.file_uploader("Selecione o arquivo Excel (.xlsx)", type=["xlsx"])

# Se um arquivo for carregado, a interface de filtros é exibida
if uploaded_file is not None:
    try:
        # Carrega o arquivo na memória
        df = pd.read_excel(uploaded_file)
        st.success("Arquivo carregado com sucesso! Agora configure os filtros abaixo.")

        # --- Painel de Filtros ---
        with st.expander("Filtros de Análise", expanded=True):
            # Cria colunas para organizar os filtros lado a lado
            col1, col2 = st.columns(2)
            
            with col1:
                # Filtros de data
                data_atual = st.date_input("Analisar futuros a partir de:", datetime.now())
                periodo_de = st.date_input("Analisar problemas de:", value=None, help="Deixe em branco para analisar desde o início.")
                
                # Filtro de profissional (só aparece se a coluna existir no arquivo)
                if 'Profissional' in df.columns:
                    profissionais = ['**TODOS**'] + sorted(df['Profissional'].dropna().unique())
                    profissional_selecionado = st.selectbox("Profissional:", profissionais)
                else:
                    profissional_selecionado = None
            
            with col2:
                # Mais filtros de data e tipo de atendimento
                periodo_ate = st.date_input("Até a data:", value=None, help="Deixe em branco para analisar até o final.")
                tipos_atendimento = ['**TODOS OS TIPOS**'] + sorted(df['Tipo de Atendimento'].dropna().unique())
                tipo_atendimento_selecionado = st.selectbox("Tipo de Atendimento:", tipos_atendimento)

            # Filtro de status (com checkboxes)
            status_unicos = sorted(df['Situação'].dropna().unique())
            status_selecionados = st.multiselect(
                "Selecione os Status para Análise:",
                options=status_unicos,
                default=status_unicos # Por padrão, todos vêm selecionados
            )

        # --- Botão para Iniciar a Análise ---
        if st.button("1. Realizar Análise", type="primary"):
            if not status_selecionados:
                st.warning("Por favor, selecione pelo menos um status para analisar.")
            else:
                # Converte as datas do Streamlit para o formato que o pandas entende
                data_referencia_ts = pd.Timestamp(data_atual)
                periodo_de_ts = pd.Timestamp(periodo_de) if periodo_de else pd.Timestamp.min
                periodo_ate_ts = pd.Timestamp(periodo_ate) if periodo_ate else pd.Timestamp.max

                # Mostra uma mensagem de "carregando..."
                with st.spinner('Analisando os dados... Por favor, aguarde.'):
                    # Chama a função de análise
                    res_sem, res_com = analisar_dados(df.copy(), data_referencia_ts, periodo_de_ts, periodo_ate_ts, tipo_atendimento_selecionado, profissional_selecionado, status_selecionados)
                    
                    # Armazena os resultados na "memória" da sessão do Streamlit
                    # para que o botão de download possa acessá-los.
                    st.session_state['resultados_sem_retorno'] = res_sem
                    st.session_state['resultados_com_retorno'] = res_com

                st.success("Análise concluída!")

        # --- Exibição dos Resultados ---
        # Verifica se os resultados existem na sessão antes de mostrá-los
        if 'resultados_sem_retorno' in st.session_state and 'resultados_com_retorno' in st.session_state:
            res_sem = st.session_state['resultados_sem_retorno']
            res_com = st.session_state['resultados_com_retorno']
            
            if not res_sem and not res_com:
                 st.info("Nenhum paciente foi encontrado para os filtros especificados.")
            else:
                # --- Seção para o botão de Download ---
                # Cria o arquivo Excel em memória para que o usuário possa baixar
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    if res_sem:
                        start_row = 0
                        for status, df_res in sorted(res_sem.items()):
                            pd.DataFrame([f"Situação Anterior: {status}"]).to_excel(writer, sheet_name="Pacientes_Sem_Retorno", startrow=start_row, index=False, header=False)
                            df_res.to_excel(writer, sheet_name="Pacientes_Sem_Retorno", startrow=start_row + 1, index=False)
                            start_row += len(df_res) + 3
                    if res_com:
                        start_row = 0
                        for status, df_res in sorted(res_com.items()):
                            pd.DataFrame([f"Situação Anterior: {status}"]).to_excel(writer, sheet_name="Pacientes_Com_Sit_Resolvida", startrow=start_row, index=False, header=False)
                            df_res.to_excel(writer, sheet_name="Pacientes_Com_Sit_Resolvida", startrow=start_row + 1, index=False)
                            start_row += len(df_res) + 3
                
                # O método getvalue() pega os bytes do arquivo gerado em memória
                processed_data = output.getvalue()

                st.download_button(
                    label="2. Salvar Resultados em Excel",
                    data=processed_data,
                    file_name="analise_pacientes.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                
                # Mostra os resultados na tela
                st.header("Pacientes SEM Agendamento Futuro Válido")
                if not res_sem:
                    st.write("Nenhum paciente encontrado neste grupo.")
                else:
                    for status, df_resultado in sorted(res_sem.items()):
                        st.subheader(f"Situação Anterior: {status}")
                        st.dataframe(df_resultado)

                st.divider() # Adiciona uma linha divisória

                st.header("Pacientes COM Situação Resolvida")
                if not res_com:
                    st.write("Nenhum paciente encontrado neste grupo.")
                else:
                    for status, df_resultado in sorted(res_com.items()):
                        st.subheader(f"Situação Anterior: {status}")
                        st.dataframe(df_resultado)

    except Exception as e:
        st.error(f"Ocorreu um erro ao processar o arquivo: {e}")