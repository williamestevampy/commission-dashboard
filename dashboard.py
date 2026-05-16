import os
import datetime
import pandas as pd
import streamlit as st

from data_loader import (
    load_data, load_config, save_config,
    test_mysql_connection, test_postgresql_connection,
    MONTHS, EXCEL_PATH,
)
from charts import (
    chart_monthly_totals,
    chart_empresa_donut,
    chart_by_rate,
    chart_monthly_empresa,
    chart_top10,
    chart_taxa_empresa,
    chart_monthly_comparison,
)
from pdf_export import generate_pdf
from logo_utils import logo_to_bytes

LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'logo_wbl.png')

st.set_page_config(
    page_title='Dashboard WBL PRIME',
    page_icon='📊',
    layout='wide',
    initial_sidebar_state='expanded',
)

if 'dark_mode' not in st.session_state:
    st.session_state.dark_mode = True

# ── CSS dinâmico (dark ou light) ─────────────────────────────────────────────
_DARK_CSS = """
/* Header e barra superior */
header[data-testid="stHeader"],
[data-testid="stToolbar"],
[data-testid="stDecoration"] { background-color: #0D1117 !important; }

/* Corpo principal */
[data-testid="stAppViewContainer"],
.stApp { background-color: #0D1117; }

/* Sidebar */
[data-testid="stSidebar"] { background-color: #1A1F2E; border-right: 1px solid #2D3748; }
[data-testid="stSidebar"] * { color: #E2E8F0 !important; }
[data-testid="stSidebar"] img { filter: brightness(0) invert(1); }

/* Abas */
[data-testid="stTabs"] button { color: #A0AEC0; font-weight: 600; font-size: 0.95rem; }
[data-testid="stTabs"] button[aria-selected="true"] { color: #4F8EF7; border-bottom: 2px solid #4F8EF7; }

/* Cards KPI */
.metric-card {
    background: linear-gradient(135deg, #1A1F2E 0%, #2D3748 100%);
    border: 1px solid #4F8EF7; border-radius: 12px;
    padding: 18px 12px; text-align: center; margin-bottom: 8px;
}
.metric-value        { font-size: 1.6rem; font-weight: 800; color: #4F8EF7; }
.metric-value-purple { font-size: 1.6rem; font-weight: 800; color: #7C3AED; }
.metric-label  { font-size: 0.8rem; color: #A0AEC0; margin-top: 4px; }
.metric-icon   { font-size: 1.5rem; margin-bottom: 4px; }

/* Textos gerais */
h1, h2, h3 { color: #E2E8F0 !important; }
p, div { color: #CBD5E0; }
[data-testid="stDataFrame"] { background-color: #1A1F2E; }

/* Botão tema */
.btn-tema > button {
    background: #2D3748 !important; color: #E2E8F0 !important;
    border: 1px solid #4F8EF7 !important; border-radius: 8px !important;
    font-weight: 600 !important; width: 100% !important;
    padding: 10px 0 !important; font-size: 0.9rem !important;
}
.btn-tema > button:hover { background: #4F8EF7 !important; color: white !important; }

/* Outros botões */
.stButton > button {
    background: linear-gradient(135deg, #1B3A6B, #4F8EF7);
    color: white; border: none; border-radius: 8px;
    font-weight: 600; padding: 8px 20px;
}
"""

_LIGHT_CSS = """
/* Header e barra superior */
header[data-testid="stHeader"],
[data-testid="stToolbar"],
[data-testid="stDecoration"] { background-color: #F8FAFC !important; }

/* Corpo principal */
[data-testid="stAppViewContainer"],
.stApp { background-color: #F8FAFC; }

/* Sidebar */
[data-testid="stSidebar"] { background-color: #FFFFFF; border-right: 1px solid #E2E8F0; }
[data-testid="stSidebar"] * { color: #1E293B !important; }
[data-testid="stSidebar"] img { filter: none !important; }

/* Abas */
[data-testid="stTabs"] button { color: #64748B; font-weight: 600; font-size: 0.95rem; }
[data-testid="stTabs"] button[aria-selected="true"] { color: #4F8EF7; border-bottom: 2px solid #4F8EF7; }

/* Cards KPI */
.metric-card {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px;
    padding: 18px 12px; text-align: center; margin-bottom: 8px;
    box-shadow: 0 1px 4px rgba(0,0,0,0.08);
}
.metric-value        { font-size: 1.6rem; font-weight: 800; color: #4F8EF7; }
.metric-value-purple { font-size: 1.6rem; font-weight: 800; color: #7C3AED; }
.metric-label  { font-size: 0.8rem; color: #64748B; margin-top: 4px; }
.metric-icon   { font-size: 1.5rem; margin-bottom: 4px; }

/* Textos gerais */
h1, h2, h3 { color: #1E293B !important; }
p, div { color: #334155; }
[data-testid="stDataFrame"] { background-color: #FFFFFF; }

/* Botão tema */
.btn-tema > button {
    background: #FFFFFF !important; color: #1E293B !important;
    border: 1.5px solid #1B3A6B !important; border-radius: 8px !important;
    font-weight: 600 !important; width: 100% !important;
    padding: 10px 0 !important; font-size: 0.9rem !important;
}
.btn-tema > button:hover { background: #1B3A6B !important; color: white !important; }

/* Outros botões */
.stButton > button {
    background: linear-gradient(135deg, #1B3A6B, #4F8EF7);
    color: white; border: none; border-radius: 8px;
    font-weight: 600; padding: 8px 20px;
}
"""

dark = st.session_state.dark_mode
st.markdown(f'<style>{_DARK_CSS if dark else _LIGHT_CSS}</style>', unsafe_allow_html=True)


@st.cache_data(ttl=30)
def get_data():
    return load_data()


def _brl(v: float) -> str:
    return f'R$ {v:,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.')


def _card(icon: str, label: str, value: str, color_class: str = 'metric-value') -> str:
    return (
        f'<div class="metric-card">'
        f'<div class="metric-icon">{icon}</div>'
        f'<div class="{color_class}">{value}</div>'
        f'<div class="metric-label">{label}</div>'
        f'</div>'
    )


def render_fonte_dados():
    cfg = load_config()
    source = cfg.get('source', 'sqlite')

    _OPTIONS = [
        '📄 Excel', '🗃️ SQLite', '🗄️ MySQL / MariaDB',
        '🐘 PostgreSQL', '📋 CSV', '📊 Google Sheets', '🌐 API REST',
    ]
    _SOURCE_MAP = {
        '📄 Excel': 'excel', '🗃️ SQLite': 'sqlite', '🗄️ MySQL / MariaDB': 'mysql',
        '🐘 PostgreSQL': 'postgresql', '📋 CSV': 'csv',
        '📊 Google Sheets': 'google_sheets', '🌐 API REST': 'api_rest',
    }
    _IDX = {v: i for i, v in enumerate(_SOURCE_MAP.values())}

    with st.expander('⚙️ Fonte de Dados', expanded=False):
        escolha = st.radio('Tipo de fonte:', _OPTIONS,
                           index=_IDX.get(source, 0), key='radio_fonte')
        fonte = _SOURCE_MAP[escolha]

        if fonte == 'excel':
            excel_path = st.text_input('📁 Caminho do arquivo Excel:',
                                       value=cfg['excel'].get('path', EXCEL_PATH), key='excel_path')
            excel_sheet = st.text_input('📋 Nome da aba:',
                                        value=cfg['excel'].get('sheet', 'Planilha1'), key='excel_sheet')
            if st.button('💾 Salvar', key='salvar_excel', use_container_width=True):
                cfg['source'] = 'excel'
                cfg['excel'] = {'path': excel_path, 'sheet': excel_sheet}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        elif fonte == 'sqlite':
            default_db = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'banco_comissoes.db')
            sqlite_path = st.text_input('📂 Caminho do banco (.db):',
                                        value=cfg.get('sqlite', {}).get('path', default_db), key='sqlite_path')
            db_existe = os.path.exists(sqlite_path)
            if db_existe:
                st.success(f'✅ Banco encontrado ({os.path.getsize(sqlite_path) // 1024} KB)')
            else:
                st.warning('⚠️ Banco não encontrado. Execute: `py excel_para_banco.py`')
            if st.button('💾 Salvar', key='salvar_sqlite', use_container_width=True, disabled=not db_existe):
                cfg['source'] = 'sqlite'
                cfg['sqlite'] = {'path': sqlite_path}
                save_config(cfg); st.cache_data.clear(); st.rerun()
            st.divider()
            st.caption('Para criar o banco a partir do Excel, execute no terminal:')
            st.code('py excel_para_banco.py', language='bash')

        elif fonte == 'mysql':
            c1, c2 = st.columns([3, 1])
            host = c1.text_input('Host:', value=cfg['mysql'].get('host', 'localhost'), key='mysql_host')
            port = c2.text_input('Porta:', value=str(cfg['mysql'].get('port', 3306)), key='mysql_port')
            database = st.text_input('Banco:', value=cfg['mysql'].get('database', ''), key='mysql_db')
            user = st.text_input('Usuário:', value=cfg['mysql'].get('user', ''), key='mysql_user')
            password = st.text_input('Senha:', value=cfg['mysql'].get('password', ''),
                                     type='password', key='mysql_pwd')
            query = st.text_area('Query:', value=cfg['mysql'].get('query', 'SELECT * FROM comissoes'),
                                 key='mysql_query', height=60)
            c1b, c2b = st.columns(2)
            if c1b.button('🔌 Testar', key='testar_mysql', use_container_width=True):
                err = test_mysql_connection({'host': host, 'port': port, 'database': database,
                                             'user': user, 'password': password, 'query': query})
                st.error(f'❌ {err}') if err else st.success('✅ Conexão OK!')
            if c2b.button('💾 Salvar', key='salvar_mysql', use_container_width=True):
                cfg['source'] = 'mysql'
                cfg['mysql'] = {'host': host, 'port': int(port or 3306), 'database': database,
                                 'user': user, 'password': password, 'query': query}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        elif fonte == 'postgresql':
            c1, c2 = st.columns([3, 1])
            host = c1.text_input('Host:', value=cfg['postgresql'].get('host', 'localhost'), key='pg_host')
            port = c2.text_input('Porta:', value=str(cfg['postgresql'].get('port', 5432)), key='pg_port')
            database = st.text_input('Banco:', value=cfg['postgresql'].get('database', ''), key='pg_db')
            user = st.text_input('Usuário:', value=cfg['postgresql'].get('user', ''), key='pg_user')
            password = st.text_input('Senha:', value=cfg['postgresql'].get('password', ''),
                                     type='password', key='pg_pwd')
            query = st.text_area('Query:', value=cfg['postgresql'].get('query', 'SELECT * FROM comissoes'),
                                 key='pg_query', height=60)
            c1b, c2b = st.columns(2)
            if c1b.button('🔌 Testar', key='testar_pg', use_container_width=True):
                err = test_postgresql_connection({'host': host, 'port': port, 'database': database,
                                                  'user': user, 'password': password, 'query': query})
                st.error(f'❌ {err}') if err else st.success('✅ Conexão OK!')
            if c2b.button('💾 Salvar', key='salvar_pg', use_container_width=True):
                cfg['source'] = 'postgresql'
                cfg['postgresql'] = {'host': host, 'port': int(port or 5432), 'database': database,
                                      'user': user, 'password': password, 'query': query}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        elif fonte == 'csv':
            csv_path = st.text_input('📁 Caminho do CSV:',
                                     value=cfg['csv'].get('path', './sample_data.csv'), key='csv_path')
            sep = st.text_input('Separador:', value=cfg['csv'].get('separator', ','), key='csv_sep')
            csv_existe = os.path.exists(csv_path)
            st.success('✅ Arquivo encontrado') if csv_existe else st.warning('⚠️ Arquivo não encontrado.')
            if st.button('💾 Salvar', key='salvar_csv', use_container_width=True, disabled=not csv_existe):
                cfg['source'] = 'csv'
                cfg['csv'] = {'path': csv_path, 'separator': sep}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        elif fonte == 'google_sheets':
            spreadsheet_id = st.text_input('ID da planilha:',
                                           value=cfg['google_sheets'].get('spreadsheet_id', ''), key='gs_id')
            sheet_name = st.text_input('Nome da aba:',
                                       value=cfg['google_sheets'].get('sheet_name', 'Planilha1'), key='gs_sheet')
            creds_file = st.text_input('Arquivo de credenciais:',
                                       value=cfg['google_sheets'].get('credentials_file', 'credentials.json'),
                                       key='gs_creds')
            st.caption('Baixe o JSON da Google Cloud Console e coloque na pasta do projeto.')
            if st.button('💾 Salvar', key='salvar_gs', use_container_width=True):
                cfg['source'] = 'google_sheets'
                cfg['google_sheets'] = {'spreadsheet_id': spreadsheet_id, 'sheet_name': sheet_name,
                                        'credentials_file': creds_file}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        elif fonte == 'api_rest':
            url = st.text_input('URL da API:', value=cfg['api_rest'].get('url', ''), key='api_url')
            method = st.selectbox('Método HTTP:', ['GET', 'POST'], key='api_method',
                                  index=0 if cfg['api_rest'].get('method', 'GET') == 'GET' else 1)
            data_path = st.text_input('Caminho para os dados no JSON (ex: data):',
                                      value=cfg['api_rest'].get('data_path', 'data'), key='api_path')
            st.caption('Adicione headers de autenticação diretamente no config.json se necessário.')
            if st.button('💾 Salvar', key='salvar_api', use_container_width=True):
                cfg['source'] = 'api_rest'
                cfg['api_rest'] = {'url': url, 'method': method,
                                   'headers': cfg['api_rest'].get('headers', {}), 'data_path': data_path}
                save_config(cfg); st.cache_data.clear(); st.rerun()

        st.divider()
        st.caption(f'**Ativo:** {source}')


def render_schema_settings(data: dict):
    cfg = load_config()
    schema = cfg.get('schema', {})
    all_companies = (
        sorted(data['df']['empresa'].unique().tolist())
        if not data['df'].empty else schema.get('companies', [])
    )
    with st.expander('🏢 Empresas & Período', expanded=False):
        selected_companies = st.multiselect(
            'Empresas para analisar:',
            options=all_companies,
            default=[c for c in schema.get('companies', all_companies) if c in all_companies],
            key='schema_companies',
        )
        if st.button('💾 Salvar empresas', key='salvar_schema', use_container_width=True):
            cfg['schema']['companies'] = selected_companies
            save_config(cfg)
            st.cache_data.clear()
            st.success('✅ Schema salvo! Recarregando...')
            st.rerun()


def render_sidebar():
    cfg = load_config()
    with st.sidebar:
        if os.path.exists(LOGO_PATH):
            st.image(logo_to_bytes(LOGO_PATH), use_container_width=True)
        st.divider()

        label = '☀️  Mudar para Modo Claro' if st.session_state.dark_mode else '🌙  Mudar para Modo Escuro'
        st.markdown('<div class="btn-tema">', unsafe_allow_html=True)
        if st.button(label, key='btn_tema', use_container_width=True):
            st.session_state.dark_mode = not st.session_state.dark_mode
            st.rerun()
        st.markdown('</div>', unsafe_allow_html=True)

        st.divider()
        st.markdown('### Análise de Comissões')
        fonte_ativa = cfg.get('source', 'sqlite')
        st.caption(f'🗄️ Fonte: {fonte_ativa}')
        st.divider()
        if st.button('🔄 Atualizar Dados'):
            st.cache_data.clear()
            st.rerun()
        st.caption('Auto-atualiza a cada 30 segundos')
        st.divider()
        render_fonte_dados()


def render_kpi_row(kpis: dict, num_clients: int):
    cols = st.columns(5)
    cards = [
        ('💰', 'Total Vendido',   _brl(kpis['total_vendido'])),
        ('🏆', 'Total Comissão',  _brl(kpis['total_comissao'])),
        ('✅', 'Total Faturado',  _brl(kpis['total_faturado'])),
        ('⏳', 'Saldo a Receber', _brl(kpis['saldo_receber'])),
        ('👥', 'Nº Clientes',     str(num_clients)),
    ]
    for col, (icon, label, value) in zip(cols, cards):
        col.markdown(_card(icon, label, value), unsafe_allow_html=True)


def render_empresa_kpis(df, color_class: str):
    cols = st.columns(3)
    items = [
        ('💵', 'Total Vendido',  _brl(float(df['valor'].sum()) if not df.empty else 0)),
        ('💸', 'Total Comissão', _brl(float(df['valor_comissao'].sum()) if not df.empty else 0)),
        ('📦', 'Nº Pedidos',     str(len(df))),
    ]
    for col, (icon, label, value) in zip(cols, items):
        col.markdown(_card(icon, label, value, color_class), unsafe_allow_html=True)


def render_table(df: pd.DataFrame):
    if df.empty:
        st.info('Sem dados para exibir.')
        return
    cols_map = {
        'cliente': 'Cliente',
        'data_pedido': 'Data Pedido',
        'valor': 'Valor (R$)',
        'comissao_pct': 'Comissão %',
        'valor_comissao': 'Valor Comissão (R$)',
        'parcelas': 'Parcelas',
        'faturamento': 'Faturamento',
    }
    available = {k: v for k, v in cols_map.items() if k in df.columns}
    display = df[list(available)].rename(columns=available).copy()
    if 'Valor (R$)' in display.columns:
        display['Valor (R$)'] = display['Valor (R$)'].map(_brl)
    if 'Valor Comissão (R$)' in display.columns:
        display['Valor Comissão (R$)'] = display['Valor Comissão (R$)'].map(_brl)
    if 'Comissão %' in display.columns:
        display['Comissão %'] = display['Comissão %'].astype(str) + '%'
    st.dataframe(display, use_container_width=True, hide_index=True)


def main():
    render_sidebar()
    d = st.session_state.dark_mode

    try:
        data = get_data()
    except Exception as exc:
        st.error(f'Erro ao carregar dados: {exc}')
        st.info('Verifique a configuração da fonte de dados no painel ⚙️.')
        st.stop()

    companies = data.get('companies', ['JURATOYS', 'MAPED'])
    periods = data.get('periods', MONTHS)

    with st.sidebar:
        render_schema_settings(data)

    tab_labels = ['📊  Resumo Geral'] + [f'🔵  {c}' for c in companies] + ['📅  Projeção Mensal']
    tabs = st.tabs(tab_labels)

    with tabs[0]:
        st.markdown('## Resumo Geral — WBL PRIME')
        render_kpi_row(data['kpis'], data['num_clients'])
        st.markdown('---')
        c1, c2 = st.columns([2, 1])
        with c1:
            st.plotly_chart(chart_monthly_totals(data['monthly_totals'], d, periods),
                            use_container_width=True)
        with c2:
            st.plotly_chart(chart_empresa_donut(data['df'], d), use_container_width=True)
        st.plotly_chart(chart_by_rate(data['by_rate'], d), use_container_width=True)

    _colors = ['metric-value', 'metric-value-purple']
    _chart_colors = ['#4F8EF7', '#7C3AED', '#10B981', '#F59E0B', '#EF4444']
    for i, company in enumerate(companies):
        with tabs[i + 1]:
            st.markdown(f'## {company}')
            company_df = data['df_by_company'].get(company, pd.DataFrame())
            render_empresa_kpis(company_df, _colors[i % len(_colors)])
            st.markdown('---')
            company_monthly = data['monthly_by_company'].get(company, {})
            color = _chart_colors[i % len(_chart_colors)]
            st.plotly_chart(
                chart_monthly_empresa(company_monthly, company, color, d, periods),
                use_container_width=True,
            )
            c1, c2 = st.columns([1, 1])
            with c1:
                st.plotly_chart(chart_taxa_empresa(company_df, company, d), use_container_width=True)
            with c2:
                st.plotly_chart(chart_top10(company_df, company, d), use_container_width=True)
            st.markdown('#### Clientes')
            render_table(company_df)

    with tabs[-1]:
        st.markdown('## Projeção Mensal de Comissões')
        st.plotly_chart(
            chart_monthly_comparison(data['monthly_by_company'], d, periods),
            use_container_width=True,
        )

        proj_data = {'Mês': periods}
        for company in companies:
            monthly = data['monthly_by_company'].get(company, {})
            proj_data[f'{company} (R$)'] = [_brl(monthly.get(m, 0)) for m in periods]
        proj_data['Total (R$)'] = [_brl(data['monthly_totals'].get(m, 0)) for m in periods]
        st.dataframe(pd.DataFrame(proj_data), use_container_width=True, hide_index=True)

        st.markdown('---')
        st.markdown('### 📄 Exportar Relatório PDF')
        if st.button('⬇️ Gerar PDF — Projeção Mensal'):
            with st.spinner('Gerando PDF...'):
                pdf_bytes = generate_pdf(
                    kpis=data['kpis'],
                    monthly_totals=data['monthly_totals'],
                    monthly_juratoys=data['monthly_by_company'].get(
                        companies[0], {p: 0.0 for p in periods}),
                    monthly_maped=data['monthly_by_company'].get(
                        companies[1] if len(companies) > 1 else companies[0], {p: 0.0 for p in periods}),
                    logo_path=LOGO_PATH,
                )
            filename = f"projecao_wbl_{datetime.datetime.now().strftime('%Y%m%d')}.pdf"
            st.download_button(
                label='📥 Clique aqui para baixar o PDF',
                data=pdf_bytes,
                file_name=filename,
                mime='application/pdf',
            )


if __name__ == '__main__':
    main()