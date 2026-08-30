"""
HopeCar - Dashboard do Parceiro
---------------------------------
Le automaticamente os Excels mais recentes exportados do painel admin do
HopeCar (salvos numa pasta do Google Drive) e monta um dashboard
sempre atualizado, sem intervencao manual alem do proprio export.

Cada relatorio e identificado pelo prefixo numerico no nome do arquivo
(renomeado toda semana no export), por exemplo:

    09_solicitacoes_2026-08-27.xlsx        -> Analitico de Solicitacoes
    36_aceite_recusa_2026-08-27.xlsx       -> Aceite/Recusa dos Prestadores
    07_performance_motoristas_2026-08-27.xlsx -> Performance de Motoristas
    24_precos_datas_2026-08-27.xlsx        -> Relacoes de Precos e Datas

Estrutura de secrets esperada (.streamlit/secrets.toml, NUNCA versionar):

    dashboard_password = "uma-senha-simples"
    drive_folder_id = "ID_DA_PASTA_NO_DRIVE"

    [gcp_service_account]
    type = "service_account"
    project_id = "..."
    private_key_id = "..."
    private_key = "..."
    client_email = "..."
    client_id = "..."
    token_uri = "https://oauth2.googleapis.com/token"
"""

import io
import re
import textwrap
from datetime import datetime, timedelta

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

st.set_page_config(
    page_title="HopeCar - Indicadores do Parceiro",
    page_icon="assets/logo.png",
    layout="wide",
)

# ---------------------------------------------------------------------
# Paleta de cores da marca (laranja metálico sobre fundo escuro)
# ---------------------------------------------------------------------
COR_LARANJA = "#E8720C"
COR_LARANJA_CLARO = "#F4A261"
COR_PRATA = "#C9CDD3"
COR_FUNDO = "#0E0E0E"
COR_FUNDO_SECUNDARIO = "#1C1C1C"
COR_TEXTO = "#F2F2F2"

PALETA_SEQUENCIAL = [COR_LARANJA, COR_LARANJA_CLARO, COR_PRATA, "#8A8F98", "#5C6069"]

# Paleta viva, só para os gráficos (o "chrome" do site fica na paleta da marca).
PALETA_VIVIDA = [
    "#FF6B6B", "#4ECDC4", "#FFD93D", "#6C5CE7",
    "#00B894", "#FD79A8", "#0984E3", "#E8720C",
]

TEMPLATE_PLOTLY = {
    "layout": {
        "paper_bgcolor": COR_FUNDO_SECUNDARIO,
        "plot_bgcolor": COR_FUNDO_SECUNDARIO,
        "font": {"color": COR_TEXTO},
        "colorway": PALETA_SEQUENCIAL,
        "xaxis": {"gridcolor": "#2A2E36", "zerolinecolor": "#2A2E36"},
        "yaxis": {"gridcolor": "#2A2E36", "zerolinecolor": "#2A2E36"},
        "legend": {"font": {"color": COR_TEXTO}},
    }
}

# ---------------------------------------------------------------------
# CSS customizado — Streamlit não permite trocar componentes, então o
# polimento visual entra via injeção de CSS nos data-testid estáveis.
# ---------------------------------------------------------------------
def injetar_estilo():
    st.markdown(
        textwrap.dedent(
            """\
        <link rel="preconnect" href="https://fonts.googleapis.com">
        <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
        <link
            href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Rajdhani:wght@600;700&display=swap"
            rel="stylesheet"
        >
        <style>
        :root {
            --hc-orange: #E8720C;
            --hc-orange-light: #F4A261;
            --hc-silver: #C9CDD3;
            --hc-surface: #1C1C1C;
            --hc-border: #2A2E36;
            --hc-text-muted: #9AA0A8;
            --hc-radius: 12px;
        }
        .stApp {
            font-family: 'Inter', -apple-system, 'Segoe UI', sans-serif;
        }
        /* -- Cabecalho de marca -- */
        .hc-header {
            display: flex;
            align-items: baseline;
            gap: 14px;
            padding-bottom: 14px;
            margin-bottom: 8px;
            border-bottom: 1px solid var(--hc-border);
        }
        .hc-header__mark {
            font-family: 'Rajdhani', 'Inter', sans-serif;
            font-weight: 700;
            font-size: 1.9rem;
            letter-spacing: -0.01em;
            line-height: 1;
            white-space: nowrap;
        }
        .hc-header__mark .hc-hope { color: var(--hc-silver); }
        .hc-header__mark .hc-car { color: var(--hc-orange); }
        .hc-header__subtitle {
            font-size: 0.9rem;
            color: var(--hc-text-muted);
            font-weight: 500;
            margin: 0;
        }
        /* -- Card de login -- */
        div[class*="st-key-login_card"] {
            max-width: 380px;
            margin: 6vh auto 0;
            padding: 32px 28px;
            background: var(--hc-surface);
            border: 1px solid var(--hc-border);
            border-radius: var(--hc-radius);
        }
        div[class*="st-key-login_card"] .hc-header {
            justify-content: center;
            border-bottom: none;
            margin-bottom: 4px;
        }
        .hc-login-sub {
            color: var(--hc-text-muted);
            font-size: 0.85rem;
            text-align: center;
            margin: 0 0 22px;
        }
        /* -- KPIs (st.metric) -- */
        div[data-testid="stMetric"] {
            background: var(--hc-surface);
            border: 1px solid var(--hc-border);
            border-radius: var(--hc-radius);
            padding: 16px 18px;
        }
        div[data-testid="stMetricLabel"] {
            text-transform: uppercase;
            letter-spacing: 0.04em;
            font-size: 0.7rem;
            color: var(--hc-text-muted);
        }
        div[data-testid="stMetricValue"] {
            font-size: 1.6rem;
            font-weight: 700;
        }
        /* -- Abas -- */
        div[data-testid="stTabs"] button[role="tab"] {
            font-weight: 600;
            color: var(--hc-text-muted);
        }
        div[data-testid="stTabs"] button[role="tab"][aria-selected="true"] {
            color: #F2F2F2;
        }
        div[data-testid="stTabs"] div[data-baseweb="tab-highlight"] {
            background-color: var(--hc-orange);
        }
        /* -- Botoes e campos -- */
        .stButton > button {
            border-radius: 8px;
            font-weight: 600;
            transition: filter 150ms ease-out;
        }
        .stButton > button:hover { filter: brightness(1.1); }
        .stButton > button:focus-visible {
            outline: 2px solid var(--hc-orange-light);
            outline-offset: 2px;
        }
        .stTextInput input:focus {
            border-color: var(--hc-orange) !important;
            box-shadow: 0 0 0 1px var(--hc-orange) !important;
        }
        /* -- Expanders -- */
        div[data-testid="stExpander"] {
            border: 1px solid var(--hc-border);
            border-radius: var(--hc-radius);
        }
        @media (prefers-reduced-motion: reduce) {
            .stButton > button { transition: none; }
        }
        </style>
        """
        ),
        unsafe_allow_html=True,
    )


def cabecalho_marca(subtitulo: str | None = None):
    subtitulo_html = f'<p class="hc-header__subtitle">{subtitulo}</p>' if subtitulo else ""
    html = textwrap.dedent(
        f"""\
        <div class="hc-header">
            <div class="hc-header__mark"><span class="hc-hope">HOPE</span><span class="hc-car">CAR</span></div>
            {subtitulo_html}
        </div>
        """
    )
    st.markdown(html, unsafe_allow_html=True)

# ---------------------------------------------------------------------
# Relatorios esperados na pasta do Drive, por prefixo numerico
# ---------------------------------------------------------------------
REPORTS = {
    "solicitacoes": {"prefixo": "sol", "label": "Solicitações"},
    "aceite_recusa": {"prefixo": "as", "label": "Análise de Solicitações (Aceite/Recusa)"},
    "performance_motoristas": {"prefixo": "07", "label": "Performance de Motoristas"},
    "precos_datas": {"prefixo": "24", "label": "Relações de Preços e Datas"},
    "cancelamentos_prestadores": {"prefixo": "02", "label": "Cancelamentos Prestadores"},
    "cancelamentos_clientes": {"prefixo": "43", "label": "Cancelamentos Clientes"},
    "mal_sucedidas": {"prefixo": "47", "label": "Solicitações mal sucedidas"},
    "valor_maior_estimado": {"prefixo": "03", "label": "Valor maior que estimado"},
    "prestadores_nao_atuantes": {"prefixo": "04", "label": "Prestadores não atuantes"},
    "cadastros_clientes": {"prefixo": "15", "label": "Cadastros de Clientes"},
    "cadastro_qualitativo": {"prefixo": "16", "label": "Cadastro de Clientes Qualitativo"},
}


# ---------------------------------------------------------------------
# Formatacao numerica em padrao pt-BR
# ---------------------------------------------------------------------
def fmt_num(valor, casas: int = 0) -> str:
    if valor is None or pd.isna(valor):
        return "—"
    texto = f"{valor:,.{casas}f}"
    return texto.replace(",", "§").replace(".", ",").replace("§", ".")


def fmt_moeda(valor) -> str:
    if valor is None or pd.isna(valor):
        return "—"
    return f"R$ {fmt_num(valor, 2)}"


def fmt_semana(data_fim) -> str:
    """Formata a data do export como o intervalo de 7 dias que ela fecha,
    ex: export de 30/08 -> "24/08 a 30/08"."""
    data_inicio = data_fim - timedelta(days=6)
    return f"{data_inicio.strftime('%d/%m')} a {data_fim.strftime('%d/%m')}"


def filtrar_semana_por_coluna(df: pd.DataFrame, coluna_data: str, data_fim) -> pd.DataFrame:
    """Alguns relatórios (#02, #43, #47, #03) vêm sem filtro de data — restringe
    aos 7 dias da semana selecionada usando a coluna de data indicada."""
    if coluna_data not in df.columns:
        return df
    data_inicio = data_fim - timedelta(days=6)
    datas = pd.to_datetime(df[coluna_data]).dt.date
    return df[(datas >= data_inicio) & (datas <= data_fim)]


def filtrar_semana_ano_mes_dia(df: pd.DataFrame, data_fim) -> pd.DataFrame:
    """Para relatórios agregados por Ano/Mês/Dia (#15, #16) — reconstrói a
    data e restringe aos 7 dias da semana selecionada."""
    if not {"Ano", "Mês", "Dia"}.issubset(df.columns):
        return df
    data_inicio = data_fim - timedelta(days=6)
    datas = pd.to_datetime(dict(year=df["Ano"], month=df["Mês"], day=df["Dia"])).dt.date
    return df[(datas >= data_inicio) & (datas <= data_fim)]


@st.cache_data(ttl=2_592_000, show_spinner=False)  # 30 dias — coordenada de cidade não muda
def geocodificar_cidade(nome_local: str):
    """Consulta a API gratuita do Nominatim (OpenStreetMap) pra achar
    latitude/longitude de uma cidade. Retorna None se não encontrar."""
    if not nome_local or nome_local.strip() in {"", "-", "Não informado"}:
        return None
    try:
        resposta = requests.get(
            "https://nominatim.openstreetmap.org/search",
            params={"q": f"{nome_local}, Brasil", "format": "json", "limit": 1, "countrycodes": "br"},
            headers={"User-Agent": "hopecare-dashboard/1.0"},
            timeout=5,
        )
        resposta.raise_for_status()
        resultados = resposta.json()
        if not resultados:
            return None
        return float(resultados[0]["lat"]), float(resultados[0]["lon"])
    except (requests.RequestException, ValueError, KeyError, IndexError):
        return None


# ---------------------------------------------------------------------
# Autenticacao simples por senha (suficiente para um link semi-privado)
# ---------------------------------------------------------------------
def checar_senha() -> bool:
    if "autenticado" not in st.session_state:
        st.session_state.autenticado = False

    if st.session_state.autenticado:
        return True

    with st.container(key="login_card"):
        col_esq, col_logo, col_dir = st.columns([1, 1.4, 1])
        with col_logo:
            st.image("assets/logo.png", use_container_width=True)
        st.markdown('<p class="hc-login-sub">Painel do Parceiro</p>', unsafe_allow_html=True)
        senha = st.text_input("Senha de acesso", type="password", label_visibility="collapsed", placeholder="Senha de acesso")
        if st.button("Entrar", use_container_width=True):
            if senha == st.secrets.get("dashboard_password", ""):
                st.session_state.autenticado = True
                st.rerun()
            else:
                st.error("Senha incorreta.")
    return False


# ---------------------------------------------------------------------
# Google Drive: encontrar e baixar os relatorios mais recentes da pasta
# ---------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def get_drive_service():
    creds = service_account.Credentials.from_service_account_info(
        st.secrets["gcp_service_account"],
        scopes=["https://www.googleapis.com/auth/drive.readonly"],
    )
    return build("drive", "v3", credentials=creds)


def _baixar_excel(service, file_id: str) -> pd.DataFrame:
    request = service.files().get_media(fileId=file_id)
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    concluido = False
    while not concluido:
        _, concluido = downloader.next_chunk()
    buffer.seek(0)
    return pd.read_excel(buffer)


@st.cache_data(ttl=1800, show_spinner="Buscando relatórios disponíveis...")
def listar_arquivos(folder_id: str) -> list:
    service = get_drive_service()
    resultados = (
        service.files()
        .list(
            q=(
                f"'{folder_id}' in parents and "
                "trashed = false and "
                "(name contains '.xlsx' or "
                "mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')"
            ),
            orderBy="modifiedTime desc",
            pageSize=200,
            fields="files(id, name, modifiedTime)",
        )
        .execute()
    )
    arquivos = resultados.get("files", [])
    if not arquivos:
        raise FileNotFoundError(
            "Nenhum arquivo .xlsx encontrado na pasta do Drive configurada."
        )
    return arquivos


def _extrair_data_do_nome(nome: str):
    m = re.search(r"(\d{4}-\d{2}-\d{2})", nome)
    if not m:
        return None
    try:
        return datetime.strptime(m.group(1), "%Y-%m-%d").date()
    except ValueError:
        return None


def semanas_disponiveis(arquivos: list) -> list:
    """Datas (extraídas do nome do arquivo) em que pelo menos um dos
    relatórios esperados foi exportado — vira a lista do seletor de semana."""
    datas = set()
    for arquivo in arquivos:
        for info in REPORTS.values():
            padrao = re.compile(rf"^{info['prefixo']}[_\-]", re.IGNORECASE)
            if padrao.match(arquivo["name"]):
                data = _extrair_data_do_nome(arquivo["name"])
                if data:
                    datas.add(data)
                break
    return sorted(datas, reverse=True)


@st.cache_data(ttl=1800, show_spinner="Carregando relatórios da semana selecionada...")
def carregar_relatorios_da_semana(folder_id: str, data_iso: str) -> dict:
    arquivos = listar_arquivos(folder_id)
    service = get_drive_service()
    data_escolhida = datetime.strptime(data_iso, "%Y-%m-%d").date()

    relatorios = {}
    for chave, info in REPORTS.items():
        padrao = re.compile(rf"^{info['prefixo']}[_\-]", re.IGNORECASE)
        encontrado = next(
            (
                a for a in arquivos
                if padrao.match(a["name"]) and _extrair_data_do_nome(a["name"]) == data_escolhida
            ),
            None,
        )

        if encontrado is None:
            relatorios[chave] = None
            continue

        df = _baixar_excel(service, encontrado["id"])
        modificado_em = datetime.fromisoformat(
            encontrado["modifiedTime"].replace("Z", "+00:00")
        )
        relatorios[chave] = {
            "df": df,
            "nome_arquivo": encontrado["name"],
            "modificado_em": modificado_em,
        }

    return relatorios


# ---------------------------------------------------------------------
# Aba 1 - Visão Geral (Relatório #09 - Solicitações)
# ---------------------------------------------------------------------
def aba_visao_geral(relatorio: dict | None):
    if relatorio is None:
        st.warning(
            f"Relatório '{REPORTS['solicitacoes']['label']}' (prefixo "
            f"`{REPORTS['solicitacoes']['prefixo']}_`) não encontrado na pasta do Drive."
        )
        return

    df = relatorio["df"]

    # --- KPIs principais -------------------------------------------------
    col1, col2, col3, col4 = st.columns(4)
    total_solicitacoes = len(df)
    finalizadas = (
        df["Status"].eq("Viagem Finalizada").sum() if "Status" in df.columns else None
    )
    faturamento = (
        df.loc[df["Status"].eq("Viagem Finalizada"), "Valor"].sum()
        if "Valor" in df.columns and "Status" in df.columns
        else None
    )
    km_total = df["Distância Total"].sum() if "Distância Total" in df.columns else None

    col1.metric("Total de solicitações", fmt_num(total_solicitacoes))
    if finalizadas is not None:
        pct = (finalizadas / total_solicitacoes * 100) if total_solicitacoes else 0
        col2.metric("Finalizadas", fmt_num(finalizadas), f"{pct:.1f}%")
    if faturamento is not None:
        col3.metric("Faturamento", fmt_moeda(faturamento))
    if km_total is not None:
        col4.metric("Km rodados", fmt_num(km_total))

    st.divider()

    # --- Gráficos ----------------------------------------------------------
    c1, c2 = st.columns(2)

    if "Filial" in df.columns:
        with c1:
            st.subheader("Solicitações por Filial")
            contagem_filial = df["Filial"].value_counts().reset_index()
            contagem_filial.columns = ["Filial", "Solicitações"]
            fig = px.bar(
                contagem_filial,
                x="Filial",
                y="Solicitações",
                color_discrete_sequence=[COR_LARANJA],
            )
            fig.update_traces(hovertemplate="<b>%{x}</b><br>%{y} solicitações<extra></extra>")
            fig.update_layout(template=TEMPLATE_PLOTLY)
            st.plotly_chart(fig, use_container_width=True)

    if "Status" in df.columns:
        with c2:
            st.subheader("Status das solicitações")
            fig = px.pie(
                df,
                names="Status",
                hole=0.4,
                color_discrete_sequence=PALETA_SEQUENCIAL,
            )
            fig.update_traces(hovertemplate="<b>%{label}</b><br>%{value} (%{percent})<extra></extra>")
            fig.update_layout(template=TEMPLATE_PLOTLY)
            st.plotly_chart(fig, use_container_width=True)

    if "Data/Hora Ínicio" in df.columns:
        st.subheader("Solicitações ao longo do tempo")
        datas_validas = pd.to_datetime(df["Data/Hora Ínicio"]).dropna()
        serie = datas_validas.dt.date.value_counts().sort_index().reset_index()
        serie.columns = ["Data", "Solicitações"]

        # O último dia do período pode estar pela metade (relatório exportado
        # antes da meia-noite) — excluir pra não parecer uma queda de demanda.
        dia_incompleto = None
        if not datas_validas.empty:
            ultimo_registro = datas_validas.max()
            if ultimo_registro.hour < 23:
                dia_incompleto = ultimo_registro.date()
                serie = serie[serie["Data"] != dia_incompleto]

        fig = px.area(
            serie,
            x="Data",
            y="Solicitações",
            markers=True,
            color_discrete_sequence=[COR_LARANJA],
        )
        fig.update_traces(
            hovertemplate="<b>%{x|%d/%m}</b><br>%{y} solicitações<extra></extra>",
            line={"width": 3},
            fillcolor="rgba(232, 114, 12, 0.25)",
        )
        fig.update_layout(template=TEMPLATE_PLOTLY, yaxis_rangemode="tozero")
        st.plotly_chart(fig, use_container_width=True)
        if dia_incompleto:
            st.caption(f"O dia {dia_incompleto.strftime('%d/%m')} não entrou por estar incompleto no momento do export.")

    st.divider()
    with st.expander("Ver dados detalhados"):
        st.dataframe(df, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------
# Aba 2 - Prestadores (Relatórios #36 - Aceite/Recusa e #07 - Performance)
# ---------------------------------------------------------------------
def aba_prestadores(aceite_recusa: dict | None, performance: dict | None, nao_atuantes: dict | None):
    st.subheader("Aceite e Recusa dos Prestadores")
    if aceite_recusa is None:
        st.warning(
            f"Relatório '{REPORTS['aceite_recusa']['label']}' (prefixo "
            f"`{REPORTS['aceite_recusa']['prefixo']}_`) não encontrado na pasta do Drive."
        )
    else:
        df = aceite_recusa["df"]

        if "Resposta" not in df.columns:
            st.info("Coluna 'Resposta' não encontrada neste relatório.")
        else:
            contagem = df["Resposta"].value_counts()
            total_aceitou = int(contagem.get("Aceitou", 0))
            total_rejeitou = int(contagem.get("Rejeitou", 0))
            total_nao_fez_nada = int(contagem.get("Não fez nada", 0))
            total = total_aceitou + total_rejeitou + total_nao_fez_nada
            pct_aceite = (total_aceitou / total * 100) if total else 0

            col1, col2, col3, col4 = st.columns(4)
            col1.metric("% de Aceite Geral", f"{pct_aceite:.1f}%")
            col2.metric("Aceitou", fmt_num(total_aceitou))
            col3.metric("Rejeitou", fmt_num(total_rejeitou))
            col4.metric("Não fez nada", fmt_num(total_nao_fez_nada))

            g1, g2 = st.columns(2)
            with g1:
                fig = px.pie(
                    names=["Aceitou", "Rejeitou", "Não fez nada"],
                    values=[total_aceitou, total_rejeitou, total_nao_fez_nada],
                    hole=0.4,
                    color_discrete_sequence=[COR_LARANJA, COR_PRATA, "#5C6069"],
                )
                fig.update_traces(hovertemplate="<b>%{label}</b><br>%{value} (%{percent})<extra></extra>")
                fig.update_layout(template=TEMPLATE_PLOTLY)
                st.plotly_chart(fig, use_container_width=True)
            with g2:
                fig = go.Figure(
                    go.Indicator(
                        mode="gauge+number",
                        value=pct_aceite,
                        number={"suffix": "%"},
                        gauge={
                            "axis": {"range": [0, 100]},
                            "bar": {"color": COR_LARANJA},
                            "bgcolor": COR_FUNDO_SECUNDARIO,
                            "steps": [
                                {"range": [0, 50], "color": "#3A2A1A"},
                                {"range": [50, 80], "color": "#4A3520"},
                            ],
                        },
                    )
                )
                fig.update_layout(template=TEMPLATE_PLOTLY, height=280)
                st.plotly_chart(fig, use_container_width=True)

            if "Nome Prestador" in df.columns:
                st.markdown("**Por prestador**")
                por_prestador = (
                    df.groupby(["Nome Prestador", "Resposta"]).size().unstack(fill_value=0)
                )
                for coluna in ["Aceitou", "Rejeitou", "Não fez nada"]:
                    if coluna not in por_prestador.columns:
                        por_prestador[coluna] = 0
                por_prestador["Total"] = por_prestador[["Aceitou", "Rejeitou", "Não fez nada"]].sum(axis=1)
                por_prestador["% Aceite"] = (
                    por_prestador["Aceitou"] / por_prestador["Total"] * 100
                ).round(1)
                st.dataframe(
                    por_prestador.sort_values("Total", ascending=False).reset_index(),
                    use_container_width=True,
                    hide_index=True,
                )

        with st.expander("Ver dados por solicitação"):
            st.dataframe(df, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("Performance de Motoristas")
    if performance is None:
        st.warning(
            f"Relatório '{REPORTS['performance_motoristas']['label']}' (prefixo "
            f"`{REPORTS['performance_motoristas']['prefixo']}_`) não encontrado na pasta do Drive."
        )
        return

    df = performance["df"].copy()

    if "Qtde. Aceitas" in df.columns and "Qtde. Recebidas" in df.columns:
        df["% de Aceite"] = df.apply(
            lambda linha: (
                linha["Qtde. Aceitas"] / linha["Qtde. Recebidas"] * 100
                if linha["Qtde. Recebidas"]
                else 0
            ),
            axis=1,
        )

    metricas_candidatas = ["Valor Faturado", "Nota Média Período", "Qtde. Finalizadas", "% de Aceite"]
    metricas_disponiveis = [m for m in metricas_candidatas if m in df.columns]

    if not metricas_disponiveis or "Nome Prestador" not in df.columns:
        st.info("Colunas necessárias para o ranking não foram encontradas neste relatório.")
        with st.expander("Ver todos os motoristas"):
            st.dataframe(df, use_container_width=True, hide_index=True)
        return

    indice_padrao = (
        metricas_disponiveis.index("Valor Faturado") if "Valor Faturado" in metricas_disponiveis else 0
    )
    criterio = st.selectbox("Ordenar ranking por", metricas_disponiveis, index=indice_padrao)

    ordenado = df.dropna(subset=[criterio]).sort_values(criterio, ascending=False)
    top5 = ordenado.head(5)[["Nome Prestador", criterio]]
    bottom5 = ordenado.tail(5)[["Nome Prestador", criterio]]

    fig = px.bar(
        top5.sort_values(criterio),
        x=criterio,
        y="Nome Prestador",
        orientation="h",
        color=criterio,
        color_continuous_scale=["#5C6069", COR_LARANJA],
    )
    fig.update_traces(hovertemplate=f"<b>%{{y}}</b><br>{criterio}: %{{x}}<extra></extra>")
    fig.update_layout(template=TEMPLATE_PLOTLY, showlegend=False, yaxis_title="")
    st.plotly_chart(fig, use_container_width=True)

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Top 5**")
        st.dataframe(top5, use_container_width=True, hide_index=True)
    with c2:
        st.markdown("**Bottom 5**")
        st.dataframe(bottom5, use_container_width=True, hide_index=True)

    with st.expander("Ver todos os motoristas"):
        st.dataframe(df, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("Prestadores não atuantes")
    if nao_atuantes is None:
        st.warning(
            f"Relatório '{REPORTS['prestadores_nao_atuantes']['label']}' (prefixo "
            f"`{REPORTS['prestadores_nao_atuantes']['prefixo']}_`) não encontrado na pasta do Drive."
        )
        return

    df_inativos = nao_atuantes["df"].drop(columns=["CPF"], errors="ignore")
    st.metric("Prestadores inativos há +30 dias", fmt_num(len(df_inativos)))

    colunas_exibir = [
        c for c in ["Nome", "Celular", "Filial", "Cidade", "Cadastro", "DataUltimaSolicitacao"]
        if c in df_inativos.columns
    ]
    if "DataUltimaSolicitacao" in df_inativos.columns:
        df_inativos = df_inativos.sort_values("DataUltimaSolicitacao")
    st.dataframe(
        df_inativos[colunas_exibir] if colunas_exibir else df_inativos,
        use_container_width=True,
        hide_index=True,
    )


# ---------------------------------------------------------------------
# Aba 3 - Eficiência (Relatório #24 - Preços e Datas)
# ---------------------------------------------------------------------
def aba_eficiencia(relatorio: dict | None):
    if relatorio is None:
        st.warning(
            f"Relatório '{REPORTS['precos_datas']['label']}' (prefixo "
            f"`{REPORTS['precos_datas']['prefixo']}_`) não encontrado na pasta do Drive."
        )
        return

    df = relatorio["df"]

    st.subheader("Tempo entre Criação e Início da Solicitação")

    if "Tempo de Espera" not in df.columns:
        st.info("Coluna 'Tempo de Espera' não encontrada neste relatório.")
    else:
        media_espera = df["Tempo de Espera"].mean()
        st.metric("Tempo médio de espera", f"{fmt_num(media_espera, 1)} min")

        # Nota: o export original grafa esta coluna como "Ínicio" (com o
        # acento deslocado), não "Início" como nos demais relatórios.
        if "Data/Hora Ínicio" in df.columns:
            serie = df.dropna(subset=["Data/Hora Ínicio", "Tempo de Espera"]).copy()
            serie["Data"] = pd.to_datetime(serie["Data/Hora Ínicio"]).dt.date
            evolucao = serie.groupby("Data")["Tempo de Espera"].mean().reset_index()

            fig = px.line(
                evolucao,
                x="Data",
                y="Tempo de Espera",
                markers=True,
                color_discrete_sequence=[COR_LARANJA],
            )
            fig.update_traces(hovertemplate="<b>%{x|%d/%m}</b><br>%{y:.1f} min de espera<extra></extra>")
            fig.update_layout(
                template=TEMPLATE_PLOTLY,
                yaxis_title="Tempo médio de espera (min)",
            )
            st.plotly_chart(fig, use_container_width=True)

        st.subheader("Distribuição do tempo de espera")
        fig = px.histogram(
            df.dropna(subset=["Tempo de Espera"]),
            x="Tempo de Espera",
            color_discrete_sequence=[COR_LARANJA_CLARO],
        )
        fig.update_traces(hovertemplate="<b>%{x} min</b><br>%{y} corridas<extra></extra>")
        fig.update_layout(
            template=TEMPLATE_PLOTLY,
            xaxis_title="Tempo de espera (min)",
            yaxis_title="Quantidade de corridas",
            bargap=0.1,
        )
        st.plotly_chart(fig, use_container_width=True)

    st.divider()
    with st.expander("Ver dados detalhados"):
        st.dataframe(df, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------
# Aba 4 - Operação (Relatórios #02, #43, #47, #03)
# ---------------------------------------------------------------------
def aba_operacao(
    solicitacoes: dict | None,
    cancel_prestadores: dict | None,
    cancel_clientes: dict | None,
    mal_sucedidas: dict | None,
    valor_maior_estimado: dict | None,
    data_semana,
):
    if solicitacoes is not None:
        df_sol = solicitacoes["df"]
        total_sol = len(df_sol)
        finalizadas = df_sol["Status"].eq("Viagem Finalizada").sum() if "Status" in df_sol.columns else None

        if finalizadas is not None:
            pct_sucesso = (finalizadas / total_sol * 100) if total_sol else 0
            kpi_col, chart_col = st.columns([1, 1])
            with kpi_col:
                st.metric("Total de solicitações no período", fmt_num(total_sol))
                st.metric("Finalizadas com sucesso", fmt_num(finalizadas), f"{pct_sucesso:.1f}%")
                st.metric("Com algum problema", fmt_num(total_sol - finalizadas), f"-{100 - pct_sucesso:.1f}%")
            with chart_col:
                fig = px.pie(
                    names=["Finalizadas com sucesso", "Com algum problema"],
                    values=[finalizadas, total_sol - finalizadas],
                    hole=0.5,
                    color_discrete_sequence=["#2ECC71", COR_PRATA],
                )
                fig.update_traces(hovertemplate="<b>%{label}</b><br>%{value} (%{percent})<extra></extra>")
                fig.update_layout(template=TEMPLATE_PLOTLY, height=280, margin={"t": 10, "b": 10})
                st.plotly_chart(fig, use_container_width=True)
        else:
            st.metric("Total de solicitações no período", fmt_num(total_sol))

        if (
            finalizadas is not None
            and "Valor" in df_sol.columns
            and "Data/Hora Ínicio" in df_sol.columns
        ):
            df_finalizadas = df_sol[df_sol["Status"] == "Viagem Finalizada"].dropna(
                subset=["Data/Hora Ínicio"]
            ).copy()
            if not df_finalizadas.empty:
                datas_finalizadas = pd.to_datetime(df_finalizadas["Data/Hora Ínicio"])
                df_finalizadas["Data"] = datas_finalizadas.dt.date
                # Mesma regra do gráfico de tendência: não mostrar o último dia
                # se ele ainda estava pela metade no momento do export.
                ultimo_registro = datas_finalizadas.max()
                if ultimo_registro.hour < 23:
                    df_finalizadas = df_finalizadas[df_finalizadas["Data"] != ultimo_registro.date()]

                if not df_finalizadas.empty:
                    st.markdown("**Faturamento das corridas finalizadas**")
                    por_dia_fat = df_finalizadas.groupby("Data")["Valor"].sum().reset_index()
                    fig = px.bar(por_dia_fat, x="Data", y="Valor", color_discrete_sequence=["#2ECC71"])
                    fig.update_traces(hovertemplate="<b>%{x|%d/%m}</b><br>R$ %{y:.2f}<extra></extra>")
                    fig.update_layout(template=TEMPLATE_PLOTLY, yaxis_title="Faturamento (R$)")
                    st.plotly_chart(fig, use_container_width=True)

        st.divider()
        st.subheader("Corridas bem sucedidas")
        if finalizadas is not None:
            df_sucesso = df_sol[df_sol["Status"] == "Viagem Finalizada"]
            col1, col2 = st.columns(2)
            col1.metric("Corridas bem sucedidas (semana)", fmt_num(finalizadas))
            if "Valor" in df_sol.columns:
                col2.metric("Valor faturado", fmt_moeda(df_sucesso["Valor"].sum()))
            with st.expander("Ver corridas bem sucedidas"):
                st.dataframe(df_sucesso, use_container_width=True, hide_index=True)

        st.divider()

    st.subheader("Cancelamentos")
    if cancel_prestadores is None and cancel_clientes is None:
        st.warning("Nenhum relatório de cancelamentos (`02_` ou `43_`) encontrado na pasta do Drive.")
    else:
        partes = []
        if cancel_prestadores is not None:
            df_p = filtrar_semana_por_coluna(cancel_prestadores["df"], "Data/Hora Criação", data_semana)
            if "Motivo do Cancelamento" in df_p.columns:
                contagem = df_p["Motivo do Cancelamento"].fillna("Não informado").value_counts().reset_index()
                contagem.columns = ["Motivo", "Quantidade"]
                contagem["Quem cancelou"] = "Prestador"
                partes.append(contagem)
        if cancel_clientes is not None:
            df_c = filtrar_semana_por_coluna(cancel_clientes["df"], "Data/Hora Criação", data_semana)
            if "Motivo do Cancelamento" in df_c.columns:
                contagem = df_c["Motivo do Cancelamento"].fillna("Não informado").value_counts().reset_index()
                contagem.columns = ["Motivo", "Quantidade"]
                contagem["Quem cancelou"] = "Cliente"
                partes.append(contagem)

        col1, col2 = st.columns(2)
        if cancel_prestadores is not None:
            col1.metric("Cancelados pelo prestador (semana)", fmt_num(len(df_p)))
        if cancel_clientes is not None:
            col2.metric("Cancelados pelo cliente (semana)", fmt_num(len(df_c)))

        if partes:
            dados_motivo = pd.concat(partes, ignore_index=True)
            fig = px.bar(
                dados_motivo,
                x="Quantidade",
                y="Motivo",
                color="Quem cancelou",
                orientation="h",
                barmode="group",
                color_discrete_sequence=[COR_LARANJA, COR_PRATA],
            )
            fig.update_traces(hovertemplate="<b>%{y}</b><br>%{x} cancelamentos<extra>%{fullData.name}</extra>")
            fig.update_layout(template=TEMPLATE_PLOTLY, yaxis_title="")
            st.plotly_chart(fig, use_container_width=True)

        if cancel_prestadores is not None:
            with st.expander("Ver cancelamentos por prestador"):
                st.dataframe(df_p, use_container_width=True, hide_index=True)
        if cancel_clientes is not None:
            with st.expander("Ver cancelamentos por cliente"):
                st.dataframe(df_c, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("Solicitações mal sucedidas")
    if mal_sucedidas is None:
        st.warning(
            f"Relatório '{REPORTS['mal_sucedidas']['label']}' (prefixo "
            f"`{REPORTS['mal_sucedidas']['prefixo']}_`) não encontrado na pasta do Drive."
        )
    else:
        df_ms = filtrar_semana_por_coluna(mal_sucedidas["df"], "Data/Hora Criação", data_semana)
        col1, col2 = st.columns(2)
        col1.metric("Solicitações mal sucedidas (semana)", fmt_num(len(df_ms)))
        if "Valor" in df_ms.columns:
            col2.metric("Valor potencial perdido", fmt_moeda(df_ms["Valor"].sum()))
        with st.expander("Ver solicitações mal sucedidas"):
            st.dataframe(df_ms, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("Corridas com valor acima do estimado")
    if valor_maior_estimado is None:
        st.warning(
            f"Relatório '{REPORTS['valor_maior_estimado']['label']}' (prefixo "
            f"`{REPORTS['valor_maior_estimado']['prefixo']}_`) não encontrado na pasta do Drive."
        )
        return

    df_vm = filtrar_semana_por_coluna(valor_maior_estimado["df"], "Data/Hora Criação", data_semana)
    if {"Valor", "Valor Estimado"}.issubset(df_vm.columns):
        df_vm = df_vm.copy()
        df_vm["Diferença"] = df_vm["Valor"] - df_vm["Valor Estimado"]
        col1, col2 = st.columns(2)
        col1.metric("Corridas acima do estimado (semana)", fmt_num(len(df_vm)))
        col2.metric("Diferença média", fmt_moeda(df_vm["Diferença"].mean()))

        fig = px.histogram(
            df_vm,
            x="Diferença",
            color_discrete_sequence=[COR_LARANJA],
        )
        fig.update_traces(hovertemplate="<b>R$ %{x:.2f}</b><br>%{y} corridas<extra></extra>")
        fig.update_layout(
            template=TEMPLATE_PLOTLY,
            xaxis_title="Diferença (R$)",
            yaxis_title="Quantidade de corridas",
            bargap=0.1,
        )
        st.plotly_chart(fig, use_container_width=True)

    with st.expander("Ver corridas acima do estimado"):
        st.dataframe(df_vm, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------
# Aba 5 - Clientes (Relatórios #15 e #16)
# ---------------------------------------------------------------------
def aba_clientes(cadastros: dict | None, qualitativo: dict | None, data_semana):
    st.subheader("Cadastros de Clientes")
    if cadastros is None:
        st.warning(
            f"Relatório '{REPORTS['cadastros_clientes']['label']}' (prefixo "
            f"`{REPORTS['cadastros_clientes']['prefixo']}_`) não encontrado na pasta do Drive."
        )
    else:
        df = filtrar_semana_ano_mes_dia(cadastros["df"], data_semana)

        if "Total de Clientes" in df.columns:
            st.metric("Novos cadastros na semana", fmt_num(df["Total de Clientes"].sum()))

            c1, c2 = st.columns(2)
            with c1:
                st.markdown("**Por dia**")
                df_data = df.copy()
                df_data["Data"] = pd.to_datetime(dict(year=df_data["Ano"], month=df_data["Mês"], day=df_data["Dia"]))
                por_dia = df_data.groupby("Data")["Total de Clientes"].sum().reset_index()
                fig = px.bar(por_dia, x="Data", y="Total de Clientes", color_discrete_sequence=[COR_LARANJA])
                fig.update_traces(hovertemplate="<b>%{x|%d/%m}</b><br>%{y} cadastros<extra></extra>")
                fig.update_layout(template=TEMPLATE_PLOTLY)
                st.plotly_chart(fig, use_container_width=True)
            with c2:
                if "Localização" in df.columns:
                    st.markdown("**Por localização**")
                    df_local = df.copy()
                    df_local["Localização"] = df_local["Localização"].replace("-", "Não informado")
                    por_local = (
                        df_local.groupby("Localização")["Total de Clientes"]
                        .sum()
                        .reset_index()
                        .sort_values("Total de Clientes")
                    )
                    fig = px.bar(
                        por_local,
                        x="Total de Clientes",
                        y="Localização",
                        orientation="h",
                        color="Total de Clientes",
                        color_continuous_scale=["#5C6069", COR_LARANJA],
                    )
                    fig.update_traces(hovertemplate="<b>%{y}</b><br>%{x} cadastros<extra></extra>")
                    fig.update_layout(template=TEMPLATE_PLOTLY, showlegend=False, yaxis_title="")
                    st.plotly_chart(fig, use_container_width=True)

            if "Localização" in df.columns:
                coordenadas = por_local["Localização"].apply(geocodificar_cidade)
                mapa = por_local.assign(
                    lat=[c[0] if c else None for c in coordenadas],
                    lon=[c[1] if c else None for c in coordenadas],
                ).dropna(subset=["lat", "lon"])

                if not mapa.empty:
                    st.markdown("**Mapa de cadastros por cidade**")
                    # Raiz quadrada no tamanho do círculo pra cidades pequenas não
                    # ficarem invisíveis ao lado de Laranjal Paulista.
                    mapa = mapa.assign(Tamanho=mapa["Total de Clientes"] ** 0.5)
                    fig = px.scatter_map(
                        mapa,
                        lat="lat",
                        lon="lon",
                        size="Tamanho",
                        color="Total de Clientes",
                        hover_name="Localização",
                        hover_data={"lat": False, "lon": False, "Tamanho": False, "Total de Clientes": True},
                        color_continuous_scale=["#5C6069", COR_LARANJA],
                        size_max=35,
                        zoom=9,
                        center={"lat": mapa["lat"].mean(), "lon": mapa["lon"].mean()},
                        map_style="open-street-map",
                    )
                    fig.update_traces(hovertemplate="<b>%{hovertext}</b><br>%{marker.color} cadastros<extra></extra>")
                    fig.update_layout(
                        template=TEMPLATE_PLOTLY,
                        margin={"l": 0, "r": 0, "t": 0, "b": 0},
                        height=420,
                    )
                    st.plotly_chart(fig, use_container_width=True)

            colunas_hora = [c for c in df.columns if c.endswith("Horas") or c.endswith("Hora")]
            if colunas_hora:
                st.markdown("**Por horário do dia**")
                por_hora = df[colunas_hora].sum().reset_index()
                por_hora.columns = ["Hora", "Cadastros"]
                fig = px.bar(por_hora, x="Hora", y="Cadastros", color_discrete_sequence=[COR_LARANJA_CLARO])
                fig.update_traces(hovertemplate="<b>%{x}</b><br>%{y} cadastros<extra></extra>")
                fig.update_layout(template=TEMPLATE_PLOTLY)
                st.plotly_chart(fig, use_container_width=True)

        with st.expander("Ver dados de cadastros"):
            st.dataframe(df, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("Ativação de novos clientes")
    if qualitativo is None:
        st.warning(
            f"Relatório '{REPORTS['cadastro_qualitativo']['label']}' (prefixo "
            f"`{REPORTS['cadastro_qualitativo']['prefixo']}_`) não encontrado na pasta do Drive."
        )
        return

    df_q = filtrar_semana_ano_mes_dia(qualitativo["df"], data_semana)

    colunas_funil = [
        "Cadastros Realizados",
        "No Mesmo Dia do Cadastro",
        "No Dia Seguinte do Cadastro",
        "Após Uma Semana do Cadastro",
        "Após Um Mês do Cadastro",
    ]
    colunas_disponiveis = [c for c in colunas_funil if c in df_q.columns]

    if colunas_disponiveis:
        totais = df_q[colunas_disponiveis].sum()
        col1, col2 = st.columns(2)
        col1.metric("Cadastros no período", fmt_num(totais.get("Cadastros Realizados", 0)))
        if "Quantos Solicitaram" in df_q.columns and totais.get("Cadastros Realizados", 0):
            pct = df_q["Quantos Solicitaram"].sum() / totais["Cadastros Realizados"] * 100
            col2.metric("% que chegaram a solicitar", f"{pct:.1f}%")

        fig = go.Figure(
            go.Funnel(
                y=colunas_disponiveis,
                x=[totais[c] for c in colunas_disponiveis],
                marker={"color": PALETA_VIVIDA[: len(colunas_disponiveis)]},
                hovertemplate="<b>%{y}</b><br>%{x} clientes<extra></extra>",
            )
        )
        fig.update_layout(template=TEMPLATE_PLOTLY)
        st.plotly_chart(fig, use_container_width=True)

    with st.expander("Ver dados de ativação"):
        st.dataframe(df_q, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------
def main():
    injetar_estilo()

    if not checar_senha():
        return

    try:
        arquivos = listar_arquivos(st.secrets["drive_folder_id"])
    except Exception as e:  # noqa: BLE001
        st.error(f"Não foi possível carregar os dados: {e}")
        st.info(
            "Confira se a conta de serviço do Google tem acesso à pasta "
            "e se o `drive_folder_id` em secrets.toml está correto."
        )
        return

    semanas = semanas_disponiveis(arquivos)
    if not semanas:
        st.error(
            "Nenhum relatório com data reconhecível (ex: `09_solicitacoes_2026-08-27.xlsx`) "
            "foi encontrado na pasta do Drive."
        )
        return

    col_header, col_semana = st.columns([3, 1])
    with col_header:
        cabecalho_marca("Indicadores para Parceiros")
    with col_semana:
        rotulos = {fmt_semana(data): data for data in semanas}
        rotulo_escolhido = st.selectbox("Semana", list(rotulos.keys()), index=0)
    data_escolhida = rotulos[rotulo_escolhido]

    relatorios = carregar_relatorios_da_semana(
        st.secrets["drive_folder_id"], data_escolhida.isoformat()
    )

    aba_geral, aba_prest, aba_oper, aba_cli, aba_efic = st.tabs(
        ["Visão Geral", "Prestadores", "Operação", "Clientes", "Eficiência"]
    )
    with aba_geral:
        aba_visao_geral(relatorios.get("solicitacoes"))
    with aba_prest:
        aba_prestadores(
            relatorios.get("aceite_recusa"),
            relatorios.get("performance_motoristas"),
            relatorios.get("prestadores_nao_atuantes"),
        )
    with aba_oper:
        aba_operacao(
            relatorios.get("solicitacoes"),
            relatorios.get("cancelamentos_prestadores"),
            relatorios.get("cancelamentos_clientes"),
            relatorios.get("mal_sucedidas"),
            relatorios.get("valor_maior_estimado"),
            data_escolhida,
        )
    with aba_cli:
        aba_clientes(
            relatorios.get("cadastros_clientes"),
            relatorios.get("cadastro_qualitativo"),
            data_escolhida,
        )
    with aba_efic:
        aba_eficiencia(relatorios.get("precos_datas"))


if __name__ == "__main__":
    main()
