from datetime import datetime
import time
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Sistema de Estrelinhas",
    page_icon="⭐",
    layout="centered",
)

SPREADSHEET_ID = "1la46YuODFqVPNIyg5-yuJGc-sJ6jooUy-7ToBW8nCs8"
ADMIN_USER = "Prof. Sérgio"
# Em teste: 30s. Depois de validar tudo, aumente (ex.: 120 ou 300).
TTL_ATUALIZACAO_SEGUNDOS = 30

CATEGORIAS_PADRAO = [
    "Tema feito",
    "Material organizado",
    "Responsabilidade",
    "Capricho",
    "Cooperação",
]

HEADERS_MAP = {
    "alunos": ["RA", "Nome", "Turma", "Estrelas"],
    "prof": ["Nome", "PIN"],
    "hist": ["Data", "RA", "Aluno", "Turma", "Professor", "Motivo", "Quantidade"],
    "turmas": ["Turma"],
    "cat": ["Categoria"],
}

TITULO_ABA_MAP = {
    "alunos": "Alunos",
    "prof": "Professores",
    "hist": "Historico",
    "turmas": "Turmas",
    "cat": "Categorias",
}

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


@st.cache_resource
def get_gspread_client():
    creds_info = dict(st.secrets["gcp_service_account"])
    if "private_key" in creds_info:
        creds_info["private_key"] = (
            str(creds_info["private_key"])
            .replace("\\r\\n", "\n")
            .replace("\\n", "\n")
            .replace("\r\n", "\n")
            .strip()
        )
    creds = Credentials.from_service_account_info(creds_info, scopes=SCOPES)
    return gspread.authorize(creds)


@st.cache_resource
def get_spreadsheet_handle(_spreadsheet_id: str):
    client = get_gspread_client()
    return client.open_by_key(_spreadsheet_id)


@st.cache_resource
def get_worksheets_cache(_spreadsheet_id: str):
    sh = get_spreadsheet_handle(_spreadsheet_id)
    existentes = {ws.title: ws for ws in sh.worksheets()}
    resultado = {}

    for chave, titulo in TITULO_ABA_MAP.items():
        headers = HEADERS_MAP[chave]
        if titulo in existentes:
            ws = existentes[titulo]
        else:
            ws = sh.add_worksheet(title=titulo, rows=200, cols=max(len(headers), 5))
            ws.update(range_name="A1", values=[headers])
        resultado[chave] = ws

    return resultado


def ler_aba_df(ws, headers: list[str]) -> pd.DataFrame:
    rows = ws.get_all_values()
    if not rows:
        ws.update(range_name="A1", values=[headers])
        return pd.DataFrame(columns=headers)
    if len(rows) <= 1:
        return pd.DataFrame(columns=headers)

    cols = [str(c).strip() for c in rows[0]]
    data_rows = rows[1:]
    normalizadas = []
    for r in data_rows:
        if not any(str(c).strip() for c in r):
            continue
        padded = [str(c).strip() for c in r] + [""] * max(0, len(cols) - len(r))
        normalizadas.append(padded[: len(cols)])

    if not normalizadas:
        return pd.DataFrame(columns=headers)

    df = pd.DataFrame(normalizadas, columns=cols)
    for h in headers:
        if h not in df.columns:
            df[h] = ""
    return df[headers]


def escrever_aba_df(ws, headers: list[str], df: pd.DataFrame) -> None:
    if df.empty:
        linhas = [headers]
    else:
        df_out = df[headers].fillna("")
        linhas = [headers] + df_out.astype(str).values.tolist()
    ws.clear()
    ws.update(range_name="A1", values=linhas)


def normalizar_tabelas(df_alunos, df_prof, df_hist, df_turmas, df_cat):
    if not df_alunos.empty:
        df_alunos = df_alunos.copy()
        df_alunos["RA"] = df_alunos["RA"].astype(str).str.strip()
        df_alunos["Nome"] = df_alunos["Nome"].astype(str).str.strip()
        df_alunos["Turma"] = df_alunos["Turma"].astype(str).str.strip()
        df_alunos["Estrelas"] = (
            pd.to_numeric(df_alunos["Estrelas"], errors="coerce").fillna(0).astype(int)
        )

    if not df_prof.empty:
        df_prof = df_prof.copy()
        df_prof["Nome"] = df_prof["Nome"].astype(str).str.strip()
        df_prof["PIN"] = df_prof["PIN"].astype(str).str.strip()
        df_prof = df_prof[(df_prof["Nome"] != "") & (df_prof["PIN"] != "")].reset_index(drop=True)

    if not df_hist.empty:
        df_hist = df_hist.copy()
        df_hist["RA"] = df_hist["RA"].astype(str).str.strip()
        df_hist["Quantidade"] = (
            pd.to_numeric(df_hist["Quantidade"], errors="coerce").fillna(0).astype(int)
        )

    turmas_set = set()
    if not df_turmas.empty:
        turmas_set.update(df_turmas["Turma"].dropna().astype(str).str.strip().tolist())
    if not df_alunos.empty:
        turmas_set.update(df_alunos["Turma"].dropna().astype(str).str.strip().tolist())
    turmas_set.discard("")
    df_turmas_norm = pd.DataFrame([{"Turma": t} for t in sorted(turmas_set)])

    cats = (
        [c for c in df_cat["Categoria"].dropna().astype(str).str.strip().tolist() if c]
        if not df_cat.empty
        else []
    )
    if not cats:
        cats = list(CATEGORIAS_PADRAO)
        df_cat_norm = pd.DataFrame([{"Categoria": c} for c in cats])
    else:
        df_cat_norm = pd.DataFrame([{"Categoria": c} for c in cats])

    return df_alunos, df_prof, df_hist, df_turmas_norm, df_cat_norm


@st.cache_data(ttl=TTL_ATUALIZACAO_SEGUNDOS, show_spinner="Carregando dados da planilha...")
def buscar_dados_planilha(_spreadsheet_id: str):
    ws_map = get_worksheets_cache(_spreadsheet_id)

    df_alunos = ler_aba_df(ws_map["alunos"], HEADERS_MAP["alunos"])
    df_prof = ler_aba_df(ws_map["prof"], HEADERS_MAP["prof"])
    df_hist = ler_aba_df(ws_map["hist"], HEADERS_MAP["hist"])
    df_turmas = ler_aba_df(ws_map["turmas"], HEADERS_MAP["turmas"])
    df_cat = ler_aba_df(ws_map["cat"], HEADERS_MAP["cat"])

    df_alunos, df_prof, df_hist, df_turmas, df_cat = normalizar_tabelas(
        df_alunos, df_prof, df_hist, df_turmas, df_cat
    )

    if df_cat.empty:
        df_cat = pd.DataFrame([{"Categoria": c} for c in CATEGORIAS_PADRAO])
        escrever_aba_df(ws_map["cat"], HEADERS_MAP["cat"], df_cat)

    return df_alunos, df_prof, df_hist, df_turmas, df_cat


def obter_dados_atuais(forcar_atualizacao: bool = False):
    if forcar_atualizacao:
        buscar_dados_planilha.clear()
        st.session_state.pop("dados_app", None)

    agora_ts = time.time()
    cache_sessao = st.session_state.get("dados_app")

    if (
        cache_sessao is not None
        and (agora_ts - cache_sessao["ts"]) < TTL_ATUALIZACAO_SEGUNDOS
        and not forcar_atualizacao
    ):
        return cache_sessao["tabelas"]

    tabelas = buscar_dados_planilha(SPREADSHEET_ID)
    st.session_state["dados_app"] = {"ts": agora_ts, "tabelas": tabelas}
    return tabelas


def salvar_dados_em_sessao_e_cache(df_alunos, df_prof, df_hist, df_turmas, df_cat):
    tabelas = normalizar_tabelas(df_alunos, df_prof, df_hist, df_turmas, df_cat)
    buscar_dados_planilha.clear()
    st.session_state["dados_app"] = {"ts": time.time(), "tabelas": tabelas}
    return tabelas


try:
    df_alunos, df_prof, df_hist, df_turmas, df_cat = obter_dados_atuais()
except Exception as e:
    st.error(
        "Erro ao conectar com o Google Sheets. Se foi limite por minuto (429), aguarde cerca de "
        "30 a 60 segundos e recarregue a página."
    )
    st.exception(e)
    st.stop()

lista_turmas = df_turmas["Turma"].tolist() if not df_turmas.empty else []
lista_categorias = df_cat["Categoria"].tolist() if not df_cat.empty else list(CATEGORIAS_PADRAO)

col_titulo, col_sync = st.columns([4, 1])
with col_titulo:
    st.title("⭐ Quadro de Estrelinhas")
    st.caption(f"Intervalo de atualização: {TTL_ATUALIZACAO_SEGUNDOS}s.")
with col_sync:
    st.write("")
    if st.button("🔄 Atualizar", help="Força leitura agora da planilha"):
        st.session_state["dados_app"] = None
        buscar_dados_planilha.clear()
        st.rerun()

aba_aluno, aba_prof = st.tabs(["🎓 Área do Aluno (Consulta por RA)", "🔐 Área do Professor"])

# ==========================================
# 1. ÁREA DO ALUNO (SOMENTE LEITURA VIA RA)
# ==========================================
with aba_aluno:
    st.subheader("Consulte seu saldo e histórico")
    st.caption("Digite o seu RA (Registro do Aluno) para visualizar apenas o seu painel.")

    if "ra_consultado" not in st.session_state:
        st.session_state.ra_consultado = ""

    with st.form("form_consulta_ra"):
        ra_input = st.text_input(
            "Seu RA:",
            value=st.session_state.ra_consultado,
            placeholder="Ex: 1003",
        )
        col_b1, col_b2 = st.columns([2, 1])
        with col_b1:
            consultar = st.form_submit_button(
                "Consultar meu painel", type="primary", width="stretch"
            )
        with col_b2:
            limpar = st.form_submit_button("Limpar", width="stretch")

    if limpar:
        st.session_state.ra_consultado = ""
        st.rerun()

    if consultar:
        st.session_state.ra_consultado = ra_input.strip()

    ra_ativo = st.session_state.ra_consultado.strip()

    if ra_ativo:
        if df_alunos.empty:
            st.info("Nenhum aluno cadastrado no sistema.")
        else:
            encontrado = df_alunos[df_alunos["RA"] == ra_ativo]
            if encontrado.empty:
                st.error("RA não encontrado. Verifique o número digitado com o seu professor.")
            else:
                registro = encontrado.iloc[0]
                nome_aluno = str(registro["Nome"])
                turma_aluno = str(registro["Turma"])
                total_estrelas = int(registro["Estrelas"])

                st.divider()
                st.markdown(f"### {nome_aluno}")
                st.caption(f"RA: **{ra_ativo}** | Turma: **{turma_aluno}**")

                col1, col2 = st.columns([1, 2])
                with col1:
                    st.metric(label="Total de Estrelinhas", value=f"{total_estrelas} ⭐")
                with col2:
                    if total_estrelas > 0:
                        visuais = "⭐" * min(total_estrelas, 25)
                        extra = f" (+{total_estrelas - 25})" if total_estrelas > 25 else ""
                        st.write(f"{visuais}{extra}")
                    else:
                        st.write("Nenhuma estrelinha ainda. Participe das atividades!")

                st.divider()

                if not df_hist.empty:
                    hist_aluno = df_hist[df_hist["RA"] == ra_ativo].iloc[::-1]
                    if not hist_aluno.empty:
                        resumo_cat = (
                            hist_aluno.groupby("Motivo")["Quantidade"]
                            .sum()
                            .reset_index()
                            .rename(columns={"Motivo": "Categoria", "Quantidade": "Estrelas"})
                            .sort_values("Estrelas", ascending=False)
                        )
                        st.write("**Resumo por Categoria:**")
                        st.dataframe(resumo_cat, width="stretch", hide_index=True)

                        st.write("**Histórico Detalhado:**")
                        st.dataframe(
                            hist_aluno[["Data", "Motivo", "Quantidade", "Professor"]].rename(
                                columns={"Motivo": "Categoria"}
                            ),
                            width="stretch",
                            hide_index=True,
                        )
                    else:
                        st.caption("Nenhuma atividade registrada para o seu RA ainda.")
                else:
                    st.caption("Nenhuma atividade registrada ainda.")

# ==========================================
# 2. ÁREA DO PROFESSOR
# ==========================================
with aba_prof:
    if "prof_logado" not in st.session_state:
        st.session_state.prof_logado = None
    if "aviso_lancamento" not in st.session_state:
        st.session_state.aviso_lancamento = None
    if "alunos_selecionados" not in st.session_state:
        st.session_state.alunos_selecionados = []
    if "msg_cadastro_prof" not in st.session_state:
        st.session_state.msg_cadastro_prof = None

    if st.session_state.prof_logado is None:
        st.subheader("Acesso do Professor")

        if df_prof.empty:
            st.info(
                f"Nenhum professor cadastrado na planilha ainda. "
                f"Você pode cadastrar o primeiro acesso abaixo como **{ADMIN_USER}** para liberar a aba de Cadastros."
            )
            with st.form("form_primeiro_admin"):
                nome_admin = st.text_input("Nome do professor:", value=ADMIN_USER)
                pin_admin = st.text_input("Crie um PIN / senha de acesso:", type="password")
                criar_admin = st.form_submit_button("Salvar primeiro acesso", type="primary")

                if criar_admin:
                    n_adm = nome_admin.strip()
                    p_adm = pin_admin.strip()
                    if not n_adm or not p_adm:
                        st.warning("Preencha o nome e o PIN/senha.")
                    else:
                        try:
                            ws_map = get_worksheets_cache(SPREADSHEET_ID)
                            novo_df_prof = pd.DataFrame([{"Nome": n_adm, "PIN": p_adm}])
                            escrever_aba_df(ws_map["prof"], HEADERS_MAP["prof"], novo_df_prof)
                            salvar_dados_em_sessao_e_cache(
                                df_alunos, novo_df_prof, df_hist, df_turmas, df_cat
                            )
                            st.session_state.prof_logado = n_adm
                            st.rerun()
                        except Exception as e:
                            st.error("Falha ao salvar o professor na planilha.")
                            st.exception(e)
        else:
            with st.form("form_login_prof"):
                pin = st.text_input("Digite seu PIN / senha:", type="password")
                entrar = st.form_submit_button("Entrar", type="primary")

                if entrar:
                    pin_limpo = pin.strip()
                    if not pin_limpo:
                        st.warning("Digite o seu PIN / senha.")
                    else:
                        match = df_prof[df_prof["PIN"].astype(str).str.strip() == pin_limpo]
                        if not match.empty:
                            st.session_state.prof_logado = str(match.iloc[0]["Nome"]).strip()
                            st.rerun()
                        else:
                            st.error("PIN ou senha inválido.")
    else:
        usuario_atual = st.session_state.prof_logado
        eh_admin = usuario_atual == ADMIN_USER

        topo_esq, topo_dir = st.columns([3, 1])
        with topo_esq:
            st.success(
                f"Professor: **{usuario_atual}**" + (" (Administrador)" if eh_admin else "")
            )
        with topo_dir:
            if st.button("Sair"):
                st.session_state.prof_logado = None
                st.session_state.aviso_lancamento = None
                st.session_state.msg_cadastro_prof = None
                st.rerun()

        if eh_admin:
            aba_lancar, aba_cadastros = st.tabs(
                ["⭐ Lançar Estrelinhas", "📋 Cadastros (Apenas Prof. Sérgio)"]
            )
        else:
            st.caption(
                f"A aba de Cadastros é exibida apenas quando o usuário logado é **{ADMIN_USER}**."
            )
            aba_lancar = st.container()
            aba_cadastros = None

        # --- LANÇAR ESTRELINHAS (TODOS OS PROFESSORES) ---
        with aba_lancar:
            st.subheader("Lançar ou Ajustar Estrelinhas")

            if st.session_state.aviso_lancamento:
                st.success(st.session_state.aviso_lancamento)

            if not lista_turmas:
                st.warning("Nenhuma turma cadastrada ainda.")
            else:
                turma_lanc = st.selectbox("1. Turma:", lista_turmas, key="turma_lanc")

                if not df_alunos.empty:
                    alunos_lanc = df_alunos[df_alunos["Turma"] == turma_lanc].sort_values("Nome")
                else:
                    alunos_lanc = pd.DataFrame(columns=["RA", "Nome", "Turma", "Estrelas"])

                opcoes_alunos = {
                    f"{row['Nome']} (RA: {row['RA']})": str(row["RA"])
                    for _, row in alunos_lanc.iterrows()
                }
                rotulos_turma = list(opcoes_alunos.keys())

                selecoes_validas = [
                    r for r in st.session_state.alunos_selecionados if r in rotulos_turma
                ]

                marcar_todos = st.checkbox(
                    "Selecionar todos da turma", disabled=len(rotulos_turma) == 0
                )
                if marcar_todos:
                    selecoes_validas = rotulos_turma

                escolhidos_rotulos = st.multiselect(
                    "2. Aluno(s):",
                    options=rotulos_turma,
                    default=selecoes_validas,
                    key="ms_alunos_lanc",
                )
                st.session_state.alunos_selecionados = escolhidos_rotulos

                col_q, col_m = st.columns([1, 2])
                with col_q:
                    qtd = st.number_input(
                        "3. Quantidade:", min_value=-10, max_value=10, value=1, step=1
                    )
                with col_m:
                    opcoes_cat = lista_categorias + ["Outro (especificar)"]
                    categoria_sel = st.selectbox("4. Categoria:", opcoes_cat)

                motivo_personalizado = ""
                if categoria_sel == "Outro (especificar)":
                    motivo_personalizado = st.text_input(
                        "Descreva o motivo:",
                        placeholder="Ex: Participação na feira de ciências",
                    )

                if st.button("Salvar Lançamento", type="primary", width="stretch"):
                    motivo_final = (
                        motivo_personalizado.strip()
                        if categoria_sel == "Outro (especificar)"
                        else categoria_sel
                    )

                    if not escolhidos_rotulos:
                        st.warning("Escolha ao menos um aluno.")
                    elif not motivo_final:
                        st.warning("Descreva o motivo do lançamento.")
                    elif qtd == 0:
                        st.warning("A quantidade precisa ser diferente de zero.")
                    else:
                        agora = datetime.now().strftime("%d/%m/%Y %H:%M")
                        novos_registros = []
                        df_alunos_atual = df_alunos.copy()

                        for rotulo in escolhidos_rotulos:
                            ra_al = opcoes_alunos[rotulo]
                            idx = df_alunos_atual.index[df_alunos_atual["RA"] == ra_al][0]
                            saldo_antigo = int(df_alunos_atual.at[idx, "Estrelas"])
                            novo_saldo = max(0, saldo_antigo + int(qtd))
                            df_alunos_atual.at[idx, "Estrelas"] = novo_saldo

                            novos_registros.append(
                                {
                                    "Data": agora,
                                    "RA": ra_al,
                                    "Aluno": df_alunos_atual.at[idx, "Nome"],
                                    "Turma": turma_lanc,
                                    "Professor": usuario_atual,
                                    "Motivo": motivo_final,
                                    "Quantidade": int(qtd),
                                }
                            )

                        df_hist_atual = pd.concat(
                            [df_hist, pd.DataFrame(novos_registros)], ignore_index=True
                        )

                        ws_map = get_worksheets_cache(SPREADSHEET_ID)
                        escrever_aba_df(
                            ws_map["alunos"], HEADERS_MAP["alunos"], df_alunos_atual
                        )
                        escrever_aba_df(
                            ws_map["hist"], HEADERS_MAP["hist"], df_hist_atual
                        )
                        salvar_dados_em_sessao_e_cache(
                            df_alunos_atual, df_prof, df_hist_atual, df_turmas, df_cat
                        )

                        st.session_state.alunos_selecionados = []
                        st.session_state.aviso_lancamento = (
                            f"Já foi lançado: {int(qtd):+d} estrela(s) em **{motivo_final}** "
                            f"para {len(escolhidos_rotulos)} aluno(s) ({agora})."
                        )
                        st.rerun()

                st.divider()
                st.write(f"**Placar da Turma — {turma_lanc}:**")
                if not alunos_lanc.empty:
                    st.dataframe(
                        alunos_lanc[["RA", "Nome", "Estrelas"]].sort_values(
                            "Estrelas", ascending=False
                        ),
                        width="stretch",
                        hide_index=True,
                    )
                else:
                    st.caption("Nenhum aluno cadastrado nesta turma ainda.")

        # --- CADASTROS (RESTRITO A PROF. SÉRGIO) ---
        if eh_admin and aba_cadastros is not None:
            with aba_cadastros:
                # 1. TURMAS
                st.subheader("1. Turmas")
                with st.form("form_nova_turma", clear_on_submit=True):
                    col_t1, col_t2 = st.columns([3, 1])
                    with col_t1:
                        nova_turma = st.text_input(
                            "Nome da nova turma", placeholder="Ex: 9º Ano B"
                        )
                    with col_t2:
                        st.write("")
                        st.write("")
                        add_turma = st.form_submit_button("Criar turma")

                    if add_turma:
                        t_limpo = nova_turma.strip()
                        if not t_limpo:
                            st.warning("Digite o nome da turma.")
                        elif t_limpo in lista_turmas:
                            st.info("Essa turma já existe.")
                        else:
                            df_turmas_atual = pd.concat(
                                [df_turmas, pd.DataFrame([{"Turma": t_limpo}])],
                                ignore_index=True,
                            ).sort_values("Turma")
                            ws_map = get_worksheets_cache(SPREADSHEET_ID)
                            escrever_aba_df(
                                ws_map["turmas"], HEADERS_MAP["turmas"], df_turmas_atual
                            )
                            salvar_dados_em_sessao_e_cache(
                                df_alunos, df_prof, df_hist, df_turmas_atual, df_cat
                            )
                            st.success(f"Turma '{t_limpo}' cadastrada!")
                            st.rerun()

                if lista_turmas:
                    st.caption("Turmas cadastradas: " + ", ".join(lista_turmas))

                st.divider()

                # 2. ALUNOS
                st.subheader("2. Alunos (Exclusivo Prof. Sérgio)")
                if not lista_turmas:
                    st.info("Cadastre ao menos uma turma acima antes de adicionar alunos.")
                else:
                    with st.form("form_aluno_individual", clear_on_submit=True):
                        st.write("**Cadastro individual:**")
                        c1, c2, c3 = st.columns([1.2, 2, 1.5])
                        with c1:
                            ra_aluno = st.text_input("RA", placeholder="Ex: 1005")
                        with c2:
                            nome_aluno = st.text_input("Nome do aluno", placeholder="Ex: João Pedro")
                        with c3:
                            turma_aluno = st.selectbox("Turma", lista_turmas)

                        add_aluno = st.form_submit_button("Adicionar aluno")
                        if add_aluno:
                            r_limpo = ra_aluno.strip()
                            n_limpo = nome_aluno.strip()
                            ras_existentes = (
                                set(df_alunos["RA"].tolist()) if not df_alunos.empty else set()
                            )

                            if not r_limpo or not n_limpo:
                                st.warning("Preencha RA e nome do aluno.")
                            elif r_limpo in ras_existentes:
                                st.error(f"O RA '{r_limpo}' já está cadastrado.")
                            else:
                                novo_al = pd.DataFrame(
                                    [
                                        {
                                            "RA": r_limpo,
                                            "Nome": n_limpo,
                                            "Turma": turma_aluno,
                                            "Estrelas": 0,
                                        }
                                    ]
                                )
                                df_alunos_atual = pd.concat(
                                    [df_alunos, novo_al], ignore_index=True
                                )
                                ws_map = get_worksheets_cache(SPREADSHEET_ID)
                                escrever_aba_df(
                                    ws_map["alunos"], HEADERS_MAP["alunos"], df_alunos_atual
                                )
                                salvar_dados_em_sessao_e_cache(
                                    df_alunos_atual, df_prof, df_hist, df_turmas, df_cat
                                )
                                st.success(f"Aluno '{n_limpo}' (RA: {r_limpo}) adicionado!")
                                st.rerun()

                    with st.expander("Cadastro rápido em lote (vários alunos de uma vez)"):
                        st.caption(
                            "Digite um aluno por linha no formato: `RA;Nome Completo` "
                            "(usa a turma selecionada abaixo). Ex.: `2001;Beatriz Lima`"
                        )
                        with st.form("form_alunos_lote", clear_on_submit=True):
                            turma_lote = st.selectbox(
                                "Turma do lote:", lista_turmas, key="turma_lote"
                            )
                            texto_lote = st.text_area(
                                "Lista de alunos:",
                                height=120,
                                placeholder="2001;Beatriz Lima\n2002;Rafael Costa\n2003;Camila Rocha",
                            )
                            add_lote = st.form_submit_button("Importar alunos")

                            if add_lote:
                                ras_existentes = (
                                    set(df_alunos["RA"].tolist()) if not df_alunos.empty else set()
                                )
                                novos = []
                                ignorados = 0

                                for linha in texto_lote.splitlines():
                                    linha_s = linha.strip()
                                    if not linha_s:
                                        continue
                                    partes = [p.strip() for p in linha_s.split(";")]
                                    if len(partes) >= 2 and partes[0] and partes[1]:
                                        ra_l, nome_l = partes[0], ";".join(partes[1:]).strip()
                                        if ra_l in ras_existentes:
                                            ignorados += 1
                                            continue
                                        novos.append(
                                            {
                                                "RA": ra_l,
                                                "Nome": nome_l,
                                                "Turma": turma_lote,
                                                "Estrelas": 0,
                                            }
                                        )
                                        ras_existentes.add(ra_l)
                                    else:
                                        ignorados += 1

                                if novos:
                                    df_alunos_atual = pd.concat(
                                        [df_alunos, pd.DataFrame(novos)], ignore_index=True
                                    )
                                    ws_map = get_worksheets_cache(SPREADSHEET_ID)
                                    escrever_aba_df(
                                        ws_map["alunos"], HEADERS_MAP["alunos"], df_alunos_atual
                                    )
                                    salvar_dados_em_sessao_e_cache(
                                        df_alunos_atual, df_prof, df_hist, df_turmas, df_cat
                                    )
                                    st.success(f"{len(novos)} aluno(s) adicionado(s)!")
                                if ignorados:
                                    st.warning(
                                        f"{ignorados} linha(s) ignorada(s) (RA repetido ou formato inválido)."
                                    )
                                if novos:
                                    st.rerun()

                if not df_alunos.empty:
                    st.write("**Alunos cadastrados:**")
                    st.dataframe(
                        df_alunos[["RA", "Nome", "Turma", "Estrelas"]].sort_values(
                            ["Turma", "Nome"]
                        ),
                        width="stretch",
                        hide_index=True,
                    )

                st.divider()

                # 3. CATEGORIAS
                st.subheader("3. Categorias de Estrelinhas")
                with st.form("form_nova_cat", clear_on_submit=True):
                    cat1, cat2 = st.columns([3, 1])
                    with cat1:
                        nova_cat = st.text_input(
                            "Nova categoria", placeholder="Ex: Participação oral"
                        )
                    with cat2:
                        st.write("")
                        st.write("")
                        add_cat = st.form_submit_button("Adicionar")

                    if add_cat:
                        c_limpo = nova_cat.strip()
                        if not c_limpo:
                            st.warning("Digite o nome da categoria.")
                        elif c_limpo in lista_categorias:
                            st.info("Essa categoria já existe.")
                        else:
                            df_cat_atual = pd.concat(
                                [df_cat, pd.DataFrame([{"Categoria": c_limpo}])],
                                ignore_index=True,
                            )
                            ws_map = get_worksheets_cache(SPREADSHEET_ID)
                            escrever_aba_df(ws_map["cat"], HEADERS_MAP["cat"], df_cat_atual)
                            salvar_dados_em_sessao_e_cache(
                                df_alunos, df_prof, df_hist, df_turmas, df_cat_atual
                            )
                            st.success(f"Categoria '{c_limpo}' adicionada!")
                            st.rerun()

                st.caption("Categorias ativas: " + " | ".join(lista_categorias))

                st.divider()

                # 4. PROFESSORES
                st.subheader("4. Professores (Exclusivo Prof. Sérgio)")
                if st.session_state.msg_cadastro_prof:
                    st.success(st.session_state.msg_cadastro_prof)

                with st.form("form_novo_prof", clear_on_submit=True):
                    p1, p2 = st.columns([2, 1])
                    with p1:
                        nome_prof = st.text_input(
                            "Nome do professor", placeholder="Ex: André"
                        )
                    with p2:
                        pin_prof = st.text_input(
                            "PIN / senha de acesso", type="password", placeholder="Ex: 4321"
                        )

                    add_prof = st.form_submit_button("Cadastrar professor")
                    if add_prof:
                        np_limpo = nome_prof.strip()
                        pp_limpo = pin_prof.strip()
                        pins_existentes = (
                            set(df_prof["PIN"].astype(str).str.strip().tolist())
                            if not df_prof.empty
                            else set()
                        )

                        if not np_limpo or not pp_limpo:
                            st.warning("Preencha o nome e o PIN / senha do professor.")
                        elif pp_limpo in pins_existentes:
                            st.error(
                                "Esse PIN / senha já está em uso por outro professor. Escolha outro."
                            )
                        else:
                            try:
                                df_prof_atual = pd.concat(
                                    [
                                        df_prof,
                                        pd.DataFrame([{"Nome": np_limpo, "PIN": pp_limpo}]),
                                    ],
                                    ignore_index=True,
                                )
                                ws_map = get_worksheets_cache(SPREADSHEET_ID)
                                escrever_aba_df(
                                    ws_map["prof"], HEADERS_MAP["prof"], df_prof_atual
                                )
                                salvar_dados_em_sessao_e_cache(
                                    df_alunos, df_prof_atual, df_hist, df_turmas, df_cat
                                )
                                st.session_state.msg_cadastro_prof = (
                                    f"Professor '{np_limpo}' cadastrado com sucesso!"
                                )
                                st.rerun()
                            except Exception as e:
                                st.error("Erro ao salvar professor na planilha.")
                                st.exception(e)

                if not df_prof.empty:
                    st.write("**Professores cadastrados:**")
                    df_prof_exibir = df_prof.copy()
                    df_prof_exibir["PIN"] = "••••"
                    st.dataframe(
                        df_prof_exibir[["Nome", "PIN"]], width="stretch", hide_index=True
                    )
