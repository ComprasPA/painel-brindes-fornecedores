"""Painel de acompanhamento dos brindes de fim de ano (Streamlit Cloud).

Os dados vêm da aba Brindes_Acompanhamento da planilha Google, atualizada pelo agente
que roda no PC do Compras (agente-brindes-fornecedores) a cada leitura do Outlook.
Contatos feitos por WhatsApp/ligação são registrados aqui: vão para a aba Brindes_Ajustes
(o agente incorpora no acompanhamento) e já atualizam a linha do fornecedor na hora.
Secrets: SPREADSHEET_ID e [gcp_service_account] (os mesmos do painel do regime tributário);
opcional SENHA_EDICAO para exigir senha ao registrar contato.
"""
import datetime
import re
from zoneinfo import ZoneInfo

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

ABA = "Brindes_Acompanhamento"
STATUS = {
    "aguardando": "Não respondeu",
    "vai_entregar": "OK – vai entregar",
    "coleta_aguardando_dados": "OK – coletar (aguardando endereço/contato)",
    "coleta_pendente": "OK – coletar (endereço recebido)",
    "recebido": "Brinde recebido",
    "recusou": "Não vai contribuir",
    "revisar": "Respondeu – revisar",
    "nao_entregue": "E-mail não entregue",
}

st.set_page_config(page_title="Brindes – Acompanhamento", page_icon="🎁", layout="wide")
st.markdown("""<style>
.assinatura{position:fixed;left:12px;bottom:8px;font-size:12px;opacity:.6;z-index:999}
div[data-testid="stMetricValue"]{font-size:1.8rem}
</style><div class="assinatura">Created by SS.</div>""", unsafe_allow_html=True)


def credencial() -> tuple[dict, str]:
    """Aceita [gcp_service_account], [connections.gsheets] ou os campos soltos (mesmo padrão do painel do regime)."""
    s = st.secrets
    chaves = list(s.keys())
    planilha_id = str(s.get("SPREADSHEET_ID", ""))
    if "gcp_service_account" in s:
        return dict(s["gcp_service_account"]), planilha_id
    gs = s.get("connections", {}).get("gsheets")
    if gs:
        gs = dict(gs)
        return {k: v for k, v in gs.items() if k != "spreadsheet"}, planilha_id or str(gs.get("spreadsheet", ""))
    if "private_key" in s and "client_email" in s:
        return {k: s[k] for k in chaves if k != "SPREADSHEET_ID"}, planilha_id
    raise RuntimeError(f"Secrets sem a credencial do Google (chaves encontradas: {', '.join(chaves) or 'nenhuma'})")


def planilha():
    info, planilha_id = credencial()
    if not planilha_id:
        raise RuntimeError("Secrets sem SPREADSHEET_ID")
    planilha_id = planilha_id.split("/d/")[-1].split("/")[0]  # aceita o link inteiro
    cli = gspread.authorize(Credentials.from_service_account_info(
        info, scopes=["https://www.googleapis.com/auth/spreadsheets"]))
    return cli.open_by_key(planilha_id)


@st.cache_data(ttl=300, show_spinner="Carregando...")
def carregar() -> pd.DataFrame:
    valores = planilha().worksheet(ABA).get_all_values()
    return pd.DataFrame(valores[1:], columns=valores[0]) if len(valores) > 1 else pd.DataFrame()


CAMPOS_CONTATO = ["CONTATO", "VENDEDOR", "EMAIL", "TELEFONE_FIXO", "ENDERECO"]


@st.cache_data(ttl=600, show_spinner=False)
def carregar_contatos() -> dict:
    """{CNPJ (14 dígitos): contato} da aba CadastroFornecedores (mesma base do painel SGC).
    Lê só as colunas de contato e endereço — nunca as bancárias, porque o painel é público."""
    ws = planilha().worksheet("CadastroFornecedores")
    cab = ws.row_values(1)
    if "CNPJ" not in cab:
        return {}
    cols = [c for c in ["CNPJ", "FORNECEDOR"] + CAMPOS_CONTATO if c in cab]
    letra = lambda c: gspread.utils.rowcol_to_a1(1, cab.index(c) + 1).rstrip("1")
    blocos = ws.batch_get([f"{letra(c)}2:{letra(c)}" for c in cols])
    n = max(len(b) for b in blocos)
    contatos = {}
    for i in range(n):
        linha = {c: (b[i][0].strip() if i < len(b) and b[i] else "") for c, b in zip(cols, blocos)}
        cnpj = re.sub(r"\D", "", linha.pop("CNPJ"))
        if cnpj:
            contatos[cnpj.zfill(14)] = linha
    return contatos


ABA_AJUSTES = "Brindes_Ajustes"
COLUNAS_AJUSTES = ["DATA_HORA", "CNPJ", "FORNECEDOR", "CANAL", "STATUS", "ENDERECO_COLETA", "CONTATO_COLETA",
                   "OBSERVACAO", "APLICADO_EM"]
CANAIS = ["WhatsApp", "Ligação", "E-mail", "Presencial"]


def registrar_ajuste(linha: dict, canal: str, status: str, endereco: str, contato: str, obs: str) -> None:
    """Grava o contato feito na aba Brindes_Ajustes (o agente do PC incorpora no acompanhamento)
    e já atualiza a linha do fornecedor na aba do painel, para aparecer na hora."""
    sh = planilha()
    agora = datetime.datetime.now(ZoneInfo("America/Manaus")).strftime("%d/%m/%Y %H:%M")
    try:
        aj = sh.worksheet(ABA_AJUSTES)
    except gspread.WorksheetNotFound:
        aj = sh.add_worksheet(ABA_AJUSTES, rows=500, cols=len(COLUNAS_AJUSTES))
        aj.update([COLUNAS_AJUSTES], "A1")
    aj.append_row([agora, linha["CNPJ"], linha["FORNECEDOR"], canal, status, endereco, contato, obs, ""],
                  value_input_option="RAW")
    ws = sh.worksheet(ABA)
    cab = ws.row_values(1)
    cnpjs = ws.col_values(cab.index("CNPJ") + 1)
    novos = {"STATUS": status, "SITUACAO": STATUS[status], "ENDERECO_COLETA": endereco, "CONTATO_COLETA": contato,
             "OBSERVACAO": obs, "ULTIMO_CONTATO": f"{agora} · {canal}"}
    if linha["CNPJ"] not in cnpjs:  # fornecedor incluído manualmente: nova linha (o agente cria no acompanhamento)
        nova = {**novos, "CNPJ": linha["CNPJ"], "FORNECEDOR": linha["FORNECEDOR"], "CURVA": "fora da ABC"}
        ws.append_row([nova.get(c, "") for c in cab], value_input_option="RAW")
        return
    n = cnpjs.index(linha["CNPJ"]) + 1
    ws.batch_update([{"range": gspread.utils.rowcol_to_a1(n, cab.index(k) + 1), "values": [[v]]}
                     for k, v in novos.items() if k in cab], value_input_option="RAW")


@st.dialog("📇 Contato do Fornecedor", width="large")
def mostrar_contato(linha: dict) -> None:
    cnpj, fornecedor = linha["CNPJ"], linha["FORNECEDOR"]
    st.markdown(f"**{fornecedor}** · {linha.get('SITUACAO', '')}")
    try:
        c = carregar_contatos().get(cnpj.zfill(14), {})
    except Exception as e:
        st.error(f"Não foi possível ler o cadastro de fornecedores: {e}")
        c = {}
    if not c:
        st.warning("Este fornecedor ainda não está no cadastro de fornecedores.")
    else:
        for rotulo, chave in (("Contato (celular/WhatsApp)", "CONTATO"), ("Vendedor", "VENDEDOR"),
                              ("E-mail", "EMAIL"), ("Telefone fixo", "TELEFONE_FIXO"), ("Endereço", "ENDERECO")):
            valor = c.get(chave, "")
            if not valor:
                st.caption(f"{rotulo}: não cadastrado")
                continue
            st.caption(rotulo)
            st.code(valor, language=None, wrap_lines=True)
        botoes = st.columns(2)
        celular = re.sub(r"\D", "", c.get("CONTATO", ""))
        if len(celular) in (10, 11):
            botoes[0].link_button("💬 Abrir WhatsApp", f"https://wa.me/55{celular}", use_container_width=True)
        if c.get("EMAIL"):
            email = re.split(r"[;,\s]+", c["EMAIL"])[0]
            botoes[1].link_button("✉️ Enviar e-mail", f"mailto:{email}", use_container_width=True)

    st.divider()
    st.markdown("**📞 Registrar contato**")
    if linha.get("ULTIMO_CONTATO"):
        st.caption(f"Último contato registrado: {linha['ULTIMO_CONTATO']}")
    with st.form(f"registro_{cnpj}"):
        canal = st.radio("Contato feito via", CANAIS, horizontal=True)
        chaves = list(STATUS)
        atual = linha.get("STATUS") if linha.get("STATUS") in STATUS else "aguardando"
        status = st.selectbox("Situação", chaves, index=chaves.index(atual), format_func=STATUS.get)
        col = st.columns(2)
        endereco = col[0].text_area("Endereço da coleta", linha.get("ENDERECO_COLETA", ""), height=80)
        contato = col[1].text_area("Pessoa / telefone para a coleta", linha.get("CONTATO_COLETA", ""), height=80)
        obs = st.text_area("Observação", linha.get("OBSERVACAO", ""), placeholder="Ex.: falei com a Leire, vai enviar até sexta")
        senha_exigida = str(st.secrets.get("SENHA_EDICAO", ""))
        senha = st.text_input("Senha", type="password") if senha_exigida else ""
        if st.form_submit_button("💾 Salvar contato", type="primary"):
            if senha_exigida and senha != senha_exigida:
                st.error("Senha incorreta.")
                return
            try:
                registrar_ajuste(linha, canal, status, endereco.strip(), contato.strip(), obs.strip())
            except Exception as e:
                st.error(f"Não foi possível salvar: {e}")
                return
            carregar.clear()
            st.session_state["versao_tabela"] = st.session_state.get("versao_tabela", 0) + 1  # limpa a seleção
            st.session_state.pop("contato_aberto", None)
            st.session_state["salvo"] = f"Contato com {fornecedor} registrado ({canal} · {STATUS[status]})."
            st.rerun()


@st.dialog("➕ Incluir fornecedor fora da lista", width="large")
def incluir_fornecedor(ja_listados: set) -> None:
    """Inclui um fornecedor que não recebeu a carta (ex.: entregou brinde por conta própria)."""
    with st.container():
        st.caption("Para quem não recebeu a carta mas entrou em contato ou entregou brinde. "
                   "Escolha no cadastro de fornecedores ou digite CNPJ e nome.")
        try:
            cadastro = carregar_contatos()
        except Exception as e:
            st.error(f"Não foi possível ler o cadastro de fornecedores: {e}")
            cadastro = {}
        # quem já está na lista aparece com a situação atual (e não é incluído de novo)
        opcoes = sorted((f"{c.get('FORNECEDOR') or '(sem nome)'} · {cnpj}"
                         + (f" · já na lista: {ja_listados[cnpj]}" if cnpj in ja_listados else "")
                         for cnpj, c in cadastro.items()), key=str.upper)
        with st.form("incluir_fornecedor"):
            escolha = st.selectbox("Fornecedor do cadastro", opcoes, index=None,
                                   placeholder="Digite para buscar pelo nome ou CNPJ")
            col = st.columns([1, 2])
            cnpj_digitado = col[0].text_input("ou CNPJ", placeholder="00.000.000/0000-00")
            nome_digitado = col[1].text_input("e nome do fornecedor")
            canal = st.radio("Contato feito via", CANAIS, horizontal=True, index=CANAIS.index("Presencial"))
            chaves = list(STATUS)
            status = st.selectbox("Situação", chaves, index=chaves.index("recebido"), format_func=STATUS.get)
            obs = st.text_area("Observação", placeholder="Ex.: entregou o brinde na recepção sem ter recebido a carta")
            senha_exigida = str(st.secrets.get("SENHA_EDICAO", ""))
            senha = st.text_input("Senha", type="password") if senha_exigida else ""
            if not st.form_submit_button("➕ Incluir", type="primary"):
                return
        if senha_exigida and senha != senha_exigida:
            st.error("Senha incorreta.")
            return
        if escolha:
            nome, cnpj = escolha.split(" · ")[:2]
        else:
            cnpj, nome = re.sub(r"\D", "", cnpj_digitado), nome_digitado.strip().upper()
            if len(cnpj) != 14 or not nome:
                st.error("Escolha um fornecedor do cadastro ou informe CNPJ (14 dígitos) e nome.")
                return
        if cnpj in ja_listados:
            st.warning(f"{nome} já está na lista ({ja_listados[cnpj]}). Use o filtro de fornecedor e clique na "
                       "linha para registrar o contato.")
            return
        try:
            registrar_ajuste({"CNPJ": cnpj, "FORNECEDOR": nome}, canal, status, "", "", obs.strip())
        except Exception as e:
            st.error(f"Não foi possível incluir: {e}")
            return
        carregar.clear()
        st.session_state["salvo"] = f"{nome} incluído como \"{STATUS[status]}\"."
        st.rerun()


st.title("🎁 Brindes – Confraternização de Fim de Ano")
if "salvo" in st.session_state:
    st.success(st.session_state.pop("salvo"))
c1, c2 = st.columns([1, 5])
if c1.button("🔄 Atualizar"):
    carregar.clear()

try:
    df = carregar()
except Exception as e:
    st.error(f"Não foi possível ler a planilha: {e}")
    st.stop()
if df.empty:
    st.info("Nenhum envio registrado ainda.")
    st.stop()

c2.caption(f"Última leitura do Outlook: {df['ATUALIZADO_EM'].iloc[0] or '—'} · "
           "o agente lê as respostas de hora em hora, das 7h às 17h (seg a sex), e ao ligar o PC")

ok = df["STATUS"].isin(["vai_entregar", "coleta_aguardando_dados", "coleta_pendente", "recebido"])
m = st.columns(7)
m[0].metric("Enviados", int((df["ENVIADO_EM"] != "").sum()))  # quem entregou sem carta não conta
m[1].metric("Deram OK", int(ok.sum()))
m[2].metric("Vão entregar", int((df["STATUS"] == "vai_entregar").sum()))
m[3].metric("Coletar", int(df["STATUS"].isin(["coleta_aguardando_dados", "coleta_pendente"]).sum()))
m[4].metric("🎁 Recebidos", int((df["STATUS"] == "recebido").sum()))
m[5].metric("Não vão contribuir", int((df["STATUS"] == "recusou").sum()))
m[6].metric("Não responderam", int((df["STATUS"] == "aguardando").sum()))
st.caption(f"Respondeu – revisar: {int((df['STATUS'] == 'revisar').sum())} · "
           f"E-mail não entregue: {int((df['STATUS'] == 'nao_entregue').sum())} · "
           f"Cobrados: 1ª vez {int((df['COBRADO_EM'] != '').sum())}"
           + (f", 2ª vez {int((df['COBRADO2_EM'] != '').sum())}" if "COBRADO2_EM" in df else "")
           + (f" · Contatos por telefone/WhatsApp registrados: {int((df['ULTIMO_CONTATO'] != '').sum())}"
              if "ULTIMO_CONTATO" in df else ""))
for coluna in ("COBRADO2_EM", "ULTIMO_CONTATO"):
    if coluna not in df:
        df[coluna] = ""

busca = st.text_input("🔎 Filtrar fornecedor", placeholder="Digite parte do nome ou do CNPJ")
tabela = df
if busca.strip():
    termo = busca.strip().upper()
    digitos = re.sub(r"\D", "", termo)
    achou = df["FORNECEDOR"].str.upper().str.contains(termo, regex=False)
    if len(digitos) >= 3:
        achou |= df["CNPJ"].str.contains(digitos, regex=False)
    tabela = df[achou]
    st.caption(f"{len(tabela)} fornecedor(es) encontrado(s) para \"{busca.strip()}\" · clique na linha para ver o "
               "contato e registrar uma ligação/WhatsApp")
    if not tabela.empty:  # resultado da busca já com a situação de cada fornecedor
        res = tabela.sort_values("FORNECEDOR").reset_index(drop=True)
        ev = st.dataframe(res[["FORNECEDOR", "SITUACAO", "ULTIMO_CONTATO", "RESPONDEU_EM", "ENDERECO_COLETA",
                               "CONTATO_COLETA", "OBSERVACAO"]], hide_index=True, use_container_width=True,
                          column_config={"FORNECEDOR": st.column_config.TextColumn("Fornecedor", width="large"),
                                         "SITUACAO": st.column_config.TextColumn("Situação", width="medium"),
                                         "ULTIMO_CONTATO": "Contato (tel./WhatsApp)", "RESPONDEU_EM": "Respondeu em",
                                         "ENDERECO_COLETA": "Endereço da coleta", "CONTATO_COLETA": "Contato da coleta",
                                         "OBSERVACAO": "Observação"},
                          on_select="rerun", selection_mode="single-row",
                          key=f"busca_{st.session_state.get('versao_tabela', 0)}")
        sel = ev.selection.rows
        escolha_busca = ("busca", res.loc[sel[0], "CNPJ"]) if sel else None
        if escolha_busca and escolha_busca != st.session_state.get("contato_aberto"):
            st.session_state["contato_aberto"] = escolha_busca
            mostrar_contato(res.loc[sel[0]].to_dict())
        elif not escolha_busca and st.session_state.get("contato_aberto", (None,))[0] == "busca":
            st.session_state.pop("contato_aberto")

abas = st.tabs(["Coletar","Vão entregar", "🎁 Recebidos", "Revisar", "Não responderam", "Não vão contribuir",
                "Todos"])
filtros = [["coleta_aguardando_dados", "coleta_pendente"], ["vai_entregar"], ["recebido"], ["revisar", "nao_entregue"],
           ["aguardando"], ["recusou"], list(STATUS)]
padrao = ["FORNECEDOR", "CURVA", "EMAILS", "SITUACAO", "ULTIMO_CONTATO", "ENVIADO_EM", "COBRADO_EM", "COBRADO2_EM",
          "RESPONDEU_EM", "RESPOSTA", "NOSSA_RESPOSTA", "OBSERVACAO"]
coleta = ["FORNECEDOR", "SITUACAO", "ULTIMO_CONTATO", "RESPONDEU_EM", "ENDERECO_COLETA", "CONTATO_COLETA",
          "NOSSA_RESPOSTA", "OBSERVACAO"]
config = {"SITUACAO": "Situação", "ULTIMO_CONTATO": "Contato (tel./WhatsApp)", "COBRADO_EM": "1ª cobrança",
          "COBRADO2_EM": "2ª cobrança", "RESPOSTA": st.column_config.TextColumn("Resposta", width="large"),
          "ENDERECO_COLETA": st.column_config.TextColumn("Endereço", width="large"),
          "CONTATO_COLETA": st.column_config.TextColumn("Contato", width="medium")}
for n, (aba, filtro) in enumerate(zip(abas, filtros)):
    with aba:
        sub = tabela[tabela["STATUS"].isin(filtro)].sort_values("FORNECEDOR").reset_index(drop=True)
        evento = st.dataframe(sub[coleta if filtro[0] == "coleta_aguardando_dados" else padrao], hide_index=True,
                              use_container_width=True, column_config=config, on_select="rerun",
                              selection_mode="single-row",
                              key=f"tabela_{n}_{st.session_state.get('versao_tabela', 0)}")
        st.caption(f"{len(sub)} fornecedor(es) · clique na linha do fornecedor para ver o contato do vendedor "
                   "e registrar uma ligação/WhatsApp")
        linhas = evento.selection.rows
        escolha = (n, sub.loc[linhas[0], "CNPJ"]) if linhas else None
        if escolha and escolha != st.session_state.get("contato_aberto"):  # abre só quando a seleção muda
            st.session_state["contato_aberto"] = escolha
            mostrar_contato(sub.loc[linhas[0]].to_dict())
        elif not escolha and st.session_state.get("contato_aberto", (None,))[0] == n:
            st.session_state.pop("contato_aberto")

if st.button("➕ Incluir fornecedor", help="Para quem não recebeu a carta mas entrou em contato ou entregou brinde",
             type="tertiary"):
    incluir_fornecedor(dict(zip(df["CNPJ"], df["SITUACAO"])))
