"""Painel de acompanhamento dos brindes de fim de ano (Streamlit Cloud, somente leitura).

Os dados vêm da aba Brindes_Acompanhamento da planilha Google, atualizada pelo agente
que roda no PC do Compras (agente-brindes-fornecedores) a cada leitura do Outlook.
Secrets: SPREADSHEET_ID e [gcp_service_account] (os mesmos do painel do regime tributário).
"""
import re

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
        info, scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"]))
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
    cols = [c for c in ["CNPJ"] + CAMPOS_CONTATO if c in cab]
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


@st.dialog("📇 Contato do Fornecedor")
def mostrar_contato(cnpj: str, fornecedor: str) -> None:
    st.markdown(f"**{fornecedor}**")
    try:
        c = carregar_contatos().get(cnpj.zfill(14), {})
    except Exception as e:
        st.error(f"Não foi possível ler o cadastro de fornecedores: {e}")
        return
    if not c:
        st.warning("Este fornecedor ainda não está no cadastro de fornecedores.")
        return
    for rotulo, chave in (("Contato (celular/WhatsApp)", "CONTATO"), ("Vendedor", "VENDEDOR"), ("E-mail", "EMAIL"),
                          ("Telefone fixo", "TELEFONE_FIXO"), ("Endereço", "ENDERECO")):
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


st.title("🎁 Brindes – Confraternização de Fim de Ano")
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
           "o agente lê as respostas ao ligar o PC, às 11h e às 15h")

ok = df["STATUS"].isin(["vai_entregar", "coleta_aguardando_dados", "coleta_pendente", "recebido"])
m = st.columns(6)
m[0].metric("Enviados", len(df))
m[1].metric("Deram OK", int(ok.sum()))
m[2].metric("Vão entregar", int((df["STATUS"] == "vai_entregar").sum()))
m[3].metric("Coletar", int(df["STATUS"].isin(["coleta_aguardando_dados", "coleta_pendente"]).sum()))
m[4].metric("Não vão contribuir", int((df["STATUS"] == "recusou").sum()))
m[5].metric("Não responderam", int((df["STATUS"] == "aguardando").sum()))
st.caption(f"Respondeu – revisar: {int((df['STATUS'] == 'revisar').sum())} · "
           f"E-mail não entregue: {int((df['STATUS'] == 'nao_entregue').sum())} · "
           f"Brinde recebido: {int((df['STATUS'] == 'recebido').sum())} · "
           f"Cobrados (2º e-mail): {int((df['COBRADO_EM'] != '').sum())}")

abas = st.tabs(["Coletar", "Vão entregar", "Revisar", "Não responderam", "Não vão contribuir", "Todos"])
filtros = [["coleta_aguardando_dados", "coleta_pendente"], ["vai_entregar"], ["revisar", "nao_entregue"],
           ["aguardando"], ["recusou"], list(STATUS)]
padrao = ["FORNECEDOR", "CURVA", "EMAILS", "SITUACAO", "ENVIADO_EM", "COBRADO_EM", "RESPONDEU_EM", "RESPOSTA",
          "NOSSA_RESPOSTA", "OBSERVACAO"]
coleta = ["FORNECEDOR", "SITUACAO", "RESPONDEU_EM", "ENDERECO_COLETA", "CONTATO_COLETA", "NOSSA_RESPOSTA",
          "OBSERVACAO"]
config = {"SITUACAO": "Situação", "RESPOSTA": st.column_config.TextColumn("Resposta", width="large"),
          "ENDERECO_COLETA": st.column_config.TextColumn("Endereço", width="large"),
          "CONTATO_COLETA": st.column_config.TextColumn("Contato", width="medium")}
for n, (aba, filtro) in enumerate(zip(abas, filtros)):
    with aba:
        sub = df[df["STATUS"].isin(filtro)].sort_values("FORNECEDOR").reset_index(drop=True)
        evento = st.dataframe(sub[coleta if filtro[0] == "coleta_aguardando_dados" else padrao], hide_index=True,
                              use_container_width=True, column_config=config, on_select="rerun",
                              selection_mode="single-row", key=f"tabela_{n}")
        st.caption(f"{len(sub)} fornecedor(es) · clique na linha do fornecedor para ver o contato do vendedor")
        linhas = evento.selection.rows
        escolha = (n, sub.loc[linhas[0], "CNPJ"]) if linhas else None
        if escolha and escolha != st.session_state.get("contato_aberto"):  # abre só quando a seleção muda
            st.session_state["contato_aberto"] = escolha
            mostrar_contato(escolha[1], sub.loc[linhas[0], "FORNECEDOR"])
        elif not escolha and st.session_state.get("contato_aberto", (None,))[0] == n:
            st.session_state.pop("contato_aberto")
