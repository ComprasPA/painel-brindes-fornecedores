"""Painel de acompanhamento dos brindes de fim de ano (Streamlit Cloud, somente leitura).

Os dados vêm da aba Brindes_Acompanhamento da planilha Google, atualizada pelo agente
que roda no PC do Compras (agente-brindes-fornecedores) a cada leitura do Outlook.
Secrets: SPREADSHEET_ID e [gcp_service_account] (os mesmos do painel do regime tributário).
"""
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


@st.cache_data(ttl=300, show_spinner="Carregando...")
def carregar() -> pd.DataFrame:
    info, planilha_id = credencial()
    if not planilha_id:
        raise RuntimeError("Secrets sem SPREADSHEET_ID")
    planilha_id = planilha_id.split("/d/")[-1].split("/")[0]  # aceita o link inteiro
    cli = gspread.authorize(Credentials.from_service_account_info(
        info, scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"]))
    valores = cli.open_by_key(planilha_id).worksheet(ABA).get_all_values()
    return pd.DataFrame(valores[1:], columns=valores[0]) if len(valores) > 1 else pd.DataFrame()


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
for aba, filtro in zip(abas, filtros):
    with aba:
        sub = df[df["STATUS"].isin(filtro)].sort_values("FORNECEDOR")
        st.dataframe(sub[coleta if filtro[0] == "coleta_aguardando_dados" else padrao], hide_index=True,
                     use_container_width=True, column_config=config)
        st.caption(f"{len(sub)} fornecedor(es)")
