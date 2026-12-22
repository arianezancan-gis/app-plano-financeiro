import calendar
import hmac
import time
from datetime import date, timedelta

import gspread
import pandas as pd
import streamlit as st
from gspread.utils import ValueRenderOption

st.set_page_config(page_title="Meu plano financeiro", page_icon="💰", layout="centered")

CATEGORIAS = ["Combustível", "Lazer e restaurantes", "Saúde", "Compras e roupas", "Casa", "Presentes", "Outros"]
UNF = ValueRenderOption.unformatted


# ---------- utilidades ----------
def brl(x):
    try:
        s = f"{float(x):,.2f}"
    except (TypeError, ValueError):
        return str(x)
    return "R$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


def num(x, padrao=0.0):
    if isinstance(x, (int, float)):
        return float(x)
    try:
        return float(str(x).replace("R$", "").replace(".", "").replace(",", ".").strip())
    except ValueError:
        return padrao


def para_data(x):
    if isinstance(x, (int, float)):
        return date(1899, 12, 30) + timedelta(days=int(x))
    try:
        return date.fromisoformat(str(x)[:10])
    except ValueError:
        return None


def id_norm(x):
    try:
        return str(int(float(x)))
    except (TypeError, ValueError):
        return str(x)


# ---------- acesso à planilha ----------
@st.cache_resource(show_spinner=False)
def conectar():
    cliente = gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
    return cliente.open_by_key(st.secrets["sheet_id"])


@st.cache_data(ttl=20, show_spinner=False)
def ler(aba):
    return conectar().worksheet(aba).get_all_values(value_render_option=UNF)


def limpar():
    st.cache_data.clear()


def lancamentos():
    itens = []
    for r in ler("Lancamentos")[1:]:
        r = list(r) + [""] * (7 - len(r))
        if str(r[0]).strip() == "":
            continue
        d = para_data(r[1])
        if d is None:
            continue
        itens.append({"id": id_norm(r[0]), "data": d, "categoria": r[2], "descricao": r[3],
                      "valor": num(r[4]), "dividido": str(r[5]).strip().lower() == "sim"})
    return itens


def config():
    return {r[0]: r[1] for r in ler("Config")[1:] if len(r) > 1 and r[0]}


def salvar_config(valores):
    ws = conectar().worksheet("Config")
    linhas = ws.get_all_values()
    for chave, valor in valores.items():
        for i, r in enumerate(linhas, 1):
            if r and r[0] == chave:
                ws.update_cell(i, 2, valor)
                break
        else:
            ws.append_row([chave, valor, ""], value_input_option="RAW")
    limpar()


def adicionar(d, cat, desc, valor, dividido):
    ws = conectar().worksheet("Lancamentos")
    ws.append_row([int(time.time() * 1000), d.isoformat(), cat, desc, float(valor),
                   "sim" if dividido else "nao", "Ariane"], value_input_option="RAW")
    limpar()


def apagar(id_):
    ws = conectar().worksheet("Lancamentos")
    for i, r in enumerate(ws.get_all_values(), 1):
        if i > 1 and r and id_norm(r[0]) == id_:
            ws.delete_rows(i)
            break
    limpar()


def plano_valor(prefixo):
    for r in ler("Plano")[1:]:
        if len(r) > 1 and str(r[0]).startswith(prefixo) and isinstance(r[1], (int, float)):
            return float(r[1])
    return None


def mostrar_aba(nome):
    """Mostra uma aba da planilha como tabelas, separadas pelas linhas em branco."""
    blocos, atual = [], []
    for r in ler(nome):
        if all(str(c).strip() == "" for c in r):
            if atual:
                blocos.append(atual)
            atual = []
        else:
            atual.append(r)
    if atual:
        blocos.append(atual)
    for b in blocos:
        n = max(len(r) for r in b)
        b = [list(r) + [""] * (n - len(r)) for r in b]
        if sum(1 for c in b[0] if str(c).strip()) <= 1 and len(b) == 1:
            st.caption(b[0][0])
            continue
        cab = [str(c) if str(c).strip() else " " * (i + 1) for i, c in enumerate(b[0])]
        corpo = []
        for r in b[1:]:
            linha = []
            for c, h in zip(r, cab):
                if isinstance(c, (int, float)):
                    if "R$" in h:
                        c = brl(c)
                    elif "Desconto" in h:
                        c = f"{c:.0%}"
                    else:
                        c = str(int(c)) if float(c).is_integer() else str(c)
                linha.append(c)
            corpo.append(linha)
        df = pd.DataFrame(corpo, columns=cab)
        df = df.loc[:, [c for c in df.columns if c.strip() or df[c].astype(str).str.strip().ne("").any()]]
        st.dataframe(df, hide_index=True, width='stretch')


# ---------- acesso: login Google (só os e-mails permitidos) ou senha ----------
def e_lista(x):
    if isinstance(x, str):
        x = [x]
    return [str(e).strip().lower() for e in x]


usa_google = "auth" in st.secrets
usa_senha = "senha_app" in st.secrets

if not (usa_google or usa_senha):
    st.error("Por segurança, o app só abre com acesso configurado. Coloque senha_app (ou o login Google) nos Secrets.")
    st.stop()

if usa_google:
    if not getattr(st.user, "is_logged_in", False):
        st.title("💰 Meu plano financeiro")
        st.button("Entrar com Google", on_click=st.login)
        st.stop()
    permitidos = e_lista(st.secrets.get("emails_permitidos", []))
    email = str(getattr(st.user, "email", "") or "").lower()
    if email not in permitidos or getattr(st.user, "email_verified", True) is False:
        st.error("Este e-mail não tem acesso ao app.")
        st.button("Sair", on_click=st.logout)
        st.stop()
    st.sidebar.write(email)
    st.sidebar.button("Sair", on_click=st.logout)
else:
    if st.session_state.get("ok") is not True:
        s = st.text_input("Senha", type="password")
        if s and hmac.compare_digest(s, str(st.secrets["senha_app"])):
            st.session_state["ok"] = True
            st.rerun()
        st.stop()

# ---------- conexão ----------
try:
    conectar()
except KeyError:
    st.error("Faltam os Secrets do app (sheet_id e gcp_service_account). Veja o LEIAME.")
    st.stop()
except Exception as e:  # noqa: BLE001
    st.error(f"Não consegui abrir a planilha. Confira se ela foi compartilhada com o e-mail da conta de serviço. Detalhe: {e}")
    st.stop()

st.title("💰 Meu plano financeiro")
if st.button("Recarregar da planilha"):
    limpar()
    st.rerun()

tab_plano, tab_gastos, tab_apos = st.tabs(["Plano", "Gastos", "Aposentadoria"])

# ---------- PLANO ----------
with tab_plano:
    investir = plano_valor("Investir por mês (2027)")
    if investir is not None:
        st.metric("Investir por mês em 2027", brl(investir))
    meta, guardado = plano_valor("Reserva de emergência"), plano_valor("Já guardado")
    if meta and guardado is not None:
        st.progress(min(1.0, guardado / meta), text=f"Reserva: {brl(guardado)} de {brl(meta)}")
    mostrar_aba("Plano")
    for aba in ["Fixos", "Anuais", "Dividas", "Patrimonio"]:
        with st.expander(aba.replace("Dividas", "Dívidas").replace("Patrimonio", "Patrimônio")):
            mostrar_aba(aba)
    st.caption("Para mudar esses valores, edite a planilha no Google Drive e clique em Recarregar.")

# ---------- GASTOS ----------
with tab_gastos:
    cfg = config()
    pct = num(cfg.get("parte_marido_pct"), 50)
    orc = num(cfg.get("orcamento_variavel"), 800)
    base = plano_valor("Investir por mês (2027)") or 3023.0
    hoje = date.today()

    with st.form("novo", clear_on_submit=True):
        c1, c2 = st.columns(2)
        d = c1.date_input("Data", hoje, format="DD/MM/YYYY")
        cat = c2.selectbox("Categoria", CATEGORIAS)
        v = st.number_input("Valor (R$)", min_value=0.0, step=1.0, format="%.2f")
        desc = st.text_input("Descrição")
        div = st.checkbox("Dividido com o marido")
        if st.form_submit_button("Lançar gasto") and v > 0:
            adicionar(d, cat, desc, v, div)
            st.success("Gasto lançado.")

    lanc = lancamentos()
    meses = sorted({x["data"].strftime("%Y-%m") for x in lanc} | {hoje.strftime("%Y-%m")}, reverse=True)
    mes = st.selectbox("Mês", meses, format_func=lambda m: f"{m[5:]}/{m[:4]}")
    do_mes = sorted([x for x in lanc if x["data"].strftime("%Y-%m") == mes], key=lambda x: x["data"], reverse=True)

    def meu(x):
        return x["valor"] * (1 - pct / 100) if x["dividido"] else x["valor"]

    gasto = sum(meu(x) for x in do_mes)
    ano, m = int(mes[:4]), int(mes[5:])
    atual = (hoje.year, hoje.month) == (ano, m)
    proj = gasto / hoje.day * calendar.monthrange(ano, m)[1] if atual and hoje.day else gasto
    st.metric("Gasto no mês (sua parte)", brl(gasto), delta=f"{brl(orc - gasto)} restantes", delta_color="normal")
    st.progress(min(1.0, gasto / orc) if orc else 1.0)
    if atual:
        st.caption(f"No ritmo atual o mês fecha em {brl(proj)}.")
    st.write(f"Para investir neste mês: **{brl(base + orc - max(gasto, proj))}** (plano: {brl(base)})")

    por_cat = {}
    for x in do_mes:
        por_cat[x["categoria"]] = por_cat.get(x["categoria"], 0) + meu(x)
    if por_cat:
        st.dataframe(pd.DataFrame({"Categoria": list(por_cat), "Valor": [brl(v) for v in por_cat.values()]}),
                     hide_index=True, width='stretch')

    divididos = [x for x in do_mes if x["dividido"]]
    st.subheader("A dividir no mês")
    if divididos:
        total = sum(x["valor"] for x in divididos)
        st.metric("A receber do marido", brl(total * pct / 100), delta=f"{pct:.0f}% de {brl(total)}", delta_color="off")
        texto = f"Gastos divididos {mes[5:]}/{mes[:4]}\n" + "\n".join(
            f"{x['data']:%d/%m} {x['descricao'] or x['categoria']}: {brl(x['valor'])}"
            for x in sorted(divididos, key=lambda x: x["data"])
        ) + f"\nTotal: {brl(total)}\nParte dele ({pct:.0f}%): {brl(total * pct / 100)}"
        st.code(texto, language=None)
    else:
        st.caption("Nenhum gasto dividido neste mês.")

    st.subheader("Lançamentos do mês")
    if not do_mes:
        st.caption("Nenhum gasto neste mês.")
    for x in do_mes:
        a, b, c = st.columns([5, 3, 1])
        a.write(f"{x['data']:%d/%m} · {x['categoria']}{' ⇄' if x['dividido'] else ''}\n\n{x['descricao']}")
        b.write(brl(x["valor"]))
        if c.button("🗑️", key=f"del{x['id']}"):
            apagar(x["id"])
            st.rerun()

    hist = {}
    for x in lanc:
        k = x["data"].strftime("%Y-%m")
        hist[k] = hist.get(k, 0) + meu(x)
    if hist:
        st.subheader("Histórico")
        ks = sorted(hist, reverse=True)
        st.dataframe(pd.DataFrame({"Mês": [f"{k[5:]}/{k[:4]}" for k in ks], "Gasto": [brl(hist[k]) for k in ks],
                                   "Sobra": [brl(orc - hist[k]) for k in ks]}), hide_index=True, width='stretch')

# ---------- APOSENTADORIA ----------
with tab_apos:
    cfg = config()
    st.caption("Valores de hoje, já descontada a inflação.")
    c1, c2 = st.columns(2)
    a0 = c1.number_input("Idade atual", 18, 90, int(num(cfg.get("idade_atual"), 38)))
    a1 = c2.number_input("Idade ao aposentar", 30, 90, int(num(cfg.get("idade_aposentadoria"), 60)))
    rd = c1.number_input("Renda desejada (R$/mês)", 0.0, step=100.0, value=num(cfg.get("renda_desejada"), 5589))
    ap = c2.number_input("Aporte mensal (R$)", 0.0, step=100.0, value=num(cfg.get("aporte_mensal"), 3500))
    p0 = c1.number_input("Patrimônio inicial (R$)", 0.0, step=1000.0, value=num(cfg.get("patrimonio_inicial"), 10000))
    rr = c2.number_input("Retorno real (% ao ano)", 0.0, 15.0, num(cfg.get("retorno_real_pct"), 4), step=0.5)
    rt = c1.number_input("Retirada (% ao ano)", 0.5, 15.0, num(cfg.get("retirada_pct"), 4), step=0.5)
    ins = c2.number_input("INSS estimado (R$/mês)", 0.0, step=100.0, value=num(cfg.get("inss_estimado"), 0))

    n = (a1 - a0) * 12
    if n <= 0:
        st.warning("A idade de aposentadoria precisa ser maior que a atual.")
    else:
        r = (1 + rr / 100) ** (1 / 12) - 1
        f = ((1 + r) ** n - 1) / r if r else n
        cresc = (1 + r) ** n
        w = rt / 100
        proj = ap * f + p0 * cresc
        renda = proj * w / 12 + ins
        precisa = max(0.0, rd - ins) * 12 / w
        aporte_nec = max(0.0, (precisa - p0 * cresc) / f)
        cov = renda / rd * 100 if rd else 0
        st.metric("Renda projetada", brl(renda) + "/mês", delta=f"{cov:.0f}% da meta", delta_color="normal" if cov >= 100 else "inverse")
        st.dataframe(pd.DataFrame({
            "Item": [f"Patrimônio projetado aos {a1}", "Patrimônio necessário", "Aporte mensal necessário", "Diferença para o seu aporte"],
            "Valor": [brl(proj), brl(precisa), brl(aporte_nec), brl(aporte_nec - ap)]}), hide_index=True, width='stretch')
        st.caption("Com essas premissas a meta é atingida." if cov >= 100 else
                   "Falta renda: aumente o aporte ou o prazo, ou conte com o INSS.")
    if st.button("Salvar essas premissas na planilha"):
        salvar_config({"idade_atual": a0, "idade_aposentadoria": a1, "renda_desejada": rd, "aporte_mensal": ap,
                       "patrimonio_inicial": p0, "retorno_real_pct": rr, "retirada_pct": rt, "inss_estimado": ins})
        st.success("Premissas salvas na aba Config.")
