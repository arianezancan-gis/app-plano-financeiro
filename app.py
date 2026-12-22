import calendar
import hmac
import time
from datetime import date, timedelta

import gspread
import pandas as pd
import streamlit as st
from gspread.utils import ValueRenderOption

st.set_page_config(page_title="Meu dinheiro", page_icon="💰", layout="centered")

CATEGORIAS = ["Combustível", "Lazer e restaurantes", "Saúde", "Compras e roupas", "Casa", "Presentes", "Outros", "Férias"]
GUARDEI = "Guardei"
FERIAS = "Férias"
MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
VERDE, AMBAR, VERM = "#0f766e", "#b45309", "#b42318"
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


@st.cache_data(ttl=10, show_spinner=False)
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
        st.title("💰 Meu dinheiro")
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


def valor_linha(aba, prefixo, col):
    for r in ler(aba):
        if r and str(r[0]).startswith(prefixo) and len(r) > col and isinstance(r[col], (int, float)):
            return float(r[col])
    return None


def cartao(cor, titulo, valor, sub):
    st.markdown(
        f"<div style='background:{cor};color:#fff;border-radius:18px;padding:22px 16px;text-align:center'>"
        f"<div style='font-size:1rem;opacity:.92'>{titulo}</div>"
        f"<div style='font-size:2.8rem;font-weight:700;line-height:1.25'>{valor}</div>"
        f"<div style='font-size:.95rem;opacity:.95'>{sub}</div></div>",
        unsafe_allow_html=True)


def envelope(emoji, nome, valor, texto, prog=None):
    with st.container(border=True):
        a, b = st.columns([3, 2])
        a.markdown(f"**{emoji} {nome}**")
        b.markdown(f"<div style='text-align:right;font-weight:600'>{brl(valor)}</div>", unsafe_allow_html=True)
        if prog is not None:
            st.progress(min(1.0, max(0.0, prog)))
        st.caption(texto)


# ---------- dados do mês ----------
cfg = config()
orc = num(cfg.get("orcamento_variavel"), 800)
pct = num(cfg.get("parte_marido_pct"), 50)
hoje = date.today()
lanc = lancamentos()
dim = calendar.monthrange(hoje.year, hoje.month)[1]
dias_rest = dim - hoje.day + 1


def meu(x):
    return x["valor"] * (1 - pct / 100) if x["dividido"] else x["valor"]


do_mes = sorted([x for x in lanc if (x["data"].year, x["data"].month) == (hoje.year, hoje.month)],
                key=lambda x: x["data"], reverse=True)
gastos = [x for x in do_mes if x["categoria"] not in (GUARDEI, FERIAS)]
orc_ferias = num(cfg.get("orcamento_ferias_ano"), 3000)
ferias_ano = sum(meu(x) for x in lanc if x["categoria"] == FERIAS and x["data"].year == hoje.year)
aportes = [x for x in do_mes if x["categoria"] == GUARDEI]
gasto = sum(meu(x) for x in gastos)
guardado = sum(x["valor"] for x in aportes)
restante = orc - gasto
investir_plano = plano_valor("Investir por mês (2027)") or 0.0

if st.session_state.get("aviso"):
    st.toast(st.session_state.pop("aviso"))

topo = st.columns([6, 1])
topo[0].caption(f"{MESES[hoje.month - 1].capitalize()} de {hoje.year}")
if topo[1].button("🔄", help="Atualizar com a planilha"):
    limpar()
    st.rerun()

tab_hoje, tab_plano, tab_apos = st.tabs(["Hoje", "Meu plano", "Aposentadoria"])

# ================= HOJE =================
with tab_hoje:
    if gasto > orc:
        cartao(VERM, "Orçamento do mês estourado", brl(gasto - orc) + " acima",
               "O que passar do orçamento sai do que você ia investir.")
    else:
        ritmo_ok = (gasto / orc if orc else 1) <= hoje.day / dim + 0.10
        cartao(VERDE if ritmo_ok else AMBAR, "Você ainda pode gastar", brl(restante),
               f"≈ {brl(restante / dias_rest)} por dia até o fim do mês ({dias_rest} dias)")
        if not ritmo_ok:
            st.caption("⚠️ Você está gastando mais rápido do que o mês anda. Vá com calma.")
    st.progress(min(1.0, gasto / orc) if orc else 1.0, text=f"Gastei {brl(gasto)} de {brl(orc)}")
    if hoje.day >= 7 and gasto > 0:
        st.caption(f"No ritmo atual, o mês fecha em {brl(gasto / hoje.day * dim)}.")

    st.subheader("Lançar um gasto")
    with st.form("novo", clear_on_submit=True):
        c1, c2 = st.columns(2)
        v = c1.number_input("Valor (R$)", min_value=0.0, step=5.0, format="%.2f")
        cat = c2.selectbox("Categoria", CATEGORIAS)
        desc = st.text_input("O que foi? (opcional)")
        div = st.checkbox(f"Dividir com o marido ({pct:.0f}% dele)")
        d = st.date_input("Data", hoje, format="DD/MM/YYYY")
        st.caption("Gastos de viagem e passeio: use a categoria Férias. Eles saem da verba de férias do ano, não dos R$ 800.")
        if st.form_submit_button("Lançar", type="primary", width='stretch') and v > 0:
            adicionar(d, cat, desc, v, div)
            st.session_state["aviso"] = f"Lançado: {brl(v)}"
            st.rerun()

    st.subheader("Como está o seu mês")
    envelope("🛒", "Gastos do dia a dia", orc, f"Gastei {brl(gasto)} · restam {brl(max(restante, 0))}",
             gasto / orc if orc else 1)
    envelope("📈", "Investir", investir_plano,
             f"Guardei {brl(guardado)} neste mês" if guardado else "Ainda não registrei o que guardei neste mês",
             guardado / investir_plano if investir_plano else None)
    envelope("🏖️", "Férias do ano", orc_ferias,
             f"Gastei {brl(ferias_ano)} em {hoje.year} · restam {brl(max(orc_ferias - ferias_ano, 0))}",
             ferias_ano / orc_ferias if orc_ferias else None)
    with st.expander("Registrar que guardei dinheiro"):
        g = st.number_input("Quanto guardei (R$)", min_value=0.0, step=50.0, format="%.2f", key="g")
        if st.button("Registrar aporte") and g > 0:
            adicionar(hoje, GUARDEI, "Aporte", g, False)
            st.session_state["aviso"] = f"Registrado: {brl(g)} guardados"
            st.rerun()
    fixos, anuais, dividas = plano_valor("Fixos mensais"), plano_valor("Anuais"), plano_valor("Dívidas em 2027")
    if fixos is not None:
        envelope("🏠", "Contas fixas", fixos, "Água, luz, internet, faxina, assinaturas. Já previstas.")
    if anuais is not None:
        envelope("🗓️", "Anuais (IPTU, IPVA, carro)", anuais, "Separe todo mês nos cofrinhos.")
    if dividas is not None:
        envelope("💳", "Dívidas (Nubank + PicPay)", dividas, "Parcelas fixas a partir de 2027.")

    divididos = [x for x in gastos if x["dividido"]]
    if divididos:
        total = sum(x["valor"] for x in divididos)
        st.subheader("A receber do marido")
        st.metric("Este mês", brl(total * pct / 100), delta=f"{pct:.0f}% de {brl(total)}", delta_color="off")
        with st.expander("Ver lista para enviar"):
            texto = f"Gastos divididos {hoje.month:02d}/{hoje.year}\n" + "\n".join(
                f"{x['data']:%d/%m} {x['descricao'] or x['categoria']}: {brl(x['valor'])}"
                for x in sorted(divididos, key=lambda x: x["data"])
            ) + f"\nTotal: {brl(total)}\nParte dele ({pct:.0f}%): {brl(total * pct / 100)}"
            st.code(texto, language=None)

    with st.expander(f"Lançamentos do mês ({len(do_mes)})"):
        if not do_mes:
            st.caption("Nada lançado ainda.")
        for x in do_mes:
            a, b, c = st.columns([5, 3, 1])
            marca = "💰 " if x["categoria"] == GUARDEI else ""
            a.write(f"{x['data']:%d/%m} · {marca}{x['categoria']}{' ⇄' if x['dividido'] else ''}\n\n{x['descricao']}")
            b.write(brl(x["valor"]))
            if c.button("🗑️", key=f"del{x['id']}"):
                apagar(x["id"])
                st.rerun()

# ================= MEU PLANO =================
with tab_plano:
    prezo = 0.0   # CDBs sem liquidez
    liquido = 0.0
    for r in ler("Patrimonio"):
        if r and len(r) > 2 and isinstance(r[2], (int, float)):
            nome = str(r[0])
            if nome.startswith("Total") or nome.startswith("Cofrinhos"):
                break
            if nome.upper().startswith("CDB"):
                prezo += float(r[2])
            else:
                liquido += float(r[2])
    fundo = valor_linha("Dividas", "Total Ipanema", 3) or 0.0
    meta_pat = num(cfg.get("meta_patrimonio"), 50000)
    meses_res = num(cfg.get("reserva_meses"), 6)
    custo_mes = (plano_valor("Fixos mensais") or 0) + (plano_valor("Anuais") or 0) + orc
    res_full = meses_res * custo_mes
    separa = st.toggle("Depois da reserva, juntar para quitar a Ipanema",
                       value=str(cfg.get("reservar_ipanema", "sim")).lower() != "nao")
    if separa != (str(cfg.get("reservar_ipanema", "sim")).lower() != "nao"):
        salvar_config({"reservar_ipanema": "sim" if separa else "nao"})
        st.rerun()
    fundo_ef = fundo if separa else 0.0

    a1 = min(max(liquido, 0.0), res_full)          # 1. reserva
    a2 = min(max(liquido - a1, 0.0), fundo_ef)     # 2. Ipanema, só depois da reserva
    sobra = max(liquido - a1 - a2, 0.0)

    c1_, c2_ = st.columns(2)
    c1_.metric("Dinheiro disponível", brl(liquido))
    c2_.metric("Preso em CDBs", brl(prezo))
    st.caption("Ordem: 1) reserva de emergência completa, 2) quitar a Ipanema, 3) rumo à meta. "
               "Os CDBs não têm liquidez, então não contam na reserva.")
    st.write(f"**1. Reserva de emergência ({meses_res:.0f} meses de gastos)**: {brl(a1)} de {brl(res_full)}")
    st.progress(min(1.0, a1 / res_full) if res_full else 0.0)
    if separa:
        st.write(f"**2. Quitar a Ipanema (com desconto)**: {brl(a2)} de {brl(fundo_ef)}")
        st.progress(min(1.0, a2 / fundo_ef) if fundo_ef else 0.0)
    st.write(f"**3. Rumo aos {brl(meta_pat)}**: {brl(sobra + prezo)} (inclui os CDBs)")
    st.progress(min(1.0, (sobra + prezo) / meta_pat) if meta_pat else 0.0)
    if investir_plano:
        falta1 = max(res_full - a1, 0)
        if falta1 > 0:
            st.caption(f"Para completar a reserva faltam {brl(falta1)}: cerca de {int(-(-falta1 // investir_plano))} meses guardando "
                       f"{brl(investir_plano)} por mês. Em jan/27 a fatura do cartão e o Inter reduzem esse valor.")
        elif separa and fundo_ef - a2 > 0:
            falta2 = fundo_ef - a2
            st.caption(f"Reserva completa. Para a Ipanema faltam {brl(falta2)}: cerca de {int(-(-falta2 // investir_plano))} meses.")

    st.subheader("Mês a mês")
    meses = {}
    for x in lanc:
        k = x["data"].strftime("%Y-%m")
        g_, s_, f_ = meses.get(k, (0.0, 0.0, 0.0))
        if x["categoria"] == GUARDEI:
            s_ += x["valor"]
        elif x["categoria"] == FERIAS:
            f_ += meu(x)
        else:
            g_ += meu(x)
        meses[k] = (g_, s_, f_)
    if meses:
        ks = sorted(meses, reverse=True)
        st.dataframe(pd.DataFrame({"Mês": [f"{k[5:]}/{k[:4]}" for k in ks],
                                   "Gastei": [brl(meses[k][0]) for k in ks],
                                   "Sobrou do orçamento": [brl(orc - meses[k][0]) for k in ks],
                                   "Férias": [brl(meses[k][2]) for k in ks],
                                   "Guardei": [brl(meses[k][1]) for k in ks]}),
                     hide_index=True, width="stretch")
    for aba, rot in [("Fixos", "Contas fixas"), ("Anuais", "Gastos anuais"), ("Dividas", "Dívidas"), ("Patrimonio", "Onde está o dinheiro")]:
        with st.expander(rot):
            mostrar_aba(aba)
    st.caption("Para mudar valores, edite a planilha no Google Drive e toque em 🔄.")

# ================= APOSENTADORIA =================
with tab_apos:
    st.caption("Em valores de hoje, já descontada a inflação.")
    c1, c2 = st.columns(2)
    a1 = c1.number_input("Quero me aposentar aos", 40, 90, int(num(cfg.get("idade_aposentadoria"), 60)))
    ap = c2.number_input("Aporte por mês (R$)", 0.0, step=100.0, value=num(cfg.get("aporte_mensal"), 3500))
    rd = st.number_input("Renda mensal desejada (R$)", 0.0, step=100.0, value=num(cfg.get("renda_desejada"), 5589))
    with st.expander("Ajustar outras premissas"):
        a0 = st.number_input("Idade atual", 18, 90, int(num(cfg.get("idade_atual"), 38)))
        p0 = st.number_input("Patrimônio inicial (R$)", 0.0, step=1000.0, value=num(cfg.get("patrimonio_inicial"), 10000))
        rr = st.number_input("Retorno real (% ao ano)", 0.0, 15.0, num(cfg.get("retorno_real_pct"), 4), step=0.5)
        rt = st.number_input("Retirada (% ao ano)", 0.5, 15.0, num(cfg.get("retirada_pct"), 4), step=0.5)
        ins = st.number_input("INSS estimado (R$/mês)", 0.0, step=100.0, value=num(cfg.get("inss_estimado"), 0))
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
        cartao(VERDE if cov >= 100 else AMBAR, f"Renda aos {a1} anos", brl(renda) + "/mês",
               f"{cov:.0f}% da meta de {brl(rd)}")
        st.write(f"Patrimônio projetado: **{brl(proj)}** · necessário: **{brl(precisa)}**")
        st.write(f"Para atingir a meta, o aporte seria de **{brl(aporte_nec)}** por mês.")
    if st.button("Salvar essas premissas na planilha"):
        salvar_config({"idade_atual": a0, "idade_aposentadoria": a1, "renda_desejada": rd, "aporte_mensal": ap,
                       "patrimonio_inicial": p0, "retorno_real_pct": rr, "retirada_pct": rt, "inss_estimado": ins})
        st.success("Premissas salvas na aba Config.")
