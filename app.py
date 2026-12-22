import calendar
import hmac
import html
import re
import time
from datetime import date, timedelta

import gspread
import pandas as pd
import streamlit as st
from gspread.utils import ValueRenderOption

st.set_page_config(page_title="Meu dinheiro", page_icon="💰", layout="centered")

CATEGORIAS = ["Combustível", "Lazer e restaurantes", "Saúde", "Compras e roupas", "Casa", "Presentes", "Outros", "Férias", "Faxina", "Contas fixas", "Reforma"]
GUARDEI = "Guardei"
FERIAS = "Férias"
REEMBOLSO = "Recebi do marido"
FATURA = "Paguei a fatura"
EXISTENTE = "Fatura que já existe"  # a data do lançamento é o vencimento
PAGAMENTOS = ["Pix ou débito", "Cartão Inter", "Cartão Mercado Pago"]
CARTOES = PAGAMENTOS[1:]
EXTRAS = ("Faxina", "Contas fixas", "Reforma")
FORA = (GUARDEI, FERIAS, REEMBOLSO, FATURA, EXISTENTE) + EXTRAS  # não entram nos R$ 800 do dia a dia
MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
VERDE, AMBAR, VERM = "linear-gradient(135deg,#0f766e,#0d9488)", "linear-gradient(135deg,#b45309,#d97706)", "linear-gradient(135deg,#b42318,#dc2626)"
C_FIXO, C_ANUAL, C_DIA, C_DIVIDA, C_INVEST, C_FERIAS = "#64748b", "#94a3b8", "#f59e0b", "#ef4444", "#0f766e", "#0ea5e9"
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
    for n_linha, r in enumerate(ler("Lancamentos")[1:], 2):
        r = list(r) + [""] * (8 - len(r))
        if str(r[0]).strip() == "":
            continue
        d = para_data(r[1])
        if d is None:
            continue
        itens.append({"id": id_norm(r[0]), "linha": n_linha, "data": d, "categoria": r[2], "descricao": r[3],
                      "valor": num(r[4]), "dividido": str(r[5]).strip().lower() == "sim",
                      "pag": str(r[7]).strip() or PAGAMENTOS[0]})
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


def adicionar(d, cat, desc, valor, dividido, pag=PAGAMENTOS[0]):
    ws = conectar().worksheet("Lancamentos")
    ws.append_row([int(time.time() * 1000), d.isoformat(), cat, desc, float(valor),
                   "sim" if dividido else "nao", "Ariane", pag], value_input_option="RAW")
    limpar()


def adicionar_varios(linhas):
    """linhas: lista de (data, categoria, descricao, valor, dividido, pagamento). Uma única chamada à planilha."""
    base = int(time.time() * 1000)
    valores = [[base + i, d.isoformat(), c, desc, float(v), "sim" if dv else "nao", "Ariane", pag]
               for i, (d, c, desc, v, dv, pag) in enumerate(linhas)]
    if valores:
        conectar().worksheet("Lancamentos").append_rows(valores, value_input_option="RAW")
    limpar()


def parse_valor(t):
    t = t.replace("R$", "").strip()
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return None


def parse_lista(texto):
    """Cada linha: descrição e valor no fim ('Gasolina 150,00'). Linhas sem valor (títulos) são ignoradas."""
    saida = []
    for ln in texto.splitlines():
        m = re.match(r"^(.*?)[\s:\-–]*(?:R\$\s*)?(\d[\d.,]*)\s*$", ln.strip())
        if not m or not m.group(1).strip():
            continue
        v = parse_valor(m.group(2))
        if v:
            saida.append((m.group(1).strip(), v))
    return saida


PALAVRAS = [
    ("Combustível", ("gasolina", "combust", "etanol", "diesel", "posto", "pedágio", "pedagio", "estacionamento")),
    ("Faxina", ("faxina", "diarista")),
    ("Reforma", ("pedreiro", "cassol", "obra", "tinta", "cimento", "reforma", "encanador", "eletricista", "material")),
    ("Saúde", ("farmácia", "farmacia", "remédio", "remedio", "consulta", "dentista", "exame", "médico", "medico")),
    ("Lazer e restaurantes", ("restaurante", "lanche", "pizza", "ifood", "cinema", "café", "cafe", "bar", "sorvete")),
    ("Presentes", ("presente",)),
    ("Compras e roupas", ("roupa", "sapato", "tênis", "tenis", "blusa", "calça", "calca")),
]


def categoria_auto(desc):
    d = desc.lower()
    for cat, chaves in PALAVRAS:
        if any(c in d for c in chaves):
            return cat
    return "Outros"


def apagar(linha, id_):
    """Apaga pela posição da linha (os ids podem se repetir se colados à mão)."""
    ws = conectar().worksheet("Lancamentos")
    r = ws.row_values(linha, value_render_option=UNF)
    if r and id_norm(r[0]) == id_:
        ws.delete_rows(linha)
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


def valor_linha(aba, prefixo, col):
    for r in ler(aba):
        if r and str(r[0]).startswith(prefixo) and len(r) > col and isinstance(r[col], (int, float)):
            return float(r[col])
    return None



def esc(x):
    return html.escape(str(x))


def mes_ano(d):
    return f"{MESES[d.month - 1][:3]}/{d.year}"


def somar_meses(d, n):
    m = d.month - 1 + n
    return date(d.year + m // 12, m % 12 + 1, 1)


CSS = """<style>
#MainMenu, footer {visibility:hidden}
.block-container{padding-top:3.6rem;padding-bottom:5rem;max-width:560px}
.card{background:#fff;color:#1f2937;border-radius:20px;padding:16px 18px;box-shadow:0 1px 4px rgba(15,23,42,.12);margin:0 0 14px 0}
.card h4{margin:0 0 6px 0;padding:0;font-size:1.02rem;color:#111827}
.hero{border-radius:24px;padding:22px 20px 18px;color:#fff;margin:0 0 14px 0;box-shadow:0 2px 8px rgba(15,23,42,.18)}
.hero .dt{font-size:.78rem;letter-spacing:.04em;text-transform:uppercase;opacity:.8;margin-bottom:6px}
.hero .t{font-size:.98rem;opacity:.95}
.hero .v{font-size:3.1rem;font-weight:800;line-height:1.1;margin:2px 0 2px 0}
.hero .s{font-size:1rem;opacity:.97}
.hero .foot{font-size:.82rem;opacity:.9;margin-top:10px}
.htrack{position:relative;height:12px;background:rgba(255,255,255,.30);border-radius:8px;margin-top:16px}
.hfill{height:12px;border-radius:8px;background:#fff}
.mark{position:absolute;top:-5px;width:3px;height:22px;background:rgba(0,0,0,.55);border-radius:2px}
.track{height:10px;background:#e5e7eb;border-radius:6px;margin-top:6px;overflow:hidden}
.fill{height:10px;border-radius:6px}
.row{padding:9px 0;border-top:1px solid #f1f5f9}
.row:first-of-type{border-top:none}
.rt{display:flex;align-items:center;gap:8px;font-size:.98rem;color:#1f2937}
.rt b{margin-left:auto;font-weight:700;color:#111827}
.dot{width:10px;height:10px;border-radius:50%;display:inline-block;flex:none}
.sub{font-size:.8rem;color:#6b7280;margin-top:3px}
.stack{display:flex;height:16px;border-radius:8px;overflow:hidden;margin:2px 0 8px 0}
.big{font-size:2.1rem;font-weight:800;color:#111827;line-height:1.15}
.step{display:flex;gap:14px;padding:12px 0;border-top:1px solid #f1f5f9}
.step:first-of-type{border-top:none}
.circ{flex:none;width:34px;height:34px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-weight:800;color:#fff;font-size:1rem}
.stp{flex:1;min-width:0}
.stp .nm{font-weight:700;color:#111827;font-size:1.02rem}
.stp .vl{font-size:.92rem;color:#374151;margin-top:2px}
.sec{font-size:1.05rem;font-weight:700;margin:6px 0 8px 2px}
button[kind="primary"],button[data-testid="stBaseButton-primary"],button[data-testid="stBaseButton-primaryFormSubmit"]{background:#0f766e !important;border-color:#0f766e !important;color:#fff !important}
button[data-testid="stBaseButton-primary"]:hover,button[data-testid="stBaseButton-primaryFormSubmit"]:hover{background:#0d9488 !important;border-color:#0d9488 !important}
button[data-testid="stBaseButton-secondary"],button[data-testid="stBaseButton-secondaryFormSubmit"]{border-radius:12px;min-height:3rem}
button[data-testid="stBaseButton-primary"],button[data-testid="stBaseButton-primaryFormSubmit"]{border-radius:12px;min-height:3rem;font-weight:700}
[data-testid="stCheckbox"][data-selected="true"] label>div:first-of-type{background:#0f766e !important}
div[data-baseweb="tab-highlight"]{background:#0f766e !important}
[role="tab"][aria-selected="true"] p,button[role="tab"][aria-selected="true"]{color:#14b8a6 !important;font-weight:700}
[role="tab"][aria-selected="true"]>div:last-child:empty{background:#14b8a6 !important}
div[data-testid="stHorizontalBlock"]{flex-direction:row !important;flex-wrap:nowrap !important;gap:.6rem}
div[data-testid="stHorizontalBlock"]>div[data-testid="stColumn"]{min-width:0 !important}
</style>"""
st.markdown(CSS, unsafe_allow_html=True)


def linha(cor, nome, valor_txt, prog=None, sub=""):
    barra = ""
    if prog is not None:
        barra = f"<div class='track'><div class='fill' style='width:{min(100, max(0, prog * 100)):.0f}%;background:{cor}'></div></div>"
    sub_html = f"<div class='sub'>{esc(sub)}</div>" if sub else ""
    return (f"<div class='row'><div class='rt'><span class='dot' style='background:{cor}'></span>{esc(nome)}"
            f"<b>{esc(valor_txt)}</b></div>{barra}{sub_html}</div>")


def cartao_html(titulo, corpo):
    st.markdown(f"<div class='card'><h4>{esc(titulo)}</h4>{corpo}</div>", unsafe_allow_html=True)


def hero(cor, titulo, valor, sub, prog, marca, rodape, topo=""):
    p = min(100, max(0, prog * 100))
    st.markdown(
        f"<div class='hero' style='background:{cor}'><div class='dt'>{esc(topo)}</div><div class='t'>{esc(titulo)}</div><div class='v'>{esc(valor)}</div>"
        f"<div class='s'>{esc(sub)}</div><div class='htrack'><div class='hfill' style='width:{p:.0f}%'></div>"
        f"<div class='mark' style='left:{min(100, max(0, marca * 100)):.0f}%'></div></div>"
        f"<div class='foot'>{esc(rodape)}</div></div>", unsafe_allow_html=True)


# ---------- dados do mês ----------
cfg = config()
orc = num(cfg.get("orcamento_variavel"), 800)
pct = num(cfg.get("parte_marido_pct"), 50)
hoje = date.today()
lanc = lancamentos()
dim = calendar.monthrange(hoje.year, hoje.month)[1]
dias_rest = dim - hoje.day + 1
frac_mes = hoje.day / dim


def meu(x):
    return x["valor"] * (1 - pct / 100) if x["dividido"] else x["valor"]


do_mes = sorted([x for x in lanc if (x["data"].year, x["data"].month) == (hoje.year, hoje.month)],
                key=lambda x: (x["data"], x["id"]), reverse=True)
gastos = [x for x in do_mes if x["categoria"] not in FORA]
orc_ferias = num(cfg.get("orcamento_ferias_ano"), 3000)
ferias_ano = sum(meu(x) for x in lanc if x["categoria"] == FERIAS and x["data"].year == hoje.year)
aportes = [x for x in do_mes if x["categoria"] == GUARDEI]
fora_cat = {}
for x in do_mes:
    if x["categoria"] in EXTRAS:
        fora_cat[x["categoria"]] = fora_cat.get(x["categoria"], 0.0) + meu(x)
gasto = sum(meu(x) for x in gastos)
guardado = sum(x["valor"] for x in aportes)
restante = orc - gasto
investir_plano = plano_valor("Investir por mês (2027)") or 0.0
divididos = [x for x in do_mes if x["dividido"] and x["categoria"] not in (GUARDEI, REEMBOLSO)]
total_dele = sum(x["valor"] * pct / 100 for x in lanc if x["dividido"] and x["categoria"] not in (GUARDEI, REEMBOLSO))
recebido = sum(x["valor"] for x in lanc if x["categoria"] == REEMBOLSO)
saldo_marido = total_dele - recebido
mes_dele = sum(x["valor"] * pct / 100 for x in divididos)
def cartao_dias(cartao):
    k = "inter" if "Inter" in cartao else "mp"
    return int(num(cfg.get(f"{k}_fecha"), 11)), int(num(cfg.get(f"{k}_vence"), 18))


def vencimento(cartao, d, categoria=""):
    """Compras a partir do dia do fechamento entram na fatura seguinte."""
    if categoria == EXISTENTE:
        return d
    fecha, vence = cartao_dias(cartao)
    y, m = d.year, d.month
    if d.day >= fecha:
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    if vence <= fecha:
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return date(y, m, min(vence, calendar.monthrange(y, m)[1]))


def faturas_abertas(cartao):
    por = {}
    for x in lanc:
        if x["pag"] == cartao and x["categoria"] not in (FATURA, GUARDEI, REEMBOLSO):
            v = vencimento(cartao, x["data"], x["categoria"])
            por[v] = por.get(v, 0.0) + x["valor"]
    pago = sum(x["valor"] for x in lanc if x["categoria"] == FATURA and x["pag"] == cartao)
    for v in sorted(por):
        t = min(por[v], pago)
        por[v] -= t
        pago -= t
    return {v: a for v, a in sorted(por.items()) if a > 0.005}


abertas = {c: faturas_abertas(c) for c in CARTOES}
PRAZO_SEPARAR = 35  # dias: o que vence depois disso sai do salário do mês
cartao_pendente = sum(a for f in abertas.values() for v, a in f.items() if (v - hoje).days <= PRAZO_SEPARAR)
cartao_futuro = sum(a for f in abertas.values() for v, a in f.items() if (v - hoje).days > PRAZO_SEPARAR)
faxina_pago = sum(x["valor"] for x in do_mes if x["categoria"] == "Faxina")
faxina_total = num(cfg.get("faxina_mensal"), 600)
fixos = plano_valor("Fixos mensais")
anuais = plano_valor("Anuais")
dividas_mes = plano_valor("Dívidas em 2027")
salario = plano_valor("Líquido estimado")

if st.session_state.get("aviso"):
    st.toast(st.session_state.pop("aviso"))


# ---------- janelas de lançamento ----------
@st.dialog("Lançar gastos")
def dialogo_gasto():
    t1, t2 = st.tabs(["Um gasto", "Vários de uma vez"])
    with t1:
        with st.form("form_gasto", border=False):
            v = st.number_input("Quanto foi? (R$)", min_value=0.0, step=1.0, format="%.2f")
            cat = st.pills("Em quê?", CATEGORIAS, selection_mode="single")
            pag = st.pills("Como pagou?", PAGAMENTOS, selection_mode="single", default=PAGAMENTOS[0])
            desc = st.text_input("Detalhe (opcional)", placeholder="ex.: presente da mãe")
            div = st.toggle(f"Dividir com o marido ({pct:.0f}% dele)")
            with st.expander("Foi em outro dia?"):
                d = st.date_input("Data", hoje, format="DD/MM/YYYY")
            ok = st.form_submit_button("Salvar gasto", type="primary", width="stretch")
        if ok:
            if v <= 0:
                st.error("Digite o valor do gasto.")
            elif not cat:
                st.error("Escolha em quê foi o gasto.")
            else:
                adicionar(d, cat, desc, v, div, pag or PAGAMENTOS[0])
                st.session_state["aviso"] = f"Gasto de {brl(v)} salvo"
                st.rerun()
    with t2:
        st.caption("Cole a lista do WhatsApp ou das suas notas: uma linha por gasto, com o valor no fim (ex.: Gasolina 150,00).")
        texto = st.text_area("Lista", height=140, key="lote_txt", placeholder="Gasolina 150,00\nPedágio 20\nFaxina 150")
        c1, c2 = st.columns(2)
        pag_l = c1.selectbox("Como pagou?", PAGAMENTOS, key="lote_pag")
        div_l = c2.toggle("Dividir", key="lote_div")
        d_l = st.date_input("Data", hoje, format="DD/MM/YYYY", key="lote_data")
        if st.button("Conferir lista", key="lote_conf"):
            itens_l = parse_lista(texto)
            st.session_state["lote_df"] = pd.DataFrame(
                [{"Descrição": n, "Valor": v, "Categoria": categoria_auto(n), "Dividir": div_l} for n, v in itens_l],
                columns=["Descrição", "Valor", "Categoria", "Dividir"])
            if not itens_l:
                st.warning("Não encontrei nenhum gasto com valor nessa lista.")
        df_l = st.session_state.get("lote_df")
        if df_l is not None and len(df_l):
            st.caption("Confira, corrija a categoria se precisar e salve. Para tirar uma linha, selecione e apague.")
            ed = st.data_editor(df_l, num_rows="dynamic", hide_index=True, width="stretch", key="lote_ed",
                                column_config={"Valor": st.column_config.NumberColumn("Valor", format="R$ %.2f", min_value=0.0),
                                               "Categoria": st.column_config.SelectboxColumn("Categoria", options=CATEGORIAS, required=True),
                                               "Dividir": st.column_config.CheckboxColumn("Dividir")})
            validas = [r for r in ed.to_dict("records") if r.get("Valor") and r.get("Categoria")]
            total_l = sum(r["Valor"] for r in validas)
            st.write(f"**{len(validas)} gastos · {brl(total_l)}**")
            if st.button(f"Salvar {len(validas)} gastos", type="primary", width="stretch", key="lote_save") and validas:
                adicionar_varios([(d_l, r["Categoria"], str(r.get("Descrição") or ""), r["Valor"], bool(r.get("Dividir")), pag_l) for r in validas])
                st.session_state.pop("lote_df", None)
                st.session_state["aviso"] = f"{len(validas)} gastos salvos ({brl(total_l)})"
                st.rerun()


@st.dialog("Guardei dinheiro")
def dialogo_guardei():
    st.caption("Registre o que você investiu ou separou este mês.")
    with st.form("form_guardei", border=False):
        g = st.number_input("Quanto guardou? (R$)", min_value=0.0, step=50.0, format="%.2f")
        ok = st.form_submit_button("Salvar", type="primary", width="stretch")
    if ok:
        if g <= 0:
            st.error("Digite o valor.")
        else:
            adicionar(hoje, GUARDEI, "Aporte", g, False)
            st.session_state["aviso"] = f"{brl(g)} guardados"
            st.rerun()


@st.dialog("Seu marido te pagou")
def dialogo_reembolso():
    st.caption("Registre o que ele devolveu. O saldo que ele te deve diminui.")
    with st.form("form_reemb", border=False):
        g = st.number_input("Quanto ele pagou? (R$)", min_value=0.0, step=10.0, value=max(round(saldo_marido, 2), 0.0), format="%.2f")
        ok = st.form_submit_button("Salvar", type="primary", width="stretch")
    if ok:
        if g <= 0:
            st.error("Digite o valor.")
        else:
            adicionar(hoje, REEMBOLSO, "Reembolso", g, False)
            st.session_state["aviso"] = f"{brl(g)} recebidos do marido"
            st.rerun()


@st.dialog("Faturas do cartão")
def dialogo_fatura():
    t1, t2 = st.tabs(["Paguei uma fatura", "Adicionar fatura que já existe"])
    with t1:
        st.caption("Registre quando a fatura sair da sua conta. O valor a separar daquele cartão diminui.")
        with st.form("form_fatura", border=False):
            cartao_ = st.pills("Qual cartão?", CARTOES, selection_mode="single", default=CARTOES[0], key="pg_c")
            v = st.number_input("Quanto pagou? (R$)", min_value=0.0, step=10.0, format="%.2f", key="pg_v")
            ok = st.form_submit_button("Salvar pagamento", type="primary", width="stretch")
        if ok:
            if v <= 0 or not cartao_:
                st.error("Escolha o cartão e digite o valor.")
            else:
                adicionar(hoje, FATURA, "Fatura paga", v, False, cartao_)
                st.session_state["aviso"] = f"Fatura de {brl(v)} registrada"
                st.rerun()
    with t2:
        st.caption("Tudo o que já está nos cartões e não foi lançado aqui: faturas fechadas, parcelas e compras antigas. "
                   "Corrija os valores, adicione ou apague linhas e salve. Se já adicionou alguma, apague a linha para não duplicar.")
        if "fat_df" not in st.session_state:
            st.session_state["fat_df"] = pd.DataFrame([
                {"Cartão": "Cartão Inter", "Vence em": date(2027, 1, 18), "Valor": 769.75, "Descrição": "Fatura Inter de janeiro"},
                {"Cartão": "Cartão Mercado Pago", "Vence em": date(2027, 1, 18), "Valor": 620.88, "Descrição": "Fatura Mercado Pago de janeiro"},
                {"Cartão": "Cartão Inter", "Vence em": date(2027, 2, 18), "Valor": 338.50, "Descrição": "Parcelas Inter (fev)"},
                {"Cartão": "Cartão Inter", "Vence em": date(2027, 3, 18), "Valor": 338.50, "Descrição": "Parcelas Inter (mar)"},
            ])
        ed2 = st.data_editor(st.session_state["fat_df"], num_rows="dynamic", hide_index=True, width="stretch", key="fat_ed",
                             column_config={"Cartão": st.column_config.SelectboxColumn("Cartão", options=CARTOES, required=True),
                                            "Vence em": st.column_config.DateColumn("Vence em", format="DD/MM/YYYY", required=True),
                                            "Valor": st.column_config.NumberColumn("Valor", format="R$ %.2f", min_value=0.0)})
        validas2 = [r for r in ed2.to_dict("records") if r.get("Valor") and r.get("Cartão") and r.get("Vence em")]
        st.write(f"**{len(validas2)} linhas · {brl(sum(r['Valor'] for r in validas2))}**")
        if st.button("Salvar faturas", type="primary", width="stretch", key="fat_save") and validas2:
            adicionar_varios([(pd.Timestamp(r["Vence em"]).date(), EXISTENTE, str(r.get("Descrição") or "Fatura existente"), r["Valor"], False, r["Cartão"])
                              for r in validas2])
            st.session_state.pop("fat_df", None)
            st.session_state["aviso"] = f"{len(validas2)} faturas adicionadas"
            st.rerun()


TOPO = f"{MESES[hoje.month - 1]} de {hoje.year} · dia {hoje.day} de {dim}"

tab_hoje, tab_agenda = st.tabs(["Hoje", "Agenda"])
with st.expander("Outras telas · não precisa agora"):
    tab_cx, tab_d10, tab_din, tab_fut, tab_ext = st.tabs(["Caixinhas", "Dia 10", "Meu dinheiro", "Futuro", "Extrato"])


# ================= AGENDA =================
AG = [
    ("DEZEMBRO", [("29/12", "Seguro da casa", "ele devolve dia 10", -36.0)]),
    ("1ª QUINZENA · sem salário, usa o Dia a dia", [
        ("02/01", "HBO", "ele devolve dia 10", -22.0),
        ("09/01", "Disney+", "", -20.0),
        ("10/01", "Seu marido te paga tudo", "contas 760,50 + casa 700 + gastos 975", 2435.50),
        ("10/01", "Você paga as contas de dezembro", "água, luz, seguro do carro, condomínio, internet", -805.0),
        ("11/01", "Parcela do PicPay", "paga com o dinheiro do dia 10", -160.93)]),
    ("2ª QUINZENA", [
        ("15/01", "Vale (salário parte 1)", "divide nas 3 caixinhas", 2900.0),
        ("15/01", "Pilates", "só seu, mês que começa", -200.0),
        ("18/01", "Faturas Inter e Mercado Pago", "769,75 + 620,88 · saem de Contas e cartão", -1390.63),
        ("18/01", "Parcela do Nubank", "24 parcelas, a primeira em janeiro", -167.84),
        ("20/01", "Prestação da casa", "paga com os 700 que ele deu", -700.0),
        ("30/01", "Restante do salário (parte 2)", "divide nas 3 caixinhas", 2650.0),
        ("30/01", "Reserva de férias, fica com ele", "R$ 150 todo dia 30", -150.0)]),
    ("FICA PARA FEVEREIRO", [("18/02", "Natação", "paga 15/01 no Inter, cai nessa fatura", -200.0)]),
]
with tab_agenda:
    ent = sum(v for _, it in AG[:3] for *_, v in it if v > 0)
    sai = -sum(v for _, it in AG[:3] for *_, v in it if v < 0)
    st.markdown(f"<div class='card'><h4>Janeiro de 2027</h4><div class='rt'>Entra<b style='color:#0f766e'>{brl(ent)}</b></div>"
                f"<div class='rt'>Sai<b style='color:#b42318'>{brl(sai)}</b></div><div class='rt'>Vai para o Futuro<b>≈ R$ 2.900,00</b></div>"
                "<div class='sub'>Valores estimados: os de 15 e 30/01 mudam quando o holerite real chegar.</div></div>", unsafe_allow_html=True)
    for tit, itens in AG:
        corpo = ""
        for d_, n_, det_, v_ in itens:
            cor = "#0f766e" if v_ > 0 else "#b42318"
            corpo += (f"<div class='row'><div class='rt'><span style='font-weight:700;color:#0f766e;min-width:2.9rem'>{d_}</span>{esc(n_)}"
                      f"<b style='color:{cor}'>{'+' if v_ > 0 else '−'} {brl(abs(v_))}</b></div>"
                      + (f"<div class='sub' style='margin-left:2.9rem'>{esc(det_)}</div>" if det_ else "") + "</div>")
        cartao_html(tit, corpo)

# ================= CAIXINHAS =================
with tab_cx:
    cartao_html("1 · Dia a dia", f"<div class='big' style='color:#0f766e'>{brl(orc)}/mês</div><div class='sub'>Gasolina, mercado, lazer, o que você gasta no Pix. Só aqui. Acabou o dinheiro, acabou o mês.</div>")
    cartao_html("2 · Contas e cartão", "<div class='big' style='color:#b45309'>R$ 1.390,63 hoje</div><div class='sub'>Todo gasto no cartão move o valor para cá no mesmo dia. O que seu marido paga no dia 10 também entra aqui. Dessa caixinha saem as faturas, as contas e o pilates.</div>")
    cartao_html("3 · Futuro", "<div class='big' style='color:#4338ca'>≈ R$ 2.900/mês</div><div class='sub'>Reserva de emergência, depois Ipanema, depois os R$ 50 mil. Você não mexe aqui no dia a dia.</div>")
    st.markdown("<div class='sec'>Como dividir cada parte do salário</div>", unsafe_allow_html=True)
    for tit, tot_, a_, b_, c_, f_ in (("Dia 15 · vale", 2900, 400, 1100, 1400, 0), ("Dia 30 · restante", 2650, 400, 600, 1500, 150)):
        barra = (f"<div style='width:{a_ / tot_ * 100:.1f}%;background:#0d9488'></div><div style='width:{b_ / tot_ * 100:.1f}%;background:#d97706'></div>"
                 f"<div style='width:{c_ / tot_ * 100:.1f}%;background:#4f46e5'></div>"
                 + (f"<div style='width:{f_ / tot_ * 100:.1f}%;background:#0891b2'></div>" if f_ else ""))
        cartao_html(f"{tit} · ≈ {brl(tot_)}", f"<div class='stack'>{barra}</div><div class='sub'>Dia a dia <b>{a_}</b> · Contas <b>{b_}</b> · Futuro <b>{c_}</b>" + (f" · Férias com ele <b>{f_}</b>" if f_ else "") + "</div>")
    cartao_html("Sua rotina em 3 passos", "<div class='sub' style='font-size:.95rem'>1. Salário caiu: divida nas 3 caixinhas.<br>2. Comprou no cartão: mova o valor para Contas e cartão.<br>3. Dia 10: ele paga, você quita tudo de uma vez.</div>")

# ================= DIA 10 =================
with tab_d10:
    D10 = [("Metade das contas fixas", "água, luz, carro, condomínio, internet, Netflix, HBO, seguro, faxina", 760.50),
           ("Prestação da casa", "vence dia 20, valor inteiro", 700.0),
           ("Gastos de dezembro que você adiantou", "gasolina, pedágio, pedreiro, Alemão, Cassol, protetor de porta", 975.0)]
    marcados = [st.session_state.get(f"d10_{i}", False) for i in range(3)]
    rec = sum(v for (_, _, v), m in zip(D10, marcados) if m)
    hero(VERDE, "Seu marido te paga", brl(sum(v for *_, v in D10)), f"Recebido até agora: {brl(rec)}", rec / sum(v for *_, v in D10), 0, "10 de janeiro · contas de dezembro")
    st.markdown("<div class='sec'>O que ele te deve</div>", unsafe_allow_html=True)
    for i, (n_, det_, v_) in enumerate(D10):
        st.checkbox(f"{n_} · {brl(v_)}", key=f"d10_{i}", help=det_)
    cartao_html("O que você paga nesse dia", "".join(linha("#b42318", n_, brl(v_)) for n_, v_ in
        (("Água", 160), ("Luz", 250), ("Seguro do carro", 75), ("Condomínio", 200), ("Internet e celular", 120))) +
        f"<div class='row'><div class='rt'><b style='margin-left:0'>Total</b><b>{brl(805)}</b></div></div>")
    st.info("O dinheiro dele vai direto para Contas e cartão. Pagou tudo no mesmo dia, ninguém fica devendo.")
    if st.button("✅ Registrar o que ele me pagou nos gastos divididos", width="stretch"):
        dialogo_reembolso()

# ================= HOJE =================
with tab_hoje:
    ritmo_ok = (gasto / orc if orc else 1) <= frac_mes + 0.10
    prog = gasto / orc if orc else 1
    if gasto > orc:
        hero(VERM, "Você passou do orçamento do mês em", brl(gasto - orc),
             "O que passar disso sai do que você ia investir.", 1, frac_mes,
             f"Gastou {brl(gasto)} de {brl(orc)}", TOPO)
    else:
        hero(VERDE if ritmo_ok else AMBAR,
             "Você ainda pode gastar" if ritmo_ok else "Cuidado: você ainda pode gastar",
             brl(restante), f"≈ {brl(restante / dias_rest)} por dia até o fim do mês" + ("" if ritmo_ok else " · ritmo acelerado"),
             prog, frac_mes, f"Gastou {brl(gasto)} de {brl(orc)} · a linha preta marca onde você deveria estar hoje", TOPO)

    b1, b2 = st.columns(2)
    if b1.button("➕ Lançar gasto", type="primary", width="stretch"):
        dialogo_gasto()
    if b2.button("💰 Guardei", width="stretch"):
        dialogo_guardei()

    corpo_org = "<div class='sub' style='margin:0 0 6px 0'>Tire da reserva o que já tem destino até o dia 15/01, quando o vale cai. Marque quando fizer.</div>"
    cartao_html("Organize uma vez, agora", corpo_org)
    o1 = st.checkbox("Reserva → Dia a dia · R$ 756,50 (R$ 356,50 de dezembro + R$ 400 de 1 a 14/01)", key="org1")
    o2 = st.checkbox("Reserva → Contas e cartão · R$ 286,00 (seguro da casa, faxina, HBO, Disney+, Netflix)", key="org2")

    if cartao_pendente > 0.005:
        itens_f = sorted(((v, c, a) for c, f in abertas.items() for v, a in f.items() if (v - hoje).days <= PRAZO_SEPARAR), key=lambda t: t[0])
        corpo = ""
        for v, c, a in itens_f:
            dias = (v - hoje).days
            quando = "vence hoje" if dias == 0 else f"vence em {dias} dias" if dias > 0 else f"venceu há {-dias} dias"
            corpo += linha(C_DIVIDA, c.replace("Cartão ", "💳 "), brl(a), None, f"{v:%d/%m} · {quando}")
        corpo += (f"<div class='sub' style='margin-top:8px'>Esse dinheiro já foi gasto: separe <b>{brl(cartao_pendente)}</b> para as faturas. "
                  f"Compras a partir do dia {cartao_dias(CARTOES[0])[0]} entram na fatura seguinte.</div>")
        if cartao_futuro > 0.005:
            corpo += f"<div class='sub' style='margin-top:6px'>Parcelas e faturas dos meses seguintes: {brl(cartao_futuro)}. Saem do salário de cada mês.</div>"
        cartao_html("Faturas do cartão a pagar", corpo)
    if st.button("💳 Faturas do cartão", width="stretch"):
        dialogo_fatura()

    with st.expander("Ver mais detalhes (não precisa agora)"):
        # para onde foi
        cats = {}
        for x in gastos:
            cats[x["categoria"]] = cats.get(x["categoria"], 0.0) + meu(x)
        if cats:
            tot = sum(cats.values())
            corpo = "".join(linha(C_DIA, c, brl(v), v / tot, f"{v / tot:.0%} do que você gastou") for c, v in sorted(cats.items(), key=lambda kv: -kv[1]))
            cartao_html("Para onde foi o dinheiro este mês", corpo)
        else:
            cartao_html("Para onde foi o dinheiro este mês", "<div class='sub'>Nada lançado ainda. Toque em Lançar gasto.</div>")

        if fora_cat:
            cartao_html("Fora do orçamento do dia a dia", "".join(
                linha(C_FIXO, c, brl(v), None, "Sua parte deste mês. Não desconta dos R$ 800.") for c, v in fora_cat.items()))

        # divisão do salário
        partes = [("Contas fixas", fixos, C_FIXO), ("Anuais (carro, IPTU)", anuais, C_ANUAL), ("Dia a dia", orc, C_DIA),
                  ("Dívidas parceladas", dividas_mes, C_DIVIDA), ("Investir", investir_plano, C_INVEST)]
        partes = [(n, v, c) for n, v, c in partes if v]
        if partes:
            total = sum(v for _, v, _ in partes)
            barra = "".join(f"<div style='width:{v / total * 100:.2f}%;background:{c}'></div>" for _, v, c in partes)
            corpo = f"<div class='stack'>{barra}</div>"
            subs = {
                "Dia a dia": (gasto / orc if orc else None, f"Gastou {brl(gasto)} · restam {brl(max(restante, 0))}"),
                "Investir": (guardado / investir_plano if investir_plano else None,
                             f"Guardou {brl(guardado)} neste mês" if guardado else "Ainda não registrou o que guardou"),
            }
            for n, v, c in partes:
                p_, s_ = subs.get(n, (None, ""))
                corpo += linha(c, n, brl(v), p_, s_)
            cabecalho = f"Seu salário de {brl(total)} dividido"
            cartao_html(cabecalho, corpo)

        cartao_html("Férias do ano", linha(C_FERIAS, f"Verba de férias de {hoje.year}", brl(orc_ferias),
                                           ferias_ano / orc_ferias if orc_ferias else None,
                                           f"Gastou {brl(ferias_ano)} · restam {brl(max(orc_ferias - ferias_ano, 0))}. Use a categoria Férias ao lançar."))

        if faxina_pago:
            cartao_html("Faxina do mês", linha(C_FIXO, "Você pagou", brl(faxina_pago), min(faxina_pago / faxina_total, 1) if faxina_total else None,
                                               f"de {brl(faxina_total)} no mês. A parte dele é fixa: {brl(faxina_total / 2)}."))

        if divididos or abs(saldo_marido) > 0.005:
            st.markdown(f"<div class='card'><h4>Seu marido te deve</h4><div class='big'>{brl(saldo_marido)}</div>"
                        f"<div class='sub'>Este mês: {brl(mes_dele)} em {len(divididos)} gasto(s) divididos · "
                        f"total dele {brl(total_dele)}, já pagou {brl(recebido)}</div></div>", unsafe_allow_html=True)
            if saldo_marido > 0.005 and st.button("✅ Ele me pagou", width="stretch"):
                dialogo_reembolso()
            if divididos:
                with st.expander("Ver lista do mês para enviar a ele"):
                    grupos = {}
                    for x in sorted(divididos, key=lambda x: x["data"]):
                        grupos.setdefault(x["categoria"], []).append(x)
                    linhas = [f"Gastos divididos {hoje.month:02d}/{hoje.year}"]
                    for cat_, itens in grupos.items():
                        linhas.append(f"\n{cat_}")
                        linhas += [f"  {x['descricao'] or cat_}: {brl(x['valor'])}" for x in itens]
                        linhas.append(f"  Subtotal: {brl(sum(x['valor'] for x in itens))}")
                    tot_m = sum(x["valor"] for x in divididos)
                    linhas.append(f"\nTotal: {brl(tot_m)}\nParte dele ({pct:.0f}%): {brl(tot_m * pct / 100)}")
                    st.code("\n".join(linhas), language=None)

# ================= MEU DINHEIRO =================
with tab_din:
    prezo = liquido = 0.0
    onde = []
    for r in ler("Patrimonio"):
        if r and len(r) > 2 and isinstance(r[2], (int, float)):
            nome = str(r[0])
            if nome.startswith("Total") or nome.startswith("Cofrinhos"):
                break
            trava = nome.upper().startswith("CDB")
            onde.append((nome, float(r[2]), trava, str(r[3]) if len(r) > 3 else ""))
            if trava:
                prezo += float(r[2])
            else:
                liquido += float(r[2])
    liquido_bruto = liquido
    liquido = max(liquido - cartao_pendente, 0.0)
    fundo = valor_linha("Dividas", "Total Ipanema", 3) or 0.0
    meta_pat = num(cfg.get("meta_patrimonio"), 50000)
    meses_res = num(cfg.get("reserva_meses"), 6)
    custo_mes = (fixos or 0) + (anuais or 0) + orc
    res_full = meses_res * custo_mes
    separa = st.toggle("Depois da reserva, juntar para quitar as dívidas da Ipanema",
                       value=str(cfg.get("reservar_ipanema", "sim")).lower() != "nao")
    if separa != (str(cfg.get("reservar_ipanema", "sim")).lower() != "nao"):
        salvar_config({"reservar_ipanema": "sim" if separa else "nao"})
        st.rerun()
    fundo_ef = fundo if separa else 0.0

    r1 = min(max(liquido, 0.0), res_full)
    r2 = min(max(liquido - r1, 0.0), fundo_ef)
    sobra = max(liquido - r1 - r2, 0.0)
    r3 = sobra + prezo
    ok1 = res_full > 0 and r1 >= res_full - 0.005
    ok2 = (not separa) or fundo_ef <= 0 or r2 >= fundo_ef - 0.005

    def previsao(falta):
        if not investir_plano or falta <= 0:
            return ""
        n = int(-(-falta // investir_plano))
        return f"Guardando {brl(investir_plano)} por mês, por volta de {mes_ano(somar_meses(hoje, n))}"

    passos = [
        ("Reserva de emergência", r1, res_full, f"{meses_res:.0f} meses de gastos, em dinheiro que você consegue sacar, já descontadas as faturas do cartão a pagar",
         previsao(res_full - r1)),
    ]
    if separa:
        passos.append(("Quitar as dívidas da Ipanema", r2, fundo_ef, "Valor com desconto. Só começa depois da reserva.",
                       previsao(res_full - r1 + fundo_ef - r2)))
    passos.append((f"Chegar a {brl(meta_pat)}", r3, meta_pat, "Inclui os CDBs, que ficam guardados até vencer.", ""))

    estados = []
    achou_atual = False
    for i, (nome, atual, meta, desc, prev) in enumerate(passos):
        feito = meta > 0 and atual >= meta - 0.005
        if feito:
            estados.append("ok")
        elif not achou_atual:
            estados.append("atual")
            achou_atual = True
        else:
            estados.append("depois")

    corpo = ""
    for i, ((nome, atual, meta, desc, prev), est) in enumerate(zip(passos, estados), 1):
        cor = {"ok": "#16a34a", "atual": "#0f766e", "depois": "#9ca3af"}[est]
        simb = "✓" if est == "ok" else str(i)
        p = min(1.0, atual / meta) if meta else 0
        extra = f"<div class='sub'>{esc(prev)}</div>" if prev and est == "atual" else ""
        corpo += (f"<div class='step'><div class='circ' style='background:{cor}'>{simb}</div><div class='stp'>"
                  f"<div class='nm'>{esc(nome)}</div><div class='vl'>{brl(atual)} de {brl(meta)} · {p:.0%}</div>"
                  f"<div class='track'><div class='fill' style='width:{p * 100:.0f}%;background:{cor}'></div></div>"
                  f"<div class='sub'>{esc(desc)}</div>{extra}</div></div>")
    cartao_html("Sua escada financeira", corpo)

    corpo = ""
    for nome, v, trava, rend in onde:
        sub = "Sem liquidez até o vencimento" if trava else rend
        corpo += linha("#9ca3af" if trava else C_INVEST, ("🔒 " if trava else "") + nome, brl(v), None, sub)
    if cartao_pendente > 0.005:
        corpo += linha(C_DIVIDA, "Faturas do cartão a pagar", "− " + brl(cartao_pendente), None, "Já gasto, ainda não saiu da conta")
    corpo += linha("#fff", "Total livre", brl(liquido + prezo), None, f"Disponível {brl(liquido)} · preso {brl(prezo)}")
    cartao_html("Onde está o seu dinheiro", corpo)

    dv = []
    for r in ler("Dividas")[1:6]:
        if r and r[0] and str(r[0]) != "Total" and len(r) > 6 and str(r[6]).strip():
            parcela = f"{brl(r[4])}/mês" if isinstance(r[4], (int, float)) else brl(r[2]) if isinstance(r[2], (int, float)) else ""
            dv.append(linha(C_DIVIDA, str(r[0]), parcela, None, f"Termina em {r[6]}"))
    if fundo:
        dv.append(linha(C_DIVIDA, "Dívidas antigas (Ipanema)", brl(fundo), None, "Com desconto. Revise as ofertas todo mês."))
    if dv:
        cartao_html("Suas dívidas", "".join(dv))
    st.caption("Para mudar valores, edite a planilha no Google Drive e toque em Atualizar, na aba Extrato.")

# ================= FUTURO =================
with tab_fut:
    saida = st.container()
    c1, c2 = st.columns(2)
    idade_apos = c1.number_input("Aposentar aos", 40, 90, int(num(cfg.get("idade_aposentadoria"), 60)))
    ap = c2.number_input("Guardar por mês (R$)", 0.0, step=100.0, value=num(cfg.get("aporte_mensal"), 3500))
    rd = st.number_input("Quanto quero receber por mês (R$)", 0.0, step=100.0, value=num(cfg.get("renda_desejada"), 5589))
    with st.expander("Outras premissas"):
        a0 = st.number_input("Idade atual", 18, 90, int(num(cfg.get("idade_atual"), 38)))
        p0 = st.number_input("Patrimônio inicial (R$)", 0.0, step=1000.0, value=num(cfg.get("patrimonio_inicial"), 10000))
        rr = st.number_input("Retorno acima da inflação (% ao ano)", 0.0, 15.0, num(cfg.get("retorno_real_pct"), 4), step=0.5)
        rt = st.number_input("Retirada (% ao ano)", 0.5, 15.0, num(cfg.get("retirada_pct"), 4), step=0.5)
        ins = st.number_input("INSS estimado (R$/mês)", 0.0, step=100.0, value=num(cfg.get("inss_estimado"), 0))
    n = (idade_apos - a0) * 12
    with saida:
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
            hero(VERDE if cov >= 100 else AMBAR, f"Aos {idade_apos} anos você receberia por mês", brl(renda),
                 f"{cov:.0f}% dos {brl(rd)} que você quer (em valores de hoje)", min(cov / 100, 1), 1,
                 f"Patrimônio projetado {brl(proj)} · necessário {brl(precisa)}")
            if cov < 100:
                st.info(f"Para chegar a 100%, o ideal seria guardar {brl(aporte_nec)} por mês.")
            else:
                st.success("No ritmo atual você atinge a meta.")
    if st.button("Salvar essas premissas na planilha"):
        salvar_config({"idade_atual": a0, "idade_aposentadoria": idade_apos, "renda_desejada": rd, "aporte_mensal": ap,
                       "patrimonio_inicial": p0, "retorno_real_pct": rr, "retirada_pct": rt, "inss_estimado": ins})
        st.success("Premissas salvas na aba Config.")

# ================= EXTRATO =================
with tab_ext:
    if st.button("🔄 Atualizar com a planilha"):
        limpar()
        st.rerun()
    st.markdown(f"<div class='sec'>Lançamentos de {MESES[hoje.month - 1]}</div>", unsafe_allow_html=True)
    if not do_mes:
        st.caption("Nada lançado ainda.")
    for x in do_mes:
        guard = x["categoria"] in (GUARDEI, REEMBOLSO)
        a, b, c = st.columns([6, 4, 1], vertical_alignment="center")
        a.markdown(f"{'💰 ' if x['categoria'] == GUARDEI else '💵 ' if x['categoria'] == REEMBOLSO else '💳 ' if x['categoria'] == FATURA else ''}**{x['descricao'] or x['categoria']}**  \n"
                   f"<span style='font-size:.8rem;opacity:.7'>{x['data']:%d/%m} · {x['categoria']}{' · dividido' if x['dividido'] else ''}{' · ' + x['pag'].replace('Cartão ', '💳 ') if x['pag'] != PAGAMENTOS[0] else ''}</span>",
                   unsafe_allow_html=True)
        b.markdown(f"<div style='text-align:right;font-weight:700'>{brl(x['valor'])}</div>", unsafe_allow_html=True)
        if c.button("✕", key=f"del{x['linha']}", help="Apagar"):
            apagar(x["linha"], x["id"])
            st.rerun()

    st.markdown("<div class='sec'>Mês a mês</div>", unsafe_allow_html=True)
    meses = {}
    for x in lanc:
        if x["categoria"] in (REEMBOLSO, FATURA, EXISTENTE):
            continue
        k = x["data"].strftime("%Y-%m")
        g_, s_, f_ = meses.get(k, (0.0, 0.0, 0.0))
        if x["categoria"] == GUARDEI:
            s_ += x["valor"]
        elif x["categoria"] in FORA:
            f_ += meu(x)
        else:
            g_ += meu(x)
        meses[k] = (g_, s_, f_)
    if meses:
        ks = sorted(meses, reverse=True)
        st.dataframe(pd.DataFrame({"Mês": [f"{k[5:]}/{k[:4]}" for k in ks],
                                   "Gastei": [brl(meses[k][0]) for k in ks],
                                   "Sobrou": [brl(orc - meses[k][0]) for k in ks],
                                   "Fora do orçamento": [brl(meses[k][2]) for k in ks],
                                   "Guardei": [brl(meses[k][1]) for k in ks]}),
                     hide_index=True, width="stretch")
    for aba, rot in [("Fixos", "Contas fixas"), ("Anuais", "Gastos anuais"), ("Dividas", "Dívidas (planilha)"), ("Patrimonio", "Patrimônio (planilha)")]:
        with st.expander(rot):
            mostrar_aba(aba)
    if usa_google:
        st.button("Sair", on_click=st.logout)
