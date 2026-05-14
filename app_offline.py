import streamlit as st
import pandas as pd
from pathlib import Path

st.set_page_config(page_title="Gestão Contábil Pro", layout="wide")

BASE_DIR = Path(__file__).parent
DATA_FILE = BASE_DIR / "dados_clientes.xlsx"


def carregar_dados():
    if DATA_FILE.exists():
        clientes = pd.read_excel(DATA_FILE, sheet_name="Clientes")
        leque = pd.read_excel(DATA_FILE, sheet_name="Leque_Obrigacoes")
        if "obrigacoes" in clientes.columns:
            clientes["obrigacoes"] = clientes["obrigacoes"].fillna("").apply(
                lambda x: [i.strip() for i in str(x).split(",") if i.strip()]
            )
        leque_obrigacoes = leque["obrigacao"].dropna().astype(str).tolist()
        return clientes, leque_obrigacoes

    clientes = pd.DataFrame([
        {"cliente": "Alpha Comércio Ltda.", "regime": "Simples", "responsavel": "Fernanda", "obrigacoes": ["DAS", "DCTFWeb", "eSocial", "FGTS Digital", "NFS-e"], "proximo_prazo": "2026-05-15", "risco": "Alerta"},
        {"cliente": "Beta Serviços Empresariais", "regime": "Lucro Presumido", "responsavel": "Juliana", "obrigacoes": ["IRPJ", "CSLL", "PIS", "COFINS", "DCTFWeb", "EFD-Contribuições"], "proximo_prazo": "2026-05-20", "risco": "Crítico"},
        {"cliente": "Gamma Holding S/A", "regime": "Lucro Real", "responsavel": "Ricardo", "obrigacoes": ["IRPJ", "CSLL", "DCTFWeb", "ECD", "ECF", "PER/DCOMP", "Retenções"], "proximo_prazo": "2026-05-31", "risco": "Controlado"},
    ])
    leque_obrigacoes = [
        "DCTFWeb", "DAS", "IRPJ trimestral", "CSLL trimestral", "PIS", "COFINS",
        "eSocial", "FGTS Digital", "SPED Fiscal", "EFD-Contribuições", "ECD", "ECF",
        "ISS / NFS-e", "DIRF / substituta", "DMED", "DEFIS", "Parcelamentos",
        "PER/DCOMP", "Retenções federais", "Obrigações internas"
    ]
    return clientes, leque_obrigacoes


def salvar_dados(clientes, leque_obrigacoes):
    clientes_export = clientes.copy()
    clientes_export["obrigacoes"] = clientes_export["obrigacoes"].apply(
        lambda x: ", ".join(x) if isinstance(x, list) else str(x)
    )
    leque_df = pd.DataFrame({"obrigacao": leque_obrigacoes})
    with pd.ExcelWriter(DATA_FILE, engine="openpyxl") as writer:
        clientes_export.to_excel(writer, sheet_name="Clientes", index=False)
        leque_df.to_excel(writer, sheet_name="Leque_Obrigacoes", index=False)


clientes, leque_obrigacoes = carregar_dados()

st.sidebar.title("Gestão Contábil Pro")
pagina = st.sidebar.radio("Navegação", ["Dashboard Executivo", "Agenda de Vencimentos", "Cliente 360º", "Leque da Coluna D", "Cadastro de Clientes"])

if pagina == "Dashboard Executivo":
    st.markdown("### Dashboard Executivo")
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.metric("Clientes ativos", len(clientes), "Base offline")
    with col2:
        total_obrigacoes = clientes["obrigacoes"].apply(lambda x: len(x) if isinstance(x, list) else 0).sum()
        st.metric("Obrigações mapeadas", int(total_obrigacoes), "Planilha local")
    with col3:
        criticos = (clientes["risco"].astype(str).str.lower() == "crítico").sum()
        st.metric("Pendências críticas", int(criticos), "Monitoramento")
    with col4:
        proximos = clientes["proximo_prazo"].astype(str).count()
        st.metric("Prazos cadastrados", int(proximos), "Controle interno")
    st.dataframe(clientes[["cliente", "regime", "responsavel", "proximo_prazo", "risco"]], use_container_width=True)

elif pagina == "Agenda de Vencimentos":
    st.markdown("### Agenda de Vencimentos")
    regime = st.multiselect("Filtrar por regime tributário", sorted(clientes["regime"].dropna().unique()))
    dados = clientes[clientes["regime"].isin(regime)] if regime else clientes
    for _, row in dados.iterrows():
        obrigacoes = row["obrigacoes"] if isinstance(row["obrigacoes"], list) else []
        with st.expander(f"{row['cliente']} • {row['regime']} • Resp.: {row['responsavel']}"):
            st.write(f"Próximo prazo: **{row['proximo_prazo']}**")
            st.write("Obrigações:")
            st.write(", ".join(obrigacoes))
            st.write(f"Nível de risco: **{row['risco']}**")

elif pagina == "Cliente 360º":
    st.markdown("### Cliente 360º")
    nome = st.selectbox("Selecione o cliente", clientes["cliente"])
    cli = clientes[clientes["cliente"] == nome].iloc[0]
    obrigacoes = cli["obrigacoes"] if isinstance(cli["obrigacoes"], list) else []
    st.subheader(cli["cliente"])
    st.write(f"Regime: **{cli['regime']}**")
    st.write(f"Responsável interno: **{cli['responsavel']}**")
    st.write("Obrigações vinculadas:")
    st.write(", ".join(obrigacoes))
    st.write(f"Próximo prazo: **{cli['proximo_prazo']}**")
    st.write(f"Risco: **{cli['risco']}**")

elif pagina == "Leque da Coluna D":
    st.markdown("### Leque de Obrigações")
    selecionadas = st.multiselect("Leque disponível", leque_obrigacoes, default=leque_obrigacoes)
    st.write(", ".join(selecionadas))

elif pagina == "Cadastro de Clientes":
    st.markdown("### Cadastro de Clientes")
    with st.form("novo_cliente"):
        cliente = st.text_input("Cliente")
        regime = st.selectbox("Regime", ["Simples", "Lucro Presumido", "Lucro Real", "MEI", "Outro"])
        responsavel = st.text_input("Responsável interno")
        obrigacoes = st.multiselect("Obrigações", leque_obrigacoes)
        proximo_prazo = st.date_input("Próximo prazo")
        risco = st.selectbox("Risco", ["Controlado", "Alerta", "Crítico"])
        enviar = st.form_submit_button("Salvar cliente")
    if enviar and cliente:
        novo = pd.DataFrame([{
            "cliente": cliente,
            "regime": regime,
            "responsavel": responsavel,
            "obrigacoes": obrigacoes,
            "proximo_prazo": str(proximo_prazo),
            "risco": risco,
        }])
        clientes = pd.concat([clientes, novo], ignore_index=True)
        salvar_dados(clientes, leque_obrigacoes)
        st.success("Cliente salvo no arquivo local dados_clientes.xlsx")
