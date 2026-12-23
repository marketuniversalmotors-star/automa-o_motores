import glob
import io
import json
import os
import openpyxl
from openpyxl.drawing.image import Image
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Universal Motors - Registo de Ensaio",
    page_icon="⚡",
    layout="wide",
)

st.markdown(
    """
    <style>
    @media (max-width: 768px) {
        h1 { font-size: 1.8rem !important; }
        h2 { font-size: 1.4rem !important; }
        h3 { font-size: 1.2rem !important; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

DB_FILE = "dados_motores.json"
EXCEL_DIR = "excel_gerados"
os.makedirs(EXCEL_DIR, exist_ok=True)


def carregar_dados():
    if os.path.exists(DB_FILE):
        try:
            with open(DB_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, list) else []
        except Exception:
            return []
    return []


def guardar_dados(dados):
    with open(DB_FILE, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=4)


# Contador para forçar limpeza limpa dos inputs após "Ok (Adicionar)"
if "input_cycle" not in st.session_state:
    st.session_state.input_cycle = 0

if "historico_excel" not in st.session_state:
    st.session_state.historico_excel = {}  # nome_ficheiro -> bytes

if "ultimo_excel" not in st.session_state:
    st.session_state.ultimo_excel = None  # (nome_ficheiro, bytes)


def sincronizar_ficheiros_disco():
    for caminho in sorted(glob.glob(os.path.join(EXCEL_DIR, "*.xlsx")), key=os.path.getmtime, reverse=True):
        nome = os.path.basename(caminho)
        if nome not in st.session_state.historico_excel:
            with open(caminho, "rb") as f:
                st.session_state.historico_excel[nome] = f.read()


sincronizar_ficheiros_disco()

# --- BARRA LATERAL ---
st.sidebar.subheader("⚙️ Gestão de Registos")
if st.sidebar.button("🗑️ Limpar Todos os Registos", use_container_width=True):
    guardar_dados([])
    st.session_state.input_cycle += 1
    st.rerun()

st.sidebar.markdown("---")
st.sidebar.subheader("📥 Ficheiros Gerados")

if st.session_state.historico_excel:
    for nome_fich, excel_bytes in list(st.session_state.historico_excel.items()):
        st.sidebar.download_button(
            label=f"📥 {nome_fich}",
            data=excel_bytes,
            file_name=nome_fich,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_side_{nome_fich}",
            use_container_width=True,
        )

    if st.sidebar.button("🗑️ Limpar Todos os Excel Gerados", use_container_width=True):
        st.session_state.historico_excel.clear()
        st.session_state.ultimo_excel = None
        for f in glob.glob(os.path.join(EXCEL_DIR, "*.xlsx")):
            try:
                os.remove(f)
            except OSError:
                pass
        st.rerun()
else:
    st.sidebar.info("Nenhum Excel gerado ainda.")

st.sidebar.caption(
    "⚠️ No Streamlit Community Cloud, ficheiros guardados apenas no disco local "
    "podem desaparecer após reinício/inatividade. Para retenção entre dias, "
    "ligue persistência externa (ex.: GitHub API / Google Drive / S3)."
)

st.sidebar.markdown("---")
st.sidebar.info(
    "💡 **Dica de Utilização:**\n\n"
    "* Utilize o teclado do telemóvel em cada campo e clique em **Ok (Adicionar)**.\n\n"
    "* O Colaborador preenche a Ordem de Produção, indica a quantidade total e regista os motores."
)

# --- CORPO PRINCIPAL ---
st.title("⚡ Registo de Ensaio de Motores")

ciclo = st.session_state.input_cycle

col_h1, col_h2, col_h3, col_h4 = st.columns([3, 3, 2.5, 1.5])
with col_h1:
    ordem_compra = st.text_input("Ordem de Compra:", value="EF001EF25/02868", key="oc_input")
with col_h2:
    ordem_producao = st.text_input("Ordem de Produção:", value="", key="op_input")
with col_h3:
    val_serie = st.text_input("No série", value="", placeholder="Ex: 261933-001", key=f"serie_{ciclo}")
with col_h4:
    val_qtd = st.text_input("Qtd.", value="", placeholder="Ex: 10", key="qtd_input")

st.markdown("---")
st.subheader("Introdução de Dados do Motor")

col_u, col_v, col_w, col_fuga = st.columns(4)
with col_u:
    val_u = st.text_input("U", value="", placeholder="Ex: 8,82", key=f"u_{ciclo}")
with col_v:
    val_v = st.text_input("V", value="", placeholder="Ex: 9,0", key=f"v_{ciclo}")
with col_w:
    val_w = st.text_input("W", value="", placeholder="Ex: 8,65", key=f"w_{ciclo}")
with col_fuga:
    val_fuga = st.text_input("Ifuga (mA)", value="", placeholder="Ex: 3,9", key=f"fuga_{ciclo}")

col_btn1, col_btn2 = st.columns([1, 4])
with col_btn1:
    btn_ok = st.button("✅ Ok (Adicionar)", type="primary", use_container_width=True)
with col_btn2:
    btn_gerar = st.button("✨ Processar e Gerar Excel Final", use_container_width=True)

if btn_ok:
    if not val_serie.strip() and not val_fuga.strip():
        st.warning("Por favor, preencha pelo menos o Número de Série ou a Fuga.")
    else:
        medicoes = carregar_dados()
        medicoes.append(
            {
                "no_serie": val_serie.strip(),
                "u": val_u.strip(),
                "v": val_v.strip(),
                "w": val_w.strip(),
                "ifuga": val_fuga.strip(),
            }
        )
        guardar_dados(medicoes)
        st.session_state.input_cycle += 1
        st.success(f"Motor adicionado com sucesso! ({len(medicoes)} registados)")
        st.rerun()

medicoes_atuais = carregar_dados()

st.markdown("---")
st.subheader(f"📊 Pré-visualização da Tabela ({len(medicoes_atuais)} motores adicionados)")

if medicoes_atuais:
    df_preview = pd.DataFrame(
        [
            {
                "Nº Registo": idx + 1,
                "No série": m["no_serie"],
                "U": m["u"],
                "V": m["v"],
                "W": m["w"],
                "Ifuga (mA)": m["ifuga"],
            }
            for idx, m in enumerate(medicoes_atuais)
        ]
    )
    st.dataframe(df_preview, use_container_width=True, hide_index=True)
else:
    st.info("A tabela está vazia. Assim que o colaborador adicionar um motor, ele aparecerá aqui instantaneamente.")

if btn_gerar:
    op_texto = ordem_producao.strip()
    qtd_texto = val_qtd.strip()

    if not op_texto:
        st.warning("⚠️ **Ação Bloqueada:** O campo 'Ordem de Produção' é obrigatório e encontra-se vazio.")
    elif not qtd_texto:
        st.warning("⚠️ **Ação Bloqueada:** O campo 'Qtd.' é obrigatório e encontra-se vazio.")
    else:
        try:
            qtd_esperada = int(qtd_texto)
        except ValueError:
            qtd_esperada = 0

        total_registados = len(medicoes_atuais)

        if qtd_esperada <= 0:
            st.warning("⚠️ **Ação Bloqueada:** Indique uma quantidade válida (maior que zero) no campo 'Qtd.'.")
        elif total_registados < qtd_esperada:
            st.error(
                f"❌ **Ação Bloqueada:** Tem apenas {total_registados} motor(es) registado(s), "
                f"mas indicou uma quantidade de {qtd_esperada} motores."
            )
        else:
            try:
                wb = openpyxl.load_workbook("modelo_registo.xlsx")
                ws = wb.active

                if ordem_compra.strip():
                    ws["C5"] = ordem_compra.strip()
                ws["C6"] = op_texto

                if os.path.exists("logo.jpg"):
                    img = Image("logo.jpg")
                    img.width = 180
                    img.height = 45
                    ws.add_image(img, "A1")

                for idx, item in enumerate(medicoes_atuais):
                    row = 8 + idx
                    if row <= 39:
                        if item["no_serie"]:
                            ws[f"A{row}"] = item["no_serie"]
                        if item["u"]:
                            ws[f"B{row}"] = item["u"]
                        if item["v"]:
                            ws[f"C{row}"] = item["v"]
                        if item["w"]:
                            ws[f"D{row}"] = item["w"]
                        if item["ifuga"]:
                            ws[f"E{row}"] = item["ifuga"]

                output = io.BytesIO()
                wb.save(output)
                excel_bytes = output.getvalue()

                oc_limpa = ordem_compra.strip().replace("/", "_").replace(" ", "_")
                op_limpa = op_texto.replace("/", "_").replace(" ", "_")
                nome_ficheiro = f"REGISTO_OC_{oc_limpa}_OP_{op_limpa}.xlsx"

                caminho_completo = os.path.join(EXCEL_DIR, nome_ficheiro)
                with open(caminho_completo, "wb") as f:
                    f.write(excel_bytes)

                st.session_state.historico_excel[nome_ficheiro] = excel_bytes
                st.session_state.ultimo_excel = (nome_ficheiro, excel_bytes)

                st.success(f"Ficheiro '{nome_ficheiro}' gerado com sucesso!")
            except Exception as e:
                st.error(f"Erro ao processar Excel: {e}")

if st.session_state.ultimo_excel:
    nome_ultimo, bytes_ultimo = st.session_state.ultimo_excel
    st.download_button(
        label=f"📥 Descarregar {nome_ultimo}",
        data=bytes_ultimo,
        file_name=nome_ultimo,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_ultimo_principal",
        use_container_width=True,
    )
