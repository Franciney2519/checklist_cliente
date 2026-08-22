"""Checklist Digital de Inspeção — Paleteira Manual (Matrim)."""
import csv
import io
import uuid
from datetime import date, datetime
from pathlib import Path

import streamlit as st
from openpyxl import Workbook

from database import (
    ITENS_CHECKLIST,
    agora_manaus,
    autenticar,
    criar_usuario,
    definir_status_usuario,
    init_db,
    inserir_inspecao,
    itens_da_inspecao,
    listar_inspecoes,
    listar_status_atual,
    listar_usuarios,
    relatorio_completo,
    resetar_senha,
    valores_distintos,
)

UPLOAD_DIR = Path(__file__).parent / "uploads"
UPLOAD_DIR.mkdir(exist_ok=True)

st.set_page_config(
    page_title="Checklist Paleteira",
    page_icon="🔧",
    layout="centered",
    initial_sidebar_state="collapsed",
)
init_db()

st.markdown(
    """
    <style>
    /* Reduz margens laterais em telas pequenas para aproveitar melhor o espaço */
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 3rem;
        padding-left: 1rem;
        padding-right: 1rem;
        max-width: 720px;
    }

    /* Alvos de toque maiores para dedo em vez de mouse */
    .stButton > button,
    .stDownloadButton > button,
    .stFormSubmitButton > button {
        min-height: 3rem;
        font-size: 1rem;
    }

    /* Opções de rádio (Excelente/Bom/Ruim) mais espaçadas para não errar o toque */
    div[role="radiogroup"] label {
        padding: 0.35rem 0.6rem;
        margin-right: 0.4rem;
    }

    input, textarea, select {
        font-size: 16px !important; /* evita zoom automático no iOS ao focar campos */
    }

    /* Evita rolagem horizontal indesejada em telas estreitas */
    .main .block-container {
        overflow-x: hidden;
    }

    @media (max-width: 480px) {
        h1 { font-size: 1.5rem; }
        h2, .stSubheader { font-size: 1.15rem; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

PREDIOS = ["Prédio 1", "Prédio 2", "Prédio 3", "Prédio 4"]
TURNOS = ["1º Turno", "2º Turno", "3º Turno", "Administrativo"]
AVALIACOES = ["Excelente", "Bom", "Ruim"]


def salvar_arquivo(uploaded_file):
    if uploaded_file is None:
        return None
    ext = Path(uploaded_file.name).suffix
    nome = f"{uuid.uuid4().hex}{ext}"
    destino = UPLOAD_DIR / nome
    with open(destino, "wb") as f:
        f.write(uploaded_file.getbuffer())
    return str(destino.relative_to(Path(__file__).parent))


def tela_login():
    st.title("🔧 Checklist Digital de Paleteiras")
    st.caption("Faça login para continuar")
    with st.form("login_form"):
        usuario = st.text_input("Usuário")
        senha = st.text_input("Senha", type="password")
        entrar = st.form_submit_button("Entrar", use_container_width=True)
    if entrar:
        resultado = autenticar(usuario.strip(), senha)
        if resultado is None:
            st.error("Usuário ou senha inválidos.")
        elif resultado == "bloqueado":
            st.error("Este usuário está bloqueado. Procure o administrador.")
        else:
            st.session_state["usuario_logado"] = resultado
            st.rerun()


def tela_colaborador():
    usuario_logado = st.session_state["usuario_logado"]
    st.title("🔧 Checklist Digital de Inspeção")
    st.caption("Paleteira Manual (Matrim)")

    with st.form("dados_gerais", clear_on_submit=False):
        st.subheader("Identificação")
        col1, col2 = st.columns(2)
        with col1:
            matricula = st.text_input("Matrícula da paleteira *", placeholder="Ex: 123613")
            predio = st.selectbox("Prédio *", PREDIOS)
            linha = st.text_input("Linha *", placeholder="Ex: Linha 02")
        with col2:
            colaborador = st.text_input("Colaborador responsável *", value=usuario_logado["nome"])
            turno = st.selectbox("Turno *", TURNOS)
            st.text_input(
                "Data/Hora (Manaus/AM)",
                value=agora_manaus().strftime("%d/%m/%Y %H:%M"),
                disabled=True,
            )

        st.divider()
        st.subheader("Itens de Inspeção")
        st.caption("Para cada item, selecione: Excelente | Bom | Ruim")

        respostas = {}

        for categoria, itens in ITENS_CHECKLIST.items():
            st.markdown(f"**{categoria}**")
            for item in itens:
                chave = f"{categoria}::{item}"
                respostas[chave] = st.radio(
                    item, AVALIACOES, index=None, horizontal=True, key=chave
                )

        enviado = st.form_submit_button("Continuar / Enviar", use_container_width=True)

    if enviado:
        st.session_state["dados_gerais"] = {
            "matricula": matricula,
            "predio": predio,
            "linha": linha,
            "turno": turno,
            "colaborador": colaborador,
            "respostas": respostas,
        }

    if "dados_gerais" in st.session_state:
        dados = st.session_state["dados_gerais"]
        faltando = [
            campo
            for campo, valor in [
                ("Matrícula", dados["matricula"]),
                ("Linha", dados["linha"]),
                ("Colaborador", dados["colaborador"]),
            ]
            if not valor
        ]
        nao_respondidos = [k for k, v in dados["respostas"].items() if v is None]

        if faltando:
            st.error(f"Preencha os campos obrigatórios: {', '.join(faltando)}")
        elif nao_respondidos:
            st.error("Todos os itens do checklist devem ser avaliados.")
        else:
            itens_ruim = [k for k, v in dados["respostas"].items() if v == "Ruim"]

            st.divider()
            st.subheader("📷 Foto da paleteira (opcional)")
            metodo_foto = st.radio(
                "Como deseja registrar?",
                ["Não anexar", "Tirar foto agora", "Anexar arquivo"],
                horizontal=True,
                key="metodo_foto_geral",
            )
            foto_geral = None
            if metodo_foto == "Tirar foto agora":
                foto_geral = st.camera_input("Aponte a câmera para a paleteira")
            elif metodo_foto == "Anexar arquivo":
                foto_geral = st.file_uploader(
                    "Escolha uma foto ou vídeo",
                    type=["jpg", "jpeg", "png", "mp4", "mov"],
                    key="foto_geral_upload",
                )

            if itens_ruim:
                st.divider()
                st.warning("⚠️ Foi identificado um problema. Detalhe cada item abaixo.")

            evidencias = {}
            for chave in itens_ruim:
                categoria, item = chave.split("::")
                with st.expander(f"🔴 {item} — Ruim", expanded=True):
                    descricao = st.text_area(
                        "Descrição do problema *", key=f"desc_{chave}"
                    )
                    foto = st.file_uploader(
                        "📷 Anexar foto ou vídeo",
                        type=["jpg", "jpeg", "png", "mp4", "mov"],
                        key=f"foto_{chave}",
                    )
                    evidencias[chave] = {"descricao": descricao, "arquivo": foto}

            descricoes_faltando = itens_ruim and any(
                not evidencias[k]["descricao"] for k in itens_ruim
            )

            if descricoes_faltando:
                st.info("Preencha a descrição do problema para os itens marcados como Ruim.")

            if st.button("✅ Finalizar e Enviar Checklist", use_container_width=True, disabled=bool(descricoes_faltando)):
                itens_para_salvar = []
                for chave, avaliacao in dados["respostas"].items():
                    categoria, item = chave.split("::")
                    registro = {
                        "categoria": categoria,
                        "item": item,
                        "avaliacao": avaliacao,
                        "descricao_problema": None,
                        "arquivo_path": None,
                    }
                    if avaliacao == "Ruim":
                        ev = evidencias.get(chave, {})
                        registro["descricao_problema"] = ev.get("descricao")
                        registro["arquivo_path"] = salvar_arquivo(ev.get("arquivo"))
                    itens_para_salvar.append(registro)

                inserir_inspecao(
                    dados["matricula"],
                    dados["predio"],
                    dados["linha"],
                    dados["turno"],
                    dados["colaborador"],
                    itens_para_salvar,
                    foto_geral_path=salvar_arquivo(foto_geral),
                )
                status_final = "🔴 Manutenção" if itens_ruim else "🟢 Apto"
                st.success(f"Checklist enviado com sucesso! Status da paleteira: {status_final}")
                del st.session_state["dados_gerais"]
                st.balloons()


def tela_gestao():
    st.title("📊 Painel de Gestão — Paleteiras")

    status_rows = listar_status_atual()
    if status_rows:
        st.subheader("Status Atual das Paleteiras")
        tabela = [
            {
                "Matrícula": r["matricula"],
                "Prédio": r["predio"],
                "Linha": r["linha"],
                "Status": "🟢 Apto" if r["status_geral"] == "Apto" else "🔴 Manutenção",
                "Última inspeção": datetime.fromisoformat(r["data_hora"]).strftime("%d/%m/%Y %H:%M"),
            }
            for r in status_rows
        ]
        st.dataframe(tabela, use_container_width=True, hide_index=True)
    else:
        st.info("Nenhuma inspeção registrada ainda.")

    st.divider()
    st.subheader("Histórico de Inspeções")

    col1, col2, col3, col4 = st.columns(4)
    with col1:
        f_predio = st.selectbox("Prédio", ["Todos"] + PREDIOS)
    with col2:
        f_matricula = st.text_input("Matrícula")
    with col3:
        f_turno = st.selectbox("Turno", ["Todos"] + TURNOS)
    with col4:
        f_data = st.date_input("Data", value=None)

    apenas_problemas = st.checkbox("Mostrar apenas equipamentos com problema (Manutenção)")

    filtros = {
        "predio": None if f_predio == "Todos" else f_predio,
        "matricula": f_matricula or None,
        "turno": None if f_turno == "Todos" else f_turno,
        "data": f_data.isoformat() if isinstance(f_data, date) else None,
        "apenas_problemas": apenas_problemas,
    }

    inspecoes = listar_inspecoes(filtros)

    if not inspecoes:
        st.info("Nenhuma inspeção encontrada com os filtros aplicados.")
    else:
        for insp in inspecoes:
            status_emoji = "🟢" if insp["status_geral"] == "Apto" else "🔴"
            titulo = (
                f"{status_emoji} Matrícula {insp['matricula']} — {insp['predio']} / {insp['linha']} — "
                f"{datetime.fromisoformat(insp['data_hora']).strftime('%d/%m/%Y %H:%M')}"
            )
            with st.expander(titulo):
                st.write(f"**Colaborador:** {insp['colaborador']}")
                st.write(f"**Turno:** {insp['turno']}")
                if insp.get("foto_geral_path"):
                    caminho_geral = Path(__file__).parent / insp["foto_geral_path"]
                    if caminho_geral.suffix.lower() in [".jpg", ".jpeg", ".png"]:
                        st.image(str(caminho_geral), width=300, caption="Foto da paleteira")
                    elif caminho_geral.suffix.lower() in [".mp4", ".mov"]:
                        st.video(str(caminho_geral))
                itens = itens_da_inspecao(insp["id"])
                for item in itens:
                    emoji = {"Excelente": "🟢", "Bom": "🟡", "Ruim": "🔴"}[item["avaliacao"]]
                    st.write(f"{emoji} **{item['item']}** ({item['categoria']}): {item['avaliacao']}")
                    if item["avaliacao"] == "Ruim":
                        if item["descricao_problema"]:
                            st.caption(f"Descrição: {item['descricao_problema']}")
                        if item["arquivo_path"]:
                            caminho = Path(__file__).parent / item["arquivo_path"]
                            if caminho.suffix.lower() in [".jpg", ".jpeg", ".png"]:
                                st.image(str(caminho), width=300)
                            elif caminho.suffix.lower() in [".mp4", ".mov"]:
                                st.video(str(caminho))

    st.divider()
    botoes_relatorio()


def botoes_relatorio():
    st.subheader("Exportar relatório de inspeções")
    dados = relatorio_completo()
    if not dados:
        st.info("Nenhuma inspeção registrada ainda.")
        return

    campos = list(dados[0].keys())
    nome_base = f"relatorio_inspecoes_{date.today().isoformat()}"

    col1, col2 = st.columns(2)
    with col1:
        buffer_csv = io.StringIO()
        writer = csv.DictWriter(buffer_csv, fieldnames=campos)
        writer.writeheader()
        for linha in dados:
            writer.writerow(dict(linha))
        st.download_button(
            "📥 Baixar CSV",
            data=buffer_csv.getvalue().encode("utf-8-sig"),
            file_name=f"{nome_base}.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with col2:
        workbook = Workbook()
        planilha = workbook.active
        planilha.title = "Inspeções"
        planilha.append(campos)
        for linha in dados:
            planilha.append([linha.get(campo) for campo in campos])
        buffer_xlsx = io.BytesIO()
        workbook.save(buffer_xlsx)
        st.download_button(
            "📥 Baixar Excel",
            data=buffer_xlsx.getvalue(),
            file_name=f"{nome_base}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.caption(f"{len(dados)} registros de itens de inspeção disponíveis.")


def tela_admin():
    st.title("🛡️ Administração")

    aba_usuarios, aba_relatorios = st.tabs(["Usuários", "Relatórios"])

    with aba_usuarios:
        st.subheader("Cadastro de novo usuário")
        with st.form("novo_usuario", clear_on_submit=True):
            col1, col2 = st.columns(2)
            with col1:
                novo_login = st.text_input("Login")
                novo_nome = st.text_input("Nome completo")
                nova_matricula = st.text_input("Matrícula do colaborador")
            with col2:
                novo_papel = st.selectbox("Papel", ["colaborador", "gestor"])
                nova_senha_cad = st.text_input("Senha inicial", type="password")
            criar = st.form_submit_button("Cadastrar usuário")
        if criar:
            if not (novo_login and novo_nome and nova_senha_cad):
                st.error("Preencha login, nome e senha.")
            else:
                try:
                    criar_usuario(
                        novo_login.strip(),
                        novo_nome.strip(),
                        nova_senha_cad,
                        novo_papel,
                        matricula=nova_matricula.strip() or None,
                    )
                    st.success(f"Usuário '{novo_login}' cadastrado.")
                    st.rerun()
                except Exception:
                    st.error("Já existe um usuário com esse login.")

        st.divider()
        st.subheader("Usuários cadastrados")
        usuarios = listar_usuarios()
        for u in usuarios:
            status_txt = "🟢 Ativo" if u["ativo"] else "🔴 Bloqueado"
            matricula_txt = f" — Matrícula {u['matricula']}" if u.get("matricula") else ""
            with st.expander(
                f"{u['nome']} — {u['usuario']} ({u['papel']}){matricula_txt} — {status_txt}"
            ):
                col1, col2, col3 = st.columns(3)
                with col1:
                    nova_senha = st.text_input(
                        "Nova senha", type="password", key=f"senha_{u['id']}"
                    )
                    if st.button("Resetar senha", key=f"reset_{u['id']}"):
                        if nova_senha:
                            resetar_senha(u["id"], nova_senha)
                            st.success("Senha redefinida.")
                        else:
                            st.warning("Informe a nova senha.")
                with col2:
                    if u["ativo"]:
                        if st.button("Bloquear", key=f"bloquear_{u['id']}"):
                            definir_status_usuario(u["id"], False)
                            st.rerun()
                    else:
                        if st.button("Desbloquear", key=f"desbloquear_{u['id']}"):
                            definir_status_usuario(u["id"], True)
                            st.rerun()

    with aba_relatorios:
        botoes_relatorio()


if "usuario_logado" not in st.session_state:
    tela_login()
else:
    usuario_logado = st.session_state["usuario_logado"]
    st.sidebar.write(f"👤 **{usuario_logado['nome']}**")
    st.sidebar.caption(f"Papel: {usuario_logado['papel'].capitalize()}")
    if st.sidebar.button("Sair"):
        del st.session_state["usuario_logado"]
        st.session_state.pop("dados_gerais", None)
        st.rerun()

    if usuario_logado["papel"] in ("gestor", "admin"):
        pagina = st.sidebar.radio("Navegação", ["📊 Painel de Gestão", "🛡️ Administração"])
        if pagina == "📊 Painel de Gestão":
            tela_gestao()
        else:
            tela_admin()
    else:
        tela_colaborador()


