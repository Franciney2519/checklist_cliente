"""Checklist Digital de Inspeção — Paleteira Manual (Matrim)."""
import csv
import io
import uuid
from datetime import date, datetime
from pathlib import Path

import cv2
import numpy as np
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
    marcar_assinada,
    relatorio_completo,
    resetar_senha,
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

ACCENT = "#ec3013"
ACCENT_PRESSED = "#ae1800"

TOKENS_TEMA = {
    False: {  # escuro (padrão)
        "page": "#0e0d0d",
        "bg": "#201e1d",
        "surface": "#2d2b2b",
        "border": "#444141",
        "text": "#f3f2f2",
        "muted": "#9b9797",
        "strongtext": "#d7d3d3",
    },
    True: {  # claro
        "page": "#dedbd8",
        "bg": "#f3f2f2",
        "surface": "#eae9e9",
        "border": "#bab6b6",
        "text": "#201e1d",
        "muted": "#605d5d",
        "strongtext": "#444141",
    },
}


def aplicar_tema():
    st.session_state.setdefault("tema_claro", False)
    t = TOKENS_TEMA[st.session_state["tema_claro"]]

    st.markdown(
        f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Archivo:wght@400;600;800&display=swap');

        html, body, [class*="css"] {{
            font-family: 'Archivo', system-ui, sans-serif !important;
        }}
        h1, h2, h3, h4, h5, h6 {{
            font-weight: 800 !important;
            letter-spacing: -0.02em;
            color: {t['text']} !important;
        }}

        body, .stApp {{
            background-color: {t['bg']} !important;
            color: {t['text']} !important;
        }}
        [data-testid="stHeader"] {{ background-color: transparent !important; }}
        [data-testid="stSidebar"] {{
            background-color: {t['surface']} !important;
            border-right: 2px solid {t['border']} !important;
        }}

        p, span, label, li, div {{ color: {t['text']}; }}
        [data-testid="stCaptionContainer"], small, .stCaption {{
            color: {t['muted']} !important;
        }}
        hr, [data-testid="stDivider"] {{
            border-color: {t['border']} !important;
            background-color: {t['border']} !important;
        }}

        /* Reduz margens laterais em telas pequenas para aproveitar melhor o espaço */
        .block-container {{
            padding-top: 1.5rem;
            padding-bottom: 3rem;
            padding-left: 1rem;
            padding-right: 1rem;
            max-width: 720px;
        }}

        /* Cantos retos em tudo (design system Modernist: radius 0) */
        .stButton > button,
        .stDownloadButton > button,
        .stFormSubmitButton > button,
        .stTextInput input,
        .stTextArea textarea,
        .stSelectbox > div > div,
        div[data-baseweb="select"] > div,
        .stFileUploader section {{
            border-radius: 0px !important;
        }}

        .stTextInput input, .stTextArea textarea,
        div[data-baseweb="select"] > div,
        .stFileUploader section {{
            background-color: {t['surface']} !important;
            color: {t['text']} !important;
            border: 2px solid {t['border']} !important;
        }}

        /* Alvos de toque maiores para dedo em vez de mouse; botões secundários usam a superfície */
        .stButton > button,
        .stDownloadButton > button,
        .stFormSubmitButton > button {{
            min-height: 3rem;
            font-size: 1rem;
            font-weight: 800;
            border-width: 2px;
            background-color: {t['surface']};
            color: {t['text']};
            border-color: {t['border']};
        }}
        .stButton > button:active,
        .stDownloadButton > button:active,
        .stFormSubmitButton > button:active {{
            background-color: {t['border']};
        }}

        /* Botão primário (type="primary") usa o acento vermelho fixo nos dois temas */
        .stButton > button[kind="primary"],
        .stFormSubmitButton > button[kind="primary"],
        .stDownloadButton > button[kind="primary"] {{
            background-color: {ACCENT} !important;
            color: {t['bg']} !important;
            border-color: {ACCENT} !important;
        }}
        .stButton > button[kind="primary"]:active,
        .stFormSubmitButton > button[kind="primary"]:active,
        .stDownloadButton > button[kind="primary"]:active {{
            background-color: {ACCENT_PRESSED} !important;
            border-color: {ACCENT_PRESSED} !important;
        }}

        /* Barra de progresso do checklist item-a-item */
        .stProgress > div > div > div {{
            background-color: {ACCENT} !important;
        }}
        .stProgress > div > div {{
            background-color: {t['surface']} !important;
        }}

        /* Opções de rádio (Excelente/Bom/Ruim) mais espaçadas para não errar o toque */
        div[role="radiogroup"] label {{
            padding: 0.35rem 0.6rem;
            margin-right: 0.4rem;
        }}

        input, textarea, select {{
            font-size: 16px !important; /* evita zoom automático no iOS ao focar campos */
        }}

        /* Evita rolagem horizontal indesejada em telas estreitas */
        .main .block-container {{
            overflow-x: hidden;
        }}

        @media (max-width: 480px) {{
            h1 {{ font-size: 1.5rem; }}
            h2, .stSubheader {{ font-size: 1.15rem; }}
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def botao_alternar_tema(key):
    rotulo = "☀️ Modo claro" if not st.session_state.get("tema_claro") else "🌙 Modo escuro"
    if st.button(rotulo, key=key):
        st.session_state["tema_claro"] = not st.session_state.get("tema_claro", False)
        st.rerun()


aplicar_tema()

PREDIOS = ["Prédio 1", "Prédio 2", "Prédio 3", "Prédio 4"]
TURNOS = ["1º Turno", "2º Turno", "3º Turno", "Administrativo"]

ITENS_FLAT = [
    (categoria, item) for categoria, itens in ITENS_CHECKLIST.items() for item in itens
]

CAUSAS_COMUNS = [
    "Vazando óleo",
    "Roda travando",
    "Folga excessiva",
    "Trinca",
    "Não eleva",
    "Etiqueta ilegível",
]

TIPOS_MIDIA = ["jpg", "jpeg", "png", "mp4", "mov"]


def decodificar_qr(foto):
    """Recebe uma foto (UploadedFile) e tenta ler um QR Code nela. Retorna o texto ou None."""
    if foto is None:
        return None
    dados = np.frombuffer(foto.getvalue(), np.uint8)
    imagem = cv2.imdecode(dados, cv2.IMREAD_COLOR)
    if imagem is None:
        return None
    detector = cv2.QRCodeDetector()
    valor, _, _ = detector.detectAndDecode(imagem)
    return valor.strip() or None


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
    botao_alternar_tema("tema_toggle_login")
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


def _limpar_estado_colaborador():
    prefixos = ("colab_", "desc_txt_", "cam_problema_", "up_problema_", "cam_geral", "up_geral")
    for chave in list(st.session_state.keys()):
        if chave.startswith(prefixos):
            del st.session_state[chave]


def _avancar_ou_resumo(idx):
    if idx + 1 >= len(ITENS_FLAT):
        st.session_state["colab_tela"] = "resumo"
    else:
        st.session_state["colab_idx"] = idx + 1
        st.session_state["colab_tela"] = "item"


def tela_colaborador():
    usuario_logado = st.session_state["usuario_logado"]
    st.session_state.setdefault("colab_tela", "home")
    tela = st.session_state["colab_tela"]

    if tela == "home":
        _tela_colab_home(usuario_logado)
    elif tela == "equipamento":
        _tela_colab_equipamento()
    elif tela == "item":
        _tela_colab_item()
    elif tela == "problema":
        _tela_colab_problema()
    elif tela == "resumo":
        _tela_colab_resumo(usuario_logado)
    else:
        _tela_colab_sucesso()


def _tela_colab_home(usuario_logado):
    botao_alternar_tema("tema_toggle_home")
    st.title("🔧 Checklist de Paleteira")
    st.caption(f"Colaborador: {usuario_logado['nome']} · Matrim · inspeção diária")

    st.subheader("Iniciar inspeção")
    metodo = st.radio(
        "Como identificar a paleteira?",
        ["📷 Escanear QR Code", "⌨️ Digitar matrícula"],
        horizontal=True,
        key="home_metodo_identificacao",
    )

    matricula = ""
    if metodo == "📷 Escanear QR Code":
        foto_qr = st.camera_input("Aponte a câmera para o QR Code da paleteira", key="home_qr_foto")
        if foto_qr is not None:
            lida = decodificar_qr(foto_qr)
            if lida:
                st.success(f"✅ Matrícula lida: {lida}")
                matricula = lida
            else:
                st.warning(
                    "Não consegui ler o QR Code nessa foto. Tire novamente, com mais luz e "
                    "foco, ou use a opção de digitar."
                )
    else:
        matricula = st.text_input(
            "Digitar matrícula da paleteira", placeholder="Ex: 123613", key="home_matricula"
        )

    if st.button(
        "Iniciar inspeção →",
        use_container_width=True,
        type="primary",
        disabled=not matricula.strip(),
    ):
        st.session_state["colab_matricula"] = matricula.strip()
        st.session_state["colab_tela"] = "equipamento"
        st.rerun()

    st.divider()
    st.subheader("Minhas últimas inspeções")
    minhas = listar_inspecoes({"colaborador": usuario_logado["nome"], "limite": 5})
    if not minhas:
        st.caption("Nenhuma inspeção registrada ainda.")
    else:
        for insp in minhas:
            emoji = "🟢" if insp["status_geral"] == "Apto" else "🔴"
            data_fmt = datetime.fromisoformat(insp["data_hora"]).strftime("%d/%m %H:%M")
            st.write(
                f"{emoji} **{insp['matricula']}** — {insp['predio']} / {insp['linha']} · {data_fmt}"
            )


def _tela_colab_equipamento():
    matricula = st.session_state["colab_matricula"]

    if st.button("← Voltar"):
        st.session_state["colab_tela"] = "home"
        st.rerun()

    st.title(matricula)
    ultimas = listar_inspecoes({"matricula": matricula, "limite": 5})

    if ultimas and ultimas[0]["status_geral"] == "Manutenção":
        st.error(
            "⚠️ Última inspeção desta paleteira foi reprovada. "
            "Verifique com a manutenção antes de usar."
        )

    with st.form("form_equipamento"):
        predio = st.selectbox("Prédio", PREDIOS)
        linha = st.text_input("Linha", placeholder="Ex: Linha 02")
        turno = st.selectbox("Turno", TURNOS)

        st.write("📷 Foto da paleteira (opcional)")
        metodo_foto = st.radio(
            "Como registrar?",
            ["Não anexar", "Tirar foto agora", "Anexar arquivo"],
            horizontal=True,
            key="equip_metodo_foto",
        )
        foto_geral = None
        if metodo_foto == "Tirar foto agora":
            foto_geral = st.camera_input("Aponte a câmera para a paleteira", key="cam_geral")
        elif metodo_foto == "Anexar arquivo":
            foto_geral = st.file_uploader(
                "Escolha uma foto ou vídeo", type=TIPOS_MIDIA, key="up_geral"
            )

        comecar = st.form_submit_button(
            "Começar checklist →", use_container_width=True, type="primary"
        )

    if comecar:
        if not linha.strip():
            st.error("Informe a linha.")
        else:
            st.session_state["colab_predio"] = predio
            st.session_state["colab_linha"] = linha.strip()
            st.session_state["colab_turno"] = turno
            st.session_state["colab_foto_geral_path"] = salvar_arquivo(foto_geral)
            st.session_state["colab_idx"] = 0
            st.session_state["colab_respostas"] = {}
            st.session_state["colab_problemas"] = {}
            st.session_state["colab_tela"] = "item"
            st.rerun()

    if ultimas:
        st.divider()
        st.subheader("Histórico recente")
        for insp in ultimas:
            emoji = "🟢" if insp["status_geral"] == "Apto" else "🔴"
            data_fmt = datetime.fromisoformat(insp["data_hora"]).strftime("%d/%m/%Y %H:%M")
            st.write(f"{emoji} {data_fmt} — {insp['status_geral']} · {insp['colaborador']}")


def _tela_colab_item():
    idx = st.session_state["colab_idx"]
    total = len(ITENS_FLAT)
    categoria, item = ITENS_FLAT[idx]

    if idx > 0:
        if st.button("← Voltar"):
            st.session_state["colab_idx"] = idx - 1
            st.rerun()

    st.caption(f"Item {idx + 1} de {total} · {categoria} · {st.session_state['colab_matricula']}")
    st.progress(idx / total)
    st.title(item)

    if st.button("✅ Excelente — sem desgaste", use_container_width=True, key=f"aval_exc_{idx}"):
        st.session_state["colab_respostas"][idx] = "Excelente"
        _avancar_ou_resumo(idx)
        st.rerun()
    if st.button("🟡 Bom — desgaste normal", use_container_width=True, key=f"aval_bom_{idx}"):
        st.session_state["colab_respostas"][idx] = "Bom"
        _avancar_ou_resumo(idx)
        st.rerun()
    if st.button(
        "🔴 Ruim — abre foto e descrição",
        use_container_width=True,
        type="primary",
        key=f"aval_ruim_{idx}",
    ):
        st.session_state["colab_respostas"][idx] = "Ruim"
        st.session_state["colab_tela"] = "problema"
        st.rerun()


def _tela_colab_problema():
    idx = st.session_state["colab_idx"]
    categoria, item = ITENS_FLAT[idx]
    chave_desc = f"desc_txt_{idx}"
    st.session_state.setdefault(chave_desc, "")

    st.error(f"⚠️ Problema encontrado — {item}")

    st.write("📷 Foto do problema")
    metodo = st.radio(
        "Como registrar a foto?",
        ["Tirar foto agora", "Anexar arquivo", "Sem foto"],
        horizontal=True,
        key=f"metodo_foto_problema_{idx}",
    )
    arquivo = None
    if metodo == "Tirar foto agora":
        arquivo = st.camera_input("Foto do problema", key=f"cam_problema_{idx}")
    elif metodo == "Anexar arquivo":
        arquivo = st.file_uploader(
            "Selecione uma foto ou vídeo", type=TIPOS_MIDIA, key=f"up_problema_{idx}"
        )

    st.write("Causas comuns (toque para preencher)")
    colunas = st.columns(3)
    for i, causa in enumerate(CAUSAS_COMUNS):
        with colunas[i % 3]:
            if st.button(causa, key=f"causa_{idx}_{i}", use_container_width=True):
                st.session_state[chave_desc] = causa
                st.rerun()

    descricao = st.text_area("Detalhe em uma frase *", key=chave_desc)

    col_a, col_b = st.columns(2)
    with col_a:
        if st.button("← Voltar e reavaliar", use_container_width=True):
            st.session_state["colab_respostas"].pop(idx, None)
            st.session_state["colab_tela"] = "item"
            st.rerun()
    with col_b:
        if st.button(
            "Salvar e continuar →",
            use_container_width=True,
            type="primary",
            disabled=not descricao.strip(),
        ):
            st.session_state["colab_problemas"][idx] = {
                "descricao": descricao.strip(),
                "arquivo_path": salvar_arquivo(arquivo),
            }
            _avancar_ou_resumo(idx)
            st.rerun()


def _tela_colab_resumo(usuario_logado):
    matricula = st.session_state["colab_matricula"]
    respostas = st.session_state["colab_respostas"]
    tem_ruim = any(v == "Ruim" for v in respostas.values())
    status = "🔴 Manutenção" if tem_ruim else "🟢 Apto"

    st.title(f"{matricula} · {status}")
    st.caption("Toque em um item para reabri-lo")

    emojis = {"Excelente": "🟢", "Bom": "🟡", "Ruim": "🔴"}
    for idx, (categoria, item) in enumerate(ITENS_FLAT):
        avaliacao = respostas.get(idx, "—")
        emoji = emojis.get(avaliacao, "⚪")
        if st.button(f"{emoji} {item} — {avaliacao}", key=f"resumo_{idx}", use_container_width=True):
            st.session_state["colab_idx"] = idx
            st.session_state["colab_tela"] = "item"
            st.rerun()

    st.divider()
    if st.button("✅ Enviar checklist", use_container_width=True, type="primary"):
        itens_para_salvar = []
        for idx, (categoria, item) in enumerate(ITENS_FLAT):
            avaliacao = respostas.get(idx)
            problema = st.session_state["colab_problemas"].get(idx, {})
            itens_para_salvar.append(
                {
                    "categoria": categoria,
                    "item": item,
                    "avaliacao": avaliacao,
                    "descricao_problema": problema.get("descricao"),
                    "arquivo_path": problema.get("arquivo_path"),
                }
            )

        inserir_inspecao(
            matricula,
            st.session_state["colab_predio"],
            st.session_state["colab_linha"],
            st.session_state["colab_turno"],
            usuario_logado["nome"],
            itens_para_salvar,
            foto_geral_path=st.session_state.get("colab_foto_geral_path"),
        )
        st.session_state["colab_status_final"] = status
        st.session_state["colab_tela"] = "sucesso"
        st.rerun()


def _tela_colab_sucesso():
    status = st.session_state.get("colab_status_final", "")
    st.title("✅ Checklist enviado!")
    st.subheader(status)

    if "Manutenção" in status:
        st.warning("🔔 Manutenção avisada — os itens reprovados foram registrados para o prédio.")

    if st.button("Inspecionar outra paleteira", use_container_width=True, type="primary"):
        _limpar_estado_colaborador()
        st.session_state["colab_tela"] = "home"
        st.rerun()
    if st.button("Voltar ao início", use_container_width=True):
        _limpar_estado_colaborador()
        st.session_state["colab_tela"] = "home"
        st.rerun()


def tela_gestao():
    botao_alternar_tema("tema_toggle_gestao")
    st.title("📊 Painel de Gestão — Paleteiras")

    status_rows = listar_status_atual()

    if status_rows:
        total_aptas = sum(1 for r in status_rows if r["status_geral"] == "Apto")
        total_manutencao = sum(1 for r in status_rows if r["status_geral"] == "Manutenção")
        pendentes_assinatura = [
            r
            for r in status_rows
            if r["status_geral"] == "Manutenção" and not r.get("assinada_por")
        ]
        col_a, col_b, col_c = st.columns(3)
        col_a.metric("Aptas", total_aptas)
        col_b.metric("Manutenção", total_manutencao)
        col_c.metric("A assinar", len(pendentes_assinatura))
        st.divider()

        if pendentes_assinatura:
            st.subheader("Pendentes de assinatura")
            for r in pendentes_assinatura:
                data_fmt = datetime.fromisoformat(r["data_hora"]).strftime("%d/%m/%Y %H:%M")
                col_info, col_acao = st.columns([3, 1])
                with col_info:
                    st.write(f"🔴 **{r['matricula']}** — {r['predio']} / {r['linha']} · {data_fmt}")
                with col_acao:
                    if st.button("Assinar", key=f"assinar_{r['id']}", use_container_width=True):
                        marcar_assinada(r["id"], st.session_state["usuario_logado"]["nome"])
                        st.rerun()
            st.divider()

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
                if insp["status_geral"] == "Manutenção":
                    if insp.get("assinada_por"):
                        assinada_fmt = datetime.fromisoformat(insp["assinada_em"]).strftime(
                            "%d/%m/%Y %H:%M"
                        )
                        st.caption(f"✅ Assinado por {insp['assinada_por']} em {assinada_fmt}")
                    else:
                        if st.button(
                            "Assinar inspeção", key=f"assinar_hist_{insp['id']}"
                        ):
                            marcar_assinada(insp["id"], st.session_state["usuario_logado"]["nome"])
                            st.rerun()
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
        _limpar_estado_colaborador()
        st.rerun()

    if usuario_logado["papel"] in ("gestor", "admin"):
        pagina = st.sidebar.radio("Navegação", ["📊 Painel de Gestão", "🛡️ Administração"])
        if pagina == "📊 Painel de Gestão":
            tela_gestao()
        else:
            tela_admin()
    else:
        tela_colaborador()


