"""Camada de acesso ao banco de dados (Supabase) do Checklist Digital de Paleteiras."""
import hashlib
import os
import secrets
from datetime import datetime
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from supabase import Client, create_client

load_dotenv()

FUSO_MANAUS = ZoneInfo("America/Manaus")


def agora_manaus():
    return datetime.now(FUSO_MANAUS)


def _get_config(chave):
    valor = os.environ.get(chave)
    if valor:
        return valor
    try:
        import streamlit as st

        return st.secrets.get(chave)
    except Exception:
        return None


SUPABASE_URL = _get_config("SUPABASE_URL")
SUPABASE_KEY = _get_config("SUPABASE_KEY")

ITENS_CHECKLIST = {
    "Estrutura": [
        "Estrutura geral",
        "Garfos",
        "Rodas",
        "Alavanca",
    ],
    "Sistema Hidráulico": [
        "Vazamento de óleo",
        "Bomba hidráulica",
        "Elevação/descida",
    ],
    "Segurança": [
        "Trava de segurança",
        "Sinalização/identificação",
        "Etiqueta de inspeção",
    ],
}

_client: Client | None = None


def get_client() -> Client:
    global _client
    if not SUPABASE_URL or not SUPABASE_KEY:
        raise RuntimeError(
            "SUPABASE_URL / SUPABASE_KEY não configuradas. Crie um arquivo .env "
            "(veja .env.example)."
        )
    if _client is None:
        _client = create_client(SUPABASE_URL, SUPABASE_KEY)
    return _client


def init_db():
    """As tabelas são criadas previamente no Supabase via schema.sql (SQL Editor).
    Aqui apenas garantimos que existam os usuários padrão."""
    client = get_client()
    total = len(client.table("usuarios").select("id").execute().data)
    if total == 0:
        criar_usuario("colaborador", "Colaborador Padrão", "colaborador123", "colaborador")
        criar_usuario("gestor", "Gestor Padrão", "gestor123", "gestor")
        criar_usuario("admin", "Administrador", "admin123", "admin")


def _hash_senha(senha, salt):
    return hashlib.pbkdf2_hmac("sha256", senha.encode(), bytes.fromhex(salt), 100_000).hex()


def criar_usuario(usuario, nome, senha, papel, matricula=None):
    salt = secrets.token_hex(16)
    senha_hash = _hash_senha(senha, salt)
    client = get_client()
    client.table("usuarios").insert(
        {
            "usuario": usuario,
            "nome": nome,
            "matricula": matricula,
            "papel": papel,
            "salt": salt,
            "senha_hash": senha_hash,
            "ativo": 1,
        }
    ).execute()


def autenticar(usuario, senha):
    client = get_client()
    resultado = client.table("usuarios").select("*").eq("usuario", usuario).execute()
    if not resultado.data:
        return None
    row = resultado.data[0]
    if not row["ativo"]:
        return "bloqueado"
    if _hash_senha(senha, row["salt"]) != row["senha_hash"]:
        return None
    return {
        "usuario": row["usuario"],
        "nome": row["nome"],
        "papel": row["papel"],
        "matricula": row.get("matricula"),
    }


def listar_usuarios():
    client = get_client()
    resultado = (
        client.table("usuarios")
        .select("id, usuario, nome, matricula, papel, ativo")
        .order("papel")
        .order("nome")
        .execute()
    )
    return resultado.data


def resetar_senha(usuario_id, nova_senha):
    salt = secrets.token_hex(16)
    senha_hash = _hash_senha(nova_senha, salt)
    client = get_client()
    client.table("usuarios").update({"salt": salt, "senha_hash": senha_hash}).eq(
        "id", usuario_id
    ).execute()


def definir_status_usuario(usuario_id, ativo):
    client = get_client()
    client.table("usuarios").update({"ativo": 1 if ativo else 0}).eq("id", usuario_id).execute()


def inserir_inspecao(matricula, predio, linha, turno, colaborador, itens, foto_geral_path=None):
    """itens: lista de dicts com categoria, item, avaliacao, descricao_problema, arquivo_path"""
    status_geral = "Manutenção" if any(i["avaliacao"] == "Ruim" for i in itens) else "Apto"
    client = get_client()
    resultado = (
        client.table("inspecoes")
        .insert(
            {
                "matricula": matricula,
                "predio": predio,
                "linha": linha,
                "turno": turno,
                "colaborador": colaborador,
                "data_hora": agora_manaus().isoformat(),
                "status_geral": status_geral,
                "foto_geral_path": foto_geral_path,
            }
        )
        .execute()
    )
    inspecao_id = resultado.data[0]["id"]

    linhas_itens = [
        {
            "inspecao_id": inspecao_id,
            "categoria": i["categoria"],
            "item": i["item"],
            "avaliacao": i["avaliacao"],
            "descricao_problema": i.get("descricao_problema"),
            "arquivo_path": i.get("arquivo_path"),
        }
        for i in itens
    ]
    if linhas_itens:
        client.table("itens_inspecao").insert(linhas_itens).execute()

    return inspecao_id


def listar_status_atual():
    """Retorna o status mais recente de cada matrícula."""
    client = get_client()
    resultado = client.table("inspecoes").select("*").order("data_hora", desc=True).execute()
    vistas = set()
    ultimas = []
    for row in resultado.data:
        if row["matricula"] not in vistas:
            vistas.add(row["matricula"])
            ultimas.append(row)
    return ultimas


def listar_inspecoes(filtros=None):
    filtros = filtros or {}
    client = get_client()
    query = client.table("inspecoes").select("*")
    if filtros.get("predio"):
        query = query.eq("predio", filtros["predio"])
    if filtros.get("linha"):
        query = query.eq("linha", filtros["linha"])
    if filtros.get("matricula"):
        query = query.eq("matricula", filtros["matricula"])
    if filtros.get("turno"):
        query = query.eq("turno", filtros["turno"])
    if filtros.get("colaborador"):
        query = query.eq("colaborador", filtros["colaborador"])
    if filtros.get("data"):
        query = query.like("data_hora", f"{filtros['data']}%")
    if filtros.get("apenas_problemas"):
        query = query.eq("status_geral", "Manutenção")
    query = query.order("data_hora", desc=True)
    if filtros.get("limite"):
        query = query.limit(filtros["limite"])
    return query.execute().data


def marcar_assinada(inspecao_id, gestor_nome):
    client = get_client()
    client.table("inspecoes").update(
        {"assinada_por": gestor_nome, "assinada_em": agora_manaus().isoformat()}
    ).eq("id", inspecao_id).execute()


def itens_da_inspecao(inspecao_id):
    client = get_client()
    resultado = (
        client.table("itens_inspecao").select("*").eq("inspecao_id", inspecao_id).execute()
    )
    return resultado.data


def relatorio_completo():
    """Retorna todas as inspeções com seus itens, para exportação em relatório."""
    client = get_client()
    inspecoes = client.table("inspecoes").select("*").order("data_hora", desc=True).execute().data
    itens = client.table("itens_inspecao").select("*").execute().data

    itens_por_inspecao = {}
    for item in itens:
        itens_por_inspecao.setdefault(item["inspecao_id"], []).append(item)

    linhas = []
    for insp in inspecoes:
        relacionados = itens_por_inspecao.get(insp["id"], [])
        if not relacionados:
            linhas.append(
                {
                    "inspecao_id": insp["id"],
                    "matricula": insp["matricula"],
                    "predio": insp["predio"],
                    "linha": insp["linha"],
                    "turno": insp["turno"],
                    "colaborador": insp["colaborador"],
                    "data_hora": insp["data_hora"],
                    "status_geral": insp["status_geral"],
                    "categoria": None,
                    "item": None,
                    "avaliacao": None,
                    "descricao_problema": None,
                    "arquivo_path": None,
                }
            )
        for item in relacionados:
            linhas.append(
                {
                    "inspecao_id": insp["id"],
                    "matricula": insp["matricula"],
                    "predio": insp["predio"],
                    "linha": insp["linha"],
                    "turno": insp["turno"],
                    "colaborador": insp["colaborador"],
                    "data_hora": insp["data_hora"],
                    "status_geral": insp["status_geral"],
                    "categoria": item["categoria"],
                    "item": item["item"],
                    "avaliacao": item["avaliacao"],
                    "descricao_problema": item["descricao_problema"],
                    "arquivo_path": item["arquivo_path"],
                }
            )
    return linhas


def valores_distintos(coluna):
    colunas_validas = {"predio", "linha", "matricula", "turno", "status_geral"}
    if coluna not in colunas_validas:
        raise ValueError(f"Coluna inválida: {coluna}")
    client = get_client()
    resultado = client.table("inspecoes").select(coluna).execute()
    return sorted({row[coluna] for row in resultado.data})
