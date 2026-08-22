-- Execute este script no Supabase: SQL Editor > New query > Run

CREATE TABLE IF NOT EXISTS usuarios (
    id SERIAL PRIMARY KEY,
    usuario TEXT NOT NULL UNIQUE,
    nome TEXT NOT NULL,
    matricula TEXT,
    papel TEXT NOT NULL CHECK (papel IN ('colaborador', 'gestor', 'admin')),
    salt TEXT NOT NULL,
    senha_hash TEXT NOT NULL,
    ativo INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE IF NOT EXISTS inspecoes (
    id SERIAL PRIMARY KEY,
    matricula TEXT NOT NULL,
    predio TEXT NOT NULL,
    linha TEXT NOT NULL,
    turno TEXT NOT NULL,
    colaborador TEXT NOT NULL,
    data_hora TEXT NOT NULL,
    status_geral TEXT NOT NULL,
    foto_geral_path TEXT
);

CREATE TABLE IF NOT EXISTS itens_inspecao (
    id SERIAL PRIMARY KEY,
    inspecao_id INTEGER NOT NULL REFERENCES inspecoes (id),
    categoria TEXT NOT NULL,
    item TEXT NOT NULL,
    avaliacao TEXT NOT NULL,
    descricao_problema TEXT,
    arquivo_path TEXT
);

-- Este app usa login/senha próprios (tabela "usuarios"), não o Supabase Auth.
-- Por isso desativamos o RLS (Row Level Security) aqui: o controle de acesso
-- é feito inteiramente pelo app Streamlit, que roda no servidor (a chave da
-- API não é exposta ao navegador do colaborador).
ALTER TABLE usuarios DISABLE ROW LEVEL SECURITY;
ALTER TABLE inspecoes DISABLE ROW LEVEL SECURITY;
ALTER TABLE itens_inspecao DISABLE ROW LEVEL SECURITY;
