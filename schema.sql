-- ============================================================
--  DistribFlow — Script SQL Completo
--  Compatível com SQLite e MySQL (com pequenas adaptações)
--  Executar: sqlite3 distribflow.db < schema.sql
-- ============================================================

PRAGMA foreign_keys = ON;

-- ─── USUÁRIOS ────────────────────────────────────────────────────────────────

CREATE TABLE IF NOT EXISTS users (
  id            INTEGER PRIMARY KEY AUTOINCREMENT,
  name          TEXT    NOT NULL,
  email         TEXT    UNIQUE NOT NULL,
  password_hash TEXT    NOT NULL,
  role          TEXT    NOT NULL DEFAULT 'filial',   -- 'filial' | 'admin'
  filial        TEXT    NOT NULL DEFAULT 'Matriz',
  filial_id     INTEGER NOT NULL DEFAULT 0,
  ativo         INTEGER NOT NULL DEFAULT 1,
  created_at    DATETIME DEFAULT CURRENT_TIMESTAMP
);

-- ─── PRODUTOS ────────────────────────────────────────────────────────────────

CREATE TABLE IF NOT EXISTS produtos (
  id             INTEGER PRIMARY KEY AUTOINCREMENT,
  codigo         TEXT    UNIQUE NOT NULL,
  nome           TEXT    NOT NULL,
  unidade        TEXT    NOT NULL DEFAULT 'UN',
  estoque_atual  INTEGER NOT NULL DEFAULT 0,
  estoque_minimo INTEGER NOT NULL DEFAULT 5,     -- alerta de estoque baixo
  ativo          INTEGER NOT NULL DEFAULT 1,
  created_at     DATETIME DEFAULT CURRENT_TIMESTAMP
);

-- ─── PEDIDOS ─────────────────────────────────────────────────────────────────

CREATE TABLE IF NOT EXISTS pedidos (
  id               INTEGER PRIMARY KEY AUTOINCREMENT,
  user_id          INTEGER NOT NULL,
  filial_id        INTEGER NOT NULL,
  filial           TEXT    NOT NULL,
  data             DATE    NOT NULL,
  status           TEXT    NOT NULL DEFAULT 'pending',   -- pending | approved | rejected
  obs              TEXT    DEFAULT '',
  motivo_rejeicao  TEXT,
  created_at       DATETIME DEFAULT CURRENT_TIMESTAMP,
  FOREIGN KEY (user_id) REFERENCES users(id)
);

-- ─── ITENS DO PEDIDO ─────────────────────────────────────────────────────────

CREATE TABLE IF NOT EXISTS itens_pedido (
  id           INTEGER PRIMARY KEY AUTOINCREMENT,
  pedido_id    INTEGER NOT NULL,
  produto_id   INTEGER NOT NULL,
  nome_produto TEXT    NOT NULL,    -- snapshot do nome na época do pedido
  quantidade   INTEGER NOT NULL,
  FOREIGN KEY (pedido_id)  REFERENCES pedidos(id)  ON DELETE CASCADE,
  FOREIGN KEY (produto_id) REFERENCES produtos(id)
);

-- ─── MOVIMENTAÇÕES DE ESTOQUE ────────────────────────────────────────────────

CREATE TABLE IF NOT EXISTS movimentacoes (
  id         INTEGER PRIMARY KEY AUTOINCREMENT,
  produto_id INTEGER NOT NULL,
  tipo       TEXT    NOT NULL,        -- 'entrada' | 'saida' | 'ajuste'
  quantidade INTEGER NOT NULL,
  pedido_id  INTEGER,                 -- referência ao pedido (se aplicável)
  descricao  TEXT,
  created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
  FOREIGN KEY (produto_id) REFERENCES produtos(id),
  FOREIGN KEY (pedido_id)  REFERENCES pedidos(id)
);

-- ─── ÍNDICES (PERFORMANCE) ───────────────────────────────────────────────────

CREATE INDEX IF NOT EXISTS idx_pedidos_status    ON pedidos(status);
CREATE INDEX IF NOT EXISTS idx_pedidos_filial    ON pedidos(filial_id);
CREATE INDEX IF NOT EXISTS idx_pedidos_data      ON pedidos(data);
CREATE INDEX IF NOT EXISTS idx_pedidos_user      ON pedidos(user_id);
CREATE INDEX IF NOT EXISTS idx_itens_pedido_id   ON itens_pedido(pedido_id);
CREATE INDEX IF NOT EXISTS idx_itens_produto_id  ON itens_pedido(produto_id);
CREATE INDEX IF NOT EXISTS idx_mov_produto       ON movimentacoes(produto_id);
CREATE INDEX IF NOT EXISTS idx_mov_tipo          ON movimentacoes(tipo);

-- ─── VIEWS ÚTEIS ─────────────────────────────────────────────────────────────

-- View: pedidos com totais
CREATE VIEW IF NOT EXISTS vw_pedidos_resumo AS
SELECT
  p.id,
  p.filial,
  p.data,
  p.status,
  p.obs,
  u.name            AS solicitante,
  COUNT(ip.id)      AS total_itens,
  SUM(ip.quantidade) AS total_unidades
FROM pedidos p
LEFT JOIN users u ON p.user_id = u.id
LEFT JOIN itens_pedido ip ON ip.pedido_id = p.id
GROUP BY p.id;

-- View: saldo de estoque com alertas
CREATE VIEW IF NOT EXISTS vw_estoque_saldo AS
SELECT
  p.id,
  p.codigo,
  p.nome,
  p.unidade,
  p.estoque_atual,
  p.estoque_minimo,
  COALESCE(SUM(CASE WHEN m.tipo='entrada' THEN m.quantidade ELSE 0 END), 0) AS total_entradas,
  COALESCE(SUM(CASE WHEN m.tipo='saida'   THEN m.quantidade ELSE 0 END), 0) AS total_saidas,
  CASE WHEN p.estoque_atual <= p.estoque_minimo THEN 'ALERTA' ELSE 'OK' END AS alerta
FROM produtos p
LEFT JOIN movimentacoes m ON m.produto_id = p.id
WHERE p.ativo = 1
GROUP BY p.id;

-- View: ranking de produtos mais solicitados
CREATE VIEW IF NOT EXISTS vw_top_produtos AS
SELECT
  pr.codigo,
  pr.nome,
  pr.unidade,
  SUM(ip.quantidade) AS total_solicitado
FROM itens_pedido ip
JOIN produtos pr ON pr.id = ip.produto_id
JOIN pedidos p ON p.id = ip.pedido_id
WHERE p.status = 'approved'
GROUP BY ip.produto_id
ORDER BY total_solicitado DESC;

-- View: consumo por filial
CREATE VIEW IF NOT EXISTS vw_consumo_filial AS
SELECT
  p.filial,
  pr.nome     AS produto,
  pr.unidade,
  SUM(ip.quantidade) AS total
FROM itens_pedido ip
JOIN pedidos p ON p.id = ip.pedido_id
JOIN produtos pr ON pr.id = ip.produto_id
WHERE p.status = 'approved'
GROUP BY p.filial, ip.produto_id
ORDER BY p.filial, total DESC;

-- ─── DADOS INICIAIS ───────────────────────────────────────────────────────────
-- Senha: admin123 (bcrypt) — troque ao subir em produção
INSERT OR IGNORE INTO users (name, email, password_hash, role, filial, filial_id)
VALUES ('Admin Sistema', 'admin@empresa.com',
  '$2a$10$rQmGM3kD5c5g5xAkW5Qz6OhXGzU8L2FnKoJdUvBxNtP9YeO3CiW3m',
  'admin', 'Matriz', 0);

INSERT OR IGNORE INTO produtos (codigo, nome, unidade, estoque_atual, estoque_minimo) VALUES
  ('PRD-001', 'Papel A4 Resma 500fls',             'CX',  150, 10),
  ('PRD-002', 'Caneta Esferográfica Azul cx/50',   'CX',   80,  5),
  ('PRD-003', 'Grampeador 26/6',                   'UN',   25,  3),
  ('PRD-004', 'Post-it 76x76mm Bloco',             'BL',  200, 20),
  ('PRD-005', 'Pasta Suspensa AZ',                 'UN',   60,  8),
  ('PRD-006', 'Marcador Permanente Preto',         'CX',   45,  5),
  ('PRD-007', 'Clips Nº 2 — Caixa 500un',         'CX',  300, 10),
  ('PRD-008', 'Envelope Branco A4 cx/100',         'CX',   90,  5),
  ('PRD-009', 'Toner HP LaserJet 85A',             'UN',   12,  2),
  ('PRD-010', 'Fita Adesiva Transparente 12mx19mm','RL',  120, 10);

-- ─── CONSULTAS ÚTEIS (para referência) ───────────────────────────────────────

-- Pedidos pendentes:
-- SELECT * FROM vw_pedidos_resumo WHERE status = 'pending';

-- Produtos com estoque baixo:
-- SELECT * FROM vw_estoque_saldo WHERE alerta = 'ALERTA';

-- Consolidado de saídas do mês:
-- SELECT produto_id, SUM(quantidade) FROM movimentacoes
-- WHERE tipo = 'saida' AND strftime('%Y-%m', created_at) = strftime('%Y-%m', 'now')
-- GROUP BY produto_id;

-- Curva ABC de consumo:
-- SELECT codigo, nome, total_solicitado,
--   SUM(total_solicitado) OVER (ORDER BY total_solicitado DESC) AS acumulado
-- FROM vw_top_produtos;
