/**
 * seed.js — Popula o banco de dados com dados iniciais
 * Executar: node seed.js
 */

const sqlite3 = require('sqlite3').verbose();
const { open } = require('sqlite');
const bcrypt = require('bcryptjs');
const path = require('path');

async function seed() {
  const db = await open({ filename: path.join(__dirname, 'distribflow.db'), driver: sqlite3.Database });
  await db.exec('PRAGMA foreign_keys = ON;');

  console.log('🌱 Iniciando seed...');

  // Criar schema completo
  await db.exec(`
    CREATE TABLE IF NOT EXISTS users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      email TEXT UNIQUE NOT NULL,
      password_hash TEXT NOT NULL,
      role TEXT NOT NULL DEFAULT 'filial',
      filial TEXT NOT NULL DEFAULT 'Matriz',
      filial_id INTEGER DEFAULT 0,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE TABLE IF NOT EXISTS produtos (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      codigo TEXT UNIQUE NOT NULL,
      nome TEXT NOT NULL,
      unidade TEXT NOT NULL DEFAULT 'UN',
      estoque_atual INTEGER DEFAULT 0,
      estoque_minimo INTEGER DEFAULT 5,
      ativo INTEGER DEFAULT 1,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE TABLE IF NOT EXISTS pedidos (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      user_id INTEGER NOT NULL,
      filial_id INTEGER NOT NULL,
      filial TEXT NOT NULL,
      data DATE NOT NULL,
      status TEXT NOT NULL DEFAULT 'pending',
      obs TEXT DEFAULT '',
      motivo_rejeicao TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      FOREIGN KEY (user_id) REFERENCES users(id)
    );

    CREATE TABLE IF NOT EXISTS itens_pedido (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      pedido_id INTEGER NOT NULL,
      produto_id INTEGER NOT NULL,
      nome_produto TEXT NOT NULL,
      quantidade INTEGER NOT NULL,
      FOREIGN KEY (pedido_id) REFERENCES pedidos(id),
      FOREIGN KEY (produto_id) REFERENCES produtos(id)
    );

    CREATE TABLE IF NOT EXISTS movimentacoes (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      produto_id INTEGER NOT NULL,
      tipo TEXT NOT NULL,
      quantidade INTEGER NOT NULL,
      pedido_id INTEGER,
      descricao TEXT,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      FOREIGN KEY (produto_id) REFERENCES produtos(id)
    );

    CREATE INDEX IF NOT EXISTS idx_pedidos_status ON pedidos(status);
    CREATE INDEX IF NOT EXISTS idx_pedidos_filial ON pedidos(filial_id);
    CREATE INDEX IF NOT EXISTS idx_pedidos_data ON pedidos(data);
    CREATE INDEX IF NOT EXISTS idx_itens_pedido ON itens_pedido(pedido_id);
  `);

  // Usuários
  const senhaHash = await bcrypt.hash('123456', 10);
  const adminHash = await bcrypt.hash('admin123', 10);

  const users = [
    ['Admin Sistema', 'admin@empresa.com', adminHash, 'admin', 'Matriz', 0],
    ['Ana Lima', 'ana@filial1.com', senhaHash, 'filial', 'Filial SP - Centro', 1],
    ['Carlos Souza', 'carlos@filial2.com', senhaHash, 'filial', 'Filial SP - Oeste', 2],
    ['Maria Santos', 'maria@rj.com', senhaHash, 'filial', 'Filial RJ', 3],
    ['João Ferreira', 'joao@mg.com', senhaHash, 'filial', 'Filial BH', 4],
  ];

  for (const u of users) {
    await db.run('INSERT OR IGNORE INTO users (name,email,password_hash,role,filial,filial_id) VALUES (?,?,?,?,?,?)', u);
  }
  console.log('✅ Usuários criados');

  // Produtos
  const produtos = [
    ['PRD-001', 'Papel A4 Resma 500fls', 'CX', 150, 10],
    ['PRD-002', 'Caneta Esferográfica Azul cx/50', 'CX', 80, 5],
    ['PRD-003', 'Grampeador 26/6', 'UN', 25, 3],
    ['PRD-004', 'Post-it 76x76mm Bloco', 'BL', 200, 20],
    ['PRD-005', 'Pasta Suspensa AZ', 'UN', 60, 8],
    ['PRD-006', 'Marcador Permanente Preto', 'CX', 45, 5],
    ['PRD-007', 'Clips Nº 2 — Caixa 500un', 'CX', 300, 10],
    ['PRD-008', 'Envelope Branco A4 cx/100', 'CX', 90, 5],
    ['PRD-009', 'Toner HP LaserJet 85A', 'UN', 12, 2],
    ['PRD-010', 'Fita Adesiva Transparente 12mx19mm', 'RL', 120, 10],
    ['PRD-011', 'Caderno 96fls Capa Dura', 'UN', 55, 5],
    ['PRD-012', 'Borracha Branca', 'CX', 80, 10],
    ['PRD-013', 'Lápis HB cx/12', 'CX', 40, 5],
    ['PRD-014', 'Tesoura 21cm', 'UN', 18, 3],
    ['PRD-015', 'Resma Papel Sulfite A3', 'CX', 30, 5],
  ];

  for (const p of produtos) {
    await db.run('INSERT OR IGNORE INTO produtos (codigo,nome,unidade,estoque_atual,estoque_minimo) VALUES (?,?,?,?,?)', p);
  }
  console.log('✅ Produtos criados');

  // Pedidos de exemplo
  const pedidosEx = [
    [1, 1, 'Filial SP - Centro', '2025-04-10', 'approved', 'Urgente'],
    [2, 2, 'Filial SP - Oeste', '2025-04-12', 'pending', ''],
    [3, 3, 'Filial RJ', '2025-04-14', 'rejected', ''],
    [4, 1, 'Filial SP - Centro', '2025-04-15', 'pending', 'Reposição mensal'],
    [5, 4, 'Filial BH', '2025-04-16', 'approved', ''],
  ];
  const itensEx = [
    [1, [[1, 'Papel A4 Resma 500fls', 5], [9, 'Toner HP LaserJet 85A', 2]]],
    [2, [[2, 'Caneta Esferográfica Azul cx/50', 10], [4, 'Post-it 76x76mm Bloco', 20]]],
    [3, [[5, 'Pasta Suspensa AZ', 8]]],
    [4, [[3, 'Grampeador 26/6', 3], [6, 'Marcador Permanente Preto', 5]]],
    [5, [[7, 'Clips Nº 2 — Caixa 500un', 15], [10, 'Fita Adesiva Transparente 12mx19mm', 6]]],
  ];

  for (const [userId, filialId, filial, data, status, obs] of pedidosEx) {
    const r = await db.run(
      'INSERT OR IGNORE INTO pedidos (user_id,filial_id,filial,data,status,obs) VALUES (?,?,?,?,?,?)',
      [userId, filialId, filial, data, status, obs]
    );
    const pedidoId = r.lastID;
    if (pedidoId) {
      const items = itensEx.find(x => x[0] === pedidosEx.indexOf([userId, filialId, filial, data, status, obs]) + 1)?.[1] || [];
      // match by position
    }
  }

  // Inserir itens diretamente
  const allPedidos = await db.all('SELECT id FROM pedidos ORDER BY id');
  if (allPedidos.length >= 5) {
    const itensData = [
      [allPedidos[0].id, [[1, 'Papel A4 Resma 500fls', 5], [9, 'Toner HP LaserJet 85A', 2]]],
      [allPedidos[1].id, [[2, 'Caneta Esferográfica Azul cx/50', 10], [4, 'Post-it 76x76mm Bloco', 20]]],
      [allPedidos[2].id, [[5, 'Pasta Suspensa AZ', 8]]],
      [allPedidos[3].id, [[3, 'Grampeador 26/6', 3], [6, 'Marcador Permanente Preto', 5]]],
      [allPedidos[4].id, [[7, 'Clips Nº 2 — Caixa 500un', 15], [10, 'Fita Adesiva Transparente 12mx19mm', 6]]],
    ];
    for (const [pid, itens] of itensData) {
      const exists = await db.get('SELECT id FROM itens_pedido WHERE pedido_id = ?', [pid]);
      if (!exists) {
        for (const [prodId, nome, qty] of itens) {
          await db.run('INSERT INTO itens_pedido (pedido_id,produto_id,nome_produto,quantidade) VALUES (?,?,?,?)', [pid, prodId, nome, qty]);
        }
      }
    }
  }
  console.log('✅ Pedidos de exemplo criados');

  await db.close();
  console.log('\n🎉 Seed concluído! Credenciais de acesso:');
  console.log('   Admin:  admin@empresa.com / admin123');
  console.log('   Filial: ana@filial1.com   / 123456');
  console.log('   Filial: carlos@filial2.com / 123456\n');
}

seed().catch(err => { console.error('❌ Erro no seed:', err); process.exit(1); });
