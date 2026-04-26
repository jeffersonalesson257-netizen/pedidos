/**
 * DistribFlow — Backend API
 * Node.js + Express + SQLite + Nodemailer
 * Porta padrão: 3001
 */

const express = require('express');
const cors = require('cors');
const sqlite3 = require('sqlite3').verbose();
const { open } = require('sqlite');
const bcrypt = require('bcryptjs');
const jwt = require('jsonwebtoken');
const nodemailer = require('nodemailer');
const ExcelJS = require('exceljs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3001;
const JWT_SECRET = process.env.JWT_SECRET || 'distribflow-secret-2025';

app.use(cors());
app.use(express.json());

// ─── BANCO DE DADOS ──────────────────────────────────────────────────────────

let db;
async function initDB() {
  db = await open({
    filename: path.join(__dirname, 'distribflow.db'),
    driver: sqlite3.Database,
  });
  await db.exec('PRAGMA foreign_keys = ON;');
  console.log('✅ Banco de dados conectado.');
}

// ─── E-MAIL (configure suas credenciais) ─────────────────────────────────────

const transporter = nodemailer.createTransport({
  host: process.env.SMTP_HOST || 'smtp.gmail.com',
  port: 587,
  secure: false,
  auth: {
    user: process.env.SMTP_USER || 'seu@email.com',
    pass: process.env.SMTP_PASS || 'sua-senha-app',
  },
});

async function enviarEmail({ to, subject, html }) {
  try {
    await transporter.sendMail({ from: '"DistribFlow" <noreply@empresa.com>', to, subject, html });
    console.log(`📧 E-mail enviado para ${to}`);
  } catch (e) {
    console.error('❌ Erro ao enviar e-mail:', e.message);
  }
}

// ─── MIDDLEWARE AUTH ──────────────────────────────────────────────────────────

function auth(req, res, next) {
  const token = req.headers.authorization?.split(' ')[1];
  if (!token) return res.status(401).json({ error: 'Token não fornecido.' });
  try {
    req.user = jwt.verify(token, JWT_SECRET);
    next();
  } catch {
    res.status(401).json({ error: 'Token inválido ou expirado.' });
  }
}

function adminOnly(req, res, next) {
  if (req.user.role !== 'admin') return res.status(403).json({ error: 'Acesso restrito ao administrador.' });
  next();
}

// ═══════════════════════════════════════════════════════════════════════════════
// ROTAS
// ═══════════════════════════════════════════════════════════════════════════════

// ─── AUTH ─────────────────────────────────────────────────────────────────────

// POST /api/auth/login
app.post('/api/auth/login', async (req, res) => {
  const { email, password } = req.body;
  if (!email || !password) return res.status(400).json({ error: 'Email e senha obrigatórios.' });

  const user = await db.get('SELECT * FROM users WHERE email = ?', [email]);
  if (!user) return res.status(401).json({ error: 'Credenciais inválidas.' });

  const ok = await bcrypt.compare(password, user.password_hash);
  if (!ok) return res.status(401).json({ error: 'Credenciais inválidas.' });

  const token = jwt.sign(
    { id: user.id, name: user.name, email: user.email, role: user.role, filial: user.filial, filialId: user.filial_id },
    JWT_SECRET,
    { expiresIn: '8h' }
  );
  res.json({ token, user: { id: user.id, name: user.name, email: user.email, role: user.role, filial: user.filial, filialId: user.filial_id } });
});

// ─── USUÁRIOS ─────────────────────────────────────────────────────────────────

// GET /api/users  (admin)
app.get('/api/users', auth, adminOnly, async (req, res) => {
  const users = await db.all('SELECT id, name, email, role, filial, filial_id, created_at FROM users ORDER BY name');
  res.json(users);
});

// POST /api/users  (admin)
app.post('/api/users', auth, adminOnly, async (req, res) => {
  const { name, email, password, role, filial, filialId } = req.body;
  if (!name || !email || !password || !role) return res.status(400).json({ error: 'Campos obrigatórios faltando.' });
  const hash = await bcrypt.hash(password, 10);
  const r = await db.run(
    'INSERT INTO users (name, email, password_hash, role, filial, filial_id) VALUES (?,?,?,?,?,?)',
    [name, email, hash, role, filial || 'Matriz', filialId || 0]
  );
  res.status(201).json({ id: r.lastID, name, email, role, filial });
});

// ─── PRODUTOS ─────────────────────────────────────────────────────────────────

// GET /api/produtos
app.get('/api/produtos', auth, async (req, res) => {
  const { busca } = req.query;
  let q = 'SELECT * FROM produtos WHERE ativo = 1';
  const params = [];
  if (busca) { q += ' AND (nome LIKE ? OR codigo LIKE ?)'; params.push(`%${busca}%`, `%${busca}%`); }
  q += ' ORDER BY nome';
  const produtos = await db.all(q, params);
  res.json(produtos);
});

// POST /api/produtos  (admin)
app.post('/api/produtos', auth, adminOnly, async (req, res) => {
  const { codigo, nome, unidade, estoque_atual } = req.body;
  if (!codigo || !nome || !unidade) return res.status(400).json({ error: 'Código, nome e unidade obrigatórios.' });
  const r = await db.run(
    'INSERT INTO produtos (codigo, nome, unidade, estoque_atual) VALUES (?,?,?,?)',
    [codigo, nome, unidade, estoque_atual || 0]
  );
  res.status(201).json({ id: r.lastID, codigo, nome, unidade, estoque_atual: estoque_atual || 0 });
});

// PUT /api/produtos/:id  (admin)
app.put('/api/produtos/:id', auth, adminOnly, async (req, res) => {
  const { codigo, nome, unidade, estoque_atual, ativo } = req.body;
  await db.run(
    'UPDATE produtos SET codigo=?, nome=?, unidade=?, estoque_atual=?, ativo=? WHERE id=?',
    [codigo, nome, unidade, estoque_atual, ativo !== undefined ? ativo : 1, req.params.id]
  );
  res.json({ ok: true });
});

// ─── PEDIDOS ──────────────────────────────────────────────────────────────────

// GET /api/pedidos
app.get('/api/pedidos', auth, async (req, res) => {
  const { status, filialId, de, ate } = req.query;
  let q = `
    SELECT p.*, u.name as solicitante_nome
    FROM pedidos p
    LEFT JOIN users u ON p.user_id = u.id
    WHERE 1=1
  `;
  const params = [];

  // Filial só vê os próprios pedidos
  if (req.user.role !== 'admin') { q += ' AND p.filial_id = ?'; params.push(req.user.filialId); }
  else if (filialId) { q += ' AND p.filial_id = ?'; params.push(filialId); }

  if (status) { q += ' AND p.status = ?'; params.push(status); }
  if (de)     { q += ' AND p.data >= ?'; params.push(de); }
  if (ate)    { q += ' AND p.data <= ?'; params.push(ate); }

  q += ' ORDER BY p.id DESC';

  const pedidos = await db.all(q, params);

  // Buscar itens de cada pedido
  for (const ped of pedidos) {
    ped.itens = await db.all(
      `SELECT ip.*, pr.codigo, pr.unidade FROM itens_pedido ip
       JOIN produtos pr ON ip.produto_id = pr.id
       WHERE ip.pedido_id = ?`,
      [ped.id]
    );
  }
  res.json(pedidos);
});

// POST /api/pedidos
app.post('/api/pedidos', auth, async (req, res) => {
  const { itens, obs } = req.body;
  if (!itens || itens.length === 0) return res.status(400).json({ error: 'Pedido deve ter ao menos um item.' });

  const data = new Date().toISOString().split('T')[0];
  const r = await db.run(
    'INSERT INTO pedidos (user_id, filial_id, filial, data, status, obs) VALUES (?,?,?,?,?,?)',
    [req.user.id, req.user.filialId, req.user.filial, data, 'pending', obs || '']
  );
  const pedidoId = r.lastID;

  for (const item of itens) {
    await db.run(
      'INSERT INTO itens_pedido (pedido_id, produto_id, nome_produto, quantidade) VALUES (?,?,?,?)',
      [pedidoId, item.produtoId, item.nome, item.qty]
    );
  }

  // E-mail para admin
  const admins = await db.all("SELECT email FROM users WHERE role = 'admin'");
  const listaItens = itens.map(i => `<li>${i.nome} — ${i.qty} un.</li>`).join('');
  for (const a of admins) {
    await enviarEmail({
      to: a.email,
      subject: `📦 Novo pedido #${pedidoId} — ${req.user.filial}`,
      html: `<h2>Novo pedido recebido</h2><p><b>Filial:</b> ${req.user.filial}</p><p><b>Solicitante:</b> ${req.user.name}</p><p><b>Data:</b> ${data}</p><h3>Itens:</h3><ul>${listaItens}</ul>${obs ? `<p><b>Obs:</b> ${obs}</p>` : ''}`,
    });
  }

  res.status(201).json({ id: pedidoId, status: 'pending' });
});

// PUT /api/pedidos/:id/status  (admin)
app.put('/api/pedidos/:id/status', auth, adminOnly, async (req, res) => {
  const { status, motivo } = req.body;
  if (!['approved', 'rejected'].includes(status)) return res.status(400).json({ error: 'Status inválido.' });

  await db.run('UPDATE pedidos SET status = ?, motivo_rejeicao = ? WHERE id = ?', [status, motivo || null, req.params.id]);

  // Se aprovado, baixar estoque
  if (status === 'approved') {
    const itens = await db.all('SELECT * FROM itens_pedido WHERE pedido_id = ?', [req.params.id]);
    for (const it of itens) {
      await db.run('UPDATE produtos SET estoque_atual = MAX(0, estoque_atual - ?) WHERE id = ?', [it.quantidade, it.produto_id]);
      await db.run(
        "INSERT INTO movimentacoes (produto_id, tipo, quantidade, pedido_id, descricao) VALUES (?, 'saida', ?, ?, ?)",
        [it.produto_id, it.quantidade, req.params.id, `Pedido #${req.params.id} aprovado`]
      );
    }
  }

  // E-mail para solicitante
  const pedido = await db.get('SELECT p.*, u.email, u.name FROM pedidos p JOIN users u ON p.user_id = u.id WHERE p.id = ?', [req.params.id]);
  if (pedido) {
    await enviarEmail({
      to: pedido.email,
      subject: `${status === 'approved' ? '✅ Pedido aprovado' : '❌ Pedido rejeitado'} — #${req.params.id}`,
      html: `<h2>Pedido #${req.params.id} ${status === 'approved' ? 'aprovado' : 'rejeitado'}</h2><p>Olá ${pedido.name},</p><p>Seu pedido da filial <b>${pedido.filial}</b> foi <b>${status === 'approved' ? 'aprovado' : 'rejeitado'}</b>.</p>${motivo ? `<p><b>Motivo:</b> ${motivo}</p>` : ''}`,
    });
  }

  res.json({ ok: true });
});

// ─── MOVIMENTAÇÕES DE ESTOQUE ─────────────────────────────────────────────────

// POST /api/estoque/entrada  (admin)
app.post('/api/estoque/entrada', auth, adminOnly, async (req, res) => {
  const { produtoId, quantidade, descricao } = req.body;
  if (!produtoId || !quantidade) return res.status(400).json({ error: 'Produto e quantidade obrigatórios.' });
  await db.run('UPDATE produtos SET estoque_atual = estoque_atual + ? WHERE id = ?', [quantidade, produtoId]);
  await db.run(
    "INSERT INTO movimentacoes (produto_id, tipo, quantidade, descricao) VALUES (?, 'entrada', ?, ?)",
    [produtoId, quantidade, descricao || 'Entrada manual']
  );
  res.json({ ok: true });
});

// GET /api/estoque/historico
app.get('/api/estoque/historico', auth, adminOnly, async (req, res) => {
  const hist = await db.all(
    `SELECT m.*, p.nome as produto_nome, p.codigo, p.unidade
     FROM movimentacoes m JOIN produtos p ON m.produto_id = p.id
     ORDER BY m.created_at DESC LIMIT 200`
  );
  res.json(hist);
});

// ─── DASHBOARD ────────────────────────────────────────────────────────────────

// GET /api/dashboard  (admin)
app.get('/api/dashboard', auth, adminOnly, async (req, res) => {
  const [total, aprovados, pendentes, rejeitados] = await Promise.all([
    db.get('SELECT COUNT(*) as n FROM pedidos'),
    db.get("SELECT COUNT(*) as n FROM pedidos WHERE status='approved'"),
    db.get("SELECT COUNT(*) as n FROM pedidos WHERE status='pending'"),
    db.get("SELECT COUNT(*) as n FROM pedidos WHERE status='rejected'"),
  ]);

  const porFilial = await db.all(
    "SELECT filial, COUNT(*) as total FROM pedidos GROUP BY filial ORDER BY total DESC"
  );

  const topProdutos = await db.all(
    `SELECT pr.nome, pr.unidade, SUM(ip.quantidade) as total_solicitado
     FROM itens_pedido ip
     JOIN pedidos p ON ip.pedido_id = p.id
     JOIN produtos pr ON ip.produto_id = pr.id
     WHERE p.status = 'approved'
     GROUP BY ip.produto_id ORDER BY total_solicitado DESC LIMIT 10`
  );

  const baixoEstoque = await db.all(
    'SELECT * FROM produtos WHERE estoque_atual <= estoque_minimo AND ativo = 1 ORDER BY estoque_atual'
  );

  res.json({ total: total.n, aprovados: aprovados.n, pendentes: pendentes.n, rejeitados: rejeitados.n, porFilial, topProdutos, baixoEstoque });
});

// ─── EXPORTAÇÃO EXCEL ─────────────────────────────────────────────────────────

// GET /api/export/excel?status=approved&de=2025-01-01&ate=2025-12-31
app.get('/api/export/excel', auth, adminOnly, async (req, res) => {
  const { status, de, ate, filialId } = req.query;

  let q = `
    SELECT p.id, p.filial, p.data, p.status, p.obs,
           ip.nome_produto, ip.quantidade,
           pr.codigo, pr.unidade
    FROM pedidos p
    JOIN itens_pedido ip ON ip.pedido_id = p.id
    JOIN produtos pr ON pr.id = ip.produto_id
    WHERE 1=1
  `;
  const params = [];
  if (status)   { q += ' AND p.status = ?'; params.push(status); }
  if (de)       { q += ' AND p.data >= ?'; params.push(de); }
  if (ate)      { q += ' AND p.data <= ?'; params.push(ate); }
  if (filialId) { q += ' AND p.filial_id = ?'; params.push(filialId); }
  q += ' ORDER BY p.id, ip.id';

  const rows = await db.all(q, params);

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'DistribFlow';

  // Aba 1: Pedidos detalhados
  const ws1 = workbook.addWorksheet('Pedidos Detalhados');
  ws1.columns = [
    { header: 'Pedido #', key: 'id', width: 10 },
    { header: 'Filial', key: 'filial', width: 22 },
    { header: 'Data', key: 'data', width: 12 },
    { header: 'Status', key: 'status', width: 12 },
    { header: 'Código Produto', key: 'codigo', width: 16 },
    { header: 'Produto', key: 'produto', width: 30 },
    { header: 'Quantidade', key: 'quantidade', width: 12 },
    { header: 'Unidade', key: 'unidade', width: 10 },
    { header: 'Observações', key: 'obs', width: 25 },
  ];

  // Estilo cabeçalho
  ws1.getRow(1).eachCell(cell => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF185FA5' } };
    cell.font = { color: { argb: 'FFFFFFFF' }, bold: true };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
  });
  ws1.getRow(1).height = 22;

  const statusMap = { pending: 'Pendente', approved: 'Aprovado', rejected: 'Rejeitado' };
  rows.forEach(r => {
    const row = ws1.addRow({
      id: r.id, filial: r.filial,
      data: r.data, status: statusMap[r.status] || r.status,
      codigo: r.codigo, produto: r.nome_produto,
      quantidade: r.quantidade, unidade: r.unidade, obs: r.obs || '',
    });
    if (r.status === 'approved') row.getCell('status').font = { color: { argb: 'FF3B6D11' }, bold: true };
    if (r.status === 'rejected') row.getCell('status').font = { color: { argb: 'FFA32D2D' } };
    if (r.status === 'pending')  row.getCell('status').font = { color: { argb: 'FF854F0B' } };
  });

  // Aba 2: Consolidado por produto (pronto para controle de estoque)
  const ws2 = workbook.addWorksheet('Consolidado Estoque');
  ws2.columns = [
    { header: 'Código', key: 'codigo', width: 14 },
    { header: 'Produto', key: 'produto', width: 30 },
    { header: 'Unidade', key: 'unidade', width: 10 },
    { header: 'Total Solicitado', key: 'total', width: 18 },
    { header: 'Estoque Atual', key: 'estoque', width: 16 },
    { header: 'Saldo', key: 'saldo', width: 14 },
  ];
  ws2.getRow(1).eachCell(cell => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F6E56' } };
    cell.font = { color: { argb: 'FFFFFFFF' }, bold: true };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
  });
  ws2.getRow(1).height = 22;

  // Consolidar
  const consolidado = {};
  rows.filter(r => r.status === 'approved').forEach(r => {
    if (!consolidado[r.codigo]) consolidado[r.codigo] = { codigo: r.codigo, produto: r.nome_produto, unidade: r.unidade, total: 0 };
    consolidado[r.codigo].total += r.quantidade;
  });
  const estoqueAtual = await db.all('SELECT codigo, estoque_atual FROM produtos');
  const estoqueMap = {};
  estoqueAtual.forEach(p => { estoqueMap[p.codigo] = p.estoque_atual; });

  Object.values(consolidado).forEach(c => {
    const est = estoqueMap[c.codigo] || 0;
    ws2.addRow({ codigo: c.codigo, produto: c.produto, unidade: c.unidade, total: c.total, estoque: est, saldo: est - c.total });
  });

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename=distribflow_${new Date().toISOString().split('T')[0]}.xlsx`);
  await workbook.xlsx.write(res);
  res.end();
});

// ─── ENDPOINT POWER QUERY (JSON puro) ────────────────────────────────────────
// GET /api/powerquery?status=approved
app.get('/api/powerquery', async (req, res) => {
  // Endpoint público para Power Query (protegido por token na query string)
  const token = req.query.token;
  if (!token) return res.status(401).json({ error: 'Token obrigatório.' });
  try { jwt.verify(token, JWT_SECRET); } catch { return res.status(401).json({ error: 'Token inválido.' }); }

  const { status, de, ate } = req.query;
  let q = `
    SELECT p.id as pedido_id, p.filial, p.data, p.status,
           ip.nome_produto as produto, pr.codigo, ip.quantidade, pr.unidade, p.obs
    FROM pedidos p
    JOIN itens_pedido ip ON ip.pedido_id = p.id
    JOIN produtos pr ON pr.id = ip.produto_id
    WHERE 1=1
  `;
  const params = [];
  if (status) { q += ' AND p.status = ?'; params.push(status); }
  if (de)     { q += ' AND p.data >= ?'; params.push(de); }
  if (ate)    { q += ' AND p.data <= ?'; params.push(ate); }
  q += ' ORDER BY p.id DESC';

  const rows = await db.all(q, params);
  res.json(rows);
});

// ─── START ────────────────────────────────────────────────────────────────────

initDB().then(() => {
  app.listen(PORT, () => {
    console.log(`\n🚀 DistribFlow API rodando em http://localhost:${PORT}`);
    console.log(`📊 Exportar Excel: GET /api/export/excel`);
    console.log(`🔗 Power Query:    GET /api/powerquery?token=SEU_TOKEN&status=approved\n`);
  });
}).catch(err => { console.error('❌ Erro ao iniciar:', err); process.exit(1); });
