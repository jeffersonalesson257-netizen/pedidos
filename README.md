# DistribFlow — Sistema Completo de Pedidos entre Filiais

Sistema web corporativo para solicitação de pedidos entre filiais, com API REST,
banco de dados SQLite, exportação Excel e integração via VBA/Power Query.

---

## Estrutura do projeto

```
distribflow/
├── backend/
│   ├── server.js          ← API principal (Express + SQLite)
│   ├── seed.js            ← Popula banco com dados iniciais
│   ├── package.json
│   └── .env.example       ← Copie para .env e configure
├── sql/
│   └── schema.sql         ← Script SQL completo (banco + views)
└── vba/
    └── DistribFlow.bas    ← Macro VBA para Excel
```

---

## Instalação e execução

### Pré-requisitos
- Node.js 18+ (https://nodejs.org)
- Excel 2016+ (para o VBA)

### Passos

```bash
# 1. Entrar na pasta do backend
cd distribflow/backend

# 2. Instalar dependências
npm install

# 3. Configurar variáveis de ambiente
cp .env.example .env
# Edite o .env com seu editor preferido

# 4. Popular banco com dados iniciais
npm run seed

# 5. Iniciar o servidor
npm start
# ou, para desenvolvimento com reload automático:
npm run dev
```

O servidor sobe em: `http://localhost:3001`

---

## Endpoints da API

### Autenticação
| Método | Endpoint | Descrição |
|--------|----------|-----------|
| POST | `/api/auth/login` | Login, retorna JWT |

### Produtos
| Método | Endpoint | Descrição |
|--------|----------|-----------|
| GET | `/api/produtos` | Lista produtos (suporta ?busca=) |
| POST | `/api/produtos` | Criar produto (admin) |
| PUT | `/api/produtos/:id` | Editar produto (admin) |

### Pedidos
| Método | Endpoint | Descrição |
|--------|----------|-----------|
| GET | `/api/pedidos` | Lista pedidos (filtra por perfil) |
| POST | `/api/pedidos` | Criar pedido |
| PUT | `/api/pedidos/:id/status` | Aprovar/rejeitar (admin) |

### Estoque
| Método | Endpoint | Descrição |
|--------|----------|-----------|
| POST | `/api/estoque/entrada` | Registrar entrada (admin) |
| GET | `/api/estoque/historico` | Histórico de movimentações |

### Dashboard e Exportação
| Método | Endpoint | Descrição |
|--------|----------|-----------|
| GET | `/api/dashboard` | Métricas consolidadas (admin) |
| GET | `/api/export/excel` | Baixar .xlsx formatado |
| GET | `/api/powerquery` | JSON para Power Query / VBA |

### Parâmetros de filtro
Todos os endpoints de listagem aceitam:
- `?status=pending|approved|rejected`
- `?de=2025-01-01&ate=2025-12-31`
- `?filialId=1`

---

## Credenciais iniciais (após seed)

| Perfil | Email | Senha |
|--------|-------|-------|
| Admin | admin@empresa.com | admin123 |
| Filial SP | ana@filial1.com | 123456 |
| Filial SP Oeste | carlos@filial2.com | 123456 |
| Filial RJ | maria@rj.com | 123456 |

> Troque as senhas em produção via a rota POST /api/users ou direto no banco.

---

## Configurar VBA no Excel

1. Abra o Excel e crie uma planilha nova
2. Vá em: **Desenvolvedor → Visual Basic** (Alt+F11)
3. Clique em **Inserir → Módulo**
4. Copie e cole o conteúdo de `vba/DistribFlow.bas`
5. Feche o VBA e volte ao Excel
6. Execute a macro **ConfigurarAbas** uma vez para criar a estrutura
7. Faça login na API e copie o token JWT retornado
8. Cole o token na célula **B2** da aba **Config**
9. Clique em **▶ Atualizar Sistema**

### Obter o token JWT
```bash
curl -X POST http://localhost:3001/api/auth/login \
  -H "Content-Type: application/json" \
  -d '{"email":"admin@empresa.com","password":"admin123"}'
```
Copie o valor do campo `"token"` e cole na célula B2 do Excel.

---

## Integração Power Query

1. No Excel: **Dados → Obter Dados → De Outras Fontes → Da Web**
2. URL: `http://localhost:3001/api/powerquery?token=SEU_TOKEN&status=approved`
3. Clique em **OK** e depois **Transformar Dados**
4. No Power Query Editor, selecione **Expandir colunas** se necessário
5. Clique em **Fechar e Carregar**

Para atualizar automaticamente: **Dados → Atualizar Tudo**

---

## Configurar e-mail (Gmail)

1. Acesse sua conta Google → Segurança → Verificação em duas etapas
2. Em "Senhas de app", gere uma senha para "Email"
3. Copie a senha gerada (formato: xxxx xxxx xxxx xxxx)
4. No arquivo `.env`, coloque em `SMTP_PASS` (sem espaços)

---

## Deploy em produção

### Railway (recomendado — gratuito para começar)
```bash
# Instalar CLI
npm install -g @railway/cli

# Login e deploy
railway login
railway init
railway up
```

### Render
1. Crie conta em render.com
2. Novo Web Service → conecte seu repositório GitHub
3. Build Command: `npm install`
4. Start Command: `npm start`
5. Configure as variáveis de ambiente na interface do Render

---

## Segurança em produção

- Troque `JWT_SECRET` por uma string aleatória longa (32+ caracteres)
- Use HTTPS (Render e Railway fornecem automaticamente)
- Configure `CORS` no server.js para aceitar só o domínio do frontend
- Faça backup regular do arquivo `distribflow.db`
- Para alta disponibilidade, migre para MySQL/PostgreSQL

---

## Suporte e dúvidas

Estrutura desenvolvida com Node.js + Express + SQLite + ExcelJS + Nodemailer.
Frontend separado (React) conecta via Bearer Token nas rotas protegidas.
