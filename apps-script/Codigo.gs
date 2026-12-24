/**
 * App de pedidos · Tomates da Serra (versão 5)
 * Fica no Apps Script ligado à planilha "Pedidos Tomates da Serra".
 * O app em si (a tela) fica em app/index.html e é publicado no GitHub Pages.
 *
 * O app guarda as alterações no aparelho quando está sem internet e manda tudo
 * de uma vez pela função sincronizar() quando a conexão volta.
 * Cada pedido tem um ID (coluna R), então nada é gravado duas vezes.
 */

const ABA_PEDIDOS = 'Pedidos';
const ABA_RESUMO = 'Resumo por colheita';
const ABA_CONFIG = 'Configurações';
const ABA_CLIENTES = 'Clientes';
const ABA_GASTOS = 'Gastos';
const GASTOS_PRIMEIRA = 5;      // linha 4 é o cabeçalho
const CATEGORIAS = ['Fertilizante', 'Defensivo', 'Sementes e mudas', 'Embalagens', 'Equipamento e manutenção', 'Outros'];
const FORMAS_GASTO = ['Pix', 'Dinheiro', 'Cartão', 'Boleto', 'A prazo'];
const CLIENTES_PRIMEIRA = 5;      // linha 4 é o cabeçalho
const PRIMEIRA_LINHA = 5;        // linha 4 é o cabeçalho
const NUM_COLUNAS = 18;          // A até R
const RESUMO_PRIMEIRA = 5;       // colheitas de A5 até A24
const RESUMO_ULTIMA = 24;
const COL_PERDAS = 16;           // coluna P (perdas, kg); Q = uso em casa (kg)

// Colunas da aba Pedidos (1 = A)
const COL = {
  data: 1, cliente: 2, telefone: 3, endereco: 4, colheita: 5, produto: 6, qtd: 7,
  peso: 8, valor: 9, tipo: 10, freteGratis: 11, status: 12, pago: 13, forma: 14, obs: 15,
  taxa: 16, total: 17, id: 18
};
// Colunas com fórmula da planilha, que o app nunca apaga
const COLUNAS_FORMULA = [COL.freteGratis, COL.total];
const FORMAS = ['Pix', 'Dinheiro', 'Cartão'];

/* ---------- Endereço do app ---------- */
// Este endereço não abre mais o app (ele abria sem PIN). O app fica no GitHub Pages
// e só conversa com a planilha pelo doPost, que exige o PIN.
const ENDERECO_APP = 'https://nandapastre.github.io/tomates-da-serra/';

function doGet() {
  return HtmlService.createHtmlOutput(
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<div style="font:18px/1.5 system-ui,sans-serif;max-width:420px;margin:40px auto;padding:0 20px;text-align:center">' +
    '<h1 style="color:#A3241A">Tomates da Serra</h1>' +
    '<p>O app de pedidos mudou de endereço.</p>' +
    '<p><a href="' + ENDERECO_APP + '" target="_top" style="color:#3F6B3A;font-weight:700">Abrir o app</a></p></div>'
  ).setTitle('Tomates da Serra');
}

/**
 * Entrada do app (GitHub Pages). Recebe {pin, ops} e devolve JSON.
 * O PIN fica em Configurações do projeto > Propriedades do script > PIN.
 */
function doPost(e) {
  let corpo = {};
  try { corpo = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return json_({ ok: false, erro: 'Pedido inválido.' }); }

  const bloqueio = verificarPin_(corpo.pin);
  if (bloqueio) return json_({ ok: false, erro: bloqueio, pin: true });

  try {
    const resposta = sincronizar(corpo.ops || []);
    return json_(Object.assign({ ok: true }, resposta));
  } catch (err) {
    return json_({ ok: false, erro: err.message });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Confere o PIN e trava por 15 minutos depois de 8 erros seguidos. Devolve a mensagem de erro, ou '' se estiver certo. */
function verificarPin_(pin) {
  const certo = PropertiesService.getScriptProperties().getProperty('PIN');
  if (!certo) return 'O PIN ainda não foi criado no Apps Script.';
  const cache = CacheService.getScriptCache();
  const erros = Number(cache.get('erros_pin') || 0);
  if (erros >= 8) return 'Muitas tentativas erradas. Espere 15 minutos.';
  if (String(pin || '') !== String(certo)) {
    cache.put('erros_pin', String(erros + 1), 900);
    return 'PIN errado.';
  }
  if (erros) cache.remove('erros_pin');
  return '';
}

/* ---------- Sincronização ---------- */

/**
 * Aplica a fila de alterações feitas no aparelho, na ordem, e devolve os dados atualizados.
 * ops: [{ id, fn, args }]. Cada operação pode ser repetida sem gravar em dobro.
 */
function sincronizar(ops) {
  const resultados = [];
  if (ops && ops.length) {
    const trava = LockService.getScriptLock();
    trava.waitLock(20000);
    try {
      ops.forEach(function (op) {
        try {
          const fn = OPERACOES_[op.fn];
          if (!fn) throw new Error('Operação desconhecida: ' + op.fn);
          fn.apply(null, op.args || []);
          resultados.push({ id: op.id, ok: true });
        } catch (err) {
          resultados.push({ id: op.id, ok: false, erro: err.message });
        }
      });
      SpreadsheetApp.flush();
    } finally {
      trava.releaseLock();
    }
  }
  return { resultados: resultados, dados: getDados() };
}

const OPERACOES_ = {
  salvarPedido: function (p) { salvarPedido_(p); },
  atualizarPedido: function (id, campo, valor) { atualizarPedido_(id, campo, valor); },
  editarPedido: function (id, p) { editarPedido_(id, p); },
  desfazerPedido: function (id) { desfazerPedido_(id); },
  salvarColheita: function (data, caixas) { salvarColheita_(data, caixas); },
  salvarSobra: function (data, perdas, casa) { salvarSobra_(data, perdas, casa); },
  salvarGasto: function (g) { salvarGasto_(g); },
  editarGasto: function (id, g) { editarGasto_(id, g); },
  apagarGasto: function (id) { apagarGasto_(id); }
};

/* ---------- Leitura ---------- */
function planilha_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function fuso_() { return planilha_().getSpreadsheetTimeZone(); }

function paraTextoData_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, fuso_(), 'yyyy-MM-dd');
  return v ? String(v) : '';
}

function paraData_(texto) {
  if (!texto) return '';
  const p = String(texto).split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}

function config_() {
  const v = planilha_().getSheetByName(ABA_CONFIG).getRange('B4:B10').getValues();
  return {
    preco: Number(v[0][0]) || 0,          // R$ por bandeja
    minimoFrete: Number(v[1][0]) || 0,    // bandejas para entrega grátis
    pesoBandeja: Number(v[2][0]) || 0,    // gramas
    pesoCaixa: Number(v[3][0]) || 0,      // kg
    precoKg: Number(v[4][0]) || 0,        // R$ por kg a granel
    precoKgCaixa: Number(v[5][0]) || 0,   // R$ por kg na caixa fechada
    taxaMaxima: v[6][0] === '' ? 10 : Number(v[6][0]) || 0   // R$
  };
}

/** Tudo o que a tela precisa: configurações, clientes, colheitas e pedidos. */
function getDados() {
  const ss = planilha_();
  const cfg = config_();

  const aba = ss.getSheetByName(ABA_PEDIDOS);
  const ultima = aba.getLastRow();
  const pedidos = [];
  if (ultima >= PRIMEIRA_LINHA) {
    const n = ultima - PRIMEIRA_LINHA + 1;
    const valores = aba.getRange(PRIMEIRA_LINHA, 1, n, NUM_COLUNAS).getValues();
    const semId = [];
    valores.forEach(function (l, i) {
      if (!l[COL.cliente - 1]) return;
      let id = String(l[COL.id - 1] || '');
      if (!id) { id = Utilities.getUuid(); semId.push([PRIMEIRA_LINHA + i, id]); }
      const valorTomates = Number(l[COL.valor - 1]) || 0;
      const taxa = Number(l[COL.taxa - 1]) || 0;
      pedidos.push({
        id: id,
        linha: PRIMEIRA_LINHA + i,
        data: paraTextoData_(l[COL.data - 1]),
        cliente: String(l[COL.cliente - 1]),
        telefone: String(l[COL.telefone - 1] || ''),
        endereco: String(l[COL.endereco - 1] || ''),
        colheita: paraTextoData_(l[COL.colheita - 1]),
        produto: String(l[COL.produto - 1] || 'Bandeja'),
        qtd: Number(l[COL.qtd - 1]) || 0,
        peso: Number(l[COL.peso - 1]) || 0,
        valorTomates: valorTomates,
        taxa: taxa,
        valor: Math.round((valorTomates + taxa) * 100) / 100,
        tipo: String(l[COL.tipo - 1] || ''),
        status: String(l[COL.status - 1] || 'Anotado'),
        pago: String(l[COL.pago - 1] || 'Não'),
        forma: String(l[COL.forma - 1] || ''),
        obs: String(l[COL.obs - 1] || '')
      });
    });
    // Pedidos digitados direto na planilha ganham um ID
    semId.forEach(function (x) { aba.getRange(x[0], COL.id).setValue(x[1]); });
  }

  // Colheitas e caixas, da aba de resumo
  const resumo = ss.getSheetByName(ABA_RESUMO);
  const total = RESUMO_ULTIMA - RESUMO_PRIMEIRA + 1;
  const linhas = resumo.getRange(RESUMO_PRIMEIRA, 1, total, 2).getValues();
  const sobras = resumo.getRange(RESUMO_PRIMEIRA, COL_PERDAS, total, 2).getValues();
  const colheitas = {};
  linhas.forEach(function (l, i) {
    const d = paraTextoData_(l[0]);
    if (d) colheitas[d] = { data: d, caixas: l[1] === '' ? -1 : Number(l[1]),   // -1 = ainda não informado
      perdas: Number(sobras[i][0]) || 0, casa: Number(sobras[i][1]) || 0 };
  });
  pedidos.forEach(function (p) {
    if (p.colheita && !colheitas[p.colheita]) colheitas[p.colheita] = { data: p.colheita, caixas: -1 };
  });

  return {
    cfg: cfg,
    clientes: lerClientes_().map(function (c) { return { nome: c.nome, telefone: c.telefone, endereco: c.endereco }; }),
    hoje: Utilities.formatDate(new Date(), fuso_(), 'yyyy-MM-dd'),
    agora: new Date().getTime(),
    colheitas: Object.keys(colheitas).sort().map(function (k) { return colheitas[k]; }),
    pedidos: pedidos,
    gastos: lerGastos_(),
    pastaNotas: urlPastaNotas_()
  };
}

/* ---------- Regras de preço ---------- */
function calcular_(produto, qtd, cfg) {
  if (produto === 'Granel') return { peso: qtd, valor: qtd * cfg.precoKg };
  if (produto === 'Caixa') { const peso = qtd * cfg.pesoCaixa; return { peso: peso, valor: peso * cfg.precoKgCaixa }; }
  return { peso: qtd * cfg.pesoBandeja / 1000, valor: qtd * cfg.preco };
}

function entregaGratis_(tipo, peso, cfg) {
  return tipo === 'Entrega' && peso >= cfg.minimoFrete * cfg.pesoBandeja / 1000 - 1e-9;
}

function taxa_(valor, tipo, peso, cfg) {
  if (tipo !== 'Entrega' || entregaGratis_(tipo, peso, cfg)) return 0;
  const t = Number(String(valor === undefined || valor === null ? '' : valor).replace(',', '.')) || 0;
  if (t < 0) throw new Error('A taxa de entrega não pode ser negativa.');
  if (t > cfg.taxaMaxima + 1e-9) throw new Error('A taxa de entrega passa do máximo de R$ ' + cfg.taxaMaxima + '.');
  return Math.round(t * 100) / 100;
}

function pagamento_(p) {
  // Aceita o formato novo (pagamento: 'Não' | 'Pix' | 'Dinheiro' | 'Cartão') e o antigo (pago + forma)
  if (p.pagamento !== undefined) {
    if (FORMAS.indexOf(p.pagamento) >= 0) return { pago: 'Sim', forma: p.pagamento };
    return { pago: 'Não', forma: FORMAS.indexOf(p.forma) >= 0 ? p.forma : '' };
  }
  return { pago: p.pago === 'Sim' ? 'Sim' : 'Não', forma: FORMAS.indexOf(p.forma) >= 0 ? p.forma : '' };
}

/* ---------- Pedidos ---------- */
function linhaDoPedido_(aba, id) {
  if (!id) return 0;
  const ultima = aba.getLastRow();
  if (ultima < PRIMEIRA_LINHA) return 0;
  const ids = aba.getRange(PRIMEIRA_LINHA, COL.id, ultima - PRIMEIRA_LINHA + 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return PRIMEIRA_LINHA + i;
  return 0;
}

/** Grava um pedido novo. Se o pedido com esse ID já existe, não faz nada (o aparelho pode reenviar). */
function salvarPedido_(p) {
  if (!p || !String(p.cliente || '').trim()) throw new Error('Falta o nome do cliente.');
  if (!p.id) throw new Error('Pedido sem ID.');
  const produto = (p.produto === 'Granel' || p.produto === 'Caixa') ? p.produto : 'Bandeja';
  const qtd = Number(p.qtd);
  if (!(qtd > 0)) throw new Error('Informe a quantidade.');
  if (!p.colheita) throw new Error('Escolha a data da colheita.');

  const aba = planilha_().getSheetByName(ABA_PEDIDOS);
  if (linhaDoPedido_(aba, p.id)) return;

  const cfg = config_();
  const tipo = p.tipo === 'Retirada' ? 'Retirada' : 'Entrega';
  const c = calcular_(produto, qtd, cfg);
  const taxa = taxa_(p.taxa, tipo, c.peso, cfg);
  const pag = pagamento_(p);
  const criado = p.criado ? new Date(p.criado) : new Date();

  const linha = primeiraLinhaLivre_(aba);
  aba.getRange(linha, 1, 1, 10).setValues([[
    paraData_(Utilities.formatDate(criado, fuso_(), 'yyyy-MM-dd')),
    String(p.cliente).trim(),
    p.telefone ? "'" + String(p.telefone).trim() : '',
    tipo === 'Entrega' ? String(p.endereco || '').trim() : '',
    paraData_(p.colheita),
    produto,
    qtd,
    Math.round(c.peso * 1000) / 1000,
    Math.round(c.valor * 100) / 100,
    tipo
  ]]);
  // coluna K (entrega grátis) continua com a fórmula da planilha
  aba.getRange(linha, COL.status, 1, 5).setValues([[
    'Anotado', pag.pago, pag.forma, String(p.obs || '').trim(), taxa || ''
  ]]);
  // coluna Q (total) continua com a fórmula da planilha
  aba.getRange(linha, COL.id).setValue(p.id);
  salvarCliente_(p.cliente, p.telefone, tipo === 'Entrega' ? p.endereco : '');
}

/** Apaga um pedido que acabou de ser salvo por engano (botão Desfazer). */
function desfazerPedido_(id) {
  const aba = planilha_().getSheetByName(ABA_PEDIDOS);
  const linha = linhaDoPedido_(aba, id);
  if (!linha) return;   // já foi apagado
  for (let c = 1; c <= NUM_COLUNAS; c++) {
    if (COLUNAS_FORMULA.indexOf(c) < 0) aba.getRange(linha, c).clearContent();
  }
}

/** Muda status ou pagamento de um pedido. */
function atualizarPedido_(id, campo, valor) {
  const aba = planilha_().getSheetByName(ABA_PEDIDOS);
  const linha = linhaDoPedido_(aba, id);
  if (!linha) throw new Error('Pedido não encontrado.');

  if (campo === 'status') {
    if (['Anotado', 'Confirmado', 'Entregue', 'Cancelado'].indexOf(valor) < 0) throw new Error('Status inválido.');
    aba.getRange(linha, COL.status).setValue(valor);
  } else if (campo === 'pagamento') {
    // 'Pix' | 'Dinheiro' | 'Cartão' = recebido; 'Não' = ainda não pagou
    if (FORMAS.indexOf(valor) >= 0) aba.getRange(linha, COL.pago, 1, 2).setValues([['Sim', valor]]);
    else if (valor === 'Não') aba.getRange(linha, COL.pago).setValue('Não');
    else throw new Error('Pagamento inválido.');
  } else {
    throw new Error('Campo inválido.');
  }
}

/** Edita um pedido já lançado (pagamento, entrega, quantidade, taxa, observação...). */
function editarPedido_(id, p) {
  const aba = planilha_().getSheetByName(ABA_PEDIDOS);
  const linha = linhaDoPedido_(aba, id);
  if (!linha) throw new Error('Pedido não encontrado.');
  const produto = (p.produto === 'Granel' || p.produto === 'Caixa') ? p.produto : 'Bandeja';
  const qtd = Number(p.qtd);
  if (!(qtd > 0)) throw new Error('Informe a quantidade.');
  if (!p.colheita) throw new Error('Escolha a data da colheita.');

  const atual = aba.getRange(linha, 1, 1, NUM_COLUNAS).getValues()[0];
  const cfg = config_();
  const tipo = p.tipo === 'Retirada' ? 'Retirada' : 'Entrega';

  // Recalcula peso e valor só se o produto ou a quantidade mudaram (mantém o preço da época)
  let peso = Number(atual[COL.peso - 1]) || 0, valor = Number(atual[COL.valor - 1]) || 0;
  if (produto !== String(atual[COL.produto - 1]) || qtd !== Number(atual[COL.qtd - 1])) {
    const c = calcular_(produto, qtd, cfg);
    peso = c.peso; valor = c.valor;
  }
  const taxa = taxa_(p.taxa, tipo, peso, cfg);
  const pag = pagamento_(p);

  aba.getRange(linha, COL.telefone, 1, 8).setValues([[
    p.telefone ? "'" + String(p.telefone).trim() : '',
    tipo === 'Entrega' ? String(p.endereco || '').trim() : '',
    paraData_(p.colheita),
    produto,
    qtd,
    Math.round(peso * 1000) / 1000,
    Math.round(valor * 100) / 100,
    tipo
  ]]);
  const status = ['Anotado', 'Confirmado', 'Entregue', 'Cancelado'].indexOf(p.status) >= 0 ? p.status : atual[COL.status - 1];
  aba.getRange(linha, COL.status, 1, 5).setValues([[
    status || 'Anotado', pag.pago, pag.forma, String(p.obs || '').trim(), taxa || ''
  ]]);
  salvarCliente_(atual[COL.cliente - 1], p.telefone, tipo === 'Entrega' ? p.endereco : '');
}

function primeiraLinhaLivre_(aba) {
  const ultima = Math.max(aba.getLastRow(), PRIMEIRA_LINHA);
  const nomes = aba.getRange(PRIMEIRA_LINHA, COL.cliente, ultima - PRIMEIRA_LINHA + 1, 1).getValues();
  for (let i = 0; i < nomes.length; i++) {
    if (!nomes[i][0]) return PRIMEIRA_LINHA + i;
  }
  // Acabaram as linhas prontas: cria uma nova copiando formato e fórmulas da anterior
  const nova = ultima + 1;
  aba.getRange(ultima, 1, 1, NUM_COLUNAS).copyTo(aba.getRange(nova, 1, 1, NUM_COLUNAS));
  for (let c = 1; c <= NUM_COLUNAS; c++) {
    if (COLUNAS_FORMULA.indexOf(c) < 0) aba.getRange(nova, c).clearContent();
  }
  return nova;
}

/* ---------- Colheitas ---------- */

/** Cria uma colheita nova ou muda as caixas de uma que já existe. */
function salvarColheita_(data, caixas) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(data || ''))) throw new Error('Escolha a data da colheita.');
  const n = (caixas === '' || caixas === null || caixas === undefined || caixas < 0) ? '' : Number(caixas);
  if (n !== '' && !(n >= 0)) throw new Error('Número de caixas inválido.');

  const resumo = planilha_().getSheetByName(ABA_RESUMO);
  const total = RESUMO_ULTIMA - RESUMO_PRIMEIRA + 1;
  const datas = resumo.getRange(RESUMO_PRIMEIRA, 1, total, 1).getValues();
  let livre = -1;
  for (let i = 0; i < total; i++) {
    const d = paraTextoData_(datas[i][0]);
    if (d === data) { resumo.getRange(RESUMO_PRIMEIRA + i, 2).setValue(n); return; }
    if (!d && livre < 0) livre = i;
  }
  if (livre < 0) throw new Error('A lista de colheitas está cheia. Apague datas antigas na planilha.');
  resumo.getRange(RESUMO_PRIMEIRA + livre, 1, 1, 2).setValues([[paraData_(data), n]]);
}

/* ---------- Cadastro de clientes ---------- */
function soDigitos_(t) {
  const d = String(t || '').replace(/\D/g, '');
  return d.length >= 8 ? d.slice(-8) : '';   // compara pelos 8 últimos dígitos
}

function lerClientes_() {
  const aba = planilha_().getSheetByName(ABA_CLIENTES);
  if (!aba) return [];
  const ultima = aba.getLastRow();
  if (ultima < CLIENTES_PRIMEIRA) return [];
  return aba.getRange(CLIENTES_PRIMEIRA, 1, ultima - CLIENTES_PRIMEIRA + 1, 3).getValues()
    .map(function (l, i) {
      return { linha: CLIENTES_PRIMEIRA + i, nome: String(l[0] || '').trim(),
               telefone: String(l[1] || '').trim(), endereco: String(l[2] || '').trim() };
    })
    .filter(function (c) { return c.nome; });
}

/** Cria o cliente ou atualiza telefone e endereço se ele já existir (pelo telefone ou pelo nome). */
function salvarCliente_(nome, telefone, endereco) {
  nome = String(nome || '').trim();
  telefone = String(telefone || '').trim();
  endereco = String(endereco || '').trim();
  if (!nome) return;
  const aba = planilha_().getSheetByName(ABA_CLIENTES);
  if (!aba) return;
  const chaveFone = soDigitos_(telefone);
  const lista = lerClientes_();
  let achou = null;
  if (chaveFone) achou = lista.filter(function (c) { return soDigitos_(c.telefone) === chaveFone; })[0] || null;
  if (!achou) achou = lista.filter(function (c) { return c.nome.toLowerCase() === nome.toLowerCase(); })[0] || null;

  if (achou) {
    if (telefone && telefone !== achou.telefone) aba.getRange(achou.linha, 2).setValue(telefone);
    if (endereco && endereco !== achou.endereco) aba.getRange(achou.linha, 3).setValue(endereco);
    return;
  }
  const ultima = Math.max(aba.getLastRow(), CLIENTES_PRIMEIRA);
  const nomes = aba.getRange(CLIENTES_PRIMEIRA, 1, ultima - CLIENTES_PRIMEIRA + 1, 1).getValues();
  let linha = ultima + 1;
  for (let i = 0; i < nomes.length; i++) { if (!nomes[i][0]) { linha = CLIENTES_PRIMEIRA + i; break; } }
  aba.getRange(linha, 1, 1, 3).setValues([[nome, telefone, endereco]]);
}

/* ---------- Gastos da estufa ---------- */
function abaGastos_() {
  const aba = planilha_().getSheetByName(ABA_GASTOS);
  if (!aba) throw new Error('Falta a aba "Gastos" na planilha.');
  return aba;
}

function lerGastos_() {
  const aba = planilha_().getSheetByName(ABA_GASTOS);
  if (!aba) return [];
  const ultima = aba.getLastRow();
  if (ultima < GASTOS_PRIMEIRA) return [];
  const n = ultima - GASTOS_PRIMEIRA + 1;
  const valores = aba.getRange(GASTOS_PRIMEIRA, 1, n, 8).getValues();
  const lista = [], semId = [];
  valores.forEach(function (l, i) {
    if (!l[0] && !l[2] && !l[3]) return;
    let id = String(l[6] || '');
    if (!id) { id = Utilities.getUuid(); semId.push([GASTOS_PRIMEIRA + i, id]); }
    lista.push({
      id: id, linha: GASTOS_PRIMEIRA + i, data: paraTextoData_(l[0]), categoria: String(l[1] || 'Outros'),
      descricao: String(l[2] || ''), valor: Number(l[3]) || 0, forma: String(l[4] || ''), obs: String(l[5] || ''),
      nota: String(l[7] || '')
    });
  });
  // Gastos digitados direto na planilha ganham um ID
  semId.forEach(function (x) { aba.getRange(x[0], 7).setValue(x[1]); });
  return lista;
}

function validarGasto_(g) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(g.data || ''))) throw new Error('Escolha a data do gasto.');
  if (!String(g.descricao || '').trim()) throw new Error('Escreva o que foi comprado.');
  const valor = Math.round(Number(String(g.valor).replace(',', '.')) * 100) / 100;
  if (!(valor > 0)) throw new Error('Informe o valor do gasto.');
  return [
    paraData_(g.data),
    CATEGORIAS.indexOf(g.categoria) >= 0 ? g.categoria : 'Outros',
    String(g.descricao).trim(),
    valor,
    FORMAS_GASTO.indexOf(g.forma) >= 0 ? g.forma : '',
    String(g.obs || '').trim()
  ];
}

function linhaDoGasto_(aba, id) {
  if (!id) return 0;
  const ultima = aba.getLastRow();
  if (ultima < GASTOS_PRIMEIRA) return 0;
  const ids = aba.getRange(GASTOS_PRIMEIRA, 7, ultima - GASTOS_PRIMEIRA + 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return GASTOS_PRIMEIRA + i;
  return 0;
}

/** Grava um gasto novo. Se o gasto com esse ID já existe, não faz nada (o aparelho pode reenviar). */
function salvarGasto_(g) {
  if (!g || !g.id) throw new Error('Gasto sem ID.');
  const aba = abaGastos_();
  if (linhaDoGasto_(aba, g.id)) return;
  const linhaDados = validarGasto_(g);
  const ultima = Math.max(aba.getLastRow(), GASTOS_PRIMEIRA);
  const datas = aba.getRange(GASTOS_PRIMEIRA, 1, ultima - GASTOS_PRIMEIRA + 1, 4).getValues();
  let linha = ultima + 1;
  for (let i = 0; i < datas.length; i++) {
    if (!datas[i][0] && !datas[i][2] && !datas[i][3]) { linha = GASTOS_PRIMEIRA + i; break; }
  }
  aba.getRange(linha, 1, 1, 7).setValues([linhaDados.concat([g.id])]);
  if (g.nota) aba.getRange(linha, 8).setValue(guardarNota_(g, linhaDados));
}

function editarGasto_(id, g) {
  const aba = abaGastos_();
  const linha = linhaDoGasto_(aba, id);
  if (!linha) throw new Error('Gasto não encontrado.');
  const linhaDados = validarGasto_(g);
  aba.getRange(linha, 1, 1, 6).setValues([linhaDados]);
  if (g.nota) aba.getRange(linha, 8).setValue(guardarNota_(Object.assign({ id: id }, g), linhaDados));
}

function apagarGasto_(id) {
  const aba = abaGastos_();
  const linha = linhaDoGasto_(aba, id);
  if (!linha) return;   // já foi apagado
  aba.getRange(linha, 1, 1, 8).clearContent();   // a nota continua guardada na pasta do Drive
}

/* ---------- Notas fiscais no Google Drive ----------
   Pasta "Tomates da Serra · Notas fiscais", com uma pasta por ano e outra por mês.
   O nome de cada arquivo diz a data, a categoria, o que foi comprado e o valor. */
const PASTA_NOTAS = 'Tomates da Serra · Notas fiscais';
const MESES_NOME = ['01 - janeiro', '02 - fevereiro', '03 - março', '04 - abril', '05 - maio', '06 - junho',
  '07 - julho', '08 - agosto', '09 - setembro', '10 - outubro', '11 - novembro', '12 - dezembro'];

function pastaNotas_(criar) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PASTA_NOTAS');
  if (id) { try { const p = DriveApp.getFolderById(id); if (!p.isTrashed()) return p; } catch (e) {} }
  if (!criar) return null;
  const pasta = DriveApp.createFolder(PASTA_NOTAS);
  props.setProperty('PASTA_NOTAS', pasta.getId());
  return pasta;
}

function urlPastaNotas_() {
  try { const p = pastaNotas_(false); return p ? p.getUrl() : ''; } catch (e) { return ''; }
}

function subpasta_(mae, nome) {
  const achou = mae.getFoldersByName(nome);
  return achou.hasNext() ? achou.next() : mae.createFolder(nome);
}

/** Salva a foto ou o PDF da nota no Drive e devolve o link. */
function guardarNota_(g, linhaDados) {
  const n = g.nota;
  const tipos = { 'image/jpeg': 'jpg', 'image/png': 'png', 'application/pdf': 'pdf' };
  if (!n || !tipos[n.tipo] || !n.base64) throw new Error('A nota fiscal precisa ser uma foto ou um PDF.');
  const bytes = Utilities.base64Decode(n.base64);
  if (bytes.length > 15 * 1024 * 1024) throw new Error('O arquivo da nota passa de 15 MB.');
  const data = linhaDados[0];
  const pasta = subpasta_(subpasta_(pastaNotas_(true), String(data.getFullYear())), MESES_NOME[data.getMonth()]);
  const valor = 'R$ ' + linhaDados[3].toFixed(2).replace('.', ',');
  const nome = (Utilities.formatDate(data, fuso_(), 'yyyy-MM-dd') + ' ' + linhaDados[1] + ' - ' + linhaDados[2] + ' - ' + valor)
    .replace(/[\\/:*?"<>|#%]/g, '-').slice(0, 120) + '.' + tipos[n.tipo];
  const arquivo = pasta.createFile(Utilities.newBlob(bytes, n.tipo, nome));
  arquivo.setDescription('Gasto ' + g.id);
  return arquivo.getUrl();
}

/** Rode esta função uma vez no editor para autorizar o acesso ao Drive. */
function autorizarDrive() {
  const p = pastaNotas_(true);
  Logger.log('Pasta das notas: ' + p.getUrl());
}

/** Anota o que sobrou da colheita sem qualidade para vender: perdas e uso em casa, em kg (valores finais, não somas). */
function salvarSobra_(data, perdas, casa) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(data || ''))) throw new Error('Colheita inválida.');
  const kg = function (v) { const n = Math.round((Number(v) || 0) * 1000) / 1000; if (n < 0) throw new Error('Os quilos não podem ser negativos.'); return n || ''; };
  const resumo = planilha_().getSheetByName(ABA_RESUMO);
  const total = RESUMO_ULTIMA - RESUMO_PRIMEIRA + 1;
  const datas = resumo.getRange(RESUMO_PRIMEIRA, 1, total, 1).getValues();
  for (let i = 0; i < total; i++) {
    if (paraTextoData_(datas[i][0]) === data) {
      resumo.getRange(RESUMO_PRIMEIRA + i, COL_PERDAS, 1, 2).setValues([[kg(perdas), kg(casa)]]);
      return;
    }
  }
  throw new Error('Colheita não encontrada na planilha.');
}
