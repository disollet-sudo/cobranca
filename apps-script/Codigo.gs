/**
 * Cobrança WhatsApp · Di Solle — ponte entre a tela (GitHub Pages), o Google Drive e o n8n.
 *
 * COMO INSTALAR (uma vez):
 *  1. Crie uma planilha Google nova chamada "Cobrança WhatsApp".
 *  2. Extensões → Apps Script → apague o conteúdo e cole este arquivo inteiro.
 *  3. Preencha PASTA_BOLETOS_ID abaixo (o código no fim do link da pasta do Drive).
 *  4. Selecione a função "configurar" e clique em Executar (autorize quando pedir).
 *  5. Implantar → Nova implantação → tipo "App da Web"
 *       Executar como: Eu  |  Quem pode acessar: Qualquer pessoa  → Implantar.
 *  6. Copie a URL que termina em /exec.
 */

const TOKEN = 'COLE_AQUI_O_TOKEN';   // mesmo token configurado na tela e no n8n (não publique o token real)
const PASTA_BOLETOS_ID = 'COLE_AQUI_O_ID_DA_PASTA';

const ABA_HIST = 'Historico';
const ABA_CMD = 'Comandos';
const COLS_HIST = ['id', 'enviado_em', 'titulo', 'cd_empresa', 'cliente', 'fone', 'tipo', 'status', 'motivo', 'vencimento', 'valor', 'arquivo', 'mensagem'];
const COLS_CMD = ['id', 'criado_em', 'acao', 'registro_id', 'cd_empresa', 'fone', 'status', 'resultado', 'concluido_em'];

// ------------------------------------------------------------------ instalação
function configurar() {
  const ss = SpreadsheetApp.getActive();
  [[ABA_HIST, COLS_HIST], [ABA_CMD, COLS_CMD]].forEach(([nome, cols]) => {
    let sh = ss.getSheetByName(nome);
    if (!sh) sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const pasta = DriveApp.getFolderById(PASTA_BOLETOS_ID); // testa o acesso à pasta
  Logger.log('Tudo certo. Pasta de boletos: ' + pasta.getName());
}

// ------------------------------------------------------------------ entrada HTTP
function doGet() {
  return json({ ok: true, servico: 'cobranca-disolle' });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, erro: 'JSON inválido' }); }
  if (body.token !== TOKEN) return json({ ok: false, erro: 'Token inválido' });
  const acoes = {
    listar, telefone, reenviar, boleto, versao,
    n8n_registrar, n8n_boletos, n8n_baixar, n8n_comando, n8n_concluir,
  };
  const fn = acoes[body.acao];
  if (!fn) return json({ ok: false, erro: 'ação desconhecida' });
  try { return json(fn(body)); } catch (err) { return json({ ok: false, erro: String(err.message || err) }); }
}

// ------------------------------------------------------------------ tela
function listar() {
  const itens = ler(ABA_HIST).slice(-3000);
  const pend = ler(ABA_CMD).filter(c => c.status === 'pendente').map(c => String(c.registro_id));
  itens.forEach(i => { if (pend.includes(String(i.id))) i.na_fila = true; });
  itens.reverse();
  return { ok: true, itens };
}

function telefone(b) {
  const d = limpaFone(b.fone);
  if (!(d.length === 10 || d.length === 11)) return { ok: false, erro: 'Telefone deve ter DDD + número (10 ou 11 dígitos)' };
  if (!/^[0-9A-Za-z]{1,20}$/.test(String(b.cd_empresa || ''))) return { ok: false, erro: 'Código do cliente inválido' };
  if (!acha(ABA_HIST, b.id)) return { ok: false, erro: 'Registro não encontrado' };
  // so_salvar: só grava o número no CIGAM (o reenvio fica para o botão Reenviar)
  enfileira(b.so_salvar ? 'so_telefone' : 'telefone', b.id, String(b.cd_empresa), d);
  return { ok: true, status: 'na_fila', so_salvar: !!b.so_salvar };
}

function versao() { return { ok: true, versao: 2 }; }

function reenviar(b) {
  if (!acha(ABA_HIST, b.id)) return { ok: false, erro: 'Registro não encontrado' };
  enfileira('reenviar', b.id, '', '');
  return { ok: true, status: 'na_fila' };
}

function boleto(b) {
  const nome = String(b.nome || '').trim().replace(/[\/\\]/g, '-').replace(/[^0-9A-Za-z\- ]/g, '');
  if (!/\d{5,7}/.test(nome)) return { ok: false, erro: 'Nome do boleto inválido' };
  const base64 = String(b.base64 || '').replace(/^data:.*?;base64,/, '');
  if (base64.length < 100) return { ok: false, erro: 'Arquivo vazio' };
  const pasta = DriveApp.getFolderById(PASTA_BOLETOS_ID);
  const fileName = nome + '.pdf';
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const it = pasta.getFilesByName(fileName);
    let status = 'salvo';
    if (it.hasNext()) {
      if (!b.prorrogado) return { ok: false, status: 'ja_existe', erro: 'Já existe um boleto com esse nome (marque Prorrogado para substituir)' };
      const hoje = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd-MM-yyyy');
      while (it.hasNext()) it.next().setName(`${nome} - PRORROGADO em ${hoje}.pdf`);
      status = 'prorrogado';
    }
    const blob = Utilities.newBlob(Utilities.base64Decode(base64), 'application/pdf', fileName);
    const f = pasta.createFile(blob);
    return { ok: true, status, nome: fileName, fileId: f.getId() };
  } finally { lock.releaseLock(); }
}

// ------------------------------------------------------------------ n8n
function n8n_registrar(b) {
  const regs = Array.isArray(b.registros) ? b.registros : [];
  if (!regs.length) return { ok: true, gravados: 0 };
  const sh = aba(ABA_HIST);
  const linhas = regs.map(r => COLS_HIST.map(c => c === 'id' ? Utilities.getUuid() : (r[c] ?? '')));
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { sh.getRange(sh.getLastRow() + 1, 1, linhas.length, COLS_HIST.length).setNumberFormat('@').setValues(linhas); }
  finally { lock.releaseLock(); }
  return { ok: true, gravados: linhas.length };
}

function n8n_boletos() {
  const pasta = DriveApp.getFolderById(PASTA_BOLETOS_ID);
  const it = pasta.getFilesByType('application/pdf');
  const arquivos = [];
  while (it.hasNext()) { const f = it.next(); arquivos.push({ id: f.getId(), name: f.getName() }); }
  return { ok: true, arquivos };
}

function n8n_baixar(b) {
  const f = DriveApp.getFileById(b.fileId);
  return { ok: true, nome: f.getName(), base64: Utilities.base64Encode(f.getBlob().getBytes()) };
}

// devolve o pedido mais antigo da fila (um por vez) já com os dados do envio original
function n8n_comando() {
  const c = ler(ABA_CMD).find(x => x.status === 'pendente');
  if (!c) return { ok: true, comando: null };
  const h = acha(ABA_HIST, c.registro_id);
  return { ok: true, comando: { ...c, registro: h ? h.obj : null } };
}

// b = { comando_id, status, resultado, historico: { campos a atualizar na linha do histórico } }
function n8n_concluir(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const c = acha(ABA_CMD, b.comando_id);
    if (!c) return { ok: false, erro: 'comando não encontrado' };
    atualiza(ABA_CMD, c.linha, { status: b.status || 'feito', resultado: b.resultado || '', concluido_em: new Date().toISOString() });
    if (b.historico && c.obj.registro_id) {
      const h = acha(ABA_HIST, c.obj.registro_id);
      if (h) atualiza(ABA_HIST, h.linha, b.historico);
    }
    return { ok: true };
  } finally { lock.releaseLock(); }
}

// ------------------------------------------------------------------ utilidades
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function aba(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function limpaFone(f) {
  let d = String(f || '').replace(/\D/g, '');
  if (d.startsWith('55') && (d.length === 12 || d.length === 13)) d = d.slice(2);
  return d.replace(/^0+/, '');
}
function ler(nome) {
  const v = aba(nome).getDataRange().getDisplayValues();
  const cab = v.shift();
  return v.filter(l => l[0]).map(l => Object.fromEntries(cab.map((c, i) => [c, l[i]])));
}
function acha(nome, id) {
  const v = aba(nome).getDataRange().getDisplayValues();
  const cab = v[0];
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) {
    return { linha: i + 1, obj: Object.fromEntries(cab.map((c, k) => [c, v[i][k]])) };
  }
  return null;
}
function atualiza(nome, linha, campos) {
  const sh = aba(nome);
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  Object.keys(campos).forEach(k => {
    const col = cab.indexOf(k);
    if (col >= 0 && k !== 'id') sh.getRange(linha, col + 1).setNumberFormat('@').setValue(campos[k]);
  });
}
function enfileira(acao, registroId, cd, fone) {
  const sh = aba(ABA_CMD);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const linha = [Utilities.getUuid(), new Date().toISOString(), acao, String(registroId), cd, fone, 'pendente', '', ''];
    sh.getRange(sh.getLastRow() + 1, 1, 1, linha.length).setNumberFormat('@').setValues([linha]);
  } finally { lock.releaseLock(); }
}
