/**
 * Postura Livre · Vendas & Dashboard
 * Recebe o webhook da Hotmart (v2), grava cada venda na aba "Vendas"
 * e mantém o "Dashboard" calculado por fórmulas.
 *
 * Funções:
 *  - setup()       → roda 1 vez: cria abas, formatação e fórmulas.
 *  - doPost(e)     → webhook da Hotmart (cada evento de compra).
 *  - doGet(e)      → ?acao=resumo (JSON) | ?acao=gasto&data=AAAA-MM-DD&valor=123.45&chave=...
 */

const TZ = 'America/Sao_Paulo';
const ABA_VENDAS = 'Vendas';
const ABA_DASH = 'Dashboard';
const ABA_GASTO = 'Gasto Meta';
const ABA_CONFIG = 'Config';
const ABA_LOG = 'Log';

const COLS = ['Data', 'Hora', 'Transação', 'Produto', 'ID produto', 'Tipo', 'Status',
  'Pagamento', 'Parcelas', 'Valor (R$)', 'Líquido (R$)', 'Comprador', 'E-mail',
  'src', 'sck', 'xcod', 'Transação principal', 'Último evento', 'Atualizado em'];

const PRODUTOS_PADRAO = [
  ['8998961', 'Protocolo Postura Livre', 'Principal'],
  ['9042825', 'Pausa Ativa', 'Bump'],
  ['8954637', 'Coluna Livre', 'Bump'],
  ['9074264', 'Avaliação da Sua Postura', 'Upsell'],
  ['9118819', 'Avaliação Express da Postura', 'Downsell'],
];

const STATUS = {
  APPROVED: 'Aprovada', COMPLETE: 'Aprovada', COMPLETED: 'Aprovada',
  REFUNDED: 'Reembolsada', CHARGEBACK: 'Chargeback', PROTESTED: 'Reclamação',
  DISPUTE: 'Reclamação', CANCELED: 'Cancelada', CANCELLED: 'Cancelada',
  EXPIRED: 'Expirada', WAITING_PAYMENT: 'Aguardando', BILLET_PRINTED: 'Aguardando',
  PRINTED_BILLET: 'Aguardando', DELAYED: 'Atrasada', OVERDUE: 'Atrasada',
};

const COR = { escuro: '#0f3d3e', medio: '#1f6f6b', claro: '#e8f3f1', borda: '#cfe3df', texto: '#16302f' };

/* ------------------------------------------------------------------ */
/* SETUP                                                                */
/* ------------------------------------------------------------------ */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  // fórmulas são gravadas com sintaxe en_US; troca para pt_BR só no final
  ss.setSpreadsheetLocale('en_US');
  SpreadsheetApp.flush();

  const vendas = aba_(ss, ABA_VENDAS);
  const dash = aba_(ss, ABA_DASH);
  const gasto = aba_(ss, ABA_GASTO);
  const cfg = aba_(ss, ABA_CONFIG);
  const log = aba_(ss, ABA_LOG);

  /* Vendas */
  vendas.getRange(1, 1, 1, COLS.length).setValues([COLS])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground(COR.escuro);
  vendas.setFrozenRows(1);
  vendas.getRange('A:A').setNumberFormat('dd/mm/yyyy');
  vendas.getRange('B:B').setNumberFormat('hh:mm');
  vendas.getRange('J:K').setNumberFormat('R$ #,##0.00');
  vendas.getRange('S:S').setNumberFormat('dd/mm/yyyy hh:mm');
  vendas.setColumnWidths(1, COLS.length, 110);
  vendas.setColumnWidth(4, 210);
  vendas.setColumnWidth(12, 170);
  vendas.setColumnWidth(13, 200);
  if (!vendas.getFilter()) vendas.getRange(1, 1, vendas.getMaxRows(), COLS.length).createFilter();

  /* Gasto Meta */
  gasto.getRange('A1:C1').setValues([['Data', 'Gasto Meta (R$)', 'Obs.']])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground(COR.escuro);
  gasto.setFrozenRows(1);
  gasto.getRange('A:A').setNumberFormat('dd/mm/yyyy');
  gasto.getRange('B:B').setNumberFormat('R$ #,##0.00');
  gasto.setColumnWidths(1, 3, 140);

  /* Config */
  cfg.clear();
  cfg.getRange('A1:C1').setValues([['ID produto', 'Nome', 'Tipo']])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground(COR.escuro);
  cfg.getRange(2, 1, PRODUTOS_PADRAO.length, 3).setValues(PRODUTOS_PADRAO);
  cfg.getRange('E1:F1').setValues([['ID do anúncio (sck)', 'Nome do anúncio']])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground(COR.escuro);
  cfg.getRange('H1:I1').setValues([['Configuração', 'Valor']])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground(COR.escuro);
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CHAVE_GASTO')) props.setProperty('CHAVE_GASTO', Utilities.getUuid().slice(0, 12));
  cfg.getRange('H2:I4').setValues([
    ['HOTTOK (opcional, cole aqui o da Hotmart)', ''],
    ['Chave do gasto (uso interno)', props.getProperty('CHAVE_GASTO')],
    ['Fuso', TZ],
  ]);
  cfg.setColumnWidth(1, 110); cfg.setColumnWidth(2, 220); cfg.setColumnWidth(5, 170);
  cfg.setColumnWidth(6, 230); cfg.setColumnWidth(8, 280); cfg.setColumnWidth(9, 200);

  /* Log */
  log.getRange('A1:C1').setValues([['Recebido em', 'Evento', 'Corpo']]).setFontWeight('bold');
  log.setFrozenRows(1);

  montarDashboard_(dash);

  ss.setActiveSheet(dash);
  ss.moveActiveSheet(1);
  const padrao = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1') || ss.getSheetByName('Planilha1');
  if (padrao && ss.getSheets().length > 1) ss.deleteSheet(padrao);
  SpreadsheetApp.flush();
  ss.setSpreadsheetLocale('pt_BR');
  return 'ok';
}

function aba_(ss, nome) { return ss.getSheetByName(nome) || ss.insertSheet(nome); }

function montarDashboard_(d) {
  d.clear();
  d.setHiddenGridlines(true);
  d.setColumnWidth(1, 24);
  d.setColumnWidths(2, 9, 128);
  d.setColumnWidth(2, 230);
  d.getRange('B2').setValue('Postura Livre · Vendas').setFontSize(20).setFontWeight('bold').setFontColor(COR.escuro);
  d.getRange('B3').setFormula('="Atualizado em "&TEXT(NOW(),"dd/mm/yyyy hh:mm")&" · fonte: webhook Hotmart"')
    .setFontColor('#6b7f7d');

  const V = ABA_VENDAS + '!';
  const aprov = V + '$G:$G,"Aprovada"';
  const periodos = [
    ['Hoje', '"="&TODAY()', null],
    ['7 dias', '">="&TODAY()-6', null],
    ['Mês', '">="&EOMONTH(TODAY(),-1)+1', null],
    ['Total', null, null],
  ];
  const cnt = (tipo, crit) => 'COUNTIFS(' + V + '$F:$F,"' + tipo + '",' + aprov + (crit ? ',' + V + '$A:$A,' + crit : '') + ')';
  const sum = (col, crit) => 'SUMIFS(' + V + '$' + col + ':$' + col + ',' + aprov + (crit ? ',' + V + '$A:$A,' + crit : '') + ')';
  const gas = (crit) => crit ? 'SUMIFS(\'' + ABA_GASTO + '\'!$B:$B,\'' + ABA_GASTO + '\'!$A:$A,' + crit + ')' : 'SUM(\'' + ABA_GASTO + '\'!$B:$B)';

  /* Cabeçalho do quadro de indicadores */
  d.getRange('B5:F5').setValues([['Indicador', 'Hoje', '7 dias', 'Mês', 'Total']]);
  const linhas = [
    ['Vendas do Protocolo', p => '=' + cnt('Principal', p)],
    ['Bumps vendidos', p => '=' + cnt('Bump', p)],
    ['Taxa de bump', p => '=IFERROR(' + cnt('Bump', p) + '/' + cnt('Principal', p) + ',0)'],
    ['Upsell (Avaliação)', p => '=' + cnt('Upsell', p)],
    ['Downsell (Express)', p => '=' + cnt('Downsell', p)],
    ['Faturamento bruto', p => '=' + sum('J', p)],
    ['Líquido (comissão)', p => '=' + sum('K', p)],
    ['Gasto Meta', p => '=' + gas(p)],
    ['ROAS real (líquido ÷ gasto)', p => '=IFERROR(' + sum('K', p) + '/' + gas(p) + ',"—")'],
    ['Custo por venda', p => '=IFERROR(' + gas(p) + '/' + cnt('Principal', p) + ',"—")'],
    ['Reembolsos + chargebacks', p => '=COUNTIFS(' + V + '$G:$G,"Reembolsada"' + (p ? ',' + V + '$A:$A,' + p : '') + ')+COUNTIFS(' + V + '$G:$G,"Chargeback"' + (p ? ',' + V + '$A:$A,' + p : '') + ')'],
  ];
  linhas.forEach((l, i) => {
    const r = 6 + i;
    d.getRange(r, 2).setValue(l[0]);
    periodos.forEach((p, j) => d.getRange(r, 3 + j).setFormula(l[1](p[1])));
  });
  estiloTabela_(d, 5, 2, linhas.length + 1, 5);
  d.getRange('C8:F8').setNumberFormat('0.0%');
  d.getRange('C11:F13').setNumberFormat('R$ #,##0.00');
  d.getRange('C14:F14').setNumberFormat('0.00');
  d.getRange('C15:F15').setNumberFormat('R$ #,##0.00');
  d.getRange('B14:F14').setBackground('#fff4d6').setFontWeight('bold');

  /* Últimos 14 dias */
  d.getRange('H5:M5').setValues([['Dia', 'Protocolo', 'Bumps', 'Líquido', 'Gasto Meta', 'ROAS']]);
  for (let i = 0; i < 14; i++) {
    const r = 6 + i;
    const c = '$H' + r;
    d.getRange(r, 8).setFormula('=TODAY()-' + i);
    d.getRange(r, 9).setFormula('=' + cnt('Principal', c));
    d.getRange(r, 10).setFormula('=' + cnt('Bump', c));
    d.getRange(r, 11).setFormula('=' + sum('K', c));
    d.getRange(r, 12).setFormula('=' + gas(c));
    d.getRange(r, 13).setFormula('=IFERROR(K' + r + '/L' + r + ',"—")');
  }
  estiloTabela_(d, 5, 8, 15, 6);
  d.getRange('H6:H19').setNumberFormat('ddd dd/mm');
  d.getRange('K6:L19').setNumberFormat('R$ #,##0.00');
  d.getRange('M6:M19').setNumberFormat('0.00');
  d.setColumnWidths(8, 6, 105);

  /* Por produto */
  d.getRange('B19:E19').setValues([['Produto', 'Tipo', 'Vendas', 'Líquido']]);
  const cfg = "'" + ABA_CONFIG + "'!";
  for (let i = 0; i < 6; i++) {
    const r = 20 + i, cr = 2 + i;
    d.getRange(r, 2).setFormula('=IF(' + cfg + 'B' + cr + '="","",' + cfg + 'B' + cr + ')');
    d.getRange(r, 3).setFormula('=IF(' + cfg + 'C' + cr + '="","",' + cfg + 'C' + cr + ')');
    d.getRange(r, 4).setFormula('=IF(' + cfg + 'A' + cr + '="","",COUNTIFS(' + V + '$E:$E,' + cfg + 'A' + cr + '&"",' + aprov + '))');
    d.getRange(r, 5).setFormula('=IF(' + cfg + 'A' + cr + '="","",SUMIFS(' + V + '$K:$K,' + V + '$E:$E,' + cfg + 'A' + cr + '&"",' + aprov + '))');
  }
  estiloTabela_(d, 19, 2, 7, 4);
  d.getRange('E20:E25').setNumberFormat('R$ #,##0.00');

  /* Por anúncio (sck) */
  d.getRange('B28').setValue('Vendas do Protocolo por anúncio (sck)').setFontWeight('bold').setFontColor(COR.escuro);
  d.getRange('B29').setFormula('=IFERROR(QUERY(' + ABA_VENDAS + '!A2:S,"select O, count(C), sum(K) where G = \'Aprovada\' and F = \'Principal\' and O is not null and O <> \'\' group by O order by count(C) desc label O \'sck (ID do anúncio)\', count(C) \'Vendas\', sum(K) \'Líquido\'",0),"Sem vendas com sck ainda")');
  d.getRange('E29').setValue('Nome do anúncio').setFontWeight('bold');
  d.getRange('E30').setFormula('=ARRAYFORMULA(IF(B30:B60="","",IFERROR(VLOOKUP(B30:B60&"",{' + cfg + 'E2:E&"",' + cfg + 'F2:F},2,0),"(ver Config)")))');
  d.getRange('D30:D60').setNumberFormat('R$ #,##0.00');
  d.getRange('B29:E29').setBackground(COR.medio).setFontColor('#ffffff').setFontWeight('bold');
  d.setFrozenRows(3);
}

function estiloTabela_(d, r, c, nl, nc) {
  const t = d.getRange(r, c, nl, nc);
  t.setBorder(true, true, true, true, true, true, COR.borda, SpreadsheetApp.BorderStyle.SOLID)
    .setFontColor(COR.texto).setVerticalAlignment('middle');
  d.getRange(r, c, 1, nc).setBackground(COR.medio).setFontColor('#ffffff').setFontWeight('bold');
  for (let i = 1; i < nl; i++) d.getRange(r + i, c, 1, nc).setBackground(i % 2 ? '#ffffff' : COR.claro);
  d.getRange(r, c + 1, nl, nc - 1).setHorizontalAlignment('center');
}

/* ------------------------------------------------------------------ */
/* WEBHOOK HOTMART                                                      */
/* ------------------------------------------------------------------ */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const body = JSON.parse(raw);
    const evento = body.event || '';
    registrarLog_(ss, evento, raw);

    const hottok = String(ss.getSheetByName(ABA_CONFIG).getRange('I2').getValue() || '').trim();
    const recebido = body.hottok || (e.parameter && e.parameter.hottok) ||
      (e.headers && (e.headers['X-HOTMART-HOTTOK'] || e.headers['x-hotmart-hottok']));
    if (hottok && recebido && recebido !== hottok) return json_({ ok: false, erro: 'hottok' });

    if (evento.indexOf('PURCHASE_') !== 0 || evento === 'PURCHASE_OUT_OF_SHOPPING_CART') {
      return json_({ ok: true, ignorado: evento });
    }
    gravarVenda_(ss, body);
    return json_({ ok: true });
  } catch (err) {
    registrarLog_(SpreadsheetApp.getActive(), 'ERRO', String(err && err.stack || err));
    return json_({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function gravarVenda_(ss, body) {
  const d = body.data || {};
  const p = d.purchase || {};
  const prod = d.product || {};
  const buyer = d.buyer || {};
  const orig = p.origin || {};
  const trans = p.transaction || '';
  if (!trans) return;

  const idProd = String(prod.id || '');
  const mapa = mapaProdutos_(ss);
  const ehBump = !!(p.order_bump && p.order_bump.is_order_bump);
  const info = Object.assign({}, mapa[idProd] || { nome: prod.name || idProd, tipo: ehBump ? 'Bump' : 'Outro' });
  // produto cadastrado como bump mas comprado sozinho (ex.: Coluna Livre na própria página) não conta como bump
  if (info.tipo === 'Bump' && p.order_bump && !ehBump) info.tipo = 'Avulso';

  const ts = p.approved_date || p.order_date || body.creation_date || Date.now();
  const dt = new Date(Number(ts));
  const dia = new Date(Utilities.formatDate(dt, TZ, 'yyyy/MM/dd') + ' 00:00:00');
  const hora = Utilities.formatDate(dt, TZ, 'HH:mm');

  let liquido = '';
  (d.commissions || []).forEach(c => { if (String(c.source).toUpperCase() === 'PRODUCER') liquido = Number(c.value); });

  const statusApi = String(p.status || '').toUpperCase();
  const status = STATUS[statusApi] || (body.event === 'PURCHASE_APPROVED' || body.event === 'PURCHASE_COMPLETE' ? 'Aprovada' : statusApi || body.event);

  const linha = [
    dia, hora, trans, info.nome, idProd, info.tipo, status,
    (p.payment && p.payment.type) || '', (p.payment && p.payment.installments_number) || '',
    (p.price && Number(p.price.value)) || '', liquido,
    buyer.name || '', buyer.email || '',
    orig.src || '', orig.sck || '', orig.xcod || '',
    (p.order_bump && p.order_bump.parent_purchase_transaction) || '',
    body.event || '', new Date(),
  ];

  const sh = ss.getSheetByName(ABA_VENDAS);
  const achou = sh.getRange('C:C').createTextFinder(trans).matchEntireCell(true).findNext();
  if (achou && achou.getRow() > 1) {
    const r = achou.getRow();
    const atual = sh.getRange(r, 1, 1, COLS.length).getValues()[0];
    // mantém data original da compra e dados que o evento novo não trouxe
    for (let i = 0; i < linha.length; i++) if (linha[i] === '' && atual[i] !== '') linha[i] = atual[i];
    if (status !== 'Aprovada' && atual[0]) { linha[0] = atual[0]; linha[1] = atual[1]; }
    sh.getRange(r, 1, 1, COLS.length).setValues([linha]);
  } else {
    sh.appendRow(linha);
  }
}

function mapaProdutos_(ss) {
  const v = ss.getSheetByName(ABA_CONFIG).getRange('A2:C30').getValues();
  const m = {};
  v.forEach(r => { if (r[0] !== '') m[String(r[0])] = { nome: r[1], tipo: r[2] }; });
  return m;
}

function registrarLog_(ss, evento, corpo) {
  const sh = ss.getSheetByName(ABA_LOG);
  if (!sh) return;
  sh.appendRow([new Date(), evento, String(corpo).slice(0, 45000)]);
  if (sh.getLastRow() > 1500) sh.deleteRows(2, 500);
}

/* ------------------------------------------------------------------ */
/* GET: resumo e gasto                                                  */
/* ------------------------------------------------------------------ */
function doGet(e) {
  const ss = SpreadsheetApp.getActive();
  const q = (e && e.parameter) || {};
  const chave = PropertiesService.getScriptProperties().getProperty('CHAVE_GASTO');
  if (!chave || q.chave !== chave) return json_({ ok: false, erro: 'chave' });
  if (q.acao === 'gasto') {
    const dia = new Date(q.data.replace(/-/g, '/') + ' 00:00:00');
    const valor = Number(q.valor);
    const sh = ss.getSheetByName(ABA_GASTO);
    const alvo = Utilities.formatDate(dia, TZ, 'yyyy-MM-dd');
    const vals = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
    let r = 0;
    vals.forEach((v, i) => { if (v[0] instanceof Date && Utilities.formatDate(v[0], TZ, 'yyyy-MM-dd') === alvo) r = i + 2; });
    if (r) sh.getRange(r, 2, 1, 2).setValues([[valor, q.obs || 'Meta (API)']]);
    else sh.appendRow([dia, valor, q.obs || 'Meta (API)']);
    return json_({ ok: true, data: alvo, valor: valor });
  }
  // resumo (padrão)
  const sh = ss.getSheetByName(ABA_VENDAS);
  const n = sh.getLastRow() - 1;
  const linhas = n > 0 ? sh.getRange(2, 1, n, COLS.length).getValues() : [];
  const desde = q.desde ? new Date(q.desde.replace(/-/g, '/') + ' 00:00:00') : null;
  const vendas = linhas.filter(r => !desde || (r[0] instanceof Date && r[0] >= desde)).map(r => ({
    data: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : r[0], hora: r[1],
    transacao: r[2], produto: r[3], tipo: r[5], status: r[6], pagamento: r[7], parcelas: r[8],
    valor: r[9], liquido: r[10], src: r[13], sck: r[14], principal: r[16], evento: r[17],
  }));
  return json_({ ok: true, total: vendas.length, vendas: vendas });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
