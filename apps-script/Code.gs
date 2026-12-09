/**
 * Casa Verde Financeiro — app de lançamentos Loja + Clínica
 * Google Apps Script ligado a uma Planilha Google.
 *
 * Primeira vez: rode a função "configurar" (menu Executar) e autorize.
 * Depois: Implantar > Nova implantação > App da Web.
 */

var ABA_LANC = 'Lancamentos';
var ABA_CAT = 'Categorias';
var ABA_USU = 'Usuarios';
var PASTA_COMPROVANTES = 'Casa Verde - Comprovantes';
var TZ = 'America/Sao_Paulo';

var COLUNAS = ['ID', 'Criado em', 'Lançado por', 'Tipo', 'Unidade', 'Categoria',
  'Descrição', 'Valor', 'Vencimento', 'Pagamento', 'Status', 'Forma', 'Comprovante', 'Obs'];

var CATEGORIAS_PADRAO = [
  // Tipo, Unidade, Categoria
  ['Saída', 'Loja', 'Compras de mercadoria'],
  ['Saída', 'Loja', 'Salários'],
  ['Saída', 'Loja', 'Encargos (FGTS/INSS)'],
  ['Saída', 'Loja', '13º e férias'],
  ['Saída', 'Loja', 'Aluguel'],
  ['Saída', 'Loja', 'Impostos (DAS/ISS)'],
  ['Saída', 'Loja', 'Sistemas e telefone'],
  ['Saída', 'Loja', 'Cartão de crédito'],
  ['Saída', 'Loja', 'Tarifas bancárias'],
  ['Saída', 'Loja', 'Carro e entregas'],
  ['Saída', 'Loja', 'Empréstimo'],
  ['Saída', 'Loja', 'Outros'],
  ['Saída', 'Clínica', 'Salário vet e plantão'],
  ['Saída', 'Clínica', 'Exames e laboratórios'],
  ['Saída', 'Clínica', 'Especialistas'],
  ['Saída', 'Clínica', 'Insumos e materiais'],
  ['Saída', 'Clínica', 'Fornecedores'],
  ['Saída', 'Clínica', 'Software e telecom'],
  ['Saída', 'Clínica', 'Marketing'],
  ['Saída', 'Clínica', 'Outros'],
  ['Saída', 'Compartilhado', 'Contador'],
  ['Saída', 'Compartilhado', 'Luz e água'],
  ['Saída', 'Compartilhado', 'Retirada do sócio'],
  ['Saída', 'Compartilhado', 'Investimentos e equipamentos'],
  ['Saída', 'Compartilhado', 'Outros'],
  ['Entrada', 'Loja', 'Vendas PDV'],
  ['Entrada', 'Loja', 'Vendas site'],
  ['Entrada', 'Loja', 'Outros'],
  ['Entrada', 'Clínica', 'Atendimentos'],
  ['Entrada', 'Clínica', 'Repasse Petlove'],
  ['Entrada', 'Clínica', 'Outros'],
  ['Entrada', 'Compartilhado', 'Aporte do sócio'],
  ['Entrada', 'Compartilhado', 'Outros']
];

/* ---------------- Configuração ---------------- */

function configurar() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lanc = ss.getSheetByName(ABA_LANC) || ss.insertSheet(ABA_LANC);
  if (lanc.getLastRow() === 0) {
    lanc.appendRow(COLUNAS);
    lanc.setFrozenRows(1);
    lanc.getRange(1, 1, 1, COLUNAS.length).setFontWeight('bold')
      .setBackground('#0F4C35').setFontColor('#FFFFFF');
  }
  // Datas guardadas como texto AAAA-MM-DD para não haver confusão de fuso
  lanc.getRange('I:J').setNumberFormat('@');
  lanc.getRange('H:H').setNumberFormat('#,##0.00');

  var cat = ss.getSheetByName(ABA_CAT);
  if (!cat) {
    cat = ss.insertSheet(ABA_CAT);
    cat.appendRow(['Tipo', 'Unidade', 'Categoria']);
    cat.getRange(2, 1, CATEGORIAS_PADRAO.length, 3).setValues(CATEGORIAS_PADRAO);
    cat.setFrozenRows(1);
    cat.getRange(1, 1, 1, 3).setFontWeight('bold');
  }

  var usu = ss.getSheetByName(ABA_USU);
  if (!usu) {
    usu = ss.insertSheet(ABA_USU);
    usu.appendRow(['Nome', 'PIN']);
    usu.getRange(2, 1, 2, 1).setValues([['Erick'], ['Alessandra']]);
    usu.getRange(1, 1, 1, 2).setFontWeight('bold');
  }
  usu.getRange('B:B').setNumberFormat('@');

  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PIN')) props.setProperty('PIN', '1234');
  pastaComprovantes_();
  SpreadsheetApp.getActiveSpreadsheet().toast('Pronto! Coloque o PIN de cada pessoa na aba Usuarios, coluna B.');
}

/** Versão 2: cada pessoa tem o próprio PIN na aba Usuarios (coluna B). Rode uma vez. */
function migrarV2() {
  var usu = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_USU);
  usu.clear();
  usu.getRange('B:B').setNumberFormat('@');
  usu.getRange(1, 1, 3, 2).setValues([['Nome', 'PIN'], ['Erick', ''], ['Alessandra', '']]);
  usu.getRange(1, 1, 1, 2).setFontWeight('bold');
  usu.setColumnWidth(1, 160);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Casa Verde')
    .addItem('Configurar planilha', 'configurar')
    .addToUi();
}

/* ---------------- Web app ---------------- */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Casa Verde Financeiro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------- API para o app instalável (GitHub Pages) ---------------- */

var API_FUNCOES = { listarUsuarios: listarUsuarios, entrar: entrar, salvarLancamento: salvarLancamento,
  marcarPago: marcarPago, excluirLancamento: excluirLancamento, listar: listar, aPagar: aPagar, painel: painel };

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    var fn = API_FUNCOES[req.fn];
    if (!fn) throw new Error('Função desconhecida');
    out = { ok: true, data: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, erro: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function usuarios_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_USU);
  return sh.getDataRange().getValues().slice(1)
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) { return { nome: String(r[0]).trim(), pin: String(r[1] || '').trim() }; });
}

/** Só os nomes, para a tela de entrada (sem PIN). */
function listarUsuarios() {
  return usuarios_().map(function (u) { return u.nome; });
}

/** Confere nome + PIN. Se a pessoa ainda não tem PIN na planilha, vale o PIN geral (1234). */
function checar_(cred) {
  cred = cred || {};
  var u = usuarios_().filter(function (x) { return x.nome === cred.u; })[0];
  if (!u) throw new Error('PIN incorreto');
  var certo = u.pin || PropertiesService.getScriptProperties().getProperty('PIN') || '1234';
  if (String(cred.p) !== certo) throw new Error('PIN incorreto');
  return u.nome;
}

function entrar(cred) {
  var nome = checar_(cred);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cats = ss.getSheetByName(ABA_CAT).getDataRange().getValues().slice(1)
    .filter(function (r) { return r[2]; })
    .map(function (r) { return { tipo: r[0], unidade: r[1], categoria: r[2] }; });
  return { categorias: cats, nome: nome, hoje: hoje_() };
}

/* ---------------- Lançamentos ---------------- */

function salvarLancamento(cred, l) {
  var nome = checar_(cred);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_LANC);
    var valor = Number(String(l.valor).replace(',', '.'));
    if (!(valor > 0)) throw new Error('Valor inválido');
    if (['Entrada', 'Saída'].indexOf(l.tipo) < 0) throw new Error('Tipo inválido');
    if (['Loja', 'Clínica', 'Compartilhado'].indexOf(l.unidade) < 0) throw new Error('Unidade inválida');

    var link = '';
    if (l.foto) link = salvarFoto_(l.foto, l.descricao || l.categoria);

    var status = l.status === 'Pago' ? 'Pago' : 'A pagar';
    var venc = l.vencimento || hoje_();
    var pag = status === 'Pago' ? (l.pagamento || hoje_()) : '';
    var id = Utilities.getUuid().slice(0, 8);
    sh.appendRow([id, new Date(), nome, l.tipo, l.unidade, l.categoria || 'Outros',
      l.descricao || '', valor, venc, pag, status, l.forma || '', link, l.obs || '']);
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function marcarPago(cred, id, dataPag) {
  var usuario = checar_(cred);
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_LANC);
  var ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      var linha = i + 2;
      sh.getRange(linha, 10).setValue(dataPag || hoje_());
      sh.getRange(linha, 11).setValue('Pago');
      var obs = sh.getRange(linha, 14).getValue();
      sh.getRange(linha, 14).setValue((obs ? obs + ' | ' : '') + 'Baixa por ' + (usuario || '?'));
      return { ok: true };
    }
  }
  throw new Error('Lançamento não encontrado');
}

function excluirLancamento(cred, id) {
  checar_(cred);
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_LANC);
  var ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) { sh.deleteRow(i + 2); return { ok: true }; }
  }
  throw new Error('Lançamento não encontrado');
}

function lerTodos_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_LANC);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, COLUNAS.length).getValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) {
      return {
        id: String(r[0]), criado: r[1] instanceof Date ? r[1].getTime() : 0, usuario: r[2],
        tipo: r[3], unidade: r[4], categoria: r[5], descricao: r[6], valor: Number(r[7]) || 0,
        vencimento: dataTxt_(r[8]), pagamento: dataTxt_(r[9]), status: r[10], forma: r[11],
        comprovante: r[12], obs: r[13]
      };
    });
}

/** Lista para a tela "Lançamentos": mês (AAAA-MM) por data de pagamento ou vencimento. */
function listar(cred, mes) {
  checar_(cred);
  return lerTodos_().filter(function (l) {
    var ref = l.pagamento || l.vencimento;
    return ref.slice(0, 7) === mes;
  }).sort(function (a, b) { return b.criado - a.criado; });
}

/** Contas a pagar em aberto (todas), ordenadas por vencimento. */
function aPagar(cred) {
  checar_(cred);
  return lerTodos_().filter(function (l) { return l.status !== 'Pago'; })
    .sort(function (a, b) { return a.vencimento < b.vencimento ? -1 : 1; });
}

/* ---------------- Painel ---------------- */

function painel(cred, mes) {
  checar_(cred);
  var todos = lerTodos_();
  var hoje = hoje_();
  var em7 = somaDias_(hoje, 7), em30 = somaDias_(hoje, 30);
  var unidades = ['Loja', 'Clínica', 'Compartilhado'];
  var r = { mes: mes, porUnidade: {}, categorias: {}, entradas: 0, saidas: 0,
    atrasado: 0, prox7: 0, prox30: 0, qtdAtrasado: 0, caixaAcumulado: 0, entradasPrevistas30: 0 };
  unidades.forEach(function (u) { r.porUnidade[u] = { entradas: 0, saidas: 0 }; });

  todos.forEach(function (l) {
    var sinal = l.tipo === 'Entrada' ? 1 : -1;
    if (l.status === 'Pago') {
      r.caixaAcumulado += sinal * l.valor;
      if (l.pagamento.slice(0, 7) === mes) {
        var u = r.porUnidade[l.unidade] || (r.porUnidade[l.unidade] = { entradas: 0, saidas: 0 });
        if (l.tipo === 'Entrada') { u.entradas += l.valor; r.entradas += l.valor; }
        else {
          u.saidas += l.valor; r.saidas += l.valor;
          var k = l.unidade + ' · ' + l.categoria;
          r.categorias[k] = (r.categorias[k] || 0) + l.valor;
        }
      }
    } else {
      if (l.tipo === 'Saída') {
        if (l.vencimento < hoje) { r.atrasado += l.valor; r.qtdAtrasado++; }
        else if (l.vencimento <= em7) r.prox7 += l.valor;
        if (l.vencimento <= em30) r.prox30 += l.valor;
      } else if (l.vencimento <= em30) {
        r.entradasPrevistas30 += l.valor;
      }
    }
  });

  // Rateio do Compartilhado pela proporção do faturamento do mês
  var fatL = r.porUnidade['Loja'].entradas, fatC = r.porUnidade['Clínica'].entradas;
  var tot = fatL + fatC;
  r.pctLoja = tot ? fatL / tot : 0.83;
  r.pctClinica = tot ? fatC / tot : 0.17;
  var comp = r.porUnidade['Compartilhado'].saidas;
  r.resultadoLoja = fatL - r.porUnidade['Loja'].saidas - comp * r.pctLoja;
  r.resultadoClinica = fatC - r.porUnidade['Clínica'].saidas - comp * r.pctClinica;

  r.topCategorias = Object.keys(r.categorias).map(function (k) { return { nome: k, valor: r.categorias[k] }; })
    .sort(function (a, b) { return b.valor - a.valor; }).slice(0, 8);
  delete r.categorias;
  return r;
}

/* ---------------- Utilidades ---------------- */

function salvarFoto_(dataUrl, nome) {
  var partes = String(dataUrl).split(',');
  var mime = (partes[0].match(/data:(.*?);/) || [])[1] || 'image/jpeg';
  var blob = Utilities.newBlob(Utilities.base64Decode(partes[1]), mime,
    hoje_() + ' ' + String(nome || 'comprovante').slice(0, 40) + '.jpg');
  return pastaComprovantes_().createFile(blob).getUrl();
}

function pastaComprovantes_() {
  var it = DriveApp.getFoldersByName(PASTA_COMPROVANTES);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_COMPROVANTES);
}

function hoje_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

function dataTxt_(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  var s = String(v).trim();
  var m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/); // aceita DD/MM/AAAA digitado na planilha
  return m ? m[3] + '-' + m[2] + '-' + m[1] : s.slice(0, 10);
}

function somaDias_(iso, n) {
  var p = iso.split('-');
  var d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + n, 12);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}
