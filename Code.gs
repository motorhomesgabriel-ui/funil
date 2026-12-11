/**
 * Gabriel Motorhomes — Funil de vendas (backend)
 * Planilha + API para o site (GitHub Pages) e para o Painel do funil.
 *
 * 1) Rode a função "configurar" uma vez (cria abas, cabeçalhos e a chave do painel).
 * 2) Implante como App da Web: Executar como "Eu", Acesso "Qualquer pessoa".
 */

var ABA_LEADS = 'Leads';
var ABA_ESTOQUE = 'Estoque';
var ABA_HIST = 'Histórico';
var ABA_RESUMO = 'Resumo';

var ETAPAS = ['Novo contato', 'Em conversa', 'Visita / Avaliação', 'Proposta', 'Fechado', 'Perdido'];
var TIPOS = ['Quer comprar', 'Quer vender', 'Dúvida'];

var COL_LEADS = ['ID', 'Data', 'Nome', 'Telefone', 'Cidade', 'Tipo', 'Etapa',
  'Motorhome de interesse', 'Orçamento', 'Veículo oferecido (modelo/ano)', 'Km do veículo oferecido',
  'Valor pretendido', 'Mensagem', 'Melhor horário', 'Próximo contato', 'Observações', 'Origem', 'Atualizado em'];

var COL_ESTOQUE = ['ID', 'Publicar no site', 'Situação', 'Modelo', 'Ano', 'Km', 'Lugares para dormir',
  'Comprimento (m)', 'Combustível', 'Câmbio', 'Preço', 'Destaque', 'Foto (link)', 'Descrição', 'Origem', 'Atualizado em'];

var COL_HIST = ['Data', 'Lead ID', 'Nome', 'De', 'Para', 'Nota'];

/* ---------------- CONFIGURAÇÃO ---------------- */

function configurar() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('America/Sao_Paulo');

  var leads = prepararAba_(ss, ABA_LEADS, COL_LEADS, '#17414F');
  var est = prepararAba_(ss, ABA_ESTOQUE, COL_ESTOQUE, '#4C8B63');
  prepararAba_(ss, ABA_HIST, COL_HIST, '#C4A35A');

  // Validações (listas suspensas)
  var n = 2000;
  leads.getRange(2, 6, n).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TIPOS, true).build());
  leads.getRange(2, 7, n).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ETAPAS, true).build());
  leads.getRange(2, 15, n).setNumberFormat('dd/mm/yyyy');
  leads.getRange(2, 2, n).setNumberFormat('dd/mm/yyyy hh:mm');
  leads.getRange(2, 18, n).setNumberFormat('dd/mm/yyyy hh:mm');

  est.getRange(2, 2, n).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['SIM', 'NÃO'], true).build());
  est.getRange(2, 3, n).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Disponível', 'Reservado', 'Vendido'], true).build());
  est.getRange(2, 12, n).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['SIM', 'NÃO'], true).build());
  est.getRange(2, 15, n).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Próprio', 'Consignado'], true).build());
  est.getRange(2, 11, n).setNumberFormat('"R$" #,##0');
  est.getRange(2, 6, n).setNumberFormat('#,##0');

  // Cores por etapa na aba Leads
  var regras = [];
  var cores = { 'Novo contato': '#E3EEF1', 'Em conversa': '#FFF4D6', 'Visita / Avaliação': '#E6F2EA',
    'Proposta': '#F3E7C8', 'Fechado': '#CFE8D7', 'Perdido': '#EEEEEE' };
  Object.keys(cores).forEach(function (et) {
    regras.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$G2="' + et + '"')
      .setBackground(cores[et]).setRanges([leads.getRange('A2:R' + n)]).build());
  });
  leads.setConditionalFormatRules(regras);

  // Exemplos no estoque (troque pelos seus motorhomes)
  if (est.getLastRow() < 2) {
    var agora = new Date();
    est.getRange(2, 1, 3, COL_ESTOQUE.length).setValues([
      ['MH-001', 'SIM', 'Disponível', 'EXEMPLO – Motorhome Mercedes Sprinter 415', 2019, 85000, 4, 7.2, 'Diesel', 'Manual', 389000, 'SIM', '', 'Exemplo para você ver como aparece no site. Cozinha completa, banheiro com chuveiro, ar-condicionado e placa solar.', 'Próprio', agora],
      ['MH-002', 'SIM', 'Disponível', 'EXEMPLO – Motorhome Fiat Ducato', 2017, 120000, 3, 6.5, 'Diesel', 'Manual', 259000, 'NÃO', '', 'Exemplo. Ótimo para casal, fácil de dirigir e estacionar.', 'Consignado', agora],
      ['MH-003', 'SIM', 'Reservado', 'EXEMPLO – Motorhome Iveco Daily', 2021, 40000, 6, 8.0, 'Diesel', 'Automático', 540000, 'NÃO', '', 'Exemplo. Ideal para família, com espaço de sobra.', 'Próprio', agora]
    ]);
  }

  criarResumo_(ss);

  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CHAVE_PAINEL')) {
    props.setProperty('CHAVE_PAINEL', 'gabriel-' + Math.random().toString(36).slice(2, 8));
  }
  var aba1 = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
  if (aba1 && ss.getSheets().length > 1) ss.deleteSheet(aba1);

  Logger.log('Chave do painel: ' + props.getProperty('CHAVE_PAINEL'));
  return props.getProperty('CHAVE_PAINEL');
}

function prepararAba_(ss, nome, colunas, cor) {
  var sh = ss.getSheetByName(nome) || ss.insertSheet(nome);
  sh.getRange(1, 1, 1, colunas.length).setValues([colunas])
    .setFontWeight('bold').setFontColor('#FFFFFF').setBackground(cor).setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 42);
  sh.getRange('A:Z').setFontSize(11);
  for (var i = 1; i <= colunas.length; i++) sh.setColumnWidth(i, 140);
  return sh;
}

function criarResumo_(ss) {
  var sh = ss.getSheetByName(ABA_RESUMO) || ss.insertSheet(ABA_RESUMO, 0);
  sh.clear();
  sh.getRange('A1').setValue('Gabriel Motorhomes — Resumo do funil').setFontSize(16).setFontWeight('bold').setFontColor('#17414F');
  sh.getRange('A3:D3').setValues([['Etapa', 'Quer comprar', 'Quer vender', 'Total']])
    .setFontWeight('bold').setBackground('#17414F').setFontColor('#FFFFFF');
  for (var i = 0; i < ETAPAS.length; i++) {
    var r = 4 + i;
    sh.getRange(r, 1).setValue(ETAPAS[i]);
    sh.getRange(r, 2).setFormula('=COUNTIFS(Leads!G:G,A' + r + ',Leads!F:F,"Quer comprar")');
    sh.getRange(r, 3).setFormula('=COUNTIFS(Leads!G:G,A' + r + ',Leads!F:F,"Quer vender")');
    sh.getRange(r, 4).setFormula('=COUNTIF(Leads!G:G,A' + r + ')');
  }
  sh.getRange('A11').setValue('Contatos com retorno para hoje ou atrasado').setFontWeight('bold');
  sh.getRange('D11').setFormula('=COUNTIFS(Leads!O:O,"<="&TODAY(),Leads!G:G,"<>Fechado",Leads!G:G,"<>Perdido")');
  sh.getRange('A12').setValue('Motorhomes disponíveis').setFontWeight('bold');
  sh.getRange('D12').setFormula('=COUNTIF(Estoque!C:C,"Disponível")');
  sh.getRange('A13').setValue('Taxa de fechamento').setFontWeight('bold');
  sh.getRange('D13').setFormula('=IFERROR(D8/(D8+D9),0)').setNumberFormat('0%');
  sh.setColumnWidth(1, 320);
  sh.setColumnWidths(2, 3, 130);
  sh.getRange('A3:D13').setFontSize(12);
}

/* ---------------- API ---------------- */

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.acao === 'estoque') return json_({ ok: true, estoque: estoquePublico_() });
    if (p.acao === 'painel') {
      checarChave_(p.chave);
      return json_({ ok: true, leads: lerAba_(ABA_LEADS), estoque: lerAba_(ABA_ESTOQUE), etapas: ETAPAS });
    }
    return json_({ ok: true, msg: 'Gabriel Motorhomes API' });
  } catch (err) {
    return json_({ ok: false, erro: String(err.message || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents || '{}');
    switch (d.acao) {
      case 'lead': return json_(novoLead_(d, 'Site'));
      case 'novoLead': checarChave_(d.chave); return json_(novoLead_(d, d.origem || 'Painel'));
      case 'atualizarLead': checarChave_(d.chave); return json_(atualizarLead_(d));
      case 'salvarVeiculo': checarChave_(d.chave); return json_(salvarVeiculo_(d));
      default: return json_({ ok: false, erro: 'Ação desconhecida' });
    }
  } catch (err) {
    return json_({ ok: false, erro: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function checarChave_(c) {
  var certa = PropertiesService.getScriptProperties().getProperty('CHAVE_PAINEL');
  if (!c || c !== certa) throw new Error('Senha do painel incorreta');
}

function limpa_(v, max) {
  v = (v === undefined || v === null) ? '' : String(v);
  v = v.replace(/^[=+\-@]/, "'$&"); // evita fórmulas injetadas
  return v.slice(0, max || 500);
}

function lerAba_(nome) {
  var sh = SpreadsheetApp.getActive().getSheetByName(nome);
  var vals = sh.getDataRange().getValues();
  var cab = vals.shift();
  return vals.filter(function (l) { return l[0] !== ''; }).map(function (l) {
    var o = {};
    cab.forEach(function (c, i) {
      var v = l[i];
      o[c] = (v instanceof Date) ? Utilities.formatDate(v, 'America/Sao_Paulo', "yyyy-MM-dd'T'HH:mm") : v;
    });
    return o;
  });
}

function estoquePublico_() {
  return lerAba_(ABA_ESTOQUE).filter(function (v) {
    return String(v['Publicar no site']).toUpperCase() === 'SIM' && v['Situação'] !== 'Vendido';
  }).map(function (v) {
    return { id: v['ID'], situacao: v['Situação'], modelo: v['Modelo'], ano: v['Ano'], km: v['Km'],
      leitos: v['Lugares para dormir'], comprimento: v['Comprimento (m)'], combustivel: v['Combustível'],
      cambio: v['Câmbio'], preco: v['Preço'], destaque: v['Destaque'], foto: v['Foto (link)'], descricao: v['Descrição'] };
  });
}

function novoLead_(d, origem) {
  if (d.site_extra) return { ok: true }; // anti-robô (campo escondido)
  var nome = limpa_(d.nome, 120), tel = limpa_(d.telefone, 40);
  if (!nome || !tel) throw new Error('Informe nome e telefone');
  var sh = SpreadsheetApp.getActive().getSheetByName(ABA_LEADS);
  var id = 'L' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
  var tipo = TIPOS.indexOf(d.tipo) >= 0 ? d.tipo : 'Dúvida';
  var agora = new Date();
  sh.appendRow([id, agora, nome, tel, limpa_(d.cidade, 80), tipo, 'Novo contato',
    limpa_(d.interesse, 200), limpa_(d.orcamento, 60), limpa_(d.veiculo, 150), limpa_(d.km, 40),
    limpa_(d.valor, 60), limpa_(d.mensagem, 1500), limpa_(d.horario, 60), '', '', limpa_(origem, 40), agora]);
  registrar_(id, nome, '', 'Novo contato', 'Entrou pelo ' + origem);
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      'Novo contato no site: ' + nome + ' (' + tipo + ')',
      'Nome: ' + nome + '\nTelefone: ' + tel + '\nCidade: ' + (d.cidade || '') + '\nTipo: ' + tipo +
      '\nInteresse: ' + (d.interesse || '') + '\nVeículo oferecido: ' + (d.veiculo || '') +
      '\nMensagem: ' + (d.mensagem || '') + '\n\nAbra o painel do funil para dar andamento.');
  } catch (x) {}
  return { ok: true, id: id };
}

function achaLinha_(sh, id) {
  var ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function atualizarLead_(d) {
  var sh = SpreadsheetApp.getActive().getSheetByName(ABA_LEADS);
  var linha = achaLinha_(sh, d.id);
  if (linha < 0) throw new Error('Contato não encontrado');
  var cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var atual = sh.getRange(linha, 1, 1, cab.length).getValues()[0];
  var etapaAntes = atual[6];
  var campos = d.campos || {};
  Object.keys(campos).forEach(function (k) {
    var i = cab.indexOf(k);
    if (i < 1 || k === 'Data') return;
    var v = campos[k];
    if (k === 'Etapa' && ETAPAS.indexOf(v) < 0) return;
    if (k === 'Próximo contato' && v) { var p = String(v).split('-'); v = new Date(+p[0], +p[1] - 1, +p[2]); }
    else v = limpa_(v, 1500);
    atual[i] = v;
  });
  atual[cab.indexOf('Atualizado em')] = new Date();
  sh.getRange(linha, 1, 1, cab.length).setValues([atual]);
  if (campos['Etapa'] && campos['Etapa'] !== etapaAntes) registrar_(d.id, atual[2], etapaAntes, campos['Etapa'], limpa_(d.nota, 500));
  else if (d.nota) registrar_(d.id, atual[2], etapaAntes, etapaAntes, limpa_(d.nota, 500));
  return { ok: true };
}

function salvarVeiculo_(d) {
  var sh = SpreadsheetApp.getActive().getSheetByName(ABA_ESTOQUE);
  var v = d.veiculo || {};
  var cab = COL_ESTOQUE;
  var linha = v['ID'] ? achaLinha_(sh, v['ID']) : -1;
  if (!v['ID']) v['ID'] = 'MH-' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyMMddHHmm');
  var vals = linha > 0 ? sh.getRange(linha, 1, 1, cab.length).getValues()[0] : cab.map(function () { return ''; });
  cab.forEach(function (c, i) {
    if (v[c] === undefined) return;
    vals[i] = (['Ano', 'Km', 'Preço', 'Lugares para dormir', 'Comprimento (m)'].indexOf(c) >= 0 && v[c] !== '')
      ? Number(String(v[c]).replace(/[^\d,.-]/g, '').replace(/\.(?=\d{3})/g, '').replace(',', '.')) : limpa_(v[c], 1500);
  });
  vals[cab.indexOf('Atualizado em')] = new Date();
  if (linha > 0) sh.getRange(linha, 1, 1, cab.length).setValues([vals]); else sh.appendRow(vals);
  return { ok: true, id: v['ID'] };
}

function registrar_(id, nome, de, para, nota) {
  SpreadsheetApp.getActive().getSheetByName(ABA_HIST).appendRow([new Date(), id, nome, de, para, nota || '']);
}

/** Mostra a chave do painel (rode se esquecer) */
function verChavePainel() {
  Logger.log(PropertiesService.getScriptProperties().getProperty('CHAVE_PAINEL'));
}
