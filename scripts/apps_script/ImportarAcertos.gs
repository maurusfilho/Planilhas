/**
 * HLM — Importar acertos de contas (PDF) direto na planilha (Google Planilhas).
 *
 * Como instalar (uma vez em cada planilha de obra):
 *   1. Abra a planilha no Google Planilhas › Extensões › Apps Script.
 *   2. Apague o que estiver no editor, cole este arquivo inteiro e clique em Salvar (ícone de disquete).
 *   3. Volte à planilha e recarregue a página: aparece o menu "HLM".
 *   4. HLM › Importar acertos agora  (na 1ª vez o Google pede autorização: Avançado › Acessar).
 *   5. HLM › Ativar importação automática (a cada 15 min).
 *
 * O que faz:
 *   - Lê os PDFs de acerto da pasta do Drive "1 - ENVIAR ACERTOS AQUI (PDF)" (ou da pasta escolhida no menu).
 *   - Usa só os acertos desta obra (OBRA <nome> do PDF = CONFIG!C5).
 *   - Lança cada item em DESPESAS / FOLHA PAG, os aportes em APORTES e as vendas em RECEBIMENTOS,
 *     na própria planilha. Nada é apagado nem sobrescrito; item que já existe não é lançado de novo.
 *   - Marca ⚠ na observação: item repetido no mesmo acerto, repetido do acerto anterior, igual na outra obra.
 *   - Registra tudo na aba IMPORTAÇÃO (resultado, contas conferidas e alertas).
 */

var HLM_CFG = {
  NOME_PASTA_PDFS: '1 - ENVIAR ACERTOS AQUI (PDF)',
  TAXA_PADRAO: 0.15,
  MINUTOS_AUTOMATICO: 15,
  ABA_LOG: 'IMPORTAÇÃO',
  ABA_CONTROLE: '_ARQUIVOS_LIDOS'
};

/* =====================================================================================
 *  MENU E GATILHOS
 * ===================================================================================*/
function onOpen() {
  SpreadsheetApp.getUi().createMenu('HLM')
    .addItem('Importar acertos agora', 'importarAcertos')
    .addSeparator()
    .addItem('Ativar importação automática (a cada 15 min)', 'ativarAutomatico')
    .addItem('Desativar importação automática', 'desativarAutomatico')
    .addSeparator()
    .addItem('Escolher pasta dos PDFs…', 'escolherPasta')
    .addItem('Reler todos os PDFs (sem duplicar)', 'releTudo')
    .addToUi();
}

function importarAcertos() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.toast('Lendo os PDFs da pasta…', 'HLM', 30);
  var r = hlmImportar_(ss, false);
  SpreadsheetApp.getUi().alert('Importação de acertos', r.resumo, SpreadsheetApp.getUi().ButtonSet.OK);
}

function importarAcertosAutomatico() {
  hlmImportar_(SpreadsheetApp.getActiveSpreadsheet(), false);
}

function releTudo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.toast('Relendo todos os PDFs…', 'HLM', 30);
  var r = hlmImportar_(ss, true);
  SpreadsheetApp.getUi().alert('Importação de acertos', r.resumo, SpreadsheetApp.getUi().ButtonSet.OK);
}

function ativarAutomatico() {
  desativarAutomatico_(true);
  ScriptApp.newTrigger('importarAcertosAutomatico').timeBased().everyMinutes(HLM_CFG.MINUTOS_AUTOMATICO).create();
  SpreadsheetApp.getUi().alert('Pronto: a cada ' + HLM_CFG.MINUTOS_AUTOMATICO +
    ' minutos a planilha confere a pasta e lança sozinha os PDFs novos desta obra. O resultado fica na aba ' + HLM_CFG.ABA_LOG + '.');
}

function desativarAutomatico(silencioso) {
  desativarAutomatico_(false);
}

function desativarAutomatico_(silencioso) {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'importarAcertosAutomatico') { ScriptApp.deleteTrigger(t); n++; }
  });
  if (!silencioso) SpreadsheetApp.getUi().alert(n ? 'Importação automática desativada.' : 'A importação automática não estava ativa.');
}

function escolherPasta() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Pasta dos PDFs de acerto',
    'Cole o link (ou o ID) da pasta do Google Drive onde você coloca os PDFs.\n' +
    'Deixe em branco para usar a pasta "' + HLM_CFG.NOME_PASTA_PDFS + '".', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var t = r.getResponseText().trim();
  var props = PropertiesService.getDocumentProperties();
  if (!t) { props.deleteProperty('PASTA_PDFS'); ui.alert('Usando a pasta "' + HLM_CFG.NOME_PASTA_PDFS + '".'); return; }
  var m = t.match(/folders\/([A-Za-z0-9_-]{10,})/) || t.match(/^([A-Za-z0-9_-]{10,})$/);
  if (!m) { ui.alert('Não reconheci o link da pasta.'); return; }
  var pasta = DriveApp.getFolderById(m[1]);
  props.setProperty('PASTA_PDFS', m[1]);
  ui.alert('Pasta escolhida: ' + pasta.getName());
}

/* =====================================================================================
 *  ORQUESTRAÇÃO (Drive + planilha)
 * ===================================================================================*/
function hlmImportar_(ss, reler) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) return { resumo: 'Outra importação já está rodando. Tente de novo em 1 minuto.' };
  try {
    var pasta = pastaPdfs_();
    var cfg = ss.getSheetByName('CONFIG');
    var emp = String(cfg.getRange('C5').getValue()).trim();
    var controle = abaControle_(ss);
    var lidos = {};
    if (!reler) {
      var cv = controle.getDataRange().getValues();
      for (var i = 1; i < cv.length; i++) if (cv[i][0]) lidos[cv[i][0] + '|' + cv[i][2]] = true;
    }
    var acertos = [], log = [], quando = new Date();
    var it = pasta.getFiles();
    var arquivos = [];
    while (it.hasNext()) {
      var f = it.next();
      if (f.getMimeType() !== MimeType.PDF) continue;
      arquivos.push(f);
    }
    arquivos.sort(function (a, b) { return a.getName() < b.getName() ? -1 : 1; });
    arquivos.forEach(function (f) {
      var chave = f.getId() + '|' + f.getLastUpdated().getTime();
      if (lidos[chave]) return;
      var res;
      try {
        var ac = lerAcerto(textoDoPdf_(f), f.getName());
        if (normTxt(ac.emp) !== normTxt(emp)) {
          res = 'outra obra (' + (ac.emp || '?') + ')';
        } else {
          acertos.push(ac);
          res = 'acerto desta obra';
        }
      } catch (e) {
        log.push([quando, f.getName(), '', '', '', 'NÃO LIDO', e.message]);
        if (/Google|Drive API/.test(e.message)) return;   // falha de leitura: tenta de novo na próxima vez
        res = 'não lido: ' + e.message;
      }
      controle.appendRow([f.getId(), f.getName(), f.getLastUpdated().getTime(), quando, res]);
    });

    var plan = PlanilhaSheets_(ss);
    var outras = outrasObras_(ss, emp);
    var rel = importarAcertos_(plan, acertos, outras);
    var nCruz = marcarCruzados_(plan, outras);
    if (rel.ultimaCompetencia) plan.selecionarMes(rel.ultimaCompetencia);
    plan.salvar();

    rel.acertos.forEach(function (r) {
      var conf = r.conferencia.map(function (c) { return (c[0] ? '✓ ' : '✗ ') + c[1]; }).join('\n');
      log.push([quando, r.arquivo, r.caixa, r.periodoTxt,
        r.novos + ' novos · ' + r.ja + ' já estavam · ' + r.folha + ' na folha · ' + r.aportes + ' aportes',
        r.conferencia.every(function (c) { return c[0]; }) ? 'contas do PDF conferem' : 'ATENÇÃO: conta do PDF não fecha', conf]);
      r.removidos.forEach(function (x) { log.push([quando, r.arquivo, r.caixa, r.periodoTxt, 'removido', 'lançamento provisório substituído', x]); });
      r.mudancas.forEach(function (x) { log.push([quando, r.arquivo, r.caixa, r.periodoTxt, '⚠ PDF diferente', 'item já lançado com outro valor/descrição', x]); });
      r.alertas.forEach(function (x) { log.push([quando, r.arquivo, r.caixa, r.periodoTxt, '⚠ alerta', '', x]); });
      r.avisos.forEach(function (x) { log.push([quando, r.arquivo, r.caixa, r.periodoTxt, 'aviso', '', x]); });
    });
    if (nCruz) log.push([quando, '', '', '', '⚠ ' + nCruz + ' itens', 'iguais na outra obra (mesmo mês e valor)', 'veja ⚠ na coluna OBSERVAÇÃO']);
    escreverLog_(ss, log);

    var novos = rel.acertos.reduce(function (s, r) { return s + r.novos; }, 0);
    var alertas = rel.acertos.reduce(function (s, r) { return s + r.alertas.length + r.mudancas.length; }, 0) + nCruz;
    var resumo = acertos.length
      ? (acertos.length + ' acerto(s) desta obra lido(s). ' + novos + ' lançamento(s) novo(s). ' +
         (alertas ? alertas + ' alerta(s) — veja a aba ' + HLM_CFG.ABA_LOG + '.' : 'Nenhum alerta.'))
      : 'Nenhum PDF novo desta obra na pasta "' + pasta.getName() + '".';
    return { resumo: resumo };
  } finally {
    lock.releaseLock();
  }
}

function pastaPdfs_() {
  var id = PropertiesService.getDocumentProperties().getProperty('PASTA_PDFS');
  if (id) return DriveApp.getFolderById(id);
  var it = DriveApp.getFoldersByName(HLM_CFG.NOME_PASTA_PDFS);
  if (it.hasNext()) return it.next();
  throw new Error('Não achei a pasta "' + HLM_CFG.NOME_PASTA_PDFS + '". Use HLM › Escolher pasta dos PDFs.');
}

function abaControle_(ss) {
  var sh = ss.getSheetByName(HLM_CFG.ABA_CONTROLE);
  if (!sh) {
    sh = ss.insertSheet(HLM_CFG.ABA_CONTROLE);
    sh.appendRow(['ID do arquivo', 'Nome', 'Versão', 'Lido em', 'Resultado']);
    sh.hideSheet();
  }
  return sh;
}

function escreverLog_(ss, linhas) {
  var sh = ss.getSheetByName(HLM_CFG.ABA_LOG);
  if (!sh) {
    sh = ss.insertSheet(HLM_CFG.ABA_LOG);
    sh.getRange(1, 1, 1, 7).setValues([['QUANDO', 'ARQUIVO', 'CAIXA', 'PERÍODO', 'RESULTADO', 'SITUAÇÃO', 'DETALHE']])
      .setFontWeight('bold').setBackground('#1F2A44').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, 1, 130); sh.setColumnWidth(2, 280); sh.setColumnWidth(5, 260); sh.setColumnWidth(6, 260); sh.setColumnWidth(7, 520);
  }
  if (!linhas.length) return;
  // mais recente em cima
  sh.insertRowsAfter(1, linhas.length);
  sh.getRange(2, 1, linhas.length, 7).setValues(linhas).setWrap(true).setVerticalAlignment('top');
  sh.getRange(2, 1, linhas.length, 1).setNumberFormat('dd/mm/yyyy hh:mm');
}

/** Converte o PDF em Google Doc com OCR (pt) e devolve o texto. O Doc temporário vai para a lixeira. */
function textoDoPdf_(file) {
  var token = ScriptApp.getOAuthToken();
  var meta = { name: '_hlm_tmp_' + file.getName(), mimeType: 'application/vnd.google-apps.document' };
  var b = 'hlm' + new Date().getTime();
  var ini = Utilities.newBlob('--' + b + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify(meta) + '\r\n--' + b + '\r\nContent-Type: application/pdf\r\n\r\n').getBytes();
  var fim = Utilities.newBlob('\r\n--' + b + '--').getBytes();
  var corpo = ini.concat(file.getBlob().getBytes()).concat(fim);
  var r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=pt', {
    method: 'post', contentType: 'multipart/related; boundary=' + b, payload: corpo,
    headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true
  });
  if (r.getResponseCode() >= 300) return textoDoPdfServicoAvancado_(file, r);
  var id = JSON.parse(r.getContentText()).id;
  try {
    var t = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=text/plain', {
      headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true
    });
    if (t.getResponseCode() >= 300) throw new Error('falha ao extrair o texto do PDF (' + t.getResponseCode() + ')');
    return t.getContentText('UTF-8');
  } finally {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { /* ignora */ }
  }
}

/** Caminho alternativo: serviço avançado "Drive API" (Apps Script › Serviços › Drive API). */
function textoDoPdfServicoAvancado_(file, resp) {
  if (typeof Drive === 'undefined') {
    throw new Error('o Google recusou a leitura do PDF (' + resp.getResponseCode() + '). No Apps Script, clique em ' +
      '"Serviços +", escolha "Drive API" e adicione; depois rode de novo.');
  }
  var doc;
  if (Drive.Files.create) doc = Drive.Files.create({ name: '_hlm_tmp_' + file.getName(), mimeType: 'application/vnd.google-apps.document' }, file.getBlob(), { ocrLanguage: 'pt' });
  else doc = Drive.Files.insert({ title: '_hlm_tmp_' + file.getName(), mimeType: 'application/vnd.google-apps.document' }, file.getBlob(), { ocr: true, ocrLanguage: 'pt' });
  try {
    return DocumentApp.openById(doc.id).getBody().getText();
  } finally {
    try { DriveApp.getFileById(doc.id).setTrashed(true); } catch (e) { /* ignora */ }
  }
}

/** Outras planilhas de obra (Google Planilhas) na mesma pasta desta — só leitura, para o alerta de itens iguais. */
function outrasObras_(ss, emp) {
  var out = [];
  try {
    var pais = DriveApp.getFileById(ss.getId()).getParents();
    while (pais.hasNext()) {
      var fs = pais.next().getFilesByType(MimeType.GOOGLE_SHEETS);
      while (fs.hasNext()) {
        var f = fs.next();
        if (f.getId() === ss.getId()) continue;
        try {
          var o = SpreadsheetApp.openById(f.getId());
          var c = o.getSheetByName('CONFIG');
          if (!c || !o.getSheetByName('DESPESAS')) continue;
          var e = String(c.getRange('C5').getValue()).trim();
          if (!e || normTxt(e) === normTxt(emp)) continue;
          out.push(PlanilhaSheets_(o, true));
        } catch (err) { /* sem acesso: ignora */ }
      }
    }
  } catch (err) { /* ignora */ }
  return out;
}

/** Adaptador: lê as abas de dados para memória e grava de volta só o que mudou. */
function PlanilhaSheets_(ss, soLeitura) {
  var ABAS = {
    'DESPESAS': { cols: 'A C D E F G H I J K L P', ate: 'P' },
    'FOLHA PAG': { cols: 'A C D F G H I K L N', ate: 'N' },
    'APORTES': { cols: 'A C D E F', ate: 'F' },
    'RECEBIMENTOS': { cols: 'A C E F G H I', ate: 'I' }
  };
  var dados = {}, alter = {};
  Object.keys(ABAS).forEach(function (aba) {
    var sh = ss.getSheetByName(aba);
    var rows = [];
    if (sh) {
      var last = Math.max(sh.getLastRow(), 6);
      var ncol = colNum_(ABAS[aba].ate);
      var vals = sh.getRange(6, 1, last - 5, ncol).getValues();
      var cols = ABAS[aba].cols.split(' ');
      for (var i = 0; i < vals.length; i++) {
        var o = { _linha: i + 6 }, tem = false;
        cols.forEach(function (c) {
          var v = vals[i][colNum_(c) - 1];
          if (v !== '' && v !== null) { o[c] = v; tem = true; }
        });
        if (tem) rows.push(o);
      }
    }
    dados[aba] = rows;
    alter[aba] = {};
  });
  var cfgSh = ss.getSheetByName('CONFIG');
  var cfgVals = cfgSh.getRange('A1:O45').getValues();
  var config = {
    emp: String(cfgVals[4][2]).trim(),
    taxa: Number(cfgSh.getRange('C19').getValue()) || HLM_CFG.TAXA_PADRAO,
    socios: [], equipe: []
  };
  for (var r = 29; r <= 34; r++) { var s = cfgSh.getRange('B' + r).getValue(); if (s) config.socios.push(String(s)); }
  for (r = 6; r <= 45; r++) config.equipe.push({ linha: r, nome: cfgVals[r - 1][12], funcao: cfgVals[r - 1][13] });
  var novasEquipe = [];
  var mesSel = null;

  return {
    emp: config.emp,
    taxa: config.taxa,
    socios: config.socios,
    linhas: function (aba) { return dados[aba]; },
    proximaLinha: function (aba) {
      var m = 5;
      dados[aba].forEach(function (x) { if (x._linha > m) m = x._linha; });
      return m + 1;
    },
    gravar: function (aba, linha, valores) {
      if (soLeitura) throw new Error('somente leitura');
      var row = null;
      dados[aba].forEach(function (x) { if (x._linha === linha) row = x; });
      if (!row) { row = { _linha: linha }; dados[aba].push(row); }
      Object.keys(valores).forEach(function (c) {
        var v = valores[c];
        if (v === null || v === undefined || v === '') delete row[c]; else row[c] = v;
        alter[aba][linha + '|' + c] = (v === null || v === undefined) ? '' : v;
      });
    },
    equipe: function () { return config.equipe.filter(function (e) { return e.nome; }).map(function (e) { return e.nome; }); },
    addEquipe: function (nome, funcao) {
      for (var i = 0; i < config.equipe.length; i++) {
        if (!config.equipe[i].nome) { config.equipe[i].nome = nome; config.equipe[i].funcao = funcao; novasEquipe.push(config.equipe[i]); return; }
      }
    },
    selecionarMes: function (d) { mesSel = d; },
    salvar: function () {
      if (soLeitura) return;
      Object.keys(alter).forEach(function (aba) {
        var sh = ss.getSheetByName(aba);
        if (!sh) return;
        // agrupa por coluna, em blocos de linhas consecutivas
        var porCol = {};
        Object.keys(alter[aba]).forEach(function (k) {
          var p = k.split('|');
          (porCol[p[1]] = porCol[p[1]] || []).push([Number(p[0]), alter[aba][k]]);
        });
        Object.keys(porCol).forEach(function (c) {
          var lst = porCol[c].sort(function (a, b) { return a[0] - b[0]; });
          var i = 0;
          while (i < lst.length) {
            var j = i;
            while (j + 1 < lst.length && lst[j + 1][0] === lst[j][0] + 1) j++;
            var bloco = lst.slice(i, j + 1).map(function (x) { return [x[1]]; });
            sh.getRange(lst[i][0], colNum_(c), bloco.length, 1).setValues(bloco);
            i = j + 1;
          }
        });
      });
      novasEquipe.forEach(function (e) { cfgSh.getRange('M' + e.linha + ':N' + e.linha).setValues([[e.nome, e.funcao]]); });
      if (mesSel) {
        var am = ss.getSheetByName('ACERTO MENSAL');
        var lista = ss.getRangeByName('Meses');
        if (am && lista) {
          // usa a data exata da lista de meses (mesmo fuso da planilha), para SelMes bater com as fórmulas
          var alvo = null, tz = ss.getSpreadsheetTimeZone();
          var quer = mesSel.getFullYear() + '-' + pad2(mesSel.getMonth() + 1);
          lista.getValues().forEach(function (l) {
            l.forEach(function (v) {
              if (v instanceof Date && Utilities.formatDate(v, tz, 'yyyy-MM') === quer) alvo = v;
            });
          });
          var atual = am.getRange('C5').getValue();
          if (alvo && (!(atual instanceof Date) || atual.getTime() < alvo.getTime())) am.getRange('C5').setValue(alvo);
        }
      }
      SpreadsheetApp.flush();
    }
  };
}

function colNum_(c) {
  var n = 0;
  for (var i = 0; i < c.length; i++) n = n * 26 + (c.charCodeAt(i) - 64);
  return n;
}

/* =====================================================================================
 *  LEITURA DO ACERTO (texto do PDF → dados)
 * ===================================================================================*/
var MESES_ = { JANEIRO: 1, FEVEREIRO: 2, MARCO: 3, ABRIL: 4, MAIO: 5, JUNHO: 6, JULHO: 7, AGOSTO: 8, SETEMBRO: 9,
  OUTUBRO: 10, NOVEMBRO: 11, DEZEMBRO: 12, JAN: 1, FEV: 2, MAR: 3, ABR: 4, MAI: 5, JUN: 6, JUL: 7, AGO: 8, SET: 9,
  OUT: 10, NOV: 11, DEZ: 12 };
var VAL_ = '\\d{1,3}(?:\\.\\d{3})*,\\d{2}';
var RVAL_ = '(?<![\\d/.,])' + VAL_ + '(?![\\d/])';

function semAcento(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}

function normTxt(s) {
  return semAcento(s).toUpperCase().replace(/\s+/g, ' ').trim();
}

function valorBR(s) {
  s = String(s).replace(/\s/g, '');
  var neg = s.charAt(0) === '-';
  var v = parseFloat(s.replace(/^-/, '').replace(/\./g, '').replace(',', '.'));
  return neg ? -v : v;
}

function r2(x) { return Math.round(x * 100) / 100; }
function pad2(n) { return (n < 10 ? '0' : '') + n; }

/**
 * Lê o texto de um acerto. Funciona com o texto do OCR do Google (tudo numa linha só) e com texto linha a linha.
 * Devolve {arquivo, emp, caixa, periodo:[[a1,m1],[a2,m2]], competencia:[a,m], saldoIni, itens, aportes, vendas, totais, avisos, conferencia}
 */
function lerAcerto(texto, arquivo) {
  var bruto = String(texto).replace(/\uFEFF/g, '').replace(/\r/g, '');
  // ¶ marca as quebras de linha; o resto vira um espaço só
  // O = texto original (acentos e minúsculas preservados nas descrições); T = versão normalizada
  var O = bruto.replace(/[ \t\u00A0]*\n[ \t\u00A0]*/g, ' ¶ ').replace(/[ \t\u00A0]+/g, ' ').replace(/( ?¶ ?)+/g, ' ¶ ').trim();
  var T = normTxt(O);
  if (T.indexOf('ACERTO DE CONTAS') < 0) throw new Error('não é um acerto de contas (falta o título "ACERTO DE CONTAS")');

  var mCab = O.match(/N[º°oO]?\.?\s*(?:¶\s*)?D[EI]SCRIMINA\S*(?:\s*(?:¶\s*)?VALOR)?/i);
  if (!mCab) throw new Error('não achei a tabela de itens (Nº / DESCRIMINAÇÃO / VALOR)');
  var cab = normTxt(O.slice(0, mCab.index));
  var resto = O.slice(mCab.index + mCab[0].length);

  var caixa = null;
  if (/SEM NOTA|ESPECIAL/.test(cab)) caixa = 'ESPECIAL';
  if (/COM NOTA|OFICIAL/.test(cab)) caixa = 'OFICIAL';
  if (!caixa) throw new Error('não sei se é COM NOTA ou SEM NOTA');
  var me = cab.match(/\bOBRA\s+([A-Z0-9][A-Z0-9 \-]*?)\s*(?:¶|$)/);
  var emp = me ? me[1].replace(/\s+/g, ' ').trim() : null;

  var nomes = Object.keys(MESES_).sort(function (a, b) { return b.length - a.length; }).join('|');
  var mp = cab.match(new RegExp('\\b(' + nomes + ')\\s*(?:/|E|A|-)\\s*(' + nomes + ')\\s+(20\\d\\d)\\b'));
  var periodo;
  if (mp) {
    var m1 = MESES_[mp[1]], m2 = MESES_[mp[2]], ano = Number(mp[3]);
    periodo = [[m1 > m2 ? ano - 1 : ano, m1], [ano, m2]];
  } else {
    mp = cab.match(new RegExp('\\b(' + nomes + ')\\s+(20\\d\\d)\\b'));
    if (!mp) throw new Error('não achei o período (ex.: SETEMBRO / OUTUBRO 2026)');
    periodo = [[Number(mp[2]), MESES_[mp[1]]], [Number(mp[2]), MESES_[mp[1]]]];
  }
  var mc = T.match(/COMPUTADO EM\s*(?:¶\s*)?(\d{1,2})\s*\/\s*(20\d\d)/);
  var competencia = mc ? [Number(mc[2]), Number(mc[1])] : periodo[1];

  // saldo anterior
  var saldoIni = 0;
  var ms = cab.match(/(RESTANTE APORTADO|SALDO TRANSPORTADO|SALDO ANTERIOR)([\s\S]*)$/);
  if (ms) {
    var mv = ms[2].match(new RegExp('(-\\s*)?(' + RVAL_ + ')'));
    if (mv) {
      var v0 = valorBR(mv[2]);
      saldoIni = (/NEGATIVO/.test(ms[2]) || mv[1]) ? -Math.abs(v0) : v0;
    }
  }

  // itens: da tabela até "TOTAL GASTO"
  var mt = resto.match(/TOTAL\s*(?:¶\s*)?GASTO/i);
  var secItens = mt ? resto.slice(0, mt.index) : resto;
  var secTot = mt ? normTxt(resto.slice(mt.index)) : '';
  var avisos = [];
  var itens = lerItens_(secItens, avisos);

  var tot = lerTotais_(secTot, avisos);
  var ac = { arquivo: arquivo, emp: emp, caixa: caixa, periodo: periodo, competencia: competencia, saldoIni: saldoIni,
    itens: itens, aportes: tot.aportes, vendas: tot.vendas, totais: tot.totais, avisos: avisos };
  ac.conferencia = conferirAcerto(ac, HLM_CFG.TAXA_PADRAO);
  return ac;
}

function lerItens_(sec, avisos) {
  var s = ' ' + sec.replace(/^\s*¶?\s*/, '') + ' ';
  var itens = [];
  var k = 1;
  var m0 = s.match(/^\s*1(?=[\s¶])/);
  if (!m0) return itens;
  var pos = m0[0].length;
  while (true) {
    var prox = k + 1;
    // o próximo item começa depois de um valor ou de uma quebra de linha
    var re = new RegExp('(?:(' + RVAL_ + ')\\s*(?:¶\\s*)*|¶\\s*)' + prox + '(?=[\\s¶])', 'g');
    re.lastIndex = pos;
    var m = re.exec(s);
    var fim = m ? m.index + (m[1] ? m[1].length : 0) : s.length;
    var corpo = s.slice(pos, fim).replace(/¶/g, ' ').replace(/\s+/g, ' ').trim();
    if (corpo) {
      var mv = corpo.match(new RegExp('(?:^|\\s)(-?\\s?' + RVAL_ + ')$'));
      if (mv) {
        var desc = corpo.slice(0, corpo.length - mv[1].length).trim();
        itens.push({ n: k, desc: desc, valor: valorBR(mv[1]) });
      } else {
        itens.push({ n: k, desc: corpo, valor: null });
      }
    }
    if (!m) break;
    pos = m.index + m[0].length;
    k = prox;
    if (k > 400) { avisos.push('lista de itens longa demais — conferir'); break; }
  }
  return itens;
}

function lerTotais_(sec, avisos) {
  var totais = {}, aportes = [], vendas = [], soltas = [];
  var mo = sec.match(/\bOBS\b\.?([^¶]*)/);
  if (mo) totais.obs = ('OBS' + mo[1]).trim();
  var limpo = sec.replace(/\bOBS\b\.?[^¶]*/g, ' ').replace(/COMPUTADO EM\s*(?:¶\s*)?\d{1,2}\s*\/\s*20\d\d/g, ' ');
  // cada pedaço termina num valor
  var re = new RegExp('([\\s\\S]*?)(-\\s?)?(' + RVAL_ + ')', 'g');
  var m, pend = null;
  while ((m = re.exec(limpo)) !== null) {
    var rot = m[1].replace(/¶/g, ' ').replace(/\s+/g, ' ').trim();
    rot = rot.replace(/^(\d{1,3}\s+)+/, '');
    if (!/APT\S*\s*\d{1,4}$/.test(rot)) rot = rot.replace(/(\s+\d{1,3})+$/, '');   // nº de linha solto (não o nº do apto)
    rot = rot.trim();
    var neg = !!m[2];
    var v = valorBR(m[3]);
    var chave = null;
    if (/TOTAL\s+GASTO/.test(rot)) chave = 'gasto';
    else if (/TOTAL COM ADM/.test(rot)) chave = 'com_adm';
    else if (/^DIVIDIDO|\bDIVIDIDO\b/.test(rot)) chave = 'por_socio';
    else if (/SALDO RESTANTE/.test(rot)) chave = 'saldo';
    else if (/TOTAL APORTADO/.test(rot)) chave = 'aportado';
    else if (/RESTANTE ENTRE/.test(rot)) chave = 'saldo_final';
    if (chave) {
      if (chave === 'saldo' || chave === 'saldo_final') v = (neg || /NEGATIVO/.test(rot)) ? -Math.abs(v) : v;
      if (!(chave in totais)) totais[chave] = v;
      continue;
    }
    if (!rot) continue;
    var datas = rot.match(/\d{2}\/\d{2}\/\d{2,4}/g) || [];
    var ap = rot.match(/^(.*?)\s*APORTOU\b(.*)$/);
    if (ap) {
      aportes.push({ socio: ap[1].replace(/^[^A-Z]+/, '').trim(), datas: datas, valor: v });
      continue;
    }
    var mvd = rot.match(/\bVENDA\b.*?APT\S*\s*(\d+)/);
    if (mvd) {
      vendas.push({ tipo: 'venda', unidade: mvd[1], datas: datas, valor: v, desc: rot, sinal: /SINAL|ENTRADA/.test(rot) });
      continue;
    }
    if (/COMISS/.test(rot)) {
      var mu = rot.match(/APT\S*\s*(\d+)/);
      vendas.push({ tipo: 'comissao', unidade: mu ? mu[1] : null, datas: datas, valor: v, desc: rot });
      continue;
    }
    soltas.push({ socio: rot.replace(/\s+(COM|SEM)\s+ADMINISTRACAO.*$/, '').replace(/\s*\d{2}\/\d{2}\/\d{2,4}.*$/, '').trim(),
      datas: datas, valor: v, linha: rot + ' ' + m[3] });
  }
  if (!aportes.length && soltas.length && totais.aportado != null &&
      Math.abs(soltas.reduce(function (s, x) { return s + x.valor; }, 0) - totais.aportado) <= 0.05) {
    aportes = soltas.map(function (x) { return { socio: x.socio, datas: x.datas, valor: x.valor }; });
    soltas = [];
  }
  soltas.forEach(function (x) { avisos.push('valor não reconhecido depois dos totais: ' + x.linha); });
  return { totais: totais, aportes: aportes, vendas: vendas };
}

function liqVendas_(ac) {
  return (ac.vendas || []).reduce(function (s, v) { return s + (v.tipo === 'venda' ? v.valor : -v.valor); }, 0);
}

function conferirAcerto(ac, taxa) {
  var out = [], t = ac.totais;
  var soma = r2(ac.itens.reduce(function (s, i) { return s + (i.valor || 0); }, 0));
  var f = function (x) { return x.toFixed(2); };
  if (t.gasto != null) out.push([Math.abs(soma - t.gasto) <= 0.05, 'soma dos itens ' + f(soma) + ' × TOTAL gasto ' + f(t.gasto)]);
  else out.push([false, 'não achei o TOTAL gasto (soma dos itens = ' + f(soma) + ')']);
  if (t.gasto != null && t.com_adm != null)
    out.push([Math.abs(t.gasto * (1 + taxa) - t.com_adm) <= 0.05, 'TOTAL × ' + (1 + taxa).toFixed(2) + ' = ' + f(t.gasto * (1 + taxa)) + ' × TOTAL COM ADM ' + f(t.com_adm)]);
  if (t.com_adm != null && t.saldo != null) {
    var c = ac.saldoIni - t.com_adm;
    out.push([Math.abs(c - t.saldo) <= 0.05, 'saldo anterior ' + f(ac.saldoIni) + ' − com adm = ' + f(c) + ' × SALDO RESTANTE ' + f(t.saldo)]);
  }
  if (ac.aportes.length) {
    var sa = r2(ac.aportes.reduce(function (s, a) { return s + (a.valor || 0); }, 0));
    if (t.aportado != null) out.push([Math.abs(sa - t.aportado) <= 0.05, 'soma dos aportes ' + f(sa) + ' × TOTAL APORTADO ' + f(t.aportado)]);
    if (t.saldo_final != null && t.saldo != null) {
      var c2 = t.saldo + sa + liqVendas_(ac);
      out.push([Math.abs(c2 - t.saldo_final) <= 0.05, 'saldo + aportes = ' + f(c2) + ' × RESTANTE ' + f(t.saldo_final)]);
    }
  }
  if ((ac.vendas || []).length && !ac.aportes.length && t.saldo_final != null && t.saldo != null) {
    var c3 = t.saldo + liqVendas_(ac);
    out.push([Math.abs(c3 - t.saldo_final) <= 0.05, 'saldo + vendas − comissões = ' + f(c3) + ' × RESTANTE ' + f(t.saldo_final)]);
  }
  return out;
}

/* =====================================================================================
 *  IMPORTAÇÃO (dados → linhas da planilha)
 * ===================================================================================*/
var STOP_ = {};
'DE DA DO DAS DOS E P/ PARA COM SEM A O AS OS NO NA EM ETC C/N C/ POR'.split(' ').forEach(function (w) { STOP_[w] = 1; });

function tokens_(s) {
  s = normTxt(s).replace(/\d{1,2}\/\d{1,2}(\/\d{2,4})?/g, ' ').replace(/[^A-Z0-9 ]/g, ' ');
  var out = {};
  s.split(/\s+/).forEach(function (w) { if (w && !STOP_[w] && !/^\d+$/.test(w) && w.length > 1) out[w] = 1; });
  return out;
}

function semDatas_(s) {
  s = normTxt(s).replace(/\(?\s*\d{1,2}\s*A\s*\d{1,2}\/\d{1,2}(\/\d{2,4})?\s*\)?/g, ' ')
    .replace(/\d{1,2}\/\d{1,2}(\/\d{2,4})?/g, ' ').replace(/[^A-Z0-9 ]/g, ' ');
  return s.replace(/\s+/g, ' ').trim();
}

function temData_(s) { return /\d{1,2}\/\d{1,2}\/\d{2,4}/.test(String(s)); }
function temRefTempo_(s) { return /\d{1,2}\/\d{2,4}/.test(String(s)); }

function chaveCmp_(desc) {
  var n = normTxt(desc).replace(/[^A-Z0-9/ ]/g, ' ').replace(/\s+/g, ' ').trim();
  return temRefTempo_(desc) ? n : semDatas_(desc);
}

/** De uma observação: [caixa, m1, m2, ano, item|null] — ou null. */
function chaveOrigem_(texto) {
  var t = normTxt(texto);
  var m = t.match(/(COM|SEM)_NOTA.*?(\d{2})_E_(\d{2})_(?:DE_)?(20\d\d)/);
  if (!m) return null;
  var it = t.match(/ITEM (\d+)/);
  return [m[1] === 'COM' ? 'OFICIAL' : 'ESPECIAL', Number(m[2]), Number(m[3]), Number(m[4]), it ? Number(it[1]) : null];
}

function chaveAcerto_(ac) { return [ac.caixa, ac.periodo[0][1], ac.periodo[1][1], ac.periodo[1][0]].join('|'); }

function origemPadrao_(ac) {
  return String(ac.emp || 'OBRA').replace(/[^A-Za-z0-9]+/g, '_') + '_' + (ac.caixa === 'OFICIAL' ? 'COM' : 'SEM') +
    '_NOTA_' + pad2(ac.periodo[0][1]) + '_e_' + pad2(ac.periodo[1][1]) + '_' + ac.periodo[1][0];
}

function dia_(a, m, d) { return new Date(a, m - 1, d, 12, 0, 0); }   // meio-dia: evita virar o dia por fuso horário
function ultimoDia_(a, m) { return new Date(a, m, 0).getDate(); }

function dataItem_(desc, ac) {
  var ini = dia_(ac.periodo[0][0], ac.periodo[0][1], 1).getTime() - 13 * 3600e3;
  var fim = dia_(ac.periodo[1][0], ac.periodo[1][1], ultimoDia_(ac.periodo[1][0], ac.periodo[1][1])).getTime();
  var re = /(\d{1,2})\/(\d{1,2})\/(\d{2,4})/g, m;
  while ((m = re.exec(desc)) !== null) {
    var a = Number(m[3]); if (a < 100) a += 2000;
    var mm = Number(m[2]), dd = Number(m[1]);
    if (mm < 1 || mm > 12 || dd < 1 || dd > ultimoDia_(a, mm)) continue;
    var x = dia_(a, mm, dd);
    if (x.getTime() >= ini && x.getTime() <= fim) return x;
  }
  return dia_(ac.competencia[0], ac.competencia[1], 15);
}

function quinzena_(desc, ac) {
  var m = normTxt(desc).match(/(\d{1,2})\s*A\s*(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?/);
  if (m) {
    var d1 = Number(m[1]), d2 = Number(m[2]), mes = Number(m[3]);
    var ano = m[4] ? Number(m[4]) : ac.competencia[0]; if (ano < 100) ano += 2000;
    if (mes >= 1 && mes <= 12) {
      d2 = Math.min(d2, ultimoDia_(ano, mes));
      return [dia_(ano, mes, d2), (d1 <= 1 || d2 <= 15) ? '1ª Quinzena (01-15)' : '2ª Quinzena (16-fim)'];
    }
  }
  return [dataItem_(desc, ac), 'Mensal'];
}

var RE_FOLHA_NOME_ = /(?:M[AÃÂ]O DE OBRA|QUINZENA)\s+(?:DO |DA )?(SERVENTE|PEDREIRO|CARPINTEIRO|ARMADOR|ELETRICISTA|ENCANADOR|PINTOR|MESTRE)\s+([A-Z][A-Z ]+?)(?:\s*\(|\s+13|\s+ENCOSTADO|\s*$)/;

var REGRAS_ = [
  [/INSS|FGTS/, 'Encargos Trabalhistas (INSS, FGTS)', '15 Administração da Obra'],
  [/ENTULHO|CACAMBA/, 'Retiradas e Entulho (caçambas)', '02 Serviços Preliminares e Canteiro'],
  [/CAFE|ALMOCO|CESTA.? BASICA|LANCHE|AGUA MINERAL/, 'Diárias e Alimentação', '15 Administração da Obra'],
  [/ENERGISA|CAGEPA|INTERNET|TELEFONE/, 'Concessionárias (água, luz, internet)', '15 Administração da Obra'],
  [/ESCRITORIO|CONTADOR|TARIFA|ENDERECO DIGITAL|CESTA DE RELACIONAMENTO|INTEGRALIZACAO|CAPITAL/, 'Escritório e Administrativo', '15 Administração da Obra'],
  [/PROJETO|RESPONSABILIDADE TECNICA|\bART\b|\bRRT\b|PLOTAGEM|NBR|COPIAS? DAS PLANTAS/, 'Projetos e Consultorias', '01 Projetos e Legalização'],
  [/CERTIDAO|CARTORIO|FIRMA|PREFEITURA|\bISS\b|IPTU|ALVARA|TAXA/, 'Taxas, Licenças, IPTU e Cartório', '01 Projetos e Legalização'],
  [/ALUGUEL|LOCACAO|BETONEIRA|VIBRADOR|MAKITA|MARTELET|ANDAIME|GUINCHO|SERRA CIRCULAR/, 'Equipamentos, Ferramentas e Locações', '02 Serviços Preliminares e Canteiro'],
  [/FRETE|TRANSPORTE DA|CARRETO/, 'Fretes e Transporte', '02 Serviços Preliminares e Canteiro'],
  [/BOTA|LUVA.? DE|OCULOS|EPI|FARDA|FARDAMENTO|EXAME|VALE TRANSPORTE|TRANSPORTE DO SERVENTE|UNIFORME/, 'EPI, Uniformes e Saúde Ocupacional', '15 Administração da Obra'],
  [/COMISSAO|CORRETAGEM|CORRETOR/, 'Comissões e Corretagem', '16 Comercial e Vendas'],
  [/ADIANTAMENTO|EMPREITA|ASSENTAMENTO|APLICACAO|PINTOR|PARCELA DO|MAO DE OBRA/, 'Empreitas e Serviços Terceirizados', null],
  [/CABO|DISJUNTOR|TOMADA|ELETRODUTO|ELETRIC|QUADRO|CAIXA DE MEDICAO|CX 4X2|INTERRUPTOR/, 'Material Hidráulico e Elétrico', '08 Instalações Elétricas'],
  [/TUBO|JOELHO|LUVA|REGISTRO|TORNEIRA|SIFAO|ENGATE|VALVULA|HIDRO|AGUA FRIA|ESGOTO|CISTERNA|CAIXA D.AGUA|CONEXO/, 'Material Hidráulico e Elétrico', '07 Instalações Hidrossanitárias'],
  [/CIMENTO|AREIA|BRITA|PEDRA|TIJOLO|BLOCO|ARGAMASSA|CAL\b/, 'Materiais e Insumos', '05 Alvenaria e Vedações'],
  [/FERRO|VERGALHAO|VARAO|ARAME|TRELICA|LAJE|GRAUTE?H?|TABUA|MADEIRITE|ESTRIBO|CONCRETO/, 'Materiais e Insumos', '04 Estrutura'],
  [/MANTA|IMPERMEABILIZ|VEDALIT|VIAPLUS/, 'Materiais e Insumos', '06 Cobertura e Impermeabilização'],
  [/COLA AC|REJUNTE|CERAMICA|PORCELANATO|PISO|GRANITO|SOLEIRA|GESSO|MASSA CORRIDA|INTERTRAVADO/, 'Materiais e Insumos', '09 Revestimentos e Pisos'],
  [/PORTA|PORTAO|JANELA|FECHADURA|ALIZAR|ESQUADRIA|VIDRO|CORRIMAO|CANTONEIRA/, 'Materiais e Insumos', '10 Esquadrias e Vidros'],
  [/TINTA|SELADOR|PINTURA|LIXA/, 'Materiais e Insumos', '11 Pintura'],
  [/VASO|BACIA|LOUCA|METAL|ACABAMENTO/, 'Materiais e Insumos', '12 Louças, Metais e Acabamentos']
];

var PRIORIDADE_ = [
  [/APLICACAO DE MANTA|MAO DE OBRA .*IMPERMEAB/, 'Empreitas e Serviços Terceirizados', '06 Cobertura e Impermeabilização'],
  [/MANTA ASFALT|PAGO MANTA|IMPERMEABILIZ|VEDALIT|VIAPLUS/, 'Materiais e Insumos', '06 Cobertura e Impermeabilização'],
  [/PARCELA DO PINTOR|\bPINTOR\b/, 'Empreitas e Serviços Terceirizados', '11 Pintura'],
  [/COPIAS? DE CHAVES?|SACOS? DE LIXO|VASSOURA|RODO|PANO DE CHAO/, 'Outros Gastos', '14 Limpeza e Entrega'],
  [/^INSS|^FGTS|\bINSS\b|\bFGTS\b/, 'Encargos Trabalhistas (INSS, FGTS)', '15 Administração da Obra']
];

var RECORRENTES_ = /CAFE|ALUGUEL|ESCRITORIO|INTERNET|ENERGISA|CAGEPA|CONTADOR|INSS|FGTS|TARIFA|CESTA DE RELAC|INTEGRALIZACAO|ENDERECO DIGITAL|MARTELET|SERRA CIRCULAR|MAKITA|RESPONSABILIDADE|ENTULHO|FOLHA|MAO DE OBRA/;

function Classificador_(plans) {
  var base = [];
  plans.forEach(function (p) {
    p.linhas('DESPESAS').forEach(function (r) {
      if (r.G && r.D && String(r.P || '').indexOf('PDF FALTANTE') < 0) base.push([tokens_(r.G), r.D, r.E]);
    });
  });
  return function (desc) {
    var n = normTxt(desc), i;
    for (i = 0; i < PRIORIDADE_.length; i++) if (PRIORIDADE_[i][0].test(n)) return [PRIORIDADE_[i][1], PRIORIDADE_[i][2]];
    var tk = tokens_(desc), ktk = Object.keys(tk);
    var melhor = null, sc = 0;
    base.forEach(function (b) {
      var k2 = Object.keys(b[0]);
      if (!ktk.length || !k2.length) return;
      var inter = 0;
      ktk.forEach(function (w) { if (b[0][w]) inter++; });
      var j = inter / (ktk.length + k2.length - inter);
      if (j > sc) { melhor = [b[1], b[2]]; sc = j; }
    });
    if (melhor && sc >= 0.5) return melhor;
    for (i = 0; i < REGRAS_.length; i++) {
      if (REGRAS_[i][0].test(n)) return [REGRAS_[i][1], REGRAS_[i][2] || (melhor ? melhor[1] : '02 Serviços Preliminares e Canteiro')];
    }
    if (melhor && sc >= 0.25) return melhor;
    return ['Outros Gastos', '02 Serviços Preliminares e Canteiro'];
  };
}

function mapearSocio_(nome, socios) {
  var n = normTxt(nome), i;
  for (i = 0; i < socios.length; i++) if (normTxt(socios[i]) === n) return socios[i];
  var cands = socios.filter(function (s) { return normTxt(s).split(' ')[0] === n.split(' ')[0]; });
  if (cands.length === 1) return cands[0];
  var pai = cands.filter(function (s) { return normTxt(s).indexOf('PAI') >= 0; });
  if (pai.length && n.split(' ').length === 1) return pai[0];
  return nome;
}

function itensExistentes_(plan) {
  var ex = {}, faltante = [];
  [['DESPESAS', 'P'], ['FOLHA PAG', 'N']].forEach(function (x) {
    plan.linhas(x[0]).forEach(function (r) {
      var obs = String(r[x[1]] || '');
      if (obs.indexOf('PDF FALTANTE') >= 0) { faltante.push([x[0], r]); return; }
      var k = chaveOrigem_(obs);
      if (k && k[4] !== null) {
        var kk = k.slice(0, 4).join('|');
        (ex[kk] = ex[kk] || { itens: {}, aportes: [] }).itens[k[4]] = [x[0], r];
      }
    });
  });
  plan.linhas('APORTES').forEach(function (r) {
    var k = chaveOrigem_(String(r.E || ''));
    if (k) { var kk = k.slice(0, 4).join('|'); (ex[kk] = ex[kk] || { itens: {}, aportes: [] }).aportes.push(r); }
  });
  return { ex: ex, faltante: faltante };
}

function faltanteDoPeriodo_(faltante, ac) {
  var m1 = ac.periodo[0][1], m2 = ac.periodo[1][1], a1 = ac.periodo[0][0];
  var rot = ac.caixa === 'OFICIAL' ? 'COM NOTA' : 'SEM NOTA';
  return faltante.filter(function (x) {
    var g = normTxt(x[1].G || '');
    return g.indexOf(rot) >= 0 && (g.indexOf(pad2(m1) + ' E ' + pad2(m2)) >= 0 || g.indexOf(pad2(m1) + '/' + String(a1).slice(2)) >= 0 ||
      (g.indexOf(pad2(m1)) >= 0 && g.indexOf(pad2(m2)) >= 0));
  });
}

function etapaColab_(plan, colab, soEquipe) {
  var ult = null;
  plan.linhas('FOLHA PAG').forEach(function (r) {
    if (soEquipe && r.D === 'Diaristas e avulsos') return;
    if ((colab === null || r.D === colab) && r.F) ult = r.F;
  });
  return ult;
}

function descFolha_(r) { return String(r.N || '').split('||')[0].trim(); }

function importarAcertos_(plan, acertos, outras) {
  var classif = Classificador_([plan].concat(outras || []));
  var socios = plan.socios;
  var rel = { acertos: [], ultimaCompetencia: null };
  acertos.slice().sort(function (a, b) {
    var ka = a.periodo[1][0] * 100 + a.periodo[1][1], kb = b.periodo[1][0] * 100 + b.periodo[1][1];
    return ka - kb || (a.caixa < b.caixa ? -1 : a.caixa > b.caixa ? 1 : 0);
  }).forEach(function (ac) {
    var comp = dia_(ac.competencia[0], ac.competencia[1], 1);
    if (!rel.ultimaCompetencia || comp > rel.ultimaCompetencia) rel.ultimaCompetencia = comp;
    var e = itensExistentes_(plan), ex = e.ex;
    var k = chaveAcerto_(ac);
    var ja = ex[k] || { itens: {}, aportes: [] };
    var r = { arquivo: ac.arquivo, caixa: ac.caixa === 'OFICIAL' ? 'COM NOTA' : 'SEM NOTA',
      periodoTxt: pad2(ac.periodo[0][1]) + '-' + pad2(ac.periodo[1][1]) + '/' + ac.periodo[1][0],
      conferencia: ac.conferencia, avisos: ac.avisos.slice(), novos: 0, ja: 0, folha: 0, aportes: 0,
      alertas: [], removidos: [], mudancas: [] };
    rel.acertos.push(r);
    var comValor = ac.itens.filter(function (i) { return i.valor; });
    var faltam = comValor.filter(function (i) { return !ja.itens[i.n]; });
    r.ja = comValor.length - faltam.length;
    // PDF reenviado com mudança num item já lançado: só avisa
    comValor.forEach(function (i) {
      var par = ja.itens[i.n];
      if (!par) return;
      var lin = par[1];
      var v = par[0] === 'DESPESAS' ? lin.J : lin.I;
      var d = par[0] === 'DESPESAS' ? lin.G : descFolha_(lin);
      if (v !== '' && v != null && Math.abs(Number(v) - i.valor) > 0.005)
        r.mudancas.push('item ' + i.n + ' (' + i.desc + '): na planilha R$ ' + Number(v).toFixed(2) + ', no PDF R$ ' + i.valor.toFixed(2) + ' — ' + par[0] + ' linha ' + lin._linha);
      else if (d && chaveCmp_(d) !== chaveCmp_(i.desc) && semDatas_(d) !== semDatas_(i.desc))
        r.mudancas.push('item ' + i.n + ': na planilha "' + d + '", no PDF "' + i.desc + '" — ' + par[0] + ' linha ' + lin._linha);
    });
    var origem = origemPadrao_(ac);
    if (faltam.length || (ac.aportes.length && !ja.aportes.length)) {
      faltanteDoPeriodo_(e.faltante, ac).forEach(function (x) {
        var cols = x[0] === 'DESPESAS' ? 'A C D E F G H I J K L P' : 'A C D F G H I K L N';
        var vazio = {}; cols.split(' ').forEach(function (c) { vazio[c] = null; });
        var desc = x[1].G || descFolha_(x[1]);
        var val = x[1].J || x[1].I || 0;
        plan.gravar(x[0], x[1]._linha, vazio);
        r.removidos.push(x[0] + ' linha ' + x[1]._linha + ': ' + desc + ' (R$ ' + Number(val).toFixed(2) + ')');
      });
    }
    // repetidos dentro do acerto
    var grupos = {};
    comValor.forEach(function (i) { var g = chaveCmp_(i.desc) + '|' + r2(i.valor); (grupos[g] = grupos[g] || []).push(i.n); });
    var rep = {};
    Object.keys(grupos).forEach(function (g) { if (grupos[g].length > 1) grupos[g].forEach(function (n) { rep[n] = grupos[g]; }); });
    // itens do acerto anterior do mesmo caixa
    var prev = null;
    Object.keys(ex).forEach(function (kk) {
      var p = kk.split('|');
      if (p[0] !== ac.caixa) return;
      var ord = Number(p[3]) * 100 + Number(p[2]);
      if (ord < ac.periodo[1][0] * 100 + ac.periodo[1][1] && (!prev || ord > prev.ord)) prev = { k: kk, ord: ord, m1: p[1], m2: p[2] };
    });
    var anteriores = {};
    if (prev) {
      var its = ex[prev.k].itens;
      Object.keys(its).forEach(function (n) {
        var aba = its[n][0], lin = its[n][1];
        var d = aba === 'DESPESAS' ? lin.G : descFolha_(lin);
        var v = aba === 'DESPESAS' ? lin.J : lin.I;
        if (d && v) { var kk = normTxt(d) + '|' + r2(Number(v)); if (!anteriores[kk]) anteriores[kk] = pad2(Number(prev.m1)) + '-' + pad2(Number(prev.m2)); }
      });
    }
    var equipe = plan.equipe();
    var eqIdx = function () { var o = {}; equipe.forEach(function (n) { o[normTxt(n)] = n; }); return o; };
    var eq = eqIdx();
    faltam.forEach(function (i) {
      var desc = i.desc, v = r2(i.valor), notas = [];
      if (rep[i.n]) notas.push('⚠ possível duplicidade: mesmo item e valor também no item ' + rep[i.n].filter(function (x) { return x !== i.n; }).join(', ') + ' deste acerto');
      var ka = normTxt(desc) + '|' + v;
      if (anteriores[ka]) {
        if (temData_(desc)) notas.push('⚠ igual a um item do acerto ' + anteriores[ka] + ' (mesma descrição, data e valor) — conferir se não foi pago 2×');
        else if (!RECORRENTES_.test(normTxt(desc))) notas.push('⚠ repete exatamente um item do acerto ' + anteriores[ka] + ' — compra nova ou lançado de novo?');
      }
      var src = origem + ' · item ' + i.n;
      var obs = src + (notas.length ? '  ||  ' + notas.join(' | ') : '');
      if (notas.length) r.alertas.push('item ' + i.n + ' — ' + desc + ' (R$ ' + v.toFixed(2) + '): ' + notas.map(function (x) { return x.slice(2); }).join(' | '));
      var n = normTxt(desc);
      var mf = n.match(RE_FOLHA_NOME_);
      if (mf || n.indexOf('FOLHA DE PAGAMENTO') === 0 || /\bVIGIA\b|DIARISTA/.test(n)) {
        var colab;
        if (mf) {
          var nomeN = mf[2].trim();
          if (eq[normTxt(nomeN)]) colab = eq[normTxt(nomeN)];
          else {
            colab = nomeN.toLowerCase().replace(/(^|\s)\S/g, function (c) { return c.toUpperCase(); });
            var func = mf[1].charAt(0) + mf[1].slice(1).toLowerCase();
            plan.addEquipe(colab, func); equipe = plan.equipe(); eq = eqIdx();
          }
        } else if (n.indexOf('FOLHA DE PAGAMENTO') === 0) {
          colab = 'Equipe — folha não oficial';
          if (!eq[normTxt(colab)]) { plan.addEquipe(colab, 'Equipe (vários)'); equipe = plan.equipe(); eq = eqIdx(); }
        } else {
          colab = 'Diaristas e avulsos';
          if (!eq[normTxt(colab)]) { plan.addEquipe(colab, 'Diarista / vigia'); equipe = plan.equipe(); eq = eqIdx(); }
        }
        var dq;
        if (n.indexOf('13') >= 0 && n.indexOf('PARCELA') >= 0) dq = [dataItem_(desc, ac), 'Mensal'];
        else if (colab === 'Diaristas e avulsos') dq = [dataItem_(desc, ac), 'Avulso'];
        else dq = quinzena_(desc, ac);
        var etapa = colab === 'Diaristas e avulsos' ? '15 Administração da Obra'
          : (etapaColab_(plan, colab, false) || etapaColab_(plan, null, true) || '04 Estrutura');
        plan.gravar('FOLHA PAG', plan.proximaLinha('FOLHA PAG'), { A: dq[0], C: dq[1], D: colab, F: etapa, G: ac.caixa, H: 1, I: v, N: desc + '  ||  ' + obs });
        r.folha++;
      } else {
        var ce = classif(desc);
        plan.gravar('DESPESAS', plan.proximaLinha('DESPESAS'), { A: dataItem_(desc, ac), C: ac.caixa, D: ce[0], E: ce[1], G: desc, J: v, K: 'PAGO', P: obs });
      }
      r.novos++;
    });
    // aportes
    if (ac.aportes.length && !ja.aportes.length) {
      ac.aportes.forEach(function (a) {
        if (!a.valor) return;
        var s = mapearSocio_(a.socio, socios);
        var desc = 'Aporte computado em ' + pad2(ac.competencia[1]) + '/' + ac.competencia[0] + ' (depósitos em ' +
          (a.datas.length ? a.datas.join(', ') : 'data não informada') + ') — ' +
          (ac.caixa === 'OFICIAL' ? 'conta oficial' : 'caixa especial') + ' · ' + origem;
        plan.gravar('APORTES', plan.proximaLinha('APORTES'), { A: dia_(ac.competencia[0], ac.competencia[1], 28), C: s, D: 'Transferência', E: desc, F: a.valor });
        r.aportes++;
        if (socios.indexOf(s) < 0) r.alertas.push('sócio "' + a.socio + '" não está cadastrado em CONFIG');
      });
    }
    // vendas e comissões
    (ac.vendas || []).forEach(function (vd) {
      var data = null;
      vd.datas.forEach(function (d) {
        var p = d.split('/').map(Number); var a = p[2] < 100 ? p[2] + 2000 : p[2];
        if (p[1] >= 1 && p[1] <= 12 && p[0] >= 1 && p[0] <= ultimoDia_(a, p[1])) data = dia_(a, p[1], p[0]);
      });
      data = data || dataItem_('', ac);
      if (vd.tipo === 'venda') {
        var jaR = plan.linhas('RECEBIMENTOS').some(function (x) { return String(x.C) === String(vd.unidade) && Math.abs(Number(x.F || 0) - vd.valor) < 0.005; });
        if (!jaR) {
          plan.gravar('RECEBIMENTOS', plan.proximaLinha('RECEBIMENTOS'), { A: data, C: vd.unidade, E: vd.sinal ? 'Sinal / Entrada' : 'Outros',
            F: vd.valor, G: 'RECEBIDO', H: 'Transferência', I: vd.desc + ' · ' + origem });
          r.novos++;
          r.alertas.push('venda lançada em RECEBIMENTOS (apto ' + vd.unidade + ', R$ ' + vd.valor.toFixed(2) + ') — confira o cadastro da unidade em VENDAS');
        }
      } else {
        var jaC = plan.linhas('DESPESAS').some(function (x) { return x.D === 'Comissões e Corretagem' && Math.abs(Number(x.J || 0) - vd.valor) < 0.005; });
        if (!jaC) {
          plan.gravar('DESPESAS', plan.proximaLinha('DESPESAS'), { A: data, C: ac.caixa, D: 'Comissões e Corretagem', E: '16 Comercial e Vendas',
            G: vd.desc, J: vd.valor, K: 'PAGO', P: origem + ' · após o total' });
          r.novos++;
        }
      }
    });
  });
  return rel;
}

function mesComp_(r, aba) {
  var k = chaveOrigem_(String((aba === 'DESPESAS' ? r.P : r.N) || ''));
  if (k) return k[3] * 100 + k[2];
  var d = r.A;
  return (d instanceof Date) ? d.getFullYear() * 100 + d.getMonth() + 1 : null;
}

/** Marca nesta planilha os itens iguais (mesmo mês, descrição e valor) aos de outra obra. */
function marcarCruzados_(plan, outras) {
  if (!outras || !outras.length) return 0;
  var idx = {};
  var indexar = function (p, propria) {
    [['DESPESAS', 'G', 'J'], ['FOLHA PAG', 'N', 'I']].forEach(function (x) {
      p.linhas(x[0]).forEach(function (r) {
        var d = String(r[x[1]] || '').split('||')[0];
        var v = r[x[2]], mc = mesComp_(r, x[0]);
        if (!d || !v || !mc || semDatas_(d).length < 6) return;
        var k = mc + '|' + chaveCmp_(d) + '|' + r2(Number(v));
        (idx[k] = idx[k] || []).push({ emp: p.emp, propria: propria, aba: x[0], r: r });
      });
    });
  };
  indexar(plan, true);
  outras.forEach(function (o) { indexar(o, false); });
  var n = 0;
  Object.keys(idx).forEach(function (k) {
    var lst = idx[k];
    var emps = {}; lst.forEach(function (x) { emps[x.emp] = 1; });
    if (Object.keys(emps).length < 2) return;
    lst.forEach(function (x) {
      if (!x.propria) return;
      var col = x.aba === 'DESPESAS' ? 'P' : 'N';
      var obs = String(x.r[col] || '');
      if (obs.indexOf('rateio entre obras') >= 0 || obs.indexOf('PDF FALTANTE') >= 0) return;
      var outra = Object.keys(emps).filter(function (e) { return e !== plan.emp; }).sort().join(', ');
      var nota = '⚠ item igual no ' + outra + ' (mesmo mês e valor) — rateio entre obras ou lançado nas duas?';
      var g = {}; g[col] = obs + ((obs.indexOf('||') < 0 || x.aba === 'FOLHA PAG') ? '  ||  ' : ' | ') + nota;
      plan.gravar(x.aba, x.r._linha, g);
      n++;
    });
  });
  return n;
}

/* para testes fora do Google (Node) */
if (typeof module !== 'undefined') {
  module.exports = { lerAcerto: lerAcerto, importarAcertos_: importarAcertos_, marcarCruzados_: marcarCruzados_, chaveOrigem_: chaveOrigem_ };
}
