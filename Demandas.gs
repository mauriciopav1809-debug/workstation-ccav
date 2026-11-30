// Quadro de Demandas S1/S4 CCav: API do painel Workstation (GitHub Pages)
const DEM_PLANILHA = '10PQVni7DOmqbexiqMK4ehouLBDkK7mt63Qw_7yvj9RM';
const DEM_TZ = 'America/Sao_Paulo';

function demAba_() { return SpreadsheetApp.openById(DEM_PLANILHA).getSheets()[0]; }
function demOut_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function demFmt_(v, f) { return v instanceof Date ? Utilities.formatDate(v, DEM_TZ, f) : String(v || ''); }
function demCorta_(v, n) { return String(v || '').trim().slice(0, n); }

function demLista_() {
  const v = demAba_().getDataRange().getValues();
  v.shift();
  return v.filter(r => r[0]).map(r => ({
    id: String(r[0]), criada: demFmt_(r[1], 'dd/MM HH:mm'), texto: String(r[2]), para: String(r[3]),
    prazo: demFmt_(r[4], 'yyyy-MM-dd'), status: String(r[5]), prontoPor: String(r[6]),
    prontoEm: demFmt_(r[7], 'dd/MM HH:mm'), obs: String(r[8]), de: String(r[9] || '')
  }));
}

function demLinha_(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  if (i < 1) throw new Error('Demanda não encontrada');
  return i + 1;
}

function doGet() {
  try { return demOut_({ ok: true, itens: demLista_() }); }
  catch (e) { return demOut_({ ok: false, erro: String(e.message || e) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = demAba_();
    const agora = new Date();
    if (d.acao === 'nova') {
      const texto = demCorta_(d.texto, 500);
      if (!texto) throw new Error('Demanda vazia');
      const id = Utilities.formatDate(agora, DEM_TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
      const prazo = /^\d{4}-\d{2}-\d{2}$/.test(d.prazo || '') ? "'" + d.prazo : '';
      sh.appendRow([id, agora, texto, demCorta_(d.para, 40) || 'Todos', prazo, 'Aberta', '', '', '', demCorta_(d.de, 40)]);
      if (!sh.getRange(1, 10).getValue()) sh.getRange(1, 10).setValue('De');
    } else if (d.acao === 'pronto') {
      const r = demLinha_(sh, d.id);
      sh.getRange(r, 6, 1, 4).setValues([['Pronto', demCorta_(d.por, 40), agora, demCorta_(d.obs, 300)]]);
    } else if (d.acao === 'reabrir') {
      const r = demLinha_(sh, d.id);
      sh.getRange(r, 6, 1, 3).setValues([['Aberta', '', '']]);
    } else if (d.acao === 'apagar') {
      sh.deleteRow(demLinha_(sh, d.id));
    } else {
      throw new Error('Ação inválida');
    }
    return demOut_({ ok: true, itens: demLista_() });
  } catch (err) {
    return demOut_({ ok: false, erro: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
