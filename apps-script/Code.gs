/**
 * Ponte entre o app "Assessor de gastos" e a Planilha de Gastos.
 *
 * Como instalar:
 * 1. Abra a planilha > Extensões > Apps Script.
 * 2. Apague o que estiver lá e cole este arquivo inteiro.
 * 3. Troque COLE_SUA_CHAVE_AQUI por uma senha longa só sua (a mesma que vai no app).
 * 4. Implantar > Nova implantação > Tipo: App da Web.
 *    Executar como: Eu. Quem pode acessar: Qualquer pessoa.
 * 5. Autorize com sua conta Google e copie a URL que termina em /exec.
 */
const TOKEN = 'COLE_SUA_CHAVE_AQUI';
const PLANILHA = '1qDjhknO76QQjHXbUmWgkJjH9oPJc-nvG71cu0bzdNK8';

function doGet() {
  return json_({ ok: true, app: 'assessor-de-gastos' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, erro: 'pedido inválido' }); }
  if (!req || req.token !== TOKEN) return json_({ ok: false, erro: 'chave incorreta' });
  try {
    if (req.acao === 'ler') return json_({ ok: true, ...ler_() });
    if (req.acao === 'lancar') return json_({ ok: true, gravados: lancar_(req.itens || []) });
    if (req.acao === 'apagar') return json_({ ok: true, ...apagar_(req.item || {}) });
    return json_({ ok: false, erro: 'ação desconhecida' });
  } catch (err) {
    return json_({ ok: false, erro: String(err && err.message || err) });
  }
}

function ler_() {
  const ss = SpreadsheetApp.openById(PLANILHA);
  const tz = ss.getSpreadsheetTimeZone();
  const lanc = ss.getSheetByName('Lançamentos').getDataRange().getValues().slice(1)
    .map((r, i) => [r, i]).filter(([r]) => r[0] !== '' && r[4] !== '')
    .map(([r, i]) => [
      r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]),
      String(r[1]), String(r[2]), String(r[3]), Number(r[4]) || 0, i + 2
    ]);
  const listas = ss.getSheetByName('Listas').getDataRange().getValues().slice(1)
    .filter(r => r[0] !== '')
    .map(r => [String(r[0]), String(r[1] || 'Despesa'), String(r[2] || '')]);
  return { lancamentos: lanc, categorias: listas };
}

function lancar_(itens) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(PLANILHA).getSheetByName('Lançamentos');
    let n = 0;
    itens.forEach(i => {
      const m = String(i.data || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
      const valor = Math.round(Math.abs(Number(i.valor) || 0) * 100) / 100;
      if (!m || !valor) return;
      sh.appendRow([new Date(+m[1], +m[2] - 1, +m[3]), String(i.desc || '').slice(0, 200),
        String(i.cat || 'Outros'), String(i.tipo || 'Despesa'), valor]);
      sh.getRange(sh.getLastRow(), 1).setNumberFormat('yyyy-mm-dd');
      n++;
    });
    return n;
  } finally {
    lock.releaseLock();
  }
}

function apagar_(item) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(PLANILHA);
    const tz = ss.getSpreadsheetTimeZone();
    const sh = ss.getSheetByName('Lançamentos');
    const vals = sh.getDataRange().getValues();
    const norm = x => String(x == null ? '' : x).normalize('NFC').replace(/\s+/g, ' ').trim().toLowerCase();
    const dia = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v).slice(0, 10);
    const mesmoValor = r => Math.abs((Number(r[4]) || 0) - Number(item.valor)) < 0.005;
    const igual = r => mesmoValor(r) && dia(r[0]) === String(item.data) && norm(r[1]) === norm(item.desc);
    const l = Number(item.linha);
    if (l >= 2 && l <= vals.length && mesmoValor(vals[l - 1]) && norm(vals[l - 1][1]) === norm(item.desc)) { sh.deleteRow(l); return { apagados: 1 }; }
    for (let i = vals.length - 1; i >= 1; i--) {
      if (igual(vals[i])) { sh.deleteRow(i + 1); return { apagados: 1 }; }
    }
    const parecidos = vals.slice(1).filter(mesmoValor).map(r => dia(r[0]) + ' | ' + r[1]).slice(0, 3);
    return { apagados: 0, detalhe: 'procurei ' + item.data + ' | ' + item.desc + ' | ' + item.valor + '; com esse valor achei: ' + (parecidos.join(' ; ') || 'nada') };
  } finally {
    lock.releaseLock();
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
