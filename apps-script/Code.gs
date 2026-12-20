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
 *
 * Ler PDF e foto (opcional): o app manda o arquivo para o Claude (API da
 * Anthropic, cobrada por uso). Para ligar, no Apps Script vá em
 * Configurações do projeto (engrenagem) > Propriedades do script >
 * Adicionar propriedade: nome ANTHROPIC_API_KEY, valor = sua chave da API.
 * Extratos OFX e CSV são lidos no próprio app e não usam a API.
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
    if (req.acao === 'editar') return json_({ ok: true, ...editar_(req.item || {}, req.novo || {}) });
    if (req.acao === 'extrair') return json_({ ok: true, itens: extrair_(req.arquivo || {}, req.hoje) });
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

// Acha a linha do lançamento na planilha (pelo número da linha ou pelo conteúdo).
function acha_(vals, item, tz) {
  const norm = x => String(x == null ? '' : x).normalize('NFC').replace(/\s+/g, ' ').trim().toLowerCase();
  const dia = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v).slice(0, 10);
  const mesmoValor = r => Math.abs((Number(r[4]) || 0) - Number(item.valor)) < 0.005;
  const l = Number(item.linha);
  if (l >= 2 && l <= vals.length && mesmoValor(vals[l - 1]) && norm(vals[l - 1][1]) === norm(item.desc)) return l;
  for (let i = vals.length - 1; i >= 1; i--) {
    const r = vals[i];
    if (mesmoValor(r) && dia(r[0]) === String(item.data) && norm(r[1]) === norm(item.desc)) return i + 1;
  }
  return 0;
}

function apagar_(item) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(PLANILHA);
    const sh = ss.getSheetByName('Lançamentos');
    const linha = acha_(sh.getDataRange().getValues(), item, ss.getSpreadsheetTimeZone());
    if (!linha) return { apagados: 0, detalhe: 'procurei ' + item.data + ' | ' + item.desc + ' | ' + item.valor };
    sh.deleteRow(linha);
    return { apagados: 1 };
  } finally {
    lock.releaseLock();
  }
}

function editar_(item, novo) {
  const m = String(novo.data || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const valor = Math.round(Math.abs(Number(novo.valor) || 0) * 100) / 100;
  if (!m || !valor) return { editados: 0, detalhe: 'data ou valor inválido' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(PLANILHA);
    const sh = ss.getSheetByName('Lançamentos');
    const linha = acha_(sh.getDataRange().getValues(), item, ss.getSpreadsheetTimeZone());
    if (!linha) return { editados: 0, detalhe: 'procurei ' + item.data + ' | ' + item.desc + ' | ' + item.valor };
    sh.getRange(linha, 1, 1, 5).setValues([[new Date(+m[1], +m[2] - 1, +m[3]), String(novo.desc || '').slice(0, 200),
      String(novo.cat || 'Outros'), String(novo.tipo || 'Despesa'), valor]]);
    sh.getRange(linha, 1).setNumberFormat('yyyy-mm-dd');
    return { editados: 1 };
  } finally {
    lock.releaseLock();
  }
}

// Lê um PDF ou foto (fatura, extrato, nota fiscal) com o Claude e devolve os lançamentos.
function extrair_(arq, hoje) {
  const key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('para ler PDF e foto, cadastre ANTHROPIC_API_KEY nas Propriedades do script (veja o topo do Code.gs)');
  const tipoArq = String(arq.tipo || '');
  if (!arq.base64 || !/^(application\/pdf|image\/(jpeg|png|gif|webp))$/.test(tipoArq)) throw new Error('arquivo inválido');
  const listas = SpreadsheetApp.openById(PLANILHA).getSheetByName('Listas');
  const cats = listas ? listas.getDataRange().getValues().slice(1).filter(r => r[0]).map(r => [String(r[0]), String(r[1] || 'Despesa')]) : [];
  const nomes = cats.length ? cats.map(c => c[0]) : ['Outros', 'Outras receitas'];
  const bloco = tipoArq === 'application/pdf'
    ? { type: 'document', source: { type: 'base64', media_type: tipoArq, data: arq.base64 } }
    : { type: 'image', source: { type: 'base64', media_type: tipoArq, data: arq.base64 } };
  const pedido =
    'Este arquivo é um extrato bancário, fatura de cartão, comprovante ou nota fiscal de uma pessoa no Brasil. ' +
    'Liste cada movimentação de dinheiro dela como um lançamento.\n' +
    '- tipo: "Despesa" (saiu dinheiro, compra, conta paga), "Receita" (entrou dinheiro: salário, Pix recebido, reembolso), ' +
    '"Investimento" (aplicação, aporte, compra de ativo) ou "Rendimento" (juros, dividendos, rendimento recebido).\n' +
    '- Numa nota fiscal ou recibo, lance o TOTAL pago como uma única despesa, não item por item.\n' +
    '- Numa fatura de cartão, lance cada compra; ignore o pagamento da fatura anterior, saldos, limites e totais.\n' +
    '- Num extrato, ignore saldos e linhas que não são movimentação.\n' +
    '- Compras parceladas: lance só a parcela desta fatura, com a descrição indicando a parcela (ex.: "Loja X 3/10").\n' +
    '- valor: número positivo em reais, com ponto decimal. data: AAAA-MM-DD (hoje é ' + (hoje || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')) + '; se o ano não aparecer, use o mais provável).\n' +
    '- descricao: curta e clara em português, com o nome do estabelecimento.\n' +
    '- categoria: escolha a que melhor serve desta lista (tipo entre parênteses): ' + cats.map(c => c[0] + ' (' + c[1] + ')').join(', ') + '.\n' +
    'Se o arquivo não tiver nenhuma movimentação, devolva a lista vazia.';
  const corpo = {
    model: 'claude-opus-5-5',
    max_tokens: 16000,
    fallbacks: 'default',
    output_config: {
      effort: 'low',
      format: {
        type: 'json_schema',
        schema: {
          type: 'object',
          properties: {
            itens: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  data: { type: 'string' },
                  descricao: { type: 'string' },
                  categoria: { type: 'string', enum: nomes },
                  tipo: { type: 'string', enum: ['Despesa', 'Receita', 'Investimento', 'Rendimento'] },
                  valor: { type: 'number' }
                },
                required: ['data', 'descricao', 'categoria', 'tipo', 'valor'],
                additionalProperties: false
              }
            }
          },
          required: ['itens'],
          additionalProperties: false
        }
      }
    },
    messages: [{ role: 'user', content: [bloco, { type: 'text', text: pedido }] }]
  };
  const r = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': key,
      'anthropic-version': '2026-10-21',
      'anthropic-beta': 'server-side-fallback-2026-07-01'
    },
    payload: JSON.stringify(corpo),
    muteHttpExceptions: true
  });
  let j;
  try { j = JSON.parse(r.getContentText()); } catch (err) { throw new Error('a API do Claude não respondeu (HTTP ' + r.getResponseCode() + ')'); }
  if (r.getResponseCode() !== 200) throw new Error('API do Claude: ' + ((j.error && j.error.message) || ('HTTP ' + r.getResponseCode())));
  if (j.stop_reason === 'refusal') throw new Error('o Claude não quis ler esse arquivo');
  if (j.stop_reason === 'max_tokens') throw new Error('o arquivo tem lançamentos demais para uma vez só; mande por partes');
  const t = (j.content || []).find(c => c.type === 'text');
  if (!t) throw new Error('a API do Claude não devolveu lançamentos');
  const out = JSON.parse(t.text);
  return (out.itens || []).filter(i => i && i.valor);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
