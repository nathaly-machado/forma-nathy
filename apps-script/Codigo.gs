// FORMA NATHY: recebe as confirmações do convite e grava na planilha
// "FORMA NATHY — Respostas do convite", aba "Confirmações".
// Este código fica no Apps Script da própria planilha (Extensões → Apps Script).

const ABA = 'Confirmações';
const PRESENCA = { sim: 'Vai', nao: 'Não vai' };
const VAN = { sim: 'Quer van', nao: 'Não quer' };
const CHINELOS = ['33/34', '35/36', '37/38', '39/40'];

function doPost(e) {
  const trava = LockService.getScriptLock();
  trava.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const nome = String(d.nome || '').trim().replace(/\s+/g, ' ').slice(0, 120);
    const presenca = PRESENCA[d.presenca];
    if (nome.length < 5 || !presenca) return resposta({ ok: false, erro: 'dados inválidos' });
    const chinelo = CHINELOS.indexOf(d.chinelo) >= 0 ? d.chinelo : '';
    const van = VAN[d.van] || '';
    const aba = SpreadsheetApp.getActive().getSheetByName(ABA);
    const linha = aba.getLastRow() + 1;
    aba.getRange(linha, 1, 1, 5).setValues([[new Date(), semFormula(nome), presenca, chinelo, van]]);
    return resposta({ ok: true });
  } catch (err) {
    return resposta({ ok: false, erro: 'falha ao salvar' });
  } finally {
    trava.releaseLock();
  }
}

// Abrir o link do app no navegador mostra esta mensagem: serve para testar se está no ar.
function doGet() {
  return resposta({ ok: true, msg: 'FORMA NATHY: recebendo respostas' });
}

// Impede que um nome começando com = + - @ vire fórmula na planilha.
function semFormula(texto) {
  return /^[=+\-@]/.test(texto) ? "'" + texto : texto;
}

function resposta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
