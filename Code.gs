function prepararPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone('America/Sao_Paulo');
  const r = ss.getSheetByName('Respostas') || ss.insertSheet('Respostas');
  r.getRange('A1:H1').setValues([['Data e hora','Nome','Presença','Pessoas','Adultos','Crianças','WhatsApp','Duplicidades bloqueadas']]);
  r.getRange('A1:H1').setBackground('#173c32').setFontColor('#ffffff').setFontWeight('bold');
  r.setFrozenRows(1);
  r.getRange('G:G').setNumberFormat('@');
  [180,260,110,100,100,100,160,190].forEach((w,i)=>r.setColumnWidth(i+1,w));
  const s = ss.getSheetByName('Resumo') || ss.insertSheet('Resumo');
  s.getRange('A1:B9').setValues([
    ['Indicador','Total'],
    ['Pessoas confirmadas','=SUM(Respostas!D2:D)'],
    ['Respostas positivas','=SUMPRODUCT(--(Respostas!C2:C="Sim"))'],
    ['Respostas negativas','=SUMPRODUCT(--(Respostas!C2:C="Não"))'],
    ['Total de respostas','=COUNTA(Respostas!B2:B)'],
    ['Adultos','=SUM(Respostas!E2:E)'],
    ['Crianças','=SUM(Respostas!F2:F)'],
    ['Pessoas sem classificação','=B2-B6-B7'],
    ['Duplicidades bloqueadas','=SUM(Respostas!H2:H)']
  ]);
  s.getRange('A1:B1').setBackground('#173c32').setFontColor('#ffffff').setFontWeight('bold');
  s.setColumnWidth(1,260); s.setColumnWidth(2,140);
  s.getRange('B2:B9').setFontSize(18).setFontWeight('bold');
}
function normalizarWhatsApp(valor) {
  let n = String(valor || '').replace(/\D/g,'');
  if (n.length === 13 && n.startsWith('55')) n = n.slice(2);
  return /^[1-9][0-9]9[0-9]{8}$/.test(n) ? n : '';
}
function resposta(msg) {
  return HtmlService.createHtmlOutput('<meta name="viewport" content="width=device-width,initial-scale=1"><body style="background:#102b25;color:#e0c38a;font-family:Arial;text-align:center;padding:40px"><h1>Denise Garcia</h1><h2>'+msg+'</h2><p>27 de dezembro de 2026</p><a style="color:white" href="https://obake157.github.io/Aniversario/" target="_top">Voltar ao convite</a></body>');
}
function doPost(e) {
  const p = (e && e.parameter) || {};
  const nome = String(p.nome || '').trim(), presenca = p.presenca;
  const telefone = normalizarWhatsApp(p.whatsapp);
  if (Date.now() >= Date.parse('2026-12-27T11:00:00-03:00')) return resposta('Prazo encerrado.');
  const adultos = presenca === 'Não' ? 0 : Number(p.adultos);
  const criancas = presenca === 'Não' ? 0 : Number(p.criancas);
  const total = adultos + criancas;
  if (!nome || nome.length > 150 || !telefone || !['Sim','Não'].includes(presenca) || !Number.isInteger(adultos) || !Number.isInteger(criancas) || adultos < 0 || criancas < 0 || total > 100 || (presenca === 'Sim' && (p.adultos == null || p.criancas == null || p.adultos === '' || p.criancas === '' || total < 1))) return resposta('Dados inválidos. Informe um WhatsApp brasileiro com DDD e confira as quantidades.');
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    if (Date.now() >= Date.parse('2026-12-27T11:00:00-03:00')) return resposta('Prazo encerrado.');
    const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    const r = ss.getSheetByName('Respostas');
    if (r.getRange('G1').getValue() !== 'WhatsApp') return resposta('Sistema em atualização. Tente novamente.');
    const last = r.getLastRow();
    if (last > 1) {
      const phones = r.getRange(2,7,last-1,1).getDisplayValues();
      const i = phones.findIndex(row => normalizarWhatsApp(row[0]) === telefone);
      if (i >= 0) {
        const cell = r.getRange(i+2,8);
        cell.setValue((Number(cell.getValue()) || 0)+1);
        SpreadsheetApp.flush();
        return resposta('Este WhatsApp já possui uma resposta registrada. Para alterar sua confirmação, entre em contato com a organização.');
      }
    }
    const safe = /^[=+@-]/.test(nome) ? "'"+nome : nome;
    r.appendRow([new Date(),safe,presenca,total,adultos,criancas,telefone,0]);
    SpreadsheetApp.flush();
    return resposta('Sua resposta foi registrada com sucesso!');
  } catch(err) {
    return resposta('Não foi possível registrar. Tente novamente.');
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}