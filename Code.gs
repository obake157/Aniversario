function prepararPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone('America/Sao_Paulo');
  const r = ss.getSheetByName('Respostas') || ss.insertSheet('Respostas');
  if (!r.getLastRow()) r.appendRow(['Data e hora','Nome','Presença','Pessoas']);
  r.setFrozenRows(1);
  const s = ss.getSheetByName('Resumo') || ss.insertSheet('Resumo');
  s.getRange('A1:B4').setValues([['Indicador','Total'],['Pessoas confirmadas','=SUMIF(Respostas!C2:C,"Sim",Respostas!D2:D)'],['Respostas positivas','=COUNTIF(Respostas!C2:C,"Sim")'],['Respostas negativas','=COUNTIF(Respostas!C2:C,"Não")']]);
}
function doPost(e) {
  const reply = msg => HtmlService.createHtmlOutput('<meta name="viewport" content="width=device-width,initial-scale=1"><div style="max-width:500px;margin:60px auto;padding:30px;font:18px system-ui;color:#173c32"><h2>'+msg+'</h2><a href="https://obake157.github.io/Aniversario/">Voltar ao convite</a></div>');
  if (Date.now() >= Date.parse('2026-12-27T11:00:00-03:00')) return reply('Prazo encerrado.');
  const p=e.parameter, nome=(p.nome||'').trim(), presenca=p.presenca, qtd=presenca==='Não'?0:Number(p.quantidade);
  if(!nome||nome.length>150||!['Sim','Não'].includes(presenca)||!Number.isInteger(qtd)||qtd<0||qtd>100||(presenca==='Sim'&&qtd<1)) return reply('Dados inválidos. Tente novamente.');
  const lock=LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    const r=ss.getSheetByName('Respostas');
    r.appendRow([new Date(), /^[=+@\-]/.test(nome)?"'"+nome:nome,presenca,qtd]);
    SpreadsheetApp.flush();
    return reply('Sua resposta foi registrada. Obrigada!');
  } catch(err){return reply('Não foi possível registrar. Tente novamente.');}
  finally {if(lock.hasLock())lock.releaseLock();}
}