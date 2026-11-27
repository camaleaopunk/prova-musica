// Prova de Notação Musical: recebe as provas dos alunos e monta o painel.
// Como usar: cole tudo isto no Apps Script da planilha, rode "configurar" uma vez
// e depois publique como App da Web (veja o passo a passo da professora).

const N = 10;          // número de questões
const PONTOS = 3;      // pontos por questão (total 30)

function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const resp = ss.getSheetByName('Respostas') || ss.insertSheet('Respostas', 0);
  const cab = ['Data/hora', 'Nome', 'Matrícula', 'Turma', 'Acertos', 'Nota (0 a 30)'];
  for (let i = 1; i <= N; i++) cab.push('Q' + i);
  cab.push('Válida', 'Comprovante');
  resp.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#1f4fd1').setFontColor('#ffffff');
  resp.setFrozenRows(1);
  resp.getRange('C:C').setNumberFormat('@');
  resp.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
  resp.setColumnWidth(2, 240);

  // Lista pronta para o SUAP
  const suap = ss.getSheetByName('SUAP') || ss.insertSheet('SUAP');
  suap.clear();
  suap.getRange('A1').setFormula('=IFERROR(QUERY(Respostas!A1:R, "select D, B, C, F where Q = \'sim\' order by D, B", 1), "Ainda sem respostas")');
  suap.setFrozenRows(1);
  suap.getRange('1:1').setFontWeight('bold');
  suap.setColumnWidth(2, 240);

  // Painel com gráficos
  const p = ss.getSheetByName('Painel') || ss.insertSheet('Painel');
  p.clear();
  p.getCharts().forEach(c => p.removeChart(c));
  p.getRange('A1').setValue('Painel da prova de notação').setFontSize(18).setFontWeight('bold');
  p.getRange('A2').setValue('Conta só a primeira entrega de cada matrícula. Testes da turma PROFESSORA ficam de fora.').setFontColor('#5b636b');

  p.getRange('A4').setValue('Alunos que fizeram').setFontWeight('bold');
  p.getRange('B4').setFormula('=COUNTIF(Respostas!Q:Q, "sim")');
  p.getRange('A5').setValue('Média geral (0 a 30)').setFontWeight('bold');
  p.getRange('B5').setFormula('=IFERROR(AVERAGEIF(Respostas!Q:Q, "sim", Respostas!F:F), 0)').setNumberFormat('0.0');

  p.getRange('A7').setValue('Média por turma').setFontWeight('bold');
  p.getRange('A8').setFormula('=IFERROR(QUERY(Respostas!A1:R, "select D, count(D), avg(F) where Q = \'sim\' group by D label D \'Turma\', count(D) \'Alunos\', avg(F) \'Média\'", 1), "Ainda sem respostas")');
  p.getRange('C9:C20').setNumberFormat('0.0');

  p.getRange('E7').setValue('Quanto erraram cada questão').setFontWeight('bold');
  p.getRange('E8:F8').setValues([['Questão', '% de erro']]).setFontWeight('bold');
  const col = c => String.fromCharCode('G'.charCodeAt(0) + c);
  for (let i = 0; i < N; i++) {
    p.getRange(9 + i, 5).setValue('Q' + (i + 1));
    p.getRange(9 + i, 6).setFormula('=IFERROR(COUNTIFS(Respostas!' + col(i) + ':' + col(i) + ', "<>✓", Respostas!Q:Q, "sim") / COUNTIF(Respostas!Q:Q, "sim"), 0)');
  }
  p.getRange(9, 6, N, 1).setNumberFormat('0%');
  p.setColumnWidth(1, 170);

  p.insertChart(p.newChart().asColumnChart()
    .addRange(p.getRange(8, 5, N + 1, 2))
    .setOption('title', '% de erro por questão')
    .setOption('legend', {position: 'none'})
    .setOption('colors', ['#c8102e'])
    .setOption('vAxis', {format: 'percent', viewWindow: {min: 0, max: 1}})
    .setPosition(21, 1, 0, 0).build());
  p.insertChart(p.newChart().asColumnChart()
    .addRange(p.getRange('A8:A15'))
    .addRange(p.getRange('C8:C15'))
    .setOption('title', 'Média por turma (0 a 30)')
    .setOption('legend', {position: 'none'})
    .setOption('colors', ['#1f4fd1'])
    .setOption('vAxis', {viewWindow: {min: 0, max: 30}})
    .setPosition(21, 6, 0, 0).build());

  ss.setActiveSheet(p);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Respostas');
    const code = String(d.code || '');
    const n = sh.getLastRow() - 1;
    const antigos = n > 0 ? sh.getRange(2, 1, n, 6 + N + 2).getValues() : [];
    if (code && antigos.some(r => r[17] === code)) return ContentService.createTextOutput('repetido');

    const ans = (Array.isArray(d.ans) ? d.ans : []).slice(0, N).map(Number);
    while (ans.length < N) ans.push(-1);
    const acertos = ans.filter(a => a === 0).length;
    const mat = String(d.mat || '').trim();
    const turma = String(d.turma || '').trim();
    const jaFez = antigos.some(r => String(r[2]) === mat && r[16] === 'sim');
    const valida = turma === 'PROFESSORA' ? 'teste' : (jaFez ? 'repetida' : 'sim');
    const marcas = ans.map(a => a === 0 ? '✓' : (a < 0 ? '—' : '✗'));
    sh.appendRow([new Date(d.ts || Date.now()), String(d.nome || ''), mat, turma, acertos, acertos * PONTOS].concat(marcas, [valida, code]));
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('Planilha da prova funcionando. As provas chegam por aqui.');
}
