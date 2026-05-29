// ─────────────────────────────────────────────────────────────────
//  Minha Carteira → Google Sheets
//  Cole em: Extensões > Apps Script > Cole e salve
//  Implantar > Nova implantação > App da Web
//  Executar como: Eu  |  Acesso: Qualquer pessoa
//  Copie a URL e cole no app Minha Carteira
// ─────────────────────────────────────────────────────────────────

const MESES = [
  'Janeiro','Fevereiro','Março','Abril','Maio','Junho',
  'Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'
];

// Cores
const COR_TITULO_BG   = '#1C1C1A';
const COR_TITULO_FG   = '#E9AA38';
const COR_HEADER_BG   = '#2E2E2C';
const COR_HEADER_FG   = '#F0EDE6';
const COR_TOTAL_BG    = '#0C2317';
const COR_TOTAL_FG    = '#5CBF7A';
const COR_LINHA_PAR   = '#F7F7F5';

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss   = SpreadsheetApp.getActiveSpreadsheet();

    // ── 1. Aba do mês ────────────────────────────────────────
    const exportDate = new Date(data.exportedAt);
    const nomeMes    = MESES[exportDate.getMonth()] + ' ' + exportDate.getFullYear();
    const hora       = Utilities.formatDate(exportDate, 'America/Sao_Paulo', 'HH:mm');
    const dataFmt    = Utilities.formatDate(exportDate, 'America/Sao_Paulo', 'dd/MM/yyyy');

    let sheet = ss.getSheetByName(nomeMes);
    if (!sheet) {
      sheet = ss.insertSheet(nomeMes);
      // Remove aba padrão vazia se for a primeira criada
      try {
        const padrao = ss.getSheetByName('Plan1') || ss.getSheetByName('Sheet1');
        if (padrao && ss.getSheets().length > 1) ss.deleteSheet(padrao);
      } catch(_) {}
      configurarColunas(sheet);
    }

    // ── 2. Separador entre sessões ───────────────────────────
    if (sheet.getLastRow() > 0) {
      sheet.appendRow(['', '', '']);
    }

    // ── 3. Linha de título da sessão ─────────────────────────
    const titleRowIdx = sheet.getLastRow() + 1;
    const titulo = data.sessionTitle || 'Sem título';
    sheet.appendRow([titulo, '', hora]);

    const titleRange = sheet.getRange(titleRowIdx, 1, 1, 3);
    titleRange.setBackground(COR_TITULO_BG);
    titleRange.setFontColor(COR_TITULO_FG);
    titleRange.setFontWeight('bold');
    titleRange.setFontSize(11);
    titleRange.setFontFamily('Arial');
    titleRange.setVerticalAlignment('middle');
    sheet.setRowHeight(titleRowIdx, 36);

    // Título alinhado à esquerda, hora à direita
    sheet.getRange(titleRowIdx, 1).setHorizontalAlignment('left');
    sheet.getRange(titleRowIdx, 3).setHorizontalAlignment('right').setFontSize(10).setFontColor('#9A8A58');

    // ── 4. Cabeçalho das colunas ─────────────────────────────
    const headerRowIdx = sheet.getLastRow() + 1;
    sheet.appendRow(['Descrição', 'Valor', 'Orçamento do Dia']);

    const headerRange = sheet.getRange(headerRowIdx, 1, 1, 3);
    headerRange.setBackground(COR_HEADER_BG);
    headerRange.setFontColor(COR_HEADER_FG);
    headerRange.setFontWeight('bold');
    headerRange.setFontSize(9);
    headerRange.setFontFamily('Arial');
    sheet.getRange(headerRowIdx, 2).setHorizontalAlignment('right');
    sheet.getRange(headerRowIdx, 3).setHorizontalAlignment('right');

    // ── 5. Linhas de gastos ──────────────────────────────────
    const firstExpRowIdx = sheet.getLastRow() + 1;
    const expenses = data.expenses || [];

    expenses.forEach((exp, i) => {
      const valor = parseFloat(exp.amount) || 0;
      sheet.appendRow([exp.desc || 'Sem descrição', valor, '']);
      const rowIdx = sheet.getLastRow();
      const rowRange = sheet.getRange(rowIdx, 1, 1, 3);
      if (i % 2 !== 0) rowRange.setBackground(COR_LINHA_PAR);
      sheet.getRange(rowIdx, 2)
        .setNumberFormat('R$ #,##0.00')
        .setHorizontalAlignment('right');
    });

    // ── 6. Linha de total ────────────────────────────────────
    const totalRowIdx = sheet.getLastRow() + 1;
    const totalGasto  = parseFloat(data.totalSpent)  || 0;
    const orcamento   = parseFloat(data.dailyBudget) || 0;
    sheet.appendRow(['Total gasto', totalGasto, orcamento > 0 ? orcamento : '']);

    const totalRange = sheet.getRange(totalRowIdx, 1, 1, 3);
    totalRange.setBackground(COR_TOTAL_BG);
    totalRange.setFontColor(COR_TOTAL_FG);
    totalRange.setFontWeight('bold');
    totalRange.setFontSize(10);
    sheet.getRange(totalRowIdx, 2)
      .setNumberFormat('R$ #,##0.00')
      .setHorizontalAlignment('right');
    if (orcamento > 0) {
      sheet.getRange(totalRowIdx, 3)
        .setNumberFormat('R$ #,##0.00')
        .setHorizontalAlignment('right')
        .setFontColor('#9A8A58');
    }

    // ── 7. Borda ao redor de toda a sessão ───────────────────
    const sessaoRange = sheet.getRange(titleRowIdx, 1, totalRowIdx - titleRowIdx + 1, 3);
    sessaoRange.setBorder(true, true, true, true, false, false, '#3A3A38', SpreadsheetApp.BorderStyle.SOLID);

    return ContentService
      .createTextOutput(JSON.stringify({ success: true, rows: expenses.length }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── Configura largura das colunas na criação da aba ──────────────
function configurarColunas(sheet) {
  sheet.setColumnWidth(1, 260); // Descrição
  sheet.setColumnWidth(2, 120); // Valor
  sheet.setColumnWidth(3, 160); // Orçamento
}

// ── Teste manual no editor ───────────────────────────────────────
function testar() {
  const mockEvent = {
    postData: {
      contents: JSON.stringify({
        sessionTitle: 'Final de semana 20/05/2026',
        dailyBudget: 200,
        totalSpent: 68.50,
        exportedAt: new Date().toISOString(),
        expenses: [
          { desc: 'Almoço', amount: 45.50 },
          { desc: 'Uber', amount: 23.00 }
        ]
      })
    }
  };
  const result = doPost(mockEvent);
  Logger.log(result.getContent());
}
