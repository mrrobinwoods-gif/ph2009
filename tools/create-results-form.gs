/**
 * Late Edition PH2009: builds the results Form and its response Sheet.
 *
 * How to run (once):
 * 1. Go to https://script.google.com and click "New project".
 * 2. Delete what's there, paste this whole file, click Save.
 * 3. Choose createResultsForm in the function menu and click Run.
 *    Google asks for permission the first time: allow it.
 * 4. Open "Execution log". Copy the line that starts with PREFILL and send it to Claude.
 *
 * What it makes, in your Drive:
 * - A Form with one question: the result line from the game.
 * - A Sheet that collects the answers, plus a "Columns" tab that splits each line
 *   into name, group, date, total and the six skills.
 */
function createResultsForm() {
  var form = FormApp.create('Late Edition PH2009: results');
  form.setDescription('Paste the result line from the game, then press Submit. One line per student.');
  form.setCollectEmail(false);
  form.setAllowResponseEdits(false);
  form.setProgressBar(false);
  form.setConfirmationMessage('Got it. You can close this tab.');

  var item = form.addParagraphTextItem()
    .setTitle('Your result line')
    .setHelpText('It starts with PH2009. If you came from the game’s "Send to my teacher" button, it’s already filled in.')
    .setRequired(true);
  item.setValidation(
    FormApp.createParagraphTextValidation()
      .setHelpText('That doesn’t look like a result line. Copy it again from the end of the game.')
      .requireTextContainsPattern('PH2009')
      .build()
  );

  var ss = SpreadsheetApp.create('Late Edition PH2009: results');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();

  // The response tab's name depends on the account language, so find it by its Form link.
  var resp = null;
  ss.getSheets().forEach(function (sh) { if (sh.getFormUrl()) resp = sh; });
  if (resp) {
    var cols = ss.insertSheet('Columns');
    cols.getRange(1, 1, 1, 14).setValues([[
      'Code', 'Name', 'Group', 'Date', 'Total', 'Chronology', 'Cause and effect',
      'Sources', 'Concepts', 'Reading', 'Reasoning', 'Credibility', 'Bets', ''
    ]]).setFontWeight('bold');
    var ref = "'" + resp.getName().replace(/'/g, "''") + "'!B2:B";
    // Lines arrive with " | " between fields (from the button) or tabs (pasted by hand).
    cols.getRange('A2').setFormula(
      '=ARRAYFORMULA(IF(' + ref + '="",,TRIM(SPLIT(REGEXREPLACE(' + ref + ',"\\t"," | ")," | ",FALSE))))'
    );
    cols.setFrozenRows(1);
  }
  // Remove the empty default tab if one is still there.
  ss.getSheets().forEach(function (sh) {
    if (sh.getName() !== 'Columns' && !sh.getFormUrl() && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });

  var prefill = form.createResponse()
    .withItemResponse(item.createResponse('RESULTLINE'))
    .toPrefilledUrl();

  Logger.log('FORM (share with students): ' + form.getPublishedUrl());
  Logger.log('EDIT (you only): ' + form.getEditUrl());
  Logger.log('SHEET (you only): ' + ss.getUrl());
  Logger.log('PREFILL ' + prefill);
}
