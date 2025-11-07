
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("⚙️ Task Tracker Tools")
    .addItem("➕ Add CF Acknowledgement Dropdowns", "addAcknowledgementDropdowns")
    .addToUi();
}

function addAcknowledgementDropdowns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Task Tracker");
  if (!sheet) return;

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const lastRow = sheet.getLastRow();

  // Find column indexes by name
  const cfQuestionCol = headers.indexOf("CF QUESTIONS") + 1;
  const cmResponseCol = headers.indexOf("CM RESPONSE") + 1;
  const cfAckCol = headers.indexOf("CF ACKNOWLEDGEMENT") + 1;

  if (cfQuestionCol < 1 || cmResponseCol < 1 || cfAckCol < 1) {
    ss.toast("⚠️ Missing one or more required columns.", "Error", 5);
    return;
  }

  let addedCount = 0;

  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Understood", "Needs more clarification"], true)
    .setAllowInvalid(true)
    .build();

  for (let i = 1; i < lastRow; i++) {
    const cfQuestion = data[i][cfQuestionCol - 1];
    const cmResponse = data[i][cmResponseCol - 1];
    const cfAck = data[i][cfAckCol - 1];
    const cell = sheet.getRange(i + 1, cfAckCol);

    // Only add dropdown if there's a CF question + CM response + no CF Ack
    if (cfQuestion && cmResponse && !cfAck) {
      const existingValidation = cell.getDataValidation();
      if (!existingValidation) {
        cell.setDataValidation(rule);
        addedCount++;
      }
    }
  }

  ss.toast(`✅ Added dropdowns to ${addedCount} new row(s).`, "Task Tracker Update", 5);
}

function applyAcknowledgementColorRules() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Task Tracker");
  if (!sheet) return;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const cfAckCol = headers.indexOf("CF ACKNOWLEDGEMENT") + 1;
  if (cfAckCol < 1) {
    ss.toast("⚠️ CF ACKNOWLEDGEMENT column not found.", "Formatting Skipped", 5);
    return;
  }

  const range = sheet.getRange(2, cfAckCol, sheet.getLastRow() - 1);
  const rules = sheet.getConditionalFormatRules();

  // Remove old color rules for this column
  const filteredRules = rules.filter(r => {
    const notations = r.getRanges().map(rg => rg.getA1Notation());
    return !notations.some(n => n.startsWith(columnToLetter(cfAckCol)));
  });

  // Green: Understood
  const greenRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo("Understood")
    .setBackground("#b7e1cd")
    .setRanges([range])
    .build();

  // Yellow: Needs more clarification
  const yellowRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo("Needs more clarification")
    .setBackground("#fff2cc")
    .setRanges([range])
    .build();

  filteredRules.push(greenRule, yellowRule);
  sheet.setConditionalFormatRules(filteredRules);

  ss.toast("🎨 Color formatting applied to CF Acknowledgement column.", "Formatting Update", 5);
}

// Utility: Convert column index to letter (for A1 notation)
function columnToLetter(col) {
  let letter = "";
  while (col > 0) {
    let remainder = (col - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    col = Math.floor((col - 1) / 26);
  }
  return letter;
}
