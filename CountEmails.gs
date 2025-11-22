function testRun() {
  Logger.log("TEST OK");
}
function countEmails() {
  try {
    Logger.log("STARTING SCRIPT");

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    Logger.log("Spreadsheet loaded");

    const sourceSheet = ss.getSheetByName("TestingFunc");
    if (!sourceSheet) throw new Error("Sheet 'TestingFunc' NOT found");
    Logger.log("Source sheet found");

    const data = sourceSheet.getDataRange().getValues();
    Logger.log("Data rows: " + data.length);

    const writeSheet = ss.getSheetByName("TestingWrite");
    if (!writeSheet) throw new Error("Sheet 'TestingWrite' NOT found");
    Logger.log("Write sheet found");
    
    writeSheet.clear();
    Logger.log("Cleared write sheet");

    const columns = data[0];
    Logger.log("Headers: " + JSON.stringify(columns));

    const emailIndex = columns.indexOf("Email");
    Logger.log("emailIndex = " + emailIndex);

    if (emailIndex === -1) throw new Error("NO 'Email' column found!");

    const emailCountMap = {};
    for (let i = 1; i < data.length; i++) {
      const email = data[i][emailIndex];
      if (email) {
        emailCountMap[email] = (emailCountMap[email] || 0) + 1;
      }
    }
    Logger.log("Counted emails: " + JSON.stringify(emailCountMap));

    const writeOutput = [["Email", "Occurrences"]];
    for (const email in emailCountMap) {
      writeOutput.push([email, emailCountMap[email]]);
    }
    Logger.log("Output rows: " + writeOutput.length);

    writeSheet
      .getRange(1, 1, writeOutput.length, 2)
      .setValues(writeOutput);

    Logger.log("DONE");

  } catch (err) {
    Logger.log("ERROR FOUND → " + err.stack);
    throw err;  // shows the real error instead of "unknown"
  }
}
