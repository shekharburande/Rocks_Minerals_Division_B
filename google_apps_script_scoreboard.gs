function doPost(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Scores")
    || SpreadsheetApp.getActiveSpreadsheet().insertSheet("Scores");
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "Timestamp", "Station", "Station Title", "Competitor",
      "Group/Div", "Score", "Total", "Accuracy (%)", "Time Used", "Client Submitted At"
    ]);
  }
  const data = JSON.parse(e.postData.contents);
  sheet.appendRow([
    new Date(),
    data.station || "",
    data.stationTitle || "",
    data.competitor || "",
    data.group || "",
    data.score ?? "",
    data.total ?? "",
    data.accuracy ?? "",
    data.timeUsed || "",
    data.submittedAt || ""
  ]);
  return ContentService
    .createTextOutput(JSON.stringify({ status: "ok" }))
    .setMimeType(ContentService.MimeType.JSON);
}
