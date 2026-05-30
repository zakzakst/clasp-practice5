const getSheetData = (
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
): Record<string, unknown>[] => {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    return [];
  }

  const headers = values[0].map((header) => String(header ?? ""));
  return values.slice(1).map((row) => {
    const record: Record<string, unknown> = {};
    headers.forEach((header, index) => {
      record[header] = row[index] ?? "";
    });
    return record;
  });
};

const buildSpreadsheetResponse = (
  spreadsheetId: string,
): Array<{ sheetName: string; data: Record<string, unknown>[] }> => {
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  return spreadsheet.getSheets().map((sheet) => ({
    sheetName: sheet.getName(),
    data: getSheetData(sheet),
  }));
};

const doGet = (): GoogleAppsScript.Content.TextOutput => {
  const spreadsheetId = process.env.SPREADSHEET_ID;
  if (!spreadsheetId) {
    return ContentService.createTextOutput(
      JSON.stringify({ error: "SPREADSHEET_ID is not configured." }),
    ).setMimeType(ContentService.MimeType.JSON);
  }

  const response = buildSpreadsheetResponse(spreadsheetId);
  return ContentService.createTextOutput(JSON.stringify(response)).setMimeType(
    ContentService.MimeType.JSON,
  );
};
