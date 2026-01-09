function calculateInitialValuesWTWS() {

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var controlSheet = ss.getSheetByName("Control");
  var publicoSheet = ss.getSheetByName("Público - Primera parte");

  // ===== DATOS =====
  var c3Value = controlSheet.getRange("C3").getValue();
  var c4Value = controlSheet.getRange("C4").getValue();

  publicoSheet.getRange("F3").setValue(1);
  publicoSheet.getRange("M3").setValue(c3Value * 3);
  publicoSheet.getRange("H32").setValue(c4Value * 2);

  // ===== IMAGEN DESDE URL (AJUSTE AUTOMÁTICO) =====
  insertarImagenConFormula(
    publicoSheet,
    "B10:G28",
    "https://i.imgur.com/sGR6OGr.jpeg"
  );
}

function insertarImagenConFormula(sheet, rangoDestino, imageUrl) {

  var range = sheet.getRange(rangoDestino);

  // Limpiar contenido previo
  range.clearContent();

  // Fusionar celdas si no lo están
  if (!range.isPartOfMerge()) {
    range.merge();
  }

  // ⚡ Fórmula simple sin modo 4
  var formula = '=IMAGE("' + imageUrl + '")';

  range.getCell(1, 1).setFormula(formula);
}
