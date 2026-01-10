function calculateInitialValuesWTWS() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var controlSheet = ss.getSheetByName("Control");
  var publicoSheet = ss.getSheetByName("Público - Primera parte");
  var imagesSheet = ss.getSheetByName("Imágenes");

  // ===== DATOS =====
  var c3Value = controlSheet.getRange("C3").getValue();
  var c4Value = controlSheet.getRange("C4").getValue();

  publicoSheet.getRange("F3").setValue(1);
  publicoSheet.getRange("M3").setValue(c3Value * 3);
  publicoSheet.getRange("H32").setValue(c4Value * 2);

  // ===== IMAGEN DESDE URL (AJUSTE AUTOMÁTICO) =====
  var formula = imagesSheet.getRange("C4").getFormula();
  var imageUrl;
  if (formula.startsWith("=IMAGE(")) {
    // Extraer la URL de la fórmula =IMAGE("url")
    imageUrl = formula.substring(8, formula.length - 2);
  } else {
    // Si no es fórmula, asumir que es la URL directa
    imageUrl = imagesSheet.getRange("C4").getValue();
  }
  insertarImagenConFormula(publicoSheet, "B10:G28", imageUrl);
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

function drawRandomStrata() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var imagesSheet = ss.getSheetByName("Imágenes");
  var publicoSheet = ss.getSheetByName("Público - Primera parte");

  // Leer fórmulas de C6 a C10 y extraer URLs
  var urls = [];
  for (var i = 6; i <= 10; i++) {
    var formula = imagesSheet.getRange("C" + i).getFormula();
    var imageUrl;
    if (formula.startsWith("=IMAGE(")) {
      imageUrl = formula.substring(8, formula.length - 2);
    } else {
      imageUrl = imagesSheet.getRange("C" + i).getValue();
    }
    urls.push(imageUrl);
  }

  // Elegir una URL aleatoria
  var randomIndex = Math.floor(Math.random() * urls.length);
  var selectedUrl = urls[randomIndex];

  // Pintar la imagen en B10:G28
  insertarImagenConFormula(publicoSheet, "B10:G28", selectedUrl);
}
