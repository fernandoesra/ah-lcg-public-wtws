function calculateInitialValuesWTWS() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert(
    "¿Estás seguro de que quieres reiniciar los valores? Esta acción no se puede deshacer.",
    ui.ButtonSet.YES_NO
  );
  if (response != ui.Button.YES) {
    return;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var controlSheet = ss.getSheetByName("Control");
  var publicoSheet = ss.getSheetByName("EVENTO");
  var imagesSheet = ss.getSheetByName("Imágenes");
  var bossSheet = ss.getSheetByName("BOSS");

  // ===== DATOS =====
  // ===== REINICIAR CELDAS DE ORGANIZADORES =====
  // Escribe aquí el array de celdas a reiniciar (ejemplo: ["M10", "M13", "M16", "S10", "S13", "S16", ...])
  var organizerCells = [
    "M10",
    "M13",
    "M16", // Organizador 1
    "S10",
    "S13",
    "S16", // Organizador 2
    "M21",
    "M24",
    "M27", // Organizador 3
    "S21",
    "S24",
    "S27", // Organizador 4
  ];
  organizerCells.forEach(function (cell) {
    controlSheet.getRange(cell).setValue(0);
  });
  var c3Value = controlSheet.getRange("C3").getValue();
  var c4Value = controlSheet.getRange("C4").getValue();

  // ===== REINICIAR CELDAS DE EVENTO Y BOSS =====
  publicoSheet.getRange("F3").setValue(1);
  publicoSheet.getRange("M3").setValue(c3Value * 3);
  publicoSheet.getRange("H32").setValue(c4Value * 2);
  bossSheet.getRange("H32").setValue(c4Value * 10);
  bossSheet.getRange("K32").setValue(c4Value * 10);
  bossSheet.getRange("M3").setValue(c3Value * 3);

  // ===== Selección aleatoria de estratos =====
  // Leer los nombres de las 5 opciones en Imágenes!B6:B10
  var names = imagesSheet
    .getRange("B6:B10")
    .getValues()
    .map(function (row) {
      return row[0];
    });
  // Seleccionar 2 índices aleatorios y únicos
  var indices = [];
  while (indices.length < 2) {
    var idx = Math.floor(Math.random() * names.length);
    if (indices.indexOf(idx) === -1) indices.push(idx);
  }
  // Colocar los nombres en Control!C10 y Control!C11
  controlSheet.getRange("C10").setValue(names[indices[0]]);
  controlSheet.getRange("C11").setValue(names[indices[1]]);
  // Colocar solo la referencia de la celda de la imagen en F10 y F11 (ejemplo: C7)
  controlSheet.getRange("F10").setValue("C" + (6 + indices[0]));
  controlSheet.getRange("F11").setValue("C" + (6 + indices[1]));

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

  // ===== Selección aleatoria de complicaciones =====
  // Leer los nombres y valores de las 4 complicaciones en Imágenes!F5:F8 y G5:G8
  var complicacionNombres = imagesSheet
    .getRange("F5:F8")
    .getValues()
    .map(function (row) {
      return row[0];
    });
  var complicacionValores = imagesSheet
    .getRange("G5:G8")
    .getValues()
    .map(function (row, i) {
      return "G" + (5 + i);
    });
  // Crear array de índices y barajar
  var complicacionIndices = [0, 1, 2, 3];
  for (var i = complicacionIndices.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var temp = complicacionIndices[i];
    complicacionIndices[i] = complicacionIndices[j];
    complicacionIndices[j] = temp;
  }
  // Escribir nombres y valores aleatorizados en Control!B20:B23 y F20:F23
  for (var k = 0; k < 4; k++) {
    controlSheet
      .getRange("C" + (20 + k))
      .setValue(complicacionNombres[complicacionIndices[k]]);
    controlSheet
      .getRange("F" + (20 + k))
      .setValue(complicacionValores[complicacionIndices[k]]);
  }

  // ===== Añadir imagen de "mazo de complicaciones" en EVENTO!I10 =====
  var complicacionFormula = imagesSheet.getRange("G4").getFormula();
  var complicacionUrl;
  if (complicacionFormula.startsWith("=IMAGE(")) {
    complicacionUrl = complicacionFormula.substring(
      8,
      complicacionFormula.length - 2
    );
  } else {
    complicacionUrl = imagesSheet.getRange("G4").getValue();
  }
  publicoSheet.getRange("I10").setFormula('=IMAGE("' + complicacionUrl + '")');

  // ===== Reiniciar la X del estrato actual y borrar la de la complicación actual =====
  // Estratos
  controlSheet.getRange("H9:H12").setValue("");
  controlSheet.getRange("H9").setValue("X");
  // Actualizar color de fondo
  var green = "#d9ead3";
  var red = "#f4cccc";
  controlSheet.getRange("H9:H12").setBackground(red);
  controlSheet.getRange("H9").setBackground(green);
  // Complicaciones
  controlSheet.getRange("H20:H23").setValue("");
  controlSheet.getRange("H20:H23").setBackground(red);
}

function descend() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert(
    "¿Estás seguro de que quieres descender? Si te equivocas, luego podrás volver a ascender.",
    ui.ButtonSet.YES_NO
  );
  if (response != ui.Button.YES) {
    return;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var controlSheet = ss.getSheetByName("Control");
  var eventoSheet = ss.getSheetByName("EVENTO");
  var imagesSheet = ss.getSheetByName("Imágenes");

  // Buscar la fila actual (donde está la X en la columna H9:H12)
  var estratos = controlSheet.getRange("H9:H12").getValues();
  var currentRow = -1;
  for (var i = 0; i < estratos.length; i++) {
    if (estratos[i][0] === "X") {
      currentRow = i;
      break;
    }
  }
  if (currentRow === -1) {
    throw new Error(
      "No se encontró el estrato actual (X) en la columna 'Estrato actual'."
    );
  }
  if (currentRow === estratos.length - 1) {
    throw new Error(
      "Ya estás en el estrato más profundo. No puedes descender más."
    );
  }

  // Mover la X hacia abajo
  controlSheet.getRange("H" + (9 + currentRow)).setValue("");
  controlSheet.getRange("H" + (9 + currentRow + 1)).setValue("X");
  // Actualizar color de fondo
  var green = "#d9ead3";
  var white = "#f4cccc";
  controlSheet.getRange("H9:H12").setBackground(white);
  controlSheet.getRange("H" + (9 + currentRow + 1)).setBackground(green);

  // Obtener la celda de imagen correspondiente
  var valorCelda = controlSheet.getRange("F" + (9 + currentRow + 1)).getValue();
  if (
    !valorCelda ||
    typeof valorCelda !== "string" ||
    !/^C\d+$/.test(valorCelda)
  ) {
    throw new Error(
      "Referencia de imagen inválida en 'Valor (No tocar)': " + valorCelda
    );
  }
  var formula = imagesSheet.getRange(valorCelda).getFormula();
  var imageUrl;
  if (formula.startsWith("=IMAGE(")) {
    imageUrl = formula.substring(8, formula.length - 2);
  } else {
    imageUrl = imagesSheet.getRange(valorCelda).getValue();
  }
  insertarImagenConFormula(eventoSheet, "B10:G28", imageUrl);
  var deepCell = eventoSheet.getRange("F3");
  deepCell.setValue(deepCell.getValue() + 1);
}

function ascend() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert(
    "¿Estás seguro de que quieres ascender? Solo deberías ascender si te has equivocado y descendido en un momento que no era necesario.",
    ui.ButtonSet.YES_NO
  );
  if (response != ui.Button.YES) {
    return;
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var controlSheet = ss.getSheetByName("Control");
  var eventoSheet = ss.getSheetByName("EVENTO");
  var imagesSheet = ss.getSheetByName("Imágenes");

  // Buscar la fila actual (donde está la X en la columna H9:H12)
  var estratos = controlSheet.getRange("H9:H12").getValues();
  var currentRow = -1;
  for (var i = 0; i < estratos.length; i++) {
    if (estratos[i][0] === "X") {
      currentRow = i;
      break;
    }
  }
  if (currentRow === -1) {
    throw new Error(
      "No se encontró el estrato actual (X) en la columna 'Estrato actual'."
    );
  }
  if (currentRow === 0) {
    throw new Error(
      "Ya estás en el estrato más superficial. No puedes ascender más."
    );
  }

  // Mover la X hacia arriba
  controlSheet.getRange("H" + (9 + currentRow)).setValue("");
  controlSheet.getRange("H" + (9 + currentRow - 1)).setValue("X");
  // Actualizar color de fondo
  var green = "#d9ead3";
  var red = "#f4cccc";
  controlSheet.getRange("H9:H12").setBackground(red);
  controlSheet.getRange("H" + (9 + currentRow - 1)).setBackground(green);

  // Obtener la celda de imagen correspondiente
  var valorCelda = controlSheet.getRange("F" + (9 + currentRow - 1)).getValue();
  if (
    !valorCelda ||
    typeof valorCelda !== "string" ||
    !/^C\d+$/.test(valorCelda)
  ) {
    throw new Error(
      "Referencia de imagen inválida en 'Valor (No tocar)': " + valorCelda
    );
  }
  var formula = imagesSheet.getRange(valorCelda).getFormula();
  var imageUrl;
  if (formula.startsWith("=IMAGE(")) {
    imageUrl = formula.substring(8, formula.length - 2);
  } else {
    imageUrl = imagesSheet.getRange(valorCelda).getValue();
  }
  insertarImagenConFormula(eventoSheet, "B10:G28", imageUrl);
  var deepCell = eventoSheet.getRange("F3");
  deepCell.setValue(deepCell.getValue() - 1);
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

function drawNextComplication() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert(
    '¿Estás seguro de que quieres robar la siguiente complicación? Esta acción no se puede deshacer. Si te equivocas al robar complicación, puedes pulsar varias veces "Siguiente complicación" hasta robar la adecuada.',
    ui.ButtonSet.YES_NO
  );
  if (response != ui.Button.YES) {
    return;
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var controlSheet = ss.getSheetByName("Control");
  var eventoSheet = ss.getSheetByName("EVENTO");
  var imagesSheet = ss.getSheetByName("Imágenes");

  // Rango de complicaciones
  var compRange = controlSheet.getRange("H20:H23");
  var compValues = compRange.getValues();
  var currentRow = -1;
  for (var i = 0; i < compValues.length; i++) {
    if (compValues[i][0] === "X") {
      currentRow = i;
      break;
    }
  }

  // Limpiar todas las X y colores
  compRange.setValue("");
  var red = "#f4cccc";
  var green = "#d9ead3";
  compRange.setBackground(red);

  // Calcular siguiente complicación
  var nextRow = 0;
  if (currentRow === -1) {
    nextRow = 0; // Primera vez
  } else if (currentRow === compValues.length - 1) {
    nextRow = 0; // Si estaba en la última, vuelve a la primera
  } else {
    nextRow = currentRow + 1;
  }

  // Poner la X y el color verde
  controlSheet.getRange("H" + (20 + nextRow)).setValue("X");
  controlSheet.getRange("H" + (20 + nextRow)).setBackground(green);

  // Obtener la celda de imagen correspondiente
  var valorCelda = controlSheet.getRange("F" + (20 + nextRow)).getValue();
  if (
    !valorCelda ||
    typeof valorCelda !== "string" ||
    !/^G\d+$/.test(valorCelda)
  ) {
    throw new Error(
      "Referencia de imagen inválida en 'Valor (No tocar)': " + valorCelda
    );
  }
  var formula = imagesSheet.getRange(valorCelda).getFormula();
  var imageUrl;
  if (formula.startsWith("=IMAGE(")) {
    imageUrl = formula.substring(8, formula.length - 2);
  } else {
    imageUrl = imagesSheet.getRange(valorCelda).getValue();
  }
  // Pintar la imagen en EVENTO!I10
  eventoSheet.getRange("I10").setFormula('=IMAGE("' + imageUrl + '")');
}

function addHorrorToScenario(managerCell) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var controlSheet = ss.getSheetByName("Control");
  var eventoSheet = ss.getSheetByName("EVENTO");
  var cantidadCell = controlSheet.getRange(managerCell);
  var cantidad = Number(cantidadCell.getValue());
  if (isNaN(cantidad) || cantidad === 0) {
    return;
  }
  var horrorCell = eventoSheet.getRange("M3");
  var horrorActual = Number(horrorCell.getValue());
  // Obtener el valor máximo de horror (C3 * 3)
  var c3Value = Number(controlSheet.getRange("C3").getValue());
  var horrorMax = c3Value * 3;
  var cantidadRestante = cantidad;
  while (cantidadRestante > 0) {
    if (horrorActual - cantidadRestante >= 0) {
      horrorCell.setValue(horrorActual - cantidadRestante);
      cantidadRestante = 0;
    } else {
      // Restamos lo que queda, reiniciamos y seguimos restando el resto
      cantidadRestante = cantidadRestante - horrorActual;
      horrorCell.setValue(horrorMax);
      horrorActual = horrorMax;
    }
    horrorActual = Number(horrorCell.getValue());
  }
  cantidadCell.setValue(0);
}

function addHorrorToScenarioManager1() {
  var horrorForComplications = "M10";
  var cluesForAct = "M13";
  var damageForBoss = "M16";
  addHorrorToScenario(horrorForComplications);
}
function addHorrorToScenarioManager2() {
  var horrorForComplications = "M21";
  var cluesForAct = "M24";
  var damageForBoss = "M27";
  addHorrorToScenario(horrorForComplications);
}
