/**
 * Prueba de cambio
 * Funció que s'executa automàticament quan s'obre la fulla de càlcul.
 * Genera els botons personalitzats al menú i assegura que les fulles d'escoles existeixen.
 */
function onOpen() {
  generarBotonsDocumentos();
  ensureSchoolSheetsExist(); // Assegura que les fulles de les escoles existeixen en obrir
}

/**
 * Genera els botons personalitzats al menú de la fulla de càlcul.
 */
function generarBotonsDocumentos() {
  var ui = SpreadsheetApp.getUi();

  // Submenú d'inscripcions - Ara amb l'opció de generar només els marcats
  var submenuInscripcions = ui.createMenu('Inscripcions')
    .addItem('Generar Inscripcions ✅', 'generarDocumentosCasalSeleccionados')
    .addItem('Control Documentació i Pagaments 🔄', 'processarInscripcionsExistents'); // Nova opció per processar existents

  // Submenú per a Llistes Oficials
  var submenuLlistesOficials = ui.createMenu('Llistes Oficials')
    .addItem('Llistat Oficial Infants 👦🏼', 'mostrarDialogLlistatOficial')
    .addItem('Llistat Oficial Monitors 🧑🏻', 'mostrarDialogLlistatOficialMonitors');

  // Submenú de llistes principal
  var submenuLlistes = ui.createMenu('Llistes')
    .addItem('Llistats assistència (serveis) 🎫', 'mostrarDialogLlistatPDF')
    .addItem('Llistats per a monitors 🧑‍ ', 'mostrarDialogLlistatMonitors')
    .addItem('Llistats Talles Samarretes 👕', 'mostrarDialogLlistatTallesSamarretes')
    .addSubMenu(submenuLlistesOficials);

  // Menú principal "Casal" amb els submenús
  ui.createMenu('Casal Estiu ☀️')
    .addSubMenu(submenuInscripcions)
    .addSubMenu(submenuLlistes)
    .addToUi();
}

/**
 * Funció que s'executa automàticament en l'enviament d'un formulari.
 * Copia les dades de la nova inscripció a les fulles d'escoles corresponents.
 * @param {Object} e L'objecte d'esdeveniment que conté informació sobre l'enviament del formulari.
 */
function onFormSubmit(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = e.range.getSheet();

  // Assegura't que l'esdeveniment prové de la fulla de respostes d'inscripcions
  if (sourceSheet.getName() !== "RespostesInscripcions") {
    Logger.log("onFormSubmit: L'esdeveniment no prové de la fulla 'RespostesInscripcions'.");
    return;
  }

  const rowData = e.range.getDisplayValues()[0]; // La nova fila de dades enviada
  const rowIndex = e.range.getRowIndex(); // L'índex de la fila de la nova entrada

  Logger.log(`onFormSubmit: Processant nova inscripció a la fila ${rowIndex}.`);
  appendRegistrationToSchoolSheet(rowData, rowIndex);
}

/**
 * Processa totes les inscripcions existents a la fulla "RespostesInscripcions"
 * i les copia a les fulles d'escola corresponents.
 */
function processarInscripcionsExistents() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("RespostesInscripcions");
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Error: No s'ha trobat la fulla 'RespostesInscripcions'.");
    return;
  }

  const dataRange = sheet.getDataRange();
  const allData = dataRange.getDisplayValues();

  if (allData.length <= 1) {
    SpreadsheetApp.getUi().alert("No hi ha inscripcions existents per processar (només capçalera o buit).");
    return;
  }

  let processedCount = 0; // Comptes les que s'han afegit o actualitzat
  let skippedCount = 0;    // Comptes les que s'han saltat (duplicats o errors)

  // Comença des de la segona fila (índex 1) per saltar la capçalera
  for (let i = 1; i < allData.length; i++) {
    const rowData = allData[i];
    const rowIndex = i + 1; // L'índex real de la fila a la fulla

    try {
      // Cridem la funció que ja s'encarrega de la lògica de còpia i comprovació de duplicats
      const wasAdded = appendRegistrationToSchoolSheet(rowData, rowIndex);
      if (wasAdded) {
        processedCount++;
      } else {
        skippedCount++; // Incrementem si no es va afegir (duplicat o casal no reconegut)
      }
    } catch (e) {
      Logger.log(`Error processant fila ${rowIndex}: ${e.message}`);
      skippedCount++; // També comptem com a saltat si hi ha un error inesperat
    }
  }

  SpreadsheetApp.getUi().alert(
    'Procés Completat',
    `S'han afegit ${processedCount} inscripcions noves. ${skippedCount} files han estat omeses (duplicats o casals no reconeguts).`,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}


function actualitzarGestorPreus(rowData, rowIndex) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetPreus = ss.getSheetByName("GestorPreus");

  if (!sheetPreus) {
    throw new Error("No s'ha trobat el full 'GestorPreus'.");
  }

  const nomInfant = String(rowData[2] || '').toUpperCase().trim();
  const cognomsInfant = String(rowData[3] || '').toUpperCase().trim();

  if (!nomInfant && !cognomsInfant) return false;

  // 👇 IMPORTANT: +1 perquè GestorPreus comença a fila 3
  const gestorRow = rowIndex + 1;

  sheetPreus.getRange(gestorRow, 2).setValue(nomInfant);
  sheetPreus.getRange(gestorRow, 1).setValue(cognomsInfant);

  return true;
}


/**
 * Assegura que les fulles d'escoles existeixen i tenen les capçaleres correctes.
 */
function ensureSchoolSheetsExist() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const headers = ["NOMS", "COGNOMS", "DATA NAIXEMENT", "CORREU ELECTRÒNIC", "DATA ENVIAMENT", "DOCUMENTACIÓ", "INSCRIPCIÓ", "DRETS D'IMATGE", "RECOLLIDA INFANTS", "TSS", "PREU INSCRIPCIÓ", "DESCOMPTES", "PREU COMPROVANT", "DATA PAGAMENT", "TIPUS PAGAMENT"];

  // Noms de les fulles actualitzats
  const schools = ["ArturMartorell", "Jungfrau"];

  schools.forEach(schoolName => {
    let sheet = ss.getSheetByName(schoolName);
    if (!sheet) {
      sheet = ss.insertSheet(schoolName);
      sheet.appendRow(headers);
      Logger.log(`Fulla '${schoolName}' creada amb capçaleres.`);
    } else {
      // Comprova si les capçaleres són correctes
      const existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
      if (JSON.stringify(existingHeaders) !== JSON.stringify(headers)) {
        // Si les capçaleres no coincideixen, esborra i recrea o notifica
        Logger.log(`AVÍS: Les capçaleres de la fulla '${schoolName}' no coincideixen. Si us plau, revisa-les manualment o esborra la fulla per recrear-la.`);
        // Opcional: sheet.clear().appendRow(headers); // Descomenta si vols que les recreï automàticament
      }
    }
  });
}

/**
 * Afegeix una nova inscripció a la fulla de l'escola corresponent, o l'actualitza si ja existeix.
 * Retorna true si s'ha afegit o actualitzat, false si s'ha saltat (casal no reconegut).
 * @param {Array} rowData Array de valors de la fila de la nova inscripció.
 * @param {number} rowIndex L'índex de la fila de la nova inscripció a "RespostesInscripcions".
 * @returns {boolean} True si la inscripció s'ha processat, false si s'ha saltat.
 */
function appendRegistrationToSchoolSheet(rowData, rowIndex) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetPreus = ss.getSheetByName("GestorPreus");

  if (!sheetPreus) {
    throw new Error("No s'ha trobat el full 'GestorPreus'.");
  }

  actualitzarGestorPreus(rowData, rowIndex);

  SpreadsheetApp.flush(); // força que GestorPreus recalculi fórmules
  const dataPreus = sheetPreus.getDataRange().getDisplayValues();

  const nomInfant = String(rowData[2] || '').toUpperCase().trim();
  const cognomsInfant = String(rowData[3] || '').toUpperCase().trim();
  const dataNaixement = String(rowData[5] || '').toUpperCase();
  const correuElectronic = String(rowData[1] || '').toUpperCase();

  let preuInscripcio = '';

  const gestorRow = rowIndex + 1;
  const gestorIndex = gestorRow - 1;

  if (dataPreus[gestorIndex]) {
   let preuRaw = String(dataPreus[gestorIndex][38] || '').trim();

   // Si el full ja mostra €, no el dupliquem
   if (preuRaw !== '') {
    preuInscripcio = preuRaw.includes('€') ? preuRaw : preuRaw + '€';
   }
  } 

  const casalComplet = String(rowData[19] || '').toUpperCase().trim();
  let targetSheetName = '';

  if (casalComplet.includes('ARTUR MARTORELL')) {
    targetSheetName = 'ArturMartorell';
  } else if (casalComplet.includes('JUNGFRAU')) {
    targetSheetName = 'Jungfrau';
  } else {
    Logger.log(`AVÍS: Casal '${casalComplet}' no reconegut per a la fila ${rowIndex}.`);
    return false;
  }

  const targetSheet = ss.getSheetByName(targetSheetName);
  if (!targetSheet) {
    Logger.log(`ERROR: La fulla de destí '${targetSheetName}' no existeix.`);
    return false;
  }

  const existingData = targetSheet.getDataRange().getValues();
  let existingRowIndex = -1;

  for (let i = 1; i < existingData.length; i++) {
    const existingNom = String(existingData[i][0] || '').toUpperCase().trim();
    const existingCognoms = String(existingData[i][1] || '').toUpperCase().trim();

    if (nomInfant === existingNom && cognomsInfant === existingCognoms) {
      existingRowIndex = i;
      break;
    }
  }

  if (existingRowIndex !== -1) {
    const rowToUpdate = existingRowIndex + 1;

    // Només actualitzem les columnes automàtiques
    targetSheet.getRange(rowToUpdate, 1).setValue(nomInfant);        // NOMS
    targetSheet.getRange(rowToUpdate, 2).setValue(cognomsInfant);    // COGNOMS
    targetSheet.getRange(rowToUpdate, 3).setValue(dataNaixement);    // DATA NAIXEMENT
    targetSheet.getRange(rowToUpdate, 4).setValue(correuElectronic); // CORREU ELECTRÒNIC
    targetSheet.getRange(rowToUpdate, 11).setValue(preuInscripcio);  // PREU INSCRIPCIÓ

    Logger.log(`Inscripció de l'infant ${nomInfant} ${cognomsInfant} actualitzada sense esborrar camps manuals.`);
  } else {
    const newRow = [
      nomInfant,
      cognomsInfant,
      dataNaixement,
      correuElectronic,
      '',
      '',
      '',
      '',
      '',
      '',
      preuInscripcio,
      '',
      '',
      ''
    ];

    targetSheet.appendRow(newRow);
    Logger.log(`Nova inscripció de l'infant ${nomInfant} ${cognomsInfant} afegida.`);
  }

  return true;
}


/**
 * Genera documents PDF d'inscripció per a les files amb la casella de verificació marcada.
 */
function generarDocumentosCasalSeleccionados() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("RespostesInscripcions");
  const data = sheet.getDataRange().getDisplayValues();

  const sheetPreus = ss.getSheetByName("GestorPreus");
  const dataPreus = sheetPreus.getDataRange().getDisplayValues(); 

  const docTemplateId = "1Hvz6qqs-17GXjXtu5o-g_xSjzF1O4xI06AIdrR7qs3A"; 
  const folderPDFs = DriveApp.getFolderById("1AI0AyCxXBjPVU7mo73s5ylviqgndqkku"); 

  const serveisMap = {
    "Acollida Matinal (7:45-9 h)": "AM",
    "Matí (9-13 h)": "M",
    "Acollida Migdia (13-14 h)": "AMJ",
    "Menjador de dilluns a dijous (13-15 h)": "MJ",
    "Tarda (15 -17 h)": "T",
    "Pícnic (divendres)": "P"
  };

  const setmanes = [
    { etiqueta: "Juny", confirmCol: 20, serveisCol: 21, preusStartCol: 2, preusEtiqueta: "Juny" },
    { etiqueta: "Jul1", confirmCol: 22, serveisCol: 23, preusStartCol: 8, preusEtiqueta: "J1" },
    { etiqueta: "Jul2", confirmCol: 24, serveisCol: 25, preusStartCol: 14, preusEtiqueta: "J2" },
    { etiqueta: "Jul3", confirmCol: 26, serveisCol: 27, preusStartCol: 20, preusEtiqueta: "J3" },
    { etiqueta: "Jul4", confirmCol: 28, serveisCol: 29, preusStartCol: 26, preusEtiqueta: "J4" },
    { etiqueta: "Jul5", confirmCol: 30, serveisCol: 31, preusStartCol: 32, preusEtiqueta: "J5" }
  ];

  const checkboxColIdx = 45;
  const pdfUrlColIdx = 46;
  const statusColIdx = 47;

  let processedCount = 0;
  let errorCount = 0;
  const errors = [];

  for (let i = 1; i < data.length; i++) {
    const fila = data[i];
    const rowIndex = i + 1;

    const checkboxCell = sheet.getRange(rowIndex, checkboxColIdx + 1);
    const isChecked = fila[checkboxColIdx];

    if (isChecked === true || isChecked === 'TRUE') {
      const pdfUrlCell = sheet.getRange(rowIndex, pdfUrlColIdx + 1);
      const statusCell = sheet.getRange(rowIndex, statusColIdx + 1);

      try {
        const nomInfant = String(fila[2] || '').toUpperCase();
        const cognomsInfant = String(fila[3] || '').toUpperCase();
        const dataNaixement = String(fila[5] || '').toUpperCase();
        const adreca = String(fila[6] || '').toUpperCase();
        const barri = String(fila[7] || '').toUpperCase();
        const poblacio = String(fila[8] || '').toUpperCase();
        const codiPostal = String(fila[9] || '').toUpperCase();
        const telefonDeContacte1 = String(fila[10] || '').toUpperCase();
        const telefonDeContacte2 = String(fila[11] || '').toUpperCase();
        const telefonDeContacte3 = String(fila[12] || '').toUpperCase();
        const escola = String(fila[13] || '').toUpperCase();
        const curs = String(fila[14] || '').toUpperCase();
        const alergia = String(fila[15] || '').toUpperCase();
        const medicaments = String(fila[16] || '').toUpperCase();
        const vacunacions = String(fila[17] || '').toUpperCase();
        const casal = String(fila[19] || '').toUpperCase();
        const observacions = String(fila[18] || '').toUpperCase();
        const observacionsServeis = String(fila[32] || '').toUpperCase();
        const nomTutorLegal = String(fila[35] || '').toUpperCase();
        const dniTutorLegal = String(fila[36] || '').toUpperCase();

        const fileName = `${nomInfant} ${cognomsInfant} - EL MICAQUER`;
        const pdfFileName = `${fileName} PDF`;

        const tempDocCopy = DriveApp.getFileById(docTemplateId).makeCopy(fileName);
        const doc = DocumentApp.openById(tempDocCopy.getId());
        const body = doc.getBody();

        // 👉 Afegir data i hora de generació
        const ara = new Date();
        const dataGeneracio = Utilities.formatDate(ara, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
        body.replaceText('{{DataGeneracio}}', dataGeneracio);

        // Substitucions habituals
        body.replaceText('{{NomInfant}}', nomInfant);
        body.replaceText('{{CognomsInfant}}', cognomsInfant);
        body.replaceText('{{DataNaixement}}', dataNaixement);
        body.replaceText('{{Adreça}}', adreca);
        body.replaceText('{{Barri}}', barri);
        body.replaceText('{{Poblacio}}', poblacio);
        body.replaceText('{{CodiPostal}}', codiPostal);
        body.replaceText('{{TelefonDeContacte1}}', telefonDeContacte1);
        body.replaceText('{{TelefonDeContacte2}}', telefonDeContacte2);
        body.replaceText('{{TelefonDeContacte3}}', telefonDeContacte3);
        body.replaceText('{{Escola}}', escola);
        body.replaceText('{{Curs}}', curs);
        body.replaceText('{{Alergia}}', alergia);
        body.replaceText('{{Medicaments}}', medicaments);
        body.replaceText('{{Vacunacions}}', vacunacions);
        body.replaceText('{{Casal}}', casal);
        body.replaceText('{{Observacions}}', observacions);
        body.replaceText('{{ObservacionsServeis}}', observacionsServeis);
        body.replaceText('{{NomTutorLegal}}', nomTutorLegal);
        body.replaceText('{{DNITutorLegal}}', dniTutorLegal);

        // Setmanes i serveis
        setmanes.forEach(setmana => {
          const rawConfirmat = fila[setmana.confirmCol];
          const confirmat = String(rawConfirmat || '').toLowerCase() === 'sí' || String(rawConfirmat || '').toLowerCase() === 'true';
          const rawServeis = fila[setmana.serveisCol];
          const serveis = String(rawServeis || '').split(',').map(s => s.trim());

          for (const serveiLabel in serveisMap) {
            const codiservei = serveisMap[serveiLabel];
            const etiqueta = `{{${setmana.etiqueta}_${codiservei}}}`;
            const isServiceIncluded = serveis.includes(serveiLabel);
            const valor = confirmat && isServiceIncluded ? "✔" : "";
            body.replaceText(etiqueta, valor);
          }

          const filaPreus = dataPreus[i + 1]; 
          if (filaPreus) {
            for (let p = 0; p < 6; p++) {
              const etiquetaPreu = `{{P${p + 1}${setmana.preusEtiqueta}}}`;
              let preuValor = filaPreus[setmana.preusStartCol + p];
              if (typeof preuValor === 'string') {
                  preuValor = preuValor.replace('€', '').replace(',', '.').trim();
              }
              preuValor = parseFloat(preuValor);
              if (isNaN(preuValor) || preuValor === null) preuValor = 0;
              body.replaceText(etiquetaPreu, `${preuValor}€`);
            }
          }
        });

        // Total
        const filaPreusTotal = dataPreus[i + 1]; 
        let total = filaPreusTotal ? filaPreusTotal[38] : null;
        if (typeof total === 'string') {
            total = total.replace('€', '').replace(',', '.').trim();
        }
        total = parseFloat(total);
        if (isNaN(total) || total === null) total = 0;
        body.replaceText('{{PT}}€', `${total}€`);

        // Altres respostes (checkboxos)
        for (let a = 0; a < 7; a++) {
          const etiqueta = `{{A${a}}}`;
          const resposta = fila[37 + a];
          const net = resposta
            ? resposta.toString().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim()
            : "";
          const valor = net === 'Si' ? '☑' : '☐';
          body.replaceText(etiqueta, valor);
        }

        doc.saveAndClose();

        const pdfBlob = tempDocCopy.getAs(MimeType.PDF).setName(pdfFileName);
        const existingPDFs = folderPDFs.getFilesByName(pdfFileName);
        if (existingPDFs.hasNext()) {
          const existingPDF = existingPDFs.next();
          existingPDF.setTrashed(true);
        }

        const pdfFile = folderPDFs.createFile(pdfBlob);
        const pdfUrl = `https://drive.google.com/file/d/${pdfFile.getId()}/view`;

        pdfUrlCell.setValue(pdfUrl);
        statusCell.setValue("PDF GENERAT");
        checkboxCell.setValue(false);

        tempDocCopy.setTrashed(true);
        processedCount++;

      } catch (e) {
        statusCell.setValue("ERROR");
        checkboxCell.setValue(false);
        errors.push(`Fila ${rowIndex}: ${e.message}`);
        errorCount++;
      }
    }
  }

  let message = `Procés completat! ${processedCount} PDFs generats/actualitzats.`;
  if (errorCount > 0) {
    message += ` S'han trobat ${errorCount} errors:\n${errors.join('\n')}`;
    SpreadsheetApp.getUi().alert('Procés amb Errors', message, SpreadsheetApp.getUi().ButtonSet.OK);
  } else {
    SpreadsheetApp.getUi().alert('Procés Completat', message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}


/**
 * Mostra un diàleg HTML per seleccionar la setmana i el casal per generar un llistat de serveis PDF.
 */
function mostrarDialogLlistatPDF() {
  const html = HtmlService.createHtmlOutputFromFile('DialogLlistat')
    .setWidth(450)
    .setHeight(320);
  SpreadsheetApp.getUi().showModalDialog(html, 'Generar Llistat PDF');
}

/**
 * Funció wrapper per cridar generarLlistatPDFPerSetmanaICasal i gestionar la resposta.
 * @param {string} setmana Etiqueta de la setmana (ex: "Juny", "Jul1").
 * @param {string} casal Nom del casal (ex: "ARTUR MARTORELL").
 * @returns {Object} Un objecte amb l'èxit i la URL del PDF o l'error.
 */
function generarLlistatPDF(setmana, casal) {
  try {
    const pdfFile = generarLlistatPDFPerSetmanaICasal(setmana, casal);
    const url = pdfFile.getUrl();
    return { success: true, url: url };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Genera un llistat PDF d'assistència per una setmana i un casal específics.
 * @param {string} setmanaEtiqueta Etiqueta de la setmana (ex: "Juny", "Jul1").
 * @param {string} casalBuscat Nom complet del casal (ex: "CASAL D'ESTIU ARTUR MARTORELL").
 * @returns {GoogleAppsScript.Drive.File} El fitxer PDF generat.
 */
function generarLlistatPDFPerSetmanaICasal(setmanaEtiqueta, casalBuscat) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("RespostesInscripcions");
  const data = sheet.getDataRange().getDisplayValues();

  const setmanes = [
    { etiqueta: "Juny", confirmCol: 20, serveisCol: 21 },
    { etiqueta: "Jul1", confirmCol: 22, serveisCol: 23 },
    { etiqueta: "Jul2", confirmCol: 24, serveisCol: 25 },
    { etiqueta: "Jul3", confirmCol: 26, serveisCol: 27 },
    { etiqueta: "Jul4", confirmCol: 28, serveisCol: 29 },
    { etiqueta: "Jul5", confirmCol: 30, serveisCol: 31 }
  ];

  const setmana = setmanes.find(s => s.etiqueta === setmanaEtiqueta);
  if (!setmana) throw new Error("Setmana no trobada: " + setmanaEtiqueta);

  const llistat = [];
  for (let i = 1; i < data.length; i++) {
    const fila = data[i];
    const casalFromSheet = String(fila[19] || '').toUpperCase(); // Obté el nom complet del casal de la fulla

    // Compara el nom complet del casal de la fulla amb el nom complet del casal buscat
    if (casalFromSheet.trim() !== String(casalBuscat || '').toUpperCase().trim()) continue;

    const confirmat = fila[setmana.confirmCol]?.toLowerCase() === 'sí';
    if (!confirmat) continue;

    const serveis = fila[setmana.serveisCol]?.split(',').map(s => s.trim()) || [];

    llistat.push({
      nom: String(fila[2] || '').toUpperCase(),
      cognoms: String(fila[3] || '').toUpperCase(),
      talla: String(fila[4] || '').toUpperCase(),
      curs: String(fila[14] || '').toUpperCase(),
      acollidaMatinal: serveis.includes("Acollida Matinal (7:45-9 h)") ? "✔" : "",
      mati: "✔",
      acollidaMigdia: serveis.includes("Acollida Migdia (13-14 h)") ? "✔" : "",
      menjador: serveis.includes("Menjador de dilluns a dijous (13-15 h)") ? "✔" : "",
      tarda: serveis.includes("Tarda (15 -17 h)") ? "✔" : "",
      picnic: serveis.includes("Pícnic (divendres)") ? "✔" : "",
      observacions: String(fila[32] || '').toUpperCase()
    });
  }

  llistat.sort((a, b) => a.cognoms.localeCompare(b.cognoms, 'ca'));

  if (llistat.length === 0) {
    throw new Error("No hi ha infants inscrits a la setmana i casal indicats.");
  }

  const templateId = "146IwwwAm3HKxFHw4vw0QG4hCY_RlLPNOncp27j4Jwhk"; // Podries considerar una plantilla diferent si el disseny és molt diferent
  const templateDoc = DriveApp.getFileById(templateId);
  const copyName = `LLISTAT SERVEIS ${String(setmanaEtiqueta || '').toUpperCase()} - ${String(casalBuscat || '').toUpperCase()}`;
  const docCopy = templateDoc.makeCopy(copyName);
  const doc = DocumentApp.openById(docCopy.getId());

  const body = doc.getBody();
  body.clear();

  const logoId = "1hP0OzlWLdqctQ1cMpgmyDwcdfv5GGQbE";
  const logo = DriveApp.getFileById(logoId).getBlob();
  const img = body.insertImage(0, logo);
  img.setWidth(100).setHeight(50);

  const logoParagraph = img.getParent().asParagraph();
  logoParagraph.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
  logoParagraph.setSpacingAfter(0);

  const titleParagraph = body.appendParagraph(`LLISTAT SERVEIS - ${String(casalBuscat || '').toUpperCase()} - SETMANA ${String(setmanaEtiqueta || '').toUpperCase()}`);
  titleParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  const titleText = titleParagraph.editAsText();
  titleText.setFontSize(18);
  titleText.setBold(true);

  titleParagraph.setSpacingBefore(0);
  titleParagraph.setSpacingAfter(5);

  const taula = body.appendTable();
  const headerRow = taula.appendTableRow();

  const caps = ["NOM", "COGNOMS", "TALLA", "CURS", "AM", "M", "AMJ", "MJ", "T", "P", "OBSERVACIONS"];
  const ampladesColumna = [100, 125, 50, 50, 30, 30, 40, 30, 30, 30, 270];

  caps.forEach((c, index) => {
    const cell = headerRow.appendTableCell(c);
    cell.setBackgroundColor("#4CAF50");
    cell.setForegroundColor("#FFFFFF");
    cell.setBold(true);
    const text = cell.editAsText();
    text.setFontSize(11);
    text.setBold(true);
    cell.setWidth(ampladesColumna[index]);
  });

  llistat.forEach((infant, i) => {
    const fila = taula.appendTableRow();
    const bgColor = (i % 2 === 0) ? "#f9f9f9" : "#FFFFFF";

    const valors = [
      infant.nom,
      infant.cognoms,
      infant.talla,
      infant.curs,
      infant.acollidaMatinal,
      infant.mati,
      infant.acollidaMigdia,
      infant.menjador,
      infant.tarda,
      infant.picnic,
      infant.observacions
    ];

    valors.forEach((text, colIndex) => {
      const cell = fila.appendTableCell(text.toString());
      cell.setBackgroundColor(bgColor);
      cell.setForegroundColor("#000000");
      const cellText = cell.editAsText();
      cellText.setFontSize(9);
      cellText.setBold(false);
    });
  });

  const llegenda = body.appendParagraph("LLEGENDA DE SERVEIS: " +
    "AM = ACOLLIDA MATINAL, " +
    "M = MATÍ, " +
    "AMJ = ACOLLIDA MIGDIA, " +
    "MJ = MENJADOR, " +
    "T = TARDA, " +
    "P = PÍCNIC");

  llegenda.setFontSize(7)
    .setItalic(true)
    .setAlignment(DocumentApp.HorizontalAlignment.LEFT);
  llegenda.setSpacingBefore(0);

  body.appendParagraph("\nTOTAL D'INFANTS INSCRITS: " + llistat.length)
    .setAlignment(DocumentApp.HorizontalAlignment.RIGHT)
    .setFontSize(10)
    .setBold(true)
    .setSpacingBefore(0);

  doc.saveAndClose();

  const pdfBlob = docCopy.getAs('application/pdf').setName(copyName + ".pdf");
  const carpetaPdf = DriveApp.getFolderById("1j66FrypKM9eqB0D03laXbUHEagR7n5Vd");

  const files = carpetaPdf.getFilesByName(pdfBlob.getName());
  if (files.hasNext()) {
    const existingFile = files.next();
    existingFile.setTrashed(true);
    Logger.log(`Llistat PDF existent "${pdfBlob.getName()}" eliminat.`);
  }

  const pdfFile = carpetaPdf.createFile(pdfBlob);
  docCopy.setTrashed(true);

  return pdfFile;
}

/**
 * Mostra un diàleg HTML per seleccionar la setmana i l'escola per generar un llistat oficial PDF.
 */
function mostrarDialogLlistatOficial() {
  const html = HtmlService.createHtmlOutputFromFile('DialogLlistatOficial')
    .setWidth(450)
    .setHeight(320);
  SpreadsheetApp.getUi().showModalDialog(html, 'Generar Llistat oficial PDF');
}

/**
 * Funció wrapper per cridar generarLlistatOficialPerSetmanaIEscola i gestionar la resposta.
 * @param {string} setmanaEtiqueta Etiqueta de la setmana (ex: "Juny", "Jul1").
 * @param {string} escolaBuscada Nom de l'escola (ex: "ARTUR MARTORELL").
 * @returns {Object} Un objecte amb l'èxit i la URL del PDF o l'error.
 */
function generarLlistatOficial(setmanaEtiqueta, escolaBuscada) {
  try {
    const pdfFile = generarLlistatOficialPerSetmanaIEscola(setmanaEtiqueta, escolaBuscada);
    const url = pdfFile.getUrl();
    return { success: true, url: url };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Genera un llistat PDF oficial per una setmana i una escola específiques.
 * Aquesta funció necessita una plantilla de document específica i lògica de filtrat.
 * @param {string} setmanaEtiqueta Etiqueta de la setmana (ex: "Juny", "Jul1").
 * @param {string} escolaBuscada Nom de l'escola (ex: "ARTUR MARTORELL").
 * @returns {GoogleAppsScript.Drive.File} El fitxer PDF generat.
 */
function generarLlistatOficialPerSetmanaIEscola(setmanaEtiqueta, escolaBuscada) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("RespostesInscripcions");

  if (!sheet) {
    throw new Error("No s'ha trobat el full 'RespostesInscripcions'.");
  }

  const data = sheet.getDataRange().getDisplayValues();

  const setmanes = [
    { etiqueta: "Juny", confirmCol: 20 },
    { etiqueta: "Jul1", confirmCol: 22 },
    { etiqueta: "Jul2", confirmCol: 24 },
    { etiqueta: "Jul3", confirmCol: 26 },
    { etiqueta: "Jul4", confirmCol: 28 },
    { etiqueta: "Jul5", confirmCol: 30 }
  ];

  const setmanaConfig = setmanes.find(s => s.etiqueta === setmanaEtiqueta);
  if (!setmanaConfig) {
    throw new Error("Setmana no trobada: " + setmanaEtiqueta);
  }

  const llistatInfants = [];

  for (let i = 1; i < data.length; i++) {
    const fila = data[i];
    const casalComplet = String(fila[19] || '').toUpperCase().trim();

    let schoolPartFromSheet = "";
    if (casalComplet.includes(' - ')) {
      schoolPartFromSheet = casalComplet.split(' - ')[0].trim();
    } else {
      schoolPartFromSheet = casalComplet;
    }

    const normalizedEscolaBuscada = String(escolaBuscada || '').toUpperCase().trim();
    if (schoolPartFromSheet !== normalizedEscolaBuscada) continue;

    const confirmat = String(fila[setmanaConfig.confirmCol] || '').toLowerCase().trim() === 'sí';
    if (!confirmat) continue;

    llistatInfants.push({
      nom: String(fila[2] || '').toUpperCase(),
      cognoms: String(fila[3] || '').toUpperCase(),
      naixement: String(fila[5] || '').toUpperCase(),
      adreca: String(fila[6] || '').toUpperCase(),
      poblacio: String(fila[8] || '').toUpperCase(),
      email: String(fila[1] || '').toUpperCase(),
      tel1: String(fila[10] || '').toUpperCase(),
      tel2: String(fila[11] || '').toUpperCase(),
      tel3: String(fila[12] || '').toUpperCase(),
      casal: casalComplet
    });
  }

  llistatInfants.sort((a, b) => a.cognoms.localeCompare(b.cognoms, 'ca'));

  if (llistatInfants.length === 0) {
    throw new Error("No hi ha infants inscrits per la setmana i escola seleccionades.");
  }

  const templateId = "146IwwwAm3HKxFHw4vw0QG4hCY_RlLPNOncp27j4Jwhk";
  const carpetaPdfId = "1j66FrypKM9eqB0D03laXbUHEagR7n5Vd";
  const logoId = "1hP0OzlWLdqctQ1cMpgmyDwcdfv5GGQbE";

  const templateDoc = DriveApp.getFileById(templateId);
  const carpeta = DriveApp.getFolderById(carpetaPdfId);

  const copyName = `LLISTAT OFICIAL ${String(setmanaEtiqueta || '').toUpperCase()} - ${String(escolaBuscada || '').toUpperCase()}`;

  const docCopy = templateDoc.makeCopy(copyName);
  const doc = DocumentApp.openById(docCopy.getId());
  const body = doc.getBody();

  body.clear();

  // Logo opcional
  try {
    const logo = DriveApp.getFileById(logoId).getBlob();
    const img = body.insertImage(0, logo);
    img.setWidth(100).setHeight(50);

    const logoParagraph = img.getParent().asParagraph();
    logoParagraph.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
    logoParagraph.setSpacingAfter(0);
  } catch (e) {
    Logger.log("AVÍS: No s'ha pogut inserir el logo. " + e.message);
  }

  const titleParagraph = body.appendParagraph(
    `LLISTAT OFICIAL - ${String(escolaBuscada || '').toUpperCase()} - SETMANA ${String(setmanaEtiqueta || '').toUpperCase()}`
  );

  titleParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  titleParagraph.editAsText().setFontSize(18).setBold(true);
  titleParagraph.setSpacingBefore(0);
  titleParagraph.setSpacingAfter(5);

  const taula = body.appendTable();

  const caps = [
    "NOM",
    "COGNOMS",
    "DATA NAIXEMENT",
    "ADREÇA",
    "POBLACIÓ",
    "CORREU ELECTRÒNIC",
    "TELÈFON 1",
    "TELÈFON 2",
    "TELÈFON 3",
    "CASAL"
  ];

  const amplades = [60, 100, 70, 90, 80, 100, 70, 70, 70, 100];

  const headerRow = taula.appendTableRow();

  caps.forEach((c, index) => {
    const cell = headerRow.appendTableCell(c);
    cell.setBackgroundColor("#4CAF50");
    cell.setForegroundColor("#FFFFFF");
    cell.editAsText().setFontSize(11).setBold(true);
    cell.setWidth(amplades[index]);
  });

  llistatInfants.forEach((infant, i) => {
    const fila = taula.appendTableRow();

    const valors = [
      infant.nom,
      infant.cognoms,
      infant.naixement,
      infant.adreca,
      infant.poblacio,
      infant.email,
      infant.tel1,
      infant.tel2,
      infant.tel3,
      infant.casal
    ];

    const bgColor = i % 2 === 0 ? "#f9f9f9" : "#FFFFFF";

    valors.forEach((valor, index) => {
      const cell = fila.appendTableCell(String(valor || ""));
      cell.setBackgroundColor(bgColor);
      cell.editAsText()
        .setFontSize(9)
        .setForegroundColor("#000000")
        .setBold(false);
      cell.setWidth(amplades[index]);
    });
  });

  body.appendParagraph(`\nTOTAL D'INFANTS: ${llistatInfants.length}`)
    .setAlignment(DocumentApp.HorizontalAlignment.RIGHT)
    .setFontSize(10)
    .setBold(true);

  doc.saveAndClose();

  const pdfBlob = docCopy.getAs(MimeType.PDF).setName(copyName + ".pdf");

  const files = carpeta.getFilesByName(pdfBlob.getName());
  while (files.hasNext()) {
    files.next().setTrashed(true);
  }

  const pdfFile = carpeta.createFile(pdfBlob);

  docCopy.setTrashed(true);

  return pdfFile;
}

// Helper per trobar l'índex inicial de la taula
function getTableStartIndex(docId, tableIndex) {
  const doc = Docs.Documents.get(docId);
  let idx = -1;
  let count = -1;
  for (let i = 0; i < doc.body.content.length; i++) {
    const element = doc.body.content[i];
    if (element.table) {
      count++;
      if (count === tableIndex) {
        idx = element.startIndex;
        break;
      }
    }
  }
  if (idx === -1) throw new Error("No s'ha trobat la taula");
  return idx;
}


/**
 * Mostra un diàleg HTML per seleccionar la setmana i el casal per generar un llistat de monitors PDF.
 */
function mostrarDialogLlistatMonitors() {
  const html = HtmlService.createHtmlOutputFromFile('DialogLlistatMonitors')
    .setWidth(450)
    .setHeight(320);
  SpreadsheetApp.getUi().showModalDialog(html, 'Generar Llistat per a Monitors');
}

/**
 * Funció wrapper per cridar generarLlistatMonitorsPerSetmanaICasal i gestionar la resposta.
 * @param {string} setmana Etiqueta de la setmana (ex: "Juny", "Jul1").
 * @param {string} casal Nom del casal (ex: "ARTUR MARTORELL").
 * @returns {Object} Un objecte amb l'èxit i la URL del PDF o l'error.
 */
function generarLlistatMonitors(setmanaEtiqueta, casalBuscat) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("RespostesInscripcions");
    const data = sheet.getDataRange().getDisplayValues();

    const setmanes = [
      { etiqueta: "Juny", confirmCol: 20 },
      { etiqueta: "Jul1", confirmCol: 22 },
      { etiqueta: "Jul2", confirmCol: 24 },
      { etiqueta: "Jul3", confirmCol: 26 },
      { etiqueta: "Jul4", confirmCol: 28 },
      { etiqueta: "Jul5", confirmCol: 30 }
    ];

    const setmana = setmanes.find(s => s.etiqueta === setmanaEtiqueta);
    if (!setmana) throw new Error("Setmana no trobada: " + setmanaEtiqueta);

    const llistat = [];
    for (let i = 1; i < data.length; i++) {
      const fila = data[i];
      const casalFromSheet = String(fila[19] || '').toUpperCase(); // Obté el nom complet del casal de la fulla

      // Compara el nom complet del casal de la fulla amb el nom complet del casal buscat
      if (casalFromSheet.trim() !== String(casalBuscat || '').toUpperCase().trim()) continue;

      const confirmat = fila[setmana.confirmCol]?.toLowerCase() === 'sí';
      if (!confirmat) continue;

      llistat.push({
        nom: String(fila[2] || '').toUpperCase(),
        cognoms: String(fila[3] || '').toUpperCase(),
        telefon1: String(fila[10] || '').toUpperCase(),
        alergia: String(fila[15] || 'Cap').toUpperCase(),
        medicaments: String(fila[16] || 'Cap').toUpperCase(),
        observacionsMonitors: String(fila[18] || '').toUpperCase()
      });
    }

    llistat.sort((a, b) => a.cognoms.localeCompare(b.cognoms, 'ca'));

    if (llistat.length === 0) {
      throw new Error("No hi han infants inscrits per la setmana y casal seleccionats.");
    }

    const templateId = "146IwwwAm3HKxFHw4vw0QG4hCY_RlLPNOncp27j4Jwhk"; // Podries considerar una plantilla diferent si el disseny és molt diferent
    const templateDoc = DriveApp.getFileById(templateId);
    const copyName = `LLISTAT MONITORS ${String(setmanaEtiqueta || '').toUpperCase()} - ${String(casalBuscat || '').toUpperCase()}`;
    const docCopy = templateDoc.makeCopy(copyName);
    const doc = DocumentApp.openById(docCopy.getId());

    const body = doc.getBody();
    body.clear();

    const logoId = "1hP0OzlWLdqctQ1cMpgmyDwcdfv5GGQbE";
    const logo = DriveApp.getFileById(logoId).getBlob();
    const img = body.insertImage(0, logo);
    img.setWidth(100).setHeight(50);

    const logoParagraph = img.getParent().asParagraph();
    logoParagraph.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
    logoParagraph.setSpacingAfter(0);

    const titleParagraph = body.appendParagraph(`LLISTAT PER A MONITORS: ${String(casalBuscat || '').toUpperCase()} - SETMANA ${String(setmanaEtiqueta || '').toUpperCase()}`);
    titleParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);

    const titleText = titleParagraph.editAsText();
    titleText.setFontSize(18);
    titleText.setBold(true);

    titleParagraph.setSpacingBefore(0);
    titleParagraph.setSpacingAfter(5);

    const taula = body.appendTable();
    const headerRow = taula.appendTableRow();

    const caps = ["NOM", "COGNOMS", "TELÈFON", "AL·LÈRGIES", "MEDICAMENTS", "OBSERVACIONS PER ALS MONITORS/ES"];

    const ampladesColumna = [80, 100, 70, 75, 80, 400];

    caps.forEach((c, index) => {
      const cell = headerRow.appendTableCell(c);
      cell.setBackgroundColor("#f54545");
      cell.setForegroundColor("#FFFFFF");
      cell.setBold(true);
      cell.editAsText().setFontSize(11);
      cell.setWidth(ampladesColumna[index]);
    });

    llistat.forEach((infant, i) => {
    const fila = taula.appendTableRow();
    const bgColor = (i % 2 === 0) ? "#f9f9f9" : "#FFFFFF";

    const valors = [
      infant.nom,
      infant.cognoms,
      infant.telefon1,
      infant.alergia,
      infant.medicaments,
      infant.observacionsMonitors
    ];

    valors.forEach((text, colIndex) => {
      const cell = fila.appendTableCell(text.toString());
      cell.setBackgroundColor(bgColor);
      cell.setForegroundColor("#000000");
      const cellText = cell.editAsText();
      cellText.setFontSize(9);
      cellText.setBold(false);
    });
  });

    body.appendParagraph(`\nTOTAL D'INFANTS INSCRITS: ${llistat.length}`)
      .setAlignment(DocumentApp.HorizontalAlignment.RIGHT)
      .setFontSize(10)
      .setBold(true);

    doc.saveAndClose();

    const pdfBlob = docCopy.getAs('application/pdf').setName(copyName + ".pdf");

    const carpetaPdf = DriveApp.getFolderById("1j66FrypKM9eqB0D03laXbUHEagR7n5Vd");
    const files = carpetaPdf.getFilesByName(pdfBlob.getName());
    if (files.hasNext()) {
      const existingFile = files.next();
      existingFile.setTrashed(true);
      Logger.log(`Llistat PDF existent "${pdfBlob.getName()}" eliminat.`);
    }

    const pdfFile = carpetaPdf.createFile(pdfBlob);
    docCopy.setTrashed(true);

    return { success: true, url: pdfFile.getUrl() };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Mostra un diàleg HTML per seleccionar l'escola per generar un llistat de talles de samarretes PDF.
 */
function mostrarDialogLlistatTallesSamarretes() {
  const html = HtmlService.createHtmlOutputFromFile('DialogLlistatTallesSamarretes')
    .setWidth(450)
    .setHeight(320); // Ajustat l'alçada per incloure el desplegable de setmana i casal
  SpreadsheetApp.getUi().showModalDialog(html, 'Generar Llistat de Talles de Samarretes');
}

/**
 * Funció wrapper per cridar generarLlistatTallesSamarretesPerSetmanaICasal i gestionar la resposta.
 * @param {string} setmana Etiqueta de la setmana (ex: "Juny", "Jul1").
 * @param {string} casal Nom del casal (ex: "ARTUR MARTORELL").
 * @returns {Object} Un objecte amb l'èxit i la URL del PDF o l'error.
 */
function generarLlistatTallesSamarretes(setmana, casal) {
  try {
    const pdfFile = generarLlistatTallesSamarretesPerSetmanaICasal(setmana, casal);
    const url = pdfFile.getUrl();
    return { success: true, url: url };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/**
 * Genera un llistat PDF de talles de samarretes per una setmana i un casal específics.
 * @param {string} setmanaEtiqueta Etiqueta de la setmana (ex: "Juny", "Jul1").
 * @param {string} casalBuscat Nom complet del casal (ex: "CASAL D'ESTIU ARTUR MARTORELL").
 * @returns {GoogleAppsScript.Drive.File} El fitxer PDF generat.
 */
function generarLlistatTallesSamarretesPerSetmanaICasal(setmanaEtiqueta, casalBuscat) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("RespostesInscripcions");
  const data = sheet.getDataRange().getDisplayValues();

  const setmanes = [
    { etiqueta: "Juny", confirmCol: 20 },
    { etiqueta: "Jul1", confirmCol: 22 },
    { etiqueta: "Jul2", confirmCol: 24 },
    { etiqueta: "Jul3", confirmCol: 26 },
    { etiqueta: "Jul4", confirmCol: 28 },
    { etiqueta: "Jul5", confirmCol: 30 }
  ];

  const setmana = setmanes.find(s => s.etiqueta === setmanaEtiqueta);
  if (!setmana) throw new Error("Setmana no trobada: " + setmanaEtiqueta);

  const tallesMap = {}; // Per comptar les talles

  for (let i = 1; i < data.length; i++) {
    const fila = data[i];
    const casalFromSheet = String(fila[19] || '').toUpperCase(); // Obté el nom complet del casal de la fulla

    // Compara el nom complet del casal de la fulla amb el nom complet del casal buscat
    if (casalFromSheet.trim() !== String(casalBuscat || '').toUpperCase().trim()) continue;

    const confirmat = fila[setmana.confirmCol]?.toLowerCase() === 'sí';
    if (!confirmat) continue;

    const tallaSamarreta = String(fila[4] || '').toUpperCase().trim(); // Columna de la talla de samarreta (E) - He ajustat l'índex per coincidir amb la vostra nova funció.

    if (tallaSamarreta) {
      tallesMap[tallaSamarreta] = (tallesMap[tallaSamarreta] || 0) + 1;
    }
  }

  const tallesOrdenades = Object.keys(tallesMap).sort((a, b) => {
    // Ordre personalitzat per a les talles
    const ordre = ['4', '6', '8', '10', '12', 'S', 'M', 'L', 'XL', 'XXL'];
    const indexA = ordre.indexOf(a);
    const indexB = ordre.indexOf(b);
    if (indexA === -1 && indexB === -1) return a.localeCompare(b); // Si no estan a l'ordre, ordena alfabèticament
    if (indexA === -1) return 1; // A va al final
    if (indexB === -1) return -1; // B va al final
    return indexA - indexB;
  });

  if (tallesOrdenades.length === 0) {
    throw new Error("No s'han trobat talles de samarretes per a la setmana i casal indicats.");
  }

  const templateId = "1vixJYstY3gLao8528KPp0X1IaJLHcVl3eXdCfjODv38"; // ID de la plantilla de Google Docs per talles samarretes
  const templateDoc = DriveApp.getFileById(templateId);
  const copyName = `LLISTAT SAMARRETES ${String(setmanaEtiqueta || '').toUpperCase()} - ${String(casalBuscat || '').toUpperCase()}`;
  const docCopy = templateDoc.makeCopy(copyName);
  const doc = DocumentApp.openById(docCopy.getId());

  const body = doc.getBody();
  body.clear();

  const logoId = "1hP0OzlWLdqctQ1cMpgmyDwcdfv5GGQbE";
  const logo = DriveApp.getFileById(logoId).getBlob();
  const img = body.insertImage(0, logo);
  img.setWidth(100).setHeight(50);

  const logoParagraph = img.getParent().asParagraph();
  logoParagraph.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
  logoParagraph.setSpacingAfter(0);

  const titleParagraph = body.appendParagraph(`SAMARRETES: ${String(casalBuscat || '').toUpperCase()} - SETMANA ${String(setmanaEtiqueta || '').toUpperCase()}`);
  titleParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  const titleText = titleParagraph.editAsText();
  titleText.setFontSize(18);
  titleText.setBold(true);

  titleParagraph.setSpacingBefore(0);
  titleParagraph.setSpacingAfter(5);

  const tableParagraph = body.appendParagraph('');
  tableParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  body.setMarginLeft(120);
body.setMarginRight(120);

const taula = body.appendTable();

  const headerRow = taula.appendTableRow();

  const caps = ["TALLA", "QUANTITAT"]; // Caps per a la taula de talles
  const ampladesColumna = [120, 150]; // Amplades ajustades per a talles i quantitat

  caps.forEach((c, index) => {
  const cell = headerRow.appendTableCell(c);
  cell.setBackgroundColor("#8e44ad");
  cell.setForegroundColor("#FFFFFF");
  cell.editAsText().setFontSize(11).setBold(true);
  cell.setWidth(ampladesColumna[index]);
});

  tallesOrdenades.forEach((talla, i) => {
    const fila = taula.appendTableRow();
    const bgColor = (i % 2 === 0) ? "#f9f9f9" : "#FFFFFF";

    const valors = [
      talla,
      tallesMap[talla].toString() // La quantitat de samarretes per a aquesta talla
    ];

    valors.forEach((text, colIndex) => {
  const cell = fila.appendTableCell(String(text || ""));
  cell.setBackgroundColor(bgColor);
  cell.setForegroundColor("#000000");
  cell.editAsText().setFontSize(9).setBold(false);
});
  });

  body.appendParagraph(`\nTOTAL DE SAMARRETES: ${Object.values(tallesMap).reduce((sum, current) => sum + current, 0)}`)
    .setAlignment(DocumentApp.HorizontalAlignment.RIGHT)
    .setFontSize(10)
    .setBold(true);

  doc.saveAndClose();

  const pdfBlob = docCopy.getAs('application/pdf').setName(copyName + ".pdf");

  const carpetaPdf = DriveApp.getFolderById("1j66FrypKM9eqB0D03laXbUHEagR7n5Vd");
  const files = carpetaPdf.getFilesByName(pdfBlob.getName());
  if (files.hasNext()) {
    const existingFile = files.next();
    existingFile.setTrashed(true);
    Logger.log(`Llistat PDF existent "${pdfBlob.getName()}" eliminat.`);
  }

  const pdfFile = carpetaPdf.createFile(pdfBlob);
  docCopy.setTrashed(true);

  return pdfFile;
}

/**
 * Funció auxiliar per obtenir les dades completes dels monitors d'una setmana i escola.
 * Llegeix del full "Monitors/es" i filtra per setmana i escola.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss - L'objecte Spreadsheet.
 * @param {string} setmanaEtiqueta - L'etiqueta de la setmana (ex: "Juny", "Jul1").
 * @param {string} escolaBuscada - El nom de l'escola a buscar (nom de l'escola, no el casal complet).
 * @returns {Array<object>} - Un array amb els objectes de monitors amb les seves dades.
 */
function getMonitorsDataByWeekAndSchool(ss, setmanaEtiqueta, escolaBuscada) {
  const monitorsSheet = ss.getSheetByName("Monitors/es");
  if (!monitorsSheet) {
    Logger.log("Error: No s'ha trobat la pestanya 'Monitors/es'.");
    return []; // Retorna un array buit en cas d'error
  }
  const monitorsData = monitorsSheet.getDataRange().getDisplayValues();

  const setmanaMonitorCols = {
    "Juny": { confirmCol: 7, schoolCol: 8 },
    "Jul1": { confirmCol: 9, schoolCol: 10 },
    "Jul2": { confirmCol: 11, schoolCol: 12 },
    "Jul3": { confirmCol: 13, schoolCol: 14 },
    "Jul4": { confirmCol: 15, schoolCol: 16 },
    "Jul5": { confirmCol: 17, schoolCol: 18 }
  };

  const config = setmanaMonitorCols[setmanaEtiqueta];
  if (!config) {
    Logger.log(`Error: Configuració de setmana no trobada per a monitors: ${setmanaEtiqueta}`);
    return [];
  }

  const monitorsPerSetmanaIEscola = [];
  for (let i = 1; i < monitorsData.length; i++) { // Comença des de la segona fila (índex 1) per saltar la capçalera
    const monitorFila = monitorsData[i];
    const confirmacioMonitor = monitorFila[config.confirmCol];
    const casalCompletMonitor = String(monitorFila[config.schoolCol] || '').toUpperCase().trim(); // Nom complet del casal

    const isConfirmed = String(confirmacioMonitor).toUpperCase() === 'TRUE' || String(confirmacioMonitor).toLowerCase() === 'sí' || confirmacioMonitor === true;

    // Extreu només la part de l'escola del nom complet del casal
    let schoolPartFromMonitorSheet = "";
    if (casalCompletMonitor.includes(' - ')) {
      schoolPartFromMonitorSheet = casalCompletMonitor.split(' - ')[0].trim();
    } else {
      schoolPartFromMonitorSheet = casalCompletMonitor; // Si no hi ha guió, assumeix que ja és només l'escola
    }

    const normalizedEscolaBuscada = String(escolaBuscada || '').toUpperCase().trim();

    // Compara la part de l'escola amb el nom de l'escola buscat
    if (isConfirmed && schoolPartFromMonitorSheet === normalizedEscolaBuscada) {
      monitorsPerSetmanaIEscola.push({
        rm: String(monitorFila[19] || '').toUpperCase(),
        nom: String(monitorFila[0] || '').toUpperCase(),
        cognoms: String(monitorFila[1] || '').toUpperCase(),
        dataNaixement: String(monitorFila[2] || '').toUpperCase(),
        adreca: String(monitorFila[3] || '').toUpperCase(),
        poblacio: String(monitorFila[4] || '').toUpperCase(),
        correu: String(monitorFila[5] || '').toUpperCase(),
        telefon: String(monitorFila[6] || '').toUpperCase(),
        casal: casalCompletMonitor // Mantenim el nom complet del casal per a la visualització
      });
    }
  }
  return monitorsPerSetmanaIEscola.sort((a, b) => a.cognoms.localeCompare(b.cognoms, 'ca'));
}


// ====================================================================
// FUNCIONS PER OBTENIR NOMS PER ALS DESPLEGABLES DELS DIÀLEGS HTML
// ====================================================================

/**
 * Obté la llista de noms complets de casals del full "RespostesInscripcions".
 * S'utilitza per popular els desplegables on es necessita el nom complet.
 * @returns {Array<string>} Un array amb els noms complets únics dels casals.
 */
function getUniqueFullCasalNames() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("RespostesInscripcions");
  if (!sheet) {
    Logger.log("Error: No s'ha trobat la pestanya 'RespostesInscripcions'.");
    return ["Error: Full 'RespostesInscripcions' no trobat"];
  }

  const data = sheet.getDataRange().getDisplayValues();
  const casalNamesSet = new Set();

  // La columna del casal és la 19 (índex 19)
  for (let i = 1; i < data.length; i++) { // Comença des de la segona fila (índex 1) per saltar la capçalera
    const casalComplet = String(data[i][19] || '').toUpperCase().trim();
    if (casalComplet !== '') {
      casalNamesSet.add(casalComplet);
    }
  }
  const casalNames = Array.from(casalNamesSet).sort();
  // Si no hi ha casals, afegir els casals predefinits amb el format complet
  if (casalNames.length === 0) {
    return ["ESCOLA ARTUR MARTORELL - CASAL D'ESTIU 2024", "ESCOLA JUNGFRAU - CASAL D'ESTIU 2024"]; // Exemples
  }
  return casalNames;
}

/**
 * Obté la llista de noms d'escoles úniques del full "RespostesInscripcions".
 * S'utilitza per popular els desplegables on només es necessita el nom de l'escola.
 * @returns {Array<string>} Un array amb els noms únics de les escoles.
 */
function getUniqueSchoolNames() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("RespostesInscripcions");
  if (!sheet) {
    Logger.log("Error: No s'ha trobat la pestanya 'RespostesInscripcions'.");
    return ["Error: Full 'RespostesInscripcions' no trobat"];
  }

  const data = sheet.getDataRange().getDisplayValues();
  const schoolNamesSet = new Set();

  // La columna del casal és la 19 (índex 19)
  for (let i = 1; i < data.length; i++) { // Comença des de la segona fila (índex 1) per saltar la capçalera
    const casalComplet = String(data[i][19] || '').toUpperCase().trim();
    if (casalComplet.includes(' - ')) {
      const escola = casalComplet.split(' - ')[0].trim();
      if (escola !== '') {
        schoolNamesSet.add(escola);
      }
    } else if (casalComplet !== '') {
      // Si no hi ha guió, assumeix que el camp ja és només el nom de l'escola
      schoolNamesSet.add(casalComplet);
    }
  }
  const schoolNames = Array.from(schoolNamesSet).sort();
  // Si no hi ha escoles, afegir les escoles predefinides
  if (schoolNames.length === 0) {
    return ["ESCOLA ARTUR MARTORELL", "ESCOLA JUNGFRAU"];
  }
  return schoolNames;
}


/**
 * Mostra un diàleg HTML per seleccionar la setmana i l'escola per generar un llistat oficial de monitors PDF.
 */
function mostrarDialogLlistatOficialMonitors() {
  const html = HtmlService.createHtmlOutputFromFile('DialogLlistatOficialMonitors')
    .setWidth(450)
    .setHeight(320);
  SpreadsheetApp.getUi().showModalDialog(html, 'Generar Llistat Oficial de Monitors');
}

/**
 * Genera un llistat oficial de monitors en format PDF per a una setmana i escola específiques.
 * @param {string} setmanaEtiqueta - L'etiqueta de la setmana (ex: "Juny", "Jul1").
 * @param {string} escolaBuscada - El nom de l'escola a buscar (nom de l'escola, no el casal complet).
 * @returns {object} Un objecte amb l'estat d'èxit i, si és exitós, la URL del PDF, o un missatge d'error.
 */
function generarLlistatOficialMonitors(setmanaEtiqueta, escolaBuscada) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const llistatMonitors = getMonitorsDataByWeekAndSchool(ss, setmanaEtiqueta, escolaBuscada);

    if (llistatMonitors.length === 0) {
      throw new Error("No hi ha monitors assignats per la setmana i escola seleccionades.");
    }

    const templateId = "146IwwwAm3HKxFHw4vw0QG4hCY_RlLPNOncp27j4Jwhk";
    const carpetaPdfId = "1j66FrypKM9eqB0D03laXbUHEagR7n5Vd";
    const logoId = "1hP0OzlWLdqctQ1cMpgmyDwcdfv5GGQbE";

    const templateDoc = DriveApp.getFileById(templateId);
    const carpeta = DriveApp.getFolderById(carpetaPdfId);

    const copyName = `LLISTAT OFICIAL MONITORS ${String(setmanaEtiqueta || '').toUpperCase()} - ${String(escolaBuscada || '').toUpperCase()}`;
    const docCopy = templateDoc.makeCopy(copyName);
    const doc = DocumentApp.openById(docCopy.getId());
    const body = doc.getBody();

    body.clear();

    // Logo opcional
    try {
      const logo = DriveApp.getFileById(logoId).getBlob();
      const img = body.insertImage(0, logo);
      img.setWidth(100).setHeight(50);

      const logoParagraph = img.getParent().asParagraph();
      logoParagraph.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
      logoParagraph.setSpacingAfter(0);
    } catch (e) {
      Logger.log("AVÍS: No s'ha pogut inserir el logo. " + e.message);
    }

    const titleParagraph = body.appendParagraph(
      `LLISTAT OFICIAL DE MONITORS/ES - ${String(escolaBuscada || '').toUpperCase()} - SETMANA ${String(setmanaEtiqueta || '').toUpperCase()}`
    );

    titleParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    titleParagraph.editAsText().setFontSize(18).setBold(true);
    titleParagraph.setSpacingBefore(0);
    titleParagraph.setSpacingAfter(5);

    const taula = body.appendTable();

    const caps = [
      "R/M",
      "NOM",
      "COGNOMS",
      "DATA NAIXEMENT",
      "ADREÇA",
      "POBLACIÓ",
      "CORREU ELECTRÒNIC",
      "TELÈFON",
      "CASAL"
    ];

    const amplades = [30, 70, 100, 70, 120, 80, 150, 80, 100];

    // Capçalera
    const headerRow = taula.appendTableRow();

    caps.forEach((c, index) => {
      const cell = headerRow.appendTableCell(c);
      cell.setBackgroundColor("#4CAF50");
      cell.setForegroundColor("#FFFFFF");
      cell.editAsText().setFontSize(11).setBold(true);
      cell.setWidth(amplades[index]);
    });

    // Dades dels monitors
    llistatMonitors.forEach((monitor, i) => {
      const fila = taula.appendTableRow();

      const valors = [
        monitor.rm,
        monitor.nom,
        monitor.cognoms,
        monitor.dataNaixement,
        monitor.adreca,
        monitor.poblacio,
        monitor.correu,
        monitor.telefon,
        monitor.casal
      ];

      const bgColor = i % 2 === 0 ? "#f9f9f9" : "#FFFFFF";

      valors.forEach((valor, index) => {
        const cell = fila.appendTableCell(String(valor || ""));
        cell.setBackgroundColor(bgColor);
        cell.editAsText()
          .setFontSize(9)
          .setForegroundColor("#000000")
          .setBold(false);
        cell.setWidth(amplades[index]);
      });
    });

    body.appendParagraph(`\nTOTAL DE MONITORS/ES: ${llistatMonitors.length}`)
      .setAlignment(DocumentApp.HorizontalAlignment.RIGHT)
      .setFontSize(10)
      .setBold(true);

    doc.saveAndClose();

    const pdfBlob = docCopy.getAs(MimeType.PDF).setName(copyName + ".pdf");

    const files = carpeta.getFilesByName(pdfBlob.getName());
    while (files.hasNext()) {
      files.next().setTrashed(true);
    }

    const pdfFile = carpeta.createFile(pdfBlob);

    docCopy.setTrashed(true);

    return { success: true, url: pdfFile.getUrl() };

  } catch (e) {
    Logger.log(`Error en generarLlistatOficialMonitors: ${e.message}`);
    return { success: false, error: e.message };
  }
}

// Helper per trobar l'índex inicial de la taula
function getTableStartIndex(docId, tableIndex) {
  const doc = Docs.Documents.get(docId);
  let idx = -1;
  let count = -1;
  for (let i = 0; i < doc.body.content.length; i++) {
    const element = doc.body.content[i];
    if (element.table) {
      count++;
      if (count === tableIndex) {
        idx = element.startIndex;
        break;
      }
    }
  }
  if (idx === -1) throw new Error("No s'ha trobat la taula");
  return idx;
}
