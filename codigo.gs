/*************** CONFIGURACIÓN ***************/
const RESP_SSID = "1d-wFjVpbfKi7jY4XfaiJ-bRbZXo94ZLzT_ko3HCpCVM";
const RESP_SHEET_ID = 177453050; 

// === CAMBIO IMPORTANTE: SEPARAMOS LAS PESTAÑAS ===
const SHEET_DATOS_NOMINA = "CAT_CIUDADES_NOMINASOL"; // De aquí saca CP, Provincia, etc.
const SHEET_EMAILS_AVISO = "ciudades";               // De aquí saca los emails para avisar

const VALIDACION_SHEET = "validacion_datos";

// ID de la Unidad Compartida
const ROOT_DRIVE_FOLDER_ID = "0APwyMrIG-3zWUk9PVA";

// Estructura de carpetas a crear
const ESTRUCTURA_CARPETAS = {
  'Alta': [],
  'Contrato': [],
  'Nóminas': [],
  'Carta vacaciones': [],
  'Carta dotación': [],
  'Carta méritos': [],
  'Amonestación': [],
  'Documentación': [
    'Doc. Identidad',
    'Cert. Seguridad Social',
    'Certificado Bancario'
  ],
  'Incapacidades': [],
};

// Destino Contratación
const DEST_CONTRATACION_SSID = "1Q0s1ytfXVmpWDa0ocuIrXoyk1dtTGAQc_Fx_DbGTiyE";

/*************** COLUMNAS CLAVE ***************/
const H_TS       = "Marca temporal";
const H_EMAIL    = "Dirección de correo electrónico";
const H_CIUDAD   = "Cuidad"; 
const H_NOMBRE   = "Nombre  completo";
const H_APELLIDO = "Apellidos completos";
const H_DOC      = "Documento de Identidad";
const H_NAC      = "Fecha de Nacimiento";
const H_DIR      = "Dirección de residencia";
const H_TEL      = "Numero de teléfono móvil";
const H_EMAIL_NOTIF = "Email para recibir notificación "; 

// uploads / links
const H_DNI_ANV  = "Sube foto de tu DNI / NIE  (anverso)";
const H_DNI_REV  = "Sube foto de DNI / NIE (reverso)";
const H_TITULAR  = "titularidad bancaria";
const H_RES_NSS  = "asignación";
const H_DISC_RES = "resolución de discapacidad";
const H_DISC_Q = "Discapacidad reconocido";
const H_NIVEL    = "Nivel formativo";

// estatus
const H_ESTATUS_RRHH = "Estatus RRHH";
const H_ESTATUS_OP   = "Eststus OP";

// Validaciones
const VALID_DOC_HEADER = "Documento de Identidad";
const COL_AK = 37;
const COL_AP = 42;
const COL_AQ = 43;

/*************** WEBAPP ENTRY ***************/
function doGet(e) {
  const t = HtmlService.createTemplateFromFile("Index");
  t.prefillRow = (e && e.parameter && e.parameter.row) ? Number(e.parameter.row) : 0;

  return t.evaluate()
    .setTitle("Nachito Contratador")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/*************** FUNCIONES DRIVE ***************/

function getOrCreateFolder_(parentFolder, folderName) {
  const folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  } else {
    return parentFolder.createFolder(folderName);
  }
}

function createRiderFolderStructure_(ciudad, folderName) {
  if (!folderName) return null; 

  const root = DriveApp.getFolderById(ROOT_DRIVE_FOLDER_ID);
  
  // 1. Buscar carpeta CIUDAD (ERROR SI NO EXISTE)
  const cityFolders = root.getFoldersByName(ciudad);
  if (!cityFolders.hasNext()) {
    throw new Error(`No existe carpeta Raiz en Empleados /${ciudad} para crear estructura`);
  }
  const cityFolder = cityFolders.next();

  // 2. Buscar/Crear RIDER
  const riderFolder = getOrCreateFolder_(cityFolder, folderName);

  // 3. Crear estructura
  for (const [mainKey, subArray] of Object.entries(ESTRUCTURA_CARPETAS)) {
    const mainSub = getOrCreateFolder_(riderFolder, mainKey);
    if (Array.isArray(subArray) && subArray.length > 0) {
      subArray.forEach(subName => {
        getOrCreateFolder_(mainSub, subName);
      });
    }
  }

  return riderFolder;
}

/*************** GESTIÓN DE ARCHIVOS ***************/

function extractIdFromUrl_(url) {
  if (!url) return null;
  const match = String(url).match(/[-\w]{25,}/); 
  return match ? match[0] : null;
}

function copyFileToFolder_(url, targetFolder) {
  const id = extractIdFromUrl_(url);
  if (!id) return;
  try {
    const file = DriveApp.getFileById(id);
    file.makeCopy(file.getName(), targetFolder);
  } catch (e) {
    Logger.log("⚠️ Error copiando archivo: " + e.message);
  }
}

function organizarDocumentacion_(riderFolder, v) {
  const docIter = riderFolder.getFoldersByName("Documentación");
  if (!docIter.hasNext()) return; 
  const docFolder = docIter.next();

  const dniIter = docFolder.getFoldersByName("Doc. Identidad");
  if (dniIter.hasNext()) {
    const target = dniIter.next();
    copyFileToFolder_(v["DNI anverso (link)"], target);
    copyFileToFolder_(v["DNI reverso (link)"], target);
  }

  const nssIter = docFolder.getFoldersByName("Cert. Seguridad Social");
  if (nssIter.hasNext()) {
    const target = nssIter.next();
    copyFileToFolder_(v["Resolución NSS (link)"], target);
  }

  const bankIter = docFolder.getFoldersByName("Certificado Bancario");
  if (bankIter.hasNext()) {
    const target = bankIter.next();
    copyFileToFolder_(v["Titularidad bancaria (link)"], target);
  }
}

/*************** EXPORTACIÓN ***************/

function findBestCitySheet_(ssDest, ciudad) {
  const city = (ciudad || "").toString().trim();
  if (!city) throw new Error("Ciudad vacía: no puedo determinar pestaña destino.");
  const target = normalize_(city);
  const sheets = ssDest.getSheets();

  for (const s of sheets) {
    if (normalize_(s.getName()) === target) return s;
  }
  const firstToken = normalize_(city.split(/\s+/)[0] || "");
  if (firstToken) {
    for (const s of sheets) {
      const sn = normalize_(s.getName());
      if (sn === firstToken || sn.startsWith(firstToken)) return s;
    }
  }
  for (const s of sheets) {
    const sn = normalize_(s.getName());
    if (sn.includes(target) || target.includes(sn)) return s;
  }
  throw new Error(`No encontré pestaña destino para ciudad "${city}".`);
}

function readValidacionRowAsObject_(rowVal) {
  const ss = SpreadsheetApp.openById(RESP_SSID);
  const sh = ss.getSheetByName(VALIDACION_SHEET);
  if (!sh) throw new Error(`No existe la pestaña "${VALIDACION_SHEET}".`);

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const values  = sh.getRange(rowVal, 1, 1, sh.getLastColumn()).getDisplayValues()[0];

  const obj = {};
  headers.forEach((h, i) => {
    const key = (h || "").toString().trim();
    if (key) obj[key] = (values[i] || "").toString().trim();
  });
  return obj;
}

function buildDestinoContratacionRow_(v) {
  const nombreCompleto = [v["Nombre completo"], v["Apellidos completos"]].filter(Boolean).join(" ").trim();
  const email = (v["Email notificación"] || v["Dirección de correo electrónico"] || "").trim();
  const hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");

  return [
    v["RIDER_ID"] || "",                           // A
    v["Código de Activo"] || "",                   // B
    nombreCompleto || "",                          // C
    v["Horas de Contrato (RRHH)"] || "",           // D
    v["Vehículo"] || "",                           // E
    v["Teléfono móvil"] || "",                     // F
    v["Sueldo (€) (RRHH)"] || "",                  // G
    "",                                            // H
    "",                                            // I
    "",                                            // J
    v["Fecha Inicio (RRHH)"] || "",                // K
    hoy,                                           // L
    v["Periodo de prueba (RRHH)"] || "",           // M
    v["Documento de Identidad"] || "",             // N
    v["Fecha caducidad documento"] || "",          // O
    v["Fecha de nacimiento"] || "",                // P
    nombreCompleto || "",                          // Q
    v["Nº Seguridad Social"] || "",                // R
    v["Nº cuenta (pago nómina)"] || "",            // S
    v["Entidad bancaria (pago nómina)"] || "",     // T
    email                                          // U
  ];
}

function exportarContratacionDestino_(rowVal) {
  const v = readValidacionRowAsObject_(rowVal);
  const ciudad = (v["Ciudad"] || "").trim();
  
  Logger.log("EXPORTANDO CON DRIVE: rowVal=%s ciudad='%s'", rowVal, ciudad);

  if (!ciudad) throw new Error("La columna 'Ciudad' está vacía; no puedo decidir pestaña destino.");

  const ssDest = SpreadsheetApp.openById(DEST_CONTRATACION_SSID);
  const shDest = findBestCitySheet_(ssDest, ciudad);

  const row = buildDestinoContratacionRow_(v);
  const nombreCarpeta = row[2]; // Columna C (Nombre Completo)

  if (nombreCarpeta) {
    const riderFolder = createRiderFolderStructure_(ciudad, nombreCarpeta);
    if (riderFolder) {
        organizarDocumentacion_(riderFolder, v);
        const urlFolder = riderFolder.getUrl();
        row[2] = `=HYPERLINK("${urlFolder}"; "${nombreCarpeta}")`;
    }
  }

  const nextRow = shDest.getLastRow() + 1;
  const numCols = row.length;
  const range = shDest.getRange(nextRow, 1, 1, numCols);
  range.setValues([row]);

  // Formato
  const rangeAB = shDest.getRange(nextRow, 1, 1, 2);
  rangeAB.setFontColor(null).setFontLine("none");
  const rangeC = shDest.getRange(nextRow, 3);
  rangeC.setFontColor("#1155cc"); 
  rangeC.setFontLine("underline");
  if (numCols >= 4) {
    const rangeResto = shDest.getRange(nextRow, 4, 1, numCols - 3);
    rangeResto.setFontColor(null).setFontLine("none");
  }

  return {
    ok: true,
    destinoSpreadsheetId: DEST_CONTRATACION_SSID,
    destinoSheet: shDest.getName(),
    destinoRow: nextRow,
    ciudad
  };
}

/*************** FUNCIONES DE CARGA DE DATOS ***************/

function listCitySheets() {
  const ss = SpreadsheetApp.openById(RESP_SSID);
  // AQUI USAMOS LA PESTAÑA DE DATOS (NOMINASOL)
  const sh = ss.getSheetByName(SHEET_DATOS_NOMINA); 
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2) return [];
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const idxCity = findHeaderIndex_(headers, "CIUDAD");
  if (idxCity === -1) return [];
  const cities = sh.getRange(2, idxCity + 1, lastRow - 1, 1).getDisplayValues()
    .map(r => (r[0] || "").toString().trim())
    .filter(Boolean);
  return [...new Set(cities)];
}

function getCityNominaData(ciudad) {
  const city = (ciudad || "").toString().trim();
  if (!city) return { data: {} };
  const ss = SpreadsheetApp.openById(RESP_SSID);
  // AQUI USAMOS LA PESTAÑA DE DATOS (NOMINASOL)
  const sh = ss.getSheetByName(SHEET_DATOS_NOMINA);
  if (!sh) return { data: {} };
  
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const data = sh.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
  const idxCity = findHeaderIndex_(headers, "CIUDAD");
  
  if (idxCity === -1) return { data: {} };
  
  const idxO = findHeaderIndex_(headers, "O_CodigoPostal");
  const idxP = findHeaderIndex_(headers, "P_Municipio");
  const idxQ = findHeaderIndex_(headers, "Q_Provincia");
  const idxR = findHeaderIndex_(headers, "R_ComunidadAutonoma");
  const idxS = findHeaderIndex_(headers, "S_Pais");
  const idxT = findHeaderIndex_(headers, "T_PrefijoTelefono");
  
  const target = normalize_(city);
  for (const r of data) {
    if (normalize_(r[idxCity]) === target) {
      return {
        data: {
          O_CodigoPostal: idxO >= 0 ? r[idxO] : "",
          P_Municipio: idxP >= 0 ? r[idxP] : "",
          Q_Provincia: idxQ >= 0 ? r[idxQ] : "",
          R_ComunidadAutonoma: idxR >= 0 ? r[idxR] : "",
          S_Pais: idxS >= 0 ? r[idxS] : "",
          T_PrefijoTelefono: idxT >= 0 ? r[idxT] : ""
        }
      };
    }
  }
  return { data: {} };
}

/*************** NOTIFICACIÓN (CORREO) ***************/

function notificarNuevaSolicitud(e) {
  if (!e || !e.range) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shResp = e.range.getSheet(); 
  const filaRegistro = e.range.getRow();
  
  const WEB_APP_URL = "https://script.google.com/a/macros/activos100x100.com/s/AKfycbxyfc3lnsC9_y9mNStOIqwx-r06RMYBneOYyg9JD48z9q2PMulvoIZUoWPz8N9ooWI2Ew/exec";
  const enlaceDirecto = `${WEB_APP_URL}?row=${filaRegistro}`;

  const respuestas = e.namedValues; 
  let ciudadSolicitud = "";
  
  if (respuestas[H_CIUDAD]) {
    ciudadSolicitud = respuestas[H_CIUDAD][0];
  } else if (respuestas["Ciudad"]) {
    ciudadSolicitud = respuestas["Ciudad"][0];
  } else {
    ciudadSolicitud = shResp.getRange(filaRegistro, 3).getValue();
  }

  ciudadSolicitud = (ciudadSolicitud || "").toString().trim();
  if (!ciudadSolicitud) return;

  // AQUI USAMOS LA PESTAÑA DE EMAILS ("ciudades")
  const shCat = ss.getSheetByName(SHEET_EMAILS_AVISO);
  if (!shCat) return;

  const lastRow = shCat.getLastRow();
  const datosCat = shCat.getRange(2, 1, lastRow - 1, 3).getValues(); 

  let emailsDestino = [];
  const targetCity = normalize_(ciudadSolicitud);

  for (let i = 0; i < datosCat.length; i++) {
    const cityCat = normalize_(datosCat[i][0]);
    if (cityCat === targetCity) {
      const email1 = (datosCat[i][1] || "").toString().trim();
      const email2 = (datosCat[i][2] || "").toString().trim();
      if (email1) emailsDestino.push(email1);
      if (email2) emailsDestino.push(email2);
      break; 
    }
  }

  if (emailsDestino.length === 0) return;

  const destinatarios = emailsDestino.join(",");
  const asunto = `🚀 Nueva Solicitud Rider - ${ciudadSolicitud}`;
  const nombre = `${respuestas[H_NOMBRE] || ""} ${respuestas[H_APELLIDO] || ""}`;
  const dni = respuestas[H_DOC] || "";

  let htmlBody = `
    <div style="font-family: Arial, sans-serif; color: #333; line-height: 1.6;">
      <h2 style="color: #111; margin-top:0;">Nueva Solicitud: ${ciudadSolicitud}</h2>
      <p>Se ha recibido un nuevo registro en el sistema:</p>
      <ul style="background: #f9f9f9; padding: 15px 20px; border-radius: 8px; list-style: none;">
        <li>👤 <strong>Nombre:</strong> ${nombre}</li>
        <li>🆔 <strong>Documento:</strong> ${dni}</li>
      </ul>
      <p style="margin-top: 20px;">Para revisar los documentos y proceder a la contratación:</p>
      <div style="margin: 25px 0;">
        <a href="${enlaceDirecto}" 
           style="background-color: #1a73e8; color: white; padding: 12px 24px; text-decoration: none; border-radius: 6px; font-weight: bold; display: inline-block;">
           Abrir Nachito Contratador
        </a>
      </div>
      <hr style="border: 0; border-top: 1px solid #eee; margin: 30px 0;">
      <small style="color: #999;">Sistema automático de gestión de altas.</small>
    </div>
  `;

  try {
    MailApp.sendEmail({
      to: destinatarios,
      subject: asunto,
      htmlBody: htmlBody
    });
    Logger.log("✅ Correo enviado a: " + destinatarios);
  } catch (err) {
    Logger.log("❌ Error enviando correo: " + err.toString());
  }
}

/*************** RESTO DE FUNCIONES (Helpers, etc) ***************/

function toIsoDate_(value) {
  if (!value) return "";
  if (Object.prototype.toString.call(value) === "[object Date]" && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  const s = String(value).trim();
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (m) {
    const dd = String(m[1]).padStart(2, "0");
    const mm = String(m[2]).padStart(2, "0");
    return `${m[3]}-${mm}-${dd}`;
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  return "";
}

function getActorEmail_() {
  const active = (Session.getActiveUser && Session.getActiveUser().getEmail) ? Session.getActiveUser().getEmail() : "";
  const effective = (Session.getEffectiveUser && Session.getEffectiveUser().getEmail) ? Session.getEffectiveUser().getEmail() : "";
  return (active || effective || "").toString().trim();
}

function getRespSheet_() {
  const ss = SpreadsheetApp.openById(RESP_SSID);
  const sh = ss.getSheetById(RESP_SHEET_ID);
  if (!sh) throw new Error(`No encuentro la pestaña de respuestas con id=${RESP_SHEET_ID}`);
  return sh;
}

function listSolicitudes(limit = 200) {
  const sh = getRespSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const idxDoc = findHeaderIndex_(headers, H_DOC);
  if (idxDoc === -1) throw new Error(`No encuentro la columna que contenga: "${H_DOC}".`);
  const fromRow = Math.max(2, lastRow - Number(limit) + 1);
  const numRows = lastRow - fromRow + 1;
  const docs = sh.getRange(fromRow, idxDoc + 1, numRows, 1).getDisplayValues();
  return docs.map((r, i) => {
    const rowNumber = fromRow + i;
    const doc = (r[0] || "").trim();
    return { row: rowNumber, label: doc ? doc : `(sin documento) fila ${rowNumber}` };
  }).reverse();
}

function isFormularioYaValidado_(row) {
  const sh = getRespSheet_();
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const values  = sh.getRange(row, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const idxRRHH = findHeaderIndex_(headers, H_ESTATUS_RRHH);
  const idxOP   = findHeaderIndex_(headers, H_ESTATUS_OP);
  const rrhh = idxRRHH >= 0 ? String(values[idxRRHH] || "").trim() : "";
  const op   = idxOP   >= 0 ? String(values[idxOP]   || "").trim() : "";
  return Boolean(rrhh || op);
}

function getLinkFromText_(val) {
  const d = String(val || "").trim();
  if (/^https?:\/\//i.test(d)) return d;
  const mm = d.match(/https?:\/\/\S+/i);
  return mm ? mm[0] : "";
}

function getSolicitudByRow(row) {
  const r = Number(row);
  if (!r || r < 2) throw new Error("Fila inválida (>=2).");
  const sh = getRespSheet_();
  if (isFormularioYaValidado_(r)) {
    const documento = (sh.getRange(r, 6).getDisplayValue() || "").trim(); 
    if (!documento) throw new Error("No hay Documento de Identidad en la fila.");
    const v = getValidacionByDocumento_(documento);
    v.origen = "validacion_datos";
    v.canContratar = true;
    return v;
  }
  const lastCol = sh.getLastColumn();
  const range = sh.getRange(r, 1, 1, lastCol);
  const headers  = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const rawRow   = range.getValues()[0];
  const dispRow  = range.getDisplayValues()[0];
  const idx = (needle) => findHeaderIndex_(headers, needle);
  const getText = (needle) => {
    const i = idx(needle);
    return i >= 0 ? String(dispRow[i] || "").trim() : "";
  };
  const getDate = (needle) => {
    const i = idx(needle);
    return i >= 0 ? toIsoDate_(rawRow[i]) : "";
  };
  const correoRespondiente = getText(H_EMAIL);
  const emailNotif = (getText(H_EMAIL_NOTIF) || correoRespondiente).trim();
  return {
    origen: "formulario",
    canContratar: false,
    marcaTemporal: getText(H_TS),
    correoRespondiente,
    ciudad: getText(H_CIUDAD),
    nombre: getText(H_NOMBRE),
    apellido: getText(H_APELLIDO),
    documento: getText(H_DOC),
    docVencimiento: "",
    fechaNacimiento: getDate(H_NAC),
    direccion: getText(H_DIR),
    telefono: getText(H_TEL),
    emailNotif,
    nivelFormativo: getText(H_NIVEL),
    discapacidad: (typeof H_DISC_Q !== "undefined") ? getText(H_DISC_Q) : "",
    dniAnverso: getLinkFromText_(getText(H_DNI_ANV)),
    dniReverso: getLinkFromText_(getText(H_DNI_REV)),
    titularidadBancaria: getLinkFromText_(getText(H_TITULAR)),
    resolucionNss: getLinkFromText_(getText(H_RES_NSS)),
    resolucionDiscapacidad: getLinkFromText_(getText(H_DISC_RES)),
    nss: "", banco: "", cuenta: "", estadoCivil: "",
    rider_id: "", codigo_activo: "", vehiculo: "", color: "", obsHorario: "",
    horas: "", fechaInicio: "", sueldo: "", pprueba: "", observaciones: "",
    ciudadNominaSol: getText(H_CIUDAD),
    O_CodigoPostal: "", P_Municipio: "", Q_Provincia: "", R_ComunidadAutonoma: "", S_Pais: "", T_PrefijoTelefono: ""
  };
}

function submitAlta(payload) {
  if (!payload) throw new Error("Payload vacío.");
  const doc = (payload.documento || "").toString().trim();
  if (!doc) throw new Error("Documento de Identidad es obligatorio.");
  const accion = (payload.accion || "").toString().trim(); 
  if (!accion) throw new Error("Falta payload.accion.");

  const actorEmail = getActorEmail_();
  const ss = SpreadsheetApp.openById(RESP_SSID);
  
  let shVal = ss.getSheetByName(VALIDACION_SHEET);
  if(!shVal) shVal = ss.insertSheet(VALIDACION_SHEET);

  const VALID_HEADERS = [
    "Estatus", "Marca temporal", "Dirección de correo electrónico",
    "Ciudad", "Nombre completo", "Apellidos completos", "Documento de Identidad",
    "Fecha caducidad documento", "Fecha de nacimiento", "Dirección de residencia",
    "Grado de discapacidad", "Teléfono móvil", "Email notificación", "Nivel formativo",
    "DNI anverso (link)", "DNI reverso (link)", "Titularidad bancaria (link)",
    "Resolución NSS (link)", "Discapacidad (respuesta)", "Resolución discapacidad (link)",
    "Nº Seguridad Social", "Entidad bancaria (pago nómina)", "Nº cuenta (pago nómina)", "Estado civil",
    "RIDER_ID", "Código de Activo", "Vehículo", "Color", "Observaciones (horario particular - OP)",
    "Horas de Contrato (RRHH)", "Fecha Inicio (RRHH)", "Sueldo (€) (RRHH)", "Periodo de prueba (RRHH)", "Observaciones (RRHH)",
    "Ciudad NóminaSOL", "Código Postal (O_CodigoPostal)", "Municipio (P_Municipio)", "Provincia (Q_Provincia)",
    "Comunidad Autónoma (R_ComunidadAutonoma)", "País (S_Pais)", "Prefijo Teléfono (T_PrefijoTelefono)",
    "Validado por RRHH", "Validado por OP", "Contratado por (email)"
  ];
  ensureHeader_(shVal, VALID_HEADERS);

  const rowVal = findRowByHeaderValue_(shVal, VALID_DOC_HEADER, doc) || (shVal.getLastRow() + 1);

  let estatusPrevio = "";
  if (rowVal <= shVal.getLastRow()) {
    const mapPrev = headerMap_(shVal);
    const colEstatus = mapPrev["Estatus"];
    if (colEstatus) estatusPrevio = String(shVal.getRange(rowVal, colEstatus).getDisplayValue() || "").trim();
  }
  if (accion === "CONTRATAR" && estatusPrevio === "CONTRATADO") {
    throw new Error("Este registro ya está CONTRATADO. No se exportará de nuevo.");
  }

  const map = headerMap_(shVal);
  let estatus = accion;
  if (accion === "CONTRATAR") estatus = "CONTRATADO";

  const validadoRRHH = (accion === "RRHH" || accion === "CONTRATAR") ? (actorEmail || "RRHH") : "";
  const validadoOP   = (accion === "OPERACIONES" || accion === "CONTRATAR") ? (actorEmail || "OP") : "";
  const contratadoPor = (accion === "CONTRATAR") ? (actorEmail || "") : "";

  const setVal = (header, value) => {
    const col = map[header];
    if (!col) return;
    shVal.getRange(rowVal, col).setValue((value === undefined || value === null) ? "" : value);
  };

  setVal("Estatus", estatus);
  setVal("Marca temporal", payload.marcaTemporal);
  setVal("Dirección de correo electrónico", payload.correoRespondiente);
  setVal("Ciudad", payload.ciudad);
  setVal("Nombre completo", payload.nombre);
  setVal("Apellidos completos", payload.apellido);
  setVal("Documento de Identidad", doc);
  setVal("Fecha caducidad documento", payload.docVencimiento);
  setVal("Fecha de nacimiento", payload.fechaNacimiento);
  setVal("Dirección de residencia", payload.direccion);
  setVal("Grado de discapacidad", payload.discapacidad);
  setVal("Teléfono móvil", payload.telefono);
  setVal("Email notificación", payload.emailNotif);
  setVal("Nivel formativo", payload.nivelFormativo);
  setVal("DNI anverso (link)", payload.dniAnverso);
  setVal("DNI reverso (link)", payload.dniReverso);
  setVal("Titularidad bancaria (link)", payload.titularidadBancaria);
  setVal("Resolución NSS (link)", payload.resolucionNss);
  setVal("Discapacidad (respuesta)", payload.discapacidad);
  setVal("Resolución discapacidad (link)", payload.resolucionDiscapacidad);
  setVal("Nº Seguridad Social", payload.nss);
  setVal("Entidad bancaria (pago nómina)", payload.banco);
  setVal("Nº cuenta (pago nómina)", payload.cuenta);
  setVal("Estado civil", payload.estadoCivil);
  setVal("RIDER_ID", payload.rider_id);
  setVal("Código de Activo", payload.codigo_activo);
  setVal("Vehículo", payload.vehiculo);
  setVal("Color", payload.color);
  setVal("Observaciones (horario particular - OP)", payload.obsHorario);
  setVal("Horas de Contrato (RRHH)", payload.horas);
  setVal("Fecha Inicio (RRHH)", payload.fechaInicio);
  setVal("Sueldo (€) (RRHH)", payload.sueldo);
  setVal("Periodo de prueba (RRHH)", payload.pprueba);
  setVal("Observaciones (RRHH)", payload.observaciones);
  setVal("Ciudad NóminaSOL", payload.ciudadNominaSol);
  setVal("Código Postal (O_CodigoPostal)", payload.O_CodigoPostal);
  setVal("Municipio (P_Municipio)", payload.P_Municipio);
  setVal("Provincia (Q_Provincia)", payload.Q_Provincia);
  setVal("Comunidad Autónoma (R_ComunidadAutonoma)", payload.R_ComunidadAutonoma);
  setVal("País (S_Pais)", payload.S_Pais);
  setVal("Prefijo Teléfono (T_PrefijoTelefono)", payload.T_PrefijoTelefono);

  if (validadoRRHH) setVal("Validado por RRHH", validadoRRHH);
  if (validadoOP)   setVal("Validado por OP", validadoOP);
  if (contratadoPor) setVal("Contratado por (email)", contratadoPor);

  if (accion === "CONTRATAR" && actorEmail) shVal.getRange(rowVal, COL_AK).setValue(actorEmail);
  if ((accion === "RRHH" || accion === "CONTRATAR") && actorEmail) shVal.getRange(rowVal, COL_AP).setValue(actorEmail);
  if ((accion === "OPERACIONES" || accion === "CONTRATAR") && actorEmail) shVal.getRange(rowVal, COL_AQ).setValue(actorEmail);

  const estadoRoles = getEstadoValidacionRolesByRow_(shVal, rowVal);
  if (accion === "CONTRATAR" && !estadoRoles.puedeContratar) {
    throw new Error("No se puede contratar: faltan validaciones obligatorias (RRHH en AP y Operaciones en AQ).");
  }

  markFormularioEstatus_(doc, accion, actorEmail);

  let exportInfo = null;
  if (accion === "CONTRATAR") {
    exportInfo = exportarContratacionDestino_(rowVal);
  }

  return {
    ok: true,
    row: rowVal,
    estatus,
    actorEmail,
    puedeContratar: estadoRoles.puedeContratar,
    rrhh_ap: estadoRoles.rrhh_ap,
    ops_aq: estadoRoles.ops_aq,
    exportInfo
  };
}

function markFormularioEstatus_(documento, accion, actorEmail) {
  const sh = getRespSheet_();
  const row = findRowInFormularioByDoc_(sh, documento);
  if (!row) return;
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const idxRRHH = findHeaderIndex_(headers, H_ESTATUS_RRHH);
  const idxOP   = findHeaderIndex_(headers, H_ESTATUS_OP);
  if (idxRRHH < 0 && idxOP < 0) return;

  if (accion === "RRHH" && idxRRHH >= 0) sh.getRange(row, idxRRHH + 1).setValue(actorEmail || "RRHH");
  if (accion === "OPERACIONES" && idxOP >= 0) sh.getRange(row, idxOP + 1).setValue(actorEmail || "OP");
  if (accion === "CONTRATAR") {
    if (idxRRHH >= 0) sh.getRange(row, idxRRHH + 1).setValue(actorEmail || "RRHH");
    if (idxOP   >= 0) sh.getRange(row, idxOP + 1).setValue(actorEmail || "OP");
  }
}

function getValidacionByDocumento_(documento) {
  const ss = SpreadsheetApp.openById(RESP_SSID);
  const sh = ss.getSheetByName(VALIDACION_SHEET);
  if (!sh) throw new Error(`No existe la pestaña "${VALIDACION_SHEET}".`);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) throw new Error(`"${VALIDACION_SHEET}" está vacía.`);
  const map = headerMap_(sh);
  const docCol = map[VALID_DOC_HEADER];
  const target = normalize_(documento);
  const docs = sh.getRange(2, docCol, lastRow - 1, 1).getDisplayValues();

  for (let i = 0; i < docs.length; i++) {
    if (normalize_(docs[i][0]) === target) {
      const row = i + 2;
      const values = sh.getRange(row, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
      const get = (header) => {
        const col = map[header];
        return col ? (values[col - 1] || "").toString().trim() : "";
      };
      return {
        origen: "validacion_datos",
        canContratar: true,
        row,
        marcaTemporal: get("Marca temporal"),
        correoRespondiente: get("Dirección de correo electrónico"),
        ciudad: get("Ciudad"),
        nombre: get("Nombre completo"),
        apellido: get("Apellidos completos"),
        documento: get("Documento de Identidad"),
        docVencimiento: toIsoDate_(get("Fecha caducidad documento")),
        fechaNacimiento: toIsoDate_(get("Fecha de nacimiento")),
        direccion: get("Dirección de residencia"),
        discapacidad: get("Grado de discapacidad"),
        telefono: get("Teléfono móvil"),
        emailNotif: get("Email notificación"),
        nivelFormativo: get("Nivel formativo"),
        dniAnverso: get("DNI anverso (link)"),
        dniReverso: get("DNI reverso (link)"),
        titularidadBancaria: get("Titularidad bancaria (link)"),
        resolucionNss: get("Resolución NSS (link)"),
        resolucionDiscapacidad: get("Resolución discapacidad (link)"),
        nss: get("Nº Seguridad Social"),
        banco: get("Entidad bancaria (pago nómina)"),
        cuenta: get("Nº cuenta (pago nómina)"),
        estadoCivil: get("Estado civil"),
        rider_id: get("RIDER_ID"),
        codigo_activo: get("Código de Activo"),
        vehiculo: get("Vehículo"),
        color: get("Color"),
        obsHorario: get("Observaciones (horario particular - OP)"),
        horas: get("Horas de Contrato (RRHH)"),
        fechaInicio: toIsoDate_(get("Fecha Inicio (RRHH)")),
        sueldo: get("Sueldo (€) (RRHH)"),
        pprueba: get("Periodo de prueba (RRHH)"),
        observaciones: get("Observaciones (RRHH)"),
        ciudadNominaSol: get("Ciudad NóminaSOL"),
        O_CodigoPostal: get("Código Postal (O_CodigoPostal)"),
        P_Municipio: get("Municipio (P_Municipio)"),
        Q_Provincia: get("Provincia (Q_Provincia)"),
        R_ComunidadAutonoma: get("Comunidad Autónoma (R_ComunidadAutonoma)"),
        S_Pais: get("País (S_Pais)"),
        T_PrefijoTelefono: get("Prefijo Teléfono (T_PrefijoTelefono)"),
        validadoRRHH: get("Validado por RRHH"),
        validadoOP: get("Validado por OP"),
        contratadoPor: get("Contratado por (email)"),
        estatus: get("Estatus")
      };
    }
  }
  throw new Error(`Documento "${documento}" no encontrado en validación.`);
}

function getEstadoValidacionRolesByRow_(shVal, rowVal) {
  const rrhh = String(shVal.getRange(rowVal, COL_AP).getDisplayValue() || "").trim();
  const ops  = String(shVal.getRange(rowVal, COL_AQ).getDisplayValue() || "").trim();
  return { ok: true, row: rowVal, rrhh_ap: rrhh, ops_aq: ops, puedeContratar: Boolean(rrhh && ops) };
}

function getEstadoValidacionRolesByDocumento(documento) {
  const doc = (documento || "").toString().trim();
  if (!doc) throw new Error("Documento vacío.");
  const ss = SpreadsheetApp.openById(RESP_SSID);
  const shVal = ss.getSheetByName(VALIDACION_SHEET);
  if (!shVal) throw new Error(`No existe "${VALIDACION_SHEET}".`);
  const rowVal = findRowByHeaderValue_(shVal, VALID_DOC_HEADER, doc);
  if (!rowVal) return { ok: true, row: 0, rrhh_ap: "", ops_aq: "", puedeContratar: false };
  return getEstadoValidacionRolesByRow_(shVal, rowVal);
}

function ensureHeader_(sh, headerArr) {
  if (sh.getLastRow() >= 1) return;
  sh.getRange(1, 1, 1, headerArr.length).setValues([headerArr]);
  sh.setFrozenRows(1);
}
function headerMap_(sh) {
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const map = {};
  headers.forEach((h, i) => { if(h) map[h.toString().trim()] = i + 1; });
  return map;
}
function findRowByHeaderValue_(sh, headerName, value) {
  const map = headerMap_(sh);
  const col = map[headerName];
  if (!col) return 0;
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return 0;
  const target = normalize_(value);
  const vals = sh.getRange(2, col, lastRow - 1, 1).getDisplayValues();
  for (let i = 0; i < vals.length; i++) {
    if (normalize_(vals[i][0]) === target) return i + 2;
  }
  return 0;
}
function findRowInFormularioByDoc_(sh, documento) {
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return 0;
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const idxDoc = headers.findIndex(h => normalize_(h).includes(normalize_(H_DOC)));
  if (idxDoc === -1) return 0;
  const target = normalize_(documento);
  const vals = sh.getRange(2, idxDoc + 1, lastRow - 1, 1).getDisplayValues();
  for (let i = 0; i < vals.length; i++) {
    if (normalize_(vals[i][0]) === target) return i + 2;
  }
  return 0;
}
function findHeaderIndex_(headers, contains) {
  const needle = normalize_(contains);
  return headers.findIndex(h => normalize_(h).includes(needle));
}
function normalize_(s) {
  return (s || "").toString().trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
}

function instalarActivador() {
  const ss = SpreadsheetApp.openById(RESP_SSID);
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'notificarNuevaSolicitud') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('notificarNuevaSolicitud')
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();
  Logger.log("✅ Activador instalado y conectado correctamente a: " + ss.getName());
}
