// script.js

// Variables globales
let ocData = []; // Datos de la Orden de Compra cargada
let sapMaterials = {}; // Se llenará con los datos de sap_codes.json

// Configuraciones específicas por país para las columnas iniciales (output a SAP)
const countryConfigs = {
  el_salvador: {
    CLASE_DOC: "ZCCV",
    ORG_VTA: "CL10",
    CANAL: "10",
    SECTOR: "01",
    SOLICITANTE: "3001000",
    INCOTERM: "CYS",
    MOD_VTA: "4",
  },
  ecuador: {
    CLASE_DOC: "ZCCV",
    ORG_VTA: "CL10",
    CANAL: "10",
    SECTOR: "01",
    SOLICITANTE: "3007000",
    INCOTERM: "CIF",
    MOD_VTA: "4",
  },
  colombia: {
    CLASE_DOC: "ZCCV",
    ORG_VTA: "CL10",
    CANAL: "10",
    SECTOR: "01",
    SOLICITANTE: "3004000",
    INCOTERM: "CIF",
    MOD_VTA: "4",
  },
};

// Definición de las claves canónicas para las columnas de la OC de entrada.
// Estas son las "etiquetas" internas que usaremos en el código.
const OC_INPUT_CANONICAL_KEYS = {
  MATERIAL_CODE: "materialCode",
  DESCRIPTION: "description",
  SUBVARIETY: "subvariety",
  CATEGORY: "category",
  CALIBER: "caliber",
  QUANTITY: "quantity",
  UNIT_MEASURE_INPUT: "unitMeasureInput",
  BRAND: "brand",
  ORIGIN_COUNTRY_INPUT: "originCountryInput",
  OBSERVATIONS_INPUT: "observationsInput",
  PRICE_REFERENCE: "priceReference",
  ETA_PORT: "etaPort",
};

// Mapeo de columnas del archivo de entrada (OC) según el país.
// Las claves son las canónicas, los valores son los nombres reales de las columnas en el Excel de origen.
const countryFileMapping = {
  el_salvador: {
    headerRowExcel: 1,
    dataStartColExcel: "A",
    [OC_INPUT_CANONICAL_KEYS.MATERIAL_CODE]: "Código SAP",
    [OC_INPUT_CANONICAL_KEYS.DESCRIPTION]: "Descripción SAP",
    [OC_INPUT_CANONICAL_KEYS.CATEGORY]: "Calidades",
    [OC_INPUT_CANONICAL_KEYS.CALIBER]: "Calibres",
    [OC_INPUT_CANONICAL_KEYS.QUANTITY]: "Pallets",
    [OC_INPUT_CANONICAL_KEYS.BRAND]: "Etiqueta",
    [OC_INPUT_CANONICAL_KEYS.ORIGIN_COUNTRY_INPUT]: "PAIS",
    [OC_INPUT_CANONICAL_KEYS.OBSERVATIONS_INPUT]: "Observaciones",
    [OC_INPUT_CANONICAL_KEYS.PRICE_REFERENCE]: "Precio referencial",
    [OC_INPUT_CANONICAL_KEYS.ETA_PORT]: "ETA Puerto",
  },
  ecuador: {
    headerRowExcel: 2,
    dataStartColExcel: "J",
    [OC_INPUT_CANONICAL_KEYS.MATERIAL_CODE]: "MATERIAL",
    [OC_INPUT_CANONICAL_KEYS.DESCRIPTION]: "DESCRIPCION",
    [OC_INPUT_CANONICAL_KEYS.SUBVARIETY]: "SUBVARIEDAD", // Ahora se espera de la OC
    [OC_INPUT_CANONICAL_KEYS.CATEGORY]: "CATEGORIA",
    [OC_INPUT_CANONICAL_KEYS.CALIBER]: "CALIBRE",
    [OC_INPUT_CANONICAL_KEYS.QUANTITY]: "CANTIDAD",
    [OC_INPUT_CANONICAL_KEYS.UNIT_MEASURE_INPUT]: "UM (CJ, PAL)",
    [OC_INPUT_CANONICAL_KEYS.BRAND]: "MARCA (Largo 20)",
    [OC_INPUT_CANONICAL_KEYS.ORIGIN_COUNTRY_INPUT]: "ORIGEN (CL, PE, US, ES)",
    // Las columnas de observaciones y precio referencial no están explícitamente listadas en tu ejemplo para Ecuador,
    // por lo que no se mapearán desde el archivo de entrada.
  },
  colombia: {
    headerRowExcel: 1,
    dataStartColExcel: "A",
    [OC_INPUT_CANONICAL_KEYS.MATERIAL_CODE]: "MATERIAL",
    [OC_INPUT_CANONICAL_KEYS.DESCRIPTION]: "DESCRIPCION",
    [OC_INPUT_CANONICAL_KEYS.SUBVARIETY]: "SUBVARIEDAD", // Ahora se espera de la OC
    [OC_INPUT_CANONICAL_KEYS.CATEGORY]: "CATEGORIA",
    [OC_INPUT_CANONICAL_KEYS.CALIBER]: "CALIBRE",
    [OC_INPUT_CANONICAL_KEYS.QUANTITY]: "CANTIDAD",
    [OC_INPUT_CANONICAL_KEYS.UNIT_MEASURE_INPUT]: "UM\r\n(CJ, PAL)",
    [OC_INPUT_CANONICAL_KEYS.ORIGIN_COUNTRY_INPUT]:
      "ORIGEN \r\n(CL, PE, US, ES)",
    // Las columnas de marca, observaciones, precio referencial y ETA no están explícitamente listadas para Colombia,
    // por lo que no se mapearán desde el archivo de entrada.
  },
};

// Mapeo de Consignee por país para Google Sheets
const consigneeMapping = {
  panama: "MAFALDA",
  colombia: "VPC COLOMBIA",
  ecuador: "TRANSMARINER",
  el_salvador: "V. SALVADOR",
  guatemala: "V. GUATEMALA",
  mexico: "VIDIMPORT",
  costa_rica: "FRESH GARDEN",
};

// Variable global para almacenar el país seleccionado actualmente
let currentSelectedCountry = document.getElementById("countrySelect").value;

// --- Funciones de Utility ---

/**
 * Muestra mensajes al usuario en una caja de notificación.
 * @param {string} message - El mensaje a mostrar.
 * @param {'success'|'error'|'info'} type - Tipo de mensaje para el estilo.
 */
function showMessage(message, type = "info") {
  const messageArea = document.getElementById("messageArea");
  if (messageArea) {
    // **Añadido: Verificación de nulidad**
    messageArea.textContent = message;
    messageArea.className = `message ${type}`;
    messageArea.classList.remove("hidden");
    setTimeout(() => {
      messageArea.classList.add("hidden");
    }, 5000); // Ocultar después de 5 segundos
  } else {
    console.error(
      "Error: El elemento 'messageArea' no se encontró en el DOM al intentar mostrar el mensaje:",
      message
    );
  }
}

/**
 * Convierte un número de día del año a formato de semana ISO (WW.YYYY).
 * Basado en la semana 1 comenzando con el primer jueves del año.
 * @param {Date} date - Objeto Date para calcular la semana.
 * @returns {string} La semana y el año en formato WW.YYYY.
 */
function getWeekAndYear(date) {
  const d = new Date(
    Date.UTC(date.getFullYear(), date.getMonth(), date.getDate())
  );
  // Establecer al jueves más cercano para la semana ISO 8601
  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
  // Obtener el inicio del año (primer día de enero)
  const yearStart = new Date(Date.UTC(d.getFullYear(), 0, 1));
  // Calcular el número de semana
  const weekNo = Math.ceil(((d - yearStart) / 86400000 + 1) / 7);
  return `${String(weekNo).padStart(2, "0")}.${d.getUTCFullYear()}`;
}

/**
 * Parsea el contenido de un archivo Excel (XLSX, XLSM, XLS) o CSV.
 * Adapta la lectura de cabeceras y rango según la configuración del país.
 * @param {ArrayBuffer|string} fileContent - El contenido del archivo.
 * @param {string} fileType - 'xlsx', 'xlsm', 'xls' o 'csv'.
 * @param {object} parseConfig - Configuración de parseo para el país (headerRowExcel, dataStartColExcel).
 * @returns {object[]} Un array de objetos, donde cada objeto es una fila.
 */
function parseFile(fileContent, fileType, parseConfig) {
  let data = [];
  if (fileType === "csv") {
    const lines = fileContent
      .split(/\r\n|\n/)
      .filter((line) => line.trim() !== "");
    if (lines.length === 0) return [];

    const headers = lines[0].split(",").map((h) => h.trim().replace(/"/g, ""));
    for (let i = 1; i < lines.length; i++) {
      const values = lines[i].split(",").map((v) => v.trim().replace(/"/g, ""));
      if (values.length === headers.length) {
        const rowObject = {};
        headers.forEach((header, index) => {
          rowObject[header] = values[index];
        });
        data.push(rowObject);
      } else {
        console.warn(
          `Saltando línea ${
            i + 1
          } debido a una falta de coincidencia de columnas.`
        );
      }
    }
  } else if (fileType === "xlsx" || fileType === "xls" || fileType === "xlsm") {
    const workbook = XLSX.read(fileContent, { type: "array" });
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];

    const headerRowIndex = (parseConfig.headerRowExcel || 1) - 1; // Convertir a 0-indexed para acceso a arrays
    const startColChar = parseConfig.dataStartColExcel || "A";
    const startColIndex = XLSX.utils.decode_col(startColChar); // Convertir letra de columna a índice (0-indexed)

    // Obtener la hoja completa como un array de arrays (AoA)
    const aoaFull = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      raw: true,
    }); // Leer como AoA con valores crudos

    if (aoaFull.length === 0 || aoaFull.length <= headerRowIndex) {
      console.warn(
        "parseFile: No hay suficientes filas para la cabecera especificada o el archivo está vacío."
      );
      return [];
    }

    // Extraer cabeceras de la fila especificada y columna de inicio
    const rawHeaders = aoaFull[headerRowIndex].slice(startColIndex);
    // Limpiar cabeceras: asegurar que sean strings, trim y generar nombres únicos para duplicados/vacíos
    const cleanedHeaders = [];
    const headerCounts = {};
    rawHeaders.forEach((h, idx) => {
      let headerName = String(h || "").trim();
      // Si la cabecera contiene saltos de línea, los mantendremos para que coincidan con cómo SheetJS las lee
      // Pero haremos trim para eliminar espacios extra alrededor.
      if (!headerName) {
        // Si la cabecera está vacía, genera un nombre único (ej. "__COL_1__")
        let counter = 1;
        let tempName = `__COL_${counter}__`;
        // Asegurarse de que el nombre generado no esté ya en cleanedHeaders
        while (
          cleanedHeaders.includes(tempName) ||
          Object.values(headerCounts).includes(tempName)
        ) {
          counter++;
          tempName = `__COL_${counter}__`;
        }
        headerName = tempName;
      } else {
        // Manejar cabeceras duplicadas
        if (headerCounts[headerName]) {
          headerCounts[headerName]++;
          headerName = `${headerName}_${headerCounts[headerName]}`;
        } else {
          headerCounts[headerName] = 1;
        }
      }
      cleanedHeaders.push(headerName);
    });

    console.log(
      "parseFile: Cabeceras finales extraídas para mapeo:",
      cleanedHeaders
    );

    // Procesar filas de datos, comenzando desde la fila *después* de la fila de cabecera
    for (let i = headerRowIndex + 1; i < aoaFull.length; i++) {
      const rawRow = aoaFull[i];
      const rowObject = {};
      // Iterar sobre las columnas de datos a partir de la columna de inicio
      for (
        let j = startColIndex;
        j < rawRow.length && j - startColIndex < cleanedHeaders.length;
        j++
      ) {
        const headerName = cleanedHeaders[j - startColIndex];
        let cellValue = rawRow[j];

        // Convertir números de serie de fechas de Excel a formato DD.MM.YYYY si es necesario
        if (
          typeof cellValue === "number" &&
          parseConfig.etaPort &&
          headerName === parseConfig.etaPort
        ) {
          const date = XLSX.SSF.parse_date_code(cellValue);
          cellValue = `${String(date.d).padStart(2, "0")}.${String(
            date.m
          ).padStart(2, "0")}.${date.y}`;
        } else {
          cellValue = String(cellValue || "").trim(); // Asegurar que todos los valores son strings y se recortan
        }
        rowObject[headerName] = cellValue;
      }
      data.push(rowObject);
    }

    console.log(
      "Datos parseados del Excel (procesamiento manual de AoA):",
      data
    );
  }
  return data;
}

/**
 * Event listener para el input de archivo.
 * Lee el archivo cargado y lo procesa con la configuración del país actual.
 */
document
  .getElementById("ocFileInput")
  .addEventListener("change", function (event) {
    const file = event.target.files[0];
    if (!file) {
      showMessage("No se seleccionó ningún archivo.", "info");
      ocData = [];
      return;
    }

    const reader = new FileReader();
    const fileExtension = file.name.split(".").pop().toLowerCase();

    // Obtener la configuración de parseo para el país seleccionado actualmente
    const parseConfig = countryFileMapping[currentSelectedCountry];
    if (!parseConfig) {
      showMessage(
        "Error: No se encontró configuración de parseo para el país seleccionado. Selecciona un país antes de cargar el archivo.",
        "error"
      );
      return;
    }

    reader.onload = function (e) {
      try {
        // Pasar la configuración de parseo a la función parseFile
        ocData = parseFile(e.target.result, fileExtension, parseConfig);
        if (ocData.length > 0) {
          showMessage(
            `Archivo "${file.name}" cargado exitosamente para ${currentSelectedCountry}.`,
            "success"
          );
          console.log("Datos de OC cargados (parseados y limpiados):", ocData);
        } else {
          showMessage(
            "El archivo está vacío o no se pudieron leer los datos.",
            "error"
          );
          ocData = [];
        }
      } catch (error) {
        showMessage(`Error al procesar el archivo: ${error.message}`, "error");
        console.error(error);
        ocData = [];
      }
    };

    reader.onerror = function () {
      showMessage("Error al leer el archivo.", "error");
      ocData = [];
    };

    if (fileExtension === "csv") {
      reader.readAsText(file);
    } else if (
      fileExtension === "xlsx" ||
      fileExtension === "xls" ||
      fileExtension === "xlsm"
    ) {
      reader.readAsArrayBuffer(file);
    } else {
      showMessage(
        "Tipo de archivo no soportado. Por favor, sube un CSV o XLSX/XLS/XLSM.",
        "error"
      );
    }
  });

/**
 * Maneja el cambio en la selección del país.
 * Actualiza la variable global y limpia los datos cargados.
 */
document
  .getElementById("countrySelect")
  .addEventListener("change", function (event) {
    currentSelectedCountry = event.target.value;
    console.log("País seleccionado:", currentSelectedCountry);
    // Limpiar ocData si el país cambia, forzando la recarga para el parseo correcto
    ocData = [];
    const ocFileInput = document.getElementById("ocFileInput");
    if (ocFileInput) {
      // **Añadido: Verificación de nulidad**
      ocFileInput.value = ""; // Limpiar input de archivo para la interfaz
    }
    showMessage(
      "País cambiado. Por favor, vuelve a cargar el archivo de OC para el país seleccionado.",
      "info"
    );
  });

/**
 * Mapea los datos de la OC cargada al formato SAP y los devuelve como un Array de Arrays (AoA).
 * @returns {Array<Array<string>> | null} Los datos formateados para SAP o null si hay un error.
 */
function generateSapData() {
  if (ocData.length === 0) {
    showMessage(
      "No hay datos de Orden de Compra cargados. Carga un archivo de OC primero.",
      "error"
    );
    return null;
  }

  const centroInput = document.getElementById("centroInput");
  const naveInput = document.getElementById("naveInput");
  const manualWeekInput = document.getElementById("manualWeekInput");

  // **Añadido: Verificación de nulidad para inputs**
  if (!centroInput || !naveInput || !manualWeekInput) {
    console.error(
      "Error: Uno o más elementos de entrada (centro, nave, semana manual) no se encontraron en el DOM."
    );
    showMessage(
      "Error interno: Faltan elementos de entrada en la página. Recarga la página si persiste.",
      "error"
    );
    return null;
  }

  const centro = centroInput.value;
  const nave = naveInput.value;
  const manualWeekInputVal = manualWeekInput.value;

  // Validar formato de semana manual (ej. W33)
  if (!/^W\d{2}$/.test(manualWeekInputVal)) {
    showMessage(
      'Error: Formato de semana manual inválido. Usa el formato "W##" (ej. W33).',
      "error"
    );
    return null;
  }

  // Extraer el número de semana (ej. "33" de "W33")
  const weekNumber = manualWeekInputVal.substring(1);
  // Obtener el año actual para el formato "##.YYYY"
  const currentYear = new Date().getFullYear();
  const semana = `${weekNumber}.${currentYear}`; // Formato final para la columna 'SEMANA' en el SAP output

  const countrySAPConfig = countryConfigs[currentSelectedCountry]; // Configuración de salida SAP por país
  const currentFileMapping = countryFileMapping[currentSelectedCountry]; // Mapeo de columnas de entrada por país

  if (!countrySAPConfig || !currentFileMapping) {
    showMessage(
      "Error interno: Configuración de país o mapeo de archivo no definido. Recarga la página si persiste.",
      "error"
    );
    return null;
  }

  if (!centro || !nave) {
    showMessage("Por favor, ingresa el CENTRO y la NAVE.", "error");
    return null;
  }

  // Encabezados del archivo SAP (formato AoA)
  const sapHeaders = [
    "CLASE_DOC",
    "ORG_VTA",
    "CANAL",
    "SECTOR",
    "SOLICITANTE",
    "INCOTERM",
    "MOD_VTA",
    "SEMANA",
    "POS",
    "MATERIAL",
    "DESCRIPCION",
    "SUBVARIEDAD",
    "CATEGORIA",
    "CALIBRE",
    "CANTIDAD",
    "UM (CJ, PAL)",
    "MARCA (Largo 20)",
    "ORIGEN (CL, PE, US, ES)",
    "OBSERVACIONES",
    "CENTRO",
    "NAVE",
    "ETD",
    "ETA",
    "FOB",
    "FECHA SOLICITUD",
    "",
    "",
    "dias",
    "sms",
  ];

  let dataRows = [sapHeaders]; // La primera fila del XLSX es el encabezado

  ocData.forEach((row, index) => {
    // Obtener materialId usando el mapeo del país, asegurando que es una cadena antes de trim
    const materialId = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.MATERIAL_CODE]] || ""
    ).trim();

    // *** VALIDACIÓN DE MATERIAL: SALTAR FILAS SI EL CÓDIGO DE MATERIAL ESTÁ VACÍO O NO EXISTE ***
    if (!materialId) {
      console.log(
        `Saltando fila ${
          index + 1
        } de OC debido a que el Código de Material está vacío.`
      );
      return; // Saltar esta iteración del bucle si no hay código de material
    }

    const materialInfo = sapMaterials[materialId]; // Intentar obtener info del JSON
    if (!materialInfo) {
      showMessage(
        `Error: El código de material "${materialId}" en la fila ${
          index + 1
        } no existe en la base de datos de materiales SAP (sap_codes.json). Esta fila será ignorada.`,
        "error"
      );
      console.error(
        `Material ID "${materialId}" not found in sap_codes.json for row ${
          index + 1
        }. Skipping row.`
      );
      return; // Saltar esta fila si el material no se encuentra en el JSON
    }

    // console.log(`--- Procesando fila ${index + 1} de OC (${currentSelectedCountry}) ---`);
    // console.log("Fila de OC original (parseada):", JSON.stringify(row)); // Log completo de la fila parseada

    // Obtener valores de la fila de OC usando el mapeo específico del país y las claves canónicas
    // La descripción viene del JSON (para validar y asegurar), la subvariedad DIRECTO de la OC
    const descriptionFromJson =
      materialInfo["Texto breve de material"] ||
      materialInfo["Lista_material"] ||
      "";
    // Aseguramos que currentFileMapping[OC_INPUT_CANONICAL_KEYS.SUBVARIETY] existe antes de intentar acceder a row[...].
    // Si no existe el mapeo, subvariedadFromOC será cadena vacía.
    const subvariedadFromOC = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.SUBVARIETY]] || ""
    ).trim();

    const qualities = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.CATEGORY]] || ""
    ).trim();

    const caliberMappingKey =
      currentFileMapping[OC_INPUT_CANONICAL_KEYS.CALIBER];
    // console.log(`DEBUG_CALIBER_KEY_LOOKUP_PER_ROW: Mapped Caliber Key for country "${currentSelectedCountry}": "${caliberMappingKey}"`);

    const rawCaliberValueFromRow = row[caliberMappingKey];
    // console.log(`DEBUG_CALIBER_DIRECT_ACCESS_PER_ROW: Result of row['${caliberMappingKey}']: "${rawCaliberValueFromRow}", Type: ${typeof rawCaliberValueFromRow}`);

    const calibers = String(rawCaliberValueFromRow || "").trim(); // Usar el valor raw para la asignación

    const pallets = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.QUANTITY]] || ""
    ).trim();
    const label = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.BRAND]] || ""
    ).trim();
    const originCountry = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.ORIGIN_COUNTRY_INPUT]] ||
        ""
    ).trim();
    const observations = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.OBSERVATIONS_INPUT]] || ""
    ).trim();
    const priceRef = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.PRICE_REFERENCE]] || ""
    ).trim();
    const etaPort = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.ETA_PORT]] || ""
    ).trim();

    // *** FILTRADO POR ORIGEN: solo si es vacío o 'CL' ***
    if (originCountry && originCountry.toUpperCase() !== "CL") {
      console.log(
        `Saltando fila ${
          index + 1
        } de OC debido a que el Origen ("${originCountry}") no es vacío o 'CL'.`
      );
      return; // Saltar esta fila si el origen no cumple el criterio
    }

    const pos = dataRows.length * 10; // POS aumenta de 10 en 10, basado en el número de filas YA AGREGADAS

    const newRow = [
      // Columnas que solo deben aparecer en la primera fila de datos (después del encabezado)
      dataRows.length === 1 ? countrySAPConfig.CLASE_DOC : "", // CLASE_DOC
      dataRows.length === 1 ? countrySAPConfig.ORG_VTA : "", // ORG_VTA
      dataRows.length === 1 ? countrySAPConfig.CANAL : "", // CANAL
      dataRows.length === 1 ? countrySAPConfig.SECTOR : "", // SECTOR
      dataRows.length === 1 ? countrySAPConfig.SOLICITANTE : "", // SOLICITANTE
      dataRows.length === 1 ? countrySAPConfig.INCOTERM : "", // INCOTERM
      dataRows.length === 1 ? countrySAPConfig.MOD_VTA : "", // MOD_VTA
      dataRows.length === 1 ? semana : "", // SEMANA (Ahora la semana manual en formato ##.YYYY)

      pos, // POS
      materialId, // MATERIAL
      descriptionFromJson, // DESCRIPCION (AHORA DESDE JSON)
      subvariedadFromOC, // SUBVARIEDAD (AHORA DESDE OC)
      qualities, // CATEGORIA (desde el mapeo del país)
      calibers, // CALIBRE (desde el mapeo del país)
      pallets, // CANTIDAD (desde el mapeo del país)
      "PAL", // UM (CJ, PAL) - **Siempre "PAL"**
      label, // MARCA (Largo 20)
      "", // ORIGEN (CL, PE, US, ES) - **Vacío en la salida, como solicitado**
      "", // OBSERVACIONES - **Vacío en la salida, como solicitado**
      centro, // CENTRO (desde input)
      nave, // NAVE (desde input)
      "", // ETD (vacío, como solicitado)
      "", // ETA (vacío, como solicitado) - AHORA VACÍO
      "", // FOB (vacío, como solicitado) - AHORA VACÍO
      "", // FECHA SOLICITUD (vacío, como solicitado)
      "", // Columna vacía para AA (sin cabecera)
      "", // Columna vacía para AB (sin cabecera)
      "", // dias (vacío, ahora en pos. AC, como solicitado)
      "", // sms (vacío, ahora en pos. AD, como solicitado)
    ];
    dataRows.push(newRow);
    // console.log(`Fila SAP generada para index ${index}:`, newRow);
    // console.log("--- Fin de procesamiento de fila ---");
  });

  return dataRows;
}

/**
 * Genera los datos formateados para Google Sheets como un Array de Arrays (AoA).
 * Aplica los mismos filtros de validación de material y origen que la salida SAP.
 * @returns {Array<Array<string>> | null} Los datos formateados para Google Sheets o null si hay un error.
 */
function generateGoogleSheetsData() {
  if (ocData.length === 0) {
    showMessage(
      "No hay datos de Orden de Compra cargados para Google Sheets. Carga un archivo de OC primero.",
      "error"
    );
    return null;
  }

  const currentFileMapping = countryFileMapping[currentSelectedCountry];

  // Encabezados para Google Sheets
  const googleSheetsHeaders = [
    "Consignee",
    "Grower / Supplier",
    "Exporter",
    "Product",
    "Variety",
    "Nr. Pallets",
    "QTTY / Boxes",
    "Size (From - To)",
    "Cat",
  ];

  let googleSheetsRows = [googleSheetsHeaders]; // La primera fila es el encabezado

  ocData.forEach((row, index) => {
    const materialId = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.MATERIAL_CODE]] || ""
    ).trim();

    // *** VALIDACIÓN DE MATERIAL (REUTILIZADA) ***
    if (!materialId) {
      console.log(
        `Saltando fila ${
          index + 1
        } de OC (Google Sheets) debido a que el Código de Material está vacío.`
      );
      return;
    }

    const materialInfo = sapMaterials[materialId];
    if (!materialInfo) {
      showMessage(
        `Error (Google Sheets): El código de material "${materialId}" en la fila ${
          index + 1
        } no existe en la base de datos de materiales SAP. Esta fila será ignorada.`,
        "error"
      );
      console.error(
        `Material ID "${materialId}" not found in sap_codes.json for row ${
          index + 1
        } (Google Sheets). Skipping row.`
      );
      return;
    }

    // Obtener el origen de la OC para el filtro
    const originCountry = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.ORIGIN_COUNTRY_INPUT]] ||
        ""
    ).trim();

    // *** FILTRADO POR ORIGEN (REUTILIZADO) ***
    if (originCountry && originCountry.toUpperCase() !== "CL") {
      console.log(
        `Saltando fila ${
          index + 1
        } de OC (Google Sheets) debido a que el Origen ("${originCountry}") no es vacío o 'CL'.`
      );
      return;
    }

    // Obtener el consignee según el país seleccionado
    const consignee =
      consigneeMapping[currentSelectedCountry] || "PAIS NO MAPEADO";

    // Obtener datos del JSON de materiales y de la OC
    const productFromJSON = materialInfo["Especie"] || ""; // Especie desde JSON
    const varietyFromJSON =
      materialInfo["Variedad 001"] || materialInfo["Variedad"] || ""; // Variedad desde JSON
    const nrPallets = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.QUANTITY]] || ""
    ).trim();
    const size = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.CALIBER]] || ""
    ).trim();
    const cat = String(
      row[currentFileMapping[OC_INPUT_CANONICAL_KEYS.CATEGORY]] || ""
    ).trim();

    const newGoogleSheetRow = [
      consignee,
      "", // Grower / Supplier - Ahora vacío
      "FRUTAM", // Exporter
      productFromJSON,
      varietyFromJSON,
      nrPallets,
      "", // QTTY / Boxes - Ahora vacío
      size,
      cat,
    ];
    googleSheetsRows.push(newGoogleSheetRow);
    // console.log(`Fila Google Sheets generada para index ${index}:`, newGoogleSheetRow);
  });

  return googleSheetsRows;
}

/**
 * Maneja el clic del botón de conversión para SAP.
 * Genera el archivo SAP en formato XLSX y habilita la descarga.
 */
document
  .getElementById("exportSapButton")
  .addEventListener("click", function () {
    // Cambiado a exportSapButton
    const sapDataAoA = generateSapData(); // Obtener los datos como un Array de Arrays
    if (sapDataAoA) {
      // Obtener los valores de los inputs
      const manualWeek = document.getElementById("manualWeekInput").value; // e.g., "W33"
      const nave = document.getElementById("naveInput").value;
      const countrySelectElement = document.getElementById("countrySelect");
      const countryDisplayName =
        countrySelectElement.options[countrySelectElement.selectedIndex].text;

      // Generar el nombre del archivo en mayúsculas
      const fileName =
        `OFERTA ${manualWeek} ${nave} ${countryDisplayName}.xlsx`.toUpperCase();

      // Crear un nuevo libro de trabajo (workbook)
      const wb = XLSX.utils.book_new();
      // Convertir el array de arrays a una hoja de cálculo (worksheet)
      const ws = XLSX.utils.aoa_to_sheet(sapDataAoA);
      // Añadir la hoja de cálculo al libro de trabajo
      XLSX.utils.book_append_sheet(wb, ws, "Oferta SAP");

      // Escribir el archivo Excel en formato XLSX
      XLSX.writeFile(wb, fileName, { bookType: "xlsx", type: "binary" });

      showMessage(
        `Archivo SAP XLSX generado como "${fileName}". ¡Listo para descargar!`,
        "success"
      );
      const downloadSapLink = document.getElementById("downloadSapLink");
      if (downloadSapLink) {
        // **Añadido: Verificación de nulidad**
        downloadSapLink.classList.remove("hidden");
        downloadSapLink.href = "#";
        downloadSapLink.download = fileName; // Usar el nombre de archivo dinámico
      }
      // Ocultar el enlace de Google Sheets si estaba visible
      const downloadGoogleSheetsLink = document.getElementById(
        "downloadGoogleSheetsLink"
      );
      if (downloadGoogleSheetsLink) {
        // **Añadido: Verificación de nulidad**
        downloadGoogleSheetsLink.classList.add("hidden");
      }
    } else {
      const downloadSapLink = document.getElementById("downloadSapLink");
      if (downloadSapLink) {
        // **Añadido: Verificación de nulidad**
        downloadSapLink.classList.add("hidden");
      }
    }
  });

/**
 * Maneja el clic del botón de exportación para Google Sheets.
 * Genera los datos y los copia al portapapeles.
 */
document
  .getElementById("exportGoogleSheetsButton")
  .addEventListener("click", function () {
    const googleSheetsDataAoA = generateGoogleSheetsData();
    if (googleSheetsDataAoA && googleSheetsDataAoA.length > 1) {
      // Convertir AoA a una cadena tab-separada para pegar en Google Sheets
      // No se usa CSV escaping aquí, ya que el usuario prefiere "mantener la estructura original y no copiar en csv"
      const tsvContent = googleSheetsDataAoA
        .map((row) => row.join("\t"))
        .join("\n");

      // Intentar copiar al portapapeles
      try {
        // Usar la API Clipboard (más moderna) si está disponible y en un contexto seguro
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard
            .writeText(tsvContent)
            .then(() => {
              showMessage(
                "Datos de Google Sheets copiados al portapapeles. ¡Ya puedes pegarlos directamente!",
                "success"
              );
            })
            .catch((err) => {
              console.error(
                "Error al copiar al portapapeles con navigator.clipboard.writeText:",
                err
              );
              // Fallback a document.execCommand
              fallbackCopyToClipboard(tsvContent);
            });
        } else {
          // Fallback para navegadores antiguos o contextos no seguros
          fallbackCopyToClipboard(tsvContent);
        }
      } catch (err) {
        console.error("Error general al intentar copiar al portapapeles:", err);
        fallbackCopyToClipboard(tsvContent);
      }

      // Ocultar enlaces de descarga (ya no son relevantes para esta acción)
      const downloadGoogleSheetsLink = document.getElementById(
        "downloadGoogleSheetsLink"
      );
      if (downloadGoogleSheetsLink) {
        downloadGoogleSheetsLink.classList.add("hidden");
      }
      const downloadSapLink = document.getElementById("downloadSapLink");
      if (downloadSapLink) {
        downloadSapLink.classList.add("hidden");
      }
    } else if (googleSheetsDataAoA && googleSheetsDataAoA.length <= 1) {
      showMessage(
        "No se generaron filas de datos válidas para Google Sheets después de aplicar los filtros.",
        "info"
      );
      const downloadGoogleSheetsLink = document.getElementById(
        "downloadGoogleSheetsLink"
      );
      if (downloadGoogleSheetsLink) {
        downloadGoogleSheetsLink.classList.add("hidden");
      }
    } else {
      const downloadGoogleSheetsLink = document.getElementById(
        "downloadGoogleSheetsLink"
      );
      if (downloadGoogleSheetsLink) {
        downloadGoogleSheetsLink.classList.add("hidden");
      }
    }
  });

/**
 * Función de respaldo para copiar texto al portapapeles usando document.execCommand.
 * @param {string} text - El texto a copiar.
 */
function fallbackCopyToClipboard(text) {
  const tempTextArea = document.createElement("textarea");
  tempTextArea.value = text;
  // Evitar que el textarea sea visible o afecte el layout
  tempTextArea.style.position = "fixed";
  tempTextArea.style.top = "0";
  tempTextArea.style.left = "0";
  tempTextArea.style.width = "1em";
  tempTextArea.style.height = "1em";
  tempTextArea.style.padding = "0";
  tempTextArea.style.border = "none";
  tempTextArea.style.outline = "none";
  tempTextArea.style.boxShadow = "none";
  tempTextArea.style.background = "transparent";

  document.body.appendChild(tempTextArea);
  tempTextArea.focus();
  tempTextArea.select();

  try {
    const successful = document.execCommand("copy");
    if (successful) {
      showMessage(
        "Datos de Google Sheets copiados al portapapeles (método de respaldo). ¡Ya puedes pegarlos directamente!",
        "success"
      );
    } else {
      showMessage(
        "Error: No se pudo copiar al portapapeles automáticamente. Por favor, selecciona el texto y cópialo manualmente.",
        "error"
      );
      console.warn("Fallback copy command was not successful.");
    }
  } catch (err) {
    console.error("Fallback copy command failed:", err);
    showMessage(
      "Error: No se pudo copiar al portapapeles. Es posible que el navegador no lo soporte o haya restricciones de seguridad. Por favor, selecciona el texto y cópialo manualmente.",
      "error"
    );
  } finally {
    document.body.removeChild(tempTextArea);
  }
}

/**
 * Inicializa la aplicación cargando la base de datos de materiales SAP.
 */
async function initApp() {
  try {
    const response = await fetch("./sap_codes.json"); // Asume que sap_codes.json está en la misma carpeta
    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }
    const rawMaterials = await response.json(); // Se asume que sap_codes.json es un array de objetos

    // Transformar el array rawMaterials en un objeto donde la clave sea el "Material" (SAP Code)
    sapMaterials = rawMaterials.reduce((acc, item) => {
      // Asegurarse de que el Material sea una cadena y esté limpio antes de usarlo como clave
      const materialKey = String(item.Material || "").trim();
      if (materialKey) {
        // Solo agregar si la clave del material no está vacía
        acc[materialKey] = item;
      }
      return acc;
    }, {});

    console.log(
      "Base de datos de materiales SAP cargada y mapeada por Material ID:",
      sapMaterials
    );
    showMessage("Base de datos de materiales SAP cargada.", "info");
  } catch (error) {
    showMessage(
      `Error al cargar la base de datos de materiales SAP: ${error.message}. Asegúrate de que 'sap_codes.json' exista y sea válido y con formato correcto (array de objetos).`,
      "error"
    );
    console.error("Error loading SAP materials:", error);
  }
}

// Inicializa la aplicación cuando el DOM esté completamente cargado.
document.addEventListener("DOMContentLoaded", initApp);
