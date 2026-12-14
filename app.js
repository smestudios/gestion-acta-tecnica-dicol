(function () {
  "use strict";
  const pieces = [];
  let totals = { items: 0, units: 0, cop: 0, usd: null };
  const $ = (id) => document.getElementById(id);
  const escapeHtml = (value) => String(value == null ? "" : value)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
  function numberValue(value) {
    if (typeof value === "number" && Number.isFinite(value)) return value;
    if (value == null || value === "") return 0;
    const parsed = Number(String(value).replace(/\s/g, "").replace(/\./g, "").replace(",", "."));
    return Number.isFinite(parsed) ? parsed : 0;
  }
  function formatNumber(value, decimals) {
    return new Intl.NumberFormat("es-CO", { minimumFractionDigits: decimals || 0, maximumFractionDigits: decimals || 0 }).format(Number(value) || 0);
  }
  function formatCOP(value) { return "$ " + formatNumber(value, 0); }
  function formatUSD(value) { return "USD " + formatNumber(value, 2); }
  function normalizeHeader(value) {
    return String(value == null ? "" : value).normalize("NFD").replace(/[\u0300-\u036f]/g, "")
      .trim().toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim();
  }
  function findColumn(headers, aliases) {
    const normalized = headers.map(normalizeHeader);
    for (const alias of aliases) {
      const index = normalized.indexOf(normalizeHeader(alias));
      if (index >= 0) return index;
    }
    return -1;
  }
  function firstNonEmpty(values) {
    for (const value of values) if (value != null && String(value).trim() !== "") return value;
    return "";
  }
  function setNotice(message, isError) {
    const notice = $("importNotice");
    notice.textContent = message || "";
    notice.classList.toggle("error", !!isError);
  }
  function renderTotals() {
    $("totalItems").textContent = formatNumber(totals.items, 0);
    $("totalUnits").textContent = formatNumber(totals.units, 0);
    $("totalCOP").textContent = formatCOP(totals.cop);
    $("totalUSD").textContent = totals.usd == null ? "—" : formatUSD(totals.usd);
  }
  function renderPreview() {
    const body = $("partsPreview");
    $("rowCount").textContent = pieces.length ? formatNumber(pieces.length, 0) + " registros importados" : "Sin registros importados";
    if (!pieces.length) {
      body.innerHTML = '<tr><td colspan="6" class="empty-state">Importa tu Excel para mostrar aquí la relación de piezas.</td></tr>';
      return;
    }
    body.innerHTML = pieces.slice(0, 12).map((item, index) =>
      "<tr><td>" + (index + 1) + "</td><td>" + escapeHtml(item.code) + "</td><td>" + escapeHtml(item.description) +
      "</td><td>" + escapeHtml(item.serial) + "</td><td>" + formatNumber(item.quantity, 0) +
      "</td><td>" + formatCOP(item.unitCOP) + "</td></tr>"
    ).join("");
    if (pieces.length > 12) body.innerHTML += '<tr><td colspan="6" class="empty-state">Se muestran los primeros 12 registros. El documento imprimible incluirá los ' +
      formatNumber(pieces.length, 0) + ' ítems.</td></tr>';
  }
  function readExcel(file) {
    if (!window.XLSX) { setNotice("No se pudo cargar el lector de Excel. Comprueba tu conexión a internet y vuelve a intentarlo.", true); return; }
    $("fileName").textContent = file.name;
    const reader = new FileReader();
    reader.onerror = function () { setNotice("No fue posible leer el archivo seleccionado.", true); };
    reader.onload = function (event) {
      try {
        const workbook = XLSX.read(event.target.result, { type: "array", cellDates: true });
        const firstSheetName = workbook.SheetNames[0];
        if (!firstSheetName) throw new Error("El libro no contiene hojas.");
        const rows = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheetName], { header: 1, defval: "", raw: true });
        if (!rows.length) throw new Error("La primera hoja está vacía.");
        let headerIndex = -1;
        let headers = [];
        for (let rowIndex = 0; rowIndex < Math.min(rows.length, 12); rowIndex++) {
          const candidate = rows[rowIndex] || [];
          if (findColumn(candidate, ["PIEZAS", "CODIGO INTERNO", "CODIGO DE PIEZA"]) >= 0 &&
              findColumn(candidate, ["DESCRIPCION", "DESCRIPCION DE LA PIEZA"]) >= 0 &&
              findColumn(candidate, ["CANTIDAD", "CANT"]) >= 0) {
            headerIndex = rowIndex; headers = candidate; break;
          }
        }
        if (headerIndex < 0) throw new Error("No encontré los encabezados PIEZAS, DESCRIPCION y CANTIDAD en las primeras filas.");
        const columns = {
          code: findColumn(headers, ["PIEZAS", "CODIGO INTERNO", "CODIGO DE PIEZA"]),
          description: findColumn(headers, ["DESCRIPCION", "DESCRIPCION DE LA PIEZA"]),
          quantity: findColumn(headers, ["CANTIDAD", "CANT"]),
          serial: findColumn(headers, ["SERIAL", "SERIAL PART NO", "SERIAL / PART NO"]),
          unitCOP: findColumn(headers, ["COSTO UND COP", "VALOR UNIT COP", "VALOR UNITARIO COP", "VALOR UNIT (COP)"]),
          totalCOP: findColumn(headers, ["COSTO REAL COP", "VALOR TOTAL COP"]),
          totalUSD: findColumn(headers, ["COSTO REAL USD", "VALOR TOTAL USD"])
        };
        const parsedPieces = [];
        for (let rowIndex = headerIndex + 1; rowIndex < rows.length; rowIndex++) {
          const row = rows[rowIndex] || [];
          const code = firstNonEmpty([row[columns.code]]);
          const description = firstNonEmpty([row[columns.description]]);
          const quantity = numberValue(row[columns.quantity]);
          if (!code || !description || quantity <= 0) continue;
          const lineCOP = columns.totalCOP >= 0 ? numberValue(row[columns.totalCOP]) : 0;
          const unitCOPFromFile = columns.unitCOP >= 0 ? numberValue(row[columns.unitCOP]) : 0;
          const unitCOP = unitCOPFromFile || (lineCOP && quantity ? lineCOP / quantity : 0);
          const lineUSD = columns.totalUSD >= 0 ? numberValue(row[columns.totalUSD]) : null;
          parsedPieces.push({
            code: String(code).trim(), description: String(description).trim(),
            serial: columns.serial >= 0 ? String(row[columns.serial] == null ? "" : row[columns.serial]).trim() : "",
            quantity: quantity, unitCOP: unitCOP, totalCOP: lineCOP || (unitCOP * quantity), totalUSD: lineUSD
          });
        }
        if (!parsedPieces.length) throw new Error("Encontré los encabezados, pero no detecté filas de piezas con código, descripción y cantidad válida.");
        pieces.splice(0, pieces.length, ...parsedPieces);
        totals.items = pieces.length;
        totals.units = pieces.reduce((sum, item) => sum + item.quantity, 0);
        totals.cop = pieces.reduce((sum, item) => sum + (item.totalCOP || item.unitCOP * item.quantity), 0);
        const hasUSD = pieces.some((item) => item.totalUSD != null);
        totals.usd = hasUSD ? pieces.reduce((sum, item) => sum + (item.totalUSD || 0), 0) : null;
        const equipmentSerial = firstNonEmpty([rows[0] && rows[0][0]]);
        if (equipmentSerial && !$("serialEquipo").value.trim()) $("serialEquipo").value = String(equipmentSerial).trim();
        renderTotals(); renderPreview();
        setNotice("Excel importado correctamente desde la hoja \"" + firstSheetName + "\". Se reconocieron " +
          formatNumber(totals.items, 0) + " ítems y " + formatNumber(totals.units, 0) + " unidades.", false);
      } catch (error) {
        pieces.splice(0, pieces.length); totals = { items: 0, units: 0, cop: 0, usd: null };
        renderTotals(); renderPreview(); setNotice(error.message || "No fue posible interpretar el Excel.", true);
      }
    };
    reader.readAsArrayBuffer(file);
  }
  function value(id) {
    const element = $(id);
    if (!element) return "";
    if (element.type === "date" && element.value) {
      const parts = element.value.split("-");
      return parts.length === 3 ? parts[2] + "-" + parts[1] + "-" + parts[0] : element.value;
    }
    return element.value || "";
  }
  function checkedNames(name) {
    return Array.from(document.querySelectorAll('input[name="' + name + '"]:checked')).map((input) => input.value);
  }
  function field(label, content, extraClass) {
    return '<div class="print-field ' + (extraClass || "") + '"><span class="label">' + escapeHtml(label) +
      '</span><span class="value">' + escapeHtml(content || " ") + '</span></div>';
  }
  function checkLine(label, isChecked) {
    return '<span class="print-check"><span class="print-square">' + (isChecked ? "X" : "") + '</span>' + escapeHtml(label) + '</span>';
  }
  function header() { return '<img class="print-header" src="assets/dicol-header.svg" alt="DICOL">'; }
  function footer() { return '<img class="print-footer" src="assets/dicol-footer.svg" alt="Información de contacto DICOL">'; }
  function makePageOne() {
    const reasons = checkedNames("motivo"), states = checkedNames("estado");
    return '<section class="print-page">' + header() + '<h1 class="print-title">ACTA TÉCNICA DE DESPIECE</h1>' +
      '<p class="print-subtitle">Desensamble de equipos y registro de piezas obtenidas</p><div class="print-rule"></div>' +
      '<div class="print-field-grid company">' + field("Empresa / razón social", value("empresa")) + field("NIT", value("nit")) + '</div>' +
      '<div class="print-section">1. DATOS GENERALES</div>' +
      '<div class="print-field-grid three">' + field("Número de acta", value("numeroActa")) + field("Fecha de desensamble (DD/MM/AAAA)", value("fechaDesensamble")) + field("Lugar / sede", value("lugarSede")) + '</div>' +
      '<div class="print-field-grid two">' + field("Referencia del equipo", value("referenciaEquipo")) + field("Serial del equipo", value("serialEquipo")) + '</div>' +
      field("Marca / descripción del equipo", value("marcaEquipo"), "small") +
      '<div class="print-section">2. DECLARACIÓN DE IMPORTACIÓN DE ORIGEN</div>' +
      '<p class="print-note">Se declara que el equipo objeto de la presente acta ingresó al país mediante la declaración de importación que se identifica a continuación, y que las piezas obtenidas del despiece conservan la trazabilidad de origen, soportada con los documentos que se adjuntan.</p>' +
      '<div class="print-field-grid three">' + field("N.º de declaración de importación", value("declaracionImportacion")) + field("Fecha de la declaración", value("fechaDeclaracion")) + field("País de origen", value("paisOrigen")) + '</div>' +
      field("Proveedor / exportador", value("proveedorExportador"), "small") +
      '<div class="print-checkbox-row">' + checkLine("Se adjunta copia de la declaración de importación", $("adjuntaDeclaracion").checked) + '</div>' +
      '<div class="print-section">3. MOTIVO DEL DESPIECE</div><div class="print-checkbox-row">' +
      checkLine("Daño irreparable", reasons.includes("Daño irreparable")) + checkLine("Obsolescencia", reasons.includes("Obsolescencia")) +
      checkLine("Aprovechamiento de repuestos", reasons.includes("Aprovechamiento de repuestos")) +
      checkLine("Baja de inventario", reasons.includes("Baja de inventario")) + checkLine("Otro", reasons.includes("Otro")) + '</div>' +
      field("Descripción / justificación", value("motivoDetalle"), "tall") +
      '<div class="print-section">4. RESPONSABLE TÉCNICO</div>' +
      '<div class="print-field-grid three">' + field("Nombre completo", value("responsableNombre")) + field("Cargo", value("responsableCargo")) + field("Documento de identidad", value("responsableDocumento")) + '</div>' +
      '<div class="print-section">5. ESTADO DEL EQUIPO</div><div class="print-checkbox-row">' +
      checkLine("Nuevo", states.includes("Nuevo")) + checkLine("Usado", states.includes("Usado")) +
      checkLine("Reacondicionado", states.includes("Reacondicionado")) + checkLine("Averiado", states.includes("Averiado")) +
      checkLine("Incompleto", states.includes("Incompleto")) + checkLine("Otro", states.includes("Otro")) + '</div>' +
      field("Observaciones sobre el estado (daños visibles, faltantes, funcionamiento previo)", value("observacionesEstado"), "tall") +
      footer() + '</section>';
  }
  function approvalBlock(title, fields) {
    return '<div class="print-approval"><h4>' + escapeHtml(title) + '</h4><div class="approval-content">' +
      '<div class="print-field-grid two">' + field(fields[0][0], fields[0][1]) + field(fields[1][0], fields[1][1]) + '</div>' +
      '<div class="print-field-grid two">' + field(fields[2][0], fields[2][1]) + field(fields[3][0], fields[3][1]) + '</div></div></div>';
  }
  function makePageTwo() {
    return '<section class="print-page">' + header() + '<div class="print-section">8. FIRMAS Y APROBACIONES</div>' +
      '<p class="print-note">Flujo: Ejecuta el desensamble &gt; Inventarios &gt; Gerencia &gt; Contadora &gt; Envío a Revisoría Fiscal.</p>' +
      approvalBlock("1. EJECUTA EL DESENSAMBLE", [["Nombre completo",value("ejecutaNombre")],["Cargo / documento",value("ejecutaCargoDocumento")],["Fecha (DD/MM/AAAA)",value("ejecutaFecha")],["Firma",value("ejecutaFirma")]]) +
      approvalBlock("2. APROBACIÓN - RESPONSABLE DE INVENTARIOS", [["Nombre completo",value("inventariosNombre")],["Cargo / documento",value("inventariosCargoDocumento")],["Fecha (DD/MM/AAAA)",value("inventariosFecha")],["Firma",value("inventariosFirma")]]) +
      approvalBlock("3. APROBACIÓN - GERENCIA", [["Nombre completo",value("gerenciaNombre")],["Cargo / documento",value("gerenciaCargoDocumento")],["Fecha (DD/MM/AAAA)",value("gerenciaFecha")],["Firma",value("gerenciaFirma")]]) +
      approvalBlock("4. APROBACIÓN - CONTADORA", [["Nombre completo",value("contadoraNombre")],["N.º tarjeta profesional",value("contadoraTarjeta")],["Fecha (DD/MM/AAAA)",value("contadoraFecha")],["Firma",value("contadoraFirma")]]) +
      '<div class="print-approval"><h4>5. ENVÍO A REVISORÍA FISCAL</h4><div class="approval-content"><div class="print-checkbox-row">' +
      checkLine("Acta firmada y completa", $("envioActaCompleta").checked) + checkLine("Se anexan fotografías y soportes de importación", $("envioFotografias").checked) +
      checkLine("Enviada por correo", $("envioCorreo").checked) + checkLine("Enviada en físico", $("envioFisico").checked) + '</div>' +
      '<div class="print-field-grid three">' + field("Fecha de envío",value("fechaEnvio")) + field("Enviado por",value("enviadoPor")) + field("Medio / N.º de guía o radicado",value("guiaRadicado")) + '</div>' +
      '<div class="print-field-grid three">' + field("Recibido por Revisoría Fiscal (nombre)",value("recibidoNombre")) + field("Fecha de recibido",value("fechaRecibido")) + field("T.P. revisor fiscal",value("tpRevisor")) + '</div>' +
      field("Firma / sello de recibido - Revisoría Fiscal",value("firmaRecibido"),"small") + '</div></div>' +
      '<p class="print-note">Con su firma, los intervinientes certifican que la información consignada en esta acta es veraz, que el desensamble se realizó en las condiciones descritas y que las piezas obtenidas fueron ingresadas al inventario conforme a los registros de la empresa.</p>' +
      footer() + '</section>';
  }
  function makePartsPage(pagePieces, startIndex, isLast) {
    const reference = value("serialEquipo") || value("referenciaEquipo");
    const rowsHtml = pagePieces.length ? pagePieces.map((item,index) => {
      const n = startIndex + index + 1;
      return '<tr><td class="col-number">' + n + '</td><td class="col-code">' + escapeHtml(item.code) +
        '</td><td class="col-description">' + escapeHtml(item.description) + '</td><td class="col-serial">' + escapeHtml(item.serial) +
        '</td><td class="col-qty">' + formatNumber(item.quantity,0) + '</td><td class="col-value">' + formatNumber(item.unitCOP,0) + '</td></tr>';
    }).join("") : '<tr><td colspan="6" style="text-align:center;padding:10mm">No se han importado piezas desde Excel.</td></tr>';
    const summary = isLast && pieces.length ? '<div class="print-summary">' +
      '<div class="print-total"><span class="label">Total de ítems</span><span class="value">' + formatNumber(totals.items,0) + '</span></div>' +
      '<div class="print-total"><span class="label">Total de unidades</span><span class="value">' + formatNumber(totals.units,0) + '</span></div>' +
      '<div class="print-total estimated"><span class="label">Valor total estimado</span><span class="value">' + formatCOP(totals.cop) +
      (totals.usd == null ? "" : '<br><small>' + formatUSD(totals.usd) + '</small>') + '</span></div></div>' +
      '<div class="print-observations"><strong>OBSERVACIONES SOBRE LAS PIEZAS (TRASLADO A BODEGA, DESTINO DE DESECHOS, PIEZAS FALTANTES)</strong>' +
      escapeHtml(value("observacionesPiezas") || " ") + '</div>' : "";
    return '<section class="print-page">' + header() + '<div class="print-table-title">6. RELACIÓN DE PIEZAS OBTENIDAS</div>' +
      '<p class="print-table-meta"><strong>Referencia del equipo:</strong> ' + escapeHtml(reference) + ' &nbsp; | &nbsp; Valor unitario en COP, según costeo de Contabilidad.</p>' +
      '<table class="parts-table"><thead><tr><th class="col-number">N.º</th><th class="col-code">Código interno</th><th class="col-description">Descripción de la pieza</th>' +
      '<th class="col-serial">Serial / Part No.</th><th class="col-qty">Cant.</th><th class="col-value">Valor unit. (COP)</th></tr></thead><tbody>' + rowsHtml + '</tbody></table>' +
      summary + footer() + '</section>';
  }
  function buildPrintDocument() {
    const root = $("print-document"), pageSize = 27, pages = [];
    for (let index = 0; index < pieces.length; index += pageSize) pages.push(pieces.slice(index,index + pageSize));
    if (!pages.length) pages.push([]);
    const tablePages = pages.map((rows,index) => makePartsPage(rows,index * pageSize,index === pages.length - 1)).join("");
    root.innerHTML = makePageOne() + makePageTwo() + tablePages;
  }
  function showTab(name) {
    document.querySelectorAll(".tab").forEach((tab) => tab.classList.toggle("active",tab.dataset.tab === name));
    document.querySelectorAll(".tab-panel").forEach((panel) => panel.classList.toggle("active",panel.id === "panel-" + name));
  }
  function printAct() { buildPrintDocument(); window.print(); }
  document.querySelectorAll(".tab").forEach((tab) => tab.addEventListener("click",() => showTab(tab.dataset.tab)));
  document.querySelectorAll("[data-go]").forEach((button) => button.addEventListener("click",() => showTab(button.dataset.go)));
  $("excelFile").addEventListener("change",function(event) {
    const file = event.target.files && event.target.files[0];
    if (!file) return;
    if (!/\.(xlsx|xls|xlsm)$/i.test(file.name)) { setNotice("Selecciona un archivo de Excel (.xlsx, .xls o .xlsm).",true); return; }
    readExcel(file);
  });
  $("printButton").addEventListener("click",printAct);
  $("printButtonBottom").addEventListener("click",printAct);
  window.addEventListener("beforeprint",() => $("print-document").setAttribute("aria-hidden","false"));
  window.addEventListener("afterprint",() => $("print-document").setAttribute("aria-hidden","true"));
  renderTotals();
})();