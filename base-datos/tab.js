import { GOOGLE_DATABASE } from "../js/config.js";
import { loadGoogleSheetWorkbook } from "../js/google-sheets.js";
import {
  excelDate,
  normalizeHeader,
  pad,
  parseSpanishNumber,
} from "../js/formats.js";

const DATASETS = {
  balance: {
    label: "Balance de poblaciones",
    sheet: GOOGLE_DATABASE.sheets.balancePoblaciones,
    download: "BD_Balance_Poblaciones_modificado.xlsx",
    cols: [
      "FECHA",
      "COD_DISP",
      "NOM_DISP",
      "POBLA",
      "COD_SEÑAL",
      "CMD",
      "CMES",
      "OBS",
    ],
    labels: {
      FECHA: "Fecha",
      COD_DISP: "Código disp.",
      NOM_DISP: "Nombre dispositivo",
      POBLA: "Población",
      COD_SEÑAL: "Código señal",
      CMD: "CMD",
      CMES: "CMES",
      OBS: "Estado",
    },
    numeric: ["CMD", "CMES"],
    notes: "OBS",
  },
  red: {
    label: "Datos de la Red",
    sheet: GOOGLE_DATABASE.sheets.datosRed,
    download: "BD_Datos_Red_modificado.xlsx",
    cols: [
      "FECHA",
      "ID",
      "TIPO",
      "SUBTIPO",
      "PROCEDENCIA_1",
      "PROCEDENCIA_2",
      "MEDICION",
      "AJUSTE",
      "OBSERVACIONES",
    ],
    labels: {
      FECHA: "Fecha",
      ID: "ID",
      TIPO: "Tipo",
      SUBTIPO: "Subtipo",
      PROCEDENCIA_1: "Procedencia 1",
      PROCEDENCIA_2: "Procedencia 2",
      MEDICION: "Medición",
      AJUSTE: "Ajuste",
      OBSERVACIONES: "Observaciones",
    },
    numeric: ["ID", "MEDICION", "AJUSTE"],
    notes: "OBSERVACIONES",
  },
  longitud: {
    label: "Longitud de la Red",
    sheet: GOOGLE_DATABASE.sheets.longitudRed,
    download: "BD_Longitud_Red_modificado.xlsx",
    cols: ["FECHA", "COD", "POBLACIÓN", "Longitud de red (km)"],
    labels: {
      FECHA: "Fecha",
      COD: "Código",
      POBLACIÓN: "Población",
      "Longitud de red (km)": "Longitud de red (km)",
    },
    numeric: ["Longitud de red (km)"],
    notes: null,
  },
  chg: {
    label: "CHG Población",
    sheet: GOOGLE_DATABASE.sheets.chgPoblacion,
    download: "BD_CHG_Poblacion_modificado.xlsx",
    cols: ["Año", "POBLACIÓN", "Nº Habitantes", "Referencia"],
    labels: {
      Año: "Año",
      POBLACIÓN: "Población",
      "Nº Habitantes": "Nº habitantes",
      Referencia: "Referencia",
    },
    numeric: ["Año", "Nº Habitantes"],
    notes: null,
    special: "chg",
  },
  acucon: {
    label: "Datos ACUCON",
    sheet: GOOGLE_DATABASE.sheets.datosAcucon,
    download: "BD_Datos_ACUCON_modificado.xlsx",
    cols: [
      "Fecha",
      "FECHA DATOS",
      "Población",
      "Archivo fuente de datos de facturación",
      "CP_NOCTURNO DOMÉSTICO",
      "CP_NOCTURNO INDUSTRIAL",
      "CP_NOCTURNO OFICIAL",
      "CP_DIURNO DOMÉSTICO",
      "CP_DIURNO INDUSTRIAL",
      "CP_DIURNO OFICIAL",
      "AC_NOCTURNO DOMÉSTICO",
      "AC_NOCTURNO INDUSTRIAL",
      "AC_NOCTURNO OFICIAL",
      "AC_DIURNO DOMÉSTICO",
      "AC_DIURNO INDUSTRIAL",
      "AC_DIURNO OFICIAL",
      "TOTAL AC+CP",
    ],
    labels: {
      Fecha: "Fecha",
      "FECHA DATOS": "Fecha datos",
      Población: "Población",
      "Archivo fuente de datos de facturación": "Archivo fuente",
      "CP_NOCTURNO DOMÉSTICO": "CP nocturno<br>doméstico",
      "CP_NOCTURNO INDUSTRIAL": "CP nocturno<br>industrial",
      "CP_NOCTURNO OFICIAL": "CP nocturno<br>oficial",
      "CP_DIURNO DOMÉSTICO": "CP diurno<br>doméstico",
      "CP_DIURNO INDUSTRIAL": "CP diurno<br>industrial",
      "CP_DIURNO OFICIAL": "CP diurno<br>oficial",
      "AC_NOCTURNO DOMÉSTICO": "AC nocturno<br>doméstico",
      "AC_NOCTURNO INDUSTRIAL": "AC nocturno<br>industrial",
      "AC_NOCTURNO OFICIAL": "AC nocturno<br>oficial",
      "AC_DIURNO DOMÉSTICO": "AC diurno<br>doméstico",
      "AC_DIURNO INDUSTRIAL": "AC diurno<br>industrial",
      "AC_DIURNO OFICIAL": "AC diurno<br>oficial",
      "TOTAL AC+CP": "TOTAL<br>AC+CP",
    },
    /*
     * Todos los valores de ACUCON, incluido TOTAL AC+CP,
     * se leen directamente desde Google Sheets.
     * TOTAL AC+CP ya no se recalcula en esta aplicación.
     */
    numeric: [
      "CP_NOCTURNO DOMÉSTICO",
      "CP_NOCTURNO INDUSTRIAL",
      "CP_NOCTURNO OFICIAL",
      "CP_DIURNO DOMÉSTICO",
      "CP_DIURNO INDUSTRIAL",
      "CP_DIURNO OFICIAL",
      "AC_NOCTURNO DOMÉSTICO",
      "AC_NOCTURNO INDUSTRIAL",
      "AC_NOCTURNO OFICIAL",
      "AC_DIURNO DOMÉSTICO",
      "AC_DIURNO INDUSTRIAL",
      "AC_DIURNO OFICIAL",
      "TOTAL AC+CP",
    ],
    notes: null,
    dateCols: ["Fecha", "FECHA DATOS"],
  },
  carnf: {
    label: "Datos CARNF",
    sheet: GOOGLE_DATABASE.sheets.datosCarnf,
    download: "BD_Datos_CARNF_modificado.xlsx",
    cols: [
      "FECHA",
      "FECHA DATOS",
      "COD POBLACIÓN",
      "POBLACIÓN",
      "CONSUMOS PROPIOS",
      "PURGAS CON CONTADOR AQUA-WS",
      "RIEGOS Y BALDEO MUNICIPAL",
      "ZONAS DEPRIMIDAS Y EVENTOS",
      "TOTAL AGUA REGISTRADA NO FACTURADA (ARNF)",
      "MANTENIMIENTO (INTERVENCIONES DE REDES)",
      "PURGAS SIN CONTADOR",
      "PUNTOS MEDIDA CLORO",
      "TOTAL AGUA NO REGISTRADA NO FACTURADA (ANRNF)",
      "FUGAS EN INTERVENCIONES DE REDES (PÉRDIDAS EVITABLES)",
    ],
    labels: {
      FECHA: "Fecha",
      "FECHA DATOS": "Fecha datos",
      "COD POBLACIÓN": "Código población",
      POBLACIÓN: "Población",
      "CONSUMOS PROPIOS": "Consumos propios",
      "PURGAS CON CONTADOR AQUA-WS": "Purgas con contador AQUA-WS",
      "RIEGOS Y BALDEO MUNICIPAL": "Riegos y baldeo municipal",
      "ZONAS DEPRIMIDAS Y EVENTOS": "Zonas deprimidas y eventos",
      "TOTAL AGUA REGISTRADA NO FACTURADA (ARNF)":
        "TOTAL AGUA REGISTRADA<br>NO FACTURADA (ARNF)",
      "MANTENIMIENTO (INTERVENCIONES DE REDES)":
        "Mantenimiento<br>(intervenciones de redes)",
      "PURGAS SIN CONTADOR": "Purgas sin contador",
      "PUNTOS MEDIDA CLORO": "Puntos medida cloro",
      "TOTAL AGUA NO REGISTRADA NO FACTURADA (ANRNF)":
        "TOTAL AGUA NO REGISTRADA<br>NO FACTURADA (ANRNF)",
      "FUGAS EN INTERVENCIONES DE REDES (PÉRDIDAS EVITABLES)":
        "Fugas en intervenciones de redes<br>(pérdidas evitables)",
    },
    numeric: [
      "CONSUMOS PROPIOS",
      "PURGAS CON CONTADOR AQUA-WS",
      "RIEGOS Y BALDEO MUNICIPAL",
      "ZONAS DEPRIMIDAS Y EVENTOS",
      "TOTAL AGUA REGISTRADA NO FACTURADA (ARNF)",
      "MANTENIMIENTO (INTERVENCIONES DE REDES)",
      "PURGAS SIN CONTADOR",
      "PUNTOS MEDIDA CLORO",
      "TOTAL AGUA NO REGISTRADA NO FACTURADA (ANRNF)",
      "FUGAS EN INTERVENCIONES DE REDES (PÉRDIDAS EVITABLES)",
    ],
    notes: null,
    dateCols: ["FECHA", "FECHA DATOS"],
    /*
     * Las columnas I y M se leen directamente desde Google Sheets:
     * - TOTAL AGUA REGISTRADA NO FACTURADA (ARNF)
     * - TOTAL AGUA NO REGISTRADA NO FACTURADA (ANRNF)
     *
     * Ya no se recalculan en esta aplicación.
     */
  },
  aforos: {
    label: "Datos Aforos y Pérdidas",
    sheet: GOOGLE_DATABASE.sheets.datosAforosPerdidas,
    download: "BD_Datos_Aforos_y_Perdidas_modificado.xlsx",
    cols: [
      "FECHA",
      "FECHA DATOS",
      "CÓDIGO POBLACIÓN",
      "POBLACIÓN",
      "AFOROS NO Registrado Facturado (Bastones)",
      "AFOROS NO Registrado NO Facturado",
      "PÉRIDAS APARENTES (%)",
      "PÉRDIDAS APARENTES (Imprecisión)",
      "Perdidas Tecnicas Mínimas (UARL) (Pérd. Reales)",
    ],
    labels: {
      FECHA: "Fecha",
      "FECHA DATOS": "Fecha datos",
      "CÓDIGO POBLACIÓN": "Código<br>población",
      POBLACIÓN: "Población",
      "AFOROS NO Registrado Facturado (Bastones)":
        "Aforos no registrado<br>facturado (Bastones)",
      "AFOROS NO Registrado NO Facturado":
        "Aforos no registrado<br>no facturado",
      "PÉRIDAS APARENTES (%)": "Pérdidas aparentes<br>(%)",
      "PÉRDIDAS APARENTES (Imprecisión)": "Pérdidas aparentes<br>(Imprecisión)",
      "Perdidas Tecnicas Mínimas (UARL) (Pérd. Reales)":
        "Pérdidas técnicas mínimas (UARL)<br>(Pérd. reales)",
    },
    numeric: [
      "AFOROS NO Registrado Facturado (Bastones)",
      "AFOROS NO Registrado NO Facturado",
      "PÉRIDAS APARENTES (%)",
      "PÉRDIDAS APARENTES (Imprecisión)",
      "Perdidas Tecnicas Mínimas (UARL) (Pérd. Reales)",
    ],
    notes: null,
    dateCols: ["FECHA", "FECHA DATOS"],
  },
};
let activeKey = "balance",
  rows = [],
  filtered = [],
  page = 1,
  editingId = null,
  sortColumn = "FECHA",
  sortDirection = "asc";
const stores = {
    balance: { rows: null, changes: 0 },
    red: { rows: null, changes: 0 },
    longitud: { rows: null, changes: 0 },
    chg: { rows: null, changes: 0, lookup: [], info: [] },
    acucon: { rows: null, changes: 0 },
    carnf: { rows: null, changes: 0 },
    aforos: { rows: null, changes: 0 },
  },
  $ = (id) => document.getElementById(id),
  cfg = () => DATASETS[activeKey];
const esc = (v) =>
  String(v ?? "").replace(
    /[&<>'"]/g,
    (c) =>
      ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "'": "&#39;", '"': "&quot;" })[
        c
      ],
  );
const displayDate = (v) => {
  const s = excelDate(v);
  return s ? `${s.slice(8, 10)}/${s.slice(5, 7)}/${s.slice(0, 4)}` : "";
};
const num = (value, decimals = 2) => {
  if (value == null || value === "") {
    return "";
  }
  const number =
    typeof value === "number"
      ? value
      : parseSpanishNumber(value);
  if (!Number.isFinite(number)) {
    return String(value);
  }
  const factor = 10 ** decimals;
  let rounded =
    Math.round((number + Number.EPSILON) * factor) /
    factor;
  /* Evita mostrar -0 y -0,00.*/
  if (Object.is(rounded, -0) || rounded === 0) {
    rounded = 0;
  }
  /* Los valores originalmente enteros se presentan
   * sin decimales. Los no enteros mantienen dos decimales,
   * aunque el redondeo final sea un número entero.*/
  const displayDecimals = Number.isInteger(number)
    ? 0
    : decimals;
  return rounded.toLocaleString("es-ES", {
    minimumFractionDigits: displayDecimals,
    maximumFractionDigits: displayDecimals,
    useGrouping: "always",
  });
};
const isDateCol = (x) => x === "FECHA" || (cfg().dateCols || []).includes(x);
function visibleCols(c = cfg()) { return activeKey === "red" ? c.cols.filter((x) => x !== "ID") : c.cols; }
function calculateTotal(row, c = cfg()) {
  const totals =
    c.totalCols ||
    c.calculatedTotals ||
    (c.totalCol ? [{ col: c.totalCol, sumCols: c.sumCols }] : []);
  totals.forEach((total) => {
    const value = total.sumCols.reduce((sum, col) => {
      const n = Number(row[col]);
      return sum + (Number.isFinite(n) ? n : 0);
    }, 0);
    row[total.col] = Math.round((value + Number.EPSILON) * 100) / 100;
  });
}
function isCalculatedCol(c, x) {
  return (
    x === c.totalCol ||
    (c.totalCols || c.calculatedTotals || []).some((t) => t.col === x)
  );
}
function calculatedRowsFromSheet(ws, c) {
  const data = XLSX.utils.sheet_to_json(ws, {
      header: 1,
      defval: "",
      raw: true,
    }),
    headers = data[0].map(normalizeHeader),
    index = new Map(headers.map((h, i) => [h, i]));
  return data
    .slice(1)
    .filter((a) => a.some((v) => v !== "" && v != null))
    .map((a, i) => {
      const o = { _id: i + 1 };
      c.cols.forEach((x) => {
        const v = a[index.get(normalizeHeader(x))];
        if (c.dateCols.includes(x)) o[x] = excelDate(v);
        else if (c.numeric.includes(x) && !isCalculatedCol(c, x)) {
          o[x] = parseSpanishNumber(v);
        } else o[x] = v ?? "";
      });
      calculateTotal(o, c);
      return o;
    });
}
function toast(t) {
  $("toast").textContent = t;
  $("toast").classList.add("show");
  setTimeout(() => $("toast").classList.remove("show"), 2300);
}
function dirty() {
  const st = stores[activeKey];
  st.changes++;
  const badgeIds = {
    balance: "dirtyBadgeBalance",
    red: "dirtyBadgeRed",
    longitud: "dirtyBadgeLongitud",
    chg: "dirtyBadgeChg",
    acucon: "dirtyBadgeAcucon",
    carnf: "dirtyBadgeCarnf",
    aforos: "dirtyBadgeAforos",
  };
  const b = $(badgeIds[activeKey]);
  b.hidden = false;
  b.textContent = `${st.changes} cambio${st.changes === 1 ? "" : "s"}`;
}
function build() {
  const c = cfg();
  $("headRow").innerHTML =
    visibleCols(c)
      .map(
        (x) =>
          `<th><button class="sortButton" data-sort="${x}">${c.labels[x]} <span class="sortIcon">↕</span></button></th>`,
      )
      .join("") + "<th>Acciones</th>";
  $("headRow")
    .querySelectorAll("[data-sort]")
    .forEach((b) => (b.onclick = () => changeSort(b.dataset.sort)));
  $("filterRow").innerHTML =
    visibleCols(c)
      .map((x) => `<th><input data-col="${x}" placeholder="Filtrar..."></th>`)
      .join("") + "<th></th>";
  $("filterRow")
    .querySelectorAll("input")
    .forEach(
      (el) =>
        (el.oninput = () => {
          page = 1;
          applyFilters();
        }),
    );
  const isChg = activeKey === "chg",
    dateKey = activeKey === "acucon" ? "Fecha" : "FECHA";
  $("monthFilter").closest("label").hidden = isChg;
  const ys = [
    ...new Set(
      rows
        .map((r) =>
          isChg ? String(r["Año"] ?? "") : String(r[dateKey] ?? "").slice(0, 4),
        )
        .filter(Boolean),
    ),
  ].sort();
  $("yearFilter").innerHTML =
    '<option value="">Todos</option>' +
    ys.map((y) => `<option>${y}</option>`).join("");
  $("monthFilter").innerHTML =
    '<option value="">Todos</option>' +
    [
      "Enero",
      "Febrero",
      "Marzo",
      "Abril",
      "Mayo",
      "Junio",
      "Julio",
      "Agosto",
      "Septiembre",
      "Octubre",
      "Noviembre",
      "Diciembre",
    ]
      .map((m, i) => `<option value="${pad(i + 1)}">${m}</option>`)
      .join("");
}
function compare(a, b, col) {
  let av = a[col] ?? "",
    bv = b[col] ?? "";
  if (isDateCol(col)) {
    av = excelDate(av);
    bv = excelDate(bv);
  } else if (cfg().numeric.includes(col)) {
    av = Number(av) || 0;
    bv = Number(bv) || 0;
  } else {
    av = String(av).toLocaleLowerCase("es");
    bv = String(bv).toLocaleLowerCase("es");
  }
  return av < bv ? -1 : av > bv ? 1 : 0;
}
function changeSort(col) {
  sortDirection =
    sortColumn === col && sortDirection === "asc" ? "desc" : "asc";
  sortColumn = col;
  page = 1;
  applyFilters();
}
function applyFilters() {
  const c = cfg(),
    y = $("yearFilter").value,
    m = $("monthFilter").value,
    g = $("globalFilter").value.trim().toLowerCase(),
    cf = {};
  $("filterRow")
    .querySelectorAll("input")
    .forEach((i) => (cf[i.dataset.col] = i.value.trim().toLowerCase()));
  filtered = rows.filter(
    (r) =>
      (!y ||
        (activeKey === "chg"
          ? String(r["Año"]) === y
          : String(r[activeKey === "acucon" ? "Fecha" : "FECHA"] ?? "").slice(
              0,
              4,
            ) === y)) &&
      (!m ||
        activeKey === "chg" ||
        String(r[activeKey === "acucon" ? "Fecha" : "FECHA"] ?? "").slice(
          5,
          7,
        ) === m) &&
      (!g ||
        c.cols.some((x) =>
          String(r[x] ?? "")
            .toLowerCase()
            .includes(g),
        )) &&
      c.cols.every(
        (x) =>
          !cf[x] ||
          String(isDateCol(x) ? displayDate(r[x]) : (r[x] ?? ""))
            .toLowerCase()
            .includes(cf[x]),
      ),
  );
  filtered.sort(
    (a, b) => compare(a, b, sortColumn) * (sortDirection === "asc" ? 1 : -1),
  );
  $("headRow")
    .querySelectorAll("[data-sort]")
    .forEach((b) => {
      b.querySelector(".sortIcon").textContent =
        b.dataset.sort === sortColumn
          ? sortDirection === "asc"
            ? "▲"
            : "▼"
          : "↕";
      b.classList.toggle("active", b.dataset.sort === sortColumn);
    });
  page = Math.min(
    page,
    Math.max(1, Math.ceil(filtered.length / +$("pageSize").value)),
  );
  render();
}
function noteCell(v) {
  const t = String(v ?? "").trim();
  return t
    ? `<span class="observationWrapper"><span class="statusBadge incident">Observación</span><span class="observationTooltip">${esc(t)}</span></span>`
    : '<span class="statusBadge normal">Normal</span>';
}
function render() {
  const c = cfg(),
    size = +$("pageSize").value,
    start = (page - 1) * size,
    list = filtered.slice(start, start + size);
  $("tableBody").innerHTML =
    list
      .map(
        (r) =>
          `<tr>${visibleCols(c).map((x) => (x === c.notes ? `<td class="statusCell">${noteCell(r[x])}</td>` : isDateCol(x) ? `<td>${displayDate(r[x])}</td>` : c.numeric.includes(x) || c.sumCols?.includes(x) ? `<td>${num(r[x], activeKey === "red" && x === "ID" ? 0 : 2)}</td>` : `<td>${esc(r[x])}</td>`)).join("")}<td class="actions"><button class="iconAction edit" onclick="openEdit(${r._id})" title="Editar"><svg viewBox="0 0 24 24"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg></button><button class="iconAction delete" onclick="removeRow(${r._id})" title="Eliminar"><svg viewBox="0 0 24 24"><path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="M19 6l-1 14H6L5 6"/><path d="M10 11v5M14 11v5"/></svg></button></td></tr>`,
      )
      .join("") ||
    `<tr><td colspan="${visibleCols(c).length + 1}">Sin resultados</td></tr>`;
  const pages = Math.max(1, Math.ceil(filtered.length / size));
  $("rowCount").textContent =
    `${filtered.length.toLocaleString("es-ES")} registros`;
  $("pageInfo").textContent = `Página ${page} de ${pages}`;
  $("prevPage").disabled = page <= 1;
  $("nextPage").disabled = page >= pages;
}
function autocompleteValues(key, field) {
  const map = {
    balance: { COD_DISP: "COD_DISP" }, red: { PROCEDENCIA_2: "PROCEDENCIA_2" },
    longitud: { COD: "COD" }, acucon: { Población: "Población" },
    carnf: { "COD POBLACIÓN": "COD POBLACIÓN" }, aforos: { "CÓDIGO POBLACIÓN": "CÓDIGO POBLACIÓN" },
  };
  const source = map[key]?.[field];
  if (!source) return [];
  return [...new Set(rows.map(r => String(r[source] ?? "").trim()).filter(Boolean))]
    .sort((a,b) => a.localeCompare(b,"es",{numeric:true,sensitivity:"base"}));
}
function relatedPopulation(codeField, populationField, code, currentId = null) {
  const target=String(code??"").trim().toLocaleLowerCase("es");
  if(!target) return null;
  for(let i=rows.length-1;i>=0;i--){
    const row=rows[i];
    if(row._id!==currentId && String(row[codeField]??"").trim().toLocaleLowerCase("es")===target) return row[populationField]??"";
  }
  return null;
}
function initializeFieldLists() {
  document.querySelectorAll("#editFields .autocomplete-box").forEach((box) => {
    const input = box.querySelector("input");
    const button = box.querySelector(".autocomplete-arrow");
    const menu = box.querySelector(".autocomplete-menu");
    const floating = activeKey === "chg" || activeKey === "longitud";
    let values = autocompleteValues(activeKey, input.name);

    if (box.dataset.values) {
      try {
        const embeddedValues = JSON.parse(box.dataset.values);
        if (Array.isArray(embeddedValues)) values = embeddedValues;
      } catch (error) {
        console.warn("No se pudo leer el listado del campo", input.name, error);
      }
    }

    const positionMenu = () => {
      if (!floating || !menu.classList.contains("open")) return;
      const rect = box.getBoundingClientRect();
      const margin = 12;
      const availableBelow = window.innerHeight - rect.bottom - margin;
      const availableAbove = rect.top - margin;
      const openAbove = availableBelow < 220 && availableAbove > availableBelow;
      const available = openAbove ? availableAbove - 8 : availableBelow - 8;
      menu.style.left = `${Math.max(margin, Math.min(rect.left, window.innerWidth - rect.width - margin))}px`;
      menu.style.width = `${rect.width}px`;
      menu.style.maxHeight = `${Math.max(160, Math.min(360, available))}px`;
      menu.style.top = openAbove ? "auto" : `${rect.bottom + 4}px`;
      menu.style.bottom = openAbove ? `${window.innerHeight - rect.top + 4}px` : "auto";
    };

    const close = () => {
      if (typeof menu.hidePopover === "function" && menu.matches(":popover-open")) {
        menu.hidePopover();
      }
      menu.classList.remove("open", "autocomplete-menu-floating");
      menu.removeAttribute("popover");
      menu.removeAttribute("style");
    };

    const render = (all = false) => {
      const typed = input.value.trim().toLocaleLowerCase("es");
      const matches = values.filter(
        (value) => all || !typed || value.toLocaleLowerCase("es").startsWith(typed),
      );
      menu.innerHTML = matches.length
        ? matches
            .map(
              (value) =>
                `<button type="button" class="autocomplete-option" data-value="${esc(value)}">${esc(value)}</button>`,
            )
            .join("")
        : `<span class="autocomplete-empty">Valor nuevo. Completa libremente los campos relacionados.</span>`;

      menu.classList.add("open");
      if (floating) {
        menu.setAttribute("popover", "manual");
        menu.classList.add("autocomplete-menu-floating");
        if (typeof menu.showPopover === "function" && !menu.matches(":popover-open")) {
          menu.showPopover();
        }
        positionMenu();
      }
    };

    const select = (value) => {
      input.value = value;
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new Event("change", { bubbles: true }));
      close();
      input.focus();
    };

    button.addEventListener("click", (event) => {
      event.preventDefault();
      event.stopPropagation();
      menu.classList.contains("open") ? close() : render(true);
    });
    input.addEventListener("input", () => render(false));
    input.addEventListener("keydown", (event) => {
      if (event.key === "Escape") close();
    });
    menu.addEventListener("click", (event) => {
      const option = event.target.closest(".autocomplete-option");
      if (option) select(option.dataset.value);
    });
    menu.addEventListener("pointerdown", (event) => event.stopPropagation());
    menu.addEventListener(
      "wheel",
      (event) => {
        event.preventDefault();
        event.stopPropagation();
        menu.scrollTop += event.deltaY;
      },
      { passive: false },
    );
    document.addEventListener("pointerdown", (event) => {
      if (!box.contains(event.target) && !menu.contains(event.target)) close();
    });
    window.addEventListener("resize", positionMenu);
    $("editDialog")?.addEventListener("close", close, { once: true });
  });
}
function redOriginLookup(origin2, currentId = null) {
  const normalized = String(origin2 ?? "").trim().toLocaleLowerCase("es");
  if (!normalized) return null;
  for (let i = rows.length - 1; i >= 0; i--) {
    const row = rows[i];
    if (row._id === currentId) continue;
    if (String(row.PROCEDENCIA_2 ?? "").trim().toLocaleLowerCase("es") === normalized) return row;
  }
  return null;
}
function balanceDeviceLookup(code, currentId = null) {
  const normalized = String(code ?? "").trim().toLocaleLowerCase("es");
  if (!normalized) return null;
  for (let i = rows.length - 1; i >= 0; i--) {
    const row = rows[i];
    if (row._id === currentId) continue;
    if (String(row.COD_DISP ?? "").trim().toLocaleLowerCase("es") === normalized) return row;
  }
  return null;
}
const ACUCON_TOTAL_FIELDS = [
  "CP_NOCTURNO DOMÉSTICO", "CP_NOCTURNO INDUSTRIAL", "CP_NOCTURNO OFICIAL",
  "CP_DIURNO DOMÉSTICO", "CP_DIURNO INDUSTRIAL", "CP_DIURNO OFICIAL",
  "AC_NOCTURNO DOMÉSTICO", "AC_NOCTURNO INDUSTRIAL", "AC_NOCTURNO OFICIAL",
  "AC_DIURNO DOMÉSTICO", "AC_DIURNO INDUSTRIAL", "AC_DIURNO OFICIAL",
];
function calculateAcuconTotal(source) {
  const total = ACUCON_TOTAL_FIELDS.reduce((sum, field) => {
    const value = typeof source?.get === "function" ? source.get(field) : source?.[field];
    const number = parseSpanishNumber(value);
    return sum + (Number.isFinite(number) ? number : 0);
  }, 0);
  return Math.round((total + Number.EPSILON) * 100) / 100;
}
function recalculateAcuconTotal() {
  if (activeKey !== "acucon") return;
  const form = $("editFields");
  const total = form.querySelector('[name="TOTAL AC+CP"]');
  if (!total) return;
  const values = new Map(ACUCON_TOTAL_FIELDS.map(field => [field, form.querySelector(`[name="${field}"]`)?.value ?? ""]));
  total.value = String(calculateAcuconTotal(values));
}
const CARNF_ARNF_FIELDS = ["CONSUMOS PROPIOS", "PURGAS CON CONTADOR AQUA-WS", "RIEGOS Y BALDEO MUNICIPAL", "ZONAS DEPRIMIDAS Y EVENTOS"];
const CARNF_ANRNF_FIELDS = ["MANTENIMIENTO (INTERVENCIONES DE REDES)", "PURGAS SIN CONTADOR", "PUNTOS MEDIDA CLORO"];
function calculateCarnfTotal(source, fields) {
  const total = fields.reduce((sum, field) => {
    const value = typeof source?.get === "function" ? source.get(field) : source?.[field];
    const number = parseSpanishNumber(value);
    return sum + (Number.isFinite(number) ? number : 0);
  }, 0);
  return Math.round((total + Number.EPSILON) * 100) / 100;
}
function recalculateCarnfTotals() {
  if (activeKey !== "carnf") return;
  const form = $("editFields");
  const values = new Map([...CARNF_ARNF_FIELDS, ...CARNF_ANRNF_FIELDS].map((field) => [field, form.querySelector(`[name="${field}"]`)?.value ?? ""]));
  const arnf = form.querySelector('[name="TOTAL AGUA REGISTRADA NO FACTURADA (ARNF)"]');
  const anrnf = form.querySelector('[name="TOTAL AGUA NO REGISTRADA NO FACTURADA (ANRNF)"]');
  if (arnf) arnf.value = String(calculateCarnfTotal(values, CARNF_ARNF_FIELDS));
  if (anrnf) anrnf.value = String(calculateCarnfTotal(values, CARNF_ANRNF_FIELDS));
}
function carnfPopulationLookup(code, currentId = null) {
  const normalized = String(code ?? "").trim().toLocaleLowerCase("es");
  if (!normalized) return null;
  for (let i = rows.length - 1; i >= 0; i--) {
    const row = rows[i];
    if (row._id !== currentId && String(row["COD POBLACIÓN"] ?? "").trim().toLocaleLowerCase("es") === normalized) return row;
  }
  return null;
}
function daysInSelectedMonth(monthValue) {
  const match = /^(\d{4})-(\d{2})/.exec(String(monthValue ?? ""));
  return match ? new Date(Number(match[1]), Number(match[2]), 0).getDate() : 0;
}
function recalculateBalanceCmd() {
  if (activeKey !== "balance") return;
  const fields = $("editFields");
  const dateInput = fields.querySelector('[name="FECHA"]');
  const cmesInput = fields.querySelector('[name="CMES"]');
  const cmdInput = fields.querySelector('[name="CMD"]');
  if (!dateInput || !cmesInput || !cmdInput) return;
  const days = daysInSelectedMonth(dateInput.value);
  const cmes = parseSpanishNumber(cmesInput.value);
  cmdInput.value = days && Number.isFinite(cmes)
    ? String(Math.round((cmes / days + Number.EPSILON) * 1000000) / 1000000)
    : "";
}
function openEdit(id) {
  const c = cfg();
  editingId = id;
  const r =
    id == null
      ? Object.fromEntries(
          c.cols.map((x) => [
            x,
            isDateCol(x)
              ? excelDate(new Date())
              : c.numeric.includes(x)
                ? 0
                : "",
          ]),
        )
      : rows.find((x) => x._id === id);
  $("modalTitle").textContent =
    id == null ? "Añadir registro" : "Editar registro";
  const editorCols = activeKey === "red" ? c.cols.filter((x) => x !== "ID") : c.cols;
  $("editFields").innerHTML = editorCols
    .map((x) => {
      if (activeKey === "chg" && x === "POBLACIÓN") {
        const values = [
          ...new Set(
            stores.chg.lookup
              .map((v) => String(v.POBLACIÓN ?? "").trim())
              .filter(Boolean),
          ),
        ].sort((a, b) => a.localeCompare(b, "es"));
        const tooltip = "Al seleccionar Población se autocompleta Referencia.";
        return `<label class="field-with-tooltip">${c.labels[x]}<span class="autocomplete-box" data-values="${esc(JSON.stringify(values))}"><input name="${x}" type="text" value="${esc(r[x])}" autocomplete="off" aria-describedby="tip-chg-poblacion"><button type="button" class="autocomplete-arrow" aria-label="Mostrar listado">▼</button><span class="autocomplete-menu" role="listbox"></span></span><span id="tip-chg-poblacion" class="field-tooltip" role="tooltip">${tooltip}</span></label>`;
      }
      if (activeKey === "balance" && x === "CMD")
        return `<label>${c.labels[x]}<input name="${x}" type="number" step="any" value="${esc(r[x])}" readonly title="Se calcula automaticamente como CMES dividido entre los dias del mes"></label>`;
      if (activeKey === "acucon" && x === "TOTAL AC+CP")
        return `<label>${c.labels[x]}<input name="${x}" type="number" step="any" value="${esc(r[x])}" readonly aria-readonly="true" tabindex="-1" title="Se calcula automáticamente sumando todos los valores AC y CP"></label>`;
      if (activeKey === "carnf" && (x === "TOTAL AGUA REGISTRADA NO FACTURADA (ARNF)" || x === "TOTAL AGUA NO REGISTRADA NO FACTURADA (ANRNF)"))
        return `<label>${c.labels[x]}<input name="${x}" type="number" step="any" value="${esc(r[x])}" readonly title="Se calcula automáticamente a partir de los conceptos correspondientes"></label>`;
      if (isCalculatedCol(c, x))
        return `<label>${c.labels[x]}<input name="${x}" type="text" value="${esc(num(r[x]))}" readonly></label>`;
      if (activeKey === "chg" && x === "Referencia")
        return `<label>${c.labels[x]}<input name="${x}" type="text" value="${esc(r[x])}" readonly title="Se calcula automáticamente desde Poblaciones y referencias"></label>`;
      const monthOnly = ((activeKey === "balance" || activeKey === "red" || activeKey === "longitud" || activeKey === "carnf" || activeKey === "aforos") && x === "FECHA") || (activeKey === "acucon" && x === "Fecha");
      const fieldValue = monthOnly ? String(r[x] ?? "").slice(0, 7) : r[x];
      const autocompleteTitle =
        (activeKey === "red" && x === "PROCEDENCIA_2")
          ? "Al introducir Procedencia 2 se autocompletan Procedencia 1, Subtipo y Tipo. Después podrás editarlos."
          : (activeKey === "balance" && x === "COD_DISP")
            ? "Al introducir Código disp. se autocompletan Nombre dispositivo, Población y Código señal. Después podrás editarlos."
            : (activeKey === "longitud" && x === "COD")
              ? "Al introducir Código se autocompleta Población. Después podrás editarla."
              : (activeKey === "carnf" && x === "COD POBLACIÓN")
                ? "Al introducir Código población se autocompleta Población. Después podrás editarla."
                : (activeKey === "aforos" && x === "CÓDIGO POBLACIÓN")
                  ? "Al introducir Código población se autocompleta Población. Después podrás editarla."
                  : "";
      const listed = autocompleteValues(activeKey, x).length > 0;
      const inputHtml = x === c.notes
        ? `<textarea name="${x}">${esc(r[x])}</textarea>`
        : listed
          ? `<span class="autocomplete-box"><input name="${x}" type="text" value="${esc(fieldValue)}" autocomplete="off"${autocompleteTitle ? ` aria-describedby="tip-${x}"` : ""}><button type="button" class="autocomplete-arrow" aria-label="Mostrar listado">▼</button><span class="autocomplete-menu" role="listbox"></span></span>`
          : `<input name="${x}" type="${monthOnly ? "month" : isDateCol(x) ? "date" : c.sumCols?.includes(x) ? "text" : c.numeric.includes(x) ? "number" : "text"}" step="any" value="${esc(fieldValue)}"${autocompleteTitle ? ` aria-describedby="tip-${x}"` : ""}>`;
      return `<label class="${x === c.notes ? "full" : ""}${autocompleteTitle ? " field-with-tooltip" : ""}">${c.labels[x]}${inputHtml}${autocompleteTitle ? `<span id="tip-${x}" class="field-tooltip" role="tooltip">${autocompleteTitle}</span>` : ""}</label>`;
    })
    .join("");
  initializeFieldLists();
  if (activeKey === "acucon") {
    const totalInput = $("editFields").querySelector('[name="TOTAL AC+CP"]');
    if (totalInput) {
      totalInput.readOnly = true;
      totalInput.setAttribute("aria-readonly", "true");
      totalInput.tabIndex = -1;
    }
  }
  if (activeKey === "chg") {
    const populationInput = $("editFields").querySelector('input[name="POBLACIÓN"]');
    const referenceInput = $("editFields").querySelector('input[name="Referencia"]');
    const completeReference = () => {
      const hit = stores.chg.lookup.find(
        (v) => String(v.POBLACIÓN ?? "").trim().toLocaleLowerCase("es") === String(populationInput?.value ?? "").trim().toLocaleLowerCase("es"),
      );
      referenceInput.value = hit ? hit.Referencia : "";
    };
    ["input", "change", "blur"].forEach((eventName) => populationInput?.addEventListener(eventName, completeReference));
  }
  if (activeKey === "red") {
    const fields = $("editFields");
    const origin2Input = fields.querySelector('[name="PROCEDENCIA_2"]');
    const completeOriginFields = () => {
      const hit = redOriginLookup(origin2Input?.value, editingId);
      if (!hit) return;
      fields.querySelector('[name="PROCEDENCIA_1"]').value = hit.PROCEDENCIA_1 ?? "";
      fields.querySelector('[name="SUBTIPO"]').value = hit.SUBTIPO ?? "";
      fields.querySelector('[name="TIPO"]').value = hit.TIPO ?? "";
    };
    origin2Input?.addEventListener("input", completeOriginFields);
    origin2Input?.addEventListener("change", completeOriginFields);
    origin2Input?.addEventListener("blur", completeOriginFields);
  }
  if (activeKey === "longitud") {
    const fields=$("editFields"), code=fields.querySelector('[name="COD"]'), population=fields.querySelector('[name="POBLACIÓN"]');
    const complete=()=>{population.value=relatedPopulation("COD","POBLACIÓN",code.value,editingId)??"";};
    ["input","change","blur"].forEach(ev=>code?.addEventListener(ev,complete));
  }
  if (activeKey === "aforos") {
    const fields=$("editFields"), code=fields.querySelector('[name="CÓDIGO POBLACIÓN"]'), population=fields.querySelector('[name="POBLACIÓN"]');
    const complete=()=>{population.value=relatedPopulation("CÓDIGO POBLACIÓN","POBLACIÓN",code.value,editingId)??"";};
    ["input","change","blur"].forEach(ev=>code?.addEventListener(ev,complete));
  }
  if (activeKey === "carnf") {
    const fields = $("editFields");
    const codeInput = fields.querySelector('[name="COD POBLACIÓN"]');
    const completePopulation = () => {
      const hit = carnfPopulationLookup(codeInput?.value, editingId);
      if (hit) fields.querySelector('[name="POBLACIÓN"]').value = hit["POBLACIÓN"] ?? "";
    };
    codeInput?.addEventListener("change", completePopulation);
    codeInput?.addEventListener("blur", completePopulation);
    [...CARNF_ARNF_FIELDS, ...CARNF_ANRNF_FIELDS].forEach((field) => fields.querySelector(`[name="${field}"]`)?.addEventListener("input", recalculateCarnfTotals));
    recalculateCarnfTotals();
  }
  if (activeKey === "acucon") {
    const fields = $("editFields");
    ACUCON_TOTAL_FIELDS.forEach(field => fields.querySelector(`[name="${field}"]`)?.addEventListener("input", recalculateAcuconTotal));
    recalculateAcuconTotal();
  }
  if (activeKey === "balance") {
    const fields = $("editFields");
    const codeInput = fields.querySelector('[name="COD_DISP"]');
    const dateInput = fields.querySelector('[name="FECHA"]');
    const cmesInput = fields.querySelector('[name="CMES"]');
    const completeDeviceFields = () => {
      const hit = balanceDeviceLookup(codeInput?.value, editingId);
      if (!hit) return;
      fields.querySelector('[name="NOM_DISP"]').value = hit.NOM_DISP ?? "";
      fields.querySelector('[name="POBLA"]').value = hit.POBLA ?? "";
      fields.querySelector('[name="COD_SEÑAL"]').value = hit["COD_SEÑAL"] ?? "";
    };
    codeInput?.addEventListener("input", completeDeviceFields);
    codeInput?.addEventListener("change", completeDeviceFields);
    codeInput?.addEventListener("blur", completeDeviceFields);
    dateInput?.addEventListener("input", recalculateBalanceCmd);
    cmesInput?.addEventListener("input", recalculateBalanceCmd);
    recalculateBalanceCmd();
  }
  $("editDialog").showModal();
}
function saveEdit(e) {
  e.preventDefault();
  const c = cfg(),
    fd = new FormData($("editDialog").querySelector("form")),
    o = {};
  c.cols.forEach((x) => {
    if (isCalculatedCol(c, x) || (activeKey === "red" && x === "ID")) return;
    const raw = String(fd.get(x) ?? "").trim();
    if (c.sumCols?.includes(x)) {
      const n = Number(raw.replace(",", "."));
      o[x] = raw === "" ? "" : Number.isFinite(n) ? n : raw;
    } else {
      const normalizedNumber = raw.replace(",", ".");
      o[x] = c.numeric.includes(x) ? Number(normalizedNumber || 0) : raw;
    }
    if (isDateCol(x)) {
      o[x] = (((activeKey === "balance" || activeKey === "red" || activeKey === "longitud" || activeKey === "carnf" || activeKey === "aforos") && x === "FECHA") || (activeKey === "acucon" && x === "Fecha")) && /^\d{4}-\d{2}$/.test(o[x])
        ? `${o[x]}-01`
        : excelDate(o[x]);
    }
  });
  if (activeKey === "acucon") {
    o["TOTAL AC+CP"] = calculateAcuconTotal(o);
  }
  if (activeKey === "carnf") {
    o["TOTAL AGUA REGISTRADA NO FACTURADA (ARNF)"] = calculateCarnfTotal(o, CARNF_ARNF_FIELDS);
    o["TOTAL AGUA NO REGISTRADA NO FACTURADA (ANRNF)"] = calculateCarnfTotal(o, CARNF_ANRNF_FIELDS);
  }
  if (activeKey === "balance") {
    const days = daysInSelectedMonth(o.FECHA);
    const cmes = Number(o.CMES);
    o.CMD = days && Number.isFinite(cmes)
      ? Math.round((cmes / days + Number.EPSILON) * 1000000) / 1000000
      : 0;
  }
  if (c.totalCol || c.calculatedTotals) calculateTotal(o, c);
  if (activeKey === "chg") {
    if (!o["Año"]) return toast("El año es obligatorio");
    if (!o["POBLACIÓN"]) return toast("Selecciona una población");
    const hit = stores.chg.lookup.find(
      (x) => String(x.POBLACIÓN ?? "").trim() === o["POBLACIÓN"],
    );
    o.Referencia = hit ? hit.Referencia : "";
  } else {
    const primaryDate = c.dateCols ? c.dateCols[0] : "FECHA";
    o[primaryDate] = excelDate(o[primaryDate]);
    if (!o[primaryDate]) return toast("La fecha es obligatoria");
  }
  if (editingId == null) {
    o._id = Math.max(0, ...rows.map((r) => Number(r._id) || 0)) + 1;
    rows.unshift(o);
  } else {
    Object.assign(rows.find((r) => r._id === editingId), o);
  }
  stores[activeKey].rows = rows;
  $("editDialog").close();
  dirty();
  applyFilters();
  toast("Registro guardado");
}
function removeRow(id) {
  if (!confirm("¿Eliminar este registro?")) return;
  rows = rows.filter((x) => x._id !== id);
  stores[activeKey].rows = rows;
  dirty();
  applyFilters();
  toast("Registro eliminado");
}
function saveExcel() {
  const c = cfg();
  if (activeKey === "chg") {
    const st = stores.chg,
      aoa = [
        [
          "Año",
          "POBLACIÓN",
          "Nº Habitantes",
          "Referencia",
          "",
          "POBLACIÓN",
          "Referencia",
          "",
          "Referencia",
          "Concepto",
        ],
      ];
    const n = Math.max(rows.length, st.lookup.length, st.info.length);
    for (let i = 0; i < n; i++) {
      const r = rows[i] || {},
        l = st.lookup[i] || {},
        inf = st.info[i] || {};
      aoa.push([
        r["Año"] ?? "",
        r["POBLACIÓN"] ?? "",
        r["Nº Habitantes"] ?? "",
        r["Referencia"] ?? "",
        "",
        l.POBLACIÓN ?? "",
        l.Referencia ?? "",
        "",
        inf.Referencia ?? "",
        inf.Concepto ?? "",
      ]);
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = [
      { wch: 10 },
      { wch: 36 },
      { wch: 16 },
      { wch: 14 },
      { wch: 3 },
      { wch: 36 },
      { wch: 14 },
      { wch: 3 },
      { wch: 14 },
      { wch: 24 },
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, c.sheet);
    XLSX.writeFile(wb, c.download, { compression: true });
    toast("Excel descargado");
    return;
  }
  const data = rows.map((r) => {
    if (c.totalCol || c.calculatedTotals) calculateTotal(r, c);
    return Object.fromEntries(
      c.cols.map((x) => [
        x,
        isDateCol(x) && r[x]
          ? (() => {
              const [y, m, d] = r[x].split("-").map(Number);
              return new Date(y, m - 1, d);
            })()
          : r[x],
      ]),
    );
  });
  const ws = XLSX.utils.json_to_sheet(data, {
    header: c.cols,
    cellDates: true,
    dateNF: "dd/mm/yyyy",
  });
  ws["!cols"] = c.cols.map((x) => ({
    wch:
      x === c.notes
        ? 65
        : x.includes("PROCEDENCIA") || x === "TIPO" || x === "SUBTIPO"
          ? 32
          : 16,
  }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, c.sheet);
  XLSX.writeFile(wb, c.download, { compression: true, cellDates: true });
  toast("Excel descargado");
}
const DATASET_TITLES = {
  balance: 'Balance de poblaciones',
  red: 'Datos de la Red',
  longitud: 'Longitud de la Red',
  chg: 'CHG Población',
  acucon: 'Datos ACUCON',
  carnf: 'Datos CARNF',
  aforos: 'Datos Aforos y Pérdidas',
};

function showDatasetLoading(key) {
  const overlay = document.getElementById('datasetLoading');
  const text = document.getElementById('datasetLoadingText');
  if (text) text.textContent = `Cargando ${DATASET_TITLES[key] || 'datos'}...`;
  overlay?.classList.add('is-visible');
}

function hideDatasetLoading() {
  document.getElementById('datasetLoading')?.classList.remove('is-visible');
}

async function nextPaint() {
  await new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)));
}

async function switchDataset(key) {
  activeKey = key;
  document
    .querySelectorAll(".tab[data-dataset]")
    .forEach((b) => b.classList.toggle("active", b.dataset.dataset === key));
  page = 1;
  sortColumn =
    key === "chg"
      ? "Año"
      : key === "acucon" || key === "carnf"
        ? "FECHA DATOS"
        : "FECHA";
  sortDirection = "asc";
  $("globalFilter").value = "";
  $("rowCount").textContent = "Cargando…";
  $("chgInfoPanel").hidden = key !== "chg";
  if (stores[key].rows) {
    rows = stores[key].rows;
    build();
    renderChgInfo();
    applyFilters();
    document.querySelector(".tableWrap")?.scrollTo({ left: 0, top: 0 });
    return;
  }

  showDatasetLoading(key);
  await nextPaint();
  try {
    const c = cfg();
    const wb = await loadGoogleSheetWorkbook(c.sheet);
    const ws = wb.Sheets[wb.SheetNames[0]];
    if (key === "acucon" || key === "carnf" || key === "aforos") {
      rows = calculatedRowsFromSheet(ws, c);
      stores[key].rows = rows;
    } else if (key === "chg") {
      const a = XLSX.utils.sheet_to_json(ws, {
        header: 1,
        defval: "",
        raw: true,
      });
      const lookup = a
        .slice(1)
        .filter((r) => r[5] !== "" || r[6] !== "")
        .map((r) => ({
          POBLACIÓN: String(r[5] ?? "").trim(),
          Referencia: String(r[6] ?? "").trim(),
        }));
      const map = new Map(
        lookup.map((x) => [x.POBLACIÓN.toLocaleLowerCase("es"), x.Referencia]),
      );
      rows = a
        .slice(1)
        .filter((r) => r[0] !== "" || r[1] !== "" || r[2] !== "")
        .map((r, i) => ({
          _id: i + 1,
          Año: Number(r[0] || 0),
          POBLACIÓN: String(r[1] ?? "").trim(),
          "Nº Habitantes": r[2] === "" ? "" : Number(r[2]),
          Referencia:
            map.get(
              String(r[1] ?? "")
                .trim()
                .toLocaleLowerCase("es"),
            ) ?? "",
        }));
      stores.chg.lookup = lookup;
      stores.chg.info = a
        .slice(1)
        .filter((r) => r[8] !== "" || r[9] !== "")
        .map((r) => ({
          Referencia: String(r[8] ?? "").trim(),
          Concepto: String(r[9] ?? "").trim(),
        }));
      stores.chg.rows = rows;
    } else {
      rows = XLSX.utils
        .sheet_to_json(ws, { defval: "", raw: true })
        .map((r, i) => {
          const o = { _id: i + 1 };
          c.cols.forEach((x) => {
            if (x === "FECHA") {
              o[x] = excelDate(r[x]);
            } else if (c.numeric.includes(x)) {
              o[x] = parseSpanishNumber(r[x]);
            } else {
              o[x] = r[x] ?? "";
            }
          });
          return o;
        });
      stores[key].rows = rows;
    }
    build();
    renderChgInfo();
    applyFilters();
    document.querySelector(".tableWrap")?.scrollTo({ left: 0, top: 0 });
  } catch (e) {
    console.error(e);
    $("rowCount").textContent = "No se pudo abrir Google Sheets";
    toast(`Error cargando la pestaña ${cfg().sheet}`);
  } finally {
    hideDatasetLoading();
  }
}
function actionButtons(kind, i) {
  return `<button type="button" class="iconAction edit chgAuxAction" data-action="edit" data-kind="${kind}" data-index="${i}" title="Editar"><svg viewBox="0 0 24 24"><path d="M12 20h9"/><path d="M16.5 3.5a2.12 2.12 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg></button><button type="button" class="iconAction delete chgAuxAction" data-action="delete" data-kind="${kind}" data-index="${i}" title="Eliminar"><svg viewBox="0 0 24 24"><path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="M19 6l-1 14H6L5 6"/><path d="M10 11v5M14 11v5"/></svg></button>`;
}
function renderChgInfo() {
  if (activeKey !== "chg") return;
  const st = stores.chg;
  $("chgLookupBody").innerHTML =
    st.lookup
      .map(
        (r, i) =>
          `<tr><td>${esc(r.POBLACIÓN)}</td><td>${esc(r.Referencia)}</td><td class="actions">${actionButtons("lookup", i)}</td></tr>`,
      )
      .join("") || '<tr><td colspan="3">Sin registros</td></tr>';
  $("chgInfoBody").innerHTML =
    st.info
      .map(
        (r, i) =>
          `<tr><td>${esc(r.Referencia)}</td><td>${esc(r.Concepto)}</td><td class="actions">${actionButtons("info", i)}</td></tr>`,
      )
      .join("") || '<tr><td colspan="3">Sin registros</td></tr>';
}
let chgAuxKind = null,
  chgAuxIndex = null;
function openChgAux(kind, index = null) {
  chgAuxKind = kind;
  chgAuxIndex = index;
  const fields =
      kind === "lookup"
        ? ["POBLACIÓN", "Referencia"]
        : ["Referencia", "Concepto"],
    source = kind === "lookup" ? stores.chg.lookup : stores.chg.info,
    r = index == null ? {} : source[index];
  $("chgAuxTitle").textContent =
    `${index == null ? "Añadir" : "Editar"} fila · ${kind === "lookup" ? "Tabla F:G" : "Tabla I:J"}`;
  $("chgAuxFields").innerHTML = fields
    .map(
      (x) =>
        `<label>${x}<input name="${x}" value="${esc(r?.[x] ?? "")}"></label>`,
    )
    .join("");
  $("chgAuxDialog").showModal();
}
function recalcChgReferences() {
  const map = new Map(
    stores.chg.lookup.map((x) => [
      x.POBLACIÓN.toLocaleLowerCase("es"),
      x.Referencia,
    ]),
  );
  rows.forEach(
    (r) =>
      (r.Referencia =
        map.get(String(r.POBLACIÓN ?? "").toLocaleLowerCase("es")) ?? ""),
  );
  stores.chg.rows = rows;
}
function saveChgAux(e) {
  e.preventDefault();
  const fd = new FormData($("chgAuxDialog").querySelector("form")),
    obj =
      chgAuxKind === "lookup"
        ? {
            POBLACIÓN: String(fd.get("POBLACIÓN") ?? "").trim(),
            Referencia: String(fd.get("Referencia") ?? "").trim(),
          }
        : {
            Referencia: String(fd.get("Referencia") ?? "").trim(),
            Concepto: String(fd.get("Concepto") ?? "").trim(),
          },
    source = chgAuxKind === "lookup" ? stores.chg.lookup : stores.chg.info;
  if (chgAuxIndex == null) source.push(obj);
  else source[chgAuxIndex] = obj;
  if (chgAuxKind === "lookup") recalcChgReferences();
  $("chgAuxDialog").close();
  dirty();
  renderChgInfo();
  applyFilters();
  toast("Fila guardada");
}
function removeChgAux(kind, index) {
  if (!confirm("¿Eliminar esta fila?")) return;
  const source = kind === "lookup" ? stores.chg.lookup : stores.chg.info;
  source.splice(index, 1);
  if (kind === "lookup") recalcChgReferences();
  dirty();
  renderChgInfo();
  applyFilters();
  toast("Fila eliminada");
}

window.openEdit = openEdit;
window.removeRow = removeRow;
window.openChgAux = openChgAux;
window.removeChgAux = removeChgAux;
$("confirmChgAux").onclick = saveChgAux;
$("addChgLookup").onclick = () => openChgAux("lookup");
$("addChgInfo").onclick = () => openChgAux("info");
$("chgInfoPanel").addEventListener("click", (e) => {
  const button = e.target.closest(".chgAuxAction");
  if (!button) return;
  const kind = button.dataset.kind,
    index = Number(button.dataset.index);
  if (button.dataset.action === "edit") openChgAux(kind, index);
  else removeChgAux(kind, index);
});
$("confirmEdit").onclick = saveEdit;
$("addRow").onclick = () => openEdit(null);
$("saveExcel").onclick = null;
document
  .querySelectorAll(".tab[data-dataset]")
  .forEach((b) => (b.onclick = () => switchDataset(b.dataset.dataset)));
["yearFilter", "monthFilter"].forEach(
  (id) =>
    ($(id).onchange = () => {
      page = 1;
      applyFilters();
    }),
);
$("globalFilter").oninput = () => {
  page = 1;
  applyFilters();
};
$("pageSize").onchange = () => {
  page = 1;
  applyFilters();
};
$("prevPage").onclick = () => {
  page--;
  render();
};
$("nextPage").onclick = () => {
  page++;
  render();
};
$("clearFilters").onclick = () => {
  $("yearFilter").value = "";
  $("monthFilter").value = "";
  $("globalFilter").value = "";
  $("filterRow")
    .querySelectorAll("input")
    .forEach((i) => (i.value = ""));
  page = 1;
  applyFilters();
};
switchDataset("balance");

document.querySelectorAll("[data-close-dialog]").forEach((button) => {
  button.onclick = (event) => {
    event.preventDefault();
    event.stopPropagation();
    const dialog = button.closest("dialog");
    if (dialog && dialog.open) dialog.close("cancel");
  };
});





function initializeSimulationSaveNotice() {
  const modal = document.getElementById("simulationModal");
  if (!modal) return;

  const close = () => {
    modal.hidden = true;
    document.body.classList.remove("simulation-open");
  };

  const open = () => {
    modal.hidden = false;
    document.body.classList.add("simulation-open");
    window.lucide?.createIcons();
  };

  // Delegación robusta: funciona aunque el control de acceso habilite o
  // reconstruya el botón después de cargar esta pantalla.
  document.addEventListener("click", (event) => {
    const saveButton = event.target.closest("#saveExcel");
    if (saveButton) {
      event.preventDefault();
      event.stopPropagation();
      open();
      return;
    }

    if (event.target.closest("[data-close-simulation]")) {
      event.preventDefault();
      close();
    }
  });

  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && !modal.hidden) close();
  });
}
initializeSimulationSaveNotice();


/* Posiciona el texto de Observacion junto a la celda que lo activa. */
function initializeObservationTooltips() {
  const tableBody = document.getElementById("tableBody");
  if (!tableBody) return;

  const place = (wrapper) => {
    const tooltip = wrapper.querySelector(".observationTooltip");
    const badge = wrapper.querySelector(".statusBadge");
    if (!tooltip || !badge) return;
    const badgeRect = badge.getBoundingClientRect();
    const width = Math.min(360, Math.max(220, window.innerWidth - 32));
    const desiredLeft = badgeRect.left - width - 12;
    const left = Math.max(16, desiredLeft);
    const halfHeight = Math.max(35, tooltip.offsetHeight / 2);
    const top = Math.min(
      window.innerHeight - halfHeight - 12,
      Math.max(halfHeight + 12, badgeRect.top + badgeRect.height / 2),
    );
    tooltip.style.setProperty("--observation-left", `${left}px`);
    tooltip.style.setProperty("--observation-top", `${top}px`);
  };

  tableBody.addEventListener("pointerover", (event) => {
    const wrapper = event.target.closest(".observationWrapper");
    if (wrapper && tableBody.contains(wrapper)) place(wrapper);
  });
  tableBody.addEventListener("focusin", (event) => {
    const wrapper = event.target.closest(".observationWrapper");
    if (wrapper && tableBody.contains(wrapper)) place(wrapper);
  });
}
initializeObservationTooltips();
