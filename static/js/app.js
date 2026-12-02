// Estado de la aplicación
const state = {
    proceso: null,
    empresa: null,       // id de empresa seleccionada
    fecha: "",
    modo: "excel",       // 'excel' (todo del Excel) | 'manual' (todo escrito a mano)
    archivos: {},        // clave de entrada -> File
    params: {},          // valores de parámetros manuales
    registros: [],       // filas de datos manuales (array de objetos clave->valor)
};

// Configuración inyectada por el servidor.
const PROCESOS = window.PROCESOS || [];
const EMPRESAS = window.EMPRESAS || [];

// Referencias del DOM
const navItems = document.querySelectorAll(".nav__item");
const tituloProceso = document.getElementById("tituloProceso");
const descProceso = document.getElementById("descProceso");
const hojaBadge = document.getElementById("hojaBadge");

const entradasContainer = document.getElementById("entradas");
const entradaTemplate = document.getElementById("entradaTemplate");
const btnEjecutar = document.getElementById("btnEjecutar");

const empresaOptions = document.getElementById("empresaOptions");
const fechaField = document.getElementById("fechaField");
const fechaInput = document.getElementById("fechaInput");
const soonNote = document.getElementById("soonNote");

const stepEmpresa = document.getElementById("stepEmpresa");
const stepDatos = document.getElementById("stepDatos");
const btnCambiarEmpresa = document.getElementById("btnCambiarEmpresa");
const empresaActualNombre = document.getElementById("empresaActualNombre");
const modoParametros = document.getElementById("modoParametros");
const modoHint = document.getElementById("modoHint");
const paramForm = document.getElementById("paramForm");
const paramBlock = document.getElementById("paramBlock");
const datosBlock = document.getElementById("datosBlock");
const hojasBlock = document.getElementById("hojasBlock");
const datosHead = document.getElementById("datosHead");
const datosBody = document.getElementById("datosBody");
const datosTable = document.getElementById("datosTable");
const datosCount = document.getElementById("datosCount");
const btnAddRegistro = document.getElementById("btnAddRegistro");
const toggleSoloUsadas = document.getElementById("toggleSoloUsadas");

const resultCard = document.getElementById("resultCard");
const resultStatus = document.getElementById("resultStatus");
const resultMeta = document.getElementById("resultMeta");
const resultMessage = document.getElementById("resultMessage");
const resultDetails = document.getElementById("resultDetails");
const resultRaw = document.getElementById("resultRaw");

const EXTENSIONES = [".xlsx", ".xlsm", ".xls"];

function procesoPorId(id) {
    return PROCESOS.find((p) => p.id === id) || null;
}

function empresaPorId(id) {
    return EMPRESAS.find((e) => e.id === id) || null;
}

// ---------- Utilidades de archivo ----------
function extensionValida(nombre) {
    return EXTENSIONES.some((ext) => nombre.toLowerCase().endsWith(ext));
}

function formatearTamano(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

// ---------- Render de las zonas de carga ----------
function renderEntradas(proceso) {
    entradasContainer.innerHTML = "";
    state.archivos = {};

    proceso.entradas.forEach((entrada) => {
        const nodo = entradaTemplate.content.firstElementChild.cloneNode(true);
        nodo.dataset.clave = entrada.clave;

        nodo.querySelector(".entrada__label").textContent = entrada.etiqueta;

        const plantilla = nodo.querySelector(".entrada__plantilla");
        plantilla.href = `/plantilla/${proceso.id}/${entrada.clave}`;

        const dropzone = nodo.querySelector(".dropzone");
        const input = nodo.querySelector(".entrada__input");
        const fileInfo = nodo.querySelector(".file-info");
        const fileName = nodo.querySelector(".file-info__name");
        const fileSize = nodo.querySelector(".file-info__size");
        const btnQuitar = nodo.querySelector(".file-info__remove");
        const subtitulo = nodo.querySelector(".dropzone__sub");

        subtitulo.textContent = `Archivo esperado: ${entrada.archivo}`;

        const establecer = (archivo) => {
            if (!archivo) return;
            if (!extensionValida(archivo.name)) {
                mostrarResultado(false, "Formato no permitido", `'${entrada.etiqueta}': selecciona un Excel (.xlsx, .xlsm, .xls).`);
                return;
            }
            state.archivos[entrada.clave] = archivo;
            fileName.textContent = archivo.name;
            fileSize.textContent = formatearTamano(archivo.size);
            fileInfo.hidden = false;
            ocultarResultado();
            actualizarBotonEjecutar();
        };

        const quitar = () => {
            delete state.archivos[entrada.clave];
            input.value = "";
            fileInfo.hidden = true;
            actualizarBotonEjecutar();
        };

        input.addEventListener("change", (e) => establecer(e.target.files[0]));
        btnQuitar.addEventListener("click", (e) => {
            e.preventDefault();
            e.stopPropagation();
            quitar();
        });

        ["dragenter", "dragover"].forEach((evt) => {
            dropzone.addEventListener(evt, (e) => {
                e.preventDefault();
                dropzone.classList.add("is-dragover");
            });
        });
        ["dragleave", "drop"].forEach((evt) => {
            dropzone.addEventListener(evt, (e) => {
                e.preventDefault();
                dropzone.classList.remove("is-dragover");
            });
        });
        dropzone.addEventListener("drop", (e) => establecer(e.dataTransfer.files[0]));

        entradasContainer.appendChild(nodo);
    });
}

// ---------- Parámetros manuales ----------
function renderParamForm(proceso) {
    paramForm.innerHTML = "";
    state.params = {};
    (proceso.esquema_parametros || []).forEach((campo) => {
        const wrap = document.createElement("label");
        wrap.className = "param-field";

        const lab = document.createElement("span");
        lab.className = "param-field__label";
        lab.textContent = campo.etiqueta;

        const inp = document.createElement("input");
        inp.className = "param-field__input";
        inp.type = campo.tipo === "number" ? "number" : "text";
        inp.autocomplete = "off";
        inp.addEventListener("input", () => {
            state.params[campo.clave] = inp.value.trim();
            actualizarBotonEjecutar();
        });

        wrap.appendChild(lab);
        wrap.appendChild(inp);
        paramForm.appendChild(wrap);
    });
}

function paramsCompletos() {
    if (state.modo !== "manual") return true;
    return (state.proceso.esquema_parametros || []).every(
        (c) => (state.params[c.clave] || "").length > 0
    );
}

// ---------- Registros de datos manuales (grilla tipo Excel) ----------
function actualizarContadorRegistros() {
    const n = state.registros.length;
    datosCount.textContent = `${n} ${n === 1 ? "registro" : "registros"}`;
}

function camposDatos() {
    return state.proceso.esquema_datos || [];
}

function focoCelda(row, col) {
    const campos = camposDatos();
    if (col < 0 || col >= campos.length) return;
    if (row < 0) row = 0;
    while (row >= state.registros.length) state.registros.push({});
    renderDatosBody();
    const inp = datosBody.querySelector(`input[data-row="${row}"][data-col="${col}"]`);
    if (inp) {
        inp.focus();
        try { inp.select(); } catch (e) { /* noop */ }
    }
}

function manejarTecla(e, row, col) {
    const inp = e.target;
    const finCaret = inp.selectionStart === null || inp.selectionStart === inp.value.length;
    const inicioCaret = inp.selectionStart === null || inp.selectionStart === 0;
    if (e.key === "Enter" || e.key === "ArrowDown") {
        e.preventDefault();
        focoCelda(row + 1, col);
    } else if (e.key === "ArrowUp") {
        e.preventDefault();
        focoCelda(row - 1, col);
    } else if (e.key === "ArrowRight" && finCaret) {
        e.preventDefault();
        focoCelda(row, col + 1);
    } else if (e.key === "ArrowLeft" && inicioCaret) {
        e.preventDefault();
        focoCelda(row, col - 1);
    }
}

function manejarPegado(e, row, col) {
    const texto = (e.clipboardData || window.clipboardData).getData("text");
    // Pegado simple (una celda) se deja al comportamiento nativo.
    if (!texto || (!texto.includes("\t") && !texto.includes("\n"))) return;
    e.preventDefault();
    const campos = camposDatos();
    const filas = texto.replace(/\r/g, "").split("\n");
    if (filas.length && filas[filas.length - 1] === "") filas.pop();
    filas.forEach((linea, r) => {
        const destino = row + r;
        while (destino >= state.registros.length) state.registros.push({});
        linea.split("\t").forEach((val, c) => {
            const campo = campos[col + c];
            if (campo) state.registros[destino][campo.clave] = val.trim();
        });
    });
    renderDatosBody();
    actualizarBotonEjecutar();
    focoCelda(row, col);
}

function pintarFila(fila, indice) {
    const campos = camposDatos();
    const tr = document.createElement("tr");

    const tdNum = document.createElement("td");
    tdNum.className = "datos-table__num";
    tdNum.textContent = indice + 1;
    tr.appendChild(tdNum);

    campos.forEach((campo, col) => {
        const td = document.createElement("td");
        td.className = campo.usado ? "is-usado" : "is-opcional";
        const inp = document.createElement("input");
        inp.className = "datos-input";
        inp.type = "text";
        if (campo.tipo === "number") inp.inputMode = "decimal";
        inp.value = fila[campo.clave] ?? "";
        inp.dataset.row = indice;
        inp.dataset.col = col;
        inp.addEventListener("input", () => {
            fila[campo.clave] = inp.value;
            actualizarBotonEjecutar();
        });
        inp.addEventListener("keydown", (e) => manejarTecla(e, indice, col));
        inp.addEventListener("paste", (e) => manejarPegado(e, indice, col));
        td.appendChild(inp);
        tr.appendChild(td);
    });

    const tdAcc = document.createElement("td");
    tdAcc.className = "datos-table__acc";
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "datos-remove";
    btn.title = "Quitar registro";
    btn.innerHTML =
        '<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M6 7h12M9 7V5h6v2M10 11v6M14 11v6M7 7l1 12a1 1 0 001 1h6a1 1 0 001-1l1-12" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';
    btn.addEventListener("click", () => quitarRegistro(indice));
    tdAcc.appendChild(btn);
    tr.appendChild(tdAcc);

    return tr;
}

function renderDatosBody() {
    datosBody.innerHTML = "";
    state.registros.forEach((fila, i) => datosBody.appendChild(pintarFila(fila, i)));
    actualizarContadorRegistros();
}

function renderDatosTabla(proceso) {
    state.registros = [];
    const campos = proceso.esquema_datos || [];

    datosHead.innerHTML = "";
    const trh = document.createElement("tr");
    const thNum = document.createElement("th");
    thNum.className = "datos-table__num";
    thNum.textContent = "#";
    trh.appendChild(thNum);
    campos.forEach((campo) => {
        const th = document.createElement("th");
        th.className = campo.usado ? "is-usado" : "is-opcional";
        th.textContent = campo.etiqueta;
        if (!campo.usado) th.title = "Columna del Excel no usada por este proceso";
        trh.appendChild(th);
    });
    const thAcc = document.createElement("th");
    thAcc.setAttribute("aria-label", "Acciones");
    trh.appendChild(thAcc);
    datosHead.appendChild(trh);

    aplicarFiltroColumnas();
    // Empieza con una fila lista para escribir.
    state.registros.push({});
    renderDatosBody();
}

function aplicarFiltroColumnas() {
    if (!datosTable) return;
    const solo = Boolean(toggleSoloUsadas && toggleSoloUsadas.checked);
    datosTable.classList.toggle("datos-table--solo-usadas", solo);
}

function agregarRegistro() {
    state.registros.push({});
    renderDatosBody();
    actualizarBotonEjecutar();
    focoCelda(state.registros.length - 1, 0);
}

function quitarRegistro(indice) {
    state.registros.splice(indice, 1);
    if (state.registros.length === 0) state.registros.push({});
    renderDatosBody();
    actualizarBotonEjecutar();
}

function datosCompletos() {
    // Solo son obligatorias las columnas que el proceso realmente usa.
    const campos = (state.proceso.esquema_datos || []).filter((c) => c.usado);
    if (state.registros.length === 0) return false;
    return state.registros.every((fila) =>
        campos.every((c) => String(fila[c.clave] ?? "").trim().length > 0)
    );
}

if (btnAddRegistro) btnAddRegistro.addEventListener("click", agregarRegistro);
if (toggleSoloUsadas) toggleSoloUsadas.addEventListener("change", aplicarFiltroColumnas);

// ---------- Modo por HOJAS: varias tablas apiladas (Pedidos/Sobrecostos/...) ----------
function tieneHojas() {
    return Array.isArray(state.proceso && state.proceso.hojas_manuales) && state.proceso.hojas_manuales.length > 0;
}

function renderHojas(proceso) {
    state.hojasData = {};
    hojasBlock.innerHTML = "";
    (proceso.hojas_manuales || []).forEach((hoja) => {
        state.hojasData[hoja.clave] = [{}];
        const sec = document.createElement("div");
        sec.className = "datos-block hoja-tabla";

        const head = document.createElement("div");
        head.className = "datos-block__head";
        head.innerHTML =
            '<h3 class="block-title"><svg class="block-title__icon" viewBox="0 0 24 24" fill="none" aria-hidden="true">' +
            '<path d="M4 6h16M4 12h16M4 18h16" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>' +
            hoja.nombre + "</h3>";
        sec.appendChild(head);

        const hint = document.createElement("p");
        hint.className = "modo__hint datos-block__hint";
        hint.textContent = "Copia el rango desde Excel y p\u00e9galo aqu\u00ed (empezando en la primera columna).";
        sec.appendChild(hint);

        const wrap = document.createElement("div");
        wrap.className = "datos-table-wrap";
        const table = document.createElement("table");
        table.className = "datos-table";
        const thead = document.createElement("thead");
        const trh = document.createElement("tr");
        const thNum = document.createElement("th");
        thNum.className = "datos-table__num";
        thNum.textContent = "#";
        trh.appendChild(thNum);
        hoja.columnas.forEach((c) => {
            const th = document.createElement("th");
            th.textContent = c.etiqueta + (c.opcional ? " (opcional)" : "");
            trh.appendChild(th);
        });
        trh.appendChild(document.createElement("th"));
        thead.appendChild(trh);
        const tbody = document.createElement("tbody");
        table.appendChild(thead);
        table.appendChild(tbody);
        wrap.appendChild(table);
        sec.appendChild(wrap);

        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn btn--ghost";
        btn.innerHTML =
            '<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M12 5v14M5 12h14" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"/></svg> Agregar fila';
        btn.addEventListener("click", () => {
            state.hojasData[hoja.clave].push({});
            renderCuerpoHoja(hoja, tbody);
            actualizarBotonEjecutar();
        });
        sec.appendChild(btn);

        hojasBlock.appendChild(sec);
        renderCuerpoHoja(hoja, tbody);
    });
}

function renderCuerpoHoja(hoja, tbody) {
    tbody.innerHTML = "";
    state.hojasData[hoja.clave].forEach((fila, i) =>
        tbody.appendChild(pintarFilaHoja(hoja, fila, i, tbody))
    );
}

function pintarFilaHoja(hoja, fila, indice, tbody) {
    const tr = document.createElement("tr");
    const tdNum = document.createElement("td");
    tdNum.className = "datos-table__num";
    tdNum.textContent = indice + 1;
    tr.appendChild(tdNum);

    hoja.columnas.forEach((campo, col) => {
        const td = document.createElement("td");
        const inp = document.createElement("input");
        inp.className = "datos-input";
        inp.type = "text";
        if (campo.tipo === "number") inp.inputMode = "decimal";
        inp.value = fila[campo.clave] ?? "";
        inp.addEventListener("input", () => {
            fila[campo.clave] = inp.value;
            actualizarBotonEjecutar();
        });
        inp.addEventListener("paste", (e) => pegarHoja(e, hoja, indice, col, tbody));
        td.appendChild(inp);
        tr.appendChild(td);
    });

    const tdAcc = document.createElement("td");
    tdAcc.className = "datos-table__acc";
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "datos-remove";
    btn.title = "Quitar fila";
    btn.innerHTML =
        '<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M6 7h12M9 7V5h6v2M10 11v6M14 11v6M7 7l1 12a1 1 0 001 1h6a1 1 0 001-1l1-12" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';
    btn.addEventListener("click", () => {
        const arr = state.hojasData[hoja.clave];
        arr.splice(indice, 1);
        if (arr.length === 0) arr.push({});
        renderCuerpoHoja(hoja, tbody);
        actualizarBotonEjecutar();
    });
    tdAcc.appendChild(btn);
    tr.appendChild(tdAcc);
    return tr;
}

function pegarHoja(e, hoja, row, col, tbody) {
    const texto = (e.clipboardData || window.clipboardData).getData("text");
    if (!texto || (!texto.includes("\t") && !texto.includes("\n"))) return;
    e.preventDefault();
    const arr = state.hojasData[hoja.clave];
    const filas = texto.replace(/\r/g, "").split("\n");
    if (filas.length && filas[filas.length - 1] === "") filas.pop();
    filas.forEach((linea, r) => {
        const destino = row + r;
        while (destino >= arr.length) arr.push({});
        linea.split("\t").forEach((val, c) => {
            const campo = hoja.columnas[col + c];
            if (campo) arr[destino][campo.clave] = val.trim();
        });
    });
    renderCuerpoHoja(hoja, tbody);
    actualizarBotonEjecutar();
}

function hojasCompletas() {
    if (!tieneHojas()) return true;
    const principal = state.proceso.hojas_manuales[0];
    const filas = (state.hojasData || {})[principal.clave] || [];
    return filas.some((fila) =>
        principal.columnas.every((c) => c.opcional || String(fila[c.clave] ?? "").trim().length > 0)
    );
}


// ---------- Requisitos ----------
function archivosCompletos() {
    if (!state.proceso) return false;
    return state.proceso.entradas.every((e) => Boolean(state.archivos[e.clave]));
}

function fechaValida() {
    return /^\d{8}$/.test(state.fecha);
}

function requisitosCompletos() {
    const p = state.proceso;
    if (!p || !p.disponible) return false;
    if (p.requiere_empresa && !state.empresa) return false;
    if (p.requiere_fecha && !fechaValida()) return false;
    if (state.modo === "manual") {
        return paramsCompletos() && (tieneHojas() ? hojasCompletas() : datosCompletos());
    }
    return archivosCompletos();
}

function actualizarBotonEjecutar() {
    btnEjecutar.disabled = !requisitosCompletos();
}

// ---------- Modo (Excel / manual) ----------
function setModo(modo) {
    state.modo = modo;
    document.querySelectorAll(".modo__tab").forEach((t) =>
        t.classList.toggle("is-active", t.dataset.modo === modo)
    );

    const manual = modo === "manual";
    const tieneParams = (state.proceso.esquema_parametros || []).length > 0;
    const hojas = tieneHojas();

    // En manual: parámetros + tabla(s), sin Excel. En excel: solo carga de archivo.
    paramBlock.hidden = !(manual && tieneParams);
    datosBlock.hidden = !(manual && !hojas);
    hojasBlock.hidden = !(manual && hojas);
    entradasContainer.hidden = manual;

    modoHint.textContent = manual
        ? "Escribe los parámetros y uno o más registros. La compañía se toma de la empresa elegida."
        : "Sube el Excel; los datos y parámetros se leen de sus hojas.";

    actualizarBotonEjecutar();
}

document.querySelectorAll(".modo__tab").forEach((tab) => {
    tab.addEventListener("click", () => setModo(tab.dataset.modo));
});

// ---------- Navegación entre procesos ----------
function seleccionarProceso(item) {
    if (window.Taller?.estaOcupado()) return;
    window.Taller?.ocultar();
    navItems.forEach((n) => n.classList.remove("is-active"));
    item.classList.add("is-active");

    const proceso = procesoPorId(item.dataset.proceso);
    state.proceso = proceso;
    state.empresa = null;
    state.fecha = "";
    if (fechaInput) fechaInput.value = "";

    tituloProceso.textContent = proceso.nombre;
    descProceso.textContent = proceso.descripcion;
    hojaBadge.textContent = `Hoja: ${proceso.hoja}`;
    document.getElementById("stepDatosDesc").textContent = proceso.id === "inventario_fisico"
        ? "Genera y descarga la trama mientras importa los conteos físicos a Siesa."
        : "Carga el archivo y ejecuta.";
    btnEjecutar.querySelector(".btn__label").textContent = proceso.id === "inventario_fisico"
        ? "Importar a Siesa" : "Ejecutar proceso";

    ocultarResultado();

    if (!proceso.disponible) {
        soonNote.hidden = false;
        stepEmpresa.hidden = true;
        stepDatos.hidden = true;
        return;
    }

    soonNote.hidden = true;

    empresaOptions.querySelectorAll(".empresa-card").forEach((c) => c.classList.remove("is-active"));

    fechaField.hidden = !proceso.requiere_fecha;
    modoParametros.hidden = !proceso.admite_manual;
    renderEntradas(proceso);
    renderParamForm(proceso);
    renderDatosTabla(proceso);
    renderHojas(proceso);
    setModo("excel");

    // Procesos sin empresa: se salta el paso 1 y se muestra directo el paso 2.
    if (proceso.requiere_empresa) {
        if (btnCambiarEmpresa) btnCambiarEmpresa.hidden = false;
        stepEmpresa.hidden = false;
        stepDatos.hidden = true;
    } else {
        if (btnCambiarEmpresa) btnCambiarEmpresa.hidden = true;
        stepEmpresa.hidden = true;
        stepDatos.hidden = false;
    }
}

navItems.forEach((item) => {
    item.addEventListener("click", () => seleccionarProceso(item));
});

// ---------- Selección de empresa (paso 1 -> paso 2) ----------
function seleccionarEmpresa(id) {
    if (window.Taller?.estaOcupado()) return;
    state.empresa = id;
    empresaOptions.querySelectorAll(".empresa-card").forEach((c) =>
        c.classList.toggle("is-active", c.dataset.empresa === id)
    );
    const emp = empresaPorId(id);
    empresaActualNombre.textContent = emp ? emp.corto : id;
    stepDatos.hidden = false;
    if (state.proceso.id === "taller") {
        stepEmpresa.hidden = true;
        stepDatos.hidden = true;
        window.Taller?.abrir(id, emp ? emp.corto : id);
    }
    actualizarBotonEjecutar();
    stepDatos.scrollIntoView({ behavior: "smooth", block: "start" });
}

if (empresaOptions) {
    empresaOptions.querySelectorAll(".empresa-card").forEach((card) => {
        card.addEventListener("click", () => seleccionarEmpresa(card.dataset.empresa));
    });
}

if (btnCambiarEmpresa) {
    btnCambiarEmpresa.addEventListener("click", () => {
        stepDatos.hidden = true;
        stepEmpresa.scrollIntoView({ behavior: "smooth", block: "start" });
    });
}

if (fechaInput) {
    fechaInput.addEventListener("input", (e) => {
        state.fecha = e.target.value.replace(/\D/g, "").slice(0, 8);
        e.target.value = state.fecha;
        actualizarBotonEjecutar();
    });
}

// Inicializa con el primer proceso activo.
const primerItem = document.querySelector(".nav__item.is-active") || navItems[0];
if (primerItem) seleccionarProceso(primerItem);

// ---------- Resultado ----------
function ocultarResultado() {
    resultCard.hidden = true;
    resultDetails.hidden = true;
    resultCard.classList.remove("is-success", "is-error");
}

function mostrarResultado(exito, titulo, mensaje, meta = "", respuesta = "", opciones = {}) {
    resultCard.hidden = false;
    resultCard.classList.remove("is-success", "is-error");
    resultCard.classList.add(exito ? "is-success" : "is-error");

    resultStatus.textContent = titulo;
    resultMeta.textContent = meta;
    resultMessage.textContent = mensaje;

    const summary = resultDetails.querySelector("summary");
    if (summary) {
        summary.textContent = opciones.etiquetaDetalle || "Ver respuesta del servicio";
    }

    if (respuesta) {
        resultRaw.textContent = formatearRespuesta(respuesta);
        resultDetails.hidden = false;
        resultDetails.open = Boolean(opciones.abrirDetalle);
    } else {
        resultDetails.hidden = true;
    }

    resultCard.scrollIntoView({ behavior: "smooth", block: "nearest" });
}

/** Separa las etiquetas del SOAP/XML en líneas para que el detalle sea legible. */
function formatearRespuesta(texto) {
    if (!texto) return "";
    if (texto.includes("</") || texto.includes("/>")) {
        return texto.replace(/>\s*</g, ">\n<").trim();
    }
    return texto;
}

// ---------- Descarga de la trama ----------
function descargarTexto(nombre, contenido) {
    const blob = new Blob([contenido], { type: "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const enlace = document.createElement("a");
    enlace.href = url;
    enlace.download = nombre || "trama.txt";
    document.body.appendChild(enlace);
    enlace.click();
    document.body.removeChild(enlace);
    URL.revokeObjectURL(url);
}

// ---------- Ejecución ----------
function setCargando(cargando) {
    const label = btnEjecutar.querySelector(".btn__label");
    const spinner = btnEjecutar.querySelector(".btn__spinner");
    btnEjecutar.disabled = cargando || !requisitosCompletos();
    spinner.hidden = !cargando;
    label.textContent = cargando ? "Procesando…" : state.proceso?.id === "inventario_fisico" ? "Importar a Siesa" : "Ejecutar proceso";
}

async function llamarProceso(url, formData) {
    setCargando(true);
    ocultarResultado();
    mostrarProgreso(0, "Subiendo archivo…");

    try {
        const data = await enviarConProgreso(url, formData);

        if (data.trama_txt) {
            descargarTexto(data.trama_nombre, data.trama_txt);
        }

        const meta = data.registros != null ? `${data.registros} registro(s)` : "";
        if (data.ok) {
            mostrarResultado(true, "Proceso exitoso", data.mensaje || "Ejecutado correctamente.", meta, data.respuesta || "", {
                etiquetaDetalle: "Ver respuesta del servicio",
            });
        } else {
            const detalle = data.detalle || data.respuesta || "";
            const titulo = data.tipo_error ? `Error: ${data.tipo_error}` : "Proceso con errores";
            mostrarResultado(false, titulo, data.mensaje || "Ocurrió un error.", meta, detalle, {
                etiquetaDetalle: "Ver detalle técnico (Python)",
                abrirDetalle: Boolean(data.detalle),
            });
        }
    } catch (err) {
        mostrarResultado(false, "Error de conexión", "No se pudo comunicar con el servidor. Intenta nuevamente.");
    } finally {
        ocultarProgreso();
        setCargando(false);
    }
}

// ---------- Progreso ----------
const progreso = document.getElementById("progreso");
const progresoMensaje = document.getElementById("progresoMensaje");
const progresoPct = document.getElementById("progresoPct");
const progresoRelleno = document.getElementById("progresoRelleno");

function mostrarProgreso(pct, mensaje) {
    const valor = Math.max(0, Math.min(100, Math.round(pct)));
    progreso.hidden = false;
    progresoPct.textContent = `${valor}%`;
    progresoRelleno.style.width = `${valor}%`;
    if (mensaje) progresoMensaje.textContent = mensaje;
}

function ocultarProgreso() {
    progreso.hidden = true;
    progresoRelleno.style.width = "0";
}

/**
 * Envía el formulario con XHR: la subida ocupa el 0-20% de la barra y el
 * procesamiento (eventos NDJSON del servidor, incluidos los lotes a Siesa) el resto.
 */
function enviarConProgreso(url, formData) {
    const PESO_SUBIDA = 20;
    return new Promise((resolve, reject) => {
        const xhr = new XMLHttpRequest();
        let leido = 0;
        let resultado = null;

        const procesarEventos = () => {
            const texto = xhr.responseText;
            const fin = texto.lastIndexOf("\n");
            if (fin < leido) return;
            texto.slice(leido, fin).split("\n").forEach((linea) => {
                if (!linea.trim()) return;
                let evento;
                try { evento = JSON.parse(linea); } catch { return; }
                if (evento.tipo === "progreso") {
                    mostrarProgreso(PESO_SUBIDA + (evento.pct * (100 - PESO_SUBIDA)) / 100, evento.mensaje);
                } else if (evento.tipo === "resultado") {
                    resultado = evento;
                }
            });
            leido = fin + 1;
        };

        xhr.open("POST", url);
        xhr.setRequestHeader("Accept", "application/x-ndjson");
        xhr.upload.onprogress = (e) => {
            if (e.lengthComputable) {
                mostrarProgreso((e.loaded / e.total) * PESO_SUBIDA, "Subiendo archivo…");
            }
        };
        xhr.onprogress = procesarEventos;
        xhr.onload = () => {
            procesarEventos();
            if (resultado) {
                mostrarProgreso(100, "Completado");
                resolve(resultado);
                return;
            }
            // Validaciones previas (400/404/501...) responden JSON normal.
            try { resolve(JSON.parse(xhr.responseText)); } catch { reject(new Error("Respuesta inválida")); }
        };
        xhr.onerror = () => reject(new Error("Error de red"));
        xhr.send(formData);
    });
}

function ejecutar() {
    if (!requisitosCompletos()) return;
    const formData = new FormData();
    formData.append("empresa", state.empresa);
    if (state.proceso.requiere_fecha) {
        formData.append("fecha", state.fecha);
    }
    formData.append("modo_parametros", state.modo);

    if (state.modo === "manual") {
        Object.entries(state.params).forEach(([clave, valor]) => {
            formData.append(`param_${clave}`, valor);
        });
        if (tieneHojas()) {
            formData.append("hojas", JSON.stringify(state.hojasData || {}));
        } else {
            formData.append("datos", JSON.stringify(state.registros));
        }
    } else {
        state.proceso.entradas.forEach((entrada) => {
            formData.append(entrada.clave, state.archivos[entrada.clave]);
        });
    }

    llamarProceso(`/api/procesar/${state.proceso.id}`, formData);
}

btnEjecutar.addEventListener("click", ejecutar);
