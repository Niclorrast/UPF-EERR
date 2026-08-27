let EQUIPOS = [];
const ARCHIVO_RENOVABLES = "documentos/Renovables.xls";

// Mapeo por índice de columna (evita colisiones por nombres duplicados)
const COLUMNAS_POR_INDICE = {
    0:  "Equipo_raw",
    1:  "Unidad",
    2:  "Técnicas asociadas",
    3:  "Nº Serie",
    4:  "Inventario URJC",
    5:  "Modelo",
    6:  "Proveedor",
    7:  "Fabricante",
    8:  "Nombre software",
    9:  "Versión software",
    10: "Procedimientos",
    11: "Responsable equipo",
    12: "Responsable calidad",
    13: "Rango de medida",
    14: "Resolución",
    15: "Marcado CE",
    16: "Declaración conformidad",
    17: "Manuales",
    18: "Instrucciones",
    19: "Fecha alta",
    20: "Fecha baja",
    21: "Motivo baja",
    22: "Ubicación",
    23: "Observaciones",
    24: "Calibración externa",
    25: "Cal. externa — Frecuencia (días)",
    26: "Cal. externa — Rango",
    27: "Cal. externa — Criterio de aceptación",
    28: "Cal. externa — Última",
    29: "Cal. externa — Próxima",
    30: "Calibración interna",
    31: "Cal. interna — Frecuencia (días)",
    32: "Cal. interna — Rango",
    33: "Cal. interna — Criterio de aceptación",
    34: "Cal. interna — Última",
    35: "Cal. interna — Próxima",
    36: "Verificación externa",
    37: "Verif. externa — Frecuencia (días)",
    38: "Verif. externa — Rango",
    39: "Verif. externa — Criterio de aceptación",
    40: "Verif. externa — Última",
    41: "Verif. externa — Próxima",
    42: "Verificación interna",
    43: "Verif. interna — Frecuencia (días)",
    44: "Verif. interna — Rango",
    45: "Verif. interna — Criterio de aceptación",
    46: "Verif. interna — Última",
    47: "Verif. interna — Próxima",
    48: "Mantenimiento externo",
    49: "Mant. externo — Frecuencia (días)",
    50: "Mant. externo — Última",
    51: "Mant. externo — Próxima",
    52: "Mantenimiento interno",
    53: "Mant. interno — Frecuencia (días)",
    54: "Mant. interno — Última",
    55: "Mant. interno — Próxima",
    56: "Potencia (W)",
    57: "Horas est./año"
};

const CAMPOS_FECHA = new Set([
    "Fecha alta", "Fecha baja",
    "Cal. externa — Última", "Cal. externa — Próxima",
    "Cal. interna — Última", "Cal. interna — Próxima",
    "Verif. externa — Última", "Verif. externa — Próxima",
    "Verif. interna — Última", "Verif. interna — Próxima",
    "Mant. externo — Última", "Mant. externo — Próxima",
    "Mant. interno — Última", "Mant. interno — Próxima"
]);

const CAMPOS_FECHA_PROXIMA = [
    "Cal. externa — Próxima",
    "Cal. interna — Próxima",
    "Verif. externa — Próxima",
    "Verif. interna — Próxima",
    "Mant. externo — Próxima",
    "Mant. interno — Próxima"
];

const GRUPOS = [
    { titulo: "Identificación", campos: [
        "Unidad", "Nº Serie", "Inventario URJC", "Modelo", "Fabricante", "Proveedor",
        "Nombre software", "Versión software", "Técnicas asociadas"
    ]},
    { titulo: "Documentación", campos: [
        "Marcado CE", "Declaración conformidad", "Manuales", "Instrucciones",
        "Procedimientos", "Observaciones", "Motivo baja"
    ]},
    { titulo: "Responsables y ubicación", campos: [
        "Responsable equipo", "Responsable calidad", "Ubicación", "Fecha alta", "Fecha baja"
    ]},
    { titulo: "Mantenimiento interno", campos: [
        "Mant. interno — Frecuencia (días)",
        "Mant. interno — Última", "Mant. interno — Próxima"
    ]}
];

function formatearFecha(valor) {
    if (!valor && valor !== 0) return null;
    // String con formato dd/mm/yyyy
    if (typeof valor === "string") {
        const s = valor.trim();
        if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(s)) {
            const [d, m, y] = s.split("/");
            return d.padStart(2,"0") + "/" + m.padStart(2,"0") + "/" + y;
        }
        return null;
    }
    // Número serial de Excel
    if (typeof valor === "number") {
        try {
            const f = XLSX.SSF.parse_date_code(valor);
            if (f) return String(f.d).padStart(2,"0") + "/" + String(f.m).padStart(2,"0") + "/" + f.y;
        } catch(e) {}
    }
    // Objeto Date
    if (valor instanceof Date && !isNaN(valor)) {
        return String(valor.getDate()).padStart(2,"0") + "/" +
               String(valor.getMonth()+1).padStart(2,"0") + "/" +
               valor.getFullYear();
    }
    return null;
}

function limpiarValor(valor, esFecha) {
    if (valor === null || valor === undefined || valor === "") return null;
    if (esFecha) {
        const f = formatearFecha(valor);
        if (f) return f;
        // Si es fecha pero no se pudo parsear, no mostrar el número crudo
        return null;
    }
    let s = String(valor).trim().replace(/\r\n|\r|\n/g, " ").replace(/\s{2,}/g, " ");
    return (s === "" || s.toLowerCase() === "nan") ? null : s;
}

function tituloCaso(str) {
    return str.toLowerCase().replace(/(^|\s)\S/g, c => c.toUpperCase());
}

async function cargarExcel() {
    try {
        const resp = await fetch(ARCHIVO_RENOVABLES);
        if (!resp.ok) throw new Error("HTTP " + resp.status);
        const buffer = await resp.arrayBuffer();
        const wb = XLSX.read(buffer, { type: "array", cellDates: false });
        const ws = wb.Sheets[wb.SheetNames[0]];

        // Leer como array de arrays para acceder por índice de columna
        const filas = XLSX.utils.sheet_to_json(ws, {
            header: 1,
            defval: null,
            raw: true
        });

        // filas[0] = cabeceras, filas[1..n] = datos
        EQUIPOS = filas.slice(1).map(function(fila, idx) {
            // Columna 0 = nombre del equipo
            const equipoRaw = limpiarValor(fila[0], false);
            if (!equipoRaw) return null;

            const nombre = tituloCaso(equipoRaw.split("//")[0].trim());
            const registro = { id: idx + 2, nombre: nombre, nombre_completo: equipoRaw };

            for (const [idxStr, etiqueta] of Object.entries(COLUMNAS_POR_INDICE)) {
                const col = Number(idxStr);
                if (col === 0) continue; // ya procesado
                if (etiqueta === "Equipo_raw") continue;
                const v = limpiarValor(fila[col], CAMPOS_FECHA.has(etiqueta));
                if (v !== null) registro[etiqueta] = v;
            }

            return registro;
        }).filter(Boolean);

        console.log("Equipos cargados:", EQUIPOS.length, EQUIPOS[0]);

        const params = new URLSearchParams(window.location.search);
        const idParam = params.get("id");
        if (idParam !== null) {
            mostrarFicha(idParam);
        } else {
            inicializarBuscador();
        }
    } catch (err) {
        console.error("Error al cargar el Excel:", err);
        mostrarErrorCarga(err.message);
    }
}

function mostrarErrorCarga(msg) {
    const estadoVacio = document.getElementById("estado-vacio");
    estadoVacio.innerHTML =
        '<svg width="52" height="52" viewBox="0 0 64 64" fill="none">' +
        '<circle cx="32" cy="32" r="22" stroke="#dc2626" stroke-width="4"/>' +
        '<line x1="32" y1="20" x2="32" y2="36" stroke="#dc2626" stroke-width="4" stroke-linecap="round"/>' +
        '<circle cx="32" cy="46" r="2.5" fill="#dc2626"/></svg>' +
        '<p style="color:#b91c1c; font-weight:600;">No se pudieron cargar los datos del Excel</p>' +
        '<span>' + msg + '</span>';
    estadoVacio.style.display = "flex";
}

function mostrarFicha(idParam) {
    document.body.classList.add("modo-ficha");
    document.querySelector(".leyenda").style.display = "none";
    document.querySelector(".hero").style.display = "none";
    document.querySelector(".contenedor").style.display = "none";

    const vista  = document.getElementById("vista-ficha");
    const cont   = document.getElementById("ficha-card-container");
    const titulo = document.getElementById("ficha-titulo");
    vista.classList.add("activa");

    const id = parseInt(idParam, 10);
    const equipo = EQUIPOS.find(e => e.id === id);

    if (!equipo) {
        titulo.textContent = "Ficha técnica";
        cont.innerHTML = '<div class="ficha-error"><p>Equipo no encontrado</p>' +
            '<span>No existe ningún equipo con el identificador "' + idParam + '".</span></div>';
        return;
    }

    titulo.textContent = equipo.nombre;
    const card = crearTarjeta(equipo);
    card.querySelectorAll(".seccion-titulo").forEach(t => t.classList.add("abierto"));
    card.querySelectorAll(".seccion-cuerpo").forEach(c => c.classList.add("visible"));
    cont.appendChild(card);
}

function estadoMantenimiento(m) {
    const hoy = new Date(); hoy.setHours(0,0,0,0);
    let mejor = null;

    CAMPOS_FECHA_PROXIMA.forEach(campo => {
        const str = m[campo];
        if (!str) return;
        const partes = str.split("/");
        if (partes.length !== 3) return;
        const fecha = new Date(`${partes[2]}-${partes[1]}-${partes[0]}`);
        if (isNaN(fecha)) return;
        const diff = Math.round((fecha - hoy) / 86400000);
        if (mejor === null || diff < mejor.diff) mejor = { diff, fecha: str, campo };
    });

    if (!mejor) return { estado: "nd", diff: null, fecha: null, campo: null };
    if (mejor.diff < 0)   return { estado: "vencido", ...mejor };
    if (mejor.diff <= 30) return { estado: "aviso",   ...mejor };
    return { estado: "ok", ...mejor };
}

const selEquipo   = document.getElementById("sel-maquina");
const inputBusq   = document.getElementById("input-busqueda");
const btnBuscar   = document.getElementById("btn-buscar");
const grid        = document.getElementById("grid-resultados");
const estadoVacio = document.getElementById("estado-vacio");
const sinRes      = document.getElementById("sin-resultados");
const contador    = document.getElementById("contador");

function inicializarBuscador() {
    const nombresUnicos = [...new Set(EQUIPOS.map(e => e.nombre))].sort((a,b) => a.localeCompare(b,"es"));
    nombresUnicos.forEach(n => {
        const opt = document.createElement("option");
        opt.value = n; opt.textContent = n;
        selEquipo.appendChild(opt);
    });

    let counts = { ok: 0, aviso: 0, vencido: 0, nd: 0 };
    EQUIPOS.forEach(e => counts[estadoMantenimiento(e).estado]++);
    document.getElementById("num-ok").textContent      = counts.ok;
    document.getElementById("num-aviso").textContent   = counts.aviso;
    document.getElementById("num-vencido").textContent = counts.vencido;
    document.getElementById("num-nd").textContent      = counts.nd;
}

let filtroEstadoActivo = null;
function filtrarPorEstado(estado, el) {
    if (filtroEstadoActivo === estado) {
        filtroEstadoActivo = null;
        document.querySelectorAll(".resumen-card").forEach(c => c.classList.remove("activo"));
        mostrarVacio(); return;
    }
    filtroEstadoActivo = estado;
    document.querySelectorAll(".resumen-card").forEach(c => c.classList.remove("activo"));
    el.classList.add("activo");
    selEquipo.value = ""; inputBusq.value = "";
    const res = EQUIPOS.filter(e => estadoMantenimiento(e).estado === estado);
    renderResultados(res);
    document.getElementById("resultados").scrollIntoView({ behavior: "smooth", block: "start" });
}

selEquipo.addEventListener("change", () => {
    filtroEstadoActivo = null;
    document.querySelectorAll(".resumen-card").forEach(c => c.classList.remove("activo"));
    if (selEquipo.value) inputBusq.value = "";
    buscar();
});
inputBusq.addEventListener("input", () => {
    filtroEstadoActivo = null;
    document.querySelectorAll(".resumen-card").forEach(c => c.classList.remove("activo"));
    if (inputBusq.value.trim()) selEquipo.value = "";
    buscar();
});
btnBuscar.addEventListener("click", buscar);
inputBusq.addEventListener("keydown", e => { if (e.key === "Enter") buscar(); });

function buscar() {
    const nf = selEquipo.value.trim().toLowerCase();
    const tf = inputBusq.value.trim().toLowerCase();
    if (!nf && !tf) { mostrarVacio(); return; }
    let res;
    if (nf) res = EQUIPOS.filter(e => e.nombre.toLowerCase() === nf);
    else    res = EQUIPOS.filter(e => Object.values(e).join(" ").toLowerCase().includes(tf));
    renderResultados(res);
}

function mostrarVacio() {
    estadoVacio.style.display = "flex";
    sinRes.style.display      = "none";
    grid.style.display        = "none";
    contador.style.display    = "none";
}

function renderResultados(resultados) {
    estadoVacio.style.display = "none";
    grid.innerHTML = "";
    if (!resultados.length) {
        sinRes.style.display   = "flex";
        grid.style.display     = "none";
        contador.style.display = "none";
        return;
    }
    sinRes.style.display   = "none";
    grid.style.display     = "grid";
    contador.style.display = "block";
    contador.innerHTML     = `Mostrando <strong>${resultados.length}</strong> resultado${resultados.length !== 1 ? "s" : ""}`;

    const orden = { vencido: 0, aviso: 1, ok: 2, nd: 3 };
    resultados
        .slice()
        .sort((a,b) => orden[estadoMantenimiento(a).estado] - orden[estadoMantenimiento(b).estado])
        .forEach(e => grid.appendChild(crearTarjeta(e)));
}

function crearTarjeta(m) {
    const { estado, diff, fecha, campo } = estadoMantenimiento(m);

    const card = document.createElement("article");
    card.className = "tarjeta-maquina";

    const franja = document.createElement("div");
    franja.className = `tarjeta-estado-franja ${estado}`;
    card.appendChild(franja);

    const cab = document.createElement("div");
    cab.className = "tarjeta-cabecera";

    const textos = document.createElement("div");
    textos.className = "tarjeta-cabecera-texto";
    textos.innerHTML = `
        <div class="tarjeta-nombre">${m.nombre}</div>
        <div class="tarjeta-nombre-completo" title="${m.nombre_completo}">${m.nombre_completo}</div>`;

    const badgeTextos = {
        ok:      "Al día",
        aviso:   diff === 0 ? "Vence hoy" : `${diff}d`,
        vencido: diff === -1 ? "Venció ayer" : `Venció hace ${Math.abs(diff)}d`,
        nd:      "Sin fecha"
    };
    const badge = document.createElement("div");
    badge.className = `badge-estado ${estado}`;
    badge.innerHTML = `<span class="badge-dot"></span>${badgeTextos[estado]}`;

    cab.appendChild(textos);
    cab.appendChild(badge);
    card.appendChild(cab);

    if (estado === "vencido" || estado === "aviso") {
        const banner = document.createElement("div");
        banner.className = `tarjeta-alerta ${estado}`;
        const icono = estado === "vencido"
            ? `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>`
            : `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><path d="M10.29 3.86L1.82 18a2 2 0 001.71 3h16.94a2 2 0 001.71-3L13.71 3.86a2 2 0 00-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>`;
        const msg = estado === "vencido"
            ? `Mantenimiento vencido — ${campo}: ${fecha}`
            : `Próximo mantenimiento el ${fecha} (en ${diff} día${diff !== 1 ? "s" : ""})`;
        banner.innerHTML = `${icono} ${msg}`;
        card.appendChild(banner);
    }

    GRUPOS.forEach(grupo => {
        const camposPresentes = grupo.campos.filter(c => m[c]);
        if (!camposPresentes.length) return;

        const sec = document.createElement("div");
        sec.className = "seccion-grupo";

        const tit = document.createElement("div");
        tit.className = "seccion-titulo";
        tit.innerHTML = `<span>${grupo.titulo}</span><span class="chevron">&#9660;</span>`;

        const cuerpo = document.createElement("div");
        cuerpo.className = "seccion-cuerpo";

        tit.addEventListener("click", () => {
            tit.classList.toggle("abierto");
            cuerpo.classList.toggle("visible");
        });

        camposPresentes.forEach(c => {
            const val = m[c];
            const fila = document.createElement("div");
            fila.className = "dato-fila";

            if (CAMPOS_FECHA_PROXIMA.includes(c) && val) {
                const es = estadoMantenimiento({ [c]: val });
                if (es.estado !== "nd") fila.classList.add(`fecha-${es.estado}`);
            }

            let valHTML = val;
            if (val === "Si") valHTML = `<span class="badge-si">✓ Sí</span>`;
            if (val === "No") valHTML = `<span class="badge-no">✗ No</span>`;

            if (CAMPOS_FECHA_PROXIMA.includes(c) && val) {
                const es = estadoMantenimiento({ [c]: val });
                if (es.estado !== "nd") valHTML = `<span class="${es.estado}">${val}</span>`;
            }

            fila.innerHTML = `<span class="dato-etiqueta">${c}</span><span class="dato-valor">${valHTML}</span>`;
            cuerpo.appendChild(fila);
        });

        sec.appendChild(tit);
        sec.appendChild(cuerpo);
        card.appendChild(sec);
    });

    return card;
}

// Solo lanzar si ya está autenticado
if (sessionStorage.getItem('upf_renovables_auth') === 'granted') {
    cargarExcel();
}