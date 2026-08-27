let MAQUINAS = [];
// Rutas hacia la informacion
const ARCHIVO_PRINCIPAL    = "documentos/Maquinas.xls";
const ARCHIVO_VERIFICACION = "documentos/Verificacion.xls";
const ARCHIVO_CALIBRACION  = "documentos/Calibracion.xls";

// Mapeo principal de maquinas
const COLUMNAS_PRINCIPAL = {
    "Unidad": "Unidad",
    "Serial number": "Nº Serie",
    "Nº inventario URJC": "Inventario URJC",
    "Modelo": "Modelo",
    "Fabricante": "Fabricante",
    "Proveedor": "Proveedor",
    "Rango medida": "Rango de medida",
    "Resolución": "Resolución",
    "Marcado CE": "Marcado CE",
    "Declaración conformidad": "Declaración conformidad",
    "Manuales (Si/No)": "Manuales",
    "Responsable equipo": "Responsable equipo",
    "Responsable calidad": "Responsable calidad",
    "Procedimientos": "Procedimientos",
    "Ubicación habitual": "Ubicación",
    "F. alta": "Fecha alta",
    "F. baja": "Fecha baja",
    "Potencia del equipo (W)": "Potencia (W)",
    "Nº de horas estimadas de funcionamiento anuales": "Horas est./año",
    "Fecha de última_2": "Verif. interna (última)",
    "Fecha de Próxima_3": "Verif. interna (próxima)",
    "Fecha de última_4": "Mant. interno (última)",
    "Fecha de Próxima_5": "Mant. interno (próxima)"
};

// Mapeo Verificacion.xls y Calibracion.xls 
// Solo se mapean datos utiles
// Calibración interna  → frecuencia, rango, criterio, fechas
// Verificación interna → frecuencia, rango, criterio, fechas
// Mantenimiento interno → frecuencia, fechas

const COLUMNAS_EXTRA = {
    "Técnicas asociadas":       "Técnicas asociadas",
    "Observaciones":            "Observaciones",

    // Calibración interna (Calibracion.xls)
    "Frecuencia_1":             "Calibración — Frecuencia (días)",
    "Rango_1":                  "Calibración — Rango",
    "Criterio de Aceptación_1": "Calibración — Criterio de aceptación",
    "Fecha de última":          "Calibración — Última",
    "Fecha de Próxima_1":       "Calibración — Próxima",

    // Verificación interna (Verificacion.xls)
    "Frecuencia_3":             "Verificación — Frecuencia (días)",
    "Rango_3":                  "Verificación — Rango",
    "Criterio de Aceptación_3": "Verificación — Criterio de aceptación",
    "Fecha de última_2":        "Verificación — Última",
    "Fecha de Próxima_3":       "Verificación — Próxima",

    // Mantenimiento interno (ambos archivos)
    "Frecuencia_5":             "Mantenimiento — Frecuencia (días)",
    "Fecha de última_4":        "Mantenimiento — Última",
    "Fecha de Próxima_5":       "Mantenimiento — Próxima"
};

function formatearFecha(valor) {
    if (valor instanceof Date) {
        const d = String(valor.getDate()).padStart(2, "0");
        const m = String(valor.getMonth() + 1).padStart(2, "0");
        const y = valor.getFullYear();
        return d + "/" + m + "/" + y;
    }
    if (typeof valor === "number") {
        const fecha = XLSX.SSF.parse_date_code(valor);
        if (fecha) {
            const d = String(fecha.d).padStart(2, "0");
            const m = String(fecha.m).padStart(2, "0");
            return d + "/" + m + "/" + fecha.y;
        }
    }
    if (typeof valor === "string") {
        const s = valor.trim();
        if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(s)) {
            const [d, m, y] = s.split("/");
            return d.padStart(2, "0") + "/" + m.padStart(2, "0") + "/" + y;
        }
    }
    return null;
}

function limpiarValor(valor, esFecha) {
    if (valor === null || valor === undefined || valor === "") return null;

    if (esFecha) {
        const f = formatearFecha(valor);
        if (f) return f;
    }

    let s = String(valor).trim();
    s = s.replace(/\r\n|\r|\n/g, " ");
    s = s.replace(/\s{2,}/g, " ");
    return (s === "" || s.toLowerCase() === "nan") ? null : s;
}

const CAMPOS_FECHA = new Set([
    "Verif. interna (última)", "Verif. interna (próxima)",
    "Mant. interno (última)", "Mant. interno (próxima)",
    "Fecha alta", "Fecha baja",
    "Calibración — Última", "Calibración — Próxima",
    "Verificación — Última", "Verificación — Próxima",
    "Mantenimiento — Última", "Mantenimiento — Próxima"
]);

function tituloCaso(str) {
    return str.toLowerCase().replace(/(^|\s)\S/g, function(c) { return c.toUpperCase(); });
}

async function cargarXLS(ruta) {
    const resp = await fetch(ruta);
    if (!resp.ok) throw new Error("No se pudo cargar " + ruta + " (HTTP " + resp.status + ")");
    const buffer = await resp.arrayBuffer();
    const wb = XLSX.read(buffer, { type: "array", cellDates: true });
    return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: null, raw: true });
}

function claveEquipo(str) {
    return String(str).trim().toUpperCase()
        .replace(/\/+/g, "/").replace(/\s*\/\s*/g, "/")
        .replace(/\s{2,}/g, " ").replace(/[\r\n]+/g, " ");
}

async function cargarExcel() {
    try {
        // Carga en paralelo los tres excels
        const [filasPrincipal, filasVer, filasCal] = await Promise.all([
            cargarXLS(ARCHIVO_PRINCIPAL),
            cargarXLS(ARCHIVO_VERIFICACION).catch(() => []),
            cargarXLS(ARCHIVO_CALIBRACION).catch(() => [])
        ]);

        // Construir mapa de datos extra: clave normalizada → array de filas
        // (puede haber varias filas con el mismo equipo, ej. Calibre de interiores x4)
        const mapaExtra = {};
        [...filasVer, ...filasCal].forEach(function(fila) {
            const eq = fila["Equipo"];
            if (!eq) return;
            const clave = claveEquipo(eq);
            if (!mapaExtra[clave]) mapaExtra[clave] = [];
            mapaExtra[clave].push(fila);
        });

        // Parsear máquinas del archivo principal
        MAQUINAS = filasPrincipal.map(function(fila, idx) {
            const equipoRaw = limpiarValor(fila["Equipo"], false);
            if (!equipoRaw) return null;

            const nombre = tituloCaso(equipoRaw.split("//")[0].trim());
            const registro = { id: idx + 2, nombre: nombre, nombre_completo: equipoRaw };

            // Datos del archivo principal
            for (const col in COLUMNAS_PRINCIPAL) {
                const etiqueta = COLUMNAS_PRINCIPAL[col];
                const v = limpiarValor(fila[col], CAMPOS_FECHA.has(etiqueta));
                if (v) registro[etiqueta] = v;
            }

            // Cruzar con datos extra (Verificacion + Calibracion)
            const clave = claveEquipo(equipoRaw);
            const filasExtra = mapaExtra[clave] || [];
            if (filasExtra.length > 0) {
                // Usar la primera fila que tenga datos en cada campo
                for (const col in COLUMNAS_EXTRA) {
                    const etiqueta = COLUMNAS_EXTRA[col];
                    if (registro[etiqueta]) continue; // ya esta del principal
                    for (const fe of filasExtra) {
                        const v = limpiarValor(fe[col], CAMPOS_FECHA.has(etiqueta));
                        if (v) { registro[etiqueta] = v; break; }
                    }
                }
            }

            return registro;
        }).filter(Boolean);

        // Acceso de los QR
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
    estadoVacio.innerHTML =
        '<svg width="52" height="52" viewBox="0 0 64 64" fill="none">' +
        '<circle cx="32" cy="32" r="22" stroke="#dc2626" stroke-width="4"/>' +
        '<line x1="32" y1="20" x2="32" y2="36" stroke="#dc2626" stroke-width="4" stroke-linecap="round"/>' +
        '<circle cx="32" cy="46" r="2.5" fill="#dc2626"/></svg>' +
        '<p style="color:#b91c1c; font-weight:600;">No se pudieron cargar los datos del Excel</p>' +
        '<span>' + msg + '. Comprueba que "' + ARCHIVO_EXCEL + '" esté en la raíz del proyecto y que la página se sirva por http(s).</span>';
    estadoVacio.style.display = "flex";
}

// Vista de la ficha individual (QR)
function mostrarFicha(idParam) {
    // Ocultar la interfaz del buscador completo
    document.body.classList.add("modo-ficha");
    document.querySelector(".leyenda").style.display = "none";
    document.querySelector(".hero").style.display = "none";
    document.querySelector(".contenedor").style.display = "none";

    const vista = document.getElementById("vista-ficha");
    const cont  = document.getElementById("ficha-card-container");
    const titulo = document.getElementById("ficha-titulo");
    vista.classList.add("activa");

    const id = parseInt(idParam, 10);
    const maquina = MAQUINAS.find(m => m.id === id);

    if (!maquina) {
        titulo.textContent = "Ficha técnica";
        cont.innerHTML =
            '<div class="ficha-error">' +
            '<svg width="52" height="52" viewBox="0 0 64 64" fill="none">' +
            '<circle cx="32" cy="32" r="22" stroke="#dc2626" stroke-width="4"/>' +
            '<line x1="32" y1="20" x2="32" y2="36" stroke="#dc2626" stroke-width="4" stroke-linecap="round"/>' +
            '<circle cx="32" cy="46" r="2.5" fill="#dc2626"/></svg>' +
            '<p>Máquina no encontrada</p>' +
            '<span>No existe ningún equipo con el identificador "' + idParam + '".</span>' +
            '</div>';
        return;
    }

    titulo.textContent = maquina.nombre;

    const card = crearTarjeta(maquina);
    // En la ficha individual mostramos todas las secciones abiertas
    card.querySelectorAll(".seccion-titulo").forEach(t => t.classList.add("abierto"));
    card.querySelectorAll(".seccion-cuerpo").forEach(c => c.classList.add("visible"));
    cont.appendChild(card);
}


const GRUPOS = [
    { titulo: "Identificación", campos: [
        "Unidad","Nº Serie","Inventario URJC","Modelo","Fabricante","Proveedor",
        "Técnicas asociadas"
    ]},
    { titulo: "Características técnicas", campos: [
        "Rango de medida","Resolución","Potencia (W)","Horas est./año"
    ]},
    { titulo: "Documentación", campos: [
        "Marcado CE","Declaración conformidad","Manuales","Procedimientos","Observaciones"
    ]},
    { titulo: "Responsables y ubicación", campos: [
        "Responsable equipo","Responsable calidad","Ubicación","Fecha alta","Fecha baja"
    ]},
    { titulo: "Calibración interna", campos: [
        "Calibración — Frecuencia (días)",
        "Calibración — Rango",
        "Calibración — Criterio de aceptación",
        "Calibración — Última",
        "Calibración — Próxima"
    ]},
    { titulo: "Verificación interna", campos: [
        "Verificación — Frecuencia (días)",
        "Verificación — Rango",
        "Verificación — Criterio de aceptación",
        "Verificación — Última",
        "Verificación — Próxima",
        "Verif. interna (última)",
        "Verif. interna (próxima)"
    ]},
    { titulo: "Mantenimiento", campos: [
        "Mantenimiento — Frecuencia (días)",
        "Mantenimiento — Última",
        "Mantenimiento — Próxima",
        "Mant. interno (última)",
        "Mant. interno (próxima)"
    ]},
];

const CAMPOS_FECHA_PROXIMA = [
    "Mant. interno (próxima)", "Verif. interna (próxima)",
    "Calibración — Próxima",
    "Verificación — Próxima",
    "Mantenimiento — Próxima"
];

//Calcular estado de mantenimiento 
function estadoMantenimiento(m) {
    const hoy = new Date(); hoy.setHours(0,0,0,0);
    let mejor = null; // guardamos la fecha más urgente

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
    if (mejor.diff < 0)  return { estado: "vencido", ...mejor };
    if (mejor.diff <= 30) return { estado: "aviso",   ...mejor };
    return { estado: "ok", ...mejor };
}

// Poblar desplegable
const selMaquina  = document.getElementById("sel-maquina");
const inputBusq   = document.getElementById("input-busqueda");
const btnBuscar   = document.getElementById("btn-buscar");
const grid        = document.getElementById("grid-resultados");
const estadoVacio = document.getElementById("estado-vacio");
const sinRes      = document.getElementById("sin-resultados");
const contador    = document.getElementById("contador");

function inicializarBuscador() {
const nombresUnicos = [...new Set(MAQUINAS.map(m => m.nombre))].sort((a,b) => a.localeCompare(b,"es"));
nombresUnicos.forEach(n => {
    const opt = document.createElement("option");
    opt.value = n; opt.textContent = n;
    selMaquina.appendChild(opt);
});

//Calcular contadores y rellenar panel resumen 
let counts = { ok: 0, aviso: 0, vencido: 0, nd: 0 };
MAQUINAS.forEach(m => counts[estadoMantenimiento(m).estado]++);
document.getElementById("num-ok").textContent      = counts.ok;
document.getElementById("num-aviso").textContent   = counts.aviso;
document.getElementById("num-vencido").textContent = counts.vencido;
document.getElementById("num-nd").textContent      = counts.nd;
}

//Filtrar por estado desde el panel resumen
let filtroEstadoActivo = null;
function filtrarPorEstado(estado, el) {
    if (filtroEstadoActivo === estado) {
        // Desactivar
        filtroEstadoActivo = null;
        document.querySelectorAll(".resumen-card").forEach(c => c.classList.remove("activo"));
        mostrarVacio(); return;
    }
    filtroEstadoActivo = estado;
    document.querySelectorAll(".resumen-card").forEach(c => c.classList.remove("activo"));
    el.classList.add("activo");
    selMaquina.value = ""; inputBusq.value = "";
    const res = MAQUINAS.filter(m => estadoMantenimiento(m).estado === estado);
    renderResultados(res);
    document.getElementById("resultados").scrollIntoView({ behavior: "smooth", block: "start" });
}

selMaquina.addEventListener("change", () => {
    filtroEstadoActivo = null;
    document.querySelectorAll(".resumen-card").forEach(c => c.classList.remove("activo"));
    if (selMaquina.value) inputBusq.value = "";
    buscar();
});
inputBusq.addEventListener("input", () => {
    filtroEstadoActivo = null;
    document.querySelectorAll(".resumen-card").forEach(c => c.classList.remove("activo"));
    if (inputBusq.value.trim()) selMaquina.value = "";
    buscar();
});
btnBuscar.addEventListener("click", buscar);
inputBusq.addEventListener("keydown", e => { if (e.key === "Enter") buscar(); });

function buscar() {
    const nf = selMaquina.value.trim().toLowerCase();
    const tf = inputBusq.value.trim().toLowerCase();
    if (!nf && !tf) { mostrarVacio(); return; }
    let res;
    if (nf) res = MAQUINAS.filter(m => m.nombre.toLowerCase() === nf);
    else    res = MAQUINAS.filter(m => Object.values(m).join(" ").toLowerCase().includes(tf));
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

    // Ordenar: vencidos primero, luego aviso, ok, nd
    const orden = { vencido: 0, aviso: 1, ok: 2, nd: 3 };
    resultados
        .slice()
        .sort((a,b) => orden[estadoMantenimiento(a).estado] - orden[estadoMantenimiento(b).estado])
        .forEach(m => grid.appendChild(crearTarjeta(m)));
}

function crearTarjeta(m) {
    const { estado, diff, fecha, campo } = estadoMantenimiento(m);

    const card = document.createElement("article");
    card.className = "tarjeta-maquina";

    // Franja de color superior
    const franja = document.createElement("div");
    franja.className = `tarjeta-estado-franja ${estado}`;
    card.appendChild(franja);

    // Cabecera con badge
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

    // Banner de alerta (solo aviso y vencido)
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

    // Secciones acordeón
    GRUPOS.forEach((grupo, idx) => {
        const camposPresentes = grupo.campos.filter(c => m[c]);
        if (!camposPresentes.length) return;

        const sec = document.createElement("div");
        sec.className = "seccion-grupo";

        const tit = document.createElement("div");
        tit.className = "seccion-titulo";
        tit.innerHTML = `<span>${grupo.titulo}</span><span class="chevron">&#9660;</span>`;
        tit.addEventListener("click", () => {
            tit.classList.toggle("abierto");
            cuerpo.classList.toggle("visible");
        });

        const cuerpo = document.createElement("div");
        const abierto = tit.className.includes("abierto");
        cuerpo.className = "seccion-cuerpo" + (abierto ? " visible" : "");

        camposPresentes.forEach(c => {
            const val = m[c];
            const fila = document.createElement("div");
            fila.className = "dato-fila";

            // Color en filas de fecha próxima
            if (CAMPOS_FECHA_PROXIMA.includes(c) && val) {
                const es = estadoMantenimiento({ [c]: val });
                if (es.estado !== "nd") fila.classList.add(`fecha-${es.estado}`);
            }

            let valHTML = val;
            if (val === "Si") valHTML = `<span class="badge-si">✓ Sí</span>`;
            if (val === "No") valHTML = `<span class="badge-no">✗ No</span>`;

            // Colorear valor si es fecha próxima con estado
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

// Solo lanzar automáticamente si el usuario ya está autenticado
// Si viene por QR sin sesión, el modal de Buscador.html llamará a cargarExcel() tras el login
if (sessionStorage.getItem('upf_buscador_auth') === 'granted') {
    cargarExcel();
}