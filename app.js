if("serviceWorker" in navigator){

    navigator.serviceWorker
        .register("service-worker.js");

}


let productos = [];
let indiceActual = -1;

function guardarDatos() {

    localStorage.setItem(
        "surtidor_productos",
        JSON.stringify(productos)
    );

}

localStorage.setItem(
    "surtidor_indice",
    indiceActual
);

function normalizarTexto(texto) {
    return String(texto || "")
        .trim()
        .toLowerCase()
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "");
}

function obtenerColumnas(encabezados) {

    const columnas = {};

    encabezados.forEach((titulo, indice) => {

        const t = normalizarTexto(titulo);

        if (t.includes("codigo")) {
            columnas.codigo = indice;
        }

        if (t.includes("descripcion")) {
            columnas.descripcion = indice;
        }

        if (t.includes("pedido")) {
            columnas.pedido = indice;
        }

        if (
            t.includes("existencia")
        ) {
            columnas.existencia = indice;
        }

        if (t.includes("area")) {
            columnas.area = indice;
        }

    });

    return columnas;
}

document
.getElementById("archivoExcel")
.addEventListener("change", leerExcel);

document
.getElementById("archivoExcel")
.addEventListener("change", function(){

    const archivo =
        this.files[0];

    document
        .getElementById("nombreArchivo")
        .textContent =
            archivo
            ? archivo.name
            : "Ningún archivo seleccionado";

});

function leerExcel(e) {

    document.getElementById("estado").textContent =
        "Leyendo archivo...";

    const archivo = e.target.files[0];

    if (!archivo) return;

    const lector = new FileReader();

    lector.onload = function(evt) {

        try {

            document.getElementById("estado").textContent =
                "Procesando Excel...";

            const data = evt.target.result;

            const workbook =
                XLSX.read(data, { type: "array" });

            const hoja = workbook.Sheets["pedido"];

            if (!hoja) {
                alert("No se encontró la hoja pedido");
                return;
            }

                console.log(hoja["!rows"]);

                const filasOcultas =
                    hoja["!rows"] || [];

                console.log("Filas ocultas:", filasOcultas);

            const filas =
                XLSX.utils.sheet_to_json(
                    hoja,
                    { header: 1 }
                );

            for(let i=0;i<10;i++){
                console.log(
                    "Fila",
                    i,
                    filas[i]
                );
            }

            procesarFilas(filas, hoja);

            localStorage.setItem("surtidor_nombreExcel", archivo.name);

            localStorage.setItem(
                "surtidor_totalProductos",
                productos.length
            );

        } catch(error) {

            console.error(error);

            document.getElementById("estado").textContent =
                "Error: " + error.message;
        }

    };

    lector.readAsArrayBuffer(archivo);
}

function procesarFilas(filas, hoja) {

    const encabezados = filas[0];

    const columnas =
        obtenerColumnas(encabezados);

        console.log("Encabezados:", encabezados);
console.log("Columnas encontradas:", columnas);

document.getElementById("estado").textContent =
    "Columnas detectadas";

    productos = [];

for (let i = 1; i < filas.length; i++) {

    // Ignorar filas ocultas
    if (
        hoja["!rows"] &&
        hoja["!rows"][i]?.hidden
    ) {
        continue;
    }

    const fila = filas[i];

    if (!fila || fila.length === 0) {
        continue;
    }

    const codigo = fila[columnas.codigo];

    if (!codigo || String(codigo).trim() === "") {
        continue;
    }

    // Obtener área
    const area = columnas.area !== undefined
        ? normalizarTexto(fila[columnas.area])
        : "s/i";

    // Filtrar únicamente si conocemos el área
    if (area !== "s/i" && !area.includes("almacen")) {
        continue;
    }

    // Obtener existencia
    const existencia = columnas.existencia !== undefined
        ? (fila[columnas.existencia] ?? "S/I")
        : "S/I";

    productos.push({

        codigo: codigo,

        descripcion:
            fila[columnas.descripcion] ?? "",

        pedido:
            fila[columnas.pedido] ?? 0,

        existencia: existencia,

        area: area === "s/i" ? "S/I" : area,

        surtido: "",

        estado: ""

    });

}

    console.log(
    "Productos encontrados:",
    productos.length
);

document.getElementById("estado").textContent =
    `${productos.length} productos encontrados`;

    renderLista();
    guardarDatos();
}

function renderLista() {

    productos.sort((a, b) => {

    const aBKX = String(a.codigo).toUpperCase().startsWith("BKX");
    const bBKX = String(b.codigo).toUpperCase().startsWith("BKX");

    if (aBKX && !bBKX) return 1;
    if (!aBKX && bBKX) return -1;

    return 0;

    });

    const lista =
        document.getElementById(
            "listaProductos"
        );

    lista.innerHTML = "";

    productos.forEach((p, index) => {

        lista.innerHTML += `

        <div
            class="filaProducto ${obtenerClaseEstado(p)}"
            onclick="mostrarDetalle(${index})"
        >



            <div class="codigo">
                ${p.codigo}
            </div>

            <div class="descripcion">
                ${p.descripcion}
            </div>

            <div class="badges">

                <span class="badge pedido">
                    Ped: ${p.pedido}
                </span>

                <span class="badge existencia">
                    Ex: ${p.existencia}
                </span>

                ${p.surtido !== undefined && p.surtido !== ""
                    ? `
                    <span class="badge surtido">
                        Sur: ${p.surtido}
                    </span>
                    `
                    : ""
                }

                <span class="badge estado">
                    ${p.estado || "PENDIENTE"}
                </span>

            </div>

        </div>

        `;

    });

}
document
.getElementById("listaProductos")
.addEventListener(
    "change",
    mostrarDetalle
);

function mostrarDetalle(indice) {

    indiceActual = indice;

    console.log("Indice:", indice);

    const p = productos[indice];

    console.log("Producto:", p);

    if (!p) return;

    document
        .getElementById("modalSurtido")
        .classList.remove("oculto");

    document
        .getElementById("contenidoModal")
        .innerHTML = `

        <h2>${p.codigo}</h2>

        <p>${p.descripcion}</p>

        <p><b>Pedido:</b> ${p.pedido}</p>

        <p><b>Existencia:</b> ${p.existencia}</p>

        <label>
            Cantidad surtida
        </label>

        <input
            type="number"
            id="txtSurtido"
            value="${p.surtido || 0}"
            min="0"
        >

        <br><br>

        <button onclick="guardarSurtido(${indice})">
            Guardar
        </button>

        <button onclick="sinExistencia(${indice})">
            Sin existencia
        </button>

        <button onclick="yaColocado(${indice})">
            Ya colocado
        </button>

    `;
}


document.getElementById("btnLimpiar")
.addEventListener("click", () => {

    const confirmar = confirm(
        "¿Seguro que deseas borrar la lista y todos sus avances?"
    );

    if (!confirmar) return;

    // Vaciar productos
    productos = [];

    // Eliminar los datos guardados
    localStorage.removeItem("surtidor_productos");
    localStorage.removeItem("surtidor_indice");
    localStorage.removeItem("surtidor_nombreExcel");
    localStorage.removeItem("surtidor_totalProductos");

    // Reiniciar producto seleccionado
    indiceActual = -1;

    // Limpiar pantalla
    renderLista();

    // Cerrar modal si está abierto
    cerrarModal();

    // Limpiar selector de Excel
    document.getElementById("archivoExcel").value = "";

    // Limpiar nombre del archivo
    const nombreArchivo =
        document.getElementById("nombreArchivo");

    if (nombreArchivo) {
        nombreArchivo.textContent =
            "Ningún archivo seleccionado";
    }

    // Actualizar mensaje
    const estado = document.getElementById("estado");

    if (estado) {
        estado.textContent = "Lista eliminada";
    }

});

document
.getElementById("btnExportar")
.addEventListener(
    "click",
    exportarExcel
);

async function exportarExcel() {

    if (productos.length === 0) {
        alert("No hay productos para exportar.");
        return;
    }

    // Pedir nombre del archivo
    let nombre = prompt(
        "¿Con qué nombre deseas guardar el Excel?",
        "Surtido_Almacen"
    );

    if (nombre === null) return;

    nombre = nombre.trim();

    if (nombre === "") {
        alert("Debes escribir un nombre.");
        return;
    }

    // Quitar caracteres no permitidos
    nombre = nombre.replace(/[\\/:*?"<>|]/g, "_");

    // Evitar duplicar la extensión
    nombre = nombre.replace(/\.xlsx$/i, "");

    const workbook = new ExcelJS.Workbook();

    const hoja = workbook.addWorksheet("Surtido");

    // Columnas del Excel
    hoja.columns = [

        {
            header: "Código",
            key: "codigo",
            width: 22
        },

        {
            header: "Descripción",
            key: "descripcion",
            width: 50
        },

        {
            header: "Pedido",
            key: "pedido",
            width: 15
        },

        {
            header: "Existencia Alm",
            key: "existencia",
            width: 20
        },

        {
            header: "Surtido",
            key: "surtido",
            width: 15
        },

        {
            header: "Estado",
            key: "estado",
            width: 22
        }

    ];

    // Agregar productos
    productos.forEach((p) => {

        hoja.addRow({

            codigo: p.codigo,

            descripcion: p.descripcion,

            pedido: p.pedido,

            existencia: p.existencia,

            surtido:
                p.surtido === "" ||
                p.surtido === undefined
                    ? ""
                    : Number(p.surtido),

            estado: p.estado || "SIN CAPTURAR"

        });

    });

    // Diseño de encabezados
    const encabezado = hoja.getRow(1);

    encabezado.font = {
        bold: true,
        color: { argb: "FFFFFFFF" }
    };

    encabezado.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF334155" }
    };

    encabezado.alignment = {
        vertical: "middle",
        horizontal: "center"
    };

    encabezado.height = 28;

    // Colorear estados
    hoja.eachRow((fila, numero) => {

        if (numero === 1) return;

        const estado = fila.getCell(6).value;

        let color = "FFFFFFFF";

        if (
            estado === "COMPLETO" ||
            estado === "COLOCADO"
        ) {
            color = "FFDCFCE7";
        }

        if (estado === "PARCIAL") {
            color = "FFFEF3C7";
        }

        if (estado === "SIN EXISTENCIA") {
            color = "FFFEE2E2";
        }

        fila.getCell(6).fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: color }
        };

    });

    // Activar filtros
    hoja.autoFilter = {
        from: "A1",
        to: "F1"
    };

    // Congelar encabezados
    hoja.views = [
        {
            state: "frozen",
            ySplit: 1
        }
    ];

    // Generar archivo
    const buffer = await workbook.xlsx.writeBuffer();

    const blob = new Blob(
        [buffer],
        {
            type:
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        }
    );

    const url = URL.createObjectURL(blob);

    const link = document.createElement("a");

    link.href = url;
    link.download = `${nombre}.xlsx`;

    document.body.appendChild(link);

    link.click();

    link.remove();

    setTimeout(() => {
        URL.revokeObjectURL(url);
    }, 1000);

}




function guardarSurtido(indice){

    const cantidad =
        Number(
            document.getElementById("txtSurtido").value
        );

    const producto =
        productos[indice];

    const pedido =
        Number(producto.pedido);

    if(cantidad > pedido){

        alert(
            "No puedes surtir más de lo pedido"
        );

        return;
    }

    producto.surtido = cantidad;

    if(cantidad === pedido){

        producto.estado = "COMPLETO";

    }else if(cantidad > 0){

        producto.estado = "PARCIAL";

    }else{

        producto.estado = "REVISAR";

    }

    guardarDatos();

renderLista();

if(indice < productos.length - 1){

    mostrarDetalle(indice + 1);

}else{

    cerrarModal();

    alert(
        "Todos los productos fueron recorridos"
    );
}

}

function sinExistencia(indice){

    productos[indice].surtido = 0;

    productos[indice].estado =
        "SIN EXISTENCIA";

    guardarDatos();

renderLista();

if(indice < productos.length - 1){

    mostrarDetalle(indice + 1);

}else{

    cerrarModal();

}

}

function obtenerClaseEstado(p){

    if(["COMPLETO", "COLOCADO"].includes(p.estado)){
        return "completo";
    }

    if(p.estado === "PARCIAL"){
        return "parcial";
    }

    if(p.estado === "SIN EXISTENCIA"){
        return "sinexistencia";
    }

    return "";
}

function cerrarModal(){

    document
        .getElementById("modalSurtido")
        .classList.add("oculto");

}

function limpiarLista(){

    productos = [];

    localStorage.removeItem(
        "surtidor_productos"
    );

    renderLista();

}

function yaColocado(indice){

    const producto =
        productos[indice];

    producto.surtido =
        producto.pedido;

    producto.estado =
        "COLOCADO";

    guardarDatos();

    renderLista();

    if(indice < productos.length - 1){

        mostrarDetalle(indice + 1);

    }else{

        cerrarModal();

    }

}




window.addEventListener("DOMContentLoaded", () => {

    const guardados =
        localStorage.getItem(
            "surtidor_productos"
        );

    if (guardados) {

        productos =
            JSON.parse(guardados);

        renderLista();

    const nombreExcel =
        localStorage.getItem("surtidor_nombreExcel");

    const totalProductos =
        localStorage.getItem("surtidor_totalProductos");

    const nombreArchivo =
        document.getElementById("nombreArchivo");

    const estado =
        document.getElementById("estado");

    if (nombreArchivo && nombreExcel) {

        nombreArchivo.textContent = nombreExcel;

    }

    if (estado && totalProductos !== null) {

        estado.textContent =
            `${totalProductos} productos encontrados`;} 

    }

});