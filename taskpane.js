Office.onReady(() => {
    document.getElementById("runButton").onclick = ejecutarOrganizacion;
    document.getElementById("previewButton").onclick = previsualizar;
});

async function ejecutarOrganizacion() {
    const criterio = document.getElementById("criterio").value;
    const fechaInicio = new Date(document.getElementById("fechaInicio").value);
    const fechaFin = new Date(document.getElementById("fechaFin").value);

    const token = await getGraphToken();
    const correos = await obtenerCorreos(token, fechaInicio, fechaFin);

    let resultado = "";
    for (let correo of correos) {
        let carpeta = determinarCarpeta(correo, criterio);
        await moverCorreo(token, correo.id, carpeta);
        resultado += `Movido: ${correo.subject} → ${carpeta}<br>`;
    }
    document.getElementById("resultado").innerHTML = resultado;
}

async function previsualizar() {
    const criterio = document.getElementById("criterio").value;
    const fechaInicio = new Date(document.getElementById("fechaInicio").value);
    const fechaFin = new Date(document.getElementById("fechaFin").value);

    const token = await getGraphToken();
    const correos = await obtenerCorreos(token, fechaInicio, fechaFin);

    let conteo = {};
    for (let correo of correos) {
        let carpeta = determinarCarpeta(correo, criterio);
        conteo[carpeta] = (conteo[carpeta] || 0) + 1;
    }

    let resumen = "<h3>Previsualización:</h3>";
    for (let carpeta in conteo) {
        resumen += `${carpeta}: ${conteo[carpeta]} correos<br>`;
    }
    document.getElementById("resultado").innerHTML = resumen;
}

function determinarCarpeta(correo, criterio) {
    if (criterio === "año") return new Date(correo.receivedDateTime).getFullYear().toString();
    if (criterio === "remitente") return correo.from.emailAddress.name;
    if (criterio === "proyecto") {
        const regex = /83PO\d+/i;
        if (regex.test(correo.subject)) return correo.subject.match(regex)[0];
        if (regex.test(correo.body.content)) return correo.body.content.match(regex)[0];
        return "Sin Proyecto";
    }
    if (criterio === "tecnica") return "Tecnica";
    return "Otros";
}

async function getGraphToken() {
    return Office.context.auth.getAccessToken({ allowSignInPrompt: true });
}

async function obtenerCorreos(token, fechaInicio, fechaFin) {
    const url = `https://graph.microsoft.com/v1.0/me/messages?$filter=receivedDateTime ge ${fechaInicio.toISOString()} and receivedDateTime le ${fechaFin.toISOString()}`;
    const resp = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
    const data = await resp.json();
    return data.value;
}

async function moverCorreo(token, messageId, carpeta) {
    // Crear carpeta si no existe y mover correo usando Graph API
    // Ejemplo:
    // 1. Buscar carpeta por nombre
    // 2. Si no existe, crearla: POST /me/mailFolders
    // 3. Mover correo: POST /me/messages/{id}/move con { "destinationId": folderId }
}
