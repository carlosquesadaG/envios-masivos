const express = require("express");
const bodyParser = require("body-parser");
const { BigQuery } = require("@google-cloud/bigquery");
const nodemailer = require("nodemailer");
const Holidays = require("date-holidays");
const cron = require('node-cron');
const axios = require('axios');
const imaps = require("imap-simple");
const { simpleParser } = require("mailparser");

const app = express();
app.use(bodyParser.json());
const bigquery = new BigQuery({
    keyFilename: "key.json",
});

// === Función utilitaria para días hábiles ===
const hd = new Holidays("CO");

function siguienteHabil(fecha) {
    let dia = new Date(fecha);
    while (dia.getDay() === 0 || hd.isHoliday(dia)) {
        dia.setDate(dia.getDate() + 1);
    }
    return dia;
}

function hoyEsFechaObjetivo(fechaObjetivo) {
    const hoy = new Date();
    const fechaHabil = siguienteHabil(new Date(fechaObjetivo));
    return hoy.toDateString() === fechaHabil.toDateString();
}

function sleep(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
}

// === Configuración correo ===
const transporter = nodemailer.createTransport({
    host: "smtp.office365.com",
    port: 587,
    secure: false,
    auth: {
        user: "cmic@mintic.gov.co",
        pass: "dnlbqmwtytctgdqf",
    },
});

//funcion que verifica rebotes 
async function verificarRebotes() {
    const config = {
        imap: {
            user: "cmic@mintic.gov.co",
            password: "dnlbqmwtytctgdqf",
            host: "outlook.office365.com",
            port: 993,
            tls: true,
            authTimeout: 10000,
        },
    };

    try {
        console.log("🔍 Conectando a IMAP para verificar rebotes...");
        const connection = await imaps.connect(config);
        await connection.openBox("INBOX");

        const searchCriteria = ["UNSEEN", ["SUBJECT", "Undeliverable"]];
        const fetchOptions = { bodies: ["HEADER", "TEXT"], markSeen: true };

        const messages = await connection.search(searchCriteria, fetchOptions);
        console.log(`Se encontraron ${messages.length} posibles rebotes.`);

        for (const message of messages) {
            const all = message.parts.find(p => p.which === "TEXT");
            const parsed = await simpleParser(all.body);

            const texto = parsed.text || "";
            const asunto = parsed.subject || "";
            let correoRebotado = null;

            const match = texto.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/);
            if (match) correoRebotado = match[0];

            if (correoRebotado) {
                console.log(`Rebote detectado para: ${correoRebotado}`);

                let tipoRebote = "REBOTE_SOFT";
                if (
                    texto.includes("user unknown") ||
                    texto.includes("recipient not found") ||
                    texto.includes("550 5.1.1")
                ) {
                    tipoRebote = "REBOTE_HARD";
                }

                const query = `
          UPDATE \`contraprestaciones_pro.correos_pendientes\`
          SET estado = @estado, fecha_envio = CURRENT_TIMESTAMP()
          WHERE LOWER(correo) = LOWER(@correo)
        `;
                await bigquery.query({ query, params: { estado: tipoRebote, correo: correoRebotado } });

                console.log(`Estado actualizado a ${tipoRebote} para ${correoRebotado}`);
            }
        }

        await connection.end();
        console.log("Verificación de rebotes completada.");
    } catch (error) {
        console.error("Error al verificar rebotes:", error);
    }
}

async function enviarCorreo(to, subject, html, attachments = []) {
    const mailOptions = {
        from: "cmic@mintic.gov.co",
        to,
        subject,
        html,
        attachments,
    };

    try {
        const info = await transporter.sendMail(mailOptions);
        console.log("Correo enviado:", info.messageId);
        return info;
    } catch (err) {
        console.error("Error enviando correo:", err);
        throw err;
    }
}

// === Utilidades de plantilla y fechas ===
function obtenerTrimestreActualYAnio() {
    const hoy = new Date();
    const año = hoy.getFullYear();
    const mes = hoy.getMonth() + 1;
    let trimestre = 1;
    if (mes >= 1 && mes <= 3) trimestre = 1;
    else if (mes >= 4 && mes <= 6) trimestre = 2;
    else if (mes >= 7 && mes <= 9) trimestre = 3;
    else if (mes >= 10 && mes <= 12) trimestre = 4;
    return { trimestre, año };
}

function obtenerRangoTrimestre(anno) {
    return { inicio: `${anno}-01-01`, fin: `${anno}-03-31` }
}

function obtenerValorTrimestre(trimestre) {
    switch (parseInt(trimestre)) {
        case 1: return "1er";
        case 2: return "2do";
        case 3: return "3er";
        case 4: return "4to";
        default: return "";
    }
}

function obtenerDiaSemana(fecha) {
    const opciones = { weekday: 'long' };
    return fecha.toLocaleDateString('es-LA', opciones);
}

function formatearFecha(fecha) {
    const opciones = {
        day: 'numeric',
        month: 'long',
        year: 'numeric'
    };
    return fecha.toLocaleDateString('es-ES', opciones);
}

function obtenerFechaPagoSiguiente() {
    const hoy = new Date();
    const año = hoy.getFullYear();
    const mes = hoy.getMonth();
    const mesSiguiente = mes + 1;
    const fecha = new Date(año, mesSiguiente + 1, 0);
    return siguienteHabil(fecha);
}

function agregarPixelTracking(html, idEnvio) {
    const pixelUrl = `https://us-central1-mintic-models-dev.cloudfunctions.net/trackPixel?idEnvio=${idEnvio}`;
    const pixelImg = `<img src="${pixelUrl}" width="1" height="1" style="display:none;" alt="" />`;
    return html + pixelImg;
}


function generarIdEvento() {
    return "evt_" + Math.random().toString(36).substr(2, 9) + "_" + Date.now();
}

function generarIdEnvio(id_evento, correo) {
    // Crea un identificador único usando id_evento + correo + timestamp
    return `${id_evento}_${Buffer.from(correo).toString("base64").replace(/=/g, "")}_${Date.now()}`;
}

// === BigQuery funciones ===
async function guardarCorreoPendiente({
    id, tipo, expediente, correo, asunto, html, id_campania, id_evento
}) {
    const datasetId = "contraprestaciones_pro";
    const tableId = "correos_pendientes";

    const rows = [{
        id,
        tipo,
        expediente,
        correo,
        asunto,
        html,
        estado: "PENDIENTE",
        fecha_creacion: new Date().toISOString(),
        fecha_envio: null,
        id_campania: id_campania || null,
        id_evento: id_evento || null
    }];

    try {
        await bigquery.dataset(datasetId).table(tableId).insert(rows);
        console.log("Fila insertada:", rows[0].id);
    } catch (err) {
        console.error("Error al insertar en BigQuery:");
        if (err.name === "PartialFailureError") {
            err.errors.forEach((e, i) => {
                console.error(`Error en fila [${i}]:`, JSON.stringify(e, null, 2));
            });
        }
        throw err;
    }
}


async function obtenerCorreosPendientes(limit = 2000) {
    const query = `
        SELECT *
        FROM \`contraprestaciones_pro.correos_pendientes\`
        WHERE estado = 'PENDIENTE'
        ORDER BY fecha_creacion ASC
        LIMIT @limit
    `;
    const options = { query, params: { limit } };
    const [rows] = await bigquery.query(options);
    return rows;
}


// Insertar un nuevo registro con estado ENVIADO
async function marcarCorreoEnviado(correo) {
    const query = `
        UPDATE \`contraprestaciones_pro.correos_pendientes\`
        SET estado = 'ENVIADO', fecha_envio = CURRENT_TIMESTAMP()
        WHERE id = @id
    `;
    await bigquery.query({ query, params: { id: correo.id } });
}

// Insertar un nuevo registro con estado ERROR
async function marcarCorreoError(correo, errMsg) {
    const query = `
        UPDATE \`contraprestaciones_pro.correos_pendientes\`
        SET estado = 'ERROR', fecha_envio = CURRENT_TIMESTAMP()
        WHERE id = @id
    `;
    await bigquery.query({ query, params: { id: correo.id } });
}


// === Campañas y plantillas ===
async function obtenerCampaniaPorId(id_campania) {
    const query = `
        SELECT *
        FROM \`mintic-models-dev.contraprestaciones_pro.campanias\`
        WHERE id_campania = @id_campania
        LIMIT 1
    `;
    const options = {
        query,
        params: { id_campania }
    };
    const [rows] = await bigquery.query(options);
    return rows[0];
}

function renderizarHtmlTemplate(html, variables, expediente) {
    if (!html) return "";

    // Normalizar claves del expediente para búsquedas más flexibles
    const normalized = {};
    if (expediente && typeof expediente === 'object') {
        for (const k of Object.keys(expediente)) {
            const norm = k.toString().trim().toUpperCase();
            normalized[norm] = expediente[k];
            normalized[norm.replace(/\s+/g, '_')] = expediente[k];
        }
    }

    // Reemplaza cualquier {{ ... }} en el HTML tratando varias variantes de clave
    const resultado = html.replace(/{{\s*([^}]+?)\s*}}/g, (match, token) => {
        const key = token.trim();

        // intentos directos sobre el objeto expediente
        const attempts = [
            key,
            key.toUpperCase(),
            key.toLowerCase(),
            key.replace(/\s+/g, '_'),
            key.replace(/\s+/g, '_').toUpperCase()
        ];

        for (const a of attempts) {
            if (expediente && Object.prototype.hasOwnProperty.call(expediente, a)) {
                return expediente[a] || "";
            }
        }

        // buscar en mapa normalizado
        const normKey = key.toUpperCase();
        if (Object.prototype.hasOwnProperty.call(normalized, normKey)) return normalized[normKey] || "";
        const normUnder = normKey.replace(/\s+/g, '_');
        if (Object.prototype.hasOwnProperty.call(normalized, normUnder)) return normalized[normUnder] || "";

        // fallback: buscar en la lista de variables por coincidencia insensible
        if (Array.isArray(variables)) {
            for (const variable of variables) {
                if (variable.toString().trim().toUpperCase() === key.toUpperCase()) {
                    return expediente[variable] || "";
                }
            }
        }

        return "";
    });

    return resultado;
}

async function getExpedientes(tipoPrueba, trimestre, año) {
    const limit = tipoPrueba ? 1500 : 1000000;
    let query = "";

    if (!trimestre || !año) {
        const actual = obtenerTrimestreActualYAnio();
        trimestre = actual.trimestre;
        año = actual.año;
    }

    if (tipoPrueba === 'PERIODICA') {
        query = `
        SELECT A.*
        FROM mintic-models-dev.contraprestaciones_pro.SER_BDU_PERIODICA A
        WHERE A.ANNO = '${año}' AND A.TRIMESTRE = '${trimestre}'
        LIMIT ${limit}
    `;
    } else if (tipoPrueba === 'ECONOMICA') {
        query = `
        SELECT A.*
        FROM mintic-models-dev.contraprestaciones_pro.SER_BDU_ECONOMICA A
        WHERE A.ANNO = '${año}'
        LIMIT ${limit}
    `;
    }

    const [rows] = await bigquery.query({ query });
    return rows;
}

// Consulta alternativa temporal para la tabla envios_bdme
async function getExpedientesBDME(limit = 1500) {
    const query = `
        SELECT *
        FROM ` + "`mintic-models-dev.contraprestaciones_pro.envios_bdme`" + `
        LIMIT @limit
    `;
    const [rows] = await bigquery.query({ query, params: { limit } });
    return rows;
}

function mapEnvioBDMEToExpediente(row) {
    // Normaliza campos de la fuente `envios_bdme` a las claves esperadas por las plantillas
    const expediente = {};
    expediente.Expediente = row.NUMERO || row.NIT || "";
    expediente.NIT = row.NIT || "";
    expediente.NUMERO = row.NUMERO || "";
    // Mantener ambas convenciones: la antigua (Razon_Social) y la nueva en mayúsculas (RAZON_SOCIAL)
    expediente.Razon_Social = row.RAZONSOCIAL || row.RAZON_SOCIAL || "";
    expediente.RAZON_SOCIAL = expediente.Razon_Social;
    expediente.REPRESENTANTE_LEGAL = row.REPRESENTANTE_LEGAL || row.REPRESENTANTE || "";
    // Email: mantener campo `Correo_Empresa` y añadir `EMAIL` (plantilla nueva)
    expediente.Correo_Empresa = row.CORREO || row.CORREO_ELECTRONICO || row.EMAIL || "";
    expediente.EMAIL = expediente.Correo_Empresa;
    expediente.DIRECCION = row.DIRECCION || "";
    // Municipio / ciudad
    expediente.CIUDAD = row.CIUDAD || row.MUNICIPIO || "";
    expediente.MUNICIPIO_EMPRESA = expediente.CIUDAD;
    expediente.DEPARTAMENTO = row.DEPARTAMENTO || "";
    // Campos auxiliares usados por el flujo principal
    expediente.ANNO = new Date().getFullYear().toString();
    expediente.VALOR_TRI = "";
    expediente.DIA_VENC = "";
    expediente.FECHA_PAGO = "";
    return expediente;
}

// === Endpoint para cargar correos pendientes ===
app.post("/cargar-pendientes", async (req, res) => {
    try {
        const { tipoPrueba, trimestre, año } = req.body;
        let expedientes = [];
        if (tipoPrueba === 'BDME') {
            // Fuente temporal: envios_bdme
            expedientes = await getExpedientesBDME(1500);
        } else {
            expedientes = await getExpedientes(tipoPrueba, trimestre, año);
        }

        // Filtra solo los activos. Para BDME no aplicamos el filtro porque la tabla puede no tener columna `estado`.
        if (tipoPrueba === 'BDME') {
            console.log(`BDME: registros consultados = ${expedientes.length}`);
            // Muestra los primeros registros para depuración (si existen)
            if (expedientes.length > 0) {
                console.log('BDME - primer registro:', JSON.stringify(expedientes[0]));
            }
        } else {
            expedientes = expedientes.filter(exp => exp.estado === true || exp.estado === "true");
            console.log(expedientes.length)
        }
        const campanias_periodicas = [
            "55e66806-25b2-463e-bb32-9bb7c79adb39"
        ];
        const campanias_economica = [
            "02188672-5bc9-42f3-913b-57355f8541e7"
        ];
        // Variables por defecto para plantillas clásicas
        const variablesTemplate = ["ANNO", "Razon_Social", "Identificacion", "Correo_Empresa", "FECHA_PAGO", "DIA_VENC"];
        // Campaña temporal para envios_bdme
        const campañaBDME = "eca97223-521a-4a85-9009-bd46edac8651";
        const variablesTemplateBDME = [
            "ANNO",
            "NUMERO",
            "Representante_Legal",
            "RAZON_SOCIAL",
            "Identificacion",
            "EMAIL",
            "MUNICIPIO_EMPRESA",
            "DIRECCION",
            "DEPARTAMENTO"
        ];

        let resultados = [];

        for (const rawExpediente of expedientes) {
            let expediente = rawExpediente;

            if (tipoPrueba === 'BDME') {
                // Mapear campos de la tabla envios_bdme a la estructura usada por las plantillas
                expediente = mapEnvioBDMEToExpediente(rawExpediente);
                // Loguear los campos mapeados para depuración
                console.log(`BDME MAPPED: Expediente=${expediente.Expediente} RAZON_SOCIAL=${expediente.RAZON_SOCIAL} EMAIL=${expediente.EMAIL} MUNICIPIO_EMPRESA=${expediente.MUNICIPIO_EMPRESA}`);
            }

            const rango = obtenerRangoTrimestre(expediente.ANNO);
            const trimestreActual = obtenerTrimestreActualYAnio();
            expediente.VALOR_TRI = obtenerValorTrimestre(trimestreActual.trimestre);
            const fechaPago = obtenerFechaPagoSiguiente();
            expediente.DIA_VENC = obtenerDiaSemana(fechaPago);
            expediente.FECHA_PAGO = formatearFecha(fechaPago);

            if (tipoPrueba === "PERIODICA") {
                for (const id_campania of campanias_periodicas) {
                    const campania = await obtenerCampaniaPorId(id_campania);
                    if (!campania) {
                        resultados.push({ id_campania, guardado: false, error: "Campaña no encontrada" });
                        continue;
                    }
                    const id_evento = generarIdEvento();
                    let html = renderizarHtmlTemplate(campania.html_template, variablesTemplate.concat("VALOR_TRI"), expediente);
                    const id_envio = generarIdEnvio(id_evento, expediente.Correo_Empresa || "");
                    html = agregarPixelTracking(html, id_envio);
                    let asunto = renderizarHtmlTemplate(campania.asunto, variablesTemplate.concat("VALOR_TRI"), expediente);

                    await guardarCorreoPendiente({
                        id: id_envio,
                        tipo: tipoPrueba,
                        expediente: expediente.Expediente,
                        correo: expediente.Correo_Empresa,
                        asunto,
                        html,
                        id_campania,
                        id_evento
                    });
                    resultados.push({ expediente: expediente.Expediente, id_campania, guardado: true });
                }
            } else if (tipoPrueba === "ECONOMICA") {
                for (const id_campania of campanias_economica) {
                    const campania = await obtenerCampaniaPorId(id_campania);
                    if (!campania) {
                        resultados.push({ id_campania, guardado: false, error: "Campaña no encontrada" });
                        continue;
                    }
                    const id_evento = generarIdEvento();
                    let html = renderizarHtmlTemplate(campania.html_template, variablesTemplate, expediente);
                    const id_envio = generarIdEnvio(id_evento, expediente.Correo_Empresa || "");
                    html = agregarPixelTracking(html, id_envio);
                    let asunto = renderizarHtmlTemplate(campania.asunto, variablesTemplate.concat("VALOR_TRI"), expediente);

                    await guardarCorreoPendiente({
                        id: id_envio,
                        tipo: tipoPrueba,
                        expediente: expediente.Expediente,
                        correo: expediente.Correo_Empresa,
                        asunto,
                        html,
                        id_campania,
                        id_evento
                    });
                    resultados.push({ expediente: expediente.Expediente, id_campania, guardado: true });
                }
            } else if (tipoPrueba === 'BDME') {
                // Uso de campaña temporal específica para envios_bdme
                const id_campania = campañaBDME;
                const campania = await obtenerCampaniaPorId(id_campania);
                if (!campania) {
                    resultados.push({ id_campania, guardado: false, error: "Campaña BDME no encontrada" });
                    continue;
                }
                const id_evento = generarIdEvento();
                let html = renderizarHtmlTemplate(campania.html_template, variablesTemplateBDME, expediente);
                let asunto = renderizarHtmlTemplate(campania.asunto, variablesTemplateBDME, expediente);
                
                // Log: verificar qué variables tiene la campaña vs qué se envía
                console.log('BDME DEBUG - variables que se envían al render:', variablesTemplateBDME);
                console.log('BDME DEBUG - primeros 300 chars de campania.html_template:', campania.html_template ? campania.html_template.substr(0, 300) : 'null');
                
                const id_envio = generarIdEnvio(id_evento, expediente.Correo_Empresa || "");
                html = agregarPixelTracking(html, id_envio);

                // Logs de depuración: mostrar expediente y el resultado del render
                console.log('BDME DEBUG - expediente keys:', Object.keys(expediente));
                console.log('BDME DEBUG - asunto renderizado:', asunto);
                // Mostrar HTML sin comprimir espacios para ver estructura real
                const htmlSnippet = html ? html.toString().substr(0, 1500) : '';
                console.log('BDME DEBUG - html renderizado (snippet 1500):', htmlSnippet);
                // Buscar placeholders no reemplazados
                const unreplacedPlaceholders = (html || '').match(/{{\s*[^}]+?\s*}}/g) || [];
                if (unreplacedPlaceholders.length > 0) {
                    console.log('BDME DEBUG - PLACEHOLDERS NO REEMPLAZADOS EN RENDERIZADO:', unreplacedPlaceholders);
                } else {
                    console.log('BDME DEBUG - Todos los placeholders fueron reemplazados ✓');
                }

                // IMPORTANTE: Log justo ANTES de guardar
                console.log('BDME DEBUG - GUARDANDO EN BD: HTML length=' + (html ? html.length : 0) + ', html primeros 500 chars:', html ? html.substr(0, 500) : '');

                await guardarCorreoPendiente({
                    id: id_envio,
                    tipo: tipoPrueba,
                    expediente: expediente.Expediente,
                    correo: expediente.Correo_Empresa,
                    asunto,
                    html,
                    id_campania,
                    id_evento
                });
                resultados.push({ expediente: expediente.Expediente, id_campania, guardado: true });
            }
        }

        return res.status(200).json({ message: "Correos pendientes guardados", resultados });
    } catch (error) {
        console.error("Error guardando pendientes:", error);
        return res.status(500).json({ message: "Error interno", error: error.message });
    }
});

async function procesarLoteCorreos(correos, delay = 20000) {//antes estaba en 43000
    let enviados = 0;
    let errores = [];

    for (const correo of correos) {
        try {
            //wespitiam@gmail.com mtrujillo@mintic.gov.co
            const destino = correo.correo; //correo.correo;
            const asuntoLog = correo.asunto || "(sin asunto)";
            const snippet = correo.html ? correo.html.toString().replace(/\s+/g, ' ').substr(0, 300) : "";
            console.log(`\n📧 Enviando correo id=${(correo.id || '').substring(0, 30)}...`);
            console.log(`   Destinatario: ${destino}`);
            console.log(`   Asunto: ${asuntoLog}`);
            console.log(`   HTML snippet: ${snippet}`);
            
            // Búsqueda de placeholders sin reemplazar en el HTML a enviar
            const unreplacedInEmail = (correo.html || '').match(/{{\s*[^}]+?\s*}}/g) || [];
            if (unreplacedInEmail.length > 0) {
                console.log(`   ⚠️  PLACEHOLDERS SIN REEMPLAZAR: ${unreplacedInEmail.join(', ')}`);
            }

            await enviarCorreo([destino], correo.asunto, correo.html);
            await marcarCorreoEnviado(correo);
            enviados++;
            console.log(`   ✓ Correo enviado exitosamente`);
        } catch (err) {
            console.log(`   ✗ Error al enviar: ${err.message}`);
            await marcarCorreoError(correo, err.message);
            errores.push({ id: correo.id, error: err.message });
        }
        // Espera 43 segundos entre cada correo
        await sleep(delay);
    }

    return { enviados, errores };
}


// === Endpoint para procesar y enviar los pendientes ===
app.post("/procesar-pendientes", async (req, res) => {
    try {
        console.log(`iniciando proceso`)
        const pendientes = await obtenerCorreosPendientes(2000);
        console.log(`📊 Total de correos pendientes recuperados: ${pendientes.length}`);
        
        // Log de depuración: mostrar IDs y campañas
        pendientes.forEach((c, idx) => {
            if (idx < 3) { // Mostrar los primeros 3
                console.log(`  [${idx + 1}] id_campania=${c.id_campania}, tipo=${c.tipo}, fecha_creacion=${c.fecha_creacion}`);
            }
        });

        const { enviados, errores } = await procesarLoteCorreos(pendientes);

        return res.status(200).json({ enviados, errores });
    } catch (error) {
        console.error("Error en insert:");
        if (error.name === "PartialFailureError") {
            error.errors.forEach((e, i) => {
                console.error(`Fila con error [${i}]:`, JSON.stringify(e, null, 2));
            });
        } else {
            console.error(error);
        }
        throw error;
    }
});

// === Endpoint para limpiar/resetear registros BDME (TEMPORAL) ===
app.delete("/limpiar-bdme-pendientes", async (req, res) => {
    try {
        const query = `
            DELETE FROM \`contraprestaciones_pro.correos_pendientes\`
            WHERE id_campania = 'eca97223-521a-4a85-9009-bd46edac8651'
            AND estado = 'PENDIENTE'
        `;
        await bigquery.query({ query });
        console.log("✓ Registros BDME pendientes eliminados");
        return res.status(200).json({ message: "Registros BDME pendientes eliminados" });
    } catch (error) {
        console.error("Error al limpiar BDME:", error);
        return res.status(500).json({ message: "Error al limpiar", error: error.message });
    }
});


// ECONÓMICAS 
cron.schedule('40 06 1 10 *', async () => {
    await axios.post('http://localhost:3000/procesar-pendientes');
    console.log("Tarea ejecutada el 30 de septiembre a las 7:30 PM");
    //se ejecuta la verificación de rebotes`
    //await verificarRebotes();
});

// PERIÓDICAS 
// cron.schedule('30 7 2 10 *', async () => {
//     await axios.post('http://localhost:3000/procesar-pendientes');
// });

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
    console.log(`Servidor escuchando en http://localhost:${PORT}`);
});

