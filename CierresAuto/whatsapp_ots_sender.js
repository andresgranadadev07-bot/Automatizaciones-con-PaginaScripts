/**
 * whatsapp_ots_sender.js
 * Lee el Excel de OTs y envía mensajes por WhatsApp.
 * Usa la sesión guardada en CierresAuto/sesion_whatsapp/
 * Uso: node whatsapp_ots_sender.js [--setup]
 *      node whatsapp_ots_sender.js
 */

const { Client, LocalAuth } = require("whatsapp-web.js");
const qrcode = require("qrcode-terminal");
const XLSX = require("xlsx");
const fs = require("fs");
const path = require("path");

// ─────────────────────────────────────────────
// CONFIGURACIÓN
// ─────────────────────────────────────────────
const CARPETA_SESION = "D:\\OneDrive - Comunicacion Celular S.A.- Comcel S.A\\Escritorio\\AutsAndres\\CierresAuto\\sesion_whatsapp";

const EXCEL_PATH = "D:\\OneDrive - Comunicacion Celular S.A.- Comcel S.A\\Escritorio\\AutsAndres\\OTsFinal\\ots\\TABLERO R3 REPORTES TECNICOS ALIADOS11PRUEBAS - nuevo pero copia.xlsx";

// ── Hoja CONECTAR ──
const DESTINO_CONECTAR = "573132469511@c.us";

// ── Hoja TABASCO ──
const GRUPOS_TABASCO = [
  {
    numero: "573112035323@c.us",
    ciudades: ["CALI", "JAMUNDI", "POPAYAN","PATIA", "MERCADERES", "SANTANDER DE QUILICHAO", "PUERTO TEJADA", "BALBOA"],
  },
  {
    numero: "573112042084@c.us",
    ciudades: ["ARBOLEDA", "IPIALES", "PASTO", "CONSACA", "SAN ANDRES DE TUMACO", "VALLE DEL GUAMUEZ"],
  },
  {
    numero: "573144899316@c.us",
    ciudades: ["NEIVA", "GARZON", "PALERMO", "PITALITO", "CAMPOALEGRE", "MOCOA", "ALTAMIRA", "RIVERA", "PUERTO ASIS"],
  },
];

const modoSetup = process.argv.includes("--setup");

// ─────────────────────────────────────────────
// CLIENTE
// ─────────────────────────────────────────────
const client = new Client({
  authStrategy: new LocalAuth({ dataPath: CARPETA_SESION }),
  puppeteer: {
    headless: false,
    args: [
      "--no-sandbox",
      "--disable-setuid-sandbox",
      "--disable-dev-shm-usage",
      "--disable-gpu",
      "--disable-extensions",
      "--no-first-run",
    ],
    timeout: 120000,
    protocolTimeout: 300000,
  },
});

// ─────────────────────────────────────────────
// EVENTOS
// ─────────────────────────────────────────────
client.on("qr", (qr) => {
  console.log("\n📱 Escaneá este QR:\n");
  qrcode.generate(qr, { small: true });
});

client.on("authenticated", () => {
  console.log("✅ Sesión autenticada.");
});

client.on("loading_screen", (percent, message) => {
  console.log(`⏳ Cargando WhatsApp Web: ${percent}% - ${message}`);
});

client.on("ready", async () => {
  console.log("✅ WhatsApp conectado!");

  await new Promise((r) => setTimeout(r, 2000));

  if (modoSetup) {
    console.log("✅ Setup completado. Sesión guardada.");
    await client.destroy();
    process.exit(0);
  }

  if (!fs.existsSync(EXCEL_PATH)) {
    console.error(`❌ No existe el Excel: ${EXCEL_PATH}`);
    await client.destroy();
    process.exit(1);
  }

  try {
    const workbook = XLSX.readFile(EXCEL_PATH);

    // ── 1. HOJA CONECTAR ──
    console.log("\n══════════════════════════════════════");
    console.log("  Procesando hoja: conectar");
    console.log("══════════════════════════════════════");

    const datosConectar = leerHoja(workbook, "conectar");
    if (datosConectar.length === 0) {
      console.warn("⚠️  La hoja conectar no tiene datos a partir de B2.");
    } else {
      console.log(`   ${datosConectar.length} filas encontradas.`);
      await enviarMensaje(client, DESTINO_CONECTAR, construirMensaje(datosConectar));
    }

    await new Promise((r) => setTimeout(r, 3000));

    // ── 2. HOJA TABASCO ──
    console.log("\n══════════════════════════════════════");
    console.log("  Procesando hoja: tabasco");
    console.log("══════════════════════════════════════");

    const datosTabasco = leerHoja(workbook, "tabasco");
    if (datosTabasco.length === 0) {
      console.warn("⚠️  La hoja tabasco no tiene datos a partir de B2.");
    } else {
      console.log(`   ${datosTabasco.length} filas totales encontradas.`);
      for (const grupo of GRUPOS_TABASCO) {
        const ciudadesSet = new Set(grupo.ciudades.map((c) => c.toUpperCase()));
        const filasFiltradas = datosTabasco.filter((f) => ciudadesSet.has(f.ciudad));
        if (filasFiltradas.length === 0) {
          console.warn(`⚠️  Sin datos para [${grupo.ciudades.join(", ")}]`);
          continue;
        }
        console.log(`\n   Grupo [${grupo.ciudades.join(", ")}]: ${filasFiltradas.length} fila(s)`);
        await enviarMensaje(client, grupo.numero, construirMensaje(filasFiltradas));
        await new Promise((r) => setTimeout(r, 3000));
      }
    }

    console.log("\n🎉 ¡Listo! Revisá tu WhatsApp.");
  } catch (err) {
    console.error("❌ Error:", err.message);
    console.error(err.stack);
  }

  await client.destroy();
  process.exit(0);
});

client.on("auth_failure", (msg) => {
  console.error("❌ Error de autenticación:", msg);
  console.error("   Borrá la carpeta 'sesion_whatsapp' y corré --setup de nuevo.");
  process.exit(1);
});

client.on("disconnected", (reason) => {
  console.warn("⚠️ Desconectado:", reason);
});

// ─────────────────────────────────────────────
// FUNCIONES AUXILIARES
// ─────────────────────────────────────────────
function leerHoja(workbook, nombreHoja) {
  const sheet = workbook.Sheets[nombreHoja];
  if (!sheet) {
    console.warn(`⚠️  No se encontró la hoja "${nombreHoja}".`);
    return [];
  }
  const datos = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
  return datos
    .slice(1)
    .map((fila) => ({
      ciudad: String(fila[1] || "").trim().toUpperCase(),
      ot:     String(fila[2] || "").trim(),
    }))
    .filter((f) => f.ciudad !== "" || f.ot !== "");
}

function construirMensaje(filas) {
  // Limitar a 10 filas para no exceder el límite de WhatsApp
  const filasLimitadas = filas.slice(0, 10);
  const cuerpo = filasLimitadas.map((f) => `${f.ciudad}\t${f.ot}`).join("\n");
  const mensaje = `Hola buen dia, envio informes pendientes\n\n${cuerpo}`;
  
  if (filas.length > 10) {
    return mensaje + `\n\n⚠️ Mostrando 10 de ${filas.length} filas totales`;
  }
  
  return mensaje;
}

async function enviarMensaje(client, numero, mensaje) {
  console.log(`\n📨 Enviando a ${numero}...`);
  
  try {
    // Validar que el número sea válido
    if (!numero || !numero.includes('@c.us')) {
      console.error(`❌ Número inválido: ${numero}`);
      return false;
    }

    // Validar que el mensaje no esté vacío
    if (!mensaje || mensaje.trim() === '') {
      console.error(`❌ Mensaje vacío para ${numero}`);
      return false;
    }

    const sent = await client.sendMessage(numero, mensaje);
    
    if (!sent || !sent.id) {
      console.error(`❌ No se pudo enviar el mensaje a ${numero}`);
      return false;
    }

    console.log(`✅ Enviado! ID: ${sent.id._serialized || sent.id}`);
    
    // Esperar confirmación de entrega
    await esperarConfirmacion(client, sent);
    
    return true;
  } catch (error) {
    console.error(`❌ Error enviando a ${numero}:`, error.message);
    return false;
  }
}

async function esperarConfirmacion(client, sent) {
  return new Promise((resolve) => {
    let timeoutId = setTimeout(() => {
      console.log("   ⏱️ Timeout esperando confirmación");
      resolve(false);
    }, 15000);

    const handler = (msg, ack) => {
      try {
        if (msg.id._serialized === sent.id._serialized && ack >= 2) {
          clearTimeout(timeoutId);
          const estado = ack === 3 ? "LEÍDO" : "ENTREGADO";
          console.log(`   ✅ Mensaje ${estado}.`);
          client.removeListener("message_ack", handler);
          resolve(true);
        }
      } catch (error) {
        // Ignorar errores en el handler
      }
    };
    
    client.on("message_ack", handler);
  });
}

console.log("🚀 Iniciando WhatsApp OTs Sender...");
client.initialize();