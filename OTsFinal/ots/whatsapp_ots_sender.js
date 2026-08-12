/**
 * whatsapp_ots_sender.js
 * Lee el Excel de OTs y envía mensajes por WhatsApp.
 * Usa la sesión guardada en CierresAuto/sesion_whatsapp/
 * Uso: node whatsapp_ots_sender.js [--setup]
 *      node whatsapp_ots_sender.js
 * 
 * MODIFICACIÓN: Lee desde la fila 4, columnas B y C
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

const EXCEL_PATH = "D:\\OneDrive - Comunicacion Celular S.A.- Comcel S.A\\Escritorio\\AutsAndres\\OTsFinal\\ots\\TABLERO R3 REPORTES TECNICOS ALIADOS11PRUEBAS - nuevo.xlsx";

// ── Hoja CONECTAR ──
const DESTINO_CONECTAR = "573132469511@c.us";

// ── Hoja TABASCO ──
const GRUPOS_TABASCO = [
  {
    numero: "573112035323@c.us",
    ciudades: ["CALI", "JAMUNDI", "POPAYAN", "MERCADERES"],
  },
  {
    numero: "573112042084@c.us",
    ciudades: ["ARBOLEDA", "IPIALES", "PASTO", "CONSACA", "PATIA", "SAN ANDRES DE TUMACO", "VALLE DEL GUAMUEZ"],
  },
  {
    numero: "573144899316@c.us",
    ciudades: ["NEIVA", "GARZON", "PALERMO", "PITALITO", "CAMPOALEGRE", "MOCOA", "ALTAMIRA", "RIVERA"],
  },
];

const modoSetup = process.argv.includes("--setup");

// ─────────────────────────────────────────────
// CLIENTE
// ─────────────────────────────────────────────
const client = new Client({
  authStrategy: new LocalAuth({ dataPath: CARPETA_SESION }),
  puppeteer: {
    headless: true,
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
      console.warn("⚠️  La hoja conectar no tiene datos a partir de B4-C4.");
    } else {
      console.log(`   ${datosConectar.length} filas encontradas (desde B4-C4).`);
      await enviarMensaje(DESTINO_CONECTAR, construirMensaje(datosConectar));
    }

    await new Promise((r) => setTimeout(r, 3000));

    // ── 2. HOJA TABASCO ──
    console.log("\n══════════════════════════════════════");
    console.log("  Procesando hoja: tabasco");
    console.log("══════════════════════════════════════");

    const datosTabasco = leerHoja(workbook, "tabasco");
    if (datosTabasco.length === 0) {
      console.warn("⚠️  La hoja tabasco no tiene datos a partir de B4-C4.");
    } else {
      console.log(`   ${datosTabasco.length} filas totales encontradas (desde B4-C4).`);
      for (const grupo of GRUPOS_TABASCO) {
        const ciudadesSet = new Set(grupo.ciudades.map((c) => c.toUpperCase()));
        const filasFiltradas = datosTabasco.filter((f) => ciudadesSet.has(f.ciudad));
        if (filasFiltradas.length === 0) {
          console.warn(`⚠️  Sin datos para [${grupo.ciudades.join(", ")}]`);
          continue;
        }
        console.log(`\n   Grupo [${grupo.ciudades.join(", ")}]: ${filasFiltradas.length} fila(s)`);
        await enviarMensaje(grupo.numero, construirMensaje(filasFiltradas));
        await new Promise((r) => setTimeout(r, 3000));
      }
    }

    console.log("\n🎉 ¡Listo! Revisá tu WhatsApp.");
  } catch (err) {
    console.error("❌ Error:", err.message);
    await client.destroy();
    process.exit(1);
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
  
  // ============================================================
  // MODIFICACIÓN: Leer desde B4 en adelante (columnas B y C)
  // ============================================================
  const datos = XLSX.utils.sheet_to_json(sheet, { 
    header: 1, 
    defval: "",
    range: "B4"  // Empieza en B4, toma B4, C4, D4, etc.
  });
  
  // Filtramos y mapeamos solo columnas B (índice 0) y C (índice 1)
  return datos
    .filter(fila => fila.length >= 2 && (fila[0] || fila[1]))
    .map((fila) => ({
      ciudad: String(fila[0] || "").trim().toUpperCase(), // Columna B
      ot:     String(fila[1] || "").trim(),               // Columna C
    }))
    .filter((f) => f.ciudad !== "" || f.ot !== "");
}

function construirMensaje(filas) {
  const cuerpo = filas.map((f) => `${f.ciudad}\t${f.ot}`).join("\n");
  return `Hola buen dia, envio informes pendientes\n\n${cuerpo}`;
}

async function enviarMensaje(numero, mensaje) {
  console.log(`\n📨 Enviando a ${numero}...`);
  const sent = await client.sendMessage(numero, mensaje);
  console.log(`✅ Enviado! ID: ${sent.id._serialized}`);

  await new Promise((resolve) => {
    const timeout = setTimeout(() => resolve(false), 15000);
    const handler = (msg, ack) => {
      if (msg.id._serialized === sent.id._serialized && ack >= 2) {
        clearTimeout(timeout);
        console.log(ack === 3 ? "   ✅ Mensaje LEÍDO." : "   ✅ Mensaje ENTREGADO.");
        client.removeListener("message_ack", handler);
        resolve(true);
      }
    };
    client.on("message_ack", handler);
  });
}

console.log("🚀 Iniciando WhatsApp OTs Sender...");
client.initialize();