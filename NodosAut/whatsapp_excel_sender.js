/**
 * whatsapp_excel_sender.js
 * Envía el Excel de nodos corregidos por WhatsApp.
 * Usa la misma sesión guardada en caché (sesion_whatsapp/).
 * Uso: node whatsapp_excel_sender.js [--setup]
 *      node whatsapp_excel_sender.js --excel "ruta/al/archivo.xlsx"
 */

const { Client, LocalAuth, MessageMedia } = require("whatsapp-web.js");
const qrcode = require("qrcode-terminal");
const fs = require("fs");
const path = require("path");

// ─────────────────────────────────────────────
// CONFIGURACIÓN
// ─────────────────────────────────────────────
const CHAT_ID = "573134942436@c.us";
const CARPETA_SESION = "D:\\OneDrive - Comunicacion Celular S.A.- Comcel S.A\\Escritorio\\AutsAndres\\CierresAuto\\sesion_whatsapp";

// Ruta del Excel: puede venir como argumento --excel "ruta" o usa la ruta por defecto
let EXCEL_PATH = "D:\\OneDrive - Comunicacion Celular S.A.- Comcel S.A\\Escritorio\\AutsAndres\\NodosAut\\NodosIncorrectos.xlsx";
const argExcel = process.argv.indexOf("--excel");
if (argExcel !== -1 && process.argv[argExcel + 1]) {
  EXCEL_PATH = process.argv[argExcel + 1];
}

const modoSetup = process.argv.includes("--setup");

// ─────────────────────────────────────────────
// CLIENTE — misma configuración estable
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

client.on("ready", async () => {
  console.log("✅ WhatsApp conectado!");

  await new Promise((r) => setTimeout(r, 2000));

  if (modoSetup) {
    console.log("✅ Setup completado. Sesión guardada.");
    await client.destroy();
    process.exit(0);
  }

  // Verificar que el Excel existe
  if (!fs.existsSync(EXCEL_PATH)) {
    console.error(`❌ No existe el Excel: ${EXCEL_PATH}`);
    await client.destroy();
    process.exit(1);
  }

  try {
    // Cargar el Excel como media
    const media = MessageMedia.fromFilePath(EXCEL_PATH);
    const nombreArchivo = path.basename(EXCEL_PATH);

    const mensaje = `✅ *NODOS CORREGIDOS EXITOSAMENTE*\n\n📎 Se adjunta el archivo actualizado: *${nombreArchivo}`;

    console.log(`\n📨 Enviando Excel a ID: ${CHAT_ID}`);
    console.log(`📎 Archivo: ${EXCEL_PATH}\n`);

    const sent = await client.sendMessage(CHAT_ID, media, { caption: mensaje });
    console.log(`✅ Excel enviado! ID: ${sent.id._serialized}`);

    // Esperar confirmación de entrega (máx 15s)
    await new Promise((resolve) => {
      const timeout = setTimeout(() => resolve(false), 15000);
      const handler = (msg, ack) => {
        if (msg.id._serialized === sent.id._serialized && ack >= 2) {
          clearTimeout(timeout);
          console.log(ack === 3 ? "✅ Mensaje LEÍDO." : "✅ Mensaje ENTREGADO.");
          client.removeListener("message_ack", handler);
          resolve(true);
        }
      };
      client.on("message_ack", handler);
    });

    console.log("\n🎉 ¡Listo! Revisá tu WhatsApp.");
  } catch (err) {
    console.error("❌ Error enviando:", err.message);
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

console.log("🚀 Iniciando WhatsApp Bot...");
client.initialize();