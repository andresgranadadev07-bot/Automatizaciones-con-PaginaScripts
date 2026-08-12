/**
 * whatsapp_sender.js - VERSIÓN ESTABLE
 * Mayor tolerancia de timeout + versión fija de WhatsApp Web
 */

const { Client, LocalAuth } = require("whatsapp-web.js");
const qrcode = require("qrcode-terminal");
const fs = require("fs");
const path = require("path");

// ─────────────────────────────────────────────
// CONFIGURACIÓN
// ─────────────────────────────────────────────
const CHAT_ID = "573134942436@c.us";  // ← tu ID de destino

const RUTA_RESULTADO_JSON = path.join(__dirname, "resultado_cierres.json");
const CARPETA_SESION = path.join(__dirname, "sesion_whatsapp");

const modoSetup = process.argv.includes("--setup");

// ─────────────────────────────────────────────
// CLIENTE — timeouts altos + versión fija de WA Web
// ─────────────────────────────────────────────
const client = new Client({
  authStrategy: new LocalAuth({ dataPath: CARPETA_SESION }),
  // Sin webVersionCache: la red corporativa bloquea raw.githubusercontent.com
  // whatsapp-web.js usara la version incluida en el paquete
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

  // Leer JSON generado por Python
  if (!fs.existsSync(RUTA_RESULTADO_JSON)) {
    console.error(`❌ No existe: ${RUTA_RESULTADO_JSON}`);
    await client.destroy();
    process.exit(1);
  }

  let resultado;
  try {
    const raw = fs.readFileSync(RUTA_RESULTADO_JSON, "utf-8");
    resultado = JSON.parse(raw);
  } catch (err) {
    console.error("❌ Error leyendo JSON:", err.message);
    await client.destroy();
    process.exit(1);
  }

  const mensaje = construirMensaje(resultado);
  console.log("\n📨 Mensaje a enviar:\n" + mensaje + "\n");
  console.log(`📱 Enviando a ID: ${CHAT_ID}`);

  try {
    const sent = await client.sendMessage(CHAT_ID, mensaje);
    console.log(`✅ Mensaje enviado! ID: ${sent.id._serialized}`);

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

    // Limpiar JSON
    if (fs.existsSync(RUTA_RESULTADO_JSON)) {
      fs.unlinkSync(RUTA_RESULTADO_JSON);
      console.log("🗑️ JSON eliminado.");
    }

    console.log("\n🎉 ¡Listo! Revisá tu WhatsApp.");
  } catch (err) {
    console.error("❌ Error enviando:", err.message);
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
// CONSTRUIR MENSAJE
// ─────────────────────────────────────────────
function construirMensaje(resultado) {
  const fecha = resultado.fecha_verificacion || "";
  const fechasEsperadas = resultado.fechas_esperadas || [];

  if (resultado.todos_correctos) {
    return (
      `✅ *VERIFICACIÓN DE CIERRES* - ${fecha}\n\n` +
      `📊 *Estado:* CORRECTO\n\n` +
      `📅 *Fechas verificadas:* ${fechasEsperadas.join(", ")}\n\n` +
      `✨ Todos los cierres están al día.\n\n` +
      `🤖 *Automatización de Cierres*`
    );
  }

  const incorrectas = resultado.hojas.filter((h) => h.estado !== "CORRECTO");
  const todasFaltantes = [
    ...new Set(incorrectas.flatMap((h) => h.fechas_faltantes || [])),
  ];

  let detalle = "\n📋 *Detalle por hoja:*\n";
  for (const h of incorrectas) {
    const faltantes = h.fechas_faltantes?.join(", ") || "sin datos";
    detalle += `  └─ *${h.hoja}*: ❌ falta ${faltantes}\n`;
  }

  return (
    `❌ *VERIFICACIÓN DE CIERRES* - ${fecha}\n\n` +
    `📊 *Estado:* INCORRECTO\n\n` +
    `📅 *Fechas esperadas:* ${fechasEsperadas.join(", ")}\n` +
    `❌ *Fechas faltantes:* ${todasFaltantes.join(", ")}\n` +
    `${detalle}\n` +
    `🔧 *Acción:* Revisar cierres pendientes.\n\n` +
    `🤖 *Automatización de Cierres*`
  );
}

console.log("🚀 Iniciando WhatsApp Bot...");
client.initialize();