const { Client, LocalAuth } = require("whatsapp-web.js");
const qrcode = require("qrcode-terminal");

const NUMERO_DESTINO = "573108398108"; // Tu número
const client = new Client({
  authStrategy: new LocalAuth({ dataPath: "./sesion_whatsapp" }),
  puppeteer: { headless: "new", args: ["--no-sandbox"] },
});

client.on("qr", (qr) => {
  console.log("📱 Escanea el QR:");
  qrcode.generate(qr, { small: true });
});

client.on("ready", async () => {
  console.log("✅ Conectado!");
  
  const mensaje = "🧪 *PRUEBA DE CONEXIÓN* 🧪\n\nSi recibes este mensaje, el bot de WhatsApp funciona correctamente.";
  const chatId = `${NUMERO_DESTINO}@c.us`;
  
  try {
    await client.sendMessage(chatId, mensaje);
    console.log("✅ Mensaje de prueba ENVIADO!");
  } catch (err) {
    console.error("❌ Error:", err.message);
  }
  
  await client.destroy();
  process.exit(0);
});

client.initialize();