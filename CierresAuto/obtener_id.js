/**
 * buscar_contacto.js
 * Busca el ID correcto de un número de WhatsApp.
 * Uso: node buscar_contacto.js
 */

const { Client, LocalAuth } = require("whatsapp-web.js");
const qrcode = require("qrcode-terminal");

const CARPETA_SESION =
  "D:\\OneDrive - Comunicacion Celular S.A.- Comcel S.A\\Escritorio\\AutsAndres\\CierresAuto\\sesion_whatsapp";

// Número a buscar (con código de país, sin +)
const NUMERO_BUSCAR = "573108398108";

const client = new Client({
  authStrategy: new LocalAuth({ dataPath: CARPETA_SESION }),
  puppeteer: {
    headless: true,
    args: ["--no-sandbox", "--disable-setuid-sandbox", "--disable-dev-shm-usage", "--disable-gpu"],
    timeout: 120000,
    protocolTimeout: 300000,
  },
});

client.on("qr", (qr) => {
  console.log("\n📱 Escaneá este QR:\n");
  qrcode.generate(qr, { small: true });
});

client.on("authenticated", () => console.log("✅ Sesión autenticada."));

client.on("ready", async () => {
  console.log("✅ WhatsApp conectado!\n");

  try {
    // Método 1: verificar si el número está registrado en WhatsApp
    const result = await client.isRegisteredUser(`${NUMERO_BUSCAR}@c.us`);
    console.log(`¿Número registrado en WhatsApp? ${result ? "SÍ" : "NO"}`);

    // Método 2: buscar en los chats existentes
    const chats = await client.getChats();
    const encontrados = chats.filter(
      (c) =>
        c.id.user === NUMERO_BUSCAR ||
        c.id._serialized.includes(NUMERO_BUSCAR) ||
        (c.name && c.name.includes("3108398108"))
    );

    if (encontrados.length > 0) {
      console.log("\n✅ Encontrado en tus chats:");
      encontrados.forEach((c) => {
        console.log(`   Nombre : ${c.name || "(sin nombre)"}`);
        console.log(`   ID     : ${c.id._serialized}`);
        console.log(`   Usar en el script: "${c.id._serialized}"`);
        console.log("");
      });
    } else {
      console.log("\n⚠️  No encontrado en chats existentes.");
      console.log(`   Intentá enviar un mensaje primero al ${NUMERO_BUSCAR} desde tu WhatsApp`);
      console.log(`   y luego volvé a correr este script.`);
    }

    // Método 3: buscar en contactos
    const contactos = await client.getContacts();
    const contactoEncontrado = contactos.filter(
      (c) =>
        c.number === NUMERO_BUSCAR ||
        c.id._serialized.includes(NUMERO_BUSCAR)
    );

    if (contactoEncontrado.length > 0) {
      console.log("✅ Encontrado en contactos:");
      contactoEncontrado.forEach((c) => {
        console.log(`   Nombre : ${c.name || c.pushname || "(sin nombre)"}`);
        console.log(`   ID     : ${c.id._serialized}`);
        console.log(`   Usar en el script: "${c.id._serialized}"`);
        console.log("");
      });
    }
  } catch (err) {
    console.error("❌ Error:", err.message);
  }

  await client.destroy();
  process.exit(0);
});

client.on("auth_failure", (msg) => {
  console.error("❌ Error de autenticación:", msg);
  process.exit(1);
});

console.log("🔍 Buscando ID correcto del contacto...");
client.initialize();