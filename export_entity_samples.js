const xlsx = require('xlsx');
const axios = require('axios');
const dotenv = require('dotenv');
const fs = require('fs');
const path = require('path');

let limit;

dotenv.config({ path: './.env' });

const clientId = process.env.AZURE_CLIENT_ID;
const authority = process.env.AUTHORITY;
const clientSecret = process.env.CLIENT_SECRET;
const scopes = process.env.SCOPES;

// Directorio donde guardaremos los JSON (uno por entidad)
const outputDir = path.join(__dirname, 'entity_samples');
if (!fs.existsSync(outputDir)) {
    fs.mkdirSync(outputDir, { recursive: true });
}

if (!clientId || !authority || !clientSecret || !scopes) {
    console.error("❌ Faltan variables de entorno en .env.");
    process.exit(1);
}

const getBaseUrl = () => scopes.replace("/.default", "");

// --- OBTENER TOKEN ---
const getAccessToken = async () => {
    const tokenEndpoint = `${authority}/oauth2/v2.0/token`;
    const params = new URLSearchParams();
    params.append("client_id", clientId);
    params.append("client_secret", clientSecret);
    params.append("scope", scopes);
    params.append("grant_type", "client_credentials");

    const result = await axios.post(tokenEndpoint, params, {
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        timeout: 15000,
    });
    return result.data.access_token;
};

// --- CONSULTAR 1 FILA Y GUARDARLA ---
const fetchAndSaveEntity = async (entity, baseUrl, token) => {
    const odataName = entity['Public collection name (OData)'];
    const aotName = entity['Data entity AOT name'];

    // Si no tiene nombre en OData o la columna dice que no, saltamos
    if (!odataName || entity['OData'] !== 'Yes') return;

    const url = `${baseUrl}/data/${odataName}?$top=1&cross-company=true`;

    try {
        const response = await axios.get(url, {
            headers: {
                Authorization: `Bearer ${token}`,
                Accept: "application/json",
            },
            timeout: 10000
        });

        const data = response.data.value;

        // Si la entidad trae al menos 1 fila, guardamos el JSON
        if (data && data.length > 0) {
            const firstRow = data[0];
            const safeName = odataName.replace(/[^a-zA-Z0-9]/g, '_');
            const filePath = path.join(outputDir, `${safeName}.json`);

            // Guardamos el objeto exactamente como viene (con todas sus columnas)
            fs.writeFileSync(filePath, JSON.stringify(firstRow, null, 2));
            process.stdout.write('✅');
        } else {
            process.stdout.write('o'); // 'o' = Sin registros (vacío)
        }

    } catch (error) {
        process.stdout.write('x'); // 'x' = Error al consultar (Timeout, 401, 403, 404)
    }
};

const run = async () => {
    console.log("🚀 Iniciando extracción de ejemplos por entidad a JSON...");

    const pLimitModule = await import('p-limit');
    limit = pLimitModule.default(5); // 5 conexiones simultáneas para no ahogar la API

    console.log("🔑 Autenticando...");
    const token = await getAccessToken();
    const baseUrl = getBaseUrl();

    // Leer el Excel
    const workbook = xlsx.readFile('./D365FO Data entities.xlsx');
    const sheetName = workbook.SheetNames[0];
    const rawData = xlsx.utils.sheet_to_json(workbook.Sheets[sheetName]);

    const odataEntities = rawData.filter(e => e['OData'] === 'Yes' && e['Public collection name (OData)']);
    console.log(`📊 Encontradas ${odataEntities.length} entidades OData. Consultando...`);

    const promises = odataEntities.map(entity =>
        limit(() => fetchAndSaveEntity(entity, baseUrl, token))
    );

    await Promise.all(promises);

    console.log("\n\n🎉 ¡Finalizado! Revisa la carpeta 'entity_samples' para ver los JSON con 1 sola fila.");
};

run().catch(err => console.error("Error crítico:", err.message));
