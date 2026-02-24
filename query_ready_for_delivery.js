const axios = require('axios');
const dotenv = require('dotenv');

dotenv.config({ path: './.env' });

const clientId = process.env.AZURE_CLIENT_ID;
const authority = process.env.AUTHORITY;
const clientSecret = process.env.CLIENT_SECRET;
const scopes = process.env.SCOPES;

const getBaseUrl = () => scopes.replace("/.default", "");

const getAccessToken = async () => {
    const tokenEndpoint = `${authority}/oauth2/v2.0/token`;
    const params = new URLSearchParams();
    params.append("client_id", clientId);
    params.append("client_secret", clientSecret);
    params.append("scope", scopes);
    params.append("grant_type", "client_credentials");

    const result = await axios.post(tokenEndpoint, params, {
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
    });
    return result.data.access_token;
};

const run = async () => {
    try {
        const token = await getAccessToken();
        const baseUrl = getBaseUrl();
        const entityName = "GMRentDeviceLinePAs";

        let url = `${baseUrl}/data/${entityName}?cross-company=true`;
        console.log(`Buscando todas las filas para filtrar localmente...`);

        const fs = require('fs');
        let allReadyForDelivery = [];
        let pageCount = 0;

        while (url) {
            pageCount++;
            console.log(`Descargando página ${pageCount}...`);
            const response = await axios.get(url, {
                headers: {
                    Authorization: `Bearer ${token}`,
                    Accept: "application/json",
                }
            });

            const data = response.data.value;
            // Local filter
            const filtered = data.filter(r => r.GMRentDeviceStatus === 'ReadyForDelivery');
            allReadyForDelivery = allReadyForDelivery.concat(filtered);

            console.log(`  -> Encontrados en esta página: ${filtered.length}. Total acumulado: ${allReadyForDelivery.length}`);

            url = response.data['@odata.nextLink']; // next page if available

            // To prevent an infinite loop or massive download if the table is > 1 million rows,
            // let's stop after a reasonable number of pages if it's too big, or just keep going.
            // FO returns 10,000 items per page by default.
        }

        fs.writeFileSync('ReadyForDelivery_GMRentDeviceLinePAs.json', JSON.stringify(allReadyForDelivery, null, 2));
        console.log(`✅ ¡Listo! Archivo guardado con ${allReadyForDelivery.length} registros en 'ReadyForDelivery_GMRentDeviceLinePAs.json'`);

    } catch (error) {
        console.error("Error consultando la entidad:", error.response ? error.response.data : error.message);
    }
};

run();
