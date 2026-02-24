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

        // Entity and filter
        const entityName = "GMRentDeviceLinePAs";
        const deviceId = "SWJK62";

        // Construct filter URL (assuming the field is RentDeviceId or DeviceId, we will try RentDeviceId based on standard RentLines)
        // From AMRentLines.json, we know it's RentDeviceId
        const url = `${baseUrl}/data/${entityName}?$filter=RentDeviceId eq '${deviceId}'&cross-company=true`;

        console.log(`Buscando en: ${url}`);

        const response = await axios.get(url, {
            headers: {
                Authorization: `Bearer ${token}`,
                Accept: "application/json",
            }
        });

        const fs = require('fs');
        fs.writeFileSync('SWJK62_GMRentDeviceLinePAs.json', JSON.stringify(response.data.value, null, 2));
        console.log("✅ File saved to 'SWJK62_GMRentDeviceLinePAs.json'");

    } catch (error) {
        console.error("Error consultando la entidad:", error.response ? error.response.data : error.message);
    }
};

run();
