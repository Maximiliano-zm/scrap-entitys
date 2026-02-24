const axios = require('axios');
const dotenv = require('dotenv');
const fs = require('fs');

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

        const url = `${baseUrl}/data/$metadata`;
        console.log(`Buscando metadata: ${url}`);

        const response = await axios.get(url, { headers: { Authorization: `Bearer ${token}` } });

        fs.writeFileSync('metadata.xml', response.data);
        console.log("Metadata saved to metadata.xml");

    } catch (error) {
        console.error("Auth error:", error.response ? error.response.status : error.message);
    }
};

run();
