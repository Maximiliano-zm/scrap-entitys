const xlsx = require('xlsx');
const axios = require('axios');
const dotenv = require('dotenv');
const fs = require('fs');

// We use dynamic import for p-limit since it's an ES module
// and this is a CommonJS script.
let limit;

// Load environment variables from the src/.env file
dotenv.config({ path: './.env' });

const clientId = process.env.AZURE_CLIENT_ID;
const authority = process.env.AUTHORITY;
const clientSecret = process.env.CLIENT_SECRET;
const scopes = process.env.SCOPES;

if (!clientId || !authority || !clientSecret || !scopes) {
    console.error("❌ Missing required environment variables in src/.env.");
    console.error("Please ensure AZURE_CLIENT_ID, AUTHORITY, CLIENT_SECRET, and SCOPES are set.");
    process.exit(1);
}

const getBaseUrl = () => {
    return scopes.replace("/.default", "");
};

// --- AUTHENTICATION ---
const getAccessToken = async () => {
    const tokenEndpoint = `${authority}/oauth2/v2.0/token`;
    const params = new URLSearchParams();
    params.append("client_id", clientId);
    params.append("client_secret", clientSecret);
    params.append("scope", scopes);
    params.append("grant_type", "client_credentials");

    try {
        const result = await axios.post(tokenEndpoint, params, {
            headers: { "Content-Type": "application/x-www-form-urlencoded" },
            timeout: 15000,
        });
        return result.data.access_token;
    } catch (error) {
        console.error("❌ Error fetching access token:", error.response?.data || error.message);
        throw error;
    }
};

// --- DYNAMICS ODATA QUERY ---
const checkEntity = async (entity, baseUrl, token) => {
    const odataName = entity['Public collection name (OData)'];
    const aotName = entity['Data entity AOT name'];

    // Skip if it doesn't have an OData collection name
    if (!odataName || entity['OData'] !== 'Yes') {
        return {
            AOTName: aotName,
            ODataName: odataName || 'N/A',
            Status: "Skipped",
            Reason: "Not OData enabled",
            ForeignKeys: []
        };
    }

    const url = `${baseUrl}/data/${odataName}?$top=1&cross-company=true`;

    try {
        const response = await axios.get(url, {
            headers: {
                Authorization: `Bearer ${token}`,
                Accept: "application/json",
                "Content-Type": "application/json"
            },
            timeout: 10000 // 10 seconds per request
        });

        const data = response.data.value;
        const potentialFks = [];

        if (data && data.length > 0) {
            const firstRecord = data[0];
            const keys = Object.keys(firstRecord);

            // Analyze keys to guess foreign keys
            for (const key of keys) {
                // Ignore standard OData/system fields
                if (key.startsWith('@odata')) continue;
                if (key === 'DataAreaId') continue;

                // Guessing logic for FKs: Ends in Id, RecId, or starts with Ref
                if (
                    key.endsWith('Id') ||
                    key.endsWith('RecId') ||
                    key.startsWith('Ref')
                ) {
                    potentialFks.push(key);
                }
            }
        }

        return {
            AOTName: aotName,
            ODataName: odataName,
            Status: "Success",
            Reason: data.length > 0 ? "Data fetched" : "Empty entity",
            ForeignKeys: potentialFks.join(', ')
        };

    } catch (error) {
        const status = error.response ? error.response.status : 'Network Error';
        return {
            AOTName: aotName,
            ODataName: odataName,
            Status: "Error",
            Reason: `HTTP ${status}`,
            ForeignKeys: []
        };
    }
};

// --- MAIN SCRAPER ---
const run = async () => {
    console.log("🚀 Starting D365FO OData Scraper...");

    // Dynamically import p-limit
    const pLimitModule = await import('p-limit');
    limit = pLimitModule.default(5); // 5 concurrent requests

    console.log("🔑 Authenticating...");
    const token = await getAccessToken();
    const baseUrl = getBaseUrl();
    console.log(`✅ Authenticated! Base URL: ${baseUrl}`);

    console.log("📂 Reading Excel file...");
    const workbook = xlsx.readFile('./D365FO Data entities.xlsx');
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    // Read up to 'Category'
    const rawData = xlsx.utils.sheet_to_json(worksheet);

    // Filter to only OData enabled to speed it up
    const odataEntities = rawData.filter(e => e['OData'] === 'Yes' && e['Public collection name (OData)']);

    console.log(`📊 Found ${odataEntities.length} OData-enabled entities. Starting concurrent queries (limit: 5)...`);

    const promises = odataEntities.map(entity =>
        limit(() => checkEntity(entity, baseUrl, token).then(res => {
            // Simple progress logger
            if (res.Status === 'Success') {
                process.stdout.write('.');
            } else {
                process.stdout.write('x');
            }
            return res;
        }))
    );

    const results = await Promise.all(promises);
    console.log("\n\n✅ Scraping finished!");

    // --- EXPORT TO JSON ---
    console.log("💾 Saving to JSON...");
    fs.writeFileSync('Entities_Dictionary.json', JSON.stringify(results, null, 2));

    // --- EXPORT TO EXCEL ---
    console.log("💾 Saving to Excel...");
    const outSheet = xlsx.utils.json_to_sheet(results);
    const outWorkbook = xlsx.utils.book_new();
    xlsx.utils.book_append_sheet(outWorkbook, outSheet, 'Dictionary');
    xlsx.writeFile(outWorkbook, 'Entities_Dictionary.xlsx');

    console.log("🎉 All done! Saved to Entities_Dictionary.json and Entities_Dictionary.xlsx");
};

run().catch(err => {
    console.error("Critical error:", err);
});
