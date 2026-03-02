/**
 * Google API Integration Layer
 */

// Configuration - These should be set by the user in the UI or via environment variables
// For this demo, we'll use placeholders that the user can fill in.
const CONFIG = {
    CLIENT_ID: '', // Set in UI
    API_KEY: '',    // Set in UI
    SCOPES: 'https://www.googleapis.com/auth/drive.file https://www.googleapis.com/auth/spreadsheets',
    DISCOVERY_DOCS: [
        'https://www.googleapis.com/discovery/v1/apis/drive/v3/rest',
        'https://sheets.googleapis.com/$discovery/rest?version=v4'
    ]
};

let tokenClient;
let gapiInited = false;
let gisInited = false;

/**
 * Initialize GAPI and GIS
 */
export async function initGoogleApi(onAuthChange) {
    return new Promise((resolve) => {
        const checkInit = () => {
            if (gapiInited && gisInited) resolve();
        };

        // Load GAPI
        gapi.load('client', async () => {
            await gapi.client.init({
                apiKey: CONFIG.API_KEY,
                discoveryDocs: CONFIG.DISCOVERY_DOCS,
            });
            gapiInited = true;
            checkInit();
        });

        // Load GIS
        tokenClient = google.accounts.oauth2.initTokenClient({
            client_id: CONFIG.CLIENT_ID,
            scope: CONFIG.SCOPES,
            callback: (resp) => {
                if (resp.error !== undefined) {
                    throw (resp);
                }
                onAuthChange(true);
            },
        });
        gisInited = true;
        checkInit();
    });
}

export function setApiConfig(clientId, apiKey) {
    CONFIG.CLIENT_ID = clientId;
    CONFIG.API_KEY = apiKey;
}

export function handleAuthClick() {
    tokenClient.requestAccessToken({ prompt: 'consent' });
}

export function handleSignoutClick() {
    const token = gapi.client.getToken();
    if (token !== null) {
        google.accounts.oauth2.revoke(token.access_token);
        gapi.client.setToken('');
    }
}

/**
 * Google Sheets Operations
 */
export async function getOrCreateSpreadsheet(name) {
    // Search for existing spreadsheet
    const response = await gapi.client.drive.files.list({
        q: `name='${name}' and mimeType='application/vnd.google-apps.spreadsheet' and trashed=false`,
        fields: 'files(id, name)',
    });

    if (response.result.files.length > 0) {
        return response.result.files[0].id;
    }

    // Create new if not found
    const createResponse = await gapi.client.sheets.spreadsheets.create({
        resource: {
            properties: { title: name }
        }
    });
    return createResponse.result.spreadsheetId;
}

export async function appendToSheet(spreadsheetId, range, values) {
    return await gapi.client.sheets.spreadsheets.values.append({
        spreadsheetId,
        range,
        valueInputOption: 'RAW',
        resource: { values: [values] }
    });
}

export async function updateSheetRow(spreadsheetId, range, values) {
    return await gapi.client.sheets.spreadsheets.values.update({
        spreadsheetId,
        range,
        valueInputOption: 'RAW',
        resource: { values: [values] }
    });
}

export async function getSheetValues(spreadsheetId, range) {
    const response = await gapi.client.sheets.spreadsheets.values.get({
        spreadsheetId,
        range,
    });
    return response.result.values || [];
}

export async function clearSheetRow(spreadsheetId, range) {
    return await gapi.client.sheets.spreadsheets.values.clear({
        spreadsheetId,
        range,
    });
}

/**
 * Google Drive Operations
 */
export async function uploadFileToDrive(file, metadata = {}) {
    const boundary = 'foo_bar_baz';
    const delimiter = "\r\n--" + boundary + "\r\n";
    const close_delim = "\r\n--" + boundary + "--";

    const reader = new FileReader();
    return new Promise((resolve, reject) => {
        reader.onload = async () => {
            const contentType = file.type || 'application/octet-stream';
            const base64Data = btoa(reader.result);
            
            const multipartRequestBody =
                delimiter +
                'Content-Type: application/json; charset=UTF-8\r\n\r\n' +
                JSON.stringify(metadata) +
                delimiter +
                'Content-Type: ' + contentType + '\r\n' +
                'Content-Transfer-Encoding: base64\r\n\r\n' +
                base64Data +
                close_delim;

            const response = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', {
                method: 'POST',
                headers: {
                    'Authorization': 'Bearer ' + gapi.client.getToken().access_token,
                    'Content-Type': 'multipart/related; boundary=' + boundary
                },
                body: multipartRequestBody
            });

            if (response.ok) {
                resolve(await response.json());
            } else {
                reject(await response.json());
            }
        };
        reader.readAsBinaryString(file);
    });
}

export async function listFilesFromDrive(query = '') {
    const response = await gapi.client.drive.files.list({
        q: query,
        fields: 'files(id, name, mimeType, createdTime, webViewLink, webContentLink, thumbnailLink)',
        orderBy: 'createdTime desc'
    });
    return response.result.files;
}

export async function deleteFileFromDrive(fileId) {
    return await gapi.client.drive.files.delete({
        fileId: fileId
    });
}
