export const GRAPH = 'https://graph.microsoft.com/v1.0';
export const LIST_ID = '8f827ea8-c522-4d25-af7b-ddd936effa1c';
const SITE_PATH = 'logisticaantartica.sharepoint.com:/sites/Sistemas';

export async function connectToSite() {
  const { AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, AZURE_TENANT_ID } = process.env;

  if (!AZURE_CLIENT_ID || !AZURE_CLIENT_SECRET || !AZURE_TENANT_ID) {
    throw new Error('Faltan variables de entorno de Azure en Vercel');
  }

  const tokenResponse = await fetch(
    `https://login.microsoftonline.com/${AZURE_TENANT_ID}/oauth2/v2.0/token`,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        client_id: AZURE_CLIENT_ID,
        client_secret: AZURE_CLIENT_SECRET,
        scope: 'https://graph.microsoft.com/.default',
        grant_type: 'client_credentials',
      }).toString(),
    }
  );
  const tokenData = await tokenResponse.json();

  if (!tokenData.access_token) {
    throw new Error('No se pudo obtener token de Azure');
  }

  const headers = { Authorization: `Bearer ${tokenData.access_token}` };
  const siteRes = await fetch(`${GRAPH}/sites/${SITE_PATH}`, { headers });
  const site = await siteRes.json();

  if (!siteRes.ok) {
    throw new Error('No se pudo resolver el sitio SharePoint');
  }

  return { headers, siteUrl: `${GRAPH}/sites/${site.id}` };
}
