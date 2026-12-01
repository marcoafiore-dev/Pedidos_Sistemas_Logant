import { connectToSite, GRAPH, LIST_ID } from '../../lib/graph';
import { readUploadToken } from '../../lib/uploadToken';
import { MAX_FILES, MAX_FILE_BYTES, fileProblem, safeFileName } from '../../lib/attachments';

// El archivo llega como cuerpo binario, sin pasar por base64.
export const config = { api: { bodyParser: false } };

// Carpeta de la biblioteca Documentos del sitio Sistemas. Hereda sus permisos:
// solo el grupo Sistemas puede ver los archivos. No crear vínculos para compartir.
const ROOT_FOLDER = 'Pedidos_Adjuntos';

async function readBody(req) {
  const chunks = [];
  let size = 0;
  for await (const chunk of req) {
    size += chunk.length;
    if (size > MAX_FILE_BYTES) return null;
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

export default async function handler(req, res) {
  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  try {
    const itemId = readUploadToken(req.headers['x-upload-token']);
    if (!itemId) {
      return res.status(401).json({ error: 'El permiso para adjuntar no es válido o venció' });
    }

    let originalName;
    try {
      originalName = decodeURIComponent(req.headers['x-file-name'] || '');
    } catch (e) {
      return res.status(400).json({ error: 'Nombre de archivo inválido' });
    }

    const content = await readBody(req);
    if (!content) {
      return res.status(413).json({ error: 'El archivo supera los 4 MB' });
    }

    const problem = fileProblem(originalName, content.length);
    if (problem) {
      return res.status(400).json({ error: `No se puede adjuntar: ${problem}` });
    }

    const { headers, siteUrl } = await connectToSite();
    const folderPath = `${ROOT_FOLDER}/Pedido_${itemId}`;
    const folderUrl = `${siteUrl}/drive/root:/${folderPath}`;

    const folderRes = await fetch(folderUrl, { headers });
    if (folderRes.ok) {
      const folder = await folderRes.json();
      if ((folder.folder?.childCount || 0) >= MAX_FILES) {
        return res.status(400).json({ error: `Se permiten hasta ${MAX_FILES} archivos por solicitud` });
      }
    } else if (folderRes.status !== 404) {
      return res.status(500).json({ error: 'No se pudo consultar la carpeta de adjuntos' });
    }

    // Graph crea las carpetas que falten. Si el nombre ya existe, renombra sin pisar.
    const fileName = encodeURIComponent(safeFileName(originalName));
    const uploadRes = await fetch(
      `${siteUrl}/drive/root:/${folderPath}/${fileName}:/content?@microsoft.graph.conflictBehavior=rename`,
      {
        method: 'PUT',
        headers: { ...headers, 'Content-Type': 'application/octet-stream' },
        body: content,
      }
    );
    const uploaded = await uploadRes.json();

    if (!uploadRes.ok) {
      console.error('Upload error:', uploadRes.status, uploaded?.error);
      return res.status(500).json({ error: 'Error guardando el archivo en SharePoint' });
    }

    // Dejar en la solicitud el link a su carpeta. Si falla, el archivo igual quedó guardado.
    let linked = false;
    try {
      const folder = await (await fetch(folderUrl, { headers })).json();
      if (folder.webUrl) {
        const patchRes = await fetch(`${siteUrl}/lists/${LIST_ID}/items/${itemId}/fields`, {
          method: 'PATCH',
          headers: { ...headers, 'Content-Type': 'application/json' },
          body: JSON.stringify({ Adjuntos: folder.webUrl }),
        });
        linked = patchRes.ok;
        if (!patchRes.ok) console.error('Link error:', patchRes.status, await patchRes.text());
      }
    } catch (e) {
      console.error('Link error:', e);
    }

    return res.status(200).json({ ok: true, linked });
  } catch (error) {
    console.error('API Error:', error);
    return res.status(500).json({ error: error.message });
  }
}
