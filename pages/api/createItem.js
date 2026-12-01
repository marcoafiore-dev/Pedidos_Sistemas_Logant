import { connectToSite, LIST_ID } from '../../lib/graph';
import { createUploadToken } from '../../lib/uploadToken';
import { EMAIL_DOMAIN, isCompanyEmail, normalizeEmail } from '../../lib/email';

export default async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') {
    res.status(200).end();
    return;
  }

  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  try {
    const formData = req.body?.formData;

    if (!formData) {
      return res.status(400).json({
        error: 'No llegaron los campos desde el formulario',
      });
    }

    if (!isCompanyEmail(formData.EmailSolicitante)) {
      return res.status(400).json({
        error: `Ingresá tu email de la empresa (${EMAIL_DOMAIN}). Si no ves el campo, recargá la página.`,
      });
    }

    const fields = {
      Title: formData.Title,
      Tipo: formData.Tipo,
      Necesidad: formData.Necesidad || '',
      MejoraEsperada: formData.MejoraEsperada || '',
      Impacto: formData.Impacto || '',
      Urgencia: formData.Urgencia,
      Justificacion: formData.Justificacion,
      Solicitante: formData.Solicitante || 'Usuario Desconocido',
      Estado: formData.Estado || 'Nuevo',
      EmailSolicitante: normalizeEmail(formData.EmailSolicitante),
    };

    if (formData.Sistema) {
      fields.Sistema = formData.Sistema;
    }

    if (formData.Areadenegocio) {
      fields.Areadenegocio = formData.Areadenegocio;
    }

    if (formData.Fechadeentregaesperada) {
      fields.Fechadeentregaesperada = formData.Fechadeentregaesperada;
    }

    const { headers, siteUrl } = await connectToSite();

    const graphResponse = await fetch(`${siteUrl}/lists/${LIST_ID}/items`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: JSON.stringify({ fields }),
    });

    const graphData = await graphResponse.json();

    if (!graphResponse.ok) {
      return res.status(500).json({
        error: 'Error creando item en SharePoint',
        details: graphData,
      });
    }

    return res.status(200).json({ 
      ok: true, 
      item: graphData,
      uploadToken: createUploadToken(graphData.id),
    });
  } catch (error) {
    console.error('API Error:', error);
    return res.status(500).json({ error: error.message });
  }
}
