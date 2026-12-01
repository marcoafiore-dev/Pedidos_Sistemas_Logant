import crypto from 'crypto';

// Permiso temporal para adjuntar archivos a la solicitud recién creada, y solo a esa.
const TTL_MS = 15 * 60 * 1000;

const sign = (payload) =>
  crypto
    .createHmac('sha256', `upload-token:${process.env.AZURE_CLIENT_SECRET}`)
    .update(payload)
    .digest('hex');

export function createUploadToken(itemId) {
  const payload = `${itemId}.${Date.now() + TTL_MS}`;
  return `${payload}.${sign(payload)}`;
}

// Devuelve el id de la solicitud si el token es válido y no venció; si no, null.
export function readUploadToken(token) {
  const [itemId, expires, signature] = String(token || '').split('.');
  if (!/^\d+$/.test(itemId || '') || !/^\d+$/.test(expires || '') || !signature) return null;

  const expected = Buffer.from(sign(`${itemId}.${expires}`));
  const received = Buffer.from(signature);
  if (expected.length !== received.length || !crypto.timingSafeEqual(expected, received)) return null;

  return Date.now() < Number(expires) ? itemId : null;
}
