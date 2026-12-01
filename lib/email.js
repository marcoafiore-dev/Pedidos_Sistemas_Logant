// El aviso de cierre se envía a este email: solo se aceptan direcciones de la empresa.
export const EMAIL_DOMAIN = '@logisticaantartica.com';

export const normalizeEmail = (value) => String(value || '').trim().toLowerCase();

export const isCompanyEmail = (value) =>
  /^[a-z0-9._'+-]+@logisticaantartica\.com$/.test(normalizeEmail(value));
