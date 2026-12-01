// Reglas de adjuntos compartidas entre el formulario y la API.
// Vercel limita el cuerpo de cada request a ~4,5 MB, por eso se sube un archivo por request.
export const MAX_FILES = 5;
export const MAX_FILE_BYTES = 4 * 1024 * 1024;
export const ALLOWED_EXTENSIONS = [
  'png', 'jpg', 'jpeg', 'gif', 'webp', 'bmp', 'heic',
  'pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx',
  'csv', 'txt', 'msg', 'eml',
];

export const extensionOf = (name) => {
  const dot = name.lastIndexOf('.');
  return dot > 0 ? name.slice(dot + 1).toLowerCase() : '';
};

// Devuelve el motivo de rechazo, o null si el archivo es válido.
export const fileProblem = (name, size) => {
  if (!ALLOWED_EXTENSIONS.includes(extensionOf(name))) return 'tipo de archivo no permitido';
  if (!size) return 'el archivo está vacío';
  if (size > MAX_FILE_BYTES) return 'supera los 4 MB';
  return null;
};

// Quita caracteres que SharePoint no acepta en nombres de archivo.
export const safeFileName = (name) => {
  const ext = extensionOf(name);
  const base = name
    .slice(0, name.length - ext.length - 1)
    .replace(/[\u0000-\u001f\u007f"*:<>?\/\\|#%]/g, '_')
    .replace(/^[\s.~$]+|[\s.]+$/g, '')
    .slice(0, 100);
  return `${base || 'archivo'}.${ext}`;
};
