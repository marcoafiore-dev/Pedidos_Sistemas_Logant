import { useState, useEffect } from 'react';
import { MAX_FILES, ALLOWED_EXTENSIONS, fileProblem } from '../lib/attachments';
import { EMAIL_DOMAIN, isCompanyEmail, normalizeEmail } from '../lib/email';

const SISTEMAS = ['SIOC', 'SISFA', 'SIVA', 'Las Violetas', 'GesIndu', 'SAP', 'Otro'];
const URGENCIAS = [
  { value: 'Baja', label: 'Baja (puede esperar)' },
  { value: 'Media', label: 'Media (preferiblemente pronto)' },
  { value: 'Alta', label: 'Alta (importante)' },
  { value: 'Critica', label: 'Crítica (urgente)' },
];
const AREAS = ['Administracion', 'Operaciones', 'Finanzas', 'Capital Humano', 'Sistemas', 'Comercial'];

const requiereSistema = (tipo) => tipo === 'Evolutivo' || tipo === 'Incidente';

const getUserName = () => {
  if (typeof window !== 'undefined' && window._spPageContextInfo) {
    if (window._spPageContextInfo.userEmail) {
      return window._spPageContextInfo.userEmail;
    }
    if (window._spPageContextInfo.userLoginName) {
      const loginName = window._spPageContextInfo.userLoginName.split('\\').pop();
      if (loginName) return loginName;
    }
  }

  if (typeof window !== 'undefined') {
    try {
      const stored = localStorage.getItem('userEmail') || sessionStorage.getItem('userEmail');
      if (stored) return stored;
    } catch (e) {}
  }

  if (typeof window !== 'undefined' && window._spUserInfo) {
    return window._spUserInfo.email || window._spUserInfo.name || 'Usuario Desconocido';
  }

  if (typeof window !== 'undefined') {
    const urlParams = new URLSearchParams(window.location.search);
    const userParam = urlParams.get('user');
    if (userParam && !userParam.startsWith('{') && userParam !== 'Usuario Desconocido') {
      return userParam;
    }
  }

  return 'Usuario Desconocido';
};

const initialState = {
  titulo: '',
  tipo: '',
  sistema: '',
  necesidad: '',
  mejora: '',
  impacto: '',
  urgencia: '',
  area: '',
  justificacion: '',
  fecha: '',
  solicitante: '',
  email: '',
};

const formatSize = (bytes) =>
  bytes >= 1024 * 1024
    ? `${(bytes / (1024 * 1024)).toFixed(1)} MB`
    : `${Math.max(1, Math.round(bytes / 1024))} KB`;

// Sube un archivo a la solicitud. Devuelve null si salió bien, o el motivo del error.
const uploadFile = async (file, token) => {
  try {
    const res = await fetch('/api/uploadAttachment', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/octet-stream',
        'x-upload-token': token,
        'x-file-name': encodeURIComponent(file.name),
      },
      body: file,
    });
    if (res.ok) return null;
    const data = await res.json().catch(() => ({}));
    return data.error || `error ${res.status}`;
  } catch (e) {
    return 'falló la conexión';
  }
};

export default function Home() {
  const [form, setForm] = useState(initialState);
  const [status, setStatus] = useState(null);
  const [errorMsg, setErrorMsg] = useState('');
  const [closeBlocked, setCloseBlocked] = useState(false);
  const [files, setFiles] = useState([]);
  const [fileMsg, setFileMsg] = useState('');
  const [progress, setProgress] = useState('');
  const [resultMsg, setResultMsg] = useState('');
  const [warningMsg, setWarningMsg] = useState('');

  useEffect(() => {
    setForm(prev => ({ ...prev, solicitante: '' }));
  }, []);

  const update = (field) => (e) => {
    const value = e.target.value;
    setForm((prev) => ({
      ...prev,
      [field]: value,
      ...(field === 'tipo' && !requiereSistema(value) ? { sistema: '' } : {}),
    }));
  };

  const addFiles = (e) => {
    const selected = Array.from(e.target.files || []);
    e.target.value = '';

    const next = [...files];
    const problems = [];
    selected.forEach((file) => {
      const problem = fileProblem(file.name, file.size);
      if (problem) return problems.push(`${file.name}: ${problem}`);
      if (next.some((f) => f.name === file.name && f.size === file.size)) return;
      if (next.length >= MAX_FILES) return problems.push(`${file.name}: máximo ${MAX_FILES} archivos`);
      next.push(file);
    });

    setFiles(next);
    setFileMsg(problems.join(' · '));
  };

  const removeFile = (index) => {
    setFiles(files.filter((_, i) => i !== index));
    setFileMsg('');
  };

  const handleClose = () => {
    window.close();
    setTimeout(() => {
      setErrorMsg('');
      setStatus(null);
      setCloseBlocked(true);
    }, 300);
  };

  const handleSubmit = async (e) => {
    e.preventDefault();
    setErrorMsg('');
    setResultMsg('');
    setWarningMsg('');
    setStatus(null);

    if (!form.titulo) return setErrorMsg('Por favor completa el título del requerimiento');
    if (!form.solicitante) return setErrorMsg('Por favor ingresa tu nombre y apellido como Solicitante');
    if (!isCompanyEmail(form.email)) return setErrorMsg(`Por favor ingresa tu email de la empresa (${EMAIL_DOMAIN})`);
    if (!form.tipo) return setErrorMsg('Por favor selecciona el tipo de solicitud');
    if (requiereSistema(form.tipo) && !form.sistema) return setErrorMsg('Por favor selecciona el sistema');
    if (!form.necesidad) return setErrorMsg('Por favor completa el campo "¿Qué necesitas?"');
    if (!form.urgencia) return setErrorMsg('Por favor selecciona el nivel de urgencia');
    if (!form.justificacion) return setErrorMsg('Por favor completa la justificación');

    setStatus('sending');

    const payload = {
      formData: {
        Title: form.titulo,
        Tipo: form.tipo,
        Sistema: form.sistema || '',
        Necesidad: form.necesidad,
        MejoraEsperada: form.mejora,
        Impacto: form.impacto,
        Urgencia: form.urgencia,
        Areadenegocio: form.area || '',
        Justificacion: form.justificacion,
        Fechadeentregaesperada: form.fecha || null,
        Solicitante: form.solicitante,
        EmailSolicitante: normalizeEmail(form.email),
        Estado: 'Nuevo',
      },
    };

    try {
      const res = await fetch('/api/createItem', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
      });

      const data = await res.json();

      if (!res.ok) {
        throw new Error(data.error || 'Error desconocido');
      }

      // La solicitud ya quedó creada: un error en los adjuntos no debe duplicarla.
      const failed = [];
      for (let i = 0; i < files.length; i++) {
        setProgress(`Subiendo archivo ${i + 1} de ${files.length}...`);
        const problem = await uploadFile(files[i], data.uploadToken);
        if (problem) failed.push(`${files[i].name} (${problem})`);
      }

      const attached = files.length - failed.length;
      setResultMsg(
        `✓ Solicitud Nº ${data.item.id} enviada exitosamente${attached ? ` con ${attached} adjunto${attached > 1 ? 's' : ''}` : ''}. Será revisada por el equipo de sistemas.`
      );
      if (failed.length) {
        setWarningMsg(
          `La solicitud se guardó, pero no se pudo adjuntar: ${failed.join(', ')}. No la envíes de nuevo: compartí esos archivos con el equipo de Sistemas indicando el Nº ${data.item.id}.`
        );
      }
      setStatus('success');
      setForm(initialState);
      setFiles([]);
      setFileMsg('');
    } catch (err) {
      setStatus('error');
      setErrorMsg(err.message);
    } finally {
      setProgress('');
    }
  };

  return (
    <div className="page">
      <div className="card">
        <div className="header">
          <h1>📋 Pedidos de Sistemas</h1>
          <p>Solicita nuevos desarrollos o mejoras, y reporta incidentes en sistemas existentes</p>
        </div>

        <form onSubmit={handleSubmit}>
          <section>
            <h2>1. Título del Requerimiento</h2>
            <label>Nombre del requerimiento *</label>
            <input
              type="text"
              placeholder="Ej: Mejora en reporte de stock, Nuevo módulo de facturación..."
              value={form.titulo}
              onChange={update('titulo')}
            />
            <small>Un nombre corto y descriptivo para identificar esta solicitud</small>
          </section>

          <section>
            <h2>2. Solicitante</h2>
            <label>Solicitante *</label>
            <input
              type="text"
              placeholder="Nombre Apellido"
              value={form.solicitante}
              onChange={update('solicitante')}
            />
            <small>Nombre y apellido. Esta persona será el punto focal contactado por Sistemas para avanzar en el relevamiento</small>

            <label>Email *</label>
            <input
              type="email"
              placeholder={`nombre.apellido${EMAIL_DOMAIN}`}
              value={form.email}
              onChange={update('email')}
            />
            <small>A este email te avisamos cuando el pedido se cierre</small>
          </section>

          <section>
            <h2>3. Tipo de Solicitud</h2>
            <label>¿Qué tipo de solicitud es? *</label>
            <select value={form.tipo} onChange={update('tipo')}>
              <option value="">-- Seleccionar --</option>
              <option value="Desarrollo nuevo">Desarrollo nuevo</option>
              <option value="Evolutivo">Mejora a sistema existente</option>
              <option value="Incidente">Incidente en un sistema</option>
            </select>

            {requiereSistema(form.tipo) && (
              <>
                <label>{form.tipo === 'Incidente' ? '¿En qué sistema ocurre el incidente? *' : '¿Cuál sistema deseas mejorar? *'}</label>
                <select value={form.sistema} onChange={update('sistema')}>
                  <option value="">-- Seleccionar --</option>
                  {SISTEMAS.map((s) => (
                    <option key={s} value={s}>{s}</option>
                  ))}
                </select>
              </>
            )}
          </section>

          <section>
            <h2>4. Descripción de la Necesidad</h2>
            <label>¿Qué necesitas? *</label>
            <textarea
              placeholder="Describe el problema o necesidad con el mayor detalle posible"
              value={form.necesidad}
              onChange={update('necesidad')}
            />
            <small>Sé específico: ¿qué no funciona? ¿qué proceso es difícil? ¿qué información falta?</small>

            <div className="grid2">
              <div>
                <label>Mejora esperada</label>
                <textarea
                  placeholder="Describe cómo debería funcionar idealmente"
                  value={form.mejora}
                  onChange={update('mejora')}
                />
                <small>¿Cuál sería la solución perfecta?</small>
              </div>
              <div>
                <label>¿Cómo impacta en tu trabajo?</label>
                <textarea
                  placeholder="Eficiencia, productividad, calidad, tiempo..."
                  value={form.impacto}
                  onChange={update('impacto')}
                />
                <small>¿Qué mejorarías con esto?</small>
              </div>
            </div>
          </section>

          <section>
            <h2>5. Prioridad y Contexto</h2>
            <div className="grid2">
              <div>
                <label>Nivel de urgencia *</label>
                <select value={form.urgencia} onChange={update('urgencia')}>
                  <option value="">-- Seleccionar --</option>
                  {URGENCIAS.map((u) => (
                    <option key={u.value} value={u.value}>{u.label}</option>
                  ))}
                </select>
              </div>
              <div>
                <label>Área de negocio</label>
                <select value={form.area} onChange={update('area')}>
                  <option value="">-- Seleccionar --</option>
                  {AREAS.map((a) => (
                    <option key={a} value={a}>{a}</option>
                  ))}
                </select>
              </div>
            </div>

            <label>¿Por qué ese nivel de urgencia? *</label>
            <textarea
              placeholder="Explica los motivos y cualquier contexto importante"
              value={form.justificacion}
              onChange={update('justificacion')}
            />
            <small>Ejemplo: Afecta a 5 usuarios, retrasa entrega de cliente, bloquea proceso crítico...</small>
          </section>

          <section>
            <h2>6. Archivos adjuntos (Opcional)</h2>
            <label htmlFor="adjuntos">Capturas, documentos o ejemplos</label>
            <input
              id="adjuntos"
              type="file"
              multiple
              accept={ALLOWED_EXTENSIONS.map((x) => `.${x}`).join(',')}
              onChange={addFiles}
              disabled={status === 'sending'}
            />
            <small>Hasta {MAX_FILES} archivos de 4 MB cada uno: imágenes, PDF, Word, Excel, PowerPoint, CSV, texto o correos</small>
            {files.length > 0 && (
              <ul className="files">
                {files.map((f, i) => (
                  <li key={`${f.name}-${f.size}`}>
                    <span>📎 {f.name} ({formatSize(f.size)})</span>
                    <button type="button" className="remove" onClick={() => removeFile(i)} disabled={status === 'sending'}>
                      Quitar
                    </button>
                  </li>
                ))}
              </ul>
            )}
            {fileMsg && <div className="msg error filemsg">{fileMsg}</div>}
          </section>

          <section>
            <h2>7. Cronograma (Opcional)</h2>
            <label>¿Para cuándo la necesitas?</label>
            <input type="date" value={form.fecha} onChange={update('fecha')} />
            <small>Fecha deseada de disponibilidad</small>
          </section>

          {closeBlocked && (
            <div className="msg info">Ya podés cerrar esta pestaña o ventana.</div>
          )}
          {status === 'success' && (
            <div className="msg success">{resultMsg}</div>
          )}
          {warningMsg && <div className="msg warning">⚠ {warningMsg}</div>}
          {(status === 'error' || errorMsg) && (
            <div className="msg error">✗ {errorMsg || 'Error al enviar la solicitud. Por favor, intenta nuevamente.'}</div>
          )}

          <div className="actions">
            <button type="submit" disabled={status === 'sending'}>
              {status === 'sending' ? progress || 'Enviando...' : 'Enviar Solicitud'}
            </button>
            <button type="button" className="secondary" onClick={handleClose}>
              Cerrar
            </button>
          </div>
        </form>
      </div>

      <style jsx>{`
        .page {
          min-height: 100vh;
          display: flex;
          justify-content: center;
          padding: 40px 16px;
          background: linear-gradient(180deg, #eef1f8 0%, #dfe4f0 100%);
          font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
        }
        .card {
          width: 100%;
          max-width: 800px;
          background: #fff;
          border-radius: 16px;
          overflow: hidden;
          box-shadow: 0 10px 30px rgba(30, 58, 138, 0.15);
          height: fit-content;
        }
        .header {
          background: #1e3a8a;
          color: #fff;
          padding: 32px;
          text-align: center;
        }
        .header h1 { margin: 0 0 8px; font-size: 26px; }
        .header p { margin: 0; opacity: 0.85; }
        form { padding: 32px; }
        section { margin-bottom: 28px; }
        h2 {
          font-size: 13px;
          text-transform: uppercase;
          letter-spacing: 0.05em;
          color: #1e3a8a;
          border-bottom: 1px solid #e5e7eb;
          padding-bottom: 8px;
          margin-bottom: 16px;
        }
        label {
          display: block;
          font-weight: 600;
          font-size: 14px;
          margin: 14px 0 6px;
          color: #1f2937;
        }
        select, textarea, input[type="date"], input[type="text"], input[type="email"] {
          width: 100%;
          padding: 10px 12px;
          border: 1px solid #d1d5db;
          border-radius: 8px;
          font-size: 14px;
          font-family: inherit;
          box-sizing: border-box;
        }
        textarea { min-height: 80px; resize: vertical; }
        small { display: block; color: #6b7280; margin-top: 4px; font-size: 12px; }
        .grid2 {
          display: grid;
          grid-template-columns: 1fr 1fr;
          gap: 20px;
        }
        @media (max-width: 600px) {
          .grid2 { grid-template-columns: 1fr; }
        }
        .msg {
          padding: 12px 16px;
          border-radius: 8px;
          margin-bottom: 16px;
          font-size: 14px;
        }
        .msg.success { background: #d1fae5; color: #065f46; }
        .msg.error { background: #fee2e2; color: #991b1b; }
        .msg.info { background: #dbeafe; color: #1e40af; }
        .msg.warning { background: #fef3c7; color: #92400e; }
        .msg.filemsg { margin: 10px 0 0; }
        input[type="file"] { font-size: 14px; max-width: 100%; }
        .files { list-style: none; margin: 10px 0 0; padding: 0; }
        .files li {
          display: flex;
          justify-content: space-between;
          align-items: center;
          gap: 12px;
          padding: 8px 12px;
          border: 1px solid #e5e7eb;
          border-radius: 8px;
          margin-bottom: 6px;
          font-size: 13px;
          overflow-wrap: anywhere;
        }
        .actions { display: flex; gap: 12px; }
        button.remove {
          flex: none;
          padding: 4px 10px;
          font-size: 12px;
          background: #f3f4f6;
          color: #991b1b;
          border: none;
          border-radius: 6px;
          cursor: pointer;
        }
        .actions button {
          flex: 1;
          padding: 14px;
          border-radius: 8px;
          border: none;
          font-weight: 600;
          font-size: 15px;
          cursor: pointer;
        }
        button[type="submit"] { background: #1e3a8a; color: #fff; }
        button[type="submit"]:disabled { opacity: 0.6; cursor: not-allowed; }
        button.secondary { background: #f3f4f6; color: #374151; }
      `}</style>
    </div>
  );
}
