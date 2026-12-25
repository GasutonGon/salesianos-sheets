/* ============================================================
   CONFIGURACIÓN DEL SITIO (único archivo que hay que completar)
   Pegá entre las comillas la dirección de tu Apps Script
   (Implementar > Administrar implementaciones > URL de la aplicación web, termina en /exec)
   ============================================================ */
window.GAS_URL = 'https://script.google.com/macros/s/AKfycbxU7Qj0wgwljnm5DlXIxfh44v5QbIp1qHWLIMFAkrQ3-laCp_JXLDsjerFSIXmLJK2aJw/exec';

/* Conector con Apps Script: devuelve algo equivalente a una respuesta fetch */
async function gas(method, path, body, token) {
  if (!window.GAS_URL) throw new Error('Falta configurar la dirección de Apps Script en config.js');
  let r;
  try {
    r = await fetch(window.GAS_URL, { method: 'POST', redirect: 'follow', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ method: method, path: path, body: body || null, token: token || null }) });
  } catch (e) { throw new Error('No se pudo conectar con el servidor. Revisá tu conexión.'); }
  let j; try { j = await r.json(); } catch (e) { j = { status: 502, ok: false, error: 'Respuesta inválida del servidor' }; }
  const status = j.status || 500;
  return {
    ok: status < 400, status: status, json: async () => j,
    blob: async () => { if (!j.data) throw new Error('Sin archivo'); const bin = atob(j.data), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return new Blob([u], { type: j.mime || 'application/octet-stream' }); }
  };
}
