/**
 * Closer Search · Receptor de candidaturas
 * Guarda CV, vídeo y role play en Google Drive, registra la candidatura en una hoja
 * y envía un aviso con el análisis del perfil a talento@closersearch.com.
 */

const EMAIL_AVISO = 'talento@closersearch.com';
const CARPETA_TALENTO_ID = '1nVqfEqJ03paDUGjnAN7OGphgZjK5G4x7'; // 06 TALENTO
const CARPETA_RAIZ = 'Candidaturas formulario web';
const ZONA = 'Europe/Madrid';

function doGet() {
  return ContentService.createTextOutput('Receptor de candidaturas de Closer Search activo');
}

function doPost(e) {
  try {
    const datos = JSON.parse(e.postData.contents);
    const f = datos.fields || {};
    const raiz = carpetaRaiz_();
    const fecha = new Date();
    const nombre = (f.nombre || 'Sin nombre').trim();
    const carpeta = raiz.createFolder(
      Utilities.formatDate(fecha, ZONA, 'yyyy-MM-dd HH.mm') + ' · ' + nombre + ' · ' + (f.puesto || '')
    );

    const enlaces = {};
    const adjuntos = [];
    (datos.files || []).forEach(function (a) {
      const blob = Utilities.newBlob(
        Utilities.base64Decode(a.data),
        a.type || 'application/octet-stream',
        etiqueta_(a.field) + ' · ' + nombre + ' · ' + a.name
      );
      const archivo = carpeta.createFile(blob);
      enlaces[a.field] = archivo.getUrl();
      if (a.field === 'cv') adjuntos.push(blob);
    });

    const cv = enlaces.cv || '';
    const video = enlaces.video_archivo || f.video_enlace || '';
    const roleplay = enlaces.roleplay_archivo || f.roleplay_enlace || '';
    const referencia = f.tipo_candidatura === 'Candidatura espontánea' ? 'Candidatura espontánea' : (f.referencia_oferta || '');

    // Registro en la hoja
    hoja_().appendRow([
      Utilities.formatDate(fecha, ZONA, 'dd/MM/yyyy HH:mm'), nombre, f.email || '',
      (f.prefijo || '') + ' ' + (f.whatsapp || ''), f.pais || '', f.puesto || '', referencia,
      f.analisis_puntuacion || '', f.analisis_nivel || '', f.analisis_recomendacion || '',
      carpeta.getUrl(), cv, video, roleplay, 'Pendiente de revisar'
    ]);

    // Aviso por email
    const asunto = 'Candidatura · ' + (f.puesto || '') + ' · ' + nombre + ' · Nota ' + (f.analisis_puntuacion || '-') + ' · ' + (f.analisis_nivel || '');
    const filas = Object.keys(f)
      .filter(function (k) { return k.indexOf('analisis_') !== 0 && f[k] !== ''; })
      .map(function (k) {
        return '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee;color:#777;white-space:nowrap;vertical-align:top">' + k.replace(/_/g, ' ') +
          '</td><td style="padding:6px 10px;border-bottom:1px solid #eee">' + esc_(f[k]).replace(/\n/g, '<br>') + '</td></tr>';
      }).join('');
    const enlace = function (t, u) { return u ? '<a href="' + u + '" style="color:#9a7b25">' + t + '</a>' : t + ' (no enviado)'; };

    const html =
      '<div style="font-family:Arial,sans-serif;max-width:720px">' +
      '<div style="background:#060606;color:#C9A84C;padding:18px 22px;font-size:18px;letter-spacing:2px"><b style="color:#F3EEE2">CLOSER</b> SEARCH · Nueva candidatura</div>' +
      '<pre style="background:#faf7ef;border-left:4px solid #C9A84C;padding:16px;white-space:pre-wrap;font-family:Consolas,monospace;font-size:13px">' + esc_(f.analisis_informe || '') + '</pre>' +
      '<p style="font-size:15px">' + enlace('Carpeta del candidato', carpeta.getUrl()) + ' · ' + enlace('CV', cv) + ' · ' + enlace('Vídeo de presentación', video) + ' · ' + enlace('Role play', roleplay) + '</p>' +
      '<table style="border-collapse:collapse;font-size:14px;width:100%">' + filas + '</table></div>';

    MailApp.sendEmail({
      to: EMAIL_AVISO,
      subject: asunto,
      htmlBody: html,
      replyTo: f.email || EMAIL_AVISO,
      name: 'Closer Search · Candidaturas',
      attachments: adjuntos
    });

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function carpetaRaiz_() {
  // Dentro de la carpeta 06 TALENTO de Google Drive
  const talento = DriveApp.getFolderById(CARPETA_TALENTO_ID);
  const it = talento.getFoldersByName(CARPETA_RAIZ);
  return it.hasNext() ? it.next() : talento.createFolder(CARPETA_RAIZ);
}

function hoja_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('HOJA_ID');
  let ss;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Registro de candidaturas · Closer Search');
    DriveApp.getFileById(ss.getId()).moveTo(carpetaRaiz_());
    const h = ss.getSheets()[0];
    h.setName('Candidaturas');
    h.appendRow(['Fecha', 'Nombre', 'Email', 'WhatsApp', 'País', 'Puesto', 'Oferta', 'Nota', 'Nivel', 'Recomendación',
      'Carpeta', 'CV', 'Vídeo', 'Role play', 'Estado']);
    h.getRange(1, 1, 1, 15).setFontWeight('bold').setBackground('#060606').setFontColor('#C9A84C');
    h.setFrozenRows(1);
    props.setProperty('HOJA_ID', ss.getId());
  }
  return ss.getSheets()[0];
}

function etiqueta_(campo) {
  return { cv: 'CV', video_archivo: 'Vídeo', roleplay_archivo: 'Role play' }[campo] || campo;
}

function esc_(t) {
  return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Ejecuta esta función una vez desde el editor para dar los permisos y crear la carpeta y la hoja. */
function prepararTodo() {
  carpetaRaiz_();
  hoja_();
}
