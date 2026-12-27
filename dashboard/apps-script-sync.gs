/**
 * CosCor — Sync Meta Ads + Kommo CRM + Google Analytics (GA4) into this Sheet,
 * diario, y recibe por webhook cada conversión de la web (WhatsApp/email/
 * formularios de coscor.life).
 *
 * SETUP (hacer una sola vez):
 * 1. En este Sheet: Extensiones > Apps Script.
 * 2. Borrar el contenido de Code.gs y pegar este archivo completo.
 * 3. Ir a "Configuración del proyecto" (ícono de engranaje, panel izquierdo) >
 *    "Propiedades del script" > agregar estas propiedades:
 *      META_ACCESS_TOKEN     -> el token de Meta
 *      META_AD_ACCOUNT_ID    -> act_2636529573412003
 *      KOMMO_SUBDOMAIN       -> infocoscorlife.kommo.com
 *      KOMMO_ACCESS_TOKEN    -> el token de Kommo
 *      GA4_PROPERTY_ID       -> el ID numérico de la propiedad GA4 de coscor.life
 *                               (Google Analytics > Administrar > Configuración
 *                               de la propiedad > "ID de la propiedad" — NO es el
 *                               G-XXXX, es un número, ej. 123456789). La cuenta de
 *                               Google que corre este script necesita acceso de
 *                               Viewer a esa propiedad (Administrar > Acceso a la
 *                               propiedad).
 * 4. En el editor, panel izquierdo "Servicios" (ícono +) > agregar "Analytics
 *    Data API" (deja el identificador "AnalyticsData"). Si pide habilitarla
 *    también en el proyecto de Google Cloud, seguir el link que da y habilitarla
 *    ahí también.
 * 5. En el editor, seleccionar la función "setup" en el dropdown de arriba y
 *    apretar "Ejecutar". Va a pedir autorización (Google avisa que es un script
 *    no verificado — es normal para scripts propios, click en "Avanzado" >
 *    "Ir a [nombre del proyecto] (no seguro)" > Permitir).
 *    Esto corre la primera sincronización Y deja instalado el disparador diario.
 * 6. Para recibir las conversiones de la web: Implementar > Nueva implementación >
 *    tipo "Aplicación web" > Ejecutar como: Yo > Quién tiene acceso: Cualquier
 *    usuario > Implementar > Autorizar > copiar la URL (termina en /exec).
 *    En Netlify (proyecto coscor): Project configuration > Notifications >
 *    Emails and webhooks > Form submission notifications > Add notification >
 *    Outgoing webhook > Event: New form submission > URL: la URL de arriba >
 *    Form: Any form > Save.
 * 7. Listo. Todos los días a la hora elegida (ver DAILY_HOUR abajo) Kommo/Meta/GA4
 *    se actualizan solos, y cada conversión de la web llega apenas pasa. Para
 *    forzar una actualización manual, ejecutar "syncAll".
 */

const DAILY_HOUR = 8; // hora (0-23, horario de Argentina) a la que corre la sincronización diaria

const PIPELINE_ID = 13684663;
const WON_ID = 142;
const LOST_ID = 143;
const QUALIFIED_IDS = [105609867, 109532768, 105671691, 105671695, WON_ID]; // visita-reunion, reunion realizada, 2da reunion, negociacion, + ganados
const EXCLUDE_TAGS = ['Difusión', 'Follow-up 1', 'JN', 'WA', 'Interes Futuro', 'Apta Credito', 'Presu menos 300', 'Barrio Cerrado', 'Inmobiliaria'];
const TAG_ALIASES = { 'Difusion Misiones': 'Misiones' };
const ADSET_TO_DEV = { 'FAMILIA_CH': 'Chubut', 'FAMILIA_SI': 'Simón Iriondo', 'FAMILIA_MIS': 'Misiones' };
// Meta no deja pedir insights de más de 37 meses atrás (error #3018) — 36 es el máximo
// histórico posible, calculado siempre relativo a "hoy" para que nunca se pase del límite
// (a diferencia de una fecha fija, que eventualmente lo superaría con el paso del tiempo).
const META_MONTHS_BACK = 36;
// Analogía con META_MONTHS_BACK: GA4 Data API no tiene el límite de 37 meses de Meta, pero
// las métricas agregadas estándar (sessions, pageviews, etc. -- a diferencia de exploraciones
// a nivel de usuario/evento) no están sujetas al período de retención de datos configurado en
// la propiedad, así que 24 meses es un margen cómodo sin motivo para acotarlo más.
const GA4_MONTHS_BACK = 24;

function props() { return PropertiesService.getScriptProperties(); }

// Reintenta un UrlFetchApp.fetch() ante fallos transitorios -- ej. "Address unavailable"
// (un hiccup momentáneo de conexión de Google hacia el servidor de destino, no un error de
// nuestro código ni de los datos) o un 429/5xx de la API. Sin esto, cualquier request de las
// ~decenas que hace un sync se cortaba y tiraba abajo syncAll() entero para ese día (visto en
// vivo el 3/9: "Exception: Address unavailable" en pleno fetchContactsById). El sheet no se
// pierde en ese caso -- sheet.clear() corre recién al final, después de todos los fetches -- pero
// el sync de ese día directamente no llegaba a correr. Reintenta con backoff (1s, 2s, 4s) antes
// de rendirse y dejar que la excepción se propague (así una falla real y persistente sigue
// avisando por mail, como siempre hace Apps Script con un trigger que tira excepción).
function fetchWithRetry(url, options) {
  const MAX_ATTEMPTS = 4;
  let lastError;
  for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
    try {
      const resp = options ? UrlFetchApp.fetch(url, options) : UrlFetchApp.fetch(url);
      const code = resp.getResponseCode();
      // Un 429/5xx solo llega hasta acá si el caller pidió muteHttpExceptions:true (si no,
      // UrlFetchApp ya tiró la excepción que atajamos abajo) -- son errores transitorios de la
      // API, vale la pena reintentar en vez de devolver la respuesta de error tal cual.
      if (code === 429 || code >= 500) {
        lastError = new Error(`HTTP ${code} de ${url.split('?')[0]}`);
      } else {
        return resp;
      }
    } catch (e) {
      lastError = e;
    }
    if (attempt < MAX_ATTEMPTS) Utilities.sleep(1000 * Math.pow(2, attempt - 1)); // 1s, 2s, 4s
  }
  throw lastError;
}

function setup() {
  syncAll();
  installDailyTrigger();
}

function installDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'syncAll') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncAll')
    .timeBased()
    .atHour(DAILY_HOUR)
    .everyDays(1)
    .inTimezone('America/Argentina/Buenos_Aires')
    .create();
}

function syncAll() {
  syncKommoLeads();
  syncMetaDaily();
  syncWebAnalytics();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meta = ss.getSheetByName('Meta') || ss.insertSheet('Meta');
  meta.getRange('A1').setValue('Última actualización');
  meta.getRange('A2').setValue(new Date());
}

function canonicalTag(t) { return TAG_ALIASES[t] || t; }

// --- DEBUG: pega el ID de un lead que en Kommo muestre "Información rastreada"
// (lo ves en la URL cuando abrís ese lead, ej. .../leads/detail/1243840) y corré esta
// función una vez desde el editor. Mirá el resultado en Ver > Registros (o Ctrl+Enter).
// Pegame acá lo que imprima para que ajuste extractCustomField con el campo real.
function debugLead() {
  const LEAD_ID = 22689017;
  const subdomain = props().getProperty('KOMMO_SUBDOMAIN');
  const token = props().getProperty('KOMMO_ACCESS_TOKEN');
  const headers = { Authorization: 'Bearer ' + token };
  const resp = fetchWithRetry(
    `https://${subdomain}/api/v4/leads/${LEAD_ID}?with=source_id,catalog_elements`,
    { headers, muteHttpExceptions: true });
  Logger.log('HTTP ' + resp.getResponseCode());
  Logger.log(resp.getContentText());
}

// --- DEBUG: "Casa Visitada" (2444391) y "Fecha Visita" (576940) salieron vacíos en TODOS
// los leads (incluso en uno "Logrado con éxito"), a pesar de que el usuario confirmó esos IDs
// como correctos. Esta función imprime:
// 1) el custom_fields_values completo del lead (con field_id de cada uno, para ver si 2444391/
//    576940 aparecen ahí con o sin valor).
// 2) lo mismo para cada CONTACTO vinculado al lead — por si esos 2 campos viven en el contacto
//    y no en el lead (posible explicación de por qué nunca aparecen del lado del lead).
// Correr una vez desde el editor y pegarme el resultado (Ver > Registros o Ctrl+Enter).
function debugCustomFields() {
  const LEAD_ID = 6441028; // el usuario confirmó que este lead SÍ tiene Casa Visitada / Fecha Visita cargadas
  const subdomain = props().getProperty('KOMMO_SUBDOMAIN');
  const token = props().getProperty('KOMMO_ACCESS_TOKEN');
  const headers = { Authorization: 'Bearer ' + token };

  const resp = fetchWithRetry(
    `https://${subdomain}/api/v4/leads/${LEAD_ID}?with=contacts`,
    { headers, muteHttpExceptions: true });
  Logger.log('HTTP lead: ' + resp.getResponseCode());
  const lead = JSON.parse(resp.getContentText());
  Logger.log('--- LEAD custom_fields_values ---');
  Logger.log(JSON.stringify(lead.custom_fields_values, null, 2));

  const contacts = (lead._embedded && lead._embedded.contacts) || [];
  Logger.log(`--- ${contacts.length} contacto(s) vinculado(s) ---`);
  for (const c of contacts) {
    const cResp = fetchWithRetry(
      `https://${subdomain}/api/v4/contacts/${c.id}`,
      { headers, muteHttpExceptions: true });
    Logger.log(`HTTP contacto ${c.id}: ` + cResp.getResponseCode());
    const contact = JSON.parse(cResp.getContentText());
    Logger.log(`--- CONTACTO ${c.id} custom_fields_values ---`);
    Logger.log(JSON.stringify(contact.custom_fields_values, null, 2));
  }
}

// --- DEBUG: confirmar qué action_type de Meta corresponde a "Conversaciones por mensajes
// iniciados" (la métrica que se ve en Meta Ads Manager). Trae los últimos 7 días de la campaña
// WHATSAPP con TODOS los action_type que devuelve Meta (no solo los que usa el dashboard) y
// suma cada uno por separado. Correr una vez, mirar el log, y comparar la suma de
// "onsite_conversion.messaging_conversation_started_7d" (la que ahora usa el dashboard) contra
// lo que Meta Ads Manager muestra como "Conversaciones por mensajes iniciados" para la campaña
// WHATSAPP en los últimos 7 días -- si no coincide, pegarme el log completo para ajustar la
// clave correcta en syncMetaDaily().
function debugMetaActions() {
  const token = props().getProperty('META_ACCESS_TOKEN');
  const adAccount = props().getProperty('META_AD_ACCOUNT_ID');
  const until = new Date();
  const since = new Date();
  since.setDate(since.getDate() - 7);
  const fmt = d => Utilities.formatDate(d, 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
  const filtering = JSON.stringify([{ field: 'campaign.name', operator: 'CONTAIN', value: 'WHATSAPP' }]);
  const url = `https://graph.facebook.com/v19.0/${adAccount}/insights` +
    `?level=adset&time_range=${encodeURIComponent(JSON.stringify({ since: fmt(since), until: fmt(until) }))}` +
    `&filtering=${encodeURIComponent(filtering)}` +
    `&fields=campaign_name,adset_name,spend,actions&limit=100&access_token=${encodeURIComponent(token)}`;
  const resp = JSON.parse(fetchWithRetry(url).getContentText());
  const data = resp.data || [];
  Logger.log(`--- últimos 7 días, campaña WHATSAPP, ${data.length} fila(s) (1 por conjunto de anuncios) ---`);
  const totals = {};
  for (const r of data) {
    Logger.log(`${r.adset_name}: ${JSON.stringify(r.actions)}`);
    (r.actions || []).forEach(a => { totals[a.action_type] = (totals[a.action_type] || 0) + parseFloat(a.value); });
  }
  Logger.log('--- TOTALES por action_type (últimos 7 días, toda la campaña WHATSAPP) ---');
  Logger.log(JSON.stringify(totals, null, 2));
}

// --- DEBUG: el 23/9 el usuario vio un -80% de leads en "últimos 7 días" y "ayer" en 0 -- Meta
// (gasto e inicios de conversación de WhatsApp) siguió normal esos mismos días, así que la caída
// es rara. syncKommoLeads() re-trae TODOS los leads de Kommo cada vez (sin filtrar por fecha), así
// que si Kommo mismo devuelve pocos leads recientes en esa pasada completa, el Sheet lo refleja
// tal cual -- no hay forma de que el sync "pierda" leads recientes sin perder también los viejos.
// Esta función pide DIRECTO a Kommo (filter[created_at][from/to], sin pasar por el resto del
// sync) los leads de los últimos 7 días y los cuenta por día. Correr desde el editor y comparar:
// 1) el total y el conteo por día de acá contra Kommo mismo (Leads > filtrar por fecha de
//    creación, en la web) -- si no coincide, avisame el número real de Kommo.
// 2) contra la pestaña "Leads" de este Sheet, filtrando por fecha -- si SÍ coincide con Kommo
//    pero no con lo que esperabas ver, el problema está del lado de Kommo (o de cómo se están
//    generando los leads ahí), no en este sync ni en el dashboard.
function debugRecentLeads() {
  const subdomain = props().getProperty('KOMMO_SUBDOMAIN');
  const token = props().getProperty('KOMMO_ACCESS_TOKEN');
  const headers = { Authorization: 'Bearer ' + token };
  const now = Math.floor(Date.now() / 1000);
  const sevenDaysAgo = now - 7 * 86400;
  const byDay = {};
  const ids = [];
  let page = 1;
  while (true) {
    const resp = fetchWithRetry(
      `https://${subdomain}/api/v4/leads?filter[created_at][from]=${sevenDaysAgo}&filter[created_at][to]=${now}&limit=250&page=${page}`,
      { headers, muteHttpExceptions: true });
    if (resp.getResponseCode() === 204) break;
    const data = JSON.parse(resp.getContentText());
    const leads = (data._embedded && data._embedded.leads) || [];
    if (!leads.length) break;
    for (const l of leads) {
      const day = Utilities.formatDate(new Date(l.created_at * 1000), 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
      byDay[day] = (byDay[day] || 0) + 1;
      ids.push(l.id);
    }
    if (!data._links || !data._links.next) break;
    page++;
  }
  Logger.log(`--- ${ids.length} lead(s) en Kommo con created_at en los últimos 7 días (filtro directo de la API, sin pasar por syncKommoLeads) ---`);
  Logger.log(JSON.stringify(byDay, null, 2));
  Logger.log('--- IDs (para buscarlos en Kommo o en la pestaña Leads de este Sheet) ---');
  Logger.log(JSON.stringify(ids));
}

// --- DEBUG: el 6/10 el usuario reportó 61 leads en Kommo vs 51 en el dashboard para el 29/9-5/10.
// Noté que el Sheet actual no tiene NINGÚN lead con created_at en 2-5/10, aunque el total de leads
// del Sheet creció +11/+7/+8 esos mismos días de sync -- es decir, están entrando leads nuevos pero
// con fecha vieja, o estos leads todavía no son "Lead" formal. La hipótesis: esos leads están en la
// cola "Leads entrantes" / "No distribuidos" (Unsorted) que se ve como columna aparte en Kommo y que
// GET /api/v4/leads (lo que usa syncKommoLeads) probablemente NO devuelve -- Kommo los expone recién
// cuando se "aceptan"/convierten en Lead formal, con fecha de creación de ESE momento (no de cuando
// llegó el mensaje de WhatsApp). Esta función pide DIRECTO los "unsorted" (incoming leads) de Kommo
// para ver si están ahí y cuántos hay. Correr desde el editor y pegarme el resultado completo.
function debugUnsortedLeads() {
  const subdomain = props().getProperty('KOMMO_SUBDOMAIN');
  const token = props().getProperty('KOMMO_ACCESS_TOKEN');
  const headers = { Authorization: 'Bearer ' + token };
  let page = 1;
  let total = 0;
  while (true) {
    const resp = fetchWithRetry(
      `https://${subdomain}/api/v4/leads/unsorted?limit=50&page=${page}`,
      { headers, muteHttpExceptions: true });
    Logger.log(`HTTP página ${page}: ` + resp.getResponseCode());
    if (resp.getResponseCode() === 204 || resp.getResponseCode() >= 400) {
      if (page === 1) Logger.log(resp.getContentText());
      break;
    }
    const data = JSON.parse(resp.getContentText());
    const items = (data._embedded && data._embedded.unsorted) || [];
    if (!items.length) break;
    total += items.length;
    Logger.log(`--- página ${page}: ${items.length} unsorted ---`);
    for (const u of items) {
      const created = u.created_at ? Utilities.formatDate(new Date(u.created_at * 1000), 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd HH:mm') : '?';
      const leadId = u.lead_id || (u._embedded && u._embedded.leads && u._embedded.leads[0] && u._embedded.leads[0].id) || '?';
      Logger.log(`uid=${u.uid} category=${u.category} created_at=${created} lead_id=${leadId} source_name=${u.source_name || ''}`);
    }
    if (!data._links || !data._links.next) break;
    page++;
    if (page > 20) { Logger.log('(corto en 20 páginas / 1000 items para no hacer esto eterno)'); break; }
  }
  Logger.log(`--- TOTAL unsorted encontrados: ${total} ---`);
}

// Busca en custom_fields_values del lead un campo cuyo nombre o código contenga alguno de
// los patrones dados (comparación insensible a mayúsculas/espacios/guiones), y devuelve su
// primer valor. Kommo suele guardar los UTM de un lead (los que trajo el clic del anuncio)
// como campos personalizados llamados "UTM Campaign" / "UTM Content" (o utm_campaign /
// utm_content según cómo esté configurada la cuenta) — por eso el match es flexible.
function extractCustomField(customFields, patterns) {
  if (!customFields) return '';
  for (const f of customFields) {
    const name = String(f.field_name || '').toLowerCase().replace(/[\s_-]/g, '');
    const code = String(f.field_code || '').toLowerCase().replace(/[\s_-]/g, '');
    for (const p of patterns) {
      if (name.indexOf(p) !== -1 || code.indexOf(p) !== -1) {
        const v = f.values && f.values[0] && f.values[0].value;
        if (v) return String(v);
      }
    }
  }
  return '';
}

// IDs de campos personalizados de Kommo (Ajustes > Campos personalizados > Leads).
// A diferencia de extractCustomField (matching por nombre, flexible pero ambiguo), acá el ID
// es exacto — se pidieron directamente al usuario.
const FIELD_CASA_VISITADA = 2444391;
const FIELD_FUENTE = 578180;
const FIELD_FECHA_VISITA = 576940;
const FIELD_PHONE = 559132; // campo "Phone" del CONTACTO (visto en debugCustomFields)

// Devuelve el/los valor(es) de un campo personalizado por field_id, como string. Sirve tanto
// para campos de texto/selección simple (values[0].value) como multiselección (values.length > 1
// -> se unen con ", ", igual que se hace con los tags de desarrollo).
function extractCustomFieldById(customFields, fieldId) {
  if (!customFields) return '';
  // Number(...) por las dudas de que la API devuelva field_id como string en algún caso —
  // === estricto entre number y string nunca matchea y da falso "campo vacío".
  const f = customFields.find(cf => Number(cf.field_id) === fieldId);
  if (!f || !f.values) return '';
  return f.values
    .map(v => v.value)
    .filter(v => v !== undefined && v !== null && v !== '')
    .join(', ');
}

// Igual que extractCustomFieldById pero para campos tipo fecha: Kommo guarda esos campos como
// timestamp unix (segundos). Devuelve un objeto Date de Apps Script, o '' si no hay valor.
function extractCustomFieldDateById(customFields, fieldId) {
  if (!customFields) return '';
  const f = customFields.find(cf => Number(cf.field_id) === fieldId);
  if (!f || !f.values || !f.values[0]) return '';
  const raw = f.values[0].value;
  if (raw === undefined || raw === null || raw === '') return '';
  const n = Number(raw);
  if (!isNaN(n) && n > 1000000000) return new Date(n * 1000);
  const parsed = new Date(raw);
  return isNaN(parsed.getTime()) ? '' : parsed;
}

// El campo Phone puede traer varios números (trabajo, celular, etc.), cada uno con enum_code.
// Preferimos el marcado como celular/móvil si existe; si no, el primero que haya.
function extractPhone(customFields) {
  if (!customFields) return '';
  const f = customFields.find(cf => Number(cf.field_id) === FIELD_PHONE);
  if (!f || !f.values || !f.values.length) return '';
  const mobile = f.values.find(v => /mob|cel/i.test(v.enum_code || ''));
  return (mobile || f.values[0]).value || '';
}

// Trae custom_fields_values de varios contactos de una — Kommo permite filtrar por múltiples
// id con filter[id][]=... — en tandas (para no armar URLs demasiado largas) de a BATCH.
// Confirmado con el usuario (23/8): "Casa Visitada" y "Fecha Visita" viven en el CONTACTO
// vinculado al lead, no en el lead — por eso hace falta este segundo fetch (a diferencia de
// Fuente y los UTM, que sí están en custom_fields_values del lead).
function fetchContactsById(ids) {
  const subdomain = props().getProperty('KOMMO_SUBDOMAIN');
  const token = props().getProperty('KOMMO_ACCESS_TOKEN');
  const headers = { Authorization: 'Bearer ' + token };
  const byId = {};
  // 150 tiraba "Limit Exceeded: URLFetch URL Length" (cada filter[id][]=NNNNNNN suma ~13-22
  // caracteres a la URL) -- 50 deja margen de sobra bajo el límite de UrlFetchApp.
  const BATCH = 50;
  const idList = Array.from(ids);
  for (let i = 0; i < idList.length; i += BATCH) {
    const batch = idList.slice(i, i + BATCH);
    const filterParams = batch.map(id => `filter[id][]=${id}`).join('&');
    let page = 1;
    while (true) {
      const resp = fetchWithRetry(
        `https://${subdomain}/api/v4/contacts?${filterParams}&limit=250&page=${page}`,
        { headers, muteHttpExceptions: true });
      if (resp.getResponseCode() === 204) break;
      const data = JSON.parse(resp.getContentText());
      const contacts = (data._embedded && data._embedded.contacts) || [];
      if (!contacts.length) break;
      for (const c of contacts) byId[c.id] = { name: c.name || '', customFields: c.custom_fields_values };
      if (!data._links || !data._links.next) break;
      page++;
    }
  }
  return byId;
}

function syncKommoLeads() {
  const subdomain = props().getProperty('KOMMO_SUBDOMAIN');
  const token = props().getProperty('KOMMO_ACCESS_TOKEN');
  const headers = { Authorization: 'Bearer ' + token };

  // pipeline statuses (for names + sort order)
  const pipeline = JSON.parse(fetchWithRetry(
    `https://${subdomain}/api/v4/leads/pipelines/${PIPELINE_ID}`, { headers }).getContentText());
  const statuses = {};
  pipeline._embedded.statuses.forEach(s => { statuses[s.id] = s.name; });

  // Fase 1: traer todos los leads (con su contacto principal embebido vía with=contacts) y
  // armar filas parciales -- todavía sin casa_visitada/fecha_visita, que dependen del contacto.
  // order[id]=asc es importante: sin un orden explícito, Kommo puede devolver los leads
  // ordenados por última modificación -- en una cuenta donde el equipo de ventas está
  // constantemente tocando leads viejos (cambiando de etapa, comentando), eso reordena la lista
  // MIENTRAS se está paginando (acá son ~11 páginas de 250), y un lead recién creado -- que
  // todavía nadie tocó -- puede terminar salteado entre 2 páginas. El id de un lead no cambia
  // nunca, así que ordenar por id da una paginación estable pase lo que pase del lado de ventas
  // mientras corre el sync. Detectado el 23/9: el usuario confirmó en Kommo mismo bastantes más
  // leads recientes de los que este sync traía.
  const partial = [];
  const contactIds = new Set();
  let page = 1;
  while (true) {
    const resp = fetchWithRetry(
      `https://${subdomain}/api/v4/leads?with=contacts&limit=250&page=${page}&order[id]=asc`,
      { headers, muteHttpExceptions: true });
    if (resp.getResponseCode() === 204) break;
    const data = JSON.parse(resp.getContentText());
    const leads = (data._embedded && data._embedded.leads) || [];
    if (!leads.length) break;
    for (const l of leads) {
      const rawTags = (l._embedded && l._embedded.tags || []).map(t => t.name);
      const devTags = [...new Set(rawTags.filter(t => !EXCLUDE_TAGS.includes(t)).map(canonicalTag))];
      const utmCampaign = extractCustomField(l.custom_fields_values, ['utmcampaign']);
      const utmContent = extractCustomField(l.custom_fields_values, ['utmcontent']);
      const fuente = extractCustomFieldById(l.custom_fields_values, FIELD_FUENTE);
      const leadContacts = (l._embedded && l._embedded.contacts) || [];
      const mainContact = leadContacts.find(c => c.is_main) || leadContacts[0] || null;
      if (mainContact) contactIds.add(mainContact.id);
      partial.push({
        id: l.id, created_at: l.created_at, status_id: l.status_id,
        status_name: statuses[l.status_id] || 'Desconocido',
        devTags, price: l.price || 0, utmCampaign, utmContent, fuente,
        contactId: mainContact ? mainContact.id : null,
      });
    }
    if (!data._links || !data._links.next) break;
    page++;
  }

  // Fase 1.5: leads en la cola "Leads entrantes" (Unsorted) de Kommo -- mensajes de WhatsApp/
  // Instagram/Facebook que todavía nadie "aceptó" del lado de ventas. Kommo les asigna un lead_id
  // apenas llega el mensaje, pero GET /api/v4/leads (arriba) NO los devuelve hasta que se aceptan
  // -- y cuando se aceptan, salvo que se confirme lo contrario, probablemente queden con un
  // created_at nuevo (el de la aceptación), no el de cuando llegó el mensaje. Resultado: mientras
  // están sin aceptar, no aparecen en ningún lado de este sync, aunque Kommo (su Kanban, su conteo
  // de "N leads" filtrando por fecha) SÍ los cuenta desde que llegan. Confirmado el 6/10 con
  // debugUnsortedLeads(): esto es lo que explicaba el hueco de leads en 2-5/10 (61 en Kommo vs 51
  // en el dashboard para la misma semana). Los agregamos acá como leads "Sin clasificar" --
  // dedupeados por id contra los leads ya traídos arriba, para no duplicar una vez que se aceptan.
  const existingIds = new Set(partial.map(p => p.id));
  const seenUnsortedIds = new Set();
  const SOURCE_PREFIX_TO_FUENTE = { waba: 'WA', instagram: 'IG' };
  let unsortedPage = 1;
  while (true) {
    const resp = fetchWithRetry(
      `https://${subdomain}/api/v4/leads/unsorted?limit=250&page=${unsortedPage}`,
      { headers, muteHttpExceptions: true });
    if (resp.getResponseCode() === 204 || resp.getResponseCode() >= 400) break;
    const data = JSON.parse(resp.getContentText());
    const items = (data._embedded && data._embedded.unsorted) || [];
    if (!items.length) break;
    for (const u of items) {
      const leadId = u.lead_id || (u._embedded && u._embedded.leads && u._embedded.leads[0] && u._embedded.leads[0].id);
      if (!leadId || existingIds.has(leadId) || seenUnsortedIds.has(leadId)) continue;
      seenUnsortedIds.add(leadId);
      const prefix = String(u.source_name || '').split(':')[0];
      partial.push({
        id: leadId, created_at: u.created_at, status_id: 0,
        status_name: 'Leads entrantes',
        devTags: [], price: 0, utmCampaign: '', utmContent: '',
        fuente: SOURCE_PREFIX_TO_FUENTE[prefix] || '',
        contactId: null,
      });
    }
    if (!data._links || !data._links.next) break;
    unsortedPage++;
  }

  // Fase 2: traer los custom_fields_values de todos los contactos referenciados, de una.
  const contactFields = fetchContactsById(contactIds);

  // Fase 3: resolver casa_visitada / fecha_visita / nombre / teléfono por contacto y armar
  // las filas finales.
  const rows = partial.map(p => {
    const contact = p.contactId ? contactFields[p.contactId] : null;
    const cf = contact ? contact.customFields : null;
    const casaVisitada = extractCustomFieldById(cf, FIELD_CASA_VISITADA);
    const fechaVisita = extractCustomFieldDateById(cf, FIELD_FECHA_VISITA);
    const contactName = contact ? contact.name : '';
    const phone = extractPhone(cf);
    return [
      p.id,
      new Date(p.created_at * 1000),
      p.status_id,
      p.status_name,
      QUALIFIED_IDS.includes(p.status_id) ? 1 : 0,
      p.status_id === WON_ID ? 1 : 0,
      p.status_id === LOST_ID ? 1 : 0,
      p.devTags.join(', '),
      p.price,
      p.utmCampaign,
      p.utmContent,
      casaVisitada,
      p.fuente,
      fechaVisita,
      contactName,
      phone,
    ];
  });

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Leads') || ss.insertSheet('Leads');
  sheet.clear();
  sheet.appendRow(['id', 'created_at', 'status_id', 'status_name', 'calificado', 'ganado', 'perdido', 'desarrollos', 'price', 'utm_campaign', 'utm_content', 'casa_visitada', 'fuente', 'fecha_visita', 'contact_name', 'phone']);
  if (rows.length) sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(2, 2, Math.max(rows.length, 1), 1).setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.getRange(2, 14, Math.max(rows.length, 1), 1).setNumberFormat('yyyy-mm-dd hh:mm');
}

function syncMetaDaily() {
  const token = props().getProperty('META_ACCESS_TOKEN');
  const adAccount = props().getProperty('META_AD_ACCOUNT_ID');

  const campResp = fetchWithRetry(
    `https://graph.facebook.com/v19.0/${adAccount}/campaigns?fields=name,objective,status&limit=100&access_token=${encodeURIComponent(token)}`);
  const campaigns = JSON.parse(campResp.getContentText()).data || [];
  const objectives = {}; const statuses = {};
  campaigns.forEach(c => { objectives[c.name] = c.objective; statuses[c.name] = c.status; });

  const since = new Date();
  since.setMonth(since.getMonth() - META_MONTHS_BACK);
  const until = new Date();
  const fmt = d => Utilities.formatDate(d, 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
  const fields = 'campaign_name,adset_name,spend,impressions,reach,clicks,actions';
  let url = `https://graph.facebook.com/v19.0/${adAccount}/insights` +
    `?level=adset&time_increment=1&time_range=${encodeURIComponent(JSON.stringify({ since: fmt(since), until: fmt(until) }))}` +
    `&fields=${fields}&limit=1000&access_token=${encodeURIComponent(token)}`;

  const rows = [];
  while (url) {
    const resp = JSON.parse(fetchWithRetry(url).getContentText());
    for (const r of resp.data || []) {
      const actions = {};
      (r.actions || []).forEach(a => { actions[a.action_type] = parseFloat(a.value); });
      // "Conversaciones" = Meta "Conversaciones por mensajes iniciados". El nombre estándar de
      // Meta para esa métrica es messaging_conversation_started_7d -- se prioriza ese; si no
      // viene (cuentas viejas a veces solo tienen el genérico), cae a total_messaging_connection
      // como antes. Ver debugMetaActions() para confirmar contra lo que muestra Meta Ads Manager.
      const conversations = actions['onsite_conversion.messaging_conversation_started_7d']
        ?? actions['onsite_conversion.total_messaging_connection'] ?? 0;
      rows.push([
        r.date_start,
        r.campaign_name,
        r.adset_name,
        objectives[r.campaign_name] || '',
        statuses[r.campaign_name] || '',
        parseFloat(r.spend || 0),
        parseInt(r.impressions || 0, 10),
        parseInt(r.reach || 0, 10),
        parseInt(r.clicks || 0, 10),
        actions['link_click'] || 0,
        conversations,
        actions['post_engagement'] || 0,
      ]);
    }
    url = resp.paging && resp.paging.next;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('MetaDaily') || ss.insertSheet('MetaDaily');
  sheet.clear();
  sheet.appendRow(['date', 'campaign_name', 'adset_name', 'objective', 'status', 'spend', 'impressions', 'reach', 'clicks', 'link_clicks', 'conversations', 'post_engagement']);
  if (rows.length) sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

// ============================================================================
// Conversiones de la web (coscor.life): WhatsApp, email, formularios.
// ============================================================================
// Recibe el webhook de "New form submission" de Netlify (ver paso 6 del setup,
// arriba) por cada envío de los formularios "contacto", "inversores" y el
// formulario oculto "whatsapp" (que Analytics.astro dispara en cada clic a
// WhatsApp -- ver coscor/src/components/Analytics.astro). Una fila por
// conversión, para que build_dashboard.py arme la sección de conversiones web
// igual que ya hace con Leads/MetaDaily (datos crudos acá, todo lo derivado se
// calcula en Python).
function doPost(e) {
  const body = JSON.parse(e.postData.contents || '{}');
  // Netlify a veces manda el mismo envío dos veces (visto en vivo el 27/12: 2 filas
  // idénticas para un solo clic de WhatsApp, mismo milisegundo). body.id es el id único
  // del envío que manda Netlify -- si ya lo vimos en la última hora, lo ignoramos.
  if (body.id && yaVistoWebhook_(body.id)) return ContentService.createTextOutput('duplicado, ignorado');
  const form = body.form_name || (body.data && body.data['form-name']) || '';
  const d = body.data || {};
  const fecha = body.created_at ? new Date(body.created_at) : new Date();

  const tipo = form === 'whatsapp' ? 'WhatsApp' : form === 'inversores' ? 'Formulario inversores' : form === 'contacto' ? 'Formulario contacto' : form;
  const origenVisita = d.de_donde_vino || d.fuente || '';
  const origenPrimera = d.primera_vez_que_entro || d.primera_fuente || '';
  const recorrido = d.recorrido || d.paginas_visitadas || '';

  const row = [
    fecha,
    tipo,
    webContactosCasa_(d),
    webContactosCanal_(origenVisita),
    webContactosCampana_(origenVisita),
    origenPrimera === 'Es su primera visita' ? 'Esta misma visita' : webContactosCanal_(origenPrimera),
    d.boton || '',
    (recorrido.match(/^\d+\)/gm) || []).length || 0,
    d.dispositivo || webContactosDispositivo_(d.user_agent),
    d.nombre || '',
    d.email || '',
    d.celular || '',
    d.motivo || d.monto || '',
    d.mensaje || '',
    recorrido,
    d.pagina_donde_toco || d.pagina || '',
  ];

  const sheet = webContactosHoja_();
  sheet.appendRow(row);
  return ContentService.createTextOutput('ok');
}

// true si este id de envío de Netlify ya se procesó en la última hora (y lo marca como
// visto para la próxima vez). CacheService es compartido por todas las ejecuciones del
// script, así que funciona aunque las dos entregas del webhook lleguen en instancias
// distintas (lo normal, al ser invocaciones HTTP separadas).
function yaVistoWebhook_(id) {
  const cache = CacheService.getScriptCache();
  const clave = 'wh_' + id;
  if (cache.get(clave)) return true;
  cache.put(clave, '1', 3600); // 1 hora
  return false;
}

function webContactosHoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Contactos web') || ss.insertSheet('Contactos web');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['fecha', 'tipo', 'casa_pagina', 'canal', 'campana', 'primera_visita', 'boton', 'paginas_vistas', 'dispositivo', 'nombre', 'email', 'celular', 'motivo_monto', 'mensaje', 'recorrido', 'link_pagina']);
  }
  return sheet;
}

// "Caseros — Casa en Olivos" (WhatsApp, viene adentro de "resumen") o la casa/página del formulario.
function webContactosCasa_(d) {
  if (d.resumen) { const m = d.resumen.match(/en "([^"]+)"/); if (m) return m[1]; }
  return d.propiedad || d.pagina || '';
}
// Primera línea del texto de origen, sin la fecha ni la campaña: "Instagram · link en la bio".
function webContactosCanal_(t) {
  return String(t || '').split('\n')[0].replace(/\s*\(\d{2}\/\d{2}\/\d{4}\)\s*$/, '').replace(/ · campaña "[^"]*"/, '').trim();
}
function webContactosCampana_(t) {
  const m = String(t || '').match(/campaña "([^"]+)"/);
  return m ? m[1] : '';
}
function webContactosDispositivo_(ua) {
  return /Mobi|Android|iPhone/i.test(ua || '') ? 'Celular' : ua ? 'Computadora' : '';
}

// ============================================================================
// Analytics de la web (GA4): tiempo en sitio y páginas más visitadas.
// ============================================================================
// Requiere el Servicio avanzado "Analytics Data API" habilitado (ver paso 4 del
// setup) y la propiedad de script GA4_PROPERTY_ID. Trae datos crudos por día
// (y por página) -- build_dashboard.py calcula promedios/rankings por período,
// igual que con Leads/MetaDaily.
function syncWebAnalytics() {
  const propertyId = props().getProperty('GA4_PROPERTY_ID');
  if (!propertyId) { Logger.log('GA4_PROPERTY_ID no configurado -- salteando syncWebAnalytics()'); return; }
  const property = 'properties/' + propertyId;

  const since = new Date();
  since.setMonth(since.getMonth() - GA4_MONTHS_BACK);
  const until = new Date();
  const fmt = d => Utilities.formatDate(d, 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
  const dateRanges = [{ startDate: fmt(since), endDate: fmt(until) }];

  // Reporte 1: totales por día (para el gráfico de tendencia y el promedio de tiempo en sitio).
  const daily = ga4Report_(property, dateRanges, [{ name: 'date' }],
    [{ name: 'sessions' }, { name: 'activeUsers' }, { name: 'engagedSessions' }, { name: 'userEngagementDuration' }]);
  const dailyRows = daily.map(r => [
    ga4Fecha_(r.dims[0]),
    Number(r.mets[0]) || 0,
    Number(r.mets[1]) || 0,
    Number(r.mets[2]) || 0,
    Number(r.mets[3]) || 0,
  ]);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaDiaria = ss.getSheetByName('WebAnalyticsDaily') || ss.insertSheet('WebAnalyticsDaily');
  hojaDiaria.clear();
  hojaDiaria.appendRow(['date', 'sessions', 'active_users', 'engaged_sessions', 'user_engagement_duration']);
  if (dailyRows.length) hojaDiaria.getRange(2, 1, dailyRows.length, dailyRows[0].length).setValues(dailyRows);

  // Reporte 2: por día y página (para el ranking de páginas más visitadas por período).
  const pages = ga4Report_(property, dateRanges, [{ name: 'date' }, { name: 'pagePath' }, { name: 'pageTitle' }],
    [{ name: 'screenPageViews' }, { name: 'sessions' }, { name: 'userEngagementDuration' }]);
  const pageRows = pages.map(r => [
    ga4Fecha_(r.dims[0]),
    r.dims[1],
    r.dims[2],
    Number(r.mets[0]) || 0,
    Number(r.mets[1]) || 0,
    Number(r.mets[2]) || 0,
  ]);
  const hojaPaginas = ss.getSheetByName('WebAnalyticsPages') || ss.insertSheet('WebAnalyticsPages');
  hojaPaginas.clear();
  hojaPaginas.appendRow(['date', 'page_path', 'page_title', 'screen_page_views', 'sessions', 'user_engagement_duration']);
  if (pageRows.length) hojaPaginas.getRange(2, 1, pageRows.length, pageRows[0].length).setValues(pageRows);
}

// Pide un reporte a la Analytics Data API (Servicio avanzado "AnalyticsData") y devuelve las
// filas ya separadas en { dims: [...], mets: [...] } -- paginando de a 100.000 filas (el límite
// de la API) por si algún día hace falta.
function ga4Report_(property, dateRanges, dimensions, metrics) {
  const rows = [];
  let offset = 0;
  const limit = 100000;
  while (true) {
    const resp = AnalyticsData.Properties.runReport({ dateRanges, dimensions, metrics, limit, offset }, property);
    const batch = resp.rows || [];
    for (const r of batch) {
      rows.push({
        dims: (r.dimensionValues || []).map(v => v.value),
        mets: (r.metricValues || []).map(v => v.value),
      });
    }
    if (batch.length < limit) break;
    offset += limit;
  }
  return rows;
}

// GA4 devuelve la dimensión "date" como "YYYYMMDD" (string) -- la convertimos a Date.
function ga4Fecha_(yyyymmdd) {
  const s = String(yyyymmdd || '');
  if (!/^\d{8}$/.test(s)) return '';
  return new Date(Number(s.slice(0, 4)), Number(s.slice(4, 6)) - 1, Number(s.slice(6, 8)));
}
