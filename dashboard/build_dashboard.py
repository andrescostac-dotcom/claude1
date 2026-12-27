import json, os, datetime, calendar
import openpyxl

BASE = os.path.dirname(os.path.abspath(__file__))
XLSX_PATH = os.path.join(BASE, "claude_dashboard.xlsx")

WON_ID, LOST_ID = 142, 143
QUALIFIED_IDS = [105609867, 109532768, 105671691, 105671695, WON_ID]  # visita-reunion, reunion realizada, 2da reunion, negociacion, + ganados
# "Visita calificada" (definido con el usuario, 22/8): un sub-conjunto más estricto de
# QUALIFIED_IDS — solo las etapas avanzadas, sin contar la primera visita/reunión.
QUALIFIED_VISIT_IDS = [105671691, 105671695, WON_ID]  # 2da reunion, negociacion, + ganados

ADSET_TO_DEV = {"FAMILIA_CH": "Chubut", "FAMILIA_SI": "Simón Iriondo", "FAMILIA_MIS": "Misiones",
                "FAMILIA_3FEB": "3 de Febrero Lomas"}

# Confirmado con el usuario (22/8): el UTM Content que guarda Kommo no es el mismo string que
# el nombre del adset en Meta, pero corresponde 1 a 1 (o varias variantes de creatividad -> 1
# adset). Mapeo manual para poder cruzar leads/visitas con el gasto real de ese adset.
# "{{adset.name}}" queda deliberadamente afuera: es un parámetro UTM mal configurado en Meta
# Ads Manager (el macro no se resolvió), no hay forma de saber a qué adset correspondía.
UTM_CONTENT_TO_ADSET = {
    "Chubut": "FAMILIA_CH",
    "Chubut_REEL": "FAMILIA_CH",
    "Simon de Iriondo": "FAMILIA_SI",
    "Simon de Iriondo_REEL": "FAMILIA_SI",
    "REEL_MISIONES": "FAMILIA_MIS",
    "REEL_MISIONES_2": "FAMILIA_MIS",
    "FAMILIA": "Prueba: FAMILIA",
    "3 de Febrero_corto": "FAMILIA_3FEB",
}
TAG_ALIASES = {"Difusion Misiones": "Misiones"}
EXCLUDE_TAGS = ["Difusión", "Follow-up 1", "JN", "WA", "Interes Futuro", "Apta Credito",
                "Presu menos 300", "Barrio Cerrado", "Inmobiliaria"]

# Para armar el link "Ver en Kommo" desde el calendario de visitas. No es un secreto (aparece
# en cualquier URL de Kommo de esta cuenta) -- solo lleva a la pantalla de login si quien mira
# el dashboard no tiene sesión abierta en Kommo.
KOMMO_SUBDOMAIN = "infocoscorlife.kommo.com"

RESULT_LABEL = {
    "OUTCOME_LEADS": "Conversaciones de WhatsApp",
    "OUTCOME_AWARENESS": "Alcance",
    "OUTCOME_TRAFFIC": "Clics al enlace",
    "OUTCOME_ENGAGEMENT": "Interacciones",
}
RESULT_FIELD = {
    "OUTCOME_LEADS": "conversations",
    "OUTCOME_AWARENESS": "reach",
    "OUTCOME_TRAFFIC": "link_clicks",
    "OUTCOME_ENGAGEMENT": "post_engagement",
}

# Curated funnel order (Kommo doesn't expose "sort" through the Sheet sync yet,
# so this is inferred from the pipeline stage names / the qualified-stage sequence
# already encoded in QUALIFIED_IDS). Anything not listed here is appended at the end
# in first-seen order, so a future/renamed status never disappears from the funnel.
STATUS_ORDER_HINT = [
    105609855,  # Contacto inicial
    105609863,  # potenciales
    105609859,  # Follow UP
    105609867,  # visita-reunion
    109532768,  # reunion realizada
    105671691,  # 2da reunion
    105671695,  # negociacion
]

wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)

# ---- Leads ----
# Lookup por nombre de columna (no por posición) para que agregar/reordenar columnas en el
# Sheet (p.ej. utm_campaign / utm_content) no rompa el parser.
ws = wb["Leads"]
rows = list(ws.iter_rows(values_only=True))
header, lead_rows = rows[0], [r for r in rows[1:] if r[0] is not None]
col = {name: i for i, name in enumerate(header)}


def get(r, name, default=None):
    i = col.get(name)
    return r[i] if i is not None and i < len(r) else default


leads_out = []
statuses = {}
first_seen_status_order = []
for r in lead_rows:
    lid = get(r, "id")
    created_at = get(r, "created_at")
    status_id = int(get(r, "status_id"))
    status_name = get(r, "status_name")
    desarrollos = get(r, "desarrollos")
    price = get(r, "price")
    utm_campaign = (get(r, "utm_campaign") or "").strip()
    utm_content = (get(r, "utm_content") or "").strip()
    casa_visitada = (get(r, "casa_visitada") or "").strip()
    fuente = (get(r, "fuente") or "").strip()
    fecha_visita = get(r, "fecha_visita")
    # Cuando un contacto de Kommo no tiene nombre cargado, el "nombre" que devuelve la API es
    # directamente su teléfono como texto -- Sheets lo auto-detecta como número y pierde el
    # formato (openpyxl lo devuelve como float, ej. 5491122864999.0). str(int(...)) lo deja
    # como un número entero legible en vez de "5491122864999.0".
    raw_name = get(r, "contact_name")
    contact_name = str(int(raw_name)) if isinstance(raw_name, float) else str(raw_name or "").strip()
    phone = str(get(r, "phone") or "").strip()
    if status_id not in statuses:
        statuses[status_id] = status_name
        first_seen_status_order.append(status_id)
    if isinstance(created_at, datetime.datetime):
        created_epoch = calendar.timegm(created_at.timetuple())
    else:
        created_epoch = None
    if isinstance(fecha_visita, datetime.datetime):
        fecha_visita_epoch = calendar.timegm(fecha_visita.timetuple())
    else:
        fecha_visita_epoch = None
    tags = [t.strip() for t in desarrollos.split(",")] if desarrollos else []
    leads_out.append({
        "id": int(lid),
        "status_id": status_id,
        "price": price or 0,
        "created_at": created_epoch,
        "tags": tags,
        "utm_campaign": utm_campaign,
        "utm_content": utm_content,
        "casa_visitada": casa_visitada,
        "fuente": fuente,
        "fecha_visita": fecha_visita_epoch,
        "contact_name": contact_name,
        "phone": phone,
    })

status_order = {}
for i, sid in enumerate(STATUS_ORDER_HINT):
    status_order[sid] = i
next_i = len(STATUS_ORDER_HINT)
for sid in first_seen_status_order:
    if sid not in status_order:
        status_order[sid] = next_i
        next_i += 1

# ---- MetaDaily ----
ws2 = wb["MetaDaily"]
rows2 = list(ws2.iter_rows(values_only=True))
h2, meta_rows = rows2[0], [r for r in rows2[1:] if r[0] is not None]

meta_daily = []
campaign_objectives = {}
campaign_status = {}
for r in meta_rows:
    (date, campaign_name, adset_name, objective, status, spend, impressions,
     reach, clicks, link_clicks, conversations, post_engagement) = r
    date_str = date.strftime("%Y-%m-%d") if isinstance(date, datetime.datetime) else str(date)
    campaign_objectives.setdefault(campaign_name, objective)
    campaign_status[campaign_name] = status  # last-seen status (most recent day) wins
    meta_daily.append({
        "date": date_str,
        "campaign_name": campaign_name,
        "adset_name": adset_name,
        "spend": float(spend or 0),
        "impressions": int(impressions or 0),
        "reach": int(reach or 0),
        "clicks": int(clicks or 0),
        "link_clicks": float(link_clicks or 0),
        "conversations": float(conversations or 0),
        "leads_meta": 0,
        "post_engagement": float(post_engagement or 0),
    })

# ---- Contactos web (conversiones de coscor.life: WhatsApp, formularios) ----
# Pestaña opcional -- puede no existir todavía (si el webhook de Netlify no se desplegó) o venir
# vacía. También puede traer filas en blanco (duplicados del webhook que se limpiaron a mano en
# la planilla, ver apps-script-sync.gs) -- se descartan por `fecha is None`.
web_contacts_out = []
if "Contactos web" in wb.sheetnames:
    wsc = wb["Contactos web"]
    rowsc = list(wsc.iter_rows(values_only=True))
    if rowsc:
        hc = rowsc[0]
        colc = {name: i for i, name in enumerate(hc)}

        def getc(r, name, default=None):
            i = colc.get(name)
            return r[i] if i is not None and i < len(r) else default

        for r in rowsc[1:]:
            fecha = getc(r, "fecha")
            if not isinstance(fecha, datetime.datetime):
                continue
            paginas_vistas = getc(r, "paginas_vistas")
            web_contacts_out.append({
                "fecha": calendar.timegm(fecha.timetuple()),
                "tipo": str(getc(r, "tipo") or ""),
                "casa_pagina": str(getc(r, "casa_pagina") or ""),
                "canal": str(getc(r, "canal") or ""),
                "primera_visita": str(getc(r, "primera_visita") or ""),
                "paginas_vistas": int(paginas_vistas) if isinstance(paginas_vistas, (int, float)) else None,
                "dispositivo": str(getc(r, "dispositivo") or ""),
                "nombre": str(getc(r, "nombre") or ""),
                "email": str(getc(r, "email") or ""),
                "celular": str(getc(r, "celular") or ""),
                "motivo_monto": str(getc(r, "motivo_monto") or ""),
                "mensaje": str(getc(r, "mensaje") or ""),
                "link_pagina": str(getc(r, "link_pagina") or ""),
            })

# ---- WebAnalyticsDaily / WebAnalyticsPages (GA4: tiempo en sitio, páginas más visitadas) ----
# Mismas 2 pestañas opcionales -- pueden no existir todavía si GA4_PROPERTY_ID no está
# configurado en el Apps Script (syncWebAnalytics() se salta sola en ese caso).
web_analytics_daily_out = []
if "WebAnalyticsDaily" in wb.sheetnames:
    wsd = wb["WebAnalyticsDaily"]
    rowsd = list(wsd.iter_rows(values_only=True))
    for r in rowsd[1:] if rowsd else []:
        date = r[0] if len(r) > 0 else None
        if not isinstance(date, datetime.datetime):
            continue
        web_analytics_daily_out.append({
            "date": date.strftime("%Y-%m-%d"),
            "sessions": float(r[1] or 0),
            "active_users": float(r[2] or 0),
            "engaged_sessions": float(r[3] or 0),
            "user_engagement_duration": float(r[4] or 0),
        })

# "- CosCor" (y variantes con guion largo) al final del page_title de GA4 -- se recorta para
# mostrar un nombre más limpio en la tabla de páginas más vistadas.
_TITLE_SUFFIX_RE = __import__("re").compile(r"\s*[-–—]\s*CosCor\s*$")


def clean_page_title(title):
    return _TITLE_SUFFIX_RE.sub("", title or "").strip()


# Páginas 404 reales del histórico de GA4 (de antes de la migración a Astro, o links rotos
# compartidos) -- confirmado en la planilla real: "Page Not Found - CosCor" (inglés, el título
# que usaba el sitio viejo en Framer) y "Página no encontrada · CosCor" (español, variante
# puntual). Se descartan acá, antes de armar page_title/page_path, para que no aparezcan ni en
# "Páginas más vistas" ni en "Conversión por casa" (que se arman a partir de esta misma lista).
_NOT_FOUND_RE = __import__("re").compile(r"page\s*not\s*found|p[aá]gina\s*no\s*encontrada", __import__("re").I)


def is_not_found_title(title):
    return bool(_NOT_FOUND_RE.search(title or ""))


web_analytics_pages_out = []
if "WebAnalyticsPages" in wb.sheetnames:
    wsp = wb["WebAnalyticsPages"]
    rowsp = list(wsp.iter_rows(values_only=True))
    for r in rowsp[1:] if rowsp else []:
        date = r[0] if len(r) > 0 else None
        if not isinstance(date, datetime.datetime):
            continue
        if is_not_found_title(r[2] if len(r) > 2 else None):
            continue
        web_analytics_pages_out.append({
            "date": date.strftime("%Y-%m-%d"),
            "page_path": str(r[1] or ""),
            "page_title": clean_page_title(r[2]),
            "screen_page_views": float(r[3] or 0),
            "sessions": float(r[4] or 0),
            "user_engagement_duration": float(r[5] or 0),
        })

# ---- "Meta" tab: last sync timestamp ----
ws3 = wb["Meta"]
last_sync_raw = ws3["A2"].value
if isinstance(last_sync_raw, datetime.datetime):
    generated_at = last_sync_raw.isoformat() + "Z"
else:
    generated_at = datetime.datetime.now(datetime.timezone.utc).isoformat().replace("+00:00", "Z")

d = {"generated_at": generated_at}

payload = {
    "generated_at": d["generated_at"],
    "statuses": {str(k): v for k, v in statuses.items()},
    "status_order": {str(k): v for k, v in status_order.items()},
    "leads": leads_out,
    "meta_daily": meta_daily,
    "campaign_objectives": campaign_objectives,
    "campaign_status": campaign_status,
    "won_id": WON_ID,
    "lost_id": LOST_ID,
    "qualified_ids": QUALIFIED_IDS,
    "qualified_visit_ids": QUALIFIED_VISIT_IDS,
    "adset_to_dev": ADSET_TO_DEV,
    "utm_content_to_adset": UTM_CONTENT_TO_ADSET,
    "kommo_subdomain": KOMMO_SUBDOMAIN,
    "tag_aliases": TAG_ALIASES,
    "exclude_tags": EXCLUDE_TAGS,
    "result_label": RESULT_LABEL,
    "result_field": RESULT_FIELD,
    "web_contacts": web_contacts_out,
    "web_analytics_daily": web_analytics_daily_out,
    "web_analytics_pages": web_analytics_pages_out,
}

print(f"OK: {len(leads_out)} leads, {len(meta_daily)} filas de meta, "
      f"{len(web_contacts_out)} conversiones web, {len(web_analytics_daily_out)} días de analytics, "
      f"generated_at={d['generated_at']}")


data_json = json.dumps(payload, ensure_ascii=False)

gen_utc = datetime.datetime.fromisoformat(d["generated_at"].replace("Z", "+00:00"))
gen_local = gen_utc - datetime.timedelta(hours=3)
MESES = ["enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre"]
fecha_str = f"{gen_local.day} de {MESES[gen_local.month-1]} de {gen_local.year}, {gen_local.hour:02d}:{gen_local.minute:02d} hs (ARG)"

CSS = r"""
:root {
  --bg: #F0EEE6;
  --surface: #FFFFFF;
  --surface-2: #E9E5DA;
  --ink: #1B1812;
  --ink-muted: #6E6858;
  --border: #DED9C9;
  --accent-teal: #24A965;
  --accent-blue: #154AA0;
  --good: #B98A2E;
  --critical: #B23B34;
  --funnel-0: #6CD79D; --funnel-1: #5AC68D; --funnel-2: #48B57D; --funnel-3: #34A46E;
  --funnel-4: #1C945F; --funnel-5: #138252; --funnel-6: #0B7146; --funnel-7: #03603B; --funnel-8: #00502F;
  --shadow: 0 1px 2px rgba(27,24,18,0.06), 0 8px 24px -12px rgba(27,24,18,0.18);
}
@media (prefers-color-scheme: dark) {
  :root:not([data-theme="light"]) {
    --bg: #15130F; --surface: #1E1B16; --surface-2: #262219; --ink: #F3EFE6; --ink-muted: #A39C8C;
    --border: #332E24; --accent-teal: #1EA662; --accent-blue: #3065BE; --good: #D9A94F; --critical: #E2635C;
    --funnel-0: #4AB67F; --funnel-1: #3CAB74; --funnel-2: #2D9F69; --funnel-3: #1A935E;
    --funnel-4: #1A8656; --funnel-5: #007B4B; --funnel-6: #036E43; --funnel-7: #06623C; --funnel-8: #085634;
    --shadow: 0 1px 2px rgba(0,0,0,0.3), 0 8px 24px -12px rgba(0,0,0,0.5);
  }
}
:root[data-theme="dark"] {
  --bg: #15130F; --surface: #1E1B16; --surface-2: #262219; --ink: #F3EFE6; --ink-muted: #A39C8C;
  --border: #332E24; --accent-teal: #1EA662; --accent-blue: #3065BE; --good: #D9A94F; --critical: #E2635C;
  --funnel-0: #4AB67F; --funnel-1: #3CAB74; --funnel-2: #2D9F69; --funnel-3: #1A935E;
  --funnel-4: #1A8656; --funnel-5: #007B4B; --funnel-6: #036E43; --funnel-7: #06623C; --funnel-8: #085634;
  --shadow: 0 1px 2px rgba(0,0,0,0.3), 0 8px 24px -12px rgba(0,0,0,0.5);
}
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; }
body {
  background: var(--bg); color: var(--ink);
  font-family: "Work Sans", ui-sans-serif, system-ui, sans-serif;
  font-size: 15px; line-height: 1.45; -webkit-font-smoothing: antialiased;
  overflow-x: hidden; /* nada debe poder desbordar el ancho de la página, ni en mobile */
}
.wrap { max-width: 1220px; margin: 0 auto; padding: 28px 24px 64px; }
@media (max-width: 640px) { .wrap { padding: 18px 14px 48px; } }
header.top { display: flex; align-items: center; justify-content: space-between; gap: 20px; margin-bottom: 20px; flex-wrap: wrap; }
.brand { display: flex; align-items: center; gap: 14px; }
.brand-mark {
  width: 52px; height: 52px; border-radius: 50%; background: #15130F; color: #F3EFE6;
  border: 1.5px solid var(--border); display: flex; align-items: center; justify-content: center;
  font-family: "Bricolage Grotesque", sans-serif; font-weight: 700; font-size: 12px;
  letter-spacing: 0.02em; text-align: center; line-height: 1.05; flex-shrink: 0; box-shadow: var(--shadow);
}
.brand-text h1 { font-family: "Bricolage Grotesque", sans-serif; font-weight: 700; font-size: 22px; margin: 0; letter-spacing: -0.01em; }
.updated-badge {
  display: flex; align-items: center; gap: 7px; background: var(--surface); border: 1px solid var(--border);
  border-radius: 100px; padding: 6px 12px; font-size: 10.5px; color: var(--ink-muted); max-width: 100%;
  font-family: "IBM Plex Mono", monospace; box-shadow: var(--shadow); white-space: nowrap; box-sizing: border-box;
}
@media (max-width: 480px) {
  .updated-badge { white-space: normal; font-size: 10px; line-height: 1.4; }
}
.updated-badge .pulse {
  width: 7px; height: 7px; border-radius: 50%; background: var(--accent-teal);
  box-shadow: 0 0 0 0 var(--accent-teal); animation: pulse 2.4s infinite;
}
@media (prefers-reduced-motion: reduce) { .updated-badge .pulse { animation: none; } }
@keyframes pulse {
  0% { box-shadow: 0 0 0 0 color-mix(in srgb, var(--accent-teal) 55%, transparent); }
  70% { box-shadow: 0 0 0 7px transparent; }
  100% { box-shadow: 0 0 0 0 transparent; }
}

.filter-bar { display: flex; align-items: center; gap: 8px; margin-bottom: 8px; flex-wrap: wrap; }
.filter-btn {
  font-family: "Work Sans", sans-serif; font-size: 13px; font-weight: 600; color: var(--ink-muted);
  background: var(--surface); border: 1px solid var(--border); border-radius: 100px;
  padding: 7px 14px; cursor: pointer; transition: background-color .15s, color .15s, border-color .15s;
}
.filter-btn:hover { border-color: var(--accent-teal); }
.filter-btn:focus-visible { outline: 2px solid var(--accent-blue); outline-offset: 1px; }
.filter-btn.active { background: var(--ink); color: var(--bg); border-color: var(--ink); }

.custom-range-bar { display: flex; align-items: center; gap: 8px; margin-bottom: 8px; flex-wrap: wrap; }
.custom-range-label { font-family: "Work Sans", sans-serif; font-size: 12.5px; font-weight: 600; color: var(--ink-muted); }
.custom-range-input {
  font-family: "IBM Plex Mono", monospace; font-size: 12.5px; color: var(--ink); background: var(--surface);
  border: 1px solid var(--border); border-radius: 8px; padding: 6px 8px; min-height: 34px; color-scheme: light dark;
}
.custom-range-input:focus-visible { outline: 2px solid var(--accent-blue); outline-offset: 1px; }
.custom-range-bar.active .custom-range-input { border-color: var(--accent-teal); }
.custom-range-apply {
  font-family: "Work Sans", sans-serif; font-size: 13px; font-weight: 600; color: var(--ink-muted);
  background: var(--surface); border: 1px solid var(--border); border-radius: 100px;
  padding: 7px 14px; min-height: 34px; cursor: pointer; transition: background-color .15s, color .15s, border-color .15s;
}
.custom-range-apply:hover { border-color: var(--accent-teal); }
.custom-range-apply:focus-visible { outline: 2px solid var(--accent-blue); outline-offset: 1px; }
.custom-range-bar.active .custom-range-apply { background: var(--ink); color: var(--bg); border-color: var(--ink); }
@media (max-width: 480px) { .custom-range-input, .custom-range-apply { font-size: 12px; } }

.range-caption { font-size: 12px; color: var(--ink-muted); margin: 0 0 24px; font-family: "IBM Plex Mono", monospace; }

.kpi-groups { margin-bottom: 14px; }
.kpi-section { margin-bottom: 22px; }
.kpi-section-head { display: flex; align-items: center; gap: 10px; margin: 0 0 10px; }
.kpi-section-title { font-family: "IBM Plex Mono", monospace; font-size: 11px; text-transform: uppercase; letter-spacing: 0.07em; color: var(--ink-muted); font-weight: 500; white-space: nowrap; }
.kpi-section-rule { flex: 1; height: 1px; background: var(--border); }
.kpi-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(210px, 1fr)); gap: 14px; }
.kpi-card { background: var(--surface); border: 1px solid var(--border); border-radius: 16px; padding: 18px 18px 16px; box-shadow: var(--shadow); border-top: 3px solid var(--kpi-accent, var(--border)); min-width: 0; }
@media (max-width: 520px) {
  .kpi-grid { grid-template-columns: repeat(2, 1fr); gap: 10px; }
  .kpi-card { padding: 14px 14px 12px; border-radius: 13px; }
  .kpi-value { font-size: 22px; }
  .kpi-label { font-size: 10.5px; margin-bottom: 6px; }
  .kpi-sub { font-size: 11.5px; }
}
.kpi-label { font-size: 11.5px; text-transform: uppercase; letter-spacing: 0.06em; color: var(--ink-muted); font-weight: 600; margin: 0 0 10px; }
.kpi-value-row { display: flex; align-items: baseline; gap: 8px; flex-wrap: wrap; }
.kpi-value { font-family: "Bricolage Grotesque", sans-serif; font-weight: 700; font-size: 28px; letter-spacing: -0.01em; font-variant-numeric: tabular-nums; line-height: 1.05; }
.kpi-delta { font-size: 12px; font-weight: 600; padding: 2px 7px; border-radius: 100px; font-variant-numeric: tabular-nums; white-space: nowrap; }
.kpi-delta.good { color: var(--good); background: color-mix(in srgb, var(--good) 16%, transparent); }
.kpi-delta.bad { color: var(--critical); background: color-mix(in srgb, var(--critical) 14%, transparent); }
.kpi-delta.neutral { color: var(--ink-muted); background: var(--surface-2); }
.kpi-sub { margin: 8px 0 0; font-size: 12.5px; color: var(--ink-muted); }
.kpi-sub b { color: var(--ink); font-weight: 600; font-variant-numeric: tabular-nums; }

.panels { display: grid; grid-template-columns: 1.3fr 1fr; gap: 16px; margin-bottom: 16px; align-items: start; }
@media (max-width: 900px) { .panels { grid-template-columns: 1fr; } }
.panel { background: var(--surface); border: 1px solid var(--border); border-radius: 16px; padding: 20px 20px 18px; box-shadow: var(--shadow); }
.panel h2 { font-family: "Bricolage Grotesque", sans-serif; font-size: 16px; font-weight: 700; margin: 0 0 4px; text-wrap: balance; }
.panel .panel-sub { margin: 0 0 16px; color: var(--ink-muted); font-size: 12.5px; }
.panel .subhead { font-family: "Bricolage Grotesque", sans-serif; font-size: 13.5px; font-weight: 700; margin: 22px 0 4px; }

.bar-row { display: grid; grid-template-columns: 132px 1fr 52px; align-items: center; gap: 10px; padding: 6px 0; }
.bar-label { font-size: 12.5px; color: var(--ink-muted); display: flex; align-items: center; gap: 6px; }
.bar-label .dot { width: 8px; height: 8px; border-radius: 50%; background: var(--accent-teal); flex-shrink: 0; }
.bar-track { background: var(--surface-2); border-radius: 6px; height: 16px; overflow: hidden; }
.bar-fill { height: 100%; width: var(--pct); border-radius: 6px; min-width: 3px; }
.bar-value { text-align: right; font-family: "IBM Plex Mono", monospace; font-size: 12.5px; font-variant-numeric: tabular-nums; }
.empty-note { font-size: 12.5px; color: var(--ink-muted); padding: 8px 0; }

.won-lost { display: flex; gap: 10px; margin-top: 14px; padding-top: 14px; border-top: 1px dashed var(--border); flex-wrap: wrap; }
.pill { display: inline-flex; align-items: center; gap: 6px; font-size: 12px; font-weight: 600; padding: 5px 10px; border-radius: 100px; }
.pill.won { background: color-mix(in srgb, var(--good) 18%, var(--surface)); color: var(--good); }
.pill.lost { background: color-mix(in srgb, var(--critical) 16%, var(--surface)); color: var(--critical); }
.pill .dotp { width: 6px; height: 6px; border-radius: 50%; background: currentColor; }

.camp-row { padding: 12px 0; border-bottom: 1px solid var(--border); }
.camp-row:last-child { border-bottom: none; padding-bottom: 0; }
.camp-head { display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 6px; gap: 8px; }
.camp-name { font-weight: 600; font-size: 13.5px; }
.camp-objective { font-size: 11px; color: var(--ink-muted); text-transform: uppercase; letter-spacing: 0.04em; }
.camp-fill-primary { background: var(--accent-blue); }
.camp-fill-muted { background: var(--ink-muted); opacity: 0.45; }
.camp-foot { display: flex; justify-content: space-between; margin-top: 6px; font-family: "IBM Plex Mono", monospace; font-size: 12.5px; }
.camp-foot .dim { color: var(--ink-muted); font-family: "Work Sans", sans-serif; }
.is-primary .camp-name { color: var(--accent-blue); }

.wide-panel { margin-bottom: 16px; }
/* Sombras de scroll: en mobile una tabla ancha se ve "completa" aunque le falten columnas a la
   derecha — este truco (100% CSS, sin JS) muestra un degradé en el borde que tiene más contenido
   para scrollear, y desaparece solo cuando ya no queda nada para ese lado. */
.table-scroll {
  overflow-x: auto;
  background-color: var(--surface);
  background-image:
    linear-gradient(to right, var(--surface) 60%, transparent),
    linear-gradient(to left, var(--surface) 60%, transparent),
    linear-gradient(to right, rgba(0,0,0,.12), transparent),
    linear-gradient(to left, rgba(0,0,0,.12), transparent);
  background-repeat: no-repeat;
  background-size: 24px 100%, 24px 100%, 10px 100%, 10px 100%;
  background-position: left center, right center, left center, right center;
  background-attachment: local, local, scroll, scroll;
}
table.data-table { width: 100%; border-collapse: collapse; font-size: 13px; min-width: 640px; }
table.data-table th { text-align: left; font-size: 11px; text-transform: uppercase; letter-spacing: 0.04em; color: var(--ink-muted); font-weight: 600; padding: 8px 10px; border-bottom: 1px solid var(--border); white-space: nowrap; }
th.sortable-th { cursor: pointer; user-select: none; min-height: 44px; } /* padding real, no solo bottom, para que el toque no falle */
th.sortable-th:hover { color: var(--ink); }
th.sortable-th::after { content: '⇅'; margin-left: 5px; opacity: .35; font-size: 9px; }
th.sortable-th.sort-asc::after { content: '▲'; opacity: 1; color: var(--accent-blue); }
th.sortable-th.sort-desc::after { content: '▼'; opacity: 1; color: var(--accent-blue); }
table.data-table td { padding: 10px 10px; border-bottom: 1px solid var(--border); font-variant-numeric: tabular-nums; white-space: nowrap; }
table.data-table td.label-cell { font-weight: 600; white-space: normal; font-variant-numeric: initial; }
table.data-table tr:last-child td { border-bottom: none; }
table.data-table tr.total-row td { font-weight: 700; border-top: 1px solid var(--border); }
table.data-table tbody tr:hover td { background: var(--surface-2); }
.status-pill { font-size: 10.5px; font-weight: 700; text-transform: uppercase; letter-spacing: .03em; padding: 2px 7px; border-radius: 100px; }
.status-pill.active { color: var(--good); background: color-mix(in srgb, var(--good) 16%, transparent); }
.status-pill.paused { color: var(--ink-muted); background: var(--surface-2); }
.result-caption { display: block; font-size: 10.5px; color: var(--ink-muted); font-family: "Work Sans", sans-serif; font-weight: 400; }
.no-data { color: var(--ink-muted); }
.resolved-pill { font-size: 11.5px; font-weight: 600; padding: 2px 8px; border-radius: 100px;
  color: var(--accent-blue); background: color-mix(in srgb, var(--accent-blue) 14%, transparent); white-space: nowrap; }
.resolved-pill.unresolved { color: var(--ink-muted); background: var(--surface-2); font-weight: 500;
  font-style: italic; border: 1px dashed var(--border); }

/* Selector de vista tipo "segmented control" — mismo lenguaje visual que los botones de fecha,
   para que se lea de entrada como algo para tocar/clickear, no como una etiqueta de sección. */
.tab-bar {
  display: flex; gap: 4px; margin: 0 0 22px; padding: 4px; width: fit-content; max-width: 100%;
  overflow-x: auto; background: var(--surface-2); border: 1px solid var(--border); border-radius: 100px;
}
.tab-btn {
  font-family: "Work Sans", sans-serif; font-size: 13.5px; font-weight: 600; color: var(--ink-muted);
  background: none; border: none; border-radius: 100px; padding: 10px 18px; min-height: 44px;
  cursor: pointer; white-space: nowrap; transition: background-color .15s, color .15s, box-shadow .15s;
}
.tab-btn:hover { color: var(--ink); }
.tab-btn.active { color: #fff; background: #146F42; box-shadow: var(--shadow); } /* verde fijo (no var(--accent-teal)): así el contraste con blanco queda garantizado en los dos temas */
.tab-panel[hidden] { display: none; }
@media (max-width: 480px) { .tab-btn { font-size: 12.5px; padding: 10px 14px; } }

/* Calendario de visitas agendadas (pestaña Calendario) */
.cal-toolbar {
  display: flex; gap: 4px; margin: 0 0 14px; padding: 4px; width: fit-content; max-width: 100%;
  background: var(--surface-2); border: 1px solid var(--border); border-radius: 100px;
}
.cal-view-btn {
  font-family: "Work Sans", sans-serif; font-size: 12.5px; font-weight: 600; color: var(--ink-muted);
  background: none; border: none; border-radius: 100px; padding: 7px 16px; min-height: 34px; cursor: pointer;
}
.cal-view-btn:hover { color: var(--ink); }
.cal-view-btn.active { color: #fff; background: #146F42; } /* mismo verde fijo que .tab-btn.active, mismo motivo de contraste */
.cal-nav { display: flex; align-items: center; justify-content: space-between; margin-bottom: 14px; gap: 10px; }
.cal-nav-btn {
  font-family: "Work Sans", sans-serif; font-size: 13px; font-weight: 600; color: var(--ink);
  background: var(--surface-2); border: 1px solid var(--border); border-radius: 8px; padding: 8px 14px;
  min-height: 40px; cursor: pointer;
}
.cal-nav-btn:hover { border-color: var(--accent-teal); }
.cal-nav-btn:focus-visible { outline: 2px solid var(--accent-blue); outline-offset: 1px; }
.cal-nav-label { font-family: "Bricolage Grotesque", sans-serif; font-weight: 700; font-size: 15px; text-transform: capitalize; text-align: center; }
.cal-legend { display: flex; flex-wrap: wrap; gap: 8px 14px; margin-bottom: 14px; padding-bottom: 12px; border-bottom: 1px dashed var(--border); }
.cal-legend-item { display: inline-flex; align-items: center; gap: 6px; font-size: 12px; color: var(--ink-muted); }
.cal-legend-dot { width: 9px; height: 9px; border-radius: 50%; flex-shrink: 0; }
.cal-grid { display: grid; grid-template-columns: repeat(7, minmax(0, 1fr)); gap: 6px; }
.cal-dow { font-size: 10.5px; text-transform: uppercase; letter-spacing: 0.05em; color: var(--ink-muted); text-align: center; padding-bottom: 4px; font-weight: 600; }
.cal-day {
  min-height: 62px; border: 1px solid var(--border); border-radius: 10px; padding: 6px; background: var(--surface);
  font-size: 12px; display: flex; flex-direction: column; gap: 4px; min-width: 0;
}
.cal-day.other-month { visibility: hidden; }
.cal-day.today { border-color: var(--accent-blue); }
.cal-day.has-visits { cursor: pointer; }
.cal-day.has-visits:hover { border-color: var(--accent-teal); background: var(--surface-2); }
.cal-day.selected { background: color-mix(in srgb, var(--accent-teal) 16%, var(--surface)); border-color: var(--accent-teal); }
.cal-day-num { font-weight: 600; color: var(--ink); font-variant-numeric: tabular-nums; }
.cal-day-events { display: flex; flex-direction: column; gap: 2px; min-width: 0; }
.cal-event {
  display: flex; align-items: center; gap: 4px; min-width: 0; padding: 1px 4px; border-radius: 5px;
  background: var(--surface-2); font-size: 9.5px; line-height: 1.4;
}
.cal-event-dot { width: 6px; height: 6px; border-radius: 50%; flex-shrink: 0; }
.cal-event-time { font-family: "IBM Plex Mono", monospace; font-weight: 700; color: var(--ink); flex-shrink: 0; }
.cal-event-casa { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; color: var(--ink-muted); }
.cal-more { font-size: 9px; color: var(--ink-muted); padding: 0 4px; }
.cal-list { margin-top: 16px; border-top: 1px dashed var(--border); padding-top: 14px; }
.cal-list-title { font-family: "Bricolage Grotesque", sans-serif; font-weight: 700; font-size: 14px; margin: 0 0 10px; }
.cal-visit-row { padding: 10px 0; border-bottom: 1px solid var(--border); font-size: 12.5px; }
.cal-visit-row:last-child { border-bottom: none; }
.cal-visit-row-top { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
.cal-visit-dot { width: 9px; height: 9px; border-radius: 50%; flex-shrink: 0; }
.cal-visit-time { font-family: "IBM Plex Mono", monospace; font-weight: 700; color: var(--accent-blue); min-width: 44px; }
.cal-visit-name { font-weight: 600; }
.cal-visit-meta { color: var(--ink-muted); margin-left: auto; }
.cal-visit-row-sub {
  display: flex; align-items: center; gap: 14px; flex-wrap: wrap; margin-top: 5px; padding-left: 17px;
  font-size: 11.5px; color: var(--ink-muted);
}
.cal-visit-link { color: var(--accent-blue); font-weight: 600; text-decoration: none; }
.cal-visit-link:hover { text-decoration: underline; }

/* Vista Semana: agenda vertical, 1 columna -- pensada para mobile, entra sin apretar texto */
.cal-week { display: flex; flex-direction: column; gap: 8px; }
.cal-week-day { border: 1px solid var(--border); border-radius: 12px; padding: 10px 14px; background: var(--surface); }
.cal-week-day.today { border-color: var(--accent-blue); }
.cal-week-day.empty { opacity: 0.55; }
.cal-week-day-head { display: flex; align-items: center; gap: 8px; }
.cal-week-dow { font-size: 11px; text-transform: uppercase; letter-spacing: 0.05em; color: var(--ink-muted); font-weight: 600; }
.cal-week-daynum { font-family: "Bricolage Grotesque", sans-serif; font-size: 15px; font-weight: 700; font-variant-numeric: tabular-nums; }
.cal-week-today-badge { font-size: 10px; font-weight: 700; color: #fff; background: #146F42; border-radius: 100px; padding: 1px 8px; }
.cal-week-count { margin-left: auto; font-size: 11px; color: var(--ink-muted); font-weight: 600; }
.cal-week-visits { margin-top: 4px; }
.cal-week-visits .cal-visit-row:first-child { padding-top: 4px; }
.cal-week-empty { font-size: 12px; color: var(--ink-muted); margin: 4px 0 2px; }

@media (max-width: 640px) {
  .cal-day { min-height: 50px; font-size: 11px; padding: 4px; }
  .cal-grid { gap: 4px; }
  .cal-event { font-size: 8.5px; }
  .cal-visit-meta { margin-left: 0; width: 100%; }
  .cal-visit-row-sub { padding-left: 0; }
  .cal-week-day { padding: 9px 10px; }
}
@media (max-width: 420px) {
  .cal-dow { font-size: 8.5px; }
  .cal-day-num { font-size: 10.5px; }
  .cal-nav-label { font-size: 13px; }
  .cal-legend-item { font-size: 11px; }
  .cal-view-btn { font-size: 11.5px; padding: 6px 13px; }
}

.chart-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap: 16px; }
.chart-card { background: var(--surface-2); border: 1px solid var(--border); border-radius: 14px; padding: 16px 16px 12px; }
.chart-card h3 { font-family: "Bricolage Grotesque", sans-serif; font-size: 16px; font-weight: 700; margin: 0 0 3px; }
.chart-caption { font-size: 12.5px; color: var(--ink-muted); margin: 0 0 14px; line-height: 1.45; }
.chart-wrap { position: relative; }
.chart-svg { width: 100%; height: auto; aspect-ratio: 480 / 150; display: block; overflow: visible; }
.chart-line { fill: none; stroke: var(--accent-blue); stroke-width: 2.8; stroke-linejoin: round; stroke-linecap: round; vector-effect: non-scaling-stroke; }
.chart-gridline { stroke: var(--border); stroke-width: 1; vector-effect: non-scaling-stroke; }
/* Este texto vive DENTRO del <svg viewBox="0 0 480 150">, cuyo tamaño real en pantalla varía
   MUCHO según dónde se use: ~270-380px de ancho en "Costo por visita" (3 por fila), pero
   ~1000-1100px en "Sesiones por mes" (ocupa el panel entero, un solo chart-card). Un font-size
   fijo en unidades de viewBox se ve bien en un caso y gigante en el otro (probado en vivo: 20
   unidades terminaban siendo ~14px reales en un caso y ~46px en el otro, "en bloques"). Por eso
   el tamaño real NO se fija acá sino que lo calcula applyChartTextScale() después de insertar
   el SVG (mide el ancho ya renderizado y fija --chart-axis-size a un tamaño en px CONSTANTE,
   sin importar cuán ancho quede el gráfico) -- este valor es solo el fallback antes de que corra
   el JS (o si por algún motivo no corriera). */
.chart-axis-label { font-family: "IBM Plex Mono", monospace; font-size: var(--chart-axis-size, 13px); font-weight: 500; fill: var(--ink-muted); }
.chart-dot { fill: var(--accent-blue); stroke: var(--surface); stroke-width: 1.5; vector-effect: non-scaling-stroke; }
.chart-hover-line { stroke: var(--ink-muted); stroke-width: 1.4; stroke-dasharray: 3 3; vector-effect: non-scaling-stroke; }
.chart-hover-dot { fill: var(--accent-blue); stroke: var(--surface-2); stroke-width: 2.5; vector-effect: non-scaling-stroke; }
.chart-tooltip { position: absolute; pointer-events: none; background: var(--ink); color: var(--bg);
  font-family: "IBM Plex Mono", monospace; font-size: 13px; font-weight: 600; padding: 6px 11px; border-radius: 7px;
  white-space: nowrap; transform: translate(-50%, -130%); box-shadow: var(--shadow); z-index: 2; }
.chart-empty-note { font-size: 12px; color: var(--ink-muted); padding: 20px 0; text-align: center; }
/* Gráficos combinados barras + línea (2 ejes) -- ver el comentario grande arriba de
   renderComboChart() en el JS sobre por qué se usan 2 ejes acá. */
.combo-legend { display: flex; gap: 16px; margin-bottom: 8px; flex-wrap: wrap; }
.combo-legend-item { display: inline-flex; align-items: center; gap: 6px; font-size: 12px; color: var(--ink-muted); }
.combo-legend-swatch { width: 11px; height: 11px; border-radius: 3px; flex-shrink: 0; }
.combo-legend-swatch.bar { background: var(--accent-teal); }
.combo-legend-swatch.line { background: var(--accent-blue); border-radius: 50%; }
.combo-bar { fill: var(--accent-teal); transition: opacity .1s; }
.combo-bar.hovered { opacity: 0.72; }
.chart-hit { cursor: pointer; }

.reco-list { display: flex; flex-direction: column; gap: 10px; }
.reco-item { display: flex; gap: 10px; align-items: flex-start; padding: 12px 14px; border-radius: 12px;
  background: var(--surface-2); border: 1px solid var(--border); font-size: 13px; line-height: 1.5; }
.reco-icon { font-size: 16px; flex-shrink: 0; line-height: 1.4; }

footer { margin-top: 24px; padding-top: 18px; border-top: 1px solid var(--border); display: flex; justify-content: space-between; flex-wrap: wrap; gap: 10px; font-size: 12px; color: var(--ink-muted); }

/* ---- Pulido visual: los elementos con datos "vivos" (KPIs, panels, chart cards) responden
   un poco al hover para sentirse interactivos, no solo estáticos. ---- */
.kpi-card, .panel, .chart-card { transition: box-shadow .15s, transform .15s; }
.kpi-card:hover, .chart-card:hover { transform: translateY(-1px); box-shadow: 0 2px 4px rgba(27,24,18,0.08), 0 12px 28px -12px rgba(27,24,18,0.22); }
@media (prefers-color-scheme: dark) {
  :root:not([data-theme="light"]) .kpi-card:hover, :root:not([data-theme="light"]) .chart-card:hover { box-shadow: 0 2px 4px rgba(0,0,0,0.35), 0 12px 28px -12px rgba(0,0,0,0.6); }
}
:root[data-theme="dark"] .kpi-card:hover, :root[data-theme="dark"] .chart-card:hover { box-shadow: 0 2px 4px rgba(0,0,0,0.35), 0 12px 28px -12px rgba(0,0,0,0.6); }
"""

HTML_TEMPLATE = """<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex, nofollow, noarchive, nosnippet, noimageindex">
<meta name="googlebot" content="noindex, nofollow">
<title>Dashboard CosCor</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:opsz,wght@12..96,400..800&family=Work+Sans:ital,wght@0,400;0,500;0,600;0,700;1,400&family=IBM+Plex+Mono:wght@400;500&display=swap" rel="stylesheet">
<style>
__CSS__
</style>
</head>
<body>
<div class="wrap">

  <header class="top">
    <div class="brand">
      <div class="brand-mark">CosCor</div>
      <div class="brand-text"><h1>Dashboard CosCor</h1></div>
    </div>
    <div class="updated-badge"><span class="pulse"></span> Actualizado el __FECHA__</div>
  </header>

  <div class="tab-bar" id="tabBar" role="tablist">
    <button class="tab-btn active" data-tab="resumen" role="tab" aria-selected="true">Resumen</button>
    <button class="tab-btn" data-tab="costos" role="tab" aria-selected="false">Costos y Resultados</button>
    <button class="tab-btn" data-tab="wip" role="tab" aria-selected="false">Calendario</button>
    <button class="tab-btn" data-tab="web" role="tab" aria-selected="false">Web</button>
  </div>

  <div class="filter-bar" id="filterBar" role="group" aria-label="Rango de fechas"></div>
  <div class="custom-range-bar" id="customRangeBar" role="group" aria-label="Rango de fechas personalizado">
    <label class="custom-range-label" for="dateFrom">Desde</label>
    <input type="date" id="dateFrom" class="custom-range-input">
    <label class="custom-range-label" for="dateTo">Hasta</label>
    <input type="date" id="dateTo" class="custom-range-input">
    <button class="custom-range-apply" id="applyCustomRange" type="button">Aplicar</button>
  </div>
  <p class="range-caption" id="rangeCaption"></p>

  <div class="tab-panel" id="tab-resumen" role="tabpanel">

    <div class="kpi-groups" id="kpiGrid"></div>

    <div class="panels">
      <div class="panel">
        <h2>Embudo de ventas</h2>
        <p class="panel-sub">Leads generados en el período, por etapa actual en Kommo</p>
        <div id="funnelRows"></div>
        <div class="won-lost" id="wonLost"></div>
      </div>
      <div class="panel">
        <h2>Inversión por campaña</h2>
        <p class="panel-sub">Gasto en Meta Ads en el período · ordenado de mayor a menor</p>
        <div id="campaignRows"></div>
      </div>
    </div>

    <div class="panel wide-panel">
      <h2>Leads con visita por desarrollo × inversión en Meta</h2>
      <p class="panel-sub">Cruce entre los conjuntos de anuncios de Meta y los desarrollos etiquetados en Kommo · "con visita" incluye visita, reunión realizada, 2da reunión, negociación y ganados</p>
      <div class="table-scroll"><table class="data-table" id="devTable"></table></div>
    </div>

    <div class="panel wide-panel">
      <h2>Conversaciones de WhatsApp por grupo de anuncios</h2>
      <p class="panel-sub">Conversaciones de WhatsApp iniciadas en Meta Ads (campañas con objetivo de conversión), por conjunto de anuncios · *las columnas de visita resuelven el UTM Content de cada lead en Kommo al conjunto de anuncios real (mapeo manual confirmado) — quedan afuera los leads con UTM sin resolver</p>
      <div class="table-scroll"><table class="data-table" id="whatsappTable"></table></div>
    </div>

    <div class="panel wide-panel">
      <h2>Leads por UTM (Campaign × Content)</h2>
      <p class="panel-sub">Los UTM se guardan en Kommo por lead, tal como llegaron del clic en el anuncio — permiten ver el detalle real de origen incluso para desarrollos sin conjunto de anuncios propio (p. ej. 3 de Febrero Lomas). *Los costos son a nivel del conjunto de anuncios que resuelve el UTM Content — Meta no da spend por creatividad, así que se repiten en las filas que comparten adset.</p>
      <div class="table-scroll"><table class="data-table" id="utmTable"></table></div>
    </div>

    <div class="panel wide-panel">
      <h2>Meta Ads — panel completo</h2>
      <p class="panel-sub">Todas las campañas activas y pausadas · el "resultado" depende del objetivo de cada campaña · Impresiones, Clics y Gasto se toman directo de Meta y sí suman sin problema. *Alcance es la suma del alcance de cada día del período — Meta no lo da pre-sumado por período (solo por día), y una misma persona alcanzada varios días distintos se cuenta una vez por día, así que para rangos de más de 1 día este número queda por encima del alcance único real que muestra Meta Ads Manager para todo el período junto. Para "Ayer" (1 solo día) coincide exacto.</p>
      <div class="table-scroll"><table class="data-table" id="metaTable"></table></div>
    </div>

    <div class="panel wide-panel">
      <h2>Leads por desarrollo</h2>
      <p class="panel-sub">Volumen de leads generados en el período según la propiedad o zona etiquetada en Kommo</p>
      <div id="projectRows"></div>
    </div>

  </div>

  <div class="tab-panel" id="tab-costos" role="tabpanel" hidden>

    <div class="panel wide-panel">
      <h2>Recomendaciones del período</h2>
      <p class="panel-sub">Se generan solas según el rango de fechas elegido arriba — funciona como reporte semanal o mensual según qué filtro uses</p>
      <div id="recommendations"></div>
    </div>

    <div class="panel wide-panel">
      <h2>Volumen e inversión en el tiempo</h2>
      <p class="panel-sub">Todo el historial disponible, por mes · no cambia con el filtro de fecha de arriba · barras = cantidad, línea = el otro valor · pasá el mouse por una barra para ver los dos valores exactos</p>
      <div class="chart-grid" id="costCharts"></div>
    </div>

    <div class="panel wide-panel">
      <h2>Costo por resultado en el tiempo</h2>
      <p class="panel-sub">Mismos meses que los gráficos de arriba (todo el historial, no cambia con el filtro de fecha) · para ver de un vistazo si el costo sube o baja mes a mes</p>
      <div class="chart-grid" id="costTrendCharts"></div>
    </div>

    <div class="panel wide-panel">
      <h2>Inversión por resultado</h2>
      <p class="panel-sub">Mismos meses que los gráficos de arriba (todo el historial, no cambia con el filtro de fecha), con la inversión y las cantidades detrás de cada costo · cada valor incluye la comparativa vs. el mes anterior. *Costo/conversación usa solo la inversión de la campaña de conversión por WhatsApp, no el total de Meta Ads.</p>
      <div class="table-scroll"><table class="data-table" id="investmentTable"></table></div>
    </div>

    <div class="panel wide-panel">
      <h2>Leads por Fuente</h2>
      <p class="panel-sub">Campo "Fuente" de Kommo, cargado a mano por el equipo de ventas — no todos los leads lo tienen cargado, así que no suma el total de leads del período.</p>
      <div class="table-scroll"><table class="data-table" id="fuenteTable"></table></div>
    </div>

    <div class="panel wide-panel">
      <h2>Leads por Casa Visitada</h2>
      <p class="panel-sub">Campo "Casa Visitada" de Kommo. <span id="casaVisitadaNote"></span></p>
      <div class="table-scroll"><table class="data-table" id="casaVisitadaTable"></table></div>
    </div>

  </div>

  <div class="tab-panel" id="tab-wip" role="tabpanel" hidden>

    <div class="panel wide-panel">
      <h2>Calendario de visitas agendadas</h2>
      <p class="panel-sub">Hora y Casa Visitada de cada lead con visita cargada en Kommo — para que el equipo de ventas tenga visibilidad de un vistazo y no se pierda ninguna reunión. Cada casa tiene un color distinto. <span id="calendarNote"></span></p>
      <div id="calendarWrap"></div>
    </div>

  </div>

  <div class="tab-panel" id="tab-web" role="tabpanel" hidden>

    <div class="panel wide-panel">
      <h2>Conversiones de la web</h2>
      <p class="panel-sub">Cada vez que alguien toca WhatsApp o envía un formulario en coscor.life, en el período elegido arriba · fuente, página y casa de interés tal como se registraron en esa visita</p>
      <div class="kpi-grid" id="webContactsKpis" style="--kpi-accent:var(--accent-teal); margin-bottom:18px;"></div>
      <div class="table-scroll"><table class="data-table" id="webContactsTable"></table></div>
      <h3 class="subhead">Contactos por canal</h3>
      <p class="panel-sub">De dónde vino el tráfico que terminó contactando, en el mismo período</p>
      <div class="table-scroll"><table class="data-table" id="webChannelsTable"></table></div>
    </div>

    <div class="panel wide-panel">
      <h2>Analytics del sitio</h2>
      <p class="panel-sub">Datos de Google Analytics (GA4) de coscor.life, en el período elegido arriba</p>
      <div class="kpi-grid" id="webAnalyticsKpis" style="--kpi-accent:var(--accent-blue); margin-bottom:18px;"></div>
    </div>

    <div class="panel wide-panel">
      <h2>Sesiones por mes</h2>
      <p class="panel-sub">Todo el historial disponible, por mes · no cambia con el filtro de fecha de arriba (igual que los gráficos de la pestaña "Costos y Resultados")</p>
      <div class="chart-card"><div id="chartWebSessions"></div></div>
    </div>

    <div class="panel wide-panel">
      <h2>Páginas más vistas</h2>
      <p class="panel-sub">Según el período elegido arriba · tiempo promedio = tiempo total de interacción / sesiones de esa página · contactos = conversiones de la web originadas en esa página</p>
      <div class="table-scroll"><table class="data-table" id="webPagesTable"></table></div>
    </div>

    <div class="panel wide-panel">
      <h2>Conversión por casa</h2>
      <p class="panel-sub">Según el período elegido arriba · visitas a la ficha de la casa, contactos generados (por tipo y por canal de dónde vinieron) y tasa de conversión -- para priorizar qué casas atraen tráfico pero no convierten vs. cuáles sí convierten</p>
      <div class="table-scroll"><table class="data-table" id="webHousesTable"></table></div>
    </div>

  </div>

  <footer>
    <span>Fuentes: Meta Ads (cuenta CosCor) · Kommo CRM (infocoscorlife)</span>
    <span>Se actualiza automáticamente todos los días</span>
  </footer>

</div>
<script>
const DATA = __DATA_JSON__;
__JS__
</script>
</body>
</html>
"""

JS = r"""
const fmtInt = n => Math.round(n).toLocaleString('es-AR');
const fmtARS = n => '$' + Math.round(n).toLocaleString('es-AR');
const fmtPct = (n, d=1) => (n === null || n === undefined || isNaN(n)) ? '—' : n.toFixed(d) + '%';

// --- Huso horario Argentina (UTC-3) -- dos casos MUY distintos, no confundir ---
// 1) l.created_at / l.fecha_visita: pasan por Apps Script (new Date(epoch*1000)) -> celda de
//    Google Sheets (que las guarda/exporta ya convertidas a la hora de Argentina, el huso del
//    documento) -> Python (calendar.timegm, que interpreta ese valor leído como si fuera UTC).
//    Por esa doble conversión el epoch que llega acá YA representa la hora de pared de
//    Argentina -- no hace falta correr nada más. Confirmado en vivo con el horario del
//    calendario de visitas (24/8): sumar o restar 3hs daba mal en los dos casos, la única
//    versión correcta era no tocar nada.
// 2) "ahora" en el navegador (new Date() / Date.now()): es un instante UTC real, no pasa por
//    ninguna planilla -- para éste sí hay que restar 3hs (ARG = UTC-3) antes de leer los
//    campos de fecha. Antes se sumaban acá también (mismo código para los dos casos), lo que
//    adelantaba "hoy" un día entero durante una ventana de ~3hs cada noche (UTC 21-24hs = ARG
//    18-21hs) -- eso es lo que rompía los filtros "Ayer" / "Últimos 7 días" justo en ese
//    horario: terminaban incluyendo el día en curso (con datos incompletos) en vez de pararse
//    en el último día completo.
const ARG_OFFSET_MS = 3 * 3600 * 1000;

// Caso (1): fecha calendario de un timestamp de lead/visita, tal cual llega, sin corrimiento.
function leadDateFromEpochSec(sec) {
  const d = new Date(sec * 1000);
  return { y: d.getUTCFullYear(), m: d.getUTCMonth(), d: d.getUTCDate() };
}
// Caso (2): fecha calendario de Argentina a partir de un instante UTC real (ej. Date.now()).
function nowToArgDate(ms) {
  const shifted = new Date(ms - ARG_OFFSET_MS);
  return { y: shifted.getUTCFullYear(), m: shifted.getUTCMonth(), d: shifted.getUTCDate() };
}
function dateKey(y, m, d) { return new Date(Date.UTC(y, m, d)).getTime(); }
function addDaysKey(key, n) { return key + n * 86400000; }
function keyToStr(key) {
  const dt = new Date(key);
  return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth()+1).padStart(2,'0')}-${String(dt.getUTCDate()).padStart(2,'0')}`;
}
function keyToLabel(key) {
  const dt = new Date(key);
  const meses = ['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
  return `${dt.getUTCDate()} ${meses[dt.getUTCMonth()]}`;
}
function daysInMonth(y, m) { return new Date(Date.UTC(y, m+1, 0)).getUTCDate(); }

const now = new Date();
const today = nowToArgDate(now.getTime());
const todayKey = dateKey(today.y, today.m, today.d);
// El sync corre 1 vez por día y Meta a veces reporta el gasto del día con retraso -- los datos
// de HOY casi siempre están incompletos. Todos los rangos relativos usan como límite el último
// día completo (ayer), nunca el día en curso.
const lastCompleteDayKey = addDaysKey(todayKey, -1);

function minDataKey() {
  // Earliest date across all leads + all Meta rows, so "Todo el período" always
  // covers the full history in the Sheet, however far back it goes.
  let minKey = todayKey;
  for (const l of DATA.leads) {
    if (l.created_at == null) continue;
    const ad = leadDateFromEpochSec(l.created_at);
    const k = dateKey(ad.y, ad.m, ad.d);
    if (k < minKey) minKey = k;
  }
  for (const r of DATA.meta_daily) {
    const [y, m, d] = r.date.split('-').map(Number);
    const k = dateKey(y, m - 1, d);
    if (k < minKey) minKey = k;
  }
  return minKey;
}

function buildRanges() {
  const yStart = addDaysKey(todayKey, -1), yEnd = yStart;
  const l7Start = addDaysKey(todayKey, -7), l7End = lastCompleteDayKey;
  const l30Start = addDaysKey(todayKey, -30), l30End = lastCompleteDayKey;
  const thisMonthStart = dateKey(today.y, today.m, 1);
  // Si hoy es el día 1 del mes todavía no hay ningún día completo de este mes -- el rango
  // queda vacío a propósito (mejor que mostrar el día en curso, que es justo lo que hay que
  // evitar).
  const thisMonthEnd = lastCompleteDayKey >= thisMonthStart ? lastCompleteDayKey : thisMonthStart - 86400000;
  const lastMonthY = today.m === 0 ? today.y - 1 : today.y;
  const lastMonthM = today.m === 0 ? 11 : today.m - 1;
  const lastMonthStart = dateKey(lastMonthY, lastMonthM, 1);
  const lastMonthEnd = dateKey(lastMonthY, lastMonthM, daysInMonth(lastMonthY, lastMonthM));

  const prevLastMonthY = lastMonthM === 0 ? lastMonthY - 1 : lastMonthY;
  const prevLastMonthM = lastMonthM === 0 ? 11 : lastMonthM - 1;
  const mtdDayCount = thisMonthEnd >= thisMonthStart ? Math.round((thisMonthEnd - thisMonthStart) / 86400000) + 1 : 0;
  const prevMtdEndDay = Math.min(mtdDayCount, daysInMonth(prevLastMonthY, prevLastMonthM));

  return {
    allTime: { label: 'Todo el período', start: minDataKey(), end: lastCompleteDayKey,
      prevStart: null, prevEnd: null },
    yesterday: { label: 'Ayer', start: yStart, end: yEnd,
      prevStart: addDaysKey(yStart, -1), prevEnd: addDaysKey(yEnd, -1) },
    last7: { label: 'Últimos 7 días', start: l7Start, end: l7End,
      prevStart: addDaysKey(l7Start, -7), prevEnd: addDaysKey(l7End, -7) },
    last30: { label: 'Últimos 30 días', start: l30Start, end: l30End,
      prevStart: addDaysKey(l30Start, -30), prevEnd: addDaysKey(l30End, -30) },
    lastMonth: { label: 'El mes pasado', start: lastMonthStart, end: lastMonthEnd,
      prevStart: dateKey(prevLastMonthY, prevLastMonthM, 1), prevEnd: dateKey(prevLastMonthY, prevLastMonthM, daysInMonth(prevLastMonthY, prevLastMonthM)) },
    mtd: { label: 'Este mes hasta la fecha', start: thisMonthStart, end: thisMonthEnd,
      prevStart: dateKey(lastMonthY, lastMonthM, 1), prevEnd: dateKey(lastMonthY, lastMonthM, prevMtdEndDay) },
  };
}
const RANGES = buildRanges();

function filterMetaDaily(startKey, endKey) {
  const s = keyToStr(startKey), e = keyToStr(endKey);
  return DATA.meta_daily.filter(r => r.date >= s && r.date <= e);
}
function filterLeads(startKey, endKey) {
  // Los timestamps de leads ya vienen en la convención "sin corrimiento" (ver el comentario
  // grande de ARG_OFFSET_MS más arriba) -- comparan directo contra los keys, sin restar nada.
  const s = startKey / 1000;
  const e = addDaysKey(endKey, 1) / 1000;
  return DATA.leads.filter(l => l.created_at >= s && l.created_at < e);
}

function canonicalTag(t) { return DATA.tag_aliases[t] || t; }

// Ordenamiento de tablas al hacer click en el header — genérico, se re-llama cada vez que se
// repuebla una tabla (el listener viejo se descarta solo junto con el <thead> reemplazado).
// Lee el valor real de cada celda desde data-sort (no el texto formateado con $/% ya
// redondeado), así que el orden numérico es siempre correcto. Las filas .total-row quedan
// siempre pegadas abajo.
function makeSortable(tableId) {
  const table = document.getElementById(tableId);
  const thead = table && table.querySelector('thead');
  if (!thead) return;
  const ths = [...thead.querySelectorAll('th')];
  ths.forEach((th, colIdx) => {
    th.classList.add('sortable-th');
    th.addEventListener('click', () => {
      const tbody = table.querySelector('tbody');
      const totalRow = tbody.querySelector('tr.total-row');
      const rows = [...tbody.querySelectorAll('tr')].filter(r => r !== totalRow);
      if (!rows.length) return;
      const asc = th.dataset.sortDir !== 'asc';
      ths.forEach(t => { delete t.dataset.sortDir; t.classList.remove('sort-asc', 'sort-desc'); });
      th.dataset.sortDir = asc ? 'asc' : 'desc';
      th.classList.add(asc ? 'sort-asc' : 'sort-desc');
      rows.sort((rowA, rowB) => {
        const cellA = rowA.children[colIdx], cellB = rowB.children[colIdx];
        const rawA = cellA && cellA.dataset.sort, rawB = cellB && cellB.dataset.sort;
        const numA = parseFloat(rawA), numB = parseFloat(rawB);
        const numeric = rawA !== undefined && rawB !== undefined && (rawA === '' || !isNaN(numA)) && (rawB === '' || !isNaN(numB));
        if (numeric) {
          const aNaN = isNaN(numA), bNaN = isNaN(numB);
          if (aNaN && bNaN) return 0;
          if (aNaN) return 1; // sin dato siempre al final, en cualquier dirección
          if (bNaN) return -1;
          return asc ? numA - numB : numB - numA;
        }
        const textA = (rawA ?? cellA?.textContent ?? '').trim();
        const textB = (rawB ?? cellB?.textContent ?? '').trim();
        return asc ? textA.localeCompare(textB, 'es') : textB.localeCompare(textA, 'es');
      });
      rows.forEach(r => tbody.appendChild(r));
      if (totalRow) tbody.appendChild(totalRow);
    });
  });
}

function aggregateUtm(leads) {
  const byUtm = {};
  for (const l of leads) {
    const campaign = l.utm_campaign || '(sin UTM)';
    const content = l.utm_content || '(sin UTM)';
    const key = campaign + '::' + content;
    if (!byUtm[key]) byUtm[key] = { campaign, content, leads: 0, qualified: 0, qualifiedVisit: 0 };
    byUtm[key].leads++;
    if (DATA.qualified_ids.includes(l.status_id)) byUtm[key].qualified++;
    if (DATA.qualified_visit_ids.includes(l.status_id)) byUtm[key].qualifiedVisit++;
  }
  return Object.values(byUtm);
}

function resolveAdset(utmContent) {
  // El UTM Content que guarda Kommo no es literalmente el nombre del adset en Meta (distintas
  // variantes de creatividad comparten un mismo adset) — DATA.utm_content_to_adset es el mapeo
  // manual confirmado para resolverlo. Sin mapeo, se intenta el nombre tal cual (por si alguna
  // vez coincide directo).
  return DATA.utm_content_to_adset[utmContent] || utmContent;
}

function leadsByUtmContent(leads) {
  // Leads (visita, visita calificada) agrupados por conjunto de anuncios REAL de Meta
  // (resolviendo el UTM Content de cada lead vía resolveAdset) — así "Chubut" + "Chubut_REEL"
  // suman juntos sobre FAMILIA_CH en vez de partir el gasto de ese adset en dos.
  const byContent = {};
  for (const l of leads) {
    if (!l.utm_content) continue;
    const key = resolveAdset(l.utm_content);
    const c = byContent[key] || { leads: 0, visit: 0, qualifiedVisit: 0 };
    c.leads++;
    if (DATA.qualified_ids.includes(l.status_id)) c.visit++;
    if (DATA.qualified_visit_ids.includes(l.status_id)) c.qualifiedVisit++;
    byContent[key] = c;
  }
  return byContent;
}

function aggregateWhatsappByAdset(rows) {
  // Conversaciones de WhatsApp iniciadas en Meta, por conjunto de anuncios —
  // solo campañas con objetivo de conversión (OUTCOME_LEADS = WhatsApp).
  const byAdset = {};
  for (const r of rows) {
    if (DATA.campaign_objectives[r.campaign_name] !== 'OUTCOME_LEADS') continue;
    const a = byAdset[r.adset_name] || { spend: 0, conversations: 0 };
    a.spend += r.spend;
    a.conversations += r.conversations;
    byAdset[r.adset_name] = a;
  }
  return byAdset;
}

function aggregateMeta(rows) {
  const agg = { spend: 0, impressions: 0, reach: 0, clicks: 0, link_clicks: 0, conversations: 0, leads_meta: 0, post_engagement: 0 };
  const byCampaign = {};
  const byAdset = {};
  for (const r of rows) {
    for (const k of Object.keys(agg)) agg[k] += r[k] || 0;
    const c = byCampaign[r.campaign_name] || { spend: 0, impressions: 0, reach: 0, clicks: 0, link_clicks: 0, conversations: 0, post_engagement: 0 };
    c.spend += r.spend; c.impressions += r.impressions; c.reach += r.reach; c.clicks += r.clicks;
    c.link_clicks += r.link_clicks; c.conversations += r.conversations; c.post_engagement += r.post_engagement;
    byCampaign[r.campaign_name] = c;
    const a = byAdset[r.adset_name] || { spend: 0, impressions: 0, clicks: 0, conversations: 0 };
    a.spend += r.spend; a.impressions += r.impressions; a.clicks += r.clicks; a.conversations += r.conversations;
    byAdset[r.adset_name] = a;
  }
  return { ...agg, byCampaign, byAdset };
}

function aggregateLeads(leads) {
  const byStatus = {}; const byTag = {};
  let won = 0, lost = 0, qualified = 0, qualifiedVisit = 0;
  for (const l of leads) {
    byStatus[l.status_id] = (byStatus[l.status_id] || 0) + 1;
    if (l.status_id === DATA.won_id) won++;
    if (l.status_id === DATA.lost_id) lost++;
    if (DATA.qualified_ids.includes(l.status_id)) qualified++;
    if (DATA.qualified_visit_ids.includes(l.status_id)) qualifiedVisit++;
    const seen = new Set();
    for (const t of l.tags) {
      if (DATA.exclude_tags.includes(t)) continue;
      const c = canonicalTag(t);
      if (seen.has(c)) continue;
      seen.add(c);
      byTag[c] = (byTag[c] || 0) + 1;
    }
  }
  return { total: leads.length, byStatus, byTag, won, lost, qualified, qualifiedVisit };
}

function devLeadsByTagAndQualified(leads) {
  const byTag = {}; // tag -> {leads, qualified, qualifiedVisit}
  for (const l of leads) {
    const qualified = DATA.qualified_ids.includes(l.status_id);
    const qualifiedVisit = DATA.qualified_visit_ids.includes(l.status_id);
    const seen = new Set();
    for (const t of l.tags) {
      if (DATA.exclude_tags.includes(t)) continue;
      const c = canonicalTag(t);
      if (seen.has(c)) continue;
      seen.add(c);
      if (!byTag[c]) byTag[c] = { leads: 0, qualified: 0, qualifiedVisit: 0 };
      byTag[c].leads++;
      if (qualified) byTag[c].qualified++;
      if (qualifiedVisit) byTag[c].qualifiedVisit++;
    }
  }
  return byTag;
}

// ============ Tablas por Fuente / Casa Visitada (pestaña "Costos y Resultados") ============

// Agrupa leads por un campo simple de Kommo (fuente, casa_visitada) con las mismas métricas
// que se usan en el resto del dashboard: leads, con visita, visita calificada. Los leads sin
// ese campo cargado en Kommo van a "(sin dato)" salvo que se pida excludeSinDato (útil para
// Fuente, donde esa fila no aporta nada porque casi ningún lead la tiene cargada).
function aggregateByField(leads, field, excludeSinDato) {
  const byVal = {};
  for (const l of leads) {
    const val = l[field] || '(sin dato)';
    if (excludeSinDato && val === '(sin dato)') continue;
    if (!byVal[val]) byVal[val] = { leads: 0, visit: 0, qualifiedVisit: 0 };
    byVal[val].leads++;
    if (DATA.qualified_ids.includes(l.status_id)) byVal[val].visit++;
    if (DATA.qualified_visit_ids.includes(l.status_id)) byVal[val].qualifiedVisit++;
  }
  return byVal;
}

// Nota: sin columna "Tasa de visita" a propósito -- en Casa Visitada es tautológica (ese campo
// solo se carga cuando YA hubo una visita, así que siempre da ~100%) y se sacó también de
// Fuente por consistencia. "Tasa de visita calificada" sí se queda: mide algo real (de los que
// visitaron, cuántos avanzaron a una etapa calificada).
function renderFieldTable(tableId, leads, field, colLabel, excludeSinDato) {
  const byVal = aggregateByField(leads, field, excludeSinDato);
  const rows = Object.entries(byVal).sort((a, b) => b[1].leads - a[1].leads);
  const total = rows.reduce((s, [, v]) => s + v.leads, 0);
  const totVisit = rows.reduce((s, [, v]) => s + v.visit, 0);
  const totQualVisit = rows.reduce((s, [, v]) => s + v.qualifiedVisit, 0);
  document.getElementById(tableId).innerHTML = rows.length ? `
    <thead><tr>
      <th>${colLabel}</th><th>Leads</th><th>Con visita</th><th>Visita calificada</th>
      <th>Tasa de visita calificada</th>
    </tr></thead>
    <tbody>
      ${rows.map(([name, v]) => {
        const qualRate = v.leads ? v.qualifiedVisit / v.leads * 100 : null;
        return `<tr>
          <td class="label-cell" data-sort="${name}">${name}</td>
          <td data-sort="${v.leads}">${fmtInt(v.leads)}</td>
          <td data-sort="${v.visit}">${fmtInt(v.visit)}</td>
          <td data-sort="${v.qualifiedVisit}">${fmtInt(v.qualifiedVisit)}</td>
          <td data-sort="${qualRate ?? ''}">${fmtPct(qualRate)}</td>
        </tr>`;
      }).join('')}
      <tr class="total-row"><td class="label-cell">Total</td>
        <td>${fmtInt(total)}</td><td>${fmtInt(totVisit)}</td><td>${fmtInt(totQualVisit)}</td>
        <td>${fmtPct(total ? totQualVisit / total * 100 : null)}</td></tr>
    </tbody>` : `<tbody><tr><td class="empty-note" style="border-bottom:none;">Sin leads en este período.</td></tr></tbody>`;
  makeSortable(tableId);
}

// ---- Calendario de visitas agendadas (independiente del filtro de fecha de arriba: un
// calendario tiene sentido mostrarlo completo, no recortado por "últimos 7 días" etc.) ----
const CAL_MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const CAL_DOW = ['Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb', 'Dom'];
// Paleta fija (no var(--accent-*) del tema) para que cada Casa Visitada tenga un color estable
// y distinguible a simple vista, en los dos temas — se asigna por orden alfabético la primera
// vez que se ve cada valor, así no cambia de una recarga a otra mientras las casas sean las
// mismas. Gris para leads sin Casa Visitada cargada.
const CAL_PALETTE = ['#E4572E', '#2E86AB', '#6A4C93', '#1B998B', '#C9A227', '#D64550', '#3DA35D', '#8E5572', '#4C6EF5', '#B5838D'];
const CAL_NO_CASA_COLOR = '#8A8A8A';
let calState = null;

// Mismo caso (1) del comentario grande de ARG_OFFSET_MS más arriba: sin ningún corrimiento.
function visitDayKey(l) {
  const ad = leadDateFromEpochSec(l.fecha_visita);
  return dateKey(ad.y, ad.m, ad.d);
}
function visitTimeLabel(l) {
  const d = new Date(l.fecha_visita * 1000);
  return `${String(d.getUTCHours()).padStart(2, '0')}:${String(d.getUTCMinutes()).padStart(2, '0')}`;
}

// Asigna un color fijo de CAL_PALETTE a cada Casa Visitada distinta (orden alfabético, para
// que no cambie de una recarga a otra mientras las casas sean las mismas). Se arma sobre TODOS
// los leads con visita agendada (no solo el mes visible), así el color de "Chubut" no cambia
// al navegar de mes.
function buildCasaColorMap(leads) {
  const casas = [...new Set(leads.map(l => l.casa_visitada).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'es'));
  const map = {};
  casas.forEach((c, i) => { map[c] = CAL_PALETTE[i % CAL_PALETTE.length]; });
  return map;
}

// Lunes de la semana (ISO) a la que pertenece key.
function mondayOf(key) {
  const dow = new Date(key).getUTCDay(); // 0=Dom..6=Sáb
  const diff = (dow + 6) % 7; // días desde el lunes
  return addDaysKey(key, -diff);
}
function weekRangeLabel(weekStart) {
  const end = addDaysKey(weekStart, 6);
  const y = new Date(end).getUTCFullYear();
  return `${keyToLabel(weekStart)} – ${keyToLabel(end)} ${y}`;
}

// Fila de detalle completo de una visita (hora, nombre, casa, link a Kommo, teléfono) -- la
// usan tanto el detalle de un día en vista Mes como cada día de la vista Semana.
function renderVisitDetailRow(l, colorFor) {
  const kommoUrl = `https://${DATA.kommo_subdomain}/leads/detail/${l.id}`;
  const telHref = l.phone ? l.phone.replace(/[^+\d]/g, '') : '';
  return `
    <div class="cal-visit-row">
      <div class="cal-visit-row-top">
        <span class="cal-visit-dot" style="background:${colorFor(l.casa_visitada)}"></span>
        <span class="cal-visit-time">${visitTimeLabel(l)}</span>
        <span class="cal-visit-name">${l.contact_name || `Lead #${l.id}`}</span>
        <span class="cal-visit-meta">${DATA.statuses[l.status_id] || ''}</span>
      </div>
      <div class="cal-visit-row-sub">
        <span>${l.casa_visitada || 'Sin casa cargada'}${l.tags.length ? ' · ' + l.tags.join(', ') : ''}</span>
        <a class="cal-visit-link" href="${kommoUrl}" target="_blank" rel="noopener noreferrer">Ver en Kommo ↗</a>
        ${l.phone ? `<a class="cal-visit-link" href="tel:${telHref}">📞 ${l.phone}</a>` : ''}
      </div>
    </div>`;
}

function renderCalendar() {
  const scheduled = DATA.leads.filter(l => l.fecha_visita != null);
  const wrap = document.getElementById('calendarWrap');
  const noteEl = document.getElementById('calendarNote');
  if (!scheduled.length) {
    noteEl.textContent = 'Sin visitas cargadas todavía en Kommo — en cuanto el equipo complete "Fecha Visita" en un lead, va a aparecer acá.';
    wrap.innerHTML = '<p class="empty-note">Sin datos para mostrar.</p>';
    return;
  }
  noteEl.textContent = '';
  const casaColors = buildCasaColorMap(scheduled);
  const colorFor = casa => (casa && casaColors[casa]) || CAL_NO_CASA_COLOR;
  const byDay = {};
  for (const l of scheduled) {
    const k = visitDayKey(l);
    (byDay[k] = byDay[k] || []).push(l);
  }
  if (!calState) {
    const keys = Object.keys(byDay).map(Number).sort((a, b) => a - b);
    const future = keys.find(k => k >= todayKey);
    const anchorKey = future != null ? future : keys[keys.length - 1];
    const d = new Date(anchorKey);
    calState = { view: 'week', y: d.getUTCFullYear(), m: d.getUTCMonth(), weekStart: mondayOf(anchorKey), selectedKey: null };
  }

  const legendHtml = Object.keys(casaColors).length ? `
    <div class="cal-legend">
      ${Object.entries(casaColors).map(([casa, color]) => `<span class="cal-legend-item"><span class="cal-legend-dot" style="background:${color}"></span>${casa}</span>`).join('')}
    </div>` : '';
  const toolbarHtml = `
    <div class="cal-toolbar" role="tablist" aria-label="Vista del calendario">
      <button class="cal-view-btn${calState.view === 'month' ? ' active' : ''}" data-view="month" type="button">Mes</button>
      <button class="cal-view-btn${calState.view === 'week' ? ' active' : ''}" data-view="week" type="button">Semana</button>
    </div>`;

  if (calState.view === 'week') {
    renderCalendarWeek(wrap, toolbarHtml, legendHtml, byDay, colorFor);
  } else {
    renderCalendarMonth(wrap, toolbarHtml, legendHtml, byDay, colorFor);
  }

  wrap.querySelectorAll('.cal-view-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      if (calState.view === btn.dataset.view) return;
      calState.view = btn.dataset.view;
      calState.selectedKey = null;
      renderCalendar();
    });
  });
}

function renderCalendarMonth(wrap, toolbarHtml, legendHtml, byDay, colorFor) {
  const { y, m } = calState;
  const firstOfMonth = dateKey(y, m, 1);
  const firstWeekday = new Date(firstOfMonth).getUTCDay(); // 0=Dom..6=Sáb
  const leadingBlanks = (firstWeekday + 6) % 7; // lunes primero
  const totalDays = daysInMonth(y, m);
  const cells = [];
  for (let i = 0; i < leadingBlanks; i++) cells.push(null);
  for (let d = 1; d <= totalDays; d++) cells.push(dateKey(y, m, d));
  while (cells.length % 7 !== 0) cells.push(null);

  const selectedKey = (calState.selectedKey != null && byDay[calState.selectedKey])
    ? calState.selectedKey : (byDay[todayKey] ? todayKey : null);

  // En pantallas chicas mostramos menos chips por día antes de resumir en "+N más", para que
  // no se desborde la celda -- se relee en cada render así responde a un resize/rotación.
  const maxShown = window.innerWidth <= 380 ? 1 : window.innerWidth <= 480 ? 2 : 3;

  wrap.innerHTML = `
    ${toolbarHtml}
    <div class="cal-nav">
      <button class="cal-nav-btn" id="calPrev" type="button" aria-label="Mes anterior">‹ Anterior</button>
      <div class="cal-nav-label">${CAL_MESES[m]} ${y}</div>
      <button class="cal-nav-btn" id="calNext" type="button" aria-label="Mes siguiente">Siguiente ›</button>
    </div>
    ${legendHtml}
    <div class="cal-grid">
      ${CAL_DOW.map(d => `<div class="cal-dow">${d}</div>`).join('')}
      ${cells.map(k => {
        if (k == null) return '<div class="cal-day other-month"></div>';
        const visits = (byDay[k] || []).slice().sort((a, b) => a.fecha_visita - b.fecha_visita);
        const dayNum = new Date(k).getUTCDate();
        const classes = ['cal-day'];
        if (k === todayKey) classes.push('today');
        if (visits.length) classes.push('has-visits');
        if (k === selectedKey) classes.push('selected');
        const shown = visits.slice(0, maxShown);
        const extra = visits.length - shown.length;
        return `<div class="${classes.join(' ')}" data-day="${k}">
          <span class="cal-day-num">${dayNum}</span>
          ${visits.length ? `
          <div class="cal-day-events">
            ${shown.map(l => `<div class="cal-event"><span class="cal-event-dot" style="background:${colorFor(l.casa_visitada)}"></span><span class="cal-event-time">${visitTimeLabel(l)}</span><span class="cal-event-casa">${l.casa_visitada || 'Visita'}</span></div>`).join('')}
            ${extra > 0 ? `<div class="cal-more">+${extra} más</div>` : ''}
          </div>` : ''}
        </div>`;
      }).join('')}
    </div>
    ${selectedKey != null ? `
    <div class="cal-list">
      <p class="cal-list-title">${keyToLabel(selectedKey)} de ${y} · ${byDay[selectedKey].length} visita${byDay[selectedKey].length === 1 ? '' : 's'}</p>
      ${byDay[selectedKey].slice().sort((a, b) => a.fecha_visita - b.fecha_visita).map(l => renderVisitDetailRow(l, colorFor)).join('')}
    </div>` : ''}
  `;
  document.getElementById('calPrev').addEventListener('click', () => {
    calState.m--; if (calState.m < 0) { calState.m = 11; calState.y--; }
    calState.selectedKey = null;
    renderCalendar();
  });
  document.getElementById('calNext').addEventListener('click', () => {
    calState.m++; if (calState.m > 11) { calState.m = 0; calState.y++; }
    calState.selectedKey = null;
    renderCalendar();
  });
  wrap.querySelectorAll('.cal-day.has-visits').forEach(el => {
    el.addEventListener('click', () => {
      calState.selectedKey = Number(el.dataset.day);
      renderCalendar();
    });
  });
}

// Vista Semana: agenda vertical de 7 días (lunes a domingo), con el detalle completo de cada
// visita ya desplegado (a diferencia de Mes, acá no hace falta click -- entra mucho mejor en
// una pantalla angosta que el grid de 7 columnas).
function renderCalendarWeek(wrap, toolbarHtml, legendHtml, byDay, colorFor) {
  const { weekStart } = calState;
  const days = Array.from({ length: 7 }, (_, i) => addDaysKey(weekStart, i));

  wrap.innerHTML = `
    ${toolbarHtml}
    <div class="cal-nav">
      <button class="cal-nav-btn" id="calPrev" type="button" aria-label="Semana anterior">‹ Anterior</button>
      <div class="cal-nav-label">${weekRangeLabel(weekStart)}</div>
      <button class="cal-nav-btn" id="calNext" type="button" aria-label="Semana siguiente">Siguiente ›</button>
    </div>
    ${legendHtml}
    <div class="cal-week">
      ${days.map((k, i) => {
        const visits = (byDay[k] || []).slice().sort((a, b) => a.fecha_visita - b.fecha_visita);
        const isToday = k === todayKey;
        const dayNum = new Date(k).getUTCDate();
        return `
        <div class="cal-week-day${isToday ? ' today' : ''}${visits.length ? '' : ' empty'}">
          <div class="cal-week-day-head">
            <span class="cal-week-dow">${CAL_DOW[i]}</span>
            <span class="cal-week-daynum">${dayNum}</span>
            ${isToday ? '<span class="cal-week-today-badge">Hoy</span>' : ''}
            ${visits.length ? `<span class="cal-week-count">${visits.length} visita${visits.length === 1 ? '' : 's'}</span>` : ''}
          </div>
          <div class="cal-week-visits">
            ${visits.length ? visits.map(l => renderVisitDetailRow(l, colorFor)).join('') : '<p class="cal-week-empty">Sin visitas</p>'}
          </div>
        </div>`;
      }).join('')}
    </div>
  `;
  document.getElementById('calPrev').addEventListener('click', () => {
    calState.weekStart = addDaysKey(calState.weekStart, -7);
    renderCalendar();
  });
  document.getElementById('calNext').addEventListener('click', () => {
    calState.weekStart = addDaysKey(calState.weekStart, 7);
    renderCalendar();
  });
}

// ============ Tab "Web" (conversiones de coscor.life + analytics GA4) ============

// Mismo caso (1) de ARG_OFFSET_MS que los leads: c.fecha ya pasó por la misma cadena Apps
// Script -> Sheet -> Python (calendar.timegm), así que compara directo, sin corrimiento.
function filterWebContacts(startKey, endKey) {
  const s = startKey / 1000;
  const e = addDaysKey(endKey, 1) / 1000;
  return DATA.web_contacts.filter(c => c.fecha >= s && c.fecha < e);
}
// GA4 ya entrega "date" como string -- mismo criterio que filterMetaDaily.
function filterWebDaily(startKey, endKey) {
  const s = keyToStr(startKey), e = keyToStr(endKey);
  return DATA.web_analytics_daily.filter(r => r.date >= s && r.date <= e);
}
function filterWebPages(startKey, endKey) {
  const s = keyToStr(startKey), e = keyToStr(endKey);
  return DATA.web_analytics_pages.filter(r => r.date >= s && r.date <= e);
}

function minWebDataKey() {
  let minKey = todayKey;
  for (const r of DATA.web_analytics_daily) {
    const [y, m, dd] = r.date.split('-').map(Number);
    const k = dateKey(y, m - 1, dd);
    if (k < minKey) minKey = k;
  }
  return minKey;
}

function fmtDuration(totalSeconds) {
  if (totalSeconds == null || isNaN(totalSeconds)) return '—';
  const s = Math.round(totalSeconds);
  const m = Math.floor(s / 60), sec = s % 60;
  return `${m}:${String(sec).padStart(2, '0')} min`;
}

const WEB_CONTACT_TYPE_ORDER = ['WhatsApp', 'Formulario contacto', 'Formulario inversores'];
const WEB_CONTACT_TYPE_ICON = { 'WhatsApp': '💬', 'Formulario contacto': '✉️', 'Formulario inversores': '💼' };

function renderWebContacts(r, extendToday) {
  const end = extendToday ? Math.max(r.end, todayKey) : r.end;
  const rows = filterWebContacts(r.start, end).slice().sort((a, b) => b.fecha - a.fecha);
  const byTipo = {};
  for (const c of rows) byTipo[c.tipo] = (byTipo[c.tipo] || 0) + 1;
  // Siempre muestra los 3 tipos conocidos (aunque den 0 en el período), más cualquier tipo
  // nuevo que aparezca -- así las tiles no "saltan" de lugar según qué haya en cada período.
  const tiposVistos = [...new Set([...WEB_CONTACT_TYPE_ORDER, ...rows.map(c => c.tipo)])];
  document.getElementById('webContactsKpis').innerHTML = tiposVistos.map(t => `
    <div class="kpi-card">
      <p class="kpi-label">${WEB_CONTACT_TYPE_ICON[t] || '📩'} ${t}</p>
      <div class="kpi-value-row"><span class="kpi-value">${fmtInt(byTipo[t] || 0)}</span></div>
    </div>`).join('');

  document.getElementById('webContactsTable').innerHTML = rows.length ? `
    <thead><tr>
      <th>Fecha</th><th>Tipo</th><th>Canal</th><th>Casa / página</th><th>Dispositivo</th><th>Contacto</th>
    </tr></thead>
    <tbody>
      ${rows.map(c => {
        const fd = new Date(c.fecha * 1000);
        const fechaTxt = `${String(fd.getUTCDate()).padStart(2, '0')}/${String(fd.getUTCMonth() + 1).padStart(2, '0')} ${String(fd.getUTCHours()).padStart(2, '0')}:${String(fd.getUTCMinutes()).padStart(2, '0')}`;
        // WhatsApp es solo un clic -- no hay nombre/email/celular (eso recién llega por chat),
        // a diferencia de los formularios, que sí los piden.
        const contacto = [c.nombre, c.email, c.celular].filter(Boolean).join(' · ')
          || (c.tipo === 'WhatsApp' ? '<span class="no-data">solo clic, sin datos</span>' : '—');
        return `<tr>
          <td data-sort="${c.fecha}">${fechaTxt}</td>
          <td data-sort="${c.tipo}">${WEB_CONTACT_TYPE_ICON[c.tipo] || ''} ${c.tipo}</td>
          <td class="label-cell" data-sort="${c.canal}">${c.canal || '—'}</td>
          <td class="label-cell" data-sort="${c.casa_pagina}">${c.casa_pagina || '—'}${c.motivo_monto ? `<span class="result-caption">${c.motivo_monto}</span>` : ''}</td>
          <td data-sort="${c.dispositivo}">${c.dispositivo || '—'}</td>
          <td data-sort="${c.nombre || c.email || c.celular || ''}">${contacto}</td>
        </tr>`;
      }).join('')}
    </tbody>` : '<tbody><tr><td class="empty-note" style="border-bottom:none;">Sin conversiones de la web en este período.</td></tr></tbody>';
  makeSortable('webContactsTable');
}

// Mismo criterio de agrupación que renderWebContacts, pero por canal en vez de fila por fila --
// para que el gerente de marketing vea de un vistazo de dónde viene el tráfico que convierte
// (Instagram, Google, directo, etc.), sin tener que contar filas a mano en la tabla de detalle.
function renderWebChannels(r, extendToday) {
  const end = extendToday ? Math.max(r.end, todayKey) : r.end;
  const rows = filterWebContacts(r.start, end);
  const byCanal = {};
  for (const c of rows) {
    const canal = c.canal || 'Sin datos';
    const e = byCanal[canal] || { total: 0, porTipo: {} };
    e.total++;
    e.porTipo[c.tipo] = (e.porTipo[c.tipo] || 0) + 1;
    byCanal[canal] = e;
  }
  const canales = Object.entries(byCanal).sort((a, b) => b[1].total - a[1].total);
  const total = rows.length;

  document.getElementById('webChannelsTable').innerHTML = canales.length ? `
    <thead><tr>
      <th>Canal</th><th>Contactos</th><th>% del período</th><th>Por tipo</th>
    </tr></thead>
    <tbody>
      ${canales.map(([canal, e]) => {
        const porTipoTxt = WEB_CONTACT_TYPE_ORDER
          .concat(Object.keys(e.porTipo).filter(t => !WEB_CONTACT_TYPE_ORDER.includes(t)))
          .filter(t => e.porTipo[t])
          .map(t => `${WEB_CONTACT_TYPE_ICON[t] || '📩'} ${e.porTipo[t]}`)
          .join(' · ');
        return `<tr>
          <td class="label-cell" data-sort="${canal}">${canal}</td>
          <td data-sort="${e.total}">${fmtInt(e.total)}</td>
          <td data-sort="${e.total}">${total ? (e.total / total * 100).toFixed(1) : '0.0'}%</td>
          <td data-sort="${canal}">${porTipoTxt}</td>
        </tr>`;
      }).join('')}
    </tbody>` : '<tbody><tr><td class="empty-note" style="border-bottom:none;">Sin conversiones de la web en este período.</td></tr></tbody>';
  makeSortable('webChannelsTable');
}

// link_pagina de "Contactos web" es una URL completa ("https://coscor.life/properties/foo");
// page_path de "WebAnalyticsPages" es solo el path ("/properties/foo") -- hace falta extraer el
// path de la URL completa para poder cruzar ambas fuentes por página/casa.
function pathFromUrl(url) {
  try { return new URL(url).pathname; } catch (e) { return ''; }
}

function renderWebAnalytics(r) {
  const daily = filterWebDaily(r.start, r.end);
  const totSessions = daily.reduce((s, x) => s + x.sessions, 0);
  const totUsers = daily.reduce((s, x) => s + x.active_users, 0);
  const totDuration = daily.reduce((s, x) => s + x.user_engagement_duration, 0);
  const avgDuration = totSessions ? totDuration / totSessions : null;

  document.getElementById('webAnalyticsKpis').innerHTML = `
    <div class="kpi-card">
      <p class="kpi-label">Sesiones</p>
      <div class="kpi-value-row"><span class="kpi-value">${fmtInt(totSessions)}</span></div>
    </div>
    <div class="kpi-card">
      <p class="kpi-label">Usuarios activos</p>
      <div class="kpi-value-row"><span class="kpi-value">${fmtInt(totUsers)}</span></div>
      <p class="kpi-sub">suma por día -- una misma persona que vuelve otro día se cuenta de nuevo</p>
    </div>
    <div class="kpi-card">
      <p class="kpi-label">Tiempo promedio en el sitio</p>
      <div class="kpi-value-row"><span class="kpi-value">${fmtDuration(avgDuration)}</span></div>
      <p class="kpi-sub">por sesión, en el período</p>
    </div>`;

  const pages = filterWebPages(r.start, r.end);
  const byPath = {};
  for (const p of pages) {
    const e = byPath[p.page_path] || { titleViews: {}, views: 0, sessions: 0, duration: 0 };
    e.views += p.screen_page_views; e.sessions += p.sessions; e.duration += p.user_engagement_duration;
    // Un mismo page_path puede traer más de un page_title en el histórico (ej. el sitio
    // anterior en Framer, antes de la migración a Astro, pudo haber usado otro <title> para la
    // misma URL) -- quedarse con "el último visto" mostraba títulos sueltos que no correspondían
    // a esa página (visto en vivo: "/" con el título de la sección de notas). Se queda con el
    // título que acumuló más vistas en el período, que es el que realmente representa esa página.
    if (p.page_title) e.titleViews[p.page_title] = (e.titleViews[p.page_title] || 0) + p.screen_page_views;
    byPath[p.page_path] = e;
  }

  // Contactos de "Contactos web" originados en cada página, mismo período -- ver pathFromUrl().
  const contactsByPath = {};
  for (const c of filterWebContacts(r.start, r.end)) {
    const path = pathFromUrl(c.link_pagina);
    if (path) contactsByPath[path] = (contactsByPath[path] || 0) + 1;
  }

  const pageRows = Object.entries(byPath).sort((a, b) => b[1].views - a[1].views).slice(0, 15);
  document.getElementById('webPagesTable').innerHTML = pageRows.length ? `
    <thead><tr><th>Página</th><th>Vistas</th><th>Sesiones</th><th>Tiempo promedio</th><th>Contactos</th></tr></thead>
    <tbody>
      ${pageRows.map(([path, e]) => {
        const avg = e.sessions ? e.duration / e.sessions : null;
        const titleEntries = Object.entries(e.titleViews).sort((a, b) => b[1] - a[1]);
        const title = titleEntries.length ? titleEntries[0][0] : '';
        const contactosN = contactsByPath[path] || 0;
        return `<tr>
          <td class="label-cell" data-sort="${title || path}">${title || path}<span class="result-caption">${path}</span></td>
          <td data-sort="${e.views}">${fmtInt(e.views)}</td>
          <td data-sort="${e.sessions}">${fmtInt(e.sessions)}</td>
          <td data-sort="${avg ?? ''}">${fmtDuration(avg)}</td>
          <td data-sort="${contactosN}">${fmtInt(contactosN)}</td>
        </tr>`;
      }).join('')}
    </tbody>` : '<tbody><tr><td class="empty-note" style="border-bottom:none;">Sin datos de analytics en este período.</td></tr></tbody>';
  makeSortable('webPagesTable');
}

// Pensada para el gerente de marketing: 1 fila por casa (ficha /properties/<slug>) con visitas,
// contactos generados y tasa de conversión, para priorizar qué casas atraen tráfico pero no
// convierten vs. cuáles sí convierten. Cruza WebAnalyticsPages (visitas) con Contactos web
// (contactos) por página -- ver pathFromUrl(). Una casa con contacto pero sin ninguna vista de
// GA4 en el período (p.ej. si GA4_PROPERTY_ID recién se configuró y hay contactos de antes de
// esa fecha) igual se muestra, agrupada por casa_pagina, para no perderla -- aunque sin vistas
// no se puede calcular una tasa de conversión real (queda en "—").
function renderWebHouses(r, extendToday) {
  const contactsEnd = extendToday ? Math.max(r.end, todayKey) : r.end;
  const pages = filterWebPages(r.start, r.end);
  const byPath = {};
  for (const p of pages) {
    if (!/^\/properties\/./.test(p.page_path)) continue; // solo fichas de casa, no el listado
    const e = byPath[p.page_path] || { titleViews: {}, views: 0 };
    e.views += p.screen_page_views;
    if (p.page_title) e.titleViews[p.page_title] = (e.titleViews[p.page_title] || 0) + p.screen_page_views;
    byPath[p.page_path] = e;
  }

  // Por casa, además del total de contactos, cuántos fueron de cada tipo (WhatsApp/formulario)
  // y de qué canal/fuente vinieron -- para que el gerente de marketing vea de un vistazo no solo
  // CUÁNTO convierte cada casa sino CÓMO (por qué vía) y DE DÓNDE viene ese contacto.
  const contactsByPath = {};
  const contactsByCasaSinPath = {};
  function sumarContacto_(bucket, c) {
    const e = bucket.e;
    e.total++;
    e.porTipo[c.tipo] = (e.porTipo[c.tipo] || 0) + 1;
    const canal = c.canal || 'Sin datos';
    e.porCanal[canal] = (e.porCanal[canal] || 0) + 1;
  }
  for (const c of filterWebContacts(r.start, contactsEnd)) {
    const path = pathFromUrl(c.link_pagina);
    if (path && /^\/properties\/./.test(path)) {
      const e = contactsByPath[path] || { total: 0, porTipo: {}, porCanal: {} };
      sumarContacto_({ e }, c);
      contactsByPath[path] = e;
    } else if (c.casa_pagina) {
      const e = contactsByCasaSinPath[c.casa_pagina] || { total: 0, porTipo: {}, porCanal: {} };
      sumarContacto_({ e }, c);
      contactsByCasaSinPath[c.casa_pagina] = e;
    }
  }
  // "💬 2 · ✉️ 1", igual que en renderWebChannels.
  function porTipoTxt_(porTipo) {
    return WEB_CONTACT_TYPE_ORDER
      .concat(Object.keys(porTipo).filter(t => !WEB_CONTACT_TYPE_ORDER.includes(t)))
      .filter(t => porTipo[t])
      .map(t => `${WEB_CONTACT_TYPE_ICON[t] || '📩'} ${porTipo[t]}`)
      .join(' · ');
  }
  // "Instagram 2 · Directo 1", de mayor a menor -- compacto para no saturar la tabla.
  function porCanalTxt_(porCanal) {
    return Object.entries(porCanal).sort((a, b) => b[1] - a[1]).map(([canal, n]) => `${canal} ${n}`).join(' · ');
  }

  const rows = [];
  const seenTitles = new Set();
  for (const [path, e] of Object.entries(byPath)) {
    const titleEntries = Object.entries(e.titleViews).sort((a, b) => b[1] - a[1]);
    const title = titleEntries.length ? titleEntries[0][0] : path;
    seenTitles.add(title);
    const cc = contactsByPath[path];
    const contactos = cc ? cc.total : 0;
    rows.push({
      title, path, visitas: e.views, contactos, conv: e.views ? contactos / e.views * 100 : null,
      porTipo: cc ? porTipoTxt_(cc.porTipo) : '', porCanal: cc ? porCanalTxt_(cc.porCanal) : '',
    });
  }
  for (const [casa, cc] of Object.entries(contactsByCasaSinPath)) {
    if (seenTitles.has(casa)) continue; // ya contada arriba bajo el mismo nombre
    rows.push({
      title: casa, path: '', visitas: 0, contactos: cc.total, conv: null,
      porTipo: porTipoTxt_(cc.porTipo), porCanal: porCanalTxt_(cc.porCanal),
    });
  }
  rows.sort((a, b) => (b.conv ?? -1) - (a.conv ?? -1) || b.contactos - a.contactos);

  document.getElementById('webHousesTable').innerHTML = rows.length ? `
    <thead><tr><th>Casa</th><th>Visitas</th><th>Contactos</th><th>Por tipo</th><th>Por canal</th><th>Conversión</th></tr></thead>
    <tbody>
      ${rows.map(h => `<tr>
        <td class="label-cell" data-sort="${h.title}">${h.title}${h.path ? `<span class="result-caption">${h.path}</span>` : ''}</td>
        <td data-sort="${h.visitas}">${fmtInt(h.visitas)}</td>
        <td data-sort="${h.contactos}">${fmtInt(h.contactos)}</td>
        <td class="label-cell" data-sort="${h.porTipo}">${h.porTipo || '—'}</td>
        <td class="label-cell" data-sort="${h.porCanal}">${h.porCanal || '—'}</td>
        <td data-sort="${h.conv ?? -1}">${h.conv == null ? '—' : h.conv.toFixed(2) + '%'}</td>
      </tr>`).join('')}
    </tbody>` : '<tbody><tr><td class="empty-note" style="border-bottom:none;">Sin datos de casas en este período.</td></tr></tbody>';
  makeSortable('webHousesTable');
}

// Al igual que los gráficos de "Costos y Resultados", este NO usa el rango r del filtro de
// fecha del header -- muestra siempre todo el historial disponible, por mes.
function computeWebBucketMetrics(b) {
  const sessions = filterWebDaily(b.start, b.end).reduce((s, x) => s + x.sessions, 0);
  return { ...b, sessions };
}

function renderWebSessionsChart() {
  if (!DATA.web_analytics_daily.length) {
    document.getElementById('chartWebSessions').innerHTML = '<p class="chart-empty-note">Sin datos de Google Analytics todavía.</p>';
    return;
  }
  const buckets = buildBuckets(minWebDataKey(), lastCompleteDayKey).map(computeWebBucketMetrics);
  renderLineChart('chartWebSessions', buckets, b => b.sessions, fmtInt);
}

// ============ Tab "Costos y Resultados" ============

// Siempre por mes calendario (pedido explícito del usuario) -- antes alternaba diario/semanal
// según el largo del rango elegido, pero eso hacía que el eje X de "Volumen e inversión en el
// tiempo" cambiara de granularidad según qué filtro estuviera activo. Un bucket puede quedar
// parcial en las puntas (si el rango no arranca/termina justo en el 1º o el último día del mes)
// -- eso es esperado, se sigue viendo bien porque el label solo muestra el mes.
function buildBuckets(startKey, endKey) {
  const buckets = [];
  const startDate = new Date(startKey);
  let y = startDate.getUTCFullYear(), m = startDate.getUTCMonth();
  let cur = startKey;
  while (cur <= endKey) {
    const bEnd = Math.min(dateKey(y, m, daysInMonth(y, m)), endKey);
    buckets.push({ start: cur, end: bEnd });
    m++; if (m > 11) { m = 0; y++; }
    cur = dateKey(y, m, 1);
  }
  return buckets;
}

function bucketLabel(b) {
  const d = new Date(b.start);
  const meses = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  return `${meses[d.getUTCMonth()]} ${d.getUTCFullYear()}`;
}

// Un tick por mes en el eje X (pedido explícito del usuario -- antes solo se veían el primer y
// el último mes). El año solo se marca (showYear) en el primer tick y cada vez que cambia --
// repetirlo en los 6+ ticks no aporta nada y, puesto al lado del mes, se pisa con el tick
// vecino (probado en vivo) -- por eso donde showYear es true el caller lo dibuja en una 2da
// línea abajo del mes en vez de al lado.
function monthAxisLabels(buckets) {
  const meses = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  let prevYear = null;
  return buckets.map(b => {
    const d = new Date(b.start);
    const y = d.getUTCFullYear();
    const showYear = y !== prevYear;
    prevYear = y;
    return { month: meses[d.getUTCMonth()], year: y, showYear };
  });
}

// Arma el <text> (con <tspan> de año en una 2da línea si corresponde) de un tick del eje X --
// lo comparten renderLineChart y renderComboChart. monthY/yearY son las 2 baselines posibles
// (según haya 1 o 2 líneas); ver el padB extra que reservan ambos callers para que la 2da línea
// entre sin recortarse.
function axisMonthTick(x, anchor, label, monthY, yearY) {
  if (!label.showYear) return `<text class="chart-axis-label" x="${x}" y="${yearY}" text-anchor="${anchor}">${label.month}</text>`;
  // dy="16" es un valor de arranque (pensado para los ~14px reales de un chart-card angosto) --
  // applyChartTextScale() lo corrige después de montar, según el ancho real de este gráfico en
  // particular, para que la 2da línea (el año) quede separada en la misma proporción sin
  // importar cuán grande o chico termine el texto.
  return `<text class="chart-axis-label" x="${x}" y="${monthY}" text-anchor="${anchor}">${label.month}<tspan class="chart-axis-year" x="${x}" dy="16">${label.year}</tspan></text>`;
}

// Mide el ancho YA RENDERIZADO del SVG (una chart-card real puede medir desde ~270px, 3 por
// fila en "Costos y Resultados", hasta ~1100px, un chart-card solo ocupando todo el panel en
// "Sesiones por mes") y fija el tamaño de los labels de eje a un tamaño FINAL constante en px --
// sin esto, el mismo font-size en unidades de viewBox se ve ~3x más grande en un gráfico ancho
// que en uno angosto (probado en vivo: 20 unidades = ~14px reales en un caso, ~46px en el otro,
// "en bloques" -- exactamente lo que reportó el usuario en "Sesiones por mes"). CHART_AXIS_PX
// es el tamaño final buscado, elegido para calzar con el resto de los datos chicos del
// dashboard (ver --bar-value, 12.5px).
const CHART_AXIS_PX = 13;
function applyChartTextScale(el, svgEl, viewBoxWidth) {
  const apply = () => {
    // El ancho real da 0 mientras el gráfico está adentro de una pestaña todavía cerrada
    // (display:none en un ancestro -- ej. "Web" no es la pestaña por default) -- con 0 no hay
    // forma de calcular la escala real, así que no se toca nada todavía; el ResizeObserver de
    // abajo vuelve a llamar a esta misma función apenas el gráfico pase a tener ancho de verdad
    // (sea porque se abrió la pestaña o porque cambió el tamaño de la ventana).
    const rect = svgEl.getBoundingClientRect();
    if (!rect.width) return;
    const scale = rect.width / viewBoxWidth;
    const axisSize = CHART_AXIS_PX / scale;
    el.style.setProperty('--chart-axis-size', axisSize.toFixed(2) + 'px');
    // La separación entre el mes y el año (2da línea) tiene que crecer/achicarse en la misma
    // proporción que el tamaño de letra recién fijado, si no queda desproporcionada.
    el.querySelectorAll('.chart-axis-year').forEach(t => t.setAttribute('dy', (axisSize * 0.85).toFixed(2)));
  };
  apply();
  if (window.ResizeObserver) new ResizeObserver(apply).observe(svgEl);
}

// "middle" para todo tick normal (1 línea, angosto -- ver el comentario de monthAxisLabels).
// PERO el tick que además muestra el año (showYear, 2 líneas: mes + año en una 2da línea) es
// bastante más ANCHO que un mes solo -- confirmado en vivo con 10 meses de historial de GA4 (el
// caso de "Costos y Resultados", con menos buckets, nunca lo había destapado): centrado, ese
// tick se pisa contra su vecino inmediato apenas hay varios meses apretados en poco ancho (en
// particular el primer tick de la serie, el más cerca del borde izquierdo -- exactamente donde
// cae showYear la primera vez). Si ese tick ancho es el primero o el último de la serie, no hay
// ningún motivo para mantenerlo centrado: hay margen libre de sobra hacia AFUERA del gráfico
// (el padding lateral) y ningún vecino de ese lado con quien pisarse -- alcanza con anclar el
// texto hacia ese lado libre ('end' en el primero, para que crezca a la izquierda; 'start' en el
// último, para que crezca a la derecha). Un showYear en el MEDIO de la serie (un cambio de año a
// mitad de gráfico) sí tiene vecinos de los 2 lados por igual, así que ahí 'middle' sigue siendo
// lo más razonable -- no hay evidencia hoy de que eso rompa (ningún gráfico de este dashboard
// tiene datos de más de 1 año todavía).
function tickAnchor(label, i, n) {
  if (!label.showYear) return 'middle';
  if (i === 0) return 'end';
  if (i === n - 1) return 'start';
  return 'middle';
}

function computeBucketMetrics(b) {
  const leads = filterLeads(b.start, b.end);
  const metaRows = filterMetaDaily(b.start, b.end);
  let spend = 0, waSpend = 0, conversations = 0;
  for (const row of metaRows) {
    spend += row.spend;
    if (row.campaign_name === 'WHATSAPP') { waSpend += row.spend; conversations += row.conversations; }
  }
  let visit = 0, qualifiedVisit = 0;
  for (const l of leads) {
    if (DATA.qualified_ids.includes(l.status_id)) visit++;
    if (DATA.qualified_visit_ids.includes(l.status_id)) qualifiedVisit++;
  }
  return { ...b, leads: leads.length, spend, waSpend, conversations, visit, qualifiedVisit };
}

// Gráfico de línea minimalista en SVG a mano (sin librerías externas) con hover: crosshair +
// tooltip por punto. buckets ya vienen con las métricas calculadas (computeBucketMetrics).
function renderLineChart(containerId, buckets, getValue, fmt) {
  const el = document.getElementById(containerId);
  const points = buckets.map(b => ({ x: (b.start + b.end) / 2, label: bucketLabel(b), value: getValue(b) }));
  const valid = points.filter(p => p.value != null && !isNaN(p.value) && isFinite(p.value));
  if (valid.length < 2) {
    el.innerHTML = '<p class="chart-empty-note">No hay suficientes datos en este período para graficar una tendencia.</p>';
    return;
  }
  const W = 480, H = 150, padL = 70, padR = 10, padT = 24, padB = 34; // padB: lugar para el tick de 2 líneas (mes + año)
  const xs = points.map(p => p.x);
  const minX = Math.min(...xs), maxX = Math.max(...xs);
  const vals = valid.map(p => p.value);
  const minY = 0, maxY = Math.max(...vals) * 1.15 || 1;
  const xScale = x => padL + (x - minX) / ((maxX - minX) || 1) * (W - padL - padR);
  const yScale = y => H - padB - (y - minY) / ((maxY - minY) || 1) * (H - padT - padB);

  let pathD = '';
  points.forEach((p, i) => {
    if (p.value == null) return;
    const cmd = (i === 0 || points[i - 1].value == null) ? 'M' : 'L';
    pathD += `${cmd} ${xScale(p.x).toFixed(1)} ${yScale(p.value).toFixed(1)} `;
  });

  // Eje Y: versión compacta (ej. "$125k", o "2k" si fmt no es un formato de plata) — con el
  // font-size grande que necesita el gráfico para leerse bien, el valor completo no entra en
  // el margen izquierdo. compactAxisFmt (reutilizada de renderComboChart) decide solo si
  // anteponer "$" mirando si fmt(0) ya lo trae -- antes esto SIEMPRE anteponía "$", lo cual
  // estaba bien mientras renderLineChart solo se usaba para costos (fmtARS), pero rompía
  // cualquier métrica en cantidad simple (ej. sesiones de GA4, fmtInt) mostrando "$2k" donde
  // debía decir "2k".
  const fmtAxis = y => compactAxisFmt(y, fmt);
  const gridLines = [0, 0.5, 1].map(f => {
    const y = minY + (maxY - minY) * f;
    const yy = yScale(y).toFixed(1);
    // El label de la línea "0" se salta -- queda pegado en la esquina inferior izquierda,
    // justo donde ahora también vive el 1er tick del eje X (mes+año en 2 líneas) desde que se
    // agregó un tick por mes, y se pisaban (probado en vivo). El "0" ya se entiende solo: es
    // la base del gráfico.
    // dominant-baseline="middle" centra el texto en su propio y, sin un offset manual (como el
    // viejo "+6", pensado para un font-size que ya no es fijo -- ver applyChartTextScale()) --
    // queda centrado sin importar qué tamaño final termine teniendo la letra.
    const label = f === 0 ? '' :
      `<text class="chart-axis-label" x="${padL - 10}" y="${yy}" text-anchor="end" dominant-baseline="middle">${fmtAxis(y)}</text>`;
    return `<line class="chart-gridline" x1="${padL}" x2="${W - padR}" y1="${yy}" y2="${yy}"/>${label}`;
  }).join('');

  // "middle" para todos los ticks de 1 línea (con un tick por mes, centrado se ve prolijo y no
  // se pisa con el vecino) -- pero el tick que muestra el año (2 líneas, más ancho) se ancla
  // hacia afuera cuando es el primero o el último de la serie -- ver tickAnchor().
  const axisLabels = monthAxisLabels(buckets);
  const xLabels = points.map((p, i) => axisMonthTick(xScale(p.x).toFixed(1), tickAnchor(axisLabels[i], i, points.length), axisLabels[i], H - 16, H - 4)).join('');

  // Puntos SIEMPRE visibles en cada mes con dato real (antes solo existía un punto invisible
  // para capturar el hover -- sin pasar el mouse, no había forma de ver dónde caía cada valor;
  // en el celular, sin hover, no se veía nunca ninguno). chart-pt sigue existiendo aparte, más
  // grande y transparente, solo para agrandar el área donde engancha el mouse/dedo.
  const visibleDotsHtml = points.map((p, i) => p.value == null ? '' :
    `<circle class="chart-dot" cx="${xScale(p.x).toFixed(1)}" cy="${yScale(p.value).toFixed(1)}" r="3"/>`
  ).join('');
  const dotsHtml = points.map((p, i) => p.value == null ? '' :
    `<circle class="chart-pt" data-i="${i}" cx="${xScale(p.x).toFixed(1)}" cy="${yScale(p.value).toFixed(1)}" r="10" fill="transparent"/>`
  ).join('');

  el.innerHTML = `<div class="chart-wrap">
    <svg class="chart-svg" viewBox="0 0 ${W} ${H}">
      ${gridLines}
      <path class="chart-line" d="${pathD.trim()}"/>
      ${visibleDotsHtml}
      ${xLabels}
      <line class="chart-hover-line" id="${containerId}-hoverline" x1="0" x2="0" y1="${padT}" y2="${H - padB}" style="display:none"/>
      <circle class="chart-hover-dot" id="${containerId}-hoverdot" r="4" style="display:none"/>
      ${dotsHtml}
    </svg>
    <div class="chart-tooltip" id="${containerId}-tooltip" style="display:none"></div>
  </div>`;

  const wrapEl = el.querySelector('.chart-wrap');
  const svgEl = el.querySelector('svg');
  applyChartTextScale(el, svgEl, W);
  const hoverLine = el.querySelector(`#${containerId}-hoverline`);
  const hoverDot = el.querySelector(`#${containerId}-hoverdot`);
  const tooltip = el.querySelector(`#${containerId}-tooltip`);
  el.querySelectorAll('.chart-pt').forEach(c => {
    const show = () => {
      const i = +c.dataset.i;
      const p = points[i];
      if (p.value == null) return;
      const cx = c.getAttribute('cx'), cy = c.getAttribute('cy');
      hoverLine.setAttribute('x1', cx); hoverLine.setAttribute('x2', cx); hoverLine.style.display = '';
      hoverDot.setAttribute('cx', cx); hoverDot.setAttribute('cy', cy); hoverDot.style.display = '';
      const wrapRect = wrapEl.getBoundingClientRect();
      const svgRect = svgEl.getBoundingClientRect();
      const scaleX = svgRect.width / W, scaleY = svgRect.height / H;
      tooltip.style.left = ((svgRect.left - wrapRect.left) + cx * scaleX) + 'px';
      tooltip.style.top = ((svgRect.top - wrapRect.top) + cy * scaleY) + 'px';
      tooltip.style.display = '';
      tooltip.textContent = `${p.label} · ${fmt(p.value)}`;
    };
    c.addEventListener('mouseenter', show);
    c.addEventListener('mousemove', show);
    c.addEventListener('mouseleave', () => { hoverLine.style.display = 'none'; hoverDot.style.display = 'none'; tooltip.style.display = 'none'; });
  });
}

// Versión compacta de un valor de eje (ej. "$125k", "3.4k") -- mira si el formatter completo
// (fmtARS o fmtInt) devuelve algo con "$" para decidir si el resultado lleva signo pesos.
function compactAxisFmt(v, fullFmt) {
  const isMoney = fullFmt(0).startsWith('$');
  const abs = Math.abs(v);
  if (isMoney) {
    if (abs >= 1000000) return '$' + (v / 1000000).toFixed(1).replace(/\.0$/, '') + 'M';
    if (abs >= 1000) return '$' + Math.round(v / 1000) + 'k';
    return fullFmt(v);
  }
  if (abs >= 1000) return Math.round(v / 1000) + 'k';
  return fullFmt(v);
}

// Gráfico combinado barras + línea, con eje X categórico (1 categoría por bucket) y DOS ejes Y
// (barras a la izquierda, línea a la derecha) -- pedido explícito del usuario con una imagen de
// referencia. Es una excepción deliberada a la regla general de "nunca 2 ejes Y" (el calibrado
// de 2 ejes puede insinuar una correlación que no está en los datos): para no caer en esa
// trampa, el texto de los ejes se queda neutro (mismo ink-muted que el resto del dashboard, sin
// colorear según la serie) y la identificación de cada serie se hace 100% por la leyenda de
// arriba + el tooltip al pasar el mouse, que siempre muestra los 2 valores exactos juntos.
function renderComboChart(containerId, buckets, barGetter, lineGetter, barLabel, lineLabel, barFmt, lineFmt) {
  const el = document.getElementById(containerId);
  const items = buckets.map(b => ({ label: bucketLabel(b), barVal: barGetter(b), lineVal: lineGetter(b) }));
  const validBar = items.filter(p => p.barVal != null && !isNaN(p.barVal));
  const validLine = items.filter(p => p.lineVal != null && !isNaN(p.lineVal));
  if (items.length < 2 || (!validBar.length && !validLine.length)) {
    el.innerHTML = '<p class="chart-empty-note">No hay suficientes datos en este período para graficar.</p>';
    return;
  }
  const W = 480, H = 150, padL = 58, padR = 58, padT = 24, padB = 34; // padB: lugar para el tick de 2 líneas (mes + año)
  const n = items.length;
  const innerW = W - padL - padR;
  const colW = innerW / n;
  const barW = Math.max(2, colW * 0.55);
  const xCenter = i => padL + colW * (i + 0.5);

  const maxBar = (Math.max(0, ...validBar.map(p => p.barVal)) || 1) * 1.15;
  const maxLine = (Math.max(0, ...validLine.map(p => p.lineVal)) || 1) * 1.15;
  const yBar = v => H - padB - (v / maxBar) * (H - padT - padB);
  const yLine = v => H - padB - (v / maxLine) * (H - padT - padB);

  const gridLines = [0, 0.5, 1].map(f => {
    const yy = (padT + (H - padT - padB) * (1 - f)).toFixed(1);
    // dominant-baseline="middle" en vez de un offset fijo ("+6") -- ver el mismo cambio y su
    // motivo en renderLineChart.
    return `<line class="chart-gridline" x1="${padL}" x2="${W - padR}" y1="${yy}" y2="${yy}"/>
      <text class="chart-axis-label" x="${padL - 8}" y="${yy}" text-anchor="end" dominant-baseline="middle">${compactAxisFmt(maxBar * f, barFmt)}</text>
      <text class="chart-axis-label" x="${W - padR + 8}" y="${yy}" text-anchor="start" dominant-baseline="middle">${compactAxisFmt(maxLine * f, lineFmt)}</text>`;
  }).join('');

  const barsHtml = items.map((p, i) => {
    if (p.barVal == null || isNaN(p.barVal)) return '';
    const x = xCenter(i) - barW / 2;
    const y = yBar(p.barVal);
    const h = Math.max(0, (H - padB) - y);
    return `<rect class="combo-bar" data-i="${i}" x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${barW.toFixed(1)}" height="${h.toFixed(1)}" rx="3"/>`;
  }).join('');

  let pathD = '';
  items.forEach((p, i) => {
    if (p.lineVal == null || isNaN(p.lineVal)) return;
    const prevInvalid = i === 0 || items[i - 1].lineVal == null || isNaN(items[i - 1].lineVal);
    pathD += `${prevInvalid ? 'M' : 'L'} ${xCenter(i).toFixed(1)} ${yLine(p.lineVal).toFixed(1)} `;
  });

  // Ver tickAnchor() -- mismo criterio que renderLineChart (centrado salvo el tick con año,
  // en los bordes de la serie, que se ancla hacia afuera para no pisar al vecino).
  const axisLabels = monthAxisLabels(buckets);
  const xLabels = items.map((p, i) => axisMonthTick(xCenter(i).toFixed(1), tickAnchor(axisLabels[i], i, items.length), axisLabels[i], H - 16, H - 4)).join('');

  const hitRectsHtml = items.map((p, i) => {
    const x = padL + colW * i;
    return `<rect class="chart-hit" data-i="${i}" x="${x.toFixed(1)}" y="${padT}" width="${colW.toFixed(1)}" height="${(H - padT - padB).toFixed(1)}" fill="transparent"/>`;
  }).join('');

  el.innerHTML = `
    <div class="combo-legend">
      <span class="combo-legend-item"><span class="combo-legend-swatch bar"></span>${barLabel}</span>
      <span class="combo-legend-item"><span class="combo-legend-swatch line"></span>${lineLabel}</span>
    </div>
    <div class="chart-wrap">
      <svg class="chart-svg" viewBox="0 0 ${W} ${H}">
        ${gridLines}
        ${barsHtml}
        <path class="chart-line" d="${pathD.trim()}"/>
        ${xLabels}
        <line class="chart-hover-line" id="${containerId}-hoverline" x1="0" x2="0" y1="${padT}" y2="${H - padB}" style="display:none"/>
        <circle class="chart-hover-dot" id="${containerId}-hoverdot" r="4" style="display:none"/>
        ${hitRectsHtml}
      </svg>
      <div class="chart-tooltip" id="${containerId}-tooltip" style="display:none"></div>
    </div>`;

  const wrapEl = el.querySelector('.chart-wrap');
  const svgEl = el.querySelector('svg');
  applyChartTextScale(el, svgEl, W);
  const hoverLine = el.querySelector(`#${containerId}-hoverline`);
  const hoverDot = el.querySelector(`#${containerId}-hoverdot`);
  const tooltip = el.querySelector(`#${containerId}-tooltip`);
  el.querySelectorAll('.chart-hit').forEach(hit => {
    const show = () => {
      const i = +hit.dataset.i;
      const p = items[i];
      const cx = xCenter(i);
      hoverLine.setAttribute('x1', cx); hoverLine.setAttribute('x2', cx); hoverLine.style.display = '';
      el.querySelectorAll('.combo-bar').forEach(r => r.classList.toggle('hovered', +r.dataset.i === i));
      if (p.lineVal != null && !isNaN(p.lineVal)) {
        hoverDot.setAttribute('cx', cx); hoverDot.setAttribute('cy', yLine(p.lineVal).toFixed(1)); hoverDot.style.display = '';
      } else {
        hoverDot.style.display = 'none';
      }
      const wrapRect = wrapEl.getBoundingClientRect();
      const svgRect = svgEl.getBoundingClientRect();
      const scaleX = svgRect.width / W, scaleY = svgRect.height / H;
      tooltip.style.left = ((svgRect.left - wrapRect.left) + cx * scaleX) + 'px';
      tooltip.style.top = ((svgRect.top - wrapRect.top) + padT * scaleY) + 'px';
      tooltip.style.display = '';
      const barText = p.barVal != null && !isNaN(p.barVal) ? barFmt(p.barVal) : '—';
      const lineText = p.lineVal != null && !isNaN(p.lineVal) ? lineFmt(p.lineVal) : '—';
      tooltip.innerHTML = `<b>${p.label}</b><br>${barLabel}: ${barText}<br>${lineLabel}: ${lineText}`;
    };
    hit.addEventListener('mouseenter', show);
    hit.addEventListener('mousemove', show);
    hit.addEventListener('mouseleave', () => {
      hoverLine.style.display = 'none'; hoverDot.style.display = 'none'; tooltip.style.display = 'none';
      el.querySelectorAll('.combo-bar').forEach(r => r.classList.remove('hovered'));
    });
  });
}

function renderInvestmentTable(buckets) {
  const el = document.getElementById('investmentTable');
  if (!buckets.length) {
    el.innerHTML = '<tbody><tr><td class="empty-note" style="border-bottom:none;">Sin datos en este período.</td></tr></tbody>';
    return;
  }
  el.innerHTML = `
    <thead><tr>
      <th>Período</th><th>Inversión</th>
      <th>Leads nuevos</th><th>Costo / lead</th>
      <th>Visitas</th><th>Costo / visita</th>
      <th>Visita calificada</th><th>Costo / visita calif.</th>
      <th>Conversaciones</th><th>Costo / conversación*</th>
    </tr></thead>
    <tbody>
      ${buckets.map((b, i) => {
        const costLead = b.leads ? b.spend / b.leads : null;
        const costVisit = b.visit ? b.spend / b.visit : null;
        const costQualVisit = b.qualifiedVisit ? b.spend / b.qualifiedVisit : null;
        const costConv = b.conversations ? b.waSpend / b.conversations : null;
        // Comparativa vs. el mes anterior (fila de arriba, ya que buckets viene ordenado
        // cronológicamente) -- mismo componente kpi-delta que usan las tarjetas de arriba. La
        // 1ra fila no tiene mes anterior con el que compararse, así que va sin badge.
        const prev = i > 0 ? buckets[i - 1] : null;
        const prevCostLead = prev && prev.leads ? prev.spend / prev.leads : null;
        const prevCostVisit = prev && prev.visit ? prev.spend / prev.visit : null;
        const prevCostQualVisit = prev && prev.qualifiedVisit ? prev.spend / prev.qualifiedVisit : null;
        const prevCostConv = prev && prev.conversations ? prev.waSpend / prev.conversations : null;
        const mom = (curVal, prevVal, higherIsGood) => prev ? deltaBadge(curVal, prevVal ?? 0, higherIsGood) : '';
        return `<tr>
        <td class="label-cell" data-sort="${b.start}">${bucketLabel(b)}</td>
        <td data-sort="${b.spend}">${fmtARS(b.spend)} ${mom(b.spend, prev?.spend, null)}</td>
        <td data-sort="${b.leads}">${fmtInt(b.leads)} ${mom(b.leads, prev?.leads, true)}</td>
        <td data-sort="${costLead ?? ''}">${costLead != null ? fmtARS(costLead) : '—'} ${costLead != null ? mom(costLead, prevCostLead, false) : ''}</td>
        <td data-sort="${b.visit}">${fmtInt(b.visit)} ${mom(b.visit, prev?.visit, true)}</td>
        <td data-sort="${costVisit ?? ''}">${costVisit != null ? fmtARS(costVisit) : '—'} ${costVisit != null ? mom(costVisit, prevCostVisit, false) : ''}</td>
        <td data-sort="${b.qualifiedVisit}">${fmtInt(b.qualifiedVisit)} ${mom(b.qualifiedVisit, prev?.qualifiedVisit, true)}</td>
        <td data-sort="${costQualVisit ?? ''}">${costQualVisit != null ? fmtARS(costQualVisit) : '—'} ${costQualVisit != null ? mom(costQualVisit, prevCostQualVisit, false) : ''}</td>
        <td data-sort="${b.conversations}">${fmtInt(b.conversations)} ${mom(b.conversations, prev?.conversations, true)}</td>
        <td data-sort="${costConv ?? ''}">${costConv != null ? fmtARS(costConv) : '—'} ${costConv != null ? mom(costConv, prevCostConv, false) : ''}</td>
      </tr>`;
      }).join('')}
    </tbody>`;
  makeSortable('investmentTable');
}

// Reglas simples, recalculadas en cada render — funcionan como un mini reporte automático
// que se ajusta solo al rango de fechas elegido (semanal si filtrás "últimos 7 días",
// mensual si filtrás "el mes pasado", etc.).
function computeRecommendations(r, curLeads, curMeta, curAgg, prevAgg, prevMeta) {
  const items = [];
  const MIN_VISITS = 2, MIN_CONVERSATIONS = 5;

  // Mejor / peor desarrollo por costo por visita — exige un piso de inversión además de
  // visitas mínimas, para no comparar un desarrollo casi sin presupuesto de prueba contra
  // uno con inversión real (el "más barato" de un canal apenas testeado no es un ganador
  // confiable, solo tiene pocos datos).
  const MIN_SPEND_FOR_RECO = 15000;
  const devLeads = devLeadsByTagAndQualified(curLeads);
  const devRows = Object.entries(DATA.adset_to_dev).map(([adset, dev]) => {
    const spend = curMeta.byAdset[adset]?.spend || 0;
    const l = devLeads[dev] || { leads: 0, qualified: 0 };
    return { dev, spend, qualified: l.qualified, costVisit: l.qualified ? spend / l.qualified : null };
  }).filter(d => d.spend >= MIN_SPEND_FOR_RECO && d.qualified >= MIN_VISITS);
  if (devRows.length >= 2) {
    const sorted = [...devRows].sort((a, b) => a.costVisit - b.costVisit);
    const best = sorted[0], worst = sorted[sorted.length - 1];
    if (best.dev !== worst.dev && worst.costVisit > best.costVisit) {
      const mult = worst.costVisit / best.costVisit;
      const multLabel = mult >= 20 ? 'varias veces' : `${mult.toFixed(1)}×`;
      items.push({ icon: '🟢', html: `<b>${best.dev}</b> tiene el mejor costo por visita del período: ${fmtARS(best.costVisit)} (${fmtInt(best.qualified)} visitas, ${fmtARS(best.spend)} invertidos). Buen candidato para reforzar presupuesto.` });
      items.push({ icon: '🔴', html: `<b>${worst.dev}</b> tiene el peor costo por visita: ${fmtARS(worst.costVisit)} — ${multLabel} más caro que ${best.dev}. Vale la pena revisar creatividad, segmentación o bajarle presupuesto.` });
    }
  }

  // Mejor / peor grupo de anuncios por costo por conversación de WhatsApp
  const waAdsets = aggregateWhatsappByAdset(filterMetaDaily(r.start, r.end));
  const waRows = Object.entries(waAdsets).filter(([, a]) => a.conversations >= MIN_CONVERSATIONS);
  if (waRows.length >= 2) {
    const sorted = [...waRows].sort((a, b) => (a[1].spend / a[1].conversations) - (b[1].spend / b[1].conversations));
    const [bestName, bestA] = sorted[0], [worstName, worstA] = sorted[sorted.length - 1];
    if (bestName !== worstName) {
      items.push({ icon: '💬', html: `En WhatsApp, <b>${bestName}</b> tiene el costo por conversación más bajo (${fmtARS(bestA.spend / bestA.conversations)}) y <b>${worstName}</b> el más alto (${fmtARS(worstA.spend / worstA.conversations)}).` });
    }
  }

  // Tendencia del costo por visita vs. el período anterior
  if (r.prevStart !== null) {
    const curCV = curAgg.qualified ? curMeta.spend / curAgg.qualified : null;
    const prevCV = prevAgg.qualified ? prevMeta.spend / prevAgg.qualified : null;
    if (curCV != null && prevCV) {
      const change = (curCV - prevCV) / prevCV * 100;
      if (Math.abs(change) >= 15) {
        items.push({ icon: change > 0 ? '📈' : '📉',
          html: `El costo por visita general ${change > 0 ? 'subió' : 'bajó'} ${Math.abs(change).toFixed(0)}% vs. el período anterior (${fmtARS(prevCV)} → ${fmtARS(curCV)}).` });
      }
    }
  }

  if (curAgg.qualified < 5) {
    items.push({ icon: 'ℹ️', html: `Muestra chica en este período (${fmtInt(curAgg.qualified)} visitas) — las recomendaciones son más confiables con más volumen. Probá con un rango más amplio (ej. "Todo el período").` });
  }

  return items;
}

function renderRecommendations(items) {
  const el = document.getElementById('recommendations');
  el.innerHTML = items.length
    ? `<div class="reco-list">${items.map(it => `<div class="reco-item"><span class="reco-icon">${it.icon}</span><span>${it.html}</span></div>`).join('')}</div>`
    : '<p class="empty-note">No hay suficientes datos todavía para generar recomendaciones en este período.</p>';
}

function delta(curr, prev) {
  if (prev === 0 || prev === null || prev === undefined) {
    if (curr === 0) return { pct: null, dir: 0 };
    return { pct: null, dir: 1, isNew: true };
  }
  const pct = (curr - prev) / prev * 100;
  return { pct, dir: pct > 0 ? 1 : (pct < 0 ? -1 : 0) };
}

function deltaBadge(curr, prev, higherIsGood) {
  const d = delta(curr, prev);
  if (d.pct === null && !d.isNew) return '<span class="kpi-delta neutral">sin cambios</span>';
  if (d.isNew) return '<span class="kpi-delta neutral">nuevo</span>';
  const arrow = d.dir >= 0 ? '▲' : '▼';
  let cls = 'neutral';
  if (higherIsGood !== null) {
    const isGood = higherIsGood ? d.dir >= 0 : d.dir <= 0;
    cls = isGood ? 'good' : 'bad';
  }
  return `<span class="kpi-delta ${cls}">${arrow} ${Math.abs(d.pct).toFixed(0)}%</span>`;
}

const FUNNEL_ORDER = Object.keys(DATA.status_order)
  .filter(id => Number(id) !== DATA.won_id && Number(id) !== DATA.lost_id)
  .sort((a, b) => DATA.status_order[a] - DATA.status_order[b]);

// rangeKeyOrRange es normalmente la key de un preset (string, busca en RANGES), pero también
// acepta un objeto range armado a mano ({ label, start, end, prevStart: null, prevEnd: null })
// -- lo usa el filtro de fecha personalizado (Desde/Hasta) del header, que no tiene key en
// RANGES. Sin comparación con período anterior para un rango personalizado (ambiguo qué período
// "anterior" corresponde a un rango arbitrario), igual que "Todo el período".
function render(rangeKeyOrRange) {
  const isCustom = typeof rangeKeyOrRange !== 'string';
  const r = isCustom ? rangeKeyOrRange : RANGES[rangeKeyOrRange];
  const noPrev = r.prevStart === null;
  // Contactos web llega en tiempo real por webhook (no por sync diaria como Leads/Meta/GA4),
  // así que "hoy" ahí SÍ está completo -- a diferencia del resto, conviene mostrarlo ya. Se
  // extiende el fin del rango a hoy en los períodos "abiertos hacia el presente" (todo el
  // período, últimos 7/30 días, este mes hasta la fecha): su `end` normal ya apunta a
  // lastCompleteDayKey (ayer), así que extenderlo a hoy sigue siendo justo "lo que llevamos
  // de ese rango". "Ayer" y "el mes pasado" apuntan a un día/mes fijo del pasado -- sumarles
  // hoy les cambiaría el significado, así que esos (y cualquier rango personalizado, ya
  // elegido explícitamente por quien mira el dashboard) quedan como están.
  const extendContactsToday = !isCustom && rangeKeyOrRange !== 'yesterday' && rangeKeyOrRange !== 'lastMonth';
  document.querySelectorAll('.filter-btn').forEach(b => b.classList.toggle('active', !isCustom && b.dataset.range === rangeKeyOrRange));
  document.getElementById('customRangeBar').classList.toggle('active', isCustom);

  const curLeads = filterLeads(r.start, r.end);
  const prevLeads = noPrev ? [] : filterLeads(r.prevStart, r.prevEnd);
  const curMeta = aggregateMeta(filterMetaDaily(r.start, r.end));
  const prevMeta = aggregateMeta(noPrev ? [] : filterMetaDaily(r.prevStart, r.prevEnd));
  const curAgg = aggregateLeads(curLeads);
  const prevAgg = aggregateLeads(prevLeads);
  const badge = (curVal, prevVal, higherIsGood) => noPrev ? '' : deltaBadge(curVal, prevVal ?? 0, higherIsGood);

  document.getElementById('rangeCaption').textContent = noPrev
    ? `${keyToLabel(r.start)} – ${keyToLabel(r.end)}${isCustom ? ' · rango personalizado' : ' · todo el historial disponible'}`
    : `${keyToLabel(r.start)} – ${keyToLabel(r.end)} · vs. ${keyToLabel(r.prevStart)} – ${keyToLabel(r.prevEnd)}`;

  // ---- KPIs ----
  // "Con visita" / "sin visita" reemplaza al ganado/perdido literal de Kommo (casi no se usan
  // esos 2 estados) — acá "ganado" = llegó a hacer una visita, "perdido" = el resto.
  const noVisit = curAgg.total - curAgg.qualified;
  const qualRate = curAgg.total ? curAgg.qualified / curAgg.total * 100 : null;
  const prevQualRate = prevAgg.total ? prevAgg.qualified / prevAgg.total * 100 : null;
  // "Visita calificada" (22/8): sub-conjunto más estricto de "con visita" — solo 2da reunión,
  // negociación o ganado (sin contar la primera visita/reunión).
  const qualVisitRate = curAgg.total ? curAgg.qualifiedVisit / curAgg.total * 100 : null;
  const prevQualVisitRate = prevAgg.total ? prevAgg.qualifiedVisit / prevAgg.total * 100 : null;
  const whatsappCur = curMeta.byCampaign['WHATSAPP'] || { spend: 0, conversations: 0 };
  const whatsappPrev = prevMeta.byCampaign['WHATSAPP'] || { spend: 0, conversations: 0 };
  const cpcCur = whatsappCur.conversations ? whatsappCur.spend / whatsappCur.conversations : null;
  const cpcPrev = whatsappPrev.conversations ? whatsappPrev.spend / whatsappPrev.conversations : null;
  // Tasa de conversión sobre conversaciones de WhatsApp: de las conversaciones que arrancó
  // Meta, cuántas terminaron siendo un lead con visita en Kommo.
  const waConvRate = whatsappCur.conversations ? curAgg.qualified / whatsappCur.conversations * 100 : null;
  const prevWaConvRate = whatsappPrev.conversations ? prevAgg.qualified / whatsappPrev.conversations * 100 : null;
  // Costo por visita / visita calificada: toda la inversión de Meta del período (no solo
  // WhatsApp) dividida por los leads con visita — cuánto sale, en total, conseguir una.
  const costPerVisitCur = curAgg.qualified ? curMeta.spend / curAgg.qualified : null;
  const costPerVisitPrev = prevAgg.qualified ? prevMeta.spend / prevAgg.qualified : null;
  const costPerQualVisitCur = curAgg.qualifiedVisit ? curMeta.spend / curAgg.qualifiedVisit : null;
  const costPerQualVisitPrev = prevAgg.qualifiedVisit ? prevMeta.spend / prevAgg.qualifiedVisit : null;

  const kpiGroups = [
    { title: 'Leads', accent: 'var(--accent-teal)', items: [
      { label: 'Leads generados', value: fmtInt(curAgg.total), badge: badge(curAgg.total, prevAgg.total, true),
        sub: `${fmtInt(curAgg.qualified)} con visita · ${fmtInt(noVisit)} sin visita` },
      { label: 'Leads con visita', value: fmtInt(curAgg.qualified), badge: badge(curAgg.qualified, prevAgg.qualified, true),
        sub: `${fmtPct(qualRate)} del total · visita, reunión, negociación o ganado` },
      { label: 'Leads con visita calificada', value: fmtInt(curAgg.qualifiedVisit), badge: badge(curAgg.qualifiedVisit, prevAgg.qualifiedVisit, true),
        sub: `${fmtPct(qualVisitRate)} del total · 2da reunión, negociación o ganado` },
    ]},
    { title: 'Tasas de conversión', accent: 'var(--accent-blue)', sortDir: 'desc', items: [
      { label: 'Tasa de conversión (visita)', value: fmtPct(qualRate), badge: qualRate === null ? '' : badge(qualRate, prevQualRate, true),
        sub: 'leads con visita / total de leads', sortValue: qualRate },
      { label: 'Tasa de conversión (visita calificada)', value: fmtPct(qualVisitRate), badge: qualVisitRate === null ? '' : badge(qualVisitRate, prevQualVisitRate, true),
        sub: 'leads con visita calificada / total de leads', sortValue: qualVisitRate },
      { label: 'Tasa de conversión (WhatsApp)', value: fmtPct(waConvRate), badge: waConvRate === null ? '' : badge(waConvRate, prevWaConvRate, true),
        sub: waConvRate === null ? 'sin conversaciones en el período' : `${fmtInt(curAgg.qualified)} con visita / ${fmtInt(whatsappCur.conversations)} conversaciones`, sortValue: waConvRate },
    ]},
    { title: 'Meta Ads', accent: 'var(--good)', items: [
      { label: 'Inversión en Meta Ads', value: fmtARS(curMeta.spend), badge: badge(curMeta.spend, prevMeta.spend, null),
        sub: `${fmtInt(curMeta.impressions)} impresiones` },
      { label: 'Conversaciones de WhatsApp', value: fmtInt(whatsappCur.conversations), badge: badge(whatsappCur.conversations, whatsappPrev.conversations, true),
        sub: 'Meta Ads · campaña de conversión' },
    ]},
    { title: 'Costo por resultado', accent: 'var(--ink-muted)', sortDir: 'asc', items: [
      { label: 'Costo por visita', value: costPerVisitCur === null ? '—' : fmtARS(costPerVisitCur), badge: costPerVisitCur === null ? '' : badge(costPerVisitCur, costPerVisitPrev, false),
        sub: 'inversión total en Meta Ads / leads con visita', sortValue: costPerVisitCur },
      { label: 'Costo por visita calificada', value: costPerQualVisitCur === null ? '—' : fmtARS(costPerQualVisitCur), badge: costPerQualVisitCur === null ? '' : badge(costPerQualVisitCur, costPerQualVisitPrev, false),
        sub: 'inversión total en Meta Ads / leads con visita calificada', sortValue: costPerQualVisitCur },
      { label: 'Costo por conversación', value: cpcCur === null ? '—' : fmtARS(cpcCur), badge: cpcCur === null ? '' : badge(cpcCur, cpcPrev, false),
        sub: 'inversión en WhatsApp / conversaciones', sortValue: cpcCur },
    ]},
  ];
  // "Tasas de conversión" (mayor a menor) y "Costo por resultado" (menor a mayor) se ordenan
  // según el valor real del período (no un orden fijo) — los sin dato (—) siempre al final.
  kpiGroups.forEach(g => {
    if (!g.sortDir) return;
    const sign = g.sortDir === 'desc' ? -1 : 1;
    g.items.sort((a, b) => {
      const av = a.sortValue, bv = b.sortValue;
      if (av == null && bv == null) return 0;
      if (av == null) return 1;
      if (bv == null) return -1;
      return (av - bv) * sign;
    });
  });
  document.getElementById('kpiGrid').innerHTML = kpiGroups.map(g => `
    <div class="kpi-section">
      <div class="kpi-section-head"><span class="kpi-section-title">${g.title}</span><span class="kpi-section-rule"></span></div>
      <div class="kpi-grid" style="--kpi-accent:${g.accent}">
        ${g.items.map(k => `
          <div class="kpi-card">
            <p class="kpi-label">${k.label}</p>
            <div class="kpi-value-row"><span class="kpi-value">${k.value}</span>${k.badge}</div>
            <p class="kpi-sub">${k.sub}</p>
          </div>`).join('')}
      </div>
    </div>`).join('');

  // ---- Funnel (skip zero) ----
  const maxFunnel = Math.max(1, ...FUNNEL_ORDER.map(id => curAgg.byStatus[id] || 0));
  const funnelHtml = FUNNEL_ORDER.map((id, i) => {
    const count = curAgg.byStatus[id] || 0;
    if (!count) return '';
    const pct = count / maxFunnel * 100;
    return `<div class="bar-row">
      <div class="bar-label">${DATA.statuses[id]}</div>
      <div class="bar-track"><div class="bar-fill" style="width:${pct}%; background:var(--funnel-${i % 9})"></div></div>
      <div class="bar-value">${fmtInt(count)}</div>
    </div>`;
  }).join('');
  document.getElementById('funnelRows').innerHTML = funnelHtml || '<p class="empty-note">Sin leads en este período.</p>';
  document.getElementById('wonLost').innerHTML = `
    <span class="pill won"><span class="dotp"></span>${fmtInt(curAgg.qualified)} con visita</span>
    <span class="pill lost"><span class="dotp"></span>${fmtInt(noVisit)} sin visita</span>`;

  // ---- Campaigns (sorted by spend desc) ----
  const OBJ_LABEL = { OUTCOME_LEADS: 'Conversión · WhatsApp', OUTCOME_AWARENESS: 'Alcance / awareness', OUTCOME_TRAFFIC: 'Tráfico', OUTCOME_ENGAGEMENT: 'Interacción' };
  const campEntries = Object.entries(curMeta.byCampaign).sort((a, b) => b[1].spend - a[1].spend);
  const maxSpend = Math.max(1, ...campEntries.map(([, c]) => c.spend));
  document.getElementById('campaignRows').innerHTML = campEntries.length ? campEntries.map(([name, c]) => {
    const isPrimary = name === 'WHATSAPP';
    const pct = c.spend / maxSpend * 100;
    const extra = c.conversations ? `${fmtInt(c.conversations)} conversaci${c.conversations === 1 ? 'ón' : 'ones'}` : `${fmtInt(c.clicks)} clics`;
    return `<div class="camp-row ${isPrimary ? 'is-primary' : ''}">
      <div class="camp-head"><span class="camp-name">${name}</span><span class="camp-objective">${OBJ_LABEL[DATA.campaign_objectives[name]] || ''}</span></div>
      <div class="bar-track"><div class="bar-fill ${isPrimary ? 'camp-fill-primary' : 'camp-fill-muted'}" style="width:${pct}%"></div></div>
      <div class="camp-foot"><span>${fmtARS(c.spend)}</span><span class="dim">${extra}</span></div>
    </div>`;
  }).join('') : '<p class="empty-note">Sin inversión en este período.</p>';

  // ---- Dev x spend cross table ----
  const devLeads = devLeadsByTagAndQualified(curLeads);
  const allDevNames = new Set([...Object.values(DATA.adset_to_dev), ...Object.keys(devLeads)]);
  const devRows = [...allDevNames].map(name => {
    const matchingAdset = Object.entries(DATA.adset_to_dev).find(([, dev]) => dev === name)?.[0];
    const spend = matchingAdset ? (curMeta.byAdset[matchingAdset]?.spend || 0) : 0;
    const hasSpend = !!matchingAdset;
    const l = devLeads[name] || { leads: 0, qualified: 0, qualifiedVisit: 0 };
    return { name, spend, hasSpend, leads: l.leads, qualified: l.qualified, qualifiedVisit: l.qualifiedVisit };
  }).sort((a, b) => b.spend - a.spend);
  const totalDev = devRows.reduce((acc, r) => ({
    spend: acc.spend + r.spend, leads: acc.leads + r.leads, qualified: acc.qualified + r.qualified, qualifiedVisit: acc.qualifiedVisit + r.qualifiedVisit,
  }), { spend: 0, leads: 0, qualified: 0, qualifiedVisit: 0 });
  document.getElementById('devTable').innerHTML = `
    <thead><tr><th>Desarrollo</th><th>Leads</th><th>Con visita</th><th>Tasa de visita</th><th>Inversión Meta</th><th>Costo / lead</th><th>Costo / lead con visita</th><th>Costo / lead visita calificada</th></tr></thead>
    <tbody>
      ${devRows.map(r => {
        const rate = r.leads ? r.qualified / r.leads * 100 : null;
        const costLead = r.hasSpend && r.leads ? r.spend / r.leads : null;
        const costQual = r.hasSpend && r.qualified ? r.spend / r.qualified : null;
        const costQualVisit = r.hasSpend && r.qualifiedVisit ? r.spend / r.qualifiedVisit : null;
        return `<tr>
        <td class="label-cell" data-sort="${r.name}">${r.name}</td>
        <td data-sort="${r.leads}">${fmtInt(r.leads)}</td>
        <td data-sort="${r.qualified}">${fmtInt(r.qualified)}</td>
        <td data-sort="${rate ?? ''}">${rate != null ? fmtPct(rate, 0) : '—'}</td>
        <td data-sort="${r.hasSpend ? r.spend : ''}">${r.hasSpend ? fmtARS(r.spend) : '<span class="no-data">sin campaña propia</span>'}</td>
        <td data-sort="${costLead ?? ''}">${costLead != null ? fmtARS(costLead) : '—'}</td>
        <td data-sort="${costQual ?? ''}">${costQual != null ? fmtARS(costQual) : '—'}</td>
        <td data-sort="${costQualVisit ?? ''}">${costQualVisit != null ? fmtARS(costQualVisit) : '—'}</td>
      </tr>`;
      }).join('')}
      <tr class="total-row"><td class="label-cell">Total</td><td>${fmtInt(totalDev.leads)}</td><td>${fmtInt(totalDev.qualified)}</td>
        <td>${totalDev.leads ? fmtPct(totalDev.qualified / totalDev.leads * 100, 0) : '—'}</td>
        <td>${fmtARS(totalDev.spend)}</td><td>${totalDev.leads ? fmtARS(totalDev.spend / totalDev.leads) : '—'}</td>
        <td>${totalDev.qualified ? fmtARS(totalDev.spend / totalDev.qualified) : '—'}</td>
        <td>${totalDev.qualifiedVisit ? fmtARS(totalDev.spend / totalDev.qualifiedVisit) : '—'}</td></tr>
    </tbody>`;
  makeSortable('devTable');

  // ---- Conversaciones de WhatsApp por grupo de anuncios ----
  const waAdsets = aggregateWhatsappByAdset(filterMetaDaily(r.start, r.end));
  const waVisits = leadsByUtmContent(curLeads); // cruce por utm_content === adset_name
  const waEntries = Object.entries(waAdsets).sort((a, b) => b[1].conversations - a[1].conversations);
  const waTotalConv = waEntries.reduce((s, [, a]) => s + a.conversations, 0);
  const waTotalSpend = waEntries.reduce((s, [, a]) => s + a.spend, 0);
  const waTotalVisits = waEntries.reduce((s, [name]) => s + (waVisits[name]?.visit || 0), 0);
  const waTotalQualVisits = waEntries.reduce((s, [name]) => s + (waVisits[name]?.qualifiedVisit || 0), 0);
  document.getElementById('whatsappTable').innerHTML = waEntries.length ? `
    <thead><tr>
      <th>Grupo de anuncios</th><th>Conversaciones</th><th>% del total</th>
      <th>Inversión</th><th>Costo / conversación</th>
      <th>Con visita*</th><th>Costo / visita*</th>
      <th>Visita calificada*</th><th>Costo / visita calificada*</th>
    </tr></thead>
    <tbody>
      ${waEntries.map(([name, a]) => {
        const v = waVisits[name];
        const pct = waTotalConv ? a.conversations / waTotalConv * 100 : null;
        const cpc = a.conversations ? a.spend / a.conversations : null;
        const costVisit = v && v.visit ? a.spend / v.visit : null;
        const costQualVisit = v && v.qualifiedVisit ? a.spend / v.qualifiedVisit : null;
        return `<tr>
        <td class="label-cell" data-sort="${name}">${name}</td>
        <td data-sort="${a.conversations}">${fmtInt(a.conversations)}</td>
        <td data-sort="${pct ?? ''}">${pct != null ? fmtPct(pct, 0) : '—'}</td>
        <td data-sort="${a.spend}">${fmtARS(a.spend)}</td>
        <td data-sort="${cpc ?? ''}">${cpc != null ? fmtARS(cpc) : '—'}</td>
        <td data-sort="${v ? v.visit : ''}">${v ? fmtInt(v.visit) : '<span class="no-data">sin UTM</span>'}</td>
        <td data-sort="${costVisit ?? ''}">${costVisit != null ? fmtARS(costVisit) : '—'}</td>
        <td data-sort="${v ? v.qualifiedVisit : ''}">${v ? fmtInt(v.qualifiedVisit) : '<span class="no-data">sin UTM</span>'}</td>
        <td data-sort="${costQualVisit ?? ''}">${costQualVisit != null ? fmtARS(costQualVisit) : '—'}</td>
      </tr>`;
      }).join('')}
      <tr class="total-row"><td class="label-cell">Total</td><td>${fmtInt(waTotalConv)}</td><td>100%</td>
        <td>${fmtARS(waTotalSpend)}</td><td>${waTotalConv ? fmtARS(waTotalSpend / waTotalConv) : '—'}</td>
        <td>${fmtInt(waTotalVisits)}</td><td>${waTotalVisits ? fmtARS(waTotalSpend / waTotalVisits) : '—'}</td>
        <td>${fmtInt(waTotalQualVisits)}</td><td>${waTotalQualVisits ? fmtARS(waTotalSpend / waTotalQualVisits) : '—'}</td></tr>
    </tbody>` : `<tbody><tr><td class="empty-note" style="border-bottom:none;">Sin conversaciones en este período.</td></tr></tbody>`;
  makeSortable('whatsappTable');

  // ---- Leads por UTM (campaign x content) ----
  // Leads/visitas: nivel de detalle real por UTM Content (creatividad). Costo/visita, costo/lead
  // calificado y costo/iniciar conversación: Meta solo da spend y conversaciones por ADSET, no
  // por creatividad — así que esas 3 columnas se calculan a nivel del adset resuelto (mismo
  // valor repetido en todas las filas que comparten adset) para no partir su gasto entre ellas.
  const utmRows = aggregateUtm(curLeads).sort((a, b) => b.leads - a.leads);
  const utmAdsetAgg = leadsByUtmContent(curLeads); // { [adset resuelto]: {leads, visit, qualifiedVisit} }
  document.getElementById('utmTable').innerHTML = utmRows.length ? `
    <thead><tr>
      <th>UTM Content</th><th>Conjunto de anuncios (Meta)</th>
      <th>Leads</th><th>Con visita</th><th>Visita calificada</th>
      <th>Costo / visita*</th><th>Costo / visita calificada*</th><th>Costo / conversación*</th>
    </tr></thead>
    <tbody>
      ${utmRows.map(u => {
        const resolved = u.content === '(sin UTM)' ? null : resolveAdset(u.content);
        const metaAdset = resolved ? curMeta.byAdset[resolved] : null;
        const agg = resolved ? utmAdsetAgg[resolved] : null;
        const costVisit = metaAdset && agg && agg.visit ? metaAdset.spend / agg.visit : null;
        const costQualVisit = metaAdset && agg && agg.qualifiedVisit ? metaAdset.spend / agg.qualifiedVisit : null;
        const costConv = metaAdset && metaAdset.conversations ? metaAdset.spend / metaAdset.conversations : null;
        return `<tr>
          <td class="label-cell" data-sort="${u.content}">${u.content}</td>
          <td data-sort="${resolved || ''}">${metaAdset ? `<span class="resolved-pill">${resolved}</span>` : '<span class="resolved-pill unresolved">sin resolver</span>'}</td>
          <td data-sort="${u.leads}">${fmtInt(u.leads)}</td>
          <td data-sort="${u.qualified}">${fmtInt(u.qualified)}</td>
          <td data-sort="${u.qualifiedVisit}">${fmtInt(u.qualifiedVisit)}</td>
          <td data-sort="${costVisit ?? ''}">${costVisit != null ? fmtARS(costVisit) : '—'}</td>
          <td data-sort="${costQualVisit ?? ''}">${costQualVisit != null ? fmtARS(costQualVisit) : '—'}</td>
          <td data-sort="${costConv ?? ''}">${costConv != null ? fmtARS(costConv) : '—'}</td>
        </tr>`;
      }).join('')}
      ${(() => {
        // Fila de totales: suma simple para leads/visitas (son por-lead, no se duplican), pero
        // para los $ hay que sumar el spend/conversaciones de cada adset UNA sola vez (si no,
        // un adset compartido por 2 filas de UTM se contaría el doble).
        const totLeads = utmRows.reduce((s, u) => s + u.leads, 0);
        const totVisit = utmRows.reduce((s, u) => s + u.qualified, 0);
        const totQualVisit = utmRows.reduce((s, u) => s + u.qualifiedVisit, 0);
        const distinctAdsets = [...new Set(utmRows
          .map(u => u.content === '(sin UTM)' ? null : resolveAdset(u.content))
          .filter(a => a && curMeta.byAdset[a]))];
        const totSpend = distinctAdsets.reduce((s, a) => s + curMeta.byAdset[a].spend, 0);
        const totConv = distinctAdsets.reduce((s, a) => s + curMeta.byAdset[a].conversations, 0);
        const totVisitMatched = distinctAdsets.reduce((s, a) => s + (utmAdsetAgg[a]?.visit || 0), 0);
        const totQualVisitMatched = distinctAdsets.reduce((s, a) => s + (utmAdsetAgg[a]?.qualifiedVisit || 0), 0);
        return `<tr class="total-row"><td class="label-cell">Total</td><td></td>
          <td>${fmtInt(totLeads)}</td><td>${fmtInt(totVisit)}</td><td>${fmtInt(totQualVisit)}</td>
          <td>${totVisitMatched ? fmtARS(totSpend / totVisitMatched) : '—'}</td>
          <td>${totQualVisitMatched ? fmtARS(totSpend / totQualVisitMatched) : '—'}</td>
          <td>${totConv ? fmtARS(totSpend / totConv) : '—'}</td></tr>`;
      })()}
    </tbody>` : `<tbody><tr><td class="empty-note" style="border-bottom:none;">Sin leads en este período.</td></tr></tbody>`;
  makeSortable('utmTable');

  // ---- Meta full panel ----
  const metaRows = Object.entries(curMeta.byCampaign).sort((a, b) => b[1].spend - a[1].spend);
  document.getElementById('metaTable').innerHTML = `
    <thead><tr><th>Campaña</th><th>Estado</th><th>Resultado</th><th>Gasto</th><th>CPA</th><th>Impresiones</th><th>Alcance*</th><th>CTR</th><th>CPM</th></tr></thead>
    <tbody>
      ${metaRows.map(([name, c]) => {
        const obj = DATA.campaign_objectives[name];
        const field = DATA.result_field[obj];
        const label = DATA.result_label[obj] || 'Resultado';
        const resultVal = field === 'reach' ? c.reach : (field === 'link_clicks' ? c.link_clicks : (field === 'post_engagement' ? c.post_engagement : c.conversations));
        const cpa = resultVal ? c.spend / resultVal : null;
        const ctr = c.impressions ? c.clicks / c.impressions * 100 : null;
        const cpm = c.impressions ? c.spend / c.impressions * 1000 : null;
        const status = (DATA.campaign_status[name] || '').toLowerCase();
        return `<tr>
          <td class="label-cell" data-sort="${name}">${name}</td>
          <td data-sort="${status}"><span class="status-pill ${status === 'active' ? 'active' : 'paused'}">${status === 'active' ? 'Activa' : 'Pausada'}</span></td>
          <td data-sort="${resultVal || 0}">${fmtInt(resultVal || 0)}<span class="result-caption">${label}</span></td>
          <td data-sort="${c.spend}">${fmtARS(c.spend)}</td>
          <td data-sort="${cpa ?? ''}">${cpa === null ? '—' : fmtARS(cpa)}</td>
          <td data-sort="${c.impressions}">${fmtInt(c.impressions)}</td>
          <td data-sort="${c.reach}">${fmtInt(c.reach)}</td>
          <td data-sort="${ctr ?? ''}">${fmtPct(ctr, 2)}</td>
          <td data-sort="${cpm ?? ''}">${cpm === null ? '—' : fmtARS(cpm)}</td>
        </tr>`;
      }).join('')}
    </tbody>`;
  makeSortable('metaTable');

  // ---- Tablas por Fuente / Casa Visitada (pestaña "Costos y Resultados") ----
  renderFieldTable('fuenteTable', curLeads, 'fuente', 'Fuente', true);
  document.getElementById('casaVisitadaNote').textContent =
    curLeads.some(l => l.casa_visitada) ? '' : 'Sin datos cargados en Kommo todavía en este período.';
  renderFieldTable('casaVisitadaTable', curLeads, 'casa_visitada', 'Casa Visitada');

  // ---- Leads por desarrollo (list) ----
  const projEntries = Object.entries(curAgg.byTag).sort((a, b) => b[1] - a[1]).slice(0, 8);
  const maxProj = Math.max(1, ...projEntries.map(([, v]) => v));
  document.getElementById('projectRows').innerHTML = projEntries.length ? projEntries.map(([name, count]) => `
    <div class="bar-row">
      <div class="bar-label"><span class="dot"></span>${name}</div>
      <div class="bar-track"><div class="bar-fill" style="width:${count / maxProj * 100}%; background:var(--accent-teal)"></div></div>
      <div class="bar-value">${fmtInt(count)}</div>
    </div>`).join('') : '<p class="empty-note">Sin leads en este período.</p>';

  // ---- Tab "Costos y Resultados" ----
  // A diferencia del resto de la página, estos gráficos y la tabla de abajo NO usan el rango
  // r del filtro de fecha del header -- pedido explícito del usuario: quiere ver siempre TODOS
  // los meses de historial disponible en el eje X, sin importar qué filtro esté activo arriba.
  const buckets = buildBuckets(minDataKey(), lastCompleteDayKey).map(computeBucketMetrics);
  document.getElementById('costCharts').innerHTML = `
    <div class="chart-card"><h3>Leads vs. Inversión</h3><p class="chart-caption">Leads generados (barras) e inversión total en Meta Ads (línea)</p><div id="chartLeadsInv"></div></div>
    <div class="chart-card"><h3>Visitas vs. Leads</h3><p class="chart-caption">⚠️ los últimos períodos quedan subestimados: un lead recién creado todavía no tuvo tiempo de llegar a "visita". Visitas (barras) vs. leads generados (línea)</p><div id="chartVisitsLeads"></div></div>
    <div class="chart-card"><h3>Visitas vs. Inversión</h3><p class="chart-caption">⚠️ mismo efecto de rezago. Visitas (barras) vs. inversión total en Meta Ads (línea)</p><div id="chartVisitsInv"></div></div>
    <div class="chart-card"><h3>Conversaciones vs. Inversión</h3><p class="chart-caption">Conversaciones de WhatsApp (barras) vs. inversión en la campaña de conversión por WhatsApp únicamente (línea)</p><div id="chartConvInv"></div></div>`;
  renderComboChart('chartLeadsInv', buckets, b => b.leads, b => b.spend, 'Leads', 'Inversión', fmtInt, fmtARS);
  renderComboChart('chartVisitsLeads', buckets, b => b.visit, b => b.leads, 'Visitas', 'Leads', fmtInt, fmtInt);
  renderComboChart('chartVisitsInv', buckets, b => b.visit, b => b.spend, 'Visitas', 'Inversión', fmtInt, fmtARS);
  renderComboChart('chartConvInv', buckets, b => b.conversations, b => b.waSpend, 'Conversaciones', 'Inversión (WhatsApp)', fmtInt, fmtARS);

  // Costo por resultado, mes a mes -- a diferencia de los gráficos de arriba (cantidad vs.
  // inversión), acá lo que importa es UN solo número por mes (el costo ya es una razón, no
  // tiene sentido combinarlo con nada más en 2 ejes) así que van como línea simple: más fácil
  // leer de un vistazo si sube o baja mes a mes.
  document.getElementById('costTrendCharts').innerHTML = `
    <div class="chart-card"><h3>Costo por visita</h3><p class="chart-caption">Inversión total en Meta Ads / leads con visita, por mes</p><div id="chartCostVisit"></div></div>
    <div class="chart-card"><h3>Costo por visita calificada</h3><p class="chart-caption">⚠️ pocas visitas calificadas por mes hacen que este número salte mucho — un mes sin ninguna queda directamente sin dato (corte en la línea). Inversión total en Meta Ads / leads con visita calificada, por mes</p><div id="chartCostQualVisit"></div></div>
    <div class="chart-card"><h3>Costo por conversación</h3><p class="chart-caption">Inversión en la campaña de conversión por WhatsApp / conversaciones, por mes</p><div id="chartCostConv"></div></div>`;
  renderLineChart('chartCostVisit', buckets, b => b.visit ? b.spend / b.visit : null, fmtARS);
  renderLineChart('chartCostQualVisit', buckets, b => b.qualifiedVisit ? b.spend / b.qualifiedVisit : null, fmtARS);
  renderLineChart('chartCostConv', buckets, b => b.conversations ? b.waSpend / b.conversations : null, fmtARS);

  renderInvestmentTable(buckets);
  renderRecommendations(computeRecommendations(r, curLeads, curMeta, curAgg, prevAgg, prevMeta));

  // ---- Tab "Web": conversiones de coscor.life + analytics GA4 -- mismo rango r de arriba ----
  renderWebContacts(r, extendContactsToday);
  renderWebChannels(r, extendContactsToday);
  renderWebAnalytics(r);
  renderWebHouses(r, extendContactsToday);
}

const FILTERS = [
  ['allTime', 'Todo el período'], ['yesterday', 'Ayer'], ['last7', 'Últimos 7 días'], ['last30', 'Últimos 30 días'],
  ['lastMonth', 'El mes pasado'], ['mtd', 'Este mes hasta la fecha'],
];
document.getElementById('filterBar').innerHTML = FILTERS.map(([key, label]) =>
  `<button class="filter-btn" data-range="${key}">${label}</button>`).join('');
document.querySelectorAll('.filter-btn').forEach(b => b.addEventListener('click', () => render(b.dataset.range)));

// Filtro de fecha personalizado (Desde/Hasta) del header -- los 2 date input nativos, con min/max
// para no dejar elegir un rango sin datos ni un "Hasta" posterior al último día completo (mismo
// límite que el resto de los filtros, ver lastCompleteDayKey más arriba).
(() => {
  const dateFromEl = document.getElementById('dateFrom');
  const dateToEl = document.getElementById('dateTo');
  const minStr = keyToStr(minDataKey());
  const maxStr = keyToStr(lastCompleteDayKey);
  dateFromEl.min = minStr; dateFromEl.max = maxStr;
  dateToEl.min = minStr; dateToEl.max = maxStr;
  document.getElementById('applyCustomRange').addEventListener('click', () => {
    if (!dateFromEl.value || !dateToEl.value) return;
    const [fy, fm, fd] = dateFromEl.value.split('-').map(Number);
    const [ty, tm, td] = dateToEl.value.split('-').map(Number);
    let start = dateKey(fy, fm - 1, fd);
    let end = dateKey(ty, tm - 1, td);
    if (start > end) { const tmp = start; start = end; end = tmp; }
    if (end > lastCompleteDayKey) end = lastCompleteDayKey;
    if (start > end) start = end;
    render({ label: 'Personalizado', start, end, prevStart: null, prevEnd: null });
  });
})();

document.querySelectorAll('.tab-btn').forEach(btn => btn.addEventListener('click', () => {
  document.querySelectorAll('.tab-btn').forEach(b => { b.classList.toggle('active', b === btn); b.setAttribute('aria-selected', b === btn ? 'true' : 'false'); });
  document.querySelectorAll('.tab-panel').forEach(p => { p.hidden = p.id !== `tab-${btn.dataset.tab}`; });
}));

render('allTime');
renderCalendar();
renderWebSessionsChart();
"""

html = (HTML_TEMPLATE
        .replace("__CSS__", CSS)
        .replace("__FECHA__", fecha_str)
        .replace("__DATA_JSON__", data_json)
        .replace("__JS__", JS))

out_path = os.path.join(BASE, "dashboard.html")
with open(out_path, "w", encoding="utf-8") as f:
    f.write(html)
print("Written:", out_path, len(html), "bytes")

# ---- Artifact-ready variant: strip <!doctype>/<html>/<head>/<body> wrapper tags,
# since the Artifact tool supplies its own skeleton and rejects a full document. ----
artifact_html = html.replace('<!doctype html>\n<html lang="es">\n<head>\n', "")
artifact_html = artifact_html.replace("</head>\n<body>\n", "")
artifact_html = artifact_html.rstrip()
assert artifact_html.endswith("</body>\n</html>"), "unexpected trailing markup, check manually"
artifact_html = artifact_html[: -len("</body>\n</html>")].rstrip()
artifact_path = os.path.join(BASE, "dashboard_artifact.html")
with open(artifact_path, "w", encoding="utf-8") as f:
    f.write(artifact_html)
print("Written:", artifact_path, len(artifact_html), "bytes (Artifact-ready)")
