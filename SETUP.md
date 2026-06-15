# Datasur Agent — Guía de instalación y configuración
## Distribuidora Portland

---

## Arquitectura

```
Gmail (reenvías el xlsx)
       ↓
   Make.com
   · Detecta email con adjunto xlsx
   · Descarga el adjunto
   · POST a Railway con el archivo
       ↓
  Railway /analyze
  · Parsea xlsx (autodetección de columnas)
  · Estandariza productos
  · Calcula market share, CIF/t, fletes, HHI
  · Compara vs período anterior (Drive)
  · Detecta alertas
  · Genera Word
       ↓
  ┌────────────┬──────────────┐
WhatsApp     Gmail reply    Google Drive
(resumen)  (Word adjunto)  (historial JSON
                            + Word archivado)
```

---

## Paso 1 — Deploy en Railway

1. Ve a [railway.app](https://railway.app) → **New Project → Deploy from GitHub**
2. Sube los archivos de la carpeta `datasur-agent/` a un repo privado, o usa
   **Deploy from local** con el CLI de Railway:
   ```bash
   cd datasur-agent
   railway login
   railway init
   railway up
   ```
3. Railway detecta `package.json` y corre `npm start` automáticamente.
4. Ve a **Settings → Variables** y pega todas las variables del `.env.example`.
5. Anota la URL pública que Railway te asigna:
   `https://datasur-agent-production-XXXX.up.railway.app`

---

## Paso 2 — Google Drive (historial)

1. En [console.cloud.google.com](https://console.cloud.google.com):
   - Crea un proyecto (o usa el existente de tu automation)
   - Habilita **Google Drive API**
   - **IAM & Admin → Service Accounts → Create**
   - Descarga el JSON de la SA
2. Crea una carpeta en tu Drive llamada `Datasur Historial`
3. Comparte esa carpeta con el email de la SA (el que termina en `@...gserviceaccount.com`) → rol **Editor**
4. Copia el ID de la carpeta desde la URL
5. Pega el JSON en `GOOGLE_SA_JSON` y el ID en `DRIVE_FOLDER_ID` en Railway

---

## Paso 3 — Gmail App Password

1. Ve a [myaccount.google.com/apppasswords](https://myaccount.google.com/apppasswords)
   (requiere 2FA activo)
2. Crea una App Password con nombre "Portland Agent"
3. Pega los 16 caracteres en `GMAIL_APP_PASSWORD`

---

## Paso 4 — Make.com (orquestador)

Crea un escenario nuevo con estos módulos:

### Módulo 1: Gmail — Watch Emails
- **Folder:** Inbox
- **Criteria:** `from:sergio@tudominio.cl has:attachment filename:xlsx`
  _(o el filtro que identifique tus reenvíos)_
- **Maximum number of results:** 1

### Módulo 2: Gmail — Get an Attachment
- **Message ID:** `{{1.id}}`
- **Attachment ID:** `{{1.attachments[].id}}`
  _(elige el primer adjunto .xlsx)_

### Módulo 3: HTTP — Make a Request
- **URL:** `https://datasur-agent-production-XXXX.up.railway.app/analyze`
- **Method:** POST
- **Body type:** Form data (multipart/form-data)
- **Fields:**
  - Name: `file` | Value: `{{2.data}}` | Type: File | File name: `{{2.name}}`
- **Headers:**
  - `x-agent-secret`: `[tu AGENT_SECRET de Railway]`
- **Parse response:** YES

### Módulo 4 (opcional): Gmail — Send an Email
- Solo si quieres que Make también marque el email original como procesado
  o agregue una etiqueta "Datasur-Procesado"

### Configuración del escenario
- **Schedule:** "Immediately as data arrives" (webhook trigger) o cada 15 min
- Activa el escenario

---

## Paso 5 — Prueba manual

```bash
curl -X POST https://datasur-agent-production-XXXX.up.railway.app/analyze \
  -H "x-agent-secret: TU_AGENT_SECRET" \
  -F "file=@tu_archivo_datasur.xlsx"
```

Respuesta esperada:
```json
{
  "ok": true,
  "registros": 1240,
  "periodo": { "desde": "2025-01-02T...", "hasta": "2025-04-30T..." },
  "totales": { "cif": 2840000, "kg": 580000, "cifTon": 4896 },
  "alertas": 2,
  "mensajes": { "whatsapp": "enviado", "email": "enviado", "reporte": "Datasur_Portland_2025-01-02.docx" }
}
```

---

## Flujo diario

```
1. Recibes el xlsx de Datasur (descarga manual del portal)
2. Lo reenvías a tu propio Gmail
3. Make detecta el email en segundos
4. En ~30 segundos recibes:
   · WhatsApp: resumen ejecutivo con KPIs + alertas + comparación
   · Email: mismo resumen + Word con tablas completas adjunto
   · Drive: Word archivado + JSON de métricas (para comparación futura)
```

---

## Alertas automáticas configuradas

| Condición | Nivel |
|-----------|-------|
| HHI > 2.500 (mercado muy concentrado) | 🔴 Alta |
| HHI 1.500–2.500 | 🟡 Media |
| Flete %FOB > 15% | 🟡 Media |
| Precio CIF/t sube o baja ≥5% vs período anterior | 🔴/🟢 |
| Valor CIF total cambia ≥15% vs período anterior | 🟡 Media |
| Un importador con share >40% | 🟡 Media |

---

## Estructura de archivos

```
datasur-agent/
├── server.js       ← Express + webhook handler
├── analyzer.js     ← Parse xlsx, métricas, delta, alertas
├── reporter.js     ← Genera Word (.docx)
├── whatsapp.js     ← Formatea mensaje WA
├── package.json
├── .env.example    ← Plantilla de variables
└── SETUP.md        ← Este archivo
```
