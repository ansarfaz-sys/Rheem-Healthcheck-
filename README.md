# Rheem Health Check – AC & Water Heater Inspection

Static web app (no build step, no server). Technicians fill in the inspection on phone/tablet/laptop
and generate a branded one-page A4 PDF report in the browser.

## Deploy to Netlify
**Option A – drag & drop (fastest):** go to https://app.netlify.com/drop and drop this whole folder (or the zip).

**Option B – Git:** push this folder to a GitHub repo → Netlify → "Add new site" → "Import from Git".
Build command: *(leave empty)* · Publish directory: `.` (already set in `netlify.toml`).

**Option C – CLI:** `npx netlify-cli deploy --prod --dir .`

## Files
- `index.html` – page shell
- `styles.css` – Rheem palette (red #D9182B, navy #093266, gray #999B9E)
- `app.js` – form schema, checklist logic, auto-evaluation, PDF layout
- `assets/` – Rheem mark (from Distributor Guide R7), icons, jsPDF 2.5.2 (bundled, works offline)

## Notes
- Data stays on the device (auto-saved draft in the browser). Nothing is uploaded anywhere.
- One report per unit; "Next unit" keeps customer/property/technician details.
- Measured values are compared against data-plate values: current > rated = High, >10% over = Over rated;
  voltage ±10%; capacitor ±6%; coil temperature split 8–14 °C; hot-water outlet 50–65 °C.
  Edit thresholds in `evalMeasure()`, `evalDeltaT()` and `evalWaterTemp()` in `app.js`.
- The "Suggested condition" is a guide; the technician selects the final condition.
- To edit checklist items, change the `SECTIONS` array at the top of `app.js` — the form and PDF update together.
