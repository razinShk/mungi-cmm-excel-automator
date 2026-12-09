# Mungi B-12 CMM PDF to Layout Inspection Excel Automator

100% browser-based, offline-capable web & mobile PWA that converts **PolyWorks CMM Inspection PDFs** (single 5-piece sets or 20+ PDF multi-part bundles) into formatted **Mungi Engineers Layout Inspection Report `.xlsx`** files with live Excel formulas — with **zero server, zero AI, and ₹0 / $0 hosting cost**.

## Features

1. **Zero-AI Deterministic PDF Extraction (`PDF.js`):**
   - Handles all PolyWorks export layouts (`Feature Table`, `HOLES`, `2D`, `SURFACE POINTS`, `TRIM POINTS`, Block `Feature Table`, `Comparison Point Table`, `Control View`, `slot` features, and multi-page continuations).
   - Auto-groups 20+ mixed PDFs (or `.zip` archives) into Part Bundles by Part Number (`L00...`) and sorts out-of-order pieces (`2, 3, 4, 5, 1` or `piece 6..10`) into Columns `1..5`.
   - Matches across pieces strictly by `(Category, Feature Name, Control)` so feature order swaps between pieces never mix up rows.
2. **Multi-Bundle Output Choice:**
   - **Universal Excel (`.xlsx`):** Master `PIST Summary` tab (with live cross-sheet formulas) + one tab per Part Bundle.
   - **Separate Excels (`.zip` or per-part `.xlsx`):** Separate Layout Inspection `.xlsx` file for each Part Bundle.
3. **Option B — Optional Existing Excel Template Support:**
   - Upload an existing part `.xlsx` template to preserve manual rows (`Material`, `Micrometer Thickness`, `Weight`, `DVC/Gauge`, `Visual`, `Balooning No`, `CTQ codes`) while automatically filling all CMM observations and recalculating formulas.
4. **100% Live Excel Formulas:**
   - `Max` (`Col N`), `Min` (`Col O`), `Remark` (`OK` / `NOT OK` in `Col M`), red out-of-tolerance highlighting, `CTQ PIST %`, `Average CTQ PIST %`, `PIST %`, and `Average PIST %`.

## Run Locally

```bash
cd "cmm-excel-app"
npm install
npm run dev
```

## Host Free Forever (₹0 Cost for Mobile + PC Access)

Because `npm run build` outputs pure static files into `cmm-excel-app/dist/`, you can host it free forever with zero backend:

- **Fastest (15 seconds, no CLI needed):** Go to https://app.netlify.com/drop or Cloudflare Pages (`Pages -> Upload assets`) and drag-and-drop the `cmm-excel-app/dist` folder. You immediately get an `https://...` URL you can open on any Android phone, iPhone, or PC (and tap **"Add to Home Screen"** to use like a native app, even offline).
- **GitHub Pages / Vercel:** Push `cmm-excel-app` to GitHub (`Build command: npm run build`, `Output directory: dist`).
