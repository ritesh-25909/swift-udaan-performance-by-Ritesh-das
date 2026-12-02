SWIFT UDAAN — ROYAL NAVY & GOLD EDITION

SETUP (Windows / VS Code)
1. Extract the complete ZIP into a folder.
2. Install Node.js 20 or 22 LTS if not installed.
3. Open the extracted folder in VS Code. Open Terminal > New Terminal.
4. Run: npm install
5. Run: npm run dev
6. Open the Local URL printed by Vite (normally http://localhost:5173).
7. Upload Air_mis.xlsx or another workbook with the same five headers and 23 required rows.
8. Click Generate images, then Download all ZIP or an individual PNG.
Do not open index.html by double-clicking: browser file-origin restrictions can prevent canvas export.

PRODUCTION: npm run build; npm run preview. Deploy dist/ to your static host.
All four UI images and original report artwork are bundled. No remote image URLs or server-side database are needed. The browser processes workbook data locally. Vite installation requires internet.
The report renderer and workbook parser are retained from the previous application. Saved Excel formula values are used; recalculate and save in Excel if caches are absent. Missing required rows and duplicates are rejected. The report artwork is reconstructed, not certified pixel-identical to original VBA. The original supplied orange logo is used rather than a generated approximation.
Validation: source workbook inspected (23 rows; India target 2,031,327.9766666666; revenue 1,244,034.48; achievement 61.2424233944%). JavaScript syntax checked. Browser execution was blocked by environment policy; end-to-end PNG/ZIP export and Vite build not verified here.
