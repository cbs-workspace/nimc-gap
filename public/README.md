# Public site

Serve this folder as the site root. `index.html` is a static landing page that embeds the deployed Apps Script web apps in modal iframes; it does not replace their survey, auth or dashboard logic.

- Each card button opens a native `<dialog>` with an iframe. The dialog header also has an **Open in new tab** fallback.
- Header: `assets/Logo_CNL.png` (left) and `assets/Logo_NIMC.png` (right), using the same flanking-header layout as the GAS pages.
- Footer: `assets/CBS_Logo_green.png` with the exact GAS footer text: `&copy; 2026 Capacity Building and Support. All rights reserved.`
- Assets are copies of the PNGs in the repository root. If those change, recopy them into `assets/`.
- Framing all four URLs is intentional, so both `doGet()` dashboard branches in `Pre_Code.gs` and `Post_Code.gs` must keep `setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)`, and the dashboard HTML must not reintroduce `<base target="_top">`.

Dashboard visibility follows the role model: Pre is shown for admins, organisers and resource persons; Post is shown for admins and organisers because its Certificates page is admin-only.
