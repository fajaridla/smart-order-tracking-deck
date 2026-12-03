// Render decorative assets (gradient backgrounds, dot grid, route motif) to PNG
const { chromium } = require('playwright');
const path = require('path');
const A = path.join(__dirname, 'assets');
const dots = (c) => `radial-gradient(${c} 1.6px, transparent 1.8px)`;
(async () => {
  const b = await chromium.launch();
  const p = await b.newPage();
  const shot = async (w, h, html, file, transparent = false) => {
    await p.setViewportSize({ width: w, height: h });
    await p.setContent(`<html><body style="margin:0;background:transparent">${html}</body></html>`);
    await p.screenshot({ path: path.join(A, file), omitBackground: transparent });
  };
  const darkBg = `radial-gradient(ellipse 90% 80% at 85% 20%, #1B4A7E 0%, transparent 60%), radial-gradient(ellipse 60% 70% at 0% 100%, #0F3B35 0%, transparent 65%), #0C1F36`;
  // Title slide background with dot grid
  await shot(1920, 1080, `<div style="width:1920px;height:1080px;background:${darkBg};position:relative">
    <div style="position:absolute;right:0;top:0;width:720px;height:460px;background-image:${dots('rgba(255,255,255,.13)')};background-size:26px 26px;-webkit-mask-image:linear-gradient(215deg,#000 0%,transparent 62%)"></div></div>`, 'bg_title.png');
  // Dark card backgrounds (portrait-ish)
  await shot(560, 720, `<div style="width:560px;height:720px;background:radial-gradient(ellipse 90% 70% at 100% 0%, #1B4A7E 0%, transparent 60%), radial-gradient(ellipse 70% 60% at 0% 100%, #0F3B35 0%, transparent 65%), #0C1F36"></div>`, 'bg_card.png');
  // Dot grid for light content slides (transparent)
  await shot(720, 460, `<div style="width:720px;height:460px;background-image:${dots('rgba(19,54,94,.16)')};background-size:26px 26px;-webkit-mask-image:linear-gradient(215deg,#000 0%,transparent 62%)"></div>`, 'dots_light.png', true);
  // Route motif (final state, no labels — labels are editable text in PPT)
  await shot(760, 300, `<svg width="760" height="300" viewBox="0 0 760 300" xmlns="http://www.w3.org/2000/svg">
    <path d="M20 250 C 160 250, 180 120, 320 140 S 520 260, 600 120 S 700 40, 740 50" fill="none" stroke="#7FD3A8" stroke-width="4" stroke-linecap="round"/>
    <circle cx="20" cy="250" r="9" fill="#0C1F36" stroke="rgba(255,255,255,.6)" stroke-width="3"/>
    <circle cx="320" cy="140" r="9" fill="#0C1F36" stroke="rgba(255,255,255,.6)" stroke-width="3"/>
    <circle cx="600" cy="120" r="9" fill="#0C1F36" stroke="rgba(255,255,255,.6)" stroke-width="3"/>
    <circle cx="740" cy="50" r="13" fill="#1E8556" stroke="#7FD3A8" stroke-width="3"/></svg>`, 'route.png', true);
  await b.close();
})();
