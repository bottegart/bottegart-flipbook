const { chromium } = require('playwright');
(async () => {
  const b = await chromium.launch(); const pg = await b.newPage();
  await pg.goto('file:///tmp/claude-0/s/906332992781/scratchpad/pdf/copione.html', { waitUntil: 'networkidle' });
  await pg.pdf({ path: process.argv[2], format: 'A4', preferCSSPageSize: true, printBackground: true });
  await b.close();
})();
