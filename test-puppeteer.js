import puppeteer from 'puppeteer';

(async () => {
  const browser = await puppeteer.launch();
  const page = await browser.newPage();
  
  page.on('console', msg => console.log('PAGE LOG:', msg.text()));
  page.on('pageerror', error => console.error('PAGE ERROR:', error.message));
  page.on('requestfailed', request => {
    console.error('REQUEST FAILED:', request.url(), request.failure().errorText);
  });

  await page.goto('http://localhost:5173/', { waitUntil: 'networkidle0', timeout: 15000 }).catch(e => console.error(e));
  
  const content = await page.content();
  console.log("HTML:", content.substring(0, 300));
  
  await browser.close();
})();
