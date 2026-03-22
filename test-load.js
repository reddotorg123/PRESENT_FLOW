import { createServer } from 'vite';

// Mock browser globals for Vite Node.js loading
const mockBrowser = () => {
  if (typeof globalThis !== 'undefined') {
    if (!globalThis.window) globalThis.window = { addEventListener: () => {}, removeEventListener: () => {} };
    if (!globalThis.document) globalThis.document = { getElementById: () => ({ appendChild: () => {}, innerHTML: '' }) };
    if (!globalThis.navigator) globalThis.navigator = { userAgent: 'node' };
  }
};
mockBrowser();


async function test() {
  const vite = await createServer({ 
    server: { middlewareMode: true }, 
    appType: 'custom',
    ssr: {
      noExternal: true
    }
  });
  try {
    console.log("Loading src/main.jsx...");
    await vite.ssrLoadModule('/src/main.jsx');
    console.log("Success!");
  } catch (e) {
    console.error("Error loading module:");
    console.error(e);
  } finally {
    vite.close();
  }
}
test();
