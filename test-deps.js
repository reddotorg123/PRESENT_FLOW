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


const imports = [
  'react',
  'lucide-react',
  'chart.js',
  'react-chartjs-2',
  'framer-motion',
  'papaparse',
  'xlsx',
  '@kandiforge/pptx-renderer'
];

async function test() {
  const vite = await createServer({ 
    server: { middlewareMode: true }, 
    appType: 'custom',
    ssr: {
      noExternal: true // This helps in loading CJS modules like React
    }
  });
  try {
    for (const mod of imports) {
      console.log(`Loading ${mod}...`);
      await vite.ssrLoadModule(mod);
      console.log(`Success ${mod}`);
    }
  } catch (e) {
    console.error("Error loading module:");
    console.error(e);
  } finally {
    vite.close();
  }
}
test();
