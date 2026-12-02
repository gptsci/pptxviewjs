/**
 * Jest Test Setup
 * Global setup for all tests including mocks and test utilities
 */

// Mock browser APIs that aren't available in jsdom
global.TextDecoder = global.TextDecoder || require('util').TextDecoder;
global.TextEncoder = global.TextEncoder || require('util').TextEncoder;

// Mock File API
global.File = class MockFile {
  constructor(chunks, filename, options = {}) {
    this.chunks = chunks;
    this.name = filename;
    this.type = options.type || '';
    this.size = chunks.reduce((size, chunk) => size + chunk.length, 0);
    this.lastModified = Date.now();
  }

  async arrayBuffer() {
    const buffer = new ArrayBuffer(this.size);
    const view = new Uint8Array(buffer);
    let offset = 0;
    
    for (const chunk of this.chunks) {
      if (typeof chunk === 'string') {
        const encoded = new TextEncoder().encode(chunk);
        view.set(encoded, offset);
        offset += encoded.length;
      } else {
        view.set(new Uint8Array(chunk), offset);
        offset += chunk.length;
      }
    }
    
    return buffer;
  }
};

// Mock Canvas API
const mockCanvas = {
  getContext: jest.fn(() => ({
    fillRect: jest.fn(),
    strokeRect: jest.fn(),
    fillText: jest.fn(),
    drawImage: jest.fn(),
    save: jest.fn(),
    restore: jest.fn(),
    translate: jest.fn(),
    rotate: jest.fn(),
    scale: jest.fn(),
    setTransform: jest.fn(),
    clearRect: jest.fn(),
    beginPath: jest.fn(),
    closePath: jest.fn(),
    moveTo: jest.fn(),
    lineTo: jest.fn(),
    arc: jest.fn(),
    fill: jest.fn(),
    stroke: jest.fn(),
    measureText: jest.fn(() => ({ width: 50, height: 12 })),
    createImageData: jest.fn(() => ({ data: new Uint8ClampedArray(4), width: 1, height: 1 })),
    getImageData: jest.fn(() => ({ data: new Uint8ClampedArray(4), width: 1, height: 1 })),
    putImageData: jest.fn(),
    canvas: { width: 800, height: 600 }
  })),
  width: 800,
  height: 600,
  toDataURL: jest.fn(() => 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==')
};

global.HTMLCanvasElement = jest.fn(() => mockCanvas);
global.document.createElement = jest.fn((tagName) => {
  if (tagName === 'canvas') {
    return mockCanvas;
  }
  return {
    tagName: tagName.toUpperCase(),
    appendChild: jest.fn(),
    setAttribute: jest.fn(),
    getAttribute: jest.fn(),
    innerHTML: '',
    style: {}
  };
});

// Mock fetch for loading external resources
global.fetch = jest.fn(() =>
  Promise.resolve({
    ok: true,
    status: 200,
    arrayBuffer: () => Promise.resolve(new ArrayBuffer(8)),
    json: () => Promise.resolve({}),
    text: () => Promise.resolve('')
  })
);

// Mock performance API methods
if (global.performance) {
  global.performance.now = jest.fn(() => Date.now());
  global.performance.mark = jest.fn();
  global.performance.measure = jest.fn();
  global.performance.getEntriesByType = jest.fn(() => []);
  global.performance.getEntriesByName = jest.fn(() => []);
} else {
  global.performance = {
    now: jest.fn(() => Date.now()),
    mark: jest.fn(),
    measure: jest.fn(),
    getEntriesByType: jest.fn(() => []),
    getEntriesByName: jest.fn(() => [])
  };
}

// Mock requestAnimationFrame
global.requestAnimationFrame = jest.fn(cb => setTimeout(cb, 16));
global.cancelAnimationFrame = jest.fn(id => clearTimeout(id));

// Mock Image constructor
global.Image = class MockImage {
  constructor() {
    this.onload = null;
    this.onerror = null;
    this.width = 100;
    this.height = 100;
    this.src = '';
  }
  
  set src(value) {
    this._src = value;
    // Simulate async loading
    setTimeout(() => {
      if (this.onload) this.onload();
    }, 0);
  }
  
  get src() {
    return this._src;
  }
};

// Mock URL.createObjectURL
global.URL = global.URL || {
  createObjectURL: jest.fn(() => 'blob:mock-url'),
  revokeObjectURL: jest.fn()
};

// Mock ResizeObserver
global.ResizeObserver = jest.fn(() => ({
  observe: jest.fn(),
  unobserve: jest.fn(),
  disconnect: jest.fn()
}));

// Setup console to suppress expected warnings during tests
const originalWarn = console.warn;
const mockWarn = jest.fn((message, ...args) => {
  // Suppress specific expected warnings
  if (typeof message === 'string' && (
    message.includes('JSZip not available') ||
    message.includes('Font loading failed') ||
    message.includes('Chart processing')
  )) {
    return; // Don't call originalWarn or count the call
  }
  originalWarn(message, ...args);
});

// Replace console.warn but preserve original behavior for non-suppressed warnings
Object.defineProperty(console, 'warn', {
  value: mockWarn,
  writable: true,
  configurable: true
});

// Global test utilities
global.testUtils = {
  /**
   * Create a minimal PPTX file structure for testing
   */
  createMinimalPptx: () => {
    return {
      '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>`,
      '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/ppt/presentation.xml"/>
</Relationships>`,
      'ppt/presentation.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId1"/>
  </p:sldIdLst>
  <p:sldSz cx="9144000" cy="6858000"/>
</p:presentation>`,
      'ppt/_rels/presentation.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`,
      'ppt/slides/slide1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
</p:sld>`
    };
  },

  /**
   * Create a slide with text content
   */
  createSlideWithText: (text) => {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Text Box"/>
          <p:cNvSpPr/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:r>
              <a:t>${text}</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`;
  },

  /**
   * Wait for async operations
   */
  wait: (ms = 0) => new Promise(resolve => setTimeout(resolve, ms)),

  /**
   * Create mock JSZip instance
   */
  createMockZip: (files = {}) => ({
    files: Object.keys(files).reduce((acc, path) => {
      acc[path] = {
        async: jest.fn(() => Promise.resolve(files[path]))
      };
      return acc;
    }, {}),
    generateAsync: jest.fn(() => Promise.resolve(new ArrayBuffer(100))),
    loadAsync: jest.fn(() => Promise.resolve())
  })
};

// Mock JSZip if not available
if (typeof global.JSZip === 'undefined') {
  global.JSZip = jest.fn(() => global.testUtils.createMockZip());
  global.JSZip.loadAsync = jest.fn(() => Promise.resolve(global.testUtils.createMockZip()));
}
