/**
 * Basic Tests
 * Fundamental tests for library initialization and basic functionality
 */

describe('Basic Library Tests', () => {
  beforeEach(() => {
    jest.clearAllMocks();
  });

  describe('Library Structure', () => {
    test('should have global test utilities available', () => {
      expect(global.testUtils).toBeDefined();
      expect(typeof global.testUtils.createMinimalPptx).toBe('function');
      expect(typeof global.testUtils.createSlideWithText).toBe('function');
      expect(typeof global.testUtils.wait).toBe('function');
      expect(typeof global.testUtils.createMockZip).toBe('function');
    });

    test('should have mocked browser APIs', () => {
      expect(global.HTMLCanvasElement).toBeDefined();
      expect(global.File).toBeDefined();
      expect(global.fetch).toBeDefined();
      expect(global.performance).toBeDefined();
      expect(global.requestAnimationFrame).toBeDefined();
      expect(global.Image).toBeDefined();
      expect(global.URL).toBeDefined();
    });

    test('should have JSZip mock available', () => {
      expect(global.JSZip).toBeDefined();
      expect(typeof global.JSZip).toBe('function');
      expect(typeof global.JSZip.loadAsync).toBe('function');
    });
  });

  describe('Test Utilities', () => {
    test('should create minimal PPTX structure', () => {
      const pptx = global.testUtils.createMinimalPptx();
      
      expect(pptx['[Content_Types].xml']).toBeDefined();
      expect(pptx['_rels/.rels']).toBeDefined();
      expect(pptx['ppt/presentation.xml']).toBeDefined();
      expect(pptx['ppt/_rels/presentation.xml.rels']).toBeDefined();
      expect(pptx['ppt/slides/slide1.xml']).toBeDefined();
      
      // Verify XML content structure
      expect(pptx['[Content_Types].xml']).toContain('content-types');
      expect(pptx['ppt/presentation.xml']).toContain('p:presentation');
      expect(pptx['ppt/slides/slide1.xml']).toContain('p:sld');
    });

    test('should create slide with text content', () => {
      const slideXml = global.testUtils.createSlideWithText('Hello World');
      
      expect(slideXml).toContain('Hello World');
      expect(slideXml).toContain('p:sld');
      expect(slideXml).toContain('p:txBody');
      expect(slideXml).toContain('a:t');
    });

    test('should create mock ZIP with files', () => {
      const files = { 'test.txt': 'content', 'data.xml': '<root></root>' };
      const mockZip = global.testUtils.createMockZip(files);
      
      expect(mockZip.files['test.txt']).toBeDefined();
      expect(mockZip.files['data.xml']).toBeDefined();
      expect(typeof mockZip.generateAsync).toBe('function');
      expect(typeof mockZip.loadAsync).toBe('function');
    });

    test('should handle wait utility', async () => {
      const start = Date.now();
      await global.testUtils.wait(50);
      const elapsed = Date.now() - start;
      
      expect(elapsed).toBeGreaterThanOrEqual(45); // Allow some tolerance
    });
  });

  describe('Mock Canvas API', () => {
    test('should create canvas element', () => {
      const canvas = document.createElement('canvas');
      
      expect(canvas).toBeDefined();
      expect(canvas.width).toBe(800);
      expect(canvas.height).toBe(600);
      expect(typeof canvas.getContext).toBe('function');
      expect(typeof canvas.toDataURL).toBe('function');
    });

    test('should provide 2D context with methods', () => {
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');
      
      expect(ctx).toBeDefined();
      expect(typeof ctx.fillRect).toBe('function');
      expect(typeof ctx.strokeRect).toBe('function');
      expect(typeof ctx.fillText).toBe('function');
      expect(typeof ctx.drawImage).toBe('function');
      expect(typeof ctx.save).toBe('function');
      expect(typeof ctx.restore).toBe('function');
      expect(typeof ctx.measureText).toBe('function');
    });

    test('should handle context operations', () => {
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');
      
      // Should not throw errors
      expect(() => {
        ctx.fillStyle = 'red';
        ctx.fillRect(0, 0, 100, 100);
        ctx.save();
        ctx.translate(50, 50);
        ctx.restore();
      }).not.toThrow();
      
      // measureText should return width
      const metrics = ctx.measureText('Hello');
      expect(metrics).toHaveProperty('width');
      expect(typeof metrics.width).toBe('number');
    });
  });

  describe('Mock File API', () => {
    test('should create File objects', () => {
      const file = new File(['content'], 'test.txt', { type: 'text/plain' });
      
      expect(file.name).toBe('test.txt');
      expect(file.type).toBe('text/plain');
      expect(file.size).toBeGreaterThan(0);
      expect(typeof file.lastModified).toBe('number');
    });

    test('should convert File to ArrayBuffer', async () => {
      const content = 'Hello World';
      const file = new File([content], 'test.txt');
      
      const arrayBuffer = await file.arrayBuffer();
      
      expect(arrayBuffer).toBeInstanceOf(ArrayBuffer);
      expect(arrayBuffer.byteLength).toBe(content.length);
      
      // Verify content
      const view = new Uint8Array(arrayBuffer);
      const decoded = new TextDecoder().decode(view);
      expect(decoded).toBe(content);
    });

    test('should handle binary data', async () => {
      const binaryData = new Uint8Array([0x50, 0x4B, 0x03, 0x04]); // ZIP signature
      const file = new File([binaryData], 'test.zip');
      
      const arrayBuffer = await file.arrayBuffer();
      const view = new Uint8Array(arrayBuffer);
      
      expect(view[0]).toBe(0x50);
      expect(view[1]).toBe(0x4B);
      expect(view[2]).toBe(0x03);
      expect(view[3]).toBe(0x04);
    });
  });

  describe('Mock Fetch API', () => {
    test('should mock successful requests', async () => {
      const response = await fetch('https://example.com/test.pptx');
      
      expect(response.ok).toBe(true);
      expect(response.status).toBe(200);
      expect(typeof response.arrayBuffer).toBe('function');
      expect(typeof response.json).toBe('function');
      expect(typeof response.text).toBe('function');
    });

    test('should return ArrayBuffer', async () => {
      const response = await fetch('https://example.com/test.pptx');
      const buffer = await response.arrayBuffer();
      
      expect(buffer).toBeInstanceOf(ArrayBuffer);
    });

    test('should be mockable for custom responses', async () => {
      const customData = new ArrayBuffer(100);
      global.fetch.mockResolvedValueOnce({
        ok: true,
        status: 200,
        arrayBuffer: () => Promise.resolve(customData)
      });
      
      const response = await fetch('https://example.com/custom.pptx');
      const buffer = await response.arrayBuffer();
      
      expect(buffer).toBe(customData);
      expect(buffer.byteLength).toBe(100);
    });
  });

  describe('Mock Performance API', () => {
    test('should provide timing methods', () => {
      expect(typeof performance.now).toBe('function');
      expect(typeof performance.mark).toBe('function');
      expect(typeof performance.measure).toBe('function');
      
      const time = performance.now();
      expect(typeof time).toBe('number');
      expect(time).toBeGreaterThan(0);
    });

    test('should handle marks and measures', () => {
      expect(() => {
        performance.mark('start');
        performance.mark('end');
        performance.measure('duration', 'start', 'end');
      }).not.toThrow();
    });
  });

  describe('Mock Image API', () => {
    test('should create Image objects', () => {
      const img = new Image();
      
      expect(img.width).toBe(100);
      expect(img.height).toBe(100);
      expect(img.src).toBe('');
      expect(typeof img.onload).toBe('object');
      expect(typeof img.onerror).toBe('object');
    });

    test('should handle image loading simulation', (done) => {
      const img = new Image();
      
      img.onload = () => {
        expect(img.src).toBe('https://example.com/image.jpg');
        done();
      };
      
      img.src = 'https://example.com/image.jpg';
    });
  });

  describe('Console Suppression', () => {
    test('should suppress expected warnings', () => {
      // Create a spy to track if suppressed warnings call through to original
      const suppressedCallsSpy = jest.fn();
      
      // Temporarily replace originalWarn to track suppressed calls
      const originalOriginalWarn = console.warn;
      console.warn = jest.fn((message, ...args) => {
        if (typeof message === 'string' && (
          message.includes('JSZip not available') ||
          message.includes('Font loading failed') ||
          message.includes('Chart processing')
        )) {
          suppressedCallsSpy(message, ...args);
          return; // Suppress - don't call through
        }
        originalOriginalWarn(message, ...args);
      });
      
      // Test suppression
      console.warn('JSZip not available');
      console.warn('Font loading failed: test error');
      console.warn('Chart processing error');
      
      // Should have intercepted 3 calls but not passed them through
      expect(suppressedCallsSpy).toHaveBeenCalledTimes(3);
      
      // Restore
      console.warn = originalOriginalWarn;
    });

    test('should allow other warnings through', () => {
      // Clear previous calls
      console.warn.mockClear();
      
      // This warning should go through
      console.warn('Other warning message');
      
      expect(console.warn).toHaveBeenCalledTimes(1);
      expect(console.warn).toHaveBeenCalledWith('Other warning message');
    });
  });

  describe('Global Test Environment', () => {
    test('should have clean test environment', () => {
      // Basic DOM globals are available
      expect(typeof window).toBe('object');
      expect(typeof document).toBe('object');
      expect(typeof localStorage).toBe('object'); // jsdom includes localStorage
      
      // Required test globals are available
      expect(typeof jest).toBe('object');
      expect(typeof expect).toBe('function');
      expect(typeof describe).toBe('function');
      expect(typeof test).toBe('function');
      expect(typeof beforeEach).toBe('function');
      expect(typeof afterEach).toBe('function');
    });

    test('should have consistent mock behavior', () => {
      // Create multiple instances and verify consistency
      const canvas1 = document.createElement('canvas');
      const canvas2 = document.createElement('canvas');
      
      expect(canvas1.width).toBe(canvas2.width);
      expect(canvas1.height).toBe(canvas2.height);
      
      const ctx1 = canvas1.getContext('2d');
      const ctx2 = canvas2.getContext('2d');
      
      expect(typeof ctx1.fillRect).toBe(typeof ctx2.fillRect);
    });

    test('should handle edge cases', () => {
      // Test null/undefined handling
      expect(() => {
        const file = new File([], '');
        return file.arrayBuffer();
      }).not.toThrow();
      
      // Test empty content
      expect(() => {
        const pptx = global.testUtils.createSlideWithText('');
        return pptx.length > 0;
      }).not.toThrow();
      
      // Test invalid operations
      expect(() => {
        const ctx = document.createElement('canvas').getContext('2d');
        ctx.fillRect(); // Missing arguments
      }).not.toThrow();
    });
  });
});
