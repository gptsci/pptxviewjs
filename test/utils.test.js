/**
 * Utility Functions Unit Tests
 * Tests for various utility functions and helper modules
 */

// Mock globals before importing
global.CoordinateTransform = {
  emuToMM: jest.fn((emu) => emu / 36000),
  mmToEmu: jest.fn((mm) => mm * 36000),
  emuToPx: jest.fn((emu, dpi = 96) => (emu / 914400) * dpi),
  pxToEmu: jest.fn((px, dpi = 96) => (px / dpi) * 914400)
};

describe('Utility Functions', () => {
  
  describe('CoordinateTransform', () => {
    beforeEach(() => {
      jest.clearAllMocks();
    });

    test('should convert EMU to millimeters', () => {
      const result = global.CoordinateTransform.emuToMM(36000);
      expect(global.CoordinateTransform.emuToMM).toHaveBeenCalledWith(36000);
      expect(result).toBe(1); // 36000 EMU = 1 mm
    });

    test('should convert millimeters to EMU', () => {
      const result = global.CoordinateTransform.mmToEmu(1);
      expect(global.CoordinateTransform.mmToEmu).toHaveBeenCalledWith(1);
      expect(result).toBe(36000); // 1 mm = 36000 EMU
    });

    test('should convert EMU to pixels with default DPI', () => {
      const result = global.CoordinateTransform.emuToPx(914400);
      expect(global.CoordinateTransform.emuToPx).toHaveBeenCalledWith(914400);
      expect(result).toBe(96); // 914400 EMU = 96 px at 96 DPI
    });

    test('should convert pixels to EMU with custom DPI', () => {
      const result = global.CoordinateTransform.pxToEmu(72, 72);
      expect(global.CoordinateTransform.pxToEmu).toHaveBeenCalledWith(72, 72);
      expect(result).toBe(914400); // 72 px at 72 DPI = 914400 EMU
    });
  });

  describe('Color Utilities', () => {
    // Test color conversion utilities
    test('should parse hex colors', () => {
      const parseHex = (hex) => {
        const match = hex.match(/^#([a-f\d]{2})([a-f\d]{2})([a-f\d]{2})$/i);
        if (!match) return null;
        return {
          r: parseInt(match[1], 16),
          g: parseInt(match[2], 16),
          b: parseInt(match[3], 16)
        };
      };

      expect(parseHex('#ff0000')).toEqual({ r: 255, g: 0, b: 0 });
      expect(parseHex('#00ff00')).toEqual({ r: 0, g: 255, b: 0 });
      expect(parseHex('#0000ff')).toEqual({ r: 0, g: 0, b: 255 });
      expect(parseHex('#ffffff')).toEqual({ r: 255, g: 255, b: 255 });
      expect(parseHex('invalid')).toBeNull();
    });

    test('should convert RGB to hex', () => {
      const rgbToHex = (r, g, b) => {
        const toHex = (c) => {
          const hex = Math.round(Math.max(0, Math.min(255, c))).toString(16);
          return hex.length === 1 ? '0' + hex : hex;
        };
        return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
      };

      expect(rgbToHex(255, 0, 0)).toBe('#ff0000');
      expect(rgbToHex(0, 255, 0)).toBe('#00ff00');
      expect(rgbToHex(0, 0, 255)).toBe('#0000ff');
      expect(rgbToHex(255, 255, 255)).toBe('#ffffff');
      expect(rgbToHex(0, 0, 0)).toBe('#000000');
    });

    test('should handle RGBA format', () => {
      const formatRgba = (r, g, b, a = 1) => {
        return `rgba(${Math.round(r)}, ${Math.round(g)}, ${Math.round(b)}, ${a})`;
      };

      expect(formatRgba(255, 0, 0)).toBe('rgba(255, 0, 0, 1)');
      expect(formatRgba(255, 0, 0, 0.5)).toBe('rgba(255, 0, 0, 0.5)');
      expect(formatRgba(128.7, 64.3, 192.9)).toBe('rgba(129, 64, 193, 1)');
    });
  });

  describe('String Utilities', () => {
    test('should escape XML entities', () => {
      const escapeXml = (text) => {
        if (typeof text !== 'string') return text;
        return text
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;')
          .replace(/"/g, '&quot;')
          .replace(/'/g, '&#x27;');
      };

      expect(escapeXml('Hello & Goodbye')).toBe('Hello &amp; Goodbye');
      expect(escapeXml('<tag>')).toBe('&lt;tag&gt;');
      expect(escapeXml('"quoted"')).toBe('&quot;quoted&quot;');
      expect(escapeXml("'single'")).toBe('&#x27;single&#x27;');
    });

    test('should extract text content from XML', () => {
      const extractTextContent = (xmlString) => {
        // Simple text extraction for testing
        return xmlString.replace(/<[^>]*>/g, '').trim();
      };

      expect(extractTextContent('<p>Hello World</p>')).toBe('Hello World');
      expect(extractTextContent('<div><span>Nested</span> Content</div>')).toBe('Nested Content');
      expect(extractTextContent('Plain text')).toBe('Plain text');
    });

    test('should normalize whitespace', () => {
      const normalizeWhitespace = (text) => {
        return text.replace(/\s+/g, ' ').trim();
      };

      expect(normalizeWhitespace('  Multiple   spaces  ')).toBe('Multiple spaces');
      expect(normalizeWhitespace('Line\nBreaks\tTabs')).toBe('Line Breaks Tabs');
      expect(normalizeWhitespace('')).toBe('');
    });
  });

  describe('Array Utilities', () => {
    test('should chunk arrays', () => {
      const chunk = (array, size) => {
        const chunks = [];
        for (let i = 0; i < array.length; i += size) {
          chunks.push(array.slice(i, i + size));
        }
        return chunks;
      };

      expect(chunk([1, 2, 3, 4, 5], 2)).toEqual([[1, 2], [3, 4], [5]]);
      expect(chunk([1, 2, 3, 4], 2)).toEqual([[1, 2], [3, 4]]);
      expect(chunk([], 2)).toEqual([]);
      expect(chunk([1], 2)).toEqual([[1]]);
    });

    test('should find unique values', () => {
      const unique = (array) => [...new Set(array)];

      expect(unique([1, 2, 2, 3, 3, 3])).toEqual([1, 2, 3]);
      expect(unique(['a', 'b', 'a', 'c'])).toEqual(['a', 'b', 'c']);
      expect(unique([])).toEqual([]);
    });

    test('should flatten nested arrays', () => {
      const flatten = (array) => array.flat(Infinity);

      expect(flatten([1, [2, 3], [4, [5, 6]]])).toEqual([1, 2, 3, 4, 5, 6]);
      expect(flatten([[1], [2], [3]])).toEqual([1, 2, 3]);
      expect(flatten([])).toEqual([]);
    });
  });

  describe('Validation Utilities', () => {
    test('should validate numeric ranges', () => {
      const isInRange = (value, min, max) => {
        return typeof value === 'number' && value >= min && value <= max;
      };

      expect(isInRange(5, 0, 10)).toBe(true);
      expect(isInRange(0, 0, 10)).toBe(true);
      expect(isInRange(10, 0, 10)).toBe(true);
      expect(isInRange(-1, 0, 10)).toBe(false);
      expect(isInRange(11, 0, 10)).toBe(false);
      expect(isInRange('5', 0, 10)).toBe(false);
      expect(isInRange(NaN, 0, 10)).toBe(false);
    });

    test('should validate slide indices', () => {
      const isValidSlideIndex = (index, slideCount) => {
        return Number.isInteger(index) && index >= 0 && index < slideCount;
      };

      expect(isValidSlideIndex(0, 5)).toBe(true);
      expect(isValidSlideIndex(4, 5)).toBe(true);
      expect(isValidSlideIndex(-1, 5)).toBe(false);
      expect(isValidSlideIndex(5, 5)).toBe(false);
      expect(isValidSlideIndex(1.5, 5)).toBe(false);
      expect(isValidSlideIndex('1', 5)).toBe(false);
    });

    test('should validate PPTX file signatures', () => {
      const isPptxSignature = (buffer) => {
        if (!buffer || buffer.byteLength < 4) return false;
        const view = new Uint8Array(buffer);
        // Check for ZIP signature (PK)
        return view[0] === 0x50 && view[1] === 0x4B;
      };

      const validZip = new ArrayBuffer(4);
      const validView = new Uint8Array(validZip);
      validView[0] = 0x50; // P
      validView[1] = 0x4B; // K
      validView[2] = 0x03;
      validView[3] = 0x04;

      const invalidBuffer = new ArrayBuffer(4);
      const invalidView = new Uint8Array(invalidBuffer);
      invalidView[0] = 0x00;
      invalidView[1] = 0x00;

      expect(isPptxSignature(validZip)).toBe(true);
      expect(isPptxSignature(invalidBuffer)).toBe(false);
      expect(isPptxSignature(new ArrayBuffer(2))).toBe(false);
      expect(isPptxSignature(null)).toBe(false);
    });
  });

  describe('Performance Utilities', () => {
    test('should measure execution time', async () => {
      const measureTime = async (fn) => {
        const start = performance.now();
        await fn();
        return performance.now() - start;
      };

      // Mock performance.now to return predictable values
      let mockTime = 0;
      performance.now.mockImplementation(() => mockTime);

      const testFn = async () => {
        mockTime += 100; // Simulate 100ms execution
        await testUtils.wait(0);
      };

      const duration = await measureTime(testFn);
      expect(duration).toBe(100);
    });

    test('should debounce function calls', async () => {
      const debounce = (fn, delay) => {
        let timeoutId;
        return (...args) => {
          clearTimeout(timeoutId);
          return new Promise((resolve) => {
            timeoutId = setTimeout(() => resolve(fn(...args)), delay);
          });
        };
      };

      const mockFn = jest.fn();
      const debouncedFn = debounce(mockFn, 100);

      // Call multiple times quickly
      debouncedFn('call1');
      debouncedFn('call2');
      const result = debouncedFn('call3');

      // Wait for debounce delay
      await testUtils.wait(150);
      await result;

      // Should only be called once with the last arguments
      expect(mockFn).toHaveBeenCalledTimes(1);
      expect(mockFn).toHaveBeenCalledWith('call3');
    });

    test('should throttle function calls', () => {
      const throttle = (fn, delay) => {
        let lastCall = 0;
        return (...args) => {
          const now = Date.now();
          if (now - lastCall >= delay) {
            lastCall = now;
            return fn(...args);
          }
        };
      };

      const mockFn = jest.fn();
      const throttledFn = throttle(mockFn, 100);

      // Mock Date.now to control timing
      let mockDate = 1000; // Start with non-zero time
      jest.spyOn(Date, 'now').mockImplementation(() => mockDate);

      throttledFn('call1'); // Should be called (first call)
      expect(mockFn).toHaveBeenCalledTimes(1);
      
      mockDate += 50; // 50ms later
      throttledFn('call2'); // Should be ignored (too soon)
      expect(mockFn).toHaveBeenCalledTimes(1);
      
      mockDate += 60; // 110ms total from first call
      throttledFn('call3'); // Should be called (enough time passed)
      expect(mockFn).toHaveBeenCalledTimes(2);

      expect(mockFn).toHaveBeenNthCalledWith(1, 'call1');
      expect(mockFn).toHaveBeenNthCalledWith(2, 'call3');

      Date.now.mockRestore();
    });
  });

  describe('File Utilities', () => {
    test('should determine file type from extension', () => {
      const getFileType = (filename) => {
        const ext = filename.split('.').pop()?.toLowerCase();
        const types = {
          'pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
          'ppt': 'application/vnd.ms-powerpoint',
          'pdf': 'application/pdf',
          'jpg': 'image/jpeg',
          'jpeg': 'image/jpeg',
          'png': 'image/png'
        };
        return types[ext] || 'application/octet-stream';
      };

      expect(getFileType('presentation.pptx')).toBe('application/vnd.openxmlformats-officedocument.presentationml.presentation');
      expect(getFileType('old.ppt')).toBe('application/vnd.ms-powerpoint');
      expect(getFileType('image.jpg')).toBe('image/jpeg');
      expect(getFileType('image.png')).toBe('image/png');
      expect(getFileType('document.pdf')).toBe('application/pdf');
      expect(getFileType('unknown.xyz')).toBe('application/octet-stream');
    });

    test('should format file sizes', () => {
      const formatFileSize = (bytes) => {
        if (bytes === 0) return '0 B';
        const units = ['B', 'KB', 'MB', 'GB'];
        const i = Math.floor(Math.log(bytes) / Math.log(1024));
        return `${(bytes / Math.pow(1024, i)).toFixed(1)} ${units[i]}`;
      };

      expect(formatFileSize(0)).toBe('0 B');
      expect(formatFileSize(512)).toBe('512.0 B');
      expect(formatFileSize(1024)).toBe('1.0 KB');
      expect(formatFileSize(1536)).toBe('1.5 KB');
      expect(formatFileSize(1048576)).toBe('1.0 MB');
      expect(formatFileSize(1073741824)).toBe('1.0 GB');
    });
  });

  describe('Error Utilities', () => {
    test('should create custom error types', () => {
      class PPTXError extends Error {
        constructor(message, code, details) {
          super(message);
          this.name = 'PPTXError';
          this.code = code;
          this.details = details;
        }
      }

      const error = new PPTXError('Processing failed', 'PROCESS_ERROR', { slide: 1 });
      
      expect(error).toBeInstanceOf(Error);
      expect(error).toBeInstanceOf(PPTXError);
      expect(error.name).toBe('PPTXError');
      expect(error.message).toBe('Processing failed');
      expect(error.code).toBe('PROCESS_ERROR');
      expect(error.details).toEqual({ slide: 1 });
    });

    test('should handle error chains', () => {
      const wrapError = (originalError, message) => {
        const error = new Error(message);
        error.cause = originalError;
        return error;
      };

      const originalError = new Error('Original error');
      const wrappedError = wrapError(originalError, 'Wrapped error');

      expect(wrappedError.message).toBe('Wrapped error');
      expect(wrappedError.cause).toBe(originalError);
    });
  });
});
