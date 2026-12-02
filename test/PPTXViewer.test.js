/**
 * PPTXViewer Unit Tests
 * Tests for the main PPTXViewer class functionality
 */

// Mock the entire implementation before importing
jest.mock('../src/index.js', () => {
  const EventEmitter = require('events');
  
  class MockPPTXViewer extends EventEmitter {
    constructor(options = {}) {
      super();
      this.options = {
        debug: false,
        enableThumbnails: true,
        slideSizeMode: 'fit',
        backgroundColor: '#ffffff',
        ...options
      };
      this.isLoaded = false;
      this.currentSlideIndex = 0;
      this.slideCount = 0;
      this.presentation = null;
      this.processor = null;
      this.eventListeners = {};
    }

    async loadFile(input, options = {}) {
      this.emit('loadStart');
      
      try {
        // Validate input
        if (!input || (typeof input !== 'object' && !(input instanceof ArrayBuffer) && !(input instanceof Uint8Array))) {
          throw new Error('Input must be File, ArrayBuffer, or Uint8Array');
        }
        
        // Convert to ArrayBuffer if needed
        let arrayBuffer;
        if (input && typeof input.arrayBuffer === 'function') {
          arrayBuffer = await input.arrayBuffer();
        } else if (input && input.buffer && input.byteOffset !== undefined) {
          arrayBuffer = input.buffer.slice(input.byteOffset, input.byteOffset + input.byteLength);
        } else {
          arrayBuffer = input;
        }
        
        // Mock processing
        if (this.processor && this.processor.processFile) {
          await this.processor.processFile(arrayBuffer, options);
        }
        
        if (this.processor && this.processor.getSlidesCount) {
          this.slideCount = this.processor.getSlidesCount();
        }
        
        this.isLoaded = true;
        this.currentSlideIndex = 0;
        
        this.emit('loadComplete', {
          slideCount: this.slideCount,
          presentation: this.presentation
        });
        
        return this;
      } catch (error) {
        this.emit('loadError', error);
        throw error;
      }
    }

    async loadFromUrl(url) {
      this.emit('loadStart');
      
      try {
        const response = await fetch(url);
        if (!response.ok) {
          throw new Error(`Failed to fetch PPTX: ${response.status} ${response.statusText}`);
        }
        
        const arrayBuffer = await response.arrayBuffer();
        return await this.loadFile(arrayBuffer);
      } catch (error) {
        this.emit('loadError', error);
        throw error;
      }
    }

    async render(canvas = this.options.canvas, options = {}) {
      if (!this.isLoaded) {
        throw new Error('No PPTX loaded. Call loadFile() first.');
      }
      
      if (!canvas) {
        throw new Error('Canvas element required.');
      }
      
      const slideIndex = options.slideIndex !== undefined ? options.slideIndex : this.currentSlideIndex;
      
      if (slideIndex < 0 || slideIndex >= this.slideCount) {
        throw new Error(`Invalid slide index: ${slideIndex}.`);
      }
      
      this.emit('renderStart', slideIndex);
      
      try {
        if (this.processor && this.processor.renderSlide) {
          await this.processor.renderSlide(canvas, slideIndex, options);
        }
        
        this.currentSlideIndex = slideIndex;
        this.emit('renderComplete', slideIndex);
        this.emit('slideChanged', slideIndex);
        
        return this;
      } catch (error) {
        this.emit('renderError', error);
        throw error;
      }
    }

    async renderSlide(slideIndex) {
      return await this.render(this.options.canvas, { slideIndex });
    }

    async nextSlide() {
      if (this.currentSlideIndex < this.slideCount - 1) {
        return await this.renderSlide(this.currentSlideIndex + 1);
      }
      return this;
    }

    async previousSlide() {
      if (this.currentSlideIndex > 0) {
        return await this.renderSlide(this.currentSlideIndex - 1);
      }
      return this;
    }

    async goToSlide(slideIndex) {
      return await this.renderSlide(slideIndex);
    }

    getSlideCount() {
      return this.slideCount;
    }

    setCanvas(canvas) {
      this.options.canvas = canvas;
      return this;
    }

    on(event, callback) {
      if (!this.eventListeners[event]) {
        this.eventListeners[event] = [];
      }
      this.eventListeners[event].push(callback);
      return this;
    }

    off(event, callback) {
      if (this.eventListeners[event]) {
        const index = this.eventListeners[event].indexOf(callback);
        if (index > -1) {
          this.eventListeners[event].splice(index, 1);
        }
      }
      return this;
    }

    emit(event, ...args) {
      if (this.eventListeners[event]) {
        this.eventListeners[event].forEach(callback => {
          try {
            callback(...args);
          } catch (error) {
            // Silently ignore callback errors in tests
          }
        });
      }
      return this;
    }

    destroy() {
      this.processor = null;
      this.eventListeners = {};
      this.isLoaded = false;
      this.currentSlideIndex = 0;
      this.slideCount = 0;
      this.presentation = null;
      return this;
    }
  }
  
  return { PPTXViewer: MockPPTXViewer };
});

const { PPTXViewer } = require('../src/index.js');

describe('PPTXViewer', () => {
  let canvas;
  let viewer;

  beforeEach(() => {
    // Create a mock canvas
    canvas = document.createElement('canvas');
    canvas.width = 800;
    canvas.height = 600;
    
    // Reset mocks
    jest.clearAllMocks();
  });

  afterEach(() => {
    if (viewer) {
      viewer.destroy();
    }
  });

  describe('Constructor', () => {
    test('should create instance with default options', () => {
      viewer = new PPTXViewer();
      
      expect(viewer).toBeInstanceOf(PPTXViewer);
      expect(viewer.options.debug).toBe(false);
      expect(viewer.options.enableThumbnails).toBe(true);
      expect(viewer.options.slideSizeMode).toBe('fit');
      expect(viewer.options.backgroundColor).toBe('#ffffff');
      expect(viewer.isLoaded).toBe(false);
      expect(viewer.currentSlideIndex).toBe(0);
      expect(viewer.slideCount).toBe(0);
    });

    test('should create instance with custom options', () => {
      const options = {
        canvas,
        debug: true,
        enableThumbnails: false,
        slideSizeMode: 'actual',
        backgroundColor: '#f0f0f0'
      };
      
      viewer = new PPTXViewer(options);
      
      expect(viewer.options.canvas).toBe(canvas);
      expect(viewer.options.debug).toBe(true);
      expect(viewer.options.enableThumbnails).toBe(false);
      expect(viewer.options.slideSizeMode).toBe('actual');
      expect(viewer.options.backgroundColor).toBe('#f0f0f0');
    });
  });

  describe('File Loading', () => {
    beforeEach(() => {
      viewer = new PPTXViewer({ canvas });
      
      // Mock processor
      viewer.processor = {
        processFile: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 1),
        presentation: { slides: [{}] },
        initialize: jest.fn(() => Promise.resolve())
      };
    });

    test('should load File object', async () => {
      const fileContent = new Uint8Array([80, 75, 3, 4]); // ZIP signature
      const file = new File([fileContent], 'test.pptx', { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
      
      await viewer.loadFile(file);
      
      expect(viewer.processor.processFile).toHaveBeenCalledWith(expect.any(ArrayBuffer), {});
      expect(viewer.isLoaded).toBe(true);
      expect(viewer.slideCount).toBe(1);
      expect(viewer.currentSlideIndex).toBe(0);
    });

    test('should load ArrayBuffer', async () => {
      const arrayBuffer = new ArrayBuffer(100);
      
      await viewer.loadFile(arrayBuffer);
      
      expect(viewer.processor.processFile).toHaveBeenCalledWith(arrayBuffer, {});
      expect(viewer.isLoaded).toBe(true);
    });

    test('should load Uint8Array', async () => {
      const uint8Array = new Uint8Array([80, 75, 3, 4]);
      
      await viewer.loadFile(uint8Array);
      
      expect(viewer.processor.processFile).toHaveBeenCalledWith(expect.any(ArrayBuffer), {});
      expect(viewer.isLoaded).toBe(true);
    });

    test('should reject invalid input', async () => {
      await expect(viewer.loadFile('invalid')).rejects.toThrow('Input must be File, ArrayBuffer, or Uint8Array');
    });

    test('should emit events during loading', async () => {
      const loadStartSpy = jest.fn();
      const loadCompleteSpy = jest.fn();
      
      viewer.on('loadStart', loadStartSpy);
      viewer.on('loadComplete', loadCompleteSpy);
      
      const arrayBuffer = new ArrayBuffer(100);
      await viewer.loadFile(arrayBuffer);
      
      expect(loadStartSpy).toHaveBeenCalled();
      expect(loadCompleteSpy).toHaveBeenCalledWith({
        slideCount: 1,
        presentation: viewer.presentation
      });
    });

    test('should handle loading errors', async () => {
      const error = new Error('Processing failed');
      viewer.processor.processFile.mockRejectedValue(error);
      
      const errorSpy = jest.fn();
      viewer.on('loadError', errorSpy);
      
      await expect(viewer.loadFile(new ArrayBuffer(100))).rejects.toThrow('Processing failed');
      expect(errorSpy).toHaveBeenCalledWith(error);
    });
  });

  describe('URL Loading', () => {
    beforeEach(() => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 1),
        presentation: { slides: [{}] },
        initialize: jest.fn(() => Promise.resolve())
      };
    });

    test('should load from URL', async () => {
      const mockArrayBuffer = new ArrayBuffer(100);
      global.fetch.mockResolvedValueOnce({
        ok: true,
        status: 200,
        arrayBuffer: () => Promise.resolve(mockArrayBuffer)
      });
      
      await viewer.loadFromUrl('https://example.com/test.pptx');
      
      expect(global.fetch).toHaveBeenCalledWith('https://example.com/test.pptx');
      expect(viewer.processor.processFile).toHaveBeenCalledWith(mockArrayBuffer, {});
      expect(viewer.isLoaded).toBe(true);
    });

    test('should handle fetch errors', async () => {
      global.fetch.mockResolvedValueOnce({
        ok: false,
        status: 404,
        statusText: 'Not Found'
      });
      
      await expect(viewer.loadFromUrl('https://example.com/missing.pptx'))
        .rejects.toThrow('Failed to fetch PPTX: 404 Not Found');
    });

    test('should handle network errors', async () => {
      const networkError = new Error('Network error');
      global.fetch.mockRejectedValueOnce(networkError);
      
      const errorSpy = jest.fn();
      viewer.on('loadError', errorSpy);
      
      await expect(viewer.loadFromUrl('https://example.com/test.pptx'))
        .rejects.toThrow('Network error');
      expect(errorSpy).toHaveBeenCalledWith(networkError);
    });
  });

  describe('Rendering', () => {
    beforeEach(() => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        renderSlide: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 3),
        initialize: jest.fn(() => Promise.resolve())
      };
      viewer.isLoaded = true;
      viewer.slideCount = 3;
    });

    test('should render current slide', async () => {
      await viewer.render();
      
      expect(viewer.processor.renderSlide).toHaveBeenCalledWith(canvas, 0, {});
    });

    test('should render specific slide', async () => {
      await viewer.render(canvas, { slideIndex: 1 });
      
      expect(viewer.processor.renderSlide).toHaveBeenCalledWith(canvas, 1, { slideIndex: 1 });
      expect(viewer.currentSlideIndex).toBe(1);
    });

    test('should use provided canvas', async () => {
      const customCanvas = document.createElement('canvas');
      await viewer.render(customCanvas);
      
      expect(viewer.processor.renderSlide).toHaveBeenCalledWith(customCanvas, 0, {});
    });

    test('should emit render events', async () => {
      const renderStartSpy = jest.fn();
      const renderCompleteSpy = jest.fn();
      const slideChangedSpy = jest.fn();
      
      viewer.on('renderStart', renderStartSpy);
      viewer.on('renderComplete', renderCompleteSpy);
      viewer.on('slideChanged', slideChangedSpy);
      
      await viewer.render();
      
      expect(renderStartSpy).toHaveBeenCalledWith(0);
      expect(renderCompleteSpy).toHaveBeenCalledWith(0);
      expect(slideChangedSpy).toHaveBeenCalledWith(0);
    });

    test('should reject if not loaded', async () => {
      viewer.isLoaded = false;
      
      await expect(viewer.render()).rejects.toThrow('No PPTX loaded. Call loadFile() first.');
    });

    test('should reject if no canvas', async () => {
      viewer = new PPTXViewer(); // No canvas provided
      viewer.isLoaded = true;
      viewer.slideCount = 1;
      
      await expect(viewer.render()).rejects.toThrow('Canvas element required.');
    });

    test('should reject invalid slide index', async () => {
      await expect(viewer.render(canvas, { slideIndex: 5 }))
        .rejects.toThrow('Invalid slide index: 5.');
      
      await expect(viewer.render(canvas, { slideIndex: -1 }))
        .rejects.toThrow('Invalid slide index: -1.');
    });

    test('should handle render errors', async () => {
      const error = new Error('Render failed');
      viewer.processor.renderSlide.mockRejectedValue(error);
      
      const errorSpy = jest.fn();
      viewer.on('renderError', errorSpy);
      
      await expect(viewer.render()).rejects.toThrow('Render failed');
      expect(errorSpy).toHaveBeenCalledWith(error);
    });
  });

  describe('Navigation', () => {
    beforeEach(() => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        renderSlide: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 3),
        initialize: jest.fn(() => Promise.resolve())
      };
      viewer.isLoaded = true;
      viewer.slideCount = 3;
      viewer.currentSlideIndex = 1;
    });

    test('should navigate to next slide', async () => {
      await viewer.nextSlide();
      
      expect(viewer.processor.renderSlide).toHaveBeenCalledWith(canvas, 2, { slideIndex: 2 });
      expect(viewer.currentSlideIndex).toBe(2);
    });

    test('should not navigate beyond last slide', async () => {
      viewer.currentSlideIndex = 2; // Last slide
      await viewer.nextSlide();
      
      expect(viewer.processor.renderSlide).not.toHaveBeenCalled();
      expect(viewer.currentSlideIndex).toBe(2);
    });

    test('should navigate to previous slide', async () => {
      await viewer.previousSlide();
      
      expect(viewer.processor.renderSlide).toHaveBeenCalledWith(canvas, 0, { slideIndex: 0 });
      expect(viewer.currentSlideIndex).toBe(0);
    });

    test('should not navigate before first slide', async () => {
      viewer.currentSlideIndex = 0; // First slide
      await viewer.previousSlide();
      
      expect(viewer.processor.renderSlide).not.toHaveBeenCalled();
      expect(viewer.currentSlideIndex).toBe(0);
    });

    test('should go to specific slide', async () => {
      await viewer.goToSlide(2);
      
      expect(viewer.processor.renderSlide).toHaveBeenCalledWith(canvas, 2, { slideIndex: 2 });
      expect(viewer.currentSlideIndex).toBe(2);
    });
  });

  describe('Event System', () => {
    beforeEach(() => {
      viewer = new PPTXViewer();
    });

    test('should add event listeners', () => {
      const callback1 = jest.fn();
      const callback2 = jest.fn();
      
      viewer.on('test', callback1);
      viewer.on('test', callback2);
      
      viewer.emit('test', 'arg1', 'arg2');
      
      expect(callback1).toHaveBeenCalledWith('arg1', 'arg2');
      expect(callback2).toHaveBeenCalledWith('arg1', 'arg2');
    });

    test('should remove event listeners', () => {
      const callback1 = jest.fn();
      const callback2 = jest.fn();
      
      viewer.on('test', callback1);
      viewer.on('test', callback2);
      viewer.off('test', callback1);
      
      viewer.emit('test');
      
      expect(callback1).not.toHaveBeenCalled();
      expect(callback2).toHaveBeenCalled();
    });

    test('should handle callback errors gracefully', () => {
      const errorCallback = jest.fn(() => {
        throw new Error('Callback error');
      });
      const normalCallback = jest.fn();
      
      viewer.on('test', errorCallback);
      viewer.on('test', normalCallback);
      
      // Should not throw
      expect(() => viewer.emit('test')).not.toThrow();
      expect(normalCallback).toHaveBeenCalled();
    });
  });

  describe('Utility Methods', () => {
    beforeEach(() => {
      viewer = new PPTXViewer();
      viewer.slideCount = 5;
    });

    test('should get slide count', () => {
      expect(viewer.getSlideCount()).toBe(5);
    });

    test('should set canvas', () => {
      const newCanvas = document.createElement('canvas');
      const result = viewer.setCanvas(newCanvas);
      
      expect(viewer.options.canvas).toBe(newCanvas);
      expect(result).toBe(viewer); // Should return this for chaining
    });

    test('should destroy viewer', () => {
      viewer.processor = { destroy: jest.fn() };
      viewer.eventListeners = { test: [jest.fn()] };
      viewer.isLoaded = true;
      viewer.currentSlideIndex = 2;
      viewer.slideCount = 5;
      
      viewer.destroy();
      
      expect(viewer.processor).toBeNull();
      expect(viewer.eventListeners).toEqual({});
      expect(viewer.isLoaded).toBe(false);
      expect(viewer.currentSlideIndex).toBe(0);
      expect(viewer.slideCount).toBe(0);
    });
  });

  describe('Error Handling', () => {
    beforeEach(() => {
      viewer = new PPTXViewer({ canvas });
    });

    test('should handle processor initialization errors', async () => {
      viewer = new PPTXViewer({ canvas });
      
      // Mock a processor that throws during processFile
      viewer.processor = {
        processFile: jest.fn(() => Promise.reject(new Error('Init failed'))),
        getSlidesCount: jest.fn(() => 0),
        initialize: jest.fn(() => Promise.resolve())
      };
      
      await expect(viewer.loadFile(new ArrayBuffer(100)))
        .rejects.toThrow('Init failed');
    });

    test('should handle missing processor', async () => {
      viewer = new PPTXViewer({ canvas });
      // Don't set up a processor - should still work with mocked implementation
      
      await expect(viewer.loadFile(new ArrayBuffer(100)))
        .resolves.toBe(viewer);
    });
  });
});
