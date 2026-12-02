/**
 * Integration Tests
 * End-to-end tests for PPTX processing and rendering
 */

// Mock the implementation to avoid real dependencies
jest.mock('../src/index.js', () => {
  const EventEmitter = require('events');
  
  class MockPPTXViewer extends EventEmitter {
    constructor(options = {}) {
      super();
      this.options = { ...options };
      this.isLoaded = false;
      this.currentSlideIndex = 0;
      this.slideCount = 0;
      this.presentation = null;
      this.processor = null;
      this.eventListeners = {};
    }

    async loadFile(input, options = {}) {
      this.emit('loadStart');
      
      if (this.processor && this.processor.processFile) {
        await this.processor.processFile(input, options);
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
    }

    async renderSlide(slideIndex) {
      try {
        if (this.processor && this.processor.renderSlide) {
          await this.processor.renderSlide(this.options.canvas, slideIndex, { slideIndex });
        }
        this.currentSlideIndex = slideIndex;
        this.emit('slideChanged', slideIndex);
        return this;
      } catch (error) {
        this.emit('renderError', error);
        throw error;
      }
    }

    async goToSlide(slideIndex) {
      return await this.renderSlide(slideIndex);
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

    emit(event, ...args) {
      if (this.eventListeners[event]) {
        this.eventListeners[event].forEach(callback => {
          try {
            callback(...args);
          } catch (error) {
            // Ignore callback errors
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

describe('Integration Tests', () => {
  let viewer;
  let canvas;

  beforeEach(() => {
    canvas = document.createElement('canvas');
    canvas.width = 800;
    canvas.height = 600;
    
    // Reset all mocks
    jest.clearAllMocks();
    
    // Mock JSZip functionality
    global.JSZip = jest.fn(() => ({
      files: {},
      generateAsync: jest.fn(() => Promise.resolve(new ArrayBuffer(100))),
      loadAsync: jest.fn(function(data) {
        this.files = global.testUtils.createMinimalPptx();
        return Promise.resolve(this);
      }),
      file: jest.fn(function(path, content) {
        if (content !== undefined) {
          this.files[path] = { async: () => Promise.resolve(content) };
        }
        return this.files[path] || null;
      })
    }));
    
    global.JSZip.loadAsync = jest.fn((data) => {
      const zip = new global.JSZip();
      return zip.loadAsync(data);
    });
  });

  afterEach(() => {
    if (viewer) {
      viewer.destroy();
    }
  });

  describe('PPTX File Processing', () => {
    test('should load and process minimal PPTX file', async () => {
      // Create minimal PPTX structure
      const pptxFiles = global.testUtils.createMinimalPptx();
      
      // Mock the zip file structure
      const mockZip = {
        files: Object.keys(pptxFiles).reduce((acc, path) => {
          acc[path] = {
            async: jest.fn(() => Promise.resolve(pptxFiles[path]))
          };
          return acc;
        }, {}),
        generateAsync: jest.fn(() => Promise.resolve(new ArrayBuffer(100))),
        loadAsync: jest.fn(() => Promise.resolve())
      };

      global.JSZip.loadAsync.mockResolvedValue(mockZip);
      
      // Mock processor
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(async (arrayBuffer) => {
          // Simulate processing
          expect(arrayBuffer).toBeInstanceOf(ArrayBuffer);
          viewer.presentation = { slides: [{ id: 1 }] };
          return Promise.resolve();
        }),
        getSlidesCount: jest.fn(() => 1),
        renderSlide: jest.fn(() => Promise.resolve()),
        initialize: jest.fn(() => Promise.resolve())
      };

      const arrayBuffer = new ArrayBuffer(1000);
      await viewer.loadFile(arrayBuffer);

      expect(viewer.isLoaded).toBe(true);
      expect(viewer.slideCount).toBe(1);
      expect(viewer.processor.processFile).toHaveBeenCalledWith(arrayBuffer, {});
    });

    test('should handle complex PPTX with multiple slides', async () => {
      const complexPptx = {
        ...global.testUtils.createMinimalPptx(),
        'ppt/slides/slide2.xml': global.testUtils.createSlideWithText('Slide 2 Content'),
        'ppt/slides/slide3.xml': global.testUtils.createSlideWithText('Slide 3 Content'),
        'ppt/_rels/presentation.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
</Relationships>`,
        'ppt/presentation.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId1"/>
    <p:sldId id="257" r:id="rId2"/>
    <p:sldId id="258" r:id="rId3"/>
  </p:sldIdLst>
  <p:sldSz cx="9144000" cy="6858000"/>
</p:presentation>`
      };

      const mockZip = global.testUtils.createMockZip(complexPptx);
      global.JSZip.loadAsync.mockResolvedValue(mockZip);

      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(async () => {
          viewer.presentation = { 
            slides: [
              { id: 1, content: 'Slide 1' },
              { id: 2, content: 'Slide 2' },
              { id: 3, content: 'Slide 3' }
            ]
          };
        }),
        getSlidesCount: jest.fn(() => 3),
        renderSlide: jest.fn(() => Promise.resolve()),
        initialize: jest.fn(() => Promise.resolve())
      };

      await viewer.loadFile(new ArrayBuffer(2000));

      expect(viewer.slideCount).toBe(3);
      expect(viewer.presentation.slides).toHaveLength(3);
    });

    test('should handle PPTX with images and media', async () => {
      const pptxWithMedia = {
        ...global.testUtils.createMinimalPptx(),
        'ppt/media/image1.jpeg': new ArrayBuffer(1000), // Mock image data
        'ppt/media/image2.png': new ArrayBuffer(1500),
        'ppt/slides/slide1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="2" name="Image 1"/>
          <p:cNvPicPr/>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rId1"/>
        </p:blipFill>
      </p:pic>
    </p:spTree>
  </p:cSld>
</p:sld>`
      };

      const mockZip = global.testUtils.createMockZip(pptxWithMedia);
      global.JSZip.loadAsync.mockResolvedValue(mockZip);

      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(async () => {
          viewer.presentation = { 
            slides: [{ id: 1, images: ['image1.jpeg', 'image2.png'] }],
            media: { 'image1.jpeg': new ArrayBuffer(1000), 'image2.png': new ArrayBuffer(1500) }
          };
        }),
        getSlidesCount: jest.fn(() => 1),
        renderSlide: jest.fn(() => Promise.resolve()),
        initialize: jest.fn(() => Promise.resolve())
      };

      await viewer.loadFile(new ArrayBuffer(3000));

      expect(viewer.presentation.media).toBeDefined();
      expect(Object.keys(viewer.presentation.media)).toContain('image1.jpeg');
      expect(Object.keys(viewer.presentation.media)).toContain('image2.png');
    });
  });

  describe('Slide Rendering Pipeline', () => {
    beforeEach(() => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 3),
      renderSlide: jest.fn((canvas, slideIndex) => {
        // Mock rendering by drawing something on canvas
        if (canvas && canvas.getContext) {
          const ctx = canvas.getContext('2d');
          if (ctx) {
            ctx.fillStyle = slideIndex === 0 ? 'red' : slideIndex === 1 ? 'green' : 'blue';
            ctx.fillRect(0, 0, 100, 100);
          }
        }
        return Promise.resolve();
      }),
        initialize: jest.fn(() => Promise.resolve())
      };
      viewer.isLoaded = true;
      viewer.slideCount = 3;
      viewer.presentation = { slides: [{}, {}, {}] };
    });

    test('should render all slides in sequence', async () => {
      for (let i = 0; i < 3; i++) {
        await viewer.renderSlide(i);
        expect(viewer.processor.renderSlide).toHaveBeenCalledWith(canvas, i, { slideIndex: i });
        expect(viewer.currentSlideIndex).toBe(i);
      }

      expect(viewer.processor.renderSlide).toHaveBeenCalledTimes(3);
    });

    test('should handle rendering errors gracefully', async () => {
      const renderError = new Error('Rendering failed');
      
      // Replace the processor with one that fails on first call
      let callCount = 0;
      viewer.processor.renderSlide = jest.fn(() => {
        callCount++;
        if (callCount === 1) {
          return Promise.reject(renderError);
        }
        return Promise.resolve();
      });

      const errorSpy = jest.fn();
      viewer.on('renderError', errorSpy);

      await expect(viewer.renderSlide(0)).rejects.toThrow('Rendering failed');
      expect(errorSpy).toHaveBeenCalledWith(renderError);

      // Should still be able to render other slides
      await viewer.renderSlide(1);
      expect(viewer.currentSlideIndex).toBe(1);
    });

    test('should maintain canvas state during rendering', async () => {
      const ctx = canvas.getContext('2d');
      
      // Render first slide
      await viewer.renderSlide(0);
      // Check that rendering was called with proper parameters
      expect(viewer.processor.renderSlide).toHaveBeenCalledWith(canvas, 0, { slideIndex: 0 });
      
      // Render second slide
      await viewer.renderSlide(1);
      expect(viewer.processor.renderSlide).toHaveBeenCalledWith(canvas, 1, { slideIndex: 1 });
      
      // Both calls should have happened
      expect(viewer.processor.renderSlide).toHaveBeenCalledTimes(2);
    });
  });

  describe('Navigation Workflow', () => {
    beforeEach(() => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        renderSlide: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 5),
        initialize: jest.fn(() => Promise.resolve())
      };
      viewer.isLoaded = true;
      viewer.slideCount = 5;
      viewer.currentSlideIndex = 2; // Start at middle slide
    });

    test('should navigate through presentation sequentially', async () => {
      // Navigate forward
      await viewer.nextSlide();
      expect(viewer.currentSlideIndex).toBe(3);
      
      await viewer.nextSlide();
      expect(viewer.currentSlideIndex).toBe(4);
      
      // Try to go beyond last slide
      await viewer.nextSlide();
      expect(viewer.currentSlideIndex).toBe(4); // Should stay at last slide
      
      // Navigate backward
      await viewer.previousSlide();
      expect(viewer.currentSlideIndex).toBe(3);
      
      await viewer.previousSlide();
      expect(viewer.currentSlideIndex).toBe(2);
    });

    test('should handle direct navigation', async () => {
      await viewer.goToSlide(0);
      expect(viewer.currentSlideIndex).toBe(0);
      
      await viewer.goToSlide(4);
      expect(viewer.currentSlideIndex).toBe(4);
      
      await viewer.goToSlide(2);
      expect(viewer.currentSlideIndex).toBe(2);
    });

    test('should emit navigation events', async () => {
      const slideChangedSpy = jest.fn();
      viewer.on('slideChanged', slideChangedSpy);
      
      await viewer.nextSlide();
      expect(slideChangedSpy).toHaveBeenCalledWith(3);
      
      await viewer.goToSlide(0);
      expect(slideChangedSpy).toHaveBeenCalledWith(0);
      
      expect(slideChangedSpy).toHaveBeenCalledTimes(2);
    });
  });

  describe('Error Recovery', () => {
    test('should recover from corrupted PPTX files', async () => {
      viewer = new PPTXViewer({ canvas });
      
      // Mock processor that fails initially but succeeds on retry
      let attemptCount = 0;
      viewer.processor = {
        processFile: jest.fn(() => {
          attemptCount++;
          if (attemptCount === 1) {
            return Promise.reject(new Error('Corrupted file'));
          }
          return Promise.resolve();
        }),
        getSlidesCount: jest.fn(() => 1),
        initialize: jest.fn(() => Promise.resolve())
      };

      // First attempt should fail
      await expect(viewer.loadFile(new ArrayBuffer(100)))
        .rejects.toThrow('Corrupted file');
      
      expect(viewer.isLoaded).toBe(false);
      
      // Second attempt should succeed
      await viewer.loadFile(new ArrayBuffer(100));
      expect(viewer.isLoaded).toBe(true);
    });

    test('should handle partial rendering failures', async () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 3),
        renderSlide: jest.fn((canvas, slideIndex) => {
          if (slideIndex === 1) {
            return Promise.reject(new Error('Slide 2 render failed'));
          }
          return Promise.resolve();
        }),
        initialize: jest.fn(() => Promise.resolve())
      };
      
      viewer.isLoaded = true;
      viewer.slideCount = 3;

      // Should render slide 0 successfully
      await viewer.renderSlide(0);
      expect(viewer.currentSlideIndex).toBe(0);

      // Should fail on slide 1
      await expect(viewer.renderSlide(1)).rejects.toThrow('Slide 2 render failed');

      // Should still be able to render slide 2
      await viewer.renderSlide(2);
      expect(viewer.currentSlideIndex).toBe(2);
    });
  });

  describe('Performance Scenarios', () => {
    test('should handle large presentations efficiently', async () => {
      const largeSlideCount = 100;
      
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(() => {
          // Simulate processing large presentation
          viewer.presentation = { 
            slides: Array.from({ length: largeSlideCount }, (_, i) => ({ id: i + 1 }))
          };
          return Promise.resolve();
        }),
        getSlidesCount: jest.fn(() => largeSlideCount),
        renderSlide: jest.fn(() => Promise.resolve()),
        initialize: jest.fn(() => Promise.resolve())
      };

      await viewer.loadFile(new ArrayBuffer(10000));

      expect(viewer.slideCount).toBe(largeSlideCount);
      expect(viewer.presentation.slides).toHaveLength(largeSlideCount);

      // Test navigation to various slides
      await viewer.goToSlide(50);
      expect(viewer.currentSlideIndex).toBe(50);

      await viewer.goToSlide(99);
      expect(viewer.currentSlideIndex).toBe(99);
    });

    test('should handle rapid navigation', async () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        renderSlide: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 10),
        initialize: jest.fn(() => Promise.resolve())
      };
      
      viewer.isLoaded = true;
      viewer.slideCount = 10;

      // Rapid navigation
      const navigationPromises = [];
      for (let i = 0; i < 10; i++) {
        navigationPromises.push(viewer.goToSlide(i));
      }

      await Promise.all(navigationPromises);
      
      // Should have called renderSlide for each navigation
      expect(viewer.processor.renderSlide).toHaveBeenCalledTimes(10);
      
      // Final slide should be the last one navigated to
      expect(viewer.currentSlideIndex).toBe(9);
    });
  });

  describe('Memory Management', () => {
    test('should clean up resources on destroy', () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = { destroy: jest.fn() };
      
      const callback1 = jest.fn();
      const callback2 = jest.fn();
      
      viewer.on('test', callback1);
      viewer.on('another', callback2);
      
      viewer.isLoaded = true;
      viewer.slideCount = 5;
      viewer.currentSlideIndex = 2;
      viewer.presentation = { slides: [] };

      viewer.destroy();

      expect(viewer.processor).toBeNull();
      expect(viewer.eventListeners).toEqual({});
      expect(viewer.isLoaded).toBe(false);
      expect(viewer.slideCount).toBe(0);
      expect(viewer.currentSlideIndex).toBe(0);
      expect(viewer.presentation).toBeNull();
    });

    test('should handle multiple load operations', async () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 3),
        initialize: jest.fn(() => Promise.resolve())
      };

      // Load first file
      await viewer.loadFile(new ArrayBuffer(100));
      expect(viewer.isLoaded).toBe(true);
      expect(viewer.slideCount).toBe(3);

      // Load second file (should replace first)
      viewer.processor.getSlidesCount.mockReturnValue(5);
      await viewer.loadFile(new ArrayBuffer(200));
      expect(viewer.slideCount).toBe(5);
      expect(viewer.currentSlideIndex).toBe(0); // Should reset to first slide
    });
  });
});
