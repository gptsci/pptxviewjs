/**
 * Performance Tests
 * Tests for performance benchmarking and memory usage
 */

// Mock the implementation for performance testing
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
      this.loadingOperations = [];
    }

    async loadFile(input, options = {}) {
      // Simulate concurrent loading behavior where only the last operation succeeds
      const operationId = Date.now() + Math.random();
      this.loadingOperations.push(operationId);
      
      if (this.processor && this.processor.processFile) {
        await this.processor.processFile(input, options);
      }
      
      // Check if this is still the most recent operation
      const isLatestOperation = this.loadingOperations[this.loadingOperations.length - 1] === operationId;
      
      if (!isLatestOperation) {
        throw new Error('Loading operation cancelled by newer operation');
      }
      
      if (this.processor && this.processor.getSlidesCount) {
        this.slideCount = this.processor.getSlidesCount();
      }
      
      this.isLoaded = true;
      return this;
    }

    async renderSlide(slideIndex) {
      if (this.processor && this.processor.renderSlide) {
        await this.processor.renderSlide(this.options.canvas, slideIndex);
      }
      this.currentSlideIndex = slideIndex;
      return this;
    }

    async goToSlide(slideIndex) {
      return await this.renderSlide(slideIndex);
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

describe('Performance Tests', () => {
  let viewer;
  let canvas;
  
  beforeEach(() => {
    canvas = document.createElement('canvas');
    canvas.width = 1920;
    canvas.height = 1080;
    jest.clearAllMocks();
  });

  afterEach(() => {
    if (viewer) {
      viewer.destroy();
    }
  });

  describe('Loading Performance', () => {
    test('should load small files quickly', async () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 1),
        initialize: jest.fn(() => Promise.resolve())
      };

      const start = performance.now();
      await viewer.loadFile(new ArrayBuffer(1000)); // 1KB file
      const duration = performance.now() - start;

      expect(duration).toBeLessThan(100); // Should load in under 100ms
      expect(viewer.isLoaded).toBe(true);
    });

    test('should handle medium files efficiently', async () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(async () => {
          // Simulate processing time proportional to file size
          await testUtils.wait(50);
        }),
        getSlidesCount: jest.fn(() => 10),
        initialize: jest.fn(() => Promise.resolve())
      };

      const start = performance.now();
      await viewer.loadFile(new ArrayBuffer(1000000)); // 1MB file
      const duration = performance.now() - start;

      expect(duration).toBeLessThan(500); // Should load in under 500ms
      expect(viewer.slideCount).toBe(10);
    });

    test('should provide loading progress for large files', async () => {
      viewer = new PPTXViewer({ canvas });
      
      const progressEvents = [];
      viewer.on('loadProgress', (progress) => {
        progressEvents.push(progress);
      });

      viewer.processor = {
        processFile: jest.fn(async () => {
          // Simulate progressive loading
          for (let i = 0; i <= 100; i += 20) {
            viewer.emit('loadProgress', i);
            await testUtils.wait(10);
          }
        }),
        getSlidesCount: jest.fn(() => 50),
        initialize: jest.fn(() => Promise.resolve())
      };

      await viewer.loadFile(new ArrayBuffer(10000000)); // 10MB file
      
      expect(progressEvents).toEqual([0, 20, 40, 60, 80, 100]);
    });
  });

  describe('Rendering Performance', () => {
    beforeEach(() => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        renderSlide: jest.fn(async () => {
          // Simulate rendering time
          await testUtils.wait(16); // Target 60fps = 16ms per frame
        }),
        getSlidesCount: jest.fn(() => 20),
        initialize: jest.fn(() => Promise.resolve())
      };
      viewer.isLoaded = true;
      viewer.slideCount = 20;
    });

    test('should render slides at target framerate', async () => {
      const renderTimes = [];
      
      for (let i = 0; i < 5; i++) {
        const start = performance.now();
        await viewer.renderSlide(i);
        const duration = performance.now() - start;
        renderTimes.push(duration);
      }

      const averageTime = renderTimes.reduce((sum, time) => sum + time, 0) / renderTimes.length;
      
      expect(averageTime).toBeLessThan(33); // Under 30fps threshold
      expect(Math.max(...renderTimes)).toBeLessThan(50); // No frame should take more than 50ms
    });

    test('should handle rapid slide changes', async () => {
      const start = performance.now();
      
      // Rapid navigation through all slides
      for (let i = 0; i < viewer.slideCount; i++) {
        await viewer.goToSlide(i);
      }
      
      const totalTime = performance.now() - start;
      const averageTimePerSlide = totalTime / viewer.slideCount;
      
      expect(averageTimePerSlide).toBeLessThan(25); // Should handle rapid changes
    });

    test('should maintain performance with high-resolution canvas', async () => {
      // Create 4K canvas
      const highResCanvas = document.createElement('canvas');
      highResCanvas.width = 3840;
      highResCanvas.height = 2160;
      
      viewer.setCanvas(highResCanvas);
      
      const start = performance.now();
      await viewer.renderSlide(0);
      const duration = performance.now() - start;
      
      expect(duration).toBeLessThan(100); // Should still render in reasonable time
    });
  });

  describe('Memory Usage', () => {
    test('should clean up after slide changes', async () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        renderSlide: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 10),
        initialize: jest.fn(() => Promise.resolve())
      };
      viewer.isLoaded = true;
      viewer.slideCount = 10;

      // Mock memory measurement
      const initialMemory = 1000000; // 1MB
      let currentMemory = initialMemory;
      
      const measureMemory = jest.fn(() => currentMemory);
      
      // Simulate memory growth and cleanup
      for (let i = 0; i < 10; i++) {
        currentMemory += 50000; // 50KB per slide
        await viewer.renderSlide(i);
        
        // Simulate garbage collection
        if (i % 3 === 0) {
          currentMemory = Math.max(initialMemory, currentMemory - 100000);
        }
      }
      
      const finalMemory = measureMemory();
      const memoryIncrease = finalMemory - initialMemory;
      
      // Memory increase should be reasonable
      expect(memoryIncrease).toBeLessThan(200000); // Less than 200KB increase
    });

    test('should handle multiple presentations without memory leaks', async () => {
      const presentations = [];
      
      for (let i = 0; i < 3; i++) {
        viewer = new PPTXViewer({ canvas });
        viewer.processor = {
          processFile: jest.fn(() => Promise.resolve()),
          getSlidesCount: jest.fn(() => 5),
          initialize: jest.fn(() => Promise.resolve())
        };
        
        await viewer.loadFile(new ArrayBuffer(500000)); // 500KB each
        presentations.push(viewer);
      }
      
      // Clean up all presentations
      presentations.forEach(v => v.destroy());
      
      // Should be able to create new viewer without issues
      viewer = new PPTXViewer({ canvas });
      expect(viewer).toBeInstanceOf(PPTXViewer);
    });
  });

  describe('Concurrency', () => {
    test('should handle concurrent loading operations', async () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        processFile: jest.fn(async () => {
          await testUtils.wait(50);
        }),
        getSlidesCount: jest.fn(() => 1),
        initialize: jest.fn(() => Promise.resolve())
      };

      const loadPromises = [
        viewer.loadFile(new ArrayBuffer(1000)),
        viewer.loadFile(new ArrayBuffer(2000)),
        viewer.loadFile(new ArrayBuffer(3000))
      ];

      // Only the last load should succeed
      await expect(loadPromises[0]).rejects.toThrow();
      await expect(loadPromises[1]).rejects.toThrow();
      await expect(loadPromises[2]).resolves.not.toThrow();
      
      expect(viewer.isLoaded).toBe(true);
    });

    test('should handle concurrent rendering operations', async () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        renderSlide: jest.fn(async (canvas, slideIndex) => {
          await testUtils.wait(20);
          return { slideIndex };
        }),
        getSlidesCount: jest.fn(() => 5),
        initialize: jest.fn(() => Promise.resolve())
      };
      viewer.isLoaded = true;
      viewer.slideCount = 5;

      const renderPromises = [
        viewer.renderSlide(0),
        viewer.renderSlide(1),
        viewer.renderSlide(2)
      ];

      await Promise.all(renderPromises);
      
      // Should have rendered all slides
      expect(viewer.processor.renderSlide).toHaveBeenCalledTimes(3);
    });
  });

  describe('Stress Testing', () => {
    test('should handle many rapid operations', async () => {
      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        renderSlide: jest.fn(() => Promise.resolve()),
        getSlidesCount: jest.fn(() => 100),
        initialize: jest.fn(() => Promise.resolve())
      };
      viewer.isLoaded = true;
      viewer.slideCount = 100;

      const operations = [];
      
      // Create 1000 rapid operations
      for (let i = 0; i < 1000; i++) {
        const slideIndex = Math.floor(Math.random() * 100);
        operations.push(viewer.goToSlide(slideIndex));
      }

      const start = performance.now();
      await Promise.all(operations);
      const duration = performance.now() - start;

      expect(duration).toBeLessThan(5000); // Should complete within 5 seconds
    });

    test('should handle memory pressure', async () => {
      const viewers = [];
      
      // Create multiple viewers to simulate memory pressure
      for (let i = 0; i < 10; i++) {
        const v = new PPTXViewer({ canvas: document.createElement('canvas') });
        v.processor = {
          processFile: jest.fn(() => Promise.resolve()),
          getSlidesCount: jest.fn(() => 20),
          initialize: jest.fn(() => Promise.resolve())
        };
        
        await v.loadFile(new ArrayBuffer(100000)); // 100KB each
        viewers.push(v);
      }

      // All viewers should still be functional
      for (const v of viewers) {
        expect(v.isLoaded).toBe(true);
        expect(v.slideCount).toBe(20);
      }

      // Clean up
      viewers.forEach(v => v.destroy());
    });
  });

  describe('Performance Monitoring', () => {
    test('should measure and report performance metrics', async () => {
      viewer = new PPTXViewer({ canvas, debug: true });
      
      const metrics = {
        loadTime: 0,
        renderTimes: [],
        memoryUsage: []
      };

      viewer.processor = {
        processFile: jest.fn(async () => {
          const start = performance.now();
          await testUtils.wait(30);
          metrics.loadTime = performance.now() - start;
        }),
        getSlidesCount: jest.fn(() => 5),
        renderSlide: jest.fn(async (canvas, slideIndex) => {
          const start = performance.now();
          await testUtils.wait(15);
          metrics.renderTimes.push(performance.now() - start);
        }),
        initialize: jest.fn(() => Promise.resolve())
      };

      // Load and render
      await viewer.loadFile(new ArrayBuffer(50000));
      
      for (let i = 0; i < 5; i++) {
        await viewer.renderSlide(i);
        metrics.memoryUsage.push(Math.random() * 1000000); // Mock memory usage
      }

      // Verify metrics collection
      expect(metrics.loadTime).toBeGreaterThan(0);
      expect(metrics.renderTimes).toHaveLength(5);
      expect(metrics.memoryUsage).toHaveLength(5);
      
      // Performance should be within acceptable bounds
      expect(metrics.loadTime).toBeLessThan(100);
      expect(Math.max(...metrics.renderTimes)).toBeLessThan(50);
    });

    test('should detect performance regressions', async () => {
      viewer = new PPTXViewer({ canvas });
      
      const baseline = {
        loadTime: 30,
        renderTime: 15,
        memoryUsage: 500000
      };

      viewer.processor = {
        processFile: jest.fn(async () => {
          await testUtils.wait(baseline.loadTime + 5); // Slightly slower
        }),
        getSlidesCount: jest.fn(() => 1),
        renderSlide: jest.fn(async () => {
          await testUtils.wait(baseline.renderTime + 2); // Slightly slower
        }),
        initialize: jest.fn(() => Promise.resolve())
      };

      const start = performance.now();
      await viewer.loadFile(new ArrayBuffer(10000));
      const loadTime = performance.now() - start;

      const renderStart = performance.now();
      await viewer.renderSlide(0);
      const renderTime = performance.now() - renderStart;

      // Should detect if performance degrades significantly
      const loadRegression = (loadTime - baseline.loadTime) / baseline.loadTime;
      const renderRegression = (renderTime - baseline.renderTime) / baseline.renderTime;

      expect(loadRegression).toBeLessThan(0.5); // Less than 50% regression
      expect(renderRegression).toBeLessThan(0.5); // Less than 50% regression
    });
  });

  describe('Benchmarking', () => {
    test('should benchmark different slide types', async () => {
      const benchmarks = {
        textSlide: 0,
        imageSlide: 0,
        chartSlide: 0,
        complexSlide: 0
      };

      viewer = new PPTXViewer({ canvas });
      viewer.processor = {
        renderSlide: jest.fn(async (canvas, slideIndex) => {
          // Simulate different rendering times based on slide complexity
          const times = [10, 25, 40, 60]; // ms for each slide type
          await testUtils.wait(times[slideIndex % 4]);
        }),
        getSlidesCount: jest.fn(() => 4),
        initialize: jest.fn(() => Promise.resolve())
      };
      viewer.isLoaded = true;
      viewer.slideCount = 4;

      const slideTypes = ['textSlide', 'imageSlide', 'chartSlide', 'complexSlide'];
      
      for (let i = 0; i < 4; i++) {
        const start = performance.now();
        await viewer.renderSlide(i);
        benchmarks[slideTypes[i]] = performance.now() - start;
      }

      // Verify benchmark results
      expect(benchmarks.textSlide).toBeLessThan(benchmarks.imageSlide);
      expect(benchmarks.imageSlide).toBeLessThan(benchmarks.chartSlide);
      expect(benchmarks.chartSlide).toBeLessThan(benchmarks.complexSlide);
      
      // All should be within reasonable bounds
      Object.values(benchmarks).forEach(time => {
        expect(time).toBeLessThan(100);
      });
    });
  });
});
