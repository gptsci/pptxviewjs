# Testing Guide

This document explains the testing strategy and setup for PptxViewJS.

## Test Structure

The test suite is organized into several categories:

### 1. **Basic Tests** (`test/basic.test.js`)
- Library initialization and structure
- Test utilities and mock APIs
- Browser API mocks (Canvas, File, Fetch, etc.)
- Basic functionality verification

### 2. **Unit Tests** (`test/PPTXViewer.test.js`, `test/utils.test.js`)
- **PPTXViewer Tests**: Core viewer class functionality
  - Constructor and options
  - File loading (File, ArrayBuffer, Uint8Array)
  - URL loading with fetch
  - Rendering pipeline
  - Navigation (next, previous, goToSlide)
  - Event system
  - Error handling
- **Utility Tests**: Helper functions and utilities
  - Coordinate transformations
  - Color utilities
  - String processing
  - Array operations
  - Validation functions
  - Performance utilities

### 3. **Integration Tests** (`test/integration.test.js`)
- End-to-end PPTX processing
- Complex file structures
- Media handling (images, charts)
- Slide rendering pipeline
- Navigation workflows
- Error recovery
- Memory management

### 4. **Performance Tests** (`test/performance.test.js`)
- Loading performance benchmarks
- Rendering speed tests
- Memory usage monitoring
- Concurrency handling
- Stress testing
- Performance regression detection

## Running Tests

### Basic Commands

```bash
# Run all tests
npm test

# Run with coverage
npm run test:coverage

# Run in watch mode (development)
npm run test:watch

# Run for CI (no watch, with coverage)
npm run test:ci
```

### Specific Test Types

```bash
# Run only unit tests
npm run test:unit

# Run only integration tests
npm run test:integration

# Run only performance tests
npm run test:performance

# Run headless browser test
npm run test:headless

# Run all test types sequentially
npm run test:all
```

## Test Configuration

### Jest Configuration (`jest.config.js`)

- **Environment**: jsdom for browser simulation
- **Test Patterns**: All `*.test.js` files in `test/` directory
- **Setup**: `test/setup.js` provides mocks and utilities
- **Coverage**: Tracks coverage with progressive thresholds
- **Timeout**: 15 seconds for async operations

### Coverage Thresholds

- **Global**: 35% lines, 25% branches, 40% functions
- **Core modules**: Higher standards (80%+ for main entry points)
- **Exclusions**: Chart loaders, exporters, development utilities

## Test Utilities

### Global Test Utilities (`global.testUtils`)

```javascript
// Create minimal PPTX structure
const pptx = global.testUtils.createMinimalPptx();

// Create slide with text content
const slideXml = global.testUtils.createSlideWithText('Hello World');

// Wait for async operations
await global.testUtils.wait(100);

// Create mock ZIP file
const mockZip = global.testUtils.createMockZip(files);
```

### Mock APIs

All browser APIs are mocked for testing:

- **Canvas API**: Full 2D context with drawing methods
- **File API**: File, ArrayBuffer, Blob handling
- **Fetch API**: HTTP requests and responses
- **Performance API**: Timing and measurement
- **Image API**: Image loading simulation
- **JSZip**: ZIP file processing

## Writing Tests

### Test Structure

```javascript
describe('Component Name', () => {
  let component;
  
  beforeEach(() => {
    // Setup before each test
    component = new Component();
    jest.clearAllMocks();
  });
  
  afterEach(() => {
    // Cleanup after each test
    if (component) {
      component.destroy();
    }
  });
  
  describe('Feature Group', () => {
    test('should do something specific', async () => {
      // Arrange
      const input = 'test data';
      
      // Act
      const result = await component.process(input);
      
      // Assert
      expect(result).toBe('expected output');
    });
  });
});
```

### Testing Async Operations

```javascript
test('should handle async loading', async () => {
  const viewer = new PPTXViewer({ canvas });
  
  // Mock processor
  viewer.processor = {
    processFile: jest.fn(() => Promise.resolve()),
    getSlidesCount: jest.fn(() => 3),
    initialize: jest.fn(() => Promise.resolve())
  };
  
  await viewer.loadFile(new ArrayBuffer(100));
  
  expect(viewer.isLoaded).toBe(true);
  expect(viewer.slideCount).toBe(3);
});
```

### Testing Events

```javascript
test('should emit events', async () => {
  const viewer = new PPTXViewer();
  const eventSpy = jest.fn();
  
  viewer.on('testEvent', eventSpy);
  viewer.emit('testEvent', 'data');
  
  expect(eventSpy).toHaveBeenCalledWith('data');
});
```

### Testing Errors

```javascript
test('should handle errors gracefully', async () => {
  const viewer = new PPTXViewer();
  viewer.processor = {
    processFile: jest.fn(() => Promise.reject(new Error('Test error')))
  };
  
  await expect(viewer.loadFile(new ArrayBuffer(100)))
    .rejects.toThrow('Test error');
});
```

## Mock Data

### PPTX File Structure

The test utilities provide helpers for creating PPTX-like structures:

```javascript
// Minimal valid PPTX
const pptx = global.testUtils.createMinimalPptx();
// Contains: [Content_Types].xml, _rels/.rels, ppt/presentation.xml, etc.

// Slide with custom content
const slideXml = global.testUtils.createSlideWithText('Custom content');
```

### Mock Responses

```javascript
// Mock successful fetch
global.fetch.mockResolvedValueOnce({
  ok: true,
  status: 200,
  arrayBuffer: () => Promise.resolve(new ArrayBuffer(1000))
});

// Mock JSZip processing
global.JSZip.loadAsync.mockResolvedValue({
  files: mockFileStructure,
  generateAsync: () => Promise.resolve(new ArrayBuffer(100))
});
```

## Debugging Tests

### Debug Mode

```bash
# Run with debug output
DEBUG=jest npm test

# Run specific test file
npm test -- PPTXViewer.test.js

# Run specific test pattern
npm test -- --testNamePattern="should load file"
```

### Common Issues

1. **Timeout errors**: Increase timeout in Jest config or specific tests
2. **Mock not working**: Ensure mocks are set up in `beforeEach`
3. **Memory leaks**: Always call `destroy()` in `afterEach`
4. **Async issues**: Use `await` for all async operations

## Continuous Integration

### GitHub Actions (example)

```yaml
- name: Run Tests
  run: |
    npm ci
    npm run test:ci
    npm run test:headless

- name: Upload Coverage
  uses: codecov/codecov-action@v3
  with:
    file: ./coverage/lcov.info
```

### Quality Gates

The CI pipeline enforces:
- All tests must pass
- Coverage thresholds must be met
- No linting errors
- Performance benchmarks within bounds

## Test Data Management

### Fixtures

Test fixtures are stored in memory as JavaScript objects rather than files to keep the test suite fast and self-contained.

### Cleanup

Tests automatically clean up:
- Created DOM elements
- Event listeners
- Mock implementations
- Temporary data

## Performance Testing

Performance tests measure:
- **Loading speed**: Time to process PPTX files
- **Rendering speed**: Time to draw slides
- **Memory usage**: Memory allocation patterns
- **Concurrency**: Handling multiple operations

Benchmarks help detect performance regressions during development.

## Contributing

When adding new features:

1. Write tests first (TDD approach)
2. Include unit tests for individual functions
3. Add integration tests for user workflows
4. Update performance tests if needed
5. Ensure coverage thresholds are met

For bug fixes:
1. Write a failing test that reproduces the bug
2. Fix the code to make the test pass
3. Verify related tests still pass
