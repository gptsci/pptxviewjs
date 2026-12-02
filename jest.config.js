/**
 * Jest configuration for PptxViewJS
 * 
 * Copyright 2025 gptsci.com
 * Licensed under the MIT License
 */

module.exports = {
  testEnvironment: 'jsdom',
  
  // Module handling
  moduleNameMapper: {
    '^@/(.*)$': '<rootDir>/src/$1'
  },
  
  // Transform settings
  transform: {
    '^.+\\.js$': 'babel-jest'
  },
  
  // Test file patterns
  testMatch: [
    '**/test/**/*.test.js',
    '!**/test/automated-export-test.js',
    '!**/test/headless-*.js'
  ],
  
  // Setup files
  setupFilesAfterEnv: ['<rootDir>/test/setup.js'],
  
  // Coverage configuration
  collectCoverageFrom: [
    'src/**/*.js',
    '!src/**/*.d.ts'
  ],

  // Coverage thresholds - progressive improvement targets
  coverageThreshold: {
    global: {
      branches: 25,
      functions: 40,
      lines: 35,
      statements: 35
    },
    // Higher standards for core modules
    'src/index.js': {
      branches: 80,
      functions: 90,
      lines: 85,
      statements: 85
    }
  },
  
  // Environment setup
  testEnvironmentOptions: {
    url: 'http://localhost'
  },
  
  // Module directories
  moduleDirectories: ['node_modules', 'src'],
  
  // File extensions to consider
  moduleFileExtensions: ['js', 'json'],
  
  // Verbose output
  verbose: true,
  
  // Timeout for async tests
  testTimeout: 15000,
  
  // Additional Jest options
  clearMocks: true,
  restoreMocks: true,
  
  // Error handling
  errorOnDeprecated: true,
  
  // Reporter configuration
  reporters: [
    'default'
  ],
  
  // Watch mode configuration
  watchPathIgnorePatterns: [
    'node_modules',
    'dist',
    'test-results',
    'coverage'
  ]
};
