/**
 * Input: Jest configuration
 * Output: test framework configuration
 * Pos: Jest configuration. If you change this file, update this header and the README in its folder.
 * Jest configuration - test framework settings
 * Used by the npm test scripts
 */

module.exports = {
  // Test environment: Node
  testEnvironment: 'node',

  // Test file patterns
  testMatch: [
    '<rootDir>/src/tests/**/*.test.ts',
    '<rootDir>/src/tests/**/*.spec.ts'
  ],

  // Module path mapping, same as tsconfig
  moduleNameMapper: {
    '^@/(.*)$': '<rootDir>/src/$1'
  },

  // Coverage settings
  collectCoverageFrom: [
    'src/**/*.ts',
    '!src/tests/**',
    '!src/**/*.d.ts',
    '!src/index.ts'
  ],

  // Coverage report folder
  coverageDirectory: 'coverage',

  // Coverage report formats
  coverageReporters: ['text', 'lcov', 'html'],

  // Coverage thresholds, lower values fail
  // Note: utils/logger.ts and utils/error.ts are mocked, so real coverage is a little lower
  // More tests can raise the coverage later
  coverageThreshold: {
    global: {
      branches: 5,
      functions: 20,
      lines: 40,
      statements: 40
    }
  },

  // Timeout (milliseconds)
  testTimeout: 35000,

  // Show detailed test results
  verbose: true,

  // Clear before each test file: mock
  clearMocks: true,

  // Force exit when tests fail
  forceExit: true,

  // Root folder
  rootDir: '.',

  // Module file extensions
  moduleFileExtensions: ['ts', 'tsx', 'js', 'jsx', 'json', 'node'],

  // Use ts-jest to transform TypeScript
  transform: {
    '^.+\\.tsx?$': ['ts-jest', {
      tsconfig: 'tsconfig.json'
    }]
  },

  // Setup files to run before the tests
  setupFilesAfterEnv: ['<rootDir>/src/tests/setup.ts']
};
