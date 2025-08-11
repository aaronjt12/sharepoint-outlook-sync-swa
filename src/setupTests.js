// jest-dom adds custom jest matchers for asserting on DOM nodes.
import '@testing-library/jest-dom';

// Mock environment variables for testing
process.env.REACT_APP_AZURE_CLIENT_ID = 'test-client-id';
process.env.REACT_APP_AZURE_AUTHORITY = 'https://login.microsoftonline.com/common';
process.env.REACT_APP_REDIRECT_URI = 'http://localhost:3000';
process.env.REACT_APP_GRAPH_BASE_URL = 'https://graph.microsoft.com/v1.0';
process.env.REACT_APP_VERSION = '1.0.0';
process.env.REACT_APP_ENVIRONMENT = 'test';

// Mock crypto for MSAL in test environment
Object.defineProperty(global, 'crypto', {
  value: {
    getRandomValues: arr => arr.map(() => Math.floor(Math.random() * 256)),
    subtle: {
      digest: jest.fn(),
    },
  },
});

// Mock window.location
Object.defineProperty(window, 'location', {
  value: {
    origin: 'http://localhost:3000',
    href: 'http://localhost:3000',
  },
  writable: true,
});

// Mock console methods to reduce noise in tests
global.console = {
  ...console,
  warn: jest.fn(),
  error: jest.fn(),
};
