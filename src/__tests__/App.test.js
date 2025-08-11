import React from 'react';
import { render, screen } from '@testing-library/react';
import '@testing-library/jest-dom';
import App from '../App';

// Mock MSAL browser library
jest.mock('@azure/msal-browser', () => ({
  PublicClientApplication: jest.fn().mockImplementation(() => ({
    loginPopup: jest.fn(),
    logoutPopup: jest.fn(),
    acquireTokenSilent: jest.fn(),
  })),
}));

jest.mock('@azure/msal-react', () => ({
  MsalProvider: ({ children }) => <div data-testid="msal-provider">{children}</div>,
  useMsal: () => ({
    instance: {
      loginPopup: jest.fn(),
      logoutPopup: jest.fn(),
    },
  }),
  useIsAuthenticated: () => false,
}));

// Mock config
jest.mock('../config/config', () => ({
  default: {
    azure: {
      clientId: 'test-client-id',
      authority: 'https://login.microsoftonline.com/common',
      redirectUri: 'http://localhost:3000',
    },
    api: {
      graphBaseUrl: 'https://graph.microsoft.com/v1.0',
    },
    app: {
      version: '1.0.0',
      environment: 'test',
    },
  },
}));

describe('App Component', () => {
  beforeEach(() => {
    // Clear all mocks before each test
    jest.clearAllMocks();
  });

  test('renders app header with title', () => {
    render(<App />);

    const title = screen.getByText('Outlook to SharePoint Sync');
    expect(title).toBeInTheDocument();

    const version = screen.getByText('v1.0.0');
    expect(version).toBeInTheDocument();
  });

  test('renders authentication section', () => {
    render(<App />);

    const checkbox = screen.getByText('Use the same account for both Outlook and SharePoint');
    expect(checkbox).toBeInTheDocument();

    const signInButton = screen.getByText('Sign in with Microsoft');
    expect(signInButton).toBeInTheDocument();
  });

  test('renders within MSAL provider', () => {
    render(<App />);

    const msalProvider = screen.getByTestId('msal-provider');
    expect(msalProvider).toBeInTheDocument();
  });

  test('has proper app structure', () => {
    render(<App />);

    const app = screen.getByRole('banner'); // header element
    expect(app).toBeInTheDocument();

    const main = screen.getByRole('main');
    expect(main).toBeInTheDocument();
  });
});
