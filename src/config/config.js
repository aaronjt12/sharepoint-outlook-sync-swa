// Configuration management for the application
const config = {
  azure: {
    clientId: process.env.REACT_APP_AZURE_CLIENT_ID,
    authority: process.env.REACT_APP_AZURE_AUTHORITY || 'https://login.microsoftonline.com/common',
    redirectUri: process.env.REACT_APP_REDIRECT_URI || window.location.origin,
  },
  api: {
    graphBaseUrl: process.env.REACT_APP_GRAPH_BASE_URL || 'https://graph.microsoft.com/v1.0',
  },
  app: {
    version: process.env.REACT_APP_VERSION || '1.0.0',
    environment: process.env.REACT_APP_ENVIRONMENT || 'development',
  },
};

// Validation
const requiredEnvVars = ['REACT_APP_AZURE_CLIENT_ID'];

const missingVars = requiredEnvVars.filter(varName => !process.env[varName]);
if (missingVars.length > 0) {
  throw new Error(`Missing required environment variables: ${missingVars.join(', ')}`);
}

export default config;
