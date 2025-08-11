// Error handling utilities

export const ErrorTypes = {
  AUTHENTICATION: 'AUTHENTICATION',
  NETWORK: 'NETWORK',
  API: 'API',
  VALIDATION: 'VALIDATION',
  UNKNOWN: 'UNKNOWN',
};

export class AppError extends Error {
  constructor(message, type = ErrorTypes.UNKNOWN, details = null) {
    super(message);
    this.name = 'AppError';
    this.type = type;
    this.details = details;
    this.timestamp = new Date().toISOString();
  }
}

export const getErrorType = error => {
  if (error.name === 'InteractionRequiredAuthError') return ErrorTypes.AUTHENTICATION;
  if (error.name === 'NetworkError' || error.message?.includes('network'))
    return ErrorTypes.NETWORK;
  if (error.status || error.response) return ErrorTypes.API;
  return ErrorTypes.UNKNOWN;
};

export const getErrorMessage = error => {
  // User-friendly error messages
  const errorType = error.type || getErrorType(error);
  switch (errorType) {
    case ErrorTypes.AUTHENTICATION:
      return 'Authentication failed. Please log in again.';
    case ErrorTypes.NETWORK:
      return 'Network error. Please check your internet connection.';
    case ErrorTypes.API:
      if (error.status === 403) return 'You do not have permission to perform this action.';
      if (error.status === 429) return 'Too many requests. Please wait and try again.';
      if (error.status >= 500) return 'Server error. Please try again later.';
      return 'An error occurred while processing your request.';
    case ErrorTypes.VALIDATION:
      return error.message || 'Please check your input and try again.';
    default:
      return 'An unexpected error occurred. Please try again.';
  }
};

export const logError = (error, context = {}) => {
  const errorInfo = {
    message: error.message,
    stack: error.stack,
    type: getErrorType(error),
    timestamp: new Date().toISOString(),
    context,
    userAgent: navigator.userAgent,
    url: window.location.href,
  };

  // In development, log to console
  if (process.env.NODE_ENV === 'development') {
    console.error('Error logged:', errorInfo);
  }

  // In production, you would send this to a logging service
  // Example: sendToLoggingService(errorInfo);
};

export const handleApiError = async response => {
  if (!response.ok) {
    let errorDetails;
    try {
      errorDetails = await response.json();
    } catch {
      errorDetails = { message: response.statusText };
    }

    throw new AppError(
      errorDetails.error?.message || errorDetails.message || 'API request failed',
      ErrorTypes.API,
      { status: response.status, details: errorDetails }
    );
  }
  return response;
};
