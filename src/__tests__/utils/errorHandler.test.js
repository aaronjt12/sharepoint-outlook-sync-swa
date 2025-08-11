import {
  AppError,
  ErrorTypes,
  getErrorType,
  getErrorMessage,
  handleApiError,
} from '../../utils/errorHandler';

describe('Error Handler Utils', () => {
  describe('AppError', () => {
    test('creates error with message and type', () => {
      const error = new AppError('Test error', ErrorTypes.VALIDATION);

      expect(error.message).toBe('Test error');
      expect(error.type).toBe(ErrorTypes.VALIDATION);
      expect(error.name).toBe('AppError');
      expect(error.timestamp).toBeDefined();
    });

    test('defaults to UNKNOWN type', () => {
      const error = new AppError('Test error');

      expect(error.type).toBe(ErrorTypes.UNKNOWN);
    });
  });

  describe('getErrorType', () => {
    test('identifies authentication errors', () => {
      const error = { name: 'InteractionRequiredAuthError' };
      expect(getErrorType(error)).toBe(ErrorTypes.AUTHENTICATION);
    });

    test('identifies network errors', () => {
      const error = { name: 'NetworkError' };
      expect(getErrorType(error)).toBe(ErrorTypes.NETWORK);

      const error2 = { message: 'network timeout' };
      expect(getErrorType(error2)).toBe(ErrorTypes.NETWORK);
    });

    test('identifies API errors', () => {
      const error = { status: 404 };
      expect(getErrorType(error)).toBe(ErrorTypes.API);

      const error2 = { response: {} };
      expect(getErrorType(error2)).toBe(ErrorTypes.API);
    });

    test('defaults to UNKNOWN', () => {
      const error = { message: 'unknown error' };
      expect(getErrorType(error)).toBe(ErrorTypes.UNKNOWN);
    });
  });

  describe('getErrorMessage', () => {
    test('returns user-friendly messages for different error types', () => {
      // Test with error objects that have type property
      const authError = { type: ErrorTypes.AUTHENTICATION };
      expect(getErrorMessage(authError)).toBe('Authentication failed. Please log in again.');

      const networkError = { type: ErrorTypes.NETWORK };
      expect(getErrorMessage(networkError)).toBe(
        'Network error. Please check your internet connection.'
      );

      const validationError = new AppError('Invalid input', ErrorTypes.VALIDATION);
      expect(getErrorMessage(validationError)).toBe('Invalid input');

      const unknownError = { type: ErrorTypes.UNKNOWN };
      expect(getErrorMessage(unknownError)).toBe('An unexpected error occurred. Please try again.');
    });

    test('handles API errors with status codes', () => {
      const forbiddenError = { status: 403, type: ErrorTypes.API };
      expect(getErrorMessage(forbiddenError)).toBe(
        'You do not have permission to perform this action.'
      );

      const rateLimitError = { status: 429, type: ErrorTypes.API };
      expect(getErrorMessage(rateLimitError)).toBe('Too many requests. Please wait and try again.');

      const serverError = { status: 500, type: ErrorTypes.API };
      expect(getErrorMessage(serverError)).toBe('Server error. Please try again later.');
    });
  });

  describe('handleApiError', () => {
    test('passes through successful responses', async () => {
      const mockResponse = {
        ok: true,
        status: 200,
        json: () => Promise.resolve({ data: 'test' }),
      };

      const result = await handleApiError(mockResponse);
      expect(result).toBe(mockResponse);
    });

    test('throws AppError for failed responses', async () => {
      const mockResponse = {
        ok: false,
        status: 404,
        statusText: 'Not Found',
        json: () =>
          Promise.resolve({
            error: { message: 'Resource not found' },
          }),
      };

      await expect(handleApiError(mockResponse)).rejects.toThrow(AppError);

      try {
        await handleApiError(mockResponse);
      } catch (error) {
        expect(error.message).toBe('Resource not found');
        expect(error.type).toBe(ErrorTypes.API);
        expect(error.details.status).toBe(404);
      }
    });

    test('handles responses without JSON error details', async () => {
      const mockResponse = {
        ok: false,
        status: 500,
        statusText: 'Internal Server Error',
        json: () => Promise.reject(new Error('Invalid JSON')),
      };

      await expect(handleApiError(mockResponse)).rejects.toThrow(AppError);

      try {
        await handleApiError(mockResponse);
      } catch (error) {
        expect(error.message).toBe('Internal Server Error');
        expect(error.type).toBe(ErrorTypes.API);
      }
    });
  });
});
