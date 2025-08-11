# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a React-based web application that syncs emails from Outlook/Microsoft 365 to SharePoint lists as tickets. The app uses Microsoft Authentication Library (MSAL) for Azure AD authentication and Microsoft Graph API for accessing Outlook emails and SharePoint data.

## Commands

### Development
- `npm install` - Install dependencies
- `npm start` - Start development server (runs on http://localhost:3000)
- `npm test` - Run tests in watch mode
- `npm run test:coverage` - Run tests with coverage report
- `npm run test:ci` - Run tests for CI/CD (single run with coverage)

### Code Quality
- `npm run lint` - Run ESLint
- `npm run lint:fix` - Fix ESLint issues automatically
- `npm run format` - Format code with Prettier
- `npm run format:check` - Check code formatting

### Production
- `npm run build` - Build for production
- `npm run serve` - Serve production build locally
- `npm run analyze` - Analyze bundle size
- `npm run health-check` - Check if app is running

### Docker
- `docker build -t outlook-sync .` - Build Docker image
- `docker-compose up` - Start with Docker Compose

## Architecture

### Core Components

**App.js** - Main application file containing all components:
- `MainApp` - Root component managing application state
- `DualLogin` - Handles Microsoft authentication for both Outlook and SharePoint
- `EmailList` - Displays and manages email selection from Outlook inbox  
- `SharePointSelector` - Site and list selection interface for SharePoint
- `FieldMapping` - Maps email fields to SharePoint list columns
- `CreateTicketsButton` - Processes selected emails into SharePoint list items

### Authentication Flow
- Uses MSAL browser library with popup authentication
- Supports single account for both services or separate accounts
- Outlook scope: `["openid", "profile", "User.Read", "Mail.Read"]`
- SharePoint scope: `["openid", "profile", "Sites.ReadWrite.All"]`

### Data Flow
1. User authenticates with Microsoft
2. App fetches Outlook inbox emails via Graph API
3. User selects SharePoint site and list
4. App retrieves SharePoint list columns for field mapping
5. User maps email properties to SharePoint fields
6. Selected emails are converted to SharePoint list items

### Key Features
- Automatic ticket number generation (YYYYMMDDHHmm format from email received time)
- Dynamic field mapping between email properties and SharePoint columns
- Batch processing of multiple emails
- Error handling and result reporting

### Microsoft Graph API Endpoints Used
- `/me/mailFolders/inbox/messages` - Fetch emails
- `/sites?search=*` - List SharePoint sites  
- `/sites/{siteId}/lists` - List SharePoint lists
- `/sites/{siteId}/lists/{listId}/columns` - Get list columns
- `/sites/{siteId}/lists/{listId}/items` - Create list items

### Configuration
- Environment-based configuration via `.env` files
- Azure AD client ID now loaded from `REACT_APP_AZURE_CLIENT_ID`
- Configuration validation on app startup
- Uses common authority endpoint for multi-tenant support

### Production Features
- **Error Handling**: Comprehensive error boundaries and user-friendly error messages
- **Loading States**: Spinners and progress indicators throughout the UI
- **Input Validation**: Client-side validation with proper error feedback
- **Responsive Design**: Mobile-friendly interface with accessibility features
- **Security Headers**: CSP and other security headers in nginx config
- **Docker Support**: Multi-stage builds for optimized production images
- **Testing**: Unit tests for components and utilities
- **Code Quality**: ESLint and Prettier configuration

### Environment Variables
Required in `.env` file:
```
REACT_APP_AZURE_CLIENT_ID=your_azure_client_id_here
```

Optional variables:
```
REACT_APP_AZURE_AUTHORITY=https://login.microsoftonline.com/common
REACT_APP_REDIRECT_URI=http://localhost:3000
REACT_APP_GRAPH_BASE_URL=https://graph.microsoft.com/v1.0
```