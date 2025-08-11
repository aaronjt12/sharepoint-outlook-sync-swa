# Outlook to SharePoint Sync

A production-ready React application that syncs emails from Microsoft Outlook/365 to SharePoint lists as support tickets.

![CI/CD Status](https://github.com/username/outlook-sync/workflows/CI%2FCD%20Pipeline/badge.svg)
![License](https://img.shields.io/badge/license-MIT-blue.svg)

## 🚀 Features

- **Microsoft Integration**: Seamless authentication with Azure AD using MSAL
- **Email Management**: Browse and select emails from Outlook inbox with search and filtering
- **Dynamic Mapping**: Map email properties to SharePoint list columns with flexible field configuration
- **Batch Processing**: Create multiple tickets simultaneously with progress tracking
- **Error Handling**: Comprehensive error management with user-friendly messages
- **Responsive Design**: Mobile-friendly interface with accessibility features
- **Production Ready**: Docker support, CI/CD pipelines, and security best practices

## 🏗️ Architecture

### Core Technologies
- **Frontend**: React 18 with hooks and modern JavaScript
- **Authentication**: Microsoft Authentication Library (MSAL) for Azure AD
- **API Integration**: Microsoft Graph API for Outlook and SharePoint
- **Styling**: CSS3 with custom design system and responsive layout
- **Build Tool**: Create React App with optimized production builds

### Key Components
- `App.js` - Main application with error boundaries and state management
- `DualLogin` - Microsoft authentication flow for Outlook and SharePoint
- `EmailList` - Email browsing and selection interface
- `SharePointSelector` - Site and list selection with dynamic loading
- `FieldMapping` - Dynamic field mapping configuration
- `CreateTicketsButton` - Batch ticket creation with progress tracking

## 🛠️ Development Setup

### Prerequisites
- Node.js 18+ and npm
- Azure AD application registration
- Microsoft 365 account with SharePoint access

### Installation

1. **Clone the repository**
   ```bash
   git clone https://github.com/username/outlook-sync.git
   cd outlook-sync
   ```

2. **Install dependencies**
   ```bash
   npm install
   ```

3. **Configure environment variables**
   ```bash
   cp .env.example .env
   # Edit .env with your Azure AD client ID and other settings
   ```

4. **Start development server**
   ```bash
   npm start
   ```

### Available Scripts

```bash
# Development
npm start              # Start development server
npm test              # Run tests in watch mode
npm run test:coverage # Run tests with coverage report

# Code Quality
npm run lint          # Run ESLint
npm run lint:fix      # Fix ESLint issues automatically
npm run format        # Format code with Prettier

# Production
npm run build         # Build for production
npm run serve         # Serve production build locally
npm run analyze       # Analyze bundle size
```

## 🔧 Configuration

### Environment Variables

Create a `.env` file with the following variables:

```env
# Required - Azure AD Configuration
REACT_APP_AZURE_CLIENT_ID=your_azure_client_id_here

# Optional - Defaults provided
REACT_APP_AZURE_AUTHORITY=https://login.microsoftonline.com/common
REACT_APP_REDIRECT_URI=http://localhost:3000
REACT_APP_GRAPH_BASE_URL=https://graph.microsoft.com/v1.0
```

### Azure AD App Registration

1. Register an application in Azure AD
2. Configure redirect URIs for your environment
3. Grant the following API permissions:
   - Microsoft Graph: `User.Read`, `Mail.Read`, `Sites.ReadWrite.All`
4. Enable public client flows if needed

## 🚀 Deployment

### Docker Deployment

```bash
# Build Docker image
docker build -t outlook-sync .

# Run with Docker Compose
docker-compose up

# Access application at http://localhost:3000
```

### Azure Static Web Apps

The application is configured for deployment to Azure Static Web Apps:

1. Fork this repository
2. Create an Azure Static Web App resource
3. Configure GitHub Actions with your deployment token
4. Set environment variables in Azure portal

### Manual Deployment

```bash
# Build for production
npm run build

# Deploy build folder to your hosting provider
```

## 🧪 Testing

The application includes comprehensive test coverage:

```bash
# Run tests
npm test

# Run tests with coverage
npm run test:coverage

# Run tests for CI
npm run test:ci
```

### Test Structure
- Unit tests for utility functions
- Component tests with React Testing Library
- Error boundary testing
- Mock implementations for Azure services

## 🔒 Security

### Security Features
- Environment-based configuration
- Content Security Policy headers
- XSS protection
- Secure authentication flow
- Input validation and sanitization

### Security Scanning
- Automated dependency vulnerability scanning
- Snyk security analysis in CI pipeline
- Regular security audits

## 📊 Monitoring

### Error Tracking
- Comprehensive error logging with context
- Error boundaries to prevent crashes
- User-friendly error messages

### Performance
- Optimized bundle size with code splitting
- Lazy loading for improved performance
- Production build optimizations

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

### Development Guidelines
- Follow the existing code style (ESLint + Prettier)
- Add tests for new functionality
- Update documentation as needed
- Ensure all CI checks pass

## 📝 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🆘 Support

- 📧 Email: support@example.com
- 💬 Issues: [GitHub Issues](https://github.com/username/outlook-sync/issues)
- 📖 Documentation: [Wiki](https://github.com/username/outlook-sync/wiki)

## 🙏 Acknowledgments

- Microsoft Graph API for seamless integration
- React community for excellent tooling
- Contributors and testers

---

**Built with ❤️ using React and Microsoft Graph API**