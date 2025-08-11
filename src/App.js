import React, { useState, useEffect } from 'react';
import { PublicClientApplication } from '@azure/msal-browser';
import { MsalProvider, useMsal } from '@azure/msal-react';
import config from './config/config';
import ErrorBoundary from './components/ErrorBoundary';
import {
  AppError,
  ErrorTypes,
  getErrorMessage,
  logError,
  handleApiError,
} from './utils/errorHandler';
import './App.css';

const msalConfig = {
  auth: {
    clientId: config.azure.clientId,
    authority: config.azure.authority,
    redirectUri: config.azure.redirectUri,
  },
  cache: {
    cacheLocation: 'localStorage',
    storeAuthStateInCookie: false,
  },
};

const msalInstance = new PublicClientApplication(msalConfig);

const loginRequestOutlook = {
  scopes: ['openid', 'profile', 'User.Read', 'Mail.Read'],
  prompt: 'select_account',
};

const loginRequestSharePoint = {
  scopes: ['openid', 'profile', 'Sites.ReadWrite.All'],
  prompt: 'select_account',
};

function LoadingSpinner({ size = 'medium' }) {
  const sizeMap = { small: '16px', medium: '24px', large: '32px' };
  return (
    <div
      className={`loading-spinner ${size}`}
      style={{ width: sizeMap[size], height: sizeMap[size] }}
    >
      <div className="spinner"></div>
    </div>
  );
}

function ErrorAlert({ error, onDismiss }) {
  if (!error) return null;

  return (
    <div className="error-alert">
      <div className="error-content">
        <span className="error-icon">⚠️</span>
        <span className="error-message">{getErrorMessage(error)}</span>
        {onDismiss && (
          <button className="error-dismiss" onClick={onDismiss}>
            ×
          </button>
        )}
      </div>
    </div>
  );
}

function DualLogin({
  useSameAccount,
  setUseSameAccount,
  outlookToken,
  setOutlookToken,
  sharepointToken,
  setSharepointToken,
  setOutlookAccount,
  setSharepointAccount,
  error,
  setError,
}) {
  const { instance } = useMsal();
  const [loading, setLoading] = useState({ outlook: false, sharepoint: false });

  const handleLoginOutlook = async () => {
    try {
      setLoading(prev => ({ ...prev, outlook: true }));
      setError(null);
      const res = await instance.loginPopup(loginRequestOutlook);
      setOutlookToken(res.accessToken);
      setOutlookAccount(res.account);

      if (useSameAccount) {
        setSharepointToken(res.accessToken);
        setSharepointAccount(res.account);
      }
    } catch (err) {
      const error = new AppError(
        'Failed to authenticate with Outlook',
        ErrorTypes.AUTHENTICATION,
        err
      );
      logError(error, { action: 'outlookLogin' });
      setError(error);
    } finally {
      setLoading(prev => ({ ...prev, outlook: false }));
    }
  };

  const handleLoginSharePoint = async () => {
    try {
      setLoading(prev => ({ ...prev, sharepoint: true }));
      setError(null);
      const res = await instance.loginPopup(loginRequestSharePoint);
      setSharepointToken(res.accessToken);
      setSharepointAccount(res.account);
    } catch (err) {
      const error = new AppError(
        'Failed to authenticate with SharePoint',
        ErrorTypes.AUTHENTICATION,
        err
      );
      logError(error, { action: 'sharepointLogin' });
      setError(error);
    } finally {
      setLoading(prev => ({ ...prev, sharepoint: false }));
    }
  };

  const handleLogout = async () => {
    try {
      setError(null);
      await instance.logoutPopup();
      setOutlookToken(null);
      setSharepointToken(null);
      setOutlookAccount(null);
      setSharepointAccount(null);
    } catch (err) {
      const error = new AppError('Failed to logout', ErrorTypes.AUTHENTICATION, err);
      logError(error, { action: 'logout' });
      setError(error);
    }
  };

  return (
    <div className="auth-section">
      <div className="account-toggle">
        <label className="checkbox-label">
          <input
            type="checkbox"
            checked={useSameAccount}
            onChange={e => setUseSameAccount(e.target.checked)}
          />
          Use the same account for both Outlook and SharePoint
        </label>
      </div>

      <div className="auth-buttons">
        {useSameAccount ? (
          <button
            className="btn btn-primary"
            onClick={handleLoginOutlook}
            disabled={loading.outlook}
          >
            {loading.outlook ? <LoadingSpinner size="small" /> : null}
            {loading.outlook ? 'Signing in...' : 'Sign in with Microsoft'}
          </button>
        ) : (
          <>
            <button
              className="btn btn-secondary"
              onClick={handleLoginOutlook}
              disabled={loading.outlook}
            >
              {loading.outlook ? <LoadingSpinner size="small" /> : null}
              {loading.outlook ? 'Signing in...' : 'Sign in to Outlook'}
            </button>
            <button
              className="btn btn-secondary"
              onClick={handleLoginSharePoint}
              disabled={loading.sharepoint}
            >
              {loading.sharepoint ? <LoadingSpinner size="small" /> : null}
              {loading.sharepoint ? 'Signing in...' : 'Sign in to SharePoint'}
            </button>
          </>
        )}
        <button className="btn btn-outline" onClick={handleLogout}>
          Sign out
        </button>
      </div>
    </div>
  );
}

function EmailList({ token, selectedEmails, setSelectedEmails, error, setError }) {
  const [emails, setEmails] = useState([]);
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    if (!token) return;

    const fetchEmails = async () => {
      try {
        setLoading(true);
        setError(null);

        const response = await fetch(
          `${config.api.graphBaseUrl}/me/mailFolders/inbox/messages?$top=50&$orderby=receivedDateTime desc`,
          {
            headers: { Authorization: `Bearer ${token}` },
          }
        );

        await handleApiError(response);
        const data = await response.json();
        setEmails(data.value || []);
      } catch (err) {
        const error = new AppError('Failed to load emails', ErrorTypes.API, err);
        logError(error, { action: 'fetchEmails' });
        setError(error);
      } finally {
        setLoading(false);
      }
    };

    fetchEmails();
  }, [token, setError]);

  const toggleEmail = id => {
    if (!id) return;
    setSelectedEmails(prev => (prev.includes(id) ? prev.filter(eid => eid !== id) : [...prev, id]));
  };

  const toggleAll = () => {
    if (selectedEmails.length === emails.length) {
      setSelectedEmails([]);
    } else {
      setSelectedEmails(emails.map(email => email.id));
    }
  };

  return (
    <div className="email-section">
      <div className="section-header">
        <h3>Select Emails ({emails.length})</h3>
        {emails.length > 0 && (
          <button className="btn btn-sm btn-outline" onClick={toggleAll}>
            {selectedEmails.length === emails.length ? 'Deselect All' : 'Select All'}
          </button>
        )}
      </div>

      {loading && (
        <div className="loading-state">
          <LoadingSpinner />
          <span>Loading emails...</span>
        </div>
      )}

      {!loading && emails.length === 0 && (
        <div className="empty-state">
          <p>No emails found in your inbox.</p>
        </div>
      )}

      {emails.length > 0 && (
        <div className="email-list">
          <div className="selected-count">
            {selectedEmails.length} of {emails.length} emails selected
          </div>
          <div className="email-items">
            {emails.map(email => (
              <label key={email.id} className="email-item">
                <input
                  type="checkbox"
                  checked={selectedEmails.includes(email.id)}
                  onChange={() => toggleEmail(email.id)}
                />
                <div className="email-content">
                  <div className="email-subject">{email.subject || '(No Subject)'}</div>
                  <div className="email-meta">
                    <span className="sender">{email.from?.emailAddress?.address}</span>
                    <span className="date">
                      {new Date(email.receivedDateTime).toLocaleDateString()}
                    </span>
                  </div>
                  {email.bodyPreview && (
                    <div className="email-preview">{email.bodyPreview.substring(0, 100)}...</div>
                  )}
                </div>
              </label>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

function FieldMapping({ columns, fieldMapping, setFieldMapping }) {
  const selectableColumns = columns.filter(
    col => !col.hidden && !col.readOnly && col.name !== 'ContentType' && col.name !== 'Attachments'
  );

  const fieldLabels = {
    subject: 'Email Subject',
    description: 'Email Content',
    user: 'Sender Email',
    ticketnumber: 'Ticket Number',
  };

  return (
    <div className="field-mapping">
      <h4>Field Mapping</h4>
      <p className="mapping-description">Map email properties to SharePoint list columns:</p>

      <div className="mapping-fields">
        {['subject', 'description', 'user', 'ticketnumber'].map(appField => (
          <div key={appField} className="mapping-field">
            <label>
              {fieldLabels[appField]}:
              <select
                value={fieldMapping[appField] || ''}
                onChange={e => setFieldMapping(f => ({ ...f, [appField]: e.target.value }))}
              >
                <option value="">(Skip this field)</option>
                {selectableColumns.map(col => (
                  <option key={col.name} value={col.name}>
                    {col.displayName} ({col.name})
                  </option>
                ))}
              </select>
            </label>
          </div>
        ))}
      </div>
    </div>
  );
}

function SharePointSelector({
  token,
  siteId,
  setSiteId,
  listId,
  setListId,
  columns,
  setColumns,
  error,
  setError,
}) {
  const [sites, setSites] = useState([]);
  const [lists, setLists] = useState([]);
  const [loading, setLoading] = useState({ sites: false, lists: false, columns: false });

  useEffect(() => {
    if (!token) return;

    const fetchSites = async () => {
      try {
        setLoading(prev => ({ ...prev, sites: true }));
        setError(null);

        const response = await fetch(`${config.api.graphBaseUrl}/sites?search=*&$top=50`, {
          headers: { Authorization: `Bearer ${token}` },
        });

        await handleApiError(response);
        const data = await response.json();
        setSites(data.value || []);
      } catch (err) {
        const error = new AppError('Failed to load SharePoint sites', ErrorTypes.API, err);
        logError(error, { action: 'fetchSites' });
        setError(error);
      } finally {
        setLoading(prev => ({ ...prev, sites: false }));
      }
    };

    fetchSites();
  }, [token, setError]);

  useEffect(() => {
    if (!token || !siteId) {
      setLists([]);
      return;
    }

    const fetchLists = async () => {
      try {
        setLoading(prev => ({ ...prev, lists: true }));
        setError(null);

        const response = await fetch(
          `${config.api.graphBaseUrl}/sites/${siteId}/lists?$filter=list/template eq 'genericList'`,
          {
            headers: { Authorization: `Bearer ${token}` },
          }
        );

        await handleApiError(response);
        const data = await response.json();
        setLists(data.value || []);
      } catch (err) {
        const error = new AppError('Failed to load SharePoint lists', ErrorTypes.API, err);
        logError(error, { action: 'fetchLists' });
        setError(error);
      } finally {
        setLoading(prev => ({ ...prev, lists: false }));
      }
    };

    fetchLists();
  }, [token, siteId, setError]);

  useEffect(() => {
    if (!token || !siteId || !listId) {
      setColumns([]);
      return;
    }

    const fetchColumns = async () => {
      try {
        setLoading(prev => ({ ...prev, columns: true }));
        setError(null);

        const response = await fetch(
          `${config.api.graphBaseUrl}/sites/${siteId}/lists/${listId}/columns`,
          {
            headers: { Authorization: `Bearer ${token}` },
          }
        );

        await handleApiError(response);
        const data = await response.json();
        setColumns(data.value || []);
      } catch (err) {
        const error = new AppError('Failed to load list columns', ErrorTypes.API, err);
        logError(error, { action: 'fetchColumns' });
        setError(error);
      } finally {
        setLoading(prev => ({ ...prev, columns: false }));
      }
    };

    fetchColumns();
  }, [token, siteId, listId, setColumns, setError]);

  return (
    <div className="sharepoint-selector">
      <h3>SharePoint Configuration</h3>

      <div className="selector-field">
        <label>
          SharePoint Site:
          <select
            value={siteId}
            onChange={e => {
              setSiteId(e.target.value);
              setListId(''); // Reset list when site changes
            }}
            disabled={loading.sites}
          >
            <option value="">{loading.sites ? 'Loading sites...' : 'Select a site'}</option>
            {sites.map(site => (
              <option key={site.id} value={site.id}>
                {site.displayName}
              </option>
            ))}
          </select>
          {loading.sites && <LoadingSpinner size="small" />}
        </label>
      </div>

      <div className="selector-field">
        <label>
          SharePoint List:
          <select
            value={listId}
            onChange={e => setListId(e.target.value)}
            disabled={!siteId || loading.lists}
          >
            <option value="">{loading.lists ? 'Loading lists...' : 'Select a list'}</option>
            {lists.map(list => (
              <option key={list.id} value={list.id}>
                {list.displayName}
              </option>
            ))}
          </select>
          {loading.lists && <LoadingSpinner size="small" />}
        </label>
      </div>

      {loading.columns && (
        <div className="loading-state">
          <LoadingSpinner size="small" />
          <span>Loading columns...</span>
        </div>
      )}
    </div>
  );
}

function CreateTicketsButton({
  token,
  selectedEmails,
  emails,
  siteId,
  listId,
  onResult,
  fieldMapping,
  error,
  setError,
}) {
  const [loading, setLoading] = useState(false);
  const [progress, setProgress] = useState({ current: 0, total: 0 });

  const validateInputs = () => {
    if (!siteId || !listId) {
      throw new AppError('Please select a SharePoint site and list', ErrorTypes.VALIDATION);
    }
    if (selectedEmails.length === 0) {
      throw new AppError('Please select at least one email', ErrorTypes.VALIDATION);
    }
    if (!token) {
      throw new AppError('Authentication required', ErrorTypes.AUTHENTICATION);
    }
  };

  const handleCreateTickets = async () => {
    try {
      validateInputs();
      setLoading(true);
      setError(null);
      setProgress({ current: 0, total: selectedEmails.length });

      const results = [];

      for (let i = 0; i < selectedEmails.length; i++) {
        const emailId = selectedEmails[i];
        const email = emails.find(e => e.id === emailId);

        if (!email) {
          results.push({ emailId, status: 'error', error: 'Email not found' });
          continue;
        }

        // Generate ticket number
        let ticketNumber = '';
        if (email.receivedDateTime) {
          const dt = new Date(email.receivedDateTime);
          const pad = n => n.toString().padStart(2, '0');
          ticketNumber = `${dt.getFullYear()}${pad(dt.getMonth() + 1)}${pad(dt.getDate())}${pad(dt.getHours())}${pad(dt.getMinutes())}`;
        }

        const payload = {
          fields: {
            ...(fieldMapping.subject ? { [fieldMapping.subject]: email.subject || '' } : {}),
            ...(fieldMapping.description
              ? { [fieldMapping.description]: email.bodyPreview || '' }
              : {}),
            ...(fieldMapping.user
              ? { [fieldMapping.user]: email.from?.emailAddress?.address || '' }
              : {}),
            ...(fieldMapping.ticketnumber ? { [fieldMapping.ticketnumber]: ticketNumber } : {}),
          },
        };

        try {
          const response = await fetch(
            `${config.api.graphBaseUrl}/sites/${siteId}/lists/${listId}/items`,
            {
              method: 'POST',
              headers: {
                Authorization: `Bearer ${token}`,
                'Content-Type': 'application/json',
              },
              body: JSON.stringify(payload),
            }
          );

          await handleApiError(response);
          results.push({ emailId, status: 'success', ticketNumber });
        } catch (err) {
          results.push({
            emailId,
            status: 'error',
            error: getErrorMessage(err),
          });
          logError(err, { action: 'createTicket', emailId });
        }

        setProgress({ current: i + 1, total: selectedEmails.length });
      }

      onResult(results);
    } catch (err) {
      const error = new AppError(
        err.message || 'Failed to create tickets',
        err.type || ErrorTypes.UNKNOWN,
        err
      );
      logError(error, { action: 'createTickets' });
      setError(error);
    } finally {
      setLoading(false);
      setProgress({ current: 0, total: 0 });
    }
  };

  return (
    <div className="create-tickets">
      <button
        className="btn btn-primary btn-large"
        onClick={handleCreateTickets}
        disabled={loading || selectedEmails.length === 0}
      >
        {loading ? <LoadingSpinner size="small" /> : null}
        {loading
          ? `Creating tickets... (${progress.current}/${progress.total})`
          : `Create ${selectedEmails.length} Ticket${selectedEmails.length !== 1 ? 's' : ''}`}
      </button>

      {loading && (
        <div className="progress-bar">
          <div
            className="progress-fill"
            style={{ width: `${(progress.current / progress.total) * 100}%` }}
          ></div>
        </div>
      )}
    </div>
  );
}

function ResultsDisplay({ results, onClear }) {
  if (!results || results.length === 0) return null;

  const successCount = results.filter(r => r.status === 'success').length;
  const errorCount = results.length - successCount;

  return (
    <div className="results-section">
      <div className="results-header">
        <h4>Results</h4>
        <button className="btn btn-sm btn-outline" onClick={onClear}>
          Clear
        </button>
      </div>

      <div className="results-summary">
        <span className="success-count">✓ {successCount} successful</span>
        {errorCount > 0 && <span className="error-count">✗ {errorCount} failed</span>}
      </div>

      <div className="results-list">
        {results.map((result, i) => (
          <div key={i} className={`result-item ${result.status}`}>
            <div className="result-status">{result.status === 'success' ? '✓' : '✗'}</div>
            <div className="result-details">
              <div className="result-main">
                {result.status === 'success'
                  ? `Ticket created ${result.ticketNumber ? `(#${result.ticketNumber})` : ''}`
                  : 'Failed to create ticket'}
              </div>
              {result.error && <div className="result-error">{result.error}</div>}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

function MainApp() {
  const [useSameAccount, setUseSameAccount] = useState(true);
  const [outlookToken, setOutlookToken] = useState(null);
  const [sharepointToken, setSharepointToken] = useState(null);
  const [outlookAccount, setOutlookAccount] = useState(null);
  const [sharepointAccount, setSharepointAccount] = useState(null);
  const [selectedEmails, setSelectedEmails] = useState([]);
  const [siteId, setSiteId] = useState('');
  const [listId, setListId] = useState('');
  const [emails, setEmails] = useState([]);
  const [results, setResults] = useState([]);
  const [columns, setColumns] = useState([]);
  const [fieldMapping, setFieldMapping] = useState({});
  const [error, setError] = useState(null);

  const spToken = useSameAccount ? outlookToken : sharepointToken;
  const isAuthenticated = useSameAccount ? !!outlookToken : !!(outlookToken && sharepointToken);

  return (
    <div className="app">
      <header className="app-header">
        <h1>Outlook to SharePoint Sync</h1>
        <div className="app-version">v{config.app.version}</div>
      </header>

      <main className="app-main">
        <ErrorAlert error={error} onDismiss={() => setError(null)} />

        <DualLogin
          useSameAccount={useSameAccount}
          setUseSameAccount={setUseSameAccount}
          outlookToken={outlookToken}
          setOutlookToken={setOutlookToken}
          sharepointToken={sharepointToken}
          setSharepointToken={setSharepointToken}
          setOutlookAccount={setOutlookAccount}
          setSharepointAccount={setSharepointAccount}
          error={error}
          setError={setError}
        />

        {isAuthenticated && (
          <div className="main-content">
            <SharePointSelector
              token={spToken}
              siteId={siteId}
              setSiteId={setSiteId}
              listId={listId}
              setListId={setListId}
              columns={columns}
              setColumns={setColumns}
              error={error}
              setError={setError}
            />

            {columns.length > 0 && (
              <FieldMapping
                columns={columns}
                fieldMapping={fieldMapping}
                setFieldMapping={setFieldMapping}
              />
            )}

            <EmailList
              token={outlookToken}
              selectedEmails={selectedEmails}
              setSelectedEmails={setSelectedEmails}
              error={error}
              setError={setError}
            />

            {selectedEmails.length > 0 && siteId && listId && (
              <CreateTicketsButton
                token={spToken}
                selectedEmails={selectedEmails}
                emails={emails}
                siteId={siteId}
                listId={listId}
                onResult={setResults}
                fieldMapping={fieldMapping}
                error={error}
                setError={setError}
              />
            )}

            <ResultsDisplay results={results} onClear={() => setResults([])} />
          </div>
        )}
      </main>
    </div>
  );
}

export default function App() {
  return (
    <ErrorBoundary name="App">
      <MsalProvider instance={msalInstance}>
        <MainApp />
      </MsalProvider>
    </ErrorBoundary>
  );
}
