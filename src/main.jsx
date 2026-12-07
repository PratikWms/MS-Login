import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import { EventType, PublicClientApplication } from '@azure/msal-browser'
import { broadcastResponseToMainFrame } from '@azure/msal-browser/redirect-bridge'
import { MsalProvider } from '@azure/msal-react'
import { msalConfig } from './authConfig.js'
import './index.css'
import App from './App.jsx'

function getUrlAuthParams() {
  const hash = window.location.hash.startsWith('#')
    ? window.location.hash.slice(1)
    : window.location.hash
  const search = window.location.search.startsWith('?')
    ? window.location.search.slice(1)
    : window.location.search

  const hashParams = new URLSearchParams(hash)
  const searchParams = new URLSearchParams(search)

  return {
    hasState: hashParams.has('state') || searchParams.has('state'),
    error:
      hashParams.get('error_description') ||
      hashParams.get('error') ||
      searchParams.get('error_description') ||
      searchParams.get('error') ||
      '',
  }
}

function renderPopupFallback(message) {
  createRoot(document.getElementById('root')).render(
    <main className="login-page">
      <div className="login-center">
        <p className="status-message" role="alert">
          {message}
        </p>
        <button
          type="button"
          className="ms-button ms-button-secondary"
          onClick={() => window.close()}
        >
          Close window
        </button>
      </div>
    </main>,
  )
}

async function bootstrap() {
  const isPopup = Boolean(window.opener && window.opener !== window)
  const isIframe = window !== window.parent
  const { hasState, error } = getUrlAuthParams()

  if ((isPopup || isIframe) && (hasState || error)) {
    if (hasState) {
      try {
        await broadcastResponseToMainFrame()
        return
      } catch (bridgeError) {
        if (isPopup) {
          renderPopupFallback(
            error || bridgeError?.message || 'Authentication failed.',
          )
        }
        return
      }
    }

    if (isPopup) {
      renderPopupFallback(error)
    }
    return
  }

  const msalInstance = new PublicClientApplication(msalConfig)
  await msalInstance.initialize()

  const redirectResult = await msalInstance.handleRedirectPromise()
  if (redirectResult?.account) {
    msalInstance.setActiveAccount(redirectResult.account)
  } else {
    const accounts = msalInstance.getAllAccounts()
    if (!msalInstance.getActiveAccount() && accounts.length > 0) {
      msalInstance.setActiveAccount(accounts[0])
    }
  }

  msalInstance.addEventCallback((event) => {
    if (event.eventType === EventType.LOGIN_SUCCESS && event.payload?.account) {
      msalInstance.setActiveAccount(event.payload.account)
    }
    if (event.eventType === EventType.LOGOUT_SUCCESS) {
      msalInstance.setActiveAccount(null)
    }
  })

  createRoot(document.getElementById('root')).render(
    <StrictMode>
      <MsalProvider instance={msalInstance}>
        <App />
      </MsalProvider>
    </StrictMode>,
  )
}

bootstrap()
