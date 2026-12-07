import { useState } from 'react'
import { useIsAuthenticated, useMsal } from '@azure/msal-react'
import { isMsalConfigured, loginRequest } from './authConfig.js'
import './App.css'

function MicrosoftLogo() {
  return (
    <svg
      className="ms-logo"
      width="20"
      height="20"
      viewBox="0 0 21 21"
      aria-hidden="true"
    >
      <rect x="1" y="1" width="9" height="9" fill="#f25022" />
      <rect x="11" y="1" width="9" height="9" fill="#7fba00" />
      <rect x="1" y="11" width="9" height="9" fill="#00a4ef" />
      <rect x="11" y="11" width="9" height="9" fill="#ffb900" />
    </svg>
  )
}

function App() {
  const { instance, accounts, inProgress } = useMsal()
  const isAuthenticated = useIsAuthenticated()
  const [statusMessage, setStatusMessage] = useState('')

  const activeAccount = instance.getActiveAccount() || accounts[0]
  const isSignedIn = Boolean(isAuthenticated && activeAccount)
  const isBusy = inProgress !== 'none'
  const userName = activeAccount?.name || activeAccount?.username || ''

  async function handleMicrosoftLogin() {
    setStatusMessage('')

    if (!isMsalConfigured) {
      setStatusMessage(
        'Set VITE_AZURE_CLIENT_ID in a .env file (see .env.example) to enable Microsoft sign-in.',
      )
      return
    }

    try {
      const response = await instance.loginPopup(loginRequest)
      if (response?.account) {
        instance.setActiveAccount(response.account)
      }
    } catch (error) {
      setStatusMessage(error?.message || 'Microsoft sign-in failed.')
    }
  }

  async function handleLogout() {
    setStatusMessage('')
    try {
      await instance.logoutPopup({
        account: activeAccount,
        postLogoutRedirectUri: window.location.origin,
      })
      instance.setActiveAccount(null)
    } catch (error) {
      setStatusMessage(error?.message || 'Sign-out failed.')
    }
  }

  return (
    <main className="login-page">
      {isSignedIn && (
        <header className="top-bar">
          <button
            type="button"
            className="ms-button ms-button-secondary"
            onClick={handleLogout}
            disabled={isBusy}
          >
            {isBusy ? 'Logging out...' : 'Logout'}
          </button>
        </header>
      )}

      <div className="login-center">
        {isSignedIn ? (
          <h1 className="greeting-title">Hello {userName}</h1>
        ) : (
          <button
            type="button"
            className="ms-button"
            onClick={handleMicrosoftLogin}
            disabled={isBusy}
          >
            <MicrosoftLogo />
            <span>{isBusy ? 'Signing in...' : 'Sign in with Microsoft'}</span>
          </button>
        )}

        {statusMessage && (
          <p className="status-message" role="status">
            {statusMessage}
          </p>
        )}
      </div>
    </main>
  )
}

export default App
