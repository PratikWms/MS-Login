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
  const isBusy = inProgress !== 'none'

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
      })
    } catch (error) {
      setStatusMessage(error?.message || 'Sign-out failed.')
    }
  }

  return (
    <main className="login-page">
      <div className="login-center">
        {isAuthenticated && activeAccount ? (
          <div className="account-card">
            <p className="account-greeting">Signed in as</p>
            <h1 className="account-name">
              {activeAccount.name || activeAccount.username}
            </h1>
            {activeAccount.name && activeAccount.username && (
              <p className="account-email">{activeAccount.username}</p>
            )}
            <button
              type="button"
              className="ms-button ms-button-secondary"
              onClick={handleLogout}
              disabled={isBusy}
            >
              Sign out
            </button>
          </div>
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
