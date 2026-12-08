const clientId = import.meta.env.VITE_AZURE_CLIENT_ID?.trim() || ''
const tenantId = import.meta.env.VITE_AZURE_TENANT_ID?.trim() || 'common'

export const isMsalConfigured =
  Boolean(clientId) && clientId !== 'your-azure-client-id'

export const msalConfig = {
  auth: {
    clientId: isMsalConfigured ? clientId : '00000000-0000-0000-0000-000000000000',
    authority: `https://login.microsoftonline.com/${tenantId}`,
    redirectUri: window.location.origin,
    postLogoutRedirectUri: window.location.origin,
  },
  cache: {
    cacheLocation: 'sessionStorage',
  },
}

export const loginRequest = {
  scopes: ['User.Read'],
  prompt: 'select_account',
  extraQueryParameters: { max_age: '0' },
}
