interface ImportMetaEnv {
  readonly VITE_DATAVERSE_ORG_URL?: string;
  readonly VITE_TENANT_ID?: string;
  readonly VITE_REPORT_API_URL?: string;
  readonly VITE_MSAL_CLIENT_ID?: string;
  readonly VITE_FUNCTIONS_KEY?: string;
  readonly VITE_SEND_AUTH_TO_FUNCTION?: string;
  readonly VITE_PROXY_API_TARGET?: string;
}

interface ImportMeta {
  readonly env: ImportMetaEnv;
}