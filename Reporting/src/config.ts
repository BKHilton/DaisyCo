export const appConfig = {
  dataverseOrgUrl:
    import.meta.env.VITE_DATAVERSE_ORG_URL || "https://daisyco.crm.dynamics.com",
  tenantId:
    import.meta.env.VITE_TENANT_ID || "1111fc9e-5814-4352-a78a-6dc86e6440a7",
  msalClientId:
    import.meta.env.VITE_MSAL_CLIENT_ID || "9a7bc8ea-9947-4459-8e17-252c93b4b9bd",
  functionsKey: import.meta.env.VITE_FUNCTIONS_KEY || "",
  sendAuthToFunction: import.meta.env.VITE_SEND_AUTH_TO_FUNCTION === "true",
  proxyApiTarget: import.meta.env.VITE_PROXY_API_TARGET || "",
};