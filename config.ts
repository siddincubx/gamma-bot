const config = {
  MicrosoftAppId: process.env.CLIENT_ID,
  MicrosoftAppType: process.env.BOT_TYPE,
  MicrosoftAppTenantId: process.env.TENANT_ID,
  MicrosoftAppPassword: process.env.CLIENT_PASSWORD,
  AgentApiUrl: process.env.AGENT_API_URL || "http://localhost:8000",
  LocalDev: process.env.LOCAL_DEV === "true",
};

export default config;
