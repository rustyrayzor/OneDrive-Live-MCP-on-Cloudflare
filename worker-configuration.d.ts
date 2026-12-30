interface Env {
  OAUTH_KV: KVNamespace;
  MCP_OBJECT: DurableObjectNamespace;
  AUTH_STATE: DurableObjectNamespace;
  AI: Ai;
  MICROSOFT_CLIENT_ID: string;
  MICROSOFT_CLIENT_SECRET: string;
  COOKIE_ENCRYPTION_KEY: string;
  CONNECTOR_NAME: string;
  ONEDRIVE_ROOT: string;
  ROOT_ID?: string;
  ALLOW_WHOLE_DRIVE?: string;
  ACCESS_MODE: "read" | "write";
  MCP_REDIRECT_URIS: string;
  MAX_FILE_MB: string;
}
