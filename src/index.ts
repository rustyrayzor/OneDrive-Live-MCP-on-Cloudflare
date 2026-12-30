import OAuthProvider from "@cloudflare/workers-oauth-provider";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { McpAgent } from "agents/mcp";
import { MicrosoftAuthHandler } from "./microsoft-auth";
import type { Props } from "./types";
import { registerTools } from "./tools";
export { AuthState } from "./auth-state";

export class OneDriveMCP extends McpAgent<Env, unknown, Props> {
  server = new McpServer({ name: "OneDrive Personal", version: "1.0.0" });
  async init() {
    if (
      !this.props?.userId ||
      !this.props.rootId ||
      (this.props.root === "/" && this.env.ALLOW_WHOLE_DRIVE !== "true") ||
      !this.props.root ||
      !["read", "write"].includes(this.props.mode)
    )
      throw new Error("A signed-in OneDrive connection is required.");
    const mode = this.props.mode === "write" && this.env.ACCESS_MODE === "write" ? "write" : "read";
    const userId = this.props.userId;
    const env = { ...this.env };
    env.ONEDRIVE_ROOT = this.props.root;
    env.ROOT_ID = this.props.rootId;
    env.ACCESS_MODE = mode;
    registerTools(this.server, () => ({ env, userId }), mode === "write");
  }
}

const provider = new OAuthProvider({
  apiHandler: OneDriveMCP.serve("/mcp"),
  apiRoute: "/mcp",
  authorizeEndpoint: "/authorize",
  clientRegistrationEndpoint: "/register",
  tokenEndpoint: "/token",
  clientIdMetadataDocumentEnabled: false,
  allowImplicitFlow: false,
  allowPlainPKCE: false,
  accessTokenTTL: 3600,
  refreshTokenTTL: 2592000,
  defaultHandler: MicrosoftAuthHandler as any,
});
export default {
  async fetch(request: Request, env: Env, ctx: ExecutionContext) {
    if (request.method === "POST" && new URL(request.url).pathname === "/register") {
      const payload = await request
        .clone()
        .json<{ redirect_uris?: unknown }>()
        .catch(() => null);
      const uris = payload?.redirect_uris;
      if (
        !Array.isArray(uris) ||
        !uris.length ||
        uris.some((u) => typeof u !== "string" || !env.MCP_REDIRECT_URIS?.split(",").includes(u))
      )
        return Response.json({ error: "invalid_redirect_uri" }, { status: 400 });
    }
    return provider.fetch(request, env as any, ctx);
  },
};
