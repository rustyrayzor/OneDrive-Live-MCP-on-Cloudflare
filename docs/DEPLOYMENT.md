# Deploy a dedicated Worker

1. Check out the **personal** branch. Run `npm ci --ignore-scripts`, `npm run check` and `npm run test:worker`. Sign in to the intended Cloudflare account with Wrangler. Check `npx wrangler whoami`. Choose a new Worker name and verify its workers.dev hostname. Use separate production and test resources.
2. Copy `wrangler.jsonc` to the ignored `wrangler.local.jsonc`. Keep the JSON syntax. Choose a unique name. Create a dedicated namespace with `npx wrangler kv namespace create OAUTH_KV`. Set the returned namespace ID in the local copy. Keep both Durable Object migrations and the AI binding.
3. Set `MCP_REDIRECT_URIS` to an exact comma-separated list of HTTPS client callback URLs with no spaces. For a gateway use the gateway's outgoing OAuth callback. Each direct client needs its own approved callback and support for dynamic registration, S256 PKCE and Streamable HTTP. A gateway can handle those requirements for downstream agents. Never add wildcard domains.
4. Set `ONEDRIVE_ROOT` to an initial folder suggestion such as Documents. This is editable. `ALLOW_WHOLE_DRIVE=false` permits a single user-selected existing folder per grant. `ACCESS_MODE=read` keeps all connections read-only. Only if explicitly required, offer whole-drive access with `ALLOW_WHOLE_DRIVE=true` or offer edits with `ACCESS_MODE=write`. These are independent ceilings. The form always initially selects a folder and read access.
5. In the [Microsoft Entra admin center](https://entra.microsoft.com/), register a web app supporting **personal Microsoft accounts** with the exact Web redirect `https://YOUR-WORKER-HOST/callback`. Set delegated Microsoft Graph permissions `User.Read` and `Files.Read`. Add delegated `Files.ReadWrite` only for opt-in write access. The Worker requests OpenID profile and offline access for sign-in and renewal. Use a short-lived app secret and plan rotation. An end user never needs to supply these app credentials.
6. Run `npm run verify-config`, check the displayed access limits, then `npm run deploy`. The endpoint remains unable to complete Microsoft sign-in until credentials are set. Supply secrets interactively without including values in command lines, logs or tracked files.

```sh
npx wrangler secret put COOKIE_ENCRYPTION_KEY --config wrangler.local.jsonc
npx wrangler secret put MICROSOFT_CLIENT_ID --config wrangler.local.jsonc
npx wrangler secret put MICROSOFT_CLIENT_SECRET --config wrangler.local.jsonc
```

Use at least 32 random bytes encoded as hex for the encryption key. Preserve it across deploys. Changing it makes existing encrypted records unreadable.

7. Verify `/health` reports `signInConfigured: true` and an anonymous MCP POST returns 401. This confirms secret presence and endpoint protection. Complete [live checks](../VALIDATION.md) before publishing any tools to a gateway.

## Disconnect and rollback

Disable publication in the gateway first. Revoke the Microsoft application at [Microsoft account permissions](https://account.live.com/consent/Manage) and disconnect the client. Clear client OAuth state before reconnecting. Changing a default alone does not revoke previous grants. Remove old access at Microsoft if narrowing privileges. Roll back the specific Worker version through Cloudflare deployments after checking its binding and consent compatibility. Keep the KV namespace and Durable Objects isolated across environments.
