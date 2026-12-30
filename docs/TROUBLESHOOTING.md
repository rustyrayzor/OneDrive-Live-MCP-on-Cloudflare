# Troubleshooting

- **Sign-in awaiting setup** — Check the three Worker secrets and web redirect in [deployment](DEPLOYMENT.md). A healthy HTTP service can still lack Microsoft credentials.
- **Invalid redirect** — Compare the client's exact callback with the Worker allowlist. The Microsoft app returns to the Worker at `/callback`. The client uses a different return URL.
- **Authorization expired** — Start a fresh login in the same browser, keep cookies enabled, and finish the flow promptly. Never reuse a callback URL.
- **Folder unavailable** — Enter a path relative to your own drive. Select an existing folder. A moved or replaced root requires reconnecting.
- **No search results** — Continue across empty filtered pages. Try a folder listing if Microsoft's index is behind.
- **Missing write tools** — Check the deployment limit, the selected grant and gateway policy separately. New permissions require a new consent. Refresh tool discovery afterward.
- **Uncertain upload or copy** — Inspect the destination, versions and eTag before retrying. A copy may complete asynchronously.
