import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
const path = new URL("../wrangler.local.jsonc", import.meta.url);
const local = await readFile(path, "utf8").catch(() => null);
assert(local, "Copy wrangler.jsonc to wrangler.local.jsonc and configure the Worker first.");
const config = JSON.parse(local);
const { vars, kv_namespaces: kv } = config;
assert.match(config.name, /^[a-z0-9][a-z0-9-]{0,62}$/);
assert.equal(config.main, "src/index.ts");
assert(
  kv?.length === 1 && kv[0].binding === "OAUTH_KV" && /^[a-f0-9]{32}$/.test(kv[0].id),
  "Provide the production KV namespace ID.",
);
assert(
  !/REPLACE_WITH_|example\.org|MICROSOFT_CLIENT_(ID|SECRET)|COOKIE_ENCRYPTION_KEY/i.test(local),
  "Remove examples and secrets from the deployment file.",
);
assert(["read", "write"].includes(vars.ACCESS_MODE));
assert(["true", "false"].includes(vars.ALLOW_WHOLE_DRIVE));
assert(vars.ONEDRIVE_ROOT?.trim() && vars.ONEDRIVE_ROOT !== "/", "Use a folder as the initial suggestion.");
assert(
  Number.isInteger(Number(vars.MAX_FILE_MB)) &&
    Number(vars.MAX_FILE_MB) > 0 &&
    Number(vars.MAX_FILE_MB) <= 20,
);
for (const uri of vars.MCP_REDIRECT_URIS.split(",")) {
  const u = new URL(uri);
  assert(
    u.href === uri &&
      !u.hash &&
      !u.username &&
      !u.password &&
      !uri.includes("*") &&
      (u.protocol === "https:" ||
        (u.protocol === "http:" && ["localhost", "127.0.0.1", "[::1]"].includes(u.hostname))),
    "Use an exact HTTPS callback, or a loopback URL for development.",
  );
}
console.log(
  "Checked deployment",
  config.name,
  "maximum access",
  vars.ACCESS_MODE,
  "whole drive offered",
  vars.ALLOW_WHOLE_DRIVE,
);
