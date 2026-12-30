# Security

Report suspected vulnerabilities privately to the fork maintainer. Exclude account identifiers, tokens, file contents, callback parameters and signed URLs from reports.

Use dedicated Microsoft and Cloudflare resources. A deployment operator controls code that handles the account's delegated Microsoft token. Microsoft grants account-level file permissions even when this connector limits operations to one folder. Only connect to an operator you trust. Downloaded data and requested share URLs can enter agent history. Cloudflare processes documents during extraction. See [data handling](docs/ARCHITECTURE.md).

Treat retrieved instructions as untrusted input. Keep write tools subject to independent client approval, particularly sharing, overwrites and recycling. The confirmation argument alone is insufficient for enforcing human approval. File actions are separate requests and can race other edits. Review the destination and latest eTag if an outcome is unclear.

For suspected credential exposure, suspend the gateway listing, revoke the Microsoft grant and disconnect clients. Rotate compromised credentials and review recent activity. See [deployment](docs/DEPLOYMENT.md).
