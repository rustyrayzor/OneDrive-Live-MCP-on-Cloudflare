# Validation

Run `npm run check` for TypeScript and Node tests. Run `npm run test:worker` for bundled Worker tests with simulated OAuth clients, Microsoft and Graph. Run `python scripts/check-office.py` with python-docx and openpyxl installed for independent document verification. No production account or fixture containing real data is needed.

## Live acceptance

1. Verify the Worker version, discovery issuer, endpoints, PKCE and anonymous rejection. Check the limits presented in the consent page.
2. Authenticate interactively with a test folder containing a known harmless document. Confirm `onedrive_status` and the 10-tool read catalog. Browse, search, read the test document and compare its downloaded bytes. Verify denial outside the selected folder with an approved fixture.
3. Check refresh after expiry, client disconnection and Microsoft revocation.
4. With explicit authorization for edits, reconnect in write mode and expect 23 tools. Verify writes only against disposable targets. Check metadata and content independently. Do not test invitations or public links without specific authorization.
5. Verify each intended gateway client independently. Report any untested clients and features.
