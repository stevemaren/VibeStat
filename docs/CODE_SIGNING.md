# macOS code signing & notarization

The release workflow is already wired for Developer ID signing and notarization,
**gated on secrets**. Until the secrets below exist, builds stay ad-hoc/unsigned
(the current behavior). Add all six and the next build is signed, notarized, and
stapled — no code changes needed.

## One-time prerequisites

1. **Enroll in the Apple Developer Program** ($99/yr). Enrollment can take a day
   or two for identity verification.
2. **Create a "Developer ID Application" certificate** (Certificates, Identifiers
   & Profiles → Certificates → +). Install it in your Mac's login keychain.
3. **Create an App Store Connect API key** for notarization: App Store Connect →
   Users and Access → Integrations → Keys → **+**. Give it a limited role (Admin
   is *not* required). Download the `AuthKey_<KEYID>.p8` — **it's downloadable only
   once**. Note the **Key ID** and the **Issuer ID** (top of the Keys page).

## Export the signing certificate for CI

```sh
# Find the identity string (copy the full "Developer ID Application: ... (TEAMID)")
security find-identity -v -p codesigning

# Export the cert + private key from Keychain Access as a .p12 (set a password),
# then base64-encode it for a GitHub secret:
base64 -i DeveloperID.p12 | pbcopy        # -> paste into APPLE_CERTIFICATE

# Base64-encode the notary .p8 key:
base64 -i AuthKey_XXXXXXXX.p8 | pbcopy     # -> paste into APPLE_API_KEY_B64
```

## Add these six repository secrets

Settings → Secrets and variables → Actions → **New repository secret**:

| Secret | Value |
|---|---|
| `APPLE_SIGNING_IDENTITY` | `Developer ID Application: Stephen Maren (TEAMID)` — the exact string from `security find-identity` |
| `APPLE_CERTIFICATE` | base64 of the exported `.p12` |
| `APPLE_CERTIFICATE_PASSWORD` | the password you set when exporting the `.p12` |
| `APPLE_API_ISSUER` | the Issuer ID (UUID) from the Keys page |
| `APPLE_API_KEY` | the **Key ID** (identifier only, not the file) |
| `APPLE_API_KEY_B64` | base64 of the `AuthKey_<KEYID>.p8` file |

How the workflow uses them: `tauri-action` installs the cert from
`APPLE_CERTIFICATE` / `APPLE_CERTIFICATE_PASSWORD` into a temporary keychain and
signs with `APPLE_SIGNING_IDENTITY`. The "Prepare Apple notary API key" step
decodes `APPLE_API_KEY_B64` to a file and sets `APPLE_API_KEY_PATH`; Tauri then
notarizes using `APPLE_API_ISSUER` + `APPLE_API_KEY` + that key file (JWT auth —
no Apple ID password anywhere) and staples the ticket.

## Verify a build

After the run, download the `.dmg`, then on a Mac:

```sh
spctl -a -vvv -t install /Applications/VibeStat.app   # should say: accepted, source=Notarized Developer ID
codesign -dv --verbose=4 /Applications/VibeStat.app   # confirms the Developer ID authority
```

## Notes

- Signing is driven by secrets, not hard-coded in `tauri.conf.json`, so the repo
  carries no team ID and forks/unsigned builds keep working.
- Both macOS architectures (arm64 + x64) are signed by the same identity.
- Notarization adds a few minutes per build (upload + Apple processing).
- Keep the `.p8` somewhere safe (a password manager); if lost or leaked, revoke
  that one key in App Store Connect and reissue — your Apple ID is unaffected.
- **Windows** SmartScreen warnings are a separate problem needing a Windows
  code-signing certificate; this covers macOS only.
