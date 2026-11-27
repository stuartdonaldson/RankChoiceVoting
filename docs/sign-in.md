# Sign-in (optional Google sign-in via NUUC-Dispatch)

Single reference for how sign-in works, how long it lasts, and where it is stored. Beads:
rcballot-dx3 (sign-in), rcballot-goe (every admin RPC gated server-side).

Code: `static-pages/src/index.html` (section "OPTIONAL GOOGLE SIGN-IN"), `script/Identity.js`
(server verification and admin rules). Issuer: the sibling repo NUUC-Dispatch
(`src/Assertion.js`, `knowledge-base/adr/0002-signed-identity-assertion.md`,
`knowledge-base/adr/0003-45-day-assertion-ttl.md`).

## Per environment

| Env | Sign-in | Audience (`aud`) | Page origin | localStorage key |
|---|---|---|---|---|
| SIT | on | `rcballot-test` | `https://nuuc-it.github.io` (`pub/ballot-sit`) | `rcvAuth.v1:rcballot-test` |
| NUUC | on | `rcballot` | `https://nuuc-it.github.io` (`pub/ballot`) | `rcvAuth.v1:rcballot` |
| PROD | **off** (no `dispatch` config) | none | `https://f3go30.github.io` (`ballot/prod`) | none |

Source of truth: `gas-project.json` (`envs.<env>.dispatch`, `staticHosts`). Where sign-in is off,
every admin RPC and results are refused (fail closed, rcballot-goe).

## Flow

1. The page loads Google Identity Services (`https://accounts.google.com/gsi/client`) and renders the
   "Sign in with Google" button (`renderButton`). One Tap (`prompt()`) is not used.
2. Google returns an ID token (about an hour lifetime). The page sends it once to NUUC-Dispatch
   (`verify_identity`, with this env's `aud`) and does not keep it.
3. Dispatch verifies it and returns an HS256 **signed assertion** bound to that `aud`.
4. The page keeps the assertion and sends it in the envelope of every `?cmd=api` call. The server
   (`script/Identity.js`) verifies the signature and audience; the page never decides who someone is.

## How long it is remembered

- **45 days** (`ASSERTION_TTL_SECONDS = 3888000` in NUUC-Dispatch `src/Assertion.js`; ADR-0003
  supersedes ADR-0002's 60 minutes).
- On page load, an assertion within 5 minutes of expiry (`AUTH_RENEW_SKEW_`) is discarded.
- Sign out removes it at once. If the server rejects it (expired, key revoked), the page shows
  "Your sign-in expired — please sign in again."
- There is no server-side session and no revocation list short of rotating the audience's key.

## Where it is stored

- **Key:** `rcvAuth.v1:<aud>`. A localStorage key name, not a domain.
- **Value:** JSON with the assertion, `exp`, email, name and picture (name and picture are decoded
  from Google's token on the page, display-only and unverified).
- **Location:** the browser's own storage on the user's device, in the browser profile used.
- **Scope:** the page **origin** (scheme + host + port). Not shared across browsers, profiles or
  devices. Not sent automatically with requests (unlike a cookie). No per-path isolation: any script
  on the same origin can read it.
- **Same origin for SIT and NUUC.** The key carries the audience so the two do not collide, but any
  other page on `nuuc-it.github.io` can read both. Do not host untrusted scripts there.

## Cross-app behaviour

- **Another Dispatch app's sign-in is not reused here.** Each app has its own `aud` and signing key;
  a server accepts only its own audience, and the browser key differs per `aud`.
- **Signing in on one env does not sign in the other** (SIT vs NUUC), for the same reason.
- A returning user still clicks the button once per app. Google may skip the account picker when
  already signed in to Google.

## `auto_select`

`auto_select` is an option of `google.accounts.id.initialize({...})` in Google Identity Services (the
Sign in with Google / OpenID Connect ID-token flow, not an OAuth redirect parameter). It controls
whether One Tap signs a returning user in without a click. This page passes `auto_select: false` and
never calls `prompt()`, so there is no silent sign-in. `signOut_` also calls
`google.accounts.id.disableAutoSelect()`, which asks Google not to auto-sign the user back in.

## Operator secret (CLI only)

`tools/smokeTest*.js` cannot sign in with Google. They send the operator secret (`ADMIN_SHARED_SECRET`)
in the `?cmd=api` envelope as `adminSecret`, checked by `rcvNoteOperator_`. The public page never
holds it. Anonymous admin and results calls are refused by design, and the smoke test asserts that;
those refusals appear as "Problems" in `pnpm run usage` (they are expected).
