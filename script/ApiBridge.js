/**
 * ApiBridge.js
 *
 * Generic JSON-RPC bridge for the static front end (static-pages/src/index.html), reached via
 * doPost ?cmd=api (WebApp.js). Mirrors google.script.run's call shape ({name, args}) so porting
 * the old HtmlService pages (webAdminEditPage.html, webBallotPage.html) to fetch() was a
 * mechanical swap of
 *   google.script.run.withSuccessHandler(f).withFailureHandler(g)[name](...args)
 * for
 *   callApi_(name, ...args).then(f, g)
 * — see static-pages/src/index.html's callApi_ — without rewriting any of the underlying
 * admin/ballot RPC functions below (webAdmin.js, webBallot.js).
 *
 * This deployment is ANYONE_ANONYMOUS and its URL is public (BUILD_INFO), so the whitelist is not
 * an access control: every admin RPC gates itself server-side (rcvRequireBallotAdmin_,
 * Identity.js — rcballot-goe).
 *
 * Add to this whitelist only when the static client needs a new RPC — do not widen it to "any
 * global function", which would turn every helper in the project into an accidental public API.
 */
var _API_WHITELIST_ = {
  // Ballot voting page (webBallot.js)
  getBallotConfig: getBallotConfig,
  getBallotForName: getBallotForName,
  addBallotTopic: addBallotTopic,
  submitBallotRanking: submitBallotRanking,
  recordSignin: recordSignin,
  // Admin list/create (webAdmin.js)
  getAdminListData_: getAdminListData_,
  createBallotForAdmin_: createBallotForAdmin_,
  // Admin edit page (webAdmin.js)
  getAdminEditData: getAdminEditData,
  adminSaveTitle: adminSaveTitle,
  adminSaveDescription: adminSaveDescription,
  adminSaveInstructions: adminSaveInstructions,
  adminSaveFooter: adminSaveFooter,
  adminSaveContact: adminSaveContact,
  adminSaveAdminOnlyNotes: adminSaveAdminOnlyNotes,
  adminSaveDescriptionLink: adminSaveDescriptionLink,
  adminSaveFeedbackPrompt: adminSaveFeedbackPrompt,
  adminSaveThankYouMessage: adminSaveThankYouMessage,
  adminSaveShowDetailsPreview: adminSaveShowDetailsPreview,
  adminSaveAddSettings: adminSaveAddSettings,
  adminSaveCandidate: adminSaveCandidate,
  adminAddCandidate: adminAddCandidate,
  adminDeleteCandidate: adminDeleteCandidate,
  adminReorderCandidates: adminReorderCandidates,
  adminLinkOrphanColumn: adminLinkOrphanColumn,
  adminDiscardOrphanColumn: adminDiscardOrphanColumn,
  adminClearResponses: adminClearResponses,
  // Ballot admins (rcballot-dx3.3, webAdmin.js)
  adminSaveAdmins: adminSaveAdmins,
  adminClaimBallot: adminClaimBallot,
  // Admin analysis (webAdmin.js)
  getAdminAnalysisData_: getAdminAnalysisData_
};

/**
 * doPost ?cmd=api handler. Body: {"name": "<whitelisted fn>", "args": [...]}, sent with
 * Content-Type: text/plain (not application/json) so the browser treats it as a CORS "simple
 * request" and skips a preflight OPTIONS — Apps Script web apps don't implement OPTIONS, so a
 * real application/json POST from a cross-origin static page would otherwise fail outright
 * (the same workaround F3Go30's static front end uses). GAS still reads e.postData.contents as
 * the raw JSON string regardless of the declared Content-Type. Response shape mirrors
 * google.script.run: {result: ...} on success, {error: "message"} on failure — see
 * static-pages/src/index.html's callApi_.
 *
 * AUTH ENVELOPE (rcballot-dx3.2/.3): the body may also carry `assertion` (the NUUC-Dispatch
 * signed assertion) and `profile` ({name, picture} from the GIS credential — display-only,
 * UNVERIFIED). They ride beside name/args, never as RPC arguments, so no RPC signature changes.
 * rcvBeginRequest_ (Identity.js) verifies the assertion ONCE per request; RPCs read the result
 * via rcvRequestIdentity_(). A rejected assertion makes the caller anonymous and the response
 * carries `auth: {status:'rejected', reason}` so the page can sign out; an accepted one carries
 * `auth: {status:'ok', email}`. On a deployment without sign-in both fields are ignored and no
 * `auth` is returned. Admin authorization itself is enforced inside each admin RPC
 * (rcvRequireBallotAdmin_), not here, so every route to those functions is covered. The envelope
 * may also carry `adminSecret` (CLI / live smoke tests only), checked by rcvNoteOperator_.
 *
 * @param {Object} e doPost event.
 * @return {TextOutput}
 */
function handleApiPost_(e) {
  var payload;
  try {
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOutput_({ error: 'invalid_json' });
  }

  var fn = _API_WHITELIST_[payload.name];
  if (typeof fn !== 'function') {
    return jsonOutput_({ error: 'unknown_rpc: ' + payload.name });
  }

  var auth = null;
  try {
    auth = rcvBeginRequest_(payload);
    rcvNoteOperator_(payload.adminSecret); // rcballot-goe: CLI operator override (Identity.js)
    var result = fn.apply(null, payload.args || []);
    var out = { result: result };
    if (auth) out.auth = auth;
    return jsonOutput_(out);
  } catch (err) {
    var firstArg = (payload.args || [])[0];
    GasLogger.logError('handleApiPost_.error', err, { name: payload.name, id: typeof firstArg === 'string' ? firstArg : undefined });
    var failed = { error: String(err && err.message ? err.message : err) };
    if (auth) failed.auth = auth;
    return jsonOutput_(failed);
  } finally {
    rcvEndRequest_();
  }
}

/**
 * Where the static front end (this deployment's UI, formerly rendered server-side via
 * HtmlService — see WebApp.js doGet) is published for the currently deployed target. Each
 * target's static content is hosted on a *sibling* GitHub Pages repo, not this one, published by
 * gas-static as a required post-deploy step of every tools/manage-deployments.js deploy —
 * f3go30/static-pages at ballot/prod/ for F3, nuuc-it/Static at pub/ballot-sit/ for SIT and pub/ballot/ for NUUC
 * (the F3 folder keeps its historical name "prod").
 *
 * This used to hardcode those three URLs, and was the THIRD copy of them: the other two were
 * tools/manage-deployments.js's STATIC_ENTRY_BASE_URL and tools/publish-static-pages.js's
 * DEST_MAP, and nothing kept them in step. They are now declared once, as identifiers, in the
 * committed gas-project.json (GAS-Core adr/0004) — the host's GitHub Pages URL plus this env's
 * registered folder — and composed into BUILD_INFO.staticUrl by the deploy's stamper. A GAS
 * script file cannot require() gas-project.json, so the composed value is stamped in rather than
 * read: see tools/manage-deployments.js's stampAll_.
 *
 * Falls back to '' when BUILD_INFO carries no staticUrl (an old stamp, or a checkout that has
 * never been deployed) so callers render an explicit "not configured" message, not a broken link.
 *
 * @return {string}
 */
function _staticPagesBaseUrl_() {
  if (typeof BUILD_INFO === 'undefined' || !BUILD_INFO) return '';
  return BUILD_INFO.staticUrl || '';
}

/**
 * The one-tap "taking you to..." page GAS now serves for every ?cmd=admin / ?cmd=ballot
 * arrival — the actual UI has moved to the static front end (_staticPagesBaseUrl_), which calls
 * this deployment's ?cmd=api JSON endpoint as its backend. doGet's own query string is
 * forwarded as-is, so a legacy bookmarked/shared link (e.g. ?cmd=ballot&id=X) still lands on
 * the right view once tapped through.
 *
 * NOT an auto-redirect: GAS wraps doGet HTML in a sandboxed iframe
 * (allow-top-navigation-by-user-activation), so a scripted top-level navigation on load has no
 * user activation and Chrome silently refuses it — this has to be a genuine, explicit tap
 * (target="_top", absolute href), the same pattern already used for cross-frame form actions
 * elsewhere in this app (see webAdmin.js's _renderCreateForm_ comment).
 *
 * @param {string} queryString e.queryString, forwarded verbatim.
 * @param {string} label shown above the tap-through link.
 * @return {HtmlOutput}
 */
function _renderStaticRedirect_(queryString, label) {
  var base = _staticPagesBaseUrl_();
  if (!base) {
    return HtmlService.createHtmlOutput(
      '<p>Static hosting is not configured for this deployment (APP_DEPLOY_TARGET="' +
      _escapeHtml_((typeof APP_DEPLOY_TARGET !== 'undefined' && APP_DEPLOY_TARGET) || '') + '").</p>'
    ).setTitle('RankChoiceVoting');
  }
  var staticUrl = base + (queryString ? '?' + queryString : '');
  return HtmlService.createHtmlOutput(
    '<body style="font-family:Arial,sans-serif;max-width:480px;margin:60px auto;padding:0 16px;text-align:center;">' +
    '<p>' + _escapeHtml_(label) + '</p>' +
    '<p><a target="_top" href="' + _escapeHtml_(staticUrl) + '" ' +
    'style="display:inline-block;padding:12px 20px;background:#1a73e8;color:#fff;' +
    'border-radius:6px;text-decoration:none;font-family:Arial,sans-serif;">Tap here to continue &rarr;</a></p>' +
    '</body>'
  ).setTitle('RankChoiceVoting')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    _staticPagesBaseUrl_: _staticPagesBaseUrl_
  };
}
