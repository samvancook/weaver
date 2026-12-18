// Production inventory is read-only. Receipt pointers and the test-workspace ID
// are stored in Script Properties; CurationRegistration writes only to that workspace.
// Configure WEAVER_BRIDGE_URL to the reviewed Weaver HTTPS origin, and
// WEAVER_BRIDGE_ENABLED=true after the receiver and OAuth trust are configured.
function weaverManifest_(eventName) {
  const report = getIntakeReport(eventName);
  if (!report.event) throw new Error('No Add Event record was found.');
  const folder = String(report.event.omFolderLink || '').match(/folders\/([-\w]+)/);
  if (!folder) throw new Error('The event needs an OM folder link.');
  return {
    sourceSpreadsheetId: RETITLE_CONFIG.spreadsheetId,
    eventName: String(report.eventName).replace(/\s+/g, ' ').trim(),
    omFolderId: folder[1], closed: !!report.closed,
    titles: report.titles.map(function(t) {
      return {sourceRow:t.rowNumber, performer:t.performer, title:t.title,
        rights:t.rights, contentLink:t.contentLink};
    })
  };
}
function weaverRequest_(path, method, payload) {
  const props = PropertiesService.getScriptProperties();
  const previewOnly = path === '/api/footage/events/preview';
  if (!previewOnly && props.getProperty('WEAVER_BRIDGE_ENABLED') !== 'true') throw new Error('Weaver bridge is not enabled yet.');
  const origin = String(props.getProperty('WEAVER_BRIDGE_URL') || (previewOnly ? WEAVER_REVIEWED_TEST_URL : '')).replace(/\/$/, '');
  if (!/^https:\/\/[a-zA-Z0-9.-]+$/.test(origin)) throw new Error('Configure the reviewed Weaver HTTPS origin.');
  const token = ScriptApp.getIdentityToken();
  if (!token) throw new Error('Owner authorization is required for the Weaver connection.');
  const options = {method:method, muteHttpExceptions:true,
    headers:{Authorization:'Bearer ' + token}};
  if (payload) { options.contentType='application/json'; options.payload=JSON.stringify(payload); }
  const response = UrlFetchApp.fetch(origin + path, options);
  let result;
  try { result = JSON.parse(response.getContentText()); }
  catch (e) { throw new Error('Weaver did not return a readable receipt.'); }
  if (response.getResponseCode() !== 200 || !result.ok || !result.receipt) {
    throw new Error(result.error || 'Weaver did not confirm this handoff.');
  }
  return result.receipt;
}
function weaverPointerKey_(manifest) {
  return 'WEAVER_EVENT_' + Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    JSON.stringify([manifest.omFolderId, intakeKey_(manifest.eventName)]))
    .map(function(b) {return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');
}
function previewEventToWeaver(eventName) {
  const receipt = weaverRequest_('/api/footage/events/preview', 'post', weaverManifest_(eventName));
  return weaverReceiptForUi_(receipt);
}
function sendEventToWeaver(eventName) {
  // Always reconstruct from current source rows; never trust browser title data.
  const manifest = weaverManifest_(eventName);
  const receipt = weaverRequest_('/api/footage/events', 'post', manifest);
  PropertiesService.getScriptProperties().setProperty(weaverPointerKey_(manifest), receipt.eventId);
  return weaverReceiptForUi_(receipt);
}
function checkWeaverEvent(eventName) {
  const manifest = weaverManifest_(eventName);
  const eventId = PropertiesService.getScriptProperties().getProperty(weaverPointerKey_(manifest));
  if (!eventId) throw new Error('No Weaver receipt is recorded for this event. Send it first.');
  const receipt = weaverRequest_('/api/footage/events/' + encodeURIComponent(eventId), 'get');
  // A prior successful receipt does not confirm newer edits to the inventory.
  const clean = function(x) {return String(x || '').trim();};
  const current = manifest.titles.map(function(t) {
    return {sourceRow:t.sourceRow, performer:clean(t.performer), title:clean(t.title), rights:clean(t.rights), contentLink:clean(t.contentLink)};
  }).sort(function(a,b){return a.sourceRow-b.sourceRow;});
  if (manifest.closed !== receipt.manifest.closed || JSON.stringify(current) !== JSON.stringify(receipt.manifest.titles)) {
    receipt.transferComplete=false; receipt.readyForClosureReview=false; receipt.status='inventory_changed';
  }
  return weaverReceiptForUi_(receipt);
}
function weaverReceiptForUi_(r) {
  const ready = !r.preview && r.transferComplete && r.prioritySetId && r.status !== 'inventory_changed';
  // curationTaskUrl is the link Helper registers and shares with volunteer curators.
  // staffReviewUrl keeps the existing staff review screen for the same event.
  const taskUrl = ready ? WEAVER_CURATE_ORIGIN + '/curate?event=' + encodeURIComponent(r.prioritySetId) : '';
  const staffUrl = ready ? WEAVER_REVIEWED_TEST_URL + '/?videoSet=' + encodeURIComponent(r.prioritySetId) : '';
  return {eventId:r.eventId, prioritySetId:r.prioritySetId, curationTaskUrl:taskUrl, staffReviewUrl:staffUrl, mode:r.mode, preview:!!r.preview, inventoryClosed:!!r.manifest.closed,
    targetEventName:r.targetEventName, transferComplete:!!r.transferComplete,progressCheck:r.progressCheck || {status:'not_checked'},
    eventCompleteness:'not_assessed', canonicalTextLinkStatus:r.canonicalTextLinkStatus || 'not_linked',
    families:(r.accepted || []).map(function(t) {return {sourceRow:t.sourceRow,performer:t.performer,title:t.title,
      familyId:t.familyId,sourceFileId:t.sourceFileId,assets:t.assets || [],workflow:t.workflow || {},progress:t.progress || null};}),
    status:r.status, submittedCount:r.submittedCount,
    acceptedCount:r.acceptedCount, blockedCount:r.blockedCount,
    readyForClosureReview:r.readyForClosureReview, checkedAt:r.checkedAt,
    currentUnavailableFileIds:r.currentUnavailableFileIds || [],targetQueueAvailable:r.targetQueueAvailable,
    blocked:(r.blocked || []).map(function(t){return {sourceRow:t.sourceRow, performer:t.performer, title:t.title, reason:t.reason};})};
}

// Owner-authenticated POST entry point for a controlled connection. The server
// rebuilds the manifest from current inventory; the caller supplies only a name.
function doPost(e) {
  weaverRequireOwner_();
  const input = JSON.parse(e && e.postData && e.postData.contents || '{}');
  if (!String(input.eventName || '').trim()) throw new Error('Event name is required.');
  let result;
  switch(input.action) {
    case 'testEricSourceRepairUndo': result=testEricSourceRepairUndo();break;
    case 'previewEricReportedRepairs': result=previewEricReportedRepairs();break;
    case 'applyEricReportedRepairs': result=applyEricReportedRepairs(input.previewKey);break;
    case 'recheckEricReportedRepairs': result=recheckEricReportedRepairs();break;
    case 'undoEricReportedRepairs': result=undoEricReportedRepairs(input.operationId);break;
    case 'getEricReportedRepairReport': result=getEricReportedRepairReport();break;
    case 'linkWeaverEvent': result=sendEventToWeaver(input.eventName);break;
    case 'setupCurationRegistrationSandbox': result=setupCurationRegistrationSandbox(input.eventName);break;
    case 'previewCurationRegistration': result=previewCurationRegistration(input.eventName);break;
    case 'registerCurationLinkSandbox': result=registerCurationLinkSandbox(input.eventName,input.previewKey);break;
    case 'withdrawCurationLinkSandbox': result=withdrawCurationLinkSandbox(input.eventName,input.operationId);break;
    case 'reconcileCurationRegistration': result=reconcileCurationRegistration(input.eventName,input.operationId);break;
    case 'prepareInventoryCurationRegistration': result=prepareInventoryCurationRegistration(input.eventName);break;
    case 'authorizeInventoryCurationPilot': result=authorizeInventoryCurationPilot(input.eventName,input.previewKey);break;
    case 'registerInventoryCurationLink': result=registerInventoryCurationLink(input.eventName,input.previewKey);break;
    case 'withdrawInventoryCurationLink': result=withdrawInventoryCurationLink(input.eventName,input.operationId);break;
    case 'repairInventoryCurationDerivedState': result=repairInventoryCurationDerivedState(input.eventName,input.operationId);break;
    case 'getInventoryCurationRegistrationHistory': result=getInventoryCurationRegistrationHistory(input.eventName);break;
    case 'previewInventoryCurationRegistration': result=previewInventoryCurationRegistration(input.eventName);break;
    case 'testCurationRegistrationIntegration': result=testCurationRegistrationIntegration(input.fixture);break;
    case 'getCurationRegistrationHistory': result=getCurationRegistrationHistory(input.eventName);break;
    default: throw new Error('Unsupported Helper action.');
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// Owner-only editor diagnostic. Never returns or logs the bearer token.
// The decoded audience identifies the configuration; Weaver still verifies the
// signed token independently on every request.
function weaverConnectionInfo_() {
  const token = ScriptApp.getIdentityToken();
  if (!token) throw new Error('Authorize openid and userinfo.email first.');
  const payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(token.split('.')[1])).getDataAsString());
  return {audience:payload.aud, effectiveEmail:payload.email, emailVerified:payload.email_verified};
}
