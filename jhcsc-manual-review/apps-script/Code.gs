/**
 * JHCSC Manual Review System — Batch 2 Stakeholder Consultation
 * SINGLE-FILE BACKEND (JSON API). The frontend is hosted separately (GitHub Pages).
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as: Me   |   Who has access: Anyone
 * First run (from the editor): mr2Setup()  then  mr2SetAccessCodes()
 * Requires the Advanced Drive service (v3) for syncing Google Drive comments
 * (already declared in appsscript.json).
 *
 * Protocol: POST text/plain body  {"action":"...","token":"...","args":{...}}
 *           reply JSON            {"ok":true,"data":...}  or  {"ok":false,"error":"..."}
 */
const MR2 = {
  school: 'J.H. Cerilles State College',
  defaultFolder: '1T8jOkUvwZ6nx3ZzYi_PhTOTajU2Nh2sS',
  sheets: {
    Manuals: ['Review ID','Manual title','Version','Proponent office','Scope','Drive file ID','PDF URL','Active','Last synced'],
    Issues: ['Issue ID','Review ID','Manual title','Draft version','Page / clause','Finding / comment','Proposed action','Source','Source key','Raised by','Stakeholder group','Created','Status','Assigned owner','Due date','Linked Review IDs','Proponent disposition','Proponent reason','Revised provision','Verified by','Consensus','Agree count','Disagree count','Discussion count','Chair decision','Chair date'],
    Discussion: ['Comment ID','Issue ID','Author','Role','Message','Created','Parent ID','Source Key'],
    Votes: ['Vote ID','Issue ID','Voter key','Display name','Vote','Updated'],
    Assignments: ['Review ID','Reviewer email','Display name','Active'],
    AccessRequests: ['Request ID','Name','Email','Review IDs','Reason','Status','Submitted','Reviewed by','Reviewed on','Decision note'],
    Handoffs: ['Review ID','Manual title','Final draft URL','Status','ERP reference','Notes','Recorded by','Timestamp'],
    Audit: ['Timestamp','Actor','Action','Record ID','Details'],
    Settings: ['Key','Value']
  }
};
const MR2_ROLES = ['STAKEHOLDER','PROPONENT','ITWG','CHAIR','ADMIN'];
const MR2_EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
let MR2_MEMO = {};   // per-execution read cache, cleared on every write
let MR2_SS = null;

/* ============================== HTTP ENTRY ============================== */

function doGet() { return mr2Json_({ok:true, service:'JHCSC Manual Review API', time:new Date().toISOString()}); }

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return mr2Json_({ok:false, error:'Invalid request.'}); }
  try { return mr2Json_({ok:true, data:mr2Dispatch_(String(req.action||''), req.token, req.args||{})}); }
  catch (err) { return mr2Json_({ok:false, error:String(err && err.message || err)}); }
}
function mr2Json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// roles: null = public, 'ANY' = any signed-in session, array = those roles only. write:true = run under a script lock.
const MR2_ACTIONS = {
  ping:              {roles:null,  fn:()=>({pong:true})},
  enter:             {roles:null,  fn:(s,a)=>mr2Enter_(a)},
  requestAccess:     {roles:null,  write:true, fn:(s,a)=>mr2RequestAccess_(a)},
  getData:           {roles:'ANY', fn:s=>mr2Data_(s)},
  getPdf:            {roles:'ANY', fn:(s,a)=>mr2GetPdf_(a)},
  addComment:        {roles:'ANY', write:true, fn:(s,a)=>mr2AddComment_(s,a)},
  postDiscussion:    {roles:'ANY', write:true, fn:(s,a)=>mr2PostDiscussion_(s,a)},
  importCsv:         {roles:'ANY', write:true, fn:(s,a)=>mr2ImportCsv_(s,a)},
  vote:              {roles:['ITWG','CHAIR'], write:true, fn:(s,a)=>mr2Vote_(s,a)},
  linkManuals:       {roles:['ITWG','CHAIR','ADMIN'], write:true, fn:(s,a)=>mr2LinkManuals_(s,a)},
  verifyIssue:       {roles:['ITWG'], write:true, fn:(s,a)=>mr2VerifyIssue_(s,a)},
  syncDrive:         {roles:['ITWG','ADMIN'], write:true, fn:(s,a)=>mr2SyncDrive_(s)},
  proponentResponse: {roles:['PROPONENT'], write:true, fn:(s,a)=>mr2ProponentResponse_(s,a)},
  chairDecision:     {roles:['CHAIR'], write:true, fn:(s,a)=>mr2ChairDecision_(s,a)},
  reviewAccessRequest:{roles:['CHAIR','ADMIN'], write:true, fn:(s,a)=>mr2ReviewAccessRequest_(s,a)},
  report:            {roles:['ITWG','CHAIR','ADMIN','PROPONENT'], fn:(s,a)=>mr2Report_(s,a)},
  configure:         {roles:['ADMIN'], write:true, fn:(s,a)=>mr2Configure_(s,a)},
  addAssignment:     {roles:['ADMIN'], write:true, fn:(s,a)=>mr2AddAssignment_(s,a)},
  removeAssignment:  {roles:['ADMIN'], write:true, fn:(s,a)=>mr2RemoveAssignment_(s,a)},
  updateManual:      {roles:['ADMIN'], write:true, fn:(s,a)=>mr2UpdateManual_(s,a)},
  saveHandoff:       {roles:['ADMIN'], write:true, fn:(s,a)=>mr2SaveHandoff_(s,a)}
};

function mr2Dispatch_(action, token, a) {
  const def = MR2_ACTIONS[action];
  if (!def) throw new Error('Unknown action.');
  const actor = def.roles === null ? null : mr2Require_(def.roles, token);
  if (!def.write) { MR2_MEMO = {}; return def.fn(actor, a); }
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { MR2_MEMO = {}; return def.fn(actor, a); } finally { lock.releaseLock(); }
}

/* ============================== SETUP (run from editor) ============================== */

function mr2Setup() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('MR2_SHEET_ID');
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('JHCSC Manual Review — Batch 2');
  props.setProperty('MR2_SHEET_ID', ss.getId());
  Object.keys(MR2.sheets).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name), headers = MR2.sheets[name];
    if (!sh.getLastRow()) sh.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold').setBackground('#075b43').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  });
  ss.getSheetByName('Issues').getRange('E:E').setNumberFormat('@'); // keep "3-4" style clauses as text
  const defaults = {
    SCHOOL_NAME: MR2.school, DRIVE_FOLDER_ID: MR2.defaultFolder, REPORT_FOLDER_ID: '', LOGO_URL: '',
    CYCLE_NAME: 'Second Batch of Manuals — Asynchronous Stakeholder Consultation', CYCLE_DATES: '',
    PRIVACY_NOTICE: 'Please do not include sensitive personal information in public comments. Comments may be visible to other consultation participants.'
  };
  const existing = {};
  const st = ss.getSheetByName('Settings');
  if (st.getLastRow() > 1) st.getRange(2,1,st.getLastRow()-1,2).getValues().forEach(r => existing[String(r[0])] = r[1]);
  Object.keys(defaults).forEach(k => { if (!(k in existing)) st.appendRow([k, defaults[k]]); });
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0) ss.deleteSheet(s1);
  Logger.log('Setup complete. Spreadsheet: ' + ss.getUrl());
  return {spreadsheetId: ss.getId(), spreadsheetUrl: ss.getUrl()};
}

/** Generates random access codes for any role that has none, and prints them to the log. */
function mr2SetAccessCodes() {
  const p = PropertiesService.getScriptProperties(), out = [];
  ['PROPONENT','ITWG','CHAIR','ADMIN'].forEach(r => {
    let c = p.getProperty('MR2_'+r+'_CODE');
    if (!c) { c = Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase(); p.setProperty('MR2_'+r+'_CODE', c); }
    out.push(r + ': ' + c);
  });
  Logger.log('ACCESS CODES (share privately; change in Project Settings > Script properties):\n' + out.join('\n'));
}

/* ============================== SESSION ============================== */

function mr2Enter_(a) {
  const role = String(a.role||'STAKEHOLDER').toUpperCase();
  if (!MR2_ROLES.includes(role)) throw new Error('Choose one of the listed roles.');
  const name = String(a.name||'').trim().slice(0,100), email = String(a.email||'').trim().slice(0,160).toLowerCase();
  if (email && !MR2_EMAIL.test(email)) throw new Error('Please enter a valid email address.');
  if (role !== 'STAKEHOLDER') {
    const cache = CacheService.getScriptCache(), failKey = 'MR2_FAIL_'+role, fails = Number(cache.get(failKey)||0);
    if (fails >= 8) throw new Error('Too many incorrect attempts. Please wait 10 minutes and try again.');
    const expected = PropertiesService.getScriptProperties().getProperty('MR2_'+role+'_CODE');
    if (!expected) throw new Error(role+' access is not configured yet. Ask the system administrator to run mr2SetAccessCodes().');
    if (String(a.code||'') !== expected) { cache.put(failKey, String(fails+1), 600); throw new Error('That access code is not correct. Please check it and try again.'); }
    cache.remove(failKey);
    if (name.length < 2) throw new Error('Please enter your name.');
    if (['ITWG','CHAIR'].includes(role) && !email) throw new Error('Enter your email so your vote can be matched to the reviewer assignment.');
  }
  const token = Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,'');
  const viewer = {role:role, name:name, email:email, key:Utilities.getUuid()};
  CacheService.getScriptCache().put('MR2_SESSION_'+token, JSON.stringify(viewer), 21600);
  if (role !== 'STAKEHOLDER') mr2Audit_(name, 'Signed in as '+role, '', email);
  return {token:token, data:mr2Data_(viewer)};
}
function mr2Session_(token) { if (!token) return null; try { return JSON.parse(CacheService.getScriptCache().get('MR2_SESSION_'+token) || 'null'); } catch (e) { return null; } }
function mr2Require_(role, token) {
  const s = mr2Session_(token);
  if (!s) throw new Error('SESSION_ENDED: Your session has ended. Return to the welcome page and choose your role again.');
  if (role !== 'ANY' && !role.includes(s.role)) throw new Error('This action is not available for your selected role.');
  return s;
}
function mr2RateLimit_(token, bucket, max, seconds) {
  const cache = CacheService.getScriptCache(), k = 'MR2_RATE_'+bucket+'_'+token, n = Number(cache.get(k)||0);
  if (n >= max) throw new Error('You are doing that too quickly. Please wait a while and try again.');
  cache.put(k, String(n+1), seconds);
}

/* ============================== DATA ============================== */

function mr2Data_(actor, extra) {
  const ss = mr2Db_(), settings = mr2Settings_(ss);
  const manuals = mr2Rows_(ss,'Manuals').filter(m => String(m.Active).toLowerCase() !== 'false')
    .map(m => mr2Clean_(m, {'Preview URL':'https://drive.google.com/file/d/'+m['Drive file ID']+'/preview'}));
  const votes = mr2Rows_(ss,'Votes'), disc = mr2Rows_(ss,'Discussion'), assignments = mr2Rows_(ss,'Assignments');
  const counts = {}; // eligible reviewers per manual
  const issues = mr2Rows_(ss,'Issues').map(i => {
    const vs = votes.filter(v => v['Issue ID'] === i['Issue ID']);
    const t = {Agree:0, Disagree:0, 'Needs discussion':0}; vs.forEach(v => { t[v.Vote] = (t[v.Vote]||0) + 1; });
    const rid = i['Review ID'];
    if (!(rid in counts)) counts[rid] = mr2ReviewerCount_(ss, rid);
    const consensus = mr2Consensus_(t.Agree, t.Disagree, t['Needs discussion'], counts[rid]);
    return mr2Clean_(i, {tally:t, consensus:consensus, Consensus:consensus, eligible:counts[rid],
      discussion:disc.filter(d => d['Issue ID'] === i['Issue ID']).map(d => mr2Clean_(d)),
      myVote:(vs.find(v => v['Voter key'] === (actor.email||actor.key))||{}).Vote || ''});
  });
  const active = issues.filter(i => i.Status !== 'Archived');
  const priv = r => actor.role === r;
  return Object.assign({
    role:actor.role, name:actor.name, email:actor.email,
    school:settings.SCHOOL_NAME||MR2.school, logoUrl:settings.LOGO_URL||'', driveFolderId:settings.DRIVE_FOLDER_ID||'',
    reportFolderId:settings.REPORT_FOLDER_ID||'', cycleName:settings.CYCLE_NAME||'', cycleDates:settings.CYCLE_DATES||'', privacyNotice:settings.PRIVACY_NOTICE||'',
    manuals:manuals, issues:issues,
    myReviewIds: actor.email ? assignments.filter(x => String(x.Active).toLowerCase() !== 'false' && String(x['Reviewer email']).toLowerCase() === actor.email).map(x => x['Review ID']) : [],
    assignments: priv('ADMIN') ? assignments.filter(a => String(a.Active).toLowerCase() !== 'false').map(a => mr2Clean_(a)) : [],
    accessRequests: (priv('ADMIN')||priv('CHAIR')) ? mr2Rows_(ss,'AccessRequests').map(r => mr2Clean_(r)) : [],
    handoffs: priv('ADMIN') ? mr2Rows_(ss,'Handoffs').map(r => mr2Clean_(r)) : [],
    audit: priv('ADMIN') ? mr2Rows_(ss,'Audit').slice(-200).reverse().map(r => mr2Clean_(r)) : [],
    cards:{manuals:manuals.length, all:issues.length, open:active.filter(i => i.Status === 'Open').length,
      resolved:active.filter(i => ['Resolved','Verified'].includes(i.Status)).length, archived:issues.filter(i => i.Status === 'Archived').length},
    chairQueue: issues.filter(i => ['Resolved','Verified'].includes(i.Status) && !i['Chair date'])
  }, extra || {});
}
function mr2Consensus_(agree, disagree, needs, eligible) {
  const threshold = Math.ceil(eligible/2);
  if (threshold > 0 && agree >= threshold) return 'Agreement threshold met';
  if (threshold > 0 && disagree >= threshold) return 'Disagreement threshold met';
  if (agree > 0 && agree === disagree && agree+disagree+needs >= eligible) return 'Tie — chair review';
  return 'Awaiting review';
}

/* ============================== COMMENTS & DISCUSSION ============================== */

function mr2AddComment_(actor, a) {
  const ss = mr2Db_(), f = a.form || {}, text = String(f.comment||'').trim();
  if (!text) throw new Error('Please enter a comment before submitting.');
  if (text.length > 8000) throw new Error('Please keep the comment under 8,000 characters.');
  const manual = mr2Rows_(ss,'Manuals').find(m => m['Review ID'] === f.reviewId);
  if (!manual) throw new Error('Choose a manual from the library first.');
  mr2RateLimit_(actor.key, 'comment', 30, 3600);
  const key = mr2CommentKey_(manual['Review ID'], f.clause, text);
  if (mr2Rows_(ss,'Issues').some(i => i['Source key'] === key)) throw new Error('This comment appears to have already been submitted.');
  const who = actor.role === 'STAKEHOLDER'
    ? (f.anonymous ? 'Anonymous stakeholder' : String(f.displayName||actor.name||'Stakeholder').trim().slice(0,100))
    : (actor.name||actor.email||actor.role);
  const id = mr2NextId_(ss,'Issues')();
  mr2Append_(ss,'Issues', mr2IssueRow_(id, manual, f.clause, text, f.suggestion, 'Portal', key, who, f.group, new Date(), mr2LinkedIds_(ss, f.linkedReviewIds, manual['Review ID'])));
  mr2Audit_(who, 'Submitted comment', id, 'Portal comment on '+manual['Manual title']);
  return mr2Data_(actor, {notice:'Thank you. Your comment was submitted as issue '+id+'.', issueId:id});
}
function mr2LinkedIds_(ss, raw, selfId) {
  const known = mr2Rows_(ss,'Manuals').map(m => m['Review ID']);
  return [...new Set((Array.isArray(raw) ? raw : String(raw||'').split(',')).map(x => String(x).trim()).filter(x => x && x !== selfId && known.includes(x)))].join(', ');
}
function mr2CommentKey_(reviewId, clause, text) {
  const raw = [reviewId, String(clause||'').trim(), text.toLowerCase()].join('|');
  return 'PORTAL:' + Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw).map(b => ('0'+(b & 0xff).toString(16)).slice(-2)).join('').slice(0,32);
}
function mr2IssueRow_(id, manual, clause, text, suggestion, source, key, who, group, created, linked) {
  return mr2Pack_('Issues', {
    'Issue ID':id, 'Review ID':manual['Review ID'], 'Manual title':manual['Manual title'], 'Draft version':manual.Version,
    'Page / clause':String(clause||'').trim().slice(0,300), 'Finding / comment':text, 'Proposed action':String(suggestion||'').trim().slice(0,3000),
    'Source':source, 'Source key':key, 'Raised by':who, 'Stakeholder group':String(group||'').trim().slice(0,120), 'Created':created,
    'Status':'Open', 'Linked Review IDs':linked||'', 'Consensus':'Awaiting review', 'Agree count':0, 'Disagree count':0, 'Discussion count':0
  });
}

function mr2PostDiscussion_(actor, a) {
  const text = String(a.message||'').trim();
  if (!text) throw new Error('Write a message first.');
  if (text.length > 4000) throw new Error('Please keep each message under 4,000 characters.');
  mr2RateLimit_(actor.key, 'discuss', 60, 3600);
  const ss = mr2Db_(), issue = mr2Rows_(ss,'Issues').find(x => x['Issue ID'] === a.issueId);
  if (!issue || issue.Status === 'Archived') throw new Error('This issue is no longer open for discussion.');
  const author = actor.role === 'STAKEHOLDER' ? (actor.name||'Stakeholder') : (actor.name||actor.email||actor.role);
  mr2Append_(ss,'Discussion', mr2Pack_('Discussion', {'Comment ID':Utilities.getUuid(), 'Issue ID':a.issueId, 'Author':author, 'Role':actor.role, 'Message':text, 'Created':new Date(), 'Parent ID':String(a.parentId||'')}));
  mr2UpdateIssueCounts_(ss, a.issueId);
  mr2Audit_(author, 'Posted discussion', a.issueId, '');
  return mr2Data_(actor);
}

function mr2ImportCsv_(actor, a) {
  const text = String(a.csv||'');
  if (text.length > 500000) throw new Error('CSV file is too large. Keep it below 500 KB.');
  const table = Utilities.parseCsv(text);
  if (table.length < 2) throw new Error('The CSV has no comment rows.');
  if (table.length > 501) throw new Error('Please import at most 500 rows at a time.');
  const headers = table[0].map(x => String(x).trim().toLowerCase());
  const get = (r,n) => { const i = headers.indexOf(n.toLowerCase()); return i < 0 ? '' : String(r[i]||'').trim(); };
  const ss = mr2Db_(), manuals = mr2Rows_(ss,'Manuals'), keys = new Set(mr2Rows_(ss,'Issues').map(i => i['Source key'])), nextId = mr2NextId_(ss,'Issues');
  const rows = []; let skipped = 0;
  for (let i = 1; i < table.length; i++) {
    const r = table[i], title = get(r,'Manual title'), comment = get(r,'Comment').slice(0,8000), rid = get(r,'Review ID');
    const m = manuals.find(x => (rid && x['Review ID'] === rid) || (title && String(x['Manual title']).toLowerCase() === title.toLowerCase()));
    if (!comment || !m) { skipped++; continue; }
    const key = mr2CommentKey_(m['Review ID'], get(r,'Page / clause'), comment);
    if (keys.has(key)) { skipped++; continue; }
    keys.add(key);
    rows.push(mr2IssueRow_(nextId(), m, get(r,'Page / clause'), comment, get(r,'Suggested action'), 'Portal', key, get(r,'Name')||'Offline commenter', get(r,'Stakeholder group'), new Date(), ''));
  }
  mr2AppendMany_(ss,'Issues', rows);
  mr2Audit_(actor.name||actor.role, 'Imported CSV comments', '', rows.length+' added');
  return mr2Data_(actor, {notice:'CSV import finished: '+rows.length+' added; '+skipped+' row(s) skipped. Check the issues list.'});
}

/* ============================== VOTING & ISSUE WORKFLOW ============================== */

function mr2Vote_(actor, a) {
  const vote = String(a.vote||'');
  if (!['Agree','Disagree','Needs discussion'].includes(vote)) throw new Error('Choose Agree, Disagree, or Needs discussion.');
  if (!actor.email) throw new Error('Your email is needed so your vote can be matched to the reviewer assignment.');
  const ss = mr2Db_(), issue = mr2Rows_(ss,'Issues').find(i => i['Issue ID'] === a.issueId);
  if (!issue) throw new Error('Issue not found.');
  if (issue.Status === 'Archived') throw new Error('This issue is archived.');
  const assigned = mr2Rows_(ss,'Assignments').filter(x => x['Review ID'] === issue['Review ID'] && String(x.Active).toLowerCase() !== 'false');
  if (!assigned.length) throw new Error('No reviewers have been assigned to this manual yet. Ask the admin to add the assigned ITWG reviewers first.');
  if (!assigned.some(x => String(x['Reviewer email']).toLowerCase() === actor.email)) throw new Error('Your email is not assigned to this manual’s ITWG review. Ask the admin to check the assignment list.');
  const old = mr2Rows_(ss,'Votes').find(v => v['Issue ID'] === a.issueId && v['Voter key'] === actor.email);
  const rec = {'Vote ID':old?old['Vote ID']:Utilities.getUuid(), 'Issue ID':a.issueId, 'Voter key':actor.email, 'Display name':actor.name||actor.email, 'Vote':vote, 'Updated':new Date()};
  if (old) mr2Patch_(ss,'Votes',old,rec); else mr2Append_(ss,'Votes',mr2Pack_('Votes',rec));
  mr2UpdateIssueCounts_(ss, a.issueId);
  mr2Audit_(actor.name||actor.email, 'Voted '+vote, a.issueId, '');
  return mr2Data_(actor);
}

function mr2UpdateIssueCounts_(ss, id) {
  const issue = mr2Rows_(ss,'Issues').find(i => i['Issue ID'] === id); if (!issue) return;
  let ag = 0, dg = 0, nd = 0;
  mr2Rows_(ss,'Votes').filter(v => v['Issue ID'] === id).forEach(v => { if (v.Vote === 'Agree') ag++; else if (v.Vote === 'Disagree') dg++; else if (v.Vote === 'Needs discussion') nd++; });
  const consensus = mr2Consensus_(ag, dg, nd, mr2ReviewerCount_(ss, issue['Review ID']));
  const ch = {'Consensus':consensus, 'Agree count':ag, 'Disagree count':dg, 'Discussion count':mr2Rows_(ss,'Discussion').filter(d => d['Issue ID'] === id).length};
  // Reaching agreement moves the issue to the Chair's queue only once the proponent has responded.
  if (consensus === 'Agreement threshold met' && issue.Status === 'Open' && issue['Proponent disposition']) ch.Status = 'Resolved';
  mr2Patch_(ss,'Issues',issue,ch);
}

function mr2LinkManuals_(actor, a) {
  const ss = mr2Db_(), issue = mr2Rows_(ss,'Issues').find(i => i['Issue ID'] === a.issueId);
  if (!issue) throw new Error('Issue not found.');
  const raw = Array.isArray(a.reviewIds) ? a.reviewIds : String(a.reviewIds||'').split(',');
  const ids = [...new Set(raw.map(x => String(x).trim()).filter(Boolean))], known = mr2Rows_(ss,'Manuals').map(m => m['Review ID']);
  if (ids.some(id => !known.includes(id))) throw new Error('One or more review IDs are not in the manual library.');
  mr2Patch_(ss,'Issues',issue,{'Linked Review IDs':ids.filter(id => id !== issue['Review ID']).join(', ')});
  mr2Audit_(actor.name||actor.email, 'Linked manuals', a.issueId, ids.join(', '));
  return mr2Data_(actor);
}

function mr2ProponentResponse_(actor, a) {
  const disposition = String(a.disposition||'');
  if (!['Accepted','Accepted in part','Not adopted','Referred for decision'].includes(disposition)) throw new Error('Choose a disposition.');
  if (!String(a.reason||'').trim()) throw new Error('Explain why the comment was accepted, partly accepted, not adopted, or referred.');
  const ss = mr2Db_(), issue = mr2Rows_(ss,'Issues').find(x => x['Issue ID'] === a.issueId);
  if (!issue) throw new Error('Issue not found.');
  if (issue.Status === 'Archived') throw new Error('This issue is archived.');
  mr2Patch_(ss,'Issues',issue,{'Proponent disposition':disposition, 'Proponent reason':String(a.reason).trim().slice(0,3000), 'Revised provision':String(a.revisedProvision||'').trim().slice(0,5000),
    'Assigned owner':String(a.owner||'').trim().slice(0,150), 'Due date':a.dueDate||issue['Due date'], 'Status':'Open', 'Verified by':'', 'Chair decision':'', 'Chair date':''});
  mr2UpdateIssueCounts_(ss, a.issueId);
  mr2Audit_(actor.name||actor.email, 'Recorded proponent response', a.issueId, disposition);
  return mr2Data_(actor);
}

function mr2VerifyIssue_(actor, a) {
  const status = String(a.status||'');
  if (!['Verified','Open','Referred for decision'].includes(status)) throw new Error('Choose a valid review status.');
  const ss = mr2Db_(), issue = mr2Rows_(ss,'Issues').find(x => x['Issue ID'] === a.issueId);
  if (!issue) throw new Error('Issue not found.');
  if (issue.Status === 'Archived') throw new Error('This issue is archived.');
  if (status === 'Verified' && !issue['Proponent disposition']) throw new Error('The proponent must respond before the ITWG can verify this issue.');
  mr2Patch_(ss,'Issues',issue,{'Status':status, 'Verified by':status==='Verified' ? (actor.name||actor.email) : ''});
  mr2Audit_(actor.name||actor.email, 'Set issue '+status, a.issueId, '');
  return mr2Data_(actor);
}

function mr2ChairDecision_(actor, a) {
  const decision = String(a.decision||'');
  if (!['Approve and archive','Return to ITWG'].includes(decision)) throw new Error('Choose an approval action.');
  const ss = mr2Db_(), issue = mr2Rows_(ss,'Issues').find(x => x['Issue ID'] === a.issueId);
  if (!issue) throw new Error('Issue not found.');
  const approve = decision === 'Approve and archive';
  if (approve && !['Resolved','Verified'].includes(issue.Status)) throw new Error('The ITWG must verify the issue before chair approval.');
  mr2Patch_(ss,'Issues',issue,{'Status':approve?'Archived':'Open', 'Chair decision':String(a.note||decision).trim().slice(0,1500), 'Chair date':approve?new Date():'', 'Verified by':approve?issue['Verified by']:''});
  mr2Audit_(actor.name||actor.email, decision, a.issueId, String(a.note||''));
  return mr2Data_(actor);
}

/* ============================== EXTERNAL REVIEWER ACCESS ============================== */

function mr2RequestAccess_(a) {
  const ss = mr2Db_(), nm = String(a.name||'').trim().slice(0,100), em = String(a.email||'').trim().toLowerCase();
  if (nm.length < 2) throw new Error('Please enter your name.');
  if (!MR2_EMAIL.test(em)) throw new Error('Please enter a valid email address.');
  const ids = [...new Set((a.reviewIds||[]).map(x => String(x).trim()).filter(Boolean))], manuals = mr2Rows_(ss,'Manuals');
  if (!ids.length) throw new Error('Choose at least one manual you are willing to review.');
  if (ids.some(id => !manuals.some(m => m['Review ID'] === id))) throw new Error('A selected manual is no longer available. Refresh and try again.');
  if (mr2Rows_(ss,'AccessRequests').some(r => String(r.Email).toLowerCase() === em && r.Status === 'Pending')) throw new Error('A request from this email is already waiting for the Chair.');
  const id = 'AR-' + Utilities.getUuid().slice(0,8).toUpperCase();
  mr2Append_(ss,'AccessRequests', mr2Pack_('AccessRequests',{'Request ID':id,'Name':nm,'Email':em,'Review IDs':ids.join(','),'Reason':String(a.reason||'').trim().slice(0,1500),'Status':'Pending','Submitted':new Date()}));
  mr2Audit_(nm, 'Requested reviewer access', id, em);
  return {message:'Your request was sent to the ITWG Chair for review. You can continue to comment as a stakeholder while it is pending.', requestId:id};
}

function mr2ReviewAccessRequest_(actor, a) {
  const ss = mr2Db_(), req = mr2Rows_(ss,'AccessRequests').find(r => r['Request ID'] === a.requestId);
  if (!req) throw new Error('Access request not found.');
  if (req.Status !== 'Pending') throw new Error('This request has already been reviewed.');
  if (!['Approve','Decline'].includes(a.decision)) throw new Error('Choose Approve or Decline.');
  if (a.decision === 'Approve') String(req['Review IDs']).split(',').filter(Boolean).forEach(id => mr2UpsertAssignment_(ss, id, req.Email, req.Name, true));
  mr2Patch_(ss,'AccessRequests',req,{'Status':a.decision==='Approve'?'Approved':'Declined', 'Reviewed by':actor.name||actor.email||actor.role, 'Reviewed on':new Date(), 'Decision note':String(a.note||'').trim().slice(0,1000)});
  mr2Audit_(actor.name||actor.role, a.decision+' external reviewer access', a.requestId, req.Email);
  return mr2Data_(actor);
}

/* ============================== ADMIN ============================== */

function mr2Configure_(actor, a) {
  const ss = mr2Db_(), folderId = String(a.folderId||'').trim(), reportId = String(a.reportFolderId||'').trim();
  if (folderId) { try { DriveApp.getFolderById(folderId).getName(); } catch (e) { throw new Error('The manuals folder ID could not be opened. Check the ID and that the script owner can access it.'); } }
  if (reportId) { try { DriveApp.getFolderById(reportId).getName(); } catch (e) { throw new Error('The report folder ID could not be opened.'); } }
  mr2SetSetting_(ss,'DRIVE_FOLDER_ID',folderId); mr2SetSetting_(ss,'REPORT_FOLDER_ID',reportId);
  mr2SetSetting_(ss,'LOGO_URL',String(a.logoUrl||'').trim()); mr2SetSetting_(ss,'CYCLE_DATES',String(a.cycleDates||'').trim());
  mr2SetSetting_(ss,'SCHOOL_NAME',String(a.schoolName||MR2.school).trim());
  if (a.cycleName) mr2SetSetting_(ss,'CYCLE_NAME',String(a.cycleName).trim());
  mr2Audit_(actor.name||actor.email||'Admin', 'Updated settings', '', 'Drive, report, branding or cycle settings');
  return mr2Data_(actor, {notice:'Settings saved.'});
}

function mr2AddAssignment_(actor, a) {
  const ss = mr2Db_(), email = String(a.email||'').trim().toLowerCase();
  if (!mr2Rows_(ss,'Manuals').some(m => m['Review ID'] === a.reviewId)) throw new Error('Choose a manual that is in the library.');
  if (!MR2_EMAIL.test(email)) throw new Error('Enter a valid reviewer email.');
  mr2UpsertAssignment_(ss, a.reviewId, email, a.displayName, true);
  mr2Audit_(actor.email||actor.name||'Admin', 'Assigned ITWG reviewer', a.reviewId, email);
  return mr2Data_(actor);
}
function mr2RemoveAssignment_(actor, a) {
  const ss = mr2Db_(), email = String(a.email||'').trim().toLowerCase();
  const row = mr2Rows_(ss,'Assignments').find(x => x['Review ID'] === a.reviewId && String(x['Reviewer email']).toLowerCase() === email);
  if (row) mr2Patch_(ss,'Assignments',row,{'Active':false});
  mr2Audit_(actor.email||actor.name||'Admin', 'Removed ITWG reviewer assignment', a.reviewId, email);
  return mr2Data_(actor);
}
function mr2UpsertAssignment_(ss, reviewId, email, name, active) {
  const em = String(email).toLowerCase(), old = mr2Rows_(ss,'Assignments').find(x => x['Review ID'] === reviewId && String(x['Reviewer email']).toLowerCase() === em);
  const rec = {'Review ID':reviewId, 'Reviewer email':em, 'Display name':String(name||'').trim().slice(0,100), 'Active':active};
  if (old) mr2Patch_(ss,'Assignments',old,rec); else mr2Append_(ss,'Assignments',mr2Pack_('Assignments',rec));
}

function mr2UpdateManual_(actor, a) {
  const ss = mr2Db_(), m = mr2Rows_(ss,'Manuals').find(x => x['Review ID'] === a.reviewId);
  if (!m) throw new Error('Manual not found. Sync the Drive folder first.');
  if (!['School or unit','Cross-unit or cross-campus','Institution-wide'].includes(a.scope)) throw new Error('Choose a scope from the list.');
  mr2Patch_(ss,'Manuals',m,{'Version':String(a.version||'').trim().slice(0,60), 'Proponent office':String(a.proponentOffice||'').trim().slice(0,150), 'Scope':a.scope});
  mr2Audit_(actor.email||'Admin', 'Updated manual register', a.reviewId, 'Version, proponent, or scope');
  return mr2Data_(actor);
}

function mr2SaveHandoff_(actor, a) {
  const ss = mr2Db_(), manual = mr2Rows_(ss,'Manuals').find(m => m['Review ID'] === a.reviewId), status = String(a.status||''), erp = String(a.erpReference||'').trim();
  if (!manual) throw new Error('Choose a manual from the library.');
  if (!['Prepared for ERP','Sent to ERP'].includes(status)) throw new Error('Choose a handoff status.');
  if (status === 'Sent to ERP' && !erp) throw new Error('Add the ERP receipt or reference before marking this as sent.');
  if (status === 'Sent to ERP') {
    const open = mr2Rows_(ss,'Issues').filter(i => i.Status !== 'Archived' && (i['Review ID'] === a.reviewId || String(i['Linked Review IDs']).split(',').map(x => x.trim()).includes(a.reviewId)));
    if (open.length) throw new Error('Archive all related issues with Chair approval before marking this manual as sent to ERP ('+open.length+' still open).');
  }
  const rec = {'Review ID':a.reviewId, 'Manual title':manual['Manual title'], 'Final draft URL':String(a.draftUrl||'').trim(), 'Status':status, 'ERP reference':erp, 'Notes':String(a.notes||'').trim().slice(0,1500), 'Recorded by':actor.email||actor.name||'Admin', 'Timestamp':new Date()};
  const old = mr2Rows_(ss,'Handoffs').find(h => h['Review ID'] === a.reviewId);
  if (old) mr2Patch_(ss,'Handoffs',old,rec); else mr2Append_(ss,'Handoffs',mr2Pack_('Handoffs',rec));
  mr2Audit_(actor.email||'Admin', 'Updated ERP handoff', a.reviewId, status+' '+erp);
  return mr2Data_(actor);
}

/* ============================== DRIVE ============================== */

function mr2SyncDrive_(actor) {
  const ss = mr2Db_(), folderId = mr2Setting_(ss,'DRIVE_FOLDER_ID');
  if (!folderId) throw new Error('The Drive folder has not been configured. Ask the admin to set the manuals folder.');
  const files = DriveApp.getFolderById(folderId).getFilesByType(MimeType.PDF);
  const known = {}; mr2Rows_(ss,'Manuals').forEach(m => known[String(m['Drive file ID'])] = m);
  const nextReview = mr2NextId_(ss,'Manuals'), fresh = [], fileMap = [];
  let count = 0;
  while (files.hasNext()) {
    const f = files.next(), fid = f.getId(), row = known[fid];
    if (row) {
      mr2Patch_(ss,'Manuals',row,{'Manual title':f.getName(), 'PDF URL':f.getUrl(), 'Active':true, 'Last synced':new Date()});
      fileMap.push({fid:fid, reviewId:row['Review ID'], title:f.getName(), version:row.Version});
    } else {
      const rid = nextReview();
      fresh.push(mr2Pack_('Manuals',{'Review ID':rid, 'Manual title':f.getName(), 'Version':'Draft 1', 'Proponent office':'', 'Scope':'Institution-wide', 'Drive file ID':fid, 'PDF URL':f.getUrl(), 'Active':true, 'Last synced':new Date()}));
      fileMap.push({fid:fid, reviewId:rid, title:f.getName(), version:'Draft 1'});
    }
    count++;
  }
  mr2AppendMany_(ss,'Manuals',fresh);
  const ctx = {keys:{}, discKeys:new Set(), nextId:mr2NextId_(ss,'Issues'), newIssues:[], newDisc:[], touched:new Set(), errors:[]};
  mr2Rows_(ss,'Issues').forEach(i => { if (i['Source key']) ctx.keys[i['Source key']] = i['Issue ID']; });
  mr2Rows_(ss,'Discussion').forEach(d => { if (d['Source Key']) ctx.discKeys.add(d['Source Key']); });
  fileMap.forEach(fm => { try { mr2DriveComments_(fm, ctx); } catch (e) { ctx.errors.push(fm.title+': '+(e.message||e)); } });
  const newIds = new Set(ctx.newIssues.map(i => i['Issue ID']));
  ctx.newIssues.forEach(i => { i['Discussion count'] = ctx.newDisc.filter(d => d['Issue ID'] === i['Issue ID']).length; });
  mr2AppendMany_(ss,'Issues',ctx.newIssues.map(i => mr2Pack_('Issues',i)));
  mr2AppendMany_(ss,'Discussion',ctx.newDisc.map(d => mr2Pack_('Discussion',d)));
  ctx.touched.forEach(id => { if (!newIds.has(id)) mr2UpdateIssueCounts_(ss,id); });
  mr2Audit_(actor.email||actor.name, 'Synced Drive manuals', '', count+' PDF files; '+ctx.newIssues.length+' new Drive comments');
  let notice = 'Drive sync complete. '+count+' PDF manual(s) found, '+ctx.newIssues.length+' new Drive comment(s) imported.';
  if (ctx.errors.length) notice += ' Comment import problem: '+ctx.errors[0]+' (Enable the Advanced Drive service v3 if it says "Drive is not defined".)';
  return mr2Data_(actor, {notice:notice});
}

function mr2DriveComments_(fm, ctx) {
  let pageToken;
  do {
    const res = Drive.Comments.list(fm.fid, {
      fields:'nextPageToken,comments(id,content,quotedFileContent,anchor,createdTime,deleted,author(displayName),replies(id,content,createdTime,deleted,author(displayName)))',
      pageSize:100, pageToken:pageToken, includeDeleted:false });
    (res.comments||[]).forEach(c => {
      if (c.deleted) return;
      const key = 'DRIVE:'+fm.fid+':'+c.id;
      let issueId = ctx.keys[key];
      if (!issueId) {
        issueId = ctx.nextId();
        const quoted = c.quotedFileContent && (c.quotedFileContent.value||c.quotedFileContent);
        const text = [c.content, quoted ? 'Quoted text: '+quoted : '', c.anchor ? 'Location: '+c.anchor : ''].filter(Boolean).join('\n');
        ctx.keys[key] = issueId;
        ctx.newIssues.push({'Issue ID':issueId, 'Review ID':fm.reviewId, 'Manual title':fm.title, 'Draft version':fm.version, 'Page / clause':'', 'Finding / comment':String(text).slice(0,8000), 'Proposed action':'', 'Source':'Google Drive comment', 'Source key':key,
          'Raised by':(c.author && c.author.displayName) || 'Drive commenter', 'Stakeholder group':'', 'Created':new Date(c.createdTime||Date.now()), 'Status':'Open', 'Linked Review IDs':'', 'Consensus':'Awaiting review', 'Agree count':0, 'Disagree count':0, 'Discussion count':0});
      }
      (c.replies||[]).forEach(rep => {
        const rk = 'DRIVE_REPLY:'+fm.fid+':'+rep.id;
        if (rep.deleted || ctx.discKeys.has(rk)) return;
        ctx.discKeys.add(rk); ctx.touched.add(issueId);
        ctx.newDisc.push({'Comment ID':Utilities.getUuid(), 'Issue ID':issueId, 'Author':(rep.author && rep.author.displayName) || 'Drive commenter', 'Role':'STAKEHOLDER', 'Message':String(rep.content||'').slice(0,4000), 'Created':new Date(rep.createdTime||Date.now()), 'Parent ID':'', 'Source Key':rk});
      });
    });
    pageToken = res.nextPageToken;
  } while (pageToken);
}

function mr2GetPdf_(a) {
  const ss = mr2Db_(), folderId = mr2Setting_(ss,'DRIVE_FOLDER_ID'), m = mr2Rows_(ss,'Manuals').find(x => x['Review ID'] === a.reviewId);
  if (!m) throw new Error('Manual not found.');
  const file = DriveApp.getFileById(String(m['Drive file ID']));
  if (file.getMimeType() !== MimeType.PDF) throw new Error('Only PDF manuals can be opened here.');
  const parents = file.getParents(), allowed = [];
  while (parents.hasNext()) allowed.push(parents.next().getId());
  if (!folderId || !allowed.includes(folderId)) throw new Error('This PDF is not inside the configured manuals folder.');
  if (file.getSize() > 25*1024*1024) throw new Error('This PDF is too large to open here. Use the Drive link instead.');
  return {name:file.getName(), mime:'application/pdf', base64:Utilities.base64Encode(file.getBlob().getBytes())};
}

/* ============================== REPORTS ============================== */

function mr2Report_(actor, a) {
  const ss = mr2Db_(), reviewId = String(a.reviewId||'').trim(), all = mr2Rows_(ss,'Issues');
  const issues = reviewId ? all.filter(i => i['Review ID'] === reviewId || String(i['Linked Review IDs']).split(',').map(x => x.trim()).includes(reviewId)) : all;
  const manual = reviewId ? mr2Rows_(ss,'Manuals').find(m => m['Review ID'] === reviewId) : null;
  if (reviewId && !manual) throw new Error('Manual not found.');
  const title = manual ? manual['Manual title'] : 'Accomplishment Report — '+mr2Setting_(ss,'CYCLE_NAME');
  const doc = DocumentApp.create('MR2 Report — '+title+' — '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd-HHmm'));
  const body = doc.getBody();
  const logo = mr2Setting_(ss,'LOGO_URL');
  if (logo) { try { const mt = String(logo).match(/[-\w]{25,}/); const img = body.appendImage(DriveApp.getFileById(mt ? mt[0] : logo).getBlob()); img.setWidth(80).setHeight(80); } catch (e) { body.appendParagraph('(College logo could not be loaded.)').setItalic(true); } }
  body.appendParagraph(mr2Setting_(ss,'SCHOOL_NAME')||MR2.school).setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(manual ? 'Manual Consultation Report' : 'Accomplishment Report').setHeading(DocumentApp.ParagraphHeading.TITLE);
  body.appendParagraph(title).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('Generated: '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'MMM d, yyyy h:mm a')+' | Cycle: '+mr2Setting_(ss,'CYCLE_NAME'));
  if (manual) body.appendParagraph('Review ID: '+manual['Review ID']+' | Draft version: '+manual.Version+' | Proponent: '+manual['Proponent office']+' | Scope: '+manual.Scope);
  body.appendParagraph('Summary').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const st = {}; issues.forEach(i => st[i.Status] = (st[i.Status]||0)+1);
  body.appendParagraph('Issues: '+issues.length+' | Open: '+(st.Open||0)+' | Verified/Resolved: '+((st.Verified||0)+(st.Resolved||0))+' | Archived: '+(st.Archived||0));
  body.appendParagraph('Issue and comment disposition').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const cells = [['Issue ID','Manual / Review ID','Clause','Finding / comment','Disposition and reason','Votes (A/D)','Status']];
  issues.forEach(i => cells.push([i['Issue ID'], i['Manual title']+' / '+i['Review ID'], i['Page / clause'], i['Finding / comment'], [i['Proponent disposition'], i['Proponent reason']].filter(Boolean).join(': '), i['Agree count']+'/'+i['Disagree count'], i.Status].map(v => String(v||''))));
  body.appendTable(cells);
  body.appendParagraph('Consultation discussion and differing views').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  const ids = new Set(issues.map(i => i['Issue ID']));
  mr2Rows_(ss,'Discussion').filter(d => ids.has(d['Issue ID'])).forEach(d => body.appendParagraph(d['Issue ID']+' — '+d.Author+': '+d.Message));
  doc.saveAndClose();
  const file = DriveApp.getFileById(doc.getId()), folderId = mr2Setting_(ss,'REPORT_FOLDER_ID');
  let target = null;
  if (folderId) { try { target = DriveApp.getFolderById(folderId); file.moveTo(target); } catch (e) { target = null; } }
  const pdf = file.getBlob().getAs(MimeType.PDF).setName(doc.getName()+'.pdf');
  const pdfFile = target ? target.createFile(pdf) : DriveApp.createFile(pdf);
  mr2Audit_(actor.name||actor.email, 'Generated report', manual ? manual['Review ID'] : 'CYCLE', title);
  return {docUrl:doc.getUrl(), pdfUrl:pdfFile.getUrl(), name:doc.getName()};
}

/* ============================== SHEET HELPERS ============================== */

function mr2Db_() {
  if (MR2_SS) return MR2_SS;
  const id = PropertiesService.getScriptProperties().getProperty('MR2_SHEET_ID');
  if (!id) throw new Error('The system has not been initialized. Run mr2Setup() once from the Apps Script editor.');
  return (MR2_SS = SpreadsheetApp.openById(id));
}
function mr2Rows_(ss, name) {
  if (MR2_MEMO[name]) return MR2_MEMO[name];
  const sh = ss.getSheetByName(name); let out = [];
  if (sh && sh.getLastRow() >= 2) {
    const data = sh.getDataRange().getValues(), headers = data.shift();
    out = data.map((row,i) => { const o = {_row:i+2}; headers.forEach((h,j) => o[h] = row[j] instanceof Date ? row[j].toISOString() : row[j]); return o; })
      .filter(o => Object.keys(o).some(k => k !== '_row' && o[k] !== ''));
  }
  return (MR2_MEMO[name] = out);
}
function mr2Clean_(o, add) { const c = Object.assign({}, o, add||{}); delete c._row; return c; }
function mr2Pack_(name, obj) { return MR2.sheets[name].map(h => obj[h] === undefined || obj[h] === null ? '' : obj[h]); }
function mr2Safe_(v) { return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'"+v : v; } // blocks spreadsheet formula injection
function mr2Append_(ss, name, values) { mr2AppendMany_(ss, name, [values]); }
function mr2AppendMany_(ss, name, rows) {
  if (!rows.length) return;
  const sh = ss.getSheetByName(name);
  sh.getRange(sh.getLastRow()+1, 1, rows.length, MR2.sheets[name].length).setValues(rows.map(r => r.map(mr2Safe_)));
  MR2_MEMO = {};
}
function mr2Patch_(ss, name, rec, changes) {
  const values = MR2.sheets[name].map(h => h in changes ? changes[h] : rec[h]);
  ss.getSheetByName(name).getRange(rec._row, 1, 1, values.length).setValues([values.map(v => mr2Safe_(v === undefined ? '' : v))]);
  MR2_MEMO = {};
}
function mr2NextId_(ss, sheet) {
  const col = sheet === 'Issues' ? 'Issue ID' : 'Review ID', prefix = sheet === 'Issues' ? 'MR2-I-' : 'MR2-', pad = sheet === 'Issues' ? 5 : 3;
  const yr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy');
  let max = 0; mr2Rows_(ss, sheet).forEach(r => { const m = String(r[col]).match(/(\d+)$/); if (m) max = Math.max(max, Number(m[1])); });
  return () => prefix + yr + '-' + String(++max).padStart(pad, '0');
}
function mr2Settings_(ss) { const s = {}; mr2Rows_(ss,'Settings').forEach(r => s[r.Key] = r.Value); return s; }
function mr2Setting_(ss, key) { const r = mr2Rows_(ss,'Settings').find(x => x.Key === key); return r ? r.Value : ''; }
function mr2SetSetting_(ss, key, value) {
  const r = mr2Rows_(ss,'Settings').find(x => x.Key === key), sh = ss.getSheetByName('Settings');
  if (r) sh.getRange(r._row, 2).setValue(mr2Safe_(value)); else sh.appendRow([key, mr2Safe_(value)]);
  MR2_MEMO = {};
}
function mr2ReviewerCount_(ss, reviewId) {
  const n = mr2Rows_(ss,'Assignments').filter(a => a['Review ID'] === reviewId && String(a.Active).toLowerCase() !== 'false').length;
  if (n) return n;
  return Math.max(1, Number(PropertiesService.getScriptProperties().getProperty('MR2_REVIEWER_COUNT_'+reviewId)) || 3);
}
function mr2Audit_(actor, action, id, details) {
  try { mr2Db_().getSheetByName('Audit').appendRow([new Date(), mr2Safe_(String(actor||'')), mr2Safe_(String(action||'')), mr2Safe_(String(id||'')), mr2Safe_(String(details||''))]); } catch (e) {}
}
