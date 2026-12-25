/**
 * Mail Merge 2.2.2 • Google Sheets & Gmail • Manish Kumar
 * https://github.com/ManishAttry/Gsheet-MailMerge
 * Update notices are plain text read from updates.json by the open dialog.
 * Paste this ENTIRE file into the bound Apps Script project, replacing the previous Mail Merge code.
 * Save, reload the sheet, then choose Mail Merge > Open mail merge.
 * No extra HTML file, API key, web app deployment or advanced service needed.
 *
 * Row 1 = headers. EMAIL is detected automatically. SUBJECT is optional.
 * STATUS and DRAFT DATE are reserved for tracking. Existing entries are protected.
 * Before upgrading from v2.0, check Sent and cancel old schedules in Activity.
 * Recreate pending schedules after upgrading. A timer runs only while jobs wait.
 * For v1 remove only your old runScheduledAllEmails / runScheduledSelectedEmails
 * triggers. Leave other scripts and triggers in place.
 * Give each junior a separate copy. Share script editing only with trusted people.
 */

const MM2 = Object.freeze({
  BATCH: 12, PAGE: 12, JOB: 'mm2.job.', DATA: 'mm2.data.', HISTORY: 'mm2.recent.',
  CLOCK: 'mmScheduledTick', TICK:'mm21.lastTick', PROBLEM:'mm21.clockProblem', STATUS: 'STATUS', DATE: 'DRAFT DATE'
});

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Mail Merge')
    .addItem('Open mail merge', 'mmOpen')
    .addItem('Schedules & activity', 'mmActivity')
    .addSeparator()
    .addItem('Add practice tab', 'mmPractice')
    .addItem('How to use', 'mmHelp')
    .addToUi();
}
function mmOpen() { mmShow_('new'); }
function mmActivity() { mmShow_('activity'); }
function mmHelp() { mmShow_('help'); }
function mmShow_(view) {
  const html = mmHtml_().replace('data-start="new"', 'data-start="' + view + '"');
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(html).setWidth(938).setHeight(642), 'Mail Merge');
}
function mmPractice() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.insertSheet();
  let name = 'Merge practice', i = 2;
  while (ss.getSheetByName(name)) name = 'Merge practice ' + i++;
  sh.setName(name);
  sh.getRange(1, 1, 5, 4).setValues([
    ['NAME', 'EMAIL', 'COMPANY', 'SUBJECT'],
    ['Aarav', 'aarav@example.com', 'Northstar', 'Invitation for {{COMPANY}}'],
    ['Riya', 'riya@example.com', 'Fieldwork', ''],
    ['Aarav', 'aarav@example.com', 'Northstar', ''],
    ['Kabir', 'fix-this-address', 'Studio Nine', '']
  ]);
  sh.getRange(1,1,1,4).setBackground('#4939b5').setFontColor('#ffffff').setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setColumnWidths(1,4,200);
  sh.setColumnWidth(4,285);
  sh.setActiveRange(sh.getRange('A1'));
  ss.toast('Choose Mail Merge → Open mail merge → Write here → Example. Use All rows.', 'Practice tab', 10);
}

// ---------- Read the active tab and present a draft picker ----------
function mmNeed_(condition, message) { if (!condition) throw new Error(message); }
function mmText_(s) { return String(s == null ? '' : s).trim(); }
function mmKey_(s) { return mmText_(s).replace(/\s+/g, ' ').toUpperCase(); }
function mmTracking_(k) { return k === MM2.STATUS || k === MM2.DATE; }
function mmFail_(e) { return String(e && e.message || e).slice(0, 300); }
function mmHash_(obj) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, JSON.stringify(obj), Utilities.Charset.UTF_8));
}
function mmTime_(date, zone) { return Utilities.formatDate(date, zone, 'dd MMM yyyy, HH:mm'); }
function mmBook_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  mmNeed_(ss, 'Open Mail Merge from your Google Sheet.');
  return ss;
}
function mmUser_() { return mmText_(Session.getEffectiveUser().getEmail()); }
function mmHeaders_(sh) {
  const n = sh.getLastColumn();
  const names = n ? sh.getRange(1,1,1,n).getDisplayValues()[0].map(mmText_) : [];
  const keys = names.map(mmKey_);
  const seen = new Set();
  keys.forEach((k,i) => {
    if (!k) return;
    mmNeed_(!seen.has(k), 'Row 1 has two columns called “' + names[i] + '”. Rename one, then refresh.');
    seen.add(k);
  });
  return {names:names, keys:keys, width:n, status:keys.indexOf(MM2.STATUS), date:keys.indexOf(MM2.DATE)};
}
function mmSelection_(ss, sh) {
  const last = sh.getLastRow();
  const selection = ss.getSelection();
  const list = selection && selection.getActiveRangeList();
  const numbers = new Set();
  if (list) list.getRanges().forEach(r => {
    if (r.getSheet().getSheetId() !== sh.getSheetId()) return;
    const end = Math.min(last, r.getLastRow());
    for (let row=Math.max(2,r.getRow()); row<=end; row++) numbers.add(row);
  });
  return Array.from(numbers).sort((a,b) => a-b);
}
function mmBoot() {
  const ss = mmBook_(), sh = ss.getActiveSheet(), zone = ss.getSpreadsheetTimeZone();
  const h = mmHeaders_(sh);
  const tomorrow = Utilities.formatDate(new Date(Date.now()+86400000), zone, 'yyyy-MM-dd');
  return {sheet:sh.getSheetId(), name:sh.getName(), zone:zone, user:mmUser_(),
    quota:MailApp.getRemainingDailyQuota(), fields:h.names.filter(s => s && !mmTracking_(mmKey_(s))),
    selected:mmSelection_(ss,sh).length, rows:Math.max(0,sh.getLastRow()-1), tomorrow:tomorrow+'T09:30'};
}
function mmDraftList() {
  const zone = mmBook_().getSpreadsheetTimeZone();
  const drafts = GmailApp.getDrafts(), list=[];
  let unavailable = 0;
  drafts.forEach(d => {
    try {
      const m=d.getMessage(), when=m.getDate();
      list.push({id:String(d.getId()), subject:m.getSubject() || '(No subject)',
        date:mmTime_(when, zone), when:when.getTime()});
    } catch (err) { unavailable++; }
  });
  list.sort((a,b) => b.when-a.when);
  return {items:list, unavailable:unavailable};
}

// ---------- Safe templates, addresses and mail options ----------
function mmEscape_(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;').replace(/'/g,'&#39;').replace(/\r?\n/g,'<br>');
}
function mmAddresses_(s, label, allowNames) {
  const value=mmText_(s);
  if (!value) return [];
  mmNeed_(!/[\r\n]/.test(value), label+' must fit on one line.');
  const parts=value.split(/[,;](?=(?:[^"]*"[^"]*")*[^"]*$)/).map(mmText_).filter(Boolean);
  mmNeed_(parts.length>0, 'Missing '+label+' address.');
  const list=parts.map(p => {
    const m=allowNames && p.match(/^[^<>]*<([^<>]+)>$/);
    const a=mmText_(m ? m[1] : p);
    mmNeed_(a.length<=254 && /^[A-Z0-9_+.!#$%&'*\/=?^{}|~-]+@[A-Z0-9](?:[A-Z0-9-]*[A-Z0-9])?(?:\.[A-Z0-9](?:[A-Z0-9-]*[A-Z0-9])?)+$/i.test(a)
      && !a.includes('..') && !a.startsWith('.') && !a.includes('.@'), 'Invalid '+label+' address “'+a.slice(0,70)+'”.');
    return a;
  });
  return list.filter((a,i) => list.findIndex(b=>b.toLowerCase()===a.toLowerCase())===i);
}
function mmOptions_(input) {
  const x=input || {};
  mmNeed_(Number.isInteger(x.sheet) && ['all','selected'].includes(x.scope), 'Refresh and choose your rows again.');
  mmNeed_(['draft','send','schedule'].includes(x.action), 'Choose a delivery option.');
  mmNeed_(x.source==='gmail' || x.source==='write', 'Choose a message.');
  const c={sheet:x.sheet, scope:x.scope, action:x.action, email:mmKey_(x.email),
    source:x.source, draft:x.source==='gmail'?mmText_(x.draft):'',
    subject:x.source==='write'?mmText_(x.subject):'', body:x.source==='write'?String(x.body||''):'',
    rowSubject:!!x.rowSubject, draftCc:x.source==='gmail' && x.draftCc!==false,
    rowCc:!!x.rowCc, rowBcc:!!x.rowBcc, sender:mmText_(x.sender),
    when:x.action==='schedule'?mmText_(x.when):''};
  mmNeed_(c.email && !mmTracking_(c.email), 'Choose the column with email addresses.');
  mmNeed_(c.sender.length<=100 && !/[\r\n<>]/.test(c.sender), 'Check the sender name.');
  if (c.source==='write') {
    mmNeed_(mmText_(c.body), 'Write a message first.');
    mmNeed_(c.body.length<=12000, 'Use a Gmail draft for messages over 12,000 characters.');
  } else mmNeed_(c.draft,'Choose a Gmail draft first.');
  return c;
}
function mmInline_(html, files) {
  const refs=new Map(), out={};
  (html.match(/<img\b[^>]*>/gi)||[]).forEach(tag=>{
    const src=tag.match(/\bsrc\s*=\s*["']cid:([^"']+)["']/i);
    if (!src) return;
    const alt=tag.match(/\balt\s*=\s*["']([^"']*)["']/i);
    refs.set(src[1], alt ? alt[1] : '');
  });
  const used=new Set(), remaining=[];
  refs.forEach((alt,id) => {
    mmNeed_(!['constructor','prototype','__proto__'].includes(id), 'Reinsert the inline image in Gmail.');
    const matches=files.filter(f=>!used.has(f) && f.getName() && (f.getName()===alt || f.getName()===id));
    if (matches.length===1) { out[id]=matches[0]; used.add(matches[0]); }
    else remaining.push(id);
  });
  const rest=files.filter(f=>!used.has(f));
  if (remaining.length===1 && rest.length===1) out[remaining.pop()]=rest[0];
  mmNeed_(!remaining.length && refs.size===files.length,
    'Could not match inline images safely. Give each a distinct file name and insert again, or attach them as files.');
  return out;
}
function mmTemplate_(c) {
  const t={subject:c.subject, text:c.body, html:'', attachments:[], inline:{}, labels:[], cc:[], version:''};
  if (c.source==='write') {
    t.version=mmHash_([t.subject,t.text]);
    return t;
  }
  let msg;
  try { msg=GmailApp.getDraft(c.draft).getMessage(); }
  catch(e) { throw new Error('Gmail could not open that draft. Refresh the list and select it again.'); }
  t.subject=msg.getSubject()||'';
  t.text=msg.getPlainBody()||'';
  t.html=msg.getBody()||'';
  mmNeed_(mmText_(t.text)||/<img\b/i.test(t.html), 'Add a message to your Gmail draft.');
  mmNeed_(!/<[^>]*\{\{[^>]*>/i.test(t.html),
    'Use merge fields in regular text only. Remove them from links and HTML attributes.');
  t.attachments=msg.getAttachments({includeInlineImages:false, includeAttachments:true}) || [];
  const images=msg.getAttachments({includeInlineImages:true, includeAttachments:false}) || [];
  const all=t.attachments.concat(images);
  mmNeed_(all.length<=250 && all.reduce((sum,a)=>sum+a.getSize(),0)<=25000000,
    'Reduce the number or size of attachments and inline images.');
  t.inline=mmInline_(t.html,images);
  if (c.draftCc) t.cc=mmAddresses_(msg.getCc(), 'draft Cc', true);
  t.labels=msg.getThread().getLabels().map(l=>l.getName()).sort();
  t.version=mmHash_([msg.getId(),t.subject,t.text,t.html,t.cc,t.labels,
    all.map(f=>[f.getName(),f.getContentType(),f.getHash()])]);
  return t;
}
function mmFields_(h, c) {
  const need=[c.email];
  if (c.rowSubject) need.push('SUBJECT');
  if (c.rowCc) need.push('CC');
  if (c.rowBcc) need.push('BCC');
  need.forEach(k => mmNeed_(h.keys.includes(k), 'Column “'+k+'” is missing. Refresh the sheet.'));
}
function mmMerge_(h,row,n,c,t) {
  const field = key => row[h.keys.indexOf(key)] || '';
  const to=mmAddresses_(field(c.email),'To');
  mmNeed_(to.length,'Email address is blank.');
  const cc=t.cc.concat(c.rowCc ? mmAddresses_(field('CC'),'Cc') : []);
  const bcc=c.rowBcc ? mmAddresses_(field('BCC'),'Bcc') : [];
  const people=to.concat(cc,bcc).map(a=>a.toLowerCase());
  mmNeed_(people.length<=50, 'More than 50 recipients in one email.');
  mmNeed_(new Set(people).size===people.length, 'An address appears twice across To, Cc or Bcc.');
  if (c.action!=='draft') mmNeed_(!people.some(a=>/@example\.(com|org|net)$/i.test(a)),
    'Practice address. Replace it with a real address or choose Create drafts.');
  function fill(str, html) {
    const pattern=/\{\{\s*([^{}]+?)\s*\}\}/g;
    mmNeed_(!/\{\{|\}\}/.test(str.replace(pattern,'')), 'Check your {{brackets}} and remove formatting inside fields.');
    return str.replace(pattern,(match,k)=>{
      const key=mmKey_(k);
      mmNeed_(key && !mmTracking_(key) && h.keys.includes(key), 'Unknown field '+match+'. Check row 1.');
      const v=field(key);
      mmNeed_(mmText_(v), 'Missing value for '+match+'.');
      return html ? mmEscape_(v) : v;
    });
  }
  const subject=fill((c.rowSubject && mmText_(field('SUBJECT'))) || t.subject,false).trim();
  mmNeed_(subject && subject.length<=250 && !/[\r\n]/.test(subject), 'Use a one-line subject of 1–250 characters.');
  const text=fill(t.text,false);
  const html=t.html ? fill(t.html,true) : mmEscape_(text);
  return {n:n,to:to,cc:cc,bcc:bcc,cost:people.length,subject:subject,text:text,html:html};
}
function mmMailOptions_(c,t,r,test) {
  const opt={htmlBody:r.html};
  if (t.attachments.length) opt.attachments=t.attachments;
  if (Object.keys(t.inline).length) opt.inlineImages=t.inline;
  if (c.sender) opt.name=c.sender;
  if (!test) {
    if (r.cc.length) opt.cc=r.cc.join(',');
    if (r.bcc.length) opt.bcc=r.bcc.join(',');
  }
  return opt;
}

// ---------- Check the audience without writing to Sheets or Gmail ----------
// The fingerprint excludes only the two output columns. A changed draft,
// reordered row, edited field or different recipient invalidates the review.
function mmSnapshot_(h,n,values) {
  const data=[];
  h.keys.forEach((k,i)=>{ if (k && !mmTracking_(k)) data.push([k,values[i]]); });
  return [n,data];
}
function mmPlan_(input) {
  const c=mmOptions_(input), ss=mmBook_(), sh=ss.getSheetById(c.sheet);
  mmNeed_(sh && sh.getSheetId()===ss.getActiveSheet().getSheetId(),'The active tab changed. Reopen Mail Merge.');
  const h=mmHeaders_(sh);
  mmFields_(h,c);
  const selected=c.scope==='selected' ? new Set(mmSelection_(ss,sh)) : null;
  mmNeed_(!selected || selected.size,'Select at least one data row before opening Mail Merge.');
  const t=mmTemplate_(c), last=sh.getLastRow();
  const rows=last>1 ? sh.getRange(2,1,last-1,h.width).getDisplayValues() : [];
  const seen=new Map(), ready=[], issues=[], skipped=[], batches=[];
  const tracked=r=>mmText_(r[h.status]) || mmText_(r[h.date]);
  const target=h.keys.indexOf(c.email);
  // Protect repeated To addresses even if the processed row was outside the selection.
  rows.forEach((r,i)=>{
    if (!tracked(r)) return;
    try { mmAddresses_(r[target],'To').forEach(a=>seen.set(a.toLowerCase(),i+2)); } catch(e) {}
  });
  let cost=0, multi=0, copies=0;
  rows.forEach((r,i)=>{
    const n=i+2;
    if (selected && !selected.has(n)) return;
    if (!r.some(v=>mmText_(v))) return;
    const email=mmText_(r[target]);
    if (tracked(r)) {
      skipped.push({n:n,to:email,reason:'Already marked · '+tracked(r).slice(0,70)});
      return;
    }
    try {
      const m=mmMerge_(h,r,n,c,t);
      const dup=m.to.find(a=>seen.has(a.toLowerCase()));
      if (dup) {
        skipped.push({n:n,to:email,reason:'Repeated To address from row '+seen.get(dup.toLowerCase())});
        return;
      }
      m.to.forEach(a=>seen.set(a.toLowerCase(),n));
      cost+=m.cost;
      copies+=m.cc.length+m.bcc.length;
      if (m.to.length>1) multi++;
      ready.push({n:n,to:m.to.join(', '),cc:m.cc.join(', '),bcc:m.bcc.join(', '),cost:m.cost,subject:m.subject});
    } catch(e) { issues.push({n:n,to:email,reason:mmFail_(e)}); }
  });
  for (let i=0;i<ready.length;i+=MM2.BATCH) {
    const nums=ready.slice(i,i+MM2.BATCH).map(r=>r.n);
    batches.push({nums:nums, hash:mmHash_(nums.map(n=>mmSnapshot_(h,n,rows[n-2])))});
  }
  const zone=ss.getSpreadsheetTimeZone();
  const stamp=mmHash_([ss.getId(),sh.getName(),zone,c,t.version,batches]);
  return {ss:ss,sh:sh,h:h,t:t,c:c,zone:zone,rows:rows,ready:ready,issues:issues,skipped:skipped,
    batches:batches,stamp:stamp,cost:cost,multi:multi,copies:copies};
}
function mmSame_(p,stamp) {
  mmNeed_(p.stamp===stamp,'The sheet, recipients or template changed. Refresh and review again.');
}
function mmMessage_(p,i) {
  mmNeed_(Number.isInteger(i) && p.ready[i], 'Pick a ready row first.');
  const n=p.ready[i].n;
  return mmMerge_(p.h,p.rows[n-2],n,p.c,p.t);
}
// Encode images embedded in the message once per review. Ordinary attachments
// stay in Gmail. The dialog only needs their names and sizes.
function mmPreviewImages_(t) {
  const images=[];
  const byExt={png:'png',jpg:'jpeg',jpeg:'jpeg',gif:'gif',webp:'webp',bmp:'bmp',avif:'avif',svg:'svg+xml',ico:'x-icon',apng:'apng',tif:'tiff',tiff:'tiff'};
  Object.keys(t.inline).forEach(cid=>{
    const f=t.inline[cid];
    try {
      let type=String(f.getContentType()||'').split(';')[0].trim().toLowerCase();
      const ext=String(f.getName()||'').toLowerCase().split('.').pop();
      if(!type.startsWith('image/') && Object.prototype.hasOwnProperty.call(byExt,ext))type='image/'+byExt[ext];
      if(!type.startsWith('image/'))return;
      images.push({cid:cid,src:'data:'+type+';base64,'+Utilities.base64Encode(f.getBytes())});
    } catch(e) { /* Keep the message and alt text visible if an image is unavailable. */ }
  });
  return images;
}
function mmReadQuota() { return MailApp.getRemainingDailyQuota(); }
function mmPreview(input,stamp,page) {
  const p=mmPlan_(input);
  if (stamp) mmSame_(p,stamp);
  const start=Math.max(0,Math.floor(Number(page)||0))*MM2.PAGE;
  const bodies=p.ready.slice(start,start+MM2.PAGE).map((r,i)=>mmMessage_(p,start+i).html);
  if (stamp) return {bodies:bodies,start:start};
  return {ready:p.ready, skipped:p.skipped, issues:p.issues, cost:p.cost, copies:p.copies, multi:p.multi,
    quota:MailApp.getRemainingDailyQuota(), stamp:p.stamp, bodies:bodies, size:MM2.PAGE,
    files:p.t.attachments.map(a=>({name:a.getName()||'Attachment',size:a.getSize()})),
    images:Object.keys(p.t.inline).length,
    labels:p.t.labels, draftCc:p.t.cc, previewImages:mmPreviewImages_(p.t)};
}
function mmTest(input,stamp,i) {
  return mmLocked_(()=>{
    const p=mmPlan_(input);
    mmSame_(p,stamp);
    const self=mmUser_();
    mmNeed_(self && mmAddresses_(self,'your').length===1,'Google did not provide your email address.');
    mmNeed_(MailApp.getRemainingDailyQuota()>=1,'No email quota left for a test.');
    const m=mmMessage_(p,i);
    GmailApp.sendEmail(self,('[TEST] '+m.subject).slice(0,250),m.text,mmMailOptions_(p.c,p.t,m,true));
    return {to:self,quota:MailApp.getRemainingDailyQuota()};
  });
}

// ---------- Job state and tracking ----------
// The script lock serializes editors. Private user properties hold job settings
// and row checks, never a second copy of the contact list or Gmail attachments.
function mmLocked_(fn) {
  const l=LockService.getScriptLock();
  mmNeed_(l.tryLock(25000),'Another merge is busy. Check Activity and try again.');
  try { return fn(); } finally { try { SpreadsheetApp.flush(); } finally { l.releaseLock(); } }
}
function mmProps_() { return PropertiesService.getUserProperties(); }
function mmSave_(job) { mmProps_().setProperty(MM2.JOB+job.id,JSON.stringify(job)); }
function mmGet_(id) {
  const raw=mmProps_().getProperty(MM2.JOB+id);
  mmNeed_(raw,'This job is no longer active. Refresh Activity.');
  return JSON.parse(raw);
}
function mmSaveData_(job,data) {
  const raw=Utilities.base64EncodeWebSafe(JSON.stringify(data),Utilities.Charset.UTF_8);
  const parts=raw.match(/.{1,7600}/g);
  job.parts=parts.length;
  const map={};
  parts.forEach((v,i)=>map[MM2.DATA+job.id+'.'+i]=v);
  mmProps_().setProperties(map,false);
}
function mmData_(job) {
  const props=mmProps_();
  let raw='';
  for(let i=0;i<job.parts;i++) {
    const s=props.getProperty(MM2.DATA+job.id+'.'+i);
    mmNeed_(s, 'Job details are missing. Cancel this job and review again.');
    raw+=s;
  }
  return JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(raw)).getDataAsString('UTF-8'));
}
function mmErase_(job) {
  const props=mmProps_();
  props.deleteProperty(MM2.JOB+job.id);
  for(let i=0;i<(job.parts||0);i++) props.deleteProperty(MM2.DATA+job.id+'.'+i);
}
function mmEnsure_(sh) {
  const h=mmHeaders_(sh);
  const add=[MM2.STATUS,MM2.DATE].filter(k=>!h.keys.includes(k));
  if (add.length) {
    const extra=h.width+add.length-sh.getMaxColumns();
    if (extra>0) sh.insertColumnsAfter(sh.getMaxColumns(),extra);
    sh.getRange(1,h.width+1,1,add.length).setValues([add]);
    SpreadsheetApp.flush();
  }
  return mmHeaders_(sh);
}
function mmCol_(n) {
  let s='';
  for(;n>0;n=Math.floor((n-1)/26)) s=String.fromCharCode(65+(n-1)%26)+s;
  return s;
}
function mmMark_(sh,col,rows,value) {
  const letter=mmCol_(col+1);
  for(let i=0;i<rows.length;i+=200) {
    const list=sh.getRangeList(rows.slice(i,i+200).map(n=>letter+n));
    if (value) list.setValue(value);
    else list.clearContent();
  }
  SpreadsheetApp.flush();
}
function mmQueued_(job) { return 'Queued #'+job.id; }
function mmRelease_(job,sh) {
  if (!sh || sh.getLastRow()<2) return;
  const h=mmHeaders_(sh);
  mmNeed_(h.status>=0,'Restore the STATUS heading to release queued rows.');
  const nums=[];
  sh.getRange(2,h.status+1,sh.getLastRow()-1,1).getDisplayValues().forEach((r,i)=>{
    if (r[0]===mmQueued_(job)) nums.push(i+2);
  });
  if (nums.length) mmMark_(sh,h.status,nums,'');
}
function mmTrigger_(uid) {
  if (!uid) return;
  const trigger=ScriptApp.getProjectTriggers().find(t=>
    t.getHandlerFunction()==='mmClock_' && String(t.getUniqueId())===String(uid));
  if (trigger) ScriptApp.deleteTrigger(trigger);
}
function mmStatus_(job) {
  return {id:job.id, name:job.name, mode:job.mode, state:job.state, total:job.total, done:job.done,
    review:job.review, note:job.mode==='schedule' && job.state==='Scheduled' && job.worker!==21
      ? 'Old 2.0 schedule is paused. Check Sent, cancel this job and schedule the remaining emails again.'
      : job.note, time:job.time, zone:job.zone, created:job.created, at:job.at};
}
function mmList() {
  const all=mmProps_().getProperties();
  return Object.keys(all).filter(k=>k.startsWith(MM2.JOB)||k.startsWith(MM2.HISTORY))
    .map(k=>mmStatus_(JSON.parse(all[k]))).sort((a,b)=>b.created-a.created);
}
function mmFinish_(job,sh,state,note) {
  // Disable any future send before attempting cleanup.
  job.state='Stopped';
  job.note=note || job.note;
  mmSave_(job);
  try {
    if (job.uid) mmTrigger_(job.uid);
    if (job.done+job.review<job.total || state!=='Complete') mmRelease_(job,sh);
  } catch(e) {
    job.note=mmText_(job.note+' Cleanup failed. Fix access or sheet headings, then cancel again. '+mmFail_(e));
    mmSave_(job);
    return mmStatus_(job);
  }
  const result=mmStatus_(job);
  result.state=state;
  const props=mmProps_();
  props.setProperty(MM2.HISTORY+job.id,JSON.stringify(result));
  mmErase_(job);
  const old=mmList().filter(j=>!['Scheduled','Running','Stopped'].includes(j.state));
  old.slice(15).forEach(j=>props.deleteProperty(MM2.HISTORY+j.id));
  return result;
}
function mmWhen_(value,zone) {
  let d;
  value=String(value||'').replace(/^(.*T[0-9]{2}:[0-9]{2}):00$/, '$1');
  const fmt="yyyy-MM-dd'T'HH:mm";
  try { d=Utilities.parseDate(value,zone,fmt); } catch(err) {}
  mmNeed_(d && Number.isFinite(d.getTime()) && Utilities.formatDate(d,zone,fmt)===value,
    'Choose a valid date and time in '+zone+'.');
  mmNeed_(d.getTime()>Date.now(),'Choose a future time in '+zone+'.');
  return d;
}
function mmBegin(input,stamp) {
  return mmLocked_(()=>{
    const p=mmPlan_(input);
    mmSame_(p,stamp);
    mmNeed_(p.ready.length,'No rows are ready.');
    const later=p.c.action==='schedule';
    const at=later ? mmWhen_(p.c.when,p.zone) : new Date();
    if (p.c.action==='send') mmNeed_(p.cost<=MailApp.getRemainingDailyQuota(),
      'Not enough sending quota. Select fewer rows.');
    if (later) {
      // Do this in the interactive authorization context, before reserving rows.
      mmNeed_(SpreadsheetApp.openById(p.ss.getId()).getSheetById(p.c.sheet),
        'Google could not reopen the spreadsheet. Review account permissions.');
    }
    const job={worker:21,id:Utilities.getUuid().replace(/-/g,'').slice(0,12),name:p.sh.getName(),
      book:p.ss.getId(),sheet:p.c.sheet,zone:p.zone,mode:p.c.action,time:mmTime_(at,p.zone),
      at:at.getTime(),created:Date.now(),total:p.ready.length,done:0,review:0,next:0,
      state:later?'Scheduled':'Running',uid:'',note:'',parts:0};
    const h=mmEnsure_(p.sh);
    const nums=p.ready.map(m=>m.n), last=p.sh.getLastRow();
    [h.status,h.date].forEach(k=>{
      const range=p.sh.getRange(2,k+1,last-1,1);
      const formulas=range.getFormulas(), values=range.getDisplayValues();
      mmNeed_(range.canEdit() && !range.isPartOfMerge(), 'Check that tracking columns are editable and unmerged.');
      mmNeed_(nums.every(n=>values[n-2] && !values[n-2][0] && !formulas[n-2][0]),
        'A tracking cell changed or contains a formula. Review STATUS and DRAFT DATE.');
    });
    let reserved=false;
    try {
      mmSaveData_(job,{config:p.c,version:p.t.version,batches:p.batches,cost:p.cost});
      if (later) mmInstallClock_();
      mmSave_(job);
      reserved=true;
      mmMark_(p.sh,h.status,nums,mmQueued_(job));
      return mmStatus_(job);
    } catch(e) {
      if (reserved) {
        job.state='Stopped'; job.note=mmFail_(e); mmSave_(job);
        mmRelease_(job,p.sh);
      }
      mmErase_(job);
      if (later) { try { mmIdleClock_(); } catch(ignored) {} }
      throw e;
    }
  });
}

// ---------- Delivery ----------
// Mark before calling Gmail. An interrupted send stays protected and must
// be checked in Gmail. A label error never turns a successful send into a retry.
function mmCheckBatch_(job, batch, h, rows) {
  const snapshots=batch.nums.map(n=>{
    const row=rows[n-2];
    mmNeed_(row && row[h.status]===mmQueued_(job) && !row[h.date],
      'Row '+n+' moved or its status changed. Review remaining rows.');
    return mmSnapshot_(h,n,row);
  });
  mmNeed_(batch.hash===mmHash_(snapshots),'Data changed after review. Check the sheet and review again.');
}
function mmSendOne_(job,sh,h,original,m,c,t) {
  const n=m.n, draftOnly=job.mode==='draft';
  const status=sh.getRange(n,h.status+1), date=sh.getRange(n,h.date+1);
  mmNeed_(mmKey_(sh.getRange(1,h.status+1).getDisplayValue())===MM2.STATUS &&
    mmKey_(sh.getRange(1,h.date+1).getDisplayValue())===MM2.DATE,
    'Tracking columns moved during delivery. Check row '+n+'.');
  const fresh=sh.getRange(n,1,1,h.width).getDisplayValues()[0];
  mmNeed_(JSON.stringify(fresh)===JSON.stringify(original) && fresh[h.status]===mmQueued_(job)
    && !status.getFormula() && !date.getFormula(), 'Row '+n+' changed while processing.');
  const pending=(draftOnly?'Drafting #':'Sending #')+job.id;
  status.setValue(pending);
  SpreadsheetApp.flush();
  mmNeed_(status.getDisplayValue()===pending,'Could not reserve row '+n+'. Check Gmail before retrying.');
  let draft, sent;
  try {
    draft=GmailApp.createDraft(m.to.join(','),m.subject,m.text,mmMailOptions_(c,t,m,false));
    if (!draftOnly) sent=draft.send();
  } catch(err) {
    job.review++;
    if (status.getDisplayValue()===pending) {
      status.setValue('Check Gmail #'+job.id);
      date.setValue('Review: '+mmFail_(err));
      SpreadsheetApp.flush();
    }
    throw new Error('Check Sent and Drafts for row '+n+' before retrying. '+mmFail_(err));
  }
  job.done++;
  mmNeed_(status.getDisplayValue()===pending,
    'Gmail processed row '+n+' but its status moved. Check Gmail and the sheet.');
  status.setValue(draftOnly?'Drafted':'Mailed');
  date.setValue((draftOnly?'Draft: ':'Sent: ')+mmTime_(new Date(),job.zone));
  SpreadsheetApp.flush();
  if (t.labels.length) {
    try {
      const thread=(draftOnly ? draft.getMessage() : sent).getThread();
      t.labels.forEach(name=>{
        const label=GmailApp.getUserLabelByName(name);
        if (label) thread.addLabel(label);
        else throw new Error('Missing label');
      });
    } catch(e) { job.note='Mail processed. Some Gmail labels could not be copied.'; }
  }
}
function mmStep_(job) {
  let sh;
  try {
    const book=SpreadsheetApp.openById(job.book);
    sh=book.getSheetById(job.sheet);
    mmNeed_(sh,'The original sheet tab no longer exists.');
    mmNeed_(job.zone===book.getSpreadsheetTimeZone(),'The spreadsheet time zone changed. Review again.');
    const data=mmData_(job), c=data.config, t=mmTemplate_(c);
    mmNeed_(t.version===data.version,'The Gmail draft changed. Review it again before sending.');
    const h=mmHeaders_(sh);
    mmFields_(h,c);
    mmNeed_(h.status>=0 && h.date>=0 && sh.getLastRow()>1, 'Restore the tracking columns and check the rows.');
    const rows=sh.getRange(2,1,sh.getLastRow()-1,h.width).getDisplayValues();
    const batch=data.batches[job.next];
    if (job.next===0) data.batches.forEach(b=>mmCheckBatch_(job,b,h,rows));
    else mmCheckBatch_(job,batch,h,rows);
    const messages=batch.nums.map(n=>mmMerge_(h,rows[n-2],n,c,t));
    if (job.mode!=='draft') {
      const cost=job.next===0 ? data.cost : messages.reduce((n,m)=>n+m.cost,0);
      mmNeed_(MailApp.getRemainingDailyQuota()>=cost,'Insufficient sending quota. Review the remaining rows later.');
    }
    messages.forEach(m=>mmSendOne_(job,sh,h,rows[m.n-2],m,c,t));
    job.next++;
    mmSave_(job);
    if (job.next<data.batches.length) return mmStatus_(job);
  } catch(err) {
    if (!sh) {
      job.state='Stopped';
      job.note='Cannot access the original tab. Check your access, then cancel this job. '+mmFail_(err);
      mmSave_(job);
      return mmStatus_(job);
    }
    return mmFinish_(job,sh,'Stopped early',mmFail_(err));
  }
  return mmFinish_(job,sh,'Complete',job.note);
}
function mmWork(id) {
  return mmLocked_(()=>{
    const job=mmGet_(id);
    mmNeed_(job.state==='Running' && job.mode!=='schedule','This job cannot be started manually.');
    return mmStep_(job);
  });
}
function mmCancel(id) {
  return mmLocked_(()=>{
    const job=mmGet_(id);
    const sh=SpreadsheetApp.openById(job.book).getSheetById(job.sheet);
    const result=mmFinish_(job,sh,'Cancelled','Only untouched rows were released. Check any rows still marked Sending or Drafting in Gmail.');
    if (job.worker===21 && job.mode==='schedule') mmIdleClock_();
    return result;
  });
}
// One minute trigger per user, only while there is work. The trigger's event
// ID is never used to look up a job. Each job has an absolute deadline and
// an immutable reviewed batch list. A missed tick is retried on the next one.
function mmDueList_() {
  const data=mmProps_().getProperties();
  return Object.keys(data).filter(k=>k.startsWith(MM2.JOB))
    .map(k=>JSON.parse(data[k]))
    .filter(j=>j.worker===21 && j.mode==='schedule' && j.state==='Scheduled')
    .sort((a,b)=>a.at-b.at || a.created-b.created);
}
function mmClocks_() {
  return ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===MM2.CLOCK);
}
function mmInstallClock_() {
  try {
    const existing=mmClocks_();
    if (!existing.length) {
      const t=ScriptApp.newTrigger(MM2.CLOCK).timeBased().everyMinutes(1).create();
      mmNeed_(t && t.getHandlerFunction()===MM2.CLOCK,'Google did not create the timer.');
    }
    existing.slice(1).forEach(t=>ScriptApp.deleteTrigger(t));
    mmProps_().deleteProperty(MM2.PROBLEM);
  } catch(e) {
    throw new Error('Could not activate scheduling. Check Apps Script permissions and your trigger limit. '+mmFail_(e));
  }
}
function mmIdleClock_() {
  if (!mmDueList_().length) mmClocks_().forEach(t=>ScriptApp.deleteTrigger(t));
}
function mmActivityData() {
  const props=mmProps_(), queued=mmDueList_();
  const result={jobs:mmList(), pending:queued.length, active:false, last:'',
    problem:props.getProperty(MM2.PROBLEM)||'', next:''};
  if (queued.length) {
    const j=queued[0], last=Number(props.getProperty(MM2.TICK)||0);
    result.next=j.time+' · '+j.zone;
    if (last>=j.created) result.last=mmTime_(new Date(last),j.zone)+' · '+j.zone;
    try { result.active=mmClocks_().length>0; }
    catch(e) { result.problem=mmFail_(e); }
  }
  return result;
}
function mmRepairScheduler() {
  return mmLocked_(()=>{
    const pending=mmDueList_();
    mmNeed_(pending.length,'No active schedules need a timer.');
    // Install the replacement first. A failure leaves the old timer untouched.
    const prior=mmClocks_();
    const timer=ScriptApp.newTrigger(MM2.CLOCK).timeBased().everyMinutes(1).create();
    mmNeed_(timer && timer.getHandlerFunction()===MM2.CLOCK,'Could not install the scheduler.');
    prior.forEach(t=>ScriptApp.deleteTrigger(t));
    mmProps_().deleteProperty(MM2.PROBLEM);
    mmProps_().deleteProperty(MM2.TICK);
    return true;
  });
}
function mmScheduledTick() {
  const started=Date.now();
  // Never use the active spreadsheet, an open dialog or an active selection here.
  // If another batch holds the lock, let the next minute's tick pick up the work.
  do {
    const lock=LockService.getScriptLock();
    if (!lock.tryLock(1500)) return;
    try {
      const props=mmProps_();
      const jobs=mmDueList_();
      if (!jobs.length) { mmIdleClock_(); return; }
      const now=Date.now();
      props.setProperty(MM2.TICK,String(now));
      const job=jobs[0];
      if (!Number.isFinite(job.at)) throw new Error('Invalid scheduled time. Cancel and schedule again.');
      if (job.at>now) return;
      mmStep_(job);
      props.deleteProperty(MM2.PROBLEM);
      if (!mmDueList_().length) { mmIdleClock_(); return; }
    } catch(e) {
      mmProps_().setProperty(MM2.PROBLEM,mmFail_(e));
      throw e;
    } finally {
      try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
    }
  } while (Date.now()-started<40000);
}
// A legacy v2.0 one-time trigger must never revive an old, possibly overdue job.
// Previous schedules can be cancelled from Activity, then reviewed and rebooked.
function mmClock_() { return; }

// ---------- Google Sheets dialog (included for a one-file install) ----------
function mmHtml_() {
  return String.raw`<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
:root{--ink:#20213c;--muted:#64677f;--line:#e1e3ef;--brand:#5441c8;--dark:#4231b0;--wash:#f1efff;--green:#097559;--radius:13px}
*{box-sizing:border-box}
body{margin:0;background:#fff;color:var(--ink);font:13px/1.45 "Segoe UI",Arial,sans-serif;-webkit-font-smoothing:antialiased}
button,input,textarea,select{font:inherit;color:inherit;min-width:0}
button,a,input,select,textarea,summary{outline-offset:3px}
:focus-visible{outline:2px solid #8273e6}
button,select,summary,input[type=checkbox]{cursor:pointer}
button{background:white;border:1px solid var(--line);border-radius:9px;min-height:35px;display:inline-flex;gap:7px;align-items:center;justify-content:center;padding:0 12px;font-weight:600;white-space:nowrap;transition:background .15s}
button:hover:not(:disabled){background:#f3f4fb;border-color:#c7c8de}
button:disabled{opacity:.5;cursor:default}
a,.link{color:var(--brand);text-decoration:none;font-weight:600}
.link,.ghost{border:0;background:none;min-height:28px;padding:3px 5px}
a:hover,.link:hover{text-decoration:underline}
svg.i{height:17px;width:17px;flex:none;vertical-align:middle;stroke:currentColor;stroke-linecap:round;stroke-linejoin:round;fill:none;stroke-width:1.8}
.icon{width:34px;padding:0;flex:none}
.primary{color:#fff;background:var(--brand);border:1px solid var(--brand);padding:0 18px;box-shadow:0 2px 4px #46319721}
.primary:hover:not(:disabled){background:var(--dark);border-color:var(--dark)}
.warn{color:#a53724}
h1,h2,h3,p{margin:0}
h1{font-size:18px;letter-spacing:-.55px;line-height:1.25}
h2{font-size:16px;letter-spacing:-.3px}
h3{font-size:14px;letter-spacing:-.15px}
b,strong,h1,h2,h3{font-weight:650}
.muted,small{font-size:12px;color:var(--muted)}
.tiny{font-size:11px}
.flex,.between,.row{display:flex;align-items:center;gap:8px;min-width:0}
.between{justify-content:space-between}
.flex>*{min-width:0}
.stack{display:grid;gap:10px;align-content:start;min-width:0}
.wrap{flex-wrap:wrap}
.ellip{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.grow{flex:1;min-width:0}
[hidden]{display:none!important}
#app{height:100vh;min-height:430px;display:flex;flex-direction:column;overflow:hidden}
header,footer{display:flex;align-items:center;justify-content:space-between;gap:12px;flex:none;padding:0 22px}
header{height:46px;padding:0 16px;border-bottom:1px solid var(--line)}
.logo{width:27px;height:27px;display:grid;place-items:center;flex:none;border-radius:8px;background:linear-gradient(135deg,#7866ed,#4734b8);box-shadow:inset 0 0 0 1px #3c2f9617}
.logo svg{width:20px}
.brand{gap:13px;align-self:stretch}
.version{align-self:center;background:#efedfb;border-radius:6px;padding:2px 6px;font-weight:700;color:#5b48bf;font-size:10px;letter-spacing:.3px}
nav{display:flex;align-self:stretch;gap:18px}
nav button{padding:0 2px;background:none!important;border:0;border-bottom:3px solid transparent;border-radius:0;color:var(--muted);font-weight:600}
nav button.active{color:var(--brand);border-color:var(--brand)}
#quota{min-height:30px;border:0;background:#eef8f4;color:#176853;display:flex;gap:6px;align-items:center;padding:5px 10px;border-radius:20px;font-size:12px;font-weight:600}
#quota svg{width:15px;height:15px}
#new{display:grid;grid-template-columns:37% minmax(0,1fr);min-height:0;flex:1}
.left,.right,.page{overflow:auto;min-height:0;scrollbar-width:thin;scrollbar-color:#d2d4e5 transparent}
.left{padding:16px 21px;border-right:1px solid var(--line)}
.block{display:grid;grid-template-columns:minmax(0,1fr);gap:9px;padding:0 0 14px}
.block+.block{border-top:1px solid #ebebf2;padding-top:14px}
.step{display:inline-grid;place-items:center;height:21px;width:21px;border-radius:7px;color:var(--brand);background:var(--wash);font-size:12px;font-weight:700}
#tabName{max-width:45%;color:#65667c;font-size:12px}
.seg{background:#f1f2f8;border:1px solid #e8e9f2;padding:3px;display:flex;gap:3px;border-radius:10px}
.seg button{flex:1;min-height:30px;font-size:12px;padding:0 6px;font-weight:600;border:1px solid transparent;min-width:0;color:#60647b;background:transparent;gap:5px}
.seg button svg{width:15px;height:15px}
.seg button.active{background:white;color:var(--brand);border-color:#e1dff2;box-shadow:0 1px 3px #2229440d}
.seg button:disabled{opacity:.45}
input:not([type=checkbox]),select,textarea{display:block;font-size:13px;border:1px solid #dcdfea;background:#fff;border-radius:8px;padding:7px 9px;width:100%;min-height:35px}
input[type=checkbox]{margin:0;accent-color:var(--brand);height:15px;width:15px;flex:none}
textarea{resize:vertical;min-height:95px}
label{color:#464964;font-weight:500;font-size:12px}
label.flex{align-items:center;gap:7px;cursor:pointer}
summary{color:var(--brand);font-weight:600;font-size:12px}
details[open] summary{margin-bottom:9px}
#advanced{padding-bottom:6px}
.hint{font-size:12px;line-height:1.5;color:var(--muted)}
#whenBox,.form{display:grid;grid-template-columns:minmax(0,1fr);gap:7px}
#example{font-size:12px}
.right{background:#f6f7fc;padding:10px 12px;display:flex;flex-direction:column;gap:9px;min-width:0;overflow:hidden}
.stats{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:7px;flex:none}
.stat{height:39px;border-radius:11px;border:1px solid #e3e5f0;gap:7px;padding:4px 8px;justify-content:center;background:white}
.stat:disabled{opacity:1}
.stat i{display:grid;place-items:center;border-radius:7px;width:23px;height:23px;flex:none;font-style:normal;background:#e6f7f0;color:#078565}
.stat:nth-child(2) i{color:#ad5709;background:#fff2de}
.stat:nth-child(3) i{color:#677089;background:#eef0f8}
.stat i svg{width:15px;height:15px}
.stat div{display:flex;align-items:center;gap:6px}
.stat strong{display:block;font-size:16px;line-height:1.1;letter-spacing:-.4px;font-variant-numeric:tabular-nums}
.stat span{font-weight:500;color:var(--muted);font-size:11.5px}
.paper{min-height:0;flex:1 1 0;border:1px solid #e0e2ee;background:#fff;border-radius:15px;box-shadow:0 3px 9px #28254605;display:flex;flex-direction:column;overflow:hidden}
.paperTop{padding:6px 12px;border-bottom:1px solid #edeef5;min-height:42px;flex:none}
.pager{display:flex;align-items:center;gap:7px}
.pager button{min-height:27px;width:27px;border-radius:7px}
#position{font-size:12px;font-variant-numeric:tabular-nums;min-width:43px;text-align:center}
.empty{margin:auto;text-align:center;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:8px;padding:14px 22px;max-width:395px;overflow:auto}
.empty p{font-size:13px;line-height:1.6;color:var(--muted);overflow-wrap:anywhere}
.illustration{width:158px;height:102px;flex-shrink:1;min-height:44px;margin-bottom:4px}
#refresh{min-height:30px;font-size:12px;padding:0 8px;color:var(--brand);border-radius:8px;gap:5px}
#refresh svg{width:15px;height:15px}
#refresh:hover:not(:disabled),#refresh:focus-visible{background:#f3f1ff;border-color:#cfc9f7}
#refresh[aria-busy="true"] svg{animation:spin .9s linear infinite}
@media(prefers-reduced-motion:reduce){#refresh[aria-busy="true"] svg{animation:none}}
#mail{flex:1 1 0;min-height:0;display:block;padding:0;overflow:hidden}
#bodyView,#largeBody{display:block;width:100%;height:100%;border:0;padding:0;margin:0;min-height:0}
#dialog.mailZoom{width:min(960px,98vw);height:96vh;max-height:96vh}
#dialog.mailZoom #content{display:block;flex:1;min-height:0;padding:0;overflow:hidden}
#dialog.mailZoom .dTop,#dialog.mailZoom .dBottom{padding:8px 14px}
#whenBox{padding:9px 10px;border:1px solid #e1ddff;border-radius:10px;background:#f8f7ff}
#whenBox .link{font-size:12px}
#whenBox input{font-variant-numeric:tabular-nums}
#expand{width:auto;font-size:11px;padding:2px 4px;min-height:25px}
#clockStatus{white-space:pre-line}
.tag{background:#f2f3f9;color:#505371;padding:4px 8px;border-radius:6px;font-size:11px;white-space:normal;overflow-wrap:anywhere;max-width:100%}
footer{min-height:65px;border-top:1px solid var(--line);background:white}
footer button{min-height:38px}
.heart{color:#db5675}
#note{padding:8px 22px;font-size:12px;background:#fff5e5;color:#873b15;max-height:95px;overflow:auto;overflow-wrap:anywhere}
#note.ok{background:#e7f9f2;color:#00654a}
.page{padding:22px 30px;flex:1;background:#f7f8fc}
.page>.stack{max-width:790px;margin:auto;gap:14px}
.box{background:#fff;border:1px solid var(--line);border-radius:var(--radius);padding:17px 20px;overflow-wrap:anywhere}
.box p{line-height:1.65;color:#555b76}
ol{margin:0;padding-left:20px}
li{margin:6px 0}
code{background:var(--wash);color:var(--dark);padding:1px 5px;border-radius:4px;font-size:12px}
dialog{border:1px solid var(--line);padding:0;border-radius:17px;width:min(500px,94%);max-height:94%;color:var(--ink);box-shadow:0 18px 90px #17103b35}
dialog::backdrop{background:#16152c55;backdrop-filter:blur(2px)}
dialog[open]{display:flex;flex-direction:column}
.dTop,.dBottom{padding:14px 20px;flex:none}
.dTop{border-bottom:1px solid var(--line)}
.dBottom{display:flex;justify-content:flex-end;gap:8px;border-top:1px solid var(--line)}
#content{overflow:auto;min-height:0;overflow-wrap:anywhere;padding:18px 20px}
#content p{line-height:1.55}
.notice{padding:11px 13px;background:#f4f2ff;border-radius:10px;line-height:1.55;color:#423482;font-size:12px}
.amber{background:#fff4dd;color:#844408}
.item{border-bottom:1px solid #eaebf3;text-align:left;display:flex;width:100%;gap:12px;padding:10px 3px;align-items:flex-start;overflow-wrap:anywhere;font-weight:400;white-space:normal;border-radius:0}
button.item{border-width:0 0 1px;justify-content:flex-start}
.item:last-child{border-bottom:0}
.item small{display:block;margin-top:3px}
.status{display:inline-block;border-radius:7px;padding:3px 8px;background:var(--wash);color:var(--brand);font-size:12px;font-weight:600}
.good{color:var(--green);background:#e9f7f2}
hr{border:0;border-top:1px solid var(--line);width:100%;margin:4px 0}
progress{width:100%;height:10px;accent-color:var(--brand)}
.spinner{width:18px;height:18px;border:2px solid #e2def9;border-top-color:var(--brand);border-radius:50%;animation:spin .85s linear infinite}
@keyframes spin{to{transform:rotate(360deg)}}
@media(max-width:800px){
header,footer{padding:0 12px;gap:7px}.left{padding:14px}#new{grid-template-columns:43% minmax(0,1fr)}.version,#credit{display:none}nav{gap:10px}.seg button{padding:0 4px}.seg button svg{display:none}}
@media(max-width:650px){
#new{display:block;overflow:auto}.left{overflow:visible}.stat i,.logo,.hideSmall{display:none}#quota{font-size:10px;padding:4px 6px}#quota svg{display:none}header{padding:0 8px;height:44px;gap:4px}header .flex{gap:4px}header button{font-size:12px}#refresh span:last-child{display:none}.page{padding:14px}.stat{justify-content:center;text-align:center}.block{padding-bottom:10px}.block+.block{padding-top:10px}nav{gap:6px}footer{min-height:57px}footer button{padding:0 8px}.primary{padding:0 11px}.paperTop{padding:6px 8px}.empty{padding:14px}.page .box{padding:14px}h1{font-size:16px}.page .between{flex-wrap:wrap}}
#advanced{border:1px solid transparent;border-radius:11px;padding:0 0 6px;scroll-margin-block:12px}
#advanced[open]{background:#f7f6ff;border-color:#e5e1fb;padding:0 11px 12px}
#advanced summary{padding:7px 2px;line-height:1.5;cursor:pointer}
#advanced[open] summary{margin-bottom:3px}
#announcement{padding:6px 20px;font-size:12px;background:#f1efff;color:#49398f;max-height:78px;flex:none;overflow:auto;overflow-wrap:anywhere}
#announcement .icon{min-height:24px;width:25px}
#projectLinks{gap:13px;font-size:12px;flex:none}
#credit{white-space:nowrap}
.github{display:inline-flex;gap:4px;align-items:center;white-space:nowrap;color:#474965}
.github:hover{color:var(--brand)}
.github .i{width:15px;height:15px;color:#a16406;fill:#fff2c0}
#updates{font-size:12px;min-height:28px;padding:3px}
#updates.available{background:#e6f7ef;color:#11664b;padding:3px 9px;border-radius:20px}
#projectTip,#releaseText{overflow-wrap:anywhere}
@media(max-width:890px){#credit{display:none}#projectLinks{gap:9px}}
@media(max-width:650px){
 footer{flex-wrap:wrap;gap:4px;padding:7px 12px;justify-content:center}
 #projectLinks{width:100%;justify-content:space-between}
 #credit{display:inline;font-size:11px}
 #controls{justify-content:center;flex:1 0 100%}
 #updates{font-size:11px}
}
@media(max-width:430px){#credit{display:none}#projectLinks{justify-content:space-around}}
@media(max-width:390px){#quota{max-width:96px}#quotaValue{overflow:hidden;text-overflow:ellipsis}header .icon{width:26px}nav{gap:4px}}
@media(max-width:760px){.right .stat i{display:none}.right .stat{padding:3px}.right .stat div{gap:4px}}
@media(max-width:650px){#new .right{height:80vh;min-height:420px}.paperTop h3{font-size:12px}.paperTop .pager{gap:4px}.paperTop h3 svg{display:none}}
@media(max-width:410px){.paperTop{flex-wrap:wrap;gap:4px}.paperTop .pager{margin-left:auto}.right .stat div{flex-direction:column;gap:1px}.stat span{font-size:10px}}
</style>
</head>
<body data-start="new">
<div id="app">
<header>
  <div class="brand flex"><div class="logo" aria-hidden="true"><svg viewBox="0 0 32 32" fill="none"><path d="M3 13 29 4 20 29l-5-10z" fill="white"/><path d="m15 19 14-15L11 16.8l1.3 10L16 21" fill="#b9afff"/></svg></div>
   <nav aria-label="Pages"><button data-page="new" class="active">New merge</button><button data-page="activity">Activity</button></nav>
   <span class="version" id="versionLabel">2.2.2</span>
  </div>
  <div class="flex">
   <button id="quota" title="Current sending estimate. Click for details."><span data-i="meter"></span><span id="quotaValue">Checking</span></button>
   <button id="refresh" title="Reload sheet, Gmail drafts, quota and preview" aria-label="Reload Mail Merge"><span data-i="refresh"></span><span id="reloadLabel">Reload</span></button>
   <button data-page="help" title="How to use" aria-label="How to use" class="ghost icon" data-i="help"></button></div>
</header>
<div id="announcement" class="between" hidden><div><strong>Manish Kumar</strong> · <span id="announcementText"></span></div><button id="dismissNews" class="icon ghost" data-i="close" aria-label="Dismiss announcement"></button></div>
<div id="note" role="status" hidden></div>
<main id="new">
 <section class="left" id="settings" aria-label="Merge settings">
  <div class="block">
   <div class="between"><h3 class="flex"><span class="step">1</span>Recipients</h3><span class="ellip" id="tabName"></span></div>
   <div class="seg" id="scope" aria-label="Rows to include"><button data-value="selected" id="selected">Selected</button><button data-value="all" id="all">All rows</button></div>
   <div class="flex"><label for="email" style="min-width:85px">Email column</label><select id="email" class="grow"><option>Loading…</option></select></div>
  </div>
  <div class="block">
   <h3 class="flex"><span class="step">2</span>Message</h3>
   <div class="seg" id="source" aria-label="Message source"><button data-value="gmail" class="active"><span data-i="mail"></span>Gmail draft</button><button data-value="write"><span data-i="edit"></span>Write here</button></div>
   <div id="gmail" class="form">
    <input type="search" id="draftSearch" placeholder="Find a draft by subject" aria-label="Search drafts" hidden>
    <select id="draft" aria-label="Gmail draft"><option value="">Loading Gmail drafts…</option></select>
    <div class="hint" id="draftHint">Use {{NAME}} in your draft to add a personal touch.</div>
   </div>
   <div id="write" class="form" hidden>
    <input id="subject" aria-label="Subject" placeholder="Subject" maxlength="250">
    <textarea id="body" aria-label="Message" rows="4" placeholder="Hi {{NAME}},&#10;&#10;Write your message here…" maxlength="12000"></textarea>
    <div class="flex"><select id="tags" class="grow" aria-label="Insert a field"></select><button class="link" id="example">Example</button></div>
   </div>
   <label class="flex" id="subjectLine" hidden><input type="checkbox" id="rowSubject">Use SUBJECT when filled in</label>
  </div>
  <div class="block">
   <h3 class="flex"><span class="step">3</span>Delivery</h3>
   <div class="seg" id="action" aria-label="Delivery method"><button data-value="send" class="active">Send now</button><button data-value="schedule">Schedule</button><button data-value="draft">Create drafts</button></div>
   <div id="whenBox" hidden><label for="when">Send date and time</label><input id="when" type="datetime-local" step="60" required>
    <div class="between"><button id="five" class="link">In 5 minutes</button><button id="tomorrow" class="link">Tomorrow 09:30</button></div>
    <div class="hint" id="timezone"></div></div>
  </div>
  <details id="advanced">
   <summary>Sender &amp; copy options</summary>
   <div class="form">
    <input id="sender" aria-label="Sender display name" placeholder="Sender name (optional)" maxlength="100">
    <label class="flex" id="draftCcLine"><input id="draftCc" type="checkbox" checked>Copy the Gmail draft’s Cc</label>
    <label class="flex" id="ccLine" hidden><input id="rowCc" type="checkbox">Add Cc from the CC column</label>
    <label class="flex" id="bccLine" hidden><input id="rowBcc" type="checkbox">Add Bcc from the BCC column</label>
    <p class="hint">Draft Cc is on by default. Sheet copies are optional.</p>
   </div>
  </details>
 </section>
 <section class="right" aria-label="Preview and row checks">
  <div class="stats">
   <button class="stat" data-list="ready"><i data-i="check"></i><div><strong id="ready">–</strong><span>Ready</span></div></button>
   <button class="stat" data-list="issues"><i data-i="alert"></i><div><strong id="issues">–</strong><span>Needs a fix</span></div></button>
   <button class="stat" data-list="skipped"><i data-i="skip"></i><div><strong id="skipped">–</strong><span>Skipped</span></div></button>
  </div>
  <article class="paper">
   <div class="paperTop between"><h3 class="flex"><span data-i="mail"></span>Email preview</h3><div class="pager"><button class="link" id="expand" disabled>Expand</button><button class="icon" id="prev" data-i="prev" aria-label="Previous email" disabled></button><span id="position">– / –</span><button class="icon" id="next" data-i="next" aria-label="Next email" disabled></button></div></div>
   <div class="empty" id="empty">
    <svg class="illustration" viewBox="0 0 180 116" fill="none" aria-hidden="true">
      <path d="M26 78C11 41 48 12 92 15c45 1 78 14 67 51-12 40-111 57-133 12" fill="#f3f1fe"/>
      <path d="M13 87c21-2 24-31 9-27-10 4 3 20 26 2M127 30c17 3 27-10 39-17" stroke="#a99deb" stroke-width="1.5" stroke-dasharray="3 4" stroke-linecap="round"/>
      <path d="M49 53 89 23l43 30v42H49z" fill="#7361d6" stroke="#5542bb" stroke-width="1.5" stroke-linejoin="round"/>
      <rect x="62" y="26" width="57" height="59" rx="5" fill="white" stroke="#a696f3" stroke-width="1.6"/>
      <path d="M74 40h23M74 49h34M74 57h21" stroke="#b8aff0" stroke-width="3.5" stroke-linecap="round"/>
      <path d="m49 53 42 26 41-26v38a6 6 0 0 1-6 6H55a6 6 0 0 1-6-6z" fill="#bbaffb" stroke="#6150c8" stroke-width="1.5" stroke-linejoin="round"/>
      <path d="M51 95 86 70a8 8 0 0 1 9 0l35 25" fill="#d2caff" stroke="#6150c8" stroke-width="1.5"/>
      <circle cx="128" cy="79" r="14" fill="#129c7a" stroke="white" stroke-width="3"/><path d="m122 79 4 4 8-9" stroke="white" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>
      <path d="M37 17v12m-6-6h12m101 15v9m-4.5-4.5h9" stroke="#997de6" stroke-width="2.5" stroke-linecap="round"/>
    </svg>
    <h2 id="emptyTitle">Choose your message</h2><p id="emptyText">Pick a Gmail draft or write here to see how each email will look.</p>
   </div>
   <div id="mail" hidden>
    <iframe id="bodyView" title="Email preview with recipients and attachments" sandbox="" referrerpolicy="no-referrer"></iframe>
   </div>
  </article>
 </section>
</main>
<section id="activity" class="page" hidden>
 <div class="stack">
  <h2>Schedules &amp; activity</h2>
  <p class="muted">Your active jobs and last 15 results in this spreadsheet. Times use the spreadsheet time zone.</p>
  <div id="clockBox" hidden class="box stack"><h3>Background scheduler</h3><p id="clockStatus"></p><div><button id="repair">Restart scheduler</button></div></div>
  <div id="jobs" class="stack"></div>
 </div>
</section>
<section id="help" class="page" hidden>
 <div class="stack">
  <div class="between wrap"><h2>Your first mail merge</h2><button id="helpUpdates">Updates &amp; support</button></div>
  <div id="projectTipBox" class="notice" hidden><b>Tip from Manish Kumar</b><p id="projectTip"></p></div>
  <div class="box stack">
   <h3>1. Prepare your sheet</h3>
   <p>Put headings in row 1, for example <code>NAME</code>, <code>EMAIL</code> and <code>COMPANY</code>. Give each person their own row. If you want a different subject for some rows, add <code>SUBJECT</code>. Keep column names unique.</p>
   <p>To practise, close this window and choose <b>Mail Merge → Add practice tab</b>. Open Mail Merge again, choose <b>All rows → Write here → Example</b> and choose <b>Create drafts</b>. Replace the sample addresses before sending.</p>
  </div>
  <div class="box stack">
   <h3>2. Choose who gets an email</h3>
   <p>Select cells in the rows you need before opening this window. A single active cell counts as one selected row. <b>All rows includes hidden and filtered rows.</b> Multiple addresses in one cell share one email and can see each other. Use separate rows for private messages.</p>
   <h3>3. Personalise your message</h3>
   <p>Choose a saved Gmail draft for formatting, inline images, labels and attachments, or use <b>Write here</b> for plain text. Type <code>Hi {{NAME}},</code> in plain, uninterrupted text. Use the column heading inside the braces. Letter case does not matter. Fields work in the subject too. Missing values will be flagged.</p>
   <p>After editing a Gmail draft, save and close it, then click <b>Reload</b> at the top. This refreshes the sheet, drafts, quota and preview. The original draft is kept. To and Bcc from the draft are ignored. Every address in the draft’s Cc receives a copy by default. Untick the option under Sender &amp; copy options to disable it.</p>
   <h3>4. Review, test and confirm</h3>
   <p>Click a count to see its rows. Use the arrows to review each email. The preview uses the formatted email. Linked images load from their websites and need working links. The preview lists file names and sizes. Each email still includes the full attachments. Use Expand for a larger view. A test goes only to your account, with attachments and formatting, and leaves sheet tracking untouched. Each test uses quota.</p>
   <p><b>Create drafts</b> saves one Gmail draft per ready row. Send those drafts in Gmail. <b>Send now</b> sends directly. <b>Schedule</b> uses the sheet’s time zone and your Google account, even when Sheets is closed. A background timer checks for due emails every minute while jobs are pending. Google can run late. In Activity, click Reload to see the last check. You can restart a missing timer there.</p>
  </div>
  <div class="box stack">
   <h3>Check your email allowance</h3>
   <p>Click the green counter to see how many emails fit your current Google quota. Every To, Cc and Bcc uses a recipient slot. If 94 slots are left, one To and one Cc per email allow an estimated 47 emails.</p>
   <h3>Know what the sheet is telling you</h3>
   <p>Mail Merge adds <code>STATUS</code> and <code>DRAFT DATE</code> when needed. Use dedicated, editable columns without formulas. Any existing mark protects that row. A repeated To address skips the whole later row. For new campaigns use a new tab with fresh tracking columns.</p>
   <p>Keep the window open for immediate jobs and avoid editing or sorting while a job is active. In <b>Activity</b>, resume interrupted immediate jobs or cancel to release untouched rows. If Sending, Drafting, Check Gmail or an old error remains, check Gmail’s Sent and Drafts first. Clear both tracking cells only if you have confirmed it is safe to try again.</p>
   <p>Use a separate copy per junior. Give edit access only to trusted people. Anyone who can edit a bound script could change what a scheduled job does. Use only addresses you have permission to contact.</p>
  </div>
 </div>
</section>
<footer><div id="projectLinks" class="flex">
  <span class="muted" id="credit">Made with <span class="heart">♥</span> by <b>Manish Kumar</b></span>
  <a href="https://github.com/ManishAttry/Gsheet-MailMerge" target="_blank" rel="noopener noreferrer" class="github" title="Support Mail Merge by starring it on GitHub"><svg class="i" viewBox="0 0 24 24" aria-hidden="true"><path d="m12 2.7 2.92 5.89 6.51.95-4.72 4.58 1.12 6.47L12 17.54l-5.83 3.05 1.12-6.47L2.57 9.54l6.51-.95Z"/></svg><span>Star on GitHub</span></a>
  <button class="link" id="updates">Updates</button>
 </div>
 <div id="controls" class="flex"><button id="test" disabled><span data-i="test"></span>Send test to me</button><button id="review" class="primary" disabled>Review merge<span data-i="arrow"></span></button></div>
 <button id="return" hidden class="primary">Back to merge</button>
</footer>
</div>
<dialog id="dialog" aria-labelledby="dialogTitle"><div class="dTop between"><h2 id="dialogTitle"></h2><button class="icon ghost" id="close" data-i="close" aria-label="Close"></button></div><div id="content" class="stack"></div><div class="dBottom" id="buttons"></div></dialog>
<script>
'use strict';
const $=id=>document.getElementById(id);
const all=selector=>Array.from(document.querySelectorAll(selector));
const icons={
 meter:'M3 18a10 10 0 1 1 18 0H3Z M12 14l5-6',
 help:'M22 12a10 10 0 1 1-20 0 10 10 0 0 1 20 0 M9 9a3 3 0 1 1 4.2 2.7Q12 12.2 12 14 M12 17h.01',
 next:'m9 6 6 6-6 6',prev:'m15 6-6 6 6 6',arrow:'M4 12h16m-6-6 6 6-6 6',
 close:'M6 6l12 12M6 18 18 6',check:'M22 12a10 10 0 1 1-20 0 10 10 0 0 1 20 0 M7 12l3 3 7-7',
 alert:'M10 4 2 18q-1 2 2 2h16q3 0 2-2L14 4q-2-3-4 0 M12 9v4m0 3h.01',
 skip:'M5 5v14l11-7z M19 5v14',
 edit:'M13 5H5Q3 5 3 7v12q0 2 2 2h12q2 0 2-2v-8 M9 15l1-4L20 1l3 3-10 10z',
 refresh:'M20 11a8 8 0 1 0-2 7 M20 5v6h-6',
 mail:'M4 4h16q2 0 2 2v12q0 2-2 2H4q-2 0-2-2V6q0-2 2-2z M2 6l10 7 10-7',
 test:'M3 11 21 3l-7 18-3-7z M11 14 21 3'
};
all('[data-i]').forEach(e=>{
 e.innerHTML='<svg aria-hidden="true" class="i" viewBox="0 0 24 24"><path d="'+icons[e.dataset.i]+'"/></svg>';
});
const s={scope:'all',source:'gmail',action:'send',page:'new',info:null,items:[],result:null,
 config:null,index:0,generation:0,reloading:false,loadFailed:false,timer:0,busy:false,focus:'body',draftError:'',loaded:false};
const titles={ready:'Ready',issues:'Needs a fix',skipped:'Skipped'};
const actions={send:'Send now',schedule:'Schedule',draft:'Create drafts'};
const activeStates=['Running','Scheduled','Stopped'];
const esc=x=>String(x==null?'':x).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
const key=x=>x.trim().toUpperCase().replace(/\s+/g,' ');
const err=e=>String(e && e.message || e).replace(/^(Exception|Error|ScriptError):\s*/,'');
const txt=(id,x)=>{$(id).textContent=x;};
const show=(id,yes)=>{$(id).hidden=!yes;};
const count=(n,word)=>n+' '+word+(n===1?'':'s');
function call(name,...args){
 return new Promise((resolve,reject)=>{
   const run=google.script.run.withSuccessHandler(resolve).withFailureHandler(reject);
   run[name](...args);
 });
}
function notice(message,ok){
 txt('note',message||''); $('note').className=ok?'ok':''; show('note',!!message);
}
// Quota is reported by Google per recipient, including copies. A mixed list
// gets a count in sheet order rather than an invented universal mail limit.
function capacity(q,r) {
 const costs=r?r.ready.map(m=>m.cost):[];
 const first=costs[0] || (1+(r?r.draftCc.length:0));
 const mixed=costs.some(n=>n!==first);
 let fit=0, balance=q;
 for (const n of costs) { if(n>balance)break; balance-=n; fit++; }
 const total=Math.floor(q/first);
 const label=mixed ? fit+' of '+costs.length+' emails fit' : count(total,'email')+' left';
 return {first,mixed,fit,total,label};
}
function quota(n){
 if(s.info)s.info.quota=n;
 const a=capacity(n,s.result);
 txt('quotaValue',a.label);
 $('quota').title='Current sending estimate · '+n+' recipient slots. Click for details.';
}
function quotaDetails(){
 if(!s.info || s.reloading || s.loadFailed)return;
 const n=s.info.quota, r=s.result, a=capacity(n,r);
 const desc=a.mixed?'The number of addresses varies. The first '+a.fit+' ready emails fit in sheet order.':
  'Each email uses '+count(a.first,'recipient slot')+'. '+n+' ÷ '+a.first+' gives '+count(a.total,'whole email')+'.';
 const batch=r&&r.ready.length?'<div class="notice">'+count(r.ready.length,'email')+' in this merge · '+r.cost+' recipient slots needed, including '+r.copies+' copies.</div>':'';
 pop('Sending limit for this account',
  '<h2>'+esc(a.label)+'</h2><p>'+esc(s.info.user||'Your account')+' has <b>'+n+' recipient slots</b> left according to Google Apps Script.</p>'+
  '<p>'+esc(desc)+'</p>'+batch+
  '<p>Each To, Cc and Bcc address counts. One test uses one slot. Saving drafts does not send them. Scheduled jobs check again at send time.</p>'+
  '<p class="muted">This estimate uses the current account and message. Google limits vary by account and can change. Other Gmail limits may apply. With no ready rows, the estimate assumes one To plus any draft Cc shown.</p>');
 button('Close',dismiss);
 button('Refresh limit',async()=>{
  working('Checking Google','Reading your current sending allowance…');
  try{quota(await call('mmReadQuota'));buttons();quotaDetails();}catch(e){failure(e,false);}
 },'primary');
}
$('quota').onclick=quotaDetails;

// Keep email markup in an inert template and render it inside a script-free
// sandbox. Only image requests are enabled.
function mailImageSource(value,images){
 let src=String(value||'').trim();
 if(/^cid:/i.test(src)){
  const raw=src.slice(4);
  let id=raw;
  try{id=decodeURIComponent(id);}catch(e){}
  src=images.get(raw)||images.get(id.replace(/^<|>$/g,''))||'';
 }
 if(/^data:image\/(?:png|jpe?g|pjpeg|gif|webp|bmp|avif|svg\+xml|x-icon|apng|tiff?);base64,[a-z0-9+/=\s]+$/i.test(src))return src;
 if(src.startsWith('//'))src='https:'+src;
 if(!/^https?:\/\//i.test(src))return '';
 try{
  const u=new URL(src);
  if(u.username || u.password)return '';
  u.protocol='https:';
  return u.href;
 }catch(e){return '';}
}

function mailMarkup(html,images){
 const tpl=document.createElement('template');
 tpl.innerHTML=html;
 const tags=new Set('div span p br wbr b strong i em u strike del s sup sub ol ul li a font table thead tbody tfoot tr td th caption col colgroup blockquote img hr h1 h2 h3 h4 h5 h6 address center small big pre code mark ins kbd samp tt abbr q bdi bdo dl dt dd figure figcaption picture section header footer article main'.split(' '));
 const attrs=new Set('dir color face size align valign bgcolor border cellpadding cellspacing colspan rowspan width height alt title start type lang'.split(' '));
 tpl.content.querySelectorAll('*').forEach(el=>{
  const tag=el.localName;
  if(el.namespaceURI!=='http://www.w3.org/1999/xhtml'||!tags.has(tag)){el.remove();return;}
  const src=el.getAttribute('src')||el.getAttribute('data-src')||'';
  const style=el.getAttribute('style')||'';
  for(const a of Array.from(el.attributes))if(!attrs.has(a.name))el.removeAttribute(a.name);
  if(style && !/(url\s*\(|expression\s*\(|@import|behavior\s*:|javascript\s*:)/i.test(style)){
   el.setAttribute('style',style);
   for(const k of ['position','z-index','transform','pointer-events','animation','transition','max-height','overflow','overflow-x','overflow-y'])el.style.removeProperty(k);
  }
  if(tag==='img'){
   const url=mailImageSource(src,images);
   if(!el.getAttribute('alt'))el.setAttribute('alt','Image unavailable');
   el.setAttribute('referrerpolicy','no-referrer');
   if(url)el.setAttribute('src',url);
  }
 });
 return tpl.innerHTML;
}

function fileSize(bytes){
 if(bytes<1024)return bytes+' B';
 if(bytes<1048576)return Math.ceil(bytes/1024)+' KB';
 return (bytes/1048576).toFixed(1)+' MB';
}
function attachmentCards(files){
 if(!files.length)return '';
 return '<section class="attachments"><b>'+count(files.length,'attachment')+'</b><div class="cards">'+
  files.map(f=>'<div class="file"><strong>'+esc(f.name)+'</strong><small>'+fileSize(f.size)+'</small></div>').join('')+
  '</div></section>';
}

// The complete email shares a single scrollbar in both preview sizes.
function previewDocument(html,inline){
 const r=s.result, m=r.ready[s.index];
 const images=new Map((inline||[]).map(f=>[f.cid,f.src]));
 const recipients=[['To',m.to],['Cc',m.cc],['Bcc',m.bcc]].filter(a=>a[1]).map(a=>
  '<div class="addr"><span>'+a[0]+'</span><div>'+esc(a[1])+'</div></div>').join('');
 const css=[
  '*{box-sizing:border-box}html{background:white;overflow-wrap:anywhere;scrollbar-width:thin}',
  'body{margin:0;padding:16px 19px 24px;color:#222;font:small/1.5 Arial,sans-serif}',
  '.subject{margin:0 0 10px;color:#20213c;font:650 18px/1.35 "Segoe UI",Arial,sans-serif}',
  '.addr{display:grid;grid-template-columns:40px minmax(0,1fr);margin:4px 0;font-size:13px;color:#282b43}.addr span{color:#64677f}',
  '.message,.attachments{border-top:1px solid #e5e6ef;margin-top:15px;padding-top:15px}',
  '.message a{color:#1155cc;text-decoration:underline}.message img{max-width:100%!important;height:auto!important}',
  'table{max-width:100%}pre{white-space:pre-wrap}blockquote{margin:0 0 0 .8ex;border-left:1px solid #ccc;padding-left:1ex}',
  '.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(195px,100%),1fr));gap:8px;margin-top:9px}',
  '.file{min-width:0;padding:10px 12px;border:1px solid #e1e3ed;border-radius:9px;background:#f8f9fd;color:#293052}',
  '.file small{display:block;margin-top:3px;font-size:12px;color:#60647b}'
 ].join('');
 const head='<!doctype html><html><head><meta charset="utf-8"><meta name="referrer" content="no-referrer">'+
  '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data: https:; style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">'+
  '<style>'+css+'</style></head><body>';
 const doc=head+'<h1 class="subject">'+esc(m.subject)+'</h1>'+recipients+
  '<div class="message">'+mailMarkup(html,images)+'</div>'+attachmentCards(r.files)+'</body></html>';
 return doc;
}

$('expand').onclick=()=>{
 if(!s.result || !s.result.ready[s.index] || !$('bodyView').srcdoc)return;
 $('dialog').classList.add('mailZoom');
 pop('Email preview','<iframe id="largeBody" title="Full email preview" sandbox="" referrerpolicy="no-referrer"></iframe>');
 $('largeBody').srcdoc=$('bodyView').srcdoc;
 button('Done',dismiss,'primary');
};
$('dialog').addEventListener('close',()=>{
 if($('dialog').classList.contains('mailZoom')){
  $('dialog').classList.remove('mailZoom');
  $('content').replaceChildren();
 }
});

function sheetTime(date){
 const f=new Intl.DateTimeFormat('en-GB',{timeZone:s.info.zone,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',hourCycle:'h23'});
 const a={};f.formatToParts(date).forEach(p=>a[p.type]=p.value);
 return a.year+'-'+a.month+'-'+a.day+'T'+a.hour+':'+a.minute;
}
function showTime(){
 if(!s.info)return;
 let hint='Spreadsheet time · '+s.info.zone;
 try {
  const now=sheetTime(new Date());
  hint+=' · Now '+now.replace('T',' ');
  $('when').min=now;
  if($('when').value<=now)hint+=' · Choose a future time.';
 } catch(e){}
 txt('timezone',hint);
}
$('five').onclick=()=>{
 if(!s.info)return;
 try { $('when').value=sheetTime(new Date(Date.now()+5*60000));showTime();refresh(); }
 catch(e){notice('Enter the date and time in '+s.info.zone+'.');}
};
$('tomorrow').onclick=()=>{if(s.info){$('when').value=s.info.tomorrow;showTime();refresh();}};
function button(text,fn,style){
 const b=document.createElement('button');b.textContent=text;b.className=style||'';
 b.onclick=fn;$('buttons').appendChild(b);return b;
}
function dismiss(){if(!s.busy)$('dialog').close();}
function pop(title,html,locked){
 s.busy=!!locked;
 txt('dialogTitle',title);$('content').innerHTML=html;$('buttons').replaceChildren();
 show('close',!locked);
 if(!$('dialog').open)$('dialog').showModal();
 $('content').scrollTop=0;
}
$('dialog').oncancel=e=>{if(s.busy)e.preventDefault();};
$('close').onclick=dismiss;
function failure(e,reload){
 pop('Please check', '<p>'+esc(err(e))+'</p>'+(reload?'<p class="muted">If a job started, check Activity and your Gmail before trying again.</p>':''));
 button('Close',()=>{dismiss();if(reload)refresh();});
 if(reload)button('View activity',()=>{dismiss();page('activity');},'primary');
}
function working(title,detail){
 pop(title,'<div class="flex"><div class="spinner"></div><p>'+esc(detail)+'</p></div>',true);
}
function page(name){
 s.page=name;
 ['new','activity','help'].forEach(k=>show(k,k===name));
 all('[data-page]').forEach(b=>b.classList.toggle('active',b.dataset.page===name));
 show('controls',name==='new');show('return',name!=='new');
 notice('');
 if(name==='activity')listJobs();
 if(name==='new' && !s.reloading){
   if(!s.info || s.loadFailed)boot();
   else refresh();
 }
}
all('[data-page]').forEach(b=>b.onclick=()=>page(b.dataset.page));
$('return').onclick=()=>page('new');
// Keep scrolling inside the settings column, or inside the single panel on narrow screens.
function revealSenderOptions(){
 const panel=$('advanced');
 if(!panel.open || $('new').hidden)return;
 const left=$('settings');
 const scroller=getComputedStyle(left).overflowY==='visible' ? $('new') : left;
 const box=scroller.getBoundingClientRect(), section=panel.getBoundingClientRect();
 if(section.bottom<=box.bottom-10 && section.top>=box.top+8)return;
 const limit=Math.max(0,scroller.scrollHeight-scroller.clientHeight);
 const target=Math.min(limit,Math.max(0,scroller.scrollTop+section.top-box.top-12));
 if(Math.abs(target-scroller.scrollTop)<1)return;
 const smooth=!window.matchMedia('(prefers-reduced-motion: reduce)').matches;
 scroller.scrollTo({top:target,behavior:smooth?'smooth':'auto'});
}
$('advanced').addEventListener('toggle',()=>{
 if($('advanced').open)requestAnimationFrame(()=>requestAnimationFrame(revealSenderOptions));
});

// GitHub update checks are limited to public JSON. No access token, recipient,
// sheet, message or account fields are passed. No remote code is evaluated.
// Never call the updater from a mail job, a spreadsheet trigger or onOpen.
const installedVersion='2.2.2';
txt('versionLabel','v'+installedVersion.replace(/\.0$/,''));
const projectDemo=null;
const defaultWelcome={welcomeTitle:'Choose your message',welcomeText:'Pick a Gmail draft or write here to preview personalised emails.'};
const projectState={data:null,busy:false,error:'',checked:''};
function versionParts(value) {
 if(typeof value!=='string')return null;
 const match=value.trim().match(/^v?(\d{1,5})\.(\d{1,5})(?:\.(\d{1,5}))?$/i);
 return match ? [Number(match[1]),Number(match[2]),Number(match[3]||0)] : null;
}
function hasNewerVersion(value){
 const a=versionParts(value),b=versionParts(installedVersion);
 if(!a || !b)return false;
 for(let i=0;i<3;i++)if(a[i]!==b[i])return a[i]>b[i];
 return false;
}
function projectInfo(raw){
 if(!raw || Array.isArray(raw) || !versionParts(raw.latestVersion))throw new Error('Invalid version');
 function plain(name,max){
  return typeof raw[name]==='string'?raw[name].replace(/[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/g,' ').trim().slice(0,max):'';
 }
 return {
  latestVersion:versionParts(raw.latestVersion).join('.'),
  releaseNotes:plain('releaseNotes',450),announcement:plain('announcement',160),
  welcomeTitle:plain('welcomeTitle',48)||defaultWelcome.welcomeTitle,
  welcomeText:plain('welcomeText',175)||defaultWelcome.welcomeText,helpTip:plain('helpTip',250)
 };
}
async function getProjectInfo(force){
 if(projectDemo)return projectInfo(projectDemo);
 const direct='https://raw.githubusercontent.com/ManishAttry/Gsheet-MailMerge/main/updates.json';
 const api='https://api.github.com/repos/ManishAttry/Gsheet-MailMerge/contents/updates.json?ref=main';
 // A manual refresh prefers the contents API in case the raw file is cached.
 for(const url of (force?[api,direct]:[direct,api])){
  const ctrl=new AbortController();
  const timer=setTimeout(()=>ctrl.abort(),4500);
  try {
   const res=await fetch(url,{method:'GET',mode:'cors',credentials:'omit',
    referrerPolicy:'no-referrer',redirect:'error',cache:'no-store',signal:ctrl.signal,
    headers:{Accept:url===api?'application/vnd.github.raw+json':'*/*'}});
   if(!res.ok || Number(res.headers.get('Content-Length'))>12000)continue;
   const text=await res.text();
   if(text.length>12000)continue;
   return projectInfo(JSON.parse(text.replace(/^\uFEFF/,'')));
  }catch(e){ /* Optional source. Keep all local features available. */ }
  finally{clearTimeout(timer);}
 }
 throw new Error('Cannot read the project updates file.');
}
function showWelcome(){
 const copy=projectState.data||defaultWelcome;
 empty(copy.welcomeTitle,copy.welcomeText);s.showingWelcome=true;
}
function projectDisplay(){
 const d=projectState.data, newer=!!(d&&hasNewerVersion(d.latestVersion));
 txt('updates',newer?'Update · '+d.latestVersion:'Updates');
 $('updates').classList.toggle('available',newer);
 $('updates').title=newer?'A newer version is available':'Check for updates';
 txt('announcementText',d?d.announcement:'');
 show('announcement',!!(d && d.announcement && projectState.dismissed!==d.announcement));
 txt('projectTip',d?d.helpTip:'');
 show('projectTipBox',!!(d&&d.helpTip));
 if(s.showingWelcome && !$('empty').hidden)showWelcome();
 if($('advanced').open)requestAnimationFrame(revealSenderOptions);
 if(!$('projectStatus'))return;
 let status=projectState.error;
 if(projectState.busy)status='Checking GitHub…';
 else if(projectDemo)status='Offline demo · Sample release information only.';
 else if(!status && d){
  status=newer?'Version '+d.latestVersion+' is available.':
    d.latestVersion===installedVersion?'You have the latest version.':'Your installed version is newer than the published version.';
  status+=' Checked at '+projectState.checked+'.';
 }
 txt('projectStatus',status||'Click Check now to refresh.');
 txt('releaseText',d&&d.releaseNotes ? 'Version '+d.latestVersion+' · '+d.releaseNotes:'');
 show('releaseText',!!(d && d.releaseNotes));
 if($('checkNow'))$('checkNow').disabled=projectState.busy;
}
async function checkProject(force){
 if(projectState.busy)return;
 projectState.busy=true;
 projectDisplay();
 try{
  projectState.data=await getProjectInfo(force);
  projectState.error='';
  projectState.checked=new Date().toLocaleTimeString([], {hour:'2-digit',minute:'2-digit'});
 }catch(e){
  projectState.error='Could not check GitHub. You can still use Mail Merge. Try again later or open the project.';
 }finally{projectState.busy=false;projectDisplay();}
}
function updatesPanel(){
 pop('Updates & support',
  '<div class="between"><b>Mail Merge · Manish Kumar</b><span class="status">Installed v'+installedVersion+'</span></div>'+
  '<p class="notice" id="projectStatus" role="status"></p><p id="releaseText" hidden></p>'+
  '<p>To install a newer version, let active jobs finish first. Open the code on GitHub, copy it and replace the previous Mail Merge code in Extensions → Apps Script. Save and reload the Sheet.</p>'+
  '<div class="flex wrap"><a target="_blank" rel="noopener noreferrer" href="https://github.com/ManishAttry/Gsheet-MailMerge/blob/main/mailmerge.gs">View latest code ↗</a> · '+
  '<a target="_blank" rel="noopener noreferrer" href="https://github.com/ManishAttry/Gsheet-MailMerge">Star on GitHub ↗</a></div>'+
  '<p class="muted">Opening this window checks a public GitHub file for version news and display text. Your contacts, email content and sheet data stay out of that request. Code changes require your approval and manual installation.</p>');
 button('Close',dismiss);
 const check=button('Check now',()=>checkProject(true),'primary');
 check.id='checkNow';
 projectDisplay();
}
$('updates').onclick=updatesPanel;
$('helpUpdates').onclick=updatesPanel;
$('dismissNews').onclick=()=>{show('announcement',false);projectState.dismissed=projectState.data?projectState.data.announcement:'';};

function choose(id,value){
 s[id]=value;
 all('#'+id+' button').forEach(b=>{
   const on=b.dataset.value===value;
   b.classList.toggle('active',on);b.setAttribute('aria-pressed',String(on));
 });
 show('gmail',s.source==='gmail');show('write',s.source==='write');
 show('draftCcLine',s.source==='gmail');
 show('whenBox',s.action==='schedule');
 if(id==='action' && value==='schedule')showTime();
 if(id==='action' && value==='schedule')setTimeout(()=>$('whenBox').scrollIntoView({block:'nearest'}),30);
}
['scope','source','action'].forEach(id=>{
 all('#'+id+' button').forEach(b=>b.onclick=()=>{
  choose(id,b.dataset.value);
  if(id==='source' && s.source==='gmail'&&!s.loaded && s.info)return boot();
  refresh();
 });
});
// Invalidate any old preview before reading the sheet and draft list in parallel.
// A reload must never silently expand a selection to the entire sheet.
async function boot(manual=false){
 if(s.reloading || s.busy)return;
 const previous=s.info, column=$('email').value, draft=$('draft').value;
 s.reloading=true;
 $('refresh').disabled=true;
 $('refresh').setAttribute('aria-busy','true');txt('reloadLabel','Reloading…');
 $('settings').inert=true;$('quota').disabled=true;
 clearTimeout(s.timer);++s.generation;
 s.result=null;s.config=null;s.index=0;buttons();
 txt('position','– / –');Object.keys(titles).forEach(k=>txt(k,'–'));
 notice('');empty(manual?'Reloading…':'Opening your sheet','Reading the sheet and Gmail drafts…');
 if(manual)checkProject(false);
 try{
  const [d,feed]=await Promise.all([
   call('mmBoot'),
   call('mmDraftList').catch(e=>({items:[],error:err(e)})),
   manual && s.page==='activity'?listJobs():null
  ]);
  const same=previous && previous.sheet===d.sheet;
  s.info=d;
  txt('tabName',d.name);$('tabName').title=d.name;
  quota(d.quota);txt('selected','Selected · '+d.selected);txt('all','All rows · '+d.rows);
  $('selected').disabled=d.selected===0;
  choose('scope',previous?s.scope:(d.selected?'selected':'all'));
  choose('source',s.source);
  $('email').replaceChildren(new Option('Choose column',''));
  $('tags').replaceChildren(new Option('+ Insert a field',''));
  d.fields.forEach(f=>{$('email').add(new Option(f,f));$('tags').add(new Option('{{'+f+'}}',f));});
  const email=previous?d.fields.find(f=>key(f)===key(column)):
   d.fields.find(f=>key(f)==='EMAIL') || d.fields.find(f=>/^(EMAIL ADDRESS|E-MAIL|E-MAIL ADDRESS|EMAIL ID|RECIPIENT|TO)$/.test(key(f)));
  if(email)$('email').value=email;
  const cols=d.fields.map(key);
  show('subjectLine',cols.includes('SUBJECT'));
  $('rowSubject').checked=cols.includes('SUBJECT') && (same?$('rowSubject').checked:!previous);
  show('ccLine',cols.includes('CC'));show('bccLine',cols.includes('BCC'));
  if(!same || !cols.includes('CC'))$('rowCc').checked=false;
  if(!same || !cols.includes('BCC'))$('rowBcc').checked=false;
  if(!previous)$('when').value=d.tomorrow;
  showTime();
  $('test').title=d.user?'Only to '+d.user:'Your email address is unavailable';
  s.items=feed.items;s.loaded=!feed.error;
  const found=s.items.find(m=>m.id===draft);
  s.draftError=feed.error?'Gmail could not load. '+feed.error:
   draft && !found?'Draft unavailable. Choose another draft or click Reload.':
   feed.unavailable?count(feed.unavailable,'draft')+' unavailable. Click Reload to try again.':'';
  const query=$('draftSearch').value.trim().toLowerCase();
  if(s.items.length<=8 || (found && !found.subject.toLowerCase().includes(query)))$('draftSearch').value='';
  show('draftSearch',s.items.length>8);renderDrafts();
  if(found)$('draft').value=found.id;
  s.loadFailed=false;
 }catch(e){
  s.loadFailed=true;
  empty('Could not open this tab',err(e));
  notice('Check access and row 1, then click Reload.');
 }finally{
  s.reloading=false;$('settings').inert=false;
  $('refresh').disabled=false;$('refresh').setAttribute('aria-busy','false');txt('reloadLabel','Reload');
  $('quota').disabled=s.loadFailed;
 }
 if(!s.loadFailed && s.page==='new')refresh();
}
function renderDrafts(){
 const q=$('draftSearch').value.trim().toLowerCase();
 const items=s.items.filter(m=>m.subject.toLowerCase().includes(q));
 $('draft').replaceChildren(new Option(items.length?'Choose a Gmail draft':q?'No matches':'No drafts found',''));
 items.forEach(m=>$('draft').add(new Option(m.subject+'  ·  '+m.date+'  ·  '+m.id.slice(-5),m.id)));
 const field=s.info.fields.find(f=>key(f)==='NAME')||s.info.fields.find(f=>f!==$('email').value);
 txt('draftHint',s.draftError || (s.items.length ? (field?'Use {{'+field+'}} for personalisation. ':'')+'' : 'Create a Gmail draft and refresh, or choose Write here.'));
}
$('draftSearch').oninput=()=>{renderDrafts();refresh();};
$('refresh').onclick=()=>boot(true);
$('when').oninput=()=>{showTime();refresh(300);};
['email','draft','rowSubject','rowCc','rowBcc','draftCc'].forEach(id=>$(id).onchange=()=>refresh());
['sender','subject','body'].forEach(id=>$(id).oninput=()=>refresh(550));
['subject','body'].forEach(id=>$(id).onfocus=()=>s.focus=id);
$('tags').onchange=()=>{
 const f=$('tags').value;if(!f)return;
 const target=$(s.focus);target.setRangeText('{{'+f+'}}',target.selectionStart,target.selectionEnd,'end');
 target.focus();$('tags').value='';refresh(300);
};
$('example').onclick=()=>{
 if(!s.info)return;
 function insert(){
  const field=re=>s.info.fields.find(f=>re.test(key(f)));
  const name=field(/^(FIRST NAME|NAME|FULL NAME)$/),company=field(/^(COMPANY|ORGANIZATION|ORGANISATION)$/);
  $('subject').value='An invitation'+(company?' for {{'+company+'}}':' to our campus event');
  $('body').value='Hello'+(name?' {{'+name+'}}':'')+',\n\nWe would love to invite '+(company?'{{'+company+'}}':'you')+' to our upcoming campus event. Could we schedule a short call this week to share the details?\n\nWarm regards,\nThe organising team';
  dismiss();refresh();
 }
 if($('body').value || $('subject').value){
  pop('Replace your message?','<p>The example will replace the subject and body you typed here.</p>');
  button('Keep mine',dismiss);button('Use example',insert,'primary');
 }else insert();
};
function config(){
 const c={sheet:s.info.sheet,scope:s.scope,source:s.source,action:s.action};
 ['email','draft','subject','body','sender','when'].forEach(id=>c[id]=$(id).value);
 ['rowSubject','draftCc','rowCc','rowBcc'].forEach(id=>c[id]=$(id).checked);
 return c;
}
function empty(title,text){
 s.showingWelcome=false;
 show('empty',true);show('mail',false);$('expand').disabled=true;txt('emptyTitle',title);txt('emptyText',text);
}
function buttons(){
 const ok=s.result && s.result.ready.length>0;
 $('review').disabled=!ok;
 $('expand').disabled=!ok || $('mail').hidden;
 $('test').disabled=!ok || !s.info.user || s.info.quota<1;
 all('[data-list]').forEach(b=>b.disabled=!s.result);
 $('prev').disabled=!ok || s.index===0;
 $('next').disabled=!ok || s.index>=s.result.ready.length-1;
}
function refresh(delay){
 if(s.reloading || s.loadFailed)return;
 const id=++s.generation;
 clearTimeout(s.timer);
 s.result=null;s.index=0;buttons();
 if(s.info)quota(s.info.quota);
 txt('position','– / –');Object.keys(titles).forEach(k=>txt(k,'–'));
 if(!s.info)return;
 if(s.page==='new') notice('');
 const c=config();s.config=c;
 if(!s.info.fields.length || !s.info.rows)return empty('Add your recipients','Put headings in row 1 and email addresses below. Try Mail Merge → Add practice tab.');
 if(c.scope==='selected' && !s.info.selected)return empty('No rows selected','Select data rows in the sheet and reload, or choose All rows to include the entire sheet.');
 if(!c.email)return empty('Choose the email column','Pick the column that holds recipient addresses.');
 if(c.source==='gmail'&&!c.draft && s.draftError)return empty('Check your Gmail draft',s.draftError);
 if(c.source==='gmail'&&!c.draft)return showWelcome();
 if(c.source==='write'&&!c.body.trim())return empty('Write your message','Insert a field from the sheet or try the example.');
 empty('Checking your rows','Looking for missing fields and repeated addresses…');
 s.timer=setTimeout(async()=>{
  try{
   const r=await call('mmPreview',c,'',0);
   if(id!==s.generation)return;
   s.result=r;quota(r.quota);
   Object.keys(titles).forEach(k=>txt(k,r[k].length));
   buttons();
   if(!r.ready.length){
    const first=r.issues[0] || r.skipped[0];
    return empty('No rows are ready',first?'Row '+first.n+' · '+first.reason+' Click a count above for details.':'The chosen rows are empty.');
   }
   await renderMail(0);
  }catch(e){if(id===s.generation){empty('Check your settings',err(e));}}
 },delay||40);
}
async function renderMail(i){
 const r=s.result;if(!r||!r.ready[i])return;
 s.index=i;buttons();
 const m=r.ready[i];txt('position',(i+1)+' / '+r.ready.length);
 if(r.bodies[i]===undefined){
  empty('Loading preview','Checking row '+m.n+'…');
  try{
   const a=await call('mmPreview',s.config,r.stamp,Math.floor(i/r.size));
   if(r!==s.result)return;
   a.bodies.forEach((body,k)=>r.bodies[a.start+k]=body);
   if(i!==s.index)return;
  }catch(e){if(r===s.result){s.result=null;buttons();empty('Refresh the preview',err(e));}return;}
 }
 const doc=previewDocument(r.bodies[i],r.previewImages);
 $('bodyView').srcdoc=doc;
 show('empty',false);show('mail',true);
 $('expand').disabled=false;
}
$('prev').onclick=()=>renderMail(s.index-1);
$('next').onclick=()=>renderMail(s.index+1);
function rows(which){
 const r=s.result;if(!r)return;
 pop('Recipient details','<div class="seg" id="filters">'+Object.keys(titles).map(k=>'<button data-kind="'+k+'">'+titles[k]+' · '+r[k].length+'</button>').join('')+'</div><input id="find" type="search" aria-label="Find row" placeholder="Search row, address or issue"><div id="entries"></div>');
 function draw(){
  const q=$('find').value.toLowerCase().trim();
  const items=r[which].map((m,i)=>({m:m,i:i})).filter(a=>[a.m.n,a.m.to,a.m.reason,a.m.subject,a.m.cc,a.m.bcc].join(' ').toLowerCase().includes(q));
  const tag=which==='ready'?'button':'div';
  $('entries').innerHTML=items.map(a=>{
   const m=a.m;
   return '<'+tag+' class="item" data-idx="'+a.i+'"><span class="tag">Row '+m.n+'</span><div class="grow"><b>'+esc(m.to||'Missing email')+'</b><small>'+esc(m.reason||m.subject)+'</small>'+(m.cc?'<small>Cc · '+esc(m.cc)+'</small>':'')+(m.bcc?'<small>Bcc · '+esc(m.bcc)+'</small>':'')+'</div></'+tag+'>';
  }).join('')||'<p class="muted">No matching rows.</p>';
  all('button[data-idx]').forEach(b=>b.onclick=()=>{dismiss();renderMail(Number(b.dataset.idx));});
  all('[data-kind]').forEach(b=>b.classList.toggle('active',b.dataset.kind===which));
 }
 $('find').oninput=draw;all('[data-kind]').forEach(b=>b.onclick=()=>{which=b.dataset.kind;$('find').value='';draw();});
 draw();button('Done',dismiss,'primary');
}
all('[data-list]').forEach(b=>b.onclick=()=>rows(b.dataset.list));
$('test').onclick=()=>{
 const r=s.result,c=s.config,i=s.index;
 if(!r||!r.ready[i])return;
 pop('Send a test to yourself?','<p>Row '+r.ready[i].n+' will be sent only to <b>'+esc(s.info.user)+'</b> with any attachments. No Cc, Bcc or sheet changes.</p>');
 button('Back',dismiss);
 button('Send test',async()=>{
  working('Sending test','Only to your account…');
  try{
   const out=await call('mmTest',c,r.stamp,i);quota(out.quota);s.busy=false;dismiss();buttons();
   notice('Test sent to '+out.to+'. Check your inbox and Sent folder.',true);
  }catch(e){failure(e,false);}
 },'primary');
};
$('review').onclick=()=>{
 const c=s.config,r=s.result;
 if(!r||!r.ready.length)return;
 const mode=c.action,n=r.ready.length;
 const schedule=mode==='schedule', draft=mode==='draft';
 const low=r.cost>s.info.quota;
 if(schedule && !c.when){notice('Choose the date and time to send.');$('when').focus();return;}
 if(schedule){
  try{if(c.when<=sheetTime(new Date())){notice('Choose a future time in '+s.info.zone+'.');$('when').focus();return;}}catch(e){}
 }
 const destination=schedule?'Schedule '+count(n,'email'):draft?'Create '+count(n,'draft'):'Send '+count(n,'email')+' now';
 const html=[
   '<div class="between"><b>'+esc(s.info.name)+'</b><span class="status">'+esc(actions[mode])+'</span></div>',
   '<p>From <b>'+esc(c.sender?c.sender+' · ':'')+esc(s.info.user||'your Google account')+'</b></p>',
   '<p><b>'+n+' ready</b> · '+r.issues.length+' need a fix · '+r.skipped.length+' skipped<br>'+count(r.cost,'recipient')+' total, including '+r.copies+' Cc/Bcc.</p>',
   '<p>First email to <b>'+esc(r.ready[0].to)+'</b><br>'+esc(r.ready[0].subject)+'</p>',
   r.files.length||r.images?'<p>Included in each email · '+esc(r.files.map(f=>f.name+' ('+fileSize(f.size)+')').join(', '))+' '+(r.images?count(r.images,'inline image'):'')+'</p>':'',
   r.draftCc.length?'<p class="notice amber">Every email copies '+esc(r.draftCc.join(', '))+'.</p>':'',
   r.multi?'<p class="notice amber">'+count(r.multi,'row')+' with multiple To addresses. People on the same row can see each other.</p>':'',
   c.scope==='all'?'<p class="muted">All rows includes hidden and filtered rows.</p>':'',
   draft?'<p class="notice">Nothing will be sent. Open Gmail → Drafts to review and send them yourself.</p>':
    schedule?'<p class="notice">Send at approximately <b>'+esc(c.when.replace('T',' '))+' · '+esc(s.info.zone)+'</b>. Keep the sheet and template unchanged. Cancel from Activity.</p>':
    '<p class="notice amber">This will send real emails immediately. You cannot undo this from Mail Merge.</p>',
   !draft && low?'<p class="warn">'+esc(capacity(s.info.quota,r).label)+' at the current quota. '+(schedule?'Quota will be checked at send time.':'Select fewer rows.')+'</p>':'',
   '<p class="muted">Tracking uses STATUS and DRAFT DATE. Missing columns will be added.</p>'
 ];
 pop('Review your merge',html.join(''));
 button('Back',dismiss);
 button(destination,async()=>{
  working('Preparing your merge','Rechecking the sheet and template…');
  try{
   const job=await call('mmBegin',c,r.stamp);
   if(job.state==='Scheduled')finish(job);
   else work(job);
  }catch(e){failure(e,true);}
 },'primary').disabled=mode==='send'&&low;
};
async function work(job){
 let stop=false;
 try{
  while(job.state==='Running'){
   pop(job.mode==='draft'?'Creating drafts':'Sending emails',
    '<div class="between"><strong>'+job.done+' of '+job.total+' processed</strong><div class="spinner"></div></div><progress max="'+job.total+'" value="'+job.done+'"></progress><p>Keep this window open and avoid editing the sheet. If you close it, resume from Activity.</p>',true);
   const b=button('Stop after this batch',()=>{stop=true;b.disabled=true;b.textContent='Stopping after this batch…';});
   job=await call('mmWork',job.id);
   if(stop && job.state==='Running')job=await call('mmCancel',job.id);
  }
  finish(job);
 }catch(e){failure(e,true);}
}
function finish(job){
 const later=job.state==='Scheduled';
 const heading=later?'Scheduled':job.state==='Complete'?(job.mode==='draft'?'Drafts created':'Emails sent'):job.state;
 pop(heading,'<div class="box stack"><h2>'+esc(job.name)+'</h2><p>'+
   (later?count(job.total,'email')+' · '+esc(job.time)+' · '+esc(job.zone):
    job.done+' of '+job.total+(job.mode==='draft'?' drafted':' sent')+' · '+job.review+' to check in Gmail')+
   '</p></div><p>'+esc(job.note || (later?'The scheduler checks every minute. You can close the sheet. Refresh Activity to see the last check and result.':job.mode==='draft'?'Open Gmail → Drafts to review your messages. Nothing was sent.':'Check the tracking columns in your sheet.'))+'</p>');
 s.result=null;buttons();
 button('View activity',()=>{dismiss();page('activity');});
 button('Done',()=>{dismiss();if(s.page==='activity')listJobs();else refresh();},'primary');
}
async function listJobs(){
 const seq=s.activityRequest=(s.activityRequest||0)+1;
 $('jobs').innerHTML='<div class="box flex"><div class="spinner"></div>Loading activity…</div>';
 try{
  const info=await call('mmActivityData');if(seq!==s.activityRequest)return;
  const jobs=info.jobs;
  show('clockBox',info.pending>0 || !!info.problem);
  show('repair',info.pending>0);
  txt('clockStatus',[
    info.pending ? (info.active?'Timer installed · Checking every minute':'Timer missing · Restart to continue'):'',
    info.next?'Next scheduled time · '+info.next:'',
    info.pending?(info.last?'Last check · '+info.last:'Waiting for the first check. Refresh in one or two minutes.'):'',
    info.problem||''
  ].filter(Boolean).join('\n'));
  $('jobs').innerHTML=jobs.map((j,i)=>{
   const active=activeStates.includes(j.state);
   const line=count(j.total,'row')+' · '+j.done+(j.mode==='draft'?' drafted':' sent')+(j.review?' · '+j.review+' to check':'');
   const late=j.state==='Scheduled' && Date.now()-j.at>1800000;
   const advice=late?'<p class="notice amber">Past the scheduled time. Check Gmail and the sheet. Cancel this job before scheduling any untouched rows again.</p>':'';
   return '<div class="box stack"><div class="between"><h3>'+esc(j.name)+' · '+esc(actions[j.mode])+'</h3><span class="status '+(j.state==='Complete'?'good':'')+'">'+esc(j.state)+'</span></div><p>'+esc(j.time)+' · '+esc(j.zone)+'<br>'+esc(line)+'</p>'+
   advice+(j.note?'<p>'+esc(j.note)+'</p>':'')+'<div class="between"><small>#'+esc(j.id)+'</small><div class="flex">'+
   (active?'<button class="warn" data-cancel="'+i+'">Cancel job</button>':'')+
   (j.state==='Running'?'<button class="primary" data-resume="'+i+'">Resume</button>':'')+'</div></div></div>';
  }).join('')||'<div class="box"><h3>No activity yet</h3><p>Scheduled emails, drafts and completed merges will appear here.</p></div>';
  all('[data-cancel]').forEach(b=>b.onclick=()=>{
    const j=jobs[Number(b.dataset.cancel)];
    pop('Cancel this job?','<p>'+esc(j.name)+' · '+esc(j.time)+'</p><p>Untouched rows will be released. Existing drafts and sent emails will stay in Gmail.</p>');
    button('Keep job',dismiss);button('Cancel job',async()=>{
     working('Cancelling job','Waiting for any current batch to finish…');
     try{finish(await call('mmCancel',j.id));}catch(e){failure(e,true);}
    },'warn');
  });
  all('[data-resume]').forEach(b=>b.onclick=()=>{
    const j=jobs[Number(b.dataset.resume)];
    pop('Resume '+(j.mode==='draft'?'drafting':'sending')+'?','<p>Continue the previously confirmed job for <b>'+esc(j.name)+'</b> with up to '+(j.total-j.done)+' remaining rows.</p>');
    button('Back',dismiss);button('Resume',()=>work(j),'primary');
  });
 }catch(e){if(seq===s.activityRequest)$('jobs').innerHTML='<div class="box warn">'+esc(err(e))+'</div>';}
}
$('repair').onclick=()=>{
 pop('Restart scheduler?','<p>This restores the timer for your pending schedules. Any overdue email may send at the next check. Cancel unwanted jobs first.</p>');
 button('Back',dismiss);button('Restart timer',async()=>{
  working('Restarting scheduler','Checking your scheduled jobs…');
  try{await call('mmRepairScheduler');s.busy=false;dismiss();await listJobs();}
  catch(e){failure(e,false);}
 },'primary');
};
buttons();page(document.body.dataset.start);
checkProject(false);
</script>
</body>
</html>
`;
}
