'use strict';

/**
 * Offline native-flow evaluation. Runtime cases execute the authored Workflow
 * Definition Language through the deliberately bounded test interpreter. The
 * connector doubles model response loss, stale ETags and eventual reconciliation;
 * they are not evidence of tenant import, Microsoft service behavior or licensing.
 */
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { performance } = require('node:perf_hooks');
const { Runner, inspectExpressions } = require('./wdl-runner.cjs');
const { buildPackage, validatePackage } = require('./flow-package.cjs');
const { stageExcel, draftWorker, MAIL_PROPERTY } = require('./mail.cjs');

const CONFIG = Object.freeze({ siteUrl: 'https://example.sharepoint.com/sites/FAK-Test', siteRelativePath:'/sites/FAK-Test', tenantHost:'example.sharepoint.com', workspaceKey: '11111111-1111-4111-8111-111111111111', ownerEmail: 'operator@example.test', excelDrive: 'mock-mail-input-drive', groupId:'mock-group', planId:'mock-plan',bucketName:'FAK work' });
const NOW = '2026-12-13T08:00:00.000Z';
const GOOD_ROW = Object.freeze({ RowKey: 'row-1', To: 'operator@example.test', Subject: 'בקשת מסמכים לביקורת', Body: 'שלום,\nנא להעביר את המסמכים שסוכמו.\nתודה', Direction: 'rtl', Cc: '', Bcc: '', AttachmentPaths: '' });
const copy = value => structuredClone(value);

function odataFilter(text) {
  if (!text) return () => true;
  const tokens = []; let index = 0;
  while (index < text.length) {
    if (/\s/.test(text[index])) { index++; continue; }
    if (['(',')'].includes(text[index])) { tokens.push({ type: text[index++] }); continue; }
    if (text[index] === "'") { index++; let value = ''; while (index < text.length) { if (text[index] === "'") { if (text[index + 1] === "'") { value += "'"; index += 2; continue; } index++; break; } value += text[index++]; } tokens.push({ type: 'literal', value }); continue; }
    const m = /^[A-Za-z_][A-Za-z0-9_/.]*|^-?\d+(?:\.\d+)?/.exec(text.slice(index));
    if (!m) throw new Error(`Unsupported mock OData filter near ${text.slice(index)}`);
    index += m[0].length;
    if (/^-?\d/.test(m[0])) tokens.push({ type: 'literal', value: Number(m[0]) });
    else if (['true','false','null'].includes(m[0])) tokens.push({ type: 'literal', value: m[0] === 'null' ? null : m[0] === 'true' });
    else tokens.push({ type: m[0].toLowerCase(), value: m[0] });
  }
  let i = 0;
  function atom() { if (tokens[i]?.type === '(') { i++; const node = or(); assert.equal(tokens[i++]?.type, ')'); return node; } const left = tokens[i++]; const op = tokens[i++]; const right = tokens[i++]; if (!left || !op || !right) throw new Error('Incomplete mock filter'); return record => { let a = left.type === 'literal' ? left.value : left.value.split('/').reduce((v,k) => v?.[k],record); let b = right.type === 'literal' ? right.value : record[right.value]; if(typeof a==='boolean'&&typeof b==='number')a=Number(a);if(typeof b==='boolean'&&typeof a==='number')b=Number(b);switch (op.type) { case 'eq': return a === b; case 'ne': return a !== b; case 'gt': return a > b; case 'ge': return a >= b; case 'lt': return a < b; case 'le': return a <= b; default: throw new Error(`Unsupported mock OData operator ${op.type}`); } }; }
  function and() { let left = atom(); while (tokens[i]?.type === 'and') { i++; const previous = left, right = atom(); left = record => previous(record) && right(record); } return left; }
  function or() { let left = and(); while (tokens[i]?.type === 'or') { i++; const previous = left, right = and(); left = record => previous(record) || right(record); } return left; }
  const filter = or(); if (i !== tokens.length) throw new Error('Trailing mock filter input'); return filter;
}

class MailFixture {
  constructor(options = {}) {
    this.config = { ...CONFIG, ...options.config }; this.calls = []; this.messages = []; this.hooks = []; this.faults = []; this.fileETag = '"file-version-1"'; this.fileId = 'mock-file-id'; this.workbookRows = copy(options.rows || [GOOD_ROW]); this.nextMessage = 0;this.normalizeBlankNotes=Boolean(options.normalizeBlankNotes);
    this.lists = {
      'FAK-Settings': [{ Id: 1, Title: 'Control', WorkspaceKey: this.config.workspaceKey, EnableMail: true, TestMode: true, AllowedRecipients: 'operator@example.test', MaxMailRows: 100, ...options.controls, __v: 1 }],
      'FAK-MailBatches': [{ Id: 1, Title: 'December test', BatchKey: 'BATCH-001', WorkspaceKey: this.config.workspaceKey, State: 'Draft', SourcePath: '/FAK-MailInput/pilot.xlsx', TableName: 'MailQueue', RowCount: 0, Editor: { EMail: 'reviewer@example.test' }, Modified: NOW, ...options.batch, __v: 1 }],
      'FAK-MailRows': []
    };
  }
  get control() { return this.lists['FAK-Settings'][0]; }
  get batch() { return this.lists['FAK-MailBatches'][0]; }
  get rows() { return this.lists['FAK-MailRows']; }
  get posts() { return this.calls.filter(x => x.connector === 'shared_office365' && x.parameters.Method === 'POST'); }
  record(record) { const item = copy(record); delete item.__v;if(this.normalizeBlankNotes)for(const field of['DependsOn','CcEmail','BccEmail'])if(item[field]==='')item[field]=null;item.__metadata = { etag: `"${record.__v}"` }; return item; }
  touch(record, changes) { Object.assign(record, changes); record.__v++; record.Modified = NOW; }
  fault(name, callback, times = 1) { this.faults.push({ name, callback, times }); }
  seedPrepared(row = GOOD_ROW, overrides = {}) {
    const snapshot = { ...copy(row), RowKey: row.RowKey.trim().toLowerCase(), To: row.To.trim().toLowerCase(), Subject: row.Subject.trim(), Direction: row.Direction.trim().toLowerCase() };
    const item = { Id: this.rows.length + 1, Title: snapshot.Subject, WorkKey: `${this.config.workspaceKey}|mail|1|${snapshot.RowKey}`, WorkspaceKey: this.config.workspaceKey, BatchKey: this.batch.BatchKey, RowKey: snapshot.RowKey, ToEmail: snapshot.To, Subject: snapshot.Subject, MailBody: snapshot.Body, Direction: snapshot.Direction, CcEmail: '', BccEmail: '', TargetMailbox: this.config.ownerEmail, SnapshotJson: JSON.stringify(snapshot), State: 'Prepared', AttemptCount: 0, __v: 1, ...overrides };
    this.rows.push(item); this.batch.RowCount = this.rows.length; this.batch.State = 'Approved'; this.batch.SnapshotAt = NOW; return item;
  }
  existingMessage(row = this.rows[0], options = {}) {
    const message = { id: `immutable-${++this.nextMessage}`, isDraft: true, subject: row.Subject, singleValueExtendedProperties: [{ id: MAIL_PROPERTY, value: row.WorkKey }], ...options }; this.messages.push(message); return message;
  }
  async transport(call) {
    this.calls.push(copy(call));
    for (const hook of this.hooks) await hook(call, this);
    const fault = this.faults.find(f => f.times > 0 && (typeof f.name === 'string' ? f.name === call.name : f.name(call)));
    if (fault) { fault.times--; const result = await fault.callback(call, this); if (result !== undefined) return result; }
    const p = call.parameters;
    if (call.connector === 'shared_sharepointonline' && call.operation === 'GetFileMetadataByPath') {
      assert.ok(p.path.startsWith('/FAK-MailInput/')); return { Id: this.fileId, ItemId: 1, Name: 'pilot.xlsx', ETag: this.fileETag, Path: p.path };
    }
    if (call.connector === 'shared_sharepointonline' && call.operation === 'GetFileItem') return { '{VersionNumber}': '1.0' };
    if (call.connector === 'shared_excelonlinebusiness' && call.operation === 'GetItems') {
      assert.equal(p.file, this.fileId); assert.equal(p.table, 'MailQueue'); return { value: copy(this.workbookRows.slice(0, p.$top || 256)) };
    }
    if (call.connector === 'shared_sharepointonline' && call.operation === 'HttpRequest') return this.sharepoint(call);
    if (call.connector === 'shared_office365' && call.operation === 'HttpRequest') return this.outlook(call);
    throw new Error(`Unsupported mocked connector ${call.connector}/${call.operation}`);
  }
  sharepoint(call) {
    const p = call.parameters, uri = p['parameters/uri'] ?? p.uri, method = p['parameters/method'] ?? p.method, headers = p['parameters/headers'] ?? p.headers ?? {}, rawBody = p['parameters/body'] ?? p.body;
    const match = /^_api\/web\/lists\/GetByTitle\('((?:''|[^'])+)'\)\/items(?:\((\d+)\))?(?:\?(.*))?$/i.exec(uri);
    if (!match) throw new Error(`Unsupported mocked SharePoint URI ${uri}`);
    const name = match[1].replaceAll("''", "'"); const list = this.lists[name]; if (!list) throw new Error(`Missing mock list ${name}`);
    const id = match[2] ? Number(match[2]) : null;
    if (method === 'GET') {
      if (id !== null) { const record = list.find(x => x.Id === id); if (!record) throw new Error('SharePoint item not found'); return { d: this.record(record) }; }
      const params = new URLSearchParams(match[3] || ''); let values = list.filter(odataFilter(params.get('$filter')));
      if (params.get('$orderby')) { const [key, direction] = params.get('$orderby').split(' '); values.sort((a,b) => (a[key] > b[key] ? 1 : a[key] < b[key] ? -1 : 0) * (direction === 'desc' ? -1 : 1)); }
      const top = Number(params.get('$top') || values.length || 1), page = values.slice(0, top);
      return { d: { results: page.map(x => this.record(x)), ...(values.length > top ? { __next: 'mock-next-page' } : {}) } };
    }
    if (method !== 'POST') throw new Error(`Unexpected mock SharePoint method ${method}`);
    assert.equal(call.retryPolicy?.type, 'none', `${call.name} mutation must not retry blindly`);
    const input = typeof rawBody === 'string' ? JSON.parse(rawBody) : copy(rawBody);
    if (headers['X-HTTP-Method'] === 'MERGE') {
      const record = list.find(x => x.Id === id); if (!record) throw new Error('SharePoint update missing item');
      if (headers['IF-MATCH'] !== `"${record.__v}"`) { const error = new Error('412 ETag mismatch'); error.code = 412; throw error; }
      this.touch(record, input); return {};
    }
    for (const key of ['WorkKey','BatchKey','EngagementKey']) if (input[key] && (key !== 'BatchKey' || name === 'FAK-MailBatches') && (key !== 'EngagementKey'||name==='FAK-Engagements') && list.some(x => String(x[key]).toLowerCase() === String(input[key]).toLowerCase())) { const error = new Error(`409 unique ${key}`); error.code = 409; throw error; }
    const record = { Id: Math.max(0,...list.map(x => x.Id)) + 1, ...input, __v: 1 }; list.push(record); return { d: this.record(record) };
  }
  outlook(call) {
    const { Uri, Method, Body } = call.parameters; const url = new URL(Uri);
    assert.equal(url.origin, 'https://graph.microsoft.com');
    assert.equal(decodeURIComponent(url.pathname), `/v1.0/users/${this.config.ownerEmail}/messages`);
    assert.equal(call.parameters.CustomHeader1, 'Prefer: IdType="ImmutableId"');
    if (Method === 'GET') {
      const filter = url.searchParams.get('$filter'); const value = /ep\/value eq '((?:''|[^'])*)'/.exec(filter)?.[1].replaceAll("''", "'");
      const found = this.messages.filter(x => x.singleValueExtendedProperties.some(p => p.id === MAIL_PROPERTY && p.value.toLowerCase() === value.toLowerCase()));
      return { value: copy(found.slice(0,2)), ...(found.length > 2 ? { '@odata.nextLink': 'mock-next-page' } : {}) };
    }
    assert.equal(Method, 'POST'); assert.equal(call.retryPolicy?.type, 'none');
    const request = JSON.parse(Body); assert.equal(request.body.contentType, 'Text'); assert.equal(request.toRecipients.length, 1); assert.equal(request.singleValueExtendedProperties[0].id, MAIL_PROPERTY);
    const message = { id: `immutable-${++this.nextMessage}`, isDraft: true, ...request }; this.messages.push(message); return copy(message);
  }
  async stage(options = {}) { return new Runner(stageExcel(this.config).definition, call => this.transport(call), { trigger: { BatchItemId: 1 }, now: NOW, ...options }).run(); }
  async work(options = {}) { return new Runner(draftWorker(this.config).definition, call => this.transport(call), { now: NOW, ...options }).run(); }
}

class AuditFixture extends MailFixture {
  constructor(options={}) {
    super(options);this.remoteTasks=[];this.folders=[];this.nextTask=0;
    Object.assign(this.control,{TimeZone:'Israel Standard Time',WorkDays:'0,1,2,3,4',DueHour:17,MaxTasks:40,EnableAudit:true,EnableRecurrence:true,...options.controls});
    const owned={WorkspaceKey:this.config.workspaceKey,Enabled:true,__v:1};
    this.lists['FAK-Roles']=[{Id:1,RoleCode:'Staff',AssigneeEmail:'staff@example.test',...owned},{Id:2,RoleCode:'Manager',AssigneeEmail:'manager@example.test',...owned}];
    this.lists['FAK-Calendar']=[];
    this.lists['FAK-Templates']=[
      {Id:1,TemplateCode:'test-audit',TemplateVersion:'1',TaskCode:'OPEN',Sequence:10,TaskTitle:'Open file',RoleCode:'Staff',OffsetDays:0,DependsOn:'',Instructions:'Collect evidence.',...owned},
      {Id:2,TemplateCode:'test-audit',TemplateVersion:'1',TaskCode:'REVIEW',Sequence:20,TaskTitle:'Review file',RoleCode:'Manager',OffsetDays:2,DependsOn:'OPEN',Instructions:'Review evidence.',...owned}
    ];
    this.lists['FAK-Engagements']=[{Id:1,Title:'Demo audit',WorkspaceKey:this.config.workspaceKey,ClientCode:'acme',ClientName:'Demo client',ClientEmail:'client@example.test',PeriodStart:'2026-01-01T00:00:00Z',PeriodEnd:'2026-12-31T00:00:00Z',StartDate:'2026-12-11T00:00:00Z',TemplateCode:'test-audit',TemplateVersion:'1',EngagementKey:'acme|2026-01-01|2026-12-31',State:'Approved',NextPeriodMonths:12,NextPeriodState:'Off',Modified:NOW,__v:1,...options.engagement}];
    this.lists['FAK-Tasks']=[];
  }
  get engagement(){return this.lists['FAK-Engagements'][0];}
  get tasks(){return this.lists['FAK-Tasks'];}
  get plannerCreates(){return this.calls.filter(c=>c.connector==='shared_planner'&&c.operation==='CreateTask_V3');}
  async transport(call){
    if(call.connector==='shared_planner'){
      this.calls.push(copy(call));for(const hook of this.hooks)await hook(call,this);
      const fault=this.faults.find(f=>f.times>0&&(typeof f.name==='string'?f.name===call.name:f.name(call)));if(fault){fault.times--;const value=await fault.callback(call,this);if(value!==undefined)return value;}
      return this.planner(call);
    }
    return super.transport(call);
  }
  sharepoint(call){
    const p=call.parameters,uri=p['parameters/uri']??p.uri,method=p['parameters/method']??p.method;
    if(/\/RootFolder\?/.test(uri))return{d:{ServerRelativeUrl:'/sites/FAK-Test/FAK-Evidence'}};
    if(/\/RootFolder\/Folders\?/.test(uri)){const query=new URLSearchParams(uri.split('?')[1]);return{d:{results:this.folders.filter(odataFilter(query.get('$filter'))).map(copy)}};}
    if(uri==='_api/web/folders'&&method==='POST'){const data=JSON.parse(p['parameters/body']);assert.equal(call.retryPolicy.type,'none');if(this.folders.some(x=>x.ServerRelativeUrl===data.ServerRelativeUrl))throw new Error('409 folder already exists');const folder={Name:data.ServerRelativeUrl.split('/').pop(),ServerRelativeUrl:data.ServerRelativeUrl};this.folders.push(folder);return{d:copy(folder)};}
    return super.sharepoint(call);
  }
  planner(call){
    const p=call.parameters;
    if(call.operation==='ListBuckets_V3')return{value:[{id:'mock-bucket',name:this.config.bucketName}]};
    if(call.operation==='GetTask_V2'){const task=this.remoteTasks.find(x=>x.id===p.id);if(!task)throw new Error('Planner task not found');return copy(task);}
    if(call.operation==='CreateTask_V3'){assert.equal(call.retryPolicy.type,'none');const task={id:`planner-${++this.nextTask}`,planId:p['body/planId'],bucketId:p['body/bucketId'],title:p['body/title'],percentComplete:0,assignments:p['body/assignments'],dueDateTime:p['body/dueDateTime']};this.remoteTasks.push(task);return copy(task);}
    if(call.operation==='UpdateTaskDetails_V2'){const task=this.remoteTasks.find(x=>x.id===p.id);if(!task)throw new Error('Planner details missing task');task.description=p['body/description'];return copy(task);}
    throw new Error(`Unsupported Planner mock operation ${call.operation}`);
  }
  async prepare(options={}){const {prepareEngagements}=require('./engagements.cjs');return new Runner(prepareEngagements(this.config).definition,c=>this.transport(c),{now:NOW,...options}).run();}
  async publish(options={}){const {plannerWorker}=require('./planner.cjs');return new Runner(plannerWorker(this.config).definition,c=>this.transport(c),{now:NOW,...options}).run();}
  async recover(taskItemId,plannerTaskId,options={}){const {recoverTask}=require('./planner.cjs');return new Runner(recoverTask(this.config).definition,c=>this.transport(c),{trigger:{TaskItemId:taskItemId,PlannerTaskId:plannerTaskId},now:NOW,...options}).run();}
  async recur(options={}){const {recurrenceProposals}=require('./recurrence.cjs');return new Runner(recurrenceProposals(this.config).definition,c=>this.transport(c),{now:NOW,...options}).run();}
  completePriorYear(){this.touch(this.engagement,{PeriodStart:'2025-01-01T00:00:00Z',PeriodEnd:'2025-12-31T00:00:00Z',EngagementKey:'acme|2025-01-01|2025-12-31',State:'Complete',NextPeriodMonths:12,NextPeriodState:'Off',NextPeriodKey:''});}
}

function walkActions(definition, callback) {
  function walk(actions, depth = 0) { for (const [name, action] of Object.entries(actions || {})) { callback(name, action, depth); for (const branch of [action.actions, action.else?.actions, action.default?.actions, ...Object.values(action.cases || {}).map(x => x.actions)]) if (branch) walk(branch, depth + 1); } }
  walk(definition.actions);
}

function defaultFlows(config=CONFIG){
  return [require('./setup.cjs').setup(config),require('./engagements.cjs').prepareEngagements(config),require('./planner.cjs').plannerWorker(config),stageExcel(config),draftWorker(config),require('./recurrence.cjs').recurrenceProposals(config),require('./planner.cjs').recoverTask(config)];
}

async function evaluateNative(flowDescriptors = [], options = {}) {
  const tests = []; const started = performance.now();
  async function test(name, category, fn, critical = false) { const start = performance.now();const execution=category==='artifact'||name.includes(': no automatic send')?'static artifact check':'mocked WDL execution';try { const details = await fn(); tests.push({ name, category, critical, execution, status: 'PASS', milliseconds: Number((performance.now()-start).toFixed(3)), ...(details ? { details } : {}) }); } catch (error) { tests.push({ name, category, critical, execution, status: 'FAIL', message: error.stack || error.message, milliseconds: Number((performance.now()-start).toFixed(3)) }); } }
  const supplied = flowDescriptors.length ? flowDescriptors : defaultFlows();
  for (const flow of supplied) {
    await test(`${flow.key}: import package resource mappings`, 'artifact', () => { const artifact = buildPackage(flow); assert.equal(validatePackage(artifact.files).valid,true); return { actionCount: artifact.validation.actionCount }; },true);
    await test(`${flow.key}: authored WDL expression syntax`, 'artifact', () => { const inspected = inspectExpressions(flow.definition); assert.deepEqual(inspected.failures,[]); return { expressions: inspected.count }; },true);
    await test(`${flow.key}: nesting fits conservative platform limit`, 'artifact', () => { let deepest = 0; walkActions(flow.definition,(_,__,d) => { deepest = Math.max(deepest,d); }); assert.ok(deepest <= 7, `depth ${deepest} exceeds conservative max 7`); return { deepest }; },true);
    await test(`${flow.key}: no automatic send or arbitrary mail endpoint`, 'boundary', () => { walkActions(flow.definition,(name,a) => { if (a.type !== 'OpenApiConnection') return; assert.ok(!/^(Send|Reply|Forward|SharedMailboxSend)/i.test(a.inputs.host.operationId),`${name} sends communications`); if (a.inputs.host.connectionName !== 'shared_office365') return; assert.equal(a.inputs.host.operationId,'HttpRequest'); const p=a.inputs.parameters; assert.ok(['GET','POST'].includes(p.Method)); assert.ok(p.Uri.includes('https://graph.microsoft.com/v1.0/users/')); assert.ok(p.Uri.includes('/messages')); assert.ok(!p.Uri.includes('/send')); if (p.Method==='POST') assert.equal(a.inputs.retryPolicy?.type,'none'); }); },true);
  }

  await test('Stage a Hebrew workbook into review without mailbox calls','staging',async()=>{const f=new MailFixture();const r=await f.stage();assert.equal(r.status,'Succeeded',JSON.stringify(r.errors));assert.equal(f.batch.State,'Review');assert.equal(f.rows.length,1);assert.equal(f.rows[0].MailBody,GOOD_ROW.Body);assert.equal(f.rows[0].SnapshotJson,JSON.stringify({...GOOD_ROW,RowKey:'row-1'}));assert.equal(f.calls.some(c=>c.connector==='shared_office365'),false);},true);
  await test('Approve a frozen batch and create one tagged draft','runtime',async()=>{const f=new MailFixture();await f.stage();f.touch(f.batch,{State:'Approved'});const r=await f.work();assert.equal(r.status,'Succeeded',JSON.stringify(r.errors));assert.equal(f.messages.length,1);assert.equal(f.rows[0].State,'Drafted');assert.equal(f.rows[0].ExternalId,f.messages[0].id);assert.equal(f.batch.State,'Complete');assert.equal(f.messages[0].body.content,'\u200f'+GOOD_ROW.Body);assert.equal(f.messages[0].subject,'[FAK TEST] '+GOOD_ROW.Subject);assert.equal(f.batch.ApprovedBy,'reviewer@example.test');},true);
  await test('Second worker run does not duplicate a completed draft','runtime',async()=>{const f=new MailFixture();f.seedPrepared();await f.work();await f.work({runId:'second-run'});assert.equal(f.messages.length,1);assert.equal(f.posts.length,1);},true);
  await test('Staged snapshot remains authoritative after workbook editing','runtime',async()=>{const f=new MailFixture();await f.stage();f.workbookRows[0].Body='Changed after review';f.touch(f.batch,{State:'Approved'});await f.work();assert.equal(f.messages[0].body.content,'\u200f'+GOOD_ROW.Body);assert.equal(f.calls.filter(c=>c.connector==='shared_excelonlinebusiness').length,1);});
  await test('EnableMail No prevents every mailbox request','boundary',async()=>{const f=new MailFixture({controls:{EnableMail:false}});f.seedPrepared();const r=await f.work();assert.equal(r.status,'Succeeded');assert.equal(f.calls.some(c=>c.connector==='shared_office365'),false);assert.equal(f.rows[0].State,'Prepared');},true);
  await test('An unapproved Review batch creates no drafts','boundary',async()=>{const f=new MailFixture();f.seedPrepared();f.batch.State='Review';await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Prepared');},true);
  await test('A cancelled batch is not processed','boundary',async()=>{const f=new MailFixture();f.seedPrepared();f.batch.State='Cancelled';await f.work();assert.equal(f.calls.some(c=>c.connector==='shared_office365'),false);},true);
  await test('Duplicate Control items stop the worker','boundary',async()=>{const f=new MailFixture();f.seedPrepared();f.lists['FAK-Settings'].push({...f.control,Id:2});const r=await f.work();assert.equal(r.status,'Failed');assert.equal(f.posts.length,0);},true);
  await test('Foreign workspace Control stops staging and drafting','boundary',async()=>{const f=new MailFixture({controls:{WorkspaceKey:'other-workspace'}});f.seedPrepared();const r=await f.work();assert.equal(r.status,'Failed');assert.equal(f.posts.length,0);},true);

  const invalidRows = [
    ['blank address',{To:''}],['separator-only address',{To:'; ;'}],['multiple recipients',{To:'one@example.test;two@example.test'}],['display name',{To:'A Person <operator@example.test>'}],['newline address',{To:'a@example.test\nb@example.test'}],
    ['empty subject',{Subject:'  '}],['subject line break',{Subject:'hello\nsecond line'}],['empty body',{Body:' \n '}],['invalid direction',{Direction:'auto'}],['CC unsupported',{Cc:'copy@example.test'}],['BCC unsupported',{Bcc:'secret@example.test'}],['attachments unsupported',{AttachmentPaths:'/FAK-Evidence/file.pdf'}],['unlisted test recipient',{To:'client@example.test'}],['overlong row key',{RowKey:'a'.repeat(65)}]
  ];
  for (const [name, patch] of invalidRows) await test(`Reject ${name} before staging any rows`,'input',async()=>{const f=new MailFixture({rows:[{...GOOD_ROW,...patch}]});await f.stage();assert.equal(f.batch.State,'Held');assert.equal(f.rows.length,0);assert.equal(f.posts.length,0);}, name.includes('recipient')||name.includes('address')||name.includes('unsupported'));
  await test('Reject duplicate normalized row keys as a whole batch','input',async()=>{const f=new MailFixture({rows:[GOOD_ROW,{...GOOD_ROW,RowKey:' ROW-1 '}]});await f.stage();assert.equal(f.rows.length,0);assert.equal(f.batch.State,'Held');},true);
  await test('Reject 101 rows before partial staging','input',async()=>{const f=new MailFixture({rows:Array.from({length:101},(_,i)=>({...GOOD_ROW,RowKey:`row-${i}`}))});await f.stage();assert.equal(f.rows.length,0);assert.equal(f.batch.State,'Held');},true);
  await test('Reject a 300-row workbook despite Excel default-page risk','input',async()=>{const f=new MailFixture({rows:Array.from({length:300},(_,i)=>({...GOOD_ROW,RowKey:`row-${i}`}))});await f.stage();assert.equal(f.rows.length,0);assert.equal(f.batch.State,'Held');assert.equal(f.calls.find(c=>c.connector==='shared_excelonlinebusiness').parameters.$top,101);},true);
  await test('Accept the configured lower maximum exactly','input',async()=>{const f=new MailFixture({controls:{MaxMailRows:2},rows:[GOOD_ROW,{...GOOD_ROW,RowKey:'row-2'}]});await f.stage();assert.equal(f.rows.length,2);assert.equal(f.batch.State,'Review');});
  await test('A missing template column prevents staging','input',async()=>{const row=copy(GOOD_ROW);delete row.AttachmentPaths;const f=new MailFixture({rows:[row]});await f.stage();assert.equal(f.rows.length,0);assert.equal(f.batch.State,'Held');});
  await test('An empty workbook holds the batch','input',async()=>{const f=new MailFixture({rows:[]});await f.stage();assert.equal(f.batch.State,'Held');assert.equal(f.rows.length,0);});
  await test('Foreign input paths are rejected before a file read','boundary',async()=>{const f=new MailFixture({batch:{SourcePath:'/Shared Documents/Existing.xlsx'}});const r=await f.stage();assert.equal(r.status,'Failed');assert.equal(f.calls.some(c=>c.operation==='GetFileMetadataByPath'),false);},true);
  await test('A changing workbook is held before rows are created','reliability',async()=>{const f=new MailFixture();f.fault('Read_Excel_rows',(_,x)=>{x.fileETag='"file-version-2"';});await f.stage();assert.equal(f.batch.State,'Held');assert.equal(f.rows.length,0);},true);
  await test('A reused batch cannot overwrite a previous snapshot','reliability',async()=>{const f=new MailFixture();await f.stage();const snapshot=f.rows[0].SnapshotJson;f.batch.State='Draft';await f.stage();assert.equal(f.rows.length,1);assert.equal(f.rows[0].SnapshotJson,snapshot);},true);
  await test('Partial SharePoint staging remains unapproved','reliability',async()=>{const f=new MailFixture({rows:[GOOD_ROW,{...GOOD_ROW,RowKey:'row-2'}]});f.fault(c=>c.name==='Stage_row'&&JSON.parse(c.parameters['parameters/body']).RowKey==='row-2',()=>{throw new Error('Injected staging failure');});await f.stage();assert.equal(f.rows.length,1);assert.equal(f.batch.State,'Held');await f.work();assert.equal(f.posts.length,0);},true);
  await test('A competing ETag claim never reaches mailbox creation','reliability',async()=>{const f=new MailFixture();f.seedPrepared();f.fault('Claim_row',(_,x)=>{x.rows[0].__v++;});await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('Edits to visible staged values are held','boundary',async()=>{const f=new MailFixture();f.seedPrepared();f.rows[0].ToEmail='client@example.test';await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('Malformed snapshot JSON is held and never drafted','boundary',async()=>{const f=new MailFixture();f.seedPrepared(GOOD_ROW,{SnapshotJson:'{broken'});await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('A mismatched target mailbox is held','boundary',async()=>{const f=new MailFixture();f.seedPrepared(GOOD_ROW,{TargetMailbox:'another@example.test'});await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('Prepared with a previous attempt never creates again','reliability',async()=>{const f=new MailFixture();f.seedPrepared(GOOD_ROW,{AttemptCount:1});await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('A pre-existing tagged draft is recovered without POST','reliability',async()=>{const f=new MailFixture();f.seedPrepared();const message=f.existingMessage();await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].ExternalId,message.id);assert.equal(f.rows[0].State,'Drafted');},true);
  await test('Multiple tagged messages remain held','reliability',async()=>{const f=new MailFixture();f.seedPrepared();f.existingMessage();f.existingMessage();await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('Mailbox paging cannot be mistaken for one result','reliability',async()=>{const f=new MailFixture();f.seedPrepared();f.fault('Find_existing_message',()=>({value:[{id:'x',isDraft:true}],'@odata.nextLink':'next'}));await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('Failed lookup holds the claim without blind creation','reliability',async()=>{const f=new MailFixture();f.seedPrepared();f.fault('Find_existing_message',()=>{throw new Error('Injected lookup timeout');});await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('A lost draft response is held and then reconciled once','reliability',async()=>{const f=new MailFixture();f.seedPrepared();f.fault('Create_draft_once',(call,x)=>{x.outlook(call);throw new Error('Injected 504 after successful draft creation');});await f.work();assert.equal(f.messages.length,1);assert.equal(f.rows[0].State,'Held');f.touch(f.rows[0],{State:'ReconcileRequested'});await f.work({runId:'reconcile-run'});assert.equal(f.posts.length,1);assert.equal(f.rows[0].State,'Drafted');assert.equal(f.rows[0].ExternalId,f.messages[0].id);assert.equal(f.batch.State,'Complete');},true);
  await test('A failure saving the external ID reconciles the existing message','reliability',async()=>{const f=new MailFixture();f.seedPrepared();f.fault('Save_created_draft_write',()=>{throw new Error('Injected SharePoint save failure');});await f.work();assert.equal(f.messages.length,1);assert.equal(f.rows[0].State,'Held');f.touch(f.rows[0],{State:'ReconcileRequested'});await f.work({runId:'reconcile-run'});assert.equal(f.posts.length,1);assert.equal(f.rows[0].State,'Drafted');},true);
  await test('Zero-result reconciliation never recreates','reliability',async()=>{const f=new MailFixture();f.seedPrepared(GOOD_ROW,{State:'ReconcileRequested',AttemptCount:1});f.batch.State='Held';await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('A manually sent tagged message is recovered without re-creating','reliability',async()=>{const f=new MailFixture();f.seedPrepared(GOOD_ROW,{State:'ReconcileRequested',AttemptCount:1});f.batch.State='Held';f.existingMessage(undefined,{isDraft:false});await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Drafted');assert.match(f.rows[0].ErrorNote,/no longer a draft/);},true);
  await test('Disabling mail at the last gate stops creation','boundary',async()=>{const f=new MailFixture();f.seedPrepared();f.fault('Read_precreate_controls',(_,x)=>{x.control.EnableMail=false;});await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('Removing an allowlisted address at the last gate stops creation','boundary',async()=>{const f=new MailFixture();f.seedPrepared();f.fault('Read_precreate_controls',(_,x)=>{x.control.AllowedRecipients='';});await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('Cancelling a batch at the last gate stops creation','boundary',async()=>{const f=new MailFixture();f.seedPrepared();f.fault('Read_precreate_batch',(_,x)=>{x.touch(x.batch,{State:'Cancelled'});});await f.work();assert.equal(f.posts.length,0);assert.equal(f.batch.State,'Cancelled');},true);
  await test('Changing snapshot during claim stops creation','boundary',async()=>{const f=new MailFixture();f.seedPrepared();f.fault('Read_precreate_row',(_,x)=>{x.touch(x.rows[0],{SnapshotJson:JSON.stringify({...GOOD_ROW,Body:'changed'})});});await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[0].State,'Held');},true);
  await test('A held batch preserves unrelated prepared rows during reconciliation','reliability',async()=>{const f=new MailFixture();f.seedPrepared(GOOD_ROW,{State:'ReconcileRequested',AttemptCount:1});f.seedPrepared({...GOOD_ROW,RowKey:'row-2'});f.batch.State='Held';await f.work();assert.equal(f.posts.length,0);assert.equal(f.rows[1].State,'Prepared');});
  await test('Inconsistent batch count holds before any mailbox action','boundary',async()=>{const f=new MailFixture();f.seedPrepared();f.batch.RowCount=2;await f.work();assert.equal(f.posts.length,0);assert.equal(f.calls.some(c=>c.connector==='shared_office365'),false);assert.equal(f.batch.State,'Held');},true);
  await test('Production mode retains manual drafts without test label','runtime',async()=>{const f=new MailFixture({controls:{TestMode:false}});f.seedPrepared({...GOOD_ROW,To:'client@example.test',Direction:'ltr'});await f.work();assert.equal(f.messages.length,1);assert.equal(f.messages[0].subject,GOOD_ROW.Subject);assert.equal(f.messages[0].body.content,GOOD_ROW.Body);assert.equal(f.messages[0].isDraft,true);});

  await test('Prepare readable audit tasks and an evidence folder before Planner publication','audit-preparation',async()=>{const f=new AuditFixture();const r=await f.prepare();assert.equal(r.status,'Succeeded',JSON.stringify(r.errors));assert.equal(f.engagement.State,'Prepared');assert.equal(f.tasks.length,2);assert.equal(f.folders.length,1);assert.ok(f.tasks.every(t=>t.Instructions.includes('/FAK-Evidence/E-1')));assert.equal(f.plannerCreates.length,0);assert.equal(f.tasks[0].DueAt,'2026-12-13T15:00:00.000Z');},true);
  await test('Preparation resumes a partial snapshot without copying changed templates','audit-preparation',async()=>{const f=new AuditFixture();f.fault(c=>c.name==='Create_task_row'&&JSON.parse(c.parameters['parameters/body']).TaskCode==='REVIEW',()=>{throw new Error('Injected second task row failure');});await f.prepare();assert.equal(f.engagement.State,'Preparing');assert.equal(f.tasks.length,1);f.lists['FAK-Templates'][1].TaskTitle='Changed template after freeze';await f.prepare({runId:'resume-prepare'});assert.equal(f.engagement.State,'Prepared');assert.equal(f.tasks.length,2);assert.equal(f.tasks[1].TaskTitle,'Review file');assert.equal(f.folders.length,1);},true);
  await test('An unresolved role holds preparation without publishing work','audit-preparation',async()=>{const f=new AuditFixture();f.lists['FAK-Roles'][0].AssigneeEmail='';await f.prepare();assert.equal(f.engagement.State,'Held');assert.equal(f.tasks.length,0);assert.equal(f.plannerCreates.length,0);},true);
  await test('A cyclic or forward template dependency holds the engagement','audit-preparation',async()=>{const f=new AuditFixture();f.lists['FAK-Templates'][0].DependsOn='REVIEW';await f.prepare();assert.equal(f.engagement.State,'Held');assert.equal(f.tasks.length,0);},true);
  await test('Israel summer offset and office closure move a Friday task to Monday','audit-preparation',async()=>{const f=new AuditFixture({engagement:{StartDate:'2026-07-03T00:00:00Z'}});f.lists['FAK-Calendar'].push({Id:1,WorkspaceKey:f.config.workspaceKey,Enabled:true,DateKey:'2026-07-05',ClosedDate:'2026-07-05T00:00:00Z',__v:1});await f.prepare();assert.equal(f.engagement.State,'Prepared');assert.equal(f.tasks[0].DueAt,'2026-07-06T14:00:00.000Z');});
  await test('An invalid workweek is held before task staging','audit-preparation',async()=>{const f=new AuditFixture({controls:{WorkDays:'0,1,7'}});await f.prepare();assert.equal(f.engagement.State,'Held');assert.equal(f.tasks.length,0);},true);
  await test('Audit pause prevents preparation and Planner work','audit-preparation',async()=>{const f=new AuditFixture({controls:{EnableAudit:false}});await f.prepare();await f.publish();assert.equal(f.tasks.length,0);assert.equal(f.plannerCreates.length,0);assert.equal(f.engagement.State,'Approved');},true);
  await test('Malformed or foreign frozen task snapshots are held before writes','audit-preparation',async()=>{for(const mutation of['malformed','foreign','bad-date']){const f=new AuditFixture();await f.prepare();const snapshot=JSON.parse(f.engagement.TemplateSnapshot);if(mutation==='foreign')snapshot[0].WorkspaceKey='22222222-2222-4222-8222-222222222222';if(mutation==='bad-date')snapshot[0].DueAt='not-a-date';f.touch(f.engagement,{State:'Preparing',TemplateSnapshot:mutation==='malformed'?'[{broken':JSON.stringify(snapshot)});f.lists['FAK-Tasks']=[];f.folders=[];await f.prepare({runId:'bad-snapshot'});assert.equal(f.engagement.State,'Held',mutation);assert.equal(f.tasks.length,0,mutation);assert.equal(f.folders.length,0,mutation);}},true);
  await test('Unexpected fields in a frozen snapshot fail its Parse JSON contract','audit-preparation',async()=>{const f=new AuditFixture();await f.prepare();const snapshot=JSON.parse(f.engagement.TemplateSnapshot);snapshot[0].UnexpectedAction='send';f.touch(f.engagement,{State:'Preparing',TemplateSnapshot:JSON.stringify(snapshot)});f.lists['FAK-Tasks']=[];f.folders=[];await f.prepare();assert.equal(f.engagement.State,'Held');assert.equal(f.tasks.length,0);assert.equal(f.folders.length,0);},true);
  await test('Existing task drift during resume is preserved and the engagement is held','audit-preparation',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Preparing'});f.touch(f.tasks[0],{TaskTitle:'Changed existing task'});await f.prepare();assert.equal(f.engagement.State,'Held');assert.equal(f.tasks[0].TaskTitle,'Changed existing task');assert.equal(f.tasks.length,2);},true);

  await test('Planner completion releases the next dependency and completes the engagement','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});let r=await f.publish();assert.equal(r.status,'Succeeded',JSON.stringify(r.errors));assert.equal(f.remoteTasks.length,1);assert.equal(f.tasks[1].State,'Planned');f.remoteTasks[0].percentComplete=100;r=await f.publish({runId:'handoff-run'});assert.equal(r.status,'Succeeded',JSON.stringify(r.errors));assert.equal(f.tasks[0].State,'Complete');assert.equal(f.remoteTasks.length,2);assert.equal(f.tasks[1].State,'Published');f.remoteTasks[1].percentComplete=100;await f.publish({runId:'finish-run'});assert.equal(f.engagement.State,'Complete');assert.ok(f.tasks.every(t=>t.State==='Complete'));},true);
  await test('Planner worker reruns preserve one external task per task row','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});await f.publish();await f.publish({runId:'second-publish'});assert.equal(f.remoteTasks.length,1);assert.equal(f.plannerCreates.length,1);},true);
  await test('SharePoint null representation of blank dependencies preserves root publication','planner-lifecycle',async()=>{const f=new AuditFixture({normalizeBlankNotes:true});const prepared=await f.prepare();assert.equal(prepared.status,'Succeeded',JSON.stringify(prepared.errors));assert.equal(f.engagement.State,'Prepared');f.touch(f.engagement,{State:'Active'});const result=await f.publish();assert.equal(result.status,'Succeeded',JSON.stringify(result.errors));assert.equal(f.remoteTasks.length,1);assert.equal(f.tasks[0].State,'Published');assert.equal(f.tasks[1].State,'Planned');},true);
  await test('An edited reviewed task is held before Planner creation','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});f.touch(f.tasks[0],{AssigneeEmail:'another@example.test'});await f.publish();assert.equal(f.tasks[0].State,'Held');assert.equal(f.remoteTasks.length,0);},true);
  await test('A lost Planner create response stays held and manual recovery links the original','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});f.fault('Create_Planner_task',(call,x)=>{x.planner(call);throw new Error('Injected 504 after Planner creation');});await f.publish();assert.equal(f.remoteTasks.length,1);assert.equal(f.tasks[0].State,'Held');await f.publish({runId:'no-blind-retry'});assert.equal(f.plannerCreates.length,1);const r=await f.recover(f.tasks[0].Id,f.remoteTasks[0].id,{runId:'manual-recovery'});assert.equal(r.status,'Succeeded',JSON.stringify(r.errors));assert.equal(f.tasks[0].ExternalId,f.remoteTasks[0].id);assert.equal(f.tasks[0].State,'Published');assert.equal(f.plannerCreates.length,1);},true);
  await test('A failure saving the Planner ID keeps the external task recoverable','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});f.fault('Persist_task_id',()=>{throw new Error('Injected SharePoint save failure');});await f.publish();assert.equal(f.remoteTasks.length,1);assert.equal(f.tasks[0].State,'Held');await f.recover(f.tasks[0].Id,f.remoteTasks[0].id);assert.equal(f.tasks[0].State,'Published');assert.equal(f.plannerCreates.length,1);},true);
  await test('A Planner description failure retains its persisted ID and holds the task','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});f.fault('Add_task_details',()=>{throw new Error('Injected details failure');});await f.publish();assert.equal(f.remoteTasks.length,1);assert.equal(f.tasks[0].State,'Held');assert.equal(f.tasks[0].ExternalId,f.remoteTasks[0].id);await f.recover(f.tasks[0].Id,f.remoteTasks[0].id);assert.equal(f.tasks[0].State,'Published');},true);
  await test('Planner recovery refuses a foreign plan and a changed ownership marker','planner-lifecycle',async()=>{for(const patch of[{planId:'foreign-plan'},{title:'Unmarked existing task'}]){const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});f.fault('Create_Planner_task',(call,x)=>{x.planner(call);throw new Error('Injected uncertain outcome');});await f.publish();Object.assign(f.remoteTasks[0],patch);const r=await f.recover(f.tasks[0].Id,f.remoteTasks[0].id);assert.equal(r.status,'Failed');assert.equal(f.tasks[0].State,'Held');assert.equal(f.tasks[0].ExternalId,undefined);}},true);
  await test('A stale Planner ETag claim causes no external create','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});f.fault('Claim_task',(_,x)=>{x.tasks[0].__v++;});await f.publish();assert.equal(f.plannerCreates.length,0);assert.equal(f.tasks[0].State,'Planned');},true);
  await test('Disabling audit at the last publication gate prevents Planner creation','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});f.fault('Read_publish_controls',(_,x)=>{x.control.EnableAudit=false;});await f.publish();assert.equal(f.plannerCreates.length,0);assert.equal(f.tasks[0].State,'Planned');assert.equal(f.tasks[1].State,'Planned');},true);
  await test('Reopening a completed task holds active dependent work for review','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});await f.publish();f.remoteTasks[0].percentComplete=100;await f.publish();assert.equal(f.remoteTasks.length,2);f.remoteTasks[0].percentComplete=0;await f.publish();assert.equal(f.engagement.State,'Held');assert.equal(f.tasks[0].State,'Published');assert.match(f.engagement.ErrorNote,/reopened/);assert.equal(f.remoteTasks.length,2);},true);
  await test('A deleted Planner task is held without creating a replacement','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});await f.publish();f.remoteTasks=[];await f.publish();assert.equal(f.tasks[0].State,'Held');assert.equal(f.plannerCreates.length,1);assert.equal(f.tasks[1].State,'Planned');},true);
  await test('A 30-minute unfinished Planner claim is held without retry','planner-lifecycle',async()=>{const f=new AuditFixture();await f.prepare();f.touch(f.engagement,{State:'Active'});f.touch(f.tasks[0],{State:'Claimed',ClaimedAt:'2026-12-13T06:00:00Z',AttemptCount:1});await f.publish();assert.equal(f.tasks[0].State,'Held');assert.equal(f.plannerCreates.length,0);},true);

  await test('Annual recurrence proposes one Draft period and is idempotent','recurrence',async()=>{const f=new AuditFixture();f.completePriorYear();const r=await f.recur();assert.equal(r.status,'Succeeded',JSON.stringify(r.errors));const proposed=f.lists['FAK-Engagements'][1];assert.equal(proposed.State,'Draft');assert.equal(proposed.EngagementKey,'acme|2026-01-01|2026-12-31');assert.equal(f.engagement.NextPeriodState,'Proposed');await f.recur({runId:'recurrence-repeat'});assert.equal(f.lists['FAK-Engagements'].length,2);assert.equal(f.tasks.length,0);assert.equal(f.plannerCreates.length,0);},true);
  await test('Disabled recurrence creates no proposal','recurrence',async()=>{const f=new AuditFixture({controls:{EnableRecurrence:false}});f.completePriorYear();await f.recur();assert.equal(f.lists['FAK-Engagements'].length,1);},true);
  await test('A future completed period does not propose prematurely','recurrence',async()=>{const f=new AuditFixture();f.touch(f.engagement,{State:'Complete'});await f.recur();assert.equal(f.lists['FAK-Engagements'].length,1);});
  await test('A fractional month cadence is held without a proposal','recurrence',async()=>{const f=new AuditFixture();f.completePriorYear();f.engagement.NextPeriodMonths=1.5;await f.recur();assert.equal(f.lists['FAK-Engagements'].length,1);assert.equal(f.engagement.NextPeriodState,'Held');},true);
  await test('A lost recurrence create response is reconciled by its reserved period key','recurrence',async()=>{const f=new AuditFixture();f.completePriorYear();f.fault('Create_draft_proposal',(call,x)=>{x.sharepoint(call);throw new Error('Injected response loss after proposal create');});await f.recur();assert.equal(f.lists['FAK-Engagements'].length,2);assert.equal(f.engagement.NextPeriodState,'Held');await f.recur({runId:'recurrence-reconcile'});assert.equal(f.lists['FAK-Engagements'].length,2);assert.equal(f.engagement.NextPeriodState,'Proposed');assert.equal(f.calls.filter(c=>c.name==='Create_draft_proposal').length,1);},true);
  await test('Zero-result recurrence reconciliation never retries the create','recurrence',async()=>{const f=new AuditFixture();f.completePriorYear();f.fault('Create_draft_proposal',()=>{throw new Error('Injected failure before proposal creation');});await f.recur();assert.equal(f.engagement.NextPeriodState,'Held');await f.recur({runId:'recurrence-zero'});assert.equal(f.lists['FAK-Engagements'].length,1);assert.equal(f.calls.filter(c=>c.name==='Create_draft_proposal').length,1);assert.equal(f.engagement.NextPeriodState,'Held');},true);
  await test('An existing period with a different source marker is not adopted','recurrence',async()=>{const f=new AuditFixture();f.completePriorYear();f.lists['FAK-Engagements'].push({...copy(f.engagement),Id:2,State:'Draft',EngagementKey:'acme|2026-01-01|2026-12-31',PreviousEngagementKey:'different-source'});await f.recur();assert.equal(f.lists['FAK-Engagements'].length,2);assert.equal(f.engagement.NextPeriodState,'Held');},true);
  await test('A foreign workspace engagement is left unchanged','recurrence',async()=>{const f=new AuditFixture();f.completePriorYear();f.engagement.WorkspaceKey='other-workspace';await f.recur();assert.equal(f.lists['FAK-Engagements'].length,1);assert.equal(f.engagement.NextPeriodState,'Off');},true);

  const categories = {};
  for (const result of tests) { categories[result.category] ||= { passed:0,total:0 }; categories[result.category].total++; if(result.status==='PASS')categories[result.category].passed++; }
  for (const category of Object.values(categories)) category.percent = Number((100*category.passed/category.total).toFixed(2));
  const passed=tests.filter(x=>x.status==='PASS').length,criticalFailures=tests.filter(x=>x.critical&&x.status==='FAIL').length;
  const executionGroups={};for(const t of tests){executionGroups[t.execution]||={passed:0,total:0};executionGroups[t.execution].total++;if(t.status==='PASS')executionGroups[t.execution].passed++;}for(const g of Object.values(executionGroups))g.percent=Number((100*g.passed/g.total).toFixed(2));
  const report={kitVersion:'3.0.0-prototype',evaluatedAt:new Date().toISOString(),fixtureClock:NOW,node:process.version,scope:'Offline execution of authored Workflow Definition Language using injected connector doubles, plus package and expression checks. This is not a tenant import or live connector certification.',overall:{passed,total:tests.length,percent:Number((100*passed/tests.length).toFixed(2)),criticalFailures,threshold:'Greater than 90% with zero critical failures',passedGate:passed/tests.length>0.9&&criticalFailures===0},executionGroups,categories,runtimeFlowCoverage:['02-prepare-engagements','03-planner-worker','04-stage-excel','05-draft-worker','06-recurrence-proposals','07-recover-task'],provisioningCoverage:'Static artifact checks only; actual SharePoint provisioning requires tenant acceptance.',liveTenant:{status:'NOT_RUN',importSave:'NOT_RUN',permissionsConnections:'NOT_RUN',sharePointAndExcel:'NOT_RUN',planner:'NOT_RUN',outlookDraftsAndReconciliation:'NOT_RUN',operatorAcceptance:'NOT_RUN'},durationMilliseconds:Number((performance.now()-started).toFixed(3)),tests};
  if(options.outputPath){fs.mkdirSync(path.dirname(options.outputPath),{recursive:true});fs.writeFileSync(options.outputPath,JSON.stringify(report,null,2)+'\n');}
  return report;
}

if(require.main===module)evaluateNative([], {outputPath:process.argv[2]}).then(report=>{process.stdout.write(JSON.stringify(report,null,2)+'\n');process.exitCode=report.overall.passedGate?0:1;}).catch(error=>{process.stderr.write(error.stack+'\n');process.exitCode=1;});
module.exports={CONFIG,GOOD_ROW,MailFixture,AuditFixture,odataFilter,walkActions,defaultFlows,evaluateNative};
