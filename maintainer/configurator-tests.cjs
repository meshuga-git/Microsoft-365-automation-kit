'use strict';

/**
 * Maintainer-only browser checks. Staff do not run this file or install Node.
 * Run: node configurator-tests.cjs [optional-built-START-HERE.html]
 * Uses an already installed Playwright and Chromium; no dependencies are shipped.
 */
const { test, before, after, beforeEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const { pathToFileURL } = require('node:url');
const { inflateRawSync } = require('node:zlib');
const { action, workflow, buildPackage } = require('./flow-package.cjs');

let playwright;
for (const location of [process.env.FAK_PLAYWRIGHT_PATH,'playwright','/opt/codex/runtimes/codex-primary-runtime/dependencies/node/node_modules/playwright'].filter(Boolean)) {
  try { playwright = require(location); break; } catch {}
}
if (!playwright) throw new Error('Playwright is not installed in the maintainer test environment.');

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'fak-configurator-'));
const fixturePath = path.join(tmp, 'START-HERE.html');
const testDefinition = workflow({
  Configuration: { type: 'Compose', inputs: { SiteUrl: '$$SITE_URL$$', TargetMailbox: '$$OWNER_EMAIL$$', WorkspaceKey: '$$WORKSPACE_KEY$$', BucketName: '$$BUCKET_NAME$$', GroupId: '$$GROUP_ID$$', PlanId: '$$PLAN_ID$$', SitePath: '$$SITE_PATH$$', ExcelDrive: '$$EXCEL_DRIVE$$' }, runAfter: {} },
  Read_site: action('shared_sharepointonline', 'HttpRequest', { dataset: '$$SITE_URL$$', 'parameters/method': 'GET', 'parameters/uri': '_api/web?$select=Id' }, { Configuration: ['Succeeded'] }),
  Draft_payload: { type: 'Compose', inputs: { subject: 'Artificial test only', body: { contentType: 'Text', content: 'שלום' } }, runAfter: { Read_site: ['Succeeded'] } },
  Draft_message: action('shared_office365', 'HttpRequest', { Uri: "@concat('https://graph.microsoft.com/v1.0/users/',uriComponent(outputs('Configuration')?['TargetMailbox']),'/messages')", Method: 'POST', Body: "@string(outputs('Draft_payload'))", ContentType: 'application/json' }, { Draft_payload: ['Succeeded'] }, { retryPolicy: { type: 'none' } })
});
const built = buildPackage({ key: '01-test-flow', displayName: 'FAK · Test flow', definition: testDefinition });
const payload = { version: '3.0.0-browser-test', packages: [{ key: '01-test-flow', displayName: 'FAK · Test flow', files: built.files }], guideHtml: '<h3>Test installation guide</h3><p>Use artificial data.</p><script>window.unwanted=true;</script><a href="javascript:alert(1)">Bad link</a><img src="https://invalid.example/test.png" onerror="window.unwanted=true">' };
const source = fs.readFileSync(path.join(__dirname, 'configurator.html'), 'utf8');
fs.writeFileSync(fixturePath, source.replace('/*__KIT_PAYLOAD__*/', () => JSON.stringify(payload).replaceAll('<', '\\u003c')));
const expectedSettings = { siteUrl: 'https://example.sharepoint.com/sites/FAK-Test', planId: 'AbCdefGHijkLmNopqRsTuVwxYZ12', bucketName: 'FAK', ownerEmail: 'operator@example.co.il', groupId: '12345678-1234-4234-8234-123456789012', excelDrive: 'SELECT_IN_DESIGNER', workspaceKey: 'b2b674a9-d1d1-4d34-aa61-38aa366eb2f0' };
let browser, page;
const errors = [];
const requests = [];

/** Independent ZIP reader for downloaded files; does not use the UI ZIP code. */
function readZip(buffer) {
  const files = {};
  let end = -1;
  for (let p = buffer.length - 22; p >= Math.max(0, buffer.length - 65557); p--) if (buffer.readUInt32LE(p) === 0x06054b50) { end = p; break; }
  assert.ok(end >= 0, 'End-of-central-directory record exists');
  const count = buffer.readUInt16LE(end + 10);
  let p = buffer.readUInt32LE(end + 16);
  for (let i = 0; i < count; i++) {
    assert.equal(buffer.readUInt32LE(p), 0x02014b50);
    const method = buffer.readUInt16LE(p + 10), crc = buffer.readUInt32LE(p + 16), compressedSize = buffer.readUInt32LE(p + 20), rawSize = buffer.readUInt32LE(p + 24), nameLength = buffer.readUInt16LE(p + 28), extraLength = buffer.readUInt16LE(p + 30), commentLength = buffer.readUInt16LE(p + 32), localOffset = buffer.readUInt32LE(p + 42);
    const name = buffer.subarray(p + 46, p + 46 + nameLength).toString('utf8');
    assert.equal(buffer.readUInt32LE(localOffset), 0x04034b50);
    const start = localOffset + 30 + buffer.readUInt16LE(localOffset + 26) + buffer.readUInt16LE(localOffset + 28);
    const compressed = buffer.subarray(start, start + compressedSize), raw = method === 0 ? compressed : inflateRawSync(compressed);
    assert.equal(raw.length, rawSize);
    let expectedCrc = -1;
    for (const byte of raw) { expectedCrc ^= byte; for (let j = 0; j < 8; j++) expectedCrc = expectedCrc & 1 ? 0xedb88320 ^ (expectedCrc >>> 1) : expectedCrc >>> 1; }
    assert.equal((expectedCrc ^ -1) >>> 0, crc);
    assert.ok(!Object.hasOwn(files, name)); files[name] = raw;
    p += 46 + nameLength + extraLength + commentLength;
  }
  return files;
}

async function fill(settings = expectedSettings) {
  await page.locator('#advanced').evaluate(el => { el.open = true; });
  for (const [field, value] of Object.entries(settings)) await page.locator(`#${field}`).fill(value);
}

before(async () => {
  browser = await playwright.chromium.launch({ headless: true, executablePath: process.env.FAK_CHROMIUM_PATH || '/tmp/chromium', args: ['--no-sandbox','--disable-dev-shm-usage'] });
  page = await browser.newPage({ acceptDownloads: true, viewport: { width: 1280, height: 980 } });
  page.on('pageerror', error => errors.push(error.message));
  await page.route('**/*', route => { const url = route.request().url(); if (url.startsWith('file:')) return route.continue(); requests.push(url); return route.abort(); });
});
beforeEach(async () => { await page.goto(pathToFileURL(fixturePath).href); await page.waitForFunction(() => !!window.FirmKit); });
after(async () => { await browser?.close(); console.log(`Browser evidence directory: ${tmp}`); });

test('Self-contained file opens with no Node prompt, no script errors and no network request', async () => {
  assert.match(await page.locator('h1').textContent(), /test workspace/);
  assert.match(await page.locator('.intro').textContent(), /without installing Node.js/);
  assert.equal(await page.locator('#packages li').count(), 1);
  assert.equal(await page.evaluate(() => window.unwanted), undefined);
  assert.equal(await page.locator('#guide-content script,#guide-content img').count(), 0);
  assert.equal(await page.locator('#guide-content a').getAttribute('href'), null);
  assert.deepEqual(errors, []); assert.deepEqual(requests, []);
});

test('Missing input is explained and focuses the first invalid field', async () => {
  await page.locator('#run-checks').click();
  assert.equal(await page.locator('#siteUrl').getAttribute('aria-invalid'), 'true');
  assert.equal(await page.evaluate(() => document.activeElement.id), 'siteUrl');
  assert.match(await page.locator('#check-status').textContent(), /highlighted fields/);
});

test('Site page and Planner link normalize to correct destinations and extract the group', async () => {
  const result = await page.evaluate(() => ({ site: FirmKit.parseSite('https://EXAMPLE.sharepoint.com/sites/FAK-Test/SitePages/Home.aspx?mode=read'), plan: FirmKit.parsePlan('https://planner.cloud.microsoft/webui/plan/AbCdefGHijkLmNopqRsTuVwxYZ12/view/board?groupId=12345678-1234-4234-8234-123456789012') }));
  assert.equal(result.site.siteUrl, expectedSettings.siteUrl); assert.equal(result.site.sitePath, '/sites/FAK-Test');
  assert.equal(result.plan.planId, expectedSettings.planId); assert.equal(result.plan.groupId, expectedSettings.groupId);
  const legacy = await page.evaluate(() => FirmKit.parsePlan('https://tasks.office.com/example.onmicrosoft.com/Home/Planner#/plantaskboard?planId=AbCdefGHijkLmNopqRsTuVwxYZ12'));
  assert.equal(legacy.planId, expectedSettings.planId);
});

test('Hebrew site and bucket names survive settings and recursive replacement', async () => {
  await fill({ ...expectedSettings, siteUrl: 'https://example.sharepoint.com/sites/בדיקה', bucketName: 'ביקורת שנתית' });
  const result = await page.evaluate(() => { const r = FirmKit.readSettings(); return { ...r, packages: r.valid ? FirmKit.configuredPackages(r.settings) : [] }; });
  assert.equal(result.valid, true); assert.equal(result.settings.bucketName, 'ביקורת שנתית');
  assert.equal(decodeURIComponent(result.settings.sitePath), '/sites/בדיקה');
  assert.match(JSON.stringify(result.packages), /ביקורת שנתית/);
  assert.doesNotMatch(JSON.stringify(result.packages), /\$\$[A-Z0-9_]+\$\$/);
});

test('Malformed or foreign destinations, recipient lists and zero workspace identities fail', async () => {
  const rejected = await page.evaluate(() => {
    const site = ['http://example.sharepoint.com/sites/Pilot','https://example.sharepoint.com.evil.example/sites/Pilot','https://user:pass@example.sharepoint.com/sites/Pilot','https://example.sharepoint.com/'];
    const plan = ['https://evil.example/plan/AbCdefGHijkLmNopqRsTuVwxYZ12','short','../../some-path'];
    return site.every(x=>{try{FirmKit.parseSite(x);return false;}catch{return true;}})&&plan.every(x=>{try{FirmKit.parsePlan(x);return false;}catch{return true;}});
  }); assert.equal(rejected, true);
  await fill({ ...expectedSettings, ownerEmail:'a@example.co.il;b@example.co.il', workspaceKey:'00000000-0000-0000-0000-000000000000' });
  const result=await page.evaluate(()=>FirmKit.readSettings());assert.equal(result.valid,false);assert.ok(result.errors.ownerEmail);assert.ok(result.errors.workspaceKey);
});

test('Configured package passes local structure, connection and no-send checks', async () => {
  await fill(); await page.locator('#run-checks').click();
  assert.equal(await page.locator('#checks .fail').count(),0);
  assert.equal(await page.locator('#checks .pass').count(),6);
  assert.match(await page.locator('#check-status').textContent(), /remain untested/);
});

test('Send action, unsafe POST route, automatic create retry and missing mappings are detected', async () => {
  await fill();
  const results=await page.evaluate(()=>{
    const settings=FirmKit.readSettings().settings,pristine=FirmKit.configuredPackages(settings);
    const run=(change)=>{const p=structuredClone(pristine);const entry=Object.entries(p[0].files).find(([n])=>n.endsWith('/definition.json'));change(entry[1],p[0]);return FirmKit.inspectPackages(p,settings);};
    return [
      run(w=>{w.properties.definition.actions.Draft_message.inputs.host.operationId='SendDraftEmail';}),
      run(w=>{w.properties.definition.actions.Draft_message.inputs.parameters.Uri='https://graph.microsoft.com/v1.0/me/sendMail';}),
      run(w=>{delete w.properties.definition.actions.Draft_message.inputs.retryPolicy;}),
      run((w,p)=>{const n=Object.keys(p.files).find(n=>n.endsWith('/connectionsMap.json'));p.files[n].shared_office365='missing';})
    ];
  });
  assert.ok(results[0].mail.length);assert.ok(results[1].mail.length);assert.ok(results[2].mail.length);assert.ok(results[3].connections.length);
});

test('Draft-recovery GET with encoded mailbox and filter is recognized', async () => {
  await fill();
  const issues=await page.evaluate(()=>{
    const settings=FirmKit.readSettings().settings,p=FirmKit.configuredPackages(settings),w=Object.entries(p[0].files).find(([n])=>n.endsWith('/definition.json'))[1];
    const a=w.properties.definition.actions.Draft_message;a.inputs.parameters.Method='GET';a.inputs.parameters.Uri="@concat('https://graph.microsoft.com/v1.0/users/', uriComponent(outputs('Configuration')?['TargetMailbox']), '/messages?$top=2&$filter=', uriComponent('isDraft eq true'))";
    return FirmKit.inspectPackages(p,settings);
  });assert.equal(issues.mail.length,0);
});

test('Downloading an incomplete configuration reports the missing fields', async () => {
  await page.locator('#download').click();
  assert.match(await page.locator('#download-status').textContent(), /highlighted checks/);
  assert.equal(await page.evaluate(()=>document.activeElement.id),'siteUrl');
});

test('Actual browser ZIP download contains valid inner import ZIP and nonsecret settings', async () => {
  await fill();
  const pending=page.waitForEvent('download');await page.locator('#download').click();const download=await pending;
  const target=path.join(tmp,'downloaded-deployment.zip');await download.saveAs(target);
  const outer=readZip(fs.readFileSync(target));assert.deepEqual(Object.keys(outer).sort(),['01-test-flow.zip','READ-ME-FIRST.txt','deployment-settings.json']);
  const settings=JSON.parse(outer['deployment-settings.json']);assert.equal(settings.configuration.workspaceKey,expectedSettings.workspaceKey);assert.equal(settings.configuration.schedulesEnabled,false);assert.equal(settings.configuration.draftsOnly,true);
  const inner=readZip(outer['01-test-flow.zip']);assert.equal(Object.keys(inner).length,5);
  const serialized=Object.values(inner).map(b=>b.toString('utf8')).join('\n');assert.doesNotMatch(serialized,/\$\$[A-Z0-9_]+\$\$/);assert.match(serialized,/operator@example\.co\.il/);
  const manifest=JSON.parse(inner['manifest.json']);assert.equal(Object.values(manifest.resources).find(r=>r.type==='Microsoft.Flow/flows').suggestedCreationType,'New');
  assert.deepEqual(requests,[]);
});

test('Settings save and reload preserve the workspace; invalid load cannot overwrite the form', async () => {
  await fill(); const pending=page.waitForEvent('download');await page.locator('#save-settings').click();const download=await pending;const dest=path.join(tmp,'saved-settings.json');await download.saveAs(dest);
  await page.locator('#ownerEmail').fill('changed@example.co.il');await page.locator('#load-file').setInputFiles(dest);await page.waitForFunction(()=>document.getElementById('settings-status').textContent.includes('loaded'));
  assert.equal(await page.locator('#ownerEmail').inputValue(),expectedSettings.ownerEmail);assert.equal(await page.locator('#workspaceKey').inputValue(),expectedSettings.workspaceKey);
  const bad=JSON.parse(fs.readFileSync(dest,'utf8'));bad.configuration.draftsOnly=false;
  await page.locator('#load-file').setInputFiles({name:'invalid.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(bad))});await page.waitForFunction(()=>document.getElementById('settings-status').textContent.includes('not a valid'));
  assert.equal(await page.locator('#ownerEmail').inputValue(),expectedSettings.ownerEmail);
});

test('Hebrew toggle changes direction and retains entered values', async () => {
  await fill();await page.locator('#language').click();assert.equal(await page.locator('html').getAttribute('dir'),'rtl');assert.match(await page.locator('h1').textContent(),/סביבת הניסוי/);assert.equal(await page.locator('#ownerEmail').inputValue(),expectedSettings.ownerEmail);await page.locator('#run-checks').click();assert.equal(await page.locator('#checks .fail').count(),0);
});

test('Narrow layout has no horizontal document overflow and no hidden essential controls', async () => {
  await page.setViewportSize({width:390,height:844});
  assert.ok(await page.evaluate(()=>document.documentElement.scrollWidth<=window.innerWidth+1));
  assert.equal(await page.locator('#download').isVisible(),true);await page.screenshot({path:path.join(tmp,'configurator-mobile.png'),fullPage:true});
  await page.setViewportSize({width:1280,height:980});await page.screenshot({path:path.join(tmp,'configurator-desktop.png'),fullPage:true});
});

test('Existing-flow review detects nested SendDraftEmail and connector HTTP send routes',async()=>{
  const result=await page.evaluate(()=>FirmKit.reviewExistingFlow(JSON.stringify({properties:{definition:{triggers:{manual:{type:'Request',kind:'Button'}},actions:{Branch:{type:'If',actions:{Send_draft:{type:'OpenApiConnection',inputs:{host:{operationId:'SendDraftEmail'},parameters:{messageId:'secret-message-id'}}}},else:{actions:{Http_send:{type:'OpenApiConnection',inputs:{host:{apiId:'/providers/Microsoft.PowerApps/apis/shared_office365',operationId:'HttpRequest'},parameters:{Method:'POST',Uri:'https://graph.microsoft.com/v1.0/me/messages/secret-message-id/send',Body:'SECRET-BODY'}}}}}}}}}}),{draftsOnly:true}));
  assert.equal(result.counts.sendActions,2);assert.equal(result.counts.errors,2);assert.ok(result.findings.some(f=>f.where==='Branch/else/Http_send'));
  assert.doesNotMatch(JSON.stringify(result),/SECRET-BODY|secret-message-id/);
});

test('Existing-flow review finds parameter-prefixed HTTP sends, drafts and dynamic destinations',async()=>{
  const result=await page.evaluate(()=>FirmKit.reviewExistingFlow(JSON.stringify({triggers:{manual:{type:'Request'}},actions:{Send:{type:'OpenApiConnection',inputs:{host:{operationId:'HttpRequest'},parameters:{'parameters/method':'POST','parameters/uri':'https://graph.microsoft.com/v1.0/me/sendMail'}}},Draft:{type:'OpenApiConnection',inputs:{host:{operationId:'HttpRequest'},parameters:{Method:'POST',Uri:'https://graph.microsoft.com/v1.0/me/messages'}}},Dynamic:{type:'Http',inputs:{method:'POST',uri:"@variables('Endpoint')"}}}})));
  assert.equal(result.counts.sendActions,1);assert.equal(result.counts.draftActions,1);assert.ok(result.findings.some(f=>f.code==='HTTP_DYNAMIC_DESTINATION'));assert.ok(result.findings.some(f=>f.code==='CREATE_RETRY'&&f.where==='Draft'));
});

test('Existing-flow malformed JSON is rejected visibly and no stale report remains',async()=>{
  await page.locator('#flow-file').setInputFiles({name:'bad.json',mimeType:'application/json',buffer:Buffer.from('{ bad JSON')});
  await page.waitForFunction(()=>document.getElementById('flow-status').textContent.includes('not valid JSON'));
  assert.equal(await page.locator('#save-review').isDisabled(),true);assert.equal(await page.locator('#findings-wrap').isVisible(),false);
});

test('Existing-flow review produces a downloadable report without connector input values',async()=>{
  const flow={triggers:{manual:{type:'Request',kind:'Button'}},actions:{Send_message:{type:'OpenApiConnection',inputs:{host:{operationId:'SendEmailV2'},parameters:{'emailMessage/To':'someone@example.com','emailMessage/Body':'VERY-PRIVATE-CONTENT',Authorization:'SECRET-TOKEN'}}}}};
  await page.locator('#flow-file').setInputFiles({name:'definition.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(flow))});await page.waitForFunction(()=>!document.getElementById('save-review').disabled);
  assert.match(await page.locator('#flow-status').textContent(),/no existing flow was changed/);
  const pending=page.waitForEvent('download');await page.locator('#save-review').click();const d=await pending;const dest=path.join(tmp,'existing-flow-review.json');await d.saveAs(dest);const output=fs.readFileSync(dest,'utf8');assert.doesNotMatch(output,/VERY-PRIVATE-CONTENT|SECRET-TOKEN|someone@example\.com/);const report=JSON.parse(output);assert.equal(report.counts.sendActions,1);assert.equal(report.sourceHash.length,64);
});

test('Final page contains no unexpected script or network errors', async () => {assert.deepEqual(errors,[]);assert.deepEqual(requests,[]);});

if(process.argv[2])test('Supplied built artifact opens and passes offline package checks with sample configuration',async()=>{
  const artifact=path.resolve(process.argv[2]);await page.goto(pathToFileURL(artifact).href);await page.waitForFunction(()=>!!window.FirmKit);await fill();const result=await page.evaluate(()=>FirmKit.runChecks());assert.equal(result.valid,true,JSON.stringify(result.checks));assert.deepEqual(errors,[]);
});
