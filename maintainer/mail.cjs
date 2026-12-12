'use strict';

/** Native Power Automate mail flows. Node is used only to build the import ZIPs. */
const { action, manualTrigger, workflow } = require('./flow-package.cjs');

const MAIL_PROPERTY = 'String {75efec5a-e509-426b-aa53-5a899df8f3f9} Name FAKWorkKey';
const LISTS = Object.freeze({ settings: 'FAK-Settings', batches: 'FAK-MailBatches', rows: 'FAK-MailRows', input: 'FAK-MailInput' });
const NONE = { type: 'none' };
const ok = name => ({ [name]: ['Succeeded'] });
const failed = name => ({ [name]: ['Failed', 'TimedOut'] });
const expr = value => `@${value}`;
const quote = value => `'${String(value).replaceAll("'", "''")}'`;
const body = name => `body('${name}')`;
const data = name => `${body(name)}?['d']`;
const rows = name => `${data(name)}?['results']`;
const etag = name => expr(`${data(name)}?['__metadata']?['etag']`);
const itemUrl = (list, id) => `@concat('_api/web/lists/GetByTitle(''${list}'')/items(', string(${id}), ')')`;
const fixedList = list => `_api/web/lists/GetByTitle('${list}')/items`;
const compose = (inputs, runAfter = {}) => ({ type: 'Compose', inputs, runAfter });
const condition = (expression, yes, no = {}, runAfter = {}) => ({ type: 'If', expression: expr(expression), actions: yes, else: { actions: no }, runAfter });
const scope = (actions, runAfter = {}) => ({ type: 'Scope', actions, runAfter });
const each = (array, actions, runAfter = {}) => ({ type: 'Foreach', foreach: expr(array), actions, runAfter, runtimeConfiguration: { concurrency: { repetitions: 1 } } });
const query = (from, where, runAfter = {}) => ({ type: 'Query', inputs: { from: expr(from), where: expr(where) }, runAfter });
const terminate = (message, code = 'FAKValidation') => ({ type: 'Terminate', inputs: { runStatus: 'Failed', runError: { code, message } }, runAfter: {} });
const eQuote = value => `replace(string(${value}), decodeUriComponent('%27'), decodeUriComponent('%27%27'))`;

function settings(config) {
  return {
    SiteUrl: config.siteUrl,
    WorkspaceKey: config.workspaceKey,
    TargetMailbox: String(config.ownerEmail || '').trim().toLowerCase(),
    InputFolder: `/${LISTS.input}/`,
    ExcelDrive: config.excelDrive || 'SELECT_FAK_MAIL_INPUT_LIBRARY_AFTER_IMPORT',
    MailProperty: MAIL_PROPERTY,
    HardMaxRows: 100
  };
}

function sp(uri, method = 'GET', requestBody, match, runAfter = {}) {
  const headers = { Accept: 'application/json;odata=verbose' };
  if (method !== 'GET') headers['Content-Type'] = 'application/json;odata=nometadata';
  if (match) { headers['IF-MATCH'] = match; headers['X-HTTP-Method'] = 'MERGE'; }
  const parameters = { dataset: "@outputs('Configuration')?['SiteUrl']", 'parameters/method': method, 'parameters/uri': uri, 'parameters/headers': headers };
  if (requestBody !== undefined) parameters['parameters/body'] = requestBody;
  return action('shared_sharepointonline', 'HttpRequest', parameters, runAfter, { retryPolicy: NONE });
}

function mail(uri, method = 'GET', requestBody, runAfter = {}) {
  const parameters = { Uri: uri, Method: method, ContentType: 'application/json', CustomHeader1: 'Prefer: IdType="ImmutableId"' };
  if (requestBody !== undefined) parameters.Body = requestBody;
  return action('shared_office365', 'HttpRequest', parameters, runAfter, { retryPolicy: NONE });
}

function update(prefix, list, id, readName, value, runAfter = {}) {
  return {
    [`${prefix}_payload`]: compose(value, runAfter),
    [prefix]: sp(itemUrl(list, id), 'POST', `@string(outputs('${prefix}_payload'))`, etag(readName), ok(`${prefix}_payload`))
  };
}

function settingsUri() {
  return `${fixedList(LISTS.settings)}?$filter=Title%20eq%20'Control'&$top=2`;
}

function controlsRead(name, after) { return { [name]: sp(settingsUri(), 'GET', undefined, undefined, after) }; }
function controls(name) { return `first(${rows(name)})`; }

function validControls(name) {
  return `and(equals(length(${rows(name)}),1),equals(${controls(name)}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey']),greaterOrEquals(int(coalesce(${controls(name)}?['MaxMailRows'],0)),1),lessOrEquals(int(coalesce(${controls(name)}?['MaxMailRows'],0)),100))`;
}

function batchRowsUri(batchExpression, top = 101) {
  return `@concat('_api/web/lists/GetByTitle(''${LISTS.rows}'')/items?$filter=BatchKey%20eq%20%27', uriComponent(${eQuote(batchExpression)}), '%27&$top=${top}')`;
}

function standardRowSelect() {
  const trim = field => `@trim(string(coalesce(item()?['${field}'],'')))`;
  return {
    RowKey: "@toLower(trim(string(coalesce(item()?['RowKey'],''))))",
    To: "@toLower(trim(string(coalesce(item()?['To'],''))))",
    Subject: trim('Subject'), Body: "@string(coalesce(item()?['Body'],''))",
    Direction: "@toLower(trim(string(coalesce(item()?['Direction'],'ltr'))))",
    Cc: trim('Cc'), Bcc: trim('Bcc'), AttachmentPaths: trim('AttachmentPaths')
  };
}

/** A deliberately small supported email-address subset; Outlook remains the final validator. */
function validEmail(value) {
  const checks = [
    `greater(length(${value}),3)`, `lessOrEquals(length(${value}),254)`,
    `equals(length(split(${value},'@')),2)`, `not(empty(first(split(${value},'@'))))`,
    `contains(last(split(${value},'@')),'.')`, `not(startsWith(last(split(${value},'@')),'.'))`,
    `not(endsWith(last(split(${value},'@')),'.'))`, `not(contains(${value},'..'))`
  ];
  for (const forbidden of [';', ',', ' ', '<', '>', '"', ':', '/', '\\']) checks.push(`not(contains(${value},${quote(forbidden)}))`);
  for (const hex of ['%09', '%0A', '%0D']) checks.push(`not(contains(${value},decodeUriComponent('${hex}')))`);
  return `and(${checks.join(',')})`;
}

function allowedRecipient(value, controlName) {
  return `or(equals(${controls(controlName)}?['TestMode'],false),contains(split(toLower(replace(string(coalesce(${controls(controlName)}?['AllowedRecipients'],'')),' ','')),';'),toLower(${value})))`;
}

function validSnapshot(value = 'item()', controlName = 'Read_controls') {
  return `and(not(empty(${value}?['RowKey'])),lessOrEquals(length(${value}?['RowKey']),64),${validEmail(`${value}?['To']`)},not(empty(${value}?['Subject'])),lessOrEquals(length(${value}?['Subject']),230),not(contains(${value}?['Subject'],decodeUriComponent('%0A'))),not(contains(${value}?['Subject'],decodeUriComponent('%0D'))),not(empty(trim(${value}?['Body']))),lessOrEquals(length(${value}?['Body']),12000),contains(createArray('ltr','rtl'),${value}?['Direction']),empty(${value}?['Cc']),empty(${value}?['Bcc']),empty(${value}?['AttachmentPaths']),${allowedRecipient(`${value}?['To']`, controlName)})`;
}

function stageExcel(config) {
  const batchId = "int(triggerBody()?['BatchItemId'])";
  const batch = data('Read_batch');
  const stageClaim = { State: 'Staging', ClaimRun: "@workflow()?['run']?['name']", StartedAt: '@utcNow()', ErrorNote: '' };
  const stagedRow = {
    Title: "@concat(items('Stage_each_row')?['RowKey'],' — ',substring(items('Stage_each_row')?['Subject'],0,min(length(items('Stage_each_row')?['Subject']),170)))",
    WorkKey: "@concat(outputs('Configuration')?['WorkspaceKey'],'|mail|',string(body('Read_batch')?['d']?['Id']),'|',items('Stage_each_row')?['RowKey'])",
    WorkspaceKey: "@outputs('Configuration')?['WorkspaceKey']",
    BatchKey: expr(`${batch}?['BatchKey']`), RowKey: "@items('Stage_each_row')?['RowKey']",
    ToEmail: "@items('Stage_each_row')?['To']", CcEmail: '', BccEmail: '',
    Subject: "@items('Stage_each_row')?['Subject']", MailBody: "@items('Stage_each_row')?['Body']",
    Direction: "@items('Stage_each_row')?['Direction']", TargetMailbox: "@outputs('Configuration')?['TargetMailbox']",
    SnapshotJson: "@string(items('Stage_each_row'))", State: 'Prepared', AttemptCount: 0, ErrorNote: ''
  };
  const markHeld = (prefix, after = {}, reason = 'Staging did not finish. Review this flow run. Correct the input and use a new batch; do not approve partially staged rows.') => ({
    [`${prefix}_read`]: sp(itemUrl(LISTS.batches, batchId), 'GET', undefined, undefined, after),
    [`${prefix}_owned`]: condition(
      `and(equals(${data(`${prefix}_read`)}?['ClaimRun'],workflow()?['run']?['name']),equals(${data(`${prefix}_read`)}?['State'],'Staging'))`,
      update(`${prefix}_write`, LISTS.batches, batchId, `${prefix}_read`, { State: 'Held', ErrorNote: reason }),
      {}, ok(`${prefix}_read`))
  });
  const goodRows = {
    Stage_each_row: each("body('Normalize_rows')", {
      Stage_row_payload: compose(stagedRow),
      Stage_row: sp(fixedList(LISTS.rows), 'POST', "@string(outputs('Stage_row_payload'))", undefined, ok('Stage_row_payload'))
    }),
    Read_batch_before_review: sp(itemUrl(LISTS.batches, batchId), 'GET', undefined, undefined, ok('Stage_each_row')),
    Publish_only_own_stage: condition(
      `and(equals(${data('Read_batch_before_review')}?['State'],'Staging'),equals(${data('Read_batch_before_review')}?['ClaimRun'],workflow()?['run']?['name']))`,
      update('Publish_for_review', LISTS.batches, batchId, 'Read_batch_before_review', {
        State: 'Review', RowCount: "@length(body('Normalize_rows'))", SourceFileId: "@body('Read_source_before')?['Id']",
        SourceETag: "@body('Read_source_before')?['ETag']", SourceVersion: "@string(coalesce(body('Read_source_properties')?['{VersionNumber}'],''))",
        SnapshotAt: '@utcNow()', ErrorNote: 'Review every staged row. To proceed, set this batch State to Approved. The worker uses the staged snapshot and does not read Excel again.'
      }), {}, ok('Read_batch_before_review'))
  };
  const stageScope = {
    Read_source_before: action('shared_sharepointonline', 'GetFileMetadataByPath', {
      dataset: "@outputs('Configuration')?['SiteUrl']", path: expr(`${batch}?['SourcePath']`)
    }),
    Read_source_properties: action('shared_sharepointonline', 'GetFileItem', {
      dataset: "@outputs('Configuration')?['SiteUrl']", table: LISTS.input, id: "@body('Read_source_before')?['ItemId']"
    }, ok('Read_source_before')),
    Read_Excel_rows: action('shared_excelonlinebusiness', 'GetItems', {
      source: "@outputs('Configuration')?['SiteUrl']", drive: "@outputs('Configuration')?['ExcelDrive']",
      file: "@body('Read_source_before')?['Id']", table: expr(`coalesce(${batch}?['TableName'],'MailQueue')`), '$top': 101
    }, ok('Read_source_properties'), { runtimeConfiguration: { paginationPolicy: { minimumItemCount: 101 } } }),
    Read_source_after: action('shared_sharepointonline', 'GetFileMetadataByPath', {
      dataset: "@outputs('Configuration')?['SiteUrl']", path: expr(`${batch}?['SourcePath']`)
    }, ok('Read_Excel_rows')),
    Normalize_rows: { type: 'Select', inputs: { from: "@body('Read_Excel_rows')?['value']", select: standardRowSelect() }, runAfter: ok('Read_source_after') },
    Invalid_rows: query("body('Normalize_rows')", `not(${validSnapshot()})`, ok('Normalize_rows')),
    Invalid_row_keys: { type: 'Select', inputs: { from: "@body('Invalid_rows')", select: "@item()?['RowKey']" }, runAfter: ok('Invalid_rows') },
    Select_row_keys: { type: 'Select', inputs: { from: "@body('Normalize_rows')", select: "@item()?['RowKey']" }, runAfter: ok('Invalid_row_keys') },
    Validate_entire_batch: condition(
      `and(greater(length(body('Normalize_rows')),0),lessOrEquals(length(body('Normalize_rows')),int(${controls('Read_controls')}?['MaxMailRows'])),empty(body('Invalid_rows')),equals(length(union(body('Select_row_keys'),body('Select_row_keys'))),length(body('Select_row_keys'))),not(empty(body('Read_source_before')?['ETag'])),equals(body('Read_source_before')?['ETag'],body('Read_source_after')?['ETag']),equals(body('Read_source_before')?['Id'],body('Read_source_after')?['Id']),contains(first(body('Read_Excel_rows')?['value']),'RowKey'),contains(first(body('Read_Excel_rows')?['value']),'To'),contains(first(body('Read_Excel_rows')?['value']),'Subject'),contains(first(body('Read_Excel_rows')?['value']),'Body'),contains(first(body('Read_Excel_rows')?['value']),'Direction'),contains(first(body('Read_Excel_rows')?['value']),'Cc'),contains(first(body('Read_Excel_rows')?['value']),'Bcc'),contains(first(body('Read_Excel_rows')?['value']),'AttachmentPaths'))`,
      goodRows, markHeld('Invalid_stage', {}, `@concat('Staging validation failed. Rows received: ',string(length(body('Normalize_rows'))),'; configured limit: ',string(${controls('Read_controls')}?['MaxMailRows']),'; invalid row identifiers: ',join(body('Invalid_row_keys'),', '),'; duplicate row identifiers: ',string(not(equals(length(union(body('Select_row_keys'),body('Select_row_keys'))),length(body('Select_row_keys'))))),'; workbook changed while reading: ',string(not(equals(body('Read_source_before')?['ETag'],body('Read_source_after')?['ETag']))),'. Required template columns are RowKey, To, Subject, Body, Direction, Cc, Bcc, AttachmentPaths. Use one allowed recipient per row; Cc, Bcc and AttachmentPaths must be blank. Correct the workbook and use a new batch.')`), ok('Select_row_keys'))
  };
  const actions = {
    Configuration: compose(settings(config)),
    ...controlsRead('Read_controls', ok('Configuration')),
    Check_controls: condition(validControls('Read_controls'), {}, { Stop_invalid_controls: terminate('The dedicated Settings Control item is missing, duplicated, belongs to a different workspace, or MaxMailRows is outside 1–100.') }, ok('Read_controls')),
    Read_batch: sp(itemUrl(LISTS.batches, batchId), 'GET', undefined, undefined, ok('Check_controls')),
    Check_batch: condition(
      `and(greater(${batchId},0),equals(${batch}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey']),equals(${batch}?['State'],'Draft'),not(empty(${batch}?['BatchKey'])),lessOrEquals(length(${batch}?['BatchKey']),100),startsWith(string(${batch}?['SourcePath']),outputs('Configuration')?['InputFolder']),endsWith(toLower(string(${batch}?['SourcePath'])),'.xlsx'),not(contains(string(${batch}?['SourcePath']),'..')),not(contains(string(${batch}?['SourcePath']),'?')),not(contains(string(${batch}?['SourcePath']),'#')),not(contains(string(${batch}?['SourcePath']),'%')),not(contains(string(${batch}?['SourcePath']),'\\')))`,
      {}, { Stop_invalid_batch: terminate('Use a new Draft batch in this workspace and an .xlsx file in FAK-MailInput. The SourcePath must start /FAK-MailInput/.') }, ok('Read_batch')),
    Existing_batch_rows: sp(batchRowsUri(`${batch}?['BatchKey']`, 1), 'GET', undefined, undefined, ok('Check_batch')),
    Require_unused_batch: condition(`equals(length(${rows('Existing_batch_rows')}),0)`, {}, { Stop_used_batch: terminate('This batch already has staged rows. Review the existing batch or create a new batch key; the kit never overwrites an existing snapshot.') }, ok('Existing_batch_rows')),
    ...update('Claim_staging', LISTS.batches, batchId, 'Read_batch', stageClaim, ok('Require_unused_batch')),
    Try_stage: scope(stageScope, ok('Claim_staging')),
    Stage_failure: scope(markHeld('Failed_stage'), failed('Try_stage'))
  };
  return {
    key: '04-stage-excel', displayName: 'FAK 04 — Stage Excel for review',
    description: 'Read one .xlsx MailQueue table into a frozen SharePoint review batch. No Outlook actions. New Draft batches only; max 100 rows; unsupported recipients or attachments hold the batch.',
    definition: workflow(actions, manualTrigger({ BatchItemId: { type: 'integer', title: 'Batch item ID', description: 'The numeric ID of a new Draft item in FAK-MailBatches.' } }, ['BatchItemId'])),
    connectors: ['shared_sharepointonline', 'shared_excelonlinebusiness']
  };
}

function draftWorker(config) {
  const batchId = "items('Each_batch')?['Id']";
  const rowId = "items('Each_pending_row')?['Id']";
  const row = data('Read_current_row');
  const snapshot = "outputs('Frozen_row')";
  const batch = data('Read_batch_for_row');
  const currentMailbox = `equals(toLower(string(${row}?['TargetMailbox'])),outputs('Configuration')?['TargetMailbox'])`;
  const rowOwned = `and(equals(${row}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey']),equals(${row}?['BatchKey'],${batch}?['BatchKey']),equals(${row}?['WorkKey'],concat(outputs('Configuration')?['WorkspaceKey'],'|mail|',string(${batchId}),'|',${row}?['RowKey'])),${currentMailbox})`;
  const frozenMatches = `and(equals(${row}?['RowKey'],${snapshot}?['RowKey']),equals(${row}?['ToEmail'],${snapshot}?['To']),equals(${row}?['Subject'],${snapshot}?['Subject']),equals(${row}?['MailBody'],${snapshot}?['Body']),equals(${row}?['Direction'],${snapshot}?['Direction']),empty(coalesce(${row}?['CcEmail'],'')),empty(coalesce(${row}?['BccEmail'],'')),${validSnapshot(snapshot,'Read_row_controls')})`;
  const queryUri = `@concat('https://graph.microsoft.com/v1.0/users/', uriComponent(outputs('Configuration')?['TargetMailbox']), '/messages?$top=2&$select=id,isDraft,subject&$filter=', uriComponent(concat('singleValueExtendedProperties/Any(ep: ep/id eq ''',outputs('Configuration')?['MailProperty'],''' and ep/value eq ''',${eQuote(`${row}?['WorkKey']`)},''')')))`;
  const createUri = "@concat('https://graph.microsoft.com/v1.0/users/',uriComponent(outputs('Configuration')?['TargetMailbox']),'/messages')";

  const holdCurrent = (prefix, reason, readName = 'Read_current_row', after = {}) => update(prefix, LISTS.rows, rowId, readName, { State: 'Held', ErrorNote: reason }, after);
  const holdClaim = (prefix, reason, after = {}) => ({
    [`${prefix}_read`]: sp(itemUrl(LISTS.rows, rowId), 'GET', undefined, undefined, after),
    [`${prefix}_if_owned`]: condition(
      `and(equals(${data(`${prefix}_read`)}?['State'],'Claimed'),equals(${data(`${prefix}_read`)}?['ClaimRun'],workflow()?['run']?['name']))`,
      holdCurrent(`${prefix}_write`, reason, `${prefix}_read`), {}, ok(`${prefix}_read`))
  });
  const saveResult = (prefix, messageExpression, after = {}) => ({
    [`${prefix}_read`]: sp(itemUrl(LISTS.rows, rowId), 'GET', undefined, undefined, after),
    [`${prefix}_if_owned`]: condition(
      `and(equals(${data(`${prefix}_read`)}?['State'],'Claimed'),equals(${data(`${prefix}_read`)}?['ClaimRun'],workflow()?['run']?['name']),not(empty(${messageExpression}?['id'])))`,
      update(`${prefix}_write`, LISTS.rows, rowId, `${prefix}_read`, {
        State: 'Drafted', ExternalId: expr(`${messageExpression}?['id']`), CompletedAt: '@utcNow()',
        ErrorNote: expr(`if(equals(${messageExpression}?['isDraft'],true),'Draft saved. Open Outlook and review before sending.','Recovered an existing tagged message that is no longer a draft. No new message was created.')`)
      }), {}, ok(`${prefix}_read`))
  });

  const createPath = {
    ...controlsRead('Read_precreate_controls', {}),
    Read_precreate_batch: sp(itemUrl(LISTS.batches, batchId), 'GET', undefined, undefined, ok('Read_precreate_controls')),
    Read_precreate_row: sp(itemUrl(LISTS.rows, rowId), 'GET', undefined, undefined, ok('Read_precreate_batch')),
    Recheck_before_create: condition(
      `and(${validControls('Read_precreate_controls')},equals(${controls('Read_precreate_controls')}?['EnableMail'],true),${allowedRecipient(`${snapshot}?['To']`,'Read_precreate_controls')},equals(${data('Read_precreate_batch')}?['State'],'Running'),equals(${data('Read_precreate_batch')}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey']),equals(${data('Read_precreate_row')}?['State'],'Claimed'),equals(${data('Read_precreate_row')}?['ClaimRun'],workflow()?['run']?['name']),equals(${data('Read_precreate_row')}?['SnapshotJson'],${row}?['SnapshotJson']))`,
      {
        Draft_payload: compose({
          subject: `@concat(if(equals(${controls('Read_precreate_controls')}?['TestMode'],true),'[FAK TEST] ',''),${snapshot}?['Subject'])`,
          body: { contentType: 'Text', content: `@concat(if(equals(${snapshot}?['Direction'],'rtl'),decodeUriComponent('%E2%80%8F'),''),${snapshot}?['Body'])` },
          toRecipients: [{ emailAddress: { address: expr(`${snapshot}?['To']`) } }],
          singleValueExtendedProperties: [{ id: MAIL_PROPERTY, value: expr(`${row}?['WorkKey']`) }]
        }),
        Create_draft_once: mail(createUri, 'POST', "@string(outputs('Draft_payload'))", ok('Draft_payload'))
      }, {}, ok('Read_precreate_row'))
  };
  const claimedPath = {
    ...update('Claim_row', LISTS.rows, rowId, 'Read_current_row', {
      State: 'Claimed', ClaimRun: "@workflow()?['run']?['name']", ClaimedAt: '@utcNow()',
      AttemptCount: `@add(int(coalesce(${row}?['AttemptCount'],0)),if(equals(${row}?['State'],'Prepared'),1,0))`, ErrorNote: ''
    }),
    Find_existing_message: mail(queryUri, 'GET', undefined, ok('Claim_row')),
    Recover_one_or_examine_zero: condition(
      "and(equals(length(body('Find_existing_message')?['value']),1),empty(body('Find_existing_message')?['@odata.nextLink']))",
      saveResult('Save_recovered_draft', "first(body('Find_existing_message')?['value'])"),
      {
        Create_only_a_first_attempt: condition(
          `and(equals(length(body('Find_existing_message')?['value']),0),empty(body('Find_existing_message')?['@odata.nextLink']),equals(${row}?['State'],'Prepared'),equals(int(coalesce(${row}?['AttemptCount'],0)),0))`,
          createPath,
          holdClaim('Reconciliation_held', 'No unique existing message could be confirmed. A zero-result reconciliation is not permission to create again. Inspect Outlook and run history; leave this row Held.')
        )
      }, ok('Find_existing_message')),
    ...saveResult('Save_created_draft', "body('Create_draft_once')", ok('Recover_one_or_examine_zero')),
    ...holdClaim('Unconfirmed_result', 'The creation check stopped or the result could not be confirmed. Do not retry creation. Reconcile this row by its stored key.', ok('Save_created_draft_if_owned'))
  };
  const tryRow = {
    Read_current_row: sp(itemUrl(LISTS.rows, rowId)),
    Read_batch_for_row: sp(itemUrl(LISTS.batches, batchId), 'GET', undefined, undefined, ok('Read_current_row')),
    ...controlsRead('Read_row_controls', ok('Read_batch_for_row')),
    Frozen_row: compose(`@json(${row}?['SnapshotJson'])`, ok('Read_row_controls')),
    Allow_owned_frozen_row: condition(
      `and(${rowOwned},${validControls('Read_row_controls')},equals(${controls('Read_row_controls')}?['EnableMail'],true),or(equals(${row}?['State'],'ReconcileRequested'),and(equals(${row}?['State'],'Prepared'),equals(${batch}?['State'],'Running'),equals(int(coalesce(${row}?['AttemptCount'],0)),0),${frozenMatches})))`,
      claimedPath,
      {
        Hold_only_pending_row: condition(`and(equals(${row}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey']),contains(createArray('Prepared','ReconcileRequested'),${row}?['State']))`,
          holdCurrent('Unsafe_row_held', 'The row is not eligible: snapshot changed, mailbox/workspace mismatch, recipient not allowed, prior attempt exists, or the batch is not Running. Correct source data in a new batch.'), {})
      }, ok('Frozen_row'))
  };
  const failureActions = {
    Read_failed_row: sp(itemUrl(LISTS.rows, rowId)),
    Hold_failed_pending_or_owned_row: condition(
      `and(equals(${data('Read_failed_row')}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey']),or(contains(createArray('Prepared','ReconcileRequested'),${data('Read_failed_row')}?['State']),and(equals(${data('Read_failed_row')}?['State'],'Claimed'),equals(${data('Read_failed_row')}?['ClaimRun'],workflow()?['run']?['name']))))`,
      holdCurrent('Failed_row_held', 'Validation, creation, or saving its result failed. The draft may already exist if an attempt began. Set State to ReconcileRequested to search by its stored key; never reset it to Prepared.', 'Read_failed_row'), {}, ok('Read_failed_row'))
  };
  const rowLoop = each("body('Pending_rows')", {
    ...tryRow,
    Row_failure: scope(failureActions, {
      Read_current_row: ['Succeeded','Failed','TimedOut','Skipped'],
      Read_batch_for_row: ['Succeeded','Failed','TimedOut','Skipped'],
      Read_row_controls: ['Succeeded','Failed','TimedOut','Skipped'],
      Frozen_row: ['Succeeded','Failed','TimedOut','Skipped'],
      Allow_owned_frozen_row: ['Failed','TimedOut','Skipped']
    })
  });

  const batchActions = {
    Read_current_batch: sp(`${itemUrl(LISTS.batches, batchId).slice(0,-1)}, '?$select=*,Editor/EMail&$expand=Editor')`),
    Start_approved_batch: condition(`and(equals(${data('Read_current_batch')}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey']),equals(${data('Read_current_batch')}?['State'],'Approved'))`,
      update('Start_batch', LISTS.batches, batchId, 'Read_current_batch', {
        State: 'Running', ClaimRun: "@workflow()?['run']?['name']", StartedAt: '@utcNow()',
        ApprovedBy: expr(`coalesce(${data('Read_current_batch')}?['Editor']?['EMail'],'')`), ApprovedAt: expr(`${data('Read_current_batch')}?['Modified']`), ErrorNote: ''
      }), {}, ok('Read_current_batch')),
    Read_locked_batch: sp(itemUrl(LISTS.batches, batchId), 'GET', undefined, undefined, ok('Start_approved_batch')),
    Read_batch_rows: sp(batchRowsUri(`${data('Read_locked_batch')}?['BatchKey']`), 'GET', undefined, undefined, ok('Read_locked_batch')),
    Pending_rows: query(rows('Read_batch_rows'), `or(equals(item()?['State'],'ReconcileRequested'),and(equals(item()?['State'],'Prepared'),equals(${data('Read_locked_batch')}?['State'],'Running')))`, ok('Read_batch_rows')),
    Validate_batch_snapshot: condition(
      `and(equals(${data('Read_locked_batch')}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey']),contains(createArray('Running','Held'),${data('Read_locked_batch')}?['State']),greater(length(${rows('Read_batch_rows')}),0),equals(length(${rows('Read_batch_rows')}),int(coalesce(${data('Read_locked_batch')}?['RowCount'],0))),lessOrEquals(length(${rows('Read_batch_rows')}),int(${controls('Read_controls')}?['MaxMailRows'])),empty(${data('Read_batch_rows')}?['__next']))`,
      {
        Each_pending_row: rowLoop,
        Read_rows_after_work: sp(batchRowsUri(`${data('Read_locked_batch')}?['BatchKey']`), 'GET', undefined, undefined, ok('Each_pending_row')),
        Remaining_rows: query(rows('Read_rows_after_work'), "not(contains(createArray('Drafted','Cancelled'),item()?['State']))", ok('Read_rows_after_work')),
        Held_rows: query(rows('Read_rows_after_work'), "contains(createArray('Held','Claimed','ReconcileRequested'),item()?['State'])", ok('Remaining_rows')),
        Read_batch_after_work: sp(itemUrl(LISTS.batches, batchId), 'GET', undefined, undefined, ok('Held_rows')),
        Finish_only_active_batch: condition(
          `and(equals(${data('Read_batch_after_work')}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey']),contains(createArray('Running','Held'),${data('Read_batch_after_work')}?['State']),equals(length(${rows('Read_rows_after_work')}),int(${data('Read_batch_after_work')}?['RowCount'])),empty(${data('Read_rows_after_work')}?['__next']))`,
          update('Record_batch_progress', LISTS.batches, batchId, 'Read_batch_after_work', {
            State: "@if(empty(body('Remaining_rows')),'Complete',if(empty(body('Held_rows')),'Running','Held'))",
            CompletedAt: "@if(empty(body('Remaining_rows')),utcNow(),null)",
            ErrorNote: "@if(empty(body('Remaining_rows')),'Draft preparation finished. Sending remains a human action in Outlook.',if(empty(body('Held_rows')),'Rows remain for a later run.','One or more rows need review. Never reset Claimed or Held rows to Prepared.'))"
          }), {}, ok('Read_batch_after_work'))
      },
      {
        Hold_bad_batch_if_owned: condition(`equals(${data('Read_locked_batch')}?['WorkspaceKey'],outputs('Configuration')?['WorkspaceKey'])`,
          update('Hold_bad_batch', LISTS.batches, batchId, 'Read_locked_batch', { State: 'Held', ErrorNote: 'The stored row count, workspace, state, or configured limit is inconsistent. No rows were processed. Inspect the batch before approving again.' }), {})
      }, ok('Pending_rows'))
  };
  const actions = {
    Configuration: compose(settings(config)),
    ...controlsRead('Read_controls', ok('Configuration')),
    Check_controls: condition(validControls('Read_controls'), {}, { Stop_invalid_controls: terminate('The Settings Control item is missing, duplicated, belongs to another workspace, or has an invalid MaxMailRows limit.') }, ok('Read_controls')),
    Mail_enabled: condition(`equals(${controls('Read_controls')}?['EnableMail'],true)`, {}, {
      Mail_is_off: { type: 'Terminate', inputs: { runStatus: 'Succeeded' }, runAfter: {}, description: 'EnableMail is No. No mailbox actions are performed.' }
    }, ok('Check_controls')),
    Read_batches: sp(`${fixedList(LISTS.batches)}?$filter=State%20eq%20'Approved'%20or%20State%20eq%20'Running'%20or%20State%20eq%20'Held'&$top=101`, 'GET', undefined, undefined, ok('Mail_enabled')),
    Check_batch_limit: condition(`and(lessOrEquals(length(${rows('Read_batches')}),100),empty(${data('Read_batches')}?['__next']))`, {}, { Stop_batch_limit: terminate('More than 100 active mail batches were returned. Archive completed work and review the queue before continuing.', 'FAKQueueLimit') }, ok('Read_batches')),
    Each_batch: each(rows('Read_batches'), batchActions, ok('Check_batch_limit'))
  };
  const trigger = { type: 'Recurrence', recurrence: { frequency: 'Minute', interval: 15 }, runtimeConfiguration: { concurrency: { runs: 1 } } };
  return {
    key: '05-draft-worker', displayName: 'FAK 05 — Prepare Outlook drafts',
    description: 'Disabled by Settings.EnableMail by default. Uses approved SharePoint snapshots, exact ETag claims, and a tagged Outlook draft. Only a first attempt may create. ReconcileRequested rows only search and recover. No send action exists.',
    definition: workflow(actions, trigger), connectors: ['shared_sharepointonline', 'shared_office365']
  };
}

module.exports = { MAIL_PROPERTY, LISTS, stageExcel, draftWorker, validEmail, validSnapshot };
