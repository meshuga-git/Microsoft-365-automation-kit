'use strict';

/**
 * Firm Automation Kit 3 SharePoint schema.
 * Build-time data only: the delivered cloud flows use the SharePoint connector.
 * Staff do not run this file or install Node.js.
 */
const crypto = require('node:crypto');

const VERSION = '3.0.0';
const PREFIX = 'FAK-';
const DEFAULTS = Object.freeze({
  TimeZone: 'Israel Standard Time',
  WorkDays: '0,1,2,3,4',
  DueHour: 17,
  MaxTasks: 40,
  MaxMailRows: 100,
  EnableAudit: false,
  EnableMail: false,
  EnableRecurrence: false,
  TestMode: true,
  AllowedRecipients: '',
});

const text = (name, description = '', options = {}) => ({name, type: 'Text', description, ...options});
const note = (name, description = '', options = {}) => ({name, type: 'Note', description, ...options});
const number = (name, description = '', options = {}) => ({name, type: 'Number', decimals: 0, description, ...options});
const date = (name, description = '', options = {}) => ({name, type: 'DateTime', description, ...options});
const bool = (name, description = '', options = {}) => ({name, type: 'Boolean', description, ...options});
const choice = (name, choices, description = '', options = {}) => ({name, type: 'Choice', choices, description, ...options});
const key = (name, description) => text(name, description, {required: true, unique: true, indexed: true, maxLength: 255});
const workspace = () => text('WorkspaceKey', 'Deployment ownership marker. Do not edit.', {required: true, indexed: true, system: true});
const error = () => note('ErrorNote', 'Reason this item needs attention, and any recorded recovery decision.');
const state = (choices, initial) => choice('State', choices, 'Only use transitions described in the operating guide.', {required: true, indexed: true, default: initial});
const claimFields = () => [
  text('ExternalId', 'Created Planner task or Outlook draft ID. A missing ID after a started create requires review.', {system: true}),
  text('ClaimRun', 'Power Automate run ID that claimed this row.', {system: true}),
  date('ClaimedAt', 'UTC time the create attempt was claimed.', {system: true}),
  number('AttemptCount', 'Number of deliberate create attempts; never a blind automatic retry.', {default: 0, min: 0, system: true}),
  date('CompletedAt', 'UTC completion time.', {system: true}),
  error(),
];

const taskStates = ['Planned', 'Ready', 'Claimed', 'Published', 'Complete', 'Held', 'Cancelled'];
const engagementStates = ['Draft', 'Approved', 'Preparing', 'Prepared', 'Active', 'Complete', 'Held', 'Cancelled'];
const mailStates = ['Prepared', 'Claimed', 'Drafted', 'Held', 'ReconcileRequested', 'Cancelled'];
const batchStates = ['Draft', 'Staging', 'Review', 'Approved', 'Running', 'Complete', 'Held', 'Cancelled'];

const view = (name, fields, query = '') => ({name, fields: ['ID', 'Title', ...fields], query, rowLimit: 100, paged: true});
const equals = (field, value) => `<Eq><FieldRef Name="${field}"/><Value Type="Choice">${value}</Value></Eq>`;
const where = expression => `<Where>${expression}</Where>`;

const LISTS = [
  {
    key: 'settings', title: 'FAK-Settings',
    description: 'Firm Automation Kit control switches. All publishing is disabled at installation.',
    titleUnique: true,
    fields: [
      workspace(),
      text('KitVersion', 'Schema and flow package version.', {required: true, default: VERSION, system: true}),
      bool('EnableAudit', 'Allow prepared engagement tasks to be created in the configured test Planner plan.', {default: false}),
      bool('EnableMail', 'Allow approved mail rows to become drafts in the connected Outlook mailbox.', {default: false}),
      bool('EnableRecurrence', 'Allow recurring engagement proposals. Proposals still need approval.', {default: false}),
      text('TimeZone', 'Power Automate Windows time-zone name, used for due times and daylight saving.', {required: true, default: DEFAULTS.TimeZone}),
      text('WorkDays', 'Comma-separated weekday numbers: Sunday=0 through Saturday=6. Default Sunday to Thursday.', {required: true, default: DEFAULTS.WorkDays}),
      number('DueHour', 'Local hour for task deadlines, 0 to 23.', {required: true, min: 0, max: 23, default: 17}),
      number('MaxTasks', 'Maximum task rows per engagement, up to 40 in this prototype. Hold larger projects for review.', {required: true, min: 1, max: 40, default: 40}),
      number('MaxMailRows', 'Maximum rows in one Excel mail batch, up to 100 in this prototype. Oversized batches are held.', {required: true, min: 1, max: 100, default: 100}),
      bool('TestMode', 'When Yes, each recipient must be in AllowedRecipients. Keep Yes throughout the pilot.', {default: true}),
      note('AllowedRecipients', 'Semicolon-separated test email addresses. Blank permits no recipients in TestMode.'),
    ],
    views: [view('Control', ['EnableAudit', 'EnableMail', 'EnableRecurrence', 'TestMode', 'AllowedRecipients', 'WorkDays', 'DueHour'])],
  },
  {
    key: 'templates', title: 'FAK-Templates',
    description: 'Versioned workflow examples. Every row describes one task; these are not professional audit programmes.',
    fields: [
      workspace(), key('TemplateKey', 'TemplateCode|TemplateVersion|TaskCode; use a new version when changing a released template.'),
      text('TemplateCode', 'Short template code, such as annual-audit.', {required: true, indexed: true}),
      text('TemplateVersion', 'Version text, such as 1. Released rows are copied into tasks before work starts.', {required: true}),
      text('TaskCode', 'Unique task code within this template version.', {required: true}),
      number('Sequence', 'Display order. Dependency codes, rather than this number, control release.', {required: true, min: 1}),
      note('DependsOn', 'Semicolon-separated TaskCode values from this template. Blank means no predecessors.'),
      number('OffsetDays', 'Calendar days after engagement StartDate; then move forward to the next working day.', {required: true, min: 0, max: 3660, default: 0}),
      text('RoleCode', 'A role from FAK-Roles; missing mappings hold preparation.', {required: true}),
      text('TaskTitle', 'Task caption. Hebrew and English text are supported.', {required: true, maxLength: 180}),
      note('Instructions', 'Plain-text task instructions, copied into the engagement task snapshot.'),
      bool('Enabled', 'Whether this row belongs to the selectable template version.', {default: true}),
    ],
    views: [view('Templates', ['TemplateCode', 'TemplateVersion', 'TaskCode', 'Sequence', 'DependsOn', 'OffsetDays', 'RoleCode', 'TaskTitle', 'Enabled'], '<OrderBy><FieldRef Name="TemplateCode"/><FieldRef Name="TemplateVersion"/><FieldRef Name="Sequence"/></OrderBy>')],
  },
  {
    key: 'engagements', title: 'FAK-Engagements',
    description: 'Client work periods and approved task templates. Planner owns completion after a task is published.',
    fields: [
      workspace(), {...key('EngagementKey', 'Calculated ClientCode|PeriodStart|PeriodEnd. The preparation flow fills this before creating task rows.'), required: false, system: true},
      text('ClientCode', 'Short stable client code, up to 80 characters. Use demonstration clients in the pilot.', {required: true, indexed: true, maxLength: 80}),
      text('ClientName', 'Readable client name.', {required: true}),
      text('ClientEmail', 'Optional client contact for manually prepared correspondence.'),
      date('PeriodStart', 'Start of the engagement period.', {required: true, dateOnly: true}),
      date('PeriodEnd', 'End of the engagement period.', {required: true, dateOnly: true}),
      date('StartDate', 'Starting date used to calculate template task deadlines.', {required: true, dateOnly: true}),
      text('TemplateCode', 'Template code to copy into this engagement.', {required: true}),
      text('TemplateVersion', 'Exact template version to copy.', {required: true, default: '1'}),
      {...state(engagementStates, 'Draft'), description: 'Approved freezes the selected template. Prepared is ready for review; change to Active after reviewing tasks to permit Planner publication.'},
      text('EvidenceFolder', 'Server-relative folder path in FAK-Evidence. Created once for this engagement.', {system: true}),
      {name: 'EvidenceUrl', type: 'URL', description: 'Open the engagement evidence folder in SharePoint.', system: true},
      number('NextPeriodMonths', '0 disables recurrence; use 1 for monthly, 3 for quarterly, or 12 for yearly proposals.', {required: true, min: 0, max: 120, default: 0}),
      text('NextPeriodKey', 'Reserved next-period key recorded before a proposal create. Never clear an uncertain claim without review.', {system: true}),
      choice('NextPeriodState', ['Off','Claimed','Proposed','Held'], 'Recurrence proposal state. Claimed or Held is never a reason to create blindly again.', {default: 'Off', indexed: true, system: true}),
      text('PreviousEngagementKey', 'Source engagement when this row is a recurring-period proposal.', {system: true}),
      note('TemplateSnapshot', 'Pinned JSON of resolved task definitions. A resumed preparation uses only this snapshot.', {system: true}),
      number('SnapshotCount', 'Number of tasks in the pinned preparation snapshot.', {min: 0, default: 0, system: true}),
      date('PreparedAt', 'UTC time task rows were frozen for this engagement.', {system: true}),
      text('ClaimRun', 'Run that began preparing this engagement.', {system: true}),
      error(),
    ],
    views: [
      view('Engagements', ['ClientCode', 'PeriodStart', 'PeriodEnd', 'StartDate', 'TemplateCode', 'TemplateVersion', 'State', 'EvidenceUrl', 'NextPeriodMonths', 'NextPeriodState']),
      view('Needs attention', ['ClientCode', 'State', 'NextPeriodState', 'NextPeriodKey', 'ErrorNote'], where(`<Or><Or>${equals('State','Held')}${equals('State','Preparing')}</Or>${equals('NextPeriodState','Held')}</Or>`)),
      view('Proposals', ['ClientCode', 'PeriodStart', 'PeriodEnd', 'TemplateCode', 'State'], where(equals('State','Draft'))),
    ],
  },
  {
    key: 'tasks', title: 'FAK-Tasks',
    description: 'Frozen task definitions, dependency state and create ledger. Staff complete published work in Planner.',
    fields: [
      workspace(), key('WorkKey', 'Stable EngagementKey|TaskCode. A unique row is the create claim boundary.'),
      text('EngagementKey', 'Owning engagement key.', {required: true, indexed: true}),
      text('TemplateCode', 'Copied template code.', {required: true}),
      text('TemplateVersion', 'Copied template version.', {required: true}),
      text('TaskCode', 'Copied task code.', {required: true}),
      number('Sequence', 'Copied display order.', {required: true, min: 1}),
      note('DependsOn', 'Copied predecessor TaskCode values separated by semicolons.'),
      text('RoleCode', 'Copied role mapping code.', {required: true}),
      text('AssigneeEmail', 'Resolved staff email at preparation time; review before approval.', {required: true}),
      text('TaskTitle', 'Frozen task caption.', {required: true, maxLength: 180}),
      note('Instructions', 'Frozen plain-text instructions including the evidence folder link.'),
      note('SnapshotJson', 'Original prepared task values for consistency checks before publication.', {system: true}),
      date('DueAt', 'Calculated due time in UTC, displayed using SharePoint regional settings.', {required: true}),
      state(taskStates, 'Planned'),
      date('LastCheckedAt', 'UTC time Planner completion was last polled. Oldest checks run first.', {system: true}),
      ...claimFields(),
    ],
    views: [
      view('Tasks', ['EngagementKey', 'TaskCode', 'TaskTitle', 'AssigneeEmail', 'DueAt', 'State', 'ExternalId']),
      view('Needs attention', ['EngagementKey', 'TaskCode', 'State', 'ClaimedAt', 'ExternalId', 'ErrorNote'], where(`<Or>${equals('State','Held')}${equals('State','Claimed')}</Or>`)),
      view('Waiting', ['EngagementKey', 'TaskCode', 'DependsOn', 'DueAt', 'State'], where(equals('State','Planned'))),
    ],
  },
  {
    key: 'roles', title: 'FAK-Roles',
    description: 'Default staff assignments. Template roles resolve to staff email addresses before task publication.',
    fields: [workspace(), key('RoleCode', 'Stable role name. Seeded examples: Partner, Manager, Senior, Staff.'), text('AssigneeEmail', 'A staff email address that can receive assignments in the configured plan.'), text('DisplayName', 'Readable staff name.'), bool('Enabled', 'Role can be used for new preparations.', {default: true})],
    views: [view('Role assignments', ['RoleCode', 'AssigneeEmail', 'DisplayName', 'Enabled'])],
  },
  {
    key: 'calendar', title: 'FAK-Calendar',
    description: 'Office closures used in due-date calculations. No holiday calendar is assumed or downloaded.',
    fields: [workspace(), key('DateKey', 'Closure date as YYYY-MM-DD; must agree with ClosedDate.'), date('ClosedDate', 'Date the office is closed. Working weekdays are set in FAK-Settings.', {required: true, dateOnly: true, indexed: true}), bool('Enabled', 'Use this closure for newly prepared work.', {default: true})],
    views: [view('Office closures', ['DateKey', 'ClosedDate', 'Enabled'], '<OrderBy><FieldRef Name="ClosedDate"/></OrderBy>')],
  },
  {
    key: 'mailBatches', title: 'FAK-MailBatches',
    description: 'Excel inputs and review state. Approval authorizes draft creation only, never sending.',
    fields: [
      workspace(), key('BatchKey', 'Stable batch code. Re-running this batch keeps the same key.'),
      state(batchStates, 'Draft'),
      text('SourcePath', 'Site-relative path of the uploaded .xlsx file, for example /FAK-MailInput/batch.xlsx.', {required: true}),
      text('SourceFileId', 'SharePoint file ID captured during staging.', {system: true}),
      text('SourceVersion', 'File version captured for the staged rows.', {system: true}),
      text('SourceETag', 'ETag used to detect source changes during staging.', {system: true}),
      text('TableName', 'Excel table name. Use the supplied workbook table MailQueue.', {required: true, default: 'MailQueue'}),
      number('RowCount', 'Number of rows in the captured batch.', {min: 0, default: 0, system: true}),
      date('SnapshotAt', 'UTC time rows were captured into FAK-MailRows.', {system: true}),
      text('ApprovedBy', 'Reviewer email recorded with approval.'),
      date('ApprovedAt', 'UTC review/approval time.'),
      text('ClaimRun', 'Run processing this batch.', {system: true}),
      date('StartedAt', 'UTC time processing began.', {system: true}),
      date('CompletedAt', 'UTC time every row reached Drafted or Cancelled.', {system: true}),
      error(),
    ],
    views: [
      view('Mail batches', ['BatchKey', 'State', 'SourcePath', 'RowCount', 'ApprovedBy', 'ApprovedAt', 'ErrorNote']),
      view('Review batches', ['BatchKey', 'State', 'RowCount', 'SourceVersion', 'SnapshotAt'], where(equals('State','Review'))),
    ],
  },
  {
    key: 'mailRows', title: 'FAK-MailRows',
    description: 'Frozen mail content and draft-create ledger. Drafted means created in Outlook, not sent.',
    fields: [
      workspace(), key('WorkKey', 'Stable WorkspaceKey|mail|BatchItemID|normalisedRowKey. Repeated processing cannot insert another row with this key.'),
      text('BatchKey', 'Owning batch.', {required: true, indexed: true}),
      text('RowKey', 'Stable ID from the input workbook.', {required: true}),
      text('ToEmail', 'One recipient email address in the baseline template.', {required: true}),
      note('CcEmail', 'Reserved customization field. Leave blank; the supplied baseline rejects CC recipients.'),
      note('BccEmail', 'Reserved customization field. Leave blank; the supplied baseline rejects BCC recipients.'),
      text('Subject', 'Frozen email subject.', {required: true, maxLength: 255}),
      note('MailBody', 'Frozen plain-text message. The draft flow adds a right-to-left mark when Direction is rtl.', {required: true}),
      choice('Direction', ['ltr', 'rtl'], 'Message writing direction. Use rtl for Hebrew.', {required: true, default: 'ltr'}),
      text('TargetMailbox', 'Connected mailbox fixed at staging. Change requires a new batch.', {required: true, system: true}),
      note('SnapshotJson', 'Frozen baseline values used to detect edits after staging. Correct the source workbook in a new batch instead.', {required: true, system: true}),
      state(mailStates, 'Prepared'),
      ...claimFields(),
    ],
    views: [
      view('Draft queue', ['BatchKey', 'RowKey', 'ToEmail', 'Subject', 'State', 'ExternalId']),
      view('Needs attention', ['BatchKey', 'RowKey', 'ToEmail', 'State', 'ClaimedAt', 'ExternalId', 'ErrorNote'], where(`<Or>${equals('State','Held')}${equals('State','Claimed')}</Or>`)),
      view('Review content', ['BatchKey', 'RowKey', 'ToEmail', 'Subject', 'MailBody', 'Direction', 'State'], where(equals('State','Prepared'))),
    ],
  },
];

const LIBRARIES = [
  {
    key: 'evidence', title: 'FAK-Evidence',
    description: 'Engagement evidence folders. Flows link staff here; evidence stays in SharePoint permissions and version history.',
    fields: [text('EngagementKey', 'Optional engagement reference for a file.', {indexed: true})],
    views: [],
  },
  {
    key: 'mailInput', title: 'FAK-MailInput',
    description: 'Workbook source files for manually staged draft batches. Use the named MailQueue table in an .xlsx workbook.',
    fields: [text('BatchKey', 'Optional batch reference for a source file.', {indexed: true})],
    views: [],
  },
];

const TEMPLATE_SEEDS = [
  ['annual-audit','1','OPEN',1,'',0,'Partner','Confirm engagement scope and responsibilities','Confirm the scope, assigned staff and dates.'],
  ['annual-audit','1','REQUEST',2,'OPEN',3,'Staff','Prepare the client information request','Review the documents needed. Prepare correspondence for human review.'],
  ['annual-audit','1','PREPARE',3,'REQUEST',14,'Senior','Prepare the agreed audit work','Carry out the agreed work and store evidence in the engagement folder.'],
  ['annual-audit','1','REVIEW',4,'PREPARE',21,'Manager','Review prepared work and resolve questions','Review evidence and record open points.'],
  ['annual-audit','1','SIGNOFF',5,'REVIEW',28,'Partner','Complete professional review and sign-off','A qualified person makes the professional decision. Completing this task only records workflow status.'],
  ['annual-audit','1','CLOSE',6,'SIGNOFF',30,'Manager','Close the engagement and record carry-forward points','Record completion and select unresolved matters for the next period.'],
  ['small-review','1','COLLECT',1,'',0,'Staff','Collect the agreed client information','Store the information in the engagement evidence folder.'],
  ['small-review','1','REVIEW',2,'COLLECT',7,'Manager','Review the prepared work','Review the work and record questions.'],
  ['small-review','1','CLOSE',3,'REVIEW',10,'Manager','Record completion and next steps','Record completion and any next-period proposal.'],
].map(([TemplateCode, TemplateVersion, TaskCode, Sequence, DependsOn, OffsetDays, RoleCode, TaskTitle, Instructions]) => ({
  Title: TaskTitle, TemplateKey: `${TemplateCode}|${TemplateVersion}|${TaskCode}`,
  TemplateCode, TemplateVersion, TaskCode, Sequence, DependsOn, OffsetDays, RoleCode, TaskTitle, Instructions, Enabled: true,
}));

function escapeXml(value) {
  return String(value).replace(/[&<>"']/g, char => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[char]));
}

function fieldId(listTitle, fieldName) {
  const bytes = crypto.createHash('sha256').update(`firm-automation-kit/schema/3/${listTitle}/${fieldName}`).digest().subarray(0,16);
  bytes[6] = (bytes[6] & 0x0f) | 0x50;
  bytes[8] = (bytes[8] & 0x3f) | 0x80;
  const hex = bytes.toString('hex');
  return `${hex.slice(0,8)}-${hex.slice(8,12)}-${hex.slice(12,16)}-${hex.slice(16,20)}-${hex.slice(20)}`;
}

function fieldSchemaXml(listTitle, field) {
  const attributes = {
    ID: `{${fieldId(listTitle, field.name)}}`, Name: field.name, StaticName: field.name,
    DisplayName: field.displayName || field.name.replace(/([a-z0-9])([A-Z])/g, '$1 $2'), Type: field.type,
    Required: field.required ? 'TRUE' : 'FALSE',
    ...(field.description ? {Description: field.description} : {}),
    ...(field.unique ? {EnforceUniqueValues: 'TRUE', Indexed: 'TRUE'} : field.indexed ? {Indexed: 'TRUE'} : {}),
    ...(field.type === 'Text' ? {MaxLength: String(field.maxLength || 255)} : {}),
    ...(field.type === 'Note' ? {NumLines: '6', RichText: 'FALSE', AppendOnly: 'FALSE'} : {}),
    ...(field.type === 'Number' ? {Decimals: String(field.decimals ?? 0), ...(field.min !== undefined ? {Min: String(field.min)} : {}), ...(field.max !== undefined ? {Max: String(field.max)} : {})} : {}),
    ...(field.type === 'DateTime' ? {Format: field.dateOnly ? 'DateOnly' : 'DateTime', FriendlyDisplayFormat: 'Disabled'} : {}),
    ...(field.type === 'Choice' ? {Format: 'DropDown', FillInChoice: 'FALSE'} : {}),
    ...(field.type === 'URL' ? {Format: 'HyperLink'} : {}),
    // Hiding internal fields from forms is a convenience, not an access control.
    ...(field.system ? {ShowInNewForm: 'FALSE', ShowInEditForm: 'FALSE'} : {}),
  };
  const attr = Object.entries(attributes).map(([name,value])=>`${name}="${escapeXml(value)}"`).join(' ');
  const choices = field.choices ? `<CHOICES>${field.choices.map(value=>`<CHOICE>${escapeXml(value)}</CHOICE>`).join('')}</CHOICES>` : '';
  const value = typeof field.default === 'boolean' ? (field.default ? '1' : '0') : field.default;
  const defaultXml = value !== undefined ? `<Default>${escapeXml(value)}</Default>` : '';
  return `<Field ${attr}>${choices}${defaultXml}</Field>`;
}

function createListBody(list, library = false) {
  return {
    __metadata: {type: 'SP.List'}, Title: list.title, Description: list.description,
    BaseTemplate: library ? 101 : 100,
    EnableVersioning: true,
    ...(library ? {EnableFolderCreation: true, ForceCheckout: false} : {EnableAttachments: false}),
  };
}

function createFieldBody(listTitle, field) {
  return {parameters: {__metadata: {type: 'SP.XmlSchemaFieldCreationInformation'}, SchemaXml: fieldSchemaXml(listTitle, field), Options: 0}};
}

function makeSchema({workspaceKey = '00000000-0000-0000-0000-000000000000'} = {}) {
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(workspaceKey)) throw new Error('workspaceKey must be a GUID');
  const lists = structuredClone(LISTS);
  for (const list of lists) {
    list.description += ` FAK workspace ${workspaceKey}`;
    for (const field of list.fields) if (field.name === 'WorkspaceKey') field.default = workspaceKey;
    list.seeds = [];
  }
  lists.find(item => item.key === 'settings').seeds = [{Title: 'Control', WorkspaceKey: workspaceKey, KitVersion: VERSION, ...DEFAULTS}];
  lists.find(item => item.key === 'templates').seeds = TEMPLATE_SEEDS.map(item => ({...item, WorkspaceKey: workspaceKey}));
  lists.find(item => item.key === 'roles').seeds = ['Partner','Manager','Senior','Staff'].map(RoleCode => ({Title: RoleCode, RoleCode, WorkspaceKey: workspaceKey, AssigneeEmail: '', DisplayName: '', Enabled: true}));
  const libraries = structuredClone(LIBRARIES);
  for (const library of libraries) library.description += ` FAK workspace ${workspaceKey}`;
  return {version: VERSION, prefix: PREFIX, workspaceKey, lists, libraries};
}

module.exports = {
  VERSION, PREFIX, DEFAULTS, LISTS, LIBRARIES, TEMPLATE_SEEDS,
  taskStates, engagementStates, mailStates, batchStates,
  escapeXml, fieldId, fieldSchemaXml, createListBody, createFieldBody, makeSchema,
};
