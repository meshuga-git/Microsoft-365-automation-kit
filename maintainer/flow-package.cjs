'use strict';

/**
 * Build a Power Automate non-solution flow import package.
 *
 * The five-file layout and resource mapping follow Microsoft OfficeDev's public
 * export samples. These are generated packages, not exports from a live tenant.
 * Offline validation cannot establish whether a destination tenant will import,
 * save or execute them. The operator must complete the tenant acceptance gate.
 *
 * Requires Node.js 24 for the optional developer build; no Node runtime is
 * required by staff who configure the supplied packages in their browser.
 */
const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');
const { deflateRawSync } = require('node:zlib');

const SCHEMA = 'https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#';
const API_ROOT = '/providers/Microsoft.PowerApps/apis/';
const CONNECTORS = Object.freeze({
  shared_sharepointonline: { displayName: 'SharePoint', icon: 'sharepointonline' },
  shared_planner: { displayName: 'Planner', icon: 'planner' },
  shared_excelonlinebusiness: { displayName: 'Excel Online (Business)', icon: 'excelonlinebusiness' },
  shared_office365: { displayName: 'Office 365 Outlook', icon: 'office365' },
  shared_office365users: { displayName: 'Office 365 Users', icon: 'office365users' },
  shared_teams: { displayName: 'Microsoft Teams', icon: 'teams' }
});

// Only well-established operations used by this kit are checked here. This is
// not the connector Swagger service, and unknown operations need tenant review.
const REQUIRED_PARAMETERS = Object.freeze({
  'shared_sharepointonline:HttpRequest': ['dataset', 'parameters/method', 'parameters/uri'],
  'shared_office365:HttpRequest': ['Uri', 'Method'],
  'shared_planner:CreateBucket_V2': ['body/name', 'body/groupId', 'body/planId'],
  'shared_planner:CreateTask_V3': ['body/groupId', 'body/planId', 'body/title'],
  'shared_planner:ListTasks_V3': ['groupId', 'id'],
  'shared_planner:ListBuckets_V3': ['groupId', 'id'],
  'shared_planner:GetTask_V2': ['id'],
  'shared_planner:GetTaskDetails_V2': ['id'],
  'shared_planner:UpdateTaskDetails_V2': ['id'],
  'shared_excelonlinebusiness:GetItems': ['source', 'drive', 'file', 'table']
});

/** Stable synthetic resource ID, independent of any user's tenant or account. */
function resourceId(label) {
  const hex = createHash('sha256').update(`firm-automation-native-v3:${label}`).digest('hex').slice(0, 32).split('');
  hex[12] = '5';
  hex[16] = ((parseInt(hex[16], 16) & 3) | 8).toString(16);
  const x = hex.join('');
  return `${x.slice(0, 8)}-${x.slice(8, 12)}-${x.slice(12, 16)}-${x.slice(16, 20)}-${x.slice(20)}`;
}

function clone(value) { return JSON.parse(JSON.stringify(value)); }

/**
 * A standard-connector cloud action. Pass options.retryPolicy for POSTs.
 * The current Microsoft authoring guidance omits inputs.authentication because
 * the Flow API injects it on save; old exports may include that property.
 */
function action(connector, operationId, parameters, runAfter = {}, options = {}) {
  if (!CONNECTORS[connector]) throw new Error(`Unsupported connector ${connector}.`);
  if (typeof operationId !== 'string' || !operationId) throw new Error('An operationId is required.');
  const result = {
    type: 'OpenApiConnection',
    inputs: {
      host: { apiId: `${API_ROOT}${connector}`, connectionName: connector, operationId },
      parameters: clone(parameters || {})
    },
    runAfter: clone(runAfter)
  };
  if (options.retryPolicy) result.inputs.retryPolicy = clone(options.retryPolicy);
  if (options.description) result.description = options.description;
  if (options.runtimeConfiguration) result.runtimeConfiguration = clone(options.runtimeConfiguration);
  return result;
}

/** Manual cloud flow trigger with ordinary run-form input fields. */
function manualTrigger(properties = {}, required = []) {
  const props = clone(properties);
  for (const [name, property] of Object.entries(props)) {
    if (!property.title) property.title = name;
    property['x-ms-dynamically-added'] = true;
    if (!property['x-ms-content-hint']) {
      property['x-ms-content-hint'] = property.type === 'boolean' ? 'BOOLEAN' : property.type === 'number' || property.type === 'integer' ? 'NUMBER' : 'TEXT';
    }
  }
  return {
    type: 'Request',
    kind: 'Button',
    inputs: { schema: { type: 'object', properties: props, required: [...required] } },
    runtimeConfiguration: { concurrency: { runs: 1 } }
  };
}

/** Create a complete Workflow Definition Language document. */
function workflow(actions, trigger = manualTrigger(), parameters = {}) {
  return {
    $schema: SCHEMA,
    contentVersion: '1.0.0.0',
    parameters: {
      $connections: { defaultValue: {}, type: 'Object' },
      $authentication: { defaultValue: {}, type: 'SecureObject' },
      ...clone(parameters)
    },
    triggers: { [trigger.type === 'Recurrence' ? 'Recurrence' : 'manual']: clone(trigger) },
    actions: clone(actions),
    outputs: {}
  };
}

/** Infer standard connector references from all actions and the trigger. */
function usedConnectors(definition) {
  const found = new Set();
  function visit(value) {
    if (!value || typeof value !== 'object') return;
    const host = value.inputs?.host;
    if (host?.apiId?.startsWith(API_ROOT)) found.add(host.apiId.slice(API_ROOT.length));
    for (const child of Object.values(value)) visit(child);
  }
  visit(definition);
  return [...found].sort();
}

/**
 * Return all JSON objects required by one non-solution import ZIP.
 * Connections are synthetic placeholders resolved during import.
 */
function buildPackage({ key, displayName, description = '', definition, connectors, createdTime = '2026-12-12T00:00:00Z' }) {
  if (!/^[a-z0-9][a-z0-9-]*$/i.test(key || '')) throw new Error('Package key must contain letters, digits and hyphens.');
  if (!displayName || !definition) throw new Error('displayName and definition are required.');
  const references = [...new Set(connectors || usedConnectors(definition))].sort();
  for (const connector of references) if (!CONNECTORS[connector]) throw new Error(`Unsupported connector ${connector}.`);
  const flowId = resourceId(`flow:${key}`);
  const base = `Microsoft.Flow/flows/${flowId}`;
  const resources = {
    [flowId]: {
      type: 'Microsoft.Flow/flows',
      suggestedCreationType: 'New',
      creationType: 'Existing, New, Update',
      details: { displayName },
      configurableBy: 'User',
      hierarchy: 'Root',
      dependsOn: []
    }
  };
  const apisMap = {};
  const connectionsMap = {};
  const connectionReferences = {};
  for (const connector of references) {
    const meta = CONNECTORS[connector];
    const apiId = resourceId(`api:${key}:${connector}`);
    const connectionId = resourceId(`connection:${key}:${connector}`);
    resources[apiId] = {
      id: `${API_ROOT}${connector}`,
      name: connector,
      type: 'Microsoft.PowerApps/apis',
      suggestedCreationType: 'Existing',
      details: { displayName: meta.displayName },
      configurableBy: 'System',
      hierarchy: 'Child',
      dependsOn: []
    };
    resources[connectionId] = {
      type: 'Microsoft.PowerApps/apis/connections',
      suggestedCreationType: 'Existing',
      creationType: 'Existing',
      details: { displayName: `Choose your ${meta.displayName} connection` },
      configurableBy: 'User',
      hierarchy: 'Child',
      dependsOn: [apiId]
    };
    resources[flowId].dependsOn.push(apiId, connectionId);
    apisMap[connector] = apiId;
    connectionsMap[connector] = connectionId;
    connectionReferences[connector] = {
      connectionName: `${connector.replaceAll('_', '-')}-${connectionId}`,
      source: 'Embedded',
      id: `${API_ROOT}${connector}`,
      tier: 'NotSpecified'
    };
  }
  const cleanDefinition = clone(definition);
  cleanDefinition.metadata = {
    provisioningMethod: 'FromDefinition',
    failureAlertSubscription: true,
    clientLastModifiedTime: createdTime
  };
  const files = {
    'manifest.json': {
      schema: '1.0',
      details: {
        displayName, description, createdTime,
        packageTelemetryId: resourceId(`package:${key}`),
        creator: 'Firm Automation Kit', sourceEnvironment: ''
      },
      resources
    },
    'Microsoft.Flow/flows/manifest.json': { packageSchemaVersion: '1.0', flowAssets: { assetPaths: [flowId] } },
    [`${base}/apisMap.json`]: apisMap,
    [`${base}/connectionsMap.json`]: connectionsMap,
    [`${base}/definition.json`]: {
      name: flowId,
      id: `/providers/Microsoft.Flow/flows/${flowId}`,
      type: 'Microsoft.Flow/flows',
      properties: {
        apiId: `${API_ROOT}shared_logicflows`,
        displayName,
        definition: cleanDefinition,
        connectionReferences,
        flowFailureAlertSubscribed: false
      }
    }
  };
  const validation = validatePackage(files);
  if (!validation.valid) throw new Error(`Invalid generated package ${key}:\n${validation.errors.join('\n')}`);
  return { flowId, files, validation };
}

/**
 * Validate structural references and action order, without simulating a tenant.
 * This deliberately reports what it checks; it is not an import certification.
 */
function validatePackage(files) {
  const errors = [];
  const warnings = [];
  const root = files['manifest.json'];
  const flowManifest = files['Microsoft.Flow/flows/manifest.json'];
  if (root?.schema !== '1.0') errors.push('Root manifest schema must be 1.0.');
  if (flowManifest?.packageSchemaVersion !== '1.0') errors.push('Flow manifest packageSchemaVersion must be 1.0.');
  const assetPaths = flowManifest?.flowAssets?.assetPaths;
  if (!Array.isArray(assetPaths) || assetPaths.length !== 1) errors.push('Each legacy package must contain exactly one flow asset.');
  if (!assetPaths?.length) return { valid: false, errors, warnings, actionCount: 0 };
  const flowId = assetPaths[0];
  const base = `Microsoft.Flow/flows/${flowId}`;
  const wrapper = files[`${base}/definition.json`];
  const def = wrapper?.properties?.definition;
  const refs = wrapper?.properties?.connectionReferences || {};
  const apis = files[`${base}/apisMap.json`] || {};
  const connections = files[`${base}/connectionsMap.json`] || {};
  const resources = root?.resources || {};
  if (resources[flowId]?.type !== 'Microsoft.Flow/flows') errors.push('Flow asset is missing from the root resources.');
  if (resources[flowId]?.suggestedCreationType !== 'New') warnings.push('Import should use Create as New to avoid updating an existing flow.');
  if (wrapper?.type !== 'Microsoft.Flow/flows') errors.push('definition.json must wrap a Microsoft.Flow/flows resource.');
  if (def?.$schema !== SCHEMA) errors.push('Workflow schema URL is missing or unexpected.');
  if (!def?.parameters?.$authentication || !def?.parameters?.$connections) errors.push('Workflow connection/authentication parameters are required.');
  if (Object.keys(def?.triggers || {}).length !== 1) errors.push('Exactly one trigger is required.');
  if (!Object.keys(def?.actions || {}).length) errors.push('The workflow must contain executable actions.');
  const used = usedConnectors(def || {});
  for (const connector of used) {
    const apiId = apis[connector];
    const connectionId = connections[connector];
    if (resources[apiId]?.id !== `${API_ROOT}${connector}`) errors.push(`API mapping missing or mismatched: ${connector}.`);
    if (resources[connectionId]?.type !== 'Microsoft.PowerApps/apis/connections') errors.push(`Connection mapping missing: ${connector}.`);
    if (!resources[connectionId]?.dependsOn?.includes(apiId)) errors.push(`Connection dependency missing: ${connector}.`);
    if (refs[connector]?.id !== `${API_ROOT}${connector}`) errors.push(`connectionReferences entry missing: ${connector}.`);
    if (!resources[flowId]?.dependsOn?.includes(apiId) || !resources[flowId]?.dependsOn?.includes(connectionId)) errors.push(`Flow dependency missing: ${connector}.`);
  }
  const allActionNames = new Set();
  const actionRecords = [];
  const validStatuses = new Set(['Succeeded', 'Failed', 'Skipped', 'TimedOut']);
  function inspectScope(actions, scopeName) {
    const siblings = new Set(Object.keys(actions || {}));
    for (const [name, node] of Object.entries(actions || {})) {
      if (allActionNames.has(name)) errors.push(`Duplicate action name ${name}.`);
      allActionNames.add(name);
      actionRecords.push([name, node]);
      if (!node || typeof node !== 'object' || !node.type) { errors.push(`Missing action type: ${name}.`); continue; }
      for (const [dependency, statuses] of Object.entries(node.runAfter || {})) {
        if (!siblings.has(dependency)) errors.push(`runAfter ${name} references non-sibling ${dependency} in ${scopeName}.`);
        if (!Array.isArray(statuses) || !statuses.length || statuses.some(s => !validStatuses.has(s))) errors.push(`Invalid runAfter status on ${name}.`);
      }
      if (node.type === 'OpenApiConnection') {
        const host = node.inputs?.host;
        if (!host?.operationId || !host?.connectionName || !host?.apiId) errors.push(`Incomplete connector host on ${name}.`);
        if (host?.connectionName && !refs[host.connectionName]) errors.push(`Unmapped connector name on ${name}: ${host.connectionName}.`);
        const connector = host?.apiId?.slice(API_ROOT.length);
        const required = REQUIRED_PARAMETERS[`${connector}:${host?.operationId}`] || [];
        for (const parameter of required) {
          if (!Object.hasOwn(node.inputs?.parameters || {}, parameter)) errors.push(`Required parameter ${parameter} missing on ${name}.`);
        }
        if (node.inputs?.retryPolicy && !['none', 'fixed', 'exponential'].includes(node.inputs.retryPolicy.type)) errors.push(`Unsupported retry policy on ${name}.`);
      }
      if (node.actions) inspectScope(node.actions, name);
      if (node.else?.actions) inspectScope(node.else.actions, `${name}/else`);
      if (node.default?.actions) inspectScope(node.default.actions, `${name}/default`);
      for (const [caseName, caseNode] of Object.entries(node.cases || {})) if (caseNode.actions) inspectScope(caseNode.actions, `${name}/${caseName}`);
    }
    const visiting = new Set();
    const visited = new Set();
    function walk(name) {
      if (visiting.has(name)) { errors.push(`runAfter cycle in ${scopeName}: ${name}.`); return; }
      if (visited.has(name)) return;
      visiting.add(name);
      for (const dependency of Object.keys(actions[name]?.runAfter || {})) if (siblings.has(dependency)) walk(dependency);
      visiting.delete(name); visited.add(name);
    }
    for (const name of siblings) walk(name);
  }
  inspectScope(def?.actions || {}, 'root');
  const serialized = JSON.stringify(def || {});
  const actionReference = /(?:outputs|body|actions|result|items)\('([^']+)'\)/g;
  for (const match of serialized.matchAll(actionReference)) if (!allActionNames.has(match[1])) errors.push(`Expression references missing action ${match[1]}.`);
  const parameterReference = /parameters\('([^']+)'\)/g;
  for (const match of serialized.matchAll(parameterReference)) if (!Object.hasOwn(def?.parameters || {}, match[1])) errors.push(`Expression references missing parameter ${match[1]}.`);
  if (actionRecords.length > 500) errors.push('Flow exceeds 500 actions.');
  return { valid: errors.length === 0, errors: [...new Set(errors)], warnings: [...new Set(warnings)], actionCount: actionRecords.length, connectors: used };
}

const CRC_TABLE = (() => {
  const result = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    result[n] = c >>> 0;
  }
  return result;
})();

function crc32(bytes) {
  let c = 0xffffffff;
  for (const b of bytes) c = CRC_TABLE[(c ^ b) & 255] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/** Deterministic ZIP writer. JSON objects, strings and Buffers are supported. */
function zip(files, { compress = true } = {}) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  const entries = Object.entries(files).sort(([a], [b]) => a.localeCompare(b));
  if (entries.length > 65535) throw new Error('Too many ZIP entries.');
  for (const [name, value] of entries) {
    if (!name || name.startsWith('/') || name.includes('\\') || name.split('/').includes('..')) throw new Error(`Unsafe ZIP member path ${name}.`);
    const filename = Buffer.from(name, 'utf8');
    const raw = Buffer.isBuffer(value) ? value : Buffer.from(typeof value === 'string' ? value : `${JSON.stringify(value, null, 2)}\n`, 'utf8');
    const bytes = compress ? deflateRawSync(raw, { level: 9 }) : raw;
    if (filename.length > 65535 || raw.length > 0xffffffff || bytes.length > 0xffffffff || offset > 0xffffffff) throw new Error('ZIP64 is not supported by this small package writer.');
    const checksum = crc32(raw);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(compress ? 8 : 0, 8);
    local.writeUInt16LE(23948, 12); // 2026-12-12, midnight. Reproducible build.
    local.writeUInt32LE(checksum, 14);
    local.writeUInt32LE(bytes.length, 18);
    local.writeUInt32LE(raw.length, 22);
    local.writeUInt16LE(filename.length, 26);
    localParts.push(local, filename, bytes);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(compress ? 8 : 0, 10);
    central.writeUInt16LE(23948, 14);
    central.writeUInt32LE(checksum, 16);
    central.writeUInt32LE(bytes.length, 20);
    central.writeUInt32LE(raw.length, 24);
    central.writeUInt16LE(filename.length, 28);
    central.writeUInt32LE(offset, 42);
    centralParts.push(central, filename);
    offset += local.length + filename.length + bytes.length;
  }
  const central = Buffer.concat(centralParts);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(central.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...localParts, central, end]);
}

function writePackage(spec, zipPath, { unpackDirectory } = {}) {
  const result = buildPackage(spec);
  fs.mkdirSync(path.dirname(zipPath), { recursive: true });
  fs.writeFileSync(zipPath, zip(result.files));
  if (unpackDirectory) {
    for (const [relativePath, value] of Object.entries(result.files)) {
      const destination = path.join(unpackDirectory, relativePath);
      fs.mkdirSync(path.dirname(destination), { recursive: true });
      fs.writeFileSync(destination, `${JSON.stringify(value, null, 2)}\n`);
    }
  }
  return { ...result, zipPath };
}

module.exports = { SCHEMA, API_ROOT, CONNECTORS, REQUIRED_PARAMETERS, resourceId, action, manualTrigger, workflow, usedConnectors, buildPackage, validatePackage, crc32, zip, writePackage };
