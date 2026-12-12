'use strict';

/**
 * Small, explicit Workflow Definition Language test interpreter.
 * Executes authored definitions against injected connector doubles. It does not
 * emulate Microsoft's designer, connector authorization, throttling, or service.
 * Unsupported expressions/actions fail, rather than returning a convenient value.
 */
const { isDeepStrictEqual } = require('node:util');

class Parser {
  constructor(text) { this.text = text; this.index = 0; }
  fail(message) { throw new Error(`WDL syntax ${message} at ${this.index}: ${this.text.slice(Math.max(0, this.index - 35), this.index + 65)}`); }
  space() { while (/\s/.test(this.text[this.index] || '') && this.index < this.text.length) this.index++; }
  peek(text) { this.space(); return this.text.startsWith(text, this.index); }
  consume(text) { this.space(); if (!this.text.startsWith(text, this.index)) this.fail(`expected ${text}`); this.index += text.length; }
  string() {
    this.consume("'"); let value = '';
    while (this.index < this.text.length) {
      const ch = this.text[this.index++];
      if (ch !== "'") { value += ch; continue; }
      if (this.text[this.index] === "'") { this.index++; value += "'"; continue; }
      return value;
    }
    this.fail('unclosed string');
  }
  identifier() { this.space(); const m = /^[A-Za-z_$][A-Za-z0-9_$-]*/.exec(this.text.slice(this.index)); if (!m) this.fail('expected identifier'); this.index += m[0].length; return m[0]; }
  expression() {
    this.space(); let node;
    if (this.peek("'")) node = { kind: 'literal', value: this.string() };
    else {
      const number = /^-?\d+(?:\.\d+)?/.exec(this.text.slice(this.index));
      if (number) { this.index += number[0].length; node = { kind: 'literal', value: Number(number[0]) }; }
      else {
        const name = this.identifier();
        if (['true', 'false', 'null'].includes(name)) node = { kind: 'literal', value: name === 'null' ? null : name === 'true' };
        else { this.consume('('); const args = []; if (!this.peek(')')) { do { args.push(this.expression()); if (!this.peek(',')) break; this.consume(','); } while (true); } this.consume(')'); node = { kind: 'call', name, args }; }
      }
    }
    while (this.peek('?[') || this.peek('[') || this.peek('.')) {
      if (this.peek('.')) { this.consume('.'); node = { kind: 'property', base: node, key: { kind: 'literal', value: this.identifier() } }; }
      else { if (this.peek('?[')) this.consume('?['); else this.consume('['); const key = this.expression(); this.consume(']'); node = { kind: 'property', base: node, key }; }
    }
    return node;
  }
  parse() { const result = this.expression(); this.space(); if (this.index !== this.text.length) this.fail('trailing input'); return result; }
}

const parse = expression => new Parser(expression.startsWith('@') ? expression.slice(1) : expression).parse();
const string = value => value === null || value === undefined ? '' : typeof value === 'string' ? value : typeof value === 'object' ? JSON.stringify(value) : String(value);
const clone = value => value === undefined ? undefined : structuredClone(value);
const empty = value => value === null || value === undefined || (typeof value === 'string' || Array.isArray(value) ? value.length === 0 : typeof value === 'object' ? Object.keys(value).length === 0 : false);
const integer = value => { if (!/^-?\d+$/.test(string(value))) throw new Error(`int() cannot convert ${string(value)}`); return Number(value); };

function dateFormat(value, format = 'o') {
  const date = new Date(value); if (Number.isNaN(date.valueOf())) throw new Error(`Invalid date ${value}`);
  const iso = date.toISOString();
  if (format === 'o' || format === 'O') return iso;
  const parts = { yyyy: iso.slice(0, 4), MM: iso.slice(5, 7), dd: iso.slice(8, 10), HH: iso.slice(11, 13), mm: iso.slice(14, 16), ss: iso.slice(17, 19) };
  return format.replace(/yyyy|MM|dd|HH|mm|ss/g, token => parts[token]).replaceAll("'", '');
}

function timezone(value, from, to, format = 'o') {
  const map = { 'Israel Standard Time': 'Asia/Jerusalem', UTC: 'UTC' };
  if (!map[from] || !map[to]) throw new Error(`Unsupported test timezone ${from} to ${to}`);
  if (from === to) return dateFormat(value, format);
  if (from === 'UTC') {
    const parts = new Intl.DateTimeFormat('en-CA', { timeZone: map[to], year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' }).formatToParts(new Date(value));
    const get = name => parts.find(p => p.type === name).value;
    return dateFormat(`${get('year')}-${get('month')}-${get('day')}T${get('hour')}:${get('minute')}:${get('second')}Z`, format);
  }
  const local = new Date(String(value).replace(/Z$/, '') + 'Z');
  let candidate = new Date(local);
  for (let i = 0; i < 3; i++) { const rendered = new Date(timezone(candidate.toISOString(), 'UTC', from)); candidate = new Date(candidate.valueOf() + local.valueOf() - rendered.valueOf()); }
  return dateFormat(candidate, format);
}

function evaluateAst(node, context) {
  if (node.kind === 'literal') return node.value;
  if (node.kind === 'property') { const base = evaluateAst(node.base, context); return base === null || base === undefined ? null : (base[evaluateAst(node.key, context)] ?? null); }
  const name = node.name.toLowerCase();
  if (name === 'if') return evaluateAst(node.args[evaluateAst(node.args[0], context) ? 1 : 2], context);
  const a = node.args.map(n => evaluateAst(n, context));
  switch (name) {
    case 'outputs': return context.results[a[0]]?.outputs ?? null;
    case 'body': return context.results[a[0]]?.outputs?.body ?? null;
    case 'actions': return context.results[a[0]] ?? null;
    case 'result': return context.results[a[0]]?.children ?? [];
    case 'triggerbody': return context.trigger;
    case 'triggeroutputs': return { body: context.trigger, headers: context.triggerHeaders || {} };
    case 'workflow': return { name: context.workflowName, run: { name: context.runId } };
    case 'items': if (!(a[0] in context.items)) throw new Error(`items(${a[0]}) outside loop`); return context.items[a[0]];
    case 'item': return context.item;
    case 'parameters': return context.parameters[a[0]];
    case 'variables': return context.variables[a[0]];
    case 'utcnow': return a.length ? dateFormat(context.now, a[0]) : context.now;
    case 'guid': return `00000000-0000-4000-8000-${String(++context.guidCounter).padStart(12, '0')}`;
    case 'and': return a.every(Boolean);
    case 'or': return a.some(Boolean);
    case 'not': return !a[0];
    case 'equals': return isDeepStrictEqual(a[0], a[1]);
    case 'greater': return a[0] > a[1];
    case 'greaterorequals': return a[0] >= a[1];
    case 'less': return a[0] < a[1];
    case 'lessorequals': return a[0] <= a[1];
    case 'coalesce': return a.find(v => v !== null && v !== undefined) ?? null;
    case 'empty': return empty(a[0]);
    case 'string': return string(a[0]);
    case 'int': return integer(a[0]);
    case 'float': { const v = Number(a[0]); if (!Number.isFinite(v)) throw new Error('Invalid float'); return v; }
    case 'bool': if (typeof a[0] === 'boolean') return a[0]; if (a[0] === 'true') return true; if (a[0] === 'false') return false; throw new Error('Invalid bool');
    case 'isint': return /^-?\d+$/.test(string(a[0]));
    case 'json': return JSON.parse(a[0]);
    case 'concat': return a.map(string).join('');
    case 'trim': return string(a[0]).trim();
    case 'tolower': return string(a[0]).toLowerCase();
    case 'toupper': return string(a[0]).toUpperCase();
    case 'split': return string(a[0]).split(a[1]);
    case 'join': return a[0].join(a[1]);
    case 'replace': return string(a[0]).split(a[1]).join(a[2]);
    case 'substring': if (a[1] < 0 || a[1] > a[0].length || (a.length > 2 && a[1] + a[2] > a[0].length)) throw new Error('substring outside bounds'); return a[0].slice(a[1], a.length > 2 ? a[1] + a[2] : undefined);
    case 'startswith': return string(a[0]).startsWith(a[1]);
    case 'endswith': return string(a[0]).endsWith(a[1]);
    case 'indexof': return string(a[0]).indexOf(a[1]);
    case 'length': if (a[0] === null || a[0] === undefined || typeof a[0].length !== 'number') throw new Error('length requires string/array'); return a[0].length;
    case 'contains': return Array.isArray(a[0]) ? a[0].some(v => isDeepStrictEqual(v, a[1])) : typeof a[0] === 'string' ? a[0].includes(a[1]) : a[0] && typeof a[0] === 'object' ? Object.hasOwn(a[0], a[1]) : false;
    case 'first': return a[0]?.[0] ?? null;
    case 'last': return a[0]?.[a[0].length - 1] ?? null;
    case 'createarray': return a;
    case 'array': return Array.isArray(a[0]) ? a[0] : [a[0]];
    case 'union': return a.flat().filter((v, i, all) => all.findIndex(x => isDeepStrictEqual(x, v)) === i);
    case 'intersection': return a[0].filter(v => a.slice(1).every(x => x.some(y => isDeepStrictEqual(v, y))));
    case 'take': return a[0].slice(0, a[1]);
    case 'skip': return a[0].slice(a[1]);
    case 'range': return Array.from({ length: a[1] }, (_, i) => a[0] + i);
    case 'min': return Math.min(...a.flat());
    case 'max': return Math.max(...a.flat());
    case 'add': return a[0] + a[1];
    case 'sub': return a[0] - a[1];
    case 'mul': return a[0] * a[1];
    case 'div': if (a[1] === 0) throw new Error('Division by zero'); return Number.isInteger(a[0]) && Number.isInteger(a[1]) ? Math.trunc(a[0] / a[1]) : a[0] / a[1];
    case 'mod': return a[0] % a[1];
    case 'uricomponent': case 'encodeuricomponent': return encodeURIComponent(a[0]).replace(/[!'()*]/g, c => `%${c.charCodeAt(0).toString(16).toUpperCase()}`);
    case 'decodeuricomponent': return decodeURIComponent(a[0]);
    case 'base64': return Buffer.from(string(a[0])).toString('base64');
    case 'base64tostring': return Buffer.from(a[0], 'base64').toString('utf8');
    case 'setproperty': case 'addproperty': return { ...a[0], [a[1]]: a[2] };
    case 'removeproperty': { const result = { ...a[0] }; delete result[a[1]]; return result; }
    case 'formatdatetime': return dateFormat(a[0], a[1]);
    case 'adddays': return dateFormat(new Date(new Date(a[0]).valueOf() + Number(a[1]) * 86400000), a[2]);
    case 'addhours': return dateFormat(new Date(new Date(a[0]).valueOf() + Number(a[1]) * 3600000), a[2]);
    case 'addminutes': return dateFormat(new Date(new Date(a[0]).valueOf() + Number(a[1]) * 60000), a[2]);
    case 'addtotime': { const d = new Date(a[0]), n = Number(a[1]); const u = a[2].toLowerCase(); if (u === 'month') d.setUTCMonth(d.getUTCMonth() + n); else if (u === 'year') d.setUTCFullYear(d.getUTCFullYear() + n); else if (u === 'day') d.setUTCDate(d.getUTCDate() + n); else throw new Error(`Unsupported addToTime unit ${u}`); return dateFormat(d, a[3]); }
    case 'dayofweek': return new Date(a[0]).getUTCDay();
    case 'dayofmonth': return new Date(a[0]).getUTCDate();
    case 'converttimezone': return timezone(a[0], a[1], a[2], a[3]);
    case 'converttoutc': return timezone(a[0], a[1], 'UTC', a[2]);
    case 'convertfromutc': return timezone(a[0], 'UTC', a[1], a[2]);
    case 'ticks': {const time=new Date(a[0]).valueOf();if(!Number.isFinite(time))throw new Error(`Invalid ticks date ${a[0]}`);return time * 10000 + 621355968000000000;}
    default: throw new Error(`Unsupported WDL function ${node.name}`);
  }
}

function resolve(value, context) {
  if (Array.isArray(value)) return value.map(v => resolve(v, context));
  if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value).map(([k, v]) => [k, resolve(v, context)]));
  if (typeof value !== 'string') return value;
  if (value.startsWith('@@')) return value.slice(1);
  if (value.startsWith('@') && !value.startsWith('@{')) return evaluateAst(parse(value), context);
  return value.replace(/@\{([^{}]*)\}/g, (_, expression) => string(evaluateAst(parse(expression), context)));
}

class Terminated extends Error { constructor(status, detail) { super(detail?.message || status); this.status = status; this.detail = detail; } }

/** JSON Schema features used by the authored Parse JSON action. */
function validateJson(value,schema,path='$'){
  if(!schema||typeof schema!=='object')return;
  const types=Array.isArray(schema.type)?schema.type:[schema.type];
  const matches=t=>t===undefined||t==='null'&&value===null||t==='array'&&Array.isArray(value)||t==='object'&&value!==null&&typeof value==='object'&&!Array.isArray(value)||t==='integer'&&Number.isInteger(value)||t==='number'&&typeof value==='number'&&Number.isFinite(value)||t==='string'&&typeof value==='string'||t==='boolean'&&typeof value==='boolean';
  if(!types.some(matches))throw new Error(`ParseJson ${path}: expected ${types.join('|')}`);
  if(schema.enum&&!schema.enum.some(v=>isDeepStrictEqual(v,value)))throw new Error(`ParseJson ${path}: value outside enum`);
  if(typeof value==='string'){
    if(schema.minLength!==undefined&&value.length<schema.minLength||schema.maxLength!==undefined&&value.length>schema.maxLength)throw new Error(`ParseJson ${path}: string length outside bounds`);
    if(schema.format==='date-time'&&(!/^\d{4}-\d{2}-\d{2}T/.test(value)||!Number.isFinite(new Date(value).valueOf())))throw new Error(`ParseJson ${path}: invalid date-time`);
  }
  if(typeof value==='number'&&(schema.minimum!==undefined&&value<schema.minimum||schema.maximum!==undefined&&value>schema.maximum))throw new Error(`ParseJson ${path}: number outside bounds`);
  if(Array.isArray(value)){
    if(schema.minItems!==undefined&&value.length<schema.minItems||schema.maxItems!==undefined&&value.length>schema.maxItems)throw new Error(`ParseJson ${path}: array length outside bounds`);
    value.forEach((v,i)=>validateJson(v,schema.items,`${path}[${i}]`));
  }else if(value&&typeof value==='object'){
    for(const key of schema.required||[])if(!Object.hasOwn(value,key))throw new Error(`ParseJson ${path}: missing required ${key}`);
    for(const[key,child]of Object.entries(value)){if(schema.additionalProperties===false&&!Object.hasOwn(schema.properties||{},key))throw new Error(`ParseJson ${path}: unexpected property ${key}`);validateJson(child,schema.properties?.[key],`${path}.${key}`);}
  }
}

class Runner {
  constructor(definition, connector, options = {}) {
    this.definition = definition; this.connector = connector; this.executed = 0; this.maxActions = options.maxActions || 10000;
    this.context = { results: {}, variables: {}, items: {}, item: null, trigger: options.trigger || {}, triggerHeaders: options.triggerHeaders || {}, now: options.now || '2026-12-13T08:00:00.000Z', runId: options.runId || 'test-run-001', workflowName: options.workflowName || 'native-offline-test', guidCounter: 0, parameters: Object.fromEntries(Object.entries(definition.parameters || {}).map(([k, v]) => [k, v.defaultValue])) };
    this.errors = []; this.trace = [];
  }
  skipped(name, action) {
    this.context.results[name] = { name, status: 'Skipped', outputs: undefined };
    for (const list of [action.actions, action.else?.actions, action.default?.actions, ...Object.values(action.cases || {}).map(x => x.actions)]) for (const [child, node] of Object.entries(list || {})) this.skipped(child, node);
  }
  async block(actions) {
    const waiting = new Set(Object.keys(actions || {})); const local = new Map();
    while (waiting.size) {
      let progressed = false;
      for (const name of [...waiting]) {
        const action = actions[name]; const dependencies = Object.entries(action.runAfter || {});
        if (dependencies.some(([dependency]) => waiting.has(dependency))) continue;
        progressed = true; waiting.delete(name);
        if (dependencies.some(([dependency, statuses]) => !statuses.includes(this.context.results[dependency]?.status))) { this.skipped(name, action); local.set(name, this.context.results[name]); continue; }
        const result = await this.execute(name, action); local.set(name, result);
      }
      if (!progressed) throw new Error(`Unresolvable runAfter graph: ${[...waiting].join(',')}`);
    }
    const failures = [...local].filter(([, r]) => r.status === 'Failed' || r.status === 'TimedOut');
    const unhandled = failures.filter(([name, result]) => !Object.entries(actions).some(([other, action]) => action.runAfter?.[name]?.includes(result.status) && local.get(other)?.status === 'Succeeded'));
    return { status: unhandled.length ? 'Failed' : 'Succeeded', children: [...local.values()] };
  }
  async execute(name, action) {
    if (++this.executed > this.maxActions) throw new Error('Test execution action limit exceeded');
    const result = { name, status: 'Succeeded', outputs: undefined }; this.context.results[name] = result; this.trace.push(name);
    try {
      switch (action.type) {
        case 'Compose': result.outputs = resolve(action.inputs, this.context); break;
        case 'OpenApiConnection': {
          const params = resolve(action.inputs.parameters || {}, this.context);
          result.outputs = { body: await this.connector({ name, connector: action.inputs.host.connectionName, operation: action.inputs.host.operationId, parameters: params, retryPolicy: action.inputs.retryPolicy }, this) }; break;
        }
        case 'If': {
          const decision = typeof action.expression === 'string' ? resolve(action.expression, this.context) : this.conditionObject(action.expression);
          const selected = decision ? action.actions : action.else?.actions || {};
          const omitted = decision ? action.else?.actions || {} : action.actions || {};
          for (const [child, node] of Object.entries(omitted)) this.skipped(child, node);
          Object.assign(result, await this.block(selected)); break;
        }
        case 'Scope': Object.assign(result, await this.block(action.actions)); break;
        case 'Foreach': {
          const values = resolve(action.foreach, this.context); if (!Array.isArray(values)) throw new Error('Foreach requires array');
          result.children = []; for (const item of values) { this.context.items[name] = item; const iteration = await this.block(action.actions); result.children.push(iteration); if (iteration.status !== 'Succeeded') result.status = 'Failed'; } delete this.context.items[name]; break;
        }
        case 'Until': {
          result.children = []; let completed = false; const limit = action.limit?.count || 60;
          for (let i = 0; i < limit; i++) { const round = await this.block(action.actions); result.children.push(round); if (round.status !== 'Succeeded') { result.status = 'Failed'; break; } if (resolve(action.expression, this.context)) { completed = true; break; } }
          if (!completed && result.status !== 'Failed') throw new Error('Until reached configured limit'); break;
        }
        case 'Query': case 'Select': {
          const input = resolve(action.inputs.from, this.context); if (!Array.isArray(input)) throw new Error(`${action.type} requires array`); const previous = this.context.item;
          try { result.outputs = { body: action.type === 'Query' ? input.filter(item => { this.context.item = item; return resolve(action.inputs.where, this.context); }) : input.map(item => { this.context.item = item; return resolve(action.inputs.select, this.context); }) }; } finally { this.context.item = previous; } break;
        }
        case 'ParseJson': { const input = resolve(action.inputs.content, this.context);const parsed=typeof input === 'string' ? JSON.parse(input) : input;validateJson(parsed,action.inputs.schema);result.outputs = { body: parsed }; break; }
        case 'InitializeVariable': for (const v of action.inputs.variables) this.context.variables[v.name] = resolve(v.value, this.context); break;
        case 'SetVariable': this.context.variables[action.inputs.name] = resolve(action.inputs.value, this.context); break;
        case 'AppendToArrayVariable': this.context.variables[action.inputs.name].push(resolve(action.inputs.value, this.context)); break;
        case 'AppendToStringVariable': this.context.variables[action.inputs.name] += string(resolve(action.inputs.value, this.context)); break;
        case 'IncrementVariable': this.context.variables[action.inputs.name] += Number(resolve(action.inputs.value, this.context)); break;
        case 'DecrementVariable': this.context.variables[action.inputs.name] -= Number(resolve(action.inputs.value, this.context)); break;
        case 'Terminate': throw new Terminated(action.inputs.runStatus, action.inputs.runError);
        case 'Wait': result.outputs = {}; break;
        default: throw new Error(`Unsupported WDL action type ${action.type}`);
      }
    } catch (error) {
      if (error instanceof Terminated) throw error;
      result.status = error.status === 'TimedOut' ? 'TimedOut' : 'Failed'; result.error = { message: error.message, code: error.code || 'OfflineFailure' }; this.errors.push({ action: name, ...result.error });
    }
    this.context.results[name] = result; return result;
  }
  conditionObject(value) {
    const [name, args] = Object.entries(value)[0];
    const a = args.map(x => x && typeof x === 'object' && !Array.isArray(x) ? this.conditionObject(x) : resolve(x, this.context));
    if (name === 'and') return a.every(Boolean); if (name === 'or') return a.some(Boolean); if (name === 'not') return !a[0]; if (name === 'equals') return isDeepStrictEqual(a[0], a[1]); if (name === 'greater') return a[0] > a[1]; if (name === 'less') return a[0] < a[1]; throw new Error(`Unsupported object condition ${name}`);
  }
  async run() {
    try { const result = await this.block(this.definition.actions); return { ...result, results: this.context.results, variables: this.context.variables, errors: this.errors, trace: this.trace, executed: this.executed }; }
    catch (error) { if (error instanceof Terminated) return { status: error.status, terminated: true, detail: error.detail, results: this.context.results, errors: this.errors, trace: this.trace, executed: this.executed }; throw error; }
  }
}

/** Parse every whole expression in a definition. No unknown syntax is ignored. */
function inspectExpressions(definition) {
  const failures = []; let count = 0;
  function walk(value, path) { if (Array.isArray(value)) return value.forEach((v, i) => walk(v, `${path}[${i}]`)); if (value && typeof value === 'object') return Object.entries(value).forEach(([k, v]) => walk(v, `${path}.${k}`)); if (typeof value === 'string' && value.startsWith('@') && !value.startsWith('@@') && !value.startsWith('@{')) { count++; try { parse(value); } catch (error) { failures.push({ path, message: error.message }); } } }
  walk(definition, 'definition'); return { count, failures, passed: failures.length === 0 };
}

module.exports = { Parser, parse, evaluateAst, resolve, Runner, inspectExpressions, validateJson, string, empty, dateFormat, timezone };
