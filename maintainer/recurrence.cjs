'use strict';

/** Build a native cloud flow that proposes the next period; it never approves it. */
const H = require('./common.cjs');
const {q,expr,compose,cond,each,scope,stop,c,d,rows,etag,item,listQuery,rowUri,http,write,readSettings,ownedFilter,eqFilter,andFilter,workflow} = H;

const LOOP = 'Each_completed_engagement';
const source = () => d('Read_source');
const sourceId = () => `${item(LOOP)}?['Id']`;
const sourceUri = () => rowUri('FAK-Engagements', sourceId());
const target = () => `outputs('Next_period_key')`;
const currentTarget = () => `${source()}?['NextPeriodKey']`;
const sourceKey = () => `${source()}?['EngagementKey']`;

/**
 * Re-read and conditionally stamp one owned source row. A stale run cannot
 * overwrite another claim or write through a source that stopped being Complete.
 */
function stamp(prefix, values, {after, expectedKey, allowBlank = false, preserveProposed = true} = {}) {
  const a = {};
  const read = `${prefix}_read_source`;
  const current = d(read);
  a[read] = http(sourceUri(), 'GET', undefined, after);
  const conditions = [
    `equals(${current}?['WorkspaceKey'],${c('workspaceKey')})`,
    `equals(${current}?['State'],'Complete')`,
  ];
  if (preserveProposed) conditions.push(`not(equals(${current}?['NextPeriodState'],'Proposed'))`);
  if (expectedKey) {
    const same = `equals(coalesce(${current}?['NextPeriodKey'],''),${expectedKey})`;
    conditions.push(allowBlank ? `or(empty(${current}?['NextPeriodKey']),${same})` : same);
  }
  const updates = {};
  write(updates,`${prefix}_write`,sourceUri(),values,undefined,etag(read));
  a[`${prefix}_check_source`] = cond(`and(${conditions.join(',')})`,updates,{
    [`${prefix}_changed`]:compose('The source changed or already recorded a proposal. This run left it unchanged.'),
  },read);
  return a;
}

function proposedStamp(prefix, key, after, allowBlank = false) {
  return stamp(prefix,{
    NextPeriodKey: expr(key), NextPeriodState: 'Proposed',
    ErrorNote: '',
  },{after,expectedKey:key,allowBlank});
}

function heldStamp(prefix, key, message, after, allowBlank = false) {
  return stamp(prefix,{
    ...(key ? {NextPeriodKey:expr(key)} : {}), NextPeriodState:'Held', ErrorNote:message,
  },{after,expectedKey:key,allowBlank});
}

function sameProposal(record, key) {
  return `and(equals(${record}?['WorkspaceKey'],${c('workspaceKey')}),equals(${record}?['EngagementKey'],${key}),equals(${record}?['PreviousEngagementKey'],${sourceKey()}))`;
}

function existingProposalBranch(prefix, readName, key, allowBlank) {
  const r = rows(readName);
  const recordName = `${prefix}_proposal_record`;
  const record = `outputs('${recordName}')`;
  return {
    [recordName]:compose(expr(`first(if(empty(${r}),createArray(json('{}')),${r}))`)),
    [`${prefix}_matches_owner`]:cond(`and(equals(length(${r}),1),${sameProposal(record,key)})`,
      proposedStamp(`${prefix}_record`,key,undefined,allowBlank),
      heldStamp(`${prefix}_missing`,key,'RECURRENCE_HOLD: Exactly one proposal with the expected workspace and source-engagement markers cannot be confirmed. This flow only checks an existing claim; it will not create again. Review the run and engagement list before recovery.',undefined,allowBlank),recordName),
  };
}

function reconcileClaim() {
  const a = {};
  a.Read_claimed_proposal = http(listQuery('FAK-Engagements',eqFilter('EngagementKey',currentTarget()),2));
  a.Reconcile_claim = scope(existingProposalBranch('Reconcile','Read_claimed_proposal',currentTarget(),false),'Read_claimed_proposal');
  return a;
}

function createProposal() {
  const a = {};
  const build = {};
  write(build,'Claim_next_period',sourceUri(),{
    NextPeriodKey:expr(target()), NextPeriodState:'Claimed', ErrorNote:'',
  },undefined,etag('Read_source'));
  write(build,'Create_draft_proposal',H.li('FAK-Engagements')+'/items',{
    Title:expr(`concat('Next period: ',toLower(trim(${source()}?['ClientCode'])),' ',outputs('Next_period_start'),' - ',outputs('Next_period_end'))`),
    WorkspaceKey:expr(c('workspaceKey')),
    EngagementKey:expr(target()),
    ClientCode:expr(`toLower(trim(${source()}?['ClientCode']))`),
    ClientName:expr(`${source()}?['ClientName']`),
    ClientEmail:expr(`coalesce(${source()}?['ClientEmail'],'')`),
    PeriodStart:expr(`concat(outputs('Next_period_start'),'T00:00:00Z')`),
    PeriodEnd:expr(`concat(outputs('Next_period_end'),'T00:00:00Z')`),
    StartDate:expr(`concat(outputs('Next_period_start'),'T00:00:00Z')`),
    TemplateCode:expr(`${source()}?['TemplateCode']`),
    TemplateVersion:expr(`${source()}?['TemplateVersion']`),
    State:'Draft',
    NextPeriodMonths:expr(`int(${source()}?['NextPeriodMonths'])`),
    NextPeriodState:'Off',
    PreviousEngagementKey:expr(sourceKey()),
  },'Claim_next_period');
  a.Create_once = scope(build);
  Object.assign(a,proposedStamp('Record_new_proposal',target(),'Create_once'));
  Object.assign(a,heldStamp('Hold_uncertain_create',target(),
    'RECURRENCE_HOLD: A create attempt did not return a confirmed result. The target key remains reserved. A later run may confirm an existing record, but it will never automatically create another proposal for this claim.',
    H.fail('Create_once')));
  return a;
}

function proposeNewPeriod() {
  const a = {};
  a.Next_period_start = compose(expr(`formatDateTime(addDays(${source()}?['PeriodEnd'],1),'yyyy-MM-dd')`));
  a.Next_period_end = compose(expr(`formatDateTime(addDays(addToTime(outputs('Next_period_start'),int(${source()}?['NextPeriodMonths']),'Month'),-1),'yyyy-MM-dd')`),'Next_period_start');
  a.Next_period_key = compose(expr(`concat(toLower(trim(${source()}?['ClientCode'])),'|',outputs('Next_period_start'),'|',outputs('Next_period_end'))`),'Next_period_end');
  a.Find_existing_proposal = http(listQuery('FAK-Engagements',eqFilter('EngagementKey',target()),2),'GET',undefined,'Next_period_key');
  a.Create_or_link = cond(`equals(length(${rows('Find_existing_proposal')}),0)`,createProposal(),
    existingProposalBranch('Existing','Find_existing_proposal',target(),true),'Find_existing_proposal');
  return a;
}

function validateAndPropose() {
  const s = source();
  const a = {};
  const code = `coalesce(${s}?['ClientCode'],'')`;
  const start = `coalesce(${s}?['PeriodStart'],'1900-01-01T00:00:00Z')`;
  const end = `coalesce(${s}?['PeriodEnd'],'1900-01-01T00:00:00Z')`;
  // Date fields enforce syntax in SharePoint. Defaults below make the entire
  // predicate safe to evaluate even when an optional value has been cleared.
  const valid = `and(not(empty(trim(${code}))),not(empty(${s}?['ClientName'])),not(empty(${s}?['PeriodStart'])),not(empty(${s}?['PeriodEnd'])),not(empty(${s}?['EngagementKey'])),not(empty(${s}?['TemplateCode'])),not(empty(${s}?['TemplateVersion'])),lessOrEquals(length(trim(${code})),80),not(contains(${code},'|')),not(contains(${code},decodeUriComponent('%0A'))),not(contains(${code},decodeUriComponent('%0D'))),greaterOrEquals(float(coalesce(${s}?['NextPeriodMonths'],0)),1),lessOrEquals(float(coalesce(${s}?['NextPeriodMonths'],0)),120),equals(float(coalesce(${s}?['NextPeriodMonths'],0)),float(int(coalesce(${s}?['NextPeriodMonths'],0)))),lessOrEquals(ticks(${start}),ticks(${end})),equals(${s}?['EngagementKey'],concat(toLower(trim(${code})),'|',formatDateTime(${start},'yyyy-MM-dd'),'|',formatDateTime(${end},'yyyy-MM-dd'))))`;
  const reached = `lessOrEquals(formatDateTime(${end},'yyyy-MM-dd'),formatDateTime(convertTimeZone(utcNow(),'UTC','Israel Standard Time'),'yyyy-MM-dd'))`;
  a.Source_values_valid = compose(expr(valid));
  a.Hold_invalid_source = cond("not(equals(outputs('Source_values_valid'),true))",heldStamp('Hold_invalid_values',undefined,
    'RECURRENCE_HOLD: Check required fields, client code, canonical engagement key, period dates and whole-month cadence (1 to 120). No proposal was created.'),{},'Source_values_valid');
  a.Period_ready_for_proposal = cond(`and(equals(outputs('Source_values_valid'),true),${reached})`,proposeNewPeriod(),{
    No_new_period_yet:compose('No new proposal was created. The period may be in the future or the source needs attention.'),
  },'Hold_invalid_source');
  return a;
}

function processSource() {
  const a = {};
  a.Read_source = http(sourceUri());
  const s = source();
  const owned = `and(equals(${s}?['WorkspaceKey'],${c('workspaceKey')}),equals(${s}?['State'],'Complete'),not(equals(${s}?['NextPeriodState'],'Proposed')))`;
  a.Existing_claim = cond(`and(${owned},not(empty(${s}?['NextPeriodKey'])))`,reconcileClaim(),{},'Read_source');
  a.Unclaimed_source = cond(`and(${owned},empty(${s}?['NextPeriodKey']),equals(coalesce(${s}?['NextPeriodState'],'Off'),'Off'))`,validateAndPropose(),{
    No_new_create:compose('The source was already claimed, is held, or no longer matches this worker. No new create was attempted.'),
  },'Existing_claim');
  const result = {Process_source:scope(a)};
  Object.assign(result,heldStamp('Hold_source_error',undefined,
    'RECURRENCE_HOLD: This run could not finish checking the source. Inspect its flow run and any reserved Next Period Key. Existing claims are reconciled by reads only; creation is never blindly repeated.',
    H.fail('Process_source')));
  return result;
}

function recurrenceProposals(config) {
  const a = {};
  const after = readSettings(a,config);
  a.Pause_if_disabled = cond("not(equals(outputs('Settings')?['EnableRecurrence'],true))",{
    Recurrence_paused:stop('Recurring proposals are disabled in FAK-Settings.','Succeeded'),
  },{},after);
  const enabled = {};
  const filter = ownedFilter(andFilter(q("State eq 'Complete'"),q('NextPeriodMonths gt 0'),q("NextPeriodState ne 'Proposed'")));
  enabled.Find_completed_engagements = http(listQuery('FAK-Engagements',filter,101,undefined,'Id asc'),'GET',undefined,'Pause_if_disabled');
  const max = `or(greater(length(${rows('Find_completed_engagements')}),100),not(empty(${d('Find_completed_engagements')}?['__next'])))`;
  enabled.Check_queue_limit = cond(max,{
    Queue_limit_hold:stop('More than 100 completed engagements need recurrence review. No rows were processed. Review/archive completed recurrence settings before rerunning.'),
  },{},'Find_completed_engagements');
  enabled[LOOP] = each(rows('Find_completed_engagements'),processSource(),'Check_queue_limit');
  Object.assign(a,enabled);
  a.Result = compose('This flow proposes Draft engagements only. Review the new periods and template versions before setting Approved; review frozen tasks before setting Active. Check the Needs attention view for recurrence holds.',LOOP);
  const trigger = {
    type:'Recurrence',
    recurrence:{frequency:'Day',interval:1,timeZone:'Israel Standard Time',schedule:{hours:[8],minutes:[0]}},
    runtimeConfiguration:{concurrency:{runs:1}},
  };
  return {
    key:'06-recurrence-proposals',
    displayName:'FAK 06 - Recurrence proposals',
    description:'Daily 08:00 Jerusalem proposal-only recurrence. Disabled by default, stable client-period keys, conditional claims, read-only recovery of uncertain creates. Never approves or publishes tasks.',
    definition:workflow(a,trigger),
  };
}

module.exports = {recurrenceProposals};
