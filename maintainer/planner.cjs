'use strict';
const H=require('./common.cjs');
const {q,ok,fail,done,expr,compose,cond,each,scope,set,init,query,stop,recurrence,c,d,rows,etag,li,eqFilter,safeGetList,listQuery,rowUri,http,write,readSettings,action,workflow,manualTrigger}=H;

function plannerRead(operation,parameters,after){return action('shared_planner',operation,parameters,ok(after),{retryPolicy:{type:'exponential',count:3,interval:'PT10S'}});}
const marker=id=>`concat('[FAK:',substring(${c('workspaceKey')},0,8),':',string(${id}),'] ')`;
function buckets(a,after){
  a.Read_buckets=plannerRead('ListBuckets_V3',{groupId:expr(c('groupId')),id:expr(c('planId'))},after);
  a.Matching_bucket=query("body('Read_buckets')?['value']",`equals(item()?['name'],${c('bucketName')})`,'Read_buckets');
  a.Require_one_bucket=cond("not(equals(length(body('Matching_bucket')),1))",{Stop_bucket:stop('Create exactly one bucket with the configured name in the dedicated basic Planner plan. The kit will not select an ambiguous bucket.')},{},'Matching_bucket');
}

/** Poll native task completion, then release dependency-ready owned tasks. */
function plannerWorker(config){
  const a={Initialize_reopened:init('Reopened','boolean',false)};readSettings(a,config,'Initialize_reopened');
  const work={};buckets(work);
  work.Read_active=http(safeGetList('FAK-Engagements',"'State eq ''Active'''",10,undefined,'Modified asc'),'GET',undefined,'Require_one_bucket');
  const p={Reset_reopened:set('Reopened',false),Read_active_engagement:http(rowUri('FAK-Engagements',"items('Each_active')?['Id']"),'GET',undefined,'Reset_reopened')};
  const run={Read_engagement_tasks:http(safeGetList('FAK-Tasks',eqFilter('EngagementKey',`${d('Read_active_engagement')}?['EngagementKey']`),41,undefined,'Sequence asc'))};
  const allvalid=`and(equals(length(${rows('Read_engagement_tasks')}),int(${d('Read_active_engagement')}?['SnapshotCount'])),greater(length(${rows('Read_engagement_tasks')}),0),lessOrEquals(length(${rows('Read_engagement_tasks')}),40),empty(${d('Read_engagement_tasks')}?['__next']))`;
  const process={};
  const poll={};
  poll.Read_poll_row=http(rowUri('FAK-Tasks',"items('Each_poll')?['Id']"));
  const inspect={Read_planner_task:plannerRead('GetTask_V2',{id:expr(`${d('Read_poll_row')}?['ExternalId']`)})};
  const correct={};
  write(correct,'Record_progress',rowUri('FAK-Tasks',`${d('Read_poll_row')}?['Id']`),{
    State:"@if(equals(body('Read_planner_task')?['percentComplete'],100),'Complete','Published')",
    CompletedAt:"@if(equals(body('Read_planner_task')?['percentComplete'],100),coalesce(body('Read_poll_row')?['d']?['CompletedAt'],utcNow()),null)",LastCheckedAt:'@utcNow()',ErrorNote:''
  },undefined,etag('Read_poll_row'));
  correct.Detect_reopened=cond("and(equals(body('Read_poll_row')?['d']?['State'],'Complete'),not(equals(body('Read_planner_task')?['percentComplete'],100)))",{Remember_reopened:set('Reopened',true)},{},'Record_progress');
  const wrong={};write(wrong,'Hold_wrong_plan',rowUri('FAK-Tasks',`${d('Read_poll_row')}?['Id']`),{State:'Held',ErrorNote:'The linked task is outside the configured plan. Review its identity; it was not modified.',LastCheckedAt:'@utcNow()'},undefined,etag('Read_poll_row'));
  inspect.Check_task_plan=cond(`equals(body('Read_planner_task')?['planId'],${c('planId')})`,correct,wrong,'Read_planner_task');
  const pollbranch={Poll_one:scope(inspect)};
  write(pollbranch,'Hold_unread_task',rowUri('FAK-Tasks',`${d('Read_poll_row')}?['Id']`),{State:'Held',LastCheckedAt:'@utcNow()',ErrorNote:'The Planner task could not be read or its progress could not be saved. Check this flow run, permissions and task existence. Do not create a replacement automatically.'},fail('Poll_one'),etag('Read_poll_row'));
  poll.Poll_if_owned=cond(`and(equals(${d('Read_poll_row')}?['WorkspaceKey'],${c('workspaceKey')}),or(equals(${d('Read_poll_row')}?['State'],'Published'),equals(${d('Read_poll_row')}?['State'],'Complete')),not(empty(${d('Read_poll_row')}?['ExternalId'])))`,pollbranch,{},'Read_poll_row');
  process.Each_poll=each(rows('Read_engagement_tasks'),poll);
  process.Read_after_poll=http(safeGetList('FAK-Tasks',eqFilter('EngagementKey',`${d('Read_active_engagement')}?['EngagementKey']`),41,undefined,'Sequence asc'),'GET',undefined,'Each_poll');
  const release={Read_publish_row:http(rowUri('FAK-Tasks',"items('Each_publish')?['Id']")),Read_parent_before_publish:http(rowUri('FAK-Engagements',`${d('Read_active_engagement')}?['Id']`),'GET',undefined,'Read_publish_row')};
  const prepare={
    Pinned_task:compose("@json(body('Read_publish_row')?['d']?['SnapshotJson'])"),
    Predecessor_codes:query("split(coalesce(body('Read_publish_row')?['d']?['DependsOn'],''),';')","not(empty(trim(item())))",'Pinned_task'),
    Normalized_predecessors:{type:'Select',inputs:{from:"@body('Predecessor_codes')",select:'@trim(item())'},runAfter:ok('Predecessor_codes')},
    Found_predecessors:query(rows('Read_after_poll'),"contains(body('Normalized_predecessors'),item()?['TaskCode'])",'Normalized_predecessors'),
    Incomplete_predecessors:query("body('Found_predecessors')","not(equals(item()?['State'],'Complete'))",'Found_predecessors')
  };
  const fields=['WorkspaceKey','WorkKey','EngagementKey','TemplateCode','TemplateVersion','TaskCode','Sequence','DependsOn','RoleCode','AssigneeEmail','TaskTitle','Instructions'];
  const unchanged='and('+fields.map(f=>f==='DependsOn'?`equals(coalesce(${d('Read_publish_row')}?['${f}'],''),coalesce(outputs('Pinned_task')?['${f}'],''))`:`equals(${d('Read_publish_row')}?['${f}'],outputs('Pinned_task')?['${f}'])`).join(',')+`,equals(ticks(${d('Read_publish_row')}?['DueAt']),ticks(outputs('Pinned_task')?['DueAt'])))`;
  const create={};
  write(create,'Claim_task',rowUri('FAK-Tasks',`${d('Read_publish_row')}?['Id']`),{State:'Claimed',ClaimRun:"@workflow()?['run']?['name']",ClaimedAt:'@utcNow()',AttemptCount:"@add(int(coalesce(body('Read_publish_row')?['d']?['AttemptCount'],0)),1)",ErrorNote:''},undefined,etag('Read_publish_row'));
  const external={
    Create_Planner_task:action('shared_planner','CreateTask_V3',{
      'body/groupId':expr(c('groupId')),'body/planId':expr(c('planId')),'body/bucketId':"@first(body('Matching_bucket'))?['id']",
      'body/title':expr(`concat(${marker(`${d('Read_publish_row')}?['Id']`)},${d('Read_publish_row')}?['TaskTitle'])`),
      'body/dueDateTime':expr(`${d('Read_publish_row')}?['DueAt']`),'body/assignments':expr(`${d('Read_publish_row')}?['AssigneeEmail']`)
    },{}, {retryPolicy:{type:'none'}}),
    Read_after_create:http(rowUri('FAK-Tasks',`${d('Read_publish_row')}?['Id']`),'GET',undefined,'Create_Planner_task')
  };
  const save={};write(save,'Persist_task_id',rowUri('FAK-Tasks',`${d('Read_after_create')}?['Id']`),{ExternalId:"@body('Create_Planner_task')?['id']",State:'Published',LastCheckedAt:'@utcNow()',ErrorNote:''},undefined,etag('Read_after_create'));
  save.Add_task_details=action('shared_planner','UpdateTaskDetails_V2',{
    id:"@body('Create_Planner_task')?['id']",'body/description':"@concat(body('Read_publish_row')?['d']?['Instructions'],decodeUriComponent('%0A%0A'),'FAK work key: ',body('Read_publish_row')?['d']?['WorkKey'])"
  },ok('Persist_task_id'),{retryPolicy:{type:'none'}});
  external.Save_created_task=cond("and(equals(body('Read_after_create')?['d']?['State'],'Claimed'),equals(body('Read_after_create')?['d']?['ClaimRun'],workflow()?['run']?['name']),not(empty(body('Create_Planner_task')?['id'])))",save,{Do_not_overwrite_changed_claim:compose('The Planner task was created but its claim changed. Inspect this run and use Recover task to link the existing task; do not recreate it.')},'Read_after_create');
  create.Create_once=scope(external,'Claim_task');
  create.Read_failed_create=http(rowUri('FAK-Tasks',`${d('Read_publish_row')}?['Id']`),'GET',undefined,fail('Create_once'));
  const hold={};write(hold,'Hold_uncertain_task',rowUri('FAK-Tasks',`${d('Read_failed_create')}?['Id']`),{State:'Held',ErrorNote:'Create or initial details did not finish cleanly. A Planner task may already exist. Keep this item held and use FAK 07 Recover task after inspecting the target plan. Never reset it to Ready to retry.'},undefined,etag('Read_failed_create'));
  create.Hold_owned_attempt=cond("and(equals(body('Read_failed_create')?['d']?['ClaimRun'],workflow()?['run']?['name']),or(equals(body('Read_failed_create')?['d']?['State'],'Claimed'),equals(body('Read_failed_create')?['d']?['State'],'Published')))",hold,{},'Read_failed_create');
  const edited={};write(edited,'Hold_edited_task',rowUri('FAK-Tasks',`${d('Read_publish_row')}?['Id']`),{State:'Held',ErrorNote:'The task definition differs from its reviewed snapshot. Restore the intended snapshot or prepare a new engagement; nothing was published.'},undefined,etag('Read_publish_row'));
  prepare.Read_publish_controls=http(listQuery('FAK-Settings',eqFilter('Title',q('Control')),2),'GET',undefined,'Incomplete_predecessors');
  prepare.Check_pinned_task=cond(`and(${unchanged},equals(length(${rows('Read_publish_controls')}),1),equals(first(${rows('Read_publish_controls')})?['WorkspaceKey'],${c('workspaceKey')}),equals(first(${rows('Read_publish_controls')})?['EnableAudit'],true),equals(length(body('Found_predecessors')),length(body('Normalized_predecessors'))),equals(length(body('Incomplete_predecessors')),0))`,create,{Hold_only_edited_task:cond(`not(${unchanged})`,edited)},'Read_publish_controls');
  release.Publish_eligible=cond(`and(equals(variables('Reopened'),false),equals(${d('Read_parent_before_publish')}?['State'],'Active'),equals(${d('Read_publish_row')}?['WorkspaceKey'],${c('workspaceKey')}),or(equals(${d('Read_publish_row')}?['State'],'Planned'),equals(${d('Read_publish_row')}?['State'],'Ready')),equals(int(coalesce(${d('Read_publish_row')}?['AttemptCount'],0)),0),empty(${d('Read_publish_row')}?['ExternalId']))`,prepare,{},'Read_parent_before_publish');
  const stale={};write(stale,'Hold_stale_claim',rowUri('FAK-Tasks',`${d('Read_publish_row')}?['Id']`),{State:'Held',ErrorNote:'A create claim remained unfinished for 30 minutes. A Planner task may exist. Use Recover task; there will be no automatic retry.'},undefined,etag('Read_publish_row'));
  release.Stale_claim=cond(`and(equals(${d('Read_publish_row')}?['State'],'Claimed'),lessOrEquals(ticks(coalesce(${d('Read_publish_row')}?['ClaimedAt'],utcNow())),ticks(addMinutes(utcNow(),-30))))`,stale,{},'Publish_eligible');
  process.Each_publish=each(rows('Read_after_poll'),release,'Read_after_poll');
  process.Read_final_tasks=http(safeGetList('FAK-Tasks',eqFilter('EngagementKey',`${d('Read_active_engagement')}?['EngagementKey']`),41),'GET',undefined,'Each_publish');
  process.Unfinished_tasks=query(rows('Read_final_tasks'),"not(equals(item()?['State'],'Complete'))",'Read_final_tasks');
  process.Read_parent_to_finish=http(rowUri('FAK-Engagements',`${d('Read_active_engagement')}?['Id']`),'GET',undefined,'Unfinished_tasks');
  const finish={};write(finish,'Update_engagement_progress',rowUri('FAK-Engagements',`${d('Read_parent_to_finish')}?['Id']`),{
    State:"@if(variables('Reopened'),'Held',if(and(equals(length(body('Unfinished_tasks')),0),equals(length(body('Read_final_tasks')?['d']?['results']),int(body('Read_parent_to_finish')?['d']?['SnapshotCount']))),'Complete','Active'))",
    ErrorNote:"@if(variables('Reopened'),'A completed Planner task was reopened. Review already released dependent work before reactivating this engagement.','')"
  },undefined,etag('Read_parent_to_finish'));
  process.Finish_active_engagement=cond("equals(body('Read_parent_to_finish')?['d']?['State'],'Active')",finish,{},'Read_parent_to_finish');
  const missing={};write(missing,'Hold_task_count',rowUri('FAK-Engagements',`${d('Read_active_engagement')}?['Id']`),{State:'Held',ErrorNote:'The task count does not match the saved snapshot or exceeds 40. Inspect the preparation and restore missing records before activation.'},undefined,etag('Read_active_engagement'));
  const active=`and(equals(${d('Read_active_engagement')}?['WorkspaceKey'],${c('workspaceKey')}),equals(${d('Read_active_engagement')}?['State'],'Active'))`;
  run.Read_engagement_tasks.runAfter=ok('Read_active_engagement');
  run.Require_complete_snapshot=cond(`and(${active},${allvalid})`,process,{Hold_only_active:cond(active,missing)},'Read_engagement_tasks');
  Object.assign(p,run);
  work.Each_active=each(rows('Read_active'),p,'Read_active');
  a.Audit_enabled=cond("not(equals(outputs('Settings')?['EnableAudit'],true))",{Audit_paused:stop('', 'Succeeded')},{},'Check_workspace');
  work.Read_buckets.runAfter=ok('Audit_enabled');
  Object.assign(a,work);
  return {key:'03-planner-worker',displayName:'FAK 03 — Update and release Planner tasks',description:'Poll owned tasks, record completion, and release dependency-ready work for Active engagements. Uses durable ETag claims and never retries an uncertain create.',definition:workflow(a,recurrence())};
}

/** Manual, read-before-link recovery. It never creates or deletes a task. */
function recoverTask(config){
  const a={};readSettings(a,config);buckets(a,'Check_workspace');
  a.Read_recovery_row=http(rowUri('FAK-Tasks',"int(triggerBody()?['TaskItemId'])"),'GET',undefined,'Require_one_bucket');
  a.Get_recovery_task=plannerRead('GetTask_V2',{id:"@triggerBody()?['PlannerTaskId']"},'Read_recovery_row');
  const valid=`and(equals(${d('Read_recovery_row')}?['WorkspaceKey'],${c('workspaceKey')}),or(equals(${d('Read_recovery_row')}?['State'],'Held'),equals(${d('Read_recovery_row')}?['State'],'Claimed')),equals(body('Get_recovery_task')?['planId'],${c('planId')}),startsWith(body('Get_recovery_task')?['title'],${marker(`${d('Read_recovery_row')}?['Id']`)}),or(empty(${d('Read_recovery_row')}?['ExternalId']),equals(${d('Read_recovery_row')}?['ExternalId'],triggerBody()?['PlannerTaskId'])))`;
  const recover={};write(recover,'Link_existing_task',rowUri('FAK-Tasks',`${d('Read_recovery_row')}?['Id']`),{ExternalId:"@triggerBody()?['PlannerTaskId']",State:"@if(equals(body('Get_recovery_task')?['percentComplete'],100),'Complete','Published')",CompletedAt:"@if(equals(body('Get_recovery_task')?['percentComplete'],100),utcNow(),null)",LastCheckedAt:'@utcNow()',ErrorNote:'Linked to the existing owned Planner task after manual recovery. Review the Planner description if its initial update failed.'},undefined,etag('Read_recovery_row'));
  a.Recover_only_matching_task=cond(valid,recover,{Stop_wrong_recovery:stop('The SharePoint row and Planner task do not meet the recovery checks. Verify the IDs and original [FAK:...] title marker. No task was changed.')},'Get_recovery_task');
  return {key:'07-recover-task',displayName:'FAK 07 — Recover an existing Planner task',description:'Safely link a Held or Claimed row to its existing Planner task. Requires the original ownership title marker and matching plan; creates nothing.',definition:workflow(a,manualTrigger({TaskItemId:{type:'integer',title:'SharePoint task item ID'},PlannerTaskId:{type:'string',title:'Existing Planner task ID'}},['TaskItemId','PlannerTaskId']))};
}
module.exports={plannerWorker,recoverTask,marker};
