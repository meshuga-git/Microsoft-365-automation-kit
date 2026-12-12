'use strict';
const H=require('./common.cjs');
const {q,ok,fail,done,expr,compose,cond,each,scope,set,append,init,query,stop,recurrence,c,d,rows,etag,li,eqFilter,andFilter,listQuery,rowUri,http,write,readSettings,ownedFilter,safeGetList,workflow}=H;

const SNAPSHOT_SCHEMA={type:'array',minItems:1,maxItems:40,items:{type:'object',additionalProperties:false,
  required:['Title','WorkspaceKey','WorkKey','EngagementKey','TemplateCode','TemplateVersion','TaskCode','Sequence','DependsOn','RoleCode','AssigneeEmail','TaskTitle','Instructions','DueAt','State','AttemptCount'],
  properties:{
    Title:{type:'string',minLength:1,maxLength:180},WorkspaceKey:{type:'string',minLength:36,maxLength:36},WorkKey:{type:'string',minLength:1,maxLength:255},EngagementKey:{type:'string',minLength:1,maxLength:150},
    TemplateCode:{type:'string',minLength:1,maxLength:255},TemplateVersion:{type:'string',minLength:1,maxLength:255},TaskCode:{type:'string',minLength:1,maxLength:40},Sequence:{type:'integer',minimum:1},
    DependsOn:{type:'string'},RoleCode:{type:'string',minLength:1,maxLength:255},AssigneeEmail:{type:'string',minLength:3,maxLength:255},TaskTitle:{type:'string',minLength:1,maxLength:180},
    Instructions:{type:'string',maxLength:2000},DueAt:{type:'string',format:'date-time'},State:{type:'string',enum:['Planned']},AttemptCount:{type:'integer',enum:[0]}
  }
}};

/** Freeze complete native task records before the first external Planner write. */
function prepareEngagements(config){
  const a={Initialize_problems:init('Problems','array',[]),Initialize_snapshot:init('Snapshot','array',[],'Initialize_problems'),Initialize_date:init('CandidateDate','string','','Initialize_snapshot'),Initialize_working:init('Working','boolean',false,'Initialize_date'),Initialize_days:init('DayCount','integer',0,'Initialize_working')};
  readSettings(a,config,'Initialize_days');
  a.Pause_audit=cond("not(equals(outputs('Settings')?['EnableAudit'],true))",{Audit_paused:stop('Audit automation is paused in FAK-Settings.','Succeeded')},{},'Check_workspace');
  const work={
    Read_roles:http(safeGetList('FAK-Roles',"'Enabled eq 1'",101),'GET',undefined,'Pause_audit'),
    Read_calendar:http(safeGetList('FAK-Calendar',"'Enabled eq 1'",501), 'GET',undefined,'Read_roles'),
    Evidence_root:http(li('FAK-Evidence')+'/RootFolder?$select=ServerRelativeUrl','GET',undefined,'Read_calendar'),
    Read_candidates:http(safeGetList('FAK-Engagements',"'(State eq ''Approved'' or State eq ''Preparing'')'",20,undefined,'Id asc'),'GET',undefined,'Evidence_root')
  };
  const per={Reset_problems:set('Problems',[]),Reset_snapshot:set('Snapshot',[],'Reset_problems'),Read_engagement:http(rowUri('FAK-Engagements',"items('Each_engagement')?['Id']"),'GET',undefined,'Reset_snapshot')};
  const build={
    Canonical_key:compose("@concat(toLower(trim(body('Read_engagement')?['d']?['ClientCode'])),'|',formatDateTime(body('Read_engagement')?['d']?['PeriodStart'],'yyyy-MM-dd'),'|',formatDateTime(body('Read_engagement')?['d']?['PeriodEnd'],'yyyy-MM-dd'))"),
    Folder_path:compose("@concat(body('Evidence_root')?['d']?['ServerRelativeUrl'],'/E-',string(body('Read_engagement')?['d']?['Id']))",'Canonical_key'),
    Read_template:http(safeGetList('FAK-Templates',andFilter(eqFilter('TemplateCode',`${d('Read_engagement')}?['TemplateCode']`),eqFilter('TemplateVersion',`${d('Read_engagement')}?['TemplateVersion']`),"'Enabled eq 1'"),41,undefined,'Sequence asc'),'GET',undefined,'Folder_path'),
    Invalid_workdays:query("split(outputs('Settings')?['WorkDays'],',')","or(not(equals(length(item()),1)),not(contains('0123456',item())))",'Read_template'),
    Invalid_calendar:query(rows('Read_calendar'),"not(equals(item()?['DateKey'],formatDateTime(item()?['ClosedDate'],'yyyy-MM-dd')))",'Invalid_workdays')
  };
  const bounds=`or(empty(${rows('Read_template')}),greater(length(${rows('Read_template')}),int(outputs('Settings')?['MaxTasks'])),greater(length(${rows('Read_template')}),40),not(empty(${d('Read_template')}?['__next'])),greater(length(${rows('Read_calendar')}),500),not(empty(${d('Read_calendar')}?['__next'])),greater(length(${rows('Read_roles')}),100),not(empty(${d('Read_roles')}?['__next'])),greater(length(body('Invalid_workdays')),0),greater(length(body('Invalid_calendar')),0),not(equals(outputs('Settings')?['TimeZone'],'Israel Standard Time')),less(int(outputs('Settings')?['DueHour']),0),greater(int(outputs('Settings')?['DueHour']),23),contains(${d('Read_engagement')}?['ClientCode'],'|'),contains(${d('Read_engagement')}?['ClientCode'],decodeUriComponent('%0A')),contains(${d('Read_engagement')}?['ClientCode'],decodeUriComponent('%0D')),empty(trim(${d('Read_engagement')}?['ClientCode'])),greater(length(trim(${d('Read_engagement')}?['ClientCode'])),80),greater(length(outputs('Canonical_key')),150),greater(ticks(${d('Read_engagement')}?['PeriodStart']),ticks(${d('Read_engagement')}?['PeriodEnd'])))`;
  build.Check_inputs=cond(bounds,{Input_problem:append('Problems','Review the client code, period dates, workdays, closure dates and template size (maximum 40 tasks). Roles/calendar must fit the documented prototype limits.')},{},'Invalid_calendar');
  const task={
    Role_match:query(rows('Read_roles'),"equals(item()?['RoleCode'],items('Each_template')?['RoleCode'])"),
    Code_match:query(rows('Read_template'),"equals(toLower(trim(item()?['TaskCode'])),toLower(trim(items('Each_template')?['TaskCode'])))",'Role_match'),
    Dependency_codes:query("split(coalesce(items('Each_template')?['DependsOn'],''),';')","not(empty(trim(item())))",'Code_match'),
    Each_dependency:each("body('Dependency_codes')",{
      Matching_predecessors:query(rows('Read_template'),"and(equals(item()?['TaskCode'],trim(items('Each_dependency'))),less(int(item()?['Sequence']),int(items('Each_template')?['Sequence'])))"),
      Check_predecessor:cond("not(equals(length(body('Matching_predecessors')),1))",{Dependency_problem:append('Problems',"@concat(items('Each_template')?['TaskCode'],': each dependency must name exactly one task with a smaller Sequence.')")},{},'Matching_predecessors')
    },'Dependency_codes')
  };
  task.Check_task=cond("or(not(equals(length(body('Role_match')),1)),not(equals(length(body('Code_match')),1)),empty(trim(items('Each_template')?['TaskCode'])),not(equals(trim(items('Each_template')?['TaskCode']),items('Each_template')?['TaskCode'])),contains(items('Each_template')?['TaskCode'],'|'),contains(items('Each_template')?['TaskCode'],';'),contains(items('Each_template')?['TaskCode'],decodeUriComponent('%0A')),contains(items('Each_template')?['TaskCode'],decodeUriComponent('%0D')),greater(length(items('Each_template')?['TaskCode']),40),empty(trim(items('Each_template')?['TaskTitle'])),greater(length(items('Each_template')?['TaskTitle']),180),greater(length(coalesce(items('Each_template')?['Instructions'],'')),1000),less(int(items('Each_template')?['Sequence']),1),not(equals(float(items('Each_template')?['Sequence']),float(int(items('Each_template')?['Sequence'])))),less(int(items('Each_template')?['OffsetDays']),0),greater(int(items('Each_template')?['OffsetDays']),3660),not(equals(float(items('Each_template')?['OffsetDays']),float(int(items('Each_template')?['OffsetDays'])))))",{
    Task_problem:append('Problems',"@concat(items('Each_template')?['TaskCode'],': review the role, unique task code, title, instructions (1000 characters) and date offset.')")
  },{},'Each_dependency');
  const resolved={
    Check_assignee:cond("or(empty(trim(coalesce(first(body('Role_match'))?['AssigneeEmail'],''))),not(equals(length(split(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),'@')),2)),startsWith(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),'@'),endsWith(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),'@'),contains(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),';'),contains(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),','),contains(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),'<'),contains(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),'>'),contains(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),' '),contains(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),decodeUriComponent('%0A')),contains(coalesce(first(body('Role_match'))?['AssigneeEmail'],''),decodeUriComponent('%0D'))) ",{Assignee_problem:append('Problems',"@concat(items('Each_template')?['RoleCode'],': enter one staff email address in FAK-Roles.')")}),
    Set_candidate:set('CandidateDate',"@formatDateTime(addDays(body('Read_engagement')?['d']?['StartDate'],int(items('Each_template')?['OffsetDays'])),'yyyy-MM-dd')",'Check_assignee'),
    Reset_working:set('Working',false,'Set_candidate'),Reset_days:set('DayCount',0,'Reset_working')
  };
  resolved.Find_workday={type:'Until',expression:"@or(equals(variables('Working'),true),greaterOrEquals(variables('DayCount'),42))",limit:{count:42,timeout:'PT5M'},runAfter:ok('Reset_days'),actions:{
    Closures_today:query(rows('Read_calendar'),"equals(item()?['DateKey'],variables('CandidateDate'))"),
    Working_today:compose("@and(contains(split(outputs('Settings')?['WorkDays'],','),string(dayOfWeek(variables('CandidateDate')))),equals(length(body('Closures_today')),0))",'Closures_today'),
    Set_working:set('Working',"@outputs('Working_today')",'Working_today'),
    Move_day:cond("equals(variables('Working'),false)",{Tomorrow:compose("@formatDateTime(addDays(variables('CandidateDate'),1),'yyyy-MM-dd')"),Advance_date:set('CandidateDate',"@outputs('Tomorrow')",'Tomorrow')},{},'Set_working'),
    Count_day:{type:'IncrementVariable',inputs:{name:'DayCount',value:1},runAfter:ok('Move_day')}
  }};
  resolved.Workday_found=cond("equals(variables('Working'),false)",{Calendar_problem:append('Problems','No eligible working day was found within 42 days. Review workdays and office closures.')},{},'Find_workday');
  resolved.Add_task=append('Snapshot',{
    Title:"@items('Each_template')?['TaskTitle']",WorkspaceKey:expr(c('workspaceKey')),
    WorkKey:"@concat(outputs('Canonical_key'),'|',items('Each_template')?['TaskCode'])",EngagementKey:"@outputs('Canonical_key')",
    TemplateCode:"@body('Read_engagement')?['d']?['TemplateCode']",TemplateVersion:"@body('Read_engagement')?['d']?['TemplateVersion']",
    TaskCode:"@items('Each_template')?['TaskCode']",Sequence:"@items('Each_template')?['Sequence']",DependsOn:"@coalesce(items('Each_template')?['DependsOn'],'')",
    RoleCode:"@items('Each_template')?['RoleCode']",AssigneeEmail:"@toLower(trim(first(body('Role_match'))?['AssigneeEmail']))",TaskTitle:"@items('Each_template')?['TaskTitle']",
    Instructions:"@concat(coalesce(items('Each_template')?['Instructions'],''),decodeUriComponent('%0A%0A'),'Evidence: https://',outputs('Configuration')?['tenantHost'],outputs('Folder_path'))",
    DueAt:"@convertToUtc(concat(variables('CandidateDate'),'T',if(less(int(outputs('Settings')?['DueHour']),10),concat('0',string(outputs('Settings')?['DueHour'])),string(outputs('Settings')?['DueHour'])),':00:00'),'Israel Standard Time')",State:'Planned',AttemptCount:0
  },'Workday_found');
  task.Resolve_task=cond("equals(length(body('Role_match')),1)",resolved,{},'Check_task');
  build.Each_template=each(`if(equals(length(variables('Problems')),0),${rows('Read_template')},json('[]'))`,task,'Check_inputs');
  build.Check_snapshot_size=cond("or(greater(length(string(variables('Snapshot'))),50000),not(equals(length(variables('Snapshot')),length(body('Read_template')?['d']?['results']))))",{Snapshot_problem:append('Problems','The task snapshot is incomplete or exceeds 50000 characters. Reduce this template before retrying.')},{},'Each_template');
  const commit={};
  write(commit,'Freeze_engagement',rowUri('FAK-Engagements',`${d('Read_engagement')}?['Id']`),{
    State:'Preparing',EngagementKey:"@outputs('Canonical_key')",TemplateSnapshot:"@string(variables('Snapshot'))",SnapshotCount:"@length(variables('Snapshot'))",ClaimRun:"@workflow()?['run']?['name']",
    EvidenceFolder:"@outputs('Folder_path')",EvidenceUrl:{Url:"@concat('https://',outputs('Configuration')?['tenantHost'],outputs('Folder_path'))",Description:'Open engagement evidence'},ErrorNote:''
  },undefined,etag('Read_engagement'));
  const invalid={};write(invalid,'Hold_invalid_engagement',rowUri('FAK-Engagements',`${d('Read_engagement')}?['Id']`),{State:'Held',ErrorNote:"@join(variables('Problems'),' | ')"},undefined,etag('Read_engagement'));
  build.Commit_snapshot=cond("equals(length(variables('Problems')),0)",commit,invalid,'Check_snapshot_size');
  per.Prepare_approved=cond(`and(equals(${d('Read_engagement')}?['WorkspaceKey'],${c('workspaceKey')}),equals(${d('Read_engagement')}?['State'],'Approved'))`,build,{},'Read_engagement');
  per.Read_frozen=http(rowUri('FAK-Engagements',"items('Each_engagement')?['Id']"),'GET',undefined,'Prepare_approved');
  const resume={
    Parse_frozen_snapshot:{type:'ParseJson',inputs:{content:"@json(body('Read_frozen')?['d']?['TemplateSnapshot'])",schema:SNAPSHOT_SCHEMA},runAfter:{}},
    Frozen_tasks:compose("@body('Parse_frozen_snapshot')",'Parse_frozen_snapshot'),
    Check_frozen_shape:cond("or(not(equals(length(outputs('Frozen_tasks')),int(coalesce(body('Read_frozen')?['d']?['SnapshotCount'],-1)))),equals(length(outputs('Frozen_tasks')),0),greater(length(outputs('Frozen_tasks')),40),greater(length(body('Read_frozen')?['d']?['TemplateSnapshot']),50000),not(equals(body('Read_frozen')?['d']?['EvidenceFolder'],concat(body('Evidence_root')?['d']?['ServerRelativeUrl'],'/E-',string(body('Read_frozen')?['d']?['Id'])))))",{Frozen_problem:append('Problems','The saved snapshot count, size or evidence folder does not match this engagement. Ask the kit owner to review it.')},{},'Frozen_tasks')
  };
  resume.Validate_frozen_rows=each("if(equals(length(variables('Problems')),0),outputs('Frozen_tasks'),json('[]'))",{
    Frozen_code_matches:query("outputs('Frozen_tasks')","equals(toLower(item()?['TaskCode']),toLower(items('Validate_frozen_rows')?['TaskCode']))"),
    Frozen_due_valid:compose("@ticks(items('Validate_frozen_rows')?['DueAt'])",'Frozen_code_matches'),
    Frozen_dependency_codes:query("split(items('Validate_frozen_rows')?['DependsOn'],';')","not(empty(trim(item())))",'Frozen_due_valid'),
    Each_frozen_dependency:each("body('Frozen_dependency_codes')",{
      Frozen_predecessors:query("outputs('Frozen_tasks')","and(equals(item()?['TaskCode'],trim(items('Each_frozen_dependency'))),less(int(item()?['Sequence']),int(items('Validate_frozen_rows')?['Sequence'])))"),
      Frozen_predecessor_valid:cond("not(equals(length(body('Frozen_predecessors')),1))",{Frozen_dependency_problem:append('Problems','A saved dependency is missing, ambiguous or does not precede its task. No task rows were created from this snapshot.')},{},'Frozen_predecessors')
    },'Frozen_dependency_codes'),
    Frozen_row_valid:cond(`or(not(equals(items('Validate_frozen_rows')?['WorkspaceKey'],${c('workspaceKey')})),not(equals(items('Validate_frozen_rows')?['EngagementKey'],${d('Read_frozen')}?['EngagementKey'])),not(equals(items('Validate_frozen_rows')?['WorkKey'],concat(${d('Read_frozen')}?['EngagementKey'],'|',items('Validate_frozen_rows')?['TaskCode']))),not(equals(items('Validate_frozen_rows')?['TemplateCode'],${d('Read_frozen')}?['TemplateCode'])),not(equals(items('Validate_frozen_rows')?['TemplateVersion'],${d('Read_frozen')}?['TemplateVersion'])),not(equals(length(body('Frozen_code_matches')),1)),not(equals(items('Validate_frozen_rows')?['Title'],items('Validate_frozen_rows')?['TaskTitle'])),contains(items('Validate_frozen_rows')?['TaskCode'],'|'),contains(items('Validate_frozen_rows')?['TaskCode'],';'))`,{
      Frozen_row_problem:append('Problems',"@concat(items('Validate_frozen_rows')?['TaskCode'],': the saved task is outside this workspace/engagement or its frozen identity is inconsistent.')")
    },{},'Each_frozen_dependency')
  },'Check_frozen_shape');
  const resumeWrites={
    Existing_folder:http("@concat('_api/web/lists/getbytitle(''FAK-Evidence'')/RootFolder/Folders?$select=Name&$filter=',uriComponent(concat('Name eq ',decodeUriComponent('%27'),'E-',string(body('Read_frozen')?['d']?['Id']),decodeUriComponent('%27'))),'&$top=2')")
  };
  resumeWrites.Create_evidence_folder=cond(`equals(length(${rows('Existing_folder')}),0)`,{
    Evidence_folder_payload:compose({__metadata:{type:'SP.Folder'},ServerRelativeUrl:"@body('Read_frozen')?['d']?['EvidenceFolder']"}),
    Add_evidence_folder:http('_api/web/folders','POST',"@string(outputs('Evidence_folder_payload'))",'Evidence_folder_payload',{'Content-Type':'application/json;odata=verbose'})
  },{},'Existing_folder');
  const frozen={Read_existing_task:http(listQuery('FAK-Tasks',eqFilter('WorkKey',"items('Each_frozen_task')?['WorkKey']"),2))};
  const create={Task_row_payload:compose("@setProperty(items('Each_frozen_task'),'SnapshotJson',string(items('Each_frozen_task')))")};
  create.Create_task_row=http(li('FAK-Tasks')+'/items','POST',"@string(outputs('Task_row_payload'))",'Task_row_payload');
  const existingRecord=`first(${rows('Read_existing_task')})`;
  const immutableFields=['Title','WorkspaceKey','WorkKey','EngagementKey','TemplateCode','TemplateVersion','TaskCode','Sequence','RoleCode','AssigneeEmail','TaskTitle','Instructions'];
  const differences=immutableFields.map(name=>`not(equals(${existingRecord}?['${name}'],items('Each_frozen_task')?['${name}']))`);
  differences.push(`not(equals(coalesce(${existingRecord}?['DependsOn'],''),items('Each_frozen_task')?['DependsOn']))`,`not(equals(${existingRecord}?['State'],'Planned'))`,`empty(${existingRecord}?['DueAt'])`,`not(equals(ticks(coalesce(${existingRecord}?['DueAt'],'1900-01-01T00:00:00Z')),ticks(items('Each_frozen_task')?['DueAt'])))`);
  const exists={
    Existing_task_valid:cond(`or(not(equals(length(${rows('Read_existing_task')}),1)),not(equals(${existingRecord}?['WorkspaceKey'],${c('workspaceKey')})),not(equals(${existingRecord}?['SnapshotJson'],string(items('Each_frozen_task')))),${differences.join(',')})`,{Existing_task_problem:append('Problems',"@concat(items('Each_frozen_task')?['TaskCode'],': an existing task differs from the saved snapshot. It has been left unchanged.')")})
  };
  frozen.Task_missing=cond(`equals(length(${rows('Read_existing_task')}),0)`,create,exists,'Read_existing_task');
  resumeWrites.Each_frozen_task=each("outputs('Frozen_tasks')",frozen,'Create_evidence_folder');
  resumeWrites.Read_to_finish=http(rowUri('FAK-Engagements',`${d('Read_frozen')}?['Id']`),'GET',undefined,'Each_frozen_task');
  const finish={};write(finish,'Mark_prepared',rowUri('FAK-Engagements',`${d('Read_to_finish')}?['Id']`),{State:'Prepared',PreparedAt:'@utcNow()',ErrorNote:''},undefined,etag('Read_to_finish'));
  const finishHeld={};write(finishHeld,'Hold_conflicting_tasks',rowUri('FAK-Engagements',`${d('Read_to_finish')}?['Id']`),{State:'Held',ErrorNote:"@join(variables('Problems'),' | ')"},undefined,etag('Read_to_finish'));
  resumeWrites.Finish_if_unchanged=cond(`and(equals(${d('Read_to_finish')}?['WorkspaceKey'],${c('workspaceKey')}),equals(body('Read_to_finish')?['d']?['State'],'Preparing'),equals(body('Read_to_finish')?['d']?['TemplateSnapshot'],body('Read_frozen')?['d']?['TemplateSnapshot']))`,{
    Finish_after_validation:cond("equals(length(variables('Problems')),0)",finish,finishHeld)
  },{},'Read_to_finish');
  const invalidFrozen={};write(invalidFrozen,'Hold_frozen_shape',rowUri('FAK-Engagements',`${d('Read_frozen')}?['Id']`),{State:'Held',ErrorNote:"@join(variables('Problems'),' | ')"},undefined,etag('Read_frozen'));
  resume.Resume_valid_snapshot=cond("equals(length(variables('Problems')),0)",resumeWrites,invalidFrozen,'Validate_frozen_rows');
  const malformedFrozen={};write(malformedFrozen,'Hold_malformed_snapshot',rowUri('FAK-Engagements',`${d('Read_frozen')}?['Id']`),{State:'Held',ErrorNote:'The saved task snapshot is not a valid complete array of prototype task records. No task rows or folders were created from it.'},undefined,etag('Read_frozen'));
  resume.Malformed_snapshot=scope(malformedFrozen,fail('Parse_frozen_snapshot'));
  const invalidFrozenRows={};write(invalidFrozenRows,'Hold_invalid_frozen_rows',rowUri('FAK-Engagements',`${d('Read_frozen')}?['Id']`),{State:'Held',ErrorNote:'A saved task record contains an invalid date or cannot be validated. No task rows or evidence folders were created from it.'},undefined,etag('Read_frozen'));
  resume.Frozen_validation_failed=scope(invalidFrozenRows,fail('Validate_frozen_rows'));
  per.Resume_frozen=cond(`and(equals(${d('Read_frozen')}?['WorkspaceKey'],${c('workspaceKey')}),equals(${d('Read_frozen')}?['State'],'Preparing'),not(empty(${d('Read_frozen')}?['TemplateSnapshot'])))`,resume,{},'Read_frozen');
  const emptyFrozen={};write(emptyFrozen,'Hold_missing_snapshot',rowUri('FAK-Engagements',`${d('Read_frozen')}?['Id']`),{State:'Held',ErrorNote:'Preparing has no saved task snapshot. The engagement was held before any task or folder creation.'},undefined,etag('Read_frozen'));
  per.Check_empty_snapshot=cond(`and(equals(${d('Read_frozen')}?['WorkspaceKey'],${c('workspaceKey')}),equals(${d('Read_frozen')}?['State'],'Preparing'),empty(${d('Read_frozen')}?['TemplateSnapshot']))`,emptyFrozen,{},'Resume_frozen');
  work.Each_engagement=each(rows('Read_candidates'),{Prepare_one:scope(per),Preparation_attention:compose('Preparation did not finish. No Planner task is published from an unreviewed engagement. A Preparing engagement resumes from its saved snapshot on the next run; inspect errors before editing it.',fail('Prepare_one'))},'Read_candidates');
  Object.assign(a,work);
  return {key:'02-prepare-engagements',displayName:'FAK 02 — Prepare engagement work',description:'Freeze validated templates, assignments and Israel calendar dates into readable SharePoint task rows. Review Prepared work and set the engagement Active to publish it.',definition:workflow(a,recurrence())};
}
module.exports={prepareEngagements,SNAPSHOT_SCHEMA};
