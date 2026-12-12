# Owner's guide

Start installation with [QUICK-START.md](QUICK-START.md), or double-click **START-HERE.html**. Staff need a browser and their Microsoft 365 work accounts. There is no Node.js installation, command window or local server to keep running.

This kit is a configurable prototype. Its generated Power Automate packages have **not been imported into or run in a live Microsoft 365 tenant during development**. [TESTING.md](TESTING.md) separates measured local checks from the installation and acceptance checks your tenant must pass. A high local test score is not a deployment success rate or certification.

## 1. What the kit provides

| Requested work | Delivered prototype |
| --- | --- |
| Shared tasks in Teams/Planner | Basic Planner tasks, role-based initial assignments, dependency checks and completion updates. Add the pilot plan to Teams using the available Planner app/tab. |
| Recurring audit projects | Versioned templates, reviewed project preparation, evidence folders and next-period proposals. |
| Improving existing automations | An inventory, a local exported-flow checker and a controlled review process. An unknown firm's existing flows still need investigation and agreed changes. |
| Excel-to-Outlook bulk drafts | Workbook validation, SharePoint review, approved snapshots, tagged draft creation and cautious recovery. A person sends messages in Outlook. |

SharePoint holds the project records, task instructions, prepared assignments and dates, approvals, and records of attempted operations. Planner supplies completion status for tasks in an **Active** engagement. Outlook holds messages for human review. These are Microsoft 365 cloud flows; the local start page only prepares files and examines files you choose.

The example templates coordinate work. They are not a professional audit programme, accounting judgment, tax calendar or evidence of regulatory compliance.

## 2. Choose the workspace and owners

Begin with an empty private SharePoint team site, a separate **basic** Planner plan and the installer's own Exchange Online work mailbox. Premium Planner plans are outside this baseline. Keep pilot site and plan membership consistent. The kit neither grants access nor changes permissions.

The installer needs permission to create SharePoint lists and libraries, access the plan and mailbox, and import flows in the chosen Power Automate environment. Importing non-solution packages requires the Environment Maker role. If staff lack installation rights, an administrator performs setup once; everyday work remains in the familiar applications.

SharePoint, Planner, Excel Online (Business) and Office 365 Outlook are standard connectors. Verify the firm's actual licenses, cloud-flow entitlement, environment restrictions and data policies with its administrator. “Standard connector” does not establish that every user or tenant has permission to run this configuration.

Name a business owner, a flow owner and a backup owner. Record which account each connection uses and who will repair connections after an account or employment change. The Outlook connection must belong to the configured mailbox owner. Shared mailboxes require a separate tested adaptation.

### If Import Package (Legacy) is unavailable

Ask the administrator whether the environment requires solution flows. Do not change organization policy to install the prototype. These non-solution ZIPs cannot become Dataverse solution packages by renaming or repacking them.

A maker must prepare a genuine solution in an approved environment with Dataverse, real flow components, connection references and suitable environment variables. Where permitted, the maker can first import the flows and add eligible flows to a solution; otherwise they must recreate the definitions through approved tools. Export that real solution and test its import and connections. Until that work is done, this kit is **not self-deployable in a tenant that blocks legacy imports**.

### Optional adaptations, off in this build

| Option | When to consider it | Work required |
| --- | --- | --- |
| Dataverse solution packaging | The tenant requires solutions, or the firm needs managed deployment between environments | Build and test a genuine solution with connection references and environment variables. |
| Power Apps forms | Staff need guided forms beyond the standard SharePoint list views | Design the forms around the existing fields and verify the tenant's app entitlement. |
| Teams notifications or approvals | The firm wants explicit messages or a separate approval channel | Agree recipients and events, then add and test those actions. No notification flow is enabled here. |
| Shared or several draft mailboxes | Drafts must be reviewed outside the configured owner's mailbox | Agree mailbox rights and ownership, adapt the fixed destination and test recovery per mailbox. |
| Attachments, CC/BCC or rich mail templates | Discovery confirms that the simple workbook is insufficient | Add validation, attachment content snapshots and new acceptance cases before enabling the capability. |

These are adaptation paths, not hidden switches that activate finished features. No optional premium connector, custom app identity or additional mailbox permission is enabled by this kit.

## 3. SharePoint records and configuration

Setup creates eight lists and two document libraries with versioning. Keep their names unchanged.

| Resource | Purpose |
| --- | --- |
| FAK-Settings | One **Control** row with enable switches and operating limits. |
| FAK-Templates | Task definitions identified by template, version and task code. |
| FAK-Engagements | Client periods, preparation state, recurrence and evidence links. |
| FAK-Tasks | Frozen work, Planner IDs and the record of create attempts. |
| FAK-Roles | Role codes and their assigned work email addresses. |
| FAK-Calendar | The firm's non-working dates. |
| FAK-MailBatches | Workbook sources, review state and recorded approval details. |
| FAK-MailRows | Frozen recipients/content, message IDs and draft outcomes. |
| FAK-Evidence | An evidence folder for each prepared engagement. |
| FAK-MailInput | Excel workbooks submitted for staging. |

The saved configuration contains the site, plan, bucket name, mailbox and **workspace key**. Load the same settings when returning to this installation. The workspace key scopes records and identifies resources created by setup. It is not a password or an access-control boundary. SharePoint permissions, plan membership and mailbox permissions remain responsible for access.

Setup may resume a partial installation it owns. It stops on an unfamiliar resource owner or incompatible schema. Do not delete resources to bypass that stop, and do not use setup as a general schema-upgrade tool.

### Default options

| Control setting | Initial value and practical meaning |
| --- | --- |
| Enable Audit / Mail / Recurrence | **No**. Enable each workstream separately after its checks. |
| Test Mode | **Yes**. Draft subjects include `[FAK TEST]`. |
| Allowed Recipients | Empty: no test recipient is allowed. Enter exact addresses separated by semicolons. |
| Work Days | `0,1,2,3,4`: Sunday–Thursday. Sunday is 0; Saturday is 6. Use comma-separated numbers without spaces. |
| Due Hour | **17**, local Israel time. |
| Time Zone | **Israel Standard Time**, the Power Automate time-zone identifier. This implementation supports that value. |
| Max Tasks | **40** per engagement; can be lowered, not increased beyond 40. |
| Max Mail Rows | **100** per batch; can be lowered, not increased beyond 100. |

Set the SharePoint site's regional display settings to the firm's preferred Israel time zone and date format. Use date pickers where possible. Template offsets add calendar days to the engagement's Start Date, then move the due date forward to a permitted weekday that is not a closure. The local due hour is converted using Israel's daylight-saving rules.

Populate **FAK-Calendar** with the firm's actual holidays, office closures and optional leave days. None are assumed or downloaded. Recheck the next year before scheduling it. Preparation stops if no working date is found within its 42-day forward search. This bounded prototype supports up to 100 enabled role records and 500 enabled closure records.

## 4. Prepare and run an engagement

The normal progression is **Draft → Approved → Preparing → Prepared → Active → Complete**. **Held** means the owner must investigate; it is not an invitation to clear fields and retry.

1. Maintain the role email addresses. The supplied roles are Partner, Manager, Senior and Staff. Each required role must resolve to one enabled assignment. These mappings apply to the whole workspace; per-client assignment rules require an adaptation.
2. Create the engagement with its client code, period dates, Start Date and exact template code/version. Keep **Next Period Months = 0** for the first pilot.
3. Review it and set **State = Approved**. Flow 02 freezes the resolved template, assignments and dates before creating task records. A resumed preparation uses that stored snapshot.
4. At **Prepared**, review the task rows, assignees, due dates and evidence folder. Change **State = Active** only when the prepared work is correct.
5. Flow 03 releases eligible work to the configured Planner bucket. Complete work in Planner. Its next successful check records completion and releases tasks whose predecessors are complete.

Upload evidence into the engagement's folder through its **Evidence URL**. Each published task's description includes the folder link and work identifier. The folder organizes evidence; it does not verify its quality or completeness.

The kit seeds `annual-audit` version 1 with six stages and `small-review` version 1 with three. To change a template, copy its rows into a **new version**, update the template keys, and test a new engagement. Each task needs a unique Task Code, sequence, offset, role, title and instructions. Separate dependency codes with semicolons; every dependency must name a task with a smaller sequence. Keep a template within the 40-task limit. The supplied CSV is a reference, not an automatic import or upgrade mechanism.

Changes to templates, roles or closures do not rewrite already frozen work. Do not edit the frozen snapshot or task rows to force a change. Agree a controlled correction with the owner, preserving the previous records and any existing Planner IDs.

Planner completion is the synchronized field. This is not a general two-way synchronization of task titles, dates or assignments. If a completed task is reopened while its engagement remains Active, the worker holds the engagement so the owner can review dependent work already released. **Once an engagement is Complete, the worker no longer polls it.** Review later changes deliberately.

### Propose the next period

Set **Next Period Months** to 1, 3 or 12 for monthly, quarterly or annual proposals, or another whole number from 1 to 120. Enable Recurrence only after its pilot check.

Flow 06 checks daily at 08:00 Israel time. A source engagement must be Complete and its Period End must have been reached in Israel. The next period starts the following day and ends after the selected number of months, minus one day. Its initial Start Date is the new Period Start; review that scheduling choice.

The new engagement copies the client and pinned template version and remains **Draft**. It still needs Approved, Prepared review and Active authorization. A recorded uncertain proposal is reconciled or held, rather than blindly created again. Recurrence does not calculate statutory filing deadlines.

## 5. Prepare Outlook drafts

Use [examples/Mail-Template.xlsx](examples/Mail-Template.xlsx). Save each batch as a new `.xlsx` file in **FAK-MailInput**, close it in Excel, and enter its site-relative path, such as `/FAK-MailInput/Test-batch-001.xlsx`, on a new Draft batch. Run flow 04 with that SharePoint batch's numeric ID.

Keep the **MailQueue** table and these column names:

| Column | Supported content |
| --- | --- |
| RowKey | A unique identifier within this batch, up to 64 characters; comparison ignores case. |
| To | One simple email address, without display names or recipient lists. |
| Subject | Nonempty, up to 230 characters, with no line breaks. |
| Body | Nonempty plain text, up to 12,000 characters. |
| Direction | `ltr` or `rtl`. Hebrew text is preserved; RTL rows receive an initial right-to-left mark. |
| Cc / Bcc / AttachmentPaths | Leave blank. Populated unsupported fields are rejected. |

Flow 04 validates the complete accepted input before staging rows. It requests one row beyond the 100-row hard limit to detect overflow. It checks the source file's ETag before and after reading, and records its file identifier, ETag, available connector version, snapshot time and frozen row values. It does not claim a file-content hash. A partially staged or reused batch is held, not overwritten.

Review every staged SharePoint row before changing its batch from **Review** to **Approved**. The worker records the item's actual editor and modification time when it claims the approved batch. This is operational review, not an independent approval security system: users with list-editing permission can alter fields.

Flow 05 uses the approved snapshot; later workbook edits do not change it. Correct mistakes in the workbook and stage a new batch with a new Batch Key. Do not edit frozen row content. While Test Mode is Yes, only the exact allowed test addresses can receive drafts. The worker rechecks that control and the enable switch before each create.

Draft creation uses the standard Outlook connector's request action against the configured mailbox's messages endpoint. It tags each message with its work identifier for later reconciliation. **No send action is included.** The connected account may nevertheless have permission to send mail; absence of send actions is an implementation rule, not a restricted mailbox identity.

One own mailbox, one recipient per row and plain text are the baseline. Shared mailboxes, CC/BCC, attachments, rich HTML, signatures and broad address syntax need explicit implementation and tenant tests. Deliberately submitting the same content as a new batch can create another draft; this is not a universal duplicate-content detector.

## 6. Monitor and recover

Check Power Automate run history and the SharePoint **Needs attention** views. Record the failed action, affected item ID, run link and observed external object before changing anything. Scheduled audit/mail workers normally check every 15 minutes. A successful run can still have held records; inspect the lists as well.

Unique SharePoint keys, conditional updates and recorded attempts reduce duplicate risk. External task/draft creates have automatic retries disabled. A network interruption can still leave a real external object whose ID was not saved. This is why the kit does not promise exactly-once execution across services.

| Situation | Owner's next step |
| --- | --- |
| Planner create is Held/Claimed, or its response was lost | Inspect the configured plan and run history for the original `[FAK:...]` title marker. Run **07-recover-task** with the SharePoint task ID and actual Planner task ID. It verifies the plan and marker, then links the existing task. It creates no Planner task. |
| Planner details failed after task creation | Recover the existing task. Check its description and restore the evidence link manually if needed. |
| No matching Planner task can be established | Keep the item held for the owner. Do not reset its State, Attempt Count or external ID to force another create. |
| Draft outcome is uncertain | Review the run, then set the affected mail row to **ReconcileRequested**. Flow 05 searches the configured mailbox for its tagged message. |
| Draft reconciliation finds one message | The worker records it. A moved or already sent message can be recovered, with its status noted. |
| Draft reconciliation finds zero/multiple messages, or the search fails | The row stays held. Zero results do **not** authorize another create; the first result may not yet be visible. |

Never reset mail rows to Prepared after an attempted create. Never delete ledger records to clear errors. Retain the flow history and IDs when escalating an uncertain outcome.

### Frequent installation problems

If import or save rejects a connector action, capture the exact error and have the installer inspect the action in the target tenant. Local definition checks cannot establish every designer or connector behavior.

For Excel, select **FAK-MailInput** in flow 04's **Read Excel rows** action after setup. Its dynamic File input uses the SharePoint metadata identifier. This route must pass the tenant test. If rejected, selecting a single pilot workbook with the picker can establish a limited pilot; the installer must repair and test the dynamic binding before accepting arbitrary later workbooks.

For an empty Planner result, verify the basic plan ID, membership and exactly one bucket with the configured name. For mail permission errors, check that the Outlook connection belongs to the configured mailbox owner. For no business processing, check the Control switches, item state, required role/calendar data and run history before retrying.

## 7. Review existing automations and coexistence

Use [examples/Existing-Automation-Inventory.csv](examples/Existing-Automation-Inventory.csv) with the firm's owner. Record each flow's triggers, accounts, read/write resources, scope filters, retry/concurrency choices, approvals and recovery procedure. [examples/Client-Discovery.csv](examples/Client-Discovery.csv) records decisions still unknown before client contact. If Excel opens a CSV in one column, use **Data → From Text/CSV**, choose UTF-8 and comma separation.

For a flow you are authorized to inspect, export its package, extract a copy, and select its `Microsoft.Flow/flows/.../definition.json` in the start page's existing-flow review. The checker reads locally and does not rewrite or upload that flow. It identifies known send operations, some request-based sending, create/retry concerns and unknown dynamic endpoints. Findings include action locations and suggested reviews; they do not prove an exported flow is safe or defective.

Choose the smallest justified change, copy the flow into a test environment, compare the intended behavior, and obtain the owner's approval before updating the existing process. A separate site and workspace marker reduce accidental overlap, but another flow may watch every site or mailbox. Resolve that discovery before using real client data. Do not run two copies of this kit against the same workspace as an upgrade strategy.

## 8. Pause, preserve and change the installation

To pause, set all three Enable switches to No and turn off flows 02, 03, 05 and 06. Avoid manual runs of 04 and 07. Inspect any running executions; cancelling a run cannot undo an external request already in flight. Reconcile uncertain outcomes before resuming.

Preserve the saved settings, installed flow exports, list records including IDs and external IDs, and evidence/input libraries under the firm's retention and backup policy. A CSV export is useful for inspection but is not a complete restoration of list IDs, permissions, version history or relationships. Have the administrator establish a recoverable backup approach.

Test an update in isolation, document schema compatibility, pause the old flows and make a deliberate update. **Create as New** is for the initial separate pilot, not an instruction to duplicate live workers. Setup does not migrate earlier local prototypes or arbitrary schemas.

Rollback may restore a compatible previous flow version or export. It does not remove tasks or drafts already created. Keep the operation records and reconcile them; schema changes may require a reviewed migration or restore. Never wipe the records and rerun as a substitute for rollback.

The optional **maintainer** source uses Node.js 24 for rebuilding and local evaluation. Staff do not need it. Any adaptation still needs the live acceptance checks in [TESTING.md](TESTING.md), especially import/save, permissions, Excel binding, Planner task details and Outlook tagged-draft recovery.

## Microsoft references

These references explain platform capabilities and restrictions; they are not evidence that this specific kit passed a tenant deployment.

- [Import and export non-solution cloud flows](https://learn.microsoft.com/en-us/power-automate/export-import-flow-non-solution)
- [Solution-aware cloud flows](https://learn.microsoft.com/en-us/power-automate/overview-solution-flows) and [connection references](https://learn.microsoft.com/en-us/power-apps/maker/data-platform/create-connection-reference)
- [Power Automate licensing questions](https://learn.microsoft.com/en-us/power-platform/admin/power-automate-licensing/faqs)
- [Planner connector](https://learn.microsoft.com/en-us/connectors/planner/)
- [Excel Online (Business) connector](https://learn.microsoft.com/en-us/connectors/excelonlinebusiness/)
- [Office 365 Outlook connector](https://learn.microsoft.com/en-us/connectors/office365/)
- [SharePoint connector](https://learn.microsoft.com/en-us/connectors/sharepoint/)
- [Create a draft message](https://learn.microsoft.com/en-us/graph/api/user-post-messages?view=graph-rest-1.0), [find a message by an extended property](https://learn.microsoft.com/en-us/graph/api/singlevaluelegacyextendedproperty-get?view=graph-rest-1.0), and [Outlook immutable identifiers](https://learn.microsoft.com/en-us/graph/outlook-immutable-id)
