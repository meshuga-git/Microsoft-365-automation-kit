# Evaluation and acceptance


## Result and scope

The local evaluation exceeds the requested 90% threshold. **This result is not a Microsoft 365 deployment pass.** No live tenant was available for importing the packages, signing in, or executing the Microsoft connectors.

| Evaluation | Result | What ran |
| --- | --- | --- |
| Package, expression and workflow checks | 28/28 passed | Generated manifests, connection mappings, actual action references, expressions, nesting and selected invariants |
| Workflow scenarios | 84/84 passed | The authored flow definitions executed in a bounded local WDL interpreter with simulated SharePoint, Excel, Planner and Outlook responses |
| Total native-artifact evaluation | **112/112 passed, 100%** | Zero critical failures |
| Browser setup and existing-flow review | **19/19 passed, 100%** | Actual Chromium execution, form validation, saved settings, Hebrew/RTL layout, downloaded ZIPs and the supplied final page |
| Mail workbook checks | Passed | Table/headers, saved workbook structure, styles, formula-error scan and visual review of both sheets |
| Power Automate import and save | **Not run** | Requires a real test environment |
| Microsoft connector behavior and permissions | **Not run** | Requires the configured test site, plan and mailbox |
| Windows end-user installation | **Not run** | Browser behavior was tested in Chromium on Linux; an ordinary Windows pilot user must complete the operator acceptance case |

The software evaluation ran under **Node.js 24.24.0**. Node is an optional maintainer tool, not an installation or production dependency. The browser tests used Chromium 147. None of these local tests created tasks or email in Microsoft 365.

The machine-readable scenario report is **maintainer/evaluation.json**. **packages/PACKAGE-EVIDENCE.json** records package hashes and connector/action counts. **maintainer/browser-evidence.json** records the browser test outcome and environment.

## What the workflow scenarios demonstrate

The harness interprets the authored Workflow Definition Language. It does not test a separate business model that merely resembles the flows. Connector doubles return controlled responses and inject failures at named actions. This catches expression errors and bad branch/state transitions in the delivered definitions, while leaving service-specific behavior for tenant testing.

The 84 execution scenarios include:

- Validation and complete freezing of an engagement template before task publication, including snapshot size, ownership, malformed data, dependencies and changed existing rows.
- Resuming partial SharePoint preparation from its saved snapshot, without rereading a changed template.
- Sunday–Thursday workdays, a Friday deadline, an explicit closure, and Israel daylight saving conversion.
- Dependency release after Planner completion, repeated runs, deleted tasks, active-project task reopening, fixed plan ownership and manual recovery.
- Blank Note fields returned as `null` by SharePoint, preventing a false hold on root tasks with no predecessors.
- Complete Excel batch validation before drafting, duplicate row IDs, malformed recipients, missing headers, oversized batches, changed source ETags, unsupported CC/BCC/attachments and Hebrew text.
- Unique claims and ETag conflicts, including a second worker losing its claim.
- A successful remote create followed by a lost response, a failed external-ID save, or a failed initial task description update.
- Draft reconciliation returning one result, multiple results, a paged result, no result, a moved message or a message already sent manually.
- Disabling audit/mail at the final available control check, or removing an allowed recipient before a draft create.
- Next-period proposals, idempotent repeats, lost proposal responses, reserved-key reconciliation and foreign ownership conflicts.

Provisioning flow **01** has local structural checks and independent source review. It was **not** executed against a SharePoint service emulator or a tenant. The actual views, unique fields, schema XML and folder behavior remain part of the live gate.

## What the browser checks demonstrate

The actual page opens from a local file without a server or Node prompt. Tests enter valid and invalid settings, preserve the workspace identity through save/load, switch to Hebrew, inspect a narrow layout, and download the configured packages. A separate ZIP reader checks the outer and inner archives and their CRCs.

The local existing-flow reviewer is tested against nested sending actions, **SendDraftEmail**, Outlook connector HTTP send paths, variable HTTP destinations, malformed JSON and a private-input-safe findings export. Its checks identify selected patterns. They do not prove that an unknown existing flow is correct or safe.

The page makes no network requests during these checks. Explicit links to Microsoft 365 open when a person chooses them.

## Acceptance rule

Evaluate installation, normal operation, recovery and operator usability as separate groups. For each group, calculate:

**Pass rate = cases with the expected outcome / cases executed.**

A supported valid input should complete its expected work. An invalid or uncertain case passes when the correct hold or recovery occurs without an unintended action. A hold on a normal supported case is a failure, not a successful escalation.

The release rule is **greater than 90% in every group, with every critical case passing**. Record the number of cases alongside the percentage. Do not count a case marked **Not run** as a pass, and do not average successful browser checks over a failed deployment or a wrong-recipient draft.

At minimum, treat unintended sending, a wrong recipient/mailbox, duplicate creation after an uncertain result, lost business data, changes to unrelated resources, and an import/save failure as critical. Resolve all remaining noncritical failures before general use even if the percentage threshold is reached.

## Run the live pilot

Open **examples/Tenant-Acceptance.csv** in Excel. It contains 32 test cases, all initially **Not run**, with fields for result, evidence/run ID, tester and date. Preserve the expected outcomes and enter what actually happened.

Begin with QUICK-START.md using your own mailbox and demonstration clients. The first checks must establish that the real packages import and save, setup creates the expected resources, connector bindings work, and all switches default to off. If an import fails, record the exact error and action name; the local 100% result does not override it.

The ordinary operator can perform the basic audit, mail, calendar and repeated-run checks. An authorized maintainer should perform injected-failure checks in **copies of the pilot flows**, such as deliberately failing the step after creating a test task. Never introduce a fault into the firm's existing live automation. Inspect the resulting records and repair the isolated copy before enabling a schedule.

Pay particular attention to these service boundaries:

1. **Import format and policy.** Each inner ZIP is a non-solution package. Some tenants block that import route. A Dataverse solution ZIP is a different format.
2. **SharePoint REST.** Verify list types, field names/defaults, unique indexes, exact ETags, views, empty optional keys and evidence-folder links. The guide includes a temporary draft-key fallback if the site does not accept an initial blank Engagement Key.
3. **Excel binding.** Select the actual site/library in flow 04. Confirm that the returned SharePoint file identifier works with the Excel action, that all 101 probe rows are available when appropriate, and that source changes are detected.
4. **Planner.** Confirm basic-plan access, email assignments, deadline conversion, correct bucket lookup and the initial description/evidence link update.
5. **Outlook HTTP proxy.** Confirm that the standard connector accepts the fixed mailbox route, the recovery property and its exact filter, and the immutable-ID preference. A missing recovery result must remain held.
6. **Operator and coexistence.** Have a normal pilot user follow the guide. Review existing broad triggers, access rules, mailbox rules and flow owners before using real client data.

## Metrics to record in the tenant

| Metric | Record |
| --- | --- |
| Supported-work completion | Correctly completed valid audit/mail/recurrence cases divided by supported valid cases |
| Correct hold/recovery | Invalid or uncertain cases handled as expected, with no unintended creation |
| False-action count | Wrong recipient, wrong mailbox/plan, unintended send, duplicate create or unrelated-resource change; target zero |
| Field fidelity | Expected recipient, subject, body, dates, role mapping and identifiers compared with actual SharePoint/Planner/Outlook values |
| Latency | From approval or Planner completion until the expected next state, including schedule delay; report sample count and distribution |
| Operating effort | User steps, deployment problems, held items requiring a maintainer and recovery time |
| Service consumption | Flow runs and connector requests in the actual environment |

There is no AI model in this kit. Model field-extraction accuracy, hallucination rate and LLM API cost are not applicable. Cloud latency, deployment success and Microsoft licensing/service cost were not measured locally. The simulator's execution speed is not a cloud performance claim.

## Repeat the local checks

An optional maintainer with Node.js 24 can run `node maintainer/check.cjs` from the kit folder. The evaluation uses built-in Node modules and no Microsoft credentials. It writes **maintainer/evaluation.json** and exits with a failure code when the threshold or a critical check fails.

To regenerate packages after an authorized source change, run `node maintainer/build.cjs`. The source workbook is supplied prebuilt; that command does not recreate it. Rerun the checks, then configure a new pilot build in START-HERE.html. Do not import an unreviewed source change over a live firm flow.

The optional browser test runner requires Playwright and a Chromium executable in the maintainer's development environment. Those development dependencies are not bundled or installed by the kit. The browser page's **Run offline checks** button remains available to ordinary staff without Node.
