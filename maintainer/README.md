# Maintainer source

Staff start with the parent folder's **START-HERE.html**. This folder is optional source and evidence for the person maintaining the prototype. It contains no account credentials or live tenant connection.

## Rebuild and verify

Use Node.js 24. No npm install is needed for the native build or workflow evaluation.

From the kit's root folder:

```text
node maintainer/check.cjs
node maintainer/build.cjs
```

The first command executes the actual authored flow definitions through the bounded local interpreter and writes `evaluation.json`. The second regenerates the generic numbered packages and the standalone start page from the source and parent Markdown guides. Configure those generic packages through the start page before import. Keep the prebuilt workbook in the examples folder; this build does not recreate it.

After a source change, update the user documentation and evaluation claims, run the evaluation again, and test an isolated tenant import. Use a new template version for business-template changes. Schema upgrades require an explicit migration plan; setup only creates or resumes its matching schema.

For optional browser tests, install Playwright and Chromium in the maintainer's separate development environment. Then run `node maintainer/configurator-tests.cjs /absolute/path/to/START-HERE.html`. `FAK_PLAYWRIGHT_PATH` can identify the Playwright module and `FAK_CHROMIUM_PATH` can identify the Chromium executable. Do not run this with Node's `--test` file-discovery option: the final HTML path is an argument to the test script, not a JavaScript test file.

## Source map

| File | Responsibility |
| --- | --- |
| schema.cjs | Eight lists, two libraries, fields, views and safe seed values |
| common.cjs | Typed workflow actions, safe JSON bodies, OData quoting, ETag writes and ownership reads |
| setup.cjs | Owned provisioning with schema compatibility checks |
| engagements.cjs | Complete task snapshots, validation, evidence folders and resumable preparation |
| planner.cjs | Completion polling, dependency release, create claims and manual recovery |
| mail.cjs | Excel staging, mailbox boundaries, frozen rows and tagged-draft recovery |
| recurrence.cjs | Period proposals and read-only recovery of reserved next-period claims |
| flow-package.cjs | Native non-solution manifests, connector mappings, structural validation and ZIP writing |
| configurator.html | Source for the no-install browser setup and exported-flow reviewer |
| build.cjs / check.cjs | Rebuild and concise evaluation entry points |
| wdl-runner.cjs / evaluate-native.cjs | Bounded WDL interpreter, service doubles and fault scenarios |
| configurator-tests.cjs | Actual browser tests and independent download/ZIP inspection |
| evaluation.json / browser-evidence.json | Recorded local results and explicit live-test limitations |

The interpreter is deliberately limited to the actions and expression functions used by this kit. It is not Microsoft's runtime, a generic Power Automate emulator, or connector Swagger validation. SharePoint provisioning is structurally checked but remains a live acceptance requirement.

## Package provenance

The builder emits the five-file non-solution structure: root `manifest.json`, `Microsoft.Flow/flows/manifest.json`, and the flow's `definition.json`, `apisMap.json` and `connectionsMap.json`. One flow is carried per ZIP. Package resource identifiers are synthetic; connections must be selected during import. The suggested operation is Create as New.

The format was checked against Microsoft-owned exported samples and current Microsoft authoring documentation:

- [OfficeDev Teams Shifts sample, pinned commit](https://github.com/OfficeDev/Microsoft-Teams-Shifts-Power-Automate-Templates/tree/e7d9852b9ae34f3cf116a67e2f52ff66519566c3/templates/AutoApproveRequests/AutoApproveOpenShiftRequestwithEmailNotification)
- [PnP SharePoint flow sample, pinned commit](https://github.com/pnp/powerautomate-samples/tree/e5cd64c1e12aa38cf0a8b397b8ef791c572d1f94/samples/sharepoint-hide-list-site-contents/sourcecode)
- [Microsoft build-flow guidance, pinned commit](https://github.com/microsoft/power-platform-skills/blob/69722848c54087a342bf298fde15da53944a7828/plugins/power-automate/skills/build-flow/SKILL.md)
- [Microsoft non-solution import documentation](https://learn.microsoft.com/en-us/power-automate/export-import-flow-non-solution)
- [SharePoint HTTP connector guidance](https://learn.microsoft.com/en-us/sharepoint/dev/business-apps/power-automate/guidance/working-with-send-sp-http-request)

Current authored actions use OpenApiConnection, Embedded references and flattened connector parameter names. Explicit action authentication is omitted in line with current Microsoft authoring guidance; the service resolves authentication from the bound connection. Older exported examples may include an authentication property. The destination tenant must prove that this generated definition/reference pair imports and saves.

No source sample tenant IDs, secrets, account names or original connection IDs are copied into the kit. Package layout research is not evidence that the newly authored workflows have run in Microsoft 365.

## Reliability boundaries

Business writes use exact ETags after reading the record. Setup's owned schema changes use schema-specific operations; they are not business-record claims. Unique keys prevent competing inserts, and task/mail rows preserve attempt and external-ID state. Remote create retries are disabled. Do not turn a held uncertain create into a new attempt merely because a search returns zero.

The Outlook connection has ordinary connector capabilities. The generated flows enforce drafts-only behavior by their operations and fixed routes. They do not establish a permission-level ban on sending. If the firm requires that stronger restriction, design and test a separately scoped identity rather than changing that claim in documentation.

Keep action nesting within the service limit, JSON bodies constructed from objects rather than interpolated text, all source paging/size checks explicit, and frozen field comparisons tolerant of SharePoint's null representation for blank Note fields. Revalidate source changes against TESTING.md and the actual tenant.
