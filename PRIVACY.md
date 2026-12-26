# Privacy statement

Effective date: 2026-07-27

Excel AI & VBA Studio is designed for local workbook processing.

## Data the extension processes

When requested by the user, the extension may read:

- spreadsheet values, formulas, display formats, names, tables, charts,
  comments, validations, links, and workbook metadata;
- connection and Power Query metadata exposed by Microsoft Excel;
- VBA project metadata and module source;
- local file paths needed to open the selected workbook;
- when the user opens the Enterprise Security Center, bounded local Office 16
  policy and preference values, declared Trusted Location paths, the workbook's
  Mark of the Web zone, signature presence, encryption attributes, and
  sensitivity-label identifiers.

The direct VBA writer reads and writes permitted VBA source locally without
enabling AccessVBOM or changing Office/registry settings.

## Local writes and storage

The extension writes a workbook on save or when you approve a workbook modification.

- `.xlsm` cell changes use the dedicated, targeted Excel writer.
- permitted `.xlsm`/`.xlam` VBA source changes use the direct VBA writer.
- unsafe or unsupported macro-package changes are refused.
- legacy `.xls` files remain read-only.

Each successful targeted write creates a verified backup in
`.excel-ai-vba-backups` beside the workbook. A backup contains the complete
workbook, including its data, formulas, formatting, macros, UserForms, and
other embedded content. It remains until the user removes it.

Generated Markdown, JSON, manifests, and permitted VBA exports are stored in
extension-controlled local storage. They remain until removed by the user,
VS Code, extension uninstallation, or the **Nettoyer les exports générés**
command. Transaction work copies are removed after the operation.

While a spreadsheet has unsaved grid edits, VS Code may create a hot-exit
recovery backup in its extension storage. This local JSON backup contains the
current sheet state and the SHA-256 of the exact source loaded by the editor.
Recovery is refused if the source file has since changed, preventing an older
backup from overwriting newer disk data. The backup is deleted by VS Code after
save, revert, or when it is no longer needed.

The extension does not collect analytics or telemetry. It does not create an
advertising identifier, user profile, extension-managed cloud account, or
extension-managed API key.

The Enterprise Security Center does not contact Microsoft 365, Purview, an
organization directory, or any other remote service. Its probe does not write
the workbook, alternate streams, registry, Trust Center, or enterprise policy.
It can read fixed local Intune and Group Policy presence signals plus a
strictly bounded set of MDM enrollment/account keys and
structurally validated sensitivity-label metadata stored in the selected file.
It returns only a detection state and coarse provider category for MDM; it does
not return enrollment GUIDs, user names, certificate references, server IDs, or
service URLs.
If the user explicitly selects an administrator-portal or documentation link,
VS Code opens that public HTTPS address in the default browser; browser,
Microsoft-account, and organization policies then apply.

## Network and AI providers

The extension does not upload a workbook or generated context to a remote
service by itself.

The `#excelVbaWorkbook` tool asks for a fresh confirmation before sharing the
selected context. The prompt shows the workbook path and whether the export
includes VBA. Cancel to keep the context out of the tool response.

If the user approves `#excelVbaWorkbook`, uses a VBA language-model
tool, pastes an export into chat, or otherwise submits generated context to a
VS Code AI feature, the selected AI/model provider receives that submitted
content. Its privacy policy, retention rules, organization controls, and
service terms then apply.

Microsoft Excel, Visual Studio Code, installed add-ins, selected AI providers,
organization security software, and operating-system services are separate
products with their own data practices.

## User controls

Users can:

- limit exported rows and columns in extension settings;
- disable VBA inclusion;
- review generated Markdown/JSON/VBA files before sharing them;
- review a copied security report before sharing it because it can contain the
  workbook path, organization Trusted Location paths, policy registry paths,
  sensitivity-label IDs, a declared tenant ID, technical label name, assignment
  method, date, and content-marking bits;
- remove generated exports and workbook backups;
- save, revert, or close an edited grid to let VS Code retire hot-exit backups;
- use native Excel or the VBE when the safe writer refuses an operation;
- uninstall the extension.

Never share workbooks, backups, or exports containing secrets, personal data,
regulated information, or confidential business information unless the
receiving service and organization policy explicitly permit it.
