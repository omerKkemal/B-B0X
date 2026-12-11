from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_BREAK
from pathlib import Path

doc = Document()

# Page setup
section = doc.sections[0]
section.top_margin = Inches(0.72)
section.bottom_margin = Inches(0.72)
section.left_margin = Inches(0.78)
section.right_margin = Inches(0.78)

# Theme styles
styles = doc.styles
styles['Normal'].font.name = 'Aptos'
styles['Normal'].font.size = Pt(9.5)
styles['Normal'].paragraph_format.space_after = Pt(5)
styles['Normal'].paragraph_format.line_spacing = 1.08

for style_name, size, color in [
    ('Title', 30, '17365D'),
    ('Heading 1', 19, '17365D'),
    ('Heading 2', 13, '1F4E79'),
    ('Heading 3', 10.5, '2F5597')
]:
    st = styles[style_name]
    st.font.name = 'Aptos Display' if style_name in ('Title','Heading 1') else 'Aptos'
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = RGBColor.from_string(color)

# Header/footer
header = section.header.paragraphs[0]
header.text = "BLUE-BOX  |  PROJECT SPECIFICATION"
header.style = styles['Caption']
header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
footer = section.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer.add_run("Blue-Box (B-Box) • Initial project blueprint")
run.font.size = Pt(8)
run.font.color.rgb = RGBColor(100,100,100)

def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)

def set_cell_text(cell, text, bold=False, color=None, size=8.5):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run(str(text))
    r.bold = bold
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

def add_table(headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'
    for i, h in enumerate(headers):
        set_cell_text(table.rows[0].cells[i], h, True, 'FFFFFF', 8.5)
        shade(table.rows[0].cells[i], '17365D')
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            set_cell_text(cells[i], value, False, None, 8.2)
    if widths:
        for row in table.rows:
            for i, width in enumerate(widths):
                row.cells[i].width = Inches(width)
    doc.add_paragraph()
    return table

def bullet(text, level=0):
    p = doc.add_paragraph(style='List Bullet' if level == 0 else 'List Bullet 2')
    p.paragraph_format.space_after = Pt(2)
    p.add_run(text)
    return p

def numbered(text):
    p = doc.add_paragraph(style='List Number')
    p.paragraph_format.space_after = Pt(2)
    p.add_run(text)
    return p

def para(text="", bold_prefix=None, italic=False):
    p = doc.add_paragraph()
    if bold_prefix and text.startswith(bold_prefix):
        p.add_run(bold_prefix).bold = True
        p.add_run(text[len(bold_prefix):])
    else:
        r = p.add_run(text)
        r.italic = italic
    return p

def codeblock(text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.right_indent = Inches(0.18)
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(7)
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), 'F2F4F7')
    pPr.append(shd)
    r = p.add_run(text)
    r.font.name = 'Consolas'
    r.font.size = Pt(8)
    return p

# Cover
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(65)
r = p.add_run("BLUE-BOX")
r.bold = True
r.font.name = 'Aptos Display'
r.font.size = Pt(34)
r.font.color.rgb = RGBColor.from_string('17365D')
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("B-BOX")
r.bold = True
r.font.size = Pt(15)
r.font.color.rgb = RGBColor.from_string('5B9BD5')
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(10)
r = p.add_run("An open-source platform for packaging, inspecting,\ninstalling, and hosting Flask applications")
r.font.size = Pt(15)
r.font.color.rgb = RGBColor.from_string('404040')
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(32)
r = p.add_run("PROJECT REQUIREMENTS & ARCHITECTURE BLUEPRINT")
r.bold = True
r.font.size = Pt(10)
r.font.color.rgb = RGBColor.from_string('777777')
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(100)
r = p.add_run("Version 1.0 • Initial planning document • 26 November 2026")
r.font.size = Pt(9)
r.font.color.rgb = RGBColor.from_string('777777')
doc.add_page_break()

doc.add_heading("Document purpose", 1)
para("This document defines the initial product vision, requirements, trust model, architecture, application-package format, workflows, and phased roadmap for Blue-Box (B-Box). It is intended to guide implementation while leaving room for future capabilities.")
para("The document describes a proposed design, not a claim that every feature already exists. Treat the first release as a focused foundation; later ecosystem features should build on stable interfaces rather than being forced into the initial version.")
doc.add_heading("1. Executive summary", 1)
para("Blue-Box is an open-source platform that allows developers to package Flask applications, submit them for inspection, and install or host approved applications on their own B-Box instances. An instance owner manages the platform and decides which applications to install, enable, publish, or disable.")
para("The long-term vision is an ecosystem of independently operated B-Box instances and reusable applications. Developers can create compatible applications; instance owners can choose which applications to host; and public visitors can use applications that an owner has deliberately published without creating a B-Box account.")
para("The central design principle is separation of responsibilities: B-Box manages applications, but uploaded application code must not be trusted or executed inside the main platform process.")

doc.add_heading("2. Vision, goals, and non-goals", 1)
doc.add_heading("2.1 Vision", 2)
para("Make it straightforward for developers to create and distribute small Flask applications, and for other people to install and host those applications through their own B-Box instances.")
doc.add_heading("2.2 Primary goals", 2)
for x in [
    "Provide an open-source, self-hostable platform with a clear installation and upgrade path.",
    "Define a consistent application package and manifest specification.",
    "Accept application uploads only when the required package and manifest checks pass.",
    "Inspect uploaded source and dependencies before installation.",
    "Require owner review when inspection finds issues that are eligible for an owner decision.",
    "Keep owner-approved applications separate from platform-approved applications.",
    "Run applications outside the core B-Box process with enforceable isolation and resource limits.",
    "Allow an instance owner to publish selected applications for public visitors.",
    "Allow developers and other operators to install B-Box independently on their own servers."
]:
    bullet(x)
doc.add_heading("2.3 Non-goals for the first release", 2)
for x in [
    "A universal hosting platform for every programming language or framework.",
    "A guarantee that AI inspection can prove arbitrary Python code safe.",
    "Automatic publication of every uploaded application.",
    "A centralized service that must host every B-Box application.",
    "A complex social network, payment system, or developer marketplace before the core is stable."
]:
    bullet(x)

doc.add_heading("3. Product roles and access model", 1)
add_table(
    ["Role", "Capabilities", "Restrictions"],
    [
        ("Instance owner / administrator", "Manage the B-Box instance; upload packages; review findings; approve eligible local use; install, enable, disable, remove, and publish applications; manage settings and logs.", "Cannot override non-overridable security controls or convert a local owner approval into ecosystem publication approval."),
        ("Application developer", "Create packages that follow the B-Box specification; provide metadata, dependencies, entry point, and requested permissions; distribute packages.", "A developer's declarations are not trusted automatically. Publishing eligibility is determined by policy and review."),
        ("Public visitor", "Browse and use applications that the instance owner has made public.", "No B-Box account; cannot upload, inspect, configure, install, or administer applications."),
        ("Other B-Box operator", "Install and operate their own independent B-Box instance; choose which packages to install.", "Their instance's approval decisions apply only to their own instance unless separately accepted by an ecosystem publication process.")
    ],
    [1.25, 3.35, 2.35]
)
para("The initial design has one owner account per B-Box instance. That account is created during setup and can be changed through a protected account-management process. Public visitors do not need B-Box accounts. Individual hosted applications may implement their own authentication if their functionality requires it; that is separate from B-Box visitor access.")

doc.add_heading("4. Core product concepts", 1)
doc.add_heading("4.1 B-Box instance", 2)
para("A separately installed and operated copy of B-Box. Each instance owns its application registry, configuration, secrets, runtime environments, publication settings, and local approval decisions.")
doc.add_heading("4.2 Application package", 2)
para("A versioned archive containing an application, its B-Box manifest, and the files required for inspection and installation. Packages should have a deterministic structure and a documented maximum size.")
doc.add_heading("4.3 Manifest", 2)
para("A mandatory configuration file that describes the application, its entry point, compatible B-Box versions, dependencies, and requested capabilities. The manifest is a declaration, not a security boundary. B-Box validates it and independently enforces policy.")
doc.add_heading("4.4 Inspection", 2)
para("A set of automated checks that may include archive validation, manifest schema validation, dependency analysis, static source inspection, secret detection, and AI-assisted review. Inspection produces evidence and findings; it does not prove the application safe.")
doc.add_heading("4.5 Approval scopes", 2)
para("Local owner approval means the owner accepts specified findings for use on that particular instance, subject to non-overridable controls. Ecosystem publication eligibility is a separate, stricter decision. An owner cannot promote a locally approved application into the original B-Box ecosystem merely by accepting its findings.")

doc.add_heading("5. Trust model and application states", 1)
doc.add_heading("5.1 Required distinction", 2)
para("B-Box must distinguish between an application that an individual owner is willing to run and an application that is eligible for distribution through the official/original B-Box ecosystem. These are different trust decisions and must never be represented by one generic 'approved' flag.")
add_table(
    ["State", "Meaning", "Allowed next actions"],
    [
        ("RECEIVED", "Package received and stored in a quarantine area.", "Validate package and manifest."),
        ("INVALID_PACKAGE", "Archive, structure, or manifest fails required validation.", "Show errors; developer must submit a corrected package."),
        ("INSPECTING", "Automated checks are running in a restricted inspection environment.", "Complete inspection."),
        ("REQUIRES_OWNER_REVIEW", "Findings need an owner decision and are eligible for review.", "Owner reviews evidence and may reject or accept local risk."),
        ("OWNER_APPROVED_LOCAL", "Owner accepts eligible findings for this instance only.", "Proceed only under local restrictions; cannot be ecosystem-published."),
        ("PLATFORM_ELIGIBLE", "Package meets the defined publication policy and required review.", "May enter the ecosystem publication workflow."),
        ("PUBLISHED", "An eligible package has been published to the ecosystem or an instance's public directory, according to the relevant scope.", "Manage visibility, versions, and withdrawal."),
        ("REJECTED", "Package is rejected by policy or owner decision.", "Correct and resubmit as a new version."),
        ("DISABLED", "Previously installed application is unavailable on this instance.", "Owner may investigate, re-enable if policy permits, or remove."),
        ("REMOVED", "Application has been removed from the instance registry/runtime.", "Reinstall from a verified package if desired.")
    ],
    [1.55, 3.1, 2.3]
)
doc.add_heading("5.2 Non-overridable controls", 2)
para("Some requirements must not be bypassed by owner approval. Examples include a package attempting to escape its assigned runtime boundary, access platform secrets, modify B-Box core files, or violate mandatory host isolation rules. If a finding indicates that a required security boundary cannot be enforced, B-Box must block execution rather than offer an override.")
doc.add_heading("5.3 Approval record", 2)
para("For every owner decision, record the package identifier and version, inspection report identifier, findings shown to the owner, decision, timestamp, and policy version. Approval must be scoped to the exact package version and must not silently carry over to a changed upload.")
doc.add_heading("5.4 Publication policy", 2)
para("An application marked OWNER_APPROVED_LOCAL must not be publishable to the official/original ecosystem. The user interface and backend must enforce this independently. Do not rely only on hiding a Publish button. Publication eligibility should require a separate policy decision and a clean, auditable review record.")

doc.add_heading("6. Application package specification", 1)
para("Define and version a formal package format early. A simple first version could be a ZIP archive with a required manifest at its root. Reject path traversal entries, duplicate or ambiguous paths, unexpected archive structures, excessive file counts, and packages exceeding configured limits.")
doc.add_heading("6.1 Suggested package structure", 2)
codeblock("""example-app/
├── bbox.yaml                 # Required manifest
├── app/
│   ├── __init__.py
│   ├── routes.py
│   └── templates/
├── static/
├── requirements.txt          # Or a locked dependency file
└── README.md                 # Optional developer documentation""")
doc.add_heading("6.2 Illustrative manifest", 2)
para("The following is an initial example only. The exact field names and allowed values should be formalized in a JSON Schema or equivalent machine-readable schema before implementation.")
codeblock("""manifest_version: 1

app:
  id: "example.notes"
  name: "Example Notes"
  version: "1.0.0"
  description: "A small notes application"
  icon: "static/icon.png"

compatibility:
  bbox_min_version: "1.0"
  bbox_max_version: null

runtime:
  framework: "flask"
  entrypoint: "app:create_app"

dependencies:
  file: "requirements.txt"

permissions:
  filesystem:
    scope: "app_data_only"
  network:
    outbound: false
  environment:
    allowlist:
      - "APP_LANGUAGE"

publication:
  public_access_requested: true""")
para("Do not allow a manifest to grant itself privileges. The owner and B-Box policy determine which requested permissions can be granted. Unknown permission names, unsupported runtime types, and unsupported manifest versions should fail closed.")

doc.add_heading("7. Functional requirements", 1)
requirements = [
    ("FR-01", "Owner setup", "Create the initial owner account through a secure setup flow; require a strong credential and protect account changes."),
    ("FR-02", "Package upload", "Allow the owner to upload an application package. Enforce size, file-count, type, and upload-rate limits."),
    ("FR-03", "Quarantine", "Store new packages outside the executable application directory until validation and inspection are complete."),
    ("FR-04", "Manifest validation", "Require a supported manifest and validate it against a versioned schema."),
    ("FR-05", "Archive validation", "Reject unsafe archive paths, symlinks or special files unless explicitly supported, duplicate paths, and malformed archives."),
    ("FR-06", "Inspection report", "Produce a structured report with findings, severity, evidence, affected files, and policy references."),
    ("FR-07", "Owner review", "Show findings and allow an owner decision only for findings designated as overridable."),
    ("FR-08", "Approval scope", "Store local owner approval separately from platform publication eligibility."),
    ("FR-09", "Installation", "Install eligible packages into an isolated runtime, not into the B-Box core environment."),
    ("FR-10", "Lifecycle", "Allow the owner to start, stop, disable, update, roll back, and remove applications."),
    ("FR-11", "Public listing", "Allow the owner to publish selected applications on the instance's public page."),
    ("FR-12", "Visitor access", "Allow visitors to browse and use public applications without a B-Box account."),
    ("FR-13", "Private applications", "Keep private applications inaccessible to public visitors."),
    ("FR-14", "Audit trail", "Record uploads, inspection results, owner decisions, installations, updates, publication changes, and administrative actions."),
    ("FR-15", "Independent instances", "Support installation of separate B-Box instances by other operators."),
    ("FR-16", "Package identity", "Identify each package version using a stable application ID and cryptographic digest."),
    ("FR-17", "Disable control", "Provide a reliable owner control to make an application unavailable, including when a runtime is unhealthy."),
    ("FR-18", "Backup and restore", "Document backup and restore for B-Box configuration, registry metadata, and application data.")
]
add_table(["ID", "Requirement", "Description"], requirements, [0.55, 1.25, 5.15])

doc.add_heading("8. Security and isolation requirements", 1)
para("This is the most important engineering area. A Flask Blueprint is Python code. Importing it can execute arbitrary module-level code, and registering it in the main B-Box process would give it access to the platform's process privileges. Therefore, uploaded applications must not be imported or executed directly inside the core process.")
for x in [
    "Run each application in a separate, restricted runtime boundary. Prefer operating-system/container isolation with a dedicated unprivileged identity and explicit resource limits.",
    "Keep B-Box secrets, owner credentials, database files, package quarantine, and other applications' data inaccessible to application runtimes.",
    "Apply CPU, memory, process-count, storage, and execution-time limits.",
    "Use a default-deny network policy. Grant outbound connectivity only when explicitly supported, reviewed, and enforced.",
    "Give each application a separate writable data directory. Do not expose the host filesystem.",
    "Do not mount the Docker/container engine socket or equivalent host-control interface into an application runtime.",
    "Use a controlled reverse proxy or gateway to route requests to applications. Do not let packages register arbitrary host-level routes.",
    "Validate and normalize application IDs, URL prefixes, upload names, and filesystem paths.",
    "Use dependency pinning and record dependency hashes where practical. Treat third-party packages as part of the application's attack surface.",
    "Keep the inspection environment separate from the production runtime. Static inspection should not require executing the submitted application.",
    "If dynamic testing is introduced, run it in a disposable sandbox with no production secrets and tightly limited network access.",
    "Provide application-level logs without exposing secrets, environment variables, request credentials, or private host paths.",
    "Support immediate disable/stop and a recovery procedure if an application behaves unexpectedly."
]:
    bullet(x)
doc.add_heading("8.1 AI inspection limitations", 2)
para("AI-assisted review can help explain suspicious patterns, summarize dependencies, and prioritize manual review. It can miss vulnerabilities, produce false positives, or misunderstand application behavior. It must not be treated as proof of safety or as the runtime enforcement mechanism. Final enforcement belongs to deterministic policy checks and operating-system isolation.")
doc.add_heading("8.2 Public application protections", 2)
for x in [
    "Apply request-rate limits and request-size limits at the gateway.",
    "Set request and response timeouts and limit concurrent work per application.",
    "Prevent one application from exhausting resources needed by the B-Box core or other applications.",
    "Use secure cookie settings, CSRF protections where applicable, and safe response headers.",
    "Do not expose internal management endpoints or runtime control APIs to public visitors.",
    "Make application visibility explicit: private, public, or disabled.",
    "Provide a way to unpublish an application immediately without deleting its data."
]:
    bullet(x)

doc.add_heading("9. High-level architecture", 1)
para("Keep the core platform separate from upload processing and application execution. Folder separation improves maintainability, but separate processes and runtime boundaries are required for security.")
codeblock("""blue-box/
├── core/                       # Trusted platform code
│   ├── auth/
│   ├── registry/
│   ├── lifecycle/
│   ├── publication/
│   ├── permissions/
│   └── audit/
├── uploader/                   # Package intake and validation
│   ├── receive/
│   ├── archive_validation/
│   ├── manifest_validation/
│   └── quarantine/
├── inspection/                 # Static checks and reports
│   ├── rules/
│   ├── dependency_review/
│   ├── secret_detection/
│   └── ai_assist/
├── runtime_manager/             # Controls isolated runtimes
├── gateway/                     # Routes public requests to apps
├── applications/                # Installed app metadata/data references
├── instance_data/               # Protected persistent platform data
├── migrations/
├── tests/
├── docs/
└── config/""")
para("The exact directory layout can change. Preserve the boundaries: core control plane, package intake, inspection, runtime management, and public request gateway.")
doc.add_heading("9.1 Control plane and application plane", 2)
add_table(
    ["Area", "Responsibilities", "Trust boundary"],
    [
        ("Control plane (B-Box core)", "Owner authentication, registry, approval records, policy, lifecycle requests, audit log, publication settings.", "Trusted platform code; never loads submitted application modules."),
        ("Package intake and inspection", "Receive, quarantine, validate, inspect, and produce reports.", "Treat all uploaded content as untrusted data."),
        ("Application runtime", "Serve one installed application with only its granted capabilities.", "Isolated from core and other applications."),
        ("Gateway", "Route visitor requests to enabled public apps; enforce limits and visibility.", "Public-facing; must not expose administrative controls.")
    ],
    [1.5, 3.0, 2.45]
)

doc.add_heading("10. Key workflows", 1)
doc.add_heading("10.1 Upload and inspection workflow", 2)
for x in [
    "Owner selects and uploads a package.",
    "B-Box stores it in quarantine and calculates a package digest.",
    "B-Box validates the archive structure and required manifest.",
    "B-Box checks manifest compatibility, requested permissions, dependencies, and package limits.",
    "Static inspection produces a report with findings and severity.",
    "If there are no blocking findings, the package may proceed to installation eligibility checks.",
    "If there are overridable findings, the owner receives a review screen showing evidence and consequences.",
    "If the owner accepts eligible findings, the package is marked OWNER_APPROVED_LOCAL and remains ineligible for official ecosystem publication.",
    "If a non-overridable finding exists, execution is blocked. The owner cannot override the policy.",
    "The owner may reject the package or submit a corrected version."
]:
    numbered(x)
doc.add_heading("10.2 Installation workflow", 2)
for x in [
    "B-Box verifies the exact package digest and its approval scope.",
    "The runtime manager prepares an isolated environment with resource limits.",
    "Dependencies are installed from the package's declared dependency set under controlled conditions.",
    "The application is started outside the core process.",
    "A health check confirms that the runtime responds as expected.",
    "The registry records the installed version, runtime identity, granted permissions, and health status."
]:
    numbered(x)
doc.add_heading("10.3 Public publishing workflow", 2)
for x in [
    "Owner selects an installed application.",
    "B-Box checks that the application is eligible for the requested publication scope.",
    "Owner sets the public name, description, icon, URL prefix, and visibility.",
    "Gateway exposes the application only after policy and runtime checks pass.",
    "Owner can unpublish or disable the application at any time."
]:
    numbered(x)
doc.add_heading("10.4 Update workflow", 2)
para("Treat every update as a new package version. Revalidate and reinspect it, recalculate its digest, and obtain new approval where required. Do not automatically inherit a previous version's owner approval. Keep a rollback path to a previously installed, known version.")

doc.add_heading("11. User interface areas", 1)
for x in [
    "Owner dashboard: instance health, installed applications, pending reviews, and recent activity.",
    "Application library: installed, available, private, public, disabled, and update-needed applications.",
    "Upload page: package upload, manifest summary, validation feedback, and inspection status.",
    "Inspection review: findings grouped by severity, evidence, affected file, policy rule, and whether the finding is overridable.",
    "Application detail: metadata, version, permissions, runtime health, logs, data usage, and lifecycle controls.",
    "Publication settings: public/private status, visitor-facing description, icon, URL, and unpublish control.",
    "Public directory: visitor-facing list of public applications with search and basic details.",
    "Public application page: launch/use the application without requiring a B-Box account.",
    "Settings: owner account, instance configuration, update policy, storage limits, and backup information."
]:
    bullet(x)

doc.add_heading("12. Data model outline", 1)
para("A relational database such as SQLite can be suitable for early local development. For multi-user scale or production deployments, support a migration path to PostgreSQL. Keep application runtime data separate from core relational metadata.")
add_table(
    ["Entity", "Important fields (illustrative)"],
    [
        ("Owner", "id, username, password_hash, created_at, updated_at"),
        ("Application", "id, app_key, name, description, icon_path, visibility, current_version_id, status"),
        ("ApplicationVersion", "id, application_id, version, package_digest, manifest_version, package_path, created_at"),
        ("InspectionReport", "id, version_id, policy_version, status, findings_json, created_at"),
        ("ApprovalDecision", "id, report_id, scope, decision, owner_id, rationale, created_at"),
        ("PermissionGrant", "id, version_id, permission, scope, granted, decision_id"),
        ("Installation", "id, version_id, runtime_id, status, installed_at, last_health_check"),
        ("Publication", "id, application_id, public_slug, visibility, published_at, unpublished_at"),
        ("AuditEvent", "id, actor_type, actor_id, action, target_type, target_id, timestamp, details_redacted")
    ],
    [1.55, 5.4]
)
para("Use foreign keys, database migrations, explicit status transitions, and transaction boundaries. Do not store plaintext passwords, API tokens, or application secrets in logs.")

doc.add_heading("13. API design principles", 1)
para("Keep administrative APIs separate from visitor-facing application routes. Require owner authentication and CSRF protection for state-changing administrative actions. Public routes should expose only explicitly published application information and the application gateway.")
for x in [
    "Use versioned endpoints, for example /api/v1/.",
    "Validate request schemas and reject unknown or malformed fields.",
    "Use consistent error responses and avoid returning internal stack traces.",
    "Apply authorization checks on the server for every administrative operation.",
    "Use idempotent lifecycle operations where practical.",
    "Do not expose runtime-manager control endpoints to public clients."
]:
    bullet(x)

doc.add_heading("14. Operational requirements", 1)
for x in [
    "Provide installation instructions for a clean server and a documented development setup.",
    "Provide a production deployment guide using a production WSGI server and HTTPS.",
    "Document supported operating systems and the required isolation backend.",
    "Provide backup and restore instructions and test them.",
    "Define log rotation, retention, and redaction rules.",
    "Provide health checks for the core, gateway, inspection worker, and application runtimes.",
    "Document how to stop all application runtimes safely during upgrades or emergency response.",
    "Keep secrets in environment variables or a secrets-management mechanism, not in source control or package manifests."
]:
    bullet(x)

doc.add_heading("15. Testing strategy", 1)
add_table(
    ["Test level", "What to verify"],
    [
        ("Unit tests", "Manifest schema, permission evaluation, package path validation, state transitions, publication eligibility."),
        ("Integration tests", "Upload-to-inspection flow, registry transactions, owner approval recording, lifecycle operations."),
        ("Security tests", "Attempted access to core files/secrets, network policy enforcement, resource limits, archive path attacks, unauthorized admin API access."),
        ("Runtime tests", "Application start/stop, health checks, crash recovery, isolation between two applications."),
        ("Public access tests", "Private apps remain private; public apps work without B-Box accounts; rate limits and timeouts are enforced."),
        ("Upgrade tests", "New package versions are reinspected; old approval is not silently reused; rollback restores a known version."),
        ("Recovery tests", "Disable a failing app, restore from backup, recover after runtime manager or host restart.")
    ],
    [1.45, 5.5]
)

doc.add_heading("16. Suggested development roadmap", 1)
para("These are planning estimates for one developer working steadily. Actual duration depends heavily on the chosen isolation technology, available time, testing depth, and deployment requirements.")
add_table(
    ["Phase", "Deliverable", "Indicative duration"],
    [
        ("0. Design foundation", "Repository structure, manifest schema v1, state machine, trust policy, threat model.", "1–2 weeks"),
        ("1. Core foundation", "Owner setup, database models, registry, dashboard shell, audit events.", "1–2 weeks"),
        ("2. Package intake", "Upload, quarantine, archive validation, manifest validation, package digest.", "2–3 weeks"),
        ("3. Inspection and review", "Deterministic checks, structured reports, AI-assisted findings, owner review workflow.", "2–4 weeks"),
        ("4. Isolated runtime", "Separate runtime execution, permission enforcement, resource limits, gateway and health checks.", "3–6+ weeks"),
        ("5. App lifecycle and publishing", "Install, enable, disable, update, rollback, private/public visibility, visitor directory.", "2–4 weeks"),
        ("6. Hardening and release", "Security tests, deployment docs, backups, migration tests, first stable release.", "3–5 weeks"),
        ("7. Ecosystem expansion", "Package distribution, compatibility policy, developer docs, contribution workflow, optional discovery service.", "Ongoing")
    ],
    [1.35, 4.25, 1.3]
)
para("A realistic first usable release may take roughly 3–6 months. A mature ecosystem with stable packaging, distribution, compatibility, and community workflows can take considerably longer. The security and isolation phase should not be shortened merely to meet a date.")

doc.add_heading("17. First-release acceptance criteria", 1)
for x in [
    "A developer can prepare a package that follows the documented manifest specification.",
    "The owner can upload a package and see clear validation results.",
    "Invalid or unsupported manifests are rejected before installation.",
    "The inspection report distinguishes blocking findings from reviewable findings.",
    "The owner can accept reviewable findings for local use, with a recorded decision.",
    "A locally owner-approved package cannot be published to the official/original ecosystem.",
    "Non-overridable security failures prevent execution.",
    "Applications execute outside the B-Box core process under enforced isolation and resource limits.",
    "The owner can install, start, stop, disable, update, roll back, and remove an application.",
    "The owner can publish an eligible application for visitors without B-Box accounts.",
    "Private applications are not reachable through public routes.",
    "The project includes tests, deployment documentation, backup guidance, and a clear security policy."
]:
    bullet(x)

doc.add_heading("18. Open design decisions", 1)
para("Resolve these deliberately before freezing the first package specification:")
for x in [
    "Which isolation backend will the first release support (for example, containers or another OS-level sandbox)?",
    "Will B-Box initially support only Flask applications that expose a documented factory or a single supported entry-point convention?",
    "Will packages use requirements.txt, a lock file, or both?",
    "Will the official ecosystem be a central package index, a source repository convention, or a later optional service?",
    "What exact checks determine PLATFORM_ELIGIBLE, and who operates that review process?",
    "Will public applications share one domain with path prefixes or use subdomains?",
    "What data persistence model will each application receive?",
    "How will application developers sign packages or publish verifiable release digests?",
    "Which findings are overridable, and which must always block execution?",
    "How will B-Box handle applications that require outbound network access?"
]:
    bullet(x)

doc.add_heading("19. Repository and documentation recommendations", 1)
for x in [
    "README.md — project overview, screenshots, installation, quick start, and supported use cases.",
    "ARCHITECTURE.md — component boundaries, control plane, runtime plane, and request routing.",
    "APPLICATION_SPEC.md — manifest schema, package layout, entry-point contract, and compatibility rules.",
    "SECURITY.md — threat model, supported isolation guarantees, reporting process, and known limitations.",
    "ROADMAP.md — Now, Next, and Future ideas.",
    "CONTRIBUTING.md — development setup, tests, coding standards, and pull-request expectations.",
    "CHANGELOG.md — user-visible changes and migration notes."
]:
    bullet(x)

doc.add_heading("20. Final product principle", 1)
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(6)
p.paragraph_format.space_after = Pt(10)
r = p.add_run("Blue-Box should make it easy to share and host applications, while making trust, permissions, and isolation explicit.")
r.bold = True
r.font.size = Pt(13)
r.font.color.rgb = RGBColor.from_string('17365D')
para("The platform should remain small and dependable at its core. New capabilities should be added through stable interfaces and versioned specifications. The ecosystem can grow over time without making every feature a mandatory part of the core.")

doc.add_heading("Appendix A — Suggested initial technical choices", 1)
add_table(
    ["Area", "Practical starting point"],
    [
        ("Web framework", "Flask for the B-Box control plane."),
        ("Database", "SQLAlchemy with SQLite for local development; PostgreSQL support before broad production use."),
        ("Manifest", "YAML for readability, validated against a versioned JSON Schema after parsing."),
        ("Package format", "ZIP with strict path, size, file-count, and file-type validation."),
        ("Inspection", "Deterministic validation and static checks first; AI-assisted analysis as an additional signal."),
        ("Runtime", "A separate, restricted runtime per application; choose and test the isolation backend before accepting untrusted packages."),
        ("Gateway", "A controlled reverse proxy or gateway that maps public application paths to isolated runtimes."),
        ("Testing", "pytest or unittest; include security and integration tests from the beginning.")
    ],
    [1.45, 5.5]
)

doc.add_heading("Appendix B — Terminology", 1)
add_table(
    ["Term", "Definition"],
    [
        ("B-Box instance", "One independently operated installation of Blue-Box."),
        ("Application package", "A versioned archive submitted for installation."),
        ("Manifest", "Required metadata and requested-capability declaration inside the package."),
        ("Inspection finding", "A recorded issue or observation from validation/security review."),
        ("Owner-approved local", "An owner has accepted eligible findings for use only on their own instance."),
        ("Platform eligible", "A package satisfies the separately defined ecosystem publication requirements."),
        ("Runtime", "The isolated environment in which an installed application executes."),
        ("Public visitor", "A person who accesses a published application without a B-Box account.")
    ],
    [1.65, 5.3]
)

# Set keep-with-next for headings and prevent table rows splitting
for paragraph in doc.paragraphs:
    if paragraph.style.name.startswith('Heading'):
        paragraph.paragraph_format.keep_with_next = True

for table in doc.tables:
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cantSplit = OxmlElement('w:cantSplit')
        trPr.append(cantSplit)

out = Path("/mnt/data/Blue-Box_Project_Blueprint.docx")
doc.save(out)
print(f"Created: {out} ({out.stat().st_size:,} bytes)")
