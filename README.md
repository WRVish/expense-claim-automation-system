# Expense Claim Automation System

An enterprise-ready, fully automated **Expense Claim Management System** built using native Microsoft 365 standard capabilities. By orchestrating SharePoint Online, Power Automate, OneDrive for Business, and Outlook, this solution removes manual touchpoints from the expense compilation and approval cycle—entirely without premium Power Platform licensing. 

> [!NOTE]
> **Implementation Scope & Flexibility**
> While this architecture is highly flexible and supports alternative ingestion platforms (such as Canvas Power Apps or SPO native forms), **for this demo implementation, we selected the SharePoint Framework (SPFx) Web Part as the submission interface, and Power Automate for claim processing and approval routing.**

---

## 📂 Project Structure

This repository is organized to house the step-by-step guide, system assets, custom SPFx web part app, Power Automate solution folder, and schema details:

```text
expense-claim-automation-system/
├── README.md                           # High-level system overview & database schemas (This file)
├── Step-by-Step-guide.md               # Deep-dive enterprise installation & construction manual
├── expense_claim_webpart/              # Custom SPFx React web part (contains package.json, src, etc.)
│   ├── src/                            # Web part components and logic
│   └── solution/                       # Built .sppkg packages for SharePoint deployment
├── PowerAutomate/                      # Exported Power Automate flow solutions & custom configurations
└── assets/
    ├── images/                         # General design assets, logos, and custom templates
    └── screenshots/                    # Execution flow screenshots and UI captures
```

*   **SPFx Web Part:** Refer to [expense_claim_webpart](./expense_claim_webpart) for the custom React web part.
*   **Power Automate Flow:** Refer to [PowerAutomate](./PowerAutomate) for the automated approval flow files.
*   **Detailed Guide:** Refer to the [Step-by-Step-guide.md](./Step-by-Step-guide.md) to set up and configure the lists and Power Automate flow.
*   **System Assets:** Refer to [assets/images](./assets/images) and [assets/screenshots](./assets/screenshots) for graphics and UI visualizations.

---

## ⚙️ Solution Architecture

The system transitions traditional manual spreadsheets and paper-based approvals into an automated, system-governed pipeline:

```mermaid
graph TD
    A[Employee Submission] -->|Parent Form| B[SharePoint: Expense Claim]
    A -->|Child Receipt Attachments| C[SharePoint: Expense Claim Details]
    B -->|Triggers Flow| D{Routing Evaluator: SubmissionType}
    
    D -->|Online Path| E[Power Automate Approval Action]
    D -->|Offline Path| F[Auto-Approve & Update Status]
    
    E -->|Approved| G[Update parent list status to Approved]
    E -->|Rejected| H[Notify Employee & Update Status]
    
    F --> I[Dynamic HTML Generation Loop]
    G --> I
    
    I -->|Append Child Line Items| J[OneDrive Temporary HTML Caching]
    J -->|Native PDF Conversion| K[SharePoint: Expense Claim Documents Vault]
    K -->|Sync Metadata| L[Outlook: Finance Email Broadcast with PDF]
    L --> M[OneDrive Resource Cleanup - Delete Temp HTML]
```

---

## 🖥️ User Interface (UI) Submission Options

Organizations have complete flexibility to build the user-facing interface to capture claim metadata and line-item details using any of the three patterns below. **For this solution template/demo, Option B (SPFx Web Part) has been fully built and packaged as the claim form.**

The three primary patterns are:

*   **Option A: SharePoint Online (SPO) Native Forms:** Zero-code list forms. Employees submit a parent claim first, then create child rows in the details list, selecting the parent's `ID` from the `ExpenseClaim` lookup field dropdown.
*   **Option B: SharePoint Framework (SPFx) Web Part App:** A custom client-side React component deployed directly on SharePoint. It allows users to build parent and child records in a single interface, writing them to SharePoint via batch REST API requests (linking child rows via the parent's ID).
*   **Option C: Standalone Canvas Power Apps (Recommended):** Custom mobile/tablet application allowing users to capture parent details and dynamically build cost-item rows in memory before committing everything in one transaction via the SharePoint connector.

### Relational Mapping Strategy (Internal ID Linkage)
Because the final structured `ClaimID` (e.g., `EXP-2026-105`) is generated dynamically by Power Automate *after* the claim is saved, the client submission interface cannot write this ID immediately. 

Instead, the system employs a two-phase relational mapping model using SharePoint's auto-generated **Internal ID**:
1. **Creation Phase:** The client form writes the parent record to `Expense Claim` (which automatically generates a unique integer `ID` in SharePoint, e.g., `45`). The child line items are written to `Expense Claim Details`, linking back by setting the parent record in a custom **`ExpenseClaim`** (Lookup) field.
2. **Propagation Phase:** The Power Automate flow triggers on parent creation, generates the custom `ClaimID` string, writes it to the parent, queries all child records where `ExpenseClaimId eq ID`, and updates each child item's `ClaimID` field automatically.

For full details, see the [User Interface Ingestion Options](./Step-by-Step-guide.md#4-user-interface-ui-ingestion-options) section in the guide.

---

## 📊 Database Schema (SharePoint Lists)

The backend consists of four custom SharePoint Lists and one Document Library. The relational database schema is outlined below.

### 1. Expense Claim (Parent List)
Tracks master request properties, current approval states, and total certified expense figures.
*   **List Name:** `Expense Claim`

| Column Display Name | Type | Required? | Options / Choice Values | Description |
| :--- | :--- | :---: | :--- | :--- |
| `Title` | Single Line of Text | **Yes** | — | Brief descriptive name of the claim (e.g., "Client Dinner", "UK Trip"). |
| `ClaimID` | Single Line of Text | No | — | Unique tracking code (e.g., `EXP-2026-104`) generated dynamically by Power Automate. **Leave blank during submission**; the flow updates this field later. |
| `EmployeeName` | Person or Group | **Yes** | — | The employee requesting the reimbursement. |
| `EmployeeEmail` | Single Line of Text | No | — | Populated dynamically by the flow using the employee's profile. |
| `SubmissionType` | Choice | **Yes** | `Online`, `Offline` | Determines whether the claim undergoes management reviews. |
| `ClaimStatus` | Choice | **Yes** | `Submitted`, `Pending Approval`, `Approved`, `Rejected`, `Completed` | The current operational state of the claim. |
| `TotalAmount` | Currency | **Yes** | Min: `0.00` | The total dollar value requested for reimbursement. |
| `SubmissionDate` | Date & Time | **Yes** | Default: Today | The date the claim record was submitted. |
| `PDFLink` | Hyperlink | No | — | Link referencing the completed PDF file in the SharePoint vault. |
| `ApprovalDate` | Date & Time | No | — | Timestamp recording when managerial approval was granted. |

---

### 2. Expense Claim Details (Child List)
Houses transactional itemized sub-records linked to the parent claim.
*   **List Name:** `Expense Claim Details`

| Column Display Name | Type | Required? | Options / Choice Values | Description |
| :--- | :--- | :---: | :--- | :--- |
| `Title` | Single Line of Text | **Yes** | — | Name of the expense item (e.g., "Uber to Airport", "Hotel Room"). |
| `ExpenseClaim` | Lookup | **Yes** | — | **Relational Link Key:** Manually created Lookup column pointing to the `Expense Claim` list, showing the `ID` column. Used to link child items to the master claim during submission. |
| `ClaimID` | Single Line of Text | No | — | Unique tracking code replicated from parent. **Leave blank during submission**; Power Automate will look up child items via `ExpenseClaimId` and update this field later. |
| `ExpenseDate` | Date & Time | **Yes** | — | The calendar date of the individual transaction. |
| `Category` | Choice | **Yes** | `Travel`, `Food`, `Accommodation`, `Transport`, `Medical`, `Office Supplies`, `Other` | The accounting grouping category. |
| `Description` | Multi-line Text | No | — | Business justification and details for the item. |
| `Amount` | Currency | **Yes** | Min: `0.00` | Cost of the transaction item. |

> [!IMPORTANT]
> **Manual Lookup Column Creation Required:**
> Because SharePoint does not support creating Lookup columns directly during a CSV import, the column `ExpenseClaim` is **excluded** from the [Expense Claim Details.csv](./assets/Expense%20Claim%20Details.csv) file. 
> After importing the CSV file to create the `Expense Claim Details` list, you must manually add a **Lookup** column named **`ExpenseClaim`** pointing to the **`Expense Claim`** list with the display field set to **`ID`**. Make sure it is marked as **Required**.

---

### 3. Admin Options (Global Configuration)
Houses environmental and branding parameters, decoupling configuration variables from the core automation code.
*   **List Name:** `Admin Options`

| Column Display Name | Type | Required? | Description |
| :--- | :--- | :---: | :--- |
| `Title` | Single Line of Text | **Yes** | Key identifier (must match `Primary Global Environment Configuration`). |
| `CompanyName` | Single Line of Text | **Yes** | The corporate entity name printed on the PDF header. |
| `CompanyAddress` | Multi-line Text | **Yes** | Corporate office/billing address rendered on the PDF statement. |
| `LogoURL` | Hyperlink | No | URL hosting the corporate logo to dynamically embed in the PDF. |
| `FinanceEmail` | Single Line of Text | **Yes** | The target accounting shared mailbox receiving the final approved payouts. |
| `FooterText` | Multi-line Text | No | Standard legal and audit footnotes appended to the bottom of the PDF. |

---

### 4. Flow Error Logs (Exceptions Log)
Serves as an automated platform diagnostics table to record cloud flow execution faults.
*   **List Name:** `Flow Error Logs`

| Column Display Name | Type | Required? | Description |
| :--- | :--- | :---: | :--- |
| `Title` | Single Line of Text | **Yes** | Classification of the exception (e.g., "Mailing Error", "PDF Conversion Fail"). |
| `FlowName` | Single Line of Text | **Yes** | The identity of the failing workflow (`ExpenseClaim-PDFGeneration`). |
| `ClaimID` | Single Line of Text | No | The target `ClaimID` associated with the execution error. |
| `ErrorMessage` | Multi-line Text | **Yes** | The detailed exception string returned by the Power Automate runtime environment. |
| `Timestamp` | Date & Time | **Yes** | The exact date/time the exception occurred. |

---

### 5. Expense Claim Documents (Target Document Library)
A controlled SharePoint Document Library storing finalized, publication-grade PDF claims.
*   **Library Name:** `Expense Claim Documents`
*   **Subfolder Hierarchy:** `GeneratedPDF/` (Create a folder inside the library with this name to segregate PDF outputs).

---

## 🛠️ Environment Prerequisites

To deploy this workflow, your corporate tenant environment must satisfy the following parameters:

*   **Licenses Required:** Standard Microsoft 365 Plan containing **SharePoint Online**, **Power Automate (Standard)**, **OneDrive for Business**, and **Outlook for Office 365**.
*   **User Roles:** `Site Owner` or `Full Control` privileges on the SharePoint Portal to set up schemas, custom columns, and document structures.
*   **Target Workspace Topology:**
    *   **DEV:** Development workspace for initial workflow creation and list provisioning.
    *   **TEST:** Test staging region for user acceptance tests (UAT).
    *   **PROD:** Live production region for business use.

---

## 🚀 Getting Started

1.  **SharePoint Setup:** Build the four lists and one library using the exact names, field types, and parameters listed in the schemas above.
2.  **Configuration:** Create a single record in the `Admin Options` list with your corporate metadata and accounting email addresses.
3.  **Flow Implementation:** Follow the step-by-step assembly instructions in [Step-by-Step-guide.md](./Step-by-Step-guide.md) to build the Power Automate pipeline, configure approval matrices, implement the HTML template layout, and set up error-handling scopes.

---

By **Vishnuprasad WR** · 🌐 [wrvishnu.com](https://www.wrvishnu.com)
