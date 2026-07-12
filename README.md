# Employee Onboarding Performer

## Overview

`EmployeeOnboarding_Performer` is a UiPath REFramework-based automation that processes employee onboarding records from an Orchestrator queue.

The performer:

1. Retrieves employee data from the `New Hires` queue.
2. Processes High-priority employees.
3. Submits employee details on the RPA Challenge website.
4. Generates and downloads a QR code for each successfully processed employee.
5. Maintains an in-memory onboarding report.
6. Creates an Excel report at the end of execution.
7. Compresses the `QRCodes` folder.
8. Sends a Gmail notification with the Excel report and QR-code ZIP attached.
9. Skips report, ZIP, and email generation when no employee was processed in the current run.

## Technology

- UiPath Studio 2026
- Project type: Windows
- Framework: Robotic Enterprise Framework (REFramework)
- Expression language: Visual Basic
- Orchestrator queues and assets
- Gmail through UiPath Integration Service
- Excel and ZIP activities

## Project Entry Point

```text
Main.xaml
```

The project runs through the standard REFramework states:

```text
Initialization
→ Get Transaction Data
→ Process Transaction
→ Set Transaction Status
→ End Process
```

## Process Flow

### Initialization

During initialization, the robot:

- Loads settings, constants, and assets from `Data\Config.xlsx`.
- Prepares output folders.
- Creates the global `dt_ProcessedOnboarding` DataTable.
- Initializes the report columns:
  - Employee ID
  - Name
  - Salary
  - QR Code Path

### Transaction retrieval

`Framework/GetTransactionData.xaml` retrieves the next queue transaction from the configured Orchestrator queue.

High-priority transactions are returned before Normal and Low transactions by Orchestrator. `ValidateEmployeeData.xaml` confirms that the current item is eligible for High-priority processing.

### Employee processing

For each eligible employee, `Framework/Process.xaml` runs:

```text
ReadEmployeeQueueData.xaml
→ ValidateEmployeeData.xaml
→ ParseEmployeeName.xaml
→ EnterEmployeeDetails.xaml
→ GenerateQRCode.xaml
→ AppendSuccessfulEmployee.xaml
```

### End Process

At the end of execution, the robot first checks whether at least one employee was successfully processed in the current run:

```vb
dt_ProcessedOnboarding IsNot Nothing AndAlso
dt_ProcessedOnboarding.Rows.Count > 0
```

When the condition is `True`, the robot:

- Retrieves Normal-priority queue items.
- Retrieves Low-priority queue items .
- Calculates the Normal and Low item count.
- Retrieves all queue items when a total source count is required.
- Creates a fresh Excel report.
- Compresses the current `QRCodes` folder.
- Sends the completion email with the current-run attachments.

When the condition is `False`, the robot:

- skips report creation
- skips ZIP creation
- skips email sending
- logs:

```text
No employee transactions were processed. Report and email generation skipped.
```

This prevents previous-run reports or ZIP files from being attached when the current queue contains no eligible transaction.

## Queue Configuration

### Queue name

```text
New Hires
```

The queue name is read from:

```text
Config("OrchestratorQueueName")
```

### Orchestrator folder

```text
Employee_Onboarding
```

The folder is read from:

```text
Config("OrchestratorQueueFolder")
```

### Required queue-item data

Each queue item should contain the following values:

| Field | Expected type | Example |
|---|---:|---|
| `id` | String or number | `1` |
| `employee_name` | String | `Test` |
| `employee_salary` | Number | `320800` |
| `employee_age` | Number | `61` |

The queue reference should be unique where possible.

### Priority rule

| Salary | Queue priority |
|---:|---|
| Greater than 300,000 | High |
| 100,000 to 300,000 | Normal |
| Below 100,000 | Low |

## Required Orchestrator Assets

Create these assets in the Orchestrator folder used by the process:

| Asset | Suggested value |
|---|---|
| `ApplicationTimeoutSeconds` | `30` |
| `CompanyName` | `MegaCorp Inc.` |
| `DownloadTimeoutSeconds` | `60` |
| `EmployeeRole` | `Senior Analyst` |
| `OutputFolder` | `C:\RPA\EmployeeOnboarding\Output` |
| `QRCode_URL` | `https://www.the-qrcode-generator.com/` |
| `ReportRecipient` | Recipient email address |
| `RPAChallenge_URL` | `https://rpachallenge.com/` |

`ReportRecipient` must contain the real recipient address. It is passed to the Gmail activity as:

```vb
New String() {in_ReportRecipient}
```

## Gmail Connection

The final workflow uses a Gmail connection through UiPath Integration Service.

Before running:

1. Open UiPath Automation Cloud.
2. Go to **Integration Service → Connections**.
3. Create or repair the Gmail connection.
4. Authorize permission to send email.
5. Select that connection in the Gmail `Send Email` activity.

A `Forbidden` or `insufficient authentication scopes` error means the Gmail connection must be reauthenticated with send permission.

## Queue Counts Used in the Email

Create these variables in End Process:

| Variable | Type |
|---|---|
| `normalItems` | Collection of `UiPath.Core.QueueItem` |
| `lowItems` | Collection of `UiPath.Core.QueueItem` |
| `int_NormalLowCount` | `Int32` |

Configure Normal queue retrieval:

```text
Queue Name = Config("OrchestratorQueueName").ToString()
Priority = Normal
State = New
Result = normalItems
```

Configure Low queue retrieval:

```text
Queue Name = Config("OrchestratorQueueName").ToString()
Priority = Low
State = New
Result = lowItems
```

Calculate:

```vb
int_NormalLowCount =
If(normalItems Is Nothing, 0, normalItems.Count()) +
If(lowItems Is Nothing, 0, lowItems.Count())
```

Pass to the final workflow:

```vb
in_NormalLowCount = int_NormalLowCount
```

`Get Queue Items` is used here only for reporting counts. It is not used to reserve or process transactions.

## Output Structure

The configured output folder contains:

```text
Output
├── Reports
│   └── Onboarding_Report_yyyyMMdd.xlsx
├── QRCodes
│   ├── 1_temp.png
│   └── 6_Br_Willson.png
└── QRCodes_yyyyMMdd.zip
```

The Excel workbook contains the sheet:

```text
Processed_Onboarding
```

with the columns:

| Employee ID | Name | Salary | QR Code Path |
|---|---|---:|---|

## No-Transaction and Previous-Run File Protection

The End Process state must not call `FinalizeReportAndSendEmail.xaml` when the current run has processed zero employees.

Use this `If` condition before the final workflow:

```vb
dt_ProcessedOnboarding IsNot Nothing AndAlso
dt_ProcessedOnboarding.Rows.Count > 0
```

### Then branch

Place these activities inside `Then`:

```text
Get Queue Items - Normal
Get Queue Items - Low
Calculate int_NormalLowCount
Invoke FinalizeReportAndSendEmail.xaml
```

### Else branch

Add a `Log Message`:

```text
No employee transactions were processed. Report and email generation skipped.
```

Inside `FinalizeReportAndSendEmail.xaml`, delete same-date report and ZIP files before creating new ones:

```vb
System.IO.File.Exists(str_ReportPath)
```

```vb
System.IO.File.Exists(str_ZipPath)
```

Before the Gmail activity, validate that both current-run attachments exist:

```vb
System.IO.File.Exists(str_ReportPath) AndAlso
System.IO.File.Exists(str_ZipPath)
```

If either file is missing, throw:

```vb
New ApplicationException(
    "Current-run report or QR ZIP was not generated. Email has not been sent."
)
```

This ensures that a zero-transaction execution cannot send an email with stale attachments.

## Email Notification

### Subject

```text
Daily Onboarding Process Report - yyyy-MM-dd
```

### Body

```text
The daily onboarding process has been completed.
All Employees Processed: [Count]
High Priority Employees Processed: [Count]
Normal and Low Employees in Queue: [Count]
```

### Attachments

- `Onboarding_Report_yyyyMMdd.xlsx`
- `QRCodes_yyyyMMdd.zip`

## Main Workflow Inventory

### Framework

| Workflow | Purpose |
|---|---|
| `Main.xaml` | Controls the REFramework state machine |
| `Framework/InitAllSettings.xaml` | Loads Config values and Orchestrator assets |
| `Framework/InitAllApplications.xaml` | Initializes required applications |
| `Framework/GetTransactionData.xaml` | Retrieves the next queue transaction |
| `Framework/Process.xaml` | Coordinates employee processing |
| `Framework/SetTransactionStatus.xaml` | Sets Success, Business Exception, or Application Exception |
| `Framework/RetryCurrentTransaction.xaml` | Applies REFramework retry logic |
| `Framework/CloseAllApplications.xaml` | Performs application cleanup |
| `Framework/KillAllProcesses.xaml` | Terminates configured processes when required |
| `Framework/TakeScreenshot.xaml` | Captures exception screenshots |

### Business workflows

| Workflow | Purpose |
|---|---|
| `Workflows/Initialization/PrepareFolders.xaml` | Creates required output folders |
| `Workflows/Initialization/InitializeReportTable.xaml` | Initializes the report DataTable |
| `Workflows/Employee/ReadEmployeeQueueData.xaml` | Reads values from the queue item |
| `Workflows/Employee/ValidateEmployeeData.xaml` | Validates mandatory data and priority |
| `Workflows/Employee/ParseEmployeeName.xaml` | Derives first name, last name, and email |
| `Workflows/RPAChallenge/EnterEmployeeDetails.xaml` | Completes and submits the onboarding form |
| `Workflows/QRCode/GenerateQRCode.xaml` | Generates, downloads, and stores a QR image |
| `Workflows/Reporting/AppendSuccessfulEmployee.xaml` | Adds a successful employee to the report DataTable |
| `Workflows/Reporting/FinalizeReportAndSendEmail.xaml` | Creates the report and ZIP and sends Gmail |

## Report DataTable

The global variable is:

```vb
dt_ProcessedOnboarding
```

It is initialized in `InitAllSettings.xaml` through:

```text
InitializeReportTable.xaml
out_ProcessedOnboarding
    → GlobalVariablesNamespace.GlobalVariables.dt_ProcessedOnboarding
```

Successful employees are appended through:

```text
AppendSuccessfulEmployee.xaml
io_ProcessedOnboarding
    → dt_ProcessedOnboarding
```

The same DataTable is passed to the final report workflow:

```text
FinalizeReportAndSendEmail.xaml
in_ProcessedOnboarding
    → dt_ProcessedOnboarding
```

## Configuration File

Configuration is stored in:

```text
Data\Config.xlsx
```

Important keys include:

```text
OrchestratorQueueName
OrchestratorQueueFolder
MaxRetryNumber
MaxConsecutiveSystemExceptions
RetryNumberGetTransactionItem
RetryNumberSetTransactionStatus
ShouldMarkJobAsFaulted
```

## Dependencies

The current project contains these package dependencies:

```text
UiPath.Excel.Activities 3.6.0-preview
UiPath.GSuite.Activities 3.10.10
UiPath.Mail.Activities 2.10.10
UiPath.System.Activities 26.6.1
UiPath.Testing.Activities 25.10.2
UiPath.UIAutomation.Activities 26.10.0
```

For a production deployment, prefer stable package versions rather than preview versions after validating compatibility in Studio.

## Running the Project

1. Open the project folder in UiPath Studio.
2. Restore all dependencies.
3. Confirm the project is connected to the correct Orchestrator tenant and folder.
4. Confirm the `New Hires` queue exists.
5. Create all required Orchestrator assets.
6. Confirm the Gmail connection is authorized.
7. Verify `OutputFolder` exists or can be created by the robot account.
8. Run `Main.xaml`.

## Validation Checklist

Before execution, confirm:

- The queue and folder names exactly match Orchestrator.
- Queue items contain all required fields.
- The RPA Challenge URL and QR-code URL are accessible.
- Browser extensions are enabled.
- The robot account can write to `OutputFolder`.
- The Gmail connection has send permission.
- `ReportRecipient` contains a valid email address.
- The global report DataTable is initialized.
- Excel and ZIP files are created before the email activity runs.
- No email is sent when `dt_ProcessedOnboarding.Rows.Count = 0`.
- Previous-run report and ZIP files are not reused as current-run attachments.
- Normal and Low counts are retrieved using queue state `New`.

## Exception Handling

- Missing or invalid business data is raised as a `BusinessRuleException`.
- Application, website, download, or file-operation failures are handled as system exceptions.
- REFramework sets queue transaction status through `SetTransactionStatus.xaml`.
- Screenshots can be stored in the configured exception screenshot folder.
- QR download logic uses retry and validation before the result is added to the report.

## Important Queue Behaviour

The standard `Get Transaction Item` activity processes High-priority items before Normal and Low items, but it does not permanently filter out lower-priority transactions. After all High-priority items are finished, a Normal or Low item can be retrieved.

If Normal and Low items must remain untouched in `New` status, use an architecture that acquires only High-priority transactions, such as a dedicated High-priority queue 

## Test Data Example

```text
Employee ID: 1
Employee Name: Tiger Nixon
Salary: 320800
Age: 61
Priority: High
```

Expected generated values:

```text
First Name: Tiger
Last Name: Nixon
Email: Tiger.Nixon@corp.net
Company: MegaCorp Inc.
Role: Senior Analyst
Phone: 1
Address: 320800
QR text: ID: 1 - Name: Tiger Nixon
QR file: 1_Tiger_Nixon.png
```

## Maintainer Notes

- Avoid creating local variables with the same name as global variables.
- Use the same `dt_ProcessedOnboarding` instance throughout the run.
- Do not hardcode the report recipient; use the `ReportRecipient` asset.
- Ensure attachment paths exist before sending the email.
- Keep file activities outside the retry condition once download readiness is confirmed.
- Keep the final report invocation inside the `Rows.Count > 0` condition.
- Delete or overwrite same-date report and ZIP files before creating current-run files.
