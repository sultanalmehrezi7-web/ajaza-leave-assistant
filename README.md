# Ajaza: AI-Assisted Leave Management System

CIS 1813 AI Foundations, course project. Scenario: **Leave Management System (Data app)**.
Platform: **Google Sheets + Google Apps Script web app + Google Gemini API**.

## What's in this folder

| File | What it is |
| --- | --- |
| `Code.gs` | Apps Script server: web app, Sheets database, Gmail, Gemini, daily trigger, Sheet menu, setup |
| `Logic.gs` | Business rules: working days, balances, 13 validation rules, AI prompts, workflow, email templates, demo data |
| `Index.html` | The web app interface (all screens) |
| `Ajaza_Preview.html` | Self-contained local preview. Double-click to open it in Chrome and try the whole app without deploying. Data stays in your browser; emails appear in the "Email outbox" tab. |
| `README.md` | This guide |

## Deploy it on Google (about 10 minutes)

1. Go to **sheets.new** and create a new Google Sheet. Name it `Ajaza Leave System`.
2. Open **Extensions → Apps Script**.
3. Open the default `Code.gs` file, delete everything in it and paste the contents of **Code.gs**.
4. Click **+ → Script**, name it `Logic`, and paste **Logic.gs**.
5. Click **+ → HTML**, name it exactly `Index`, and paste **Index.html**.
6. Save. In the function dropdown pick **setupSystem** and click **Run**. Accept the permissions (Sheets, Gmail, external requests, triggers).
   - "Google hasn't verified this app": click **Advanced → Go to project (unsafe)**. This is normal for your own scripts.
7. Go back to the Sheet and refresh it. You will see 8 tabs filled with demo data and a **🌴 Ajaza** menu.
8. In Apps Script: **Deploy → New deployment → ⚙ → Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone** (or "Anyone with Google account")
   - Click **Deploy** and copy the web app URL.
9. Open the URL. Sign in with any demo ID and PIN **1234**.

### Turn on Gemini (AI features)

1. Go to **aistudio.google.com → Get API key → Create API key**.
2. In the Sheet: **🌴 Ajaza → Set Gemini API key**, paste it.
3. **🌴 Ajaza → Test Gemini connection**. You should see "Gemini is working ✅".
4. Without a key, the **AI agent is offline** (its chat is disabled and says so; it never gives pre-written answers). Leave reviews fall back to the rule engine, and the header shows "AI offline".


### Appearance settings

Every user has a **Settings** tab. It lets you change the interface colour (8 presets or any custom colour), the accent colour, the background (light colours, or Night / Midnight for dark mode), the font (7 choices, including Cairo for Arabic) and the text size. Changes apply straight away and are saved on that device. "Reset to default" brings back the original teal theme.

### The AI agent

The **Ask AI** tab (the Leave Assistant, an AI agent) is a real Gemini agent using function calling. For each message, Gemini plans its own steps, calls tools that read live data from the Sheet, reads the results and writes its own answer. It can call up to 8 times per message.

| Tool | What it does |
| --- | --- |
| `get_my_leave_summary`, `list_my_requests` | Reads the signed-in employee's balances and requests |
| `search_policy` | Retrieves matching sections of the Policy sheet (the agent cites them, e.g. [P3]) |
| `list_public_holidays` | Reads the Holidays sheet |
| `check_leave_request` | Runs the same 13 policy rules as the form |
| `suggest_leave_dates` | Searches for up to 3 valid date options that join weekends or holidays and avoid team clashes |
| `draft_leave_request`, `propose_cancellation` | Prepares an action. **Nothing happens until the employee presses Submit / Confirm.** |
| `list_pending_approvals`, `get_team_availability` | Managers and HR only |

Every tool only returns the signed-in user's own data (or their team's, for managers), so the model cannot see other people's private details. Each answer shows which tools were used ("Used 2 tools"), and every conversation is logged in the AILog sheet.
5. If the test says a model was not found, open the **Settings** sheet and set `GEMINI_MODEL` to a model name listed in Google AI Studio.

### Turn on the daily reminder (automation A3)

**🌴 Ajaza → Install daily reminder.** Use **Run reminders now** to demo it straight away.

### Emails during the demo

`setupSystem` puts your own address in **Settings → EMAIL_REDIRECT**, so every email arrives in **your** inbox. The subject shows who it was meant for, e.g. `[Ajaza demo → Omar Al Hammadi] …`. Clear that cell to send real emails.

## Demo accounts (PIN 1234)

| ID | Name | Role | Good for showing |
| --- | --- | --- | --- |
| E03 | Yousef Karim | Employee (Sales) | Smart check, submitting, the AI agent. Has a pending request with a team-coverage flag. |
| E01 | Saeed Al Mazrouei | Employee (Sales) | Sick leave with a document warning |
| E05 | Daniel Mensah | Employee (IT) | Study leave (needs 2 years' service) |
| E04 | Hessa Al Dhaheri | Employee (IT) | New joiner, 12-day entitlement, a rejected request |
| M01 | Omar Al Hammadi | Manager (Sales) | Approvals with AI review, team calendar |
| M02 | Layla Haddad | Manager (IT) | Approvals for IT |
| H01 | Noura Al Ketbi | HR Manager | Reports, AI monitoring, CSV export, approves managers' leave |

Change a PIN with **🌴 Ajaza → Set an employee PIN** (only a SHA-256 hash is stored).

## A 5-minute demo script

1. **Yousef (E03) → New request**: 21 Dec to 26 Feb. Show the errors and the suggested end date (validation R7, R9).
2. Change it to 30 Nov to 4 Dec. Show "5 calendar days = 3 working days" (National Day holidays) and submit. Read out the automation list.
3. **Leave Assistant**: "Plan 3 days of annual leave in December with the longest break". Open "Used 2 tools", then press **Submit request** on the draft card. Then ask "What is Priya's leave balance?" (it has no tool for other people's data).
4. Open your inbox: show the manager's approval email with the AI review box.
5. **Omar (M01) → Approvals**: show the Medium-risk card (team coverage). Try Reject with no comment (blocked), then reject with a reason. Approve the other request.
6. Show the decision email, then the **Requests** and **AuditLog** sheets updating.
7. **Noura (H01) → Reports**: KPIs, charts, AI monitoring, Export CSV.

## Where each rubric item lives

| Rubric item | Where to find it |
| --- | --- |
| D1 Business process + diagram | Report section 2 |
| D2 Screens, navigation, data connection | Report section 3; the Google Sheet |
| D3 Logic / formulas / validation | `Logic.gs` → `checkRequest()` (rules R1–R13), `workingDays()`, `balances()`; report section 4 |
| D4 Automation | `Logic.gs` → `submit()`, `decide()`, `reminders()`; `Code.gs` → `installReminderTrigger()`; report section 5 |
| AI + prompt engineering | `Logic.gs` → `REVIEW_SYSTEM`, `AGENT_SYSTEM`, `reviewRequest()`, `agentTools()`, `agent()` |
| Responsible AI + testing | Report section 6 |

## Troubleshooting

| Problem | Fix |
| --- | --- |
| "Missing sheet …" | Run `setupSystem` again from the Apps Script editor. |
| Web app shows an old version | Deploy → Manage deployments → ✏ → Version: **New version** → Deploy. |
| No emails arrive | Check **Settings → EMAIL_REDIRECT** and your spam folder. Free Gmail accounts can send about 100 script emails a day. |
| "Your session has ended" | Sessions last 6 hours. Sign in again. |
| Gemini errors | Reviews fall back to the rule engine; the agent says it couldn't reach Gemini. Run **Test Gemini connection** to see the exact error. The free tier has per-minute limits, so wait a minute between long demos. |
