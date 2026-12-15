# TSG Outreach

Tool covering the full Market Research outreach process: get a contact list from a property report (the standard PDF layout, or any other report read with AI) or from a person's own Pipedrive account, review and finalize the list, generate one Outlook draft per contact — then come back later to work the replies. What is read about each property is kept as a team record for the stages that follow.

## Pages

Everything is served from the one `src/index.html` file; the pages are hash routes over it, so links can be bookmarked and shared.

| Route | Page | Contains |
|---|---|---|
| `/` | **Home** | The heading and the menu; nothing else |
| `/#/generate` | **Generate Emails** | Steps 1–5 (contact list → review → template → subject → generate) and the draft list |
| `/#/review` | **Review Emails** | The response report: check a project's replies, open them one at a time, set a status per property, add what they say to the Property Report, mark them completed; under it, **Follow-ups**: where each landlord stands and the follow-up each one is due. Two square buttons over it open **Saved projects** and **New project from my mailbox** as boxes over the page. `/#/followup`, the page's earlier address, still opens it |
| `/#/reports` | **Property Reports** | What is on file for each property of the chosen project (the Property Report), under a **Shared with Team** card once the project has been shared |
| `/#/share` | **Share** | The two ways to pass on one project or several: **Update Monday.com** and **Share with Team** |
| `/#/share/<project>/<share>` | **Team View** | What a colleague shared with the team: the properties, the reviewer's three choices and Team Comments, Save Draft, the Excel report, Finished Making Selections. Reached from the link in the share email; not in the menu. See *Share with Team* below |
| `/tutorial.html` | **Tutorial** | An interactive practice copy of one whole outreach, opened from **Tutorial** in the menu. See *Tutorial* below |
| `/guide.html` | **Written guide** | The screenshot how-to (linked from the Tutorial) |

There is no side menu. The TSG logo is top left with the tagline opposite, and under the heading of every page (the Tutorial included) one row of links is the menu: Home, the four pages, and Tutorial, with Errors beside it for an admin. Each link is as wide as its label (the row does not fill the page) and says what the page is for when pointed at. The row stays at the top of the screen while the page scrolls, and the current page is marked with an orange underline. The home page is the heading and the menu. On Generate Emails a row of bookmarks sits under the menu (**Get your contact list**, **Choose email template**, **Choose subject line**, **Generate**) and moves the page to that card. Every page uses the width of the screen (up to 1920px); on a phone the row shrinks to icons with short labels, and the burger menu is still there. One project is carried between Review Emails, Property Reports and Share: the project chosen on one is the project chosen on the others. "Sign in" appears on every tool page; "Reset all" only on Generate Emails, where the saved contact list lives.

## Tutorial

`src/tutorial.html` is a simulation, one file with its script inline. It uses invented sample data and **calls nothing**: no sign-in, no API route, no mailbox, no board. The only things it stores are the theme preference the tool already keeps. It carries the tool's menu, so it reads as a page of the tool.

Nine chapters, each with a few things to try and a short "How it works". A chapter has its own link (`/tutorial.html#read`), and "Start this chapter again" puts its sample back.

| # | Chapter (`#id`) | What it shows |
|---|---|---|
| 1 | Import a list (`import`) | The four sources: the three report and list options with a sample report, where pointing at a field lights the words it came from and a second page shows a blank Primary Leasing Company staying blank; and Connect to Pipedrive on a sample account, with the people who are left out marked |
| 2 | Review & Monday (`review`) | The editable review table with its orange flags, the sync to a (simulated) Monday.com board, and finalize |
| 3 | Send from Outlook (`send`) | Template, subject options, one draft per email address, and a draft opened in a (simulated) Outlook window |
| 4 | Check for replies (`replies`) | Saved projects, Check for replies, notes, Mark completed, and what New project from my mailbox does |
| 5 | Read a reply (`read`) | Read with AI on a reply about three buildings: a card per property, the words behind every value, a hand-corrected value left unticked, a value not assigned to a property |
| 6 | Records & Monday (`update`) | The property record before and after the reply, then Process replies & update Monday on the board (a board is optional) |
| 7 | Share with the team (`share`) | The Share with Team form with its signature and column choice, the Team View with Affirmatives filled from the reply, the three choices and Team Comments, Save Draft, the choices landing on the (simulated) Monday.com board, and Finished Making Selections |
| 8 | Connections (`connections`) | What goes out to and comes in from Outlook, the mailbox (replies in, the two share emails out), Monday.com, Pipedrive (read only), the reader, Claude, TSG storage and the Market Survey tool |
| 9 | What is read (`fields`) | Per source (standard PDF, any report with AI, Excel list, Pipedrive contacts, reply email, attached flyer): the fields and the rules |

**Keep it true.** The Tutorial describes behaviour that lives in `index.html` and `api/`. When that behaviour changes (a column written to Monday, a rule of the reader, a status message), change the chapter that shows it in the same commit. The field list in chapter 9 (`FIELD_CATS`) mirrors `api/src/shared/fields.js`, and the browser checks fail when the two differ.

## Workflow (Generate Emails)

1. **Get your contact list** — four sources:
   - **Extract from a PDF report** (default) — upload a CoStar-style property PDF and the expected property count. The parser pulls Property Address, Property Name, Leasing Company, First Name, Last Name, Contact Email, City, State, and Zip — one contact per property, taken **only from the Primary Leasing Company section**. If that section is blank or absent, the contact fields stay blank and the review table flags them for manual entry (no fallback to Property Manager or True Owner).
   - **Read any report with AI** — for a report in any other layout: a PDF, a scan or photo, an Excel workbook or a CSV. The same nine columns land in the same review table; everything else the report says about a property (size, rate, building facts, other contacts) is kept with the row, not shown, and saved with the project. See *Reading any report with AI* below. When the PDF extractor finds nothing, or its count is off, it offers to hand the same file to this reader.
   - **Upload an Excel file (.xlsx)** — for lists you already have. Needs email, first name, and property address columns (city optional); column names are matched loosely.
   - **Connect to Pipedrive** — the people the signed-in person owns in their own Pipedrive account (first name, last name, company, email). A list of people, not properties, so steps 2 to 5 drop what is about addresses. See *Connect to Pipedrive* below.
2. **Review & finalize contacts** (PDF and AI paths) — editable table of everything extracted. "Add a property" appends a blank row. Missing first names and emails are highlighted; type corrections directly into any cell. "Finalize & load contacts" feeds the list straight into the generator — no file download or re-upload. Rows without an email are left out (with a count). "Download Excel file" exports the table *as edited*; "Start over" clears everything.
3. **Choose an email template** — saved templates picked from two dropdowns: **Industry** (Office, Office-Medical, Retail, Retail-Medical, Retail-Restaurant, Industrial) or **Client** (15 client templates from the TSG Client Email Templates doc), each with fill-in fields; or an uploaded .docx, or pasted text. `NAME` and `ADDRESS` placeholders are replaced per contact (legacy `ADDRESS(ES)` also accepted).
4. **Choose a subject line** — the contact's property addresses, the same addresses behind a label you type (e.g. `Dallas - 123 Elm St. | 456 Lake Rd.` — a prefix, not a filter), or one custom subject used on every draft.
   For a Pipedrive list: step 2 shows four columns (first name, last name, company, email) and no Monday sync; step 3 offers the uploaded .docx and the pasted text, with `NAME` and `COMPANY` replaced per contact; step 4 takes one subject line for every draft.
5. **Generate** — one draft per unique email address. "Open draft" launches the default mail client (Outlook) via `mailto:`; "Copy body" is the fallback for clients that truncate long `mailto:` bodies. Before generating, step 5 also sets out (for a property list; a Pipedrive list has neither):
   - **What to collect from each landlord** — read from the email itself: the bullet list under the line that asks for it ("please reply with the following information:"; a list under "requirements" is the client's, not something asked), or, in an email that asks in a sentence, the things that sentence names ("can you confirm rate & expenses and send flyer & floorplan"). An indented sub-bullet joins its item; "anything else" items are dropped. Each item is tied to the property fields that answer it (Rental rate → Rate, NNN estimate → NNN Est., Floor plan → Floor Plan; an item tied to none is kept in Comments). The rental rate, the size of the space and the expenses are **Priority**: always confirmed, however little a landlord says, and added (marked "Added: always confirmed") when the email does not ask for them. Items can be changed, removed, added and made Priority; once the list is changed, a change to the email no longer rebuilds it (a note says so) until **Read the list from the email again**. Saved with the project as `checklistJson`; it is what the follow-ups ask each landlord for (see *Follow-ups*).
   - **Anonymous outreach** (a tick box under the project name) — for a client that does not want its name given. Ticking it asks for the **names to keep out** (the client's business name, brands, abbreviations; filled in from the survey's client). Generate then checks the email and the subject for each of them, and for the survey's client and its template's client, as whole words in any case: when one is there it stops, says which name and on which line, and generates nothing. Saved with the project as `anonymousJson` (`{ names }`); the project shows **Anonymous** in Saved projects, Review Emails says so with the names, a landlord's question in Follow-ups carries a reminder, and every follow-up is checked for the names when it is drafted (a draft that names one is replaced by the standard wording) and again before it is sent (it is not sent, and the reason is shown). A regenerate keeps the setting unless the box is unticked.
   - **Survey for this outreach** (optional) — the client template from the Market Survey tool (listed by name, with a search box; listed without a click for someone signed in, otherwise from a button that signs in), the survey title and client (suggested from the template, never over what was typed), the market, the size requirement (suggested from the template's SF fields) and the brokers (the Market Survey tool's Team Directory, with the person signed in ticked; typed names when there is no directory). Saved with the project as `surveyJson`. When the Market Survey tool is not connected (`SURVEY_STORAGE_CONNECTION_STRING` not set), the template list is not shown and the rest is still saved.

A finalized list is saved in the browser's local storage, so refreshing or returning to the page restores it automatically (with the finalize timestamp shown). Generated drafts survive a reload the same way: the drafts, their green "✓ Sent" badges, and the current project are restored, so a half-finished send session resumes where it left off — and a regenerate after a reload updates the same saved project instead of creating a duplicate. "Start over" (or "Reset all") clears both.

## Privacy

- **Extract from a PDF report**, the Excel option, templates and draft generation run in the browser; those files are not uploaded.
- **Read any report with AI** sends the chosen file to this tool's API, which passes it to TSG's own Azure services (Document Intelligence to read the pages, Azure OpenAI to pick out the fields). The file is read and not stored.
- **Generating with a project name** saves the send (contact emails, subject lines) and one record per property to TSG's Azure Table Storage. These records are the team's: any signed-in TSG user can read and correct them.
- **Connect to Pipedrive** reads the signed-in person's own contacts through their own approval; nobody reads Pipedrive through someone else's. The contacts go to that person's browser and are not stored by the API. What is stored is the connection itself (Pipedrive's tokens), encrypted, per person, until they click Disconnect.
- Mailbox access stays with the signed-in person: replies are read in their browser with their own Microsoft sign-in.
- **Share with Team** sends its two emails (the share, and the notice that a reviewer has finished) from the signed-in person's own mailbox, in their browser, with their own Microsoft sign-in. The API never sends mail and holds no mail credential. A share stores who it went to, the subject, the message and the columns chosen; the reviewer's choices and comments are kept on the property records. Sharing also keeps **a copy of the latest reply email for each property** (its text, sender, subject and date; no attachments), read from the sharer's mailbox in their browser, so the reviewer can open it in the Team View. This is the only place the tool stores the text of an email. Only TSG addresses can be shared with, and the Team View needs the TSG sign-in.
- **Files kept with a property** (a broker's flyer from a reply, or a file attached by hand) are stored in a private container of TSG's own storage account. They are handed out only through this tool's API, to signed-in TSG users, and always as a download.
- **New project from my mailbox** searches the signed-in person's mailbox in their browser, by the addresses on the property list (and, to narrow it, a folder, dates and words). Nothing is read with AI in that step. Saving keeps the sender's address and name and the subject of each ticked email with the project; the emails themselves are not stored.
- The finalized list (with the details kept on each row) also lives in that browser's local storage until "Start over" or "Reset all".

## Sign-in

Every API route except `/api/config` and the page's error report (`POST /api/errors`, see Error tracking) needs a signed-in TSG Microsoft account. The page signs in with MSAL (the same app registration as the response report) and sends the Microsoft **ID token** in an `X-TSG-Auth` header — Static Web Apps keeps `Authorization` for itself. The API (`api/src/shared/auth.js`) verifies the token's signature against the tenant's published keys and checks audience (`ENTRA_CLIENT_ID`), tenant (`ENTRA_TENANT_ID`), issuer and expiry; anything else gets `401` with `code: "signin"`. Optional `ALLOWED_EMAIL_DOMAINS` (comma-separated) narrows it further.

The sign-in library (MSAL Browser 2.35.0) is the site's own file, `src/assets/vendor/msal-browser.min.js`, not a download from Microsoft's library address, which Microsoft has retired for new versions and which some networks do not reach. When the **Sign in** button cannot sign the person in, the reason is shown under the page heading on whichever page they are on: the browser blocked the Microsoft pop-up window, the window was closed, the library did not load, or the site could not be reached.

For users: the sign-in window opens the first time something needs it (Generate with a project name, Read with AI, Sync to Monday.com, Review Emails) and is remembered on that computer afterwards. Drafts still generate without it; only the save is skipped, with a notice. A project's owner is the signed-in person, set on the server.

## Error tracking

Every error a person runs into is kept and emailed, so problems are seen without anyone having to report them.

- **What is tracked**: every message shown in the error style on any page (wherever in the page it is written), every failed sign-in (with Microsoft's own words), every script error, every call to the API that got no proper answer, and every request the API itself failed on (status 500 and up), with what went wrong underneath and the reference the person was shown. Warnings and confirmations are not errors, a sign-in window the person closed themselves is not one, and a message written on a page that is not on screen is not one.
- **What is kept**: the error text, when, who (the signed-in email, or "not signed in"), which page and which part of it, the browser, and the detail. Nothing the person typed, uploaded or received, and not the address of their computer. One failure is one entry: a failed call and the message it causes are listed together, and a server failure is listed once, by the server.
- **The Errors list** (`#/errors`): the same error is one entry with a count, first and last time, and who met it; **Details** shows each time it happened; **Clear** takes one off the list, **Clear all** empties it. The link and the list are only for the people named in `ADMIN_EMAILS`.
- **Email**: the first time an error happens it is emailed to the people in `ADMIN_EMAILS`, as it happens; a repeat of the same error is emailed again at most once an hour (`ERROR_MAIL_AGAIN_MINUTES`), and at most 20 emails go out in an hour whatever arrives (`ERROR_MAILS_PER_HOUR`). Two reports are the same error when they differ only in reference codes, trace ids and times. An error cleared from the list is new again if it comes back.
- **Limits**: a report is a few thousand characters at most, and one person (or one address, when signed out) is taken 40 times an hour (`ERROR_REPORTS_PER_HOUR`). `POST /api/errors` is the one route besides `/api/config` that needs no sign-in, because a failed sign-in is one of the errors.
- **Where**: the `OutreachErrors` table in the same storage account. Without storage nothing is kept; without the mail settings errors are kept and listed, and nobody is emailed (the list says so).

API routes: `POST /api/errors` (the page's report), `GET /api/errors/access` (may this person open the list), and for `ADMIN_EMAILS` only: `GET /api/errors`, `GET /api/errors/{id}`, `DELETE /api/errors/{id}`, `DELETE /api/errors`. Code: `api/src/shared/errorlog.js`, `api/src/shared/mail.js`, `api/src/functions/errors.js`, and `track` in `api/src/shared/http.js`; on the page, the "Error tracking" block at the top of the script.

## Reading any report with AI

The reader is the Market Survey tool's, copied file for file so both tools read a report the same way (`api/src/shared/chunker.js`, `docintel.js`, `openai.js`, `mapping.js`, `sheet.js`, `costar.js`, `xlsx.js` — keep them identical to `cremarket/api/src/shared/`). What is specific to Outreach is in `extractmap.js` (what to ask for and how a row is shaped) and `fields.js` (the field list).

- **Documents** (PDF, JPG, PNG, TIFF, BMP, HEIF): `POST /api/extract/start` hands the file to Document Intelligence → the page polls `GET /api/extract/result/{opId}` → the text comes back in sections → `POST /api/extract/map` once per section returns the properties in it. Each call stays inside the 45-second API limit. Per property the model returns the nine columns and a list of `{key, value}` details; the contact is the **leasing contact only**, never the property manager or owner — same rule as the PDF extractor.
- **Spreadsheets** (.xlsx, .xlsm, .csv): `POST /api/extract/sheet`. The header row is found wherever it sits; columns are matched by rule, then refined by the model when it is set up; rows are copied as written (no value is generated). A CoStar export is recognised and read by the Market Survey tool's fixed CoStar rules. Columns that match no field are kept under their own titles.
- **Limits**: 20 MB per file, 150 pages per file, 600 pages per person per day (`MAX_UPLOAD_MB`, `MAX_PAGES_PER_FILE`, `DAILY_PAGE_LIMIT_PER_USER`), 500 properties per project.
- Without the reader settings (below), the option says it is not set up for documents; spreadsheets with ordinary column titles are still read by rule, and everything else works as before.

## Connect to Pipedrive

For emailing a person's own Pipedrive contacts instead of the brokers on a property report. The option is the fourth in step 1.

- **Connecting** is Pipedrive's standard approval (OAuth 2.0), once per person. "Connect to Pipedrive" opens Pipedrive's window; after the approval Pipedrive returns to `/pipedrive-callback.html`, which hands the one-time code to the page that opened it, and `POST /api/pipedrive/connect` exchanges it (with the app's secret) for tokens. The page only accepts the answer to the window it opened itself. On later visits the option shows the connected account straight away.
- **Load my contacts** reads every person the connected account **owns**, 500 at a time (`GET /api/pipedrive/people?cursor=`), with each person's primary email and organization name. Left out, with counts shown: people without an email address, people whose marketing status in Pipedrive is *unsubscribed*, and a repeated email address. Up to 5,000 contacts in one list.
- **What follows** is the same five steps for a list of people: no property columns, no property templates, no Monday sync, `NAME` and `COMPANY` in the template, one subject line. Generating with a project name saves the send as usual (contact emails and subject), so Project Follow-Up finds the replies; **no property records are made**.
- **Disconnect** deletes the stored tokens and asks Pipedrive to cancel them. If the approval is withdrawn in Pipedrive instead, the next load says to connect again.
- **What is stored**: one row per person in the `OutreachPipedrive` table: the tokens, encrypted with a key made from the app's secret, and the name of the Pipedrive account. Tokens never reach the browser. Nothing is written to Pipedrive; the app only reads.
- Without the two settings below, the option says Pipedrive is not set up and nothing else changes.

API routes (all need sign-in): `GET /api/pipedrive/status`, `POST /api/pipedrive/connect` (`{ code, redirectUri }`), `GET /api/pipedrive/people`, `POST /api/pipedrive/disconnect`. `/api/config` carries `features.pipedrive` and the app's public client id.

**Not yet tried against the real Pipedrive.** The checks run against a stand-in written from Pipedrive's published API (OAuth at `oauth.pipedrive.com`, `GET /api/v1/users/me`, `GET /api/v2/persons?owner_id=`, `GET /api/v2/organizations?ids=`). After the first deploy with the settings in place, connect one account and load its contacts once to confirm.

## Property records

Generating with a project name also saves one record per property (rows without an email included — they are still properties of the project) to the `OutreachProperties` table: PartitionKey = project id, RowKey = property id.

| Part | Holds |
|---|---|
| `row` | the nine columns Outreach shows: `address` (street), `propertyName`, `leasingCompany`, `firstName`, `lastName`, `email`, `city`, `state`, `zip` |
| `data` | everything else read for the property, under the **Market Survey tool's field keys** (`sf`, `rate`, `expenses`, `ltype`, `yearbuilt`, `brokerphone`, `owner`, `propmanager`, …; the list is `api/src/shared/fields.js`) |
| `extra` | spreadsheet columns that matched no field, under their own titles |
| `meta` | per value changed after the import: `{ src: 'edit' \| 'reply', by, at }`; a value from a reply also carries `from` (the sender) and `date` |
| `source` | `{ kind, file, page, by, at }` — kind is `layout`, `ai-document`, `ai-sheet`, `costar-sheet`, `excel`, `manual` or `reply` (a property added from a broker's reply) |
| `status` | `affirmative`, `possible`, `non-affirmative` or empty — chosen by the person on a reply (the reader only suggests one) or set by hand in the Property Report |
| `broker` | what a reviewer chose in the Team View: `{ affirmatives, brokerChoice, eliminationReason, comment, by, at }`. Kept when the list is sent again, and a property carrying one is not removed |
| `files` | what is kept with the property: `[{ id, name, type, size, hash, src: 'reply' \| 'upload', by, at, from?, date? }]`. The bytes are fetched by id (see Files below) |

Records are handed out with `values` as well: `data` plus `name`, `address` (in full), `brokerco`, `brokername`, `brokeremail` written from the row — so a reader that knows the Market Survey field keys needs nothing else. **This layout is the contract for the Market Survey tool to read from; add to it, do not rename what is there.**

Sending the list again (a regenerate) matches records by id, then by street + zip, and **never overwrites a value corrected by hand or collected from a reply**; a property carrying such a value, added from a reply, or holding a file, is not removed either. Deleting a project deletes its records and their files.

**The Property Report** (the **Property Reports** page, `#/reports`; also **Property Report** on a saved project and **Open the Property Report** under the reply list) lists the chosen project's records with search. The page says how a property gets there: it was on the list when the drafts were generated (or typed into New project from my mailbox), **Add to Property Report** was pressed on a reply, or it was added by hand on a reply with **Add a property**. Opening one shows the nine columns and the stored details by category; typing over a value saves it when the field is left, marks it as edited with who and when, and "Add a detail" adds a field the report did not have. Two people saving the same property at the same moment get a notice instead of one silently undoing the other.

API routes: `GET` / `PUT /api/projects/{id}/properties`, `POST /api/projects/{id}/properties` (add only: properties not on file yet; nothing replaced or removed), `PATCH /api/projects/{id}/properties/{pid}` (`{ row?, data?, status? }`).

### Files

A property record can hold files: a flyer a broker attached to a reply, or anything attached by hand.

- **From a reply, read with AI**: each of the reply's attachments is offered under each property as "Keep *name* with this property", with a **listed as** box beside it. A flyer is ticked for the property its text names, and so is a file whose own name carries the property's street; with one property in the reply, every attachment is ticked; otherwise the person ticks. "Save to property records" stores the ticked files with the values. Nothing is stored before that click.
- **From a reply, when it is processed**: "Process replies & update Monday" and "Mark replies completed" keep each reply's attachments with the properties the reply is about, so a flyer and a floor plan are with the property, in the Team View and ready for the Market Survey tool, without a further step. A file whose name carries one property's street goes to that property alone; otherwise it goes to each property of the reply, up to four (beyond that it is named in the status line and left for Read with AI or the Property Report). A reply that was saved with Read with AI is left as its ticks decided. The same file is never stored twice.
- **A file's name in the lists ("listed as")**: Flyer, Floor Plan, Site Plan, Brochure, Fact Sheet, Photo, or anything typed (60 characters). It is suggested from the file's own name ("…floorplan.pdf" is listed as Floor Plan), can be set where the file is kept from a reply, and changed at any time in the Property Report. The Broker View shows a file under this name, the Excel report as "name: file", and the Market Survey tool links the file under it in the property's Files field, so a flyer and a floor plan arrive as "Flyer" and "Floor Plan". A file with no name given goes by its file name.
- **By hand**: Property Reports → a property → Files → "Attach a file". The same list shows every kept file with its size and where it came from (whose reply and when, or who attached it), a download on its name, its "listed as" box, and Remove (asks first).
- **Limits**: PDFs, images, Word, Excel, PowerPoint, CSV and text files; 20 MB a file (the reader's own limit for a report); 10 files a property. The type is taken from the file's name against a fixed list and the bytes are checked against it; HTML, SVG and anything a browser would run are refused. The same file sent twice is stored once.
- **Where**: Blob Storage, container `outreach-files` (override with `FILES_CONTAINER`) in the account behind `STORAGE_CONNECTION_STRING`, created on first use, under `{projectId}/{propertyId}/{fileId}`. The container is private; there are no public links.
- On a Monday.com board, attachments still go to the item's File column as well.

API routes: `POST /api/projects/{id}/properties/{pid}/files` (raw bytes; name in `x-file-name`; `?from=&date=` for a file that came with a reply, `?label=` for what it is listed as) → `{ ok, file, files, already }`; `GET …/files/{fid}` (the file, as a download); `PATCH …/files/{fid}` (`{ label }`); `DELETE …/files/{fid}`.

### Hand-off to the Market Survey tool

A survey takes these records, so that a report or a flyer is never attached twice: in the Market Survey tool, Import from Reports → **Pull from Outreach** lists every outreach project (whoever ran it), shows each property with its status and what it would bring, and brings the chosen ones into the survey with their values and flyer.

The Market Survey tool reads this tool's storage directly and read-only (its `OUTREACH_STORAGE_CONNECTION_STRING`, the same account as `STORAGE_CONNECTION_STRING` here). Nothing here calls it, and it writes nothing here. It depends on this layout, **which must not change**:

| Where | What it reads |
|---|---|
| table `OutreachProjects` | PartitionKey `project`, RowKey the project's id; `name`, `owner`, `createdAt`, `propertyCount`, `collected`; `surveyJson` (the survey chosen at Generate: its client template's `owner` and `id` are the template's in the Market Survey tool's own storage) and `checklistJson` (what to collect from each landlord), each empty when none. The emails and subjects in the same row are not read |
| table `OutreachProperties` | PartitionKey the project's id, RowKey the property's id; `rowJson` (the nine columns, under the names above), `dataJson` (the Market Survey field keys), `status`, `filesJson` (`id`, `name`, `type`, `size`, and `label` when the file was given a name), `order` |
| container `outreach-files` | `{projectId}/{propertyId}/{fileId}`: the bytes of a file a record lists |

- `status` decides where a property goes in a survey: `affirmative` and `possible` to the comparison, `non-affirmative` to Not Meeting Requirements, empty left for the researcher. A Monday.com board's statuses can be laid over them there.
- A survey copies a property's flyer (a PDF, or else a JPG, PNG or WebP) into its own files; other kinds of file stay here.
- `PROJECTS_TABLE`, `PROPERTIES_TABLE` or `FILES_CONTAINER`, if ever set here, have to be matched by `OUTREACH_PROJECTS_TABLE`, `OUTREACH_PROPERTIES_TABLE` and `OUTREACH_FILES_CONTAINER` there.
- `tests/api-test.js` ends with "the layout the Market Survey tool reads", which fails if a stored name changes.

## Projects (saved sends)

Adding a **project name** in step 5 before generating saves the send — contact emails, subject lines, and date — to Azure Table Storage via the managed Functions API. Clicking "Open draft" marks that contact as opened.

**Saved projects** is a square button at the top of Review Emails that opens the list in a box over the page (a native `<dialog>`; Escape, the × or a click outside closes it). The list loads itself the first time one of the three project pages is opened, and shows the **5 most recent** projects with a **View all** toggle for the rest. The search box filters the full list by project name, owner, or saved date; results stay capped at 5 until "View all" is clicked. Each row has **Check replies** (closes the box and lists the project's replies in the response report), **Property Report** (opens Property Reports on it), **Share** (opens the Share page on it, once the project has properties on file; neither option is chosen for you), and **Delete** (click once to arm, again to confirm). Each button says what it does when pointed at. The project pickers on the three pages always list every project, searched or not.

Regenerating drafts does **not** create a second project: as long as the project name is unchanged, a re-generate updates the project saved earlier (drafts, subjects, and count are replaced; contacts that already opened a draft keep that status) — including after a page reload, since the current project travels with the restored drafts. Changing the project name starts a new project, and anything left over can be removed with Delete.

API routes: `GET /api/projects` (optionally `?owner=email`; each project also carries `survey` (its title, market, client and template name, or `null`) and `checklistCount`), `GET /api/projects/{id}` (with `checklist` and `survey`), `POST /api/projects`, `PUT /api/projects/{id}` (replace on regenerate; `checklist` and `survey` are kept when left out), `PATCH /api/projects/{id}` (incremental: `openedEmails`, `addCompleted`/`removeCompleted`, `completedAt` (`{ key: time of the reply }`), `notes`, `addThreads`, `checklist`, `survey` (`null` clears it), `followups` (see *Follow-ups*), `anonymous` (`{ names }`, or `null` for not anonymous)), `DELETE /api/projects/{id}`. `GET /api/projects/{id}` also returns `followups`, the follow-up log. `GET /api/survey/options` lists the Market Survey tool's client templates and Team Directory (`{ connected, templates, people }`).

What a project collects (`api/src/shared/plan.js`): `checklist` is up to 40 items `{ text, keys, high }` (`keys`: up to 6 of the field keys in `fields.js`; `high`: Priority); `survey` is `{ template: { owner, id, name, client, title, industry } | null, title, market, client, size, brokers: [{ name, title, phone, email }] }`. Both are cleaned on the way in: unknown keys and fields are dropped, text is trimmed and capped.

### New project from my mailbox

For outreach that was **not sent from this tool** (emails written in Outlook). "New project from my mailbox" on the Saved projects card opens a card that turns a set of emails into a project. **No AI is used here**: the step matches dates, words and addresses, and costs nothing to run.

1. **The property list**: the addresses the outreach was about. They can be pasted straight from a spreadsheet (cells arrive with a tab between columns; the street, city, state and zip are found by the headings when there are any, otherwise by what each cell looks like, and each row becomes a line `street, city, ST zip`), typed one per line, or read from a file with **Upload a list** (Excel, CSV or text; the first sheet with an address column). A Property Name column is kept with its address. Under it, to narrow the search only: an Outlook folder, dates, and words (comma-separated; any one is enough). No date is required.
2. **Search my mailbox** runs in the browser against the signed-in mailbox (Microsoft Graph). With a list or words, the mailbox is asked for each address and each word with Graph's `$search`, **whenever the email was received**: an address is asked for by its street number and the first word of the street's name as a phrase (`"5700 Granite"`, so "Pkwy" and "Parkway" are both found; a direction both ways, `"100 N Central" OR "100 North Central"`), three look-ups at a time, up to 200 emails each (the card names an address that had more). Dates, when given, are applied to what was found. With no list and no words, every email received in the date range is listed, as before (up to 1,000 looked through), and with nothing at all the card asks for the list. An email is listed when the mailbox found it for an address or a word, and says which addresses it mentions ("5700 Granite Parkway, Suite 300" counts for "5700 Granite Pkwy"). The person's own sent mail and drafts are left out. Emails are grouped into **threads** (one per sender and subject, `RE:`/`FW:` ignored).
3. **Tick what belongs**, then save: as a new project, or added to a project collected earlier. Nothing is saved before that click.

What is stored: the project with one entry per ticked thread (sender address, sender name, subject) and `collect: { since, until, folder, words }`; the list as property records (`source.kind` = `manual`). `since` is the date given, or, when none was, the day of the earliest ticked email. **The emails themselves are not stored** (the one exception is the copy kept for the Broker View when a project is shared, see Share with Broker). A project holds up to 100 threads.

From there a collected project uses the same response report as any other. "Check for replies" looks from `collect.since` (not from the day the project was saved) and lists the project's threads only, including anything that arrives in them later; each email is matched to the properties on file that it mentions. Because the search runs in the mailbox of whoever is signed in, a colleague opening the project sees its Property Report but finds the emails only if they are in their own mailbox.

With **Read with AI**: where the project has no list of its own, every property found in a reply starts ticked ("Not on file yet"); where it has one, a property outside it waits for a tick as usual. A property created from a reply with no property of the sender on file takes the sender as its contact.

API: `POST /api/projects` with `collect` and the threads as `drafts`; `PATCH /api/projects/{id}` with `{ addThreads, since? }` (collected projects only; a thread already there is not doubled, an earlier `since` moves the start date back); `POST /api/projects/{id}/properties` adds properties not on file yet and never replaces or removes one.

## Response report

On the Review Emails page: pick a saved project, sign in with a work Microsoft account, and "Check for replies" pulls that project's replies from the signed-in mailbox ("Check replies" on a saved project does the same in one click).

**The layout.** Each reply is one folded line: who, the subject, the date, and a chip per status. A **Replies** list beside the report names them by subject; clicking a subject opens that reply and folds the others, and **Open all / Fold all** does the whole list. An open reply shows its four buttons in one row, each with a line under it saying what it does, then the **whole email** (`Email message`, the text as it sits in the mailbox, including the thread quoted under it), the property cards, and the note. **What each button does**, over the list, says the same in one place.

**Checking what the reader found.** Each attachment held with a reply is a link: a PDF opens over the page in a preview, a picture is shown, and any other kind of file is offered as a download (`previewAttachment`; made from the bytes the page already holds, through a `blob:` address the site's policy allows). Each preview also has **Open in a new tab** and **Download**. **Open this email in Outlook** opens the email itself (with its formatting and every attachment, including one not held here, which is named with the same link). The web addresses in the email text, and a link the reader put on a property card (a flyer on a listing site: **Open link**), open in a new tab. Where Outlook wrapped a link in Safe Links, the link from the page goes through Safe Links too, though the address shown is the one the sender wrote (`safeLinkMap`).

| Button | What it does | What it does not do |
|---|---|---|
| **Read with AI** | Reads the whole thread (the latest email and the earlier ones quoted under it) and its attached flyers, and fills in a card per property. What the asking side wrote is not taken as the answer | Saves nothing |
| **Add a property** | Adds a blank card to the reply, to fill in by hand. The page moves to the new card, outlines it, puts the cursor in it and says a card was added | Saves nothing until Add to Property Report |
| **Add to Property Report** | Saves the ticked values, the status and the ticked files to the project's Property Report | Does not mark the reply completed |
| **Mark completed** | Marks the reply done on the project and folds it; a completed reply is left out of the next Monday.com update | Saves nothing to the Property Report, removes nothing |

**Status and the completion rate.** A property's status (**Affirmative**, **Possible**, **Non-affirmative**) starts at **No status**. Read with AI only suggests one, with the words behind it, and **Use …** takes the suggestion; nothing is pre-selected. On a property that is on file the status is saved as it is set (`PATCH …/properties/{pid}` with `{ status }`, recorded as a hand correction); on a property being added it is saved with Add to Property Report. The **Completion** bar over the list is the share of replies whose every property has a status, with the number marked completed and a count per status.

**Finished reviewing?** The foot of the report offers **Update Monday.com** and **Share with Team** (both open the Share page on this project) and **Open the Property Report**.

**How the mailbox is searched.** In the browser, with Microsoft Graph and the person's own sign-in; no AI. The mailbox is listed from the project's date **without the text of the emails** (sender, subject and date only; up to 3,000 emails, 12 pages of 250). When there is more mail than that, the project's contacts are asked for by address, so an older reply is still found; only when that cannot be done (more than 120 contacts, or the mailbox refuses) does the page warn that an older reply may be missing. The text is then fetched for the project's own replies alone.

**Where AI is used, and where it is not.**

| Step | AI | Cost |
|---|---|---|
| New project from my mailbox | none | none |
| Check for replies | none | none |
| Read with AI / Read all with AI | Document Intelligence per attached flyer, one Azure OpenAI call per reply | per reply, when the button is pressed |
| Follow-ups: Run today's check | the replies not read yet are read as above; one Azure OpenAI call per follow-up drafted | per landlord due, when the button is pressed |
| Mark replies completed (no board) | none | none |
| Process replies & update Monday | Claude, for Square footage and Flyer Link, **only for replies that were not read and saved** with Read with AI | per unread reply |

A reply is never read twice by default: a reply already read keeps what was saved, and Read all with AI skips it.

Each reply row has:

- **A note box** — type availability, rate, terms, anything; notes save automatically as you type (with a "Saved ✓" indicator) **onto the project record**, so they're still there when the report is reopened later or on another machine. When a board is updated, these notes are what goes to its **Notes** column; a reply with no note sends the broker's own message there instead (the reply without the thread quoted under it). The box is only ever filled for you in one case: when a reply's notes are saved with Read with AI and the box is empty (see below).
- **Mark completed** — also saved on the project record, so completed replies stay marked across sessions. Processed replies are auto-marked. A reply folds when it is marked completed. "Mark all completed" does the whole list at once, and "Hide completed replies" takes finished rows out of the list and out of the subjects.
- **A later reply is pending again.** A reply is known by its sender and subject, so a second email in the same thread takes the place of the first. The project keeps the time of the reply that was completed (`completedAt`); when Check for replies finds a later one, the row is pending again and marked **New reply since completed**, so the new information reaches the board. A thread completed before this was recorded has no time on file: use **Mark pending** on it once.

**Monday.com is optional**, and it is on the **Share** page (`#/share`), not under the reply list. Choosing **Update Monday.com** there shows how many replies are pending and offers **Do not update Monday.com**, **Update an existing board** and **Create a new board**. The choice is remembered on that computer (`localStorage`, `tsg-outreach-resp-target`); until one is made it is "Update an existing board", as before. With **Do not update Monday.com** the button reads **Mark replies completed**: the pending replies are marked completed on the project, nothing is sent anywhere, and the Excel report is built from what the page holds. Where `MONDAY_API_TOKEN` is not set or Monday.com cannot be reached, that is the only choice offered and the hint says why. Notes, and what is added to the Property Report, are kept with the project in every case. Opening the Monday.com step for a project whose mailbox has not been read in this session reads it first and says how many replies were found; the button is pressed again to go on, so nothing is processed unseen.

"Process replies & update Monday" sends each pending reply to the board: your note in Notes (or, with no note, the broker's message), Square footage and Flyer Link extracted from the reply by Claude (best-effort — if `ANTHROPIC_API_KEY` isn't configured, the run still completes and those two columns are left blank), Email Status "*Email Received", the Email Received Date, Elimination Reason "Pending", attachments uploaded to the item's File column. Data Status and Affirmatives are left for manual review.

- **The email message** is posted on the item's **updates**: who it is from, when it was received, the subject, the broker's message and the names of the attachments. A reply is posted once; processing it again adds nothing. If Monday.com refuses the update, the columns are still written and the status line says which address has no message.
- **Add to or replace existing data?** Before anything is written to an existing board, the board is read (`POST /api/respond/check`, which changes nothing). Where a row already holds something different in **Notes**, **Square footage** or **Flyer Link**, the page lists each one, what the board holds beside what the reply brings, and asks:
  - **Add to existing data** keeps what is there and puts the reply's value with it. Notes: the new note under the earlier ones, with the reply's date before it ("12/09/2026: …"). Square footage: beside the earlier size ("5,000 SF; 7,200 SF"). Flyer Link: both links where the column is text; a link column holds one link, so it takes the new one and the earlier link is kept in Notes ("Earlier flyer link: …"). Nothing is added twice. When Notes is full (2,000 characters), the oldest text gives way; the emails themselves are all on the item's updates.
  - **Replace existing data** writes the reply's value over what is there.
  - **Keep what is there, fill blanks only** leaves those columns as they are.
  - **Cancel** changes nothing.

  In every case the Email Status, the received date, the email on the item's updates and new attachments are added. A reply that was not read with AI is listed as "read when it is processed", since its Square footage and Flyer Link are not known until then. When nothing on the board would change, there is no question. The status line then says on how many rows data was added, replaced or kept. The rules are in `api/src/shared/boardmerge.js`.
- **Finding the row.** A row is the item named for the address, or the same street written another way ("123 Elm Street" for "123 Elm St."), when only one item is that. Every page of the board is read, so a row far down a long board is updated and not added a second time.
- **Elimination Reason** is set to "Pending" only while the row has none; a reason chosen since is not put back. A file already in the File column under the same name is not uploaded again.

Replies upload in **batches** — at most 4 replies, or roughly 20 MB of request body, per request. A single POST carrying every pending reply and its attachments overran both the Static Web Apps request-body limit (~28 MB, answered with a plain-text 413 page) and the managed API's 45-second timeout, which the page could only report as `Unexpected token 'T', "The page w"... is not valid JSON`. Each batch is now marked completed as soon as it lands, so when a later batch fails the status line says how many replies already went up and clicking the button again continues with the rest instead of re-uploading them. **Attachment limits.** A reply's attachments are held by the page to be read with AI and kept with their property: up to **20 MB each**, the first 3 of a reply, about 20 MB a reply in all (`ATTACH_MAX`, `ATTACH_PER_REPLY`, `ATTACH_HOLD_B64` in `index.html`; `MAX_BYTES` in `api/src/shared/files.js`). One left out stays in the mailbox and is listed on the reply as "Not read here, kept in Outlook" with the reason and its size. The **Monday board takes less**: a reply sends it about 13 MB of files, in order (`RESP_ATTACH_B64_BUDGET` on the page, `MAX_FILE_BYTES` in `respond.js`), because they travel inside the update request and that has to stay under the hosting limit. A held attachment beyond that is still read and kept with its property; it is named on the item's update and in the result line as not added to the board's Files column.

### Reading a reply with AI

Each reply row has **Read with AI**, and the toolbar has **Read all with AI**, which reads every reply that is not completed and not read yet (two at a time; a reply the reader was too busy for is tried once more). It is an added step; a reply that is not read this way is processed exactly as before.

- **What is read**: the reply's text and its attached flyers (PDFs and images, through the same document reader as step 1; other attachments are named as not read).
- **The whole thread is read.** A reply is the newest message with the earlier ones quoted under it, and the answer is not always in the newest: a colleague forwards a landlord's reply with nothing typed above it, a broker passes the question to the landlord, one person gives the size and another the rate. So every message is read, and a fact counts wherever someone on the **answering side** states it; when two messages disagree, the newer one stands. What the **asking side** wrote (TSG: the inquiry, "looking for 5,000-8,000 SF") is never a fact about a property. Who is on which side is worked out by the API, not left to the model (`threadOf` in `api/src/shared/replymap.js`): each message's writer is taken from its "From:" lines (or "On … wrote:"), and is asking-side when the address is in the domain the person signs in from or one of `ALLOWED_EMAIL_DOMAINS`; a writer named without an address is placed by a name seen elsewhere in the thread; the oldest message, when its writer cannot be told, is taken as the inquiry. The model is given that list, and the answer is checked against it: a value, status or note whose source words are only in the asking side's quoted messages is dropped, and a size is no longer accepted on the strength of a figure that appears only there. The newest message is exempt, since a colleague passing a reply on may say what the landlord told them.
- **The email text is tidied before it is read or shown**: Outlook's link-protection addresses are put back as the links that were written and picture markers (`[cid:…]`) are dropped, which leaves room for the thread; up to 24,000 characters are read (`tidyMailText`, `MAIL_TEXT_MAX`, `MAX_BODY`).
- **On the Monday board**, the Notes and the update carry the broker's words. When the newest message is a colleague's forward, that is the newest message from anyone else (`answerOf`).
- **One entry per property.** A reply about three buildings gives three cards, each with its own values (suites and size, rate, term, dates, flyer link, building facts) and a suggested status (Affirmative / Possible / Non-affirmative), which the person takes or not. Several suites at one property stay one property, a line per suite.
- **Nothing is guessed.** A value the reply does not tie to a property ("the rate is $28" in a reply about two buildings) is listed apart as *Not assigned to a property*. Every value shows the words it was taken from; if those words are not found in the email, the value is marked to check and left unticked.
- **Rate and NNN.** A rate is its dollar amount and its lease type: `$32.00 + NNN`, `$28.50 FS`, `$24.00 + MG` (the form `normalizeRate` writes, shared with the Market Survey tool). The unit is dropped ("PSF", "/SF/yr", "per square foot"). When the reply gives the lease type apart from the figure, or quotes NNN or operating expenses on top of the rate, the type is added to the rate; nothing is added when the reply does not say. The NNN estimate and the other dollar fields are the amount alone: `$7.55`, not "$7.55/SF in OPEX"; a range reads `$60.00-$70.00` (`normalizeAmount`). A figure that says more ("$5.00 over a 2025 base year") is kept as written.
- **Monthly figures.** The $/SF/Yr fields (Rate, NNN Est., Electric, Utilities) have no monthly form, so a figure quoted per month is worked out (`perSfYear` in `replymap.js`). The reader is told that "$29.50 NNN" and "$29.50 + NNN" are a rate with its lease type, that "NNN is about $1,700 per month" is an expenses figure, and to hand a monthly figure over with its period, not converted. Then: a figure **per SF per month** is multiplied by 12 ("$2.50 per SF per month NNN" → `$30.00 + NNN`); a **monthly total** is multiplied by 12 and divided by the size, when the reply or the record gives exactly one size ("NNN is about $1,700 per month" on 2,366 SF → `$8.62`). The card shows the sum under the value ("Worked out from a monthly figure: $1,700.00 per month × 12 ÷ 2,366 SF = $8.62 per SF per year. Check it before you add it.") and a note line keeps the monthly figure. With no size, or several suites, the monthly figure is kept as written and says why. A monthly "NNN" figure that works out to the rate itself (within 3%) is the rent said again: it is not kept as an estimate, and a note records it.
- **Notes.** Besides the fields, each property gets short notes: one plain statement of fact per line, for the property details no field holds, from the reply **and from its attached flyers** (the condition a space is delivered in, build-out, a restriction, who decides, what happens next). A note never repeats a value that is in a field, in the same words or reworded: a line whose every figure is already held by a field, with nothing else of substance, is dropped (`restatesAField`). A note never says that something was attached, and is left out when the words it rests on are not found in the email (the card says how many were). Confirmed notes are kept in the record's `notes` field ("Comments"); a later reply adds its notes under the earlier ones and repeats none. On save they are also copied to the reply's note for the Monday Notes column, but only when that note is empty.
- **A property the broker added** (not on the project's list) is flagged and created only when ticked. It takes the leasing contact of the property the reply was about. "123 Elm Street, Suite 400" and "123 Elm St." are treated as the same property; "100 Flamingo Rd" and "100 Stemmons Fwy" are not.
- **By hand.** **Add a property**, one button on every reply, puts a card on the reply for a property on file or a new one (the address is required; a card added by mistake has **Remove**). **Add a detail**, on every card, offers the fields the card does not show yet. Both work without Read with AI, and both go through the same Save. They are how a value listed as *Not assigned to a property* is placed, and how a reply that matched no property gets one.
- **Confirm, then save.** New and changed values are ticked; a value that would replace a hand correction is not, and says who corrected it. "Add to Property Report" writes the ticked values, each marked with whose reply it came from, its date, and who saved it. Reading a later reply shows only what changed.
- **Attachments can be kept with a property** — see Files under Property records.
- **Size on offer.** A flyer often states its size as "total available" or "largest contiguous" and never as a plain "SF". The reader is asked for the size on offer under any of those wordings, and when a property comes back with a direct-available or largest-contiguous figure and no size, that figure is also kept as the size (`sizeOnOffer`), so Square footage reaches Monday.com and the Market Survey tool. More of each attachment's text is read (20,000 characters a file, 48,000 a reply), so a figure on a flyer's later pages is not cut off.
- **Monday.com**, when a board is chosen, receives the same columns as before. For a reply that was read and saved, Claude is not called again; Square footage and Flyer Link are written per address (each row its own), and a confirmed added property gets its own row.
- Reading an email does not store it. Needs the `AZURE_OPENAI_*` settings (and `DOCINTEL_*` for attachments); without them the buttons are not shown.

API routes: `POST /api/projects/{id}/replies/read` (reads, stores nothing), `POST /api/projects/{id}/replies/apply` (stores what was confirmed). `/api/respond` accepts an optional per-reply `fields: { address: { squareFootage, flyerLink } }` and an optional `existing` (`'add'`: put with what is there; `'keep'`: fill blanks only; left out: replace); it answers with `messages` (emails posted to updates) and, per row, `added` / `replaced` / `kept` (the columns). `POST /api/respond/check` takes the same replies without their attachments and answers `{ matched, new, conflicts: [{ address, item, column, current, incoming, unread? }] }`.

### Board columns and permissions

Columns are **only created on boards this tool creates**. Updating an existing board never alters its structure, because `create_column` requires board-owner rights: a board whose edit permission is set to "owners" rejected that call with **"User unauthorized to perform action"**, and since it ran before the first row, the entire run aborted and nothing was written. Boards cloned from the "Market Research Emails Board Template" hit this on every run — their file column is titled "Flyer Attachment" rather than "File", so it never matched the schema by title and the tool tried to add a "File" column each time.

Schema columns are matched by title first (aliases included), then by column type, so "Flyer Attachment" maps to the schema's file column. A column the board genuinely doesn't have is left unmapped and its value skipped rather than created. Values follow the column's real type as well: "Flyer Link" is a link column on boards this tool creates and a plain text column on the template-cloned boards, and each is written in the shape it expects.

Board *sharing* is a visibility setting and is unrelated to any of this — making a board shareable does not grant edit rights. What the `MONDAY_API_TOKEN` user does still need is permission to **add and update items** on the target board; without it, individual rows fail even though no structural change is attempted.

## Follow-ups

Under the response report, once **Check for replies** has run, the **Follow-ups** card lists every landlord the project emailed (one per email thread: the address and subject the draft went to) with where they stand. Nothing is sent without a person pressing **Send**.

**What it works from.**

- The landlord's latest reply, found by Check for replies, and what reading it with AI found it does besides giving information (`reply` from `POST …/replies/read`, see below).
- The emails sent to them: the signed-in person's **Sent Items** since the project's date (Microsoft Graph, `Mail.Read`, the same sign-in as the replies), matched by recipient and subject. A follow-up sent from Outlook counts too.
- The project's **follow-up log** (`followupsJson` on the `OutreachProjects` row): what was sent from here, a call, Done, and what the latest reply was found to do when it was read, so a later visit does not read it again.
- What the email asked for (`checklistJson`, step 5) against what is on file for each property and what the latest reply gave. With no list, the rate, size and expenses.

**Where a landlord stands**, in this order (`fuStateOf` on the page):

| Shown as | When | What happens |
|---|---|---|
| **Done** / **Spoke by phone** | Marked by a person | No more follow-ups. Both can be undone |
| **Passed to …** | The reply hands it to someone else | No draft; their words are shown |
| **Reply not read yet** | A reply not read with AI | Run today's check reads it |
| **Asked a question** / **Asked you to call** | In the latest reply, and not answered in the thread since | No draft. Their words are shown, with **Open in Outlook**. Follow-ups start again once someone has replied in the thread; that reply does not count as a follow-up |
| **Not available** | Every property Non-affirmative (on file, or as the reader found it when nothing is on file) | No more follow-ups |
| **Everything is in** | Nothing on the list is missing for any property | No more follow-ups |
| **Call** | Two follow-ups sent since their last reply (or since the first email), with no answer | No third email. Shows the phone number from the reply or on file (broker, owner or property manager) |
| **Follow-up 1 due** / **Follow-up 2 due** | They replied with something missing (due that day), or the first business day after the last email has come | Run today's check drafts it |
| **Next follow-up Dec 16** | Otherwise | Waiting |

Business days skip weekends and New Year's Day, Memorial Day, Independence Day, Labor Day, Thanksgiving and the day after, and Christmas Day (a holiday on a weekend is kept on the Friday or Monday). Nothing is due on a day the office is closed. An automatic reply (out of office) does not count as a reply.

**What a follow-up asks for** (`api/src/shared/followup.js`). Each item on the list is tied to field keys; the rate, size and expenses must each be there, and an item tied to other fields needs any one of them. A size counts from any of the size fields, the rate from the rate or the sale price, and the expenses from the expenses or the NNN estimate. Full service includes the expenses; on a modified gross rate the question is what the rate includes (utilities, janitorial) instead. A kept file listed as Flyer or Floor Plan answers those items. An item tied to no field (typed in step 5) counts as asked once the landlord has replied at all. Follow-up 1 asks for everything missing; follow-up 2 only for the rate, size and expenses when any of those is missing.

**The draft.** One Azure OpenAI call per landlord, written in the team's own tone: short, casual and professional, the broker greeted by first name, the questions asked directly, the address named when the thread is about more than one property. To a landlord who has not replied, it gives the reason first ("We'd like to include your property at 9 Oak St in our client survey and need to confirm the property details."), then asks; with more to ask than the rate, size and expenses it points to the first email for the rest ("Could you send over the details from my email below, mainly the rate, square footage and expenses?"). Never "just checking in". Never: the client's name, the budget, any requirement beyond what the first email said, or an answer to the landlord's question. The draft is checked before it is shown: a sign-off the model added is taken off (the tool adds "Thank you," and the signature), and a draft that is empty, too long, mentions a budget or names the client (the survey's client, its template's, or a name an anonymous outreach keeps out) is replaced by the standard wording, with the reason shown. The standard wording is also used when the AI is not set up. `FOLLOWUP_EXAMPLES` (optional, see setup) gives the model the team's own follow-ups to copy the tone of.

**Sending.** From the signed-in person's mailbox (`Mail.Send`), as a reply in the thread: **reply all** to the landlord's latest email, or, when they have not replied, a reply to the last email sent to them, to the same people and copies. The text as edited, then "Thank you," and the same signature as the tool's other emails. **Send all drafted** sends every draft in turn and says which, if any, were not sent. The log records each one sent.

**API.**

- `POST /api/projects/{id}/followups` with `{ threads: [{ key, firstName, replied, replyText, n, draft, props: [{ pid, address, heard, answered, status }] }] }` → `{ ok, ai, threads: [{ key, complete, unavailable, props: [{ pid, address, status, missing, ask }], text?, by?, why? }] }`. Works out what is missing for each landlord and, for up to 3 threads a call marked `draft`, writes the email (`by`: `ai` or `rules`). Stores nothing; `replyText` is never kept.
- `PATCH /api/projects/{id}` with `{ followups: { <key>: { sent: { n } } | { call: { note } | null } | { done: true | false } | { read: { … } | null } } }` adds to the log (each entry records who and when) and returns the whole log. A key left holding nothing is removed. The log keeps up to 300 landlords.
- `POST /api/projects/{id}/replies/read` also returns `reply: { ooo, question, call, referral }`: what the landlord's **newest** message does besides giving information (an automatic reply; a question, with its words; a request to talk, with a phone number when one is given; a hand-off to someone else, with their name and email). The words must be in the answering side's messages; a closing pleasantry ("let me know if you have any questions") is not a question.

## Share with Team

The **Share** page (`#/share`) → choose a project → **Share with Team** (also from **Share** on a saved project, **Share with Team** under the reply list, and the Property Report's toolbar). What was collected for the project is emailed to people at TSG, who review it in the **Team View** on this site instead of on the Monday.com board. `#/share` alone is the Share page; `#/share/<project>/<share>` is the Team View, and a link cut short still opens the Team View, which says it is incomplete.

**More than one project.** The project list on the Share page adds to the choice: each project chosen shows as a chip with a cross to take it off. Share with Team then shares every project chosen in one go: a share (and so a Team View) per project, and **one email** with a button for each. A project with no properties on file is left out and named. Update Monday.com works on one project at a time, so its option is off while several are chosen. The project carried from the other pages is the first one chosen.

**Two cards.** Share with Team opens **Shared with Team** and, under it, **Share it with the Team**. The first lists each project chosen with what it has been shared as so far (who to, when, draft or finished), each share with **Open Team View** and **Copy link**; a project that has not been shared says so there, and that sharing it to your own address is the way to look at the table first. The second is the form and the email. The same list, for the one project chosen, is on the **Property Reports** page as a **Shared with Team** card over the report, shown once the project has a share.

**Where the Team View is.** A Team View exists only once a project has been shared: it is the table of that project's properties as it was sent.

**The form.** To (TSG addresses only: the domains in `ALLOWED_EMAIL_DOMAINS` when that is set, otherwise the sender's own domain; up to 20), a subject, a message typed in the page, and the columns to include. **Include all columns** shares every column that holds something for the project, including what is collected later; unticking it lists the columns by category to tick one by one. The address is always shown. Where `MONDAY_API_TOKEN` is set, the share can also name a Monday.com board (see below).

**The email** is sent by the page from the signed-in person's **own mailbox** (Microsoft Graph `sendMail`, delegated `Mail.Send`, with their own sign-in) and is kept in their Sent Items. The API holds no mail credential. The subject goes out with the first letter of each word capitalized ("North Dallas: Properties For Your Review"), whatever was typed. The greeting uses a **first name as Microsoft shows it**: for one recipient, the display name on an email from that address in the sender's own mailbox ("Cho, Benjamin" gives "Hi Benjamin,"), looked up silently with the `Mail.Read` the response report already uses; with several recipients, or when no name is found, it reads "Hello,". A name is never made from an email address. It carries the message, an **Open the Team View** button (with several projects, a button per project, **Open** and the project's name, each with its link under it), the same link in full under the button for a mail app that shows no buttons, and the sender's signature laid out as in the Lease Tracker's emails: the TSG logo on the left; name, title, `M:` phone and `E:` email in navy on the right; "Built for the Tenant." at the foot. Name and email come from the sign-in. Title and phone are typed once in the form and kept per person (`OutreachPeople`). The button is a small navy table cell with white 14px lettering; its padding (9px by 18px) is on the cell and none is on the link, which is the form Outlook's desktop app draws at the size written. With several projects the subject starts with their names. If the mailbox refuses to send (for instance before `Mail.Send` is granted), the share is still saved and the page offers the same email as a draft in the person's mail app, and the link to copy.

**The Team View** (`/#/share/<project>/<share>`) needs the TSG Microsoft sign-in, like everything else. Any signed-in TSG user can open a share, as with the property records. It shows who shared the project and their message, then one row a property, in this order: the address (with the property name under it), **Affirmatives**, **Team Choice**, **Elimination Reason**, **Team Comments** (the reviewer's own, blank to start), **Property Comments** (the record's notes, kept from the replies), the other shared columns (links open; kept files download, each under the name it is listed as, in a **Files** column that shows whenever a shared property has a file and Files is among the columns shared), and at the end the contacts and the place: **Leasing Contact** (name, company, phone, email), **Landlord**, **Property Manager**, and **City, State, Zip** in one column. The order is set by the API (`inViewOrder` in `api/src/shared/shares.js`) and the grouping by the page (`BV_PARTIES`, `BV_PLACE`). The page has the width of the screen and the columns are sized to their content, so a share of every column fits a wide screen without scrolling sideways and the choices and both comment columns stay on screen on a laptop.

**The reply email.** Someone reviewing the table can read what the leasing contact wrote. Pressing **Share with Team** reads the project's replies from the sharer's mailbox (the same search as Check for replies) and keeps, for each property, the latest reply about it: the email's text with the earlier emails quoted under it, as plain text, plus the sender, subject and date. A reply is matched to a property by the addresses in its subject, the addresses named in its text, and the properties it was read into with AI. In the Team View a property with a copy shows a **Reply email** button under its address, which opens the email in a box over the table. Attachments are not copied; the files kept with a property are in the Files column. Sharing again refreshes the copies, and **Update the reply emails**, under each project in the Shared with Team card, refreshes them without emailing anyone. If the mailbox cannot be read, the share still goes out and the page says the emails were not kept. A copy holds up to 16,000 characters (a longer email is cut and says so). Copies are stored in `OutreachReplyEmails` (PartitionKey = project id, RowKey = property id), one per property, and are removed with their project.

**Affirmatives from the replies.** Where a reply was read and its status saved (`status` on the record), the Team View shows that as the Affirmatives choice (Affirmative, Possible Affirmative, Non-Affirmative, in the board's own wording when a board is named), marked **From the reply**. It is a suggestion shown in place of a blank: it becomes the reviewer's own choice, and is written to the board, when they pick a value. A value a reviewer has chosen, or one already on the board, is never replaced by it.

Each change saves as it is made, onto the property record (`broker`), with who and when. Search and a Team Choice filter narrow the list, and a count says how many are still to choose.

**Save Draft** is for a review that is not done in one sitting. Each change has already saved itself; Save Draft waits for any save on its way, records who saved and when on the share (`draftBy`, `draftByName`, `draftAt`), and says so on the page. The reviewer comes back through the same link. Saved projects shows "Team saved a draft" on the project, and the Excel report says "Selections in progress: draft saved by …". A finished share is not turned back into a draft.

**Monday.com.** When the share names a board, the three choices are also written to the item **named for the address**, in the status columns titled Affirmatives, Broker Choice and Elimination Reason, so the board stays current without anyone opening it. **Team Choice is the tool's name for the board's Broker Choice column**: the board keeps its column title (a column titled Team Choice is used when there is no Broker Choice), and its labels, such as Broker Removed, are the board's own. The choices offered are then that board's own labels, in its order and colours, and a value already on the board is shown until a reviewer chooses otherwise. Without a board the labels are those of the "Market Research Emails Board Template". The board's structure is never changed: a missing column or a property with no item is skipped, and the row says "Saved here. Monday.com was not updated", with the reason. Comments stay in Outreach (the record, the Team View and the report); they are not written to the board. The Property Report shows the team's choices and comment on each property.

**Finished Making Selections** asks once more (saying how many properties have no Team Choice yet, with room for a note), marks the share finished and locks the choices. Whoever shared the project is then emailed from the reviewer's own mailbox with the counts, the note and a link back (subject "Ben Finished Making Selections: North Dallas", greeted by first name the same way), and Saved projects shows "Team finished making selections" on the project. **Reopen to make changes** unlocks a finished share.

**Download Excel report**, in the Team View, returns a formatted workbook built by the API (`api/src/shared/xlsxwrite.js`, no library): the project as the title top-left and the TSG logo top-right, the counts and who shared and finished, a navy header row with an orange rule, banded rows, the three choices in their label colours, links kept as links, frozen header and address column, a filter on every column, and a landscape print layout with "Built for the Tenant." in the footer.

API: `GET`/`PUT /api/me` (the signature's title and phone); `GET`/`POST /api/projects/{id}/shares`; `GET`/`PATCH /api/projects/{id}/shares/{sid}` (`{ email }` records how the email went, `{ draft: true }` records a saved draft, `{ state: 'finished' | 'open', note }` finishes or reopens); `PATCH /api/projects/{id}/shares/{sid}/properties/{pid}` (a choice or the comment; `409` once finished); `GET /api/projects/{id}/shares/{sid}/report` (the workbook). Shares are stored in `OutreachShares` (PartitionKey = project id) and are removed with their project. Reply emails: `GET /api/projects/{id}/emails` (which properties have one; no text), `PUT /api/projects/{id}/emails` (`{ emails: [{ pid, fromName, fromEmail, subject, receivedAt, text }] }`, up to 40 a call, each for a property of the project), `GET /api/projects/{id}/emails/{pid}` (one email with its text). A property in `GET …/shares/{sid}` carries `email: { fromName, fromEmail, subject, receivedAt }` when a copy is kept.

## Monday.com sync

The **Sync to Monday.com** button in the review step pushes the extracted properties (as edited) to a board — either a brand-new board in a chosen workspace or an existing board. Columns created/matched by title: Property Name, Leasing Company, Contact, Email, City, State, Zip, Status (set to "Sent"), Date Sent (today). Item name = property address. A link to the board appears when the sync finishes.

The page works without the API — if it isn't reachable or the person isn't signed in, drafts still generate, project saving shows a soft warning, and the Monday panel explains what's missing.

**The board list.** *Add to an existing board* offers every board the `MONDAY_API_TOKEN` user can see, newest first, and for the board chosen, its groups; typing in *Search boards & groups* narrows the list by board name or group name, and a match on a group selects that group. The same list feeds the board choice under Check replies and in Share with Team. `GET /api/monday/boards` reads Monday's list a page of 200 at a time (four pages at once) until a page comes back empty, because what Monday calls a board includes every sub-item board, doc and custom object: a single page of 200 held under 100 real boards, and any board older than those could not be found or its groups chosen. Workspaces are read the same way, 100 at a time. A board that is still missing is one the token's user cannot see in Monday.com.

## Repo layout

```
src/
  index.html
  tutorial.html                  the interactive Tutorial (a simulation; calls nothing)
  guide.html                     the written how-to guide, with the screenshots in assets/tutorial/
  pipedrive-callback.html        where Pipedrive returns after the approval; hands the answer to the page
  staticwebapp.config.json
api/
  host.json
  package.json
  src/functions/projects.js      saved sends
  src/functions/followups.js     what each landlord has not given yet, and the follow-up that asks for it
  src/shared/followup.js         the follow-up rules: what is missing, the draft and its checks, the log
  src/shared/plan.js             what a project collects from each landlord, and the survey it is for
  src/functions/survey.js        the Market Survey tool's client templates and Team Directory, for step 5
  src/shared/surveylink.js       reading those from the Market Survey tool's storage (read only)
  src/functions/properties.js    property records of a project
  src/functions/extract.js       the AI reader (documents and spreadsheets)
  src/functions/replies.js       reading a reply per property, saving what was confirmed
  src/functions/files.js         the files kept with a property (keep, download, remove)
  src/shared/files.js            Blob Storage for those files; which kinds are kept
  src/shared/replymap.js         what the reply reader is asked for, and how its answer is checked
  src/functions/monday.js
  src/functions/pipedrive.js     Connect to Pipedrive: status, connect, people, disconnect
  src/shared/pipedrive.js        the approval exchange, the stored tokens, reading the people a person owns
  src/functions/respond.js       response report, /api/config
  src/shared/boardmerge.js       a reply against a board row that already holds something: add, replace or keep
  src/functions/errors.js        error tracking: the page's reports, and the Errors list
  src/shared/errorlog.js         what is kept for an error, when it is emailed, the limits
  src/shared/mail.js             email through Microsoft Graph (the error notices)
  src/functions/shares.js        Share with Team: the signature, shares, the Team View, the Excel report
  src/shared/shares.js           a share: who it goes to, which columns, where it stands; the signature details
  src/shared/xlsxwrite.js        the workbook writer behind the Team View's Excel report
  src/functions/emails.js        the reply emails kept for the Team View
  src/shared/replyemails.js      a kept reply email: one per property, stored when a project is shared
  src/assets/tsg-logo-color.png  the logo placed in that report
  src/shared/auth.js             sign-in check (ID token)
  src/shared/records.js          property records: shape, merge on re-send, corrections
  src/shared/fields.js           the field list (Market Survey keys)
  src/shared/extractmap.js       what the reader is asked for, and how rows are shaped
  src/shared/usage.js            pages read per person per day
  src/shared/store.js, http.js, config.js, validate.js, monday-client.js
  src/shared/chunker.js, docintel.js, openai.js, mapping.js, sheet.js, costar.js, xlsx.js
                                 copied unchanged from the Market Survey tool
tests/                           checks, run locally — not deployed
  shim.js                        takes an older browser check to where its control lives now (a box, a folded reply, another page)
README.md
```

## Tests

```
bash tests/run.sh
```

Starts two local copies of the tool (one with the reader, Pipedrive and the error emails set up, one without) and runs the API checks (`tests/api-test.js`) and the browser checks (`tests/e2e-test.js`, Playwright). Nothing outside the machine is called: Microsoft sign-in, Microsoft Graph, Document Intelligence, Azure OpenAI, Pipedrive, Monday.com (for the Team View), Table Storage and the Market Survey tool's storage are stood in for by `tests/dev-server.js` and the browser checks. `ONLY=tutorial,shareWithBroker node tests/e2e-test.js` runs only the browser suites named, with the local copies started by `bash tests/start.sh`. The browser checks include running the standard PDF layout and the Excel option on the page as it is on `main` and on the working copy, and comparing the results value for value. They check the pages as they are laid out (`reviewFlow`: the four page cards, folded replies and the list of subjects, the whole email, a status that starts at No status and the completion rate that follows it, what each button does and does not save, a monthly figure worked out per SF per year, the Property Reports and Share pages, and a phone's width). They work a project's replies by hand with no Monday.com board (`repliesByHand`), send replies to a board that already holds data, a later reply in a completed thread, and the attachments kept and named along the way (`repliesToBoard`), and follow a share from the email to a saved draft and a finished review (`shareWithBroker`). They read what to collect from each landlord out of an industry template, an email that asks in a sentence and one that asks for nothing, change it and save it with the project, and list, filter and choose the Market Survey tool's client templates, signed in, signed out, unreadable and not connected (`collectPlan`). They find a board and a group on the last page of a Monday.com account of several hundred objects (`mondayBoards`), which the stand-in pages as Monday does. The browser checks also walk the Tutorial from the menu through all nine chapters, and check that it calls nothing and that its field list is the API's own. Because the outside services are stand-ins, a change to the reader should also be tried once against the real services after deploy.

## Deploy to Azure Static Web Apps

1. Push this repo to GitHub.
2. Azure Portal → Create → Static Web App → connect the GitHub repo.
3. Build settings: **App location** `src`, **Api location** `api`, **Output location** (leave empty).
4. Azure creates the GitHub Actions workflow; every push to main redeploys.

## One-time setup for the API features

1. Workflow yml (`.github/workflows/azure-static-web-apps-*.yml`): `api_location: "api"`.
2. **Storage account** (for projects): Azure Portal → Create → Storage account (Standard, LRS) → Access keys → copy Connection string (key1). SWA → Settings → Environment variables → **Production** → add `STORAGE_CONNECTION_STRING` → **Apply and wait for the confirmation bell**.
3. **Monday token** (for sync): Monday.com → click your avatar → Developers → My access tokens → copy. Add as `MONDAY_API_TOKEN` in the same Environment variables screen → Apply.
4. **Sign-in**: `ENTRA_CLIENT_ID` and `ENTRA_TENANT_ID` (already there for the response report). The API now needs them for every route. Every address the site is opened at (the `azurestaticapps.net` address and each custom domain, such as `https://outreach.tsgnational.com`) must be listed in the app registration as a redirect URI of type **Single-page application**: Entra admin center → App registrations → the app → Authentication. An address listed under **Web** instead lets the Microsoft window open and then fails with `AADSTS9002326`; an address not listed at all fails with `AADSTS50011`.
5. **AI reader** — the same five values the Market Survey tool uses, added in the same Environment variables screen: `DOCINTEL_ENDPOINT`, `DOCINTEL_KEY`, `AZURE_OPENAI_ENDPOINT`, `AZURE_OPENAI_KEY`, `AZURE_OPENAI_DEPLOYMENT`. Until they are set, "Read any report with AI" says it is not set up for documents and nothing else changes.
6. **Pipedrive** (for "Connect to Pipedrive"). Done once, by someone with access to Pipedrive's Developer Hub:
   1. Pipedrive → Tools and apps → Developer Hub → Create an app → **private app**.
   2. Callback URL: `https://<this site's address>/pipedrive-callback.html` (exactly; Pipedrive takes one).
   3. Access scopes: **Contacts: read only**. Nothing else.
   4. Save, then copy the **Client ID** and **Client secret** into the Static Web App's Environment variables as `PIPEDRIVE_CLIENT_ID` and `PIPEDRIVE_CLIENT_SECRET` → Apply. The secret goes nowhere else: not in the repository, not in a pull request.
   Each broker then clicks Connect to Pipedrive once. Changing the secret later disconnects everyone (they connect again). Until both values are set, the option says Pipedrive is not set up.
7. **Share with Team** (the email). In the Entra app registration used for sign-in (`ENTRA_CLIENT_ID`): API permissions → Add a permission → Microsoft Graph → **Delegated** → `Mail.Send` → Add, then **Grant admin consent** so nobody is asked individually. It is a delegated permission: each person can only send as themselves, from their own mailbox, and no secret is added anywhere. Until it is granted, a share is still saved and the page offers the email as a draft and the link to copy.
8. **Error tracking** (see "Error tracking" above). Tracking itself needs nothing beyond the storage account. Two things turn on the rest:
   1. `ADMIN_EMAILS`: the sign-in email of each person who may open the Errors list and is emailed, comma-separated. Until it is set nobody sees the list.
   2. For the emails, the same four values the Market Research tool uses for its notices: `GRAPH_TENANT_ID`, `GRAPH_CLIENT_ID`, `GRAPH_CLIENT_SECRET`, `GRAPH_SENDER_UPN` (the mailbox the emails are sent from). They belong to an app registration with the **Application** permission `Mail.Send` (not Delegated) and admin consent. The secret goes in the site's settings and nowhere else. Optional: `SITE_URL` (`https://outreach.tsgnational.com`) for the link in the email.
9. **Market Survey tool's client templates** (for the survey chosen in step 5). `SURVEY_STORAGE_CONNECTION_STRING`: a connection string to the Market Survey tool's storage account (its own `STORAGE_CONNECTION_STRING`). Only read: the names of the client templates under `templates/` and the Team Directory in `settings/people.json`, never a survey. A read-only SAS connection string (Blob service; Read and List) is enough and is the better choice. Optional: `SURVEY_CONTAINER` if the Market Survey tool's container is not `market-surveys`. Until it is set, step 5 still saves the survey's details, without the template list.
10. **Follow-ups** need nothing new: the AI values in 5 (without them the standard wording is used), and `Mail.Send` from 7. Optional: `FOLLOWUP_EXAMPLES`, a few of the team's own follow-ups for the model to copy the tone of, separated by `||`, with `\n` for a line break (up to 4,000 characters). Keep it in the Environment variables screen, not in this repository (it is public): take names, addresses, clients and figures out of the examples first. `/api/config` reports `followupExamples: true` once it is set.
10. Optional: `DEBUG_RESPONSE` = `true` while testing (adds error detail to API responses); set back to `false` for users.

The `OutreachProjects`, `OutreachProperties`, `OutreachShares`, `OutreachReplyEmails`, `OutreachPeople`, `OutreachUsage`, `OutreachPipedrive` and `OutreachErrors` tables auto-create on first use, and so does the `outreach-files` blob container for kept files. Files use the same `STORAGE_CONNECTION_STRING`; it has to be the account's key connection string (as in step 2), since a connection string limited to tables cannot store files. Round-trip test: generate with a project name → "Project saved" → open one draft → Project Follow-Up lists it with opened = 1. Monday test: extract a small PDF → Sync to Monday.com → new board → link appears → board shows the properties.

## External resources (reflected in the CSP)

- `cdnjs.cloudflare.com` — SheetJS (xlsx), mammoth (docx text extraction), pdf.js (PDF parsing + worker)
- `raw.githubusercontent.com` — logo in the header
- `blob:` in `img-src` and `frame-src` — a reply's attachment previewed on Review Emails (a PDF in a frame, a picture as an image), made from the bytes already on the page; nothing is fetched from elsewhere
- `api.monday.com` — called server-side only (no CSP change needed)
- `oauth.pipedrive.com` and the account's `*.pipedrive.com` address — the approval opens in its own window and everything else is called server-side (no CSP change needed)
