# LedgerLens: One Reconciled Yearly Statement From All Your Banks

**Live app:** https://ledgerlens.streamlit.app

LedgerLens turns statements from different banks and wallets (PDF, CSV or Excel) into **one reconciled statement for the year**. It checks every statement against the bank's own totals, removes duplicates from overlapping statements, **matches money you moved between your own accounts so it is not counted as income or spending**, categorises everything else, and gives you a formatted Excel workbook to download.

---

## Why this project is important

- **Most people bank in several places.** A typical Nigerian earner may hold a traditional bank account, one or two fintech wallets (OPay, PalmPay, Moniepoint, Kuda) and a savings pocket. Each gives a separate statement in a different format, so no single document shows the whole year.
- **Moving money between your own accounts distorts every total.** A ₦100,000 transfer from your bank to your wallet shows as ₦100,000 *out* on one statement and ₦100,000 *in* on the other. Added naively, your "income" and "spending" are both inflated by money that never left you. Fintech apps make this worse: automatic sweeps between wallet and savings can create hundreds of such entries a month.
- **Annual figures are needed for real decisions:** personal income tax self-assessment, visa and embassy applications, loan and mortgage applications, school-fee sponsorship letters, small-business bookkeeping, and simply knowing where the money went.
- **Doing it by hand is slow and error-prone.** Retyping PDF statements into a spreadsheet and matching transfers line by line takes hours, and a single missed row breaks the totals.
- **Trust needs evidence.** LedgerLens does not just add numbers. It proves each statement was read completely by checking it against the totals, counts and running balance the bank printed, and it shows every matched transfer with the evidence used.

## Use cases

| Who | How this helps |
|---|---|
| Salary earners and freelancers | A true yearly income and spending figure across all accounts, for tax self-assessment and personal budgeting |
| Visa, loan and mortgage applicants | One consolidated, verified statement of account instead of five separate ones |
| Small business owners and POS agents | Combine business and personal accounts, separate own-account moves, and see real revenue and costs |
| Accountants and bookkeepers | Ingest clients' statements from many banks into one categorised ledger with an audit trail |
| Financial coaches and NGOs | Help clients understand cash flow, bank charges and savings behaviour |
| Researchers | A reproducible pipeline for cleaning and reconciling multi-bank transaction data |

## What the app does

| Page | Contents |
|---|---|
| **Statements** | Upload many files at once. LedgerLens detects the bank, account, account type and period of each. Accounts can be renamed or left out. A **demo year** (a fictional customer with three banks) lets visitors try everything without uploading anything. |
| **Year overview** | The year as an accounting equation (*money in from others − money out to others = net*), with bank charges, interest and the amount left out as own-account moves; a monthly money-in/money-out chart with the net line; opening and closing balance per account; where money went and came from by category; top people and businesses paid and received from. |
| **Statement checks** | Every statement verified against the bank's own figures, a month-by-month **coverage grid** showing missing statements, and a list of items to review. |
| **Own-account transfers** | Every matched transfer between your accounts, with confidence and evidence. Untick any match that is wrong. Transfers to or from your own name whose other side is not uploaded are listed separately. |
| **Transactions** | Search and filter every transaction, and correct any category inline. The report and the download update immediately. |
| **Download** | A formatted **Excel workbook** (Summary, Monthly, By category, Transactions, Internal transfers, Exceptions, Statement checks, Coverage), plus a CSV of transactions. |

The interface uses a collapsible left sidebar for the menu and filters (year, your names as banks write them, days allowed between the two sides of a transfer).

## How it works

### 1. Reading any bank's statement

```
PDF with tables  ─┐                          ┌─ header row found by keywords (Date / Narration / Debit / Credit / Balance …)
PDF text only    ─┼─► rows ─► column roles ─►┤  or each cell's role inferred from content (date, signed amount, reference)
CSV / Excel      ─┘                          └─ text-only PDFs rebuilt from word positions (multi-line narrations re-joined)
```

- **Header detection** recognises the many names banks use: *Trans. Date / TXN DATE / Transaction Date*, *Narration / Remarks / Transaction Detail*, *Debit / Money Out / Withdrawal*, *Credit / Money In / Deposit*, *Balance / Balance After*, *Reference / Transaction ID / Session ID*.
- **Text-only PDFs** (no table lines) are rebuilt from word coordinates. Each transaction is anchored by its date, wrapped narration lines above and below are re-attached, and amounts go to the debit, credit or balance column whose header is nearest.
- **Continuation pages** without a header are read by inferring each cell's role from its content.
- **Date order** (day-first vs month-first) is decided from the data itself, not assumed.
- **Direction** is confirmed from the running balance where one exists: if the balance went up, it was a credit.
- **Metadata** (account number and name, type, period, opening and closing balance, total debits and credits, counts) is read from the statement header or footer, or from label/value cells in Excel exports.

### 2. Checking every statement

| Check | Passes when |
|---|---|
| Total debits / credits | Sum of parsed rows = totals printed by the bank |
| Debit / credit counts | Number of parsed rows = counts printed by the bank |
| Opening to closing balance | Opening + credits − debits = closing |
| Running balance | Every row's balance follows from the previous one. Instant sweeps that a bank prints out of order (e.g. savings → wallet to fund a payment) are recognised by trying reorderings of up to four rows within five minutes, and are not counted as breaks |

### 3. Matching transfers between your own accounts

A debit in one account is paired with a credit of **exactly the same amount** in another account within a time window (default 3 days). Evidence, strongest first:

1. **Same bank session ID or reference.** Interbank (NIP) transfers carry a 30-digit session ID that appears on both sides, and in-app sweeps share a reference. Confidence: **High**.
2. **Your own name is the counterparty.** Only the *other party's* part of the narration is checked (after "to" for money out, after "from" for money in), and at least two of your name's words must appear, so relatives who share your surname are not mistaken for you. Confidence: **Medium**.
3. **In-app savings moves** in the same bank (auto-save, CashBox, OWealth, Spend & Save).

Each transaction is used once, and the best evidence wins. Fee rows (commission, VAT, stamp duty, EMTL, SMS charges) are never matched as transfers.

### 4. Categories and the yearly figures

Rules assign categories such as *Bank charges, Interest income, Airtime & data, Bills & utilities, Card & POS, Loans & repayments, Transfer in/out*, plus three **internal** categories that are left out of income and spending: *Internal transfer* (matched), *Own savings pocket*, and *Own account (other side not uploaded)*. Spending categories only apply to money out, so an incoming transfer that mentions "electricity" stays a transfer in. Any category can be corrected in the app.

## Results

Tested on real statements from four providers, in four different formats:

| Provider | Format | Accounts in file | Checks available | Result |
|---|---|---|---|---|
| ProvidusUnityBank | PDF, text only (wrapped narrations, separate fee rows) | 1 | totals, counts, opening→closing, running balance | All passed |
| OPay | Excel, two sheets | 2 (Wallet, OWealth Savings) | totals, counts, opening→closing, running balance | All passed (running balance after recognising out-of-order instant sweeps) |
| PalmPay | PDF with tables, signed amounts, month-first dates, no balance column | 1 | totals | All passed |
| Sterling Bank (OneBank) | CSV, camel-case headers, no header block | 1 | running balance | All passed |

Every parsed total and count matched the bank's printed figures exactly. Wallet↔savings sweeps were all matched on shared references, interbank transfers between the user's own accounts were matched by name and amount, and transfers whose other side was in a statement not uploaded were flagged rather than counted as income or spending.

The synthetic demo year (three banks, two overlapping statements, a missing month and a transfer to an account that was not uploaded) is reconciled exactly: every planned transfer is matched, the overlap duplicate is counted once, and the missing month appears in the coverage grid.

## Environment

| Component | Version / requirement |
|---|---|
| Python | 3.10, 3.11 or 3.12 |
| OS | Linux, macOS or Windows |
| Packages (`requirements.txt`) | streamlit ≥ 1.50, pandas ≥ 2.1, numpy, pdfplumber ≥ 0.11 (PDF text and tables), openpyxl and xlrd (reading .xlsx/.xls), xlsxwriter (formatted Excel export) |
| Hardware | Any laptop CPU; a year of statements is processed in seconds |
| Network | Only to install packages; statements are never sent anywhere |
| Inputs | Digital (not scanned) PDF, CSV, XLSX or XLS statements as downloaded from banks. Password-protected PDFs must be unlocked first |
| Browser | Any modern browser |

## Privacy

Statements contain sensitive personal and financial data.
- Files are processed **in memory, for the current session only**. Nothing is written to disk, stored or sent to any third-party service.
- The demo data is entirely fictional.
- For maximum privacy, **run the app locally** (below), so your statements never leave your computer.
- Do not commit real statements to a public repository.

## Run the app locally

```bash
git clone https://github.com/Victortaiwo57/ledgerlens.git
cd ledgerlens
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud

1. Push `app.py`, `requirements.txt` and `README.md` to a public GitHub repository named `ledgerlens`.
2. Go to [share.streamlit.io](https://share.streamlit.io) → **Create app** → choose the repo, branch `main`, main file **`app.py`**.
3. Under **Advanced settings**, choose Python 3.11 and set the app URL to `ledgerlens`.
4. Deploy. No secrets or system packages are needed.

## Evaluation plan

- Collect statements from at least ten Nigerian banks and fintechs (traditional banks, digital banks and wallets), in every export format each offers.
- For each file: parsing success, and agreement with every figure the bank prints (totals, counts, opening/closing, running balance).
- For transfer matching: hand-label own-account transfers for a sample of users and report precision and recall per evidence type (session ID, name, in-app move).
- For categories: hand-label a sample of transactions and report accuracy per category; track how often users correct each one.
- Time saved: compare minutes taken to produce a consolidated yearly statement by hand vs with LedgerLens.

## Limitations

- Scanned (image) PDFs are not supported; they need OCR first.
- New statement layouts may need a header synonym or rule added. Files whose totals do not match are flagged as *Needs review*, never silently accepted.
- Matching by name and amount (without a shared session ID) can rarely pair two unrelated transfers of the same amount on the same days. Every match is shown with its evidence and can be unticked.
- Categories are rule-based and in English; they are a starting point to correct, not an accountant's classification.
- Statements without totals or a running balance (some CSV exports) can be read but not fully verified; they are marked *Unverified*.
- Not tax, legal or accounting advice. Use the workbook as working papers and confirm important figures with a professional.

## What I would do next

- OCR for scanned statements.
- A small, editable rules file so users can add their own categories and payee rules once and reuse them.
- Learn categories from user corrections.
- A one-page PDF summary ("statement of account") for embassies and lenders, alongside the Excel workbook.
- Multi-currency accounts (USD domiciliary accounts) with exchange-rate conversion.

## Repository layout

```
app.py             the Streamlit app: parsers, checks, transfer matching, categories, Excel export and UI
requirements.txt   Python packages
README.md          this file
```

## Related projects

- [ParkCount](https://github.com/Victortaiwo57/park-revenue-counter): vehicle counting and levy reconciliation for motor parks.
- [RoadMind Lite](https://github.com/Victortaiwo57/roadmind-lite): road-object detection baseline (YOLO + Streamlit).

## Author

**Victor Taiwo**, Lagos, Nigeria · [LinkedIn](https://www.linkedin.com/in/victor-taiwo-076094167/) · [GitHub](https://github.com/Victortaiwo57)

Built from years of reconciling trips, drivers, collections and revenue as a data analyst in Lagos.

MIT License
