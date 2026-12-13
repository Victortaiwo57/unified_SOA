# LedgerLens: See Where Your Money Really Went, Judge It, Then Budget for 2027

**Live app:** https://ledgerlens.streamlit.app

LedgerLens turns bank statements from **any bank, in any country and currency** (PDF, CSV, Excel or OFX/QFX) into **one reconciled statement for the year**, and then into **a realistic budget for next year**, built from what you actually spent.

It checks every statement against the bank's own totals, removes duplicates from overlapping statements, matches money you moved between your own accounts so it is not counted as income or spending, converts every account into one currency, sorts spending into categories (needs, wants, debts and fees), **labels every payment as good spend, worth watching or bad spend** (using the category, sentiment analysis of the description and note, and timing), writes a **monthly summary** of what came in and what went out, finds the payments that repeat every month, and gives you a 2027 budget and tracker in Excel.

---

## Why this project is important

- **Many people spend without a budget.** Not from a lack of discipline, but because they cannot see their own spending. Money is spread across a bank account, one or two wallets, a savings app and a card, each with its own statement in its own format. No single place shows the year.
- **Moving money between your own accounts hides the truth.** £200 from your current account to your savings shows as £200 *out* on one statement and £200 *in* on the other. Added naively, income and spending are both inflated by money that never left you. Wallets that sweep automatically into savings make this worse.
- **A budget is only as good as its starting point.** Most budgeting advice starts from guesses. LedgerLens starts from facts: your real monthly average per category, your repeating payments, the months you spent more than you earned, and how much went on bank charges, betting or subscriptions you forgot about.
- **Knowing the total is not enough; people need to know which spending to change.** A month where most money went on rent, food and school fees is very different from one where the same amount went on betting, late-night delivery and penalties. LedgerLens tells you which is which, month by month, with the reason for every label.
- **The start of a year is the moment to act.** Entering 2027, a household or small business can turn last year's statements into this year's plan in minutes, then track it month by month.
- **It works where people actually bank.** Statement formats differ by country: decimal commas in Europe, month-first dates in the US, local-language headers, mobile-money and fintech exports. LedgerLens reads them all and reports in the currency you choose.
- **Trust needs evidence.** Every statement is checked against the totals, counts and running balance the bank printed, and every matched transfer is shown with the evidence used.

## Use cases

| Who | How this helps |
|---|---|
| Anyone who spends without budgeting | See last year honestly, month by month, with good and bad spending named, then get a 2027 budget built from your real spending, with a monthly tracker |
| Salary earners and freelancers | True yearly income and spending across all accounts and currencies, for tax returns and planning |
| Families | One view of household money across several banks and wallets; spot leaks such as subscriptions, betting and bank charges, and see each month's share of good spend |
| Visa, loan and mortgage applicants | One consolidated, verified statement of account instead of many |
| Small business owners and freelancers paid in several currencies | Combine business and personal accounts, separate own-account moves, convert to one currency |
| Financial coaches, NGOs and microfinance officers | Help clients understand cash flow and set a budget from evidence, in any country |
| Accountants and bookkeepers | Ingest clients' statements from many banks into one categorised ledger with an audit trail |

## What the app does

| Page | Contents |
|---|---|
| **Statements** | Upload many files at once (PDF, CSV, Excel, OFX/QFX). LedgerLens detects bank, account, currency and period. Rename or leave out accounts. Two **demo years** (a fictional person in Lagos, paid in NGN, and in London, paid in GBP with a EUR account) let visitors try everything without uploading anything. |
| **Year overview** | The year as an accounting equation (*money in from others − money out to others = net*), with bank charges, interest and own-account moves left out; monthly money in/out chart; each account's opening and closing balance in its own currency; where money went and came from; top payees and senders. |
| **Monthly summary** | Pick a month: a plain-language story of the month; KPIs for **came in, went out, kept, good spend and bad spend** (with the change against the month before); a good / watch / bad split for the month and the year so far; what came in by source and what went out by category, split by quality; every bad spend with the reason; the payments worth watching; a 12-month chart and table. |
| **Budget planner** | Your average month as an equation; a suggested **2027 budget** per category (needs, giving and fees follow last year plus the price rise you expect; wants are trimmed by the cut you choose); an editable plan; your plan against the **50/30/20** guide; insights from your statements; payments that repeat every month; downloads: **Budget and tracker (Excel)** and a **budget file (CSV)** to compare against your 2027 statements later. |
| **Statement checks** | Each statement verified against the bank's figures, a month-by-month coverage grid showing missing statements, and items to review. |
| **Own-account transfers** | Every matched transfer between your accounts, with confidence and evidence. Untick any wrong match. Transfers to or from your own name whose other side is not uploaded are listed separately. |
| **Transactions** | Search and filter everything (including by spend quality), and correct any category or quality label inline, with the reason for each label shown. The report, budget and downloads update immediately. |
| **Download** | A formatted Excel workbook (Summary with good / watch / bad totals, **Monthly summary** with each month's figures, quality split and written summary, Monthly, By category, Transactions with quality, reason and sentiment score, Transactions, Internal transfers, Exceptions, Statement checks, Coverage) and a CSV. |

The sidebar (collapsible, on the left) holds the menu and the filters: year, report currency and exchange rates, your name as banks write it, and how many days apart the two sides of a transfer may be.

## How it works

### 1. Reading statements from anywhere

```
PDF with tables  ─┐                           ┌─ header row found by keywords in English, French, German, Spanish,
PDF text only    ─┤                           │  Portuguese, Italian, Dutch (Date / Narration / Paid out / Débit / Betrag …)
CSV / TSV / Excel ┼─► rows ─► column roles ──►┤  or each cell's role inferred from content (date, signed amount, reference)
OFX / QFX        ─┘                           └─ text-only PDFs rebuilt from word positions
```

| Handles | Examples |
|---|---|
| Number formats | `1,234.56` · `1.234,56` · `1 234,56` · `1'234.50` · `(250.00)` · `123.45-` · `50.00 DR` · `−42,10` |
| Currency marks | 39 currencies: `₦ $ £ € ₹ KSh GH₵ R$ ¥ ₺ ₱` and ISO codes (`NGN`, `USD`, `GBP`, `EUR`, `KES`, `ZAR`, `INR`, …) |
| Dates | `16-02-2026` · `02/16/2026` · `2026-02-16` · `16.02.2026` · `16 Feb 2026` · `Feb 16, 2026` · `05 janv. 2026` · `05 Mär 2026` |
| Day vs month order | decided from the data (a value over 12 settles it); when every date is ambiguous, the account's currency decides (month-first for USD) |
| Layouts | debit/credit columns · one signed amount column · amount plus a Dr/Cr column · fee column (e.g. Revolut) · payee and description in separate columns (e.g. Monzo) · statements that print the date once per day (common in the UK) · descriptions wrapped over several lines |
| Multi-currency exports | one file with several currencies (e.g. Wise, Revolut) becomes one account per currency |
| Banks recognised | 75+ banks and fintechs across Nigeria, the rest of Africa, the UK and Europe, the Americas and Asia-Pacific; unknown banks still work |

### 2. Checking every statement

| Check | Passes when |
|---|---|
| Total debits / credits | Sum of parsed rows = totals printed by the bank (*total debits, money out, paid out, withdrawals and other debits, payments out, total des débits* …) |
| Debit / credit counts | Parsed rows = counts printed by the bank |
| Opening to closing balance | Opening (*opening, beginning, brought forward, solde initial, Anfangssaldo* …) + credits − debits = closing |
| Running balance | Every row's balance follows from the previous one. Instant sweeps that a bank prints out of order are recognised, not counted as breaks |

### 3. Transfers between your own accounts

A debit in one account is paired with a credit of exactly the same amount **in the same currency** in another account, within a few days. Evidence, strongest first: a shared session ID or reference (High); your own name as the counterparty, checked only in the *other party's* part of the narration so relatives who share your surname are not mistaken for you (Medium); an in-app savings move such as pots, vaults, round-ups or auto-save. Each transaction is used once.

### 4. Currencies

Choose a **report currency**. Accounts in other currencies are converted at the rates you enter in the sidebar (for example the year's average rate from your bank or central bank). Balances stay in each account's own currency. No rates are fetched from the internet, so the app works offline and nothing about your money leaves your machine.

### 5. Categories built for budgeting

Rules recognise merchants and keywords from many countries (supermarkets, ride-hailing, streaming services, utilities, betting sites, airlines, pharmacies, schools and so on) and use the notes people type in transfers (e.g. "| Food", "| Transport"). Each spending category belongs to a budget group:

| Group | Categories |
|---|---|
| Needs | Rent & housing, Groceries, Transport & fuel, Utilities & bills, Airtime & phone, Health, Education, Insurance, Taxes & government, Family & support |
| Wants | Eating out & delivery, Subscriptions & streaming, Shopping, Fitness & personal care, Travel, Betting & gambling |
| Giving | Giving & donations |
| Debt & fees | Loans & debt, Bank charges, Interest paid |
| Unsorted | Transfers to people, card/POS and cash that could not be classified; re-label them for a sharper budget |

Income is split into Salary & wages, Business income, Refunds, Interest and transfers in. Spending categories only apply to money out.

### 6. Good spend and bad spend

Every payment that leaves you (own-account moves excluded) gets a score from three signals, and the score decides the label.

| Signal | How it is used |
|---|---|
| **What it was for** (category) | Needs (rent, food, bills, health, education, insurance, tax, transport, phone), family support, giving and debt repayment start at **+0.6**. Wants (eating out, shopping, subscriptions, travel, personal care) and unlabelled transfers or card payments start at **0**. Betting, bank charges and interest paid start at **−0.8**. |
| **What the words say** (sentiment analysis) | The description and the note typed on the transfer are scored with **VADER** (a rule-based sentiment model), extended with about 90 money words: *school fees, savings, invest, medicine, tithe, repayment* score positive; *bet, casino, penalty, late, overdraft, alcohol, shisha, impulse* score negative. Account numbers and **payee names are removed first**, so a payee called Peace, Joy or Blessing does not make a payment look good. Adds 0.6 × the compound score (−1 to +1). |
| **When it happened** | Wants paid between midnight and 5 am: −0.3. Four or more similar payments on one day: −0.2. |

**Good** at 0.3 and above, **Bad** at −0.4 and below, otherwise **Watch**. Each label carries its reason (for example *"Betting & gambling: avoidable cost; wording reads negative ('bet')"*). Any label can be changed on the Transactions page; summaries and downloads follow the change. If the VADER package is missing, the same money lexicon is scored with VADER's normalisation, so the app still runs.

**Monthly summary** per month: money in, money out, net and the share kept, good / watch / bad amounts and shares, the main source of income, the largest good, watch and bad categories, and a short written summary, e.g. *"₦451,440 came in, mostly salary, and ₦433,702 went out. Good spend was ₦341,000 (79%), led by transport & fuel. ₦70,500 is worth watching, mostly eating out & delivery. Bad spend was ₦22,202 (5%), mainly betting. You kept ₦17,738 (4% of what came in). Spending was 19% higher than in Nov."*

### 7. From last year to next year's budget

- **Monthly average** per category over the months you have statements for.
- **Yearly payments** made once (rent paid annually, school fees, insurance) are spread as a monthly set-aside (total ÷ 12), not treated as a monthly cost.
- **Suggested budget** = last year × (1 + expected price rise); wants × (1 − your cut); unsorted × (1 − half your cut); betting capped at half.
- **Repeating payments** = same payee in 3+ months with a steady amount (subscriptions, rent, standing orders, loan repayments).
- **Insights**: months you overspent, your largest "want" and what a cut would free, betting total, bank charges, subscriptions per year, the share of spending left unsorted.
- **Budget workbook**: the plan by month (with formulas; yellow cells are inputs), a tracker to fill in during 2027 that shows what is left in each category, last year's spending by month, repeating payments and insights.
- **Budget vs actual**: during 2027, upload new statements and your budget CSV to see which categories are over budget so far.

## Results

**Real statements (Nigeria).** Four providers, four formats: ProvidusUnityBank text PDF, PalmPay table PDF, an OPay Excel export with two accounts, and a Sterling CSV. Every parsed total and count matched the bank's printed figures exactly, and all five accounts were verified. Wallet↔savings sweeps matched on shared references; interbank transfers between the user's own accounts were matched by name and amount; transfers whose other side was not uploaded were flagged, not counted as income or spending. Categories were checked against narrations (supermarkets, restaurants, hospital, electricity, school fees, rent paid annually).

**International test statements** (synthetic, in real-world layouts):

| Layout | Tests | Result |
|---|---|---|
| UK bank PDF (text only) | *Paid out / Paid in*, `05 Jan 26` dates, date printed once per day, brought/carried forward lines, *Payments In/Out* totals | 48/48 transactions, totals and running balance verified |
| German savings-bank CSV | semicolons, cp1252 encoding, `1.234,56`, `05.01.2026`, *Buchungstag / Verwendungszweck / Betrag / Saldo / Währung* | Verified |
| French bank Excel | `1 234,56`, *Date opération / Libellé / Débit / Crédit / Solde* | Verified |
| US bank OFX/QFX | signed amounts, OFX dates, account and currency from the file | Read; closing balance captured |
| Multi-currency wallet CSV | one file with USD, EUR and GBP | Split into three accounts |

**Spend quality.** On the Lagos demo year, 78% of spending was labelled good, 20% worth watching and 2% bad; every betting payment and bank charge was labelled bad with its reason, and the months with heavy betting (Apr, Oct, Dec) stand out in the monthly chart. On the real statements, bank charges (stamp duty, VAT, transfer fees) were labelled bad, essentials (electricity, groceries, airtime, school fees, rent) good, and transfers to individuals worth watching until re-labelled.

**Demo years.** Both synthetic years (Lagos NGN; London GBP + EUR) reconcile exactly: every planned own-account transfer matched, overlapping statements counted once, the missing month shown in the coverage grid, and all subscriptions and fixed bills found as repeating payments.

## Environment

| Component | Version / requirement |
|---|---|
| Python | 3.10 – 3.14 (tested on 3.13 with the newest library versions; every library has ready-made Python 3.14 builds for Windows and macOS) |
| OS | Windows, macOS or Linux |
| Packages (`requirements.txt`) | streamlit ≥ 1.50, pandas ≥ 2.1 (pandas 3 supported), numpy, pdfplumber ≥ 0.11, openpyxl and xlrd (read .xlsx/.xls), xlsxwriter (formatted Excel export), vaderSentiment ≥ 3.3.2 (sentiment analysis; its word list ships with the package, so it works offline) |
| Hardware | Any laptop; a year of statements is processed in seconds |
| Network | Only to install packages. Statements and exchange rates never leave your machine |
| Inputs | Digital (not scanned) PDF, CSV/TSV, XLSX/XLS or OFX/QFX statements as downloaded from banks. Password-protected PDFs must be unlocked first |

## Privacy

Statements contain sensitive personal and financial data.
- Files are processed **in memory, for the current session only**. Nothing is written to disk, stored, or sent to any third-party service, including for exchange rates and sentiment analysis (it runs on your machine).
- The demo data is entirely fictional.
- For maximum privacy, **run the app locally** (below), so your statements never leave your computer. Use the public app with the demo years only.
- Never commit real statements to a repository.

## Run the app locally

**Windows (Command Prompt)**
```
cd C:\path\to\ledgerlens
py -m venv .venv
.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
streamlit run app.py
```

**macOS / Linux**
```bash
cd ~/path/to/ledgerlens
python3 -m venv .venv
source .venv/bin/activate
pip install --upgrade pip
pip install -r requirements.txt
streamlit run app.py
```

The app opens at http://localhost:8501. Next time, activate the environment and run `streamlit run app.py` again.

## Deploy on Streamlit Community Cloud

1. Push `app.py`, `requirements.txt` and `README.md` to a public GitHub repository named `ledgerlens`.
2. Go to [share.streamlit.io](https://share.streamlit.io) → **Create app** → choose the repo, branch `main`, main file **`app.py`**.
3. Under **Advanced settings**, choose Python 3.12 and set the app URL to `ledgerlens`.
4. Deploy. No secrets or system packages are needed.

## Evaluation plan

- **Parsing:** collect statements from at least 30 banks and wallets in 10+ countries, in every export format each offers; report the share read completely and the agreement with every printed figure.
- **Transfer matching:** hand-label own-account transfers for a sample of users; report precision and recall per evidence type.
- **Spend quality:** ask users to label a sample of their own payments good / watch / bad; report agreement (Cohen's kappa) with the app, and how often each label is overridden. Compare category-only, category + sentiment and the full score to measure what sentiment adds.
- **Categories:** hand-label a sample per country; report accuracy per category and how often users re-label each one.
- **Budget usefulness:** with volunteers, compare 2027 spending against the plan after 3 and 6 months; measure the share of categories on track, and whether savings rose compared with 2026.
- **Time saved:** minutes to produce a consolidated yearly statement and a budget by hand vs with LedgerLens.

## Limitations

- Scanned (image) PDFs are not supported; they need OCR first.
- New layouts may need a header synonym or rule added. Files whose totals do not match are flagged *Needs review*, never silently accepted.
- Text-only PDFs that use spaces as thousands separators (`1 234,56`) are best exported as CSV or Excel instead.
- Exchange rates are entered by the user; a single rate per currency is applied to the whole year.
- Transfers between your accounts in different currencies (e.g. GBP → EUR) cannot be matched on amount; they appear as own-account moves on each side when your name is in the narration.
- Matching by name and amount (without a shared reference) can rarely pair unrelated transfers of the same amount on nearby days. Every match is shown with its evidence and can be unticked.
- Category rules are keyword-based; transfers to individuals often land in *Unsorted* until you re-label them.
- "Good" and "bad" are a judgement about typical household finances, not a moral verdict. Bank narrations are short, so sentiment mostly comes from the note you typed on a transfer and from the money words; VADER is built for English, so notes in other languages rely on the category alone.
- The budget is a starting point based on past behaviour, not financial advice.

## What I would do next

- OCR for scanned statements.
- Learn each user's own idea of good and bad spend from their label changes, and use a multilingual sentiment model for notes written in French, Yoruba, Hausa, Igbo, Spanish or German.
- Learn categories from each user's corrections, so the second year needs almost no re-labelling.
- Optional live exchange rates, with a clear switch, for users who prefer them.
- Goals (emergency fund, rent, school fees) with a monthly amount to set aside and progress tracking.
- A one-page PDF statement of account for embassies and lenders.

## Repository layout

```
app.py             the Streamlit app: readers, checks, transfer matching, currencies, categories, budget planner,
                   Excel exports and interface
requirements.txt   Python packages
README.md          this file
```

## Related projects

- [ParkCount](https://github.com/Victortaiwo57/park-revenue-counter): vehicle counting and levy reconciliation for motor parks.
- [RoadMind Lite](https://github.com/Victortaiwo57/roadmind-lite): road-object detection baseline (YOLO + Streamlit).

## Author

**Victor Taiwo**, Lagos, Nigeria · [LinkedIn](https://www.linkedin.com/in/victor-taiwo-076094167/) · [GitHub](https://github.com/Victortaiwo57)

Built from years of reconciling trips, drivers, collections and revenue as a data analyst, and from watching how hard it is for people to see their own money across many accounts.

MIT License
