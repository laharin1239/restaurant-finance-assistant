# Namma Oota Finance Desk

A small, local-first conversational finance assistant for the supplied dummy restaurant workbook. Ask a question in the browser or connect an allowlisted Telegram chat. The same deterministic calculation engine answers both; it does not send workbook data to an LLM or other analytics service.

## Assignment submission

The required submission is a **public GitHub repository** and a **screen recording** of at least three questions and answers. Hosting is optional: the assignment asks for a live bot link only **if you hosted it**. You can run and record the demo locally; no paid hosting account is needed to submit the required items.

## Run locally (Windows)

Requires Python 3.10 or later. From this folder, in PowerShell:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
```

Open [http://127.0.0.1:8000](http://127.0.0.1:8000). The server binds to loopback only. The workbook is in `data\restaurant_data.xlsx`; replace that file with a workbook using the same sheet names and columns to use another dataset.

## Telegram (local)

Create a bot with Telegram's BotFather, start a private chat with it, and obtain your Telegram chat ID from the bot's pending `getUpdates` response. Keep the bot token private. In a separate PowerShell window:

```powershell
$env:TELEGRAM_BOT_TOKEN = "your-token"
$env:TELEGRAM_ALLOWED_CHAT_IDS = "your-chat-id"
.\.venv\Scripts\python.exe telegram_bot.py
```

The bot uses Telegram's HTTPS Bot API long polling, so the machine running it needs outbound internet access. Telegram receives the questions and answers sent through that channel. Never commit the bot token. If you choose to host publicly, see the optional Render steps below.

## Optional: host a public Telegram demo on Render (paid)

This section is optional and is **not required by the assignment**. The included `render.yaml` configures one always-on Render web service. Render currently requires payment details for this plan; check the current price before proceeding. It runs the browser demo and Telegram bot together; the health endpoint is `/health`. The bot is explicitly set to public-demo mode so reviewers can use it without you collecting their Telegram IDs. It only handles private chats, uses fixed local dummy data, and rate-limits each chat. Keep a single service instance: Telegram long polling must not run in two processes with the same bot token.

1. Push this project to a **public GitHub repository** (the workbook is assignment-provided dummy data). Do not push your bot token or create a `.env` file with secrets. `.gitignore` excludes local environments, `.env`, Python caches, and the ZIP.
2. Sign in to [Render](https://render.com), choose **New → Blueprint**, and connect the GitHub repository containing `render.yaml`.
3. Review the service settings and choose **Apply**. The Blueprint uses Render's Singapore region and its always-on 0.5 CPU / 512 MB paid plan; check Render's current price before approving because hosting may incur charges. A free service can sleep after idle periods, so it is not dependable for Telegram polling.
4. When Render prompts for the `TELEGRAM_BOT_TOKEN` value (or under the service's **Environment** settings after creation), enter the secret value from BotFather. It is marked `sync: false`, so it is requested by Render and not stored in `render.yaml`. Never add it to GitHub or this file. `TELEGRAM_PUBLIC_ACCESS=true` is set by the Blueprint.
5. Deploy and wait until the service is **Live**. Open the Render service's `https://...onrender.com/health` URL; it should return `{"ok":true}`. Check the deployment logs for “Telegram bot polling started as @...; mode=public demo.”
6. **Stop the local bot** on your computer with Ctrl+C before testing the hosted bot. Only one process can poll Telegram updates for a token at a time.
7. Share the public bot URL `https://t.me/<your-bot-username>` with reviewers. Send `/start`, then a sample finance question. Anyone can use this demo bot, so only publish it with the synthetic assignment workbook.

If you prefer private access, set `TELEGRAM_PUBLIC_ACCESS=false` and add a comma-separated `TELEGRAM_ALLOWED_CHAT_IDS` environment variable in Render. For assignment reviewers, public demo mode avoids needing to collect IDs in advance. The service uses in-memory follow-up context; that context resets if Render restarts the process.

## What it handles

- Net sales by month/channel and highest net-sales outlet.
- Aggregator payouts by **payout date**, expected-versus-received differences, and outlet-level sales/receipt comparisons.
- Outstanding and overdue vendor balances by Vendor ID, with a bank-balance what-if for paying overdue invoices.
- A proactive “What needs attention?” review queue: missing/short/pending settlements, overdue bills, cash-UPI variances, and bill-name variants.
- Expandable evidence tables showing the exact settlement IDs, invoice/vendor IDs, worksheet row numbers, and grouped sales used in each calculation.
- Short conversational follow-ups such as “what about November?” or “same for Swiggy?”
- Source sheet names and Excel row references on each answer.

The intent matcher is deliberately small and transparent. It does not claim to understand arbitrary finance questions; unsupported phrasing returns examples instead of a guessed figure. Voice notes, call handling, and PDF export are not implemented.

Try **“What needs attention in this workbook?”** for a dated review queue. In the browser, expand **Inspect calculations** under an answer to see the settlement IDs, invoice/vendor joins, outlet/channel rollups, and workbook row references behind it.

## Calculation choices

- Amounts are INR. Sales use `Daily sales → Net sales`; channel names are matched case-insensitively.
- “Paid in October” means `Aggregator payouts → Payout date` falls in October, and the received figure sums `Amount received` (blank receipts count as zero). This is a cash timing view, not an October-sales reconciliation: weekly settlement periods cross calendar months, and some payouts for October activity arrive later.
- Vendor balances and overdue status are computed from `Purchase invoices` by Vendor ID, with canonical names from `Vendors`, then checked against the `Vendor payables` snapshot dated **30 Nov 2026**. This avoids inconsistent bill-name spellings; a tie-out mismatch is called out in the answer. “Pay overdue vendors” subtracts the overdue invoice balances from the bank statement's final 30 Nov balance and assumes no other cash movements; it is a scenario, not a forecast.
- “Last month” refers to the latest month in the workbook, November 2026, not the current wall-clock month.
- Source line references identify the workbook rows used; comparison answers also name the relevant fields and filters.

## Checking the numbers

Run the focused tests:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

The tests recalculate from the detail sheets, verify all three months of outlet/channel sales against the Summary sheet, reconcile aggregator open/short balances, and check the sample answers:

| Check | Expected |
|---|---:|
| October net sales, all channels | ₹1,63,75,119.00 |
| October Zomato net sales | ₹28,83,611.00 |
| October-dated Zomato receipts | ₹23,00,066.65 |
| October-dated Zomato payout expected less received | ₹1,20,126.12 |
| Vendor payable outstanding as of 30 Nov | ₹42,11,215.50 |
| Vendor overdue aging as of 30 Nov | ₹18,60,082.70 |
| Bank closing balance on 30 Nov | ₹1,91,65,031.95 |
| Highest November net-sales outlet | Koramangala — ₹24,01,319.00 |

These are checks against this assignment's synthetic workbook, not live financial advice.

## How this targets the judging criteria

1. **Numbers first:** answers use detail rows, not prewritten totals; the test suite checks every outlet and channel for all three months against `Summary`, reconciles aggregator open/short balances, and ties invoice-level vendor amounts to the payable control. Answers state the date basis and show the source rows so a reviewer can reproduce them.
2. **Useful addition:** the review queue proactively surfaces missing/short settlements, overdue invoices, cash-UPI discrepancies, and vendor-name variants. Expandable evidence tables make the underlying records inspectable, while the cash what-if and follow-up context help answer the next operational question.

## Implementation note

Built with Copilot in VS Code. The workbook is parsed with `openpyxl`; calculations and date/ID normalization run in Python using decimal arithmetic. The browser UI and HTTP API use the Python standard library. The Telegram adapter is optional and uses the standard library's HTTPS client.
