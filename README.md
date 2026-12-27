# Morevy - Plugins for AI tools

**Morevy for Claude.** For the person who has to explain the number. You own the math. AI explains it.

Reconciled SaaS metrics & revenue modeling.

Version: 1.1.2 · License: MIT.

## ❌ Without Morevy

You paste your billing file into an AI chat. The AI does the math. You get:

- ❌ Totals that can be wrong, with no way to check
- ❌ A new answer each time you ask
- ❌ Churn and growth counted a new way each time

## ✅ With Morevy

Morevy does the math and checks it. Claude reads the numbers and explains them. Your chat shows the same number as Morevy.

> How did our MRR do in March?

> Which customers left in March, and how much did each take?

> How was March counted?

Ask for a short update for your boss, and one answer looks like this. The figures and names are made up:

> **March 2026 update**
>
> MRR rose \$12.4K in March 2026, to \$516.4K.
>
> - MRR is the monthly value of customers' active recurring fees, such as subscriptions, retainers, maintenance plans and minimum usage fees. Example: a yearly plan counts as one twelfth each month, even if the customer pays in full, once a year. It ended at \$516.4K.
> - New customers added \$18.2K. Northwind Trading Co was the biggest, at \$4.2K.
> - Churn took away \$9.1K. Churn means a customer had revenue last month and none this month. Harbor Lane Studio was the biggest, at \$3.0K.
>
> **One thing to watch:** Contraction took away \$4.6K, from 9 customers who paid less.
>
> Morevy · March 2026 · covers January 2026 to March 2026 · version "March reviewed" · signed · every check matches

The last line is the receipt: the month, the version, and the check result.

Works in Claude (browser, desktop, phone), Cowork and Claude Code:

- **The connector:** reads your numbers.
- **The plugin:** adds four guides: figures, metrics, reports and models.

**Soon:** ChatGPT, Codex, Gemini and Antigravity.

## 🚀 Get started

> **Note:** You can connect with a paid Morevy plan, a free closed-month diagnostic workspace, or Morevy's sample workspace (`demo`) when open. You just sign in with a verified email.

Add Morevy from its Claude directory listing. Then connect the Morevy connector when Claude asks you to sign in. Say `demo` to explore Morevy's sample SaaS workspace, or `owner` once your own closed month is ready. Morevy's help page has the steps for Claude, Cowork and Claude Code.

## 🔎 Prove it

You do not have to take the answer on trust. Try this test.

1. **Pick a month you know.** Choose one whose MRR or churn you can check by eye.
2. **Ask for the answer.** Ask: "What changed in March?" Use the month you picked in place of March.
3. **Compare it with Morevy.** Open the same month in Morevy, on the version the receipt names. The MRR at the end of the month and each movement should match. If a figure differs, check the version first. Then ask Claude to show the figure again.
4. **Read the receipt.** Check the version and the check result. If a check did not match, Claude says so before the numbers.

## 💡 Tips

### Name a month

No month named? Morevy uses the latest one.

> How did churn look in February?

### Name a client

Have clients in Morevy? Say their name.

> Give me the March rundown for Acme.

### Ask for a report or a model

> Write a short update for my boss on March.

> Build me an Excel model of all my months, by region and plan.

### A review needs your yes

> **Note:** Reading your numbers doesn't use your plan. If Morevy hasn't reviewed a month yet, Claude can ask it to. That uses your plan, so Claude tells you the cost and waits for your yes.

## 🧰 Available tools

These only read. They don't use your plan.

- about_morevy: what Morevy can do
- list_workspaces: your workspaces and clients
- pick_report: pick a workspace and a month from lists
- get_month_movement: what moved in a month, and if the totals add up
- get_movement_drivers: which customers caused a change
- get_month_metrics: the month's main numbers
- get_retention: who stayed, by when they joined
- get_customer_history: one customer, month by month
- get_actuals_table: many months in one table, for a spreadsheet
- get_month_rulings: answers the owner gave about the month
- get_month_versions: the saved versions of a month
- get_rules_applied: the rules used to count the month

These two run Morevy's review on a month. Claude asks you first.

- check_figures: if a month is reviewed, and what a review would cost
- work_out_figures: reviews the months you said yes to

> **Note:** None of these tools can change your data.

## 🚫 What Morevy will not do

Morevy gives you the number and what moved. It stops there, on purpose.

- **No score or grade.** It never says a number is good or bad. It does not know what good looks like for your company.
- **No benchmark.** It puts no other company's or industry's figure beside yours. Most published figures do not say how they were counted.
- **No reasons.** It says who left or paid less, not why. Morevy does not know why.
- **No forecast, and no future lifetime value.** A forecast in a model is yours. Lifetime value is the revenue so far.
- **No edits.** Morevy can review a month, but no tool can change your figures.

## 📚 Included guides

They work in Claude, Cowork and Claude Code.

- **Figures:** how to ask Morevy, and never guess a number.
- **Reports:** how to write a monthly rundown or a short note.
- **Models:** how to build an Excel model that checks back to Morevy.
- **Metrics:** what each number means, and how it can go wrong.

## 📤 What it sends

- **To Morevy:** the workspace, month and customer you asked about, and any months you say yes to.
- **To Claude:** the numbers you asked for, with real customer names and amounts.

> **Note:** Once numbers are in your Claude chat, Claude's terms cover them, not Morevy's. See section 6.7 of Morevy's data processing addendum, on Morevy's website.

## 📦 About this repo

This repo holds Morevy's server location and the four guides. It runs nothing on your computer. Morevy does the math on its own servers. That code is not here.

> **Note:** Morevy writes the guides. Changes made here get replaced. To suggest one, use the contact details on Morevy's listing page.

Found a security problem? Use the security contact on Morevy's listing page or website.

## 📄 License

MIT.

---

*Computed. Checked. Explained.*
