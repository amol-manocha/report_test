# Copilot Cowork + Fabric IQ — "Chat With Your Data" Demo Script

**Scenario:** You're a claims leader at an auto insurer. Copilot Cowork is connected to:
- **Fabric IQ** → the `autoclaims_sm` semantic model (claims, customers, policies, vehicles, adjusters, repair shops, claim types + 13 business measures)
- **WorkIQ** → your Outlook email and Teams chats/channels

The goal of the demo is to show a natural, conversational flow that starts with **structured data in Fabric**, layers in **unstructured context from Teams & email**, and finishes with an **action** (a polished Outlook draft) that blends both worlds.

---

## What the data looks like (cheat sheet for the presenter)

**Tables:** Claims (fact) · Customer · Policy · Vehicle · Adjuster · Repair Shop · Claim Type · Claims Measures

**Key measures:** Claim Count · Open / Closed / Backlog Count · Total / Average Claim Amount · Open & Closed Claim Rate · Coverage Limit · Coverage Utilization % · Avg Days Open

**Good demo entities:** Claim IDs start at 5001 (e.g. **claim 6915**) · customers like **Penelope Martinez** · states TX / CA · claim types Collision / Theft / Liability · statuses Open / Closed / Under Review.

> Tip: Keep the first prompts purely Fabric IQ (structured) so the audience sees clean, trustworthy numbers. Then escalate to cross-source prompts so the "wow" builds.

---

## The demo flow (4 prompts)

### Prompt 1 — Warm up: a simple portfolio question (Fabric IQ only)

> **"What's our total claim exposure right now, how many claims are open vs. closed, and what's the average claim amount? Show it as a quick summary."**

**Why it lands:** Instantly proves Copilot can answer a real business question in plain English — no DAX, no report navigation. It exercises `Total Claim Amount`, `Open/Closed Claim Count`, and `Average Claim Amount` straight from the semantic model.

**Follow-up you can ask live:**
> "Now break that total spend down by claim type and tell me which one is driving the most cost."

---

### Prompt 2 — Find the risk: ranking and outliers (Fabric IQ only)

> **"Which states have the highest total claim spend, and within the top state, which claim types and repair shops are costing us the most? Flag anything where coverage utilization is over 100%."**

**Why it lands:** Shows multi-table reasoning — Claims joined to Customer (state), Claim Type, Repair Shop, and the `Coverage Utilization %` measure — to surface *where the money and risk actually are*. This is the kind of question that normally takes an analyst and three report pages.

**Follow-up you can ask live:**
> "Of those, which claims are still open and aging the longest? Use Avg Days Open and show me the worst offenders."

---

### Prompt 3 — Drill to one customer: connect structured + a hint of unstructured

> **"Tell me everything Fabric knows about Penelope Martinez — her policy, vehicle, coverage limit, and every claim she's filed with status and amounts. Then check if I have any recent emails or Teams messages mentioning her or her claims."**

**Why it lands:** This is the pivot point of the demo. Copilot first pulls Penelope's full **structured profile from Fabric IQ** (Customer → Policy → Vehicle → Claims), then reaches into **WorkIQ** to find related emails and Teams threads. The audience sees the two data worlds start to merge around a single entity.

**Follow-up you can ask live:**
> "Is her coverage utilization a concern? Compare her claim history to the average customer."

---

### Prompt 4 — The finale: cross-source synthesis + an Outlook action

> **"Pull everything we have on claim 6915 — the data from Fabric, any emails about Penelope Martinez, and Teams discussions about her claim history. Draft an email in Outlook to my manager that states the risk and exposure and include a summary on any communications I have on Penelope Martinez or claim 6915. I want the email to be highly graphical."**

**Why it lands (the money moment):**
- **Fabric IQ** supplies the hard numbers — claim 6915's amount, status, dates, vehicle, policy coverage limit, and Penelope's overall exposure / coverage utilization.
- **WorkIQ** supplies the human context — what's been said about her in email and Teams.
- Copilot **synthesizes both** into a single risk-and-exposure narrative and then **takes action**: a ready-to-send, visually rich Outlook draft (KPI callouts, a claim timeline, a risk summary) addressed to your manager.

This is the full arc: *ask in plain English → blend structured + unstructured → produce a deliverable*, all without leaving the chat.

---

## Bonus prompts — extra "chat with your data" questions to showcase Fabric IQ value

Pick a few of these as backups or for Q&A, depending on the audience. All are answerable from the `autoclaims_sm` model.

**Executive / financial:**
- "What's our open-claim backlog count and total open exposure in dollars?"
- "What percentage of claims are closed, and how has average claim amount trended over time?"
- "Show me total claim spend by month this year and call out the biggest spike."
- "What's our average coverage utilization across all policies — are we over- or under-exposed?"

**Operational / efficiency:**
- "Which repair shops have the longest average repair days, and how many open claims are sitting with them?"
- "Compare in-network vs. out-of-network repair shops on claim volume and average cost."
- "Which adjusters have the most open claims, and does experience level correlate with faster closures?"
- "What's the average age of our unclosed claims, and which claim types age the longest?"

**Risk / segmentation:**
- "Which customers have coverage utilization over 100% — meaning their claims exceed their coverage limit?"
- "Break down claim count and average severity by vehicle type. Which vehicle types are riskiest?"
- "Which claim type has the highest average claim amount, and is it growing?"
- "Show me the top 10 most expensive open claims with customer, vehicle, and assigned adjuster."

**Customer 360 (great lead-ins to cross-source prompts):**
- "Give me a full profile for [customer name]: policy, vehicle, all claims, and total paid."
- "Does [customer name] have any claims that are open longer than average? Then check Teams and email for any discussion about them."
- "Summarize claim [ID] for me — amount, status, vehicle, repair shop, and coverage limit — and find any related correspondence."

---

## Presenter notes

1. **Start narrow, end broad.** Prompts 1–2 build trust with clean numbers; 3–4 show the cross-source magic.
2. **Narrate the source switch.** When Copilot moves from Fabric numbers to Teams/email context, say it out loud — that's the differentiator.
3. **Let the finale breathe.** The Outlook draft is the takeaway image; pause on it, scroll the graphics, and point out that the numbers came from Fabric and the context came from WorkIQ.
4. **Have entities ready.** Confirm beforehand that claim 6915 and Penelope Martinez exist in your model and that you have at least one email/Teams reference to her (seed one if needed) so the cross-source step demos cleanly.
