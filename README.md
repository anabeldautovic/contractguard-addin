# ContractGuard

A Microsoft Word add-in that helps lawyers review a contract that comes back from a supplier.

When a supplier returns a contract with their own edits, the lawyer has to find every change and decide what to do with it. ContractGuard does the first pass: with one click it finds what changed compared with the company's standard template, checks each change against a rulebook, and adds a comment with a suggestion right in the document. The lawyer stays in Word and makes every decision.

## How it works

1. Open the supplier's contract in Word and click **Review with ContractGuard**.
2. ContractGuard detects which template version the contract is based on (or says so if it isn't based on the template at all).
3. It compares the text clause by clause and lists every change in the side panel.
4. Each change is checked against the rulebook and gets a suggestion: **Accept**, **Reject** or **Escalate**. Changes no rule covers are marked **You decide**.
5. A Word comment is added to each change, with the rule, the template's position and a short quote of what changed.
6. The lawyer clicks Accept, Reject or Escalate for each change. Reject restores the template text as a tracked change, and **Go back** undoes a decision.

ContractGuard never accepts anything on its own. It uses fixed rules, not an AI model, and the contract never leaves the computer.

You can also upload an earlier negotiation round to compare against it instead of the template.

## The rulebook

The rulebook has 9 rules, of two kinds:

- **Hard checks**: coded rules with clear limits, for example payment terms, liability caps or warranty periods.
- **Playbook entries**: plain-language positions, for example on insurance, confidentiality or the code of conduct.

Each rule shows the company's position, what to do if the supplier changes it, and where it applies in the current contract. The rules are a draft for illustration.

## Files

| File | What it is |
|---|---|
| `manifest.xml` | Tells Word the add-in's name, button and web address |
| `taskpane.html`, `taskpane.js`, `taskpane.css` | The side panel in Word (built with Office.js) |
| `rules.js` | The rulebook and the review logic |
| `template.js` | The contract templates, word for word |
| `samples/` | Example Word documents to try it with |
| `INSTALL.md` | How to install the add-in in Word |

The templates are the public General Conditions of Purchase of OMV (January 2026 and November 2025), from [omv.com](https://www.omv.com/en/company/our-strength/supplier-center/general-conditions-of-purchase-at-omv).

## Try it

The add-in is hosted with GitHub Pages at https://anabeldautovic.github.io/contractguard-addin/. Follow [INSTALL.md](INSTALL.md), then open one of the samples:

- `supplier-example1.docx`: one change (payment 60 → 30 days)
- `supplier-tough-round.docx`: 12 realistic changes, including a liability cap hidden in the insurance clause
- `supplier-nov2025-based.docx`: based on the older November 2025 template
- `supplier-own-terms.docx`: the supplier's own terms, not based on the template (ContractGuard stops)
- `round1-omv-sent.docx` + `round2-supplier.docx`: upload round 1 to compare round 2 with it
- `omv-template.docx`: the unchanged template

Works in Word on the web. No build step: it's a static site.
