# Bid Leveler

A subcontractor quote comparison (bid leveling) tool. It lines up quotes from several subs side by side, puts them in common units, flags scope gaps and pricing problems, and shows the apples-to-apples low bid once every gap has a plug value.

It is a single static web page. There is no build step, no server and no account, and nothing is uploaded: quotes are read and leveled in your browser.

**Live demo:** https://jaddarazim01.github.io/bid-leveling-tool/ (loads a fictional sample drywall package)

![Leveled totals with the recommended low](docs/leveled-totals.png)

## What it does

- **Side-by-side leveling sheet.** Every line item from every bidder, matched by scope code (or by description when there is no code).
- **Unit normalization.** SY, MSF and squares convert to SF; MLF to LF. Unknown units are flagged.
- **Scope gaps.** An item one bidder carries and another excludes, lists as "by others", or never mentions is flagged as a gap for that bidder.
- **Plug values.** Each gap needs a plug before totals are compared. The tool suggests a reference (the average of the other bids for that item) but never fills it in on its own. Type your own number or use the reference.
- **Quantity leveling.** When a bidder's quantity is off from the others (more than 5% from the median), the bid can be leveled to the reference quantity at that bidder's own unit price. This can be turned off.
- **Other checks.** Extension (math) errors, allowances carried instead of firm prices, mismatched units, and addenda that a bidder did not acknowledge.
- **Recommended low.** Shown only once every gap has a plug, so an incomplete low bid never reads as the winner.
- **Clarifications.** A ready-to-send list of questions for each bidder, written from the flags.
- **Excel export.** A formatted .xlsx leveling sheet with live formulas. Plug cells are yellow; change one and the totals and rank recalculate. Also includes Clarifications, Flags and normalized Bid Lines tabs.
- **Alternates and qualifications** are kept out of the leveled totals and shown separately.

![Leveling sheet with flags](docs/leveling-sheet.png)

## Using it

Open `index.html` in a browser (or serve the folder from any static host, such as GitHub Pages).

1. Click **Load sample bids** to see a worked example, or **Import CSV** to load your own quotes.
2. Fill in the plug values for each scope gap.
3. Read the leveled totals and the recommended low, then send each bidder their clarifications.
4. Click **Export to Excel** for the leveling sheet.

## CSV format

One file with every bidder, one row per line item. **CSV template** in the app downloads a starter file.

| Column | Meaning |
| --- | --- |
| `bidder` | Subcontractor name |
| `scope_code` | Your code for the scope item (for example `GWB-01`). Lines with the same code are compared. Leave blank to match on description. |
| `description` | Scope item description |
| `qty` | Quantity as quoted |
| `unit` | SF, SY, MSF, SQ, LF, MLF, EA, LS, HR (common spellings work) |
| `unit_price` | Unit price as quoted |
| `total` | Line total as quoted (checked against qty × unit price) |
| `status` | Included (default), Excluded, By Others, Allowance, Alternate, or Note |
| `note` | Free text. Rows with status `Note` are the bidder's exclusions and qualifications. |

A scope code starting with `ALT`, or status `Alternate`, marks an alternate.

## Tests

The leveling logic and the Excel writer have unit tests (Node 18 or later, no dependencies):

```
node --test tests/leveling.test.js
```

## Files

- `index.html`, `styles.css`, `app.js`: the page
- `lib/leveling.js`: parsing, normalization, gap detection, plugs and leveling
- `lib/xlsx.js`: dependency-free .xlsx writer and the leveling workbook layout
- `data/sample-quotes.csv`, `data/sample.js`: the sample bids
- `tests/leveling.test.js`: unit tests
- `docs/`: screenshots

## Sample data

The sample project, companies, quantities and prices are fictional. They are meant to look like a realistic drywall, framing and acoustical ceilings package, not to represent any real bid.
