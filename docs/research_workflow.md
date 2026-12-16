# Research, refresh, and review in Codex

Open this repository in Codex and ask for the research in plain language. The repository instructions direct Codex to this workflow.

> Research Nike Dunk Low White/Black, men's US 9 in Good condition, on eBay and Poshmark. I can purchase it for $42 plus $6 inbound shipping. Use recent comparable sales and any currently available asks. Save verified observations, update the buy ranking, and refresh my Excel workbook.

You can also request an evidence-only refresh or an inventory update:

> Update my saved research for product P-014 from the attached seller export. I have no new sourcing offer. Keep any inaccessible listings out of the valuation and tell me which fields are missing.

> Sync my saved inventory and fee edits, then refresh the workbook. Use the attached CSV for the two new completed sales.

## Evidence intake

1. **Resolve the target.** Inspect the existing product catalogue and use its IDs when the brand, model, category, size or variant, and condition match. Register each exact target to track coverage before you have comparables. Use new IDs for distinct products and offers. Confirm purchase price and acquisition expenses before recording a sourcing opportunity. An explicit zero means the expense is known to be zero.
2. **Collect eligible observations.** Open the requested public listing detail pages where available, or use exports the user is authorized to share. Record USD item amounts, the observed listing status, and the date the source was inspected or when the user supplied a dated capture. Keep the listing date and actual sale date separate. Prefer exact completed sales and capture active asks separately. Use a stable marketplace listing ID and a public URL where possible. A removed, unavailable, or ended listing does not by itself establish a sale. A displayed ask or a strikethrough price does not establish the amount paid.
3. **Record provenance and omissions.** Use `Public Listing` for a publicly opened detail page and supply its URL. Use `Manual` for legible screenshots or copied listing data supplied by the user. Add `evidence_ref` with the private input filename and a row, page, or description that identifies the observation. Use `Authorized Export` or `Authorized API` for records from those channels. Store blank values for unpublished asking prices, sold prices, shipping, listing dates, and sale dates. An explicitly sold observation with no sale date is stored for review and stays out of recent sale metrics. A dated sale with no listing date can inform price if the sold price is known, while timing remains unavailable for that record. Keep notes on sources that could not verify the exact variant, condition, USD identity, status, or observation date.
4. **Handle unavailable sources.** Use accessible evidence from other requested marketplaces. Keep a local research note under `.local/research/` with the requested targets, pages actually checked, relevant URLs and access outcomes, any exclusions, and exactly what the user can supply to close each gap. A marketplace with no eligible observations remains an evidence gap. Do not use restricted access, fake results, inferred dates, or synthetic substitutes.

## Persist the research and refresh

Keep private files in `.local/research/`. Codex can transcribe supplied links, screenshots, or pasted records into CSV, or import normalized CSV and XLSX directly. See the [column definitions](data_dictionary.md). The refresh flags accept repeated files. For XLSX they read the active worksheet with row 1 headers. For another sheet, either normalize it first or use the corresponding `import-*` subcommand with `--sheet` and `--header-row`.

```sh
python main.py refresh \
  --targets .local/research/targets.csv \
  --comparables .local/research/observations.csv \
  --opportunities .local/research/offers.csv
```

Supply only the files you have. Use `--inventory FILE` when there are inventory additions or completed sales. The command creates the operational database when necessary, writes validated records, recomputes analysis and rankings, and refreshes `.local/Product_Sourcing_Analysis.xlsx`. Invalid inputs or workbook conflicts roll back the import batch. Keep the raw files so the same batch can be retried.

If the user has saved workbook edits, close Excel and add `--sync .local/Product_Sourcing_Analysis.xlsx` to the refresh. Sync persists edits to Purchasing Decisions, Inventory Management, and the amber inputs on Assumptions and Settings. When a workbook edit conflicts with a newer record or assumption, keep the original file, reconcile the conflicting changes, and rerun. Use a new output filename for a separate workspace or when keeping a workbook with custom sheets or formatting. Generated output is rebuilt during refresh.

Verify the CLI results, the targeted observations and saved ranking in SQLite, and the generated workbook path. Report sources checked, accepted evidence by marketplace, unavailable prices or dates, and supported decisions. If a product has prices but no offer, review the price evidence without reporting a purchase rank. If evidence is incomplete, request only the specific help that would change the decision.

## Review in Excel

- Filter **Pricing Analysis** by product, condition, marketplace, and Evidence status. Sold without date and Timed sales show why available observations may be excluded from calculations.
- Compare **Purchasing Decisions** after entering acquisition costs or changing financial assumptions. Excel recalculates modeled profit, ROI, and ranks for the selected marketplace. Refresh through the CLI to reevaluate the best marketplace with new inputs.
- Edit **Assumptions and Settings** for your seller rates, fixed fees, outbound shipping, packaging, minimum profit, and minimum ROI. Starting rates are illustrative. Confirm applicable fee tiers and shipping policy for the account and item before purchasing. Save and sync to persist the edited values in SQLite.
- Enter actual transactions in **Inventory Management** and keep realized results distinct from estimates.
