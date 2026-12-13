# Promo

Find out which customers came back to claim a promotion.

Promo matches the customer list you sent a promotion to against your POS / sales export (by phone number) and produces an Excel report: every customer's name, contact number, and **Claimed: Yes / No / Check**.

- **Open the app:** https://nice-promotion.github.io/promo-claim-checker/
- Runs entirely in the browser. Open `Promo.html` (keep the `lib` folder beside it). No install, no internet needed.
- Your files are never uploaded or changed.
- Step-by-step guide: [How to use Promo.md](How%20to%20use%20Promo.md)
- Practice files and a sample report: `Test Run/` (made-up data)

Real customer files belong in `Input/`, which is excluded from this repository.

## Files

| Path | What it is |
|---|---|
| `Promo.html` | The app |
| `lib/promo-core.js` | Matching logic and Excel report builder |
| `lib/xlsx.full.min.js` | SheetJS 0.20.3, reads and writes Excel files |
| `Test Run/` | Practice customer list, sales export and sample report |
