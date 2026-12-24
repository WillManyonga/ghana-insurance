# Ghana insurance data

Ghana's life and non-life insurers, from the quarterly returns published by the National Insurance Commission (NIC). Part of a set of country repositories that share one structure with the Kenya data.

**Explorer:** https://claude.ai/artifact/LuV5uZM7qyncQBAEDCDgkd

**Country profile:** [COUNTRY_PROFILE.md](COUNTRY_PROFILE.md) has the main indicators, premium by class and every insurer's premium for the latest two years, in local currency and US dollars. The explorer's Country profile page shows the same for every year, and `data/processed/country_profile.csv` holds the table. Rebuild with `python tools/country_profile.py`.

**Registered companies:** the explorer lists insurers and reinsurers by year on one page, and brokers and other licensed firms on another, one type at a time. `reference/register.csv` holds the names as printed, with the source; `reference/register_counts.csv` holds the numbers the regulator (or insurers' federation) published; `data/processed/register.csv` is the joined table. `reference/register_aliases.csv` holds the names joined by hand (renames and spellings); correct it there if a link is wrong. The `basis` column says where a name comes from: `register` is a printed list for that year, `filings` or `returns` means the insurer reported figures for the year (used when no list is available, so a licensed company that did not report is missing), and `licence_date` means the year was worked out from the licence date on a later list (so companies that have since closed are missing). Individual agents are counted, not named. Rebuild with `python tools/register.py`.

**Filled gaps (asterisk):** for a year with no published list of a type of company, a company is added when it is on both the last list before the gap and the first list after it. These rows have the basis `filled` and carry an asterisk in the explorer. Gaps longer than two years are left empty; the limit is in `reference/register_options.csv`. A firm that joined or left inside the gap is missing, so the filled number is a minimum. An insurer left off a published list is also added if it reported figures for that year and is in the data before and after. Filled rows are never used to work out who joined or left. Used for two life insurers missing from the November 2020 list (Vanguard Life and GN Life, now Aster Life).

## What is here

NIC's market report workbooks for Q3 2026 (life and non-life). Each holds one sheet per quarter since Q1 2013, by insurer: premium, claims or benefits, expenses, commission, assets, and from 2021 premium by class, investment income and profit. The 2020 annual report adds market premium for 2010 to 2012 and profit by insurer for 2016 to 2020.

22,178 values on standard lines, 59 insurers, 2010 to 2026.

| File | What it is |
|---|---|
| `reference/figures.csv` | Every figure taken from the reports, with file, page and table |
| `data/processed/life_consolidated.xlsx` | Everything for Excel |
| `data/processed/life_annual_by_company.csv` | Per insurer, year and line: premium, claims, ratios, share, rank |
| `data/processed/life_market_by_line.csv` | The market per year and line |
| `data/processed/life_standard.csv.gz` | Every value on standard lines, in local currency and US$ |
| `data/raw/` | The source reports, with links and checksums in `manifest.csv` |
| `validation/` | Checks and coverage |

File names keep the `life_` prefix used in the Kenya repository; the `line` column gives the segment (`nl_` = non-life).

## Read this before using the data

- Source: NIC's market report workbooks for Q3 2026, which hold every quarter since Q1 2013 by insurer. NIC says the returns are unaudited. Market premium for 2010 to 2012 and profit by insurer for 2016 to 2020 come from its 2020 annual report.
- Quarters are year to date: Q3 2026 is January to September.
- IFRS 17: from 2024 NIC prints insurance revenue, not gross premium, and incurred claims before reinsurance recoveries. Premium, claims and ratios before and after 2024 are not comparable. Life revenue leaves out savings deposits.
- Life claims to 2023 are all net benefits paid to policyholders, including maturities and surrenders, so the life ratio is a benefits ratio, not a risk loss ratio. NIC does not print claims by class, so a group risk loss ratio cannot be worked out.
- Life classes by insurer start in 2021. Universal, unit-linked, term, whole life, endowment, critical illness and disability products are grouped as individual life; group life and credit life are separate.
- Life net premium is left out: NIC prints it for 2019 and 2020 only, and for many insurers it is risk premium only. Life ratios divide by gross premium.
- Life commission for the full year 2021 is left out: that column in NIC's sheet does not match its own total. In nine other cases an insurer's classes contradict its total and the classes were left out (reference/dropped_classes.csv).
- Commission from 2024 is acquisition cash flow, and management expenses are the non-attributable expenses.
- Not every insurer files every quarter. SIC Life, Hollard Life and Vanguard Life have no Q4 2024 return, so life totals for 2024 are too low. The full list is in reference/no_year_end_return.csv.
- 2015 life totals include about GHS 30m that no listed insurer explains: Metropolitan Life is missing from those four sheets.
- The Ghana Oil and Gas Insurance Pool (GHS 248m in 2020) is in NIC's annual report but not in the quarterly workbooks, so it is in the 2010 to 2012 totals only.
- Renamed insurers are one line. NIC's own tables confirm GN to Aster and Donewell to Pinnacle; UT to miLife, Capital Express to Exceed and Metropolitan to Emple are inferred from the order of the tables.

## Checks

| Check | Pass |
|---|---|
| Classes add up to the insurer's or market's total | 919 of 923 |
| Insurers or classes add up to the printed total | 998 of 1020 |

The totals that miss are NIC's own: the 2015 life sheets leave out an insurer that is in the total, Q3 2017 leaves one out of the total, and Q2 2018 expenses do not add up. `reference/audited_vs_quarterly_premium_ghs_m.csv` compares year-end premium with the 2020 annual report. It also shows that the annual report's table 13 has the 2020 figures of Glico Life, GN Life and Ghana Union Life in the wrong rows.

## Rebuild

```bash
pip install -r requirements.txt
python tools/build_figures.py   # reads data/raw into reference/figures.csv (needs poppler-utils)
./run_all.sh                    # figures.csv to all outputs
python -m pytest -q tests
```

To add a report: put it in `data/raw/`, add its tables to `tools/build_figures.py`, and run the three commands. Figures are the regulator's; check them against the source page before relying on one.
