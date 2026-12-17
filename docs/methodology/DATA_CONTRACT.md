# 🧾 Data contract

This contract defines every input the workbook accepts: where it comes from,
its layout and units, what makes it invalid, and how an import is traced.
The [calculation contracts](CALCULATION_CONTRACTS.md) refer to its datasets
and fields by name.

The workbook imports no file. Every dataset is typed on a sheet of the
workbook: the parameters and the three tables of `Params`, the four position
sheets, `OptionCharges` and `Eligibility`. The [workbook contract](WORKBOOK_CONTRACT.md)
gives the place of each on its sheet.

## Datasets

This table and the field tables are rendered from the
[machine-readable contract](#machine-readable-contract).

<!-- BEGIN generated: data-contract-datasets -->
| ID | Description | Provider | Frequency | Granularity | File or sheet | Encoding |
| --- | --- | --- | --- | --- | --- | --- |
| `DS-02` | Parameters | Typed by the user | Per reporting date for the first two fields; the others are the reference values of SRC-02 unless a what-if changes them | One record: the Value column of the parameter list, one field per row | `Params` |  |
| `DS-03` | Specific-risk charges | Typed by the user | Fixed: the reference values of SRC-02 unless a what-if changes them; the rows of the category CRR are those of SRC-04 | One row per category, rating grade and range of residual maturity; 31 rows | `Params` |  |
| `DS-04` | Maturity ladder | Typed by the user | Fixed: the reference values of SRC-02 unless a what-if changes them | One row per time band; 15 rows | `Params` |  |
| `DS-05` | FX rates | Typed by the user | Per reporting date | One row per currency, and one for gold; up to 20 rows | `Params` |  |
| `DS-06` | Interest rate positions | Typed by the user | Per reporting date | One row per debt position or derivative leg; up to 500 rows | `IRPositions` |  |
| `DS-07` | Equity positions | Typed by the user | Per reporting date | One row per position in a stock or an index; up to 500 rows | `EQPositions` |  |
| `DS-08` | Commodity positions | Typed by the user | Per reporting date | One row per position in a commodity; up to 500 rows | `COPositions` |  |
| `DS-09` | FX positions | Typed by the user | Per reporting date | One row per net position in a currency or in gold; up to 500 rows | `FXPositions` |  |
| `DS-10` | Non-delta option charges | Typed by the user | Per reporting date | One row per risk class; 4 rows | `OptionCharges` |  |
| `DS-11` | Monthly size of the business | Typed by the user | Per reporting date | One row per month end; up to 24 rows | `Eligibility` |  |
<!-- END generated: data-contract-datasets -->

A name with an extension is a file; one without is a sheet. A file is one
dataset; a sheet may hold several, one for each of its tables. *Encoding* is the
encoding the workbook reads a file in, as a Python codec name such as `UTF-8`
or `cp1252`. For a file, an empty cell (`null` in the contract) means UTF-8; a
sheet has no encoding, and its cell is always empty. The
[file-based test cases](TEST_CASES.md#file-based-cases) hold only these files.
Outside an `invalid` case, each decodes in its dataset's encoding; an
`invalid` case may hold one that does not, because that is what it tests.

## File format

No dataset of this workbook is a file, so this section and the
[reference validator](#reference-validator) apply to none until a dataset is
read from a file.

State, for each delimited text file the workbook imports, its encoding,
delimiter and decimal separator in `data-contract.json`. The rest of the
format is fixed, so that the [reference validator](#reference-validator) and
the workbook read a file the same way. In outline:

- dates are ISO 8601, `YYYY-MM-DD`;
- the first row is a header that names each column by its field name, and
  the columns may come in any order;
- a missing value is an empty cell, kept distinct from zero;
- a cell may be quoted with double quotes.

The [reference validator](#reference-validator) section gives the complete
rules, including how numbers and booleans are written, the line endings, a
blank line and a byte order mark.

A provider file in another format is converted before it reaches the
workbook, and the conversion is recorded as a *Decision* below.

## Fields

One table per dataset, after the file or sheet it is read from:

<!-- BEGIN generated: data-contract-fields -->
### `DS-02` Parameters

Read from the sheet `Params`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `as_of_date` | Date, `YYYY-MM-DD` | — | Yes | Any | Name AsOfDate. The reporting date |
| `reporting_currency` | Currency code, ISO 4217 | — | Yes | Any | Name ReportingCcy. Every result is in it; DS-05 lists it with rate 1 |
| `days_per_year` | Decimal | Days | Yes | ≥ 0 | Name DaysPerYear. Greater than 0. Reference value 365 |
| `coupon_threshold` | Decimal | Decimal fraction | Yes | ≥ 0 | Name CouponThreshold. A coupon below it uses the low-coupon time bands |
| `scaling_ir` | Decimal | Factor | Yes | ≥ 0 | Name ScalingIR. Greater than 0 |
| `scaling_eq` | Decimal | Factor | Yes | ≥ 0 | Name ScalingEQ. Greater than 0 |
| `scaling_co` | Decimal | Factor | Yes | ≥ 0 | Name ScalingCO. Greater than 0 |
| `scaling_fx` | Decimal | Factor | Yes | ≥ 0 | Name ScalingFX. Greater than 0 |
| `rwa_multiplier` | Decimal | Factor | Yes | ≥ 0 | Name RWAMultiplier. Greater than 0 |
| `vertical_disallowance` | Decimal | Decimal fraction | Yes | 0 to 1 | Name VerticalDisallowance |
| `horizontal_zone_1` | Decimal | Decimal fraction | Yes | 0 to 1 | Name HorizontalZone1 |
| `horizontal_zone_2` | Decimal | Decimal fraction | Yes | 0 to 1 | Name HorizontalZone2 |
| `horizontal_zone_3` | Decimal | Decimal fraction | Yes | 0 to 1 | Name HorizontalZone3 |
| `horizontal_adjacent` | Decimal | Decimal fraction | Yes | 0 to 1 | Name HorizontalAdjacent. Between zones 1 and 2, and 2 and 3 |
| `horizontal_zone_1_3` | Decimal | Decimal fraction | Yes | 0 to 1 | Name HorizontalZone13. Between zones 1 and 3 under the Basel regime |
| `eq_specific_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name EQSpecificRate |
| `eq_index_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name EQIndexRate. Further charge on an index under the Basel regime |
| `eq_general_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name EQGeneralRate |
| `fx_charge_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name FXChargeRate |
| `gold_code` | Text | — | Yes | Any | Name GoldCode. The code gold is entered under in DS-05 and DS-09. Reference value XAU |
| `com_directional_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMDirectionalRate |
| `com_gross_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMGrossRate |
| `regime` | Text | — | Yes | `Basel`, `CRR` | Name Regime. Basel is MAR40, CRR is Article 325(2) of Regulation (EU) No 575/2013; read without regard to case. Reference value Basel |
| `transitional_multiplier` | Decimal | Factor | Yes | 0 to 1 | Name TransitionalMultiplier. Multiplies the requirement under the CRR, on a reporting date up to TransitionalEndDate. Reference value 0.9 |
| `transitional_end_date` | Date, `YYYY-MM-DD` | — | No | Any | Name TransitionalEndDate. Must be a date under the CRR; a value other than the reference is counted by rule C08. Reference value 2029-12-31 |
| `total_own_funds` | Decimal | Reporting currency | No | ≥ 0 | Name TotalOwnFunds. Must be a number greater than 0 under the CRR, where the FX requirement is waived while the overall net open position does not exceed FXDeMinimisRate of it |
| `fx_de_minimis_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name FXDeMinimisRate. Reference value 0.02 |
| `horizontal_zone_1_3_crr` | Decimal | Decimal fraction | Yes | ≥ 0 | Name HorizontalZone13CRR. Between zones 1 and 3 under the CRR, Article 339(9)(f), in place of HorizontalZone13. Reference value 1.5 |
| `eq_index_rate_crr` | Decimal | Decimal fraction | Yes | 0 to 1 | Name EQIndexRateCRR. Charge on the net position per index under the CRR, Article 344, in place of EQIndexRate. Reference value 0 |
| `eligibility_share_325a` | Decimal | Decimal fraction | Yes | 0 to 1 | Name EligibilityShare325a. Share of the total assets that the size of the business may not exceed for the simplified standardised approach, Article 325a(1) of the CRR; a rate, 0 to 1. Reference value 0.1 |
| `eligibility_cap_325a` | Decimal | Euro | Yes | ≥ 0 | Name EligibilityCap325a. Amount that the size of the business may not exceed for the simplified standardised approach, Article 325a(1); a number greater than 0. Reference value 500000000 |
| `eligibility_share_94` | Decimal | Decimal fraction | Yes | 0 to 1 | Name EligibilityShare94. Share of the total assets that the size of the business may not exceed for the small trading book derogation, Article 94(1); a rate, 0 to 1. Reference value 0.05 |
| `eligibility_cap_94` | Decimal | Euro | Yes | ≥ 0 | Name EligibilityCap94. Amount that the size of the business may not exceed for the small trading book derogation, Article 94(1); a number greater than 0. Reference value 50000000 |
| `commodity_approach` | Text | — | Yes | `Simplified`, `Maturity ladder`, `Extended ladder` | Name CommodityApproach. The approach to commodities risk: Simplified (MAR40.72 and MAR40.73, Article 360 of the CRR), or under the CRR the maturity ladder of Article 359 or the extended maturity ladder of Article 361; read without regard to case. Reference value Simplified |
| `com_spread_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMSpreadRate. Spread rate of the maturity ladder, Article 359(1), Table 1. Reference value 0.015 |
| `com_carry_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMCarryRate. Carry rate of the maturity ladder, Article 359(5)(b). Reference value 0.006 |
| `com_outright_rate` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMOutrightRate. Outright rate of the maturity ladder, Article 359(5)(c). Reference value 0.15 |
| `com_spread_precious` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMSpreadPrecious. Spread rate of the extended maturity ladder for precious metals, Article 361, Table 2. Reference value 0.01 |
| `com_spread_base` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMSpreadBase. Spread rate of the extended maturity ladder for base metals, Article 361, Table 2. Reference value 0.012 |
| `com_spread_agricultural` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMSpreadAgricultural. Spread rate of the extended maturity ladder for agricultural products, Article 361, Table 2. Reference value 0.015 |
| `com_spread_other` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMSpreadOther. Spread rate of the extended maturity ladder for other commodities, energy included, Article 361, Table 2. Reference value 0.015 |
| `com_carry_precious` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMCarryPrecious. Carry rate of the extended maturity ladder for precious metals, Article 361, Table 2. Reference value 0.003 |
| `com_carry_base` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMCarryBase. Carry rate of the extended maturity ladder for base metals, Article 361, Table 2. Reference value 0.005 |
| `com_carry_agricultural` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMCarryAgricultural. Carry rate of the extended maturity ladder for agricultural products, Article 361, Table 2. Reference value 0.006 |
| `com_carry_other` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMCarryOther. Carry rate of the extended maturity ladder for other commodities, energy included, Article 361, Table 2. Reference value 0.006 |
| `com_outright_precious` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMOutrightPrecious. Outright rate of the extended maturity ladder for precious metals, Article 361, Table 2. Reference value 0.08 |
| `com_outright_base` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMOutrightBase. Outright rate of the extended maturity ladder for base metals, Article 361, Table 2. Reference value 0.1 |
| `com_outright_agricultural` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMOutrightAgricultural. Outright rate of the extended maturity ladder for agricultural products, Article 361, Table 2. Reference value 0.12 |
| `com_outright_other` | Decimal | Decimal fraction | Yes | 0 to 1 | Name COMOutrightOther. Outright rate of the extended maturity ladder for other commodities, energy included, Article 361, Table 2. Reference value 0.15 |

### `DS-03` Specific-risk charges

Read from the sheet `Params`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `key` | Text | — | Yes | Any | Column SR_Key, name SR_Key. Category, rating grade and maturity range joined by a vertical bar, as the workbook builds it for each position |
| `category` | Text | — | Yes | `GOV`, `QUAL`, `OTHER`, `CRR` | Column Category. Repeats the first part of the key; not read |
| `rating_grade` | Text | — | Yes | `AAA to AA-`, `A+ to BBB-`, `BB+ to BB-`, `B+ to B-`, `Below B-`, `Unrated`, `RW 0%`, `RW 10%`, `RW 20%`, `RW 50%`, `RW 75%`, `RW 100%`, `RW 150%` | Column Rating grade. Repeats the second part of the key; not read. Under the category CRR, the risk weight of the credit risk standardised approach |
| `residual_maturity` | Text | — | Yes | `Any`, `6 months or less`, `over 6 to 24 months`, `over 24 months` | Column Residual maturity. Describes the third part of the key; not read |
| `charge` | Decimal | Decimal fraction | Yes | 0 to 1 | Column Charge, name SR_Charge |
| `reference` | Text | — | No | Any | Column Reference. Not read |

### `DS-04` Maturity ladder

Read from the sheet `Params`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `band` | Integer | — | Yes | 1 to 15 | Column Band, name Ladder_Band. The row's position gives the band; the number is not read |
| `zone` | Integer | — | Yes | 1 to 3 | Column Zone, name Ladder_Zone |
| `upper_bound_high_coupon` | Decimal | Years | No | ≥ 0 | Name Ladder_UpperHigh. Inclusive. Empty: the band is open-ended, or does not exist for this coupon |
| `upper_bound_low_coupon` | Decimal | Years | No | ≥ 0 | Name Ladder_UpperLow. Inclusive. Empty: the band is open-ended |
| `label_high_coupon` | Text | — | No | Any | Name Ladder_LabelHigh. Shown on IR_Ladder |
| `label_low_coupon` | Text | — | No | Any | Name Ladder_LabelLow. Shown on IR_Ladder |
| `risk_weight` | Decimal | Decimal fraction | Yes | ≥ 0 | Column Risk weight, name Ladder_RW. 0 or more |
| `assumed_yield_change` | Decimal | Percentage points | No | Any | Column Assumed yield change (pp). For the duration method, which is not supported; not read |

### `DS-05` FX rates

Read from the sheet `Params`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `currency_id` | Text | — | Yes | Any | Name FX_Ccy. The currency code: three letters of ISO 4217, and the gold code for gold. Listed once. The reporting currency is listed |
| `description` | Text | — | No | Any | Not read |
| `fx_rate` | Decimal | Units of reporting currency per unit | Yes | ≥ 0 | Name FX_Rate. Greater than 0. The spot rate of the reporting date; 1 for the reporting currency |

### `DS-06` Interest rate positions

Read from the sheet `IRPositions`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `position_id` | Text | — | Yes | Any | Column PositionID. Unique on the sheet, without regard to case |
| `portfolio` | Text | — | No | Any | Column Portfolio. Not read |
| `instrument` | Text | — | Yes | `Bond`, `FRN`, `Swap leg`, `Future leg`, `FRA leg`, `Forward leg`, `Other` | Column Instrument, read without regard to case. A row with another value, or none, is rejected |
| `currency` | Currency code, ISO 4217 | — | Yes | Any | Column Currency. A code of DS-05, the gold code excepted |
| `direction` | Text | — | Yes | `Long`, `Short` | Column Direction |
| `position_value` | Decimal | Currency in field `currency` | Yes | ≥ 0 | Column Position value (ccy). The market value of the principal or of the notional underlying; Direction gives the sign |
| `rate_type` | Text | — | Yes | `Fixed`, `Floating` | Column Rate type |
| `coupon` | Decimal | Decimal fraction | No | Any | Column Coupon (decimal). Required for a fixed-rate position |
| `final_maturity_date` | Date, `YYYY-MM-DD` | — | Yes | Any | Column Final maturity date. Not before the reporting date |
| `next_repricing_date` | Date, `YYYY-MM-DD` | — | No | Any | Column Next repricing date (floating). Required for a floating-rate position: from the reporting date to the final maturity |
| `sr_category` | Text | — | Yes | `GOV`, `QUAL`, `OTHER`, `CRR`, `NONE` | Column SR category. NONE: no specific risk. CRR: the category of the CRR regime, the only one of the two (with NONE) that regime accepts; GOV, QUAL and OTHER are those of the Basel regime |
| `rating_grade` | Text | — | No | `AAA to AA-`, `A+ to BBB-`, `BB+ to BB-`, `B+ to B-`, `Below B-`, `Unrated`, `RW 0%`, `RW 10%`, `RW 20%`, `RW 50%`, `RW 75%`, `RW 100%`, `RW 150%` | Column Rating grade. Required unless the category is NONE. With the category, a key of DS-03. Under the category CRR, the risk weight of the credit risk standardised approach that the issuer or the security would receive, as RW 20%; a security that would receive 75% is charged as one at 100%, and a covered bond at 10% as half the category of 20% and 50% |
| `issue_id` | Text | — | No | Any | Column Issue ID (specific-risk netting). Rows with the same value are one issue; empty: an issue of its own |
| `book` | Text | — | No | `Trading`, `Non-trading` | Column Book. Blank reads as Trading. A Non-trading row is excluded before any other test of the row and counted by C17: the interest rate and equity risk of the non-trading book is outside the scope of the market risk requirement |
| `comment` | Text | — | No | Any | Column Comment. Not read |

### `DS-07` Equity positions

Read from the sheet `EQPositions`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `position_id` | Text | — | Yes | Any | Column PositionID. Unique on the sheet, without regard to case |
| `portfolio` | Text | — | No | Any | Column Portfolio. Not read |
| `market` | Text | — | Yes | Any | Column Market. The national market |
| `type` | Text | — | Yes | `Single name`, `Index` | Column Type |
| `identifier` | Text | — | Yes | Any | Column Stock or index identifier. With the market and the type, it identifies what is netted |
| `currency` | Currency code, ISO 4217 | — | Yes | Any | Column Currency. A code of DS-05, the gold code excepted |
| `direction` | Text | — | Yes | `Long`, `Short` | Column Direction |
| `market_value` | Decimal | Currency in field `currency` | Yes | ≥ 0 | Column Market value (ccy). Direction gives the sign |
| `book` | Text | — | No | `Trading`, `Non-trading` | Column Book. Blank reads as Trading. A Non-trading row is excluded before any other test of the row and counted by C17: the interest rate and equity risk of the non-trading book is outside the scope of the market risk requirement |
| `comment` | Text | — | No | Any | Column Comment. Not read |

### `DS-08` Commodity positions

Read from the sheet `COPositions`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `position_id` | Text | — | Yes | Any | Column PositionID. Unique on the sheet, without regard to case |
| `portfolio` | Text | — | No | Any | Column Portfolio. Not read |
| `commodity` | Text | — | Yes | Any | Column Commodity. Rows with the same name are netted. Never gold: a row whose commodity is the gold code is rejected |
| `direction` | Text | — | Yes | `Long`, `Short` | Column Direction |
| `quantity` | Decimal | Units of the commodity | Yes | ≥ 0 | Column Quantity. Direction gives the sign |
| `unit` | Text | — | No | Any | Column Unit. The standard unit of the quantity; not read |
| `spot_price` | Decimal | Currency in field `currency` | Yes | Any | Column Spot price (ccy per unit). The current spot price of one unit, used as entered |
| `currency` | Currency code, ISO 4217 | — | Yes | Any | Column Currency. A code of DS-05, the gold code excepted |
| `maturity_date` | Date, `YYYY-MM-DD` | — | No | Any | Column Maturity date. Read under a maturity ladder only: the expiry date of a future or forward, blank for a physical stock, which goes in the first band. Must not be before AsOfDate |
| `book` | Text | — | No | `Trading`, `Non-trading` | Column Book. Blank reads as Trading. A Non-trading row is calculated as a trading book row: Article 325(1) of the CRR and MAR12.6 put the foreign exchange and commodity risk of the non-trading book in the scope of the market risk requirement |
| `category` | Text | — | No | `Precious metals`, `Base metals`, `Agricultural products`, `Other` | Column Category. Read under the extended maturity ladder only, without regard to case: the category of Table 2 of Article 361, the same for every row of a commodity |
| `comment` | Text | — | No | Any | Column Comment. Not read |

### `DS-09` FX positions

Read from the sheet `FXPositions`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `position_id` | Text | — | Yes | Any | Column PositionID. Unique on the sheet, without regard to case |
| `portfolio` | Text | — | No | Any | Column Portfolio. Not read |
| `currency` | Currency code, ISO 4217 | — | Yes | Any | Column Currency. A code of DS-05, the gold code included. A row in the reporting currency is excluded |
| `direction` | Text | — | Yes | `Long`, `Short` | Column Direction |
| `net_position` | Decimal | Currency in field `currency` | Yes | ≥ 0 | Column Amount (ccy). The net open position in the currency; for gold, in the unit its rate is quoted for. Direction gives the sign |
| `book` | Text | — | No | `Trading`, `Non-trading` | Column Book. Blank reads as Trading. A Non-trading row is calculated as a trading book row: Article 325(1) of the CRR and MAR12.6 put the foreign exchange and commodity risk of the non-trading book in the scope of the market risk requirement |
| `comment` | Text | — | No | Any | Column Comment. Not read |

### `DS-10` Non-delta option charges

Read from the sheet `OptionCharges`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `risk_class_id` | Text | — | Yes | `IR`, `EQ`, `CO`, `FX` | Column Risk class. A label of the template, not typed |
| `description` | Text | — | No | Any | Column Description. A label of the template; not read |
| `method` | Text | — | No | Any | Column Method. The method the charge was calculated by; not read |
| `charge` | Decimal | Reporting currency | No | ≥ 0 | Column Charge (rep ccy), names OptionsIR, OptionsEQ, OptionsCO and OptionsFX. Empty: zero |
| `comment` | Text | — | No | Any | Column Comment. Not read |

### `DS-11` Monthly size of the business

Read from the sheet `Eligibility`.

| Field | Type | Unit or currency | Required | Allowed values or range | Notes |
| --- | --- | --- | --- | --- | --- |
| `month_end` | Date, `YYYY-MM-DD` | — | Yes | Any | Column Month end. The last day of a calendar month, one month after the row entered before it. A row without it is skipped. Read under the CRR regime only |
| `total_assets` | Decimal | Euro | Yes | ≥ 0 | Column Total assets (EUR). Of the institution at the month end. Must be a number greater than 0 |
| `long_325a` | Decimal | Euro | Yes | Any | Column Long 325a (EUR). The aggregated long positions of Article 325a(2); any sign, the absolute value is taken. Must be a number: 0 where there is none |
| `short_325a` | Decimal | Euro | Yes | Any | Column Short 325a (EUR). The aggregated short positions of Article 325a(2); any sign, the absolute value is taken. Must be a number: 0 where there is none |
| `long_94` | Decimal | Euro | Yes | Any | Column Long 94 (EUR). The aggregated long positions of Article 94(3); any sign, the absolute value is taken. Must be a number: 0 where there is none |
| `short_94` | Decimal | Euro | Yes | Any | Column Short 94 (EUR). The aggregated short positions of Article 94(3); any sign, the absolute value is taken. Must be a number: 0 where there is none |
<!-- END generated: data-contract-fields -->

<a id="reading-a-sheet"></a>

### How a sheet is read

The field tables give the type and the values that a
[test fixture](TEST_CASES.md#fixture-format) holds. On a sheet, the engine
reads a cell this way:

- **Fields and columns.** A field is a column of its table, in the order of
  its dataset's table above; a field of `DS-02` is the *Value* cell of its
  parameter, found by its workbook name. *Not read* marks a column that no
  calculation uses: it is there for the reader.
- **Rows.** A position table is read from the row below its header to the
  last row with a value in its first column. A row whose `position_id` is
  empty is skipped. `DS-11` is read from its first row to its last, row 28: a
  row whose `month_end` is empty is skipped, whatever its other cells hold.
- **Text and codes.** A text is read without the blanks at its ends, and a
  code or one of a list of allowed values without regard to case: `long`,
  `Long` and ` LONG ` are the same direction. Keys that group rows, such as
  `issue_id`, `identifier`, `market` and `commodity`, are compared without
  regard to case too.
- **Currencies.** A currency is valid when `DS-05` lists it, whatever its
  form: the engine does not test that a code is three letters of ISO 4217.
  Use ISO codes, and `XAU` for gold.
- **Numbers and dates.** A number is a numeric cell; a text that reads like a
  number is not one. A date is a date cell, or a number that is the serial of
  a date from 1 January 1900 to 31 December 9999: a date typed as `20311231`
  is not a date.
- **Error values.** A cell that holds an error value, such as `#N/A`, reads
  as the text `#ERROR`, and as not a number.
- **Nothing is corrected.** A value that fails a test is reported as below,
  never rounded, replaced or defaulted. An empty option charge is the one
  default: it is zero.

### In a test fixture

A [test fixture](TEST_CASES.md#fixture-format) gives the inputs of a case
as records of these datasets, and some parameters:

- **Reporting date and currency** are in the fixture's envelope,
  `reporting_date` and `reporting_currency_code`: they are `as_of_date` and
  `reporting_currency` of `DS-02`.
- **FX rates** are records of `DS-05`: the record's `id` is the currency
  code, and its input is `fx_rate`. The reporting currency is listed with
  rate 1, as on the sheet.
- **Regime and total own funds** are in the fixture's `parameters`,
  `regime_code` and `total_own_funds_amount`: they are `regime` and
  `total_own_funds` of `DS-02`, and the amount is in the reporting currency.
  They describe the institution, not a what-if. Without them the regime is
  `Basel` and the total own funds are empty.
- **Positions** are records of `DS-06` to `DS-09`, whose `id` is the
  `position_id`. **Option charges** are records of `DS-10`, whose `id` is
  the risk class.
- **Months** are records of `DS-11`, in the order of the rows of
  `Eligibility` from its first row: the first record is row 5. The dataset
  has no identifier field, so the record's `id` only names the row, such as
  the month `2026-09`, and `month_end_date` is an input like the others. Its
  amounts are in euro, which each record states as `currency_code` `EUR`.
- **An input key** is the field's name with the suffix of its unit, unless
  the name already ends in one: `position_value_amount`, `coupon_rate`,
  `currency_code`, `direction_code`, `final_maturity_date`, `issue_id`,
  `book_code`. A position without `book_code` is in the trading book.
  A quantity of `DS-08` is `quantity_count`, a whole number: a fixture
  cannot hold a fractional quantity.
- **Every other parameter**, and the tables `DS-03` and `DS-04`, have their
  reference values: a fixture cannot change them, and under the `CRR`
  regime `transitional_end_date` is its reference value. A what-if on a
  parameter is not a test case.
- A result per currency is scoped to a record of `DS-05`, a result per
  risk class to a record of `DS-10`, and a result per month to a record of
  `DS-11`.

A dataset's identifier field is its required `text` field whose name ends in
`_id`, such as `position_id` of `DS-06`. A dataset whose records a
[JSON fixture](TEST_CASES.md#fixture-format) lists has exactly one, and its
value is the record's `id`, except `DS-11`, whose rows are read in their
order.

State the unit of every amount, rate and period explicitly: a percentage, a
decimal fraction and basis points are different fields, not different
formats.

<a id="machine-readable-contract"></a>

## Machine-readable contract

[`data-contract.json`](data-contract.json), beside this guide, holds the
datasets and their fields. Edit it, never the generated tables, then run
`python tools/render_docs.py --write`. **Repository integrity** fails while a
table differs from it, and `python tools/check_data_contract.py`, which it
also runs, checks the file itself.

| Key | Holds |
| --- | --- |
| `schema_version`, `kind` | `1` and `data-contract` |
| `datasets` | One object per dataset, holding the columns of the *Datasets* table as `id`, `illustrative` (`true` or `false`), `description`, `provider`, `frequency`, `granularity`, `source` (the file or sheet) and `encoding` (a Python codec name for a file, `null` for a sheet), then `delimiter`, `decimal_separator` and `fields` |
| `delimiter`, `decimal_separator` | For a delimited text file, the one character between cells, and `.` or `,`; both `null` for a sheet or for a file of another kind |
| `fields` | One object per field: `name` (lower snake case, unique in the dataset), `type`, `unit`, `required` (`true` or `false`), `allowed` and `notes` |
| `type` | `text`, `integer`, `decimal`, `date` (ISO `YYYY-MM-DD`), `boolean` (`true` or `false`) or `currency` (three upper-case letters, ISO 4217) |
| `unit` | `null`, a text such as `Decimal fraction` or `Years`, or `{"currency_field": "<name>"}` for an amount whose currency is in a `currency` field of the same dataset |
| `allowed` | `null`; `{"values": [...]}`, texts matched exactly, for a `text`, `integer`, `date` or `currency` field; or `{"min": x, "max": y}`, either bound optional and both inclusive, for an `integer` or `decimal` field |

The file is strict JSON, with no duplicate key and no non-finite number, and
a text shown in a table cell holds no `|` and no line break.

<a id="reference-validator"></a>

### Reference validator

`python tools/check_data_contract.py --dataset DS-NN FILE...` validates input
files of a delimited text dataset against the contract.
`tools/check_test_cases.py` runs the same validator on every variant file of
a [file-based case](TEST_CASES.md#file-based-cases), except in an `invalid`
case. It reads a file this way:

- The file decodes in the dataset's encoding. A byte order mark stays part of
  the first column's name unless the encoding, such as `utf-8-sig` or
  `UTF-16`, removes it.
- The first row is a header that names each column by its field name, in any
  order. Every required field has a column.
- Each further row has one cell per column; a blank line is a row with no
  cell. LF and CRLF line endings are both read, and a cell may be quoted with
  double quotes.
- An empty cell is a missing value. Each other cell is matched whole: a
  number is written in ASCII digits, with an optional sign and the dataset's
  decimal separator, and no thousands separator, exponent, surrounding blank
  or line break; a boolean is `true` or `false`, in lower case; and a quoted
  line break makes a code, date or boolean invalid too.

It checks the layout and the values of a file, never what they mean: test a
key that must be unique, a reconciliation against control totals or a rule of
the next section in the import itself. Each finding carries one of these
codes, which keep their meaning:

<!-- BEGIN generated: data-contract-codes -->
| Code | Finding |
| --- | --- |
| `DC-ENCODING` | The file does not decode in the dataset's encoding |
| `DC-SYNTAX` | The file is not readable as delimited text, such as a quote left open |
| `DC-HEADER` | The file has no header row |
| `DC-DUPLICATE-COLUMN` | The header names a column twice |
| `DC-UNKNOWN-COLUMN` | The header names a column that is not a field of the dataset |
| `DC-MISSING-COLUMN` | A required field has no column |
| `DC-CELL-COUNT` | A row, a blank line included, has more or fewer cells than the header |
| `DC-REQUIRED` | A required field is empty |
| `DC-TYPE` | A value is not of its field's type |
| `DC-VALUE` | A value is not one of its field's allowed values |
| `DC-RANGE` | A number is outside its field's range |
| `DC-CURRENCY` | An amount is given without a currency in its currency field |
<!-- END generated: data-contract-codes -->

The codes belong to the validator. The rules below are the workbook's, and the
workbook reports its own rule IDs.

## Validation and invalid input

The workbook reports a finding with the identifier of a rule of its `Checks`
sheet, `C01` to `C17`, and, for a row, with a status text that gives the
reason. The texts are listed in the *Failure behaviour* of each
[calculation contract](CALCULATION_CONTRACTS.md).

| Rule | Rejects | Effect |
| --- | --- | --- |
| `C01` | A row of `DS-06` that fails a test: its identifier, book, currency, direction, value, rate type, coupon, dates, category or rating grade | The row is excluded and the run goes on. `IRCalc` gives the reason, `Checks` lists the row, and the status line reads `INCOMPLETE` |
| `C02` | A row of `DS-07` that fails a test: its identifier, book, market, type, stock or index, currency, direction or value | As `C01`, on `EQCalc` |
| `C03` | A row of `DS-08` that fails a test: its identifier, book, commodity, direction, quantity, spot price or currency | As `C01`, on `COCalc` |
| `C04` | A row of `DS-09` that fails a test: its identifier, book, currency, direction or amount | As `C01`, on `FXCalc` |
| `C05` | `DS-05` without the reporting currency at rate 1 | The run stops: no result is calculated, `Checks` lists the value, and the status line reads `STOPPED` |
| `C06` | A currency listed twice in `DS-05` | As `C05` |
| `C07` | A rate of `DS-05` that is not a number greater than 0 | As `C05` |
| `C14` | A value of `DS-02`, `DS-03`, `DS-04` or `DS-10` that the engine cannot use: a date that is not a date, a number that is not a number or is outside its range, a zone that is not 1, 2 or 3, an empty reporting currency or gold code, a regime that is neither `Basel` nor `CRR`, a last date of the transitional multiplier that is not a date, or total own funds that are not a number greater than 0, under the `CRR`; or a position table of `DS-06` to `DS-09` with more than 500 rows ([volume](#volume)) | As `C05` |
| `C15` | A row of `DS-11` that fails a test, under the `CRR` regime: its month end, total assets or totals | The row is excluded and the run goes on. `Eligibility` gives the reason, `Checks` counts the row, and the status line reads `INCOMPLETE`. Both approaches read `NOT ASSESSED: a row is invalid` |

Eight rules report without rejecting:

| Rule | Reports | Effect |
| --- | --- | --- |
| `C08` | A value of `DS-02`, `DS-03` or `DS-04` that differs from its reference value | A warning: the run is a what-if, calculated with the value entered |
| `C09` | An issue of `DS-06` whose rows differ in category, rating grade or currency | A warning: the issue takes the rate and the currency of its first row |
| `C10`, `C11` | More than 30 markets in `DS-07`, or more than 30 commodities in `DS-08` | A warning: `Buckets` lists the first 30, and the totals include all |
| `C12`, `C13` | A row of `DS-09` in the reporting currency; an option charge entered in `DS-10` | For information: the row is excluded, and the charge is added |
| `C16` | An approach of `DS-11` whose status is `NOT MET` or `CEASE`, under the `CRR` regime | A warning, counted once for each approach: the requirement is unchanged |
| `C17` | A row of `DS-06` or `DS-07` whose book is `Non-trading` | A warning, counted once for each row: the row is excluded, `IRCalc` or `EQCalc` gives the reason, and the run goes on. The non-trading book rows of `DS-08` and `DS-09` are calculated, and no rule reports them |

- A row is tested in the order of its contract's list, and the first test
  that fails gives the reason.
- Invalid input is reported, never silently corrected, rounded or defaulted.
- A table of `Params` whose workbook name is missing, or has another length,
  is not a finding: the run fails, and its status line reads `FAILED`
  ([status and staleness](WORKBOOK_CONTRACT.md#status-and-staleness)).
- After a run that stopped or failed, the workbook shows no result of an
  earlier run as if it were current.

## Unsupported input

The workbook cannot tell an unsupported instrument from a supported one that
it is entered as. A securitisation position or a credit derivative entered
in `DS-06` as a bond is calculated as a bond, and an index that is not well
diversified entered in `DS-07` as `Index` is charged as one. This is a
stated limit: you decide what is entered, and the
[support matrix](README.md#support-matrix) says what must not be.

What a field can exclude, the contract excludes, and the engine rejects:
`instrument` has a list of allowed values, and a commodity is never gold.

## Gaps

Where the engine does not yet do what this contract says: none. A gap is
recorded here, with its issue, when a rule of the contract is not enforced.

## Point-in-time data

Every dataset is that of the reporting date, `as_of_date` of `DS-02`: the
positions held at its close, and the spot rates and spot prices of that
date. The workbook holds one reporting date at a time and no history. It
cannot check that a rate or a position belongs to the date: you enter them
for it.

## Volume

| Dataset | Largest supported | Beyond it |
| --- | --- | --- |
| `DS-06` to `DS-09` | 500 rows each, counted from the row below the header to the last row with a PositionID, blank rows included | The run stops: no result is calculated, `Checks` lists the sheet and the rows found under `C14`, and the status line reads `STOPPED`. A table of exactly 500 rows is not stopped |
| `DS-05` | 20 currencies, gold included | The table has 20 rows |
| `DS-11` | 24 rows, from row 5 to row 28 of `Eligibility` | The sheet has 24 rows: enter the last 24 month ends |
| `DS-03`, `DS-04` | 18 and 15 rows | Fixed by `SRC-02` |
| Markets of `DS-07`, commodities of `DS-08` | Any number; 30 of each are listed on `Buckets` | The totals include all, and `Checks` warns (`C10`, `C11`) |

A run of `RunSSA_Silent` on four full sheets, 500 rows each and 2,000
positions in all, took about 12 seconds in LibreOffice 24.2.7.2 on the
project's build container: 14.2 seconds from the start of LibreOffice to the
saved file, less the 2.3 seconds of the same start and save without the run,
measured once through `tools/devbuild/lo_macro.py`. No run has been timed in
Excel.

## Lineage

No file is imported, so the workbook records no file name and no hash of a
file. What a run records, where it can be read later:

- the time of the run, on the status line of `Results`, which every output
  sheet repeats;
- a fingerprint of every input the run read, in `Results_Fingerprint`, which
  a later check compares with the sheets
  ([status and staleness](WORKBOOK_CONTRACT.md#status-and-staleness));
- the rows used and the rows rejected per risk class, on `Results`, and each
  rejected row with its reason, on `Checks`;
- the reporting date, the reporting currency and the regime, in the headline
  of `Results`;
- the commit, the time and the configuration of the build, on the `README`
  sheet.

It does not record who entered the inputs or where they came from.

## Synthetic data

The repository holds synthetic data only: no real positions, counterparties,
clients or amounts. Test fixtures say they are synthetic and how they were
made. The sample data of the template are synthetic too: I wrote them in
`tools/prototype/ssa_reference.py` to exercise each rule, and they describe
no portfolio.

## Decisions

| Date | Decision | Reason | Issue |
| --- | --- | --- | --- |
| 2026-11-16 | Every dataset is typed on a sheet; the workbook imports no file | The prototype was built so, and a simplified approach serves small books that are entered by hand | [19](https://github.com/danielep71/K-FRTB-SSA/issues/19) |
| 2026-11-16 | `Params` holds four datasets, `DS-02` to `DS-05`, and a sheet may hold several | The parameter list, the specific-risk charges, the maturity ladder and the FX rates are four tables with their own fields. A file stays one dataset | [19](https://github.com/danielep71/K-FRTB-SSA/issues/19) |
| 2026-11-16 | The contract accepts what the engine accepts: a code without regard to case and without the blanks at its ends, and any currency that `DS-05` lists | The inputs are typed by hand, and rejecting ` eur` would add findings without removing a risk. The types of the field tables are what a fixture holds | [19](https://github.com/danielep71/K-FRTB-SSA/issues/19) |
| 2026-11-16 | An unsupported instrument entered as a supported one is a stated limit; `instrument` has allowed values, and gold is never a commodity | No field can make the workbook recognise what is entered under another name. What a field can exclude, the engine is to reject | [19](https://github.com/danielep71/K-FRTB-SSA/issues/19), [44](https://github.com/danielep71/K-FRTB-SSA/issues/44) |
| 2026-11-16 | A position sheet holds at most 500 rows, and a run on more is to stop | The sheets, the formula workbook and the comparison cover 500 rows; results beyond them would have no format and no check | [19](https://github.com/danielep71/K-FRTB-SSA/issues/19), [45](https://github.com/danielep71/K-FRTB-SSA/issues/45) |
| 2026-11-16 | `DS-05` and `DS-10` have an identifier field, `currency_id` and `risk_class_id`, and the rate of `DS-05` is `fx_rate`; the amount of `DS-09` is `net_position` | A fixture lists the FX rates as records, and a result per currency or per risk class needs a record to be scoped to. A fixture's key needs a unit suffix, which `amount` alone cannot take | [20](https://github.com/danielep71/K-FRTB-SSA/issues/20) |
| 2026-11-16 | A fixture gives the reporting date and currency, the FX rates, the positions and the option charges; every other parameter has its reference value | The cases test the rules of `SRC-02`. A changed parameter is a what-if, which the workbook reports and no case needs | [20](https://github.com/danielep71/K-FRTB-SSA/issues/20) |
| 2026-11-16 | The project's datasets are numbered from `DS-02` | `DS-01` is the illustrative dataset, which the illustrative test cases still use, and an ID is never reused | [19](https://github.com/danielep71/K-FRTB-SSA/issues/19) |
| 2026-11-19 | `Other` stays among the allowed instruments of `DS-06`, and the engine rejects any value outside the list, a blank included | A debt position can be of a kind that has no value of its own, and rejecting it would force a wrong name on it; the list excludes free text, not an unlisted kind. A rejected row is reported and never calculated | [44](https://github.com/danielep71/K-FRTB-SSA/issues/44) |
| 2026-11-19 | A position table of more than 500 rows is reported under rule `C14`, which stops the run, and the rows of a table are counted from the row below its header to its last row with a PositionID | `C14` already stops the run on an input it cannot use, so no rule and no row of `Checks` is added. The span is what the engine reads and what the template formats, validates and colours: a PositionID below row 504 has no format and no check, whatever number of rows are filled | [45](https://github.com/danielep71/K-FRTB-SSA/issues/45) |
| 2026-11-21 | `DS-06` to `DS-09` have a field `book`, `Trading` or `Non-trading`, before the comment, and a blank book is the trading book. A non-trading book FX or commodity position is calculated as a trading book one, under both regimes; a non-trading book interest rate or equity position is excluded and reported by `C17`, a warning | Article 325(1) of the CRR and MAR12.6 put the foreign exchange and commodity risk of the non-trading book in the scope, and only that risk. The technical standards of Article 325(9), `SRC-09` and `SRC-10`, value those positions for the alternative approaches only, so under the simplified standardised approach the treatment as trading book positions, at the value entered, is an assumption ([`CALC-05`](CALCULATION_CONTRACTS.md), [`CALC-06`](CALCULATION_CONTRACTS.md)). A blank book keeps the existing sheets and cases as they were. An excluded row is out of the scope, not wrong: it is reported, and the run is not `INCOMPLETE` | [85](https://github.com/danielep71/K-FRTB-SSA/issues/85) |
| 2026-11-21 | A fixture may set the regime and the total own funds under `parameters`, and gives the rows of `DS-11` in their order, without an identifier field | The cases of `CALC-09` run under the `CRR` regime, which needs total own funds; the regime and the own funds describe the institution, not a what-if on a reference value. A row of `DS-11` is a month, and its place on the sheet is what the engine reads: an invalid case needs a month end that is no date | [84](https://github.com/danielep71/K-FRTB-SSA/issues/84) |
| 2026-12-07 | The illustrative dataset `DS-01` is removed, with the illustrative calculation `CALC-01`, its two test cases and the accuracy contract `ACC-01` | The project's datasets `DS-02` to `DS-11` replace it, and no case uses it any more. Its ID is not reused | [149](https://github.com/danielep71/K-FRTB-SSA/issues/149) |
