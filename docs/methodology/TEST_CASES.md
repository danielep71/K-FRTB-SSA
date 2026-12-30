# 🧪 Numerical test cases

How the numerical test cases are written: the files, the inputs and their
units, the expected results and their provenance, tolerances, case
categories, invalid inputs, and when a rule counts as validated. A case
tests one [calculation contract](CALCULATION_CONTRACTS.md), with inputs laid
out as the [data contract](DATA_CONTRACT.md) defines, against values whose
provenance the [source register](SOURCES.md) records. The
[validation plan](VALIDATION_PLAN.md) says which cases each calculation needs.

`python tools/check_test_cases.py` checks the format, and **Repository
integrity** runs it ([checking](#checking)). It never runs a calculation.

## Files

A case is one fixture and one expected-result file. The fixture takes one of
two forms:

| File | Holds |
| --- | --- |
| `tests/fixtures/<case-id>.json` | A JSON fixture: synthetic inputs as records, grouped by dataset |
| `tests/fixtures/<case-id>/` | A [file-based case](#file-based-cases): a `case.json` manifest and one directory per variant, holding input files |
| `tests/expected/<case-id>.json` | Expected results, each with its provenance |
| `tests/derivations/<name>.py` | Optional: a script that computes expected values from the documented method, separately from the code under test |
| `tests/accuracy/contracts.json` | Optional: the [accuracy contracts](#accuracy-contracts), each stating the worst error a calculation guarantees over a set of cases |
| `tests/independent/adapters.json` | Optional: the [adapters](#independent-implementations) that run an independent implementation on the cases, with their scripts beside it |

- Use a **JSON fixture** to test a calculation: its inputs are values, already
  read. Use a **file-based case** to test the import of the files the
  [data contract](DATA_CONTRACT.md) defines, where the file itself matters:
  delimiters, headers, encodings, decimal separators, line endings, a
  malformed line, or a reconciliation against control totals.
- Case IDs are lowercase kebab-case, equal to the file or directory names,
  and never reused. A case has one form, never both.
- A case whose expected values are all `illustrative` starts with
  `illustrative-`, and only such a case may.
- Every fixture has an expected file, and every expected file a fixture.
- JSON files are UTF-8, stored with LF. All data is **synthetic**: never real
  positions, counterparties, clients, amounts or market data.

Every case of this repository is a JSON fixture: no dataset is read from a
file yet, so no case has the file-based form.

The project's cases are 52 JSON fixtures, on the calculations `CALC-02` to
`CALC-09`:

| Cases | Category | Expected values |
| --- | --- | --- |
| `mar40-61-table-9` | `nominal` | `published`: the overall net open position and the requirement of the example of table 9 of MAR40.61 of `SRC-02`. Its other values are `illustrative` |
| `bcbs119-c2-maturity-method` | `nominal` | `published`: the weighted position of each leg, the vertical disallowance, the horizontal disallowance within zone 1, the net position charge and the charge of the worked example C.2 of `SRC-03`, general market risk of interest rate instruments by the maturity method. Its time bands, and the disallowance between zones, which sums two printed values, are `illustrative` |
| `mar40-27-vertical-disallowance` | `nominal` | `published`: the two weighted positions and the vertical disallowance of the example of MAR40.27 of `SRC-02`. Its other values are `illustrative` |
| `illustrative-sample-…`, six cases, and `illustrative-option-charges` | `nominal` | `illustrative`: the template's sample portfolio, one case per calculation |
| `illustrative-ir-time-band-limits`, `illustrative-ir-specific-risk-maturity-limits`, `illustrative-eq-matched-positions`, `illustrative-co-matched-positions`, `illustrative-fx-one-sided-positions`, `illustrative-requirement-fx-and-options-only` | `boundary` | `illustrative`: the limits of the bands, positions that offset in full, a zero amount, a risk class without positions |
| `illustrative-ir-book`, `illustrative-eq-book`, `illustrative-co-book` and `illustrative-fx-book` | `boundary` | `illustrative`: a trading book row, a row with no book and non-trading book rows in each risk class: excluded for interest rate and equity, calculated for commodities and FX |
| `illustrative-invalid-ir-positions`, `-eq-`, `-co-` and `-fx-positions` | `invalid` | `illustrative`: the status of a row for each input rule a JSON value can break, a book that is neither value and the category `CRR` under the Basel regime among them, and of a non-trading book row that breaks a later rule |
| `illustrative-crr-ir-specific-risk`, `illustrative-crr-maturity-method-c2`, `illustrative-crr-sample-equity` and `illustrative-crr-sample-requirement` | `nominal` | `illustrative`: under the `CRR` regime, a row at each risk weight of Article 336, `CALC-02`; and the positions of `bcbs119-c2-maturity-method`, `illustrative-sample-equity` and `illustrative-sample-requirement`, each debt security in the risk weight whose rates are those of its Basel category, so that each value that differs from that of the Basel case is the effect of a rule of the CRR: 150% between zones 1 and 3, no charge on an index, the transitional multiplier |
| `illustrative-crr-fx-de-minimis-limit`, `illustrative-crr-fx-above-de-minimis`, `illustrative-crr-transitional-end-date` and `illustrative-crr-after-transitional-end-date` | `boundary` | `illustrative`: under the `CRR` regime, the positions of `mar40-61-table-9` with total own funds whose 2% equals the overall net open position and is just below it; and the positions of `illustrative-requirement-fx-and-options-only` on the last date of the transitional multiplier and the day after it |
| `illustrative-invalid-crr-ir-positions` | `invalid` | `illustrative`: under the `CRR` regime, the status of a row for each test of the category and the risk weight, and of a row that fails an earlier test |
| `illustrative-crr-regime-in-lower-case` and `illustrative-crr-zero-own-funds` | `boundary` | `illustrative`: the positions of `mar40-61-table-9` with the regime written `crr`, which is read as `CRR` and gives the values of `illustrative-crr-fx-de-minimis-limit`; and under the `CRR` regime with total own funds of 0, which stop the run |
| `illustrative-invalid-fx-rate-not-positive`, `-rate-not-a-number`, `-currency-listed-twice`, `-reporting-currency-missing` and `-reporting-currency-rate` | `invalid` | `illustrative`: the positions of `mar40-61-table-9` with one unusable row of the FX table: a rate of 0, a rate that is text, JPY listed twice, no row for the reporting currency and the reporting currency at rate 2; each run stops, under rule `C07`, `C06` or `C05`, and expects the status line alone |
| `illustrative-invalid-regime` and `illustrative-invalid-crr-own-funds` | `invalid` | `illustrative`: the positions of `mar40-61-table-9` with a regime that is neither `Basel` nor `CRR`, and under the `CRR` regime with no total own funds; each run stops. A stopped case expects one output, `run_status`: the status line of `Results` without the time of the run that ends it |
| `illustrative-eligibility-sample-months` and `illustrative-eligibility-basel-regime` | `nominal` | `illustrative`: under the `CRR` regime, the template's 24 sample months, `CALC-09`, with the status of every month, the figures of the last and the status and restart condition of each approach; under the Basel regime, the status that assesses nothing |
| `illustrative-eligibility-limits` and `illustrative-eligibility-events` | `boundary` | `illustrative`: a size of the business equal to the share of the total assets or to the amount, and one euro above it; a run of two and of three months, and a count of six and of seven |
| `illustrative-crr-co-maturity-ladder` and `illustrative-crr-co-extended-ladder` | `boundary` and `nominal` | `illustrative`: under the `CRR` regime, the maturity ladder of Article 359, `CALC-05`: a row in each band, terms of exactly one and three years, a position carried over several bands, an open position that changes sign, and the open positions of two bands matched against a later one, the older first; and the extended ladder of Article 361, a commodity of each category of its Table 2, with the approach and the categories typed in other cases |
| `illustrative-invalid-crr-co-ladder-rows` | `invalid` | `illustrative`: under the extended ladder, the status of a row for each test of the maturity date and the category, both rows of a commodity given two categories, and the charges of the rows that remain, a row maturing on `AsOfDate` among them |
| `illustrative-invalid-co-approach` and `illustrative-invalid-co-ladder-under-basel` | `invalid` | `illustrative`: an approach to commodities risk that is none of the three, and the maturity ladder under the Basel regime; each run stops |
| `illustrative-invalid-eligibility-months` | `invalid` | `illustrative`: the status of a month for each test of a row of `DS-11` a JSON value can break, and the status of each approach while a row is invalid |

`tests/derivations/ssa.py` computes every expected value from the
calculation contracts. Two runners compare the workbook with them: the
`cases` suite of the [test harness](TEST_HARNESS.md#the-projects-suites),
`tests/modules/TEST_Cases.bas`, which `tools/prototype/case_suite.py` writes
from the cases and which runs in Excel; and
`python3 tools/prototype/run_cases.py`, which runs the cases on the engine in
LibreOffice and looks each expected value up in the workbook. The `cases`
suite passed in Excel 16.0 build 20527, 64-bit, on the workbooks built from
`2a195ee` ([tested environments](../../INSTALLATION.md#%EF%B8%8F-host-policy))
and from `f8168db`, the release candidate of 0.3.0
([certification](https://github.com/danielep71/K-FRTB-SSA/issues/166)), and
with all 52 cases, those of the maturity ladders included, on the workbooks
built from `a5511a6` and, in build 20625, from `0cbca59`. The
`illustrative` values validate no rule, because their derivation is the
project's own, and LibreOffice is not a supported host. The `published`
values of the three published cases, which passed on `f8168db`, make seven
rows of the [traceability table](VALIDATION_PLAN.md#traceability)
*Validated*: steps of `CALC-03` and `CALC-06` under the Basel regime.

Three [accuracy contracts](#accuracy-contracts) cover a calculation of the
project. `ACC-02` is on the overall net open position and the requirement of
the FX calculation, `CALC-06`: its calibration case is `illustrative-sample-fx`
and its holdout case `mar40-61-table-9`, whose two values are published.
`ACC-03` is on the weighted positions, the vertical and within-zone
disallowances, the net position charge and the charge of the maturity
method, `CALC-03`: its calibration case is
`illustrative-sample-ir-general-market-risk` and its holdout cases
`bcbs119-c2-maturity-method` and `mar40-27-vertical-disallowance`, whose
values are published. `ACC-04` is on the transitional factor, the
requirement and the risk-weighted assets of `CALC-08` under the `CRR` regime:
its calibration case is `illustrative-crr-sample-requirement` and its holdout
cases `illustrative-crr-transitional-end-date` and
`illustrative-crr-after-transitional-end-date`, whose values are all
`illustrative`. All three are drafts and cannot be frozen yet: a frozen
contract needs three holdout cases whose values are `published` or
`independent`, and the project has one for `CALC-06`, two for `CALC-03` and
none under the `CRR` regime, for which no published worked example and no
independent implementation was found
([issue 47](https://github.com/danielep71/K-FRTB-SSA/issues/47),
[issue 86](https://github.com/danielep71/K-FRTB-SSA/issues/86);
[the search](SOURCES.md#published-examples-of-the-crr-regime)). Their
results are those the `cases` suite records in an Excel run, in
`cases-results.json`.

<a id="fixture-format"></a>

## Fixture format

```json
{
  "schema_version": 1,
  "kind": "test-fixture",
  "id": "mar40-61-table-9",
  "synthetic": true,
  "description": "What the case exercises, in one sentence",
  "category": "nominal",
  "calculation": "CALC-06",
  "reporting_date": "2026-09-30",
  "reporting_currency_code": "CHF",
  "datasets": {
    "DS-05": [
      {"id": "CHF", "inputs": {"fx_rate": 1.0}},
      {"id": "JPY", "inputs": {"fx_rate": 1.0}}
    ],
    "DS-09": [
      {"id": "T9-JPY", "inputs": {"currency_code": "JPY", "direction_code": "Long", "net_position_amount": 50}}
    ]
  }
}
```

| Rule | Detail |
| --- | --- |
| Envelope | `schema_version` (1), `kind` (`test-fixture`), `id`, `synthetic` (`true`), `description`, `category`, `calculation`, `reporting_date`, `reporting_currency_code` and `datasets` are required, and `parameters` is optional; no other key is allowed. An `invalid` case relaxes this for the calculation inputs ([invalid inputs](#invalid-inputs)) |
| Parameters | A non-empty object of the parameters the case sets, keyed as `inputs` are; an `_amount` is in `reporting_currency_code`. The data contract says which parameters a fixture may set ([in a test fixture](DATA_CONTRACT.md#in-a-test-fixture)); every other has its reference value |
| Calculation | A `CALC-` ID declared by a heading of the [calculation contracts](CALCULATION_CONTRACTS.md) |
| Datasets | A non-empty object whose keys are `DS-` IDs declared in the *Datasets* table of the [data contract](DATA_CONTRACT.md); each holds a non-empty list of records |
| Records | Each record has an `id`, unique in the fixture, and an `inputs` object. The `id` is the value of the dataset's identifier field, its required `text` field whose name ends in `_id`, such as `position_id` of `DS-09` ([fields](DATA_CONTRACT.md#fields)), so `inputs` leaves that field out; it holds every other field the case needs. A dataset without an identifier field, whose rows are read in their order, takes its records in that order, and its `id` names the row ([in a test fixture](DATA_CONTRACT.md#in-a-test-fixture)) |
| Inputs | Keys are lower snake case and end in a unit suffix (below). The field tables of the data contract decide which fields exist; a key is the field's name with the suffix of its unit, unless the name already ends in one, so `net_position` and `currency` of `DS-09` are `net_position_amount` and `currency_code`. Input files of a [file-based case](#file-based-cases) keep the field names of the data contract |
| Currencies | `reporting_currency_code` is the currency of results. A record whose `inputs` hold an `_amount` key also holds `currency_code`, the currency of all its amounts, so a currency mismatch is always visible |
| Illustrative entries | A `CALC-` or `DS-` ID marked *Illustrative* in its guide may be used only by an `illustrative-` case |

**Unit suffixes.** A key without one of these suffixes is rejected:

| Suffix | Value |
| --- | --- |
| `_amount` | Number in the record's `currency_code`, unscaled |
| `_rate`, `_weight`, `_factor` | Decimal number: `0.05`, never `5` meaning 5 % |
| `_years` | Number of years |
| `_count` | Whole number, at least 0 |
| `_date` | Text, ISO `YYYY-MM-DD` |
| `_flag` | `true` or `false` |
| `_code` | Text code; one ending `currency_code` is three upper-case letters (ISO 4217) |
| `_id` | Text identifier |

`null` means not applicable. Files are strict JSON, with no duplicate key,
and numbers are finite in every category: `NaN`, `Infinity` and a number that
overflows to infinity, such as `1e400`, are rejected. Test a non-finite input
in a VBA test module instead.

<a id="file-based-cases"></a>

## File-based cases

```text
tests/fixtures/<case-id>/
├── case.json
├── crlf-line-endings/
│   └── positions.csv
└── lf-line-endings/
    └── positions.csv
```

- **Manifest.** `case.json` holds the keys of a [JSON fixture](#fixture-format)
  with `kind` `test-file-fixture`, and with `datasets` as a list of the `DS-`
  IDs of the file datasets the case reads instead of records. Its `id` is the
  directory name. Every key is checked in every category, `invalid` included.
- **Variants.** Each other entry is a directory, one import of the case, named
  in lowercase kebab-case. It holds only files that the *Datasets* table of
  the data contract names for the manifest's datasets. A variant may omit a
  file, for example to test a missing input.
- **Encoding.** Each file decodes in the encoding the *Datasets* table gives
  its dataset, UTF-8 by default. An `invalid` case may hold a file that does
  not, because that is what it tests.
- **Content.** Outside an `invalid` case, each delimited text file passes the
  [reference validator](DATA_CONTRACT.md#reference-validator) of the
  machine-readable data contract: its header names the dataset's fields, and
  each value has its field's type and lies within its allowed values or range.
- **Bytes.** Git stores variant files byte for byte and reports no
  white-space error in them, and editors leave them as they are
  (`.gitattributes`, `.editorconfig`). A file keeps its line endings, final
  newline and trailing blanks, so a case can test them.
- **Expected file.** It has `variants` instead of `outputs`: an object with one
  key per variant directory, each holding a non-empty list of
  [outputs](#expected-format). A variant without expected outputs, or expected
  outputs without a variant, fails. A record `scope` names a dataset of the
  manifest and a text locating the record, such as a line number or a key,
  because the records are rows of the files.

```json
{
  "schema_version": 1,
  "kind": "test-expected",
  "fixture": "<case-id>",
  "variants": {
    "crlf-line-endings": [{"quantity": "<quantity>", "...": "..."}],
    "lf-line-endings": [{"quantity": "<quantity>", "...": "..."}]
  }
}
```

The other rules are the same for both forms. The category applies to every
variant, so an `invalid` case needs a `_status` text output in each variant.

<a id="expected-format"></a>

## Expected-result format

```json
{
  "schema_version": 1,
  "kind": "test-expected",
  "fixture": "mar40-61-table-9",
  "outputs": [
    {
      "quantity": "fx_charge",
      "scope": null,
      "rule": "CALC-06.3",
      "value": 26.8,
      "unit": "CHF",
      "tolerance": {"absolute": 0.05, "relative": 0},
      "reference": {
        "class": "published",
        "source": "SRC-02",
        "locator": "MAR40.61, table 9",
        "derivation": "Why the value exists and how it was obtained",
        "script": null,
        "derived_by": "Name",
        "reviewed_by": null,
        "date": "2026-11-02"
      }
    }
  ]
}
```

| Rule | Detail |
| --- | --- |
| Envelope | `schema_version` (1), `kind` (`test-expected`), `fixture` (the case ID) and a non-empty `outputs` list are required |
| Scope | `null` for a result of the whole calculation, or `{"dataset": "DS-NN", "record": "<id>"}` for a result of one record of the fixture |
| Quantity | Lower snake case, the *Quantity* of one of the calculation contract's *Outputs*, or a `_status` quantity that its *Failure behaviour* lists. Only an `illustrative-` case may use a name starting with `illustrative_` |
| Number | `value`, `unit` and `tolerance`. `unit` is a currency code for an amount, `1` for a rate, weight or factor, or `years` |
| Text | `text`, compared exactly, with no `unit` or `tolerance`. A rejection is a text output whose quantity ends in `_status`, with one of the texts the contract's *Failure behaviour* lists for it |
| Rule | A step of the case's calculation, `CALC-NN.<step>`, such as `CALC-06.2` for step 2 of its *Rules* table. It may be `null` only for an `illustrative` value |
| Reference | One per output; see [reference classes](#reference-classes) |

<a id="reference-classes"></a>

## Reference classes

Every expected value carries exactly one class. Only the first two are
numerical-validation references.

| Class | Meaning | Required fields |
| --- | --- | --- |
| `published` | Printed in a registered source, for example a worked example | `source` (a `SRC-` register ID) and an exact `locator` (article, paragraph, table, printed page) |
| `independent` | Computed by an external implementation by another author, registered in the source register with an `IMPL-` ID | `source` (`IMPL-…`), `locator`, `derivation`, `derived_by` (the implementation and its version) |
| `illustrative` | Shows the format or a behaviour; **not** a validated figure | `derivation`, saying why it exists and how the value was obtained |

- A `published` value never cites an `IMPL-` source, and an `independent`
  value always does. A source marked *Illustrative* in the register supports
  only an `illustrative` value.
- A value derived within the project, even from a registered text, stays
  `illustrative`, including one computed by a script under
  `tests/derivations/`.
- `script`, when not `null`, names a file under `tests/derivations/` that
  computed the value; it must exist.
- `reviewed_by` may be `null`, but record who reviewed a value when someone
  other than its author did.
- **Examples are never benchmarks** unless their source is registered and the
  value is printed there. Test output reports `illustrative` results
  separately and never as validation.

<a id="derivation-scripts"></a>

## Derivation scripts

A script under `tests/derivations/` computes expected values from the
documented method, written from the contracts and never from the code under
test. An output names it in `reference.script`, and
`python tools/check_derivations.py`, which **Repository integrity** runs,
compares the two:

- it runs each named script once per case, as
  `python -I tests/derivations/<name>.py tests/fixtures/<case-id>.json`, or for
  a file-based case once per variant, with
  `tests/fixtures/<case-id>/<variant>` as the argument, comparing that
  variant's outputs;
- the script prints one JSON object, `{"outputs": [...]}`, whose items have the
  `quantity` and `scope` of an expected output and its `value` or `text`;
- every output that names the script must appear in what it prints, and match
  within the output's [tolerance](#tolerance), or exactly for a text.

A failing script, output that is not JSON, a missing quantity or a mismatch
fails the check. A match shows only that the script and the expected file
agree: the value stays `illustrative`, because the project derived it. The
scripts use the Python standard library only and are never a runtime
dependency of the workbook. `tests/derivations/ssa.py` derives the values of
every case of this repository.

<a id="independent-implementations"></a>

## Independent implementations

An `independent` value cites an `IMPL-` source: an implementation by another
author, such as an R or Python package. An adapter lets the repository run
that implementation on the cases and compare its results with the expected
values. `python tools/check_independent.py`, which **Repository integrity**
runs, does so for each adapter registered in `tests/independent/adapters.json`:

```json
{
  "schema_version": 1,
  "kind": "independent-adapters",
  "adapters": [
    {"source": "IMPL-01", "command": ["Rscript", "tests/independent/impl_01.R"]}
  ]
}
```

| Field | Rule |
| --- | --- |
| `source` | An `IMPL-` ID of the [source register](SOURCES.md); a source has one adapter at most |
| `command` | The words of the command that runs the adapter, from the repository root. A first word `python` is the interpreter that runs the check; any other is looked up on `PATH` |

An adapter is a script under `tests/independent/`, written for one
implementation. The check runs it once per case, with the argument a
[derivation script](#derivation-scripts) receives: the fixture, or for a
file-based case each variant's directory in turn. The adapter translates that
input into the implementation's own, runs the implementation, and prints one
JSON object:

| Object | When |
| --- | --- |
| `{"outputs": [...]}` | The implementation computed the case. The items have the `quantity` and `scope` of an expected output and its `value` or `text`, as a derivation script prints them |
| `{"unsupported": "<reason>"}` | The implementation cannot represent the case, for example an input it has no field for |
| `{"unavailable": "<reason>"}` | The implementation is not installed here |

The check then:

- compares each printed output that the expected file holds, whatever its
  reference class, within the output's [tolerance](#tolerance), or exactly
  for a text, and ignores a printed quantity that the file does not hold;
- fails on a mismatch, on an output citing the adapter's source that is not
  printed, and on an adapter that fails or prints anything else;
- lists each case or variant the implementation cannot represent, with the
  reason and the number of values citing the source that stay unchecked, and
  fails nothing for it;
- skips the adapter with a note when the first word of its command is not on
  `PATH` or it answers `unavailable`, so the check runs where the
  implementation is not installed. A skipped adapter compares nothing:
  install the implementation in the **Repository integrity** workflow for the
  comparison to run on every pull request.

With no registry, or no adapter in it, as now, the check passes
and says that nothing was cross-checked. An adapter and its implementation
are test tools, never a runtime dependency of the workbook. A match shows that
the implementation and the expected file agree; what class a value has is
still decided by the [reference classes](#reference-classes).

<a id="tolerance"></a>

## Tolerance

An actual result `a` matches the expected value `e` when

```text
|a − e| ≤ max(absolute, relative × |e|)
```

Both bounds are stated on every numeric output, as finite numbers of at least
0; there is no hidden default. Both 0 means an exact comparison. Record the
project's default bounds in the *Common rules* of the
[calculation contracts](CALCULATION_CONTRACTS.md#common-rules) once they are
decided, with the decision in that guide's *Decisions* table. A common
starting point:

| Reference | `absolute` | `relative` |
| --- | --- | --- |
| `independent` or `illustrative`, full precision | `1e-6` currency units, `1e-9` for a rate, weight or factor | `1e-9` |
| `published`, rounded | Half a unit of the last printed digit: printed in thousands → `500` | `0` |

- **Near zero** the absolute bound governs: an expected `0` is matched within
  `absolute` only, so an `absolute` of 0 demands an exact zero.
- **Domain rules apply before tolerance:** a quantity that must not be
  negative fails if it is negative, however small.
- Results are compared unrounded, unless the contract rounds them.

<a id="accuracy-contracts"></a>

## Accuracy contracts

A case's tolerance decides whether that case passes. An accuracy contract
states the guarantee a calculation gives for one regime: the worst error
allowed over the outputs of its quantities in a set of cases. It is what a
release may publish as the calculation's accuracy.
`tests/accuracy/contracts.json` holds the contracts:

```json
{
  "schema_version": 1,
  "kind": "accuracy-contracts",
  "min_holdout_cases": 3,
  "contracts": [
    {
      "id": "ACC-02",
      "calculation": "CALC-06",
      "regime": "The regulation or its version",
      "quantities": ["fx_overall_net_open_position", "fx_charge"],
      "metric": "absolute",
      "threshold": 0.000001,
      "provenance": "Why the threshold is what it is",
      "status": "draft",
      "decision": null,
      "calibration_cases": ["illustrative-sample-fx"],
      "holdout_cases": ["mar40-61-table-9"]
    }
  ]
}
```

| Field | Rule |
| --- | --- |
| `id` | `ACC-` and a number, unique |
| `calculation` | A `CALC-` ID declared by the calculation contracts; every case of the contract tests it |
| `regime` | A free text label, such as the regulation or its version |
| `quantities` | The outputs the contract covers; every case has an expected number for each |
| `metric`, `threshold` | `absolute`: the absolute difference between the result and the expected value; `relative`: that difference divided by the expected value's magnitude, which is 0 at an expected 0 only when the result is 0 too. The threshold is a finite number of at least 0 |
| `provenance` | Why the threshold is what it is |
| `status`, `decision` | `draft`, with `decision` `null`, or `frozen`, with the issue or record that froze it |
| `calibration_cases` | The cases that may be used to set the threshold, each listed once |
| `holdout_cases` | The cases that never are, each listed once; no case is in both lists |

- **Frozen.** A contract may be frozen only with at least `min_holdout_cases`
  holdout cases, and only when every expected value of its quantities in
  them is `published` or `independent`. A contract on an illustrative
  calculation stays `draft`.
- **Frozen is kept.** Once a release tag holds a frozen contract, it is never
  removed or returned to `draft`, even by deleting the registry. With the
  same `decision`, it may only get stricter: a lower threshold, or added
  quantities and cases. A change of calculation, regime or metric, a larger
  threshold, or a dropped quantity or case needs a new `decision`. The check
  compares with the newest `vX.Y.Z` tag of the branch.
- **Measured on the workbook.** The contracts measure the workbook's results,
  which exist only after an Excel run. `python tools/check_accuracy.py`, which
  **Repository integrity** runs, checks the registry against the cases. With
  `--results <file>`, the results file of an Excel run, it also fails on the
  items below. Repeat `--results` to measure the results files of several
  suites together:
  - results of another revision: their `commit` must be the full SHA of the
    candidate, given with `--commit`, or HEAD by default;
  - a result that two results files both hold;
  - an output without a result;
  - a result outside its own tolerance;
  - a worst error above the threshold, which it computes separately for the
    calibration and the holdout cases.

```json
{
  "schema_version": 1,
  "kind": "test-results",
  "commit": "<full commit SHA of the workbook's source>",
  "results": [
    {"case": "mar40-61-table-9", "variant": null,
     "quantity": "fx_charge", "scope": null, "value": 26.8}
  ]
}
```

A result names its case, its variant (`null` for a JSON fixture), its
quantity and its scope as in the expected file. In an Excel run, a suite
records each result with `TEST_Harness.RecordResult`, and its certification
saves them with `TEST_Harness.SaveResults` in the evidence folder, with the
commit of the workbook's build stamp
([harness guide](TEST_HARNESS.md#results)): the example suite as
`results.json`, a project suite in the file its entry in the
[evidence policy](TEST_HARNESS.md#evidence-policy) names.
`tools/check_excel_run.py` then measures the commit's contracts on all these
files together, and fails the run when they do not hold. A contract whose
outputs a project suite computes is therefore measured on that suite's file.

<a id="categories"></a>

## Case categories

Each fixture declares one `category`:

| Category | Covers |
| --- | --- |
| `nominal` | Typical inputs within the domain |
| `boundary` | Values on a domain edge: a zero amount, a single record, a value at a cap, a result that must be exactly zero |
| `invalid` | Inputs that must be rejected: missing or unknown fields, a value outside its range, an unknown code or currency |

<a id="invalid-inputs"></a>

### Invalid inputs

- An `invalid` case is expected to be **rejected**, never calculated: its
  expected file holds at least one `_status` text output, and no numeric
  output for what it rejects.
- An `invalid` case separates the harness metadata, which must always be
  valid, from the calculation inputs, which may break any input rule, because
  that is what the case tests:
  - **Always valid:** `schema_version`, `kind`, `id`, `synthetic`,
    `description`, `category` and `reporting_date`, and the expected file.
  - **May be invalid, missing or unknown:** `calculation`,
    `reporting_currency_code`, `parameters` and `datasets`, with their
    records, keys, unit suffixes and values.
  - The `description` names the input rule the case breaks.
- The `_status` quantities and their texts are fixed by the calculation
  contract, under its *Failure behaviour*. A rejection never substitutes a
  default value.
- Inputs that JSON cannot express, such as non-finite numbers or wrong VBA
  types, are tested in a VBA test module instead of a fixture.

<a id="other-tests"></a>

## Relation, end-to-end and volume tests

Three kinds of VBA test complement the cases. Each is described in the
[harness guide](TEST_HARNESS.md), and none adds a category:

| Test | Uses | Shows |
| --- | --- | --- |
| [Relation test](TEST_HARNESS.md#relation-tests) | No fixture or expected file: inputs written in the test module | A property of the calculation, such as additivity, symmetry, monotonicity or a zero input giving zero, with a corruption check that a deliberately corrupted output fails it |
| [End-to-end case runner](TEST_HARNESS.md#end-to-end-case-runner) | A case's fixture and expected file, written to the input sheets | That the workbook, run through its public entry point, gives the case's expected values within its tolerance |
| [Volume benchmark](TEST_HARNESS.md#volume-benchmarks) | A large synthetic input built in memory, never committed | How long the calculation takes on one host; never a reference value and never certification evidence |

<a id="generated-cases"></a>

## Generated cases

`tests/test_generated_cases.py` generates cases from the registered fixtures of
`CALC-02` to `CALC-08` and checks properties of the derivation script
`tests/derivations/ssa.py` that a list of cases cannot. It uses the standard
library only: every draw comes from a fixed seed, so a failure repeats, and the
message names the fixture and the draw. `python tools/run_tests.py` runs it, in
under a second.

| Property | Generated input | Fails when |
| --- | --- | --- |
| Order | The records of every dataset shuffled | A result depends on the order of the rows |
| Sign | A charge of any fixture | A charge is negative or not finite |
| Scale | Every amount and quantity multiplied by 0.5, 3 or 1000, under the Basel regime | A charge does not scale by the same factor |
| Direction | Every `Long` turned into `Short` and the reverse | A charge changes |
| Unusable value | One to three position fields set to an empty cell, text, a wrong type, zero, a negative number or an edge, in `DS-05` to `DS-09` | The script raises, a charge is negative or not finite, or a run that stops gives more than its status line, where the contracts' *Failure behaviour* answers with a row status or stops the run |

A corruption check, as in the relation tests, shows that the comparison fails on
a shifted charge. I also ran the test on three injected defects, an asymmetric sign, a charge
offset by 1 and a script that raises on an empty text; each was caught.

**What it found.** The positions never made the script fail. The FX rates did:
a rate that is text raises `TypeError`, and a rate of 0, a negative rate, a
reporting currency missing or at another rate and a currency listed twice are
calculated, where the contract stops the run with rules `C05` to `C07`. The
script did not implement those rules and no registered case covered them, which
[issue 119](https://github.com/danielep71/K-FRTB-SSA/issues/119) recorded. The script
implements them now, five registered `invalid` cases cover them, and the test mutates
the `fx_rate` field with the other fields.

**Limits.**

- It runs the derivation script, not the VBA engine. The engine runs in Excel or,
  as `tools/prototype/run_cases.py` does, in LibreOffice, so a property holds for
  the engine only where a case shows it.
- A property validates no value. The values stay `illustrative`, and a generated
  case never counts for a rule in the [completeness policy](#completeness-policy).
- The inputs are the registered fixtures with the values above, not a search guided
  by coverage. `CALC-09` is out because it reads its months in order, and `DS-10`
  because the workbook checks no option charge.

**Fuzzers.** I did not add a fuzzer. A coverage-guided fuzzer for Python, Atheris,
needs a native libFuzzer build and a third-party dependency that this repository
does not otherwise have, and it would test a Python script that is not what the
workbook ships. The VBA engine, which is, takes cell values that JSON cannot express,
and [its tests](#case-categories) belong in a VBA test module. The OpenSSF Scorecard
*Fuzzing* check does not detect the approach above: its
[source](https://github.com/ossf/scorecard/blob/main/checks/raw/fuzzing.go)
recognizes OSS-Fuzz, ClusterFuzzLite and, for Python, the text `import atheris` in a
`*.py` file, and its
[documentation](https://github.com/ossf/scorecard/blob/main/docs/checks.md)
lists no Python library. The score of that check stays at its lowest value, and
I accept that.

<a id="completeness-policy"></a>

## Completeness policy

- A rule is **validated** only when at least one `published` or
  `independent` case passes for it. `illustrative` cases, relation tests,
  generated cases and volume benchmarks never count.
- Each implemented rule also needs at least one `boundary` case, and each
  input domain at least one `invalid` case, as a fixture or a VBA test.
- A run that does not execute every expected case and assertion is
  **incomplete, not a pass**.
- A calculation's accuracy is guaranteed only by a **frozen** accuracy
  contract whose results were measured on an Excel run of the release
  candidate.
- A release states which rules are validated, under which version of their
  sources, and lists every rule that is implemented but not validated
  ([release certification](../release/RELEASE_CERTIFICATION.md)).

<a id="checking"></a>

## Checking

`tools/check_test_cases.py` checks the files under `tests/fixtures/` and
`tests/expected/`, and the traceability table that names them. With no case
and no traceability row present it passes and says so.

It checks:

- strict JSON, with no duplicate key and only finite numbers, in every
  category;
- the harness metadata of every fixture;
- for a file-based case:
  - the whole manifest;
  - the variant names, and that each variant holds only files the data
    contract names for the manifest's datasets;
  - outside an `invalid` case, that each file decodes in its encoding, and
    that a delimited text file passes the
    [reference validator](DATA_CONTRACT.md#reference-validator), whose
    findings it reports with their codes;
  - that the expected file's variants and the variant directories agree;
- outside an `invalid` case, the calculation inputs:
  - the calculation and the datasets, against the methodology guides;
  - record identifiers;
  - keys, unit suffixes and value types;
  - currencies;
- each expected file's name and envelope;
- its outputs:
  - their scope against the fixture;
  - their form, unit and tolerance;
  - their rule, against the case's calculation and the steps that its
    *Rules* table lists;
- the reference class, its source against the register, and its script;
- the `illustrative` naming rules, and a `_status` text output in every
  `invalid` case;
- the [traceability table](VALIDATION_PLAN.md#traceability) of the validation
  plan: each row's source, VBA procedures and cases exist, its calculation
  step is one that the *Rules* table of its calculation contract lists, each
  case tests the row's calculation, and the status agrees with what the row
  names.

It does not check:

- whether an input key or a quantity name belongs to the contracts;
- the content of a variant file in an `invalid` case beyond its name, or of a
  file that is not delimited text beyond its name and encoding;
- what the values of a variant file mean: the import under test checks them;
- that an `invalid` case has no numeric output for what it rejects;
- any value: nothing is computed or compared. `tools/check_derivations.py`
  compares the values that a [derivation script](#derivation-scripts) computes,
  `tools/check_independent.py` those that an
  [independent implementation](#independent-implementations) computes, and
  running the cases on the workbook is the job of a VBA test harness in Excel.
