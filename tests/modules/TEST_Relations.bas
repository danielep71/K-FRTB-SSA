Attribute VB_Name = "TEST_Relations"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_Relations
'------------------------------------------------------------------------------
' PURPOSE
'   Relation tests of the FX requirement, CALC-06: checks that need no
'   external expected value, run on the core procedure of the shorthand
'   method, CORE_ForeignExchange.NetOpenPositionCharge. Each case asserts
'   that its relation holds, then that the same comparison rejects a
'   deliberately corrupted output, so that a relation which would pass any
'   output is seen
'
' WHY THIS EXISTS
'   The relations follow from the calculation contract of CALC-06
'   (docs/methodology/CALCULATION_CONTRACTS.md), not from the code: the
'   charge is 8% of the greater of the net long and the net short sums plus
'   the gold position. A relation that holds validates no figure; it shows
'   that the procedure keeps the shape the contract gives it. The pattern
'   is described in docs/methodology/TEST_HARNESS.md (Relation tests)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   RunRelationTests runs four cases in a fixed order between BeginRun and
'   EndRun of TEST_Harness:
'     - CaseZeroInput: no position gives a zero charge
'     - CaseHomogeneity: doubling every position doubles the charge
'     - CaseSymmetry: swapping the net long and net short sums does not
'       change the charge
'     - CaseMonotonicity: raising the net long sum never lowers the charge
'
'   Each case runs its relation through FxCharge, and then runs the same
'   comparison on an output shifted by CORRUPTION, which must be rejected
'
' ERROR POLICY
'   As TEST_Harness.EndRun: a run that does not pass raises
'   TEST_Harness.ERR_TEST_FAILED, or the unexpected error that escaped the
'   runner. A refused start raises TEST_Harness.ERR_TEST_DIRTY_START
'
' DEPENDENCIES
'   TEST_Harness; CORE_ForeignExchange
'
' NOTES
'   Public surface: RunRelationTests runs the suite. Option Private Module
'   keeps it out of the workbook's external surface. The suite is not
'   certified: it is not listed in .github/excel-evidence-policy.json
'
'   Option Explicit requires explicit declarations, and Option Private
'   Module keeps the tests inside the project
'
'   State ownership: None. The cases build their inputs in memory and
'   change no Excel state
'
'   Usage: in a development workbook holding the modules of src/ and
'   tests/modules/, type TEST_Relations.RunRelationTests in the Immediate
'   window
'
'   Author: Daniele Penza
'
' UPDATED
'   2026-12-07
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'A complete run starts every case and evaluates every assertion once
    Private Const SUITE_NAME            As String = "relations" 'Name of the suite in the log
    Private Const EXPECTED_CASES        As Long = 4             'Cases a complete run starts
    Private Const EXPECTED_ASSERTIONS   As Long = 8             'Assertions a complete run evaluates

    'The tolerance of every comparison, in currency units and as a proportion
    '(docs/methodology/TEST_CASES.md, Tolerance)
    Private Const ABSOLUTE_TOLERANCE    As Double = 0.000001    'Absolute bound, in currency units
    Private Const RELATIVE_TOLERANCE    As Double = 0.000000001 'Relative bound, as a proportion

    'The rate of step 3 of CALC-06 (SRC-02, MAR40.61)
    Private Const CHARGE_RATE           As Double = 0.08        'Share of the overall net open position

    'The positions of the cases, in reporting currency, from table 9 of MAR40.61
    Private Const SUM_LONG              As Double = 300#        'Sum of the net long positions
    Private Const SUM_SHORT             As Double = 200#        'Sum of the net short positions
    Private Const GOLD                  As Double = -35#        'Net gold position, short

    'The shift that corrupts an output: one currency unit, far outside both bounds for the charges
    'of these cases, which stay below 200
    Private Const CORRUPTION            As Double = 1#          'Corruption shift, in currency units

    'The amount by which the monotonicity case raises the net long sum
    Private Const INCREMENT             As Double = 1000#       'Raise of the net long sum, in currency units


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub RunRelationTests()

'
'------------------------------------------------------------------------------
'                              RUN RELATION TESTS
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every case in a fixed order between BeginRun and EndRun. A passing
'   run ends with RESULT=PASS; suite=relations; operation=PASS;
'   completeness=COMPLETE; cases=4; assertions=8; failures=0; cleanup=PASS;
'   recovery=NONE
'
' WHY THIS EXISTS
'   Starts the run, calls each case and ends the run on one path, so that
'   an error which escapes a case is saved and handed to EndRun, which
'   reports it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - begins the run for SUITE_NAME in mode NORMAL with EXPECTED_CASES
'       and EXPECTED_ASSERTIONS
'     - enables the handler RunFailed and calls CaseZeroInput,
'       CaseHomogeneity, CaseSymmetry and CaseMonotonicity
'     - disables the handler and ends the run with the saved error number,
'       source and description (0 and empty text when no error escaped)
'
' ERROR POLICY
'   An error escaping a case handler is passed to EndRun, which reports it
'   and re-raises it unchanged. BeginRun's refusal propagates directly
'
' DEPENDENCIES
'   TEST_Harness (BeginRun, EndRun); the four Case procedures of this
'   module; SUITE_NAME, EXPECTED_CASES and EXPECTED_ASSERTIONS
'
' NOTES
'   RunFailed saves the error and resumes at Finish, so EndRun runs on the
'   normal path and on the error path
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ErrNumber       As Long     'Runner error number; 0 for none
    Dim ErrSource       As String   'Runner error source
    Dim ErrDescription  As String   'Runner error description

'------------------------------------------------------------------------------
' START RUN
'------------------------------------------------------------------------------
    'Begin the run; a refused start propagates to the caller
        TEST_Harness.BeginRun SUITE_NAME, "NORMAL", EXPECTED_CASES, EXPECTED_ASSERTIONS

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Save an error that escapes a case instead of ending the run
        On Error GoTo RunFailed
    'Run every case in a fixed order
        CaseZeroInput
        CaseHomogeneity
        CaseSymmetry
        CaseMonotonicity

'------------------------------------------------------------------------------
' FINISH RUN
'------------------------------------------------------------------------------
Finish:
    'Disable the runner's handler before ending the run
        On Error GoTo 0
    'End the run, reporting the saved error if there is one
        TEST_Harness.EndRun ErrNumber, ErrSource, ErrDescription

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
RunFailed:
    'Save the error that escaped a case
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
    'Continue at the end of the run
        Resume Finish

End Sub

'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseZeroInput()

'
'------------------------------------------------------------------------------
'                               TEST ZERO INPUT
'------------------------------------------------------------------------------
' PURPOSE
'   No currency or gold position gives a zero charge, matched within the
'   absolute bound only; a charge shifted by CORRUPTION is rejected.
'   2 assertions.
'
' WHY THIS EXISTS
'   CALC-06 makes the charge 8% of the overall net open position, which is
'   zero when every sum is zero: a relation that needs no external expected
'   value. The corrupted charge shows that the comparison can fail
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - begins the case zero-input
'     - computes the charge of zero net long, net short and gold positions
'     - asserts that it is 0 within the absolute bound only
'     - asserts that a charge shifted by CORRUPTION is rejected by the same
'       comparison
'
' ERROR POLICY
'   Does not raise: an error of the case goes to the handler CaseFailed,
'   which records it with TEST_Harness.RecordCaseError and returns to the
'   runner
'
' DEPENDENCIES
'   TEST_Harness (BeginCase, AssertNear, AssertTrue, WithinTolerance,
'   RecordCaseError); FxCharge; ABSOLUTE_TOLERANCE, RELATIVE_TOLERANCE and
'   CORRUPTION
'
' NOTES
'   The case builds its inputs in memory and changes no Excel state
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Charge  As Double   'Charge of zero positions

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Handle an error of the case in CaseFailed, then begin the case
        On Error GoTo CaseFailed
        TEST_Harness.BeginCase "zero-input"

'------------------------------------------------------------------------------
' COMPUTE CHARGES
'------------------------------------------------------------------------------
    'Compute the charge of zero positions
        Charge = FxCharge(0#, 0#, 0#)

'------------------------------------------------------------------------------
' ASSERT RELATION
'------------------------------------------------------------------------------
    'Check that the charge is zero within the absolute bound only
        TEST_Harness.AssertNear "holds", 0#, Charge, ABSOLUTE_TOLERANCE, RELATIVE_TOLERANCE

'------------------------------------------------------------------------------
' ASSERT CORRUPTION
'------------------------------------------------------------------------------
    'Check that the same comparison rejects a charge shifted by CORRUPTION
        TEST_Harness.AssertTrue "detects-corruption", _
            Not TEST_Harness.WithinTolerance(0#, Charge + CORRUPTION, ABSOLUTE_TOLERANCE, _
            RELATIVE_TOLERANCE), "a corrupted charge of zero positions was accepted"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the error of the case and return to the runner
        TEST_Harness.RecordCaseError

End Sub

Private Sub CaseHomogeneity()

'
'------------------------------------------------------------------------------
'                               TEST HOMOGENEITY
'------------------------------------------------------------------------------
' PURPOSE
'   Doubling every position doubles the charge; a doubled charge shifted by
'   CORRUPTION is rejected. 2 assertions.
'
' WHY THIS EXISTS
'   In CALC-06 the overall net open position is a greater-of and a sum of
'   the positions, and the charge a fixed share of it, so the charge scales
'   with the positions; the corrupted charge shows that the comparison can
'   fail
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - begins the case homogeneity
'     - computes the charge of SUM_LONG, SUM_SHORT and GOLD, and of the
'       same positions doubled
'     - asserts that the second charge is twice the first within the
'       tolerance
'     - asserts that a second charge shifted by CORRUPTION is rejected by
'       the same comparison
'
' ERROR POLICY
'   Does not raise: an error of the case goes to the handler CaseFailed,
'   which records it with TEST_Harness.RecordCaseError and returns to the
'   runner
'
' DEPENDENCIES
'   TEST_Harness (BeginCase, AssertNear, AssertTrue, WithinTolerance,
'   RecordCaseError); FxCharge; ABSOLUTE_TOLERANCE, RELATIVE_TOLERANCE and
'   CORRUPTION
'
' NOTES
'   The case builds its inputs in memory and changes no Excel state
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Plain   As Double   'Charge of the positions
    Dim Doubled As Double   'Charge of the positions doubled

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Handle an error of the case in CaseFailed, then begin the case
        On Error GoTo CaseFailed
        TEST_Harness.BeginCase "homogeneity"

'------------------------------------------------------------------------------
' COMPUTE CHARGES
'------------------------------------------------------------------------------
    'Compute the charge of the positions
        Plain = FxCharge(SUM_LONG, SUM_SHORT, GOLD)
    'Compute the charge of the positions doubled
        Doubled = FxCharge(2# * SUM_LONG, 2# * SUM_SHORT, 2# * GOLD)

'------------------------------------------------------------------------------
' ASSERT RELATION
'------------------------------------------------------------------------------
    'Check that the charge of the doubled positions is twice the charge
        TEST_Harness.AssertNear "holds", 2# * Plain, Doubled, ABSOLUTE_TOLERANCE, RELATIVE_TOLERANCE

'------------------------------------------------------------------------------
' ASSERT CORRUPTION
'------------------------------------------------------------------------------
    'Check that the same comparison rejects a doubled charge shifted by CORRUPTION
        TEST_Harness.AssertTrue "detects-corruption", _
            Not TEST_Harness.WithinTolerance(2# * Plain, Doubled + CORRUPTION, ABSOLUTE_TOLERANCE, _
            RELATIVE_TOLERANCE), "a corrupted charge of the doubled positions was accepted"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the error of the case and return to the runner
        TEST_Harness.RecordCaseError

End Sub

Private Sub CaseSymmetry()

'
'------------------------------------------------------------------------------
'                                TEST SYMMETRY
'------------------------------------------------------------------------------
' PURPOSE
'   Swapping the sums of the net long and the net short positions does not
'   change the charge; a swapped charge shifted by CORRUPTION is rejected.
'   2 assertions.
'
' WHY THIS EXISTS
'   CALC-06 takes the greater of the two sums, whichever it is, so the
'   charge does not depend on which side is long; the corrupted charge shows
'   that the comparison can fail
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - begins the case symmetry
'     - computes the charge of SUM_LONG, SUM_SHORT and GOLD, and of the
'       same positions with the two sums swapped
'     - asserts that the two charges match within the tolerance
'     - asserts that a swapped charge shifted by CORRUPTION is rejected by
'       the same comparison
'
' ERROR POLICY
'   Does not raise: an error of the case goes to the handler CaseFailed,
'   which records it with TEST_Harness.RecordCaseError and returns to the
'   runner
'
' DEPENDENCIES
'   TEST_Harness (BeginCase, AssertNear, AssertTrue, WithinTolerance,
'   RecordCaseError); FxCharge; ABSOLUTE_TOLERANCE, RELATIVE_TOLERANCE and
'   CORRUPTION
'
' NOTES
'   The case builds its inputs in memory and changes no Excel state
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Forward As Double   'Charge of the positions
    Dim Swapped As Double   'Charge with the two sums swapped

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Handle an error of the case in CaseFailed, then begin the case
        On Error GoTo CaseFailed
        TEST_Harness.BeginCase "symmetry"

'------------------------------------------------------------------------------
' COMPUTE CHARGES
'------------------------------------------------------------------------------
    'Compute the charge of the positions
        Forward = FxCharge(SUM_LONG, SUM_SHORT, GOLD)
    'Compute the charge with the net long and the net short sums swapped
        Swapped = FxCharge(SUM_SHORT, SUM_LONG, GOLD)

'------------------------------------------------------------------------------
' ASSERT RELATION
'------------------------------------------------------------------------------
    'Check that swapping the sums does not change the charge
        TEST_Harness.AssertNear "holds", Forward, Swapped, ABSOLUTE_TOLERANCE, RELATIVE_TOLERANCE

'------------------------------------------------------------------------------
' ASSERT CORRUPTION
'------------------------------------------------------------------------------
    'Check that the same comparison rejects a swapped charge shifted by CORRUPTION
        TEST_Harness.AssertTrue "detects-corruption", _
            Not TEST_Harness.WithinTolerance(Forward, Swapped + CORRUPTION, ABSOLUTE_TOLERANCE, _
            RELATIVE_TOLERANCE), "a corrupted swapped charge was accepted"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the error of the case and return to the runner
        TEST_Harness.RecordCaseError

End Sub

Private Sub CaseMonotonicity()

'
'------------------------------------------------------------------------------
'                              TEST MONOTONICITY
'------------------------------------------------------------------------------
' PURPOSE
'   Raising the sum of the net long positions by INCREMENT never lowers the
'   charge; a raised charge corrupted as if twice the increment had been
'   subtracted is rejected. 2 assertions.
'
' WHY THIS EXISTS
'   In CALC-06 a greater sum can only raise the greater-of, and so the
'   charge, which needs no external expected value; the corrupted charge
'   shows that the comparison can fail
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - begins the case monotonicity
'     - computes the charge of SUM_LONG, SUM_SHORT and GOLD, and of the
'       same positions with SUM_LONG raised by INCREMENT
'     - asserts that the raised charge is not below the first
'     - asserts that a raised charge lowered by twice INCREMENT is rejected
'       by the same comparison
'
' ERROR POLICY
'   Does not raise: an error of the case goes to the handler CaseFailed,
'   which records it with TEST_Harness.RecordCaseError and returns to the
'   runner
'
' DEPENDENCIES
'   TEST_Harness (BeginCase, AssertTrue, RecordCaseError);
'   FxCharge; INCREMENT
'
' NOTES
'   The case builds its inputs in memory and changes no Excel state
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Original    As Double   'Charge of the positions
    Dim Raised      As Double   'Charge with the net long sum raised

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Handle an error of the case in CaseFailed, then begin the case
        On Error GoTo CaseFailed
        TEST_Harness.BeginCase "monotonicity"

'------------------------------------------------------------------------------
' COMPUTE CHARGES
'------------------------------------------------------------------------------
    'Compute the charge of the positions
        Original = FxCharge(SUM_LONG, SUM_SHORT, GOLD)
    'Compute the charge with the net long sum raised by INCREMENT
        Raised = FxCharge(SUM_LONG + INCREMENT, SUM_SHORT, GOLD)

'------------------------------------------------------------------------------
' ASSERT RELATION
'------------------------------------------------------------------------------
    'Check that raising the net long sum does not lower the charge
        TEST_Harness.AssertTrue "holds", Raised >= Original, _
            "raised charge " & CStr(Raised) & " is below " & CStr(Original)

'------------------------------------------------------------------------------
' ASSERT CORRUPTION
'------------------------------------------------------------------------------
    'Check that a raised charge corrupted by twice INCREMENT is rejected
        TEST_Harness.AssertTrue "detects-corruption", _
            Not (Raised - 2# * INCREMENT >= Original), _
            "a corrupted raised charge was accepted"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the error of the case and return to the runner
        TEST_Harness.RecordCaseError

End Sub

'
'------------------------------------------------------------------------------
'
'                             PROCEDURE UNDER TEST
'
'------------------------------------------------------------------------------
'

Private Function FxCharge( _
    ByVal SumNetLong As Double, _
    ByVal SumNetShort As Double, _
    ByVal GoldPosition As Double) _
    As Double
'
'------------------------------------------------------------------------------
'                         CHARGE THE NET OPEN POSITION
'------------------------------------------------------------------------------
' PURPOSE
'   The requirement of the shorthand method of CALC-06 for the aggregated
'   positions, from CORE_ForeignExchange.NetOpenPositionCharge at the rate
'   CHARGE_RATE
'
' WHY THIS EXISTS
'   Gives every relation case one call to the core procedure under test,
'   with the rate the contract states
'
' INPUTS
'   SumNetLong
'     Sum of the net long currency positions, reporting currency, >= 0
'
'   SumNetShort
'     Sum of the net short currency positions, as a positive amount,
'     reporting currency, >= 0
'
'   GoldPosition
'     Net gold position, reporting currency, of either sign
'
' RETURNS
'   The charge, in reporting currency
'
' BEHAVIOR
'   Calls NetOpenPositionCharge with CHARGE_RATE and returns its charge; the
'   overall net open position it also gives is not used
'
' ERROR POLICY
'   Raises nothing of its own: NetOpenPositionCharge does only arithmetic
'
' DEPENDENCIES
'   CORE_ForeignExchange.NetOpenPositionCharge; CHARGE_RATE
'
' NOTES
'   Owns no state
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim OverallNetOpen  As Double   'Overall net open position, set by the core procedure

'------------------------------------------------------------------------------
' CHARGE
'------------------------------------------------------------------------------
    'Return the charge of the shorthand method
        FxCharge = CORE_ForeignExchange.NetOpenPositionCharge(SumNetLong, SumNetShort, _
            GoldPosition, CHARGE_RATE, OverallNetOpen)

End Function
