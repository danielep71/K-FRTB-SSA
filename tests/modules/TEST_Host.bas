Attribute VB_Name = "TEST_Host"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_Host
'------------------------------------------------------------------------------
' PURPOSE
'   The host suite of the workbook's tests: the worksheet function of
'   FRTBSSA_Host, which reads the process identifier through a native
'   declaration, as cases and assertions of TEST_Harness
'
' WHY THIS EXISTS
'   FRTBSSA_Host holds the project's one Declare. A Declare is resolved only
'   when it is first called, so only a run on the host shows that the
'   declaration and its registered ABI load and return a value
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Runs its one case between BeginRun and EndRun of TEST_Harness:
'     - CaseProcessId: FRTBSSA_ProcessId returns a positive identifier, and
'       the same one on a second call
'
'   Entry points:
'     - RunHostTests is the documented test entry point
'     - Test_RunHost runs the same suite and returns its result line where a
'       caller cannot read an error, such as tools/devbuild/lo_macro.py
'     - CertifyHost certifies the run and saves its log and its certification
'       log as evidence of an Excel run
'
'   RunSuite and the case are private
'
' ERROR POLICY
'   As TEST_Harness.EndRun: a run that does not pass raises ERR_TEST_FAILED, or
'   the unexpected error that escaped the runner. A refused start raises
'   TEST_Harness.ERR_TEST_DIRTY_START. An unexpected error inside a case is
'   recorded as a failure of that case, and the run continues. Test_RunHost
'   contains those errors; CertifyHost records them, saves the log, and raises
'   only when the certification did not pass
'
' DEPENDENCIES
'   TEST_Harness; FRTBSSA_Host
'
' NOTES
'   Option Explicit requires explicit declarations; Option Private Module keeps
'   the tests inside this project, out of the workbook's external surface.
'   Never part of the production import set
'
'   State ownership: none. It reads and writes no sheet
'
'   Usage: in a development workbook, type TEST_Host.RunHostTests in the
'   Immediate window. To record an Excel run, type the call below
'   (INSTALLATION.md, Recording an Excel run):
'
'       TEST_Host.CertifyHost "<folder>", "<checkout>\tests\fixtures"
'
'   Compatibility: Excel VBA on Windows. LibreOffice cannot call kernel32
'   outside Windows, so its case fails there
'
'   Author: Daniele Penza
'
' UPDATED
'   2026-12-11
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'A complete run starts every case and evaluates every assertion once
    Private Const SUITE_NAME          As String = "host"    'Name of the suite in the logs and the certification
    Private Const EXPECTED_CASES      As Long = 1           'Cases a complete run starts
    Private Const EXPECTED_ASSERTIONS As Long = 2           'Assertions a complete run evaluates


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub RunHostTests()

'
'------------------------------------------------------------------------------
'                                RUN HOST SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Run the host suite. A passing run ends with RESULT=PASS; suite=host;
'   operation=PASS; completeness=COMPLETE; cases=1; assertions=2; failures=0;
'   cleanup=PASS; recovery=NONE
'
' WHY THIS EXISTS
'   It is the documented test entry point of the suite: a run that does not
'   pass raises, so that a person typing it in the Immediate window sees the
'   failure
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls RunSuite, which runs every case between BeginRun and EndRun of
'   TEST_Harness
'
' ERROR POLICY
'   As TEST_Harness.EndRun: raises when the run does not pass. The procedure
'   has no error handler
'
' DEPENDENCIES
'   RunSuite
'
' NOTES
'   None
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN SUITE
'------------------------------------------------------------------------------
    'Run every case and raise when the run does not pass
        RunSuite

End Sub

Public Function Test_RunHost() As String

'
'------------------------------------------------------------------------------
'                              RETURN HOST RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Run the host suite for a caller that reads a result and not an error
'
' WHY THIS EXISTS
'   A caller such as tools/devbuild/lo_macro.py cannot read an error: it reads
'   the result line of the run
'
' INPUTS
'   None
'
' RETURNS
'   The RESULT line of the run, as TEST_Harness.LastResult gives it
'
' BEHAVIOR
'   Runs RunSuite with errors suppressed, restores normal error handling and
'   returns the result line that the harness holds
'
' ERROR POLICY
'   Contains the error of a run that does not pass, or of a refused start: the
'   result line says so
'
' DEPENDENCIES
'   RunSuite, TEST_Harness.LastResult
'
' NOTES
'   None
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN SUITE
'------------------------------------------------------------------------------
    'Contain the error of a run that does not pass, or of a refused start
        On Error Resume Next
        RunSuite
    'Restore normal error handling
        On Error GoTo 0

'------------------------------------------------------------------------------
' RETURN RESULT
'------------------------------------------------------------------------------
    'Return the result line that the harness holds
        Test_RunHost = TEST_Harness.LastResult()

End Function

Public Sub CertifyHost( _
    ByVal Folder As String, _
    ByVal Fixtures As String)
'
'------------------------------------------------------------------------------
'                               CERTIFY HOST RUN
'------------------------------------------------------------------------------
' PURPOSE
'   Certify the host suite's run as evidence of an Excel run: run it, save
'   its log as host.log, and write host-certification.log
'
' WHY THIS EXISTS
'   An Excel run is recorded as evidence by its log and its certification log:
'   this entry point runs the suite and writes both
'
' INPUTS
'   Folder
'     An existing folder for the logs, without a trailing separator
'
'   Fixtures
'     The full path of tests/fixtures/ in the checkout; not read, and taken so
'     that every certification entry point has the same two arguments
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - begins the certification of the suite
'     - runs RunSuite and keeps the number and the description of its error
'     - saves the log as host.log in Folder and writes a SAVED record
'     - certifies the run as NORMAL and writes host-certification.log in
'       Folder
'
' ERROR POLICY
'   The error of the run is recorded, not raised, so that the log is always
'   saved. Raises ERR_TEST_FAILED after writing the certification log when the
'   certification did not pass. An error of BeginCertification or SaveLog
'   propagates; run TEST_Harness.ResetTests before trying again
'
' DEPENDENCIES
'   RunSuite; TEST_Harness (BeginCertification, SaveLog, Echo, CertifyRun and
'   EndCertification); SUITE_NAME
'
' NOTES
'   None
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RunErrorNumber      As Long     'Error that ended the run; 0 for none
    Dim RunErrorDescription As String   'Its description

'------------------------------------------------------------------------------
' BEGIN CERTIFICATION
'------------------------------------------------------------------------------
    'Open the certification of the suite
        TEST_Harness.BeginCertification SUITE_NAME

'------------------------------------------------------------------------------
' RUN SUITE
'------------------------------------------------------------------------------
    'Keep the error of the run instead of raising it
        On Error Resume Next
        RunSuite
    'Capture the error number and description
        RunErrorNumber = Err.Number
        RunErrorDescription = Err.Description
    'Restore normal error handling
        On Error GoTo 0

'------------------------------------------------------------------------------
' SAVE LOG
'------------------------------------------------------------------------------
    'Save the log of the run
        TEST_Harness.SaveLog Folder & "\host.log"
    'Record where the log was saved and how the run ended
        TEST_Harness.Echo "SAVED=" & Folder & "\host.log; mode=NORMAL; error=" & _
            CStr(RunErrorNumber) & IIf(RunErrorNumber = 0, vbNullString, " " & RunErrorDescription)

'------------------------------------------------------------------------------
' CERTIFY RUN
'------------------------------------------------------------------------------
    'Certify the run, then write the certification log
        TEST_Harness.CertifyRun "NORMAL", True, RunErrorNumber, RunErrorDescription
        TEST_Harness.EndCertification Folder & "\host-certification.log"

End Sub

'
'------------------------------------------------------------------------------
'
'                                    RUNNER
'
'------------------------------------------------------------------------------
'

Private Sub RunSuite()

'
'------------------------------------------------------------------------------
'                                RUN EVERY CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case between BeginRun and EndRun
'
' WHY THIS EXISTS
'   The three entry points run the same suite, so the runner is written once
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - begins the run with the suite name and the expected counts
'     - runs the case
'     - ends the run with the error that escaped a case, if any
'
' ERROR POLICY
'   An error escaping a case handler is passed to EndRun, which reports it and
'   re-raises it unchanged. BeginRun's refusal propagates directly
'
' DEPENDENCIES
'   TEST_Harness (BeginRun and EndRun); CaseProcessId; SUITE_NAME,
'   EXPECTED_CASES and EXPECTED_ASSERTIONS
'
' NOTES
'   None
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ErrNumber       As Long     'Runner error number; 0 for none
    Dim ErrSource       As String   'Runner error source
    Dim ErrDescription  As String   'Runner error description

'------------------------------------------------------------------------------
' BEGIN RUN
'------------------------------------------------------------------------------
    'Open the run, which a dirty start refuses
        TEST_Harness.BeginRun SUITE_NAME, "NORMAL", EXPECTED_CASES, EXPECTED_ASSERTIONS

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Record an error that escapes a case, to pass it to the end of the run
        On Error GoTo RunFailed
    'Run the case
        CaseProcessId

'------------------------------------------------------------------------------
' END RUN
'------------------------------------------------------------------------------
Finish:
    'Restore normal error handling
        On Error GoTo 0
    'End the run with the error that escaped a case, if any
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
    'Keep the error of the case runner
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
    'Resume at the end of the run
        Resume Finish

End Sub

'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseProcessId()

'
'------------------------------------------------------------------------------
'                               CHECK PROCESS ID
'------------------------------------------------------------------------------
' PURPOSE
'   FRTBSSA_ProcessId returns a positive identifier, and the same one on a
'   second call in the same Excel instance
'
' WHY THIS EXISTS
'   The call resolves the Declare of GetCurrentProcessId and runs it with the
'   signature that docs/native-declarations.json registers: a wrong library,
'   export or return type fails here, not in a user's cell
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Begins the case process-id, calls FRTBSSA_ProcessId twice and asserts
'   that the first result is positive and that both are equal
'
' ERROR POLICY
'   An unexpected error inside the case, such as a Declare that does not
'   load, is recorded as a failure of the case with
'   TEST_Harness.RecordCaseError, and the run continues
'
' DEPENDENCIES
'   FRTBSSA_Host.FRTBSSA_ProcessId; TEST_Harness (BeginCase, AssertTrue,
'   AssertEqualDouble, RecordCaseError)
'
' NOTES
'   The identifier itself is not known in advance: Windows gives it when the
'   process starts
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim First       As Long     'Identifier of the first call
    Dim Second      As Long     'Identifier of the second call

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route an error of the case to its handler and begin the case
        On Error GoTo CaseFailed
        TEST_Harness.BeginCase "process-id"

'------------------------------------------------------------------------------
' CALL FUNCTION
'------------------------------------------------------------------------------
    'Read the identifier twice
        First = FRTBSSA_Host.FRTBSSA_ProcessId()
        Second = FRTBSSA_Host.FRTBSSA_ProcessId()

'------------------------------------------------------------------------------
' CHECK IDENTIFIER
'------------------------------------------------------------------------------
    'The identifier of a running process is positive
        TEST_Harness.AssertTrue "is-positive", First > 0, _
            "FRTBSSA_ProcessId returned " & CStr(First)
    'The same process keeps its identifier
        TEST_Harness.AssertEqualDouble "same-on-a-second-call", First, Second

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
    'Record the error as a failure of the case
CaseFailed:
        TEST_Harness.RecordCaseError

End Sub
