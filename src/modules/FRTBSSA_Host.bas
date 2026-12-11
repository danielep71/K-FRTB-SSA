Attribute VB_Name = "FRTBSSA_Host"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: FRTBSSA_Host
'------------------------------------------------------------------------------
' PURPOSE
'   Public worksheet function that reports the process identifier of the
'   Excel instance that calculates the workbook
'
' WHY THIS EXISTS
'   It lets a user tell two Excel instances apart in a cell, and it is the
'   one native declaration of the project, registered in
'   docs/native-declarations.json
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   FRTBSSA_ProcessId calls GetCurrentProcessId of kernel32 and returns its
'   result
'
' ERROR POLICY
'   None: GetCurrentProcessId cannot fail
'
' DEPENDENCIES
'   kernel32 GetCurrentProcessId, through a private Declare
'
' NOTES
'   Public module: the function is listed in PUBLIC_API.txt and is visible to
'   worksheets. The module owns no state and calls no calculation
'
'   Compatibility: Excel VBA on Windows; VBA7 and VBA6, 32-bit and 64-bit.
'   LibreOffice cannot call kernel32 outside Windows
'
'   Author: Daniele Penza
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WINDOWS API DECLARATIONS
'------------------------------------------------------------------------------
#If VBA7 Then
    Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long 'Identifier of the calling process
#Else
    Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long         'Identifier of the calling process
#End If


'
'------------------------------------------------------------------------------
'
'                             WORKSHEET FUNCTIONS
'
'------------------------------------------------------------------------------
'

Public Function FRTBSSA_ProcessId() As Long

'
'------------------------------------------------------------------------------
'                              RETURN PROCESS ID
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the process identifier of the Excel instance that calls it
'
' WHY THIS EXISTS
'   A user can tell in a cell which Excel instance calculated the workbook
'
' INPUTS
'   None
'
' RETURNS
'   The identifier GetCurrentProcessId returns, a DWORD read as a Long: a
'   positive number for the life of the process
'
' BEHAVIOR
'   Calls GetCurrentProcessId and returns its result
'
' ERROR POLICY
'   None: GetCurrentProcessId cannot fail and sets no last error
'
' DEPENDENCIES
'   kernel32 GetCurrentProcessId
'
' NOTES
'   None
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN RESULT
'------------------------------------------------------------------------------
    'Return the identifier of the calling process
        FRTBSSA_ProcessId = GetCurrentProcessId()

End Function
