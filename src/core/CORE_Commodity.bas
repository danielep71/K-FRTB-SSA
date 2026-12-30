Attribute VB_Name = "CORE_Commodity"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Commodity
'------------------------------------------------------------------------------
' PURPOSE
'   Commodity risk: validate each position row, value it at spot in reporting
'   currency, and charge each commodity by the simplified approach (15% of the
'   net and 3% of the gross position) or, under the CRR, by the maturity
'   ladder of Article 359 or 361. Returns the COCalc table, the commodity block
'   of Buckets and its maturity ladders
'
' WHY THIS EXISTS
'   It holds the commodity step of the calculation as one procedure that
'   takes its positions and parameters as arguments and returns its result
'   tables through arguments; it never touches the Excel object model
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Public surface: CalculateCommodity, which is visible only inside this VBA
'   project (Option Private Module). It validates the position rows, values
'   the valid ones in reporting currency, groups them by commodity and
'   computes the charges of each commodity by the approach that the parameter
'   vector flags
'
' ERROR POLICY
'   Cell content never raises: an unusable row gets an INVALID status and
'   contributes nothing. ERR_ARGUMENT is raised for arrays of the wrong shape
'
' DEPENDENCIES
'   CORE_Config and CORE_Util
'
'   Reference: BCBS MAR40.64-40.73 (simplified approach: MAR40.72-40.73);
'   Articles 357 to 361 of Regulation (EU) No 575/2013; calculation contract
'   CALC-05
'
' NOTES
'   Option Explicit requires explicit declarations and Option Private Module
'   keeps the procedures inside this project. The module owns no state: every
'   procedure depends only on its arguments
'
'   Compatibility: Excel VBA; no references beyond the defaults
'
'   Author: Daniele Penza
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Columns of the COCalc output, counted from column C
    Private Const OC_ID             As Long = 1  'PositionID
    Private Const OC_STATUS         As Long = 2  'Status
    Private Const OC_COMMODITY      As Long = 3  'Commodity code
    Private Const OC_FX             As Long = 4  'FX rate
    Private Const OC_SIGNED         As Long = 5  'Signed value, reporting currency
    Private Const OC_GROSS          As Long = 6  'Gross value
    Private Const OC_COMMODITY_NO   As Long = 7  'Commodity number
    Private Const OC_ERROR_NO       As Long = 8  'Running number of rejected rows
    Private Const OC_BAND           As Long = 9  'Maturity band, under a ladder
    Private Const OC_CATEGORY       As Long = 10 'Category code, under the extended ladder

    'Columns of the maturity ladder block of Buckets, counted from column C
    Private Const LC_NUMBER         As Long = 1  'Commodity number
    Private Const LC_COMMODITY      As Long = 2  'Commodity code
    Private Const LC_BAND           As Long = 3  'Maturity band
    Private Const LC_LONG           As Long = 4  'Sum of the long positions of the band
    Private Const LC_SHORT          As Long = 5  'Sum of the short positions, as a positive amount
    Private Const LC_MATCHED        As Long = 6  'Matched position in the band
    Private Const LC_UNMATCHED      As Long = 7  'Unmatched position of the band, long positive
    Private Const LC_SPREAD         As Long = 8  'Spread charge
    Private Const LC_CARRIED        As Long = 9  'Position carried into the band and matched
    Private Const LC_CARRY          As Long = 10 'Carry charge


'
'------------------------------------------------------------------------------
'
'                                 CALCULATION
'
'------------------------------------------------------------------------------
'

Public Sub CalculateCommodity( _
    ByRef InputRows() As Variant, _
    ByVal AsOfDate As Double, _
    ByRef Parameters() As Double, _
    ByRef FxCodes() As String, _
    ByRef FxRates() As Double, _
    ByVal GoldCode As String, _
    ByRef RowOutput() As Variant, _
    ByRef CommodityOutput() As Variant, _
    ByRef LadderOutput() As Variant, _
    ByRef Totals() As Double)
'
'------------------------------------------------------------------------------
'                             CALCULATE COMMODITY
'------------------------------------------------------------------------------
' PURPOSE
'   Calculates the commodity charges for all positions and returns every
'   intermediate
'
' WHY THIS EXISTS
'   The commodity step needs the row table, the commodity block of Buckets,
'   its maturity ladders and the totals from one pass over the same
'   positions; it reads and writes only its arguments
'
' INPUTS
'   InputRows
'     COPositions cells (1 To n, 1 To CO_INPUT_WIDTH); a row whose
'     PositionID is blank is ignored. Quantities are delta-equivalent; any
'     sign of spot price is accepted
'
'   AsOfDate
'     Reporting date, a date serial; under a ladder it places each maturity
'     date in its band
'
'   Parameters
'     Vector (1 To PI_VECTOR); PI_CO_DIRECTIONAL and PI_CO_GROSS are used by
'     the simplified approach, PI_CO_SPREAD, PI_CO_CARRY and PI_CO_OUTRIGHT by
'     the maturity ladder, the four rates from PI_CO_SPREAD_361,
'     PI_CO_CARRY_361 and PI_CO_OUTRIGHT_361 by the extended maturity ladder,
'     PI_DAYS_PER_YEAR by both ladders, and PI_CO_APPROACH selects the
'     approach
'
'   FxCodes
'     FX table codes, upper case
'
'   FxRates
'     Rates of the FxCodes, one per code and > 0, used to value a position
'     in reporting currency
'
'   GoldCode
'     Gold code, upper case; not a valid price currency
'
'   RowOutput
'     Output; dimensioned by the procedure, see RETURNS
'
'   CommodityOutput
'     Output; dimensioned by the procedure, see RETURNS
'
'   LadderOutput
'     Output; dimensioned by the procedure, see RETURNS
'
'   Totals
'     Output; dimensioned by the procedure, see RETURNS
'
' RETURNS
'   Nothing; the results are written to the output arguments:
'     RowOutput        (1 To n, 1 To CO_CALC_WIDTH): COCalc columns C:L
'     CommodityOutput  (1 To k + 1, 1 To BK_CO_WIDTH): Buckets C:L, one row
'                      per commodity in order of first valid row, then a
'                      total row (k >= 0)
'     LadderOutput     (1 To m + 1, 1 To BK_COL_WIDTH): the maturity ladder
'                      block of Buckets, C:L; under a ladder m is
'                      CO_BAND_COUNT rows per commodity, in the order of
'                      CommodityOutput, and 0 under the simplified
'                      approach; then a total row
'     Totals           (1 To TOT_COUNT): TOT_GENERAL (directional or
'                      outright), TOT_OTHER (gross charge, or spread and
'                      carry), TOT_USED, TOT_REJECTED, TOT_BUCKETS
'                      (commodities)
'
' BEHAVIOR
'   Validates the width of InputRows, then in order:
'     - counts the uses of each PositionID
'     - under the extended ladder, marks each commodity whose rows give more
'       than one category, whatever their order
'     - classifies each row with a non-blank PositionID as OK or INVALID and
'       values an OK row in reporting currency (direction sign, quantity,
'       spot price and FX rate); under a ladder, places it in its maturity
'       band; under the extended ladder, gives the category of each row
'       that has one of Table 2, whatever its status
'     - groups the OK rows by commodity, in order of first valid row
'     - under the simplified approach, computes the directional charge
'       (PI_CO_DIRECTIONAL times the absolute net position) and the gross
'       charge (PI_CO_GROSS times the gross position) of each commodity
'     - under a ladder, computes the spread, carry and outright charges of
'       each commodity by CommodityLadderCharges: the outright charge in the
'       directional column, the spread and carry charges in the gross column
'     - writes the total rows
'
' ERROR POLICY
'   Raises ERR_ARGUMENT when InputRows is not CO_INPUT_WIDTH wide. A row whose
'   commodity is the gold code is rejected: gold is FX risk
'
' DEPENDENCIES
'   CommodityBand and CommodityLadderCharges of this module; CORE_Util:
'   KeyPosition, CodeText, PlainText, DirectionSign, BookStatus, IsNumberValue,
'   NumberValue, IsDateSerial, FindCode, ListItem and WriteTotalRow;
'   CORE_Config: the column, width, index, status, label, flag and error
'   constants
'
'   Reference: MAR40.72 (15% of the net position per commodity), MAR40.73
'   (3% of the gross position, valued at spot), MAR40.63 (gold is FX risk);
'   Articles 358(1), 359 and 361 of Regulation (EU) No 575/2013; calculation
'   contract CALC-05
'
' NOTES
'   A non-trading book position is calculated as a trading book one
'   (Article 325(1) of the CRR; BCBS MAR12.6). A row is rejected for the first
'   test that fails, in this order: duplicate PositionID, Book not Trading,
'   Non-trading or blank, missing commodity, gold code, Direction not Long or
'   Short, Quantity not a number, Quantity < 0, spot price not a number,
'   currency not in the FX table or equal to the gold code; under a ladder,
'   a Maturity date that is neither blank nor a date, or before AsOfDate;
'   under the extended ladder, a Category not of Table 2 of Article 361, or
'   not that of the first valid row of the commodity
'
'   CommodityOutput columns: 1 number, 2 commodity, 3 valid rows, 4 sum of
'   positive signed values, 5 sum of negative signed values as a positive
'   amount, 6 net (4 less 5), 7 gross, 8 directional or outright charge,
'   9 gross charge, or spread and carry charges, 10 sum of 8 and 9
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "CORE_Commodity.CalculateCommodity"

    Dim RowCount            As Long     'Input rows
    Dim Ids()               As String   'Distinct PositionIDs
    Dim IdCount             As Long     'Distinct PositionIDs in use
    Dim IdUses()            As Long     'InputRows per PositionID
    Dim CommodityNames()    As String   'Distinct commodities, in order
    Dim NameCount           As Long     'Commodities in use
    Dim Categories()        As Long     'Category of each commodity, from 1
    Dim CheckNames()        As String   'Distinct commodities with a category
    Dim CheckCount          As Long     'Commodities with a category
    Dim FirstCategories()   As Long     'First category of each such commodity
    Dim Mixed()             As Boolean  'Whether its rows give more than one category
    Dim Status              As String   'Row status
    Dim Commodity           As String   'Row commodity code
    Dim CurrencyCode        As String   'Row currency code
    Dim Category            As String   'Row category code
    Dim CategoryNumber      As Long     'Row category, from 1; 0 when none
    Dim Approach            As Long     'CO_FLAG_ value of the approach
    Dim Position            As Long     'Position in a lookup
    Dim ErrorNumber         As Long     'Running number of rejected rows
    Dim Longs()             As Double   'Long positions per commodity and band
    Dim Shorts()            As Double   'Short positions per commodity and band
    Dim Charges(1 To 3)     As Double   'Spread, carry and outright charges
    Dim Rates(1 To 3)       As Double   'Spread, carry and outright rates
    Dim Band                As Long     'Maturity band
    Dim LadderRow           As Long     'Row of LadderOutput
    Dim k                   As Long     'Commodity
    Dim r                   As Long     'Input row
    Dim b                   As Long     'Band
    Dim c                   As Long     'Output column

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject an input array narrower than the COPositions layout
        If UBound(InputRows, 2) < CO_INPUT_WIDTH Then
            Err.Raise ERR_ARGUMENT, PROC_NAME, _
                "InputRows must be " & CO_INPUT_WIDTH & " columns wide."
        End If

'------------------------------------------------------------------------------
' INITIALIZE OUTPUTS
'------------------------------------------------------------------------------
    'Count the input rows and take the approach
        RowCount = UBound(InputRows, 1)
        Approach = CLng(Parameters(PI_CO_APPROACH))
    'Size the row output, the category of each commodity and the totals vector
        ReDim RowOutput(1 To RowCount, 1 To CO_CALC_WIDTH)
        ReDim Categories(1 To RowCount + 1)
        ReDim Totals(1 To TOT_COUNT)

'------------------------------------------------------------------------------
' COUNT POSITION IDS
'------------------------------------------------------------------------------
    'Register every distinct PositionID
        For r = 1 To RowCount
            Position = KeyPosition(Ids, IdCount, CodeText(InputRows(r, CO_ID)), True)
        Next r
    'Size the use counters for the registered PositionIDs
        ReDim IdUses(1 To IdCount + 1)
    'Count the input rows that use each PositionID
        For r = 1 To RowCount
            Position = KeyPosition(Ids, IdCount, CodeText(InputRows(r, CO_ID)), False)
            If Position > 0 Then IdUses(Position) = IdUses(Position) + 1
        Next r

'------------------------------------------------------------------------------
' FIND MIXED CATEGORIES
'------------------------------------------------------------------------------
    'Size the category checks for one commodity per row, with a position 0 that is never mixed
        ReDim FirstCategories(1 To RowCount + 1)
        ReDim Mixed(0 To RowCount + 1)
    'Mark each commodity whose rows give more than one category, whatever their order
        For r = 1 To RowCount
            If Len(PlainText(InputRows(r, CO_ID))) > 0 Then
                'Find the category of the row, 0 when it is not in the list
                Category = CodeText(InputRows(r, CO_CATEGORY))
                CategoryNumber = 0
                For c = 1 To CO_CATEGORY_COUNT
                    If Category = ListItem(CO_CATEGORIES, c) Then CategoryNumber = c
                Next c
                'Keep the first category of the commodity and mark a different one;
                'a row without a commodity has no key and is left to the row tests
                Commodity = CodeText(InputRows(r, CO_COMMODITY))
                If CategoryNumber > 0 And Len(Commodity) > 0 Then
                    Position = KeyPosition(CheckNames, CheckCount, Commodity, False)
                    If Position = 0 Then
                        Position = KeyPosition(CheckNames, CheckCount, Commodity, True)
                        FirstCategories(Position) = CategoryNumber
                    ElseIf FirstCategories(Position) <> CategoryNumber Then
                        Mixed(Position) = True
                    End If
                End If
            End If
        Next r

'------------------------------------------------------------------------------
' EVALUATE ROWS
'------------------------------------------------------------------------------
    'Classify and value each row that has a PositionID
        For r = 1 To RowCount
            If Len(PlainText(InputRows(r, CO_ID))) > 0 Then
                'Read the commodity, currency and category codes of the row
                Commodity = CodeText(InputRows(r, CO_COMMODITY))
                CurrencyCode = CodeText(InputRows(r, CO_CCY))
                Category = CodeText(InputRows(r, CO_CATEGORY))
                CategoryNumber = 0
                For c = 1 To CO_CATEGORY_COUNT
                    If Category = ListItem(CO_CATEGORIES, c) Then CategoryNumber = c
                Next c
                'Classify the row: the first failing test gives the rejection reason
                If IdUses(KeyPosition(Ids, IdCount, CodeText(InputRows(r, CO_ID)), False)) > 1 Then
                    Status = ST_INVALID & "duplicate PositionID"
                ElseIf Len(BookStatus(InputRows(r, CO_BOOK), True)) > 0 Then
                    Status = BookStatus(InputRows(r, CO_BOOK), True)
                ElseIf Len(Commodity) = 0 Then
                    Status = ST_INVALID & "Commodity missing"
                ElseIf Commodity = GoldCode Then
                    Status = ST_INVALID & "gold is FX risk; enter it on FXPositions"
                ElseIf DirectionSign(InputRows(r, CO_DIRECTION)) = 0 Then
                    Status = ST_INVALID & "Direction must be Long or Short"
                ElseIf Not IsNumberValue(InputRows(r, CO_QUANTITY)) Then
                    Status = ST_INVALID & "Quantity must be a number"
                ElseIf NumberValue(InputRows(r, CO_QUANTITY)) < 0 Then
                    Status = ST_INVALID & "Quantity must be >= 0 (Direction gives the sign)"
                ElseIf Not IsNumberValue(InputRows(r, CO_PRICE)) Then
                    Status = ST_INVALID & "Spot price must be a number"
                ElseIf FindCode(FxCodes, CurrencyCode) < 1 Or CurrencyCode = GoldCode Then
                    Status = ST_INVALID & "currency not in FX_Table"
                ElseIf Approach <> CO_FLAG_SIMPLIFIED And Len(PlainText(InputRows(r, CO_MATURITY))) > 0 _
                    And Not IsDateSerial(InputRows(r, CO_MATURITY)) Then
                    Status = ST_INVALID & "Maturity date must be a date or blank"
                ElseIf Approach <> CO_FLAG_SIMPLIFIED And Len(PlainText(InputRows(r, CO_MATURITY))) > 0 _
                    And NumberValue(InputRows(r, CO_MATURITY)) < AsOfDate Then
                    Status = ST_INVALID & "Maturity date before AsOfDate"
                ElseIf Approach = CO_FLAG_EXTENDED And CategoryNumber = 0 Then
                    Status = ST_INVALID & "Category must be Precious metals, Base metals, Agricultural products or Other"
                ElseIf Approach = CO_FLAG_EXTENDED And Mixed(KeyPosition(CheckNames, CheckCount, Commodity, False)) Then
                    Status = ST_INVALID & "Category differs from another row of the commodity"
                Else
                    Status = ST_OK
                End If
                'Write the identity, status and commodity of the row, with zero values until it is valued
                RowOutput(r, OC_ID) = PlainText(InputRows(r, CO_ID))
                RowOutput(r, OC_STATUS) = Status
                RowOutput(r, OC_COMMODITY) = Commodity
                RowOutput(r, OC_SIGNED) = 0#
                RowOutput(r, OC_GROSS) = 0#
                'Under the extended ladder, give every row its category of Table 2, for the test of the other rows
                If Approach = CO_FLAG_EXTENDED And CategoryNumber > 0 Then RowOutput(r, OC_CATEGORY) = Category
                'Value a valid row; number and count a rejected one
                If Status = ST_OK Then
                    'Look up the FX rate of the price currency
                    Position = FindCode(FxCodes, CurrencyCode)
                    RowOutput(r, OC_FX) = FxRates(Position)
                    'Signed value in reporting currency: direction sign times quantity, spot price and FX rate
                    RowOutput(r, OC_SIGNED) = DirectionSign(InputRows(r, CO_DIRECTION)) _
                        * NumberValue(InputRows(r, CO_QUANTITY)) * NumberValue(InputRows(r, CO_PRICE)) _
                        * FxRates(Position)
                    'Gross value is the absolute signed value
                    RowOutput(r, OC_GROSS) = Abs(RowOutput(r, OC_SIGNED))
                    'Number the commodity the first time a valid row shows it, with the category of that row
                    If KeyPosition(CommodityNames, NameCount, Commodity, False) = 0 Then
                        RowOutput(r, OC_COMMODITY_NO) = KeyPosition(CommodityNames, NameCount, Commodity, True)
                        Categories(NameCount) = CategoryNumber
                    End If
                    'Place the row in its maturity band under a ladder
                    If Approach <> CO_FLAG_SIMPLIFIED Then
                        RowOutput(r, OC_BAND) = CommodityBand(InputRows(r, CO_MATURITY), AsOfDate, _
                            Parameters(PI_DAYS_PER_YEAR))
                    End If
                    'Count the row as used
                    Totals(TOT_USED) = Totals(TOT_USED) + 1
                Else
                    'Number the rejected row
                    ErrorNumber = ErrorNumber + 1
                    RowOutput(r, OC_ERROR_NO) = ErrorNumber
                    'Count the row as rejected
                    Totals(TOT_REJECTED) = Totals(TOT_REJECTED) + 1
                End If
            End If
        Next r

'------------------------------------------------------------------------------
' BUILD COMMODITY TABLE
'------------------------------------------------------------------------------
    'Size the commodity table with one row per commodity and a total row
        ReDim CommodityOutput(1 To NameCount + 1, 1 To BK_CO_WIDTH)
    'Number and name each commodity and clear its figures
        For k = 1 To NameCount
            CommodityOutput(k, 1) = k
            CommodityOutput(k, 2) = CommodityNames(k)
            For c = 3 To BK_CO_WIDTH
                CommodityOutput(k, c) = 0#
            Next c
        Next k
    'Clear the long and short positions of each band
        ReDim Longs(1 To NameCount + 1, 1 To CO_BAND_COUNT)
        ReDim Shorts(1 To NameCount + 1, 1 To CO_BAND_COUNT)

'------------------------------------------------------------------------------
' ACCUMULATE POSITIONS
'------------------------------------------------------------------------------
    'Add each valid row to its commodity and, under a ladder, to its band
        For r = 1 To RowCount
            If RowOutput(r, OC_STATUS) = ST_OK Then
                'Find the commodity of the row
                k = KeyPosition(CommodityNames, NameCount, CStr(RowOutput(r, OC_COMMODITY)), False)
                'Count the valid row
                CommodityOutput(k, 3) = CommodityOutput(k, 3) + 1
                'Add a positive signed value to the long column, a negative one to the short column
                If RowOutput(r, OC_SIGNED) > 0 Then CommodityOutput(k, 4) = CommodityOutput(k, 4) + _
                    RowOutput(r, OC_SIGNED)
                If RowOutput(r, OC_SIGNED) < 0 Then CommodityOutput(k, 5) = CommodityOutput(k, 5) - _
                    RowOutput(r, OC_SIGNED)
                'Add the gross value
                CommodityOutput(k, 7) = CommodityOutput(k, 7) + RowOutput(r, OC_GROSS)
                'Add the signed value to the long or short position of its band
                If Approach <> CO_FLAG_SIMPLIFIED Then
                    Band = RowOutput(r, OC_BAND)
                    If RowOutput(r, OC_SIGNED) > 0 Then Longs(k, Band) = Longs(k, Band) + RowOutput(r, OC_SIGNED)
                    If RowOutput(r, OC_SIGNED) < 0 Then Shorts(k, Band) = Shorts(k, Band) - RowOutput(r, OC_SIGNED)
                End If
            End If
        Next r

'------------------------------------------------------------------------------
' CALCULATE CHARGES
'------------------------------------------------------------------------------
    'Size the ladder block: the bands of every commodity under a ladder, then a total row
        If Approach = CO_FLAG_SIMPLIFIED Then
            ReDim LadderOutput(1 To 1, 1 To BK_COL_WIDTH)
        Else
            ReDim LadderOutput(1 To NameCount * CO_BAND_COUNT + 1, 1 To BK_COL_WIDTH)
        End If
    'Derive the net position and the charges of each commodity and add them to the totals
        For k = 1 To NameCount
            'Net position: long less short
            CommodityOutput(k, 6) = CommodityOutput(k, 4) - CommodityOutput(k, 5)
            If Approach = CO_FLAG_SIMPLIFIED Then
                'Directional charge: parameter times the absolute net position
                CommodityOutput(k, 8) = Parameters(PI_CO_DIRECTIONAL) * Abs(CommodityOutput(k, 6))
                'Gross charge: parameter times the gross position
                CommodityOutput(k, 9) = Parameters(PI_CO_GROSS) * CommodityOutput(k, 7)
            Else
                'Take the rates of Article 359, or under the extended ladder those of the commodity's category
                If Approach = CO_FLAG_EXTENDED Then
                    Rates(1) = Parameters(PI_CO_SPREAD_361 + Categories(k) - 1)
                    Rates(2) = Parameters(PI_CO_CARRY_361 + Categories(k) - 1)
                    Rates(3) = Parameters(PI_CO_OUTRIGHT_361 + Categories(k) - 1)
                Else
                    Rates(1) = Parameters(PI_CO_SPREAD)
                    Rates(2) = Parameters(PI_CO_CARRY)
                    Rates(3) = Parameters(PI_CO_OUTRIGHT)
                End If
                'Charge the ladder of the commodity and write its bands
                LadderRow = (k - 1) * CO_BAND_COUNT
                CommodityLadderCharges Longs, Shorts, k, Rates, LadderOutput, LadderRow, Charges
                For b = 1 To CO_BAND_COUNT
                    LadderOutput(LadderRow + b, LC_NUMBER) = k
                    LadderOutput(LadderRow + b, LC_COMMODITY) = CommodityNames(k)
                Next b
                'Outright charge in the directional column; spread and carry charges in the gross column
                CommodityOutput(k, 8) = Charges(3)
                CommodityOutput(k, 9) = Charges(1) + Charges(2)
            End If
            'Commodity charge: the sum of the two columns
            CommodityOutput(k, 10) = CommodityOutput(k, 8) + CommodityOutput(k, 9)
            'Add the commodity charges to the totals
            Totals(TOT_GENERAL) = Totals(TOT_GENERAL) + CommodityOutput(k, 8)
            Totals(TOT_OTHER) = Totals(TOT_OTHER) + CommodityOutput(k, 9)
        Next k

'------------------------------------------------------------------------------
' WRITE TOTAL ROWS
'------------------------------------------------------------------------------
    'Record the number of commodities
        Totals(TOT_BUCKETS) = NameCount
    'Write the total row of the commodity block
        WriteTotalRow CommodityOutput, NameCount, LBL_TOTAL_CO
    'Write the total row of the ladder block: the label, then the sums of the amount columns but the unmatched one
        LadderRow = UBound(LadderOutput, 1)
        LadderOutput(LadderRow, LC_COMMODITY) = LBL_TOTAL_COL
        For c = LC_LONG To BK_COL_WIDTH
            If c <> LC_UNMATCHED Then
                LadderOutput(LadderRow, c) = 0#
                For r = 1 To LadderRow - 1
                    LadderOutput(LadderRow, c) = LadderOutput(LadderRow, c) + LadderOutput(r, c)
                Next r
            End If
        Next c

End Sub

Private Function CommodityBand( _
    ByVal Maturity As Variant, _
    ByVal AsOfDate As Double, _
    ByVal DaysPerYear As Double) _
    As Long
'
'------------------------------------------------------------------------------
'                             RETURN MATURITY BAND
'------------------------------------------------------------------------------
' PURPOSE
'   Return the maturity band of Table 1 of Article 359(1) of a Maturity date
'
' WHY THIS EXISTS
'   Both maturity ladders place each position in a band by its residual
'   term, and a physical stock in the first band
'
' INPUTS
'   Maturity
'     Maturity date cell: blank for a physical stock, else a date serial on
'     or after AsOfDate
'
'   AsOfDate
'     Reporting date, a date serial
'
'   DaysPerYear
'     Days per year of a residual term, PI_DAYS_PER_YEAR; > 0
'
' RETURNS
'   1 to CO_BAND_COUNT: 1 for a blank date, else 1 plus the number of upper
'   bounds that the residual term in years exceeds
'
' BEHAVIOR
'   Takes the residual term as the days from AsOfDate to Maturity divided by
'   DaysPerYear, and counts the bounds of CO_BAND_UPPER below it; the bound of
'   band 1 is taken as 1/12 exactly
'
' ERROR POLICY
'   Never raises for the arguments described
'
' DEPENDENCIES
'   CORE_Util: PlainText, NumberValue and ListItem; CORE_Config:
'   CO_BAND_COUNT and CO_BAND_UPPER
'
'   Reference: Article 359(1) of Regulation (EU) No 575/2013: a physical stock
'   is in the first band; Article 358(1): a future or forward is assigned the
'   maturity of its expiry date
'
' NOTES
'   A term equal to a bound belongs to the band below it, as Table 1 reads
'   "0 <= 1 month" and "> 1 <= 3 months"
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Term        As Double   'Residual term in years
    Dim Bound       As Double   'Upper bound of a band
    Dim b           As Long     'Band

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Put a physical stock in the first band
        CommodityBand = 1
        If Len(PlainText(Maturity)) = 0 Then Exit Function
    'Count the upper bounds that the residual term exceeds
        Term = (NumberValue(Maturity) - AsOfDate) / DaysPerYear
        For b = 1 To CO_BAND_COUNT - 1
            If b = 1 Then
                Bound = 1# / 12#
            Else
                Bound = Val(ListItem(CO_BAND_UPPER, b))
            End If
            If Term > Bound Then CommodityBand = b + 1
        Next b

End Function

Private Sub CommodityLadderCharges( _
    ByRef Longs() As Double, _
    ByRef Shorts() As Double, _
    ByVal Commodity As Long, _
    ByRef Rates() As Double, _
    ByRef LadderOutput() As Variant, _
    ByVal FirstRow As Long, _
    ByRef Charges() As Double)
'
'------------------------------------------------------------------------------
'                           CALCULATE LADDER CHARGES
'------------------------------------------------------------------------------
' PURPOSE
'   Calculate the spread, carry and outright charges of the maturity ladder of
'   one commodity and write its bands
'
' WHY THIS EXISTS
'   Articles 359 and 361 apply the same matching to every commodity, with
'   the rates of Article 359 or of the commodity's category
'
' INPUTS
'   Longs
'     Long positions (commodity, band), reporting currency
'
'   Shorts
'     Short positions (commodity, band), as positive amounts
'
'   Commodity
'     Row of Longs and Shorts to charge
'
'   Rates
'     (1 To 3): spread, carry and outright rates
'
'   LadderOutput
'     Ladder block; rows FirstRow + 1 to FirstRow + CO_BAND_COUNT are written
'     from column LC_BAND
'
'   FirstRow
'     Row of LadderOutput above the first band of the commodity
'
'   Charges
'     Output (1 To 3): spread, carry and outright charges
'
' RETURNS
'   Nothing; the charges are written to Charges and the bands to LadderOutput
'
' BEHAVIOR
'   For each band from the nearest:
'     - the matched position of the band is the lesser of its long and short
'       positions, and bears the spread rate on the sum of the matched long
'       and short positions (Article 359(3) and (5)(a))
'     - its unmatched position is matched first against the unmatched
'       positions of opposite sign that the nearer bands carry forward, the
'       oldest first; each amount so matched bears the carry rate once for
'       each band into which it is carried (Article 359(4) and (5)(b))
'     - what is left is carried forward
'   What is left after the last band is the residual unmatched position, and
'   bears the outright rate (Article 359(5)(c))
'
' ERROR POLICY
'   Never raises for the arguments described
'
' DEPENDENCIES
'   The LC_ column constants of this module; CORE_Config: CO_BAND_COUNT
'
'   Reference: Article 359(3) to (5) and Article 361 of Regulation (EU)
'   No 575/2013
'
' NOTES
'   Article 359(4) does not say in which order an unmatched position is
'   matched against the bands further out when several are open. The order
'   from the nearest band, and of a carried position before a position that a
'   band further out adds to it, is the workbook's (CALC-05). Each match zeroes
'   one of the two amounts exactly, so the loop ends
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim QueueBand(1 To CO_BAND_COUNT)   As Long     'Band of each open unmatched position
    Dim QueueAmount(1 To CO_BAND_COUNT) As Double   'Open unmatched position, long positive
    Dim Head                            As Long     'Oldest open position
    Dim Tail                            As Long     'Newest open position
    Dim Unmatched                       As Double   'Unmatched position of the band, then what is left of it
    Dim Amount                          As Double   'Amount matched between two bands
    Dim Carried                         As Double   'Sum of the positions carried into a band and matched
    Dim b                               As Long     'Band
    Dim j                               As Long     'Band between two matched bands

'------------------------------------------------------------------------------
' INITIALIZE OUTPUT
'------------------------------------------------------------------------------
    'Clear the charges and the queue of open positions
        Charges(1) = 0#
        Charges(2) = 0#
        Charges(3) = 0#
        Head = 1
        Tail = 0
    'Write each band with its positions, matched position and spread charge, and nothing carried yet
        For b = 1 To CO_BAND_COUNT
            LadderOutput(FirstRow + b, LC_BAND) = b
            LadderOutput(FirstRow + b, LC_LONG) = Longs(Commodity, b)
            LadderOutput(FirstRow + b, LC_SHORT) = Shorts(Commodity, b)
            If Longs(Commodity, b) < Shorts(Commodity, b) Then
                LadderOutput(FirstRow + b, LC_MATCHED) = Longs(Commodity, b)
            Else
                LadderOutput(FirstRow + b, LC_MATCHED) = Shorts(Commodity, b)
            End If
            LadderOutput(FirstRow + b, LC_UNMATCHED) = Longs(Commodity, b) - Shorts(Commodity, b)
            LadderOutput(FirstRow + b, LC_SPREAD) = Rates(1) * 2# * LadderOutput(FirstRow + b, LC_MATCHED)
            LadderOutput(FirstRow + b, LC_CARRIED) = 0#
            Charges(1) = Charges(1) + LadderOutput(FirstRow + b, LC_SPREAD)
        Next b

'------------------------------------------------------------------------------
' MATCH BETWEEN BANDS
'------------------------------------------------------------------------------
    'Match the unmatched position of each band against the open positions of opposite sign, the oldest first
        For b = 1 To CO_BAND_COUNT
            Unmatched = Longs(Commodity, b) - Shorts(Commodity, b)
            Do While Unmatched <> 0# And Head <= Tail
                'Stop when the open positions have the sign of the band's
                If (QueueAmount(Head) > 0#) = (Unmatched > 0#) Then Exit Do
                'Match the lesser of the two amounts
                Amount = Abs(QueueAmount(Head))
                If Abs(Unmatched) < Amount Then Amount = Abs(Unmatched)
                'Count the amount as carried into every band after the open position's, up to this one
                For j = QueueBand(Head) + 1 To b
                    LadderOutput(FirstRow + j, LC_CARRIED) = LadderOutput(FirstRow + j, LC_CARRIED) + Amount
                Next j
                'Take the amount from both positions, and drop the open position when it is matched in full
                If QueueAmount(Head) > 0# Then
                    QueueAmount(Head) = QueueAmount(Head) - Amount
                Else
                    QueueAmount(Head) = QueueAmount(Head) + Amount
                End If
                If Unmatched > 0# Then
                    Unmatched = Unmatched - Amount
                Else
                    Unmatched = Unmatched + Amount
                End If
                If QueueAmount(Head) = 0# Then Head = Head + 1
            Loop
            'Carry forward what is left of the band's unmatched position
            If Unmatched <> 0# Then
                Tail = Tail + 1
                QueueBand(Tail) = b
                QueueAmount(Tail) = Unmatched
            End If
        Next b

'------------------------------------------------------------------------------
' CALCULATE CHARGES
'------------------------------------------------------------------------------
    'Charge the carry rate on each band's carried and matched position
        For b = 1 To CO_BAND_COUNT
            Carried = LadderOutput(FirstRow + b, LC_CARRIED)
            LadderOutput(FirstRow + b, LC_CARRY) = Rates(2) * Carried
            Charges(2) = Charges(2) + LadderOutput(FirstRow + b, LC_CARRY)
        Next b
    'Charge the outright rate on the residual unmatched position
        For j = Head To Tail
            Charges(3) = Charges(3) + Rates(3) * Abs(QueueAmount(j))
        Next j

End Sub
